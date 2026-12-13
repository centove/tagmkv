"""Lazy Matroska track and chapter editing. All writes go through the verified save worker."""
from collections import defaultdict
import copy
from pathlib import Path
import re
import secrets
import tempfile

from lxml import etree as ET
from PyQt5 import QtWidgets as W
from PyQt5.QtCore import Qt, QSaveFile, QIODevice

from metadata_backup import identify
from mkvtools import run_tool
from translations import LEGACY


LANGUAGES = dict(LEGACY, ces='cs', deu='de', ell='el', fas='fa', fra='fr', msa='ms',
                 nld='nl', ron='ro', slk='sk', zho='zh')
FIELDS = ('tracks', 'chapters')
MAX_XML = 16 * 1024 * 1024


def tracks(info):
    rows = []
    for track in info['tracks']:
        if track['type'] not in ('audio', 'video', 'subtitles'):
            continue
        props = track['properties']
        uid = props.get('uid')
        if not uid or any(t['uid'] == uid for t in rows):
            raise ValueError('Track IDs are missing or ambiguous.')
        rows.append(dict(uid=uid, kind=track['type'], codec=track.get('codec', ''),
                         name=props.get('track_name', ''), default=props.get('default_track', True),
                         language=props.get('language_ietf') or props.get('language', 'eng'),
                         ietf=bool(props.get('language_ietf'))))
    return rows


def track_args(before, after):
    if not isinstance(after, list) or len(before) != len(after):
        raise ValueError('Track count changed.')
    args = []
    for old, new in zip(before, after):
        if (not isinstance(new, dict) or new.keys() != old.keys()
                or any(old[key] != new[key] for key in ('uid', 'kind', 'codec'))
                or not isinstance(new['name'], str) or '\x00' in new['name']
                or type(new['default']) is not bool or type(new['ietf']) is not bool
                or not isinstance(new['language'], str)
                or not re.fullmatch(r'[A-Za-z]{2,8}(?:-[a-zA-Z0-9]{1,8})*', new['language'])):
            raise ValueError('Invalid track metadata. Check track identity and language codes.')
        if old == new:
            continue
        args.extend(['--edit', f"track:={old['uid']}"])
        if old['name'] != new['name']:
            args.extend(['--set', 'name=' + new['name']] if new['name'] else ['--delete', 'name'])
        if old['default'] != new['default']:
            args.extend(['--set', 'flag-default=' + str(int(new['default']))])
        if (old['language'], old['ietf']) != (new['language'], new['ietf']):
            args.extend(['--set', 'language=' + new['language']])
            if not new['ietf']:
                args.extend(['--delete', 'language-ietf'])
    return args


def timestamp(text):
    match = re.fullmatch(r'(\d{1,6}):([0-5]\d):([0-5]\d)(?:\.(\d{1,9}))?', text or '')
    if not match:
        raise ValueError('Use HH:MM:SS with up to nine decimal places for chapter times.')
    h, m, s, fraction = match.groups()
    return f"{int(h):02d}:{m}:{s}.{(fraction or '').ljust(9, '0')}"


def nanoseconds(value):
    h, m, s, ns = map(int, re.split('[:.]', timestamp(value)))
    return (h * 3600 + m * 60 + s) * SECOND + ns


def add_uid(node, tag):
    if node.find(tag) is None:
        node.insert(0, ET.Element(tag))
        node[0].text = str(secrets.randbits(63) or 1)


def parse_chapters(data, *, imported=False):
    if not data:
        if imported:
            raise ValueError('Empty chapter file.')
        return ET.Element('Chapters')
    raw = data.encode('utf8') if isinstance(data, str) else data
    if not isinstance(raw, bytes) or len(raw) > MAX_XML:
        raise ValueError('Chapter XML must be at most 16 MiB.')
    parser = ET.XMLParser(resolve_entities=False, load_dtd=False, no_network=True,
                          remove_comments=True, remove_blank_text=True, remove_pis=True)
    try:
        root = ET.fromstring(raw, parser)
    except ET.XMLSyntaxError as error:
        raise ValueError(str(error)) from error
    if (root.tag != 'Chapters' or root.getroottree().docinfo.internalDTD is not None
            or any(child.tag != 'EditionEntry' for child in root)):
        raise ValueError('Expected Matroska Chapters XML without a DTD.')
    ids = set()
    for edition in root:
        if len(edition.findall('EditionUID')) > 1:
            raise ValueError('Each edition can have only one UID.')
        if edition.find('ChapterAtom') is None:
            raise ValueError('Each edition needs at least one chapter.')
        if imported:
            add_uid(edition, 'EditionUID')
    for atom in root.iter('ChapterAtom'):
        if (atom.getparent().tag not in ('EditionEntry', 'ChapterAtom')
                or len(atom.findall('ChapterTimeStart')) != 1
                or len(atom.findall('ChapterTimeEnd')) > 1 or len(atom.findall('ChapterUID')) > 1):
            raise ValueError('Invalid chapter nesting or duplicate chapter fields.')
        if imported:
            add_uid(atom, 'ChapterUID')
        start = timestamp(atom.findtext('ChapterTimeStart'))
        atom.find('ChapterTimeStart').text = start
        end = atom.find('ChapterTimeEnd')
        if end is not None:
            end.text = timestamp(end.text)
            if tuple(map(int, re.split('[:.]', end.text))) <= tuple(map(int, re.split('[:.]', start))):
                raise ValueError('Chapter end must be after its start.')
    for uid in root.iter('ChapterUID', 'EditionUID'):
        if not re.fullmatch('[0-9]{1,20}', uid.text or '') or not 0 < int(uid.text) < 2**64:
            raise ValueError('Invalid chapter or edition UID.')
        key = uid.tag, int(uid.text)
        if key in ids:
            raise ValueError('Duplicate chapter or edition UID.')
        ids.add(key)
    return root


def serialize(root):
    return ET.tostring(root, pretty_print=True, encoding='UTF-8', xml_declaration=True).decode() if len(root) else ''


def read(file, key, tool):
    info = identify(tool('mkvmerge'), file)
    if key == 'tracks':
        return tracks(info)
    if not info.get('chapters'):
        return ''
    with tempfile.TemporaryDirectory() as folder:
        path = Path(folder) / 'chapters.xml'
        result = run_tool([tool('mkvextract'), file, 'chapters', str(path)], capture_output=True)
        if result.returncode not in (0, 1) or not path.exists() or not path.stat().st_size:
            raise ValueError('Cannot read the existing chapters.')
        xml = serialize(parse_chapters(path.read_bytes()))
        if not xml:
            raise ValueError('Expected chapters but extracted none.')
        return xml


def chapter_signature(data):
    """Ignore XML field order and generated language defaults. Preserve repeated chapter order."""
    def signature(node):
        fields = defaultdict(list)
        for child in node:
            if child.tag in ('ChapterFlagHidden', 'EditionFlagHidden', 'EditionFlagDefault',
                             'EditionFlagOrdered') and child.text == '0':
                continue
            if child.tag == 'ChapterFlagEnabled' and child.text == '1':
                continue
            fields[child.tag].append(signature(child))
        if node.tag == 'ChapterDisplay':
            language = node.findtext('ChapterLanguage', 'eng')
            fields.setdefault('ChapterLanguage', [('eng', {})])
            ietf = node.findtext('ChapLanguageIETF')
            if ietf == LEGACY.get(language, language) and len(fields['ChapLanguageIETF']) == 1:
                del fields['ChapLanguageIETF']
        return (node.text or '', dict(fields))
    return signature(parse_chapters(data))


def verified(key, expected, actual):
    if key == 'chapters':
        return chapter_signature(expected) == chapter_signature(actual)
    def normalized(rows):
        return [dict(row, language=row['language'].lower()) for row in rows]
    return normalized(expected) == normalized(actual)


def save_args(key, before, after, folder):
    if key == 'tracks':
        return track_args(before, after)
    if not isinstance(after, str):
        raise ValueError('Invalid chapter backup.')
    content = serialize(parse_chapters(after))
    if not content:
        return ['--chapters', '']
    path = Path(folder) / 'chapters.xml'
    path.write_text(content, encoding='utf8')
    return ['--chapters', str(path)]


def table_dialog(dialog, title, headers):
    dialog.setWindowTitle(title)
    dialog.resize(820, 430)
    layout = W.QVBoxLayout(dialog)
    table = W.QTableWidget(0, len(headers))
    table.setHorizontalHeaderLabels(headers)
    table.setSelectionBehavior(W.QAbstractItemView.SelectRows)
    table.setSelectionMode(W.QAbstractItemView.SingleSelection)
    table.horizontalHeader().setSectionResizeMode(W.QHeaderView.ResizeToContents)
    table.horizontalHeader().setSectionResizeMode(1, W.QHeaderView.Stretch)
    table.setAccessibleName(title)
    layout.addWidget(table)
    buttons = W.QDialogButtonBox(W.QDialogButtonBox.Cancel)
    buttons.addButton('Apply', W.QDialogButtonBox.AcceptRole)
    buttons.accepted.connect(dialog.accept)
    buttons.rejected.connect(dialog.reject)
    layout.addWidget(buttons)
    return table, buttons


class Tracks(W.QDialog):
    def __init__(self, parent, rows):
        super().__init__(parent)
        self.original = rows
        self.table, buttons = table_dialog(self, 'Track metadata', ['Type and codec', 'Name', 'Language', 'Default'])
        self.layout().insertWidget(0, W.QLabel('Use language codes such as en, fr-CA or und. Save writes the changes.'))
        for i, row in enumerate(rows):
            self.table.insertRow(i)
            label = W.QTableWidgetItem(f"{row['kind'].title()} · {row['codec']}")
            label.setFlags(label.flags() & ~Qt.ItemIsEditable)
            label.setToolTip(f"Track UID {row['uid']}")
            self.table.setItem(i, 0, label)
            for col, field in enumerate(('name', 'language'), 1):
                self.table.setItem(i, col, W.QTableWidgetItem(row[field]))
            default = W.QTableWidgetItem()
            default.setFlags(Qt.ItemIsSelectable | Qt.ItemIsEnabled | Qt.ItemIsUserCheckable)
            default.setCheckState(Qt.Checked if row['default'] else Qt.Unchecked)
            self.table.setItem(i, 3, default)

    def accept(self):
        self.value = copy.deepcopy(self.original)
        for i, row in enumerate(self.value):
            row['name'] = self.table.item(i, 1).text()
            code = self.table.item(i, 2).text().strip()
            if code != row['language']:
                row.update(language=LANGUAGES.get(code.lower(), code), ietf=True)
            row['default'] = self.table.item(i, 3).checkState() == Qt.Checked
        try:
            track_args(self.original, self.value)
        except ValueError as error:
            W.QMessageBox.warning(self, 'Cannot apply tracks', str(error))
            return
        super().accept()


SECOND = 1_000_000_000


def chapter_duration(info):
    videos = [track['properties'] for track in info['tracks']
              if track['type'] == 'video' and track['properties'].get('enabled_track', True)]
    if not videos:
        raise ValueError('Auto Chapters requires an enabled video track.')
    video = next((v for v in videos if v.get('default_track')), videos[0])
    for key in ('tag_duration', 'tag_duration_eng'):
        try:
            duration = nanoseconds(video.get(key))
        except (TypeError, ValueError):
            continue
        if duration:
            return duration, 'Main video'
    duration = info['container']['properties'].get('duration')
    if type(duration) is not int or duration <= 0:
        raise ValueError('No usable video or container duration was found.')
    return duration, 'Container estimate (video duration unavailable)'


def chapter_time(ns):
    seconds, fraction = divmod(ns, SECOND)
    hours, rest = divmod(seconds, 3600)
    minutes, seconds = divmod(rest, 60)
    return f'{hours:02d}:{minutes:02d}:{seconds:02d}.{fraction:09d}'


def evenly_spaced_chapters(duration, count):
    root = ET.Element('Chapters')
    edition = ET.SubElement(root, 'EditionEntry')
    add_uid(edition, 'EditionUID')
    for i in range(count):
        atom = ET.SubElement(edition, 'ChapterAtom')
        add_uid(atom, 'ChapterUID')
        ET.SubElement(atom, 'ChapterTimeStart').text = chapter_time(duration * i // count)
        ET.SubElement(atom, 'ChapterTimeEnd').text = chapter_time(duration * (i + 1) // count)
        display = ET.SubElement(atom, 'ChapterDisplay')
        ET.SubElement(display, 'ChapterString').text = f'Chapter {i + 1:02d}'
        ET.SubElement(display, 'ChapterLanguage').text = 'eng'
    return root


class AutoChapters(W.QDialog):
    def __init__(self, parent, duration, source, existing):
        super().__init__(parent)
        self.setWindowTitle('Auto Chapters')
        self.duration = duration
        layout = W.QFormLayout(self)
        layout.addRow(W.QLabel(f'{source} · {chapter_time(duration).rstrip("0").rstrip(".")}'))
        self.minutes = W.QSpinBox()
        self.minutes.setRange(1, 1440)
        self.minutes.setSuffix(' min')
        self.minutes.setValue(5)
        layout.addRow('&Target length', self.minutes)
        self.preview = W.QLabel()
        layout.addRow(self.preview)
        if existing:
            layout.addRow(W.QLabel('This replaces all chapters in every edition, including pending edits.'))
        buttons = W.QDialogButtonBox(W.QDialogButtonBox.Cancel)
        self.generate = buttons.addButton('Replace all chapters' if existing else 'Generate chapters',
                                          W.QDialogButtonBox.AcceptRole)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addRow(buttons)
        self.minutes.valueChanged.connect(self.update_preview)
        self.update_preview()

    def update_preview(self):
        target = self.minutes.value() * 60 * SECOND
        self.count = max(1, (self.duration + target // 2) // target)
        self.generate.setEnabled(self.count <= 1000)
        if self.count > 1000:
            self.preview.setText('Increase the target length to generate at most 1,000 chapters.')
            return
        average = chapter_time(self.duration // self.count).rstrip('0').rstrip('.')
        noun = 'chapter' if self.count == 1 else 'chapters'
        self.preview.setText(f'{self.count} {noun} · Average length {average}')


class Chapters(W.QDialog):
    def __init__(self, parent, xml, duration_provider=None, filename=None):
        super().__init__(parent)
        self.table, buttons = table_dialog(self, 'Chapters', ['Start', 'Title', 'Edition', 'End (optional)'])
        for label, operation in [('Add', self.add), ('Remove', self.remove),
                                 ('Import XML…', self.load), ('Export XML…', self.export)]:
            buttons.addButton(label, W.QDialogButtonBox.ActionRole).clicked.connect(operation)
        self.layout().insertWidget(0, W.QLabel('Times use HH:MM:SS. Edit the first title in each chapter. Save writes the changes.'))
        self.duration_provider = duration_provider
        self.player = None
        actions = W.QHBoxLayout()
        self.layout().insertLayout(1, actions)
        if duration_provider:
            auto = W.QPushButton('Auto Chapters…')
            auto.clicked.connect(self.auto_chapters)
            actions.addWidget(auto)
        if filename:
            preview = W.QPushButton('Video preview')
            preview.setCheckable(True)
            preview.toggled.connect(lambda checked: self.preview(checked, preview, filename))
            actions.addWidget(preview)
        actions.addStretch()
        self.root = parse_chapters(xml)
        self.refresh()

    def preview(self, enabled, button, filename):
        if enabled:
            try:
                from chapter_player import Player
                self.player = Player(self, filename)
            except (ImportError, RuntimeError, OSError) as error:
                button.setChecked(False)
                W.QMessageBox.warning(self, 'Video preview unavailable', str(error))
                return
            self.layout().insertWidget(2, self.player, 2)
            self.layout().setStretchFactor(self.table, 1)
            self.compact_size = self.size()
            self.resize(self.width(), min(780, self.screen().availableGeometry().height() - 80))
            if self.table.currentRow() < 0 and self.atoms:
                self.table.setCurrentCell(0, 1)
        elif self.player:
            self.player.shutdown()
            self.player.hide()
            self.player.deleteLater()
            self.player = None
            self.resize(self.compact_size)

    def done(self, result):
        if self.player:
            self.player.shutdown()
        super().done(result)

    def mark_position(self, column, ms):
        """Apply a playhead edit, keeping shared boundaries between siblings joined."""
        if self.checked() is None:
            return
        row = self.table.currentRow()
        time = chapter_time(ms * 1_000_000)
        if not self.atoms:
            if column is None:
                self.add()
                self.table.item(0, 0).setText(time)
            return
        if row < 0:
            if column is not None:
                return
            row = 0
        atom = self.atoms[row]
        parent = atom.getparent()
        siblings = parent.findall('ChapterAtom')
        index = siblings.index(atom)

        def stamp(node, field='ChapterTimeStart'):
            return node.findtext(field)

        def warn(message):
            W.QMessageBox.warning(self, 'Check chapter position', message)

        position = ms * 1_000_000
        if parent.tag == 'ChapterAtom' or any(node.find('ChapterAtom') is not None for node in siblings):
            return warn('Use the chapter table to edit nested chapters and their parent boundaries.')
        if column is None:
            if any(nanoseconds(stamp(node)) == position for node in siblings):
                return warn('A chapter already starts here.')
            later = next((i for i, node in enumerate(siblings) if nanoseconds(stamp(node)) > position), len(siblings))
            previous = siblings[later - 1] if later else None
            new = ET.Element('ChapterAtom')
            add_uid(new, 'ChapterUID')
            ET.SubElement(new, 'ChapterTimeStart').text = time
            if previous is not None and previous.find('ChapterTimeEnd') is not None:
                end = previous.find('ChapterTimeEnd')
                if nanoseconds(end.text) > position:
                    ET.SubElement(new, 'ChapterTimeEnd').text = end.text
                    end.text = time
            if later < len(siblings):
                siblings[later].addprevious(new)
            else:
                parent.append(new)
            self.refresh()
            self.table.setCurrentCell(self.atoms.index(new), 1)
            return

        start, end = stamp(atom), stamp(atom, 'ChapterTimeEnd')
        previous = siblings[index - 1] if index else None
        following = siblings[index + 1] if index + 1 < len(siblings) else None
        if column == 0:
            if ((end and position >= nanoseconds(end)) or
                    (previous is not None and position <= nanoseconds(stamp(previous))) or
                    (following is not None and position >= nanoseconds(stamp(following)))):
                return warn('Choose a start between the neighboring starts and before the chapter end.')
            if previous is not None:
                previous_end = stamp(previous, 'ChapterTimeEnd')
                if previous_end == start:
                    self.table.item(self.atoms.index(previous), 3).setText(time)
                elif previous_end and position < nanoseconds(previous_end):
                    return warn('The start would overlap the previous chapter.')
        else:
            if position <= nanoseconds(start):
                return warn('The chapter end must follow its start.')
            if following is not None and stamp(following) == end:
                limit = stamp(following, 'ChapterTimeEnd')
                if not limit and index + 2 < len(siblings):
                    limit = stamp(siblings[index + 2])
                if limit and position >= nanoseconds(limit):
                    return warn('Choose a position before the next chapter ends.')
                self.table.item(self.atoms.index(following), 0).setText(time)
            elif following is not None and position > nanoseconds(stamp(following)):
                return warn('The end would overlap the next chapter.')
        self.table.item(row, column).setText(time)

    def auto_chapters(self):
        try:
            duration, source = self.duration_provider()
        except (OSError, ValueError) as error:
            W.QMessageBox.warning(self, 'Cannot generate chapters', str(error))
            return
        dialog = AutoChapters(self, duration, source, len(self.root))
        if dialog.exec_() == W.QDialog.Accepted:
            self.root = evenly_spaced_chapters(duration, dialog.count)
            self.refresh()
            self.table.setCurrentCell(0, 1)
        dialog.deleteLater()

    def refresh(self):
        self.table.setRowCount(0)
        self.atoms = []
        for edition, entry in enumerate(self.root, 1):
            for atom in entry.iter('ChapterAtom'):
                row = len(self.atoms)
                self.atoms.append(atom)
                self.table.insertRow(row)
                values = [atom.findtext('ChapterTimeStart'), atom.findtext('ChapterDisplay/ChapterString', ''),
                          str(edition), atom.findtext('ChapterTimeEnd', '')]
                for col, text in enumerate(values):
                    item = W.QTableWidgetItem(text)
                    if col == 2:
                        item.setFlags(item.flags() & ~Qt.ItemIsEditable)
                    if col == 1 and atom.getparent() is not entry:
                        item.setToolTip('Nested chapter')
                    self.table.setItem(row, col, item)

    def collect(self):
        for row, atom in enumerate(self.atoms):
            start, title, end = (self.table.item(row, col).text() for col in (0, 1, 3))
            atom.find('ChapterTimeStart').text = timestamp(start.strip())
            node = atom.find('ChapterTimeEnd')
            if end.strip():
                if node is None:
                    node = ET.SubElement(atom, 'ChapterTimeEnd')
                node.text = timestamp(end.strip())
            elif node is not None:
                atom.remove(node)
            if title != atom.findtext('ChapterDisplay/ChapterString', ''):
                display = atom.find('ChapterDisplay')
                if display is None:
                    display = ET.SubElement(atom, 'ChapterDisplay')
                    ET.SubElement(display, 'ChapterLanguage').text = 'eng'
                label = display.find('ChapterString')
                if label is None:
                    label = ET.SubElement(display, 'ChapterString')
                label.text = title
        return serialize(parse_chapters(serialize(self.root)))

    def checked(self):
        try:
            return self.collect()
        except ValueError as error:
            W.QMessageBox.warning(self, 'Check chapters', str(error))

    def add(self):
        if self.checked() is None:
            return
        if not len(self.root):
            add_uid(ET.SubElement(self.root, 'EditionEntry'), 'EditionUID')
        index = self.table.currentRow()
        edition = self.root[int(self.table.item(index, 2).text()) - 1] if index >= 0 else self.root[-1]
        atom = ET.SubElement(edition, 'ChapterAtom')
        add_uid(atom, 'ChapterUID')
        ET.SubElement(atom, 'ChapterTimeStart').text = '00:00:00.000000000'
        self.refresh()
        self.table.setCurrentCell(self.atoms.index(atom), 0)

    def remove(self):
        index = self.table.currentRow()
        if index < 0 or self.checked() is None:
            return
        atom = self.atoms[index]
        if atom.find('ChapterAtom') is not None and W.QMessageBox.question(
                self, 'Remove chapter', 'Remove this chapter and its nested chapters?',
                W.QMessageBox.Yes | W.QMessageBox.Cancel, W.QMessageBox.Cancel) != W.QMessageBox.Yes:
            return
        parent = atom.getparent()
        parent.remove(atom)
        if parent.tag == 'EditionEntry' and parent.find('ChapterAtom') is None:
            self.root.remove(parent)
        self.refresh()

    def load(self):
        path, _ = W.QFileDialog.getOpenFileName(self, 'Replace chapters from XML', '', 'Matroska chapters (*.xml)')
        if not path:
            return
        try:
            with open(path, 'rb') as stream:
                root = parse_chapters(stream.read(MAX_XML + 1), imported=True)
            if not len(root):
                raise ValueError('No chapters to import.')
            self.root = root
            self.refresh()
        except (ValueError, OSError) as error:
            W.QMessageBox.warning(self, 'Cannot import chapters', str(error))

    def export(self):
        xml = self.checked()
        if not xml:
            return
        path, _ = W.QFileDialog.getSaveFileName(self, 'Export chapters', 'chapters.xml', 'XML (*.xml)')
        if path:
            out = QSaveFile(path)
            data = xml.encode('utf8')
            if not path.lower().endswith('.xml') or not out.open(QIODevice.WriteOnly) or out.write(data) != len(data) or not out.commit():
                W.QMessageBox.warning(self, 'Cannot export chapters', 'Choose a writable .xml file.')

    def accept(self):
        self.value = self.checked()
        if self.value is not None:
            super().accept()
