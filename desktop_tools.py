"""Native desktop actions, keyboard preferences and local backup review."""
from difflib import unified_diff
from pathlib import Path
import re

from lxml import etree as ET
import requests
from PyQt5 import QtCore, QtGui, QtWidgets as W
from PyQt5.QtCore import Qt, QUrl
from PyQt5.QtGui import QDesktopServices, QKeySequence, QPixmap

from artwork import Cover, ROLES, image_format

APP_ID = 'io.github.centove.tagmkv'
HOME = 'https://github.com/centove/tagmkv'
ROOT = Path(__file__).resolve().parent
VERSION = (ROOT / 'VERSION').read_text(encoding='ascii').strip() if (ROOT / 'VERSION').exists() else '0.0.0'
LABEL = VERSION if VERSION != '0.0.0' else 'Development build'
ICON = str(ROOT / 'packaging' / ('256.png' if (ROOT / 'packaging/256.png').exists() else 'tagmkv.svg'))


def latest_release(progress_callback=None):
    response = requests.get('https://api.github.com/repos/centove/tagmkv/releases/latest',
                            timeout=(4, 10), allow_redirects=False)
    if response.status_code == 404:
        return None
    response.raise_for_status()
    tag = response.json().get('tag_name', '')
    if not re.fullmatch(r'v[0-9]+\.[0-9]+\.[0-9]+', tag):
        raise ValueError('Invalid release version.')
    return tag[1:]


def newer(version):
    return tuple(map(int, version.split('.'))) > tuple(map(int, VERSION.split('.')))


def about(parent):
    box = W.QMessageBox(parent)
    box.setWindowTitle('About tagmkv')
    box.setIconPixmap(parent.windowIcon().pixmap(96, 96))
    box.setTextFormat(Qt.RichText)
    box.setText(f'<h2>tagmkv</h2><p>{LABEL}</p><p>Matroska metadata and artwork editor</p>'
                f'<p>GNU GPL version 3 · <a href="{HOME}">Project website</a></p>')
    box.setTextInteractionFlags(Qt.TextBrowserInteraction)
    box.exec_()
    box.deleteLater()


def show_release(parent, version):
    if not version:
        W.QMessageBox.information(parent, 'Updates', 'No published releases are available.')
    elif newer(version):
        if W.QMessageBox.question(parent, 'Update available',
                                  f'tagmkv {version} is available. Open the release page?',
                                  W.QMessageBox.Yes | W.QMessageBox.No) == W.QMessageBox.Yes:
            QDesktopServices.openUrl(QUrl(f'{HOME}/releases/tag/v{version}'))
    else:
        W.QMessageBox.information(parent, 'Updates', 'You have the latest version.')


def bind_shortcuts(window, settings):
    actions = {a for menu in (window.menuFile, window.menuEdit, window.menuView, window.menuHelp)
               for a in menu.actions() if not a.isSeparator()}
    defaults = {}
    for name, action in vars(window).items():
        if name.startswith('action') and isinstance(action, W.QAction) and action in actions:
            defaults[name] = action.shortcuts()
            key = 'shortcuts/' + name
            if settings.contains(key):
                sequence = QKeySequence.fromString(settings.value(key, '', type=str), QKeySequence.PortableText)
                action.setShortcuts([] if sequence.isEmpty() else [sequence])
    return defaults


class Shortcuts(W.QDialog):
    def __init__(self, parent, settings):
        super().__init__(parent)
        self.setWindowTitle('Keyboard shortcuts')
        self.resize(580, 540)
        self.settings = settings
        self.editors = {}
        layout = W.QVBoxLayout(self)
        layout.addWidget(W.QLabel('Select an action and press a key combination. Clear removes its shortcut.'))
        table = W.QTableWidget(len(parent.default_keys), 3)
        table.setHorizontalHeaderLabels(['Action', 'Shortcut', ''])
        table.horizontalHeader().setSectionResizeMode(0, W.QHeaderView.Stretch)
        table.setColumnWidth(1, 180)
        table.setEditTriggers(W.QAbstractItemView.NoEditTriggers)
        for row, name in enumerate(parent.default_keys):
            action = getattr(parent, name)
            table.setItem(row, 0, W.QTableWidgetItem(action.text().replace('&', '')))
            editor = W.QKeySequenceEdit(action.shortcut())
            self.editors[name] = editor
            table.setCellWidget(row, 1, editor)
            clear = W.QPushButton('Clear')
            clear.clicked.connect(editor.clear)
            table.setCellWidget(row, 2, clear)
        layout.addWidget(table)
        buttons = W.QDialogButtonBox(W.QDialogButtonBox.Cancel | W.QDialogButtonBox.Ok |
                                     W.QDialogButtonBox.RestoreDefaults)
        buttons.button(W.QDialogButtonBox.RestoreDefaults).clicked.connect(self.reset)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

    def reset(self):
        for name, editor in self.editors.items():
            editor.setKeySequence((self.parent().default_keys[name] or [QKeySequence()])[0])

    def accept(self):
        assigned = []
        changes = {}
        for name, editor in self.editors.items():
            key = editor.keySequence()
            defaults = self.parent().default_keys[name]
            original = key == (defaults or [QKeySequence()])[0]
            keys = defaults if original else ([] if key.isEmpty() else [key])
            for sequence in keys:
                for other, owner in assigned:
                    if sequence.matches(other) or other.matches(sequence):
                        first = getattr(self.parent(), owner).text().replace('&', '')
                        second = getattr(self.parent(), name).text().replace('&', '')
                        W.QMessageBox.warning(self, 'Shortcut conflict', f'{first} and {second} have conflicting shortcuts.')
                        return
                assigned.append((sequence, name))
            changes[name] = keys, original
        for name, (keys, original) in changes.items():
            getattr(self.parent(), name).setShortcuts(keys)
            if original:
                self.settings.remove('shortcuts/' + name)
            else:
                self.settings.setValue('shortcuts/' + name, self.editors[name].keySequence().toString(QKeySequence.PortableText))
        self.settings.sync()
        super().accept()


def formatted(root):
    # Drop indentation from the display copy while keeping metadata whitespace intact.
    for node in root.iter():
        if len(node) and not (node.text or '').strip():
            node.text = None
        node.tail = None
    return ET.tostring(root, encoding='unicode', pretty_print=True)


class BackupsDialog(W.QDialog):
    def __init__(self, parent, file, store, uid, title, parse):
        super().__init__(parent)
        self.setWindowTitle('Backup manager — ' + file.metadata['file_name'])
        self.resize(850, 550)
        self.file, self.store, self.uid, self.parse = file, store, uid, parse
        self.current = f'Segment title: {title or ""}\n' + formatted(ET.fromstring(ET.tostring(file.source_xml)))
        self.path = None
        layout = W.QVBoxLayout(self)
        self.entries = W.QComboBox()
        for entry in store.entries():
            self.entries.addItem(entry.stem, entry)
        layout.addWidget(self.entries)
        tabs = W.QTabWidget()
        self.preview, self.diff = W.QPlainTextEdit(), W.QPlainTextEdit()
        for name, widget in [('Backup', self.preview), ('Changes from disk', self.diff)]:
            widget.setReadOnly(True)
            tabs.addTab(widget, name)
        self.images = W.QListWidget()
        self.images.setIconSize(QtCore.QSize(120, 120))
        tabs.addTab(self.images, 'Backed-up artwork')
        layout.addWidget(tabs)
        layout.addWidget(W.QLabel('Save or revert pending edits before restoring.' if file.changes else
                                  'Restoring creates a backup of the current disk metadata first.'))
        buttons = W.QDialogButtonBox(W.QDialogButtonBox.Close)
        self.remove = buttons.addButton('Delete backup…', W.QDialogButtonBox.ActionRole)
        self.remove.clicked.connect(self.delete)
        self.restore = buttons.addButton('Restore…', W.QDialogButtonBox.AcceptRole)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)
        self.entries.currentIndexChanged.connect(self.refresh)
        self.refresh()

    def refresh(self):
        self.path = self.entries.currentData()
        self.restore.setEnabled(False)
        self.remove.setEnabled(bool(self.path))
        self.images.clear()
        self.diff.clear()
        if not self.path:
            self.preview.setPlainText('No backups for this file.')
            return
        try:
            record = self.store.read(self.path, self.file.version, self.uid, full=True)
            root = self.parse(record['xml'])
            text = f"Segment title: {record['title'] or ''}\n" + formatted(root)
            sections = []
            if 'tracks' in record:
                sections.append('Tracks\n' + '\n'.join(str(track) for track in record['tracks']))
            if 'chapters' in record:
                sections.append('Chapters\n' + (record['chapters'] or '(none)'))
            self.preview.setPlainText('\n'.join([text, *sections]))
            diff = unified_diff(self.current.splitlines(True), text.splitlines(True), 'Disk', 'Backup')
            self.diff.setPlainText((''.join(diff) or 'Identical global tags and segment title.') +
                                   ('\nSee Backup for saved tracks or chapters.' if sections else ''))
            for role, label in ROLES.items():
                if role in record:
                    cover = Cover.from_record(record[role], role)
                    item = W.QListWidgetItem(label + (' · ' + cover.name if cover else ' · absent'))
                    if cover:
                        item.setIcon(QtGui.QIcon(QPixmap.fromImage(image_format(cover.data)[1])))
                    self.images.addItem(item)
            if not self.images.count():
                self.images.addItem('Metadata only. Artwork will stay unchanged.')
            self.restore.setEnabled(not self.file.changes)
        except (ValueError, OSError, ET.LxmlError) as error:
            self.preview.setPlainText(str(error))

    def delete(self):
        if self.path and W.QMessageBox.question(self, 'Delete backup', f'Permanently delete {self.path.stem}?',
                                                W.QMessageBox.Yes | W.QMessageBox.Cancel,
                                                W.QMessageBox.Cancel) == W.QMessageBox.Yes:
            try:
                self.path.unlink()
            except OSError as error:
                W.QMessageBox.warning(self, 'Cannot delete backup', str(error))
                return
            self.entries.removeItem(self.entries.currentIndex())
