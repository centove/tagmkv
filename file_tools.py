"""Same-directory renaming and saved library paths."""
from collections import Counter
import json
import logging
import os
from pathlib import Path
import re
from string import Formatter

from PyQt5 import QtWidgets as W

from metadata_backup import Backups


MOVIE = '{title} ({year})'
EPISODE = '{show} - S{season:02}E{episode:02} - {title}'


def destination(file, template):
    tags = file.metadata['tags']
    path = Path(file.file)
    year = str(tags.get('date_released') or file.metadata.get('filename_year') or '')[:4]
    values = dict(title=tags.get('title'), show=tags.get('show'), year=year,
                  season=tags.get('season'), episode=tags.get('episode'), original=path.stem)
    pieces = []
    for literal, key, spec, conversion in Formatter().parse(template):
        pieces.append(literal)
        if key is None:
            continue
        if key not in values or conversion or (spec and (key not in ('season', 'episode')
                                                         or not re.fullmatch(r'0[1-9]d?', spec))):
            raise ValueError('Unknown field or invalid format.')
        if values[key] is None or not str(values[key]).strip():
            raise ValueError('Missing ' + key)
        value = format(int(values[key]), spec) if spec else str(values[key])
        pieces.append(value)
    stem = re.sub(r'[<>:"/\\|?*\x00-\x1f]', '_', ''.join(pieces)).strip().rstrip(' .')
    if not stem or re.match(r'(?i)^(con|prn|aux|nul|com[1-9]|lpt[1-9])(?:\.|$)', stem):
        raise ValueError('Invalid filename.')
    name = stem + path.suffix
    if len(os.fsencode(name)) > 255:
        raise ValueError('Filename too long.')
    return path.with_name(name)


def preview(files, movie, episode):
    rows = []
    for file in files:
        try:
            target = destination(file, episode if file.is_tvshow() else movie)
            if file.read_error or file.changes:
                raise ValueError('Resolve read errors and save edits first.')
            if Path(file.file).is_symlink():
                raise ValueError('Symbolic link.')
            if str(target) != file.file and os.path.lexists(target):
                raise ValueError('Destination exists.')
            rows.append((file, target, ''))
        except (ValueError, OSError) as error:
            rows.append((file, None, str(error)))
    counts = Counter(str(target).casefold() for _, target, _ in rows if target)
    return [(file, target, 'Duplicate destination.' if target and counts[str(target).casefold()] > 1 else error)
            for file, target, error in rows]


def rename(file, target, settings_path, version):
    """Reserve the destination without overwriting another file, including a racing writer."""
    source = Path(file.file)
    if (target.parent != source.parent or target.suffix != source.suffix or source.is_symlink()
            or not source.is_file() or file.changes or file.read_error or version(source) != file.version):
        raise ValueError('File changed or unsafe destination. Reopen before renaming.')
    if os.path.lexists(target):
        raise FileExistsError(target)
    old = Backups(settings_path, source)
    new = Backups(settings_path, target)
    copied = []
    try:
        for path in old.entries():
            data = json.loads(path.read_text(encoding='utf8'))
            if not isinstance(data, dict):
                raise ValueError('Invalid backup file: ' + path.name)
            if data.get('filename') != old.filename or data.get('identity') != list(file.version[:2]):
                continue
            new.directory.mkdir(mode=0o700, parents=True, exist_ok=True)
            data['filename'] = new.filename
            dest = new.directory / path.name
            with dest.open('x', encoding='utf8') as stream:
                copied.append((path, dest))
                json.dump(data, stream)
                stream.flush()
                os.fsync(stream.fileno())
        if version(source) != file.version:
            raise ValueError('File changed while preparing to rename.')
        if os.name == 'nt':
            os.rename(source, target)  # Windows refuses existing targets.
        else:
            os.link(source, target, follow_symlinks=False)
            try:
                if not os.path.samefile(source, target) or version(target)[:4] != file.version[:4]:
                    raise ValueError('File changed during rename.')
                source.unlink()
            except Exception:
                if source.exists() and os.path.samefile(source, target):
                    target.unlink()
                    file.version = version(source)
                raise
    except Exception:
        for _, dest in copied:
            dest.unlink(missing_ok=True)
        raise
    file.file = str(target)
    file.metadata.update(file_name=target.name, file_path=str(target.parent))
    file.version = version(target)
    for path, _ in copied:
        try:
            path.unlink(missing_ok=True)
        except OSError:
            logging.getLogger(__name__).warning('Could not remove old backup %s', path, exc_info=True)


class Rename(W.QDialog):
    def __init__(self, parent, files, settings):
        super().__init__(parent)
        self.setWindowTitle('Rename selected files')
        self.resize(850, 460)
        self.files = files
        self.settings = settings
        layout = W.QVBoxLayout(self)
        form = W.QFormLayout()
        self.movie = W.QLineEdit(settings.value('rename/movie', MOVIE, type=str))
        self.episode = W.QLineEdit(settings.value('rename/episode', EPISODE, type=str))
        form.addRow('&Movies', self.movie)
        form.addRow('&Episodes', self.episode)
        layout.addLayout(form)
        layout.addWidget(W.QLabel('Fields include {title}, {year}, {show}, {season:02}, {episode:02}, {original}. Extensions stay unchanged.'))
        self.table = W.QTableWidget(len(files), 3)
        self.table.setHorizontalHeaderLabels(['Current name', 'New name', 'Status'])
        self.table.horizontalHeader().setSectionResizeMode(W.QHeaderView.Stretch)
        self.table.setEditTriggers(W.QAbstractItemView.NoEditTriggers)
        layout.addWidget(self.table)
        layout.addWidget(W.QLabel('Rename changes files on disk immediately. It cannot be undone with Undo.'))
        buttons = W.QDialogButtonBox(W.QDialogButtonBox.Cancel)
        self.apply = buttons.addButton('Rename files', W.QDialogButtonBox.AcceptRole)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)
        for field in (self.movie, self.episode):
            field.textChanged.connect(self.update_preview)
        self.update_preview()

    def update_preview(self):
        self.plan = []
        valid = True
        for row, (file, path, error) in enumerate(preview(self.files, self.movie.text(), self.episode.text())):
            changed = path and str(path) != file.file
            if error:
                valid = False
            elif changed:
                self.plan.append((file, path))
            for col, text in enumerate((Path(file.file).name, path.name if path else '',
                                        error or ('Ready' if changed else 'Unchanged'))):
                item = W.QTableWidgetItem(text)
                item.setToolTip(file.file if not col else text)
                self.table.setItem(row, col, item)
        self.apply.setEnabled(valid and bool(self.plan))

    def accept(self):
        self.update_preview()
        if self.apply.isEnabled():
            self.settings.setValue('rename/movie', self.movie.text())
            self.settings.setValue('rename/episode', self.episode.text())
            self.settings.sync()
            super().accept()


def remember_folders(settings, paths):
    folders = settings.value('library/folders', [], type=list)
    for path in paths:
        if os.path.isdir(path):
            folder = os.path.abspath(path)
            folders = [folder] + [item for item in folders if item != folder]
    settings.setValue('library/folders', folders[:12])


def previous_files(settings, recovered):
    return [path for path in settings.value('library/files', [], type=list)
            if isinstance(path, str) and path not in recovered and os.path.isabs(path)]
