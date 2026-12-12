"""Atomic per-file edit journals. Only a stopped instance's drafts can be recovered."""
import json
import logging
import os
from pathlib import Path
import tempfile
import uuid

from PyQt5 import QtCore, QtWidgets as W

import exchange
import container_tools
from artwork import Cover, ROLES


def write_record(path, file):
    tags = file.metadata['tags']
    edits = {key: tags.get(key) for key in file.changed_fields()}
    for key in edits.keys() & ROLES.keys():
        if edits[key]:
            edits[key] = edits[key].record()
    record = dict(path=os.path.abspath(file.file), version=file.version, edits=edits)
    with tempfile.NamedTemporaryFile(dir=path.parent, delete=False) as stream:
        temp = Path(stream.name)
    try:
        with temp.open('w', encoding='utf8') as stream:
            json.dump(record, stream, ensure_ascii=False)
            stream.flush()
            os.fsync(stream.fileno())
        os.replace(temp, path)
    finally:
        temp.unlink(missing_ok=True)


def restore(record, factory, version, crew_names):
    path = record['path']
    if not record['version'] or list(version(path) or ()) != record['version']:
        raise ValueError('Missing file or changed on disk.')
    file = factory(path)
    if file.read_error or list(file.version or ()) != record['version']:
        raise ValueError('Cannot verify the original tags.')
    edits = record['edits']
    if not isinstance(edits, dict) or not edits:
        raise ValueError('Expected pending edits.')
    tags = file.metadata['tags'].copy()
    for key, value in edits.items():
        if key in ROLES:
            file.load_cover(key)
            if value is not None:
                # A freshly staged attachment has no on-disk UID yet.
                value = Cover.from_record(value, key, draft=True)
        elif key in container_tools.FIELDS:
            file.load_container(key)
            if key == 'tracks':
                container_tools.track_args(file.saved_tags[key], value)
            elif isinstance(value, str):
                container_tools.parse_chapters(value)
            else:
                raise ValueError('Invalid chapter draft.')
        elif key in exchange.STRUCTURED:
            exchange.proposed_tags(file, {key: value}, crew_names)
        elif key == 'translations':
            if not isinstance(value, dict) or not all(isinstance(v, str) for v in value.values()):
                raise ValueError('Invalid translations.')
        elif key in ('media_type', 'season', 'episode', 'tmdb_id'):
            if not isinstance(value, (str, int)) or (key != 'tmdb_id' and not str(value).isdecimal()):
                raise ValueError('Invalid number.')
        elif key not in exchange.TEXT + ('genre', 'show', 'summary') or not isinstance(value, str):
            raise ValueError('Invalid edit.')
        tags[key] = value
    file.apply_edit(tags)
    file.GenerateXML(for_save=True)
    if file.version != version(path):
        raise ValueError('File changed during recovery.')
    return file


def acquire(directory):
    lock = QtCore.QLockFile(str(directory / 'active.lock'))
    lock.setStaleLockTime(0)
    return lock if lock.tryLock(0) else None


class Journal(QtCore.QObject):
    def __init__(self, parent, settings_path):
        super().__init__(parent)
        self.root = Path(settings_path).parent / 'sessions'
        self.directory = None
        self.lock = None
        self.paths = {}
        self.pending = set()
        self.timer = QtCore.QTimer(self)
        self.timer.setSingleShot(True)
        self.timer.timeout.connect(self.flush)
        parent.model.dataChanged.connect(self.changed)

    def changed(self, first, last):
        for file in self.parent().model.mediafiles[first.row():last.row() + 1]:
            if file.changes and not file.read_error:
                self.pending.add(file)
            else:
                self.forget(file)
        if self.pending and not self.timer.isActive():
            self.timer.start(750)

    def warn(self, error):
        logging.getLogger('tagmkv').warning('Recovery journal: %s', error)
        self.parent().statusbar.showMessage(f'Cannot update recovery journal. {error}', 10000)

    def forget(self, file):
        self.pending.discard(file)
        path = self.paths.pop(file, None)
        if path:
            try:
                path.unlink(missing_ok=True)
            except OSError as error:
                self.warn(error)

    def store(self, file):
        if not self.lock:
            self.root.mkdir(parents=True, mode=0o700, exist_ok=True)
            self.directory = Path(tempfile.mkdtemp(prefix='session-', dir=self.root))
            self.lock = acquire(self.directory)
            if not self.lock:
                raise OSError('Cannot lock session.')
        path = self.paths.setdefault(file, self.directory / (uuid.uuid4().hex + '.json'))
        write_record(path, file)

    def flush(self):
        for file in list(self.pending):
            try:
                self.store(file)
                self.pending.discard(file)
            except (OSError, TypeError, ValueError) as error:
                self.warn(error)

    def close(self):
        self.timer.stop()
        self.pending.clear()
        for file in list(self.paths):
            self.forget(file)
        if self.lock:
            self.lock.unlock()
            self.lock = None
            try:
                self.directory.rmdir()
            except OSError as error:
                self.warn(error)

    def recover(self, factory, version, crew_names):
        window = self.parent()
        opened = set()
        try:
            directories = sorted(self.root.glob('session-*'))
        except OSError as error:
            self.warn(error)
            return opened
        for directory in directories:
            if directory.is_symlink() or not directory.is_dir():
                continue
            lock = acquire(directory)
            if not lock:
                continue
            try:
                for path in directory.glob('*.json'):
                    try:
                        record = json.loads(path.read_text(encoding='utf8'))
                        name = record['path']
                        if not isinstance(name, str) or not os.path.isabs(name):
                            raise ValueError('Invalid recovery path.')
                        choice = W.QMessageBox.question(
                            window, 'Recover unsaved edits',
                            f'Recover pending edits for {name}?\nCancel keeps this draft for next time.',
                            W.QMessageBox.Yes | W.QMessageBox.Discard | W.QMessageBox.Cancel, W.QMessageBox.Yes)
                        if choice == W.QMessageBox.Discard:
                            path.unlink()
                        elif choice == W.QMessageBox.Yes:
                            if name in opened:
                                raise ValueError('Another draft for this file is open.')
                            file = restore(record, factory, version, crew_names)
                            self.store(file)
                            window.model.append(file)
                            opened.add(name)
                            path.unlink()
                    except (OSError, ValueError, KeyError, TypeError, AttributeError, RecursionError, OverflowError) as error:
                        W.QMessageBox.warning(window, 'Draft retained', f'{path}\n{error}')
            except OSError as error:
                self.warn(error)
            finally:
                lock.unlock()
            try:
                if not any(directory.iterdir()):
                    directory.rmdir()
            except OSError as error:
                self.warn(error)
        if opened:
            window.open_complete()
        return opened
