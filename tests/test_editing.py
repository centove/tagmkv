"""Recovery, review, history and the save worker."""
import threading

import pytest
from PyQt5.QtCore import Qt, QTimer
from PyQt5.QtTest import QTest
from PyQt5.QtWidgets import QDialog, QMessageBox

import tagmkv
from editing_dialogs import ImportReview, SaveBatch, SaveProgress
from metadata_backup import Backups
from test_settings import app, tmdb, window  # noqa: F401
from test_multi_select import win, select, movies, result, message_boxes  # noqa: F401


def test_backup_retention_and_identity(tmp_path):
    store = Backups(tmp_path / 'settings.ini', tmp_path / 'film.mkv')
    for n in range(12):
        store.create((4, 5), 'uid', str(n), '<Tags/>')
    entries = store.entries()
    assert len(entries) == 10
    assert store.read(entries[0], (4, 5), 'uid') == ('<Tags/>', '11')
    with pytest.raises(ValueError):
        store.read(entries[0], (4, 5), 'different')
    with pytest.raises(ValueError):
        store.read(entries[0], (4, 6), 'uid')


def test_backup_failure_prevents_write(win, monkeypatch, message_boxes):
    file = win.current_media_file()
    file.set_tag('DESCRIPTION', 'New')

    def fail(*args):
        raise OSError('backups unavailable')

    monkeypatch.setattr(Backups, 'create', fail)
    monkeypatch.setattr(win, 'run_mkvpropedit', lambda *a: pytest.fail('unexpected write'))
    assert win.save_file() == 0
    assert file.changes and 'backups unavailable' in message_boxes[0]


def test_save_then_restore_and_restore_again(win, monkeypatch, mkvextract, message_boxes):
    file = win.current_media_file()
    state = {'title': 'Segment'}
    monkeypatch.setattr(tagmkv, 'segment_info', lambda *a: ('uid', state['title']))

    def write(media, args):
        path = args[1].removeprefix('global:')
        if path:
            with open(path, 'rb') as stream:
                mkvextract.xml = stream.read()
        else:
            mkvextract.xml = b''
        state['title'] = args[-1].removeprefix('title=')
        return True, ''

    monkeypatch.setattr(win, 'run_mkvpropedit', write)
    file.set_tag('TITLE', 'Updated')
    assert win.save_file() == 1 and state['title'] == 'Updated'
    monkeypatch.setattr(tagmkv.QtWidgets.QInputDialog, 'getItem', lambda *a: (a[3][0], True))
    monkeypatch.setattr(QMessageBox, 'question', lambda *a: QMessageBox.Yes)
    win.restore_backup()
    assert state['title'] == 'Segment' and file.metadata['tags']['title'] == 'Alien'
    assert not file.changes and not file.undo_stack
    win.restore_backup()
    assert state['title'] == 'Updated' and file.metadata['tags']['title'] == 'Updated'
    assert not message_boxes


def test_worker_stops_between_files_and_gui_stays_responsive(win):
    started = threading.Event()
    resume = threading.Event()
    gui = threading.get_ident()
    calls = []

    def save(file):
        calls.append(threading.get_ident())
        started.set()
        return resume.wait(3), ''

    batch = SaveBatch(win.model.mediafiles, save)
    dialog = SaveProgress(win, batch, 'Saving')

    def cancel():
        if not started.is_set():
            QTimer.singleShot(5, cancel)
            return
        dialog.cancel.click()
        resume.set()

    QTimer.singleShot(0, cancel)
    assert dialog.run() == [(True, '')]
    assert len(calls) == 1 and calls[0] != gui


def test_selective_review_protects_pending_and_empty_fields(win):
    file = win.current_media_file()
    file.set_tag('TITLE', 'Manual')
    proposed = dict(file.metadata['tags'], title='New', description='Text',
                    genres=['Drama'], genre='Drama', tmdb='movie/7', tmdb_id=7)
    dialog = ImportReview(win, file, proposed, True)
    assert dialog.table.item(0, 1).text() == 'Manual'
    assert dialog.table.item(0, 2).text() == 'New'
    selected = dialog.selected_tags()
    assert selected['title'] == 'Manual'
    assert selected['genres'] == ['Drama'] and selected['genre'] == 'Drama'
    assert selected['tmdb'] == 'movie/7' and selected['tmdb_id'] == 7
    assert 'description' not in file.metadata['tags']
    file.apply_edit(selected)
    file.snapshot()
    blank = ImportReview(win, file, dict(selected, description=''), False)
    assert blank.selected_tags()['description'] == 'Text'


def test_cancelled_review_is_atomic(win, movies, monkeypatch):
    file = win.current_media_file()
    movies.results['Alien'] = [result(1, 'Alien')]
    monkeypatch.setattr(ImportReview, 'exec_', lambda self: QDialog.Rejected)
    assert win.lookup_file(file) == 'cancel'
    assert not file.changes and not file.undo_stack


def test_import_is_one_undo_step_and_new_edit_clears_redo(win, movies):
    file = win.current_media_file()
    movies.results['Alien'] = [result(1, 'Alien')]
    assert win.lookup_file(file) == 'filled'
    win.actionUndo.trigger()
    assert file.metadata['tags'] == file.saved_tags and not file.changes
    win.actionRedo.trigger()
    assert file.metadata['tags']['title'] == 'Movie 1' and file.changes
    win.actionUndo.trigger()
    win.media_file_edit_tag('TITLE', 'Manual')
    assert not win.actionRedo.isEnabled()


def test_keyboard_history_stays_with_file(win):
    file = win.current_media_file()
    win.show()
    win.media_file_title.setFocus()
    win.media_file_title.selectAll()
    QTest.keyClicks(win.media_file_title, 'X')
    assert file.changes
    QTest.keyClick(win.media_file_title, Qt.Key_Z, Qt.ControlModifier)
    assert not file.changes and win.media_file_title.text() == 'Alien'
    select(win, 1)
    assert not win.actionRedo.isEnabled()
    select(win, 0)
    win.actionRedo.trigger()
    assert file.changes and win.media_file_title.text() == 'X'
