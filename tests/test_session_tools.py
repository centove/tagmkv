"""End-to-end coverage of reviews, templates, language tags and recovery."""
import json
import shutil
import subprocess

import pytest
from PyQt5.QtCore import Qt
from PyQt5 import QtWidgets as W

import review_tools
import session_recovery
import tagmkv
import translations
from test_settings import app, tmdb, window  # noqa: F401
from test_multi_select import win, select  # noqa: F401
from test_library import make_cover


def test_preferences_retention(app, tmp_path):
    tagmkv.write_default_settings()
    dialog = tagmkv.SettingsDialog()
    assert dialog.backup_count.value() == 10
    assert tagmkv.app_settings().value('backups/keep') == '10'
    dialog.backup_count.setValue(2)
    dialog.save()
    assert tagmkv.SettingsDialog().backup_count.value() == 2
    store = tagmkv.Backups(tagmkv.app_settings().fileName(), tmp_path / 'movie', tagmkv.backup_limit())
    for i in range(4):
        store.create((1, 2), 'uid', str(i), '<Tags/>')
    assert [store.read(path, (1, 2), 'uid')[1] for path in store.entries()] == ['3', '2']
    for bad in ('0', '-2', 'abc'):
        tagmkv.set_setting('backups/keep', bad)
        assert tagmkv.backup_limit() == 10


def test_compare_and_series(win, media_file):
    file = win.current_media_file()
    file.set_tag('title', 'Pending')
    assert list(review_tools.differences(win.model.mediafiles)) == [(file.file, 'Title', 'Alien', 'Pending')]
    files = [media_file(f'Show.S{s}E{e}.mkv') for s, e in [(0, 1), (1, 1), (1, 4), (1, 4), (2, 2)]]
    rows = list(review_tools.seasons(files))
    assert [row[3] for row in rows] == ['—', '2–3', '1']
    assert rows[1][-1].startswith('E4')
    file.revert()
    assert not list(review_tools.differences([file]))


def test_transfer_and_template(win, monkeypatch):
    source, target, other = win.model.mediafiles[:3]
    source.set_genres(['Horror'])
    source.set_tag('description', 'Original')
    target.set_tag('description', 'Manual')
    settings = tagmkv.app_settings()
    dialog = review_tools.Transfer(win, [target], source, settings, tagmkv.CREW_TAGS)
    for i in range(dialog.fields.count()):
        item = dialog.fields.item(i)
        if item.data(Qt.UserRole) in ('description', 'genres'):
            item.setCheckState(Qt.Checked)
    dialog.accept()
    [(dest, proposed)] = dialog.updates
    assert dest is target and proposed['genre'] == 'Horror' and proposed['description'] == 'Manual'
    monkeypatch.setattr(W.QInputDialog, 'getText', lambda *args: ('Shared', True))
    dialog.save_template()
    select(win, 1, 2)

    def apply(saved):
        saved.source.setCurrentIndex(saved.start)
        assert saved.fields.count() == 2
        for i in range(2):
            saved.fields.item(i).setCheckState(Qt.Checked)
        saved.accept()
        return saved.result()

    monkeypatch.setattr(review_tools.Transfer, 'exec_', apply)
    win.actionTransfer.trigger()
    assert other.metadata['tags']['description'] == 'Original'
    assert target.metadata['tags']['description'] == 'Manual'
    assert other.metadata['tags']['genre'] == target.metadata['tags']['genre'] == 'Horror'
    assert other.move_history() and not other.changes


def test_recover_only_stopped_instance(win, window, monkeypatch):
    first = win.current_media_file()
    win.apply_fields([first], dict(title='Recover me', translations={'fr TITLE': 'Autre'}))
    win.journal.flush()
    path = win.journal.paths[first]
    second = window()
    monkeypatch.setattr(W.QMessageBox, 'question', lambda *args: W.QMessageBox.Yes)
    args = tagmkv.MediaFile, tagmkv.file_version, tagmkv.CREW_TAGS
    assert not second.journal.recover(*args)
    win.journal.lock.unlock()
    assert second.journal.recover(*args) == {first.file}
    recovered = second.current_media_file()
    assert recovered.changes and recovered.metadata['tags']['title'] == 'Recover me'
    assert not path.exists()
    draft = second.journal.paths[recovered]
    assert draft.exists()
    second.actionUndo.trigger()
    assert not recovered.changes and not draft.exists()


def test_stale_recovery_and_cleanup(win, tmp_path):
    file = win.current_media_file()
    win.apply_fields([file], {'title': 'Changed'})
    win.journal.flush()
    path = win.journal.paths[file]
    with pytest.raises(ValueError, match='changed'):
        session_recovery.restore(dict(path=file.file, version=[1]), tagmkv.MediaFile,
                                 tagmkv.file_version, tagmkv.CREW_TAGS)
    file.revert()
    win.media_file_changed(file)
    assert not path.exists()


@pytest.mark.skipif(not all(shutil.which(tool) for tool in ['ffmpeg', 'mkvmerge', 'mkvextract', 'mkvpropedit']),
                    reason='requires ffmpeg and MKVToolNix')
def test_real_language_journal_save_and_remove(window, tmp_path):
    win = window()
    tagmkv.set_setting('backups/keep', '1')
    path = tmp_path / 'movie.mkv'
    subprocess.run(['ffmpeg', '-loglevel', 'error', '-f', 'lavfi', '-i', 'color=s=64x64',
                    '-frames:v', '1', str(path)], check=True)
    file = tagmkv.MediaFile(str(path))
    win.model.append(file)
    file.load_cover()
    editor = translations.Editor(win, file)
    editor.language.setCurrentIndex(editor.language.findData('fr'))
    editor.inputs['TITLE'].setText('Le film')
    editor.inputs['DESCRIPTION'].setPlainText('Une histoire')
    editor.language.setCurrentIndex(editor.language.findData('ja'))
    editor.inputs['TITLE'].setText('映画')
    editor.accept()
    cover = make_cover(tmp_path, 'png')
    win.apply_fields([file], dict(title='Primary', translations=editor.values, cover=cover))
    win.journal.flush()
    data = json.loads(win.journal.paths[file].read_text())
    recovered = session_recovery.restore(data, tagmkv.MediaFile, tagmkv.file_version, tagmkv.CREW_TAGS)
    assert recovered.metadata['tags']['cover'] == cover
    ok, message = win.write_tags_quietly(recovered)
    assert ok, message
    reopened = tagmkv.MediaFile(str(path))
    assert reopened.metadata['tags']['title'] == 'Primary'
    assert reopened.metadata['tags']['translations'] == editor.values
    assert not reopened.metadata['tags'].get('description')
    reopened.set_tag('translations', {'fr TITLE': 'Modifié'})
    ok, message = win.write_tags_quietly(reopened)
    assert ok, message
    assert tagmkv.MediaFile(str(path)).metadata['tags']['translations'] == {'fr TITLE': 'Modifié'}
    store = tagmkv.Backups(tagmkv.app_settings().fileName(), path)
    assert len(store.entries()) == 1
    ok, message = win.write_tags_quietly(reopened, store.entries()[0])
    assert ok, message
    assert len(store.entries()) == 1
    assert tagmkv.MediaFile(str(path)).metadata['tags']['translations'] == editor.values
