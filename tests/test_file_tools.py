import pytest
from PyQt5 import QtWidgets as W
from PyQt5.QtCore import Qt

import file_tools as tools
import tagmkv
from test_settings import app, tmdb, window
from test_multi_select import win, movies, run_lookup
from test_open_files import movie_dir


def test_preview(win):
    first, second = win.model.mediafiles[:2]
    assert all(error for _, _, error in tools.preview([first, second], 'duplicate', ''))
    assert tools.preview([first], '{title.__class__}', '')[0][2]
    assert tools.destination(first, tools.MOVIE).name == 'Alien (1979).mkv'
    first.set_tag('title', 'Hi/there')
    assert tools.destination(first, '{title}').name == 'Hi_there.mkv'
    assert tools.preview([first], '{title}', '')[0][2]
    first.metadata['tags'].update(show='Show', season=1, episode=2)
    assert tools.destination(first, tools.EPISODE).name == 'Show - S01E02 - Hi_there.mkv'


def test_rename_with_backup(window, media_file, tmp_path, monkeypatch):
    win = window()
    path = tmp_path / 'Alien (1979).mkv'
    path.write_bytes(b'original')
    file = media_file(path.name, str(tmp_path))
    win.model.append(file)
    win.open_complete()
    win.show_row(0, keep_selection=False)
    settings = tagmkv.app_settings().fileName()
    store = tagmkv.Backups(settings, file.file)
    store.create(file.version, 'uid', None, '<Tags/>')
    target = tmp_path / 'Alien.mkv'
    target.write_bytes(b'other')
    with pytest.raises(FileExistsError):
        tools.rename(file, target, settings, tagmkv.file_version)
    assert target.read_bytes() == b'other'
    assert tools.preview([file], '{title}', '')[0][2]
    target.unlink()

    def choose(dialog):
        dialog.movie.setText('{title}')
        dialog.accept()
        return dialog.result()

    monkeypatch.setattr(tools.Rename, 'exec_', choose)
    win.actionRename.trigger()
    assert file.file == str(target) and not path.exists()
    assert target.read_bytes() == b'original'
    assert file.version == tagmkv.file_version(target)
    assert not store.entries()
    backups = tagmkv.Backups(settings, target)
    assert backups.read(backups.entries()[0], file.version, 'uid') == ('<Tags/>', None)


def test_previous_library(window, movie_dir, mkvextract, tmdb):
    first = window()
    first.open_files([str(movie_dir)])
    tmdb.run()
    paths = [f.file for f in first.model.mediafiles]
    assert paths
    first.close()
    settings = tagmkv.app_settings()
    assert settings.value('library/folders', [], type=list) == [str(movie_dir)]
    assert tools.previous_files(settings, {paths[0]}) == paths[1:]
    second = window()
    second.reopen_library()
    tmdb.run()
    assert [f.file for f in second.model.mediafiles] == paths


def test_compare_missing_only(win, movies, monkeypatch):
    file = win.current_media_file()
    file.metadata['tags']['tmdb'] = 'movie/42'
    seen = []

    def choose(dialog):
        seen.extend(dialog.table.item(i, 3).text() for i in range(dialog.table.rowCount()))
        assert all(item.checkState() == Qt.Unchecked for item, keys in dialog.rows)
        next(b for b in dialog.findChildren(W.QPushButton) if b.text() == 'Select missing only').click()
        return W.QDialog.Accepted

    monkeypatch.setattr(tagmkv.ImportReview, 'exec_', choose)
    win.actionTMDBCompare.trigger()
    run_lookup(win)
    assert not movies.searches
    assert 'Missing' in seen and 'Different' in seen
    assert file.metadata['tags']['title'] == 'Alien'
    assert file.metadata['tags']['description'] == 'About it.'
    assert win.toolbar.widgetForAction(win.actionTMDBCompare).accessibleName()


def test_library_restore_is_opt_in(app):
    dialog = tagmkv.SettingsDialog()
    assert not dialog.restore_library.isChecked()
    dialog.restore_library.setChecked(True)
    dialog.save()
    reopened = tagmkv.SettingsDialog()
    assert reopened.restore_library.isChecked()
