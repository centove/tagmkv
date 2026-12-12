from pathlib import Path

import pytest
from PyQt5 import QtCore, QtGui, QtWidgets as W
from PyQt5.QtTest import QTest

import artwork
import desktop_tools
import library_tools
import tagmkv
import tmdb_tools
from test_settings import app, tmdb, window  # noqa: F401
from test_multi_select import win, select  # noqa: F401
from test_library import make_cover


def test_help_menu_and_update_notice(win, monkeypatch):
    assert win.menubar.actions()[-1].menu() is win.menuHelp
    assert win.actionAbout in win.menuHelp.actions()
    assert not win.windowIcon().pixmap(64).isNull()
    seen = []
    monkeypatch.setattr(desktop_tools, 'about', lambda parent: seen.append(parent))
    win.actionAbout.trigger()
    assert seen == [win]
    monkeypatch.setattr(desktop_tools, 'VERSION', '1.9.0')
    assert desktop_tools.newer('1.10.0')
    assert not desktop_tools.newer('1.9.0')
    monkeypatch.setattr(desktop_tools, 'show_release', lambda parent, version: seen.append(version))
    win.update_silent = True
    win.update_result('1.0.0')
    win.update_result('2.0.0')
    assert seen == [win, '2.0.0']


def test_shortcuts_conflicts_and_reload(window, monkeypatch):
    win = window()
    settings = tagmkv.app_settings()
    editor = desktop_tools.Shortcuts(win, settings)
    warnings = []
    monkeypatch.setattr(W.QMessageBox, 'warning', lambda *args: warnings.append(args[2]))
    editor.editors['actionSaveFile'].setKeySequence(QtGui.QKeySequence('Ctrl+O'))
    editor.accept()
    assert warnings and win.actionSaveFile.shortcut().toString() == 'Ctrl+S'
    editor.editors['actionSaveFile'].setKeySequence(QtGui.QKeySequence('Ctrl+Alt+S'))
    editor.accept()
    assert window().actionSaveFile.shortcut().toString() == 'Ctrl+Alt+S'
    editor.reset()
    editor.accept()
    assert not settings.contains('shortcuts/actionSaveFile')
    assert win.actionSaveFile.shortcut().toString() == 'Ctrl+S'


def test_backup_preview_diff_and_delete(win, tmp_path, monkeypatch):
    file = win.current_media_file()
    store = tagmkv.Backups(tmp_path / 'settings.ini', file.file)
    xml = '<Tags><Tag><Targets/><Simple><Name>TITLE</Name><String>Before</String></Simple></Tag></Tags>'
    image = make_cover(tmp_path, 'png')
    record = dict(image.record(), uid=3)
    first = store.create(file.version, 'uid', None, xml, {'cover': record})
    second = store.create(file.version, 'uid', 'Old', xml, {'cover': record})
    dialog = desktop_tools.BackupsDialog(win, file, store, 'uid', 'New', tagmkv.backup_xml)
    assert 'Before' in dialog.preview.toPlainText()
    assert '-Segment title: New' in dialog.diff.toPlainText()
    assert not dialog.images.item(0).icon().isNull()
    assert dialog.restore.isEnabled()
    monkeypatch.setattr(W.QMessageBox, 'question', lambda *args: W.QMessageBox.Cancel)
    dialog.delete()
    assert second.exists()
    monkeypatch.setattr(W.QMessageBox, 'question', lambda *args: W.QMessageBox.Yes)
    dialog.delete()
    assert not second.exists() and first.exists() and dialog.path == first
    file.set_tag('title', 'Pending')
    dialog.refresh()
    assert not dialog.restore.isEnabled()
    dialog.delete()
    assert dialog.path is None and not dialog.remove.isEnabled()


def test_metadata_quality_filters(win, media_file):
    file = media_file('Show.S00E01.Special.mkv')
    file.set_tag('date_released', '2024-02-29')
    file.set_tag('description', 'Special')
    file.set_genres(['History'])
    assert library_tools.quality(file)[0] == 100
    dialog = library_tools.MetadataChecks(win, [file, win.current_media_file()])
    assert dialog.completeness.value() < 100
    dialog.query.setText('Special')
    assert dialog.completeness.value() == 100
    assert 'TMDB' in dialog.table.item(1, 3).text()


def test_cache_expiry_and_eviction(monkeypatch):
    now = [0]
    monkeypatch.setattr(tmdb_tools, 'monotonic', lambda: now[0])
    cache = tmdb_tools.LookupCache(limit=1, ttl=5)
    assert cache.get('a', lambda: 1) == cache.get('a', lambda: 2) == 1
    now[0] = 5
    assert cache.get('a', lambda: 2) == 2
    cache.get('b', lambda: 3)
    assert cache.get('a', lambda: 4) == 4
    with pytest.raises(ValueError):
        cache.get('broken', lambda: int('bad'))
    assert cache.get('broken', lambda: 5) == 5


def test_tmdb_cache_separates_keys_and_params(monkeypatch):
    monkeypatch.setattr(tmdb_tools, 'responses', tmdb_tools.LookupCache())
    calls = []

    def fetch(key, path, **params):
        calls.append(path)
        return len(calls)

    monkeypatch.setattr(tmdb_tools, '_request', fetch)
    for key, query, expected in [('a', 'Film', 1), ('a', 'Film', 1), ('b', 'Film', 2), ('b', 'Other', 3)]:
        assert tmdb_tools.request(key, 'search/movie', query=query) == expected


def test_crop_and_batch_artwork(win, tmp_path, monkeypatch):
    image = make_cover(tmp_path, 'jpg')
    preview = artwork.CropPreview(image)
    QTest.mousePress(preview, QtCore.Qt.LeftButton, pos=QtCore.QPoint(0, 1))
    QTest.mouseRelease(preview, QtCore.Qt.LeftButton, pos=QtCore.QPoint(119, 179))
    cropped = artwork.crop_cover(image, preview.selection)
    assert artwork.image_format(cropped.data, dimensions=True) == QtCore.QSize(10, 15)
    with pytest.raises(ValueError):
        artwork.crop_cover(image, QtCore.QRect())
    select(win, 0, 1)
    source, target, other = win.model.mediafiles[:3]
    for file in (source, target):
        monkeypatch.setattr(file, 'disk_cover', lambda: None)
    source.load_cover()
    monkeypatch.setattr(W.QMessageBox, 'question', lambda *args: W.QMessageBox.Yes)
    win.assign_artwork(source, {'cover': artwork.Cover(cropped.name, cropped.data, uid=8)}, 'cover')
    assert source.changes and target.changes and not other.changes
    assert target.metadata['tags']['cover'].uid is None
    assert target.move_history() and not target.changes


def test_desktop_identity():
    folder = Path(tagmkv.APP_DIR) / 'packaging'
    name = desktop_tools.APP_ID
    launcher = (folder / (name + '.desktop')).read_text()
    assert 'Exec=tagmkv %F' in launcher and f'Icon={name}' in launcher
    metadata = tagmkv.ET.parse(str(folder / (name + '.metainfo.xml')))
    assert metadata.findtext('id') == name
    assert metadata.findtext('launchable') == name + '.desktop'


def test_weekly_check_requires_opt_in_and_respects_last_check(win, tmdb, monkeypatch):
    seen = []
    monkeypatch.setattr(desktop_tools, 'latest_release', lambda progress_callback: '5.0.0')
    monkeypatch.setattr(desktop_tools, 'show_release', lambda parent, version: seen.append(version))
    win.automatic_update()
    assert not tmdb.workers
    tagmkv.app_settings().setValue('updates/automatic', True)
    win.automatic_update()
    tmdb.run()
    assert seen == ['5.0.0']
    win.automatic_update()
    assert not tmdb.workers
    win.actionUpdates.trigger()
    tmdb.run()
    assert seen == ['5.0.0', '5.0.0']


def test_release_response_validation(monkeypatch):
    class Response:
        status_code = 200
        tag = 'v2.1.3'

        def raise_for_status(self):
            pass

        def json(self):
            return {'tag_name': self.tag}

    response = Response()
    monkeypatch.setattr(desktop_tools.requests, 'get', lambda *a, **kw: response)
    assert desktop_tools.latest_release() == '2.1.3'
    response.tag = 'not-a-version'
    with pytest.raises(ValueError):
        desktop_tools.latest_release()
    response.status_code = 404
    assert desktop_tools.latest_release() is None
