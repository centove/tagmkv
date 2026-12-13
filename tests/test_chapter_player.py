import shutil
import subprocess

from PyQt5 import QtWidgets as W
from PyQt5.QtCore import Qt, QPoint
from PyQt5.QtTest import QTest
import pytest

import container_tools as tools
from chapter_player import Timeline, marker
from test_settings import app  # noqa: F401


def chapters():
    return tools.Chapters(None, tools.serialize(tools.evenly_spaced_chapters(12 * tools.SECOND, 3)))


def test_move_shared_boundaries_and_insert(app):
    editor = chapters()
    editor.table.setCurrentCell(1, 1)
    editor.table.item(1, 1).setText('Second')
    editor.mark_position(0, 3456)
    editor.mark_position(3, 8210)
    assert marker(editor.table, 0, 3) == marker(editor.table, 1, 0) == 3456
    assert marker(editor.table, 1, 3) == marker(editor.table, 2, 0) == 8210
    editor.mark_position(None, 5100)
    assert editor.table.currentRow() == 2
    root = tools.parse_chapters(editor.collect())
    assert root.xpath('//ChapterTimeStart/text()') == [
        '00:00:00.000000000', '00:00:03.456000000', '00:00:05.100000000', '00:00:08.210000000']
    assert root.xpath('//ChapterTimeEnd/text()')[1:3] == ['00:00:05.100000000', '00:00:08.210000000']
    assert 'Second' in root.xpath('//ChapterString/text()')


def test_reject_invalid_marks(app, monkeypatch):
    editor = chapters()
    warnings = []
    monkeypatch.setattr(W.QMessageBox, 'warning', lambda *args: warnings.append(args[-1]))
    editor.table.setCurrentCell(1, 0)
    before = editor.collect()
    for column, ms in [(None, 4000), (3, 4000), (0, 8000), (3, 12001)]:
        editor.mark_position(column, ms)
        assert editor.collect() == before
    assert len(warnings) == 4


def test_empty_editor_and_timeline(app):
    editor = tools.Chapters(None, '')
    editor.mark_position(None, 1234)
    assert marker(editor.table, 0, 0) == 1234
    timeline = Timeline(editor.table)
    timeline.resize(600, 40)
    timeline.setMaximum(12000)
    QTest.mouseClick(timeline, Qt.LeftButton, pos=QPoint(300, 20))
    assert abs(timeline.value() - 6000) < 30
    timeline.grab()
    assert timeline.starts == [1234]
    editor.table.item(0, 0).setText('invalid')
    timeline.grab()
    assert timeline.starts == [None]


@pytest.mark.skipif(not shutil.which('ffmpeg'), reason='requires FFmpeg')
def test_video_preview(app, tmp_path, monkeypatch):
    pytest.importorskip('PyQt5.QtMultimediaWidgets')
    monkeypatch.setattr(W.QMessageBox, 'warning', lambda *args: None)
    path = tmp_path / 'test video.mkv'
    subprocess.run(['ffmpeg', '-loglevel', 'error', '-f', 'lavfi', '-i', 'testsrc2=s=160x90:d=5',
                    '-c:v', 'libvpx', '-an', str(path)], check=True)
    editor = tools.Chapters(None, '', filename=path)
    editor.show()
    button = next(b for b in editor.findChildren(W.QPushButton) if b.text() == 'Video preview')
    try:
        button.click()
        player = editor.player
        if player is None:
            pytest.skip('Qt media backend unavailable')
        for _ in range(100):
            if player.timeline.isEnabled() and player.media.isVideoAvailable():
                break
            QTest.qWait(30)
        else:
            pytest.skip('Qt backend lacks seekable VP8 playback')
        player.play.click()
        QTest.qWait(500)
        assert player.playing() and player.timeline.value() > 0
        player.seek(1200)
        player.steps[2].click()
        player.insert.click()
        assert marker(editor.table, 0, 0) == 1300
        player.seek(2500)
        player.end.click()
        assert marker(editor.table, 0, 3) == 2500
        player.jump[0].click()
        assert player.timeline.value() == 1300
        editor.reject()
        assert player.media.media().isNull()
    finally:
        editor.close()
