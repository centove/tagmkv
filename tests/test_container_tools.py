import json
import shutil
import subprocess

from PyQt5.QtCore import Qt
import pytest

import tagmkv
import session_recovery
import container_tools as tools
from test_settings import app, tmdb, window  # noqa: F401


def test_chapter_validation():
    for bad in ('<!DOCTYPE Chapters [<!ENTITY x SYSTEM "file:///example">]><Chapters/>',
                '<Tags/>', '<Chapters><EditionEntry/></Chapters>'):
        with pytest.raises(ValueError):
            tools.parse_chapters(bad, imported=True)
    with pytest.raises(ValueError):
        tools.timestamp('00:75:00')


def test_nested_editor(app):
    root = tools.parse_chapters('''<Chapters><EditionEntry><ChapterAtom>
      <ChapterTimeStart>00:00:00</ChapterTimeStart>
      <ChapterDisplay><ChapterString>First</ChapterString></ChapterDisplay>
      <ChapterDisplay><ChapterString>Zwei</ChapterString></ChapterDisplay>
      <ChapterAtom><ChapterTimeStart>00:00:01</ChapterTimeStart></ChapterAtom>
      </ChapterAtom></EditionEntry></Chapters>''', imported=True)
    dialog = tools.Chapters(None, tools.serialize(root))
    dialog.table.item(0, 1).setText('Edited')
    result = tools.parse_chapters(dialog.collect())
    assert result.xpath('//ChapterString/text()') == ['Edited', 'Zwei']
    assert result.xpath('//ChapterUID/text()') == root.xpath('//ChapterUID/text()')


@pytest.mark.skipif(not all(shutil.which(tool) for tool in ('ffmpeg', 'mkvmerge', 'mkvextract', 'mkvpropedit')),
                    reason='requires FFmpeg and MKVToolNix')
def test_real_tracks_and_chapters(window, tmp_path, monkeypatch):
    win = window()
    path = tmp_path / 'episode.mkv'
    subs = tmp_path / 'subs.srt'
    subs.write_text('1\n00:00:00,000 --> 00:00:01,000\nText\n')
    subprocess.run(['ffmpeg', '-loglevel', 'error', '-f', 'lavfi', '-i', 'color=s=64x64',
                    '-f', 'lavfi', '-i', 'sine', '-i', str(subs), '-t', '2', str(path)], check=True)
    file = tagmkv.MediaFile(str(path))
    file.set_tag('title', 'Test')
    file.load_container('tracks')
    file.load_container('chapters')
    assert file.changed_fields() == {'title'}
    old = file.saved_tags['tracks']
    assert len(old) == 3
    tracks = tools.Tracks(win, old)
    for row, name in enumerate(['Video', 'Audio', 'Captions']):
        tracks.table.item(row, 1).setText(name)
        tracks.table.item(row, 2).setText('fr-CA')
        tracks.table.item(row, 3).setCheckState(Qt.Checked)
    tracks.accept()
    chapters = tools.Chapters(win, '')
    for index in range(2):
        chapters.add()
        chapters.table.item(index, 0).setText(f'00:00:0{index}')
        chapters.table.item(index, 1).setText(f'Part {index}')
    chapters.accept()
    file.apply_edit(dict(file.metadata['tags'], tracks=tracks.value, chapters=chapters.value))
    ok, detail = win.write_tags_quietly(file)
    assert ok, detail
    actual = tagmkv.MediaFile(file.file)
    actual.load_container('tracks')
    actual.load_container('chapters')
    assert actual.saved_tags['tracks'] == tracks.value
    assert 'Part 1' in actual.saved_tags['chapters']
    assert actual.saved_tags['title'] == 'Test'
    store = tagmkv.Backups(tagmkv.app_settings().fileName(), file.file)
    ok, detail = win.write_tags_quietly(file, store.entries()[0])
    assert ok, detail
    file.load_container('tracks')
    file.load_container('chapters')
    assert file.saved_tags['tracks'] == old
    assert not file.saved_tags['chapters']

    file.apply_edit(dict(file.metadata['tags'], tracks=tracks.value, chapters=chapters.value))
    assert file.move_history() and not file.changes
    assert file.move_history(redo=True) and file.changes
    draft = tmp_path / 'draft.json'
    session_recovery.write_record(draft, file)
    recovered = session_recovery.restore(json.loads(draft.read_text()), tagmkv.MediaFile,
                                         tagmkv.file_version, tagmkv.CREW_TAGS)
    assert recovered.changed_fields() == {'tracks', 'chapters'}
    commands = []
    run = win.run_mkvpropedit

    def capture(media, args):
        commands.append(args)
        return run(media, args)

    monkeypatch.setattr(win, 'run_mkvpropedit', capture)
    ok, detail = win.write_tags_quietly(recovered)
    assert ok, detail
    assert len(commands) == 1 and '--tags' not in commands[0]


def test_chapter_xml_round_trip(app, tmp_path, monkeypatch):
    path = str(tmp_path / 'chapters.xml')
    monkeypatch.setattr(tools.W.QFileDialog, 'getSaveFileName', lambda *args: (path, ''))
    monkeypatch.setattr(tools.W.QFileDialog, 'getOpenFileName', lambda *args: (path, ''))
    dialog = tools.Chapters(None, '')
    dialog.add()
    dialog.table.item(0, 1).setText('Title & more')
    dialog.table.item(0, 3).setText('00:00:02.5')
    dialog.export()
    second = tools.Chapters(None, '')
    second.load()
    assert second.collect() == dialog.collect()
    second.table.setCurrentCell(0, 0)
    second.remove()
    assert second.collect() == ''


def test_track_identity_is_protected():
    original = tools.tracks({'tracks': [dict(type='audio', properties=dict(uid=37))]})
    with pytest.raises(ValueError):
        tools.track_args(original, [dict(original[0], uid=38)])
    assert tools.track_args(original, [dict(original[0], name='Music')]) == [
        '--edit', 'track:=37', '--set', 'name=Music']


def test_main_video_duration():
    videos = [dict(type='video', properties=p) for p in (
        dict(default_track=True, enabled_track=False, tag_duration='00:00:01'),
        dict(tag_duration='00:00:02'),
        dict(default_track=True, tag_duration='00:00:03.125'))]
    info = dict(tracks=videos, container=dict(properties=dict(duration=5 * tools.SECOND)))
    assert tools.chapter_duration(info) == (3_125_000_000, 'Main video')
    videos[-1]['properties']['default_track'] = False
    assert tools.chapter_duration(info)[0] == 2 * tools.SECOND
    videos[1]['properties']['tag_duration'] = 'invalid'
    length, source = tools.chapter_duration(info)
    assert length == 5 * tools.SECOND and 'estimate' in source
    info['container']['properties'].clear()
    with pytest.raises(ValueError, match='duration'):
        tools.chapter_duration(info)
    with pytest.raises(ValueError, match='video'):
        tools.chapter_duration(dict(tracks=[dict(type='audio')]))


def test_auto_chapters_preview_and_cancel(app, monkeypatch):
    length = 47 * 60 * tools.SECOND + 1
    dialog = tools.Chapters(None, '', lambda: (length, 'Main video'))
    dialog.add()
    dialog.table.item(0, 1).setText('Pending')

    def cancel(preview):
        assert preview.count == 9
        assert 'Replace' in preview.generate.text()
        preview.minutes.setValue(10)
        assert preview.count == 5
        return tools.W.QDialog.Rejected

    monkeypatch.setattr(tools.AutoChapters, 'exec_', cancel)
    dialog.auto_chapters()
    assert dialog.table.item(0, 1).text() == 'Pending'
    monkeypatch.setattr(tools.AutoChapters, 'exec_', lambda self: tools.W.QDialog.Accepted)
    dialog.auto_chapters()
    chapters = tools.parse_chapters(dialog.collect())
    starts = chapters.xpath('//ChapterTimeStart/text()')
    ends = chapters.xpath('//ChapterTimeEnd/text()')
    assert len(starts) == 9 and starts[0] == '00:00:00.000000000'
    assert starts[1:] == ends[:-1] and ends[-1] == '00:47:00.000000001'
    assert chapters.xpath('//ChapterString/text()')[-1] == 'Chapter 09'
    assert len(set(chapters.xpath('//ChapterUID/text()'))) == 9


def test_auto_chapter_limits(app):
    short = tools.AutoChapters(None, tools.SECOND, 'Main video', False)
    assert short.count == 1
    long = tools.AutoChapters(None, 100 * 3600 * tools.SECOND, 'Main video', False)
    assert not long.generate.isEnabled()
    long.minutes.setValue(10)
    assert long.generate.isEnabled() and long.count == 600


@pytest.mark.skipif(not all(shutil.which(tool) for tool in ('ffmpeg', 'mkvmerge', 'mkvextract', 'mkvpropedit')),
                    reason='requires FFmpeg and MKVToolNix')
def test_auto_chapters_save_video_length(window, tmp_path, monkeypatch):
    win = window()
    path = tmp_path / 'video.mkv'
    subprocess.run(['ffmpeg', '-loglevel', 'error', '-f', 'lavfi', '-i', 'color=s=64x64:r=1:d=132',
                    '-f', 'lavfi', '-i', 'anullsrc=r=8000:cl=mono:d=135', '-c:a', 'pcm_s16le',
                    str(path)], check=True)
    file = tagmkv.MediaFile(str(path))
    win.model.append(file)
    win.open_complete()
    win.show_row(0, keep_selection=False)

    def generate(preview):
        preview.minutes.setValue(1)
        assert preview.count == 2
        return tools.W.QDialog.Accepted

    def apply(dialog):
        dialog.auto_chapters()
        dialog.accept()
        return dialog.result()

    monkeypatch.setattr(tools.AutoChapters, 'exec_', generate)
    monkeypatch.setattr(tools.Chapters, 'exec_', apply)
    win.edit_container('chapters')
    assert file.changed_fields() == {'chapters'}
    assert file.move_history() and not file.changes
    assert file.move_history(redo=True)
    ok, detail = win.write_tags_quietly(file)
    assert ok, detail
    reopened = tagmkv.MediaFile(str(path))
    reopened.load_container('chapters')
    chapters = tools.parse_chapters(reopened.saved_tags['chapters'])
    assert chapters.xpath('//ChapterTimeEnd/text()') == ['00:01:06.000000000', '00:02:12.000000000']
