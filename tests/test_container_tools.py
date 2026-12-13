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
