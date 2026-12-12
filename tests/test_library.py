"""Library editing, filename conventions, checks and attachment safety."""
import shutil
import subprocess

import pytest
from PyQt5 import QtWidgets as W
from PyQt5.QtGui import QImage

import artwork
import tagmkv
from library_tools import BulkEdit, CustomTags, MetadataChecks, bulk_values, checks
from test_settings import app, tmdb, window  # noqa: F401
from test_multi_select import win, select  # noqa: F401


def test_bulk_selection_only_and_undo(win, monkeypatch):
    select(win, 0, 2)
    def edit(dialog):
        assert 'show' not in dialog.inputs
        assert not dialog.inputs['title'][0].isChecked()
        for key, value in [('genre', ' Comedy | Drama '), ('date_released', '2020-02-29')]:
            check, editor = dialog.inputs[key]
            check.setChecked(True)
            editor.setText(value)
        dialog.accept()
        return dialog.result()

    monkeypatch.setattr(BulkEdit, 'exec_', edit)
    win.actionBulk.trigger()
    first, second, third, fourth = win.model.mediafiles
    assert first.changes and third.changes and not second.changes and not fourth.changes
    assert first.metadata['tags']['title'] == 'Alien'
    assert third.metadata['tags']['title'] == 'Casablanca'
    assert third.metadata['tags']['genres'] == ['Comedy', 'Drama']
    assert third.metadata['tags']['genre'] == 'Comedy|Drama'
    win.actionUndo.trigger()
    assert not first.changes and third.changes


def test_bulk_episode_fields_and_clear_confirmation(win, media_file, monkeypatch):
    files = [media_file('Show.S01E01.mkv'), media_file('Show.S01E02.mkv')]
    dialog = BulkEdit(win, files)
    check, editor = dialog.inputs['show']
    check.setChecked(True)
    editor.clear()
    monkeypatch.setattr(W.QMessageBox, 'question', lambda *a: W.QMessageBox.Cancel)
    dialog.accept()
    assert dialog.result() != W.QDialog.Accepted
    assert 'season' in dialog.inputs and 'episode' not in dialog.inputs
    assert 'season' not in BulkEdit(win, files + [win.current_media_file()]).inputs


@pytest.mark.parametrize('values', [{'season': '-1'}, {'season': '1000'}, {'date_released': '2023-02-29'}])
def test_bad_bulk_input(values):
    with pytest.raises(ValueError):
        bulk_values(values)


def test_custom_tags_protect_complex_values(win, media_file, mkvextract):
    mkvextract.xml = '''<Tags><Tag><Targets/>
        <Simple><Name>IMDB</Name><String>tt1</String></Simple>
        <Simple><Name>REVIEW</Name><String>Un</String><TagLanguage>fra</TagLanguage></Simple>
        <Simple><Name>NOTE</Name><String>A</String></Simple>
        <Simple><Name>NOTE</Name><String>B</String></Simple>
        <Simple><Name>LINK</Name><String>C</String><Simple><Name>URL</Name><String>D</String></Simple></Simple>
        <Simple><Name>COVER</Name><Binary>AAEC</Binary></Simple>
        </Tag></Tags>'''
    file = media_file('demo.mkv')
    assert file.metadata['tags']['custom'] == {'IMDB': 'tt1'}
    assert {'TITLE', 'NOTE', 'REVIEW', 'LINK', 'COVER'} <= file.protected_names
    dialog = CustomTags(win, file)
    dialog.table.item(0, 1).setText('tt2')
    dialog.add_row('reviewer', 'Zoë')
    dialog.accept()
    file.apply_edit(dict(file.metadata['tags'], custom=dialog.values))
    root = tagmkv.ET.fromstring(file.GenerateXML(for_save=True))
    assert root.xpath('Tag/Simple[Name="NOTE"]/String/text()') == ['A', 'B']
    assert root.xpath('Tag/Simple[Name="LINK"]/Simple/String/text()') == ['D']
    assert root.xpath('Tag/Simple[Name="REVIEWER"]/String/text()') == ['Zoë']
    assert root.xpath('Tag/Simple[Name="IMDB"]/String/text()') == ['tt2']
    file.apply_edit(dict(file.metadata['tags'], custom={}))
    assert b'IMDB' not in file.GenerateXML(for_save=True)


@pytest.mark.parametrize('name', ['TITLE', '_CASTING', 'BAD NAME'])
def test_custom_tag_name_guard(media_file, name):
    file = media_file('demo.mkv')
    file.apply_edit(dict(file.metadata['tags'], custom={name: 'value'}))
    with pytest.raises(ValueError, match='reserved'):
        file.GenerateXML(for_save=True)


@pytest.mark.parametrize('filename', ['Show.S2E103.Pilot.1080p.WEB-DL.x265.mkv',
                                      'Show - Season 2 Episode 103 - Pilot.mkv',
                                      'Show.2x103.Pilot.mkv'])
def test_episode_formats(filename, media_file, win):
    file = media_file(filename)
    tags = file.metadata['tags']
    assert (tags['show'], tags['season'], tags['episode'], tags['title']) == ('Show', 2, 103, 'Pilot')
    win.update_metadata_display(file.metadata)
    assert win.media_file_tvshow_episode.value() == 103


def test_movie_release_suffix(media_file):
    tags = media_file('Example.Movie.2021.2160P.BluRay.x265.mkv').metadata['tags']
    assert tags['title'] == 'Example Movie' and tags['size'] == '2160p'


def test_dashboard_uses_pending_edits(win, media_file, monkeypatch):
    first = media_file('Example.S00E01.Special.mkv')
    second = media_file('Example.S00E01.Other.mkv')
    assert all('Duplicate episode' in problems for problems in checks([first, second]))
    first.set_tag('EPISODE', 2)
    first.set_tag('TMDB', 'movie/4')
    first.set_tag('DATE_RELEASED', '2022-02-30')
    problems = next(checks([first, second]))
    assert {'Check release date', 'TMDB type mismatch'} <= set(problems)
    assert 'Duplicate episode' not in problems
    def pick(dialog):
        dialog.table.selectRow(2)
        dialog.accept()
        return dialog.result()
    monkeypatch.setattr(MetadataChecks, 'exec_', pick)
    win.actionChecks.trigger()
    assert win.current_media_file() is win.model.mediafiles[2]


def test_artwork_protects_unrelated_or_ambiguous_attachments(monkeypatch):
    items = [{'file_name': 'notes.txt'}, {'file_name': 'fanart.jpg'}]
    monkeypatch.setattr(artwork, 'identify', lambda *a: {'attachments': items})
    assert artwork.read_cover('movie', 'merge', 'extract') is None
    items.extend([{'file_name': 'cover.png'}, {'file_name': 'Poster.jpg'}])
    with pytest.raises(ValueError, match='Multiple'):
        artwork.read_cover('movie', 'merge', 'extract')


def test_invalid_image_is_rejected():
    with pytest.raises(ValueError):
        artwork.image_format(b'not an image')


def make_cover(tmp_path, fmt):
    image = QImage(20, 30, QImage.Format_RGB32)
    image.fill(0x1177BB)
    path = tmp_path / ('cover.' + fmt)
    assert image.save(str(path))
    return artwork.Cover(path.name, path.read_bytes())


def test_artwork_is_lazy_and_undoable(win, monkeypatch, tmp_path):
    file = win.current_media_file()
    file.set_tag('TITLE', 'Changed')
    monkeypatch.setattr(file, 'disk_cover', lambda: None)
    file.load_cover()
    dialog = artwork.ArtworkDialog(win, file)
    cover = make_cover(tmp_path, 'png')
    dialog.show_cover(cover)
    assert not dialog.preview.pixmap().isNull()
    win.apply_fields([file], {'cover': cover})
    win.actionUndo.trigger()
    assert file.changed_fields() == {'title'}
    win.actionUndo.trigger()
    assert not file.changes


@pytest.mark.skipif(not all(shutil.which(tool) for tool in ['ffmpeg', 'mkvmerge', 'mkvextract', 'mkvpropedit']),
                    reason='requires ffmpeg and MKVToolNix')
def test_real_artwork_roundtrip(window, tmp_path):
    win = window()
    path = tmp_path / 'film.mkv'
    subprocess.run(['ffmpeg', '-loglevel', 'error', '-f', 'lavfi', '-i', 'color=s=64x64',
                    '-frames:v', '1', str(path)], check=True)
    note = tmp_path / 'notes.txt'
    note.write_text('unrelated')
    subprocess.run(['mkvpropedit', str(path), '--add-attachment', str(note)], check=True)
    file = tagmkv.MediaFile(str(path))
    file.load_cover()
    assert file.saved_tags['cover'] is None
    for fmt in ('png', 'jpg'):
        cover = make_cover(tmp_path, fmt)
        file.apply_edit(dict(file.metadata['tags'], cover=cover, custom={'REVIEWER': 'Zoë'}))
        ok, output = win.write_tags_quietly(file)
        assert ok, output
        assert file.disk_cover() == cover
    file.apply_edit(dict(file.metadata['tags'], cover=None))
    assert win.write_tags_quietly(file)[0]
    assert file.disk_cover() is None
    store = tagmkv.Backups(tagmkv.app_settings().fileName(), file.file)
    assert win.write_tags_quietly(file, store.entries()[0])[0]
    assert file.disk_cover() == cover
    assert file.metadata['tags']['custom']['REVIEWER'] == 'Zoë'
    out = tmp_path / 'out.txt'
    subprocess.run(['mkvextract', str(path), 'attachments', f'1:{out}'], check=True)
    assert out.read_bytes() == note.read_bytes()

def test_select_files_by_finding(win, monkeypatch):
    files = win.model.mediafiles
    files[0].set_genres(['Comedy'])
    files[2].set_genres(['Drama'])

    def select_missing(dialog):
        dialog.filter.setCurrentIndex(dialog.filter.findData('Missing genres'))
        dialog.select_listed.click()
        return dialog.result()

    monkeypatch.setattr(MetadataChecks, 'exec_', select_missing)
    win.metadata_checks()
    assert win.selected_media_files() == [files[1], files[3]]
    assert win.current_media_file() is files[1]


def test_movie_title_before_resolution_is_preserved(media_file):
    tags = media_file('The.AV1.Story_2020_1080p.WEB-DL.mkv').metadata['tags']
    assert tags['title'] == 'The AV1 Story'
    assert tags['year'] == '2020-01-01'


def test_show_only_bulk_edit_round_trip(media_file, mkvextract):
    mkvextract.xml = '<Tags><Tag><Targets/><Simple><Name>ENCODER</Name><String>Test</String></Simple></Tag></Tags>'
    original = media_file('Show.S01E01.Pilot.mkv')
    original.apply_edit(dict(original.metadata['tags'], **bulk_values({'show': 'Updated', 'genre': 'Drama|Comedy'})))
    mkvextract.xml = original.GenerateXML(for_save=True)
    assert b'PART_NUMBER' not in mkvextract.xml and b'Pilot' not in mkvextract.xml
    reopened = media_file('Show.S01E01.Pilot.mkv')
    assert reopened.metadata['tags']['show'] == 'Updated'
    assert reopened.metadata['tags']['genres'] == ['Drama', 'Comedy']
    assert media_file('Renamed.mkv').is_tvshow()


def test_bulk_fill_and_merge(win):
    first, second = win.model.mediafiles[:2]
    first.set_genres(['Comedy'])
    first.set_tag('subtitle', 'Existing')
    dialog = BulkEdit(win, [first, second])
    dialog.values = bulk_values({'genre': 'comedy|Drama|Drama', 'subtitle': 'New'})
    dialog.append_genres.setChecked(True)
    assert dialog.changes_for(first)['genre'] == 'Comedy|Drama'
    dialog.missing.setChecked(True)
    assert not dialog.changes_for(first)
    assert dialog.changes_for(second) == dict(genre='comedy|Drama', genres=['comedy', 'Drama'], subtitle='New')


def test_episode_brackets_and_ranges(media_file):
    file = media_file('Example.Show.[S01E04].Pilot.WEB-DL.x264.mkv')
    tags = file.metadata['tags']
    assert (tags['show'], tags['episode'], tags['title']) == ('Example Show', 4, 'Pilot')
    for suffix in ('E05', '-05', '-E05'):
        file = media_file('Example.S01E04' + suffix + '.mkv')
        row, = tagmkv.tmdb_tools.matches([file], [{'episode_number': 4}], {})
        assert not row[1] and 'Multiple episodes' in row[2]


def test_tmdb_ranking_preserves_ties():
    results = [dict(title='Other', release_date='2022'), dict(title='A Film', release_date='1990'),
               dict(title='A Film', release_date='2022'), dict(title='A Film', release_date='2022')]
    ranked = tagmkv.tmdb_tools.rank_results(results, 'A.Film', 2022)
    assert ranked[0] is results[2] and ranked[1] is results[3]
    assert ranked[2:] == [results[1], results[0]]


@pytest.mark.skipif(not all(shutil.which(tool) for tool in ['ffmpeg', 'mkvmerge', 'mkvextract', 'mkvpropedit']),
                    reason='requires ffmpeg and MKVToolNix')
def test_multi_artwork_and_failed_write_recovery(window, tmp_path, monkeypatch):
    win = window()
    path = tmp_path / 'film.mkv'
    subprocess.run(['ffmpeg', '-loglevel', 'error', '-f', 'lavfi', '-i', 'color=s=64x64',
                    '-frames:v', '1', str(path)], check=True)
    file = tagmkv.MediaFile(str(path))
    file.load_cover()
    dialog = artwork.ArtworkDialog(win, file)
    for index, role in enumerate(artwork.ROLES):
        dialog.selector.setCurrentIndex(index)
        dialog.show_cover(make_cover(tmp_path, 'png' if index % 2 else 'jpg'))
        assert dialog.cover.name.startswith(role + '.')
    file.apply_edit(dict(file.metadata['tags'], title='Original', **dialog.images))
    ok, message = win.write_tags_quietly(file)
    assert ok, message
    for role, image in dialog.images.items():
        assert file.disk_cover(role) == image
    file.apply_edit(dict(file.metadata['tags'], title='Pending', backdrop=None, poster2=None))
    write = win.run_mkvpropedit
    calls = []

    def fail_once(media, args):
        calls.append(args)
        result = write(media, args)
        return (False, 'Interrupted') if len(calls) == 1 else result

    monkeypatch.setattr(win, 'run_mkvpropedit', fail_once)
    warnings = []
    monkeypatch.setattr(W.QMessageBox, 'warning', lambda parent, title, text: warnings.append(text))
    assert win.save_files([file]) == 0
    assert 'Restored' in warnings[0], warnings
    assert len(calls) == 2 and file.changes and file.metadata['tags']['title'] == 'Pending'
    assert tagmkv.MediaFile(str(path)).metadata['tags']['title'] == 'Original'
    for role, image in dialog.images.items():
        assert file.disk_cover(role) == image
    assert win.write_tags_quietly(file)[0]
    assert not file.disk_cover('backdrop') and not file.disk_cover('poster2')


def test_recovery_refuses_segment_change(win, media_file, tmp_path, monkeypatch):
    path = tmp_path / 'movie.mkv'
    path.write_bytes(b'original')
    file = media_file(path.name, str(tmp_path))
    file.set_tag('title', 'Pending')
    calls = []

    def replace(media, args):
        calls.append(args)
        path.write_bytes(b'different segment')
        return False, 'Interrupted'

    identities = iter(['original', 'other'])
    monkeypatch.setattr(win, 'run_mkvpropedit', replace)
    monkeypatch.setattr(tagmkv, 'segment_info', lambda *args: (next(identities), None))
    ok, message = win.write_tags_quietly(file)
    assert not ok and 'identity changed' in message
    assert file.changes and len(calls) == 1 and path.read_bytes() == b'different segment'
