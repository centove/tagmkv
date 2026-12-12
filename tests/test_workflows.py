"""Season matching, artwork, credits, metadata exchange and library search."""
import pytest
from PyQt5.QtCore import Qt
from PyQt5.QtWidgets import QDialog

import exchange
import tagmkv
import tmdb_tools as tools
from editing_dialogs import Credits, ImportReview
from library_tools import MetadataChecks
from test_settings import app, tmdb, window  # noqa: F401
from test_multi_select import win, select  # noqa: F401
from test_library import make_cover


def test_match_one_season_and_protect_edits(win, media_file, monkeypatch):
    files = [media_file(f'Show.S00E{i}.Old.mkv') for i in (2, 1, 4)]
    files[0].set_tag('TITLE', 'Manual')
    requests = []

    def get(key, path):
        requests.append(path)
        if path == 'tv/7':
            return {'id': 7, 'name': 'Matched', 'overview': 'Season summary'}
        return {'episodes': [{'episode_number': n, 'name': f'Title {n}', 'overview': 'Plot'} for n in (1, 2)]}

    monkeypatch.setattr(tools, 'request', get)
    monkeypatch.setattr(tools, 'choose_title', lambda *args: 7)
    monkeypatch.setattr(tools.SeasonReview, 'exec_', lambda self: QDialog.Accepted)
    results = tools.match_season(win, files, 'test')
    assert requests == ['tv/7', 'tv/7/season/0']
    assert [f for f, changes in results] == files[:2]
    assert 'title' not in results[0][1]
    assert results[1][1]['title'] == 'Title 1'
    assert results[0][1]['description'] == 'Plot'
    assert files[1].metadata['tags']['title'] == 'Old'


def test_ambiguous_season_numbers_are_skipped(media_file):
    files = [media_file('Show.S01E01.mkv'), media_file('Show.S01E01.Copy.mkv')]
    rows = tools.matches(files, [{'episode_number': 1}], {})
    assert all(not changes and 'Duplicate' in note for _, changes, note in rows)
    with pytest.raises(ValueError):
        tools.season_selection(files + [media_file('Show.S02E01.mkv')])


def test_poster_download_stays_on_image_host_and_decodes(tmp_path, monkeypatch):
    image = make_cover(tmp_path, 'jpg')

    class Response:
        status_code = 200

        def __enter__(self):
            return self

        def __exit__(self, *args):
            pass

        def iter_content(self, size):
            yield image.data

    def get(url, **options):
        assert url == 'https://image.tmdb.org/t/p/w780/test.jpg'
        assert options['allow_redirects'] is False and 'params' not in options
        return Response()

    monkeypatch.setattr(tools.requests, 'get', get)
    assert tools.download('/test.jpg') == image
    with pytest.raises(ValueError):
        tools.download('//elsewhere.example/path.jpg')
    monkeypatch.setattr(tools, 'MAX_BYTES', 1)
    with pytest.raises(ValueError):
        tools.download('/test.jpg')


def test_credit_edit_order_and_undo(win, monkeypatch):
    file = win.current_media_file()
    file.set_tag('CAST', [dict(actor='A', character='One'), dict(actor='B', character='Two')])
    file.snapshot()

    def edit(dialog):
        dialog.table.setCurrentCell(1, 0)
        dialog.move(-1)
        dialog.table.item(0, 1).setText('Three')
        dialog.add(dict(actor='C', character=''))
        dialog.accept()
        return dialog.result()

    monkeypatch.setattr(Credits, 'exec_', edit)
    win.actionCast.trigger()
    nodes = tagmkv.ET.fromstring(file.GenerateXML(for_save=True))
    assert nodes.xpath('Tag/Simple[Name="ACTOR"]/String/text()') == ['B', 'A', 'C']
    assert file.metadata['tags']['cast'][0]['character'] == 'Three'
    win.actionUndo.trigger()
    assert not file.changes


def test_crew_job_normalization_and_removal(win):
    dialog = Credits(win, win.current_media_file(), 'crew', tagmkv.crew_tag_name)
    dialog.add(dict(person='A', job='Director'))
    dialog.add(dict(person='B', job='Set decorator'))
    dialog.add(dict(person='C', job='Producer'))
    dialog.table.setCurrentCell(2, 0)
    dialog.remove()
    dialog.accept()
    assert dialog.values == [dict(person='A', job='DIRECTOR'), dict(person='B', job='_SET_DECORATOR')]


@pytest.mark.parametrize('ext', ['.xml', '.json', '.csv'])
def test_exchange_round_trip(win, tmp_path, media_file, ext):
    file = media_file('Show.S01E04.Pilot.mkv')
    file.set_tag('TITLE', '=Example, "test"')
    file.set_tag('DESCRIPTION', 'Line 1\nLine 2')
    file.set_genres(['Comedy', 'Drama'])
    file.set_tag('CAST', [dict(actor='Renée', character='Alice')])
    file.apply_edit(dict(file.metadata['tags'], custom={'REVIEWER': 'Émile'}))
    path = tmp_path / ('sample' + ext)
    exchange.write_export(file, path)
    dest = media_file('Other.S02E01.mkv')
    values = exchange.load_data(dest, path, tagmkv.parse_tag_xml)
    proposed = exchange.proposed_tags(dest, values, tagmkv.CREW_TAGS)
    selected = ImportReview(win, dest, proposed, False, 'imported').selected_tags()
    for key in ('title', 'description', 'genres', 'cast', 'custom', 'season', 'episode'):
        assert selected[key] == file.metadata['tags'][key]
    assert not dest.changes


@pytest.mark.parametrize('values', [{'custom': {'TITLE': 'bad'}}, {'description': []},
                                     {'crew': [{'person': 'A', 'job': 'TITLE'}]}, {'genres': 'drama'},
                                     {'cover': 'abc'}, {'episode': 3}])
def test_invalid_import_does_not_change_file(media_file, values):
    file = media_file('Movie.mkv')
    with pytest.raises(ValueError):
        exchange.proposed_tags(file, values, tagmkv.CREW_TAGS)
    assert file.metadata['tags'] == file.saved_tags


def test_library_filters_compose(win):
    files = win.model.mediafiles
    files[1].set_genres(['Drama'])
    dialog = MetadataChecks(win, files)
    dialog.query.setText('BRAZ')
    dialog.genre.setCurrentText('Drama')
    dialog.year.setText('1985')
    dialog.kind.setCurrentText('TV Show')
    assert not dialog.select_listed.isEnabled()
    dialog.kind.setCurrentText('Movie')
    dialog.choose_listed()
    assert dialog.selected_rows == [1]
