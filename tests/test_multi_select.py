"""
Working on several files at once: the file list takes extended selection (Ctrl/Shift-click), Save and Lookup act on
every selected file, and Previous/Next walk the files (the selected ones when several are selected, otherwise all).
TMDB, mkvextract and mkvpropedit are stubbed, and the search results dialog is answered without being shown.
"""
import pytest

from PyQt5.QtCore import QItemSelectionModel
from PyQt5.QtTest import QTest
from PyQt5.QtWidgets import QAbstractItemView, QApplication, QDialog, QMessageBox

import tagmkv
from test_settings import app, tmdb, window  # noqa: F401  (shared fixtures)

NAMES = ['Alien (1979).mkv', 'Brazil (1985).mkv', 'Casablanca (1942).mkv', 'Dune (1984).mkv']


@pytest.fixture
def win(window, media_file):
    """A window listing the four NAMES, with the first one shown and selected."""
    win = window()
    for name in NAMES:
        win.model.append(media_file(name))
    win.open_complete()
    win.show_row(0, keep_selection=False)
    return win


def select(win, *rows, current=None):
    """Select `rows` as Ctrl-clicking them would, leaving `current` (default the first) as the file shown."""
    selection = win.media_file_view.selectionModel()
    selection.clear()
    for row in rows:
        selection.select(win.model.index(row, 0), QItemSelectionModel.Select)
    current = rows[0] if current is None else current
    selection.setCurrentIndex(win.model.index(current, 0), QItemSelectionModel.NoUpdate)


def selected_rows(win):
    return sorted(index.row() for index in win.media_file_view.selectionModel().selectedIndexes())


def shown(win):
    return win.current_media_file().metadata['file_name']


#
# Selection
#
def test_file_list_takes_extended_selection(win):
    assert win.media_file_view.selectionMode() == QAbstractItemView.ExtendedSelection


def test_the_current_file_is_the_one_shown(win):
    select(win, 0, 2, 3, current=2)
    assert shown(win) == NAMES[2]
    assert win.media_file_file_name.text() == NAMES[2]
    assert [f.metadata['file_name'] for f in win.selected_media_files()] == [NAMES[0], NAMES[2], NAMES[3]]


def test_with_nothing_selected_the_shown_file_is_acted_on(win):
    win.media_file_view.selectionModel().clearSelection()
    assert win.selected_media_files() == [win.model.mediafiles[0]]


#
# Previous and Next
#
def test_next_and_previous_walk_the_whole_list(win):
    assert not win.previous_file_btn.isEnabled() and win.next_file_btn.isEnabled()
    assert win.file_position_label.text() == '1 of 4'
    for row in (1, 2, 3):
        win.next_file_btn.click()
        assert shown(win) == NAMES[row]
        # The selection follows, so the list shows which file is on screen.
        assert selected_rows(win) == [row]
    assert win.file_position_label.text() == '4 of 4'
    assert not win.next_file_btn.isEnabled() and not win.actionNextFile.isEnabled()
    assert not win.step_file(1)
    win.previous_file_btn.click()
    assert shown(win) == NAMES[2]
    assert win.previous_file_btn.isEnabled() and win.next_file_btn.isEnabled()


def test_next_and_previous_walk_the_selection(win):
    select(win, 0, 2, 3)
    assert win.file_position_label.text() == '1 of 3'
    win.actionNextFile.trigger()
    assert shown(win) == NAMES[2]
    win.actionNextFile.trigger()
    assert shown(win) == NAMES[3]
    assert not win.next_file_btn.isEnabled()
    win.actionPreviousFile.trigger()
    win.actionPreviousFile.trigger()
    assert shown(win) == NAMES[0]
    # Walking the selection leaves it as it was.
    assert selected_rows(win) == [0, 2, 3]


def test_next_from_a_file_outside_the_selection_goes_to_the_next_selected(win):
    select(win, 1, 3, current=2)
    assert win.file_position_label.text() == ''
    win.step_file(1)
    assert shown(win) == NAMES[3]


def test_navigation_shortcuts(win):
    assert win.actionPreviousFile.shortcut().toString() == 'Alt+Left'
    assert win.actionNextFile.shortcut().toString() == 'Alt+Right'
    assert win.actionNextFile in win.menuView.actions()


def test_buttons_sit_with_lookup(win):
    buttons = win.button_frame.findChildren(tagmkv.QtWidgets.QPushButton)
    assert win.previous_file_btn in buttons and win.next_file_btn in buttons


def test_edits_are_kept_when_moving_between_files(win):
    win.media_file_title.selectAll()
    QTest.keyClicks(win.media_file_title, 'Alien: Director')
    win.next_file_btn.click()
    assert win.media_file_title.text() == 'Brazil'
    win.previous_file_btn.click()
    alien = win.model.mediafiles[0]
    assert alien.metadata['tags']['title'] == 'Alien: Director'
    assert alien.changes and not win.model.mediafiles[1].changes
    assert win.media_file_title.text() == 'Alien: Director'


def test_new_files_enable_next(window, media_file):
    win = window()
    win.model.append(media_file(NAMES[0]))
    win.open_complete()
    assert not win.next_file_btn.isEnabled()
    win.model.append(media_file(NAMES[1]))
    assert win.next_file_btn.isEnabled()


def test_closing_files_clears_the_view(win):
    select(win, 0, 1)
    win.close_file()
    assert [f.metadata['file_name'] for f in win.model.mediafiles] == NAMES[2:]
    assert win.current_media_file() is None
    assert win.media_file_file_name.text() == ''


#
# Save
#
@pytest.fixture
def mkvpropedit(win, monkeypatch):
    """Record the files mkvpropedit is run on. Files named in `stub.fail` fail."""
    class Stub:
        fail = set()
        saved = []

    stub = Stub()
    stub.saved, stub.fail = [], set()

    def run(mediafile, args):
        name = mediafile.metadata['file_name']
        if name in stub.fail:
            return False, 'Error: it went wrong'
        if args[0] == '--tags':
            stub.saved.append(name)
        return True, ''
    monkeypatch.setattr(win, 'run_mkvpropedit', run)
    return stub


@pytest.fixture
def message_boxes(monkeypatch):
    shown = []
    monkeypatch.setattr(QMessageBox, 'exec_', lambda self: shown.append((self.text(), self.detailedText())) or 0)
    monkeypatch.setattr(QMessageBox, 'warning', lambda *args, **kwargs: shown.append(args[2]) or QMessageBox.Ok)
    return shown


def test_save_writes_every_selected_file(win, mkvpropedit, message_boxes):
    for f in win.model.mediafiles:
        f.changes = True
    select(win, 1, 3)
    assert win.save_file() == 2
    assert mkvpropedit.saved == [NAMES[1], NAMES[3]]
    assert [f.changes for f in win.model.mediafiles] == [True, False, True, False]
    assert message_boxes == []
    assert win.statusbar.currentMessage() == 'Saved 2 of 2 file(s).'


def test_failed_files_are_listed_once_at_the_end(win, mkvpropedit, message_boxes):
    for f in win.model.mediafiles:
        f.changes = True
    mkvpropedit.fail = {NAMES[0], NAMES[2]}
    select(win, 0, 1, 2)
    assert win.save_file() == 1
    assert mkvpropedit.saved == [NAMES[1]]
    assert len(message_boxes) == 1
    text, details = message_boxes[0]
    assert '2 of 3' in text and NAMES[0] in details and NAMES[2] in details
    assert win.model.mediafiles[0].changes and not win.model.mediafiles[1].changes


def test_saving_one_file_still_reports_its_own_failure(win, mkvpropedit, message_boxes):
    mkvpropedit.fail = {NAMES[0]}
    assert win.save_file() == 0
    assert len(message_boxes) == 1 and NAMES[0] in message_boxes[0]


def test_save_all_saves_only_changed_files(win, mkvpropedit, message_boxes):
    win.model.mediafiles[1].changes = True
    win.model.mediafiles[2].changes = True
    assert win.save_all_files() == 2
    assert mkvpropedit.saved == [NAMES[1], NAMES[2]]
    mkvpropedit.saved.clear()
    assert win.save_all_files() == 0
    assert mkvpropedit.saved == []


#
# Lookup
#
@pytest.fixture
def movies(monkeypatch):
    """
    TMDB movie search stubbed. `movies.results[term]` is the list of results for a title (none if missing);
    `movies.answers` are what the search results dialog returns, in turn; `movies.before_search` runs on each search.
    """
    class Stub:
        results = {}
        answers = []
        searches = []
        dialogs = []
        before_search = None

    stub = Stub()
    stub.results, stub.answers, stub.searches, stub.dialogs = {}, [], [], []

    class Search:
        def movies(self, term, adult=False):
            stub.searches.append(term)
            if stub.before_search:
                stub.before_search(term)
            return stub.results.get(term, [])

    class Movie:
        def details(self, tmdb_id, append_to_response=None):
            return {'id': tmdb_id, 'title': f'Movie {tmdb_id}', 'overview': 'About it.', 'genres': [{'name': 'Drama'}],
                    'release_date': '2000-01-01', 'credits': {'cast': [], 'crew': []}}

    def exec_(dialog):
        stub.dialogs.append((dialog.windowTitle(), dialog.skip_button is not None))
        return stub.answers.pop(0)

    monkeypatch.setattr(tagmkv, 'Search', Search)
    monkeypatch.setattr(tagmkv, 'Movie', Movie)
    monkeypatch.setattr(tagmkv.SearchResults, 'exec_', exec_)
    return stub


def result(tmdb_id, title):
    return {'id': tmdb_id, 'title': title, 'original_title': title, 'release_date': '2000-01-01', 'overview': ''}


def run_lookup(win):
    for _ in range(1000):
        if not win.is_looking_up():
            return
        QApplication.processEvents()
    raise AssertionError('lookup did not finish')


def titles(win):
    return [f.metadata['tags']['title'] for f in win.model.mediafiles]


def test_lookup_fills_in_every_selected_file(win, movies):
    movies.results = {'Alien': [result(1, 'Alien')], 'Casablanca': [result(3, 'Casablanca')],
                      'Dune': [result(4, 'Dune'), result(5, 'Dune 2')]}
    movies.answers = [QDialog.Accepted]
    select(win, 0, 2, 3)
    win.media_file_metadata_lookup_btn.click()
    assert win.is_looking_up()
    assert not win.media_file_metadata_lookup_btn.isEnabled() and not win.lookup_stop_btn.isHidden()
    run_lookup(win)
    assert movies.searches == ['Alien', 'Casablanca', 'Dune']
    assert titles(win) == ['Movie 1', 'Brazil', 'Movie 3', 'Movie 4']
    assert [f.changes for f in win.model.mediafiles] == [True, False, True, True]
    # Only Dune had a choice to make, and its dialog says which file it is for.
    assert movies.dialogs == [(f'Pick a match for {NAMES[3]}', True)]
    assert win.media_file_metadata_lookup_btn.isEnabled() and win.lookup_stop_btn.isHidden()
    assert selected_rows(win) == [0, 2, 3]
    # The last file looked up is left on screen, showing what it was filled in with.
    assert shown(win) == NAMES[3] and win.media_file_title.text() == 'Movie 4'
    assert win.statusbar.currentMessage() == 'Filled in 3 of 3 file(s).'


def test_skip_leaves_a_file_and_carries_on(win, movies):
    two = [result(1, 'One'), result(2, 'Two')]
    movies.results = {'Alien': two, 'Brazil': two}
    movies.answers = [tagmkv.SearchResults.Skipped, QDialog.Accepted]
    select(win, 0, 1)
    win.media_file_metadata_lookup()
    run_lookup(win)
    assert titles(win)[:2] == ['Alien', 'Movie 1']
    assert not win.model.mediafiles[0].changes


def test_cancel_in_the_dialog_stops_the_lookup(win, movies):
    two = [result(1, 'One'), result(2, 'Two')]
    movies.results = {'Alien': two, 'Brazil': two, 'Casablanca': two}
    movies.answers = [QDialog.Accepted, QDialog.Rejected]
    select(win, 0, 1, 2)
    win.media_file_metadata_lookup()
    run_lookup(win)
    assert movies.searches == ['Alien', 'Brazil']
    assert titles(win)[:3] == ['Movie 1', 'Brazil', 'Casablanca']
    assert 'stopped after 2 of 3' in win.statusbar.currentMessage()


def test_stop_ends_the_lookup_after_the_current_file(win, movies):
    movies.results = {name: [result(i, name)] for i, name in enumerate(['Alien', 'Brazil', 'Casablanca', 'Dune'])}
    movies.before_search = lambda term: term == 'Brazil' and win.lookup_stop_btn.click()
    select(win, 0, 1, 2, 3)
    win.media_file_metadata_lookup()
    run_lookup(win)
    assert movies.searches == ['Alien', 'Brazil']
    assert titles(win) == ['Movie 0', 'Movie 1', 'Casablanca', 'Dune']


def test_navigation_is_off_while_looking_up(win, movies):
    movies.results = {'Alien': [result(1, 'Alien')]}
    states = []
    movies.before_search = lambda term: states.append((win.next_file_btn.isEnabled(), win.step_file(1)))
    select(win, 0, 1)
    win.media_file_metadata_lookup()
    run_lookup(win)
    assert states and all(state == (False, False) for state in states)
    assert win.next_file_btn.isEnabled() or win.previous_file_btn.isEnabled()


def test_one_file_lookup_with_no_match_says_so(win, movies):
    win.media_file_metadata_lookup()
    run_lookup(win)
    assert movies.searches == ['Alien']
    assert win.lookup_stop_btn.isHidden()
    assert win.statusbar.currentMessage() == f'No match found on TMDB for {NAMES[0]}.'
    assert not win.model.mediafiles[0].changes


def test_one_file_lookup_dialog_has_no_skip(win, movies):
    movies.results = {'Alien': [result(1, 'One'), result(2, 'Two')]}
    movies.answers = [QDialog.Rejected]
    win.media_file_metadata_lookup()
    run_lookup(win)
    assert movies.dialogs == [(f'Pick a match for {NAMES[0]}', False)]
    assert not win.model.mediafiles[0].changes


def test_a_failing_file_does_not_stop_the_others(win, movies, monkeypatch):
    movies.results = {'Brazil': [result(2, 'Brazil')]}

    def before(term):
        if term == 'Alien':
            raise RuntimeError('network down')
    movies.before_search = before
    select(win, 0, 1)
    win.media_file_metadata_lookup()
    run_lookup(win)
    assert titles(win)[:2] == ['Alien', 'Movie 2']


def test_tv_lookup_uses_the_files_own_show(window, media_file, monkeypatch):
    win = window()
    for name in ('Show.Name.S01E01.mkv', 'Show.Name.S01E02.mkv'):
        win.model.append(media_file(name))
    win.open_complete()
    searched = []

    class TV:
        def search(self, term):
            searched.append(term)
            return [{'id': 7, 'name': term}]

        def details(self, tmdb_id):
            return {'id': tmdb_id, 'name': 'Show Name', 'overview': '', 'genres': []}

    class Episode:
        def details(self, show_id, season, episode, append_to_response=None):
            return {'name': f'Episode {episode}', 'overview': '', 'air_date': '2001-01-01',
                    'credits': {'cast': [], 'crew': []}}
    monkeypatch.setattr(tagmkv, 'TV', TV)
    monkeypatch.setattr(tagmkv, 'Episode', Episode)
    select(win, 0, 1)
    win.media_file_metadata_lookup()
    run_lookup(win)
    assert searched == ['Show Name', 'Show Name']
    assert titles(win) == ['Episode 1', 'Episode 2']
