"""
Opening files in the background: the folder search, the Matroska check and tag reading run in a Worker, files are
listed as they are read, and a load can be cancelled. Loads run synchronously here (the `tmdb` fixture collects the
workers and `tmdb.run()` runs them), except for one test that uses a real thread.
"""
import gc
import logging
import threading
import time

import pytest

from PyQt5.QtCore import QThreadPool

import tagmkv
from test_open_files import MKV_HEADER, files, movie_dir  # noqa: F401  (shared fixtures)
from test_settings import app, tmdb, window  # noqa: F401  (shared fixtures)


class Progress:
    """Stands in for the Worker's progress signal."""
    def __init__(self):
        self.events = []

    def emit(self, event):
        self.events.append(event)


def file_names(win):
    return [m.metadata['file_name'] for m in win.model.mediafiles]


def test_load_reports_the_total_then_each_file(movie_dir, mkvextract):
    progress = Progress()
    result = tagmkv.load_media_files([str(movie_dir)], progress)
    assert result == (2, 2, False)
    first, second = str(movie_dir / 'Behind the Scenes.mka'), str(movie_dir / 'The Poseidon Adventure (2005).mkv')
    events = [event if event[0] != 'loaded' else ('loaded', event[1].file, event[2], event[3])
              for event in progress.events]
    assert events == [('found', 2),
                      ('examining', first, 1, 2), ('loaded', first, 1, 2),
                      ('examining', second, 2, 2), ('loaded', second, 2, 2)]


def test_load_stops_between_files_when_cancelled(movie_dir, mkvextract):
    progress = Progress()
    # Cancel as soon as the first file has been read.
    result = tagmkv.load_media_files([str(movie_dir)], progress, cancelled=lambda: len(progress.events) > 1)
    assert result == (1, 2, True)
    assert len(mkvextract.calls) == 1


def test_cancelled_search_reads_nothing(movie_dir, mkvextract):
    progress = Progress()
    assert tagmkv.load_media_files([str(movie_dir)], progress, cancelled=lambda: True) == (0, 0, True)
    assert progress.events == []
    assert mkvextract.calls == []


def test_open_files_leaves_the_work_to_the_worker(window, tmdb, movie_dir, mkvextract, monkeypatch):
    win = window()
    searched = []
    real_search = tagmkv.matroska_files
    monkeypatch.setattr(tagmkv, 'matroska_files', lambda *args: searched.append(args) or real_search(*args))
    win.open_files([str(movie_dir)])
    # Nothing searched or read yet: that happens in the worker, not in open_files.
    assert searched == [] and mkvextract.calls == []
    assert win.is_loading()
    assert not win.load_progress_bar.isHidden() and not win.load_cancel_button.isHidden()
    tmdb.run()
    assert file_names(win) == ['Behind the Scenes.mka', 'The Poseidon Adventure (2005).mkv']
    assert not win.is_loading()
    assert win.load_progress_bar.isHidden() and win.load_cancel_button.isHidden()
    assert win.statusbar.currentMessage() == 'Opened 2 file(s).'


def test_first_file_is_selected_as_it_arrives(window, tmdb, movie_dir, mkvextract):
    win = window()
    win.open_files([str(movie_dir)])
    tmdb.run()
    assert win.current_media_file() is win.model.mediafiles[0]


def test_no_matroska_files_says_so(window, tmdb, files, mkvextract):
    win = window()
    win.open_files([str(files / 'notes.txt'), str(files / 'The Poseidon Adventure (2005)')])
    tmdb.run()
    assert win.model.mediafiles == []
    assert win.statusbar.currentMessage() == 'No Matroska files found.'


def test_open_during_a_load_waits_for_it(window, tmdb, files, movie_dir, mkvextract):
    win = window()
    win.open_files([str(movie_dir)])
    win.open_files([str(files / 'Blade Runner (1982).mkv')])
    assert len(tmdb.workers) == 1
    tmdb.run()
    assert file_names(win) == ['Behind the Scenes.mka', 'The Poseidon Adventure (2005).mkv', 'Blade Runner (1982).mkv']
    assert not win.is_loading()


def test_cancel_stops_the_load_and_drops_queued_opens(window, tmdb, files, movie_dir, mkvextract):
    win = window()
    win.open_files([str(movie_dir)])
    win.open_files([str(files / 'Blade Runner (1982).mkv')])
    assert win.cancel_load() is True
    assert not win.load_cancel_button.isEnabled()
    tmdb.run()
    assert win.model.mediafiles == []
    assert mkvextract.calls == []
    assert not win.is_loading() and win.pending_opens == []
    assert win.cancel_load() is False


def test_a_failed_load_is_reported_and_cleared(window, tmdb, movie_dir, monkeypatch, caplog):
    def broken(paths, progress_callback, cancelled):
        raise RuntimeError('disk on fire')
    monkeypatch.setattr(tagmkv, 'load_media_files', broken)
    win = window()
    win.open_files([str(movie_dir)])
    tmdb.run()
    assert win.statusbar.currentMessage() == 'Opening files failed: disk on fire'
    assert not win.is_loading() and win.load_progress_bar.isHidden()
    assert 'Traceback' in caplog.text


def test_files_arrive_on_the_gui_thread_from_a_real_worker(app, movie_dir, mkvextract, monkeypatch):
    """Run the load in a real QThreadPool: the work happens off the GUI thread, the progress slots run on it."""
    worked_in, slots_in, done = [], [], []
    real_init = tagmkv.MediaFile.__init__

    def init(self, file):
        worked_in.append(threading.current_thread())
        real_init(self, file)

    pool = QThreadPool()
    worker = tagmkv.Worker(tagmkv.load_media_files, [str(movie_dir)], progress_callback=True)
    worker.signals.progress.connect(lambda event: slots_in.append(threading.current_thread()))
    worker.signals.finished.connect(lambda: done.append(True))
    monkeypatch.setattr(tagmkv.MediaFile, '__init__', init)
    pool.start(worker)
    deadline = time.monotonic() + 10
    while not done and time.monotonic() < deadline:
        app.processEvents()
        time.sleep(0.01)
    pool.waitForDone()
    assert done
    assert len(worked_in) == 2 and threading.main_thread() not in worked_in
    # found, then examining and loaded for each file.
    assert len(slots_in) == 5 and set(slots_in) == {threading.main_thread()}


def test_a_new_window_has_no_load_running(window, tmdb):
    win = window()
    assert not win.is_loading()
    assert win.load_progress_bar.isHidden() and win.load_cancel_button.isHidden()


def test_nothing_to_open_starts_no_load(window, tmdb, mkvextract):
    """Started with no files on the command line (or only blank arguments): no worker, no progress bar."""
    win = window()
    for nothing in (None, [], [''], ['  ']):
        win.open_files(nothing)
        assert tmdb.workers == []
        assert not win.is_loading()
        assert win.load_progress_bar.isHidden() and win.load_cancel_button.isHidden()
    assert win.statusbar.currentMessage() == ''


@pytest.fixture
def real_window(app, monkeypatch):
    """A main window with real thread pools (no TMDB key, so no TMDB task), as started with no files."""
    monkeypatch.setattr(tagmkv, 'load_api_key', lambda: None)
    monkeypatch.setattr(tagmkv.MainWindow, 'prompt_api_key', lambda self, message=None: None)
    monkeypatch.setattr(tagmkv.MainWindow, 'load_genres', lambda self, name: [])
    win = tagmkv.MainWindow()
    yield win
    win.close()


def wait_for_load(app, win, seconds=10):
    deadline = time.monotonic() + seconds
    while win.is_loading() and time.monotonic() < deadline:
        app.processEvents()
        gc.collect()
        time.sleep(0.01)
    app.processEvents()


def test_open_after_a_no_file_start_loads_the_file(app, real_window, files, mkvextract, caplog):
    """Started with no files, then a file opened from the dialog: it loads, and isn't queued behind anything."""
    win = real_window
    win.open_files([])
    assert not win.is_loading()
    with caplog.at_level(logging.INFO, logger='tagmkv'):
        win.open_files([str(files / 'Blade Runner (1982).mkv')])
        wait_for_load(app, win)
    assert 'Already opening files' not in caplog.text
    assert file_names(win) == ['Blade Runner (1982).mkv']
    assert not win.is_loading() and win.load_worker is None
    assert win.load_progress_bar.isHidden() and win.load_cancel_button.isHidden()


def test_a_load_that_finds_nothing_clears_the_busy_state(app, real_window, files, mkvextract):
    win = real_window
    win.open_files([str(files / 'notes.txt')])
    wait_for_load(app, win)
    assert not win.is_loading() and win.load_progress_bar.isHidden()
    assert win.statusbar.currentMessage() == 'No Matroska files found.'
    # And the next open goes straight through.
    win.open_files([str(files / 'Blade Runner (1982).mkv')])
    wait_for_load(app, win)
    assert file_names(win) == ['Blade Runner (1982).mkv']


def test_a_busy_tmdb_task_does_not_hold_up_a_load(app, real_window, files, mkvextract):
    """Fill the shared pool with tasks that block, as TMDB can on a slow network: the load still runs."""
    win = real_window
    release = threading.Event()
    blockers = [tagmkv.Worker(lambda progress_callback: release.wait(10), progress_callback=None)
                for _ in range(win.threadpool.maxThreadCount())]
    for blocker in blockers:
        win.threadpool.start(blocker)
    try:
        win.open_files([str(files / 'Blade Runner (1982).mkv')])
        wait_for_load(app, win, seconds=5)
        assert file_names(win) == ['Blade Runner (1982).mkv']
    finally:
        release.set()
        win.threadpool.waitForDone()


def test_status_bar_shows_the_file_being_examined(window, tmdb, movie_dir, mkvextract, monkeypatch):
    win = window()
    shown = []
    real_init = tagmkv.MediaFile.__init__

    def init(self, file):
        # What the status bar says while this file's tags are read.
        # (The label itself may hold a shortened copy, depending on the font.)
        shown.append((win.examining_text, win.load_file_label.isHidden()))
        real_init(self, file)

    monkeypatch.setattr(tagmkv.MediaFile, '__init__', init)
    win.open_files([str(movie_dir)])
    tmdb.run()
    assert shown == [('Examining Behind the Scenes.mka', False),
                     ('Examining The Poseidon Adventure (2005).mkv', False)]
    # Cleared and hidden once the load is done.
    assert win.examining_text == '' and win.load_file_label.text() == '' and win.load_file_label.isHidden()


def test_examining_shows_the_name_without_the_folder(window, tmdb):
    win = window()
    win.show_examining('/media/storage/Videos/Movies/B/Blade Runner (1982).mkv')
    assert win.examining_text == 'Examining Blade Runner (1982).mkv'
    metrics = win.load_file_label.fontMetrics()
    assert win.load_file_label.text() == metrics.elidedText(win.examining_text, tagmkv.Qt.ElideMiddle,
                                                            win.load_file_label.maximumWidth())
    assert win.load_file_label.toolTip() == '/media/storage/Videos/Movies/B/Blade Runner (1982).mkv'


def test_a_long_name_is_shortened_to_fit(window, tmdb):
    win = window()
    name = 'A Very Long Movie Title ' * 20 + '(1999).mkv'
    win.show_examining('/media/' + name)
    text = win.load_file_label.text()
    assert win.examining_text == 'Examining ' + name
    assert '\u2026' in text and text.endswith('.mkv')
    assert win.load_file_label.fontMetrics().horizontalAdvance(text) <= win.load_file_label.maximumWidth()


def test_examining_label_is_cleared_when_cancelled(window, tmdb, movie_dir, mkvextract):
    win = window()
    win.open_files([str(movie_dir)])
    win.load_progress(('examining', str(movie_dir / 'Behind the Scenes.mka'), 1, 2))
    assert not win.load_file_label.isHidden()
    win.cancel_load()
    tmdb.run()
    assert win.load_file_label.text() == '' and win.load_file_label.isHidden()
