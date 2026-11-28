"""
First run, with no cached genre lists: the main window must not need TMDB before the worker thread has started it.
Uses Qt's offscreen platform, so no display is needed, and stubs TMDB, so no network is needed.
"""
import pytest
from PyQt5.QtWidgets import QApplication

import tagmkv

TV = [{'id': 18, 'name': 'Drama'}]
MOVIES = [{'id': 878, 'name': 'Science Fiction'}]


@pytest.fixture
def app():
    return QApplication.instance() or QApplication([])


@pytest.fixture
def first_run(monkeypatch):
    """No genre cache, TMDB stubbed, and a Worker that is held back until the test runs it."""
    saved = {}
    workers = []

    class Worker:
        def __init__(self, fn, *args, **kwargs):
            self.fn, self.args, self.kwargs = fn, args, kwargs
            self.signals = tagmkv.WorkerSignals()
            workers.append(self)

    class Genre:
        def tv_list(self):
            return TV

        def movie_list(self):
            return MOVIES

    class Configuration:
        def info(self):
            return {'images': {}}

    monkeypatch.setenv('TMDB_API_KEY', 'test-key')
    monkeypatch.setattr(tagmkv, 'Worker', Worker)
    monkeypatch.setattr(tagmkv, 'TMDb', lambda: type('TMDb', (), {})())
    monkeypatch.setattr(tagmkv, 'Configuration', Configuration)
    monkeypatch.setattr(tagmkv, 'Genre', Genre)
    monkeypatch.setattr(tagmkv.QThreadPool, 'start', lambda self, worker: None)
    monkeypatch.setattr(tagmkv.MainWindow, 'load_genres', lambda self, name: saved.get(name))
    monkeypatch.setattr(tagmkv.MainWindow, 'save_genres', lambda self, name, genres: saved.__setitem__(name, genres))
    return workers, saved


def test_window_opens_before_tmdb_is_ready(app, first_run):
    workers, saved = first_run
    win = tagmkv.MainWindow()
    assert win.tmdb is None
    assert win.tv_genres is None and win.movie_genres is None
    assert not win.media_file_metadata_lookup_btn.isEnabled()

    # Now let the worker run, as the thread pool would.
    worker = workers[0]
    worker.fn(*worker.args, **worker.kwargs)
    win.tmdb_complete()
    assert win.tmdb is not None
    assert win.tv_genres == TV and win.movie_genres == MOVIES
    assert saved == {'tv_genres': TV, 'movie_genres': MOVIES}
    assert win.media_file_metadata_lookup_btn.isEnabled()
    win.close()


def test_cached_genres_are_used_without_tmdb(app, first_run):
    workers, saved = first_run
    saved.update(tv_genres=[{'id': 1, 'name': 'Cached'}], movie_genres=[{'id': 2, 'name': 'Cached'}])
    win = tagmkv.MainWindow()
    assert win.tv_genres == [{'id': 1, 'name': 'Cached'}]
    worker = workers[0]
    worker.fn(*worker.args, **worker.kwargs)
    assert win.tv_genres == [{'id': 1, 'name': 'Cached'}]
    win.close()
