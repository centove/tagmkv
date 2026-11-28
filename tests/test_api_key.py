"""
The TMDB API key: where it is read from and saved to, and the dialog that asks for it when there is none or TMDB
turns it down. Uses Qt's offscreen platform and stubs TMDB, so no display or network is needed. The worker runs in
the test's own thread, so its signals are delivered straight away.
"""
import pytest
from PyQt5.QtWidgets import QApplication, QDialog, QDialogButtonBox

import tagmkv
from tagmkv import TMDbException

TV = [{'id': 18, 'name': 'Drama'}]
MOVIES = [{'id': 878, 'name': 'Science Fiction'}]
GOOD_KEY = 'good-key'


@pytest.fixture
def app():
    return QApplication.instance() or QApplication([])


@pytest.fixture
def tmdb(monkeypatch):
    """
    TMDB stubbed: GOOD_KEY works and any other key is refused the way TMDB refuses it. Set `tmdb.error` to fail every
    request with that instead. Workers are collected in `tmdb.workers` rather than started; `tmdb.run()` runs them.
    """
    class Stub:
        error = None
        key = None
        workers = []
        keys = []

        def run(self):
            while self.workers:
                self.workers.pop(0).run()

    stub = Stub()
    stub.workers, stub.keys = [], []

    class TMDb:
        # Like tmdbv3api, the key is global rather than kept on the instance.
        api_key = property(lambda self: stub.key, lambda self, key: setattr(stub, 'key', key))

    class Configuration:
        def info(self):
            stub.keys.append(stub.key)
            if stub.error:
                raise stub.error
            if stub.key != GOOD_KEY:
                raise TMDbException('Invalid API key: You must be granted a valid key.')
            return {'images': {}}

    class Genre:
        def tv_list(self):
            return TV

        def movie_list(self):
            return MOVIES

    saved = {}
    monkeypatch.setattr(tagmkv, 'TMDb', TMDb)
    monkeypatch.setattr(tagmkv, 'Configuration', Configuration)
    monkeypatch.setattr(tagmkv, 'Genre', Genre)
    monkeypatch.setattr(tagmkv.QThreadPool, 'start', lambda self, worker: stub.workers.append(worker))
    monkeypatch.setattr(tagmkv.MainWindow, 'load_genres', lambda self, name: saved.get(name))
    monkeypatch.setattr(tagmkv.MainWindow, 'save_genres', lambda self, name, genres: saved.__setitem__(name, genres))
    return stub


@pytest.fixture
def dialog(monkeypatch):
    """
    Answer the key dialog without showing it. Put the keys to type in `dialog.answers`, None for Cancel. Each time it
    is shown, the message it was shown with is added to `dialog.messages`.
    """
    class Answers:
        answers = []
        messages = []

    answers = Answers()
    answers.answers, answers.messages = [], []

    def exec_(self):
        answers.messages.append(self.message.text() if self.message.isVisibleTo(self) else None)
        assert answers.answers, 'key dialog shown more often than the test expected'
        key = answers.answers.pop(0)
        if key is None:
            return QDialog.Rejected
        self.key_edit.setText(key)
        return QDialog.Accepted

    monkeypatch.setattr(tagmkv.ApiKeyDialog, 'exec_', exec_)
    return answers


# Where the key is read from and saved to.

def test_no_key_anywhere():
    assert tagmkv.load_api_key() is None


def test_saved_key_is_loaded():
    tagmkv.save_api_key('saved-key')
    assert tagmkv.load_api_key() == 'saved-key'


def test_environment_wins_over_saved_key(monkeypatch):
    tagmkv.save_api_key('saved-key')
    monkeypatch.setenv('TMDB_API_KEY', ' env-key ')
    assert tagmkv.load_api_key() == 'env-key'


def test_blank_environment_falls_back_to_saved_key(monkeypatch):
    tagmkv.save_api_key('saved-key')
    monkeypatch.setenv('TMDB_API_KEY', '  ')
    assert tagmkv.load_api_key() == 'saved-key'


def test_saved_key_is_in_the_user_config(isolated_settings):
    tagmkv.save_api_key('saved-key')
    assert (isolated_settings / 'tagmkv' / 'tagmkv.ini').read_text().count('saved-key') == 1


def test_key_errors_are_told_apart():
    assert tagmkv.is_api_key_error(TMDbException('Invalid API key: You must be granted a valid key.'))
    assert not tagmkv.is_api_key_error(TMDbException('Rate limit reached. Try again in 3 seconds.'))
    assert not tagmkv.is_api_key_error(ConnectionError('Invalid API key'))


# The dialog itself.

def test_ok_needs_a_key(app):
    d = tagmkv.ApiKeyDialog()
    ok = d.buttons.button(QDialogButtonBox.Ok)
    assert not ok.isEnabled()
    d.key_edit.setText('   ')
    assert not ok.isEnabled()
    d.key_edit.setText('  abc  ')
    assert ok.isEnabled()
    assert d.api_key() == 'abc'


def test_dialog_shows_why_it_is_asking(app):
    assert not tagmkv.ApiKeyDialog().message.isVisibleTo(None)
    d = tagmkv.ApiKeyDialog(message='TMDB did not accept the key')
    assert d.message.text() == 'TMDB did not accept the key'
    assert d.message.isVisibleTo(d)


# Startup.

def test_saved_key_starts_tmdb_without_asking(app, tmdb, dialog):
    tagmkv.save_api_key(GOOD_KEY)
    win = tagmkv.MainWindow()
    app.processEvents()
    tmdb.run()
    assert dialog.messages == []
    assert tmdb.keys == [GOOD_KEY]
    assert win.tmdb is not None and win.tv_genres == TV and win.movie_genres == MOVIES
    assert win.media_file_metadata_lookup_btn.isEnabled()
    win.close()


def test_no_key_asks_then_resumes_and_saves_it(app, tmdb, dialog):
    dialog.answers = [GOOD_KEY]
    win = tagmkv.MainWindow()
    assert tmdb.workers == []  # Nothing to start TMDB with yet.
    app.processEvents()  # The window is up, now it asks.
    assert dialog.messages == ['No TMDB API key was found.']
    assert tagmkv.load_api_key() is None  # Not saved until TMDB takes it.
    tmdb.run()
    assert tmdb.keys == [GOOD_KEY]
    assert win.tmdb is not None and win.tv_genres == TV and win.movie_genres == MOVIES
    assert win.media_file_metadata_lookup_btn.isEnabled()
    assert tagmkv.load_api_key() == GOOD_KEY
    win.close()


def test_cancel_leaves_lookups_off(app, tmdb, dialog):
    dialog.answers = [None]
    win = tagmkv.MainWindow()
    app.processEvents()
    assert tmdb.workers == []
    assert win.tmdb is None
    assert not win.media_file_metadata_lookup_btn.isEnabled()
    assert 'lookups are off' in win.statusbar.currentMessage()
    assert tagmkv.load_api_key() is None
    win.close()


def test_key_can_be_set_from_the_menu_after_cancel(app, tmdb, dialog):
    dialog.answers = [None, GOOD_KEY]
    win = tagmkv.MainWindow()
    app.processEvents()
    assert win.actionSetApiKey in win.menuFile.actions()
    win.actionSetApiKey.trigger()
    assert dialog.messages == ['No TMDB API key was found.', None]
    tmdb.run()
    assert win.media_file_metadata_lookup_btn.isEnabled()
    assert tagmkv.load_api_key() == GOOD_KEY
    win.close()


def test_refused_key_asks_again(app, tmdb, dialog):
    dialog.answers = ['typo', GOOD_KEY]
    win = tagmkv.MainWindow()
    app.processEvents()
    tmdb.run()  # 'typo' is refused, which asks again, and the good key's worker runs too.
    assert tmdb.keys == ['typo', GOOD_KEY]
    assert len(dialog.messages) == 2 and 'did not accept the key' in dialog.messages[1]
    assert win.tmdb is not None
    assert win.media_file_metadata_lookup_btn.isEnabled()
    assert tagmkv.load_api_key() == GOOD_KEY  # The refused key is never saved.
    win.close()


def test_refused_saved_key_asks_and_cancel_keeps_it(app, tmdb, dialog):
    tagmkv.save_api_key('revoked')
    dialog.answers = [None]
    win = tagmkv.MainWindow()
    tmdb.run()
    assert len(dialog.messages) == 1 and 'did not accept the key' in dialog.messages[0]
    assert win.tmdb is None
    assert not win.media_file_metadata_lookup_btn.isEnabled()
    assert tagmkv.load_api_key() == 'revoked'
    win.close()


def test_network_failure_warns_without_asking_for_a_key(app, tmdb, dialog, monkeypatch):
    warnings = []
    monkeypatch.setattr(tagmkv.QMessageBox, 'warning', lambda *args: warnings.append(args))
    tmdb.error = ConnectionError('Name or service not known')
    tagmkv.save_api_key(GOOD_KEY)
    win = tagmkv.MainWindow()
    tmdb.run()
    assert dialog.messages == []
    assert len(warnings) == 1 and 'Name or service not known' in warnings[0][2]
    assert win.tmdb is None
    assert not win.media_file_metadata_lookup_btn.isEnabled()
    win.close()
