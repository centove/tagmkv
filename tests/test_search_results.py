"""
The TMDB search results dialog must open with base PyQt5 alone: QtWebKit is not installed on many systems (Debian and
Ubuntu's system PyQt5 among them). The poster is loaded on a worker thread into a plain QLabel.
Uses Qt's offscreen platform and a file:// poster URL, so no display or network is needed.
"""
import builtins
import os

import pytest
from PyQt5.QtCore import QEventLoop, QTimer, QUrl
from PyQt5.QtGui import QColor, QPixmap
from PyQt5.QtWidgets import QApplication, QLabel

import tagmkv

RESULTS = [
    {'title': 'First', 'original_title': 'First', 'release_date': '2001-02-03', 'overview': 'One.', 'poster_path': '/a.png'},
    {'title': 'Second', 'original_title': 'Second', 'release_date': '2004-05-06', 'overview': 'Two.', 'poster_path': None},
]


@pytest.fixture
def app():
    return QApplication.instance() or QApplication([])


@pytest.fixture
def no_webkit(monkeypatch):
    """Make any QtWebKit import fail, as it does on a system without it."""
    real_import = builtins.__import__

    def fake_import(name, *args, **kwargs):
        if 'QtWebKit' in name:
            raise ModuleNotFoundError("No module named %r" % name)
        return real_import(name, *args, **kwargs)
    monkeypatch.setattr(builtins, '__import__', fake_import)


@pytest.fixture
def poster_dir(tmp_path, monkeypatch):
    pixmap = QPixmap(92, 138)
    pixmap.fill(QColor('red'))
    (tmp_path / 'w185').mkdir()
    assert pixmap.save(str(tmp_path / 'w185' / 'a.png'))

    class Configuration:
        def info(self):
            return {'images': {'secure_base_url': QUrl.fromLocalFile(str(tmp_path)).toString() + '/'}}
    monkeypatch.setattr(tagmkv, 'Configuration', Configuration)
    return tmp_path


def wait_for_poster(dialog, timeout=5000):
    loop = QEventLoop()
    QTimer.singleShot(timeout, loop.quit)
    timer = QTimer()
    timer.timeout.connect(lambda: dialog.poster_reply is None and loop.quit())
    timer.start(10)
    loop.exec_()
    timer.stop()


def test_dialog_opens_without_webkit(app, no_webkit, poster_dir):
    dialog = tagmkv.SearchResults(RESULTS, tmdb=None)
    assert isinstance(dialog.Poster, QLabel)
    assert dialog.Name.text() == 'First'
    wait_for_poster(dialog)
    assert dialog.Poster.pixmap() is not None and not dialog.Poster.pixmap().isNull()
    dialog.close()


def test_selecting_a_result_without_poster_clears_it(app, poster_dir):
    dialog = tagmkv.SearchResults(RESULTS, tmdb=None)
    wait_for_poster(dialog)
    dialog.ResultsList.setCurrentRow(1)
    assert dialog.Name.text() == 'Second'
    assert dialog.Poster.pixmap() is None or dialog.Poster.pixmap().isNull()
    dialog.close()


@pytest.mark.parametrize('ui', ['tmdb_lookup_results.ui', 'tv_lookup_results.ui'])
def test_ui_files_do_not_use_webkit(ui):
    with open(os.path.join(tagmkv.APP_DIR, 'ui', ui)) as f:
        assert 'QWebView' not in f.read()
