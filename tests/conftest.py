"""
Shared test setup. The tests import tagmkv.py directly, so they need PyQt5 and tmdbv3api installed, but they do not
need a display, a network connection to TMDB, or mkvtoolnix: no window is created, TMDB is never called, and
mkvextract is replaced with a stub.
"""
import gc
import os
import sys

import pytest

# Qt must not look for a display, even if something creates a widget by accident.
os.environ.setdefault('QT_QPA_PLATFORM', 'offscreen')
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import tagmkv  # noqa: E402
from PyQt5.QtCore import QSettings  # noqa: E402


@pytest.fixture(autouse=True)
def isolated_settings(tmp_path, monkeypatch):
    """Keep the tests away from the real TMDB key: no TMDB_API_KEY, and settings saved under tmp_path."""
    monkeypatch.delenv('TMDB_API_KEY', raising=False)
    QSettings.setPath(QSettings.IniFormat, QSettings.UserScope, str(tmp_path / 'config'))
    return tmp_path / 'config'


@pytest.fixture(autouse=True)
def collect_qt_garbage():
    """
    Collect each test's garbage on the GUI thread when it ends. A closed window left in a reference cycle is otherwise
    freed by whichever thread next triggers Python's garbage collector, and a later test that reads files on worker
    threads can then delete Qt widgets off the GUI thread, which crashes Qt.
    """
    yield
    gc.collect()


@pytest.fixture
def mkvextract(monkeypatch):
    """
    Replace mkvextract with a stub. Set `stub.xml` to the tag XML the "file" holds (bytes or str), or leave it None to
    behave like a file with no tags. `stub.calls` records each command line.
    """
    class Stub:
        xml = None
        error = None
        calls = []

        def __call__(self, cmd, **kwargs):
            self.calls.append(cmd)
            if self.error:
                raise self.error
            assert cmd[0] == 'mkvextract' and cmd[2] == 'tags'
            out = cmd[-1]
            data = self.xml or b''
            if isinstance(data, str):
                data = data.encode('utf-8')
            with open(out, 'wb') as f:
                f.write(data)

    # Model a stable file and segment in tests that replace the MKVToolNix programs.
    real_version = tagmkv.file_version
    monkeypatch.setattr(tagmkv, 'file_version', lambda path: real_version(path) or (1, 2, 3, 4, 5))
    monkeypatch.setattr(tagmkv, 'segment_info', lambda tool, path: ('test-uid', None))
    stub = Stub()
    stub.calls = []
    monkeypatch.setattr(tagmkv.subprocess, 'run', stub)
    return stub


@pytest.fixture
def media_file(mkvextract):
    """Make a MediaFile from a file name alone, as if the file had no tags in it."""
    def make(name, path='/media/videos'):
        return tagmkv.MediaFile(os.path.join(path, name))
    return make
