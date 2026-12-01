"""Opening files: only Matroska files reach mkvextract, and skipped or failed files are logged with their full path."""
import logging
import os
import subprocess
from types import SimpleNamespace

import pytest

import tagmkv

MKV_HEADER = tagmkv.EBML_MAGIC + b'\x9f\x42\x86\x81\x01'


@pytest.fixture
def files(tmp_path):
    """A folder like a movie library: an mkv, a non-Matroska file named .mkv, a text file and a movie directory."""
    (tmp_path / 'Blade Runner (1982).mkv').write_bytes(MKV_HEADER + b'\0' * 64)
    (tmp_path / 'Fake (2000).mkv').write_bytes(b'RIFF....AVI LIST')
    (tmp_path / 'notes.txt').write_text('hello')
    (tmp_path / 'The Poseidon Adventure (2005)').mkdir()
    (tmp_path / 'empty.mkv').write_bytes(b'')
    return tmp_path


def test_matroska_file_is_accepted(files):
    assert tagmkv.matroska_problem(str(files / 'Blade Runner (1982).mkv')) is None


def test_webm_header_is_accepted(tmp_path):
    path = tmp_path / 'clip.webm'
    path.write_bytes(MKV_HEADER)
    assert tagmkv.matroska_problem(str(path)) is None


@pytest.mark.parametrize('name, problem', [
    ('The Poseidon Adventure (2005)', 'directory'),
    ('Fake (2000).mkv', 'not a Matroska file'),
    ('notes.txt', 'not a Matroska file'),
    ('empty.mkv', 'not a Matroska file'),
    ('missing.mkv', 'does not exist'),
])
def test_non_matroska_paths_are_rejected(files, name, problem):
    assert problem in tagmkv.matroska_problem(str(files / name))


def test_matroska_files_keeps_only_matroska_and_logs_the_rest(files, caplog):
    paths = [str(files / name) for name in
             ('The Poseidon Adventure (2005)', 'Blade Runner (1982).mkv', 'Fake (2000).mkv', 'notes.txt')]
    with caplog.at_level(logging.WARNING, logger='tagmkv'):
        found = tagmkv.matroska_files(paths)
    assert found == [str(files / 'Blade Runner (1982).mkv')]
    skipped = [r.getMessage() for r in caplog.records]
    assert len(skipped) == 2
    assert f"Skipping {files / 'Fake (2000).mkv'}: it is not a Matroska file" in skipped


def test_directories_are_skipped_without_a_warning(files, caplog):
    with caplog.at_level(logging.DEBUG, logger='tagmkv'):
        found = tagmkv.matroska_files([str(files / 'The Poseidon Adventure (2005)')])
    assert found == []
    assert [r.levelno for r in caplog.records] == [logging.DEBUG]
    assert str(files / 'The Poseidon Adventure (2005)') in caplog.text


def test_relative_paths_are_made_absolute(files, monkeypatch, caplog):
    monkeypatch.chdir(files)
    with caplog.at_level(logging.WARNING, logger='tagmkv'):
        found = tagmkv.matroska_files(['Blade Runner (1982).mkv', 'notes.txt'])
    assert found == [str(files / 'Blade Runner (1982).mkv')]
    assert str(files / 'notes.txt') in caplog.text


class FakeThreadPool:
    def __init__(self):
        self.started = []

    def start(self, worker):
        self.started.append(worker)


def test_open_files_never_hands_directories_to_mkvextract(files, mkvextract):
    window = SimpleNamespace(threadpool=FakeThreadPool(), add_file=lambda progress: None, open_complete=lambda: None,
                             open_file=tagmkv.MainWindow.open_file)
    tagmkv.MainWindow.open_files(window, [str(files / 'The Poseidon Adventure (2005)'), str(files / 'notes.txt')])
    assert window.threadpool.started == []
    assert mkvextract.calls == []


def test_open_files_opens_only_the_matroska_files(files, mkvextract):
    window = SimpleNamespace(threadpool=FakeThreadPool(), add_file=lambda progress: None, open_complete=lambda: None,
                             open_file=tagmkv.MainWindow.open_file)
    tagmkv.MainWindow.open_files(window, [str(files / 'The Poseidon Adventure (2005)'),
                                          str(files / 'Blade Runner (1982).mkv')])
    worker, = window.threadpool.started
    assert worker.args == ([str(files / 'Blade Runner (1982).mkv')],)


def test_mkvextract_failure_logs_full_path_and_output(media_file, mkvextract, caplog):
    mkvextract.error = subprocess.CalledProcessError(
        2, ['mkvextract'], output='Error: The file could not be opened for reading.\n', stderr='')
    with caplog.at_level(logging.WARNING, logger='tagmkv'):
        mediafile = media_file('Blade Runner (1982).mkv', path='/media/storage/Videos/Movies/B')
    message = caplog.records[-1].getMessage()
    assert message == ("Could not read tags from /media/storage/Videos/Movies/B/Blade Runner (1982).mkv: "
                       "mkvextract exited with status 2: Error: The file could not be opened for reading.")
    assert mediafile.metadata['tags']['title'] == 'Blade Runner'
