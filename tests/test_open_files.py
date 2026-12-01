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


@pytest.fixture
def movie_dir(tmp_path):
    """A movie folder: two Matroska files, the usual extras, a fake .mkv, and a subfolder with another mkv."""
    folder = tmp_path / 'Movies' / 'P' / 'The Poseidon Adventure (2005)'
    folder.mkdir(parents=True)
    (folder / 'The Poseidon Adventure (2005).mkv').write_bytes(MKV_HEADER)
    (folder / 'Behind the Scenes.mka').write_bytes(MKV_HEADER)
    (folder / 'The Poseidon Adventure (2005).en.srt').write_text('1\n00:00:01,000 --> 00:00:02,000\nHi\n')
    (folder / 'movie.nfo').write_text('<movie/>')
    (folder / 'poster.jpg').write_bytes(b'\xff\xd8\xff\xe0')
    (folder / 'broken.mkv').write_bytes(b'not matroska')
    (folder / 'Extras').mkdir()
    (folder / 'Extras' / 'Trailer.mkv').write_bytes(MKV_HEADER)
    return folder


def test_directory_opens_the_matroska_files_inside_it(movie_dir, caplog):
    with caplog.at_level(logging.WARNING, logger='tagmkv'):
        found = tagmkv.matroska_files([str(movie_dir)])
    assert found == [str(movie_dir / 'Behind the Scenes.mka'), str(movie_dir / 'The Poseidon Adventure (2005).mkv')]
    # Extras, subtitles and the subfolder are skipped without a warning.
    assert caplog.records == []


def test_directory_is_searched_one_level_only(movie_dir):
    assert str(movie_dir / 'Extras' / 'Trailer.mkv') not in tagmkv.matroska_files([str(movie_dir.parent)])
    assert tagmkv.matroska_files([str(movie_dir.parent)]) == []


def test_directory_skips_are_logged_at_debug(movie_dir, caplog):
    with caplog.at_level(logging.DEBUG, logger='tagmkv'):
        tagmkv.matroska_files([str(movie_dir)])
    assert {r.levelno for r in caplog.records} == {logging.DEBUG}
    assert f"Skipping {movie_dir / 'poster.jpg'}: it is not a Matroska file" in caplog.text


def test_empty_directory_gives_nothing_and_no_warning(files, caplog):
    with caplog.at_level(logging.WARNING, logger='tagmkv'):
        assert tagmkv.matroska_files([str(files / 'The Poseidon Adventure (2005)')]) == []
    assert caplog.records == []


def test_directories_and_files_mixed(movie_dir, files):
    found = tagmkv.matroska_files([str(files / 'Blade Runner (1982).mkv'), str(movie_dir)])
    assert found == [str(files / 'Blade Runner (1982).mkv'), str(movie_dir / 'Behind the Scenes.mka'),
                     str(movie_dir / 'The Poseidon Adventure (2005).mkv')]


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


def test_open_files_starts_nothing_without_matroska_files(files, mkvextract):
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


def test_open_files_loads_a_directory(movie_dir, mkvextract):
    window = SimpleNamespace(threadpool=FakeThreadPool(), add_file=lambda progress: None, open_complete=lambda: None,
                             open_file=tagmkv.MainWindow.open_file)
    tagmkv.MainWindow.open_files(window, [str(movie_dir)])
    worker, = window.threadpool.started
    assert worker.args == ([str(movie_dir / 'Behind the Scenes.mka'),
                            str(movie_dir / 'The Poseidon Adventure (2005).mkv')],)


def test_mkvextract_failure_logs_full_path_and_output(media_file, mkvextract, caplog):
    mkvextract.error = subprocess.CalledProcessError(
        2, ['mkvextract'], output='Error: The file could not be opened for reading.\n', stderr='')
    with caplog.at_level(logging.WARNING, logger='tagmkv'):
        mediafile = media_file('Blade Runner (1982).mkv', path='/media/storage/Videos/Movies/B')
    message = caplog.records[-1].getMessage()
    assert message == ("Could not read tags from /media/storage/Videos/Movies/B/Blade Runner (1982).mkv: "
                       "mkvextract exited with status 2: Error: The file could not be opened for reading.")
    assert mediafile.metadata['tags']['title'] == 'Blade Runner'
