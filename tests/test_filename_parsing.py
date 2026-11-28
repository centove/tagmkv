"""MediaFile works out sane default tags from the file name before reading the file's own tags."""
import subprocess

import pytest
from PyQt5.QtCore import QDate, Qt

import tagmkv


@pytest.mark.parametrize('name, title, year', [
    ('Blade Runner (1982).mkv', 'Blade Runner', '1982-01-01'),
    ('Blade Runner [1982].mkv', 'Blade Runner', '1982-01-01'),
    ('The.Matrix.1999.1080p.mkv', 'The Matrix', '1999-01-01'),
    ('The_Matrix_(1999).mkv', 'The Matrix', '1999-01-01'),
    ('The.Matrix.1999.mkv', 'The Matrix', '1999-01-01'),
    ('Blade Runner 1982.mkv', 'Blade Runner', '1982-01-01'),
    ('Movie Title.mkv', 'Movie Title', None),
    # A year at the very start is part of the title, not the release year.
    ('2001 A Space Odyssey (1968).mkv', '2001 A Space Odyssey', '1968-01-01'),
    # Dots are only treated as spaces in scene style names that have no spaces.
    ('Les Misérables & Co. [2012].mkv', 'Les Misérables & Co.', '2012-01-01'),
    ('Amélie (2001) 720p.mkv', 'Amélie', '2001-01-01'),
])
def test_movie(media_file, name, title, year):
    tags = media_file(name).metadata['tags']
    assert tags['title'] == title
    assert tags['media_type'] == '9'
    assert 'show' not in tags and 'season' not in tags and 'episode' not in tags
    if year:
        assert tags['year'] == year
    else:
        assert tags['year'] == QDate.currentDate().toString(Qt.ISODate)


@pytest.mark.parametrize('name, size', [
    ('Amélie (2001) 720p.mkv', '720p'),
    ('The.Matrix.1999.1080p.mkv', '1080p'),
    ('Some Movie - 480i.mkv', '480i'),
    ('Some Movie.mkv', None),
])
def test_size(media_file, name, size):
    assert media_file(name).metadata['tags'].get('size') == size


def test_year_in_the_future_is_not_a_year(media_file):
    tags = media_file('Some Movie (2999).mkv').metadata['tags']
    assert tags['year'] == QDate.currentDate().toString(Qt.ISODate)
    assert '2999' in tags['title']


@pytest.mark.parametrize('name, show, season, episode, title', [
    ('Breaking.Bad.S01E02.Cats.in.the.Bag.mkv', 'Breaking Bad', 1, 2, 'Cats in the Bag'),
    ('the_office_s03e10_A_Benihana_Christmas.mkv', 'the office', 3, 10, 'A Benihana Christmas'),
    ('Doctor Who (2005) - S10E01 - The Pilot.mkv', 'Doctor Who', 10, 1, 'The Pilot'),
    ('Show.S01E01.mkv', 'Show', 1, 1, ''),
    ('Star.Trek.S001E100.mkv', 'Star Trek', 1, 100, ''),
    ('Show Name - S02E05 - Café & Crème.mkv', 'Show Name', 2, 5, 'Café & Crème'),
])
def test_tv_episode(media_file, name, show, season, episode, title):
    mediafile = media_file(name)
    tags = mediafile.metadata['tags']
    assert tags['show'] == show
    assert tags['season'] == season
    assert tags['episode'] == episode
    assert tags['title'] == title
    assert tags['media_type'] == '10'
    assert mediafile.is_tvshow()


def test_file_details(media_file):
    mediafile = media_file('Blade Runner (1982).mkv', path='/srv/films')
    metadata = mediafile.metadata
    assert metadata['file_path'] == '/srv/films'
    assert metadata['file_name'] == 'Blade Runner (1982).mkv'
    assert metadata['container'] == '.mkv'
    assert metadata['tags']['cast'] == [] and metadata['tags']['crew'] == [] and metadata['tags']['genres'] == []
    assert not mediafile.changes


def test_reads_tags_with_mkvextract(media_file, mkvextract):
    mediafile = media_file('Blade Runner (1982).mkv')
    cmd = mkvextract.calls[0]
    assert cmd[:4] == ['mkvextract', mediafile.file, 'tags', '--global-tags']
    assert cmd[-1].endswith('.xml')


@pytest.mark.parametrize('error', [
    OSError('mkvextract not found'),
    subprocess.CalledProcessError(2, 'mkvextract'),
])
def test_mkvextract_failure_keeps_filename_defaults(media_file, mkvextract, error):
    mkvextract.error = error
    tags = media_file('Blade Runner (1982).mkv').metadata['tags']
    assert tags['title'] == 'Blade Runner'


@pytest.mark.parametrize('job, tag', [
    ('Director', 'DIRECTOR'),
    ('Written By', 'WRITTEN_BY'),
    ('Casting', '_CASTING'),
    ('Visual Effects Supervisor', '_VISUAL_EFFECTS_SUPERVISOR'),
    ('Stunt Co-ordinator', '_STUNT_CO_ORDINATOR'),
])
def test_crew_tag_name(job, tag):
    assert tagmkv.crew_tag_name(job) == tag
