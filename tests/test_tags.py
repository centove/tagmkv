"""The global tags GenerateXML writes, and reading them back the way analyze_file does."""
import lxml.etree as ET
import pytest

import tagmkv


def parse(xml):
    assert xml.startswith(b"<?xml version='1.0' encoding='UTF-8'?>")
    assert b'<!DOCTYPE Tags SYSTEM "matroskatags.dtd">' in xml
    return ET.fromstring(xml)


def level(root, value):
    """The one Tag element at the given TargetTypeValue."""
    tags = [tag for tag in root.findall('Tag') if tag.findtext('Targets/TargetTypeValue') == str(value)]
    assert len(tags) == 1, f"expected one tag at level {value}, found {len(tags)}"
    return tags[0]


def simple(tag, name):
    """Values of the SimpleTags with this name directly under tag."""
    return [s.findtext('String') for s in tag.findall('Simple') if s.findtext('Name') == name]


def fill(mediafile, **tags):
    mediafile.metadata['tags'].update(tags)
    return mediafile


MOVIE_TAGS = dict(
    title='Blade Runner',
    subtitle='The Final Cut',
    description='A blade runner must pursue and terminate four replicants.',
    date_released='1982-06-25',
    genres=['Science Fiction', 'Drama', 'Thriller'],
    tmdb='movie/78',
    cast=[{'actor': 'Harrison Ford', 'character': 'Rick Deckard'},
          {'actor': 'Rutger Hauer', 'character': 'Roy Batty'}],
    crew=[{'job': 'DIRECTOR', 'person': 'Ridley Scott'},
          {'job': 'SCREENPLAY_BY', 'person': 'Hampton Fancher'},
          {'job': '_CASTING', 'person': 'Mike Fenton'}],
)

EPISODE_TAGS = dict(
    show='Breaking Bad',
    summary='A chemistry teacher turns to making meth.',
    season=1,
    episode=2,
    title='Cats in the Bag...',
    description='Walt and Jesse clean up.',
    date_released='2008-01-27',
    genres=['Drama', 'Crime'],
    tmdb='tv/1396',
    cast=[{'actor': 'Bryan Cranston', 'character': 'Walter White'}],
    crew=[{'job': 'DIRECTOR', 'person': 'Adam Bernstein'},
          {'job': 'WRITTEN_BY', 'person': 'Vince Gilligan'}],
)


@pytest.fixture
def movie(media_file):
    return fill(media_file('Blade Runner (1982).mkv'), **MOVIE_TAGS)


@pytest.fixture
def episode(media_file):
    return fill(media_file('Breaking.Bad.S01E02.mkv'), **EPISODE_TAGS)


def read_back(xml, media_file, name):
    """Read the XML into a fresh MediaFile, as analyze_file does after mkvextract."""
    mediafile = media_file(name)
    mediafile.read_tags(ET.fromstring(xml))
    return mediafile.metadata['tags']


#
# Movies
#
def test_movie_is_one_tag_at_level_50(movie):
    root = parse(movie.GenerateXML())
    assert root.tag == 'Tags'
    assert len(root.findall('Tag')) == 1
    tag = level(root, 50)
    assert tag.findtext('Targets/TargetType') == 'MOVIE'
    assert simple(tag, 'TITLE') == ['Blade Runner']
    assert simple(tag, 'SUBTITLE') == ['The Final Cut']
    assert simple(tag, 'DESCRIPTION') == [MOVIE_TAGS['description']]
    assert simple(tag, 'DATE_RELEASED') == ['1982-06-25']
    assert simple(tag, 'GENRE') == ['Science Fiction', 'Drama', 'Thriller']
    assert simple(tag, 'TMDB') == ['movie/78']
    assert simple(tag, 'CONTENT_TYPE') == ['Movie']
    assert simple(tag, 'DIRECTOR') == ['Ridley Scott']
    assert simple(tag, 'SCREENPLAY_BY') == ['Hampton Fancher']
    assert simple(tag, '_CASTING') == ['Mike Fenton']


def test_actor_has_character_nested(movie):
    tag = level(parse(movie.GenerateXML()), 50)
    actors = [s for s in tag.findall('Simple') if s.findtext('Name') == 'ACTOR']
    assert [a.findtext('String') for a in actors] == ['Harrison Ford', 'Rutger Hauer']
    assert [simple(a, 'CHARACTER') for a in actors] == [['Rick Deckard'], ['Roy Batty']]


def test_actor_without_character_has_no_empty_child(movie):
    fill(movie, cast=[{'actor': 'Sean Young', 'character': ''}])
    tag = level(parse(movie.GenerateXML()), 50)
    actor = [s for s in tag.findall('Simple') if s.findtext('Name') == 'ACTOR'][0]
    assert actor.findall('Simple') == []


def test_movie_round_trip(movie, media_file):
    tags = read_back(movie.GenerateXML(), media_file, 'something else.mkv')
    for key in ('title', 'subtitle', 'description', 'date_released', 'tmdb', 'cast', 'crew', 'genres'):
        assert tags[key] == MOVIE_TAGS[key], key
    assert tags['genre'] == 'Science Fiction|Drama|Thriller'
    assert tags['tmdb_id'] == '78'
    assert tags['media_type'] == '9'


def test_other_media_type_has_no_target_type(media_file):
    mediafile = fill(media_file('Concert.mkv'), media_type='6')
    tag = level(parse(mediafile.GenerateXML()), 50)
    assert tag.find('Targets/TargetType') is None
    assert simple(tag, 'CONTENT_TYPE') == ['Music Video']


#
# TV episodes
#
def test_episode_uses_show_season_and_episode_levels(episode):
    root = parse(episode.GenerateXML())
    assert [t.findtext('Targets/TargetTypeValue') for t in root.findall('Tag')] == ['70', '60', '50']

    show = level(root, 70)
    assert show.findtext('Targets/TargetType') == 'COLLECTION'
    assert simple(show, 'TITLE') == ['Breaking Bad']
    assert simple(show, 'SUMMARY') == [EPISODE_TAGS['summary']]
    assert simple(show, 'GENRE') == ['Drama', 'Crime']
    assert simple(show, 'TMDB') == ['tv/1396']
    assert simple(show, 'CONTENT_TYPE') == ['TV Show']

    season = level(root, 60)
    assert season.findtext('Targets/TargetType') == 'SEASON'
    assert simple(season, 'PART_NUMBER') == ['1']

    item = level(root, 50)
    assert item.findtext('Targets/TargetType') == 'EPISODE'
    assert simple(item, 'TITLE') == ['Cats in the Bag...']
    assert simple(item, 'PART_NUMBER') == ['2']
    assert simple(item, 'DESCRIPTION') == ['Walt and Jesse clean up.']
    assert simple(item, 'DATE_RELEASED') == ['2008-01-27']
    assert simple(item, 'DIRECTOR') == ['Adam Bernstein']
    assert simple(item, 'WRITTEN_BY') == ['Vince Gilligan']
    # Show level tags are not repeated on the episode.
    assert simple(item, 'GENRE') == [] and simple(item, 'TMDB') == [] and simple(item, 'SHOW') == []


def test_episode_round_trip(episode, media_file):
    tags = read_back(episode.GenerateXML(), media_file, 'something else.mkv')
    for key in ('show', 'summary', 'season', 'episode', 'title', 'description', 'date_released', 'tmdb', 'cast',
                'crew', 'genres'):
        assert tags[key] == EPISODE_TAGS[key], key
    assert tags['media_type'] == '10'
    assert tags['tmdb_id'] == '1396'


def test_season_zero_is_written(episode, media_file):
    # Season 0 holds the specials, it is a real season number.
    fill(episode, season=0, episode=1)
    xml = episode.GenerateXML()
    assert simple(level(parse(xml), 60), 'PART_NUMBER') == ['0']
    tags = read_back(xml, media_file, 'x.mkv')
    assert tags['season'] == 0 and tags['episode'] == 1


@pytest.mark.parametrize('season', [None, '', '  ', 'n/a'])
def test_missing_season_is_left_out(episode, season):
    fill(episode, season=season, summary='', show='Breaking Bad')
    root = parse(episode.GenerateXML())
    assert [t.findtext('Targets/TargetTypeValue') for t in root.findall('Tag')] == ['70', '50']


def test_episode_numbers_from_ui_strings(episode):
    fill(episode, season='3', episode=' 7 ')
    root = parse(episode.GenerateXML())
    assert simple(level(root, 60), 'PART_NUMBER') == ['3']
    assert simple(level(root, 50), 'PART_NUMBER') == ['7']


#
# Values
#
def test_empty_values_are_not_written(media_file):
    mediafile = fill(media_file('Movie.mkv'), subtitle='', description='   ', date_released=None, tmdb='',
                     cast=[{'actor': '', 'character': 'Nobody'}], crew=[{'job': 'DIRECTOR', 'person': ''}])
    tag = level(parse(mediafile.GenerateXML()), 50)
    names = [s.findtext('Name') for s in tag.findall('Simple')]
    assert names == ['TITLE', 'CONTENT_TYPE']


SPECIAL = [
    'Tom & Jerry',
    'Less < More > Less',
    'He said "hi" & \'bye\'',
    'Amélie — Le Fabuleux Destin',
    '千と千尋の神隠し',
    'Emoji 🎬 title',
    'Line one\nLine two',
]


@pytest.mark.parametrize('text', SPECIAL)
def test_special_characters_round_trip(movie, media_file, text):
    fill(movie, title=text, description=text, cast=[{'actor': text, 'character': text}],
         crew=[{'job': 'DIRECTOR', 'person': text}], genres=[text])
    xml = movie.GenerateXML()
    tag = level(parse(xml), 50)
    assert simple(tag, 'TITLE') == [text]
    tags = read_back(xml, media_file, 'other.mkv')
    assert tags['title'] == text
    assert tags['description'] == text
    assert tags['cast'] == [{'actor': text, 'character': text}]
    assert tags['crew'] == [{'job': 'DIRECTOR', 'person': text}]
    assert tags['genres'] == [text]


@pytest.mark.parametrize('text', SPECIAL)
def test_special_characters_in_show(episode, media_file, text):
    fill(episode, show=text, summary=text)
    tags = read_back(episode.GenerateXML(), media_file, 'other.mkv')
    assert tags['show'] == text
    assert tags['summary'] == text


def test_xml_is_utf8(movie):
    fill(movie, title='Amélie')
    assert 'Amélie'.encode('utf-8') in movie.GenerateXML()


def test_genre_with_pipe_is_split_on_read(media_file):
    # The UI joins genres with '|', so a single GENRE holding several is read as several.
    xml = b'''<Tags><Tag><Targets><TargetTypeValue>50</TargetTypeValue></Targets>
      <Simple><Name>GENRE</Name><String>Action | Comedy|</String></Simple></Tag></Tags>'''
    assert read_back(xml, media_file, 'x.mkv')['genres'] == ['Action', 'Comedy']


def test_set_genres_feeds_generate_xml(movie):
    assert movie.set_genres(['Horror', 'Mystery'])
    assert movie.changes
    assert movie.metadata['tags']['genre'] == 'Horror|Mystery'
    assert simple(level(parse(movie.GenerateXML()), 50), 'GENRE') == ['Horror', 'Mystery']


def test_set_tag_feeds_generate_xml(episode):
    assert episode.set_tag('SHOW', 'Better Call Saul')
    assert not episode.set_tag('SHOW', 'Better Call Saul')
    assert simple(level(parse(episode.GenerateXML()), 70), 'TITLE') == ['Better Call Saul']


#
# Reading from the file
#
def test_analyze_file_reads_what_generate_xml_wrote(episode, media_file, mkvextract):
    mkvextract.xml = episode.GenerateXML()
    tags = media_file('renamed file.mkv').metadata['tags']
    assert tags['show'] == 'Breaking Bad'
    assert tags['season'] == 1 and tags['episode'] == 2
    assert tags['title'] == 'Cats in the Bag...'
    assert tags['media_type'] == '10'


def test_file_tags_win_over_filename(media_file, mkvextract):
    mkvextract.xml = '''<?xml version="1.0" encoding="UTF-8"?>
      <!DOCTYPE Tags SYSTEM "matroskatags.dtd">
      <Tags><Tag><Targets><TargetTypeValue>50</TargetTypeValue><TargetType>MOVIE</TargetType></Targets>
        <Simple><Name>TITLE</Name><String>Real Title</String></Simple>
        <Simple><Name>CONTENT_TYPE</Name><String>movie</String></Simple>
      </Tag></Tags>'''
    tags = media_file('Wrong.Name.2010.mkv').metadata['tags']
    assert tags['title'] == 'Real Title'
    assert tags['year'] == '2010-01-01'
    assert tags['media_type'] == '9'


def test_legacy_flat_layout(media_file, mkvextract):
    # Older versions of tagmkv wrote everything in one Tag with no target and some misspelt names.
    mkvextract.xml = '''<Tags><Tag><Targets/>
        <Simple><Name>TITLE</Name><String>Pilot</String></Simple>
        <Simple><Name>SHOW</Name><String>Old Show</String></Simple>
        <Simple><Name>SEASON</Name><String>2</String></Simple>
        <Simple><Name>EPISODE</Name><String>3</String></Simple>
        <Simple><Name>MEDIA_TYPE</Name><String>10</String></Simple>
        <Simple><Name>WRITEN_BY</Name><String>A Writer</String></Simple>
        <Simple><Name>ORIGINAL_MUSIC_COMPOSER</Name><String>A Composer</String></Simple>
        <Simple><Name>CASTING</Name><String>A Caster</String></Simple>
      </Tag></Tags>'''
    tags = media_file('whatever.mkv').metadata['tags']
    assert tags['show'] == 'Old Show'
    assert tags['season'] == 2 and tags['episode'] == 3
    assert tags['media_type'] == '10'
    assert tags['crew'] == [{'job': 'WRITTEN_BY', 'person': 'A Writer'},
                            {'job': 'COMPOSER', 'person': 'A Composer'},
                            {'job': '_CASTING', 'person': 'A Caster'}]


def test_empty_tag_file_keeps_filename_defaults(media_file, mkvextract):
    mkvextract.xml = b''
    tags = media_file('Breaking.Bad.S01E02.mkv').metadata['tags']
    assert tags['show'] == 'Breaking Bad'
    assert 'tmdb' not in tags


#
# Tags tagmkv does not edit are kept
#
FOREIGN_MOVIE = '''<Tags>
  <Tag><Targets><TargetTypeValue>70</TargetTypeValue><TargetType>COLLECTION</TargetType></Targets>
    <Simple><Name>TITLE</Name><String>The Matrix Collection</String></Simple></Tag>
  <Tag><Targets><TargetTypeValue>50</TargetTypeValue><TargetType>MOVIE</TargetType></Targets>
    <Simple><Name>TITLE</Name><String>The Matrix</String></Simple>
    <Simple><Name>IMDB</Name><String>tt0133093</String></Simple>
    <Simple><Name>COMMENT</Name><String>ripped by me</String></Simple>
    <Simple><Name>DIRECTOR</Name><String>The Wachowskis</String></Simple>
    <Simple><Name>COVER</Name><Binary>AAEC</Binary></Simple></Tag>
  <Tag><Targets><TargetTypeValue>30</TargetTypeValue><TargetType>CHAPTER</TargetType></Targets>
    <Simple><Name>TITLE</Name><String>Opening</String></Simple></Tag>
</Tags>'''


def test_movie_in_a_collection_stays_a_movie(media_file):
    tags = read_back(FOREIGN_MOVIE, media_file, 'The Matrix (1999).mkv')
    assert tags['media_type'] == '9'
    assert 'show' not in tags
    assert tags['title'] == 'The Matrix'


def test_tags_tagmkv_does_not_edit_are_kept(media_file):
    mediafile = media_file('The Matrix (1999).mkv')
    mediafile.read_tags(ET.fromstring(FOREIGN_MOVIE))
    mediafile.set_tag('TITLE', 'The Matrix (Remastered)')
    root = parse(mediafile.GenerateXML())
    collection = level(root, 70)
    assert simple(collection, 'TITLE') == ['The Matrix Collection']
    assert collection.findtext('Targets/TargetType') == 'COLLECTION'
    movie = level(root, 50)
    assert simple(movie, 'TITLE') == ['The Matrix (Remastered)']
    assert simple(movie, 'IMDB') == ['tt0133093']
    assert simple(movie, 'COMMENT') == ['ripped by me']
    assert simple(movie, 'DIRECTOR') == ['The Wachowskis']
    assert [s.findtext('Binary') for s in movie.findall('Simple') if s.findtext('Name') == 'COVER'] == ['AAEC']
    assert simple(level(root, 30), 'TITLE') == ['Opening']


def test_edited_tags_are_not_kept_twice(media_file):
    mediafile = media_file('The Matrix (1999).mkv')
    mediafile.read_tags(ET.fromstring(FOREIGN_MOVIE))
    mediafile.metadata['tags']['crew'] = []
    movie = level(parse(mediafile.GenerateXML()), 50)
    assert simple(movie, 'TITLE') == ['The Matrix']
    assert simple(movie, 'DIRECTOR') == []


def test_switching_a_show_to_a_movie_drops_the_show_levels(episode, media_file):
    mediafile = media_file('x.mkv')
    mediafile.read_tags(ET.fromstring(episode.GenerateXML()))
    mediafile.set_tag('MEDIA_TYPE', 9)
    root = parse(mediafile.GenerateXML())
    assert [t.findtext('Targets/TargetTypeValue') for t in root.findall('Tag')] == ['50']


def test_show_content_type_is_read(episode, media_file):
    xml = episode.GenerateXML()
    assert simple(level(parse(xml), 70), 'CONTENT_TYPE') == ['TV Show']
    mediafile = media_file('x.mkv')
    mediafile.read_tags(ET.fromstring(xml))
    assert mediafile.extra_tags == []


#
# Languages
#
TWO_LANGUAGES = '''<Tags><Tag><Targets><TargetTypeValue>50</TargetTypeValue></Targets>
  <Simple><Name>TITLE</Name><String>Amélie</String><TagLanguage>eng</TagLanguage></Simple>
  <Simple><Name>TITLE</Name><String>Le Fabuleux Destin</String><TagLanguage>fre</TagLanguage>
    <TagDefault>0</TagDefault></Simple>
</Tag></Tags>'''


FRENCH_FIRST = '''<Tags><Tag><Targets><TargetTypeValue>50</TargetTypeValue></Targets>
  <Simple><Name>TITLE</Name><String>Le Fabuleux Destin</String><TagLanguage>fre</TagLanguage>
    <TagDefault>0</TagDefault></Simple>
  <Simple><Name>TITLE</Name><String>Amélie</String><TagLanguage>eng</TagLanguage></Simple>
</Tag></Tags>'''


@pytest.mark.parametrize('xml', [TWO_LANGUAGES, FRENCH_FIRST])
def test_default_language_is_read(media_file, xml):
    assert read_back(xml.encode(), media_file, 'x.mkv')['title'] == 'Amélie'


def test_english_wins_over_an_earlier_other_language(media_file):
    xml = '''<Tags><Tag><Targets><TargetTypeValue>50</TargetTypeValue></Targets>
      <Simple><Name>TITLE</Name><String>Die Welt</String><TagLanguageBCP47>de</TagLanguageBCP47></Simple>
      <Simple><Name>TITLE</Name><String>The World</String><TagLanguageBCP47>en-GB</TagLanguageBCP47></Simple>
    </Tag></Tags>'''
    assert read_back(xml.encode(), media_file, 'x.mkv')['title'] == 'The World'


def test_only_language_is_read(media_file):
    xml = '''<Tags><Tag><Targets><TargetTypeValue>50</TargetTypeValue></Targets>
      <Simple><Name>TITLE</Name><String>千と千尋の神隠し</String><TagLanguage>jpn</TagLanguage></Simple>
    </Tag></Tags>'''
    assert read_back(xml.encode(), media_file, 'x.mkv')['title'] == '千と千尋の神隠し'


def test_other_languages_are_kept(media_file):
    mediafile = media_file('x.mkv')
    mediafile.read_tags(ET.fromstring(TWO_LANGUAGES.encode()))
    mediafile.set_tag('TITLE', 'Amelie')
    movie = level(parse(mediafile.GenerateXML()), 50)
    assert simple(movie, 'TITLE') == ['Amelie', 'Le Fabuleux Destin']
    french = movie.findall('Simple')[-1]
    assert french.findtext('TagLanguage') == 'fre' and french.findtext('TagDefault') == '0'


#
# Characters XML cannot hold
#
def test_control_characters_are_dropped(movie, media_file):
    fill(movie, description='Line\x0bbreak\x00 here', title='Tab\there')
    xml = movie.GenerateXML()
    tags = read_back(xml, media_file, 'x.mkv')
    assert tags['description'] == 'Linebreak here'
    assert tags['title'] == 'Tab\there'


def test_value_of_only_control_characters_is_not_written(movie):
    fill(movie, subtitle='\x01\x02')
    assert simple(level(parse(movie.GenerateXML()), 50), 'SUBTITLE') == []


#
# Reading damaged or hostile XML
#
def test_malformed_xml_is_a_warning(media_file, mkvextract, caplog):
    mkvextract.xml = b'<Tags><Tag><Simple>'
    tags = media_file('Breaking.Bad.S01E02.mkv').metadata['tags']
    assert tags['show'] == 'Breaking Bad'
    assert any(r.levelname == 'WARNING' and 'malformed' in r.getMessage() for r in caplog.records)


def test_empty_tag_file_is_not_a_warning(media_file, mkvextract, caplog):
    mkvextract.xml = b''
    media_file('x.mkv')
    assert not [r for r in caplog.records if r.levelname == 'WARNING']


def test_external_entities_are_not_loaded(media_file, mkvextract, tmp_path, caplog):
    secret = tmp_path / 'secret.txt'
    secret.write_text('do not read me')
    mkvextract.xml = f'''<?xml version="1.0"?>
      <!DOCTYPE Tags [<!ENTITY e SYSTEM "file://{secret}">]>
      <Tags><Tag><Targets><TargetTypeValue>50</TargetTypeValue></Targets>
        <Simple><Name>TITLE</Name><String>&e;</String></Simple></Tag></Tags>'''
    mediafile = media_file('Some Movie.mkv')
    assert 'do not read me' not in str(mediafile.metadata['tags'])
    assert b'do not read me' not in mediafile.GenerateXML()
    assert any(r.levelname == 'WARNING' for r in caplog.records)


def test_internal_entities_are_written_back_as_text(media_file, mkvextract):
    mkvextract.xml = '''<?xml version="1.0"?>
      <!DOCTYPE Tags [<!ENTITY i "inner">]>
      <Tags><Tag><Targets><TargetTypeValue>50</TargetTypeValue></Targets>
        <Simple><Name>COMMENT</Name><String>a &i; b</String></Simple></Tag></Tags>'''
    xml = media_file('Some Movie.mkv').GenerateXML()
    assert b'&i;' not in xml
    assert simple(level(parse(xml), 50), 'COMMENT') == ['a inner b']


@pytest.mark.parametrize('xml', ['<Tags><Tag>', '<Other/>', '<Tags><Tag><Simple/></Tag></Tags>'])
def test_unreadable_tags_block_save(media_file, mkvextract, xml):
    mkvextract.xml = xml
    media = media_file('original.mkv')
    media.set_tag('TITLE', 'Edited')
    ok, message = tagmkv.MainWindow.write_tags_quietly(None, media)
    assert not ok and 'could not be read' in message
    assert media.changes and len(mkvextract.calls) == 1


def test_extraction_failure_blocks_save(media_file, mkvextract):
    mkvextract.error = OSError('extraction failed')
    media = media_file('original.mkv')
    ok, message = tagmkv.MainWindow.write_tags_quietly(None, media)
    assert not ok and 'extraction failed' in message
    assert len(mkvextract.calls) == 1


def test_invalid_output_blocks_save(media_file, mkvextract):
    mkvextract.xml = '''<Tags><Tag><Targets/><Simple><Name>COMMENT</Name>
        <String>Text</String><Unknown/></Simple></Tag></Tags>'''
    media = media_file('original.mkv')
    ok, message = tagmkv.MainWindow.write_tags_quietly(None, media)
    assert not ok and 'validation failed' in message
    assert len(mkvextract.calls) == 1


@pytest.mark.parametrize('language', ['TagLanguageIETF', 'TagLanguageBCP47'])
def test_language_across_separate_tags(media_file, mkvextract, language):
    mkvextract.xml = f'''<Tags>
      <Tag><Targets/><Simple><Name>TITLE</Name><String>Original</String>
        <{language}>en-GB</{language}></Simple></Tag>
      <Tag><Targets/><Simple><Name>TITLE</Name><String>Autre</String>
        <{language}>fr</{language}></Simple></Tag></Tags>'''
    media = media_file('x.mkv')
    assert media.metadata['tags']['title'] == 'Original'
    media.set_tag('TITLE', 'Edited')
    titles = parse(media.GenerateXML()).xpath('Tag/Simple[Name="TITLE"]')
    assert [(s.findtext('String'), s.findtext(language)) for s in titles] == [('Edited', 'en-GB'), ('Autre', 'fr')]


def test_nested_actor_and_language_survive_edit(media_file, mkvextract):
    mkvextract.xml = '''<Tags><Tag><Targets/>
      <Simple><Name>TITLE</Name><TagLanguage>fra</TagLanguage><String>Bonjour</String></Simple>
      <Simple><Name>ACTOR</Name><String>A</String>
        <Simple><Name>URL</Name><String>https://example.com</String></Simple>
        <Simple><Name>CHARACTER</Name><String>B</String><TagLanguage>fra</TagLanguage></Simple>
      </Simple></Tag></Tags>'''
    media = media_file('x.mkv')
    media.metadata['tags']['cast'][0]['character'] = 'C'
    root = parse(media.GenerateXML())
    assert root.xpath('Tag/Simple[Name="TITLE"]/TagLanguage/text()') == ['fra']
    actor = root.xpath('Tag/Simple[Name="ACTOR"]')[0]
    assert simple(actor, 'URL') == ['https://example.com']
    assert simple(actor, 'CHARACTER') == ['C']
    assert actor.xpath('Simple[Name="CHARACTER"]/TagLanguage/text()') == ['fra']


@pytest.mark.parametrize('number', ['2', 'special'])
def test_episode_target_without_show(media_file, mkvextract, number):
    mkvextract.xml = f'''<Tags><Tag><Targets><TargetType>EPISODE</TargetType></Targets>
      <Simple><Name>PART_NUMBER</Name><String>{number}</String></Simple></Tag></Tags>'''
    media = media_file('x.mkv')
    assert media.is_tvshow()
    assert simple(level(parse(media.GenerateXML()), 50), 'PART_NUMBER') == [number]


def test_track_title_is_not_a_global_tag(media_file, mkvextract):
    mkvextract.xml = '''<Tags><Tag><Targets><TrackUID>123</TrackUID></Targets>
      <Simple><Name>TITLE</Name><String>Track</String></Simple></Tag></Tags>'''
    media = media_file('Movie.mkv')
    assert media.metadata['tags']['title'] == 'Movie'
    assert b'Track' not in media.GenerateXML()


def test_character_translation_survives_edit(media_file, mkvextract):
    mkvextract.xml = '''<Tags><Tag><Targets/><Simple><Name>ACTOR</Name><String>A</String>
      <Simple><Name>CHARACTER</Name><String>King</String><TagLanguage>eng</TagLanguage></Simple>
      <Simple><Name>CHARACTER</Name><String>Roi</String><TagLanguage>fra</TagLanguage></Simple>
    </Simple></Tag></Tags>'''
    media = media_file('x.mkv')
    actor = media.metadata['tags']['cast'][0]
    assert actor['character'] == 'King'
    actor['character'] = 'The King'
    root = parse(media.GenerateXML())
    assert simple(root.xpath('Tag/Simple[Name="ACTOR"]')[0], 'CHARACTER') == ['The King', 'Roi']


@pytest.mark.parametrize('target', ['MOVIE', 'EPISODE'])
def test_description_edit_preserves_separate_targets(media_file, mkvextract, target):
    mkvextract.xml = f'''<Tags>
      <Tag><Targets><TargetType>{target}</TargetType></Targets>
        <Simple><Name>PART_NUMBER</Name><String>3</String></Simple></Tag>
      <Tag><Targets><TargetType>{target}</TargetType></Targets>
        <Simple><Name>TMDB</Name><String>id/5</String></Simple>
        <Simple><Name>GENRE</Name><String>Drama</String></Simple></Tag></Tags>'''
    file = media_file('Filename.mkv')
    file.set_tag('DESCRIPTION', 'New')
    root = parse(file.GenerateXML(for_save=True))
    first, second = root.findall('Tag')
    assert simple(first, 'PART_NUMBER') == ['3']
    assert simple(first, 'DESCRIPTION') == ['New']
    assert simple(second, 'TMDB') == ['id/5']
    assert simple(second, 'GENRE') == ['Drama']
    assert not root.xpath('Tag/Simple[Name="TITLE"]')


def test_updated_show_id_does_not_replace_episode_id(media_file, mkvextract):
    mkvextract.xml = '''<Tags>
      <Tag><Targets><TargetType>EPISODE</TargetType></Targets>
        <Simple><Name>TMDB</Name><String>episode/1</String></Simple></Tag>
      <Tag><Targets><TargetTypeValue>70</TargetTypeValue></Targets>
        <Simple><Name>TMDB</Name><String>tv/2</String></Simple></Tag></Tags>'''
    file = media_file('Episode.mkv')
    file.set_tag('TMDB', 'tv/3')
    episode, show = parse(file.GenerateXML(for_save=True)).findall('Tag')
    assert simple(episode, 'TMDB') == ['episode/1']
    assert simple(show, 'TMDB') == ['tv/3']
