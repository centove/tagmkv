"""Transfer editable fields for the current file without deserializing application state."""
import copy
import csv
import io
import json
import os
from pathlib import Path
import re
import tempfile

from library_tools import CUSTOM_NAME, valid_date

TEXT = ('title', 'subtitle', 'description', 'date_released', 'tmdb')
TV = ('show', 'summary', 'season', 'episode')
STRUCTURED = ('genres', 'cast', 'crew', 'custom')
FILTERS = 'Matroska tags (*.xml);;JSON (*.json);;CSV (*.csv)'


def safe_cell(value):
    text = str(value)
    return "'" + text if text.startswith(("'", '=', '+', '-', '@', '\t', '\r', '\n')) else text


def export_data(file, suffix):
    if suffix == '.xml':
        return file.GenerateXML()
    fields = TEXT + (TV if file.is_tvshow() else ()) + STRUCTURED
    data = {key: file.metadata['tags'][key] for key in fields if key in file.metadata['tags']}
    if suffix == '.json':
        return json.dumps(data, ensure_ascii=False, indent=2).encode('utf8')
    if suffix != '.csv':
        raise ValueError('Choose an XML, JSON or CSV file.')
    stream = io.StringIO(newline='')
    writer = csv.DictWriter(stream, fieldnames=list(data))
    writer.writeheader()
    writer.writerow({k: json.dumps(v, ensure_ascii=False) if k in STRUCTURED else safe_cell(v)
                     for k, v in data.items()})
    return stream.getvalue().encode('utf8')


def write_export(file, path):
    path = Path(path)
    data = export_data(file, path.suffix.lower())
    with tempfile.NamedTemporaryFile(dir=path.parent, delete=False) as output:
        temp = Path(output.name)
    try:
        temp.write_bytes(data)
        os.replace(temp, path)
    finally:
        temp.unlink(missing_ok=True)


def load_data(file, path, parse_xml):
    path = Path(path)
    with path.open('rb') as stream:
        raw = stream.read(16 * 1024 * 1024 + 1)
    if len(raw) > 16 * 1024 * 1024:
        raise ValueError('Metadata files must be 16 MiB or smaller.')
    suffix = path.suffix.lower()
    if suffix == '.xml':
        root = parse_xml(io.BytesIO(raw))
        if root.tag != 'Tags' or root.xpath('Tag/Targets/*[contains(local-name(),"UID")]'):
            raise ValueError('Expected Matroska global tags.')
        other = copy.copy(file)
        other.metadata = {'tags': {}}
        other.read_tags(root)
        fields = other.metadata['tags']
        fields['custom'] = other.custom_fields()[0]
        return {k: v for k, v in fields.items() if k in TEXT + TV + STRUCTURED}
    text = raw.decode('utf-8-sig')
    if suffix == '.json':
        return json.loads(text)
    if suffix != '.csv':
        raise ValueError('Choose an XML, JSON or CSV file.')
    reader = csv.DictReader(io.StringIO(text, newline=''))
    row = next(reader, None)
    if (not row or None in row or None in row.values() or next(reader, None) is not None
            or len(row) != len(reader.fieldnames)):
        raise ValueError('Expected a header and one matching CSV record.')
    return {k: json.loads(v) if k in STRUCTURED else v.removeprefix("'") for k, v in row.items()}


def proposed_tags(file, values, crew_names):
    if not isinstance(values, dict) or not values or set(values).difference(TEXT + TV + STRUCTURED):
        raise ValueError('Expected a record of supported metadata fields.')
    if not file.is_tvshow() and set(values).intersection(TV):
        raise ValueError('Switch the current file to TV Show before importing episode metadata.')
    tags = file.metadata['tags'].copy()
    for key, value in values.items():
        if key in ('season', 'episode'):
            if not re.fullmatch('[0-9]{1,3}', str(value)):
                raise ValueError(f'Invalid {key} number.')
            value = int(value)
        elif key == 'genres':
            if not isinstance(value, list) or not all(isinstance(v, str) and v.strip() for v in value):
                raise ValueError('Expected a list of genres.')
            tags['genre'] = '|'.join(value)
        elif key in ('cast', 'crew'):
            keys = {'actor', 'character'} if key == 'cast' else {'person', 'job'}
            if not isinstance(value, list):
                raise ValueError('Expected a list of credits.')
            for entry in value:
                if (not isinstance(entry, dict) or set(entry) != keys
                        or not all(isinstance(v, str) for v in entry.values())
                        or not entry.get('actor', entry.get('person', '')).strip()):
                    raise ValueError(f'Invalid {key} entry.')
                if key == 'crew' and entry['job'] not in crew_names and (
                        not re.fullmatch('_[A-Z0-9_]+', entry['job']) or entry['job'] == '_MEDIA_TYPE'):
                    raise ValueError('Invalid crew job.')
        elif key == 'custom':
            if not isinstance(value, dict) or any(
                    not CUSTOM_NAME.fullmatch(k) or k in file.protected_names or not isinstance(v, str)
                    or not v.strip() for k, v in value.items()):
                raise ValueError('Invalid or protected custom tag.')
            value = {**tags['custom'], **value}
        elif not isinstance(value, str):
            raise ValueError(f'Expected text for {key}.')
        elif key == 'date_released' and value and not valid_date(value):
            raise ValueError('Use YYYY-MM-DD for release dates.')
        elif key == 'tmdb':
            if value and not re.fullmatch(r'(movie|tv)/[0-9]+', value):
                raise ValueError('Expected movie/ID or tv/ID.')
            tags['tmdb_id'] = value.partition('/')[2]
        tags[key] = value
    return tags
