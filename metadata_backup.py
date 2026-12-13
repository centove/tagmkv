"""Local, per-file recovery records for global Matroska tags and the segment title."""
import hashlib
import json
import logging
import os
from pathlib import Path
import tempfile
from datetime import datetime, timezone

from mkvtools import run_tool


def identify(command, filename):
    result = run_tool([command, '-J', os.path.abspath(filename)], capture_output=True, encoding='utf-8')
    if result.returncode not in (0, 1):
        raise ValueError(f"Could not identify the segment with mkvmerge: {result.stderr or result.stdout}")
    data = json.loads(result.stdout)
    container = data.get('container', {})
    if not container.get('supported') or 'properties' not in container:
        raise ValueError('mkvmerge could not identify the container.')
    return data


def segment_info(command, filename):
    props = identify(command, filename)['container']['properties']
    return props.get('segment_uid'), props.get('title')


class Backups:
    def __init__(self, settings_path, filename, keep=10):
        self.keep = keep if isinstance(keep, int) and keep > 0 else 10
        self.filename = os.path.realpath(filename)
        key = hashlib.sha256(os.fsencode(self.filename)).hexdigest()
        self.directory = Path(settings_path).parent / 'backups' / key

    def entries(self):
        return sorted(self.directory.glob('*.json'), reverse=True)

    def create(self, version, uid, title, xml, artwork=None):
        stamp = datetime.now(timezone.utc).strftime('%Y-%m-%d %H-%M-%S.%f UTC')
        record = dict(filename=self.filename, identity=list(version[:2]), uid=uid, title=title, xml=xml)
        if artwork is not None:
            record.update(artwork)
        self.directory.mkdir(mode=0o700, parents=True, exist_ok=True)
        path = self.directory / (stamp + '.json')
        with tempfile.NamedTemporaryFile(dir=self.directory, delete=False, mode='w', encoding='utf8') as stream:
            temp = Path(stream.name)
            try:
                json.dump(record, stream)
                stream.flush()
                os.fsync(stream.fileno())
            except Exception:
                stream.close()
                temp.unlink(missing_ok=True)
                raise
        try:
            os.replace(temp, path)
        finally:
            temp.unlink(missing_ok=True)
        for old in self.entries()[self.keep:]:
            try:
                old.unlink()
            except OSError as err:
                logging.getLogger('tagmkv').warning('Could not prune %s: %s', old, err)
        return path

    def read(self, path, version, uid, *, full=False):
        data = json.loads(path.read_text(encoding='utf8'))
        if (not isinstance(data, dict) or data.get('filename') != self.filename
                or data.get('identity') != list(version[:2]) or data.get('uid') != uid
                or 'title' not in data or not isinstance(data['title'], (str, type(None)))
                or not isinstance(data.get('xml'), str)):
            raise ValueError('Invalid backup or different MKV file.')
        return data if full else (data['xml'], data['title'])
