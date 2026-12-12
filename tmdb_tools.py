"""TMDB poster selection and matching a selection of episodes against a single season."""
from collections import Counter, OrderedDict
from hashlib import sha256
from threading import Lock
from time import monotonic
import re

import requests
from PyQt5 import QtCore, QtWidgets as W
from PyQt5.QtCore import Qt
from PyQt5.QtGui import QPixmap

from artwork import MAX_BYTES, Cover, image_format


class LookupCache:
    """Bound successful results in memory. Callers treat cached records as read-only."""
    def __init__(self, limit=128, ttl=900):
        self.limit, self.ttl = limit, ttl
        self.items = OrderedDict()
        self.lock = Lock()

    def get(self, key, fetch):
        with self.lock:
            if key in self.items:
                expires, value = self.items.pop(key)
                if expires > monotonic():
                    self.items[key] = expires, value
                    return value
        value = fetch()
        with self.lock:
            self.items[key] = monotonic() + self.ttl, value
            while len(self.items) > self.limit:
                self.items.popitem(last=False)
        return value


responses = LookupCache()


def request(key, endpoint, **params):
    identity = sha256(key.encode()).digest(), endpoint, tuple(sorted(params.items()))
    return responses.get(identity, lambda: _request(key, endpoint, **params))


def _request(key, endpoint, **params):
    try:
        with requests.get('https://api.themoviedb.org/3/' + endpoint,
                          params=dict(params, api_key=key), timeout=(5, 20), allow_redirects=False) as response:
            if response.status_code != 200:
                raise ValueError(f'TMDB returned HTTP {response.status_code}.')
            return response.json()
    except requests.RequestException:
        # A request exception can contain the authenticated URL.
        raise ValueError('Could not retrieve TMDB data. Check connectivity and try again.') from None


def download(path, size='w780'):
    if not re.fullmatch(r'/[a-zA-Z0-9_-]+\.(jpg|png)', path):
        raise ValueError('Invalid TMDB poster path.')
    try:
        with requests.get('https://image.tmdb.org/t/p/' + size + path, stream=True,
                          timeout=(5, 20), allow_redirects=False) as response:
            if response.status_code != 200:
                raise ValueError(f'Poster download returned HTTP {response.status_code}.')
            data = bytearray()
            for chunk in response.iter_content(65536):
                data.extend(chunk)
                if len(data) > MAX_BYTES:
                    raise ValueError('Poster exceeds 16 MiB.')
    except requests.RequestException:
        raise ValueError('Could not download the poster.') from None
    data = bytes(data)
    fmt, _ = image_format(data)
    return Cover('cover.' + fmt, data)


class Fetch(QtCore.QThread):
    def __init__(self, operation):
        super().__init__()
        self.operation = operation
        self.error = None

    def run(self):
        try:
            self.result = self.operation()
        except Exception as error:
            self.error = error


def fetch(parent, label, operation):
    worker = Fetch(operation)
    dialog = W.QProgressDialog(label, '', 0, 0, parent)
    dialog.setWindowTitle('TMDB')
    dialog.setCancelButton(None)
    dialog.setMinimumDuration(0)
    dialog.setWindowFlag(Qt.WindowCloseButtonHint, False)
    worker.finished.connect(dialog.accept)
    worker.start()
    dialog.exec_()
    worker.wait()
    dialog.deleteLater()
    if worker.error:
        raise worker.error
    return worker.result


def rank_results(results, term, year):
    """Prefer exact names and then release year, retaining TMDB order for ties."""
    def normalize(text):
        return re.sub(r'[\W_]+', '', (text or '').casefold())

    def score(row):
        names = [row.get(key) for key in ('name', 'title', 'original_name', 'original_title')]
        date = row.get('release_date') or row.get('first_air_date') or ''
        return normalize(term) in map(normalize, names), date[:4] == str(year)

    return sorted(results, key=score, reverse=True)


def choose_title(parent, key, kind, title):
    if not key:
        raise ValueError('Set a TMDB API key in Preferences first.')
    term, ok = W.QInputDialog.getText(parent, 'Search TMDB', 'Show name' if kind == 'tv' else 'Movie title',
                                      text=title)
    if not ok or not term.strip():
        return
    data = fetch(parent, 'Searching TMDB…', lambda: request(key, 'search/' + kind, query=term.strip()))
    results = rank_results(data['results'], term, None)
    if not results:
        raise ValueError('No matching titles on TMDB.')
    labels = []
    for row in results:
        name = row.get('title') or row.get('name')
        year = (row.get('release_date') or row.get('first_air_date') or 'Unknown')[:4]
        labels.append(f"{name} ({year})  ·  TMDB {row['id']}")
    choice, ok = W.QInputDialog.getItem(parent, 'Select TMDB title', 'Match', labels, 0, False)
    if ok:
        return int(results[labels.index(choice)]['id'])


def choose_poster(parent, file, key):
    tags = file.metadata['tags']
    kind = 'tv' if file.is_tvshow() else 'movie'
    title = tags.get('show' if file.is_tvshow() else 'title', '')
    identity = choose_title(parent, key, kind, title)
    if not identity:
        return
    data = fetch(parent, 'Finding posters…', lambda: request(key, f'{kind}/{identity}/images'))
    posters = data['posters']
    if not posters:
        raise ValueError('No posters available for this title.')
    options = [f"{i + 1}.  {p.get('iso_639_1') or 'No language'}  ·  {p['width']} × {p['height']}"
               for i, p in enumerate(posters)]
    index = 0
    while True:
        choice, ok = W.QInputDialog.getItem(parent, 'TMDB posters', 'Choose a poster to preview', options, index, False)
        if not ok:
            return
        index = options.index(choice)
        cover = fetch(parent, 'Downloading preview…', lambda: download(posters[index]['file_path']))
        preview = W.QMessageBox(parent)
        preview.setWindowTitle('Poster preview')
        preview.setText('Use this poster?')
        preview.setIconPixmap(QPixmap.fromImage(image_format(cover.data)[1]))
        use = preview.addButton('Use poster', W.QMessageBox.AcceptRole)
        another = preview.addButton('Choose another', W.QMessageBox.ActionRole)
        preview.addButton(W.QMessageBox.Cancel)
        preview.exec_()
        preview.deleteLater()
        if preview.clickedButton() is use:
            return cover
        if preview.clickedButton() is not another:
            return


def season_selection(files):
    if not files:
        raise ValueError('Select the episodes to match.')
    shows = set()
    for file in files:
        tags = file.metadata['tags']
        show = tags.get('show', '').strip()
        if not file.is_tvshow() or not show or tags.get('season') is None:
            raise ValueError('Select TV episodes from a single show and season.')
        shows.add((show.casefold(), int(tags['season'])))
    if len(shows) != 1:
        raise ValueError('Choose one show and season at a time.')
    return show, int(tags['season'])


def matches(files, episodes, show):
    numbers = Counter(file.metadata['tags'].get('episode') for file in files)
    remote = Counter(ep['episode_number'] for ep in episodes)
    by_number = {ep['episode_number']: ep for ep in episodes}
    for file in files:
        tags = file.metadata['tags']
        number = tags.get('episode')
        if file.metadata.get('multiple_episodes'):
            yield file, {}, 'Multiple episodes in filename'
            continue
        if file.read_error or number not in by_number:
            yield file, {}, 'Unreadable or unmatched'
            continue
        if numbers[number] > 1 or remote[number] > 1:
            yield file, {}, 'Duplicate episode number'
            continue
        episode = by_number[number]
        fields = dict(show=show['name'], title=episode.get('name'), description=episode.get('overview'),
                      date_released=episode.get('air_date'), summary=show.get('overview'),
                      tmdb=f"tv/{show['id']}", tmdb_id=show['id'])
        protected = file.changed_fields()
        if protected & {'tmdb', 'tmdb_id'}:
            protected.update(('tmdb', 'tmdb_id'))
        changes = {k: v for k, v in fields.items() if v and k not in protected and str(tags.get(k)) != str(v)}
        yield file, changes, episode.get('name') or 'Untitled'


class SeasonReview(W.QDialog):
    def __init__(self, parent, rows):
        super().__init__(parent)
        self.setWindowTitle('Review season matches')
        self.resize(880, 480)
        self.rows = list(rows)
        layout = W.QVBoxLayout(self)
        layout.addWidget(W.QLabel('Check episodes to update. Pending edits and blank TMDB values are preserved.'))
        table = self.table = W.QTableWidget(len(self.rows), 4)
        table.setHorizontalHeaderLabels(['File', 'Episode', 'Match', 'Fields to update'])
        table.setEditTriggers(W.QAbstractItemView.NoEditTriggers)
        table.horizontalHeader().setStretchLastSection(True)
        table.setColumnWidth(0, 260)
        table.setColumnWidth(2, 220)
        for row, (file, changes, label) in enumerate(self.rows):
            tags = file.metadata['tags']
            for col, text in enumerate((file.metadata['file_name'], str(tags.get('episode', '')), label,
                                        ', '.join(changes) or 'No changes')):
                item = W.QTableWidgetItem(text)
                if col == 0 and changes:
                    item.setCheckState(Qt.Checked)
                item.setToolTip(text)
                table.setItem(row, col, item)
        layout.addWidget(table)
        self.details = W.QPlainTextEdit()
        self.details.setReadOnly(True)
        self.details.setMaximumHeight(135)
        table.currentCellChanged.connect(self.show_changes)
        layout.addWidget(self.details)
        if self.rows:
            table.setCurrentCell(0, 0)
        buttons = W.QDialogButtonBox(W.QDialogButtonBox.Cancel)
        buttons.addButton('Apply selected', W.QDialogButtonBox.AcceptRole)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

    def show_changes(self, row, *args):
        file, changes, label = self.rows[row]
        self.details.setPlainText('\n'.join(f"{key}: {file.metadata['tags'].get(key, '')} → {value}"
                                            for key, value in changes.items()) or label)

    def selected(self):
        return [(file, changes) for i, (file, changes, _) in enumerate(self.rows)
                if changes and self.table.item(i, 0).checkState() == Qt.Checked]


def match_season(parent, files, key):
    name, season = season_selection(files)
    identity = choose_title(parent, key, 'tv', name)
    if not identity:
        return []
    show, data = fetch(parent, 'Matching episodes…', lambda: (
        request(key, f'tv/{identity}'), request(key, f'tv/{identity}/season/{season}')))
    dialog = SeasonReview(parent, matches(files, data['episodes'], show))
    selected = dialog.selected() if dialog.exec_() == W.QDialog.Accepted else []
    dialog.deleteLater()
    return selected
