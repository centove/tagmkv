"""Library operations on pending metadata. Dialogs never write to media files."""
from collections import Counter
from datetime import date
import re

from PyQt5 import QtWidgets as W
from PyQt5.QtCore import Qt


COMMON = {'title': 'Title', 'subtitle': 'Subtitle', 'description': 'Description',
          'date_released': 'Release date', 'genre': 'Genres'}
TV = {'show': 'Show', 'summary': 'Show summary', 'season': 'Season'}
CUSTOM_NAME = re.compile(r'[A-Z][A-Z0-9_]*')


def valid_date(text):
    try:
        return date.fromisoformat(text).isoformat() == text
    except (ValueError, TypeError):
        return False


def bulk_values(fields):
    values = dict(fields)
    if values.get('date_released') and not valid_date(values['date_released']):
        raise ValueError('Enter a real release date in YYYY-MM-DD format.')
    if 'season' in values:
        if not re.fullmatch('[0-9]{1,3}', values['season']):
            raise ValueError('Enter a season number from 0 to 999.')
        values['season'] = int(values['season'])
    if 'genre' in values:
        genres = [item.strip() for item in values['genre'].split('|') if item.strip()]
        values.update(genres=genres, genre='|'.join(genres))
    return values


class BulkEdit(W.QDialog):
    def __init__(self, parent, files):
        super().__init__(parent)
        self.setWindowTitle(f'Edit {len(files)} selected files')
        self.setMinimumWidth(530)
        layout = W.QVBoxLayout(self)
        layout.addWidget(W.QLabel('Check the fields to replace. Unchecked fields stay unchanged.'))
        form = W.QFormLayout()
        layout.addLayout(form)
        fields = COMMON.copy()
        if all(file.is_tvshow() for file in files):
            fields.update(TV)
        self.inputs = {}
        for key, label in fields.items():
            check = W.QCheckBox(label)
            editor = W.QPlainTextEdit() if key in ('description', 'summary') else W.QLineEdit()
            if isinstance(editor, W.QPlainTextEdit):
                editor.setMaximumHeight(85)
            current = {str(file.metadata['tags'].get(key, '')) for file in files}
            if len(current) == 1:
                text = current.pop()
                if isinstance(editor, W.QLineEdit):
                    editor.setText(text)
                else:
                    editor.setPlainText(text)
            else:
                editor.setPlaceholderText('Multiple values')
            editor.setEnabled(False)
            check.toggled.connect(editor.setEnabled)
            form.addRow(check, editor)
            self.inputs[key] = check, editor
        layout.addWidget(W.QLabel('Use YYYY-MM-DD for dates and | between genres. Blank values clear a field.'))
        self.missing = W.QCheckBox('Fill empty fields only')
        self.append_genres = W.QCheckBox('Add genres to existing lists (ignore duplicates)')
        self.inputs['genre'][0].toggled.connect(self.append_genres.setEnabled)
        self.append_genres.setEnabled(False)
        layout.addWidget(self.missing)
        layout.addWidget(self.append_genres)
        buttons = W.QDialogButtonBox(W.QDialogButtonBox.Cancel)
        buttons.addButton('Apply to selection', W.QDialogButtonBox.AcceptRole)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

    def changes_for(self, file):
        tags = file.metadata['tags']
        values = self.values.copy()
        if self.missing.isChecked():
            values = {k: v for k, v in values.items() if tags.get(k) in (None, '', [])}
            if tags.get('genres') or tags.get('genre'):
                values.pop('genre', None)
                values.pop('genres', None)
        if 'genres' in values and self.append_genres.isChecked():
            genres = list(tags.get('genres') or [])
            seen = {g.casefold() for g in genres}
            for genre in values['genres']:
                if genre.casefold() not in seen:
                    genres.append(genre)
                    seen.add(genre.casefold())
            values.update(genres=genres, genre='|'.join(genres))
        return values

    def accept(self):
        fields = {}
        for key, (check, editor) in self.inputs.items():
            if check.isChecked():
                text = editor.text() if isinstance(editor, W.QLineEdit) else editor.toPlainText()
                fields[key] = text.strip()
        if not fields:
            return
        try:
            self.values = bulk_values(fields)
        except ValueError as err:
            W.QMessageBox.warning(self, 'Check fields', str(err))
            return
        clear = [self.inputs[key][0].text() for key in fields if self.values[key] == '']
        if clear and (self.missing.isChecked() or ('genre' in fields and not fields['genre'] and self.append_genres.isChecked())):
            W.QMessageBox.warning(self, 'Check fields', 'Enter values for the selected fields or uncheck them.')
            return
        if clear and W.QMessageBox.question(self, 'Clear fields', 'Clear these fields on all selected files?\n'
                                            + ', '.join(clear), W.QMessageBox.Yes | W.QMessageBox.Cancel,
                                            W.QMessageBox.Cancel) != W.QMessageBox.Yes:
            return
        super().accept()


class CustomTags(W.QDialog):
    def __init__(self, parent, file):
        super().__init__(parent)
        self.setWindowTitle('Custom tags — ' + file.metadata['file_name'])
        self.resize(600, 390)
        self.file = file
        layout = W.QVBoxLayout(self)
        note = W.QLabel('Edit unique movie or episode text tags. Use uppercase names such as IMDB or REVIEWER. '
                        'Translated, repeated, binary and nested tags are protected.')
        note.setWordWrap(True)
        layout.addWidget(note)
        self.table = W.QTableWidget(0, 2)
        self.table.setHorizontalHeaderLabels(['Name', 'Value'])
        self.table.horizontalHeader().setStretchLastSection(True)
        self.table.setSelectionBehavior(W.QAbstractItemView.SelectRows)
        layout.addWidget(self.table)
        for name, value in sorted(file.metadata['tags']['custom'].items()):
            self.add_row(name, value)
        buttons = W.QDialogButtonBox(W.QDialogButtonBox.Cancel)
        buttons.addButton('Add tag', W.QDialogButtonBox.ActionRole).clicked.connect(lambda: self.add_row())
        buttons.addButton('Remove selected', W.QDialogButtonBox.ActionRole).clicked.connect(self.remove_rows)
        buttons.addButton('Apply', W.QDialogButtonBox.AcceptRole)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

    def add_row(self, name='', value=''):
        row = self.table.rowCount()
        self.table.insertRow(row)
        self.table.setItem(row, 0, W.QTableWidgetItem(name))
        self.table.setItem(row, 1, W.QTableWidgetItem(value))
        if not name:
            self.table.setCurrentCell(row, 0)
            self.table.editItem(self.table.item(row, 0))

    def remove_rows(self):
        for row in sorted((i.row() for i in self.table.selectionModel().selectedRows()), reverse=True):
            self.table.removeRow(row)

    def accept(self):
        self.values = {}
        for row in range(self.table.rowCount()):
            name = self.table.item(row, 0).text().strip().upper()
            value = self.table.item(row, 1).text()
            if (not CUSTOM_NAME.fullmatch(name) or name in self.values or not value.strip()
                    or name in self.file.protected_names):
                W.QMessageBox.warning(self, 'Check custom tags',
                                      f'Row {row + 1} needs a unique, unreserved name and a nonempty value.')
                return
            self.values[name] = value
        super().accept()


def episode_key(file):
    tags = file.metadata['tags']
    if file.is_tvshow() and tags.get('show') and 'season' in tags and 'episode' in tags:
        return tags['show'].strip().casefold(), str(tags['season']), str(tags['episode'])


def checks(files):
    counts = Counter(map(episode_key, files))
    for file in files:
        tags = file.metadata['tags']
        issues = []
        if file.read_error:
            issues.append('Tag read failed')
        for key in ('title', 'description', 'genres'):
            if not tags.get(key):
                issues.append('Missing ' + key)
        if not tags.get('date_released'):
            issues.append('Missing release date')
        elif not valid_date(tags['date_released']):
            issues.append('Check release date')
        if file.is_tvshow():
            if not tags.get('show'):
                issues.append('Missing show')
            for key in ('season', 'episode'):
                if key not in tags:
                    issues.append('Missing ' + key)
            identity = episode_key(file)
            if identity and counts[identity] > 1:
                issues.append('Duplicate episode')
        if tags.get('tmdb', '').startswith('movie/' if file.is_tvshow() else 'tv/'):
            issues.append('TMDB type mismatch')
        yield issues


def quality(file):
    tags = file.metadata['tags']
    if file.read_error:
        return 0, 'Check MKVToolNix and file access, then reopen this file.'
    fields = ['title', 'description', 'genres', 'date_released']
    if file.is_tvshow():
        fields.extend(['show', 'season', 'episode'])
    missing = [field for field in fields if not str(tags.get(field, '')).strip()
               or tags.get(field) in (None, [])]
    if 'date_released' not in missing and not valid_date(tags['date_released']):
        missing.append('date_released')
    score = round(100 * (len(fields) - len(missing)) / len(fields))
    advice = []
    if missing:
        labels = ['release date' if name == 'date_released' else name for name in missing]
        advice.append('Enter ' + ', '.join(labels) + ' or use TMDB lookup.')
    return score, ' '.join(advice)


class MetadataChecks(W.QDialog):
    def __init__(self, parent, files):
        super().__init__(parent)
        self.setWindowTitle('Metadata quality and library search')
        self.resize(950, 520)
        layout = W.QVBoxLayout(self)
        issues = list(checks(files))
        count = sum(bool(row) for row in issues)
        layout.addWidget(W.QLabel(f'{count} of {len(files)} files need review. Checks include pending edits.'))
        scores = [quality(file) for file in files]
        self.completeness = W.QProgressBar()
        self.completeness.setFormat('Average completeness · %p%')
        self.completeness.setToolTip('Title, description, genres and valid release date. TV also requires show, season and episode.')
        layout.addWidget(self.completeness)
        filters = W.QHBoxLayout()
        self.query = W.QLineEdit()
        self.query.setPlaceholderText('Title, show or filename')
        self.genre = W.QComboBox()
        self.genre.addItem('All genres')
        self.genre.addItems(sorted({name for file in files for name in file.metadata['tags']['genres']}))
        self.year = W.QLineEdit()
        self.year.setPlaceholderText('Year')
        self.year.setMaxLength(4)
        self.year.setMaximumWidth(80)
        self.kind = W.QComboBox()
        self.kind.addItem('All types')
        if files:
            for value, name in files[0].media_types.items():
                self.kind.addItem(name, str(value))
        for widget in (self.query, self.genre, self.year, self.kind):
            filters.addWidget(widget)
        layout.addLayout(filters)
        totals = Counter(problem for row in issues for problem in row)
        self.filter = W.QComboBox()
        self.filter.addItem('All files')
        self.filter.addItem('All findings')
        for problem, total in sorted(totals.items()):
            self.filter.addItem(f'{problem} ({total})', problem)
        layout.addWidget(self.filter)
        table = self.table = W.QTableWidget(len(files), 4)
        table.setHorizontalHeaderLabels(['File', 'State', 'Complete', 'Findings and suggested fixes'])
        table.horizontalHeader().setStretchLastSection(True)
        table.setColumnWidth(0, 270)
        table.setSelectionBehavior(W.QAbstractItemView.SelectRows)
        table.setSelectionMode(W.QAbstractItemView.SingleSelection)
        table.setEditTriggers(W.QAbstractItemView.NoEditTriggers)
        for row, (file, problems) in enumerate(zip(files, issues)):
            score, advice = scores[row]
            if 'Duplicate episode' in problems:
                advice += ' Check episode numbers in Series Overview.'
            if 'TMDB type mismatch' in problems:
                advice += ' Confirm the media type and repeat TMDB lookup.'
            summary = (' · '.join(problems) or 'No issues found') + ('\n' + advice.strip() if advice else '')
            for col, text in enumerate((file.metadata['file_name'], 'Edited' if file.changes else 'Unchanged',
                                        f'{score}%', summary)):
                item = W.QTableWidgetItem(text)
                item.setToolTip(file.file if col == 0 else text)
                table.setItem(row, col, item)
        table.resizeRowsToContents()
        layout.addWidget(table)
        buttons = W.QDialogButtonBox(W.QDialogButtonBox.Close)
        self.select_listed = buttons.addButton('Select listed files', W.QDialogButtonBox.ActionRole)
        self.select_listed.clicked.connect(self.choose_listed)
        self.select_listed.setEnabled(bool(files))
        self.selected_rows = []

        def filter_rows(*args):
            index = self.filter.currentIndex()
            term = self.query.text().strip().casefold()
            year = self.year.text().strip()
            kind = self.kind.currentData()
            table.setCurrentCell(-1, -1)
            criterion = self.filter.currentData()
            for row, problems in enumerate(issues):
                hidden = (index == 1 and not problems) or (index > 1 and criterion not in problems)
                file = files[row]
                tags = file.metadata['tags']
                title = ' '.join((file.metadata['file_name'], tags.get('title', ''), tags.get('show', '')))
                release = tags.get('date_released') or file.metadata.get('filename_year') or ''
                hidden = (hidden or term not in title.casefold()
                          or (bool(year) and not str(release).startswith(year))
                          or (kind is not None and str(tags['media_type']) != kind)
                          or (self.genre.currentIndex() > 0 and self.genre.currentText() not in tags['genres']))
                table.setRowHidden(row, hidden)
            visible = [score for i, (score, _) in enumerate(scores) if not table.isRowHidden(i)]
            self.select_listed.setEnabled(bool(visible))
            self.completeness.setValue(round(sum(visible) / len(visible)) if visible else 0)

        filter_rows()

        for dropdown in (self.filter, self.kind, self.genre):
            dropdown.currentIndexChanged.connect(filter_rows)
        for text in (self.query, self.year):
            text.textChanged.connect(filter_rows)
        buttons.addButton('Go to file', W.QDialogButtonBox.AcceptRole)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        table.cellDoubleClicked.connect(self.accept)
        layout.addWidget(buttons)

    def choose_listed(self):
        self.selected_rows = [i for i in range(self.table.rowCount()) if not self.table.isRowHidden(i)]
        if self.selected_rows:
            super().accept()

    def accept(self):
        row = self.table.currentRow()
        if row >= 0 and not self.table.isRowHidden(row):
            self.selected_rows = [row]
            super().accept()
