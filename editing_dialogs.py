"""Dialogs for reviewing proposed metadata and running cancellable file operations."""
from PyQt5 import QtCore, QtWidgets as W
from PyQt5.QtCore import Qt
import logging


class SaveBatch(QtCore.QThread):
    progress = QtCore.pyqtSignal(int, str)

    def __init__(self, files, operation):
        super().__init__()
        self.files = files
        self.operation = operation
        self.results = []

    def run(self):
        for index, file in enumerate(self.files):
            if self.isInterruptionRequested():
                break
            self.progress.emit(index, file.metadata['file_name'])
            try:
                result = self.operation(file)
            except Exception as err:
                logging.getLogger('tagmkv').exception('Could not save %s', file.file)
                result = False, str(err)
            self.results.append(result)


class SaveProgress(W.QDialog):
    """Keep the event loop running but block conflicting edits until the worker stops."""
    def __init__(self, parent, batch, title):
        super().__init__(parent)
        self.setWindowTitle(title)
        self.setMinimumWidth(420)
        self.batch = batch
        layout = W.QVBoxLayout(self)
        self.label = W.QLabel()
        self.label.setTextFormat(Qt.PlainText)
        self.bar = W.QProgressBar()
        self.bar.setRange(0, len(batch.files))
        self.cancel = W.QPushButton('Stop after current file')
        self.cancel.setEnabled(len(batch.files) > 1)
        self.cancel.clicked.connect(self.reject)
        layout.addWidget(self.label)
        layout.addWidget(self.bar)
        layout.addWidget(self.cancel)
        batch.progress.connect(self.update_progress)
        batch.finished.connect(self.accept)

    def update_progress(self, index, name):
        self.bar.setValue(index)
        self.label.setText(f'{index + 1} of {len(self.batch.files)}  ·  {name}')

    def reject(self):
        self.batch.requestInterruption()
        self.cancel.setEnabled(False)
        self.cancel.setText('Finishing current file…')

    def run(self):
        self.batch.start()
        self.exec_()
        self.batch.wait()
        self.deleteLater()
        return self.batch.results


# Related values must always be applied together.
FIELDS = [
    ('Title', ('title',)), ('Show', ('show',)), ('Show summary', ('summary',)),
    ('Description', ('description',)), ('Release date', ('date_released',)),
    ('Genres', ('genres', 'genre')), ('TMDB identifier', ('tmdb', 'tmdb_id')),
    ('Cast', ('cast',)), ('Crew', ('crew',)),
]


def display(value):
    if isinstance(value, list):
        return '\n'.join(display(entry) for entry in value)
    if isinstance(value, dict):
        if 'actor' not in value and 'person' not in value:
            return '\n'.join(f'{name}: {text}' for name, text in value.items())
        return ' — '.join(str(item) for item in value.values() if item)
    return str(value if value is not None else '')


class ImportReview(W.QDialog):
    def __init__(self, parent, file, proposed, can_skip, source='TMDB', compare=False):
        super().__init__(parent)
        self.setWindowTitle(f'Review {source} changes')
        self.resize(860, 520)
        self.current = file.metadata['tags']
        self.proposed = proposed
        self.rows = []
        layout = W.QVBoxLayout(self)
        label = W.QLabel()
        label.setTextFormat(Qt.PlainText)
        label.setText(file.metadata['file_name'] + '\nChoose fields to import. Pending edits and empty replacements start unchecked.')
        layout.addWidget(label)
        if compare:
            self.setWindowTitle('Compare with TMDB')
            label.setText(file.metadata['file_name'] + '\nSelect the differences to apply. No changes are selected by default.')
        table = W.QTableWidget(0, 4)
        self.table = table
        table.setHorizontalHeaderLabels(['Import', 'Current value', f'{source} value', 'Status'])
        table.verticalHeader().hide()
        table.setEditTriggers(W.QAbstractItemView.NoEditTriggers)
        header = table.horizontalHeader()
        header.setSectionResizeMode(0, W.QHeaderView.ResizeToContents)
        for column in (1, 2):
            header.setSectionResizeMode(column, W.QHeaderView.Stretch)
        header.setSectionResizeMode(3, W.QHeaderView.ResizeToContents)
        changed = file.changed_fields()
        fields = FIELDS.copy()
        if source != 'TMDB':
            fields.extend((key.title(), (key,)) for key in ('subtitle', 'season', 'episode', 'custom'))
        for name, keys in fields:
            key = keys[0]
            if self.current.get(key, '') == proposed.get(key, ''):
                continue
            row = table.rowCount()
            table.insertRow(row)
            item = W.QTableWidgetItem(name)
            nonempty = bool(proposed.get(key)) or (key in ('season', 'episode') and proposed.get(key) == 0)
            pending = not changed.isdisjoint(keys)
            if pending:
                status = 'Pending edit'
            elif not nonempty:
                status = 'Local only'
            elif not self.current.get(key) and self.current.get(key) != 0:
                status = 'Missing'
            else:
                status = 'Different'
            flag = W.QTableWidgetItem(status)
            font = flag.font()
            font.setBold(status in ('Pending edit', 'Missing'))
            flag.setFont(font)
            table.setItem(row, 3, flag)
            item.setCheckState(Qt.Checked if not compare and nonempty and not pending else Qt.Unchecked)
            table.setItem(row, 0, item)
            self.rows.append((item, keys))
            for col, tags in enumerate((self.current, proposed), 1):
                table.setItem(row, col, W.QTableWidgetItem(display(tags.get(key)) or '(empty)'))
        layout.addWidget(table)
        table.resizeRowsToContents()
        # A long cast list or overview should still be readable on small screens.
        for row in range(table.rowCount()):
            table.setRowHeight(row, min(112, table.rowHeight(row)))
        self.details = W.QPlainTextEdit()
        self.details.setReadOnly(True)
        self.details.setPlaceholderText('Select a cell to read the full value.')
        self.details.setMaximumHeight(115)
        table.currentItemChanged.connect(lambda item, old: self.details.setPlainText(item.text() if item else ''))
        layout.addWidget(self.details)
        buttons = W.QDialogButtonBox(W.QDialogButtonBox.Cancel)
        buttons.rejected.connect(self.reject)
        if can_skip:
            buttons.addButton('Skip file', W.QDialogButtonBox.ActionRole).clicked.connect(lambda: self.done(2))
        if compare:
            missing = buttons.addButton('Select missing only', W.QDialogButtonBox.ActionRole)

            def select_missing():
                for i, (item, _) in enumerate(self.rows):
                    item.setCheckState(Qt.Checked if table.item(i, 3).text() == 'Missing' else Qt.Unchecked)

            missing.clicked.connect(select_missing)
        buttons.addButton('Import selected', W.QDialogButtonBox.AcceptRole).clicked.connect(self.accept)
        layout.addWidget(buttons)

    def selected_tags(self):
        result = self.current.copy()
        for item, keys in self.rows:
            if item.checkState() == Qt.Checked:
                for key in keys:
                    result[key] = self.proposed[key]
        return result


class Credits(W.QDialog):
    def __init__(self, parent, file, group, job_name):
        super().__init__(parent)
        self.job_name = job_name
        self.group = group
        self.keys = ('actor', 'character') if group == 'cast' else ('person', 'job')
        self.setWindowTitle(f"Edit {group} — {file.metadata['file_name']}")
        self.resize(590, 410)
        layout = W.QVBoxLayout(self)
        self.table = W.QTableWidget(0, 2)
        self.table.setHorizontalHeaderLabels([k.title() for k in self.keys])
        self.table.horizontalHeader().setSectionResizeMode(W.QHeaderView.Stretch)
        self.table.setSelectionBehavior(W.QAbstractItemView.SelectRows)
        self.table.setSelectionMode(W.QAbstractItemView.SingleSelection)
        layout.addWidget(self.table)
        for entry in file.metadata['tags'][group]:
            self.add(entry)
        buttons = W.QDialogButtonBox(W.QDialogButtonBox.Cancel)
        for label, callback in [('Add', lambda: self.add({})), ('Remove', self.remove),
                                ('Up', lambda: self.move(-1)), ('Down', lambda: self.move(1))]:
            buttons.addButton(label, W.QDialogButtonBox.ActionRole).clicked.connect(callback)
        buttons.addButton('Apply', W.QDialogButtonBox.AcceptRole)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

    def add(self, entry):
        i = self.table.rowCount()
        self.table.insertRow(i)
        for col, key in enumerate(self.keys):
            self.table.setItem(i, col, W.QTableWidgetItem(entry.get(key, '')))
        if not entry:
            self.table.setCurrentCell(i, 0)
            self.table.editItem(self.table.item(i, 0))

    def remove(self):
        i = self.table.currentRow()
        if i >= 0:
            self.table.removeRow(i)

    def move(self, delta):
        i = self.table.currentRow()
        j = i + delta
        if i >= 0 and 0 <= j < self.table.rowCount():
            for col in range(2):
                old = self.table.takeItem(i, col)
                self.table.setItem(i, col, self.table.takeItem(j, col))
                self.table.setItem(j, col, old)
            self.table.setCurrentCell(j, 0)

    def accept(self):
        self.values = []
        for row in range(self.table.rowCount()):
            name, role = (self.table.item(row, col).text().strip() for col in range(2))
            if self.group == 'crew':
                role = self.job_name(role)
            if not name or (self.group == 'crew' and role in ('_', '_MEDIA_TYPE')):
                W.QMessageBox.warning(self, 'Check credits', f'Check the name and role in row {row + 1}.')
                return
            self.values.append(dict(zip(self.keys, (name, role))))
        super().accept()
