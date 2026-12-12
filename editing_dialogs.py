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
        return ' — '.join(str(item) for item in value.values() if item)
    return str(value or '')


class ImportReview(W.QDialog):
    def __init__(self, parent, file, proposed, can_skip):
        super().__init__(parent)
        self.setWindowTitle('Review TMDB changes')
        self.resize(860, 520)
        self.current = file.metadata['tags']
        self.proposed = proposed
        self.rows = []
        layout = W.QVBoxLayout(self)
        label = W.QLabel()
        label.setTextFormat(Qt.PlainText)
        label.setText(file.metadata['file_name'] + '\nChoose fields to import. Pending edits and empty replacements start unchecked.')
        layout.addWidget(label)
        table = W.QTableWidget(0, 3)
        self.table = table
        table.setHorizontalHeaderLabels(['Import', 'Current value', 'TMDB value'])
        table.verticalHeader().hide()
        table.setEditTriggers(W.QAbstractItemView.NoEditTriggers)
        header = table.horizontalHeader()
        header.setSectionResizeMode(0, W.QHeaderView.ResizeToContents)
        for column in (1, 2):
            header.setSectionResizeMode(column, W.QHeaderView.Stretch)
        changed = file.changed_fields()
        for name, keys in FIELDS:
            key = keys[0]
            if self.current.get(key, '') == proposed.get(key, ''):
                continue
            row = table.rowCount()
            table.insertRow(row)
            item = W.QTableWidgetItem(name)
            item.setCheckState(Qt.Checked if proposed.get(key) and changed.isdisjoint(keys) else Qt.Unchecked)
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
        buttons.addButton('Import selected', W.QDialogButtonBox.AcceptRole).clicked.connect(self.accept)
        layout.addWidget(buttons)

    def selected_tags(self):
        result = self.current.copy()
        for item, keys in self.rows:
            if item.checkState() == Qt.Checked:
                for key in keys:
                    result[key] = self.proposed[key]
        return result
