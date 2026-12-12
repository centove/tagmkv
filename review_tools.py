"""Read-only reviews and selective, undoable metadata transfer."""
from collections import defaultdict
from hashlib import sha256
import json

from PyQt5 import QtWidgets as W
from PyQt5.QtCore import Qt

from artwork import Cover
from editing_dialogs import display
import exchange


def describe(value):
    if isinstance(value, Cover):
        return f'{value.name} · {len(value.data):,} bytes · {sha256(value.data).hexdigest()[:12]}\n{value.description}'
    return display(value) or '(empty)'


def differences(files):
    for file in files:
        for field in sorted(file.changed_fields() - {'genre', 'tmdb_id'}):
            yield (file.file, field.replace('_', ' ').title(),
                   describe(file.saved_tags.get(field)), describe(file.metadata['tags'].get(field)))


def seasons(files):
    groups = defaultdict(lambda: defaultdict(list))
    for file in files:
        tags = file.metadata['tags']
        show = ' '.join(tags.get('show', '').split()).casefold()
        season, episode = (file.part_number(tags.get(k)) for k in ('season', 'episode'))
        if file.is_tvshow() and show and season is not None and episode is not None:
            groups[show, season][episode].append(file.file)
    for (show, season), episodes in sorted(groups.items()):
        missing = []
        previous = 0
        for number in sorted(episodes):
            if number > previous + 1:
                first = previous + 1
                missing.append(str(first) if first == number - 1 else f'{first}–{number - 1}')
            previous = number
        duplicates = [f'E{n}  ' + '\n'.join(paths) for n, paths in sorted(episodes.items()) if len(paths) > 1]
        yield show, str(season), str(len(episodes)), ', '.join(missing) or '—', '\n'.join(duplicates) or '—'


class Report(W.QDialog):
    def __init__(self, parent, title, columns, rows, note):
        super().__init__(parent)
        self.setWindowTitle(title)
        self.resize(940, 510)
        layout = W.QVBoxLayout(self)
        layout.addWidget(W.QLabel(note))
        table = self.table = W.QTableWidget(0, len(columns))
        table.setHorizontalHeaderLabels(columns)
        table.setEditTriggers(W.QAbstractItemView.NoEditTriggers)
        table.horizontalHeader().setSectionResizeMode(W.QHeaderView.Stretch)
        for row, values in enumerate(rows):
            table.insertRow(row)
            for col, value in enumerate(values):
                table.setItem(row, col, W.QTableWidgetItem(value))
        table.setSortingEnabled(True)
        table.resizeRowsToContents()
        for row in range(table.rowCount()):
            table.setRowHeight(row, min(100, table.rowHeight(row)))
        layout.addWidget(table)
        detail = W.QPlainTextEdit()
        detail.setReadOnly(True)
        detail.setMaximumHeight(120)
        detail.setPlaceholderText('Select a cell to read its full value.' if table.rowCount() else 'No matching rows.')
        table.currentItemChanged.connect(lambda item, old: detail.setPlainText(item.text() if item else ''))
        layout.addWidget(detail)
        buttons = W.QDialogButtonBox(W.QDialogButtonBox.Close)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)


class Transfer(W.QDialog):
    """Choose a source and fields once, then validate every destination before staging."""
    def __init__(self, parent, files, current, settings, crew_names):
        super().__init__(parent)
        self.setWindowTitle(f'Copy metadata and templates · {len(files)} selected')
        self.resize(680, 470)
        self.files, self.settings, self.crew_names = files, settings, crew_names
        self.updates = []
        layout = W.QVBoxLayout(self)
        layout.addWidget(W.QLabel('Choose a source and check the fields to copy to the selected files.'))
        self.source = W.QComboBox()
        for file in parent.model.mediafiles:
            data = json.loads(exchange.export_data(file, '.json'))
            self.source.addItem(file.file, data)
            if file is current:
                self.source.setCurrentIndex(self.source.count() - 1)
        self.start = self.source.count()
        try:
            self.templates = json.loads(settings.value('editing/templates', '{}', type=str))
            if not isinstance(self.templates, dict) or not all(isinstance(v, dict) for v in self.templates.values()):
                raise ValueError
        except ValueError:
            raise ValueError('Invalid templates in tagmkv.ini.') from None
        for name, data in self.templates.items():
            self.source.addItem('Template · ' + name, data)
        layout.addWidget(self.source)
        self.fields = W.QListWidget()
        layout.addWidget(self.fields)
        self.protect = W.QCheckBox('Preserve pending edits on destination files')
        self.protect.setChecked(True)
        layout.addWidget(self.protect)
        buttons = W.QDialogButtonBox(W.QDialogButtonBox.Cancel)
        buttons.addButton('Save template…', W.QDialogButtonBox.ActionRole).clicked.connect(self.save_template)
        self.delete = buttons.addButton('Delete template', W.QDialogButtonBox.ActionRole)
        self.delete.clicked.connect(self.remove_template)
        buttons.addButton('Apply to selection', W.QDialogButtonBox.AcceptRole)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)
        self.source.currentIndexChanged.connect(self.refresh)
        self.refresh()

    def refresh(self):
        self.fields.clear()
        self.delete.setEnabled(self.source.currentIndex() >= self.start)
        for key, value in self.source.currentData().items():
            if value in ('', None, [], {}):
                continue
            text = display(value)
            item = W.QListWidgetItem(key.replace('_', ' ').title() + '   ·   ' + ' '.join(text.split())[:90])
            item.setToolTip(text)
            item.setData(Qt.UserRole, key)
            item.setCheckState(Qt.Unchecked)
            self.fields.addItem(item)

    def selected(self):
        data = self.source.currentData()
        keys = [self.fields.item(i) for i in range(self.fields.count())]
        return {item.data(Qt.UserRole): data[item.data(Qt.UserRole)] for item in keys if item.checkState()}

    def persist(self):
        self.settings.setValue('editing/templates', json.dumps(self.templates, ensure_ascii=False))
        self.settings.sync()

    def save_template(self):
        values = self.selected()
        if not values:
            return W.QMessageBox.information(self, 'Template', 'Check at least one field.')
        name, ok = W.QInputDialog.getText(self, 'Save template', 'Template name')
        name = name.strip()
        if ok and name:
            if name in self.templates:
                return W.QMessageBox.warning(self, 'Template', 'Choose a unique name.')
            self.templates[name] = values
            self.persist()
            self.source.addItem('Template · ' + name, values)
            self.source.setCurrentIndex(self.source.count() - 1)

    def remove_template(self):
        index = self.source.currentIndex()
        if index >= self.start and W.QMessageBox.question(self, 'Delete template', 'Delete the selected template?',
                                                          W.QMessageBox.Yes | W.QMessageBox.Cancel,
                                                          W.QMessageBox.Cancel) == W.QMessageBox.Yes:
            del self.templates[list(self.templates)[index - self.start]]
            self.persist()
            self.source.removeItem(index)

    def accept(self):
        values = self.selected()
        if not values:
            return
        updates = []
        for file in self.files:
            if file.read_error:
                continue
            protected = file.changed_fields() if self.protect.isChecked() else set()
            fields = {key: value for key, value in values.items() if key not in protected}
            if fields:
                try:
                    tags = exchange.proposed_tags(file, fields, self.crew_names)
                except ValueError as error:
                    W.QMessageBox.warning(self, 'Cannot copy metadata', str(error))
                    return
                if tags != file.metadata['tags']:
                    updates.append((file, tags))
        self.updates = updates
        super().accept()
