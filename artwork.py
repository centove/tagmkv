"""Manage named Matroska artwork without touching other attachments."""
import base64
from dataclasses import dataclass, field
from pathlib import Path
import re
import subprocess
import tempfile

from PyQt5 import QtCore, QtGui, QtWidgets as W

from metadata_backup import identify

MAX_BYTES = 16 * 1024 * 1024
ROLES = {'cover': 'Primary cover', 'poster2': 'Alternate poster 2', 'poster3': 'Alternate poster 3',
         'backdrop': 'Background', 'small_cover': 'Thumbnail'}


def matches_role(name, role):
    stem = '(cover|poster)' if role == 'cover' else re.escape(role)
    return re.fullmatch(stem + r'\.(jpg|jpeg|png)', name, re.I)


def image_format(data, *, dimensions=False):
    if not 0 < len(data) <= MAX_BYTES:
        raise ValueError('Choose an image up to 16 MiB.')
    buffer = QtCore.QBuffer()
    buffer.setData(data)
    buffer.open(QtCore.QIODevice.ReadOnly)
    reader = QtGui.QImageReader(buffer)
    fmt = bytes(reader.format())
    if fmt not in (b'jpeg', b'png'):
        raise ValueError('Choose a JPEG or PNG image.')
    size = reader.size()
    if size.isEmpty() or size.width() * size.height() > 24000000:
        raise ValueError('Choose a readable image up to 24 megapixels.')
    if dimensions:
        return size
    reader.setScaledSize(size.scaled(400, 360, QtCore.Qt.KeepAspectRatio))
    image = reader.read()
    if image.isNull():
        raise ValueError('Cannot decode the image.')
    return ('png' if fmt == b'png' else 'jpg'), image


@dataclass(frozen=True)
class Cover:
    name: str
    data: bytes
    description: str = ''
    uid: int = field(default=None, compare=False)

    def record(self):
        return dict(name=self.name, data=base64.b64encode(self.data).decode('ascii'),
                    description=self.description, uid=self.uid)

    @classmethod
    def from_record(cls, record, role='cover', *, draft=False):
        if record is None:
            return None
        if (not isinstance(record, dict) or not isinstance(record.get('name'), str)
                or not matches_role(record['name'], role) or not isinstance(record.get('data'), str)
                or not isinstance(record.get('description'), str)
                or not ((draft and record.get('uid') is None)
                        or (type(record.get('uid')) is int and 0 < record['uid'] < 2**64))):
            raise ValueError('Invalid cover backup.')
        data = base64.b64decode(record['data'], validate=True)
        image_format(data)
        return cls(record['name'], data, record['description'], record.get('uid'))


def read_cover(filename, merge, extract, role='cover'):
    attachments = identify(merge, filename).get('attachments', [])
    covers = [a for a in attachments if matches_role(a['file_name'], role)]
    if not covers:
        return None
    if len(covers) != 1:
        raise ValueError('Multiple cover or poster attachments found. No artwork will be changed.')
    item = covers[0]
    uid = item['properties'].get('uid')
    if not uid or sum(a['properties'].get('uid') == uid for a in attachments) != 1:
        raise ValueError('The artwork has no unique attachment ID.')
    if item['size'] > MAX_BYTES:
        raise ValueError('Embedded artwork exceeds 16 MiB.')
    with tempfile.TemporaryDirectory() as folder:
        path = Path(folder) / 'image'
        result = subprocess.run([extract, str(filename), 'attachments', f"{item['id']}:{path}"],
                                capture_output=True, text=True)
        if result.returncode not in (0, 1) or not path.exists() or path.stat().st_size != item['size']:
            raise ValueError('Could not extract the embedded artwork.')
        data = path.read_bytes()
    image_format(data)
    return Cover(item['file_name'], data, item.get('description', ''), uid)


def attachment_args(folder, previous, desired, role='cover'):
    if previous == desired:
        return []
    if desired is None:
        return ['--delete-attachment', f'={previous.uid}']
    fmt, _ = image_format(desired.data)
    path = Path(folder) / (role + '.' + fmt)
    path.write_bytes(desired.data)
    args = ['--attachment-name', desired.name, '--attachment-mime-type',
            'image/jpeg' if fmt == 'jpg' else 'image/png',
            '--attachment-description', desired.description]
    if previous:
        return args + ['--replace-attachment', f'={previous.uid}:{path}']
    if desired.uid:
        args += ['--attachment-uid', str(desired.uid)]
    return args + ['--add-attachment', str(path)]


def crop_cover(cover, rect):
    size = image_format(cover.data, dimensions=True)
    if not rect.isValid() or not QtCore.QRect(QtCore.QPoint(), size).contains(rect):
        raise ValueError('Select a rectangle inside the image.')
    source = QtGui.QImage.fromData(cover.data)
    if source.isNull():
        raise ValueError('Cannot decode artwork.')
    output = QtCore.QBuffer()
    output.open(QtCore.QIODevice.WriteOnly)
    fmt = 'PNG' if cover.name.lower().endswith('.png') else 'JPEG'
    if not source.copy(rect).save(output, fmt, 94 if fmt == 'JPEG' else -1):
        raise ValueError('Cannot encode artwork.')
    data = bytes(output.data())
    image_format(data)
    return Cover(cover.name, data, cover.description, cover.uid)


class CropPreview(W.QLabel):
    def __init__(self, cover):
        super().__init__()
        self.size_px = image_format(cover.data, dimensions=True)
        self.setPixmap(QtGui.QPixmap.fromImage(image_format(cover.data)[1]))
        self.setFixedSize(self.pixmap().size())
        self.setCursor(QtCore.Qt.CrossCursor)
        self.band = W.QRubberBand(W.QRubberBand.Rectangle, self)
        self.origin = None
        self.selection = QtCore.QRect()

    def mousePressEvent(self, event):
        self.origin = event.pos()
        self.band.setGeometry(QtCore.QRect(self.origin, self.origin))
        self.band.show()

    def mouseMoveEvent(self, event):
        if self.origin is not None:
            self.band.setGeometry(QtCore.QRect(self.origin, event.pos()).normalized().intersected(self.rect()))

    def mouseReleaseEvent(self, event):
        self.mouseMoveEvent(event)
        self.origin = None
        area = self.band.geometry()
        scale = QtGui.QTransform.fromScale(self.size_px.width() / self.width(), self.size_px.height() / self.height())
        self.selection = scale.mapRect(area).intersected(QtCore.QRect(QtCore.QPoint(), self.size_px))


class ArtworkDialog(W.QDialog):
    def __init__(self, parent, file):
        super().__init__(parent)
        self.setWindowTitle('Artwork — ' + file.metadata['file_name'])
        self.file = file
        self.role = 'cover'
        self.images = {'cover': file.metadata['tags']['cover']}
        layout = W.QVBoxLayout(self)
        self.selector = W.QComboBox()
        for key, label in ROLES.items():
            self.selector.addItem(label, key)
        self.selector.currentIndexChanged.connect(self.switch_role)
        layout.addWidget(self.selector)
        self.preview = W.QLabel()
        self.preview.setAlignment(QtCore.Qt.AlignCenter)
        self.preview.setMinimumSize(400, 360)
        layout.addWidget(self.preview)
        self.caption = W.QLabel()
        layout.addWidget(self.caption)
        self.crop = W.QPushButton('Crop image…')
        self.crop.clicked.connect(self.crop_image)
        layout.addWidget(self.crop)
        self.batch = W.QCheckBox('Also assign the displayed image to the other selected files')
        self.batch.setVisible(hasattr(parent, 'selected_media_files') and len(parent.selected_media_files()) > 1)
        layout.addWidget(self.batch)
        buttons = W.QDialogButtonBox(W.QDialogButtonBox.Cancel)
        self.tmdb_button = buttons.addButton('TMDB posters…', W.QDialogButtonBox.ActionRole)
        buttons.addButton('Choose image…', W.QDialogButtonBox.ActionRole).clicked.connect(self.choose)
        self.remove = buttons.addButton('Remove', W.QDialogButtonBox.ActionRole)
        self.remove.clicked.connect(lambda: self.show_cover(None))
        buttons.addButton('Apply', W.QDialogButtonBox.AcceptRole)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)
        self.show_cover(self.images[self.role])

    def switch_role(self, index):
        role = self.selector.itemData(index)
        if role not in self.images:
            try:
                self.file.load_cover(role)
            except (OSError, ValueError) as err:
                self.selector.setCurrentIndex(self.selector.findData(self.role))
                W.QMessageBox.warning(self, 'Cannot load artwork', str(err))
                return
            self.images[role] = self.file.metadata['tags'][role]
        self.role = role
        self.show_cover(self.images[role])

    def show_cover(self, cover):
        if cover and not matches_role(cover.name, self.role):
            cover = Cover(self.role + Path(cover.name).suffix, cover.data, cover.description)
        self.images[self.role] = self.cover = cover
        self.remove.setEnabled(cover is not None)
        self.crop.setEnabled(cover is not None)
        self.batch.setChecked(False)
        self.batch.setEnabled(cover is not None)
        if cover is None:
            self.preview.setText('No artwork in this slot')
            self.caption.setText('Choose a JPEG or PNG cover. Changes take effect on Save.')
        else:
            self.preview.setPixmap(QtGui.QPixmap.fromImage(image_format(cover.data)[1]))
            size = image_format(cover.data, dimensions=True)
            self.caption.setText(f'{cover.name}  ·  {size.width()} × {size.height()} px  ·  {len(cover.data) / 1024:.1f} KiB')

    def crop_image(self):
        dialog = W.QDialog(self)
        dialog.setWindowTitle('Crop artwork')
        layout = W.QVBoxLayout(dialog)
        layout.addWidget(W.QLabel('Drag a rectangle over the area to keep.'))
        preview = CropPreview(self.cover)
        layout.addWidget(preview, 0, QtCore.Qt.AlignCenter)
        buttons = W.QDialogButtonBox(W.QDialogButtonBox.Ok | W.QDialogButtonBox.Cancel)
        buttons.accepted.connect(dialog.accept)
        buttons.rejected.connect(dialog.reject)
        layout.addWidget(buttons)
        if dialog.exec_() == W.QDialog.Accepted:
            try:
                self.show_cover(crop_cover(self.cover, preview.selection))
            except ValueError as error:
                W.QMessageBox.warning(self, 'Cannot crop artwork', str(error))
        dialog.deleteLater()

    def choose(self):
        name, _ = W.QFileDialog.getOpenFileName(self, 'Choose artwork', '', 'Images (*.png *.jpg *.jpeg *.PNG *.JPG *.JPEG)')
        if name:
            try:
                with open(name, 'rb') as stream:
                    data = stream.read(MAX_BYTES + 1)
                fmt, _ = image_format(data)
                self.show_cover(Cover('cover.' + fmt, data))
            except (OSError, ValueError) as err:
                W.QMessageBox.warning(self, 'Cannot use image', str(err))
