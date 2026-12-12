"""Render the same vector mark for native desktop icon formats."""
from pathlib import Path
import struct

from PyQt5.QtCore import Qt
from PyQt5.QtGui import QGuiApplication, QImage, QPainter
from PyQt5.QtSvg import QSvgRenderer


def render(folder):
    app = QGuiApplication.instance() or QGuiApplication(['icons', '-platform', 'offscreen'])
    source = QSvgRenderer(str(Path(__file__).with_name('tagmkv.svg')))
    if not source.isValid():
        raise ValueError('Invalid icon')
    images = {}
    for size in (16, 24, 32, 48, 64, 128, 256, 512, 1024):
        image = QImage(size, size, QImage.Format_ARGB32)
        image.fill(Qt.transparent)
        painter = QPainter(image)
        source.render(painter)
        painter.end()
        path = folder / f'{size}.png'
        if not image.save(str(path)):
            raise OSError('Could not write icon')
        images[size] = path.read_bytes()
    sizes = (16, 24, 32, 48, 64, 128, 256)
    header = struct.pack('<HHH', 0, 1, len(sizes))
    data = b''
    for size in sizes:
        header += struct.pack('<BBBBHHII', size % 256, size % 256, 0, 0, 1, 32,
                              len(images[size]), 6 + 16 * len(sizes) + len(data))
        data += images[size]
    (folder / 'tagmkv.ico').write_bytes(header + data)
    chunks = b''
    for size, key in zip((16, 32, 64, 128, 256, 512, 1024), (b'icp4', b'icp5', b'icp6', b'ic07', b'ic08', b'ic09', b'ic10')):
        chunks += struct.pack('>4sI', key, 8 + len(images[size])) + images[size]
    (folder / 'tagmkv.icns').write_bytes(b'icns' + struct.pack('>I', 8 + len(chunks)) + chunks)
