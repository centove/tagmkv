"""Optional embedded playback for the chapter editor. Positions are in milliseconds."""
from pathlib import Path

from PyQt5 import QtCore as C, QtGui as G, QtWidgets as W
from PyQt5.QtCore import Qt

from container_tools import nanoseconds


def clock(ms):
    minutes, seconds = divmod(ms // 1000, 60)
    hours, minutes = divmod(minutes, 60)
    return f'{hours:02}:{minutes:02}:{seconds:02}.{ms % 1000:03}'


class Timeline(W.QSlider):
    """Click or drag anywhere to scrub. Ticks above the groove mark chapter starts."""
    def __init__(self, table):
        super().__init__(Qt.Horizontal)
        self.table = table
        self.setAccessibleName('Playback position')
        self.setMinimumHeight(32)
        self.setRange(0, 0)
        self.starts = None
        table.itemChanged.connect(self.invalidate)
        table.model().rowsRemoved.connect(self.invalidate)
        table.currentCellChanged.connect(self.invalidate)

    def invalidate(self, *_):
        self.starts = None
        self.update()

    def geometry_options(self):
        option = W.QStyleOptionSlider()
        self.initStyleOption(option)
        style = self.style()
        handle = style.subControlRect(style.CC_Slider, option, style.SC_SliderHandle, self)
        return handle.width() // 2, max(1, self.width() - handle.width()), option.upsideDown

    def scrub(self, event):
        offset, span, reverse = self.geometry_options()
        self.setSliderPosition(W.QStyle.sliderValueFromPosition(0, self.maximum(),
                                                               event.x() - offset, span, reverse))

    def mousePressEvent(self, event):
        if event.button() == Qt.LeftButton:
            self.setSliderDown(True)
            self.scrub(event)

    def mouseMoveEvent(self, event):
        if self.isSliderDown():
            self.scrub(event)

    def mouseReleaseEvent(self, event):
        if event.button() == Qt.LeftButton:
            self.scrub(event)
            self.setSliderDown(False)

    def paintEvent(self, event):
        super().paintEvent(event)
        if not self.maximum():
            return
        offset, span, reverse = self.geometry_options()
        painter = G.QPainter(self)
        if self.starts is None:
            self.starts = [marker(self.table, row, 0) for row in range(self.table.rowCount())]
        for row, ms in enumerate(self.starts):
            if ms is None or ms > self.maximum():
                continue
            x = offset + W.QStyle.sliderPositionFromValue(0, self.maximum(), ms, span, reverse)
            selected = row == self.table.currentRow()
            painter.setPen(G.QPen(self.palette().highlight() if selected else self.palette().text(),
                                  4 if selected else 2))
            painter.drawLine(x, 0, x, 10 if selected else 6)


def marker(table, row, column):
    item = table.item(row, column) if row >= 0 else None
    if item:
        try:
            return nanoseconds(item.text().strip()) // 1_000_000
        except ValueError:
            return None


class Player(W.QWidget):
    def __init__(self, editor, filename):
        super().__init__(editor)
        from PyQt5.QtMultimedia import QMediaContent, QMediaPlayer
        from PyQt5.QtMultimediaWidgets import QVideoWidget

        self.editor = editor
        self.media = QMediaPlayer(self)
        if not self.media.isAvailable():
            self.deleteLater()
            raise RuntimeError('No Qt media playback backend is installed.')
        layout = W.QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        self.video = QVideoWidget()
        self.video.setMinimumHeight(130)
        self.video.setSizePolicy(W.QSizePolicy.Ignored, W.QSizePolicy.Ignored)
        layout.addWidget(self.video, 2)
        self.media.setVideoOutput(self.video)
        self.media.setNotifyInterval(50)
        self.timeline = Timeline(editor.table)
        self.timeline.setEnabled(False)
        self.timeline.setSingleStep(100)
        self.timeline.setPageStep(5000)
        layout.addWidget(self.timeline)
        controls = W.QHBoxLayout()
        layout.addLayout(controls)

        def button(label, action):
            widget = W.QPushButton(label)
            widget.setAutoDefault(False)
            widget.clicked.connect(action)
            controls.addWidget(widget)
            return widget

        self.play = button('Play', self.toggle)
        self.steps = []
        for delta, label in [(-5000, '−5 s'), (-100, '−0.1 s'), (100, '+0.1 s'), (5000, '+5 s')]:
            self.steps.append(button(label, lambda checked, d=delta: self.step(d)))
        self.mute = button('Mute', self.media.setMuted)
        self.mute.setCheckable(True)
        controls.addStretch()
        self.time = W.QLabel()
        controls.addWidget(self.time)
        controls = W.QHBoxLayout()
        layout.addLayout(controls)
        self.jump = [button('Go to start', lambda: self.goto(0)), button('Go to end', lambda: self.goto(3))]
        controls.addStretch()
        self.start = button('Set start here', lambda: self.mark(0))
        self.end = button('Set end here', lambda: self.mark(3))
        self.insert = button('Add chapter here', lambda: self.mark(None))
        self.notice = W.QLabel('Loading video…')
        self.notice.setTextFormat(Qt.PlainText)
        self.notice.setWordWrap(True)
        layout.addWidget(self.notice)
        self.timeline.valueChanged.connect(self.seek)
        self.media.positionChanged.connect(self.position)
        self.media.durationChanged.connect(self.duration)
        self.media.stateChanged.connect(lambda *_: self.play.setText('Pause' if self.playing() else 'Play'))
        self.media.seekableChanged.connect(self.controls)
        self.media.videoAvailableChanged.connect(self.controls)
        self.media.error.connect(self.controls)
        editor.table.currentCellChanged.connect(self.controls)
        editor.table.itemChanged.connect(self.controls)
        self.media.setMedia(QMediaContent(C.QUrl.fromLocalFile(str(Path(filename).absolute()))))
        self.duration(self.media.duration())
        self.media.pause()

    def controls(self, *_):
        error = self.media.errorString()
        ready = self.media.isVideoAvailable() and self.media.isSeekable() and self.timeline.maximum() > 0
        ready = ready and not error
        self.play.setEnabled(not error)
        self.timeline.setEnabled(ready)
        self.insert.setEnabled(ready and self.timeline.value() < self.timeline.maximum())
        for button in self.steps:
            button.setEnabled(ready)
        row = self.editor.table.currentRow()
        for button in (self.start, self.end):
            button.setEnabled(ready and row >= 0)
        for button, col in zip(self.jump, (0, 3)):
            button.setEnabled(ready and marker(self.editor.table, row, col) is not None)
        self.notice.setText(error or ('' if ready else 'Waiting for seekable video. Check your media codecs if playback fails.'))
        self.notice.setVisible(bool(self.notice.text()))

    def duration(self, ms):
        self.timeline.setMaximum(max(0, min(ms, 2147483647)))
        self.position(self.media.position())
        self.controls()

    def position(self, ms):
        if not self.timeline.isSliderDown():
            with C.QSignalBlocker(self.timeline):
                self.timeline.setValue(ms)
        if self.timeline.isEnabled():
            self.insert.setEnabled(self.timeline.value() < self.timeline.maximum())
        self.time.setText(f'{clock(self.timeline.value())} / {clock(self.timeline.maximum())}')

    def playing(self):
        return self.media.state() == self.media.PlayingState

    def toggle(self):
        if self.playing():
            self.media.pause()
        else:
            self.media.play()

    def seek(self, ms):
        self.media.pause()
        self.media.setPosition(ms)
        self.position(ms)

    def step(self, delta):
        self.seek(max(0, min(self.timeline.maximum(), self.timeline.value() + delta)))

    def goto(self, column):
        ms = marker(self.editor.table, self.editor.table.currentRow(), column)
        if ms is not None:
            self.seek(min(ms, self.timeline.maximum()))

    def mark(self, column):
        self.media.pause()
        self.editor.mark_position(column, self.timeline.value())

    def shutdown(self):
        self.media.stop()
        from PyQt5.QtMultimedia import QMediaContent
        self.media.setMedia(QMediaContent())
