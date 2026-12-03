"""
Logging: the tagmkv logger, its console handler, the log window (View > Log), and the log level kept in the settings.
Uses Qt's offscreen platform and stubs TMDB, so no display or network is needed.
"""
import io
import logging
import threading

import pytest
from PyQt5 import QtCore
from PyQt5.QtWidgets import QApplication

import tagmkv
from test_settings import GOOD_KEY, app, settings_answer, tmdb, window  # noqa: F401  (shared fixtures)


@pytest.fixture(autouse=True)
def restore_logger():
    """Put the tagmkv logger back as it was, so a test that adds handlers or changes the level does not leak."""
    log = tagmkv.log
    saved = log.level, list(log.handlers), log.propagate
    yield log
    log.setLevel(saved[0])
    log.handlers[:] = saved[1]
    log.propagate = saved[2]


def test_parse_log_level():
    assert tagmkv.parse_log_level('debug') == 'DEBUG'
    assert tagmkv.parse_log_level(' Warning ') == 'WARNING'
    assert tagmkv.parse_log_level('chatty') == 'INFO'
    assert tagmkv.parse_log_level('') == 'INFO'
    assert tagmkv.parse_log_level(None, default='ERROR') == 'ERROR'


def test_log_level_is_a_setting_with_a_default():
    assert tagmkv.get_setting('logging/level') == 'INFO'
    tagmkv.set_setting('logging/level', 'DEBUG')
    assert tagmkv.get_setting('logging/level') == 'DEBUG'


def test_console_logging_writes_at_the_level_set(restore_logger):
    stream = io.StringIO()
    assert tagmkv.setup_console_logging('warning', stream=stream) == 'WARNING'
    tagmkv.log.info('quiet')
    tagmkv.log.warning('loud')
    assert 'quiet' not in stream.getvalue()
    assert 'WARNING' in stream.getvalue() and 'loud' in stream.getvalue()


def test_console_logging_is_set_up_once(restore_logger):
    stream = io.StringIO()
    tagmkv.setup_console_logging('INFO', stream=stream)
    tagmkv.setup_console_logging('DEBUG', stream=stream)
    consoles = [h for h in tagmkv.log.handlers if getattr(h, 'tagmkv_console', False)]
    assert len(consoles) == 1
    assert tagmkv.log.level == logging.DEBUG


def test_log_window_shows_records(app):
    dock = tagmkv.LogWindow()
    try:
        tagmkv.set_log_level('DEBUG')
        tagmkv.log.debug('a debug line')
        tagmkv.log.error('it broke <badly>')
        text = dock.text()
        assert 'a debug line' in text
        assert 'it broke <badly>' in text and 'ERROR' in text
    finally:
        dock.detach()
    tagmkv.log.error('after detach')
    assert 'after detach' not in dock.text()


def test_log_window_shows_tracebacks(app):
    dock = tagmkv.LogWindow()
    try:
        try:
            raise ValueError('boom')
        except ValueError:
            tagmkv.log.exception('failed')
        assert 'Traceback' in dock.text() and 'ValueError: boom' in dock.text()
    finally:
        dock.detach()


def test_log_window_takes_records_from_worker_threads(app):
    dock = tagmkv.LogWindow()
    try:
        thread = threading.Thread(target=lambda: tagmkv.log.warning('from a worker'))
        thread.start()
        thread.join()
        # The record crosses to the GUI thread as a queued signal.
        QApplication.processEvents()
        assert 'from a worker' in dock.text()
    finally:
        dock.detach()


def test_log_window_clear(app):
    dock = tagmkv.LogWindow()
    try:
        tagmkv.log.warning('something')
        dock.clear_button.click()
        assert dock.text() == ''
    finally:
        dock.detach()


def test_worker_errors_are_logged(caplog):
    def fails(progress_callback):
        raise RuntimeError('worker failed')

    worker = tagmkv.Worker(fails, progress_callback=None)
    with caplog.at_level(logging.ERROR, logger='tagmkv'):
        worker.run()
    assert 'worker failed' in caplog.text
    assert caplog.records[-1].exc_info is not None


def test_unreadable_file_is_logged(media_file, mkvextract, caplog):
    mkvextract.error = OSError('no such program')
    with caplog.at_level(logging.WARNING, logger='tagmkv'):
        media_file('Movie (2001).mkv')
    assert 'Could not read tags' in caplog.text and 'no such program' in caplog.text


# The main window.

def test_window_uses_the_saved_log_level(window):
    tagmkv.set_setting('logging/level', 'WARNING')
    window()
    assert tagmkv.log.level == logging.WARNING


def test_command_line_level_overrides_the_setting(app, tmdb):
    tagmkv.save_api_key(GOOD_KEY)
    tagmkv.set_setting('logging/level', 'WARNING')
    win = tagmkv.MainWindow(log_level='DEBUG')
    try:
        assert tagmkv.log.level == logging.DEBUG
        assert tagmkv.get_setting('logging/level') == 'WARNING'
    finally:
        win.close()


def test_view_menu_toggles_the_log_window(window):
    win = window()
    win.show()
    assert win.log_window.isHidden()
    win.actionShowLog.trigger()
    assert win.log_window.isVisible()
    tagmkv.log.warning('shown in the window')
    assert 'shown in the window' in win.log_window.text()


def test_log_window_is_remembered(window):
    win = window()
    win.show()
    win.actionShowLog.trigger()
    win.close()
    again = window()
    again.show()
    assert again.log_window.isVisible()


def test_closing_the_window_detaches_its_handler(window):
    win = window()
    handler = win.log_window.handler
    assert handler in tagmkv.log.handlers
    win.close()
    assert handler not in tagmkv.log.handlers


def test_settings_dialog_changes_the_log_level(window, settings_answer):
    win = window()
    settings_answer.edit = lambda d: d.log_level.setCurrentText('ERROR')
    win.settings_dialog()
    assert tagmkv.get_setting('logging/level') == 'ERROR'
    assert tagmkv.log.level == logging.ERROR


def test_settings_dialog_shows_the_log_level(app):
    tagmkv.set_setting('logging/level', 'DEBUG')
    d = tagmkv.SettingsDialog()
    assert d.log_level.currentText() == 'DEBUG'


def form_fits(win):
    """True when the form has at least the room its layout needs, so no widget overlaps another or is cut off."""
    form = win.form_scroll.widget()
    return form.height() >= form.layout().minimumSize().height()


def test_docked_log_window_does_not_squeeze_the_form(window):
    win = window()
    win.resize(935, 700)
    win.show()
    win.actionShowLog.trigger()
    QApplication.processEvents()
    assert win.log_window.isVisible()
    # The form keeps the room it needs and scrolls instead, so no widget overlaps another.
    assert form_fits(win)
    assert win.form_scroll.verticalScrollBar().maximum() > 0


def test_log_window_opens_short(window):
    win = window()
    win.resize(935, 886)
    win.show()
    win.actionShowLog.trigger()
    QApplication.processEvents()
    assert win.log_window.height() <= tagmkv.MainWindow.LOG_DOCK_HEIGHT + 10


def test_form_needs_no_scrolling_when_there_is_room(window):
    win = window()
    win.resize(1000, 1300)
    win.show()
    QApplication.processEvents()
    assert form_fits(win)
    assert win.form_scroll.verticalScrollBar().maximum() == 0


def lookup_in_view(win):
    """True when the whole Lookup button is on screen: inside the window, above the log dock and not scrolled away."""
    button = win.media_file_metadata_lookup_btn
    if not button.isVisible():
        return False
    rect = QtCore.QRect(button.mapTo(win, QtCore.QPoint(0, 0)), button.size())
    if not win.rect().contains(rect):
        return False
    return not (win.log_window.isVisible() and rect.intersects(win.log_window.geometry()))


def test_lookup_stays_in_view_with_the_log_docked(window):
    win = window()
    win.resize(935, 700)
    win.show()
    win.actionShowLog.trigger()
    QApplication.processEvents()
    assert win.form_scroll.verticalScrollBar().maximum() > 0
    # In view without scrolling, and still in view with the form scrolled either way.
    assert lookup_in_view(win)
    win.form_scroll.verticalScrollBar().setValue(win.form_scroll.verticalScrollBar().maximum())
    QApplication.processEvents()
    assert lookup_in_view(win)


def test_lookup_stays_in_view_with_a_tall_saved_dock(window):
    """A dock left tall, as a layout saved before the form scrolled could be, still leaves the form and Lookup room."""
    win = window()
    win.resize(935, 918)
    win.show()
    win.actionShowLog.trigger()
    win.resizeDocks([win.log_window], [800], QtCore.Qt.Vertical)
    win.close()
    again = window()
    again.show()
    QApplication.processEvents()
    assert again.log_window.isVisible()
    assert again.form_scroll.height() >= tagmkv.MainWindow.FORM_MIN_SIZE[1]
    assert lookup_in_view(again)


def test_log_window_docks_below_the_action_bar(window):
    win = window()
    win.resize(935, 918)
    win.show()
    win.actionShowLog.trigger()
    QApplication.processEvents()
    bar = QtCore.QRect(win.action_bar.mapTo(win, QtCore.QPoint(0, 0)), win.action_bar.size())
    button = QtCore.QRect(win.media_file_metadata_lookup_btn.mapTo(win, QtCore.QPoint(0, 0)),
                          win.media_file_metadata_lookup_btn.size())
    assert bar.contains(button)
    assert win.log_window.geometry().top() >= bar.bottom()
