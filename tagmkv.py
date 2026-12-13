#!/usr/bin/env python3
# 
# https://matroska.org/technical/tagging.html for details on the official tags
#
from __future__ import print_function, unicode_literals

import sys, os
import io
import json
import csv
from pathlib import Path
import re
import datetime
import subprocess
import threading
from time import monotonic
import queue
from collections import Counter, deque
from concurrent.futures import ThreadPoolExecutor, wait
import tempfile
import shutil
import copy
import argparse, traceback
import html
import logging
import lxml.etree as ET
from PyQt5 import QtCore, QtGui, QtWidgets, uic
from PyQt5.uic import loadUi
from PyQt5.QtWidgets import QApplication, QFileDialog, QListWidgetItem, QMessageBox, QDialog
from PyQt5.QtGui import QKeySequence, QColor, QStandardItemModel, QStandardItem, QPixmap
from PyQt5.QtCore import ( Qt, QDate, QUrl, QModelIndex, QItemSelectionModel, QObject, pyqtSignal, QRunnable,
                         pyqtSlot, QThreadPool, QSettings, QTimer)
from tmdbv3api import *
from tmdbv3api.exceptions import TMDbException

import exchange
import desktop_tools
import container_tools
from mkvtools import run_tool
import file_tools
import translations
import review_tools
from session_recovery import Journal
import tmdb_tools
from editing_dialogs import Credits, ImportReview, SaveBatch, SaveProgress
from metadata_backup import Backups, segment_info
from artwork import ROLES, ArtworkDialog, Cover, attachment_args, read_cover
from library_tools import BulkEdit, CustomTags, MetadataChecks, CUSTOM_NAME

# Where tagmkv.py lives, so UI files are found wherever it is run or imported from.
APP_DIR = os.path.dirname(os.path.abspath(__file__))
qt_creator_file = os.path.join(APP_DIR, "ui", "main_window.ui")
Ui_MainWindow, QtBaseClass = uic.loadUiType(qt_creator_file)


def standard_icon(*names):
    """
    The first icon found of `names`, so menus and buttons match the rest of the desktop. Each is either a freedesktop
    icon naming spec name such as 'document-open', looked up in the icon theme, or a QStyle.StandardPixmap from Qt's own
    built-in set, which is always there and so goes last as the fallback for a desktop with no theme or a sparse one.
    When none is found the icon is empty and the item shows its text alone.
    """
    for name in names:
        if isinstance(name, str):
            if QtGui.QIcon.hasThemeIcon(name):
                return QtGui.QIcon.fromTheme(name)
        elif name is not None:
            return QApplication.style().standardIcon(name)
    return QtGui.QIcon()


SP = QtWidgets.QStyle

#
# Logging. Everything tagmkv reports goes through the 'tagmkv' logger, which writes to the console (stderr) and, once
# the main window is up, to its log window (View > Log). The level comes from logging/level in tagmkv.ini, set from
# Edit > Preferences, and --log on the command line overrides it for one run.
#
log = logging.getLogger('tagmkv')
LOG_LEVELS = ['DEBUG', 'INFO', 'WARNING', 'ERROR', 'CRITICAL']
DEFAULT_LOG_LEVEL = 'INFO'
LOG_FORMAT = '%(asctime)s %(levelname)-8s %(message)s'
LOG_DATE_FORMAT = '%H:%M:%S'


def parse_log_level(name, default=DEFAULT_LOG_LEVEL):
    """The logging level for a name such as 'debug' or 'WARNING', or `default` when the name is not a level."""
    name = (name or '').strip().upper()
    return name if name in LOG_LEVELS else default


def set_log_level(name):
    """Set the level of the tagmkv logger, and so of the console and the log window, by name."""
    level = parse_log_level(name)
    log.setLevel(level)
    return level


def setup_console_logging(level=DEFAULT_LOG_LEVEL, stream=None):
    """Send tagmkv's log to the console (stderr by default). Calling it again only changes the level."""
    if not any(getattr(handler, 'tagmkv_console', False) for handler in log.handlers):
        handler = logging.StreamHandler(stream)
        handler.tagmkv_console = True
        handler.setFormatter(logging.Formatter(LOG_FORMAT, LOG_DATE_FORMAT))
        log.addHandler(handler)
    # The app's handlers show tagmkv's records, the root logger does not need to see them twice.
    log.propagate = False
    return set_log_level(level)


class QtLogHandler(logging.Handler):
    """
    A logging handler that hands each formatted record to Qt as a signal. Records can come from worker threads, the
    signal carries them over to the GUI thread, so the log window is only ever touched from there.
    """
    class Emitter(QObject):
        record = pyqtSignal(str, int)   # formatted message, levelno

    def __init__(self):
        super().__init__()
        self.emitter = self.Emitter()
        self.setFormatter(logging.Formatter(LOG_FORMAT, LOG_DATE_FORMAT))

    def emit(self, record):
        try:
            self.emitter.record.emit(self.format(record), record.levelno)
        except RuntimeError:
            # The window went away and took the emitter with it; nothing left to show the record in.
            pass
        except Exception:
            self.handleError(record)


def dark_palette():
    return QApplication.palette().color(QtGui.QPalette.Base).lightness() < 128


def error_style():
    return 'color: #ff9999' if dark_palette() else 'color: #b42323'


class LogWindow(QtWidgets.QDockWidget):
    """A dock showing tagmkv's log, coloured by level, with buttons to copy or clear it."""
    MAX_LINES = 5000
    COLOURS = {logging.DEBUG: '#757575', logging.WARNING: '#a74400', logging.ERROR: '#c62828',
               logging.CRITICAL: '#c62828'}

    def __init__(self, parent=None):
        super().__init__('Log', parent)
        self.setObjectName('logDock')
        body = QtWidgets.QWidget()
        layout = QtWidgets.QVBoxLayout(body)
        layout.setContentsMargins(2, 2, 2, 2)
        self.view = QtWidgets.QPlainTextEdit()
        self.view.setReadOnly(True)
        self.view.setMaximumBlockCount(self.MAX_LINES)
        self.view.setLineWrapMode(QtWidgets.QPlainTextEdit.NoWrap)
        self.view.setFont(QtGui.QFontDatabase.systemFont(QtGui.QFontDatabase.FixedFont))
        layout.addWidget(self.view)
        buttons = QtWidgets.QHBoxLayout()
        buttons.addStretch()
        self.copy_button = QtWidgets.QPushButton(standard_icon('edit-copy'), 'Copy')
        self.copy_button.clicked.connect(self.copy_all)
        self.clear_button = QtWidgets.QPushButton(standard_icon('edit-clear', SP.SP_DialogResetButton), 'Clear')
        self.clear_button.clicked.connect(self.view.clear)
        buttons.addWidget(self.copy_button)
        buttons.addWidget(self.clear_button)
        layout.addLayout(buttons)
        self.setWidget(body)

        self.handler = QtLogHandler()
        self.handler.emitter.record.connect(self.append)
        log.addHandler(self.handler)

    def append(self, message, levelno):
        colour = self.COLOURS.get(levelno)
        if colour and dark_palette():
            colour = {logging.DEBUG: '#bababa', logging.WARNING: '#ffc46b'}.get(levelno, '#ff9999')
        text = html.escape(message).replace('\n', '<br>')
        if colour:
            text = f'<span style="color:{colour}">{text}</span>'
        self.view.appendHtml(f'<span style="white-space:pre">{text}</span>')

    def text(self):
        return self.view.toPlainText()

    def copy_all(self):
        QApplication.clipboard().setText(self.text())

    def detach(self):
        """Stop receiving records, before the window goes away."""
        log.removeHandler(self.handler)
        self.handler.close()

'''
Thread support
'''
class WorkerSignals(QObject):
    '''
    Defines the signals available from a running worker thread.

    Supported signals are:

    finished
        No data

    error
        tuple (exctype, value, traceback.format_exc() )

    result
        object data returned from processing, anything

    progress
        int indicating % progress

    '''
    finished = pyqtSignal()
    error = pyqtSignal(tuple)
    result = pyqtSignal(object)
    progress = pyqtSignal(tuple)


class Worker(QRunnable):
    '''
    Worker thread

    Inherits from QRunnable to handler worker thread setup, signals and wrap-up.

    :param callback: The function callback to run on this worker thread. Supplied args and
                     kwargs will be passed through to the runner.
    :type callback: function
    :param args: Arguments to pass to the callback function
    :param kwargs: Keywords to pass to the callback function

    '''

    def __init__(self, fn, *args, **kwargs):
        super(Worker, self).__init__()

        # Store constructor arguments (re-used for processing)
        self.fn = fn
        self.args = args
        self.kwargs = kwargs
        self.signals = WorkerSignals()

        # Add the callback to our kwargs
        if self.kwargs['progress_callback']:
            self.kwargs['progress_callback'] = self.signals.progress
        else:
            log.debug("Worker %s has no progress callback", getattr(fn, '__name__', fn))


    @pyqtSlot()
    def run(self):
        '''
        Initialise the runner function with passed args, kwargs.
        '''

        # Retrieve args/kwargs here; and fire processing using them
        try:
            result = self.fn(*self.args, **self.kwargs)
        except:
            log.exception("Error in background task %s", getattr(self.fn, '__name__', self.fn))
            exctype, value = sys.exc_info()[:2]
            self.signals.error.emit((exctype, value, traceback.format_exc()))
        else:
            self.signals.result.emit(result)  # Return the result of the processing
        finally:
            self.signals.finished.emit()  # Done

#
# Matroska tag levels (TargetTypeValue) used for video, see https://matroska.org/technical/tagging.html
#
TARGET_COLLECTION = 70  # The TV show
TARGET_SEASON = 60      # A season of the show
TARGET_ITEM = 50        # The movie or the episode

# Official crew tags we read from and write to the file.
CREW_TAGS = ['DIRECTOR', 'ASSISTANT_DIRECTOR', 'DIRECTOR_OF_PHOTOGRAPHY', 'WRITTEN_BY', 'SCREENPLAY_BY',
             'PRODUCER', 'COPRODUCER', 'EXECUTIVE_PRODUCER', 'EDITED_BY', 'COMPOSER', 'ART_DIRECTOR',
             'PRODUCTION_DESIGNER', 'COSTUME_DESIGNER', 'CHOREOGRAPHER', 'SOUND_ENGINEER', 'PRODUCTION_STUDIO',
             'DISTRIBUTED_BY']
# Names older versions of tagmkv wrote, mapped to the name we use now.
LEGACY_CREW_TAGS = {'WRITEN_BY': 'WRITTEN_BY', 'ART_DIRECTION': 'ART_DIRECTOR',
                    'ORIGINAL_MUSIC_COMPOSER': 'COMPOSER', 'CASTING': '_CASTING'}
# Tags at the movie/episode level that are not crew.
NON_CREW_ITEM_TAGS = ['TITLE', 'SUBTITLE', 'PART_NUMBER', 'TOTAL_PARTS', 'DESCRIPTION', 'SUMMARY', 'SYNOPSIS',
                      'DATE_RELEASED', 'GENRE', 'TMDB', 'IMDB', 'TVDB', 'CONTENT_TYPE', 'ACTOR', 'SHOW', 'SEASON',
                      'EPISODE', 'MEDIA_TYPE', '_MEDIA_TYPE']


#
# Turn a crew job name into a tag name. Unofficial tags start with '_' and, like all tag names, may only use the
# characters A-Z, 0-9 and '_'.
#
def crew_tag_name(job):
    name = re.sub(r'[^A-Z0-9]+', '_', job.upper()).strip('_')
    if name in CREW_TAGS:
        return name
    return '_' + name


#
# Reading and writing the tag XML.
#
# The XML comes from mkvextract, but the file it was extracted from may come from anywhere: parse it without
# network access, the DTD or external entities. Internal entities are expanded (libxml2 limits how far), so no
# entity reference is copied into the XML we write back.
TAG_XML_PARSER_OPTIONS = dict(resolve_entities='internal', no_network=True, load_dtd=False, huge_tree=False)

# Characters XML 1.0 does not allow. lxml refuses text holding them, so they are dropped before writing.
XML_INVALID_CHARS = re.compile('[^\u0009\u000A\u000D\u0020-\uD7FF\uE000-\uFFFD\U00010000-\U0010FFFF]')

# Languages read in preference to others when a tag is given in several: undetermined and English.
PREFERRED_LANGUAGES = ('und', 'eng', 'en')


def parse_tag_xml(source):
    """Parse the tag XML in `source` (a file name or file object) and return the root element."""
    # A new parser each time: files are read on several threads at once, and an lxml parser must not be shared.
    return ET.parse(source, ET.XMLParser(**TAG_XML_PARSER_OPTIONS)).getroot()


def xml_safe(text):
    """`text` without the characters XML cannot hold."""
    return XML_INVALID_CHARS.sub('', text)


def is_preferred_language(simple):
    """True if a SimpleTag is a default tag in English or no particular language."""
    if (simple.findtext('TagDefault') or simple.findtext('DefaultLanguage') or '1').strip() == '0':
        return False
    language = (simple.findtext('TagLanguageBCP47') or simple.findtext('TagLanguageIETF')
                or simple.findtext('TagLanguage') or 'und').strip().lower()
    return language in PREFERRED_LANGUAGES or language.startswith('en-')


def validate_tag_xml(root):
    """Order preserved fields as required by the bundled DTD. Never load a file-supplied DTD."""
    orders = {
        'Targets': ('TrackUID', 'ChapterUID', 'AttachmentUID', 'EditionUID', 'TargetType', 'TargetTypeValue'),
        'Simple': ('Name', 'String', 'Binary', 'TagLanguage', 'TagLanguageBCP47', 'TagLanguageIETF',
                   'DefaultLanguage', 'TagDefault', 'Simple'),
    }
    for node in root.iter('Targets', 'Simple'):
        order = orders[node.tag]
        node[:] = sorted(node, key=lambda child: order.index(child.tag) if child.tag in order else len(order))
    try:
        with open(os.path.join(APP_DIR, 'matroskatags.dtd'), 'rb') as source:
            ET.DTD(source).assertValid(root)
    except (OSError, ET.LxmlError) as err:
        raise ValueError(f"Tag XML validation failed: {err}") from err


def backup_xml(content):
    root = parse_tag_xml(io.BytesIO(content.encode('utf8')))
    if root.tag != 'Tags' or root.xpath('Tag/Targets/*[contains(local-name(), "UID")]'):
        raise ValueError('Expected a global tag backup.')
    validate_tag_xml(root)
    return root


def file_version(path):
    try:
        info = os.stat(path)
    except FileNotFoundError:
        return None
    return info.st_dev, info.st_ino, info.st_size, info.st_mtime_ns, info.st_ctime_ns


def tag_values(root):
    """Compare tag contents independently of element order and omitted Matroska defaults."""
    def value(simple):
        language = simple.findtext('TagLanguage') or 'und'
        # MKVToolNix adds an explicit "und" when the input omits the language.
        ietf = simple.findtext('TagLanguageBCP47') or simple.findtext('TagLanguageIETF') or 'und'
        default = simple.findtext('TagDefault') or simple.findtext('DefaultLanguage') or '1'
        return (simple.findtext('Name'), simple.findtext('String'), simple.findtext('Binary'),
                language, ietf.lower(), default, frozenset(Counter(map(value, simple.findall('Simple'))).items()))

    return Counter((MediaFile.tag_level(tag), tag.findtext('Targets/TargetType'),
                    frozenset(Counter(map(value, tag.findall('Simple'))).items()))
                   for tag in root.findall('Tag'))


#
# The MediaFile class, represents a media file.
#
class MediaFile():
    tvshow_regex = re.compile(
        r'^(?P<show>.+?)(?:[ ._-]+|(?=s\d{2,3}e))(?:s(?:eason)?[ ._-]*(?P<season>\d{1,3})[ ._-]*e(?:pisode)?[ ._-]*'
        r'|(?P<alt_season>\d{1,2})x)(?P<episode>\d{1,3})(?=$|[ ._-]|e\d)(?P<episode_title>.*)$', re.I)
    yearRx = r'([\(\[ _\.\-])([1-2][0-9]{3})([\.\-\)\]_,+]|$)'
    sizeRx = r'(?i)([\s._-]+\[?)([0-9]{3,4}[ip])\]?(?=$|[ ._-])'
    sizes = ['480p', '720p', '1080p', '480i', '720i', '1080i']
    '''
    Media Type  Stik
    Normal (Music)  1
    Audiobook   2
    Music Video 6
    Movie       9
    TV Show     10
    Booklet     11
    Ringtone    14
    '''
    media_types = { 0: 'Unknown', 1: 'Music', 2: 'Audiobook', 6: 'Music Video', 9: 'Movie',
                10: 'TV Show', 11: 'Booklet', 14: 'Ringtone'}

    def __init__(self, file):
        self.file = file
        self.metadata = {'file_path': os.path.dirname(file), 'file_name': os.path.basename(file),
                         'tags': {'cast': [], 'genres': [], 'crew': []}}
        self.changes = False
        # SimpleTags read from the file that tagmkv does not edit, written back as they are. See read_tags.
        self.extra_tags = []
        self.tag_templates = {}
        self.read_error = None

        # get some sane defaults for the file.
        self.parse_filename(os.path.basename(file))
        # see if we have metadata in the file
        self.source_xml = ET.Element('Tags')
        self.source_fields = {}
        try:
            self.version = file_version(file)
            self.analyze_file()
        except OSError as err:
            self.read_error = str(err)
            log.warning("Could not read tags from %s: %s", self.file, err)
        self.metadata['tags']['custom'], self.protected_names = self.custom_fields()
        self.metadata['tags'].setdefault('translations', {})
        self.undo_stack = deque(maxlen=100)
        self.redo_stack = deque(maxlen=100)
        self.snapshot()

    def disk_cover(self, role='cover'):
        return read_cover(self.file, tool_path('mkvmerge'), tool_path('mkvextract'), role)

    def load_cover(self, role='cover'):
        # Older history entries represent the same disk image.
        if role not in self.saved_tags:
            if file_version(self.file) != self.version:
                raise ValueError('The file changed on disk. Reopen it before editing artwork.')
            original = self.disk_cover() if role == 'cover' else self.disk_cover(role)
            for state in [self.saved_tags, self.metadata['tags'], *self.undo_stack, *self.redo_stack]:
                state[role] = original

    def load_container(self, key):
        if self.read_error or self.version is None or file_version(self.file) != self.version:
            raise ValueError('Cannot verify the file. Reopen it before editing tracks or chapters.')
        if key not in self.saved_tags:
            original = container_tools.read(self.file, key, tool_path)
            if file_version(self.file) != self.version:
                raise ValueError('File changed while reading. Reopen it before editing.')
            for state in [self.saved_tags, self.metadata['tags'], *self.undo_stack, *self.redo_stack]:
                state[key] = original

    def snapshot(self):
        self.saved_tags = copy.deepcopy(self.metadata['tags'])
        self.changes = False

    def revert(self):
        self.apply_edit(copy.deepcopy(self.saved_tags))

    def apply_edit(self, tags):
        # Edits replace lists rather than mutating them, so text edits can share cast/crew data.
        if tags == self.metadata['tags']:
            return False
        self.undo_stack.append(self.metadata['tags'])
        self.redo_stack.clear()
        self.metadata['tags'] = tags
        self.changes = bool(self.changed_fields())
        return True

    def move_history(self, redo=False):
        source, dest = (self.redo_stack, self.undo_stack) if redo else (self.undo_stack, self.redo_stack)
        if not source:
            return False
        dest.append(self.metadata['tags'])
        self.metadata['tags'] = source.pop()
        self.changes = bool(self.changed_fields())
        return True

    def changed_fields(self):
        tags = self.metadata['tags']
        # UI controls may return a string instead of the original numeric value.
        def normalized(values, key):
            value = values.get(key, '')
            return str(value) if isinstance(value, int) else value

        return {key for key in tags.keys() | self.saved_tags.keys()
                if normalized(tags, key) != normalized(self.saved_tags, key)}

    def __str__(self):
        return "{}".format(
            {k: val for k, val in self.__dict__.items() if not str(hex(id(val))) in str(val)}
            )

    #
    # Record an edit made in the UI. metadata['tags'] is what gets written to the file on save, so this updates it
    # and marks the file as changed. An empty value removes the tag from the file.
    # Returns True if anything changed.
    #
    def set_tag(self, name, value):
        tags = self.metadata['tags']
        key = name.lower()
        if value is None and key not in ROLES:
            value = ''
        if key in tags and str(tags[key]) == str(value):
            return False
        return self.apply_edit({**tags, key: value})

    def set_genres(self, genres):
        return self.apply_edit(dict(self.metadata['tags'], genres=list(genres), genre='|'.join(genres)))

    def is_tvshow(self):
        try:
            return int(self.metadata['tags'].get('media_type')) == 10
        except (TypeError, ValueError):
            return False

    def parse_year(self, file_name):
        year = None
        yearMatch = re.search(self.yearRx, file_name)
        if yearMatch:
            yearInt = int(yearMatch.group(2))
            if yearInt > 1900 and yearInt < (datetime.date.today().year + 1):
                year = yearInt
                # Leave a space so the words either side of the year don't run together.
                file_name = file_name.replace(yearMatch.group(1) + yearMatch.group(2) + yearMatch.group(3), ' ')
        return file_name, year

    def parse_size(self, file_name):
        size = None
        sizeMatch = re.search(self.sizeRx, file_name)
        if sizeMatch:
            size = sizeMatch.group(2).lower()
            tail = file_name[sizeMatch.end():]
            # Only discard release details following the resolution, never words in the title.
            if re.match(r'(?i)^[ ._-]+(?:WEB[- .]?DL|WEBRip|Blu[- .]?Ray|HDR(?:10\+?)?|x26[45]|HEVC|AV1)(?=$|[ ._-])', tail):
                tail = ''
            file_name = file_name[:sizeMatch.start()] + tail
        return file_name, size

    # We parse the filename and try and set the metadata to some sane defaults before we attempt to extract the actual
    # metadata from the file.
    def parse_filename(self, file_name):
        metadata = getattr(self, 'metadata')
        tags = metadata['tags']
        # Strip extension.
        file, ext = os.path.splitext(file_name)
        metadata['container'] = ext
        # pick off the year.
        file, year = self.parse_year(file)
        file, size = self.parse_size(file)
        if year:
            metadata['filename_year'] = year
            tags['year'] = QDate.fromString(str(year), 'yyyy').toString(Qt.ISODate)
        else:
            tags['year'] = str(QDate.currentDate().toString(Qt.ISODate))
        if size:
            tags['size'] = size
        # Bracketed scene episode numbers and release details without a resolution.
        file = re.sub(r'(?i)[ ._-]*\[((?:S\d{1,3}E|\d{1,2}x)\d{1,3})\]', r' \1 ', file)
        file = re.sub(r'(?i)[ ._-]+(?:WEB[ .-]?DL|WEBRip|Blu[ .-]?Ray|x26[45]|HEVC)'
                      r'(?:[._-]+\S+)?$', '', file)
        tvshow = re.search(self.tvshow_regex, file)
        if tvshow:
            show = re.sub(r"[\._-]", " ", tvshow.group('show'))
            episode = tvshow.group('episode')
            season = tvshow.group('season') or tvshow.group('alt_season')
            if re.match(r'(?i)^(?:[ ._-]*e\d+|-(?:s\d+e)?\d{1,3})(?:$|[ ._-])', tvshow.group('episode_title')):
                metadata['multiple_episodes'] = True
            tags['show'] = " ".join(show.split())
            tags['title'] = re.sub(r"[\._-]", " ", tvshow.group('episode_title'))
            tags['title'] = " ".join(tags['title'].split())
            tags['episode'] = int(episode)
            tags['season'] =  int(season)
            tags['media_type'] =  str(10)
        else:
            # We assume a movie here bit could be any type of media. 
            title = file
            if ' ' not in os.path.splitext(file_name)[0]:
                # Scene style names (The.Matrix.1999.mkv) use dots or underscores for spaces.
                title = re.sub(r"[\._]", " ", title)
            tags['title'] = " ".join(title.split()).strip(' -')
            tags['media_type'] = str(9)

    def analyze_file(self):
        fd, temp_file = tempfile.mkstemp(suffix='.xml')
        os.close(fd)
        try:
            try:
                run_tool([tool_path('mkvextract'), self.file, 'tags', '--global-tags', temp_file],
                         text=True, check=True, capture_output=True)
            except subprocess.CalledProcessError as err:
                # mkvextract reports its errors on stdout, so show both streams.
                output = ((err.stdout or '') + (err.stderr or '')).strip()
                if err.returncode != 1 or not os.path.getsize(temp_file):
                    self.read_error = output or str(err)
                    log.warning("Could not read tags from %s: mkvextract exited with status %d%s", self.file,
                                err.returncode, f": {output}" if output else '')
                    return
                log.warning("mkvextract warning for %s: %s", self.file, output)
            except OSError as err:
                self.read_error = str(err)
                log.warning("Could not read tags from %s: %s", self.file, err)
                return
            # mkvextract writes nothing at all for a file without global tags.
            if os.path.getsize(temp_file) == 0:
                log.info("No tag data in %s", self.file)
                return
            try:
                root = parse_tag_xml(temp_file)
            except ET.XMLSyntaxError as err:
                self.read_error = str(err)
                log.warning("Could not read tags from %s: the tag XML is malformed: %s", self.file, err)
                return
        finally:
            os.remove(temp_file)
        if (root.tag != 'Tags' or any(child.tag != 'Tag' for child in root if isinstance(child.tag, str))
                or any(not self.simple_name(simple) for simple in root.iter('Simple'))):
            self.read_error = 'Unexpected tag XML structure'
            log.warning("%s in %s", self.read_error, self.file)
            return
        # Older mkvextract versions can return track tags even with --global-tags.
        # mkvpropedit preserves UID-targeted tags separately during a global edit.
        for tag in root.findall('Tag'):
            if any(tag.find('Targets/' + uid) is not None
                   for uid in ('TrackUID', 'ChapterUID', 'EditionUID', 'AttachmentUID')):
                root.remove(tag)
        self.read_tags(root)

    #
    # Read the tags extracted from the file into metadata['tags']. Understands the show (70), season (60) and
    # movie/episode (50) levels, as well as the flat layout older versions of tagmkv wrote.
    #
    # A level 70 collection can represent either a TV show or a group of movies.
    # Read it as a show only when there is an explicit TV marker.
    #
    # Where a tag is given in several languages, the default English or undetermined one is read. Every SimpleTag that
    # is not read (other languages, tags tagmkv does not edit, levels it does not use) is kept in self.extra_tags so
    # GenerateXML writes it back unchanged.
    #
    def read_tags(self, root):
        found = {'cast': [], 'crew': [], 'genres': []}
        self.extra_tags = []
        self.tag_templates = {}
        self.read_error = None
        self.source_xml = root
        self.source_fields = {}
        tv_layout = self.is_tv_layout(root)
        # A translation may live in a separate Tag at the same level.
        preferred = {(self.tag_level(tag), self.simple_name(simple))
                     for tag in root.findall('Tag') for simple in tag.findall('Simple')
                     if simple.find('String') is not None and is_preferred_language(simple)}
        for tag in root.findall('Tag'):
            level = self.tag_level(tag)
            simples = tag.findall('Simple')
            extras = []
            for simple in simples:
                name = self.simple_name(simple)
                value = simple.findtext('String')
                if not name:
                    continue
                read = False
                key = (level, name)
                if name in ('TITLE', 'SUBTITLE', 'DESCRIPTION', 'DATE_RELEASED', 'PART_NUMBER', 'TMDB',
                            'CONTENT_TYPE', 'SHOW', 'SEASON', 'EPISODE') and key in self.tag_templates:
                    extras.append(copy.deepcopy(simple))
                    continue
                # A non-default translation must never become the primary field on reopen.
                if (level == TARGET_ITEM and name in translations.FIELDS and
                        (simple.findtext('TagDefault') or simple.findtext('DefaultLanguage')) == '0'):
                    extras.append(copy.deepcopy(simple))
                    continue
                if value is not None and (key not in preferred or is_preferred_language(simple)):
                    if level == TARGET_COLLECTION and tv_layout:
                        read = self.read_show_tag(found, name, value)
                    elif level == TARGET_SEASON and tv_layout:
                        if name == 'PART_NUMBER':
                            number = self.part_number(value)
                            if number is not None:
                                found['season'] = number
                                read = True
                    elif level == TARGET_ITEM:
                        read = self.read_item_tag(found, name, value, simple)
                if read:
                    self.source_fields[simple] = self.field_name(level, name)
                    self.tag_templates.setdefault(key, []).append(copy.deepcopy(simple))
                else:
                    extras.append(copy.deepcopy(simple))
            if extras:
                targets = tag.find('Targets')
                targets = copy.deepcopy(targets) if targets is not None else ET.Element('Targets')
                self.extra_tags.append((level, targets, extras))
        if not found['cast']:
            del found['cast']
        if not found['crew']:
            del found['crew']
        if found['genres']:
            found['genre'] = '|'.join(found['genres'])
        else:
            del found['genres']
        if found.get('tmdb') and '/' in found['tmdb']:
            found['tmdb_id'] = found['tmdb'].split('/', 1)[1]
        if tv_layout or 'show' in found:
            found['media_type'] = str(10)
        self.metadata['tags'].update(found)
        self.metadata['tags']['translations'] = translations.read(self)[0]

    @staticmethod
    def tag_level(tag):
        """The TargetTypeValue of a Tag element. The spec's default, 50, when it has none."""
        level = (tag.findtext('Targets/TargetTypeValue') or '').strip()
        try:
            return int(level) if level.isdecimal() else TARGET_ITEM
        except ValueError:
            return TARGET_ITEM

    @staticmethod
    def simple_name(simple):
        return (simple.findtext('Name') or '').strip()

    @classmethod
    def is_tv_layout(cls, root):
        """Recognize a season, episode or explicit TV show content type."""
        for tag in root.findall('Tag'):
            level = cls.tag_level(tag)
            target_type = (tag.findtext('Targets/TargetType') or '').strip().upper()
            if level == TARGET_SEASON or (level == TARGET_ITEM and target_type == 'EPISODE'):
                return True
            if level == TARGET_COLLECTION and any(
                    cls.simple_name(node) == 'CONTENT_TYPE' and
                    (node.findtext('String') or '').strip().casefold() == 'tv show'
                    for node in tag.findall('Simple')):
                return True
        return False

    def content_type_to_media_type(self, value):
        for media_type, media_name in self.media_types.items():
            if media_name.lower() == value.strip().lower():
                return str(media_type)
        return None

    #
    # read_show_tag and read_item_tag return True if they read the tag. A tag they do not read is kept as it is.
    #
    def read_show_tag(self, found, name, value):
        if name == 'TITLE':
            found['show'] = value
        elif name in ('SUMMARY', 'DESCRIPTION', 'SYNOPSIS'):
            if 'summary' in found:
                return False
            found['summary'] = value
        elif name == 'GENRE':
            found['genres'] += self.media_file_unpack_genres(value)
        elif name == 'TMDB':
            found['tmdb'] = value
        elif name == 'CONTENT_TYPE':
            media_type = self.content_type_to_media_type(value)
            if media_type is None:
                return False
            found['media_type'] = media_type
        else:
            return False
        return True

    @classmethod
    def character_tag(cls, actor):
        characters = [child for child in actor.findall('Simple')
                      if cls.simple_name(child) == 'CHARACTER' and child.find('String') is not None]
        return next((child for child in characters if is_preferred_language(child)),
                    characters[0] if characters else None)

    def read_item_tag(self, found, name, value, simple):
        if name in ('PART_NUMBER', 'SEASON', 'EPISODE'):
            number = self.part_number(value)
            if number is None:
                return False
            if name == 'PART_NUMBER':
                found['episode'] = number
            else:
                found.setdefault(name.lower(), number)
        elif name == 'TITLE':
            found['title'] = value
        elif name in ('DESCRIPTION', 'DATE_RELEASED', 'SUBTITLE'):
            found[name.lower()] = value
        elif name == 'SUMMARY':
            # Shown in the UI, but only written for a TV show, at level 70. Keep it here as it is.
            found.setdefault('summary', value)
            return False
        elif name == 'GENRE':
            found['genres'] += self.media_file_unpack_genres(value)
        elif name == 'TMDB':
            found.setdefault('tmdb', value)
        elif name == 'CONTENT_TYPE':
            media_type = self.content_type_to_media_type(value)
            if media_type is None:
                return False
            found['media_type'] = media_type
        elif name in ('MEDIA_TYPE', '_MEDIA_TYPE'):
            # Written by older versions of tagmkv.
            found.setdefault('media_type', value)
        elif name == 'SHOW':
            found.setdefault('show', value)
        elif name == 'ACTOR':
            character = self.character_tag(simple)
            found['cast'].append({'actor': value, 'character': character.findtext('String') if character is not None else ''})
        elif name not in NON_CREW_ITEM_TAGS:
            job = LEGACY_CREW_TAGS.get(name, name)
            if job not in CREW_TAGS and not job.startswith('_'):
                return False
            found['crew'].append({'job': job, 'person': value})
        else:
            return False
        return True

    def media_file_pack_genres(self, tags):
        if tags:
            genres = list()
            for genre in tags:
                genres.append(genre)
            return '|'.join(genres)
        else:
            return None

    def media_file_unpack_genres(self, tag):
        return [genre.strip() for genre in tag.split('|') if genre.strip()]

    def get_media_file_metadata(self):
        return getattr(self, 'metadata')

    def get_media_file(self):
        return (self.file)

    def get_media_file_tags(self):
        metadata = getattr(self, 'metadata')
        return (metadata['tags'])

    #
    # XML helpers. Empty values are not written: an empty tag would block the value from a higher level.
    #
    @staticmethod
    def add_simple_tag(parent, name, value, children=()):
        if value is None or str(value).strip() == '':
            return None
        value = xml_safe(str(value))
        if value.strip() == '':
            return None
        simple = ET.SubElement(parent, 'Simple')
        ET.SubElement(simple, 'Name').text = xml_safe(name)
        ET.SubElement(simple, 'String').text = value
        for child_name, child_value in children:
            MediaFile.add_simple_tag(simple, child_name, child_value)
        return simple

    @staticmethod
    def add_target_tag(root, level, target_type):
        tag = ET.SubElement(root, 'Tag')
        targets = ET.SubElement(tag, 'Targets')
        ET.SubElement(targets, 'TargetTypeValue').text = str(level)
        if target_type:
            ET.SubElement(targets, 'TargetType').text = target_type
        return tag

    @staticmethod
    def part_number(value):
        """A season or episode number to write, or None if there is none. 0 is a number: season 0 holds the specials."""
        try:
            return int(str(value).strip())
        except ValueError:
            return None

    def restore_tag_details(self, root):
        """Keep language fields and nested metadata on the values they originally described."""
        templates = {key: list(values) for key, values in self.tag_templates.items()}
        for tag in root.findall('Tag'):
            level = self.tag_level(tag)
            for simple in tag.findall('Simple'):
                name = self.simple_name(simple)
                candidates = templates.get((level, name))
                if not candidates:
                    continue
                value = simple.findtext('String')
                # Never transfer one person's details to a replacement or reordered cast member.
                if name in ('GENRE', 'ACTOR', *CREW_TAGS) or name.startswith('_'):
                    original = next((s for s in candidates if s.findtext('String') == value), None)
                    if original is None:
                        continue
                else:
                    original = candidates[0]
                candidates.remove(original)
                restored = copy.deepcopy(original)
                restored.find('String').text = value
                if name == 'ACTOR':
                    previous = self.character_tag(restored)
                    character = simple.find('Simple')
                    if previous is None and character is not None:
                        restored.append(character)
                    elif previous is not None and character is None:
                        restored.remove(previous)
                    elif previous is not None:
                        previous.find('String').text = character.findtext('String')
                tag.replace(simple, restored)

    def add_extra_tags(self, root):
        written = {self.tag_level(tag): tag for tag in root.findall('Tag')}
        for level, targets, simples in self.extra_tags:
            tag = written.get(level)
            if tag is None:
                tag = ET.SubElement(root, 'Tag')
                tag.append(copy.deepcopy(targets))
            tag.extend(copy.deepcopy(simples))

    @staticmethod
    def field_name(level, name):
        if level == TARGET_COLLECTION:
            if name == 'TITLE':
                return 'show'
            if name in ('SUMMARY', 'DESCRIPTION', 'SYNOPSIS'):
                return 'summary'
        if name == 'PART_NUMBER':
            return 'season' if level == TARGET_SEASON else 'episode'
        if name in ('CONTENT_TYPE', 'MEDIA_TYPE', '_MEDIA_TYPE'):
            return 'media_type'
        if name == 'GENRE':
            return 'genres'
        if name == 'ACTOR':
            return 'cast'
        if name in CREW_TAGS or name in LEGACY_CREW_TAGS or name.startswith('_'):
            return 'crew'
        return name.lower()

    def custom_fields(self):
        extra_names = {'IMDB', 'TVDB', 'TOTAL_PARTS', 'SYNOPSIS'}
        reserved = set(CREW_TAGS) | set(LEGACY_CREW_TAGS) | (set(NON_CREW_ITEM_TAGS) - extra_names)
        nodes = [node for tag in self.source_xml.findall('Tag') if self.tag_level(tag) == TARGET_ITEM
                 for node in tag.findall('Simple')]
        counts = Counter(map(self.simple_name, nodes))
        values = {}
        for node in nodes:
            name = self.simple_name(node)
            if (name not in reserved and CUSTOM_NAME.fullmatch(name) and counts[name] == 1
                    and node.findtext('String', '').strip() and node.find('Simple') is None
                    and node.find('Binary') is None and is_preferred_language(node)
                    and all(node.findtext(key, 'und') == 'und'
                            for key in ('TagLanguage', 'TagLanguageIETF', 'TagLanguageBCP47'))):
                values[name] = node.findtext('String')
        return values, reserved | (set(counts) - values.keys())

    def merge_custom(self, root):
        before = self.saved_tags['custom']
        after = self.metadata['tags']['custom']
        items = [tag for tag in root.findall('Tag') if self.tag_level(tag) == TARGET_ITEM]
        for name in sorted(before.keys() | after.keys()):
            if before.get(name) == after.get(name):
                continue
            if not CUSTOM_NAME.fullmatch(name) or name in self.protected_names:
                raise ValueError(f'Invalid or reserved tag: {name}')
            if name in after and (not after[name].strip() or xml_safe(after[name]) != after[name]):
                raise ValueError(f'Invalid text for {name}')
            if name in before:
                nodes = [node for tag in items for node in tag.findall('Simple') if self.simple_name(node) == name]
                if len(nodes) != 1:
                    raise ValueError(f'Cannot safely edit {name}')
                node = nodes[0]
                if name in after:
                    node.find('String').text = after[name]
                else:
                    node.getparent().remove(node)
            else:
                if not items:
                    items.append(self.add_target_tag(root, TARGET_ITEM, 'EPISODE' if self.is_tvshow() else 'MOVIE'))
                self.add_simple_tag(items[0], name, after[name])
        for tag in items:
            if tag.find('Simple') is None:
                root.remove(tag)

    def merge_edits(self, generated):
        """Only replace editable nodes for changed fields. Keep separate targets and translations."""
        changed = self.changed_fields()
        root = copy.deepcopy(self.source_xml)
        destinations = {}
        for original, tag in zip(self.source_xml.findall('Tag'), root.findall('Tag')):
            level = self.tag_level(tag)
            destinations.setdefault(level, tag)
            for source, simple in zip(original.findall('Simple'), tag.findall('Simple')):
                field = self.source_fields.get(source)
                # TMDB lookups on TV files update the show ID, never the episode ID.
                if field == 'tmdb' and self.is_tvshow() and level == TARGET_ITEM:
                    continue
                if field in changed:
                    tag.remove(simple)
                    destinations[level, field] = tag

        for tag in generated.findall('Tag'):
            level = self.tag_level(tag)
            for simple in tag.findall('Simple'):
                field = self.field_name(level, self.simple_name(simple))
                if field not in changed:
                    continue
                target = destinations.get((level, field), destinations.get(level))
                if target is None:
                    target = ET.SubElement(root, 'Tag')
                    target.append(copy.deepcopy(tag.find('Targets')))
                    destinations[level] = target
                target.append(simple)
        for tag in root.findall('Tag'):
            if tag.find('Simple') is None:
                root.remove(tag)
        return root

    #
    # Build the global tags. A movie is one tag at level 50 (MOVIE). A TV episode is split over the levels the
    # Matroska spec defines: the show at 70 (COLLECTION), the season at 60 (SEASON) and the episode at 50 (EPISODE),
    # with the season and episode numbers stored as PART_NUMBER.
    #
    def GenerateXML(self, *, for_save=False):
        tags = self.metadata['tags']
        root = ET.Element('Tags')
        genres = tags.get('genres') or []
        try:
            content_type = self.media_types.get(int(tags.get('media_type')))
        except (TypeError, ValueError):
            content_type = None
        if self.is_tvshow():
            show = self.add_target_tag(root, TARGET_COLLECTION, 'COLLECTION')
            self.add_simple_tag(show, 'TITLE', tags.get('show'))
            self.add_simple_tag(show, 'SUMMARY', tags.get('summary'))
            for genre in genres:
                self.add_simple_tag(show, 'GENRE', genre)
            self.add_simple_tag(show, 'TMDB', tags.get('tmdb'))
            self.add_simple_tag(show, 'CONTENT_TYPE', content_type)
            season = self.add_target_tag(root, TARGET_SEASON, 'SEASON')
            self.add_simple_tag(season, 'PART_NUMBER', self.part_number(tags.get('season')))
            item = self.add_target_tag(root, TARGET_ITEM, 'EPISODE')
            self.add_simple_tag(item, 'TITLE', tags.get('title'))
            self.add_simple_tag(item, 'PART_NUMBER', self.part_number(tags.get('episode')))
        else:
            item = self.add_target_tag(root, TARGET_ITEM, 'MOVIE' if content_type == 'Movie' else None)
            self.add_simple_tag(item, 'TITLE', tags.get('title'))
            for genre in genres:
                self.add_simple_tag(item, 'GENRE', genre)
            self.add_simple_tag(item, 'TMDB', tags.get('tmdb'))
            self.add_simple_tag(item, 'CONTENT_TYPE', content_type)
        self.add_simple_tag(item, 'SUBTITLE', tags.get('subtitle'))
        self.add_simple_tag(item, 'DESCRIPTION', tags.get('description'))
        self.add_simple_tag(item, 'DATE_RELEASED', tags.get('date_released'))
        for actor in tags.get('cast') or []:
            self.add_simple_tag(item, 'ACTOR', actor.get('actor'), [('CHARACTER', actor.get('character'))])
        for crew in tags.get('crew') or []:
            self.add_simple_tag(item, crew['job'], crew.get('person'))
        # A tag must hold at least one SimpleTag, drop any level we had nothing for.
        for tag in root.findall('Tag'):
            if tag.find('Simple') is None:
                root.remove(tag)
        self.restore_tag_details(root)
        # An explicit media type conversion rebuilds the movie/episode layout.
        if for_save and 'media_type' not in self.changed_fields():
            root = self.merge_edits(root)
        else:
            self.add_extra_tags(root)
        changed = self.changed_fields()
        if 'translations' in changed:
            translations.merge(self, root, xml_safe)
        if 'custom' in changed:
            self.merge_custom(root)
        # A filename can supply season/episode numbers that were never written to disk.
        # Mark show-level edits explicitly without inventing an episode title or number.
        if (for_save and self.is_tvshow() and not self.is_tv_layout(root)
                and changed.intersection({'show', 'summary', 'genres', 'tmdb', 'season', 'episode'})):
            for tag in root.findall('Tag'):
                if self.tag_level(tag) == TARGET_COLLECTION:
                    self.add_simple_tag(tag, 'CONTENT_TYPE', self.media_types[10])
                    break
        validate_tag_xml(root)
        # Generate the xml file.
        return ET.tostring(root, xml_declaration=True, pretty_print=True, encoding='UTF-8',
                             doctype='<!DOCTYPE Tags SYSTEM "matroskatags.dtd">')

    @staticmethod
    def get_media_types():
        return MediaFile.media_types

##
## This list represents the list of media files we are working on
## 
class MediaFileModel(QtCore.QAbstractListModel):
    def __init__(self, *args, mediafiles=None, **kwargs):
        super(MediaFileModel, self).__init__(*args, **kwargs)
        self.mediafiles = mediafiles or []

    def append(self, mediafile):
        """Add a file at the end. Only the new row is laid out, so adding many files one by one stays quick."""
        self.extend([mediafile])

    def extend(self, files):
        if not files:
            return
        row = len(self.mediafiles)
        self.beginInsertRows(QModelIndex(), row, row + len(files) - 1)
        self.mediafiles.extend(files)
        self.endInsertRows()

    def data(self, index, role):
        mediafile = self.mediafiles[index.row()]
        metadata = mediafile.get_media_file_metadata()
        if role == Qt.DisplayRole:
            return metadata['file_name']
        if role in (Qt.AccessibleTextRole, Qt.ToolTipRole):
            state = 'Read error' if mediafile.read_error else 'Unsaved changes' if mediafile.changes else 'Saved'
            return f'{state} · {mediafile.file}'
        if role == Qt.FontRole and mediafile.changes:
            font = QApplication.font()
            font.setBold(True)
            return font
        if role == Qt.ForegroundRole and mediafile.read_error:
            return QColor('#ff9999' if dark_palette() else '#b42323')

    def rowCount(self, index):
        return len(self.mediafiles)

#
# When we have multiple results from a tmdb search present a dialog to pick one.
#
### Search Results dialog.
class SearchResults(QDialog):
    # exec_() returns this when Skip is pressed, besides QDialog.Accepted and QDialog.Rejected.
    Skipped = 2

    def __init__(self, results, tmdb, parent=None, file_name=None, can_skip=False):
        """
        `file_name` goes in the title, so it is clear which file the results are for. With `can_skip` (looking up
        several files) there is a Skip button that leaves this file alone and goes on to the next, while Cancel stops
        the whole lookup.
        """
        super(SearchResults, self).__init__(parent)
        self.w = loadUi(os.path.join(APP_DIR, 'ui', 'tmdb_lookup_results.ui'), self)
        self.tmdb = tmdb
        self.tmdb_config = getattr(parent, 'tmdb_config', None) or Configuration().info()
        self.search_results = results
        self.poster_reply = None
        self.ReleaseDate.clear() 
        for res in results:
            name = res.get('name') or res.get('title') or res.get('original_title') or 'Untitled'
            date = res.get('first_air_date') or res.get('release_date') or '?'
            list_item = QListWidgetItem(f"{name} ({date[:4]}) · TMDB {res.get('id', '?')}")
            list_item.setData(Qt.UserRole, res)
            self.ResultsList.addItem(list_item)
        self.ResultsList.currentRowChanged.connect(self.ResultsListCurrentRowChanged)
        self.ResultsList.itemDoubleClicked.connect(self.ResultListPicked)
        # 9 Times out of ten the first result is the one we want, so lets select that automatically
        self.ResultsList.setCurrentRow(0)
        if file_name:
            self.setWindowTitle(f'Pick a match for {file_name}')
        self.skip_button = None
        if can_skip:
            self.skip_button = self.buttonBox.addButton('Skip', QtWidgets.QDialogButtonBox.ActionRole)
            self.skip_button.setToolTip('Leave this file as it is and go on to the next one')
            self.skip_button.clicked.connect(lambda: self.done(self.Skipped))
            cancel = self.buttonBox.button(QtWidgets.QDialogButtonBox.Cancel)
            if cancel:
                cancel.setToolTip('Stop looking up files')

    def getSelectedResult(self):
        selected = self.ResultsList.item(self.ResultsList.currentRow())
        return selected

    def clearPoster(self):
        self.poster_reply = None
        self.Poster.clear()

    def loadPoster(self, url):
        self.clearPoster()
        token = self.poster_reply = object()

        def thumbnail(progress_callback):
            try:
                source = QUrl(url)
                if source.isLocalFile():
                    with open(source.toLocalFile(), 'rb') as stream:
                        data = stream.read(tmdb_tools.MAX_BYTES + 1)
                    return token, data if len(data) <= tmdb_tools.MAX_BYTES else None
                return token, tmdb_tools.download('/' + url.rsplit('/', 1)[-1], size='w185').data
            except (OSError, ValueError):
                return token, None

        worker = Worker(thumbnail, progress_callback=None)
        worker.signals.result.connect(self.posterLoaded)
        QThreadPool.globalInstance().start(worker)

    @pyqtSlot(object)
    def posterLoaded(self, result):
        token, data = result
        if token is not self.poster_reply:
            return
        self.poster_reply = None
        pixmap = QPixmap()
        if data and pixmap.loadFromData(data):
            self.Poster.setPixmap(pixmap.scaled(self.Poster.size(), Qt.KeepAspectRatio, Qt.SmoothTransformation))

    def fillResult(self, result):
        self.clearPoster()
        self.Summary.setText(result.get('overview') or '')
        date = result.get('release_date') or result.get('first_air_date') or ''
        self.ReleaseDate.setDate(QDate.fromString(date, 'yyyy-MM-dd'))
        if not date:
            self.ReleaseDate.clear()
        self.Name.setText(result.get('title') or result.get('name') or result.get('original_title') or '')
        if result.get('poster_path'):
            self.loadPoster(self.tmdb_config['images']['secure_base_url'] + 'w185' + result['poster_path'])

    def ResultsListCurrentRowChanged(self, currentRow):
        selected_item = self.ResultsList.item(currentRow)
        result = selected_item.data(Qt.UserRole)
        self.fillResult(result)

    def ResultListPicked(self):
        self.buttonBox.accepted.emit()

# 
# Main application
#
#
# The TMDB API key. TMDB_API_KEY in the environment wins, otherwise the key saved from the key dialog is used. The
# saved key lives in the user's config, ~/.config/tagmkv/tagmkv.ini on Linux.
#
API_KEY_ENV = 'TMDB_API_KEY'
TMDB_API_SETTINGS_URL = 'https://www.themoviedb.org/settings/api'


def app_settings():
    return QSettings(QSettings.IniFormat, QSettings.UserScope, 'tagmkv', 'tagmkv')


# The settings kept in tagmkv.ini (~/.config/tagmkv/tagmkv.ini on Linux) and their defaults. The file can be edited by
# hand while tagmkv is not running, or from Edit > Preferences. tmdb/api_key is there too, see load_api_key.
SETTINGS_DEFAULTS = {
    # mkvtoolnix programs: a bare name is looked up on PATH, or give the full path to the program.
    'tools/mkvextract': 'mkvextract',
    'tools/mkvpropedit': 'mkvpropedit',
    'tools/mkvmerge': 'mkvmerge',
    # The folder the Open dialog starts in, remembered from the last time files were opened.
    'paths/last_open_dir': '',
    # How much goes to the console and the log window: DEBUG, INFO, WARNING, ERROR or CRITICAL.
    'logging/level': DEFAULT_LOG_LEVEL,
    'backups/keep': '10',
}


def get_setting(name):
    """The saved value of a setting from SETTINGS_DEFAULTS, or its default when it is not set or blank."""
    default = SETTINGS_DEFAULTS[name]
    value = app_settings().value(name, default, type=str).strip()
    return value or default


def set_setting(name, value):
    """Save a setting from SETTINGS_DEFAULTS. A blank value puts it back to its default."""
    if name not in SETTINGS_DEFAULTS:
        raise KeyError(name)
    settings = app_settings()
    settings.setValue(name, (value or '').strip() or SETTINGS_DEFAULTS[name])
    settings.sync()


def backup_limit():
    try:
        keep = int(get_setting('backups/keep'))
    except ValueError:
        return 10
    return keep if 1 <= keep <= 2147483647 else 10


def write_default_settings():
    """Add any setting missing from tagmkv.ini with its default, so the file shows everything that can be set."""
    settings = app_settings()
    for name, default in SETTINGS_DEFAULTS.items():
        if not settings.contains(name):
            settings.setValue(name, default)
    settings.sync()


# Every Matroska (and WebM) file starts with the EBML header ID.
EBML_MAGIC = b'\x1a\x45\xdf\xa3'


# A folder named like a TV library: 'TV', 'TV Shows', 'tv_series', 'Television' and the like.
TV_LIBRARY_RE = re.compile(r'^(tv|television)([ ._-]*(shows?|series|programs?))?$', re.IGNORECASE)


def in_tv_library(path):
    """Whether one of the folders above path is named like a TV library, see TV_LIBRARY_RE."""
    parent = os.path.dirname(os.path.abspath(path))
    return any(TV_LIBRARY_RE.match(name) for name in parent.split(os.sep) if name)


def matroska_problem(path):
    """
    Why path can't be opened as a Matroska file, or None if it can. Checks the file starts with the EBML magic
    bytes rather than trusting the extension, so directories and other files are caught before mkvextract runs.
    """
    if os.path.isdir(path):
        return "it is a directory"
    if not os.path.exists(path):
        return "it does not exist"
    try:
        with open(path, 'rb') as f:
            head = f.read(len(EBML_MAGIC))
    except OSError as err:
        return f"it could not be read ({err.strerror or err})"
    if head != EBML_MAGIC:
        return "it is not a Matroska file"
    return None


def never_cancelled():
    return False


def matroska_files(paths, cancelled=never_cancelled):
    """
    The paths that are Matroska files, made absolute. A directory is searched one level deep (not recursively) and
    the Matroska files in it are kept; everything else in it is skipped quietly (logged at DEBUG only). Any other
    path given directly that isn't a Matroska file gets a warning with its full path. `cancelled` is checked before
    each path, and once it returns True the search stops and what was found so far is returned.
    """
    found = []
    for path in paths:
        if cancelled():
            break
        if os.path.isdir(path):
            found.extend(matroska_files_in(path, cancelled))
            continue
        problem = matroska_problem(path)
        if problem:
            log.warning("Skipping %s: %s", os.path.abspath(path), problem)
        else:
            found.append(os.path.abspath(path))
    return found


def matroska_files_in(directory, cancelled=never_cancelled):
    """
    The Matroska files directly inside directory, sorted by name and made absolute. Subdirectories are not entered.
    Stops early, with what was found so far, once `cancelled` returns True.
    """
    directory = os.path.abspath(directory)
    try:
        names = sorted(os.listdir(directory))
    except OSError as err:
        log.warning("Could not read directory %s: %s", directory, err.strerror or err)
        return []
    found = []
    for name in names:
        if cancelled():
            break
        path = os.path.join(directory, name)
        if os.path.isdir(path):
            log.debug("Not descending into %s", path)
            continue
        problem = matroska_problem(path)
        if problem:
            log.debug("Skipping %s: %s", path, problem)
        else:
            found.append(path)
    log.debug("Found %d Matroska file(s) in %s", len(found), directory)
    return found


# How many folders are searched, or files have their tags read, at the same time. The work is mostly waiting on the
# disk and on mkvextract, so a few at once go faster even on one core, and a few is gentle on a network share.
LOAD_THREADS = 4


def in_order(pool, fn, items, cancelled, ahead):
    """
    Yield (item, future of fn(item)) for each item, in order, with up to `ahead` calls running in `pool` at once.
    No new calls are started once `cancelled` returns True; the ones not yet running are dropped.
    """
    items = iter(items)
    pending = deque()

    def fill():
        while len(pending) < ahead and not cancelled():
            item = next(items, pending)   # pending stands in for "no more items"
            if item is pending:
                return
            pending.append((item, pool.submit(fn, item)))

    fill()
    try:
        while pending:
            yield pending.popleft()
            fill()
    finally:
        for item, future in pending:
            future.cancel()


def load_media_files(paths, progress_callback, cancelled=never_cancelled, threads=LOAD_THREADS, urgent=None):
    """
    Find the Matroska files in `paths` (see matroska_files) and read each one's tags, for running in a Worker so the
    window stays responsive. The paths are searched, and then the files read, `threads` at a time, and come back in
    the order given. Reports through `progress_callback.emit` (the Worker's progress signal):
        ('searching', done, paths)           as each path given has been searched
        ('found', total)                     once the files to open are known
        ('examining', path, count, total)    while waiting on each file's tags, in order
        ('loaded', mediafile, count, total)  first result and small loads
        ('batch', mediafiles, count, total)  groups of up to 32 subsequent results for large loads
    Checks `cancelled` between paths and files and stops when it returns True.

    `urgent` is a queue.Queue of further lists of paths, opened by the user while this load runs. They jump ahead:
    each is searched and read in full as soon as the path or file being waited on is done, then the load carries on.
    Returns (loaded, total, was_cancelled), counting the urgent files too.
    """
    paths = list(paths)
    loaded = total = 0
    with ThreadPoolExecutor(max_workers=threads, thread_name_prefix='tagmkv-load') as pool:

        def read(files):
            nonlocal loaded
            for file, future in in_order(pool, MediaFile, files, cancelled, threads):
                progress_callback.emit(('examining', file, loaded + 1, total))
                mediafile = future.result()
                loaded += 1
                progress_callback.emit(('loaded', mediafile, loaded, total))

        def serve_urgent():
            nonlocal total
            while urgent is not None and not cancelled():
                try:
                    more = urgent.get_nowait()
                except queue.Empty:
                    return
                file_tools.remember_folders(app_settings(), more)
                files = matroska_files(more, cancelled)
                log.info("Opening %d file(s) ahead of the running load", len(files))
                total += len(files)
                read(files)

        files = []
        progress_callback.emit(('searching', 0, len(paths)))
        searches = in_order(pool, lambda path: matroska_files([path], cancelled), paths, cancelled, threads)
        for done, (path, future) in enumerate(searches, 1):
            serve_urgent()
            files.extend(future.result())
            if os.path.isdir(path):
                file_tools.remember_folders(app_settings(), [path])
            progress_callback.emit(('searching', done, len(paths)))
        serve_urgent()
        if cancelled():
            log.info("Opening cancelled while looking for files, %d found so far", len(files))
            return loaded, total + len(files), True
        total += len(files)
        log.info("Opening %d file(s)", len(files))
        progress_callback.emit(('found', total))
        # Show the first result immediately. Group fast reads, flushing before
        # blocking on a slow file, serving urgent opens or ending the load.
        pending = []
        deadline = 0

        def flush():
            if pending:
                progress_callback.emit(('batch', tuple(pending), loaded, total))
                pending.clear()

        try:
            for file, future in in_order(pool, MediaFile, files, cancelled, threads):
                if urgent is not None and not urgent.empty():
                    flush()
                    serve_urgent()
                grouped = total >= 64 and loaded > 0
                if pending:
                    remaining = deadline - monotonic()
                    if remaining <= 0 or not wait([future], timeout=remaining).done:
                        flush()
                if not pending:
                    progress_callback.emit(('examining', file, loaded + 1, total))
                mediafile = future.result()
                if not pending:
                    deadline = monotonic() + 0.05
                loaded += 1
                if grouped:
                    pending.append(mediafile)
                    if len(pending) >= 32:
                        flush()
                else:
                    progress_callback.emit(('loaded', mediafile, loaded, total))
        finally:
            flush()
        serve_urgent()
        if loaded < total:
            log.info("Opening cancelled after %d of %d file(s)", loaded, total)
            return loaded, total, True
        return loaded, total, False


def tool_path(tool):
    """The command to run for an mkvtoolnix program, as set in the settings."""
    return get_setting(f'tools/{tool}')


def find_tool(command):
    """Where `command` (a name on PATH or a path to a program) is, or None if it cannot be run."""
    command = os.path.expanduser(command.strip())
    if not command:
        return None
    return shutil.which(command)


def load_api_key():
    """The TMDB key from the environment or the saved settings, or None if there is none."""
    key = os.environ.get(API_KEY_ENV, '').strip()
    if key:
        return key
    key = app_settings().value('tmdb/api_key', '', type=str).strip()
    return key or None


def save_api_key(key):
    settings = app_settings()
    settings.setValue('tmdb/api_key', key)
    settings.sync()


def is_api_key_error(error):
    """True when TMDB turned the request down because of the key, rather than for some other reason."""
    return isinstance(error, TMDbException) and 'api key' in str(error).lower()


class ApiKeyDialog(QDialog):
    """Ask for the TMDB API key. `message` says why we are asking, for example that the last key was refused."""
    def __init__(self, parent=None, message=None, key=''):
        super().__init__(parent)
        self.setWindowTitle('TMDB API key')
        self.setMinimumWidth(440)
        layout = QtWidgets.QVBoxLayout(self)
        intro = QtWidgets.QLabel(
            'tagmkv looks up titles on The Movie Database (TMDB) and needs an API key to do it. '
            f'You can get one for free from your <a href="{TMDB_API_SETTINGS_URL}">TMDB account settings</a>.')
        intro.setWordWrap(True)
        intro.setOpenExternalLinks(True)
        layout.addWidget(intro)
        self.message = QtWidgets.QLabel(message or '')
        self.message.setWordWrap(True)
        self.message.setStyleSheet(error_style())
        self.message.setVisible(bool(message))
        layout.addWidget(self.message)
        self.key_edit = QtWidgets.QLineEdit(key)
        self.key_edit.setPlaceholderText('API key (v3 auth)')
        layout.addWidget(self.key_edit)
        self.buttons = QtWidgets.QDialogButtonBox(QtWidgets.QDialogButtonBox.Ok | QtWidgets.QDialogButtonBox.Cancel)
        self.buttons.accepted.connect(self.accept)
        self.buttons.rejected.connect(self.reject)
        layout.addWidget(self.buttons)
        self.key_edit.textChanged.connect(self.update_ok)
        self.update_ok()

    def update_ok(self):
        self.buttons.button(QtWidgets.QDialogButtonBox.Ok).setEnabled(bool(self.api_key()))

    def api_key(self):
        return self.key_edit.text().strip()


class SettingsDialog(QDialog):
    """
    Edit the settings in tagmkv.ini: where the mkvtoolnix programs are, and the TMDB API key. Each program shows
    whether it can be found, so a wrong path is caught here rather than on the next open or save.
    """
    TOOLS = ('mkvextract', 'mkvpropedit', 'mkvmerge')

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle('Preferences')
        self.setWindowIcon(standard_icon('preferences-system', SP.SP_ComputerIcon))
        self.setMinimumWidth(520)
        layout = QtWidgets.QVBoxLayout(self)

        tools = QtWidgets.QGroupBox('mkvtoolnix')
        form = QtWidgets.QFormLayout(tools)
        self.tool_edits, self.tool_status = {}, {}
        for tool in self.TOOLS:
            edit = QtWidgets.QLineEdit(tool_path(tool))
            edit.setPlaceholderText(f'{tool} (looked up on PATH)')
            browse = QtWidgets.QPushButton(standard_icon('document-open', SP.SP_DialogOpenButton), 'Browse...')
            browse.clicked.connect(lambda checked=False, tool=tool: self.browse_tool(tool))
            row = QtWidgets.QHBoxLayout()
            row.addWidget(edit)
            row.addWidget(browse)
            status = QtWidgets.QLabel()
            status.setWordWrap(True)
            form.addRow(f'{tool}:', row)
            form.addRow('', status)
            self.tool_edits[tool], self.tool_status[tool] = edit, status
            edit.textChanged.connect(lambda text, tool=tool: self.update_tool_status(tool))
            self.update_tool_status(tool)
        layout.addWidget(tools)

        tmdb = QtWidgets.QGroupBox('TMDB')
        form = QtWidgets.QFormLayout(tmdb)
        self.key_edit = QtWidgets.QLineEdit(load_api_key() or '')
        self.key_edit.setPlaceholderText('API key (v3 auth)')
        form.addRow('API key:', self.key_edit)
        if os.environ.get(API_KEY_ENV, '').strip():
            # The environment wins over the saved key, so editing it here would have no effect.
            self.key_edit.setEnabled(False)
            note = QtWidgets.QLabel(f'Set by the {API_KEY_ENV} environment variable, which overrides the saved key.')
            note.setWordWrap(True)
            form.addRow('', note)
        layout.addWidget(tmdb)

        backups = QtWidgets.QGroupBox('Metadata backups')
        self.backup_count = QtWidgets.QSpinBox()
        self.backup_count.setRange(1, 2147483647)
        self.backup_count.setValue(backup_limit())
        self.backup_count.setToolTip('Older backups are pruned on the next backup of each file.')
        QtWidgets.QFormLayout(backups).addRow('Backups to keep per file', self.backup_count)
        layout.addWidget(backups)
        self.auto_updates = QtWidgets.QCheckBox('Check GitHub for updates weekly at startup')
        self.auto_updates.setChecked(app_settings().value('updates/automatic', False, type=bool))
        layout.addWidget(self.auto_updates)
        self.restore_library = QtWidgets.QCheckBox('Reopen the previous library at startup')
        self.restore_library.setChecked(app_settings().value('library/restore', False, type=bool))
        layout.addWidget(self.restore_library)

        logging_box = QtWidgets.QGroupBox('Logging')
        form = QtWidgets.QFormLayout(logging_box)
        self.log_level = QtWidgets.QComboBox()
        self.log_level.addItems(LOG_LEVELS)
        self.log_level.setCurrentText(parse_log_level(get_setting('logging/level')))
        form.addRow('Log level:', self.log_level)
        note = QtWidgets.QLabel('How much is shown in the log window (View > Log) and on the console.')
        note.setWordWrap(True)
        form.addRow('', note)
        layout.addWidget(logging_box)

        self.buttons = QtWidgets.QDialogButtonBox(QtWidgets.QDialogButtonBox.Ok | QtWidgets.QDialogButtonBox.Cancel)
        self.buttons.accepted.connect(self.accept)
        self.buttons.rejected.connect(self.reject)
        layout.addWidget(self.buttons)

    def browse_tool(self, tool):
        start = find_tool(self.tool_command(tool)) or ''
        path, _ = QFileDialog.getOpenFileName(self, f'Find {tool}', os.path.dirname(start))
        if path:
            self.tool_edits[tool].setText(path)

    def tool_command(self, tool):
        return self.tool_edits[tool].text().strip() or SETTINGS_DEFAULTS[f'tools/{tool}']

    def update_tool_status(self, tool):
        found = find_tool(self.tool_command(tool))
        label = self.tool_status[tool]
        if found:
            label.setText(f'Found: {found}')
            label.setStyleSheet('')
        else:
            label.setText(f'Not found. Install mkvtoolnix, or give the full path to {tool}.')
            label.setStyleSheet(error_style())

    def api_key(self):
        return self.key_edit.text().strip()

    def save(self):
        """
        Save the tool paths and the log level, and switch to the new level. The key is not saved here: the caller starts
        TMDB with it and saves it once accepted.
        """
        for tool in self.TOOLS:
            set_setting(f'tools/{tool}', self.tool_edits[tool].text())
        app_settings().setValue('updates/automatic', self.auto_updates.isChecked())
        app_settings().setValue('library/restore', self.restore_library.isChecked())
        set_setting('backups/keep', str(self.backup_count.value()))
        level = self.log_level.currentText()
        if level != parse_log_level(get_setting('logging/level')):
            log.info("Log level set to %s", level)
        set_setting('logging/level', level)
        set_log_level(level)


class MainWindow(QtWidgets.QMainWindow, Ui_MainWindow):
    #
    # Translate tmdb metadata info to official matroska tags.
    #
    tmdb_to_matroska = dict({'Writer': 'WRITTEN_BY', 'Story': 'WRITTEN_BY', 'Novel': 'WRITTEN_BY',
                             'Screenplay': 'SCREENPLAY_BY', 'Teleplay': 'SCREENPLAY_BY', 'Editor': 'EDITED_BY',
                             'Director': 'DIRECTOR', 'First Assistant Director': 'ASSISTANT_DIRECTOR',
                             'Assistant Director': 'ASSISTANT_DIRECTOR',
                             'Director of Photography': 'DIRECTOR_OF_PHOTOGRAPHY', 'Producer': 'PRODUCER',
                             'Co-Producer': 'COPRODUCER', 'Executive Producer': 'EXECUTIVE_PRODUCER',
                             'Original Music Composer': 'COMPOSER', 'Music': 'COMPOSER',
                             'Art Direction': 'ART_DIRECTOR', 'Production Design': 'PRODUCTION_DESIGNER',
                             'Costume Design': 'COSTUME_DESIGNER', 'Choreographer': 'CHOREOGRAPHER',
                             'Sound Engineer': 'SOUND_ENGINEER'})
    def __init__(self, log_level=None):
        '''`log_level` (a name such as 'DEBUG') overrides logging/level from the settings for this run.'''
        QtWidgets.QMainWindow.__init__(self)
        Ui_MainWindow.__init__(self)
        write_default_settings()
        set_log_level(log_level or get_setting('logging/level'))
        last_dir = get_setting('paths/last_open_dir')
        self.current_path = last_dir if os.path.isdir(last_dir) else os.getcwd()
        # Set while the UI is being filled from a file, so the edit handlers don't treat it as a user edit.
        self.updating_display = False
        self.setupUi(self)
        self.setWindowIcon(QtGui.QIcon(desktop_tools.ICON))
        self.lookup_cache = tmdb_tools.LookupCache()
        self.model = MediaFileModel()
        self.journal = Journal(self, app_settings().fileName())
        self.media_file_view.setModel(self.model)
        self.setup_media_types()
        self.setup_cast_model()
        self.setup_crew_model()
        for group, view, add, remove in (
                ('cast', self.media_file_cast_view, self.media_file_add_cast_member, self.media_file_remove_cast_member),
                ('crew', self.media_file_crew_view, self.media_file_add_crew_member, self.media_file_delete_crew_member)):
            view.setSortingEnabled(False)
            view.setEditTriggers(QtWidgets.QAbstractItemView.NoEditTriggers)
            view.doubleClicked.connect(lambda index, key=group: self.edit_credits(key))
            add.clicked.connect(lambda checked, key=group: self.edit_credits(key, 'add'))
            remove.clicked.connect(lambda checked, key=group: self.edit_credits(key, 'remove'))
        self.threadpool = QThreadPool()
        # Loads get a pool of their own, so one never waits behind a TMDB task (which can sit on a slow network)
        # for a free thread, and run one at a time.
        self.load_pool = QThreadPool()
        self.load_pool.setMaxThreadCount(1)
        # Set while files are being opened in the background: cancels that load when set.
        self.load_cancel = None
        # The running load's Worker, held until it has finished so its signals object stays alive.
        self.load_worker = None
        # Paths opened while a load is running, handed to it to open next, ahead of the rest of its files.
        self.urgent_opens = None
        # TMDB starts in a worker thread. Until it is done there is no self.tmdb to look anything up with, so start
        # from the cached genre lists and let the worker fetch any that are missing.
        self.tmdb = None
        self.tv_genres = self.load_genres('tv_genres')
        self.movie_genres = self.load_genres('movie_genres')
        # A key typed into the key dialog, saved once TMDB has accepted it.
        self.entered_api_key = None
        # The files still to look up while a lookup runs, None when none is running. See start_lookup.
        self.lookup_queue = None
        self.comparing_tmdb = False

        self.setup_menus()
        self.setup_icons()
        self.setup_scrolling_form()
        self.setup_log_window()
        self.setup_navigation()
        self.setup_toolbar()
        self.menuHelp = self.add_menu('&Help')
        self.actionUpdates = self.menuHelp.addAction('Check for Updates…', self.check_updates)
        self.menuHelp.addSeparator()
        self.actionAbout = self.menuHelp.addAction('&About tagmkv', lambda: desktop_tools.about(self))
        self.actionAbout.setMenuRole(QtWidgets.QAction.AboutRole)
        self.default_keys = desktop_tools.bind_shortcuts(self, app_settings())
        if app_settings().value('updates/automatic', False, type=bool):
            QTimer.singleShot(3000, self.automatic_update)
        self.setup_load_progress()
        self.restore_window_state()

        self.media_file_metadata_lookup_btn.setEnabled(False)
        key = load_api_key()
        if key:
            self.start_tmdb(key)
        else:
            # Ask once the window is up, so the dialog has something to sit on.
            QTimer.singleShot(0, lambda: self.prompt_api_key('No TMDB API key was found.'))

        self.media_file_tvshow_frame.setEnabled(False)
        self.media_file_tvshow_season.setMaximum(999)
        self.media_file_tvshow_episode.setMaximum(999)
        self.media_file_media_types.setEnabled(False)
        ## Signal Connections
        # The metadata view shows the list's current file. With several files selected that is the one last clicked,
        # or the one Previous and Next have moved to.
        self.media_file_view.selectionModel().currentChanged.connect(self.media_file_view_row_changed)
        self.media_file_genre_list.itemClicked.connect(self.media_file_genre_list_item_clicked)
        self.media_file_media_types.activated.connect(self.media_file_media_types_activated)
        # Keep keyboard undo in sync with the file history even inside native text editors.
        for editor in (self.media_file_title, self.media_file_description, self.media_file_tvshow,
                       self.media_file_tvshow_summary, self.media_file_genre_tag, self.media_file_tvshow_season,
                       self.media_file_tvshow_episode, self.media_file_release_date):
            editor.installEventFilter(self)
            for child in editor.findChildren(QtWidgets.QLineEdit):
                child.installEventFilter(self)
        # Manual edits
        self.media_file_title.textEdited.connect(lambda text: self.media_file_edit_tag('TITLE', text))
        self.media_file_description.textChanged.connect(
            lambda: self.media_file_edit_tag('DESCRIPTION', self.media_file_description.toPlainText()))
        self.media_file_tvshow.textEdited.connect(lambda text: self.media_file_edit_tag('SHOW', text))
        self.media_file_tvshow_summary.textChanged.connect(
            lambda: self.media_file_edit_tag('SUMMARY', self.media_file_tvshow_summary.toPlainText()))
        self.media_file_tvshow_season.valueChanged.connect(lambda value: self.media_file_edit_tag('SEASON', value))
        self.media_file_tvshow_episode.valueChanged.connect(lambda value: self.media_file_edit_tag('EPISODE', value))
        self.media_file_release_date.dateChanged.connect(
            lambda date: self.media_file_edit_tag('DATE_RELEASED', date.toString('yyyy-MM-dd')))
        self.media_file_genre_tag.textEdited.connect(self.media_file_genre_tag_edited)
        self.actionOpenFiles.triggered.connect(self.files_dialog)
        self.actionOpenFolder.triggered.connect(self.folder_dialog)
        self.actionSaveFile.triggered.connect(self.save_file)
        self.actionSaveAllFiles.triggered.connect(self.save_all_files)
        self.actionCloseFile.triggered.connect(self.close_file)
        self.actionQuit.triggered.connect(self.close)

        self.media_file_metadata_lookup_btn.clicked.connect(self.media_file_metadata_lookup)

    def setup_cast_model(self):
        self.cast_model = QStandardItemModel()
        self.cast_model.setHorizontalHeaderLabels(['Actor', 'Character'])
        self.media_file_cast_view.setModel(self.cast_model)
        self.media_file_cast_view.horizontalHeader().setSectionResizeMode(1)
        self.media_file_cast_view.horizontalHeader().setDefaultAlignment(QtCore.Qt.AlignLeft | QtCore.Qt.AlignVCenter)

    def setup_crew_model(self):
        self.crew_model = QStandardItemModel()
        self.crew_model.setHorizontalHeaderLabels(['Person', 'Job'])
        self.media_file_crew_view.setModel(self.crew_model)
        self.media_file_crew_view.horizontalHeader().setSectionResizeMode(1)
        self.media_file_crew_view.horizontalHeader().setDefaultAlignment(QtCore.Qt.AlignLeft | QtCore.Qt.AlignVCenter)

    def start_tmdb(self, key):
        """Start TMDB with `key` in a worker thread. tmdb_ready or tmdb_failed is called when it is done."""
        log.info("Connecting to TMDB")
        self.media_file_metadata_lookup_btn.setEnabled(False)
        self.statusbar.showMessage('Connecting to TMDB...')
        self.lookup_cache = tmdb_tools.LookupCache()
        worker = Worker(self.setup_tmdb, key, progress_callback=None)
        worker.signals.result.connect(self.tmdb_ready)
        worker.signals.error.connect(self.tmdb_failed)
        self.threadpool.start(worker)

    def automatic_update(self):
        settings = app_settings()
        last = QDate.fromString(settings.value('updates/last', '', type=str), Qt.ISODate)
        if settings.value('updates/automatic', False, type=bool) and (
                not last.isValid() or last.daysTo(QDate.currentDate()) >= 7):
            self.check_updates(automatic=True)

    def check_updates(self, checked=False, *, automatic=False):
        if not self.actionUpdates.isEnabled():
            return
        self.actionUpdates.setEnabled(False)
        self.update_silent = automatic
        worker = Worker(desktop_tools.latest_release, progress_callback=None)
        worker.signals.result.connect(self.update_result)
        worker.signals.error.connect(self.update_error)
        self.threadpool.start(worker)

    def update_result(self, version):
        self.actionUpdates.setEnabled(True)
        app_settings().setValue('updates/last', QDate.currentDate().toString(Qt.ISODate))
        if not self.update_silent or (version and desktop_tools.newer(version)):
            desktop_tools.show_release(self, version)

    def update_error(self, error):
        self.actionUpdates.setEnabled(True)
        if not self.update_silent:
            QMessageBox.warning(self, 'Updates', 'Could not check GitHub for updates. Try again later.')

    def edit_shortcuts(self):
        dialog = desktop_tools.Shortcuts(self, app_settings())
        dialog.exec_()
        dialog.deleteLater()

    def prompt_api_key(self, message=None):
        """
        Ask for the TMDB key and start TMDB with it. Returns False if the dialog was cancelled, and lookups stay off
        until a key is set from the File menu.
        """
        dialog = ApiKeyDialog(self, message, self.entered_api_key or '')
        if dialog.exec_() != QDialog.Accepted or not dialog.api_key():
            if not self.tmdb:
                self.statusbar.showMessage('No TMDB API key, lookups are off. Set one from the File menu.')
            return False
        self.entered_api_key = dialog.api_key()
        self.start_tmdb(self.entered_api_key)
        return True

    def settings_dialog(self):
        """Show the settings dialog. A changed TMDB key restarts TMDB with it, and is saved once TMDB accepts it."""
        dialog = SettingsDialog(self)
        if dialog.exec_() != QDialog.Accepted:
            return False
        dialog.save()
        key = dialog.api_key()
        if dialog.key_edit.isEnabled() and key and (key != load_api_key() or not self.tmdb):
            self.entered_api_key = key
            self.start_tmdb(key)
        return True

    def setup_menus(self):
        """
        The menus added on top of the .ui file's File menu. Preferences goes in an Edit menu, last, with Ctrl+, as its
        shortcut, as the freedesktop and GNOME conventions have it.
        """
        self.recent_folders = QtWidgets.QMenu('Recent Folders', self.menuFile)
        self.recent_folders.aboutToShow.connect(self.populate_folders)
        self.menuFile.insertMenu(self.actionSaveFile, self.recent_folders)
        self.actionLibrary = QtWidgets.QAction('Reopen Previous Library', self)
        self.actionLibrary.triggered.connect(self.reopen_library)
        self.menuFile.insertAction(self.actionSaveFile, self.actionLibrary)
        self.actionRename = QtWidgets.QAction('Rename Selected Files…', self)
        self.actionRename.triggered.connect(self.rename_files)
        self.menuFile.insertAction(self.actionCloseFile, self.actionRename)
        self.actionImport = QtWidgets.QAction('Import Metadata…', self)
        self.actionExport = QtWidgets.QAction('Export Metadata…', self)
        self.actionImport.triggered.connect(self.import_metadata)
        self.actionExport.triggered.connect(self.export_metadata)
        self.menuFile.insertAction(self.actionCloseFile, self.actionImport)
        self.menuFile.insertAction(self.actionCloseFile, self.actionExport)
        self.actionRevert = QtWidgets.QAction("Revert Changes…", self)
        self.menuFile.insertAction(self.actionCloseFile, self.actionRevert)
        self.actionRevert.triggered.connect(self.revert_files)
        self.actionRestore = QtWidgets.QAction('Restore Metadata Backup…', self)
        self.menuFile.insertAction(self.actionCloseFile, self.actionRestore)
        self.actionRestore.triggered.connect(self.restore_backup)
        self.actionBackups = QtWidgets.QAction('Backup Manager…', self)
        self.menuFile.insertAction(self.actionRestore, self.actionBackups)
        self.actionBackups.triggered.connect(self.manage_backups)
        self.actionSetApiKey = QtWidgets.QAction('Set TMDB API &Key...', self)
        self.actionSetApiKey.triggered.connect(lambda: self.prompt_api_key())
        self.menuFile.insertAction(self.actionQuit, self.actionSetApiKey)
        self.menuFile.insertSeparator(self.actionQuit)
        self.menuEdit = self.add_menu('&Edit')
        self.actionUndo = self.menuEdit.addAction('Undo')
        self.actionRedo = self.menuEdit.addAction('Redo')
        self.actionUndo.setShortcut('Ctrl+Z')
        self.actionRedo.setShortcuts(['Ctrl+Shift+Z', 'Ctrl+Y'])
        self.actionUndo.triggered.connect(lambda: self.move_history(False))
        self.actionRedo.triggered.connect(lambda: self.move_history(True))
        self.actionUndo.setEnabled(False)
        self.actionRedo.setEnabled(False)
        self.menuEdit.addSeparator()
        self.actionBulk = self.menuEdit.addAction('Edit Selected Files…', self.bulk_edit)
        self.actionBulk.setShortcut('Ctrl+Shift+E')
        self.actionTransfer = self.menuEdit.addAction('Copy Metadata and Templates…', self.transfer_metadata)
        self.actionTranslations = self.menuEdit.addAction('Translations…', self.edit_translations)
        self.actionCustom = self.menuEdit.addAction('Custom Tags…', self.edit_custom)
        self.actionTracks = self.menuEdit.addAction('Track Metadata…', lambda: self.edit_container('tracks'))
        self.actionChapters = self.menuEdit.addAction('Chapters…', lambda: self.edit_container('chapters'))
        self.actionArtwork = self.menuEdit.addAction('Artwork…', self.edit_artwork)
        self.menuEdit.addSeparator()
        self.actionCast = self.menuEdit.addAction('Edit Cast…', lambda: self.edit_credits('cast'))
        self.actionCrew = self.menuEdit.addAction('Edit Crew…', lambda: self.edit_credits('crew'))
        self.actionSeason = self.menuEdit.addAction('Match Selected Season…', self.match_season)
        self.menuEdit.addSeparator()
        self.actionShortcuts = self.menuEdit.addAction('Keyboard Shortcuts…', self.edit_shortcuts)
        self.actionPreferences = QtWidgets.QAction('&Preferences...', self)
        self.actionPreferences.setMenuRole(QtWidgets.QAction.PreferencesRole)
        self.actionPreferences.setShortcut('Ctrl+,')
        self.actionPreferences.triggered.connect(self.settings_dialog)
        self.menuEdit.addAction(self.actionPreferences)

    def add_menu(self, title):
        """
        Add a menu to the menu bar. The menu is made here rather than by QMenuBar.addMenu(title): PyQt can't tell when
        a menu Qt made for itself is deleted, and may hand that stale wrapper back for a later window's menu at the
        same address, which crashes.
        """
        menu = QtWidgets.QMenu(title, self.menubar)
        self.menubar.addMenu(menu)
        return menu

    def setup_toolbar(self):
        tools = QtWidgets.QToolBar('Editing toolbar', self)
        self.addToolBar(tools)
        self.actionTMDBCompare.setIcon(standard_icon('system-search', SP.SP_FileDialogContentsView))
        self.actionCompare.setIcon(standard_icon('document-properties', SP.SP_FileDialogDetailedView))
        tools.setObjectName('editingToolbar')
        tools.setAccessibleName('File and metadata tools')
        tools.setToolButtonStyle(Qt.ToolButtonTextBesideIcon)
        tools.setIconSize(QtCore.QSize(18, 18))
        self.toolbar = tools
        for group in (
            [(self.actionOpenFiles, 'Open'), (self.actionOpenFolder, 'Folder'), (self.actionSaveFile, 'Save')],
            [(self.actionUndo, 'Undo'), (self.actionRedo, 'Redo')],
            [(self.actionTracks, 'Tracks'), (self.actionChapters, 'Chapters'), (self.actionArtwork, 'Artwork')],
            [(self.actionTMDBCompare, 'Compare'), (self.actionCompare, 'Pending'), (self.actionRename, 'Rename')],
        ):
            if tools.actions():
                tools.addSeparator()
            for action, short in group:
                action.setIconText(short)
                action.setToolTip(action.text().replace('&', '').rstrip('.…'))
                tools.addAction(action)
                button = tools.widgetForAction(action)
                button.setAccessibleName(action.toolTip())
                if short in ('Open', 'Folder', 'Save', 'Undo', 'Redo'):
                    button.setToolButtonStyle(Qt.ToolButtonIconOnly)
        self.actionToolbar = tools.toggleViewAction()
        self.menuView.addAction(self.actionToolbar)
        for name, label in {
            'view': 'Open media files', 'title': 'Title', 'description': 'Description',
            'tvshow': 'Show', 'tvshow_season': 'Season', 'tvshow_episode': 'Episode',
            'tvshow_summary': 'Show summary', 'genre_tag': 'Genres', 'genre_list': 'Genre choices',
            'media_types': 'Media type', 'release_date': 'Release date', 'cast_view': 'Cast',
            'crew_view': 'Crew', 'metadata_id': 'TMDB identifier', 'add_cast_member': 'Add cast member',
            'remove_cast_member': 'Remove cast member', 'add_crew_member': 'Add crew member',
            'delete_crew_member': 'Remove crew member', 'reset_genre': 'Clear genres',
        }.items():
            widget = getattr(self, 'media_file_' + name)
            widget.setAccessibleName(label)
            if isinstance(widget, QtWidgets.QAbstractButton):
                widget.setToolTip(label)
        self.media_file_view.setAlternatingRowColors(True)
        self.media_file_view.setSpacing(2)
        self.media_file_view.setTextElideMode(Qt.ElideMiddle)
        self.media_file_file_name.setTextFormat(Qt.PlainText)
        self.media_file_file_path.setTextFormat(Qt.PlainText)

    def setup_icons(self):
        """Theme icons for the menu items and buttons, see standard_icon."""
        icons = {
            self.actionTracks: ('audio-x-generic', SP.SP_MediaVolume),
            self.actionChapters: ('view-list-ordered', SP.SP_FileDialogListView),
            self.actionArtwork: ('image-x-generic', SP.SP_FileDialogContentsView),
            self.actionRename: ('edit-rename', SP.SP_FileDialogNewFolder),
            self.actionUndo: ('edit-undo', SP.SP_ArrowBack),
            self.actionRedo: ('edit-redo', SP.SP_ArrowForward),
            self.actionOpenFiles: ('document-open', SP.SP_DialogOpenButton),
            self.actionOpenFolder: ('folder-open', 'document-open-folder', SP.SP_DirOpenIcon),
            self.actionSaveFile: ('document-save', SP.SP_DialogSaveButton),
            self.actionSaveAllFiles: ('document-save-all', 'document-save', SP.SP_DialogSaveButton),
            self.actionRevert: ('document-revert', SP.SP_DialogResetButton),
            self.actionCloseFile: ('document-close', 'window-close', SP.SP_DialogCloseButton),
            self.actionQuit: ('application-exit', SP.SP_DialogCloseButton),
            self.actionSetApiKey: ('dialog-password',),
            self.actionPreferences: ('preferences-system', SP.SP_ComputerIcon),
            self.media_file_metadata_lookup_btn: ('system-search', 'edit-find', SP.SP_FileDialogContentsView),
            self.media_file_add_cast_member: ('list-add',),
            self.media_file_add_crew_member: ('list-add',),
            self.media_file_remove_cast_member: ('list-remove', SP.SP_TrashIcon),
            self.media_file_delete_crew_member: ('list-remove', SP.SP_TrashIcon),
            self.media_file_reset_genre: ('edit-clear', SP.SP_DialogResetButton),
        }
        for item, names in icons.items():
            item.setIcon(standard_icon(*names))

    # The smallest the form area may get, and the height the log dock opens at the first time it is shown.
    FORM_MIN_SIZE = (640, 240)
    LOG_DOCK_HEIGHT = 160

    def setup_scrolling_form(self):
        """
        Put the form in a scroll area, with the Lookup button in an action bar pinned below it. When a dock (the log window) or a small
        screen leaves less room than the form needs, the form scrolls instead of being squeezed until its widgets
        overlap, and the Lookup button stays in view at the bottom whatever the form is scrolled to.
        """
        form = self.takeCentralWidget()
        # The .ui file's fixed minimum would let the form shrink below what its layout needs. Without it the form
        # never gets smaller than its layout's minimum, and the scroll area makes up the difference.
        form.setMinimumSize(0, 0)
        form_layout = form.layout()
        form_layout.removeWidget(self.button_frame)
        self.form_scroll = QtWidgets.QScrollArea()
        self.form_scroll.setObjectName('formScroll')
        self.form_scroll.setWidgetResizable(True)
        self.form_scroll.setFrameShape(QtWidgets.QFrame.NoFrame)
        self.form_scroll.setMinimumSize(*self.FORM_MIN_SIZE)
        self.form_scroll.setWidget(form)

        # The action bar: a row of buttons that act on the file as a whole, under the form and outside its scroll
        # area. It is part of the central widget, so a dock in the bottom area (the log window) always sits below it.
        self.action_bar = QtWidgets.QFrame()
        self.action_bar.setObjectName('actionBar')
        bar = QtWidgets.QHBoxLayout(self.action_bar)
        # Line the buttons up with the right edge of the form above them.
        margins = form_layout.contentsMargins()
        bar.setContentsMargins(margins.left(), 4, margins.right(), 4)
        bar.addStretch()
        bar.addWidget(self.button_frame)

        line = QtWidgets.QFrame()
        line.setFrameShape(QtWidgets.QFrame.HLine)
        line.setFrameShadow(QtWidgets.QFrame.Sunken)

        central = QtWidgets.QWidget()
        central.setObjectName('formArea')
        layout = QtWidgets.QVBoxLayout(central)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(0)
        layout.addWidget(self.form_scroll, 1)
        layout.addWidget(line)
        layout.addWidget(self.action_bar)
        self.setCentralWidget(central)

    def setup_log_window(self):
        """The log dock along the bottom, hidden until View > Log is ticked (F12)."""
        self.log_window = LogWindow(self)
        self.addDockWidget(Qt.BottomDockWidgetArea, self.log_window)
        self.log_window.hide()
        self.menuView = self.add_menu('&View')
        self.actionShowLog = self.log_window.toggleViewAction()
        self.actionShowLog.setText('&Log')
        self.actionShowLog.setShortcut('F12')
        self.menuView.addAction(self.actionShowLog)
        self.actionSearch = self.menuView.addAction('Search Library…', self.metadata_checks)
        self.actionSearch.setShortcut('Ctrl+F')
        self.actionCompare = self.menuView.addAction('Pending Changes…', self.compare_edits)
        self.actionCompare.setShortcut('Ctrl+Shift+D')
        self.actionSeries = self.menuView.addAction('Series Overview…', self.series_overview)
        self.actionTMDBCompare = self.menuView.addAction('Compare with TMDB…', self.compare_tmdb)
        self.actionChecks = self.menuView.addAction('Metadata Quality Dashboard…', self.metadata_checks)
        # Open short the first time, a saved layout (see restore_window_state) keeps whatever height it was left at.
        self.log_dock_sized = False
        self.actionShowLog.triggered.connect(self.size_log_window)

    def size_log_window(self, checked=True):
        if checked and not self.log_dock_sized:
            self.log_dock_sized = True
            self.resizeDocks([self.log_window], [self.LOG_DOCK_HEIGHT], Qt.Vertical)

    def setup_navigation(self):
        """
        Previous and Next, to walk through the files without going back to the list: buttons beside Lookup, with the
        file's place shown between them, and View menu items with Alt+Left and Alt+Right as shortcuts. They walk the
        selected files when several are selected, otherwise the whole list. Also the Stop button that stops a lookup of
        several files, shown only while one runs.
        """
        self.actionPreviousFile = QtWidgets.QAction(standard_icon('go-previous', SP.SP_ArrowLeft), '&Previous File', self)
        self.actionPreviousFile.setShortcut('Alt+Left')
        self.actionPreviousFile.triggered.connect(lambda: self.step_file(-1))
        self.actionNextFile = QtWidgets.QAction(standard_icon('go-next', SP.SP_ArrowRight), '&Next File', self)
        self.actionNextFile.setShortcut('Alt+Right')
        self.actionNextFile.triggered.connect(lambda: self.step_file(1))
        self.menuView.addSeparator()
        self.menuView.addAction(self.actionPreviousFile)
        self.menuView.addAction(self.actionNextFile)

        self.previous_file_btn = QtWidgets.QPushButton(self.actionPreviousFile.icon(), 'Previous')
        self.previous_file_btn.setObjectName('previous_file_btn')
        self.previous_file_btn.setToolTip('Show the previous file')
        self.previous_file_btn.clicked.connect(self.actionPreviousFile.trigger)
        self.file_position_label = QtWidgets.QLabel()
        self.file_position_label.setObjectName('file_position_label')
        self.file_position_label.setAlignment(Qt.AlignCenter)
        self.file_position_label.setMinimumWidth(70)
        self.next_file_btn = QtWidgets.QPushButton(self.actionNextFile.icon(), 'Next')
        self.next_file_btn.setObjectName('next_file_btn')
        self.next_file_btn.setToolTip('Show the next file')
        self.next_file_btn.clicked.connect(self.actionNextFile.trigger)
        self.lookup_stop_btn = QtWidgets.QPushButton(standard_icon('process-stop', SP.SP_BrowserStop), 'Stop')
        self.lookup_stop_btn.setObjectName('lookup_stop_btn')
        self.lookup_stop_btn.setToolTip('Stop looking up files once the current one is done')
        self.lookup_stop_btn.clicked.connect(self.stop_lookup)
        self.lookup_stop_btn.hide()

        buttons = self.button_frame.layout()
        buttons.insertWidget(0, self.previous_file_btn)
        buttons.insertWidget(1, self.file_position_label)
        buttons.insertWidget(2, self.next_file_btn)
        buttons.insertSpacing(3, 16)
        buttons.addWidget(self.lookup_stop_btn)

        selection = self.media_file_view.selectionModel()
        selection.currentChanged.connect(self.update_navigation)
        selection.selectionChanged.connect(self.update_navigation)
        for signal in (self.model.rowsInserted, self.model.rowsRemoved, self.model.layoutChanged,
                       self.model.modelReset):
            signal.connect(self.update_navigation)
        self.update_navigation()

    def navigation_rows(self):
        """
        The rows Previous and Next walk, in list order, and whether they are the selection: the selected files when
        several are selected, otherwise every file in the list.
        """
        rows = sorted({index.row() for index in self.media_file_view.selectionModel().selectedIndexes()})
        if len(rows) > 1:
            return rows, True
        return list(range(len(self.model.mediafiles))), False

    @staticmethod
    def neighbour_row(rows, current, step):
        """The row in `rows` (sorted) after `current` (step 1) or before it (step -1), or None at the end."""
        if step > 0:
            return next((row for row in rows if row > current), None)
        return next((row for row in reversed(rows) if row < current), None)

    def current_row(self):
        index = self.media_file_view.selectionModel().currentIndex()
        return index.row() if index.isValid() and index.row() < len(self.model.mediafiles) else -1

    def step_file(self, step):
        """
        Show the next (step 1) or previous (step -1) file. Walking the selection keeps it as it is and moves only the
        current file; walking the whole list moves the selection along with it. Edits need no saving first: each one
        is recorded in its file as it is made, and stays there, unsaved, until the file is saved.
        """
        if self.is_looking_up():
            return False
        rows, in_selection = self.navigation_rows()
        row = self.neighbour_row(rows, self.current_row(), step)
        if row is None:
            return False
        self.show_row(row, keep_selection=in_selection)
        return True

    def show_row(self, row, keep_selection):
        index = self.model.index(row, 0)
        flags = QItemSelectionModel.NoUpdate if keep_selection else QItemSelectionModel.ClearAndSelect
        self.media_file_view.selectionModel().setCurrentIndex(index, flags)
        self.media_file_view.scrollTo(index)

    def update_navigation(self, *args):
        """Enable Previous and Next only where there is a file to go to, and show the current file's place."""
        rows, in_selection = self.navigation_rows()
        current = self.current_row()
        idle = not self.is_looking_up()
        has_previous = idle and self.neighbour_row(rows, current, -1) is not None
        has_next = idle and self.neighbour_row(rows, current, 1) is not None
        for widget in (self.actionPreviousFile, self.previous_file_btn):
            widget.setEnabled(has_previous)
        for widget in (self.actionNextFile, self.next_file_btn):
            widget.setEnabled(has_next)
        if current in rows:
            text = f'{rows.index(current) + 1} of {len(rows)}'
            tip = 'The file shown, among the selected files' if in_selection else 'The file shown, among all the files'
        else:
            text, tip = '', ''
        self.file_position_label.setText(text)
        self.file_position_label.setToolTip(tip)

    def setup_load_progress(self):
        """
        The file being examined, a progress bar and a Cancel button at the right of the status bar, shown only while
        files are opening.
        """
        self.load_file_label = QtWidgets.QLabel()
        # The label's whole text, before it is shortened to fit.
        self.examining_text = ''
        self.load_file_label.setMinimumWidth(100)
        self.load_file_label.setMaximumWidth(400)
        self.load_progress_bar = QtWidgets.QProgressBar()
        self.load_progress_bar.setMaximumWidth(200)
        self.load_progress_bar.setFormat('%v of %m')
        self.load_cancel_button = QtWidgets.QToolButton()
        self.load_cancel_button.setText('Cancel')
        self.load_cancel_button.setToolTip('Stop opening files. The files already opened stay open.')
        self.load_cancel_button.setIcon(standard_icon('process-stop', SP.SP_BrowserStop))
        self.load_cancel_button.setToolButtonStyle(Qt.ToolButtonTextBesideIcon)
        self.load_cancel_button.setAutoRaise(True)
        self.load_cancel_button.clicked.connect(self.cancel_load)
        self.statusbar.addPermanentWidget(self.load_file_label)
        self.statusbar.addPermanentWidget(self.load_progress_bar)
        self.statusbar.addPermanentWidget(self.load_cancel_button)
        self.load_file_label.hide()
        self.load_progress_bar.hide()
        self.load_cancel_button.hide()

    def restore_window_state(self):
        settings = app_settings()
        geometry = settings.value('window/geometry')
        if geometry:
            self.restoreGeometry(geometry)
        # Docks: whether the log window is open, and where.
        state = settings.value('window/state')
        if state:
            self.log_dock_sized = self.restoreState(state)

    def confirm_close(self, files):
        dirty = [file for file in files if file.changes]
        if not dirty:
            return True
        subject = dirty[0].metadata['file_name'] if len(dirty) == 1 else f"{len(dirty)} files"
        choice = QMessageBox.warning(self, "Unsaved changes", f"Save changes to {subject} before closing?",
                                     QMessageBox.Save | QMessageBox.Discard | QMessageBox.Cancel,
                                     defaultButton=QMessageBox.Save)
        if choice == QMessageBox.Save:
            return self.save_files(dirty) == len(dirty)
        return choice == QMessageBox.Discard

    def closeEvent(self, event):
        if not self.confirm_close(self.model.mediafiles):
            event.ignore()
            return
        settings = app_settings()
        settings.setValue('library/files', [os.path.abspath(f.file) for f in self.model.mediafiles])
        settings.setValue('window/geometry', self.saveGeometry())
        settings.setValue('window/state', self.saveState())
        settings.sync()
        # Stop a load, and give it a moment to finish the file it is on, so it doesn't outlive the window.
        if self.cancel_load():
            self.load_pool.waitForDone(3000)
        self.journal.close()
        self.log_window.detach()
        super().closeEvent(event)

    def tmdb_ready(self, result=None):
        if self.entered_api_key:
            save_api_key(self.entered_api_key)
            self.entered_api_key = None
        self.statusbar.clearMessage()
        self.tmdb_complete()

    def tmdb_failed(self, error):
        exctype, value, trace = error
        log.error("Could not connect to TMDB: %s", value)
        self.tmdb = None
        self.media_file_metadata_lookup_btn.setEnabled(False)
        if is_api_key_error(value):
            self.prompt_api_key(f'TMDB did not accept the key: {value}')
        else:
            self.statusbar.showMessage('Could not connect to TMDB, lookups are off.')
            QMessageBox.warning(self, 'TMDB', f'Could not connect to TMDB, lookups are off.\n\n{value}')

    def setup_tmdb(self, key, progress_callback):
        tmdb = TMDb()
        tmdb.api_key = key
        tmdb.language = "en"
        config = Configuration()
        # The first request, so a bad key fails here, before self.tmdb is set and lookups think TMDB is up.
        self.tmdb_config = config.info()
        self.tmdb = tmdb
        # Fetch the genre lists now that TMDB is up, on first run there is no cache yet.
        if not self.tv_genres:
            self.tv_genres = self.get_tv_genres()
        if not self.movie_genres:
            self.movie_genres = self.get_movie_genres()

    def tmdb_complete(self):
        log.info("TMDB connected, lookups enabled")
        self.media_file_metadata_lookup_btn.setEnabled(True)
        # A file opened before the genres arrived was shown with an empty genre list.
        mediafile = self.current_media_file()
        if mediafile:
            self.updating_display = True
            try:
                self.media_file_update_genres(mediafile.get_media_file_metadata())
            finally:
                self.updating_display = False

    def get_tv_genres(self):
        genres = self.load_genres('tv_genres')
        if genres:
            log.debug("Loaded cached TV genres")
            return genres
        else:
            if self.tmdb:
                tmdb = Genre()
                genres = tmdb.tv_list()
                self.save_genres('tv_genres', genres)
                return genres
        return None

    def get_movie_genres(self):
        genres = self.load_genres('movie_genres')
        if genres:
            log.debug("Loaded cached movie genres")
            return genres
        else:
            if self.tmdb:            
                tmdb = Genre()
                genres = tmdb.movie_list()
                self.save_genres('movie_genres', genres)
                return genres 

    def load_genres(self, genre):
        try:
            genres = json.loads(app_settings().value('cache/' + genre, 'null', type=str))
            if isinstance(genres, list) and all(isinstance(item, dict) and isinstance(item.get('name'), str)
                                                for item in genres):
                return genres
        except (ValueError, TypeError):
            log.warning('Ignoring invalid genre cache for %s', genre)
        return None

    def save_genres(self, genre, genres):
        values = [{'name': item['name']} for item in genres]
        app_settings().setValue('cache/' + genre, json.dumps(values))

    def setup_media_types(self):
        media_types = MediaFile.get_media_types()
        for key, value in media_types.items():
            self.media_file_media_types.addItem(value, key)

    # Update TV show group
    def update_tvshow(self, metadata):
        tags = metadata['tags']
        self.media_file_tvshow.setText(tags.get('show', ''))
        self.media_file_tvshow_season.setValue(int(tags.get('season') or 0))
        self.media_file_tvshow_episode.setValue(int(tags.get('episode') or 0))
        if 'summary' in tags:
            self.media_file_tvshow_summary.setPlainText(tags['summary'])
        else:
            self.media_file_tvshow_summary.setPlainText('')
        if 'title' in tags:
            self.media_file_title.setText(tags['title'])
        else:
            self.media_file_title.setText('')
        self.media_file_title_label.setText('Episode Title')

    # Clear tvshow group
    def clear_tvshow(self):
        self.media_file_tvshow.setText("")
        self.media_file_tvshow_season.setValue(0)
        self.media_file_tvshow_episode.setValue(0)
        self.media_file_tvshow_summary.setPlainText('')
        self.media_file_title.setText('')
        self.media_file_title_label.setText("Title")

    # Clear the genre list selections
    def reset_genre_list(self):
        for i in range(self.media_file_genre_list.count()):
            item = self.media_file_genre_list.item(i)
            item.setSelected(False)

    def clear_metadata_display(self):
        self.updating_display = True
        try:
            self._clear_metadata_display()
        finally:
            self.updating_display = False

    def _clear_metadata_display(self):
        self.cast_model.removeRows(0, self.cast_model.rowCount())
        self.crew_model.removeRows(0, self.crew_model.rowCount())
        self.media_file_file_path.setText('')
        self.media_file_file_name.setText('')
        self.media_file_metadata_id.setText('')
        self.media_file_description.setPlainText('')
        self.media_file_genre_tag.setText('')
        self.reset_genre_list()
        self.clear_tvshow()

    # Update all the metadata widgets
    def update_metadata_cast_display(self, cast):
        self.cast_model.removeRows(0, self.cast_model.rowCount())
        for cast_member in cast:
            row = (QStandardItem(cast_member['actor']), QStandardItem(cast_member['character']))
            self.cast_model.appendRow(row)
            self.cast_model.layoutChanged.emit()

    def update_metadata_crew_display(self, crew):
        self.crew_model.removeRows(0, self.crew_model.rowCount())
        for crew_member in crew:
            # Matroska wants tags stored with underscores instead of spaces and in upper case, this will reverse it for 
            # display purposes.
            job = ' '.join(crew_member['job'].strip('_').split('_')).title()
            row = (QStandardItem(crew_member['person']), QStandardItem(job))
            self.crew_model.appendRow(row)
            self.crew_model.layoutChanged.emit()

    def update_metadata_display(self, metadata):
        self.updating_display = True
        try:
            self._update_metadata_display(metadata)
        finally:
            self.updating_display = False

    def _update_metadata_display(self, metadata):
        tags = metadata['tags']
        self.media_file_media_types.setCurrentIndex(self.media_file_media_types.findData(int(tags['media_type'])))
        self.media_file_file_name.setText(metadata['file_name'])
        if int(tags['media_type']) == 10:
            self.media_file_tvshow_frame.setEnabled(True)
            self.update_tvshow(metadata)
        else:
            self.clear_tvshow()
            self.media_file_tvshow_frame.setEnabled(False)
            self.media_file_title.setText(tags['title'])
        if 'date_released' in tags:
            d = QDate.fromString(tags['date_released'], 'yyyy-MM-dd')
        else:
            d = QDate.fromString(tags['year'], 'yyyy-MM-dd')

        if 'tmdb_id' in tags:
            self.media_file_metadata_id.setText(str(tags['tmdb_id']))
        else:
            self.media_file_metadata_id.setText('')

        self.media_file_release_date.setDate(d)
        if 'description' in tags:
            self.media_file_description.setPlainText(tags['description'])
        else:
            self.media_file_description.setPlainText('')
        self.media_file_update_genres(metadata)
        if 'genre' in tags:
            self.media_file_genre_tag.setText(tags['genre'])
        else:
            self.media_file_genre_tag.setText('')
        if 'title' in tags:
            self.media_file_title.setText(tags['title'])
        self.update_metadata_cast_display(metadata['tags']['cast'])
        self.update_metadata_crew_display(metadata['tags']['crew'])

    def media_file_update_genres(self, metadata):
        self.media_file_genre_list.clear()
        # media_type can be a string ('10') when it came from the filename or the file's tags.
        if int(metadata['tags']['media_type']) == 10:
            genres = self.tv_genres
        else:
            genres = self.movie_genres
        for genre in genres or []:
            item = QListWidgetItem(genre['name'])
            self.media_file_genre_list.addItem(item)
        self.select_genres(metadata['tags']['genres'])

    def select_genres(self, genres):
        self.reset_genre_list()
        for genre in genres:
            matches = self.media_file_genre_list.findItems(genre, Qt.MatchContains)
            for match in matches:
                match.setSelected(True)

    #
    # tag handling
    #
    def media_file_fill_cast_tags(self, file, cast):
        cast_tags = []
        for cast_member in cast:
            cast_tags.append({'actor': cast_member['name'], 'character': cast_member['character']})
        return cast_tags

    def media_file_fill_crew_tags(self, file, crew):
        crew_tags = []
        for crew_member in crew:
            if crew_member['job'] in self.tmdb_to_matroska:
                job = self.tmdb_to_matroska[crew_member['job']]
            else:
                # Not an official tag, crew_tag_name() marks it with a leading '_'.
                job = crew_tag_name(crew_member['job'])
            log.debug("Crew %s (%s) -> %s", crew_member['name'], crew_member['job'], job)
            crew_tags.append({'job': job, 'person': crew_member['name']})
        return crew_tags

    def media_file_fill_show_tags(self, file, show):
        tags = file.metadata['tags'].copy()
        tags['show'] = show['name']
        tags['summary'] = show['overview']
        tags['tmdb_id'] = show['id']
        genres = []
        for genre in show['genres']:
            genres.append(genre['name'])
        tags['genres'] = genres 
        tags['genre'] = '|'.join(genres)
        tags['tmdb'] = f"tv/{show['id']}"
        episode = Episode()
        identity = (show['id'], tags['season'], tags['episode'])
        episode_details = self.lookup_cache.get(('episode', *identity),
                                                lambda: episode.details(*identity, append_to_response='credits'))
        tags['title'] = episode_details['name']
        tags['description'] = episode_details['overview']
        tags['date_released'] = episode_details['air_date']
        tags['cast'] = self.media_file_fill_cast_tags(file, episode_details['credits']['cast'])
        tags['crew'] = self.media_file_fill_crew_tags(file, episode_details['credits']['crew'])
        return tags

    def media_file_fill_movie_tags(self, file, movie):
        tags = file.metadata['tags'].copy()
        tags['tmdb_id'] = movie['id']
        tags['tmdb'] = f"movie/{movie['id']}"
        tags['title'] = movie['title']
        tags['description'] = movie['overview']
        genres = []
        for genre in movie['genres']:
            genres.append(genre['name'])
        tags['genres'] = genres 
        tags['genre'] = '|'.join(genres)
        tags['date_released'] = movie['release_date']
        tags['cast'] = self.media_file_fill_cast_tags(file, movie['credits']['cast'])
        tags['crew'] = self.media_file_fill_crew_tags(file, movie['credits']['crew'])
        return tags

    def media_file_filled(self, file, tags):
        """A lookup filled in `file`'s tags: mark it changed, and show them if it is the file on screen."""
        file.apply_edit(tags)
        if file in self.model.mediafiles:
            self.media_file_changed(file)
        if file is self.current_media_file():
            self.update_metadata_display(file.metadata)

    #
    # Metadata searchs/functions. A lookup works through a list of files, one at a time (see start_lookup), so the
    # same code looks up the one file shown or every file selected.
    #
    def choose_result(self, file, results, can_skip):
        """
        The search result to fill `file` from: the only one when there is just one, otherwise the one picked in the
        search results dialog. Returns None when there are no results, 'skip' when Skip was pressed and 'cancel' when
        the dialog was cancelled.
        """
        results = list(results)
        if not results:
            return None
        if len(results) == 1:
            return results[0]
        tags = file.metadata['tags']
        term = tags.get('show' if file.is_tvshow() else 'title', '')
        results = tmdb_tools.rank_results(results, term, file.metadata.get('filename_year'))
        dialog = SearchResults(results, self.tmdb, self, file_name=file.metadata['file_name'], can_skip=can_skip)
        answer = dialog.exec_()
        if answer == QDialog.Accepted:
            item = dialog.getSelectedResult()
            return item.data(Qt.UserRole) if item is not None else None
        if answer == SearchResults.Skipped:
            return 'skip'
        log.debug("Search results dialog cancelled")
        return 'cancel'

    def compare_tmdb(self):
        if not self.tmdb:
            self.statusbar.showMessage('Configure TMDB in Preferences and wait for connection.', 5000)
            return
        if self.start_lookup(self.selected_media_files()):
            self.lookup_cache = tmdb_tools.LookupCache()
            self.comparing_tmdb = True

    def lookup_file(self, file, can_skip=False):
        """
        Look `file` up on TMDB by its show name (TV) or title (movie) and fill in its tags. Returns 'filled',
        'not_found', 'unsupported' (a media type with no lookup), 'skip' or 'cancel' (see choose_result).
        """
        tags = file.metadata['tags']
        try:
            media_type = int(tags.get('media_type'))
        except (TypeError, ValueError):
            media_type = 0
        if media_type not in (9, 10):
            return 'unsupported'
        tv = TV() if media_type == 10 else None
        kind = 'tv' if media_type == 10 else 'movie'
        identity = re.fullmatch(kind + r'/([0-9]+)', str(tags.get('tmdb', '')))
        if self.comparing_tmdb and identity:
            choice = {'id': int(identity.group(1))}
        else:
            term = (tags.get('show' if tv else 'title') or '').strip()
            if not term:
                return 'not_found'
            try:
                results = self.lookup_cache.get((kind + '-search', term),
                                                lambda: list(tv.search(term) if tv else Search().movies(term, adult=True)))
            except TMDbException:
                if tv:
                    raise
                results = []
            choice = self.choose_result(file, results, can_skip)
            if choice is None:
                return 'not_found'
            if choice in ('skip', 'cancel'):
                return choice
        if tv:
            show = self.lookup_cache.get(('tv', choice['id']), lambda: tv.details(choice['id']))
            proposed = self.media_file_fill_show_tags(file, show)
        else:
            movie = self.lookup_cache.get(('movie', choice['id']),
                                          lambda: Movie().details(choice['id'], append_to_response='credits'))
            proposed = self.media_file_fill_movie_tags(file, movie)
        review = ImportReview(self, file, proposed, can_skip, compare=self.comparing_tmdb)
        if not review.rows:
            review.deleteLater()
            self.lookup_note = 'Metadata already matches TMDB.'
            return 'skip'
        response = review.exec_()
        review.deleteLater()
        if response != QDialog.Accepted:
            return 'skip' if response == 2 else 'cancel'
        selected = review.selected_tags()
        if selected == tags:
            return 'skip'
        self.media_file_filled(file, selected)
        return 'filled'

    def is_looking_up(self):
        return self.lookup_queue is not None

    def start_lookup(self, files):
        """
        Look up `files` one after the other. Each file is shown while it is looked up, and the search results dialog
        comes up for it when TMDB finds more than one match. With several files the dialog has a Skip button, and the
        Stop button beside Lookup (or Cancel in the dialog) stops the lookup after the file it is on. Each step runs
        from the event loop, so the window stays usable between files.
        """
        if self.is_looking_up() or not files:
            return False
        self.lookup_queue = list(files)
        self.lookup_total = len(files)
        self.lookup_count = 0
        self.lookup_filled = 0
        self.lookup_stopped = False
        self.lookup_note = None
        log.info("Looking up %d file(s)", self.lookup_total)
        self.media_file_metadata_lookup_btn.setEnabled(False)
        self.lookup_stop_btn.setEnabled(True)
        self.lookup_stop_btn.setVisible(self.lookup_total > 1)
        self.update_navigation()
        QTimer.singleShot(0, self.lookup_next)
        return True

    def lookup_next(self):
        if not self.is_looking_up():
            return
        if self.lookup_stopped or not self.lookup_queue:
            self.finish_lookup()
            return
        file = self.lookup_queue.pop(0)
        if file not in self.model.mediafiles:
            # Closed since the lookup started.
            QTimer.singleShot(0, self.lookup_next)
            return
        self.lookup_count += 1
        if self.lookup_total > 1:
            # Show the file being looked up, without changing which files are selected.
            self.show_row(self.model.mediafiles.index(file), keep_selection=True)
            self.statusbar.showMessage(
                f'Looking up {self.lookup_count} of {self.lookup_total}: {file.metadata["file_name"]}')
        else:
            self.statusbar.showMessage(f'Looking up {file.metadata["file_name"]}...')
        try:
            outcome = self.lookup_file(file, can_skip=self.lookup_total > 1)
        except Exception as err:
            log.exception("Lookup of %s failed", file.file)
            outcome = 'failed'
            if self.lookup_total == 1:
                QMessageBox.warning(self, 'Lookup failed', f'Could not look up {file.metadata["file_name"]}.\n\n{err}')
        if outcome == 'filled':
            self.lookup_filled += 1
        elif outcome == 'not_found':
            self.lookup_note = f'No match found on TMDB for {file.metadata["file_name"]}.'
        elif outcome == 'cancel':
            self.lookup_stopped = True
        elif outcome == 'unsupported' and self.lookup_total == 1:
            name = self.media_file_media_types.itemText(self.media_file_media_types.findData(
                int(file.metadata['tags'].get('media_type') or 0)))
            QMessageBox.critical(self, "Error", f"No metadata lookup for {name or 'this type'} implemented.",
                                 QMessageBox.Ok)
        QTimer.singleShot(0, self.lookup_next)

    def stop_lookup(self):
        """Stop the running lookup once the file it is on is done. Returns True if one was running."""
        if not self.is_looking_up():
            return False
        self.lookup_stopped = True
        self.lookup_stop_btn.setEnabled(False)
        self.statusbar.showMessage('Stopping the lookup...')
        return True

    def finish_lookup(self):
        stopped = self.lookup_stopped and bool(self.lookup_queue)
        self.lookup_queue = None
        self.comparing_tmdb = False
        self.lookup_stop_btn.hide()
        self.media_file_metadata_lookup_btn.setEnabled(self.tmdb is not None)
        self.update_navigation()
        if self.lookup_total > 1:
            message = f'Filled in {self.lookup_filled} of {self.lookup_total} file(s).'
            if stopped:
                message = f'Lookup stopped after {self.lookup_count} of {self.lookup_total} file(s). ' \
                          f'Filled in {self.lookup_filled}.'
            log.info(message)
            self.statusbar.showMessage(message, 10000)
        elif self.lookup_note:
            self.statusbar.showMessage(self.lookup_note, 10000)
        else:
            self.statusbar.clearMessage()
        log.debug("Lookup finished, lookups enabled")

#
# Signals
#
    def eventFilter(self, obj, event):
        if event.type() == QtCore.QEvent.KeyPress:
            if event.matches(QKeySequence.Undo):
                self.move_history(False)
                return True
            if event.matches(QKeySequence.Redo):
                self.move_history(True)
                return True
        return super().eventFilter(obj, event)

    def update_history_actions(self):
        file = self.current_media_file()
        self.actionUndo.setEnabled(bool(file and file.undo_stack))
        self.actionRedo.setEnabled(bool(file and file.redo_stack))

    def move_history(self, redo):
        file = self.current_media_file()
        if file and file.move_history(redo):
            self.media_file_changed(file)
            self.update_metadata_display(file.metadata)

    def media_file_view_row_changed(self, current, previous=None):
        self.update_history_actions()
        file = self.current_media_file()
        if file is None:
            self.clear_metadata_display()
            return
        self.media_file_file_path.setText(file.metadata['file_path'])
        self.media_file_media_types.setEnabled(True)
        self.update_metadata_display(file.get_media_file_metadata())
        if self.tmdb:
            self.button_frame.setEnabled(True)

    # The file the metadata widgets are showing (the list's current file), or None.
    def current_media_file(self):
        row = self.current_row()
        return self.model.mediafiles[row] if row >= 0 else None

    def selected_media_files(self):
        """The selected files in list order, or the file shown when none is selected. What Save, Lookup and Close act on."""
        rows = sorted({index.row() for index in self.media_file_view.selectionModel().selectedIndexes()})
        files = [self.model.mediafiles[row] for row in rows if row < len(self.model.mediafiles)]
        if not files and self.current_media_file() is not None:
            files = [self.current_media_file()]
        return files

    # Redraw a file's entry in the list so it shows as changed.
    def media_file_changed(self, file):
        self.update_history_actions()
        row = self.model.mediafiles.index(file)
        index = self.model.index(row, 0)
        self.model.dataChanged.emit(index, index)

    def apply_fields(self, files, fields):
        for file in files:
            if file.apply_edit({**file.metadata['tags'], **fields}):
                self.media_file_changed(file)
        current = self.current_media_file()
        if current in files:
            self.update_metadata_display(current.metadata)

    def compare_edits(self):
        dialog = review_tools.Report(self, 'Pending changes', ['File', 'Field', 'Original', 'Pending'],
                                     review_tools.differences(self.model.mediafiles),
                                     'All open files compared with their last verified save or opening values.')
        dialog.exec_()
        dialog.deleteLater()

    def series_overview(self):
        dialog = review_tools.Report(self, 'Series overview',
                                     ['Show', 'Season', 'Unique episodes', 'Missing', 'Duplicates'],
                                     review_tools.seasons(self.model.mediafiles),
                                     'Open files grouped by show and season. Gaps run from episode 1 to the highest open number.')
        dialog.exec_()
        dialog.deleteLater()

    def transfer_metadata(self):
        files = self.selected_media_files()
        if not files:
            self.statusbar.showMessage('Select destination files first.', 5000)
            return
        try:
            dialog = review_tools.Transfer(self, files, self.current_media_file(), app_settings(), CREW_TAGS)
        except ValueError as error:
            QMessageBox.warning(self, 'Cannot open templates', str(error))
            return
        if dialog.exec_() == QDialog.Accepted:
            for file, tags in dialog.updates:
                self.media_file_filled(file, tags)
            self.statusbar.showMessage(f'Updated {len(dialog.updates)} of {len(files)} selected files.', 5000)
        dialog.deleteLater()

    def edit_translations(self):
        file = self.current_media_file()
        if not file:
            self.statusbar.showMessage('Select a file to translate.', 5000)
            return
        dialog = translations.Editor(self, file)
        if dialog.exec_() == QDialog.Accepted:
            self.apply_fields([file], {'translations': dialog.values})
        dialog.deleteLater()

    def bulk_edit(self):
        files = self.selected_media_files()
        if not files:
            self.statusbar.showMessage('Select files to edit.', 5000)
            return
        dialog = BulkEdit(self, files)
        if dialog.exec_() == QDialog.Accepted:
            selected = set(files)
            rows = []
            for row, file in enumerate(self.model.mediafiles):
                if file in selected and file.apply_edit({**file.metadata['tags'], **dialog.changes_for(file)}):
                    rows.append(row)
            if rows:
                self.model.dataChanged.emit(self.model.index(rows[0], 0), self.model.index(rows[-1], 0))
                self.update_history_actions()
                current = self.current_media_file()
                if current in selected:
                    self.update_metadata_display(current.metadata)
        dialog.deleteLater()

    def edit_custom(self):
        file = self.current_media_file()
        if file is None:
            self.statusbar.showMessage('Select a file to edit.', 5000)
            return
        dialog = CustomTags(self, file)
        if dialog.exec_() == QDialog.Accepted:
            self.apply_fields([file], {'custom': dialog.values})
        dialog.deleteLater()

    def edit_credits(self, group, command=None):
        file = self.current_media_file()
        if not file:
            self.statusbar.showMessage('Select a file to edit credits.', 5000)
            return
        view = self.media_file_cast_view if group == 'cast' else self.media_file_crew_view
        row = view.currentIndex().row()
        if command == 'remove' and row < 0:
            self.statusbar.showMessage('Select a credit to remove.', 5000)
            return
        dialog = Credits(self, file, group, crew_tag_name)
        if row >= 0:
            dialog.table.setCurrentCell(row, 0)
        if command == 'add':
            dialog.add({})
        elif command == 'remove':
            dialog.remove()
        if dialog.exec_() == QDialog.Accepted:
            self.apply_fields([file], {group: dialog.values})
        dialog.deleteLater()

    def export_metadata(self):
        file = self.current_media_file()
        if not file:
            self.statusbar.showMessage('Select a file to export.', 5000)
            return
        path, fmt = QFileDialog.getSaveFileName(self, 'Export metadata', Path(file.file).stem, exchange.FILTERS)
        if not path:
            return
        if Path(path).suffix.lower() not in ('.xml', '.json', '.csv'):
            path += fmt.split('*')[-1].rstrip(')')
            if os.path.exists(path) and QMessageBox.question(
                    self, 'Replace export', f'Replace {path}?', QMessageBox.Yes | QMessageBox.Cancel,
                    QMessageBox.Cancel) != QMessageBox.Yes:
                return
        try:
            exchange.write_export(file, path)
            self.statusbar.showMessage(f'Exported metadata to {path}', 5000)
        except (OSError, ValueError, csv.Error, ET.LxmlError) as error:
            QMessageBox.warning(self, 'Export failed', str(error))

    def import_metadata(self):
        file = self.current_media_file()
        if not file:
            self.statusbar.showMessage('Select a file to import into.', 5000)
            return
        path, _ = QFileDialog.getOpenFileName(self, 'Import metadata', '', exchange.FILTERS)
        if not path:
            return
        try:
            data = exchange.load_data(file, path, parse_tag_xml)
            proposed = exchange.proposed_tags(file, data, CREW_TAGS)
        except (OSError, ValueError, csv.Error, ET.LxmlError, RecursionError) as error:
            QMessageBox.warning(self, 'Import failed', str(error))
            return
        review = ImportReview(self, file, proposed, False, source='imported')
        if not review.rows:
            self.statusbar.showMessage('Metadata already matches.', 5000)
        elif review.exec_() == QDialog.Accepted:
            self.apply_fields([file], review.selected_tags())
        review.deleteLater()

    def match_season(self):
        if self.is_looking_up():
            return
        try:
            matches = tmdb_tools.match_season(self, self.selected_media_files(), load_api_key())
        except (ValueError, TypeError, KeyError) as error:
            QMessageBox.warning(self, 'Season lookup failed', str(error))
            return
        for file, changes in matches:
            self.apply_fields([file], changes)
        self.statusbar.showMessage(f'Updated {len(matches)} episodes. Save to write the changes.', 5000)

    def choose_poster(self, dialog, file):
        try:
            cover = tmdb_tools.choose_poster(dialog, file, load_api_key())
            if cover:
                dialog.show_cover(cover)
        except (ValueError, TypeError, KeyError) as error:
            QMessageBox.warning(dialog, 'Poster search failed', str(error))

    def edit_container(self, key):
        file = self.current_media_file()
        if not file:
            self.statusbar.showMessage('Select a file first.', 5000)
            return
        try:
            file.load_container(key)
            if key == 'tracks':
                dialog = container_tools.Tracks(self, file.metadata['tags'][key])
            else:
                def duration():
                    file.load_container('chapters')  # Recheck the file version before probing.
                    info = container_tools.identify(tool_path('mkvmerge'), file.file)
                    return container_tools.chapter_duration(info)

                dialog = container_tools.Chapters(self, file.metadata['tags'][key], duration, file.file)
        except (OSError, ValueError) as error:
            QMessageBox.warning(self, 'Cannot read ' + key, str(error))
            return
        if dialog.exec_() == QDialog.Accepted:
            self.apply_fields([file], {key: dialog.value})
        dialog.deleteLater()

    def edit_artwork(self):
        file = self.current_media_file()
        if file is None:
            self.statusbar.showMessage('Select a file to edit.', 5000)
            return
        try:
            file.load_cover()
        except (OSError, ValueError) as err:
            QMessageBox.warning(self, 'Cannot load artwork', str(err))
            return
        dialog = ArtworkDialog(self, file)
        dialog.tmdb_button.clicked.connect(lambda: self.choose_poster(dialog, file))
        if dialog.exec_() == QDialog.Accepted:
            if dialog.batch.isChecked() and dialog.cover:
                self.assign_artwork(file, dialog.images, dialog.role)
            else:
                self.apply_fields([file], dialog.images)
        dialog.deleteLater()

    def assign_artwork(self, source, images, role):
        others = [file for file in self.selected_media_files() if file is not source]
        if QMessageBox.question(self, 'Assign artwork',
                                f'Replace {ROLES[role]} on {len(others)} other files, including pending artwork edits?',
                                QMessageBox.Yes | QMessageBox.Cancel, QMessageBox.Cancel) != QMessageBox.Yes:
            return
        try:
            for file in others:
                if file.read_error:
                    raise ValueError(f'Cannot read {file.file}')
                file.load_cover(role)
        except (OSError, ValueError) as error:
            QMessageBox.warning(self, 'No artwork changes applied', str(error))
            return
        self.apply_fields([source], images)
        # UIDs belong to the source MKV, never to a different file.
        cover = images[role]
        self.apply_fields(others, {role: Cover(cover.name, cover.data, cover.description)})

    def metadata_checks(self):
        files = list(self.model.mediafiles)
        dialog = MetadataChecks(self, files)
        if dialog.exec_() == QDialog.Accepted:
            wanted = {files[i] for i in dialog.selected_rows}
            selection = QtCore.QItemSelection()
            first = None
            for row, file in enumerate(self.model.mediafiles):
                if file in wanted:
                    index = self.model.index(row, 0)
                    selection.select(index, index)
                    if first is None:
                        first = row
            if first is not None:
                self.media_file_view.selectionModel().select(selection, QItemSelectionModel.ClearAndSelect)
                self.show_row(first, keep_selection=True)
        dialog.deleteLater()

    def media_file_edit_tag(self, name, value):
        if self.updating_display:
            return
        file = self.current_media_file()
        if file and file.set_tag(name, value):
            self.media_file_changed(file)

    def media_file_media_types_activated(self, index):
        media_type = int(self.media_file_media_types.itemData(index))
        file = self.current_media_file()
        if file is None:
            return
        if int(file.metadata['tags']['media_type']) == media_type:
            return
        file.set_tag('MEDIA_TYPE', media_type)
        self.media_file_changed(file)
        # Switch the TV show fields and the genre list over to the new type.
        self.update_metadata_display(file.metadata)

    def media_file_genre_list_item_clicked(self, item):
        file = self.current_media_file()
        if file is None:
            return
        genres = list(file.metadata['tags']['genres'])
        if item.isSelected():
            if item.text() not in genres:
                genres.append(item.text())
        else:
            genres = [genre for genre in genres if genre != item.text()]
        if file.set_genres(genres):
            self.media_file_changed(file)
        self.media_file_genre_tag.setText(file.metadata['tags']['genre'])

    # The genre text box holds the genres separated by '|'.
    def media_file_genre_tag_edited(self, text):
        file = self.current_media_file()
        if file is None:
            return
        genres = [genre.strip() for genre in text.split('|') if genre.strip()]
        if file.set_genres(genres):
            self.media_file_changed(file)
        self.select_genres(genres)

    def media_file_metadata_lookup(self):
        """Look up the selected files, see start_lookup."""
        self.start_lookup(self.selected_media_files())

    #
    # Save the tags.
    #
    def run_mkvpropedit(self, mediafile, args):
        cmd = [tool_path('mkvpropedit'), '--gui-mode', str(mediafile.file)] + args
        try:
            result = run_tool(cmd, capture_output=True, text=True)
        except OSError as err:
            return False, f"Could not run mkvpropedit: {err}"
        if result.returncode == 1:
            warning = (result.stdout + result.stderr).replace('#GUI#', '').strip()
            log.warning("mkvpropedit warning for %s: %s", mediafile.file, warning)
            return True, warning
        if result.returncode != 0:
            # --gui-mode prefixes messages with '#GUI#', drop it for display.
            return False, (result.stdout + result.stderr).replace('#GUI#', '').strip()
        return True, result.stdout.strip()

    def write_tags(self, mediafile):
        '''
        Write the global tags and the segment title to the file. Returns True on success; on failure the file keeps
        its unsaved state and the user is shown the mkvpropedit output.
        '''
        ok, output = self.write_tags_quietly(mediafile)
        if not ok:
            QMessageBox.warning(self, "Save failed",
                                f"Could not confirm the save for {os.path.basename(mediafile.file)}.\n\n{output}",
                                QMessageBox.Ok)
        return ok

    def write_tags_quietly(self, mediafile, restore=None, *, recovering=False):
        '''Write the tags as write_tags does, without a message box on failure. Returns (ok, mkvpropedit output).'''
        if mediafile.read_error is not None:
            message = f"Original tags could not be read. Reopen the file before saving. {mediafile.read_error}"
            log.error("%s not saved: %s", mediafile.file, message)
            return False, message
        log.info("Saving tags to %s", mediafile.file)
        try:
            xml = mediafile.GenerateXML(for_save=True) if restore is None else None
            if mediafile.version is None or file_version(mediafile.file) != mediafile.version:
                return False, 'File changed on disk. Reopen it before saving.'
            store = Backups(app_settings().fileName(), mediafile.file, backup_limit())
            uid, old_title = segment_info(tool_path('mkvmerge'), mediafile.file)
            title = old_title
            if restore is not None:
                record = store.read(restore, mediafile.version, uid, full=True)
                content, title = record['xml'], record['title']
                root = backup_xml(content)
                xml = ET.tostring(root, encoding='utf8')
            elif 'title' in mediafile.changed_fields():
                title = xml_safe(str(mediafile.metadata['tags']['title'])) or None

            images, originals, backup_fields = {}, {}, {}
            changed = record if restore is not None else mediafile.changed_fields()
            for role in ROLES:
                if role in changed:
                    previous = originals[role] = mediafile.disk_cover(role)
                    images[role] = (Cover.from_record(record[role], role) if restore is not None
                                    else mediafile.metadata['tags'][role])
                    backup_fields[role] = previous.record() if previous else None
            container_edits = {}
            for key in container_tools.FIELDS:
                if key in changed:
                    backup_fields[key] = container_tools.read(mediafile.file, key, tool_path)
                    container_edits[key] = record[key] if restore is not None else mediafile.metadata['tags'][key]
            expected = ET.fromstring(xml)
            fd, path = tempfile.mkstemp(suffix='.xml')
            try:
                with os.fdopen(fd, 'wb') as stream:
                    stream.write(xml)
                global_tags = ['--tags', 'global:' + (path if expected.find('Tag') is not None else '')]
                args = []
                if title != old_title:
                    args.extend(['--edit', 'info'])
                    args.extend(['--delete', 'title'] if title is None else ['--set', f'title={title}'])
                with tempfile.TemporaryDirectory() as folder:
                    for role, desired in images.items():
                        args.extend(attachment_args(folder, originals[role], desired, role))
                    for key, value in container_edits.items():
                        args.extend(container_tools.save_args(key, backup_fields[key], value, folder))
                    if not container_edits or not args or tag_values(expected) != tag_values(mediafile.source_xml):
                        args = global_tags + args
                    if not recovering:
                        backup = store.create(mediafile.version, uid, old_title,
                                              ET.tostring(mediafile.source_xml, encoding='unicode'), backup_fields)
                    if file_version(mediafile.file) != mediafile.version:
                        return False, 'File changed on disk. Reopen it before saving.'
                    ok, output = self.run_mkvpropedit(mediafile, args)
                    written = file_version(mediafile.file)
            finally:
                os.remove(path)

            if not ok and written == mediafile.version:
                return False, output
            if not written or written[:2] != mediafile.version[:2]:
                return False, 'File replaced during save. Reopen it before continuing.'
            actual = MediaFile(mediafile.file)
            if actual.read_error:
                return False, f"Could not verify saved tags: {actual.read_error}"
            current_uid, current_title = segment_info(tool_path('mkvmerge'), mediafile.file)
            if current_uid != uid:
                return False, 'Segment identity changed during save. Reopen the file.'
            failure = ''
            if not ok:
                failure = output or 'mkvpropedit failed.'
            elif tag_values(actual.source_xml) != tag_values(expected):
                failure = 'Saved tags differ from the requested tags.'
            elif current_title != title:
                failure = 'Could not verify the segment identity or title.'
            elif any(actual.disk_cover(role) != desired for role, desired in images.items()):
                failure = 'Could not verify the saved artwork.'
            if not failure:
                for key, value in container_edits.items():
                    try:
                        result = container_tools.read(mediafile.file, key, tool_path)
                        if not container_tools.verified(key, value, result):
                            failure = f'Could not verify saved {key}.'
                    except (OSError, ValueError) as error:
                        failure = f'Could not verify saved {key}. {error}'
            if actual.version != written or written != file_version(mediafile.file):
                return False, "File changed during verification. Reopen it before saving."
            if failure:
                # Use the freshly read object so recovery never discards pending edits or undo history.
                if recovering or not uid or written == mediafile.version or current_title not in (old_title, title):
                    return False, failure + ' Check the file before continuing.'
                restored, detail = self.write_tags_quietly(actual, backup, recovering=True)
                if not restored:
                    return False, f'{failure} Automatic recovery failed: {detail} Backup: {backup}'
                mediafile.version = actual.version
                return False, failure + ' Restored the previous metadata. Edits are still pending.'
        except (OSError, ValueError, ET.LxmlError) as err:
            log.error("Save failed for %s: %s", mediafile.file, err)
            return False, str(err)

        if restore is not None:
            vars(mediafile).update(vars(actual))
            return True, output
        mediafile.version = actual.version
        mediafile.source_xml = actual.source_xml
        mediafile.source_fields = actual.source_fields
        mediafile.tag_templates = actual.tag_templates
        mediafile.extra_tags = actual.extra_tags
        mediafile.protected_names = actual.protected_names
        mediafile.snapshot()
        return True, output

    def revert_files(self):
        files = [file for file in self.selected_media_files() if file.changes]
        if not files:
            return
        if QMessageBox.question(self, 'Revert Changes', f'Discard unsaved edits to {len(files)} selected file(s)?',
                                QMessageBox.Yes | QMessageBox.Cancel, QMessageBox.Cancel) != QMessageBox.Yes:
            return
        for file in files:
            file.revert()
            self.media_file_changed(file)
        current = self.current_media_file()
        if current in files:
            self.update_metadata_display(current.metadata)

    def save_file(self):
        """Save the selected files (File > Save)."""
        return self.save_files([file for file in self.selected_media_files() if file.changes])

    def save_all_files(self):
        """Save every file with unsaved changes (File > Save All)."""
        files = [file for file in self.model.mediafiles if file.changes]
        if not files:
            self.statusbar.showMessage('No unsaved changes.', 5000)
            return 0
        return self.save_files(files)

    def manage_backups(self):
        file = self.current_media_file()
        if not file:
            self.statusbar.showMessage('Select a file to manage backups.', 5000)
            return
        try:
            if file.read_error or file_version(file.file) != file.version:
                raise ValueError('Reopen the file before comparing backups.')
            uid, title = segment_info(tool_path('mkvmerge'), file.file)
            store = Backups(app_settings().fileName(), file.file)
            dialog = desktop_tools.BackupsDialog(self, file, store, uid, title, backup_xml)
        except (OSError, ValueError) as error:
            QMessageBox.warning(self, 'Cannot open backups', str(error))
            return
        if dialog.exec_() == QDialog.Accepted and dialog.path and not file.changes:
            self.confirm_restore(file, dialog.path)
        dialog.deleteLater()

    def restore_backup(self):
        file = self.current_media_file()
        if file is None:
            self.statusbar.showMessage('Select a file to restore.', 5000)
            return
        if file.changes:
            QMessageBox.warning(self, 'Unsaved edits', 'Save or revert pending edits before restoring a backup.')
            return
        entries = Backups(app_settings().fileName(), file.file).entries()
        if not entries:
            QMessageBox.information(self, 'Restore backup', 'No backups found for this file.')
            return
        labels = [entry.stem for entry in entries]
        choice, accepted = QtWidgets.QInputDialog.getItem(
            self, 'Restore metadata backup', file.metadata['file_name'], labels, 0, False)
        if not accepted:
            return
        self.confirm_restore(file, entries[labels.index(choice)])

    def confirm_restore(self, file, path):
        if QMessageBox.question(self, 'Restore backup',
                                f"Restore tags, segment title and any backed-up tracks, chapters and artwork in {file.file} from {path.stem}?",
                                QMessageBox.Yes | QMessageBox.Cancel, QMessageBox.Cancel) == QMessageBox.Yes:
            if self.save_files([file], restore=path):
                self.update_metadata_display(file.metadata)

    def save_files(self, files, restore=None):
        """Run disk operations serially off the GUI thread. Only publish verified results."""
        if not files:
            return 0
        if self.is_looking_up():
            self.statusbar.showMessage('Finish the lookup before saving.', 5000)
            return 0
        self.journal.flush()
        jobs = [copy.copy(file) for file in files]
        for job in jobs:
            job.metadata = copy.deepcopy(job.metadata)

        def operation(job):
            return self.write_tags_quietly(job, restore)

        batch = SaveBatch(jobs, operation)
        progress = SaveProgress(self, batch, 'Restoring metadata' if restore else 'Saving metadata')
        results = progress.run()
        failed = []
        for file, job, (ok, output) in zip(files, jobs, results):
            if ok:
                vars(file).update(vars(job))
                self.media_file_changed(file)
            else:
                # Only a verified rollback advances a failed job's disk version.
                if getattr(job, 'version', None) != getattr(file, 'version', None):
                    file.version = job.version
                    if file in self.model.mediafiles:
                        self.media_file_changed(file)
                failed.append((file, output))
        self.journal.flush()
        saved = len(results) - len(failed)
        message = f'Saved {saved} of {len(files)} file(s).'
        if len(results) < len(files):
            message += ' Stopped before the remaining files.'
        self.statusbar.showMessage(message, 10000)
        if failed:
            details = '\n\n'.join(f'{file.file}:\n{output}' for file, output in failed)
            if len(files) == 1:
                QMessageBox.warning(self, 'Save or verification failed', details)
            else:
                box = QMessageBox(QMessageBox.Warning, 'Save failed',
                                  f'{len(failed)} of {len(files)} file(s) failed to save or verify. Their changes are kept.',
                                  QMessageBox.Ok, self)
                box.setDetailedText(details)
                box.exec_()
        return saved

    #
    # Close the currently selected file
    #
    def close_file(self):
        to_close = self.selected_media_files()
        if not to_close or not self.confirm_close(to_close):
            return
        # Clears the current file too, so nothing is left pointing at a row about to go.
        self.media_file_view.selectionModel().clear()
        for file in to_close:
            self.journal.forget(file)
            self.model.mediafiles.remove(file)
        self.model.layoutChanged.emit()
        self.clear_metadata_display()

    #
    # Opening files. The folder search, the Matroska check and reading the tags run in a Worker, so a big folder
    # doesn't freeze the window; each file is listed as soon as its tags are read.
    #
    def is_loading(self):
        return self.load_cancel is not None

    def rename_files(self):
        files = self.selected_media_files()
        if not files or self.is_loading() or self.is_looking_up():
            self.statusbar.showMessage('Finish loading and select files to rename.', 5000)
            return
        dialog = file_tools.Rename(self, files, app_settings())
        if dialog.exec_() == QDialog.Accepted:
            completed = 0
            for file, path in dialog.plan:
                try:
                    file_tools.rename(file, path, app_settings().fileName(), file_version)
                except (OSError, ValueError) as error:
                    QMessageBox.warning(self, 'Rename stopped', f'{file.file}\n{error}')
                    break
                finally:
                    self.media_file_changed(file)
                completed += 1
            current = self.current_media_file()
            if current:
                self.update_metadata_display(current.metadata)
            self.statusbar.showMessage(f'Renamed {completed} of {len(dialog.plan)} files.', 8000)
        dialog.deleteLater()

    def populate_folders(self):
        menu = self.recent_folders
        menu.clear()
        folders = app_settings().value('library/folders', [], type=list)
        if not folders:
            menu.addAction('No recent folders').setEnabled(False)
            return
        for folder in folders:
            item = menu.addAction(folder.replace('&', '&&'))
            item.triggered.connect(lambda checked, path=folder: self.open_files([path]))
        menu.addSeparator()
        menu.addAction('Clear Recent Folders', lambda: app_settings().remove('library/folders'))

    def reopen_library(self):
        paths = file_tools.previous_files(app_settings(), {f.file for f in self.model.mediafiles})
        if paths:
            self.open_files(paths)
        else:
            self.statusbar.showMessage('No previous files to reopen.', 5000)

    def open_files(self, files):
        """
        Open files and folders in the background. Asked for while a load is running (from the Open dialog, say), they
        jump ahead of the files it has still to read. With nothing to open (no paths, or only blank ones, as a desktop
        launcher can pass) no load is started at all.
        """
        files = [path for path in (files or []) if path and path.strip()]
        if not files:
            return
        if self.is_loading():
            log.info("Opening %d more path(s) ahead of the files still loading", len(files))
            self.urgent_opens.put(files)
            return
        self.start_load(files)

    def start_load(self, files):
        log.debug("Starting background load of %d path(s)", len(files))
        self.load_cancel = threading.Event()
        self.urgent_opens = queue.Queue()
        self.load_worker = worker = Worker(load_media_files, files, progress_callback=True,
                                           cancelled=self.load_cancel.is_set, urgent=self.urgent_opens)
        worker.signals.progress.connect(self.load_progress)
        worker.signals.result.connect(self.load_result)
        worker.signals.error.connect(self.load_failed)
        worker.signals.finished.connect(self.load_finished)
        # Busy until the search is done and the number of files is known.
        self.load_progress_bar.setRange(0, 0)
        self.load_progress_bar.show()
        self.load_cancel_button.setEnabled(True)
        self.load_cancel_button.show()
        self.statusbar.showMessage('Looking for Matroska files...')
        self.load_pool.start(worker)

    def load_progress(self, progress):
        if progress[0] == 'searching':
            done, paths = progress[1:]
            if paths > 1:
                self.load_progress_bar.setRange(0, paths)
                self.load_progress_bar.setValue(done)
                self.statusbar.showMessage(f'Looking for Matroska files in {paths} folders and files...')
        elif progress[0] == 'found':
            total = progress[1]
            self.load_progress_bar.setRange(0, max(total, 1))
            self.load_progress_bar.setValue(0)
            self.statusbar.showMessage(f'Opening {total} file(s)...')
        elif progress[0] == 'examining':
            self.show_examining(progress[1])
        elif progress[0] in ('loaded', 'batch'):
            items, count, total = progress[1:]
            self.model.extend(items if progress[0] == 'batch' else [items])
            # The total grows when files opened during the load jump ahead.
            self.load_progress_bar.setRange(0, max(total, count, 1))
            self.load_progress_bar.setValue(count)
            # Show the first file straight away, so it can be worked on while the rest load.
            self.open_complete()

    def show_examining(self, path):
        """Show 'Examining <file name>' (no folder) in the status bar, shortened in the middle if it doesn't fit."""
        self.examining_text = f'Examining {os.path.basename(path)}'
        metrics = self.load_file_label.fontMetrics()
        self.load_file_label.setText(metrics.elidedText(self.examining_text, Qt.ElideMiddle,
                                                        self.load_file_label.maximumWidth()))
        self.load_file_label.setToolTip(path)
        self.load_file_label.show()

    def load_result(self, result):
        loaded, total, cancelled = result
        if cancelled:
            self.statusbar.showMessage(f'Cancelled, opened {loaded} of {total} file(s).', 10000)
        elif total:
            self.statusbar.showMessage(f'Opened {loaded} file(s).', 5000)
        else:
            self.statusbar.showMessage('No Matroska files found.', 5000)

    def load_failed(self, error):
        # The Worker has already logged it with the traceback.
        exctype, value, trace = error
        self.statusbar.showMessage(f'Opening files failed: {value}', 10000)

    def load_finished(self):
        log.debug("Background load finished")
        # `finished` is sent from the end of the Worker's run(), so its thread may not have let go of the Worker yet.
        # Wait for that (a moment at most: the load pool runs nothing else) before dropping our reference, so the
        # last one goes here and the Worker's signals object is deleted on this, the thread it belongs to. Deleting
        # it on the worker thread can crash the app.
        self.load_pool.waitForDone()
        cancelled = self.load_cancel.is_set()
        # Paths opened just as the load was finishing, too late for it to pick them up.
        late = []
        while self.urgent_opens is not None and not self.urgent_opens.empty():
            late.extend(self.urgent_opens.get_nowait())
        self.load_cancel = None
        self.load_worker = None
        self.urgent_opens = None
        self.examining_text = ''
        self.load_file_label.clear()
        self.load_file_label.setToolTip('')
        self.load_file_label.hide()
        self.load_progress_bar.hide()
        self.load_cancel_button.hide()
        if late and not cancelled:
            self.start_load(late)

    def cancel_load(self):
        """
        Stop the running load after the file it is on, files opened during it included. Returns True if one was
        running.
        """
        if not self.is_loading():
            return False
        self.load_cancel.set()
        self.load_cancel_button.setEnabled(False)
        self.statusbar.showMessage('Cancelling...')
        return True

    def open_complete(self):
        """Select the last file in the list, unless something is already selected."""
        indexes = self.media_file_view.selectedIndexes()
        if indexes or self.current_media_file() is not None:
            # Something selected or shown. leave it be.
            return
        file_count = self.model.rowCount(QModelIndex())
        if not file_count:
            return
        index = self.model.index(file_count - 1, 0)
        self.media_file_view.selectionModel().setCurrentIndex(index, QItemSelectionModel.SelectCurrent)

    def files_dialog(self):
        files, _ = QFileDialog.getOpenFileNames(self, 'Open Media files', self.current_path, 'Media Files (*.mkv *.mka)')
        if not files:
            return
        self.current_path = os.path.dirname(os.path.abspath(files[0]))
        set_setting('paths/last_open_dir', self.current_path)
        self.open_files(files)

    def folder_dialog(self):
        """
        Open the Matroska files in a folder, such as a season of a TV show. The folder goes to open_files like one given
        on the command line, so it is searched in the background the same way. The dialog next starts in the folder
        just opened, or, when it is inside a TV library (see in_tv_library), in the folder above it, where the show's
        other seasons are.
        """
        folder = QFileDialog.getExistingDirectory(self, 'Open Folder', self.current_path)
        if not folder:
            return
        folder = os.path.abspath(folder)
        self.current_path = (os.path.dirname(folder) or folder) if in_tv_library(folder) else folder
        set_setting('paths/last_open_dir', self.current_path)
        self.open_files([folder])

if __name__ == '__main__':
    parser = argparse.ArgumentParser(description='Tag Media files with metadata from the Internet.')
    parser.add_argument('--log', type=str.upper, dest='loglevel', choices=LOG_LEVELS, default=None,
                        help='log level for this run, overriding logging/level in the settings')
    parser.add_argument('--version', action='version', version='tagmkv ' + desktop_tools.VERSION)
    parser.add_argument('--check-install', action='store_true', help='check Qt, resources and Linux MKVToolNix programs, then exit')
    parser.add_argument('files', nargs=argparse.REMAINDER)
    args = parser.parse_args()
    setup_console_logging(args.loglevel or get_setting('logging/level'))
    app = QApplication(sys.argv)
    app.setDesktopFileName(desktop_tools.APP_ID)
    app.setApplicationVersion(desktop_tools.VERSION)
    app.setWindowIcon(QtGui.QIcon(desktop_tools.ICON))
    if args.check_install:
        if app.windowIcon().pixmap(48).isNull():
            raise SystemExit('Missing application icon')
        window = QtWidgets.QMainWindow()
        Ui_MainWindow().setupUi(window)
        for ui in ('tmdb_lookup_results.ui', 'tv_lookup_results.ui'):
            uic.loadUiType(os.path.join(APP_DIR, 'ui', ui))
        validate_tag_xml(ET.fromstring(b'<Tags><Tag><Targets/><Simple><Name>TITLE</Name><String>Test</String></Simple></Tag></Tags>'))
        if sys.platform.startswith('linux'):
            for tool in SettingsDialog.TOOLS:
                run_tool([tool_path(tool), '--version'], check=True, timeout=15)
        sys.exit(0)
    win = MainWindow(log_level=args.loglevel)
    win.show()
    recovered = win.journal.recover(MediaFile, file_version, CREW_TAGS)
    paths = [path for path in args.files if os.path.abspath(path) not in recovered]
    if paths:
        win.open_files(paths)
    elif not args.files and app_settings().value('library/restore', False, type=bool):
        win.reopen_library()

    sys.exit(app.exec())

