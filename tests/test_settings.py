"""
The settings in tagmkv.ini: their defaults, the mkvtoolnix paths the app runs, the remembered Open folder and window
size, and the Edit > Preferences dialog. Uses Qt's offscreen platform and stubs TMDB, so no display or network is
needed.
"""
import os
import stat
import subprocess

import pytest
from PyQt5.QtCore import QSettings
from PyQt5.QtWidgets import QApplication, QDialog

import tagmkv

GOOD_KEY = 'good-key'


@pytest.fixture
def app():
    return QApplication.instance() or QApplication([])


@pytest.fixture
def ini(isolated_settings):
    return isolated_settings / 'tagmkv' / 'tagmkv.ini'


@pytest.fixture
def program(tmp_path):
    """Make an executable file, to stand in for an mkvtoolnix program at a path that is not on PATH."""
    def make(name):
        path = tmp_path / 'bin' / name
        path.parent.mkdir(exist_ok=True)
        path.write_text('#!/bin/sh\n')
        path.chmod(path.stat().st_mode | stat.S_IXUSR)
        return str(path)
    return make


@pytest.fixture
def tmdb(monkeypatch):
    """TMDB stubbed to accept GOOD_KEY only. Workers are collected in `tmdb.workers`; `tmdb.run()` runs them."""
    class Stub:
        key = None

        def run(self):
            while self.workers:
                self.workers.pop(0).run()

    stub = Stub()
    stub.workers, stub.keys = [], []

    class TMDb:
        api_key = property(lambda self: stub.key, lambda self, key: setattr(stub, 'key', key))

    class Configuration:
        def info(self):
            stub.keys.append(stub.key)
            if stub.key != GOOD_KEY:
                raise tagmkv.TMDbException('Invalid API key: You must be granted a valid key.')
            return {'images': {}}

    class Genre:
        def tv_list(self):
            return []

        def movie_list(self):
            return []

    monkeypatch.setattr(tagmkv, 'TMDb', TMDb)
    monkeypatch.setattr(tagmkv, 'Configuration', Configuration)
    monkeypatch.setattr(tagmkv, 'Genre', Genre)
    monkeypatch.setattr(tagmkv.QThreadPool, 'start', lambda self, worker: stub.workers.append(worker))
    monkeypatch.setattr(tagmkv.MainWindow, 'load_genres', lambda self, name: [])
    monkeypatch.setattr(tagmkv.MainWindow, 'save_genres', lambda self, name, genres: None)
    return stub


@pytest.fixture
def window(app, tmdb):
    """A main window started with a working key, so no key dialog is shown."""
    tagmkv.save_api_key(GOOD_KEY)
    windows = []

    def make():
        win = tagmkv.MainWindow()
        tmdb.run()
        windows.append(win)
        return win
    yield make
    for win in windows:
        for file in win.model.mediafiles:
            file.changes = False  # Do not prompt during fixture cleanup.
        win.close()


@pytest.fixture
def settings_answer(monkeypatch):
    """
    Answer the settings dialog without showing it. Set `answer.edit` to a function that fills in the dialog, or leave
    it None to press Cancel.
    """
    class Answer:
        edit = None
        shown = 0

    answer = Answer()

    def exec_(self):
        answer.shown += 1
        if answer.edit is None:
            return QDialog.Rejected
        answer.edit(self)
        return QDialog.Accepted

    monkeypatch.setattr(tagmkv.SettingsDialog, 'exec_', exec_)
    return answer


# Reading and writing settings.

def test_defaults_when_nothing_is_saved():
    assert tagmkv.get_setting('tools/mkvextract') == 'mkvextract'
    assert tagmkv.get_setting('tools/mkvpropedit') == 'mkvpropedit'
    assert tagmkv.get_setting('tools/mkvmerge') == 'mkvmerge'
    assert tagmkv.get_setting('paths/last_open_dir') == ''


def test_saved_setting_is_read_back():
    tagmkv.set_setting('tools/mkvextract', ' /opt/mkvtoolnix/mkvextract ')
    assert tagmkv.get_setting('tools/mkvextract') == '/opt/mkvtoolnix/mkvextract'
    assert tagmkv.tool_path('mkvextract') == '/opt/mkvtoolnix/mkvextract'


def test_blank_setting_goes_back_to_the_default():
    tagmkv.set_setting('tools/mkvpropedit', '/opt/mkvpropedit')
    tagmkv.set_setting('tools/mkvpropedit', '   ')
    assert tagmkv.tool_path('mkvpropedit') == 'mkvpropedit'


def test_hand_edited_blank_value_uses_the_default(ini):
    ini.parent.mkdir(parents=True)
    ini.write_text('[tools]\nmkvextract=\n')
    assert tagmkv.tool_path('mkvextract') == 'mkvextract'


def test_unknown_setting_is_refused():
    with pytest.raises(KeyError):
        tagmkv.set_setting('tools/unknown', 'unknown')


def test_defaults_are_written_so_the_file_shows_them(ini):
    tagmkv.set_setting('tools/mkvextract', '/opt/mkvextract')
    tagmkv.write_default_settings()
    text = ini.read_text()
    assert 'mkvextract=/opt/mkvextract' in text  # A value already set is kept.
    assert 'mkvpropedit=mkvpropedit' in text
    assert '[paths]' in text and 'last_open_dir=' in text


def test_settings_share_the_file_with_the_api_key(ini):
    tagmkv.save_api_key('saved-key')
    tagmkv.set_setting('tools/mkvextract', '/opt/mkvextract')
    settings = QSettings(str(ini), QSettings.IniFormat)
    assert settings.value('tmdb/api_key') == 'saved-key'
    assert settings.value('tools/mkvextract') == '/opt/mkvextract'


def test_find_tool(program):
    path = program('mkvextract')
    assert tagmkv.find_tool(path) == path
    assert tagmkv.find_tool(path + '-missing') is None
    assert tagmkv.find_tool('sh')  # A bare name is looked up on PATH.
    assert tagmkv.find_tool('  ') is None


# The configured programs are the ones that run.

def test_mkvextract_path_is_used(mkvextract, monkeypatch):
    calls = []
    monkeypatch.setattr(tagmkv.subprocess, 'run', lambda cmd, **kwargs: calls.append(cmd))
    tagmkv.set_setting('tools/mkvextract', '/opt/mkvtoolnix/mkvextract')
    tagmkv.MediaFile('/media/videos/Blade Runner (1982).mkv')
    assert calls and calls[0][0] == '/opt/mkvtoolnix/mkvextract'


def test_mkvpropedit_path_is_used(window, mkvextract, monkeypatch):
    win = window()
    calls = []
    def run(cmd, **kwargs):
        calls.append(cmd)
        if cmd[0] == '/opt/mkvtoolnix/mkvpropedit':
            with open(cmd[cmd.index('--tags') + 1].removeprefix('global:'), 'rb') as stream:
                mkvextract.xml = stream.read()
            return subprocess.CompletedProcess(cmd, 0, '', '')
        return mkvextract(cmd, **kwargs)

    monkeypatch.setattr(tagmkv.subprocess, 'run', run)
    titles = iter([None, 'Blade Runner Final Cut'])
    monkeypatch.setattr(tagmkv, 'segment_info', lambda *args: ('test-uid', next(titles)))
    tagmkv.set_setting('tools/mkvpropedit', '/opt/mkvtoolnix/mkvpropedit')
    mediafile = tagmkv.MediaFile('/media/videos/Blade Runner (1982).mkv')
    mediafile.set_tag('TITLE', 'Blade Runner Final Cut')
    assert win.write_tags(mediafile)
    assert calls[-2][0] == '/opt/mkvtoolnix/mkvpropedit'
    assert '--tags' in calls[-2] and '--edit' in calls[-2]
    assert calls[-1][0] == 'mkvextract'


# Things the window remembers.

def test_open_dialog_starts_in_the_last_folder(window, tmp_path, monkeypatch):
    videos = tmp_path / 'videos'
    videos.mkdir()
    win = window()
    asked_in = []

    def get_open_file_names(parent, caption, directory, filter):
        asked_in.append(directory)
        return [str(videos / 'a.mkv'), str(videos / 'b.mkv')], filter
    monkeypatch.setattr(tagmkv.QFileDialog, 'getOpenFileNames', get_open_file_names)
    monkeypatch.setattr(win, 'open_files', lambda files: None)

    win.files_dialog()
    assert tagmkv.get_setting('paths/last_open_dir') == str(videos)
    # Next time tagmkv starts, the dialog opens there.
    win2 = window()
    win2.files_dialog()
    assert asked_in[-1] == str(videos)


def test_cancelled_open_keeps_the_last_folder(window, tmp_path, monkeypatch):
    tagmkv.set_setting('paths/last_open_dir', str(tmp_path))
    win = window()
    opened = []
    monkeypatch.setattr(tagmkv.QFileDialog, 'getOpenFileNames', lambda *args: ([], ''))
    monkeypatch.setattr(win, 'open_files', opened.append)
    win.files_dialog()
    assert opened == []
    assert tagmkv.get_setting('paths/last_open_dir') == str(tmp_path)


@pytest.fixture
def pick_folder(window, monkeypatch):
    """Open Folder with the dialog answering `folder`: what the dialog was started in, and what was opened."""
    def pick(folder):
        win = window()
        asked, opened = [], []

        def get_existing_directory(parent, caption, directory):
            asked.append(directory)
            return str(folder)
        monkeypatch.setattr(tagmkv.QFileDialog, 'getExistingDirectory', get_existing_directory)
        monkeypatch.setattr(win, 'open_files', opened.append)
        win.actionOpenFolder.trigger()
        return win, asked, opened
    return pick


def test_open_folder_opens_the_chosen_folder(pick_folder, tmp_path):
    """The folder goes to open_files whole, so the background loader searches it like a command line folder."""
    folder = tmp_path / 'Movies' / 'Alien (1979)'
    folder.mkdir(parents=True)
    tagmkv.set_setting('paths/last_open_dir', str(tmp_path))
    win, asked, opened = pick_folder(folder)
    assert asked == [str(tmp_path)]
    assert opened == [[str(folder)]]
    # Not a TV library, so next time it starts in the folder just opened.
    assert win.current_path == str(folder)
    assert tagmkv.get_setting('paths/last_open_dir') == str(folder)


def test_open_folder_in_a_tv_library_starts_next_at_the_show(pick_folder, tmp_path):
    season = tmp_path / 'TV Shows' / 'Firefly' / 'Season 01'
    season.mkdir(parents=True)
    win, asked, opened = pick_folder(season)
    assert opened == [[str(season)]]
    # Next time it starts in the show's folder, next to the other seasons.
    assert win.current_path == str(season.parent)
    assert tagmkv.get_setting('paths/last_open_dir') == str(season.parent)


@pytest.mark.parametrize('path, expected', [
    ('/media/TV Shows/Firefly/Season 01', True),
    ('/media/TV/Firefly/Season 01', True),
    ('/media/tv_series/Firefly', True),
    ('/media/TV.Show/Firefly', True),
    ('/media/Television/Firefly', True),
    ('/media/Movies/Alien (1979)', False),
    ('/media/TVs for sale/Firefly', False),
    ('/media/TV Shows', False),  # The library itself, not a show in it.
])
def test_in_tv_library(path, expected):
    assert tagmkv.in_tv_library(path) is expected


def test_cancelled_open_folder_does_nothing(window, tmp_path, monkeypatch):
    tagmkv.set_setting('paths/last_open_dir', str(tmp_path))
    win = window()
    opened = []
    monkeypatch.setattr(tagmkv.QFileDialog, 'getExistingDirectory', lambda *args: '')
    monkeypatch.setattr(win, 'open_files', opened.append)
    win.folder_dialog()
    assert opened == []
    assert tagmkv.get_setting('paths/last_open_dir') == str(tmp_path)


def test_file_menu_has_open_file_and_open_folder(window):
    win = window()
    actions = win.menuFile.actions()
    assert actions[:2] == [win.actionOpenFiles, win.actionOpenFolder]
    assert win.actionOpenFiles.text() == '&Open File...'
    assert win.actionOpenFolder.text() == 'Open &Folder...'
    assert win.actionOpenFiles.shortcut().toString() == 'Ctrl+O'
    assert win.actionOpenFolder.shortcut().toString() == 'Ctrl+Shift+O'
    shortcuts = [a.shortcut().toString() for menu in (win.menuFile, win.menuEdit, win.menuView)
                 for a in menu.actions() if not a.shortcut().isEmpty()]
    assert len(shortcuts) == len(set(shortcuts))


def test_missing_last_folder_falls_back_to_cwd(window, tmp_path):
    tagmkv.set_setting('paths/last_open_dir', str(tmp_path / 'unplugged-drive'))
    assert window().current_path == os.getcwd()


def test_window_size_is_remembered(window):
    win = window()
    win.resize(700, 500)
    win.close()
    assert window().size() == win.size()


# The settings dialog.

def test_dialog_shows_the_current_settings(app, program):
    path = program('mkvextract')
    tagmkv.set_setting('tools/mkvextract', path)
    tagmkv.save_api_key('saved-key')
    d = tagmkv.SettingsDialog()
    assert d.tool_edits['mkvextract'].text() == path
    assert d.tool_edits['mkvpropedit'].text() == 'mkvpropedit'
    assert d.tool_status['mkvextract'].text() == f'Found: {path}'
    assert d.key_edit.text() == 'saved-key' and d.key_edit.isEnabled()


def test_dialog_says_when_a_program_is_not_found(app, program, tmp_path):
    d = tagmkv.SettingsDialog()
    d.tool_edits['mkvpropedit'].setText(str(tmp_path / 'nowhere' / 'mkvpropedit'))
    assert d.tool_status['mkvpropedit'].text().startswith('Not found')
    path = program('mkvpropedit')
    d.tool_edits['mkvpropedit'].setText(path)
    assert d.tool_status['mkvpropedit'].text() == f'Found: {path}'


def test_dialog_key_is_locked_by_the_environment(app, monkeypatch):
    monkeypatch.setenv('TMDB_API_KEY', 'env-key')
    d = tagmkv.SettingsDialog()
    assert d.key_edit.text() == 'env-key'
    assert not d.key_edit.isEnabled()


def test_settings_menu_saves_tool_paths(window, settings_answer):
    win = window()
    assert win.actionPreferences in win.menuEdit.actions()

    def edit(d):
        d.tool_edits['mkvextract'].setText('/opt/mkvextract')
        d.tool_edits['mkvpropedit'].setText('')
    settings_answer.edit = edit
    win.actionPreferences.trigger()
    assert settings_answer.shown == 1
    assert tagmkv.tool_path('mkvextract') == '/opt/mkvextract'
    assert tagmkv.tool_path('mkvpropedit') == 'mkvpropedit'


def test_cancel_changes_nothing(window, settings_answer, tmdb):
    win = window()
    settings_answer.edit = None
    win.actionPreferences.trigger()
    assert tagmkv.tool_path('mkvextract') == 'mkvextract'
    assert tmdb.workers == []


def test_new_key_restarts_tmdb_and_is_saved_once_accepted(app, tmdb, settings_answer, monkeypatch):
    tagmkv.save_api_key('old-key')
    monkeypatch.setattr(tagmkv.ApiKeyDialog, 'exec_', lambda self: QDialog.Rejected)  # Cancel the re-ask.
    win = tagmkv.MainWindow()
    tmdb.run()  # old-key is refused.
    assert win.tmdb is None

    settings_answer.edit = lambda d: d.key_edit.setText(GOOD_KEY)
    win.actionPreferences.trigger()
    assert tagmkv.load_api_key() == 'old-key'  # Not saved until TMDB takes it.
    tmdb.run()
    assert tmdb.keys[-1] == GOOD_KEY
    assert win.tmdb is not None and win.media_file_metadata_lookup_btn.isEnabled()
    assert tagmkv.load_api_key() == GOOD_KEY
    win.close()


def test_unchanged_key_does_not_restart_tmdb(window, settings_answer, tmdb):
    win = window()
    settings_answer.edit = lambda d: None
    win.actionPreferences.trigger()
    assert tmdb.workers == []


def test_preferences_is_in_the_edit_menu(window):
    win = window()
    titles = [a.text() for a in win.menubar.actions()]
    assert titles.index('&File') < titles.index('&Edit') < titles.index('&View')
    assert win.actionPreferences in win.menuEdit.actions()
    assert not [a for a in win.menuFile.actions() if 'Settings' in a.text() or 'Preferences' in a.text()]
    assert win.actionPreferences.shortcut().toString() == 'Ctrl+,'


def test_menu_items_and_buttons_have_icons(window):
    """Qt's built-in icons stand in where there is no icon theme, as in the offscreen tests."""
    win = window()
    for item in (win.actionOpenFiles, win.actionOpenFolder, win.actionSaveFile, win.actionSaveAllFiles, win.actionCloseFile,
                 win.actionQuit, win.actionPreferences, win.media_file_metadata_lookup_btn,
                 win.media_file_remove_cast_member, win.media_file_delete_crew_member, win.media_file_reset_genre,
                 win.log_window.clear_button):
        assert not item.icon().isNull(), item.objectName() or item.text()


def test_standard_icon_prefers_the_theme_then_falls_back(app, monkeypatch):
    from types import SimpleNamespace
    from PyQt5.QtGui import QIcon
    from PyQt5.QtWidgets import QStyle

    class ThemeWithSaveOnly(QIcon):
        hasThemeIcon = staticmethod(lambda name: name == 'document-save')
        fromTheme = staticmethod(lambda name: f'theme:{name}')
    monkeypatch.setattr(tagmkv, 'QtGui', SimpleNamespace(QIcon=ThemeWithSaveOnly))
    assert tagmkv.standard_icon('document-save-all', 'document-save', QStyle.SP_DialogSaveButton) == \
        'theme:document-save'
    assert not tagmkv.standard_icon('list-add', QStyle.SP_TrashIcon).isNull()
    assert tagmkv.standard_icon('list-add').isNull()
