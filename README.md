# tagmkv
Tag a MKV file with global metadata
# Requirements
- python3
- [mkvtoolnix](https://mkvtoolnix.download/) (`mkvextract` and `mkvpropedit` must be on your PATH)
- The Python packages listed in [requirements.txt](requirements.txt) (PyQt5, tmdbv3api, lxml)

## Install
Install mkvtoolnix with your system package manager, for example `sudo apt install mkvtoolnix` on Debian/Ubuntu or `brew install mkvtoolnix` on macOS.

Then install the Python packages:

    pip install -r requirements.txt

##
Setup
1. Get an API key from tmdb

Register an account: https://www.themoviedb.org/account/signup

Check out the API documentation: https://developers.themoviedb.org/3/getting-started/introduction

The first time tagmkv starts without a key it asks for one, and saves it once TMDB accepts it
(in ~/.config/tagmkv/tagmkv.ini on Linux). You can change it later from File > Set TMDB API Key.
If the TMDB_API_KEY environment variable is set, it is used instead of the saved key.

## Settings
tagmkv keeps its settings in `tagmkv.ini` (`~/.config/tagmkv/tagmkv.ini` on Linux). Change them from
Edit > Preferences, or edit the file while tagmkv is not running. A blank value means the default.

    [tools]
    mkvextract=mkvextract      ; a name looked up on PATH, or the full path to the program
    mkvpropedit=mkvpropedit

    [paths]
    last_open_dir=/media/videos ; where the Open dialogs start, remembered automatically

    [tmdb]
    api_key=...                 ; overridden by the TMDB_API_KEY environment variable

    [logging]
    level=INFO                  ; DEBUG, INFO, WARNING, ERROR or CRITICAL

The window size and position, and whether the log window is open, are remembered there too.

## Logging
tagmkv logs what it does (files opened and saved, TMDB lookups, errors) to the console and to a log window you can
open from View > Log (F12). The log window has Copy and Clear buttons. How much is logged comes from the `[logging]`
level above, which you can also change in Edit > Preferences. To override it for one run, start tagmkv with `--log`:

    ./tagmkv.py --log debug

cd into the tagmkv directory and run tagmkv.py 
point it at some MKV files and you can set the metadata as presented in the UI. [CTRL+S] will save to the mkvfile.

Files and folders can be given on the command line, or opened from the File menu: File > Open File... (Ctrl+O) picks
one or more .mkv files, and File > Open Folder... (Ctrl+Shift+O) opens a whole folder, such as a season of a TV show,
and next starts in that folder. When the folder is inside a TV library, a folder above it named like `TV`,
`TV Shows`, `tv_series` or `Television`, it next starts in the show's folder instead, so the next season is one click
away. A folder is searched one level deep (subfolders are not entered)
and the Matroska files in it are opened; subtitles, images and other files there are skipped. Files are checked by
their contents, not their extension, so a file named .mkv that isn't Matroska is skipped with a warning.

Files are opened in the background, so the window stays usable while a big folder loads. Folders are searched and
tags read a few at a time, so a whole library (`./tagmkv.py /media/Movies/*/*`) opens quickly. Each file appears in
the list as soon as its tags are read. The status bar shows the file being examined and how far along it is, and its
Cancel button stops the load (files already opened stay open). Files opened from the Open dialog while a load is
running jump ahead of it.

    ./tagmkv.py "/media/Movies/P/The Poseidon Adventure (2005)" Other.Movie.2001.mkv

Several files can be worked on at once. Ctrl-click or Shift-click in the file list to select them: File > Save
(Ctrl+S) then saves only selected files with unsaved edits, and Lookup looks each one up on TMDB in turn, showing the file it is on and
asking you to pick a match when there is more than one. Skip in that dialog leaves a file as it is, Cancel (or the
Stop button beside Lookup) stops after the current file. File > Save All saves every file with unsaved changes.
Previous and Next beside Lookup (Alt+Left and Alt+Right, also in the View menu) walk back and forth through the
selected files, or through the whole list when one file or none is selected. Edits are kept in each file as you
make them, so moving to another file loses nothing; they are written when the file is saved.

## Protecting edits
File > Revert Changes restores the selected files to their last verified save or their state when opened.
Closing files or quitting with unsaved changes offers Save, Discard and Cancel. If a save fails, the files
stay open. TMDB lookups update a file only after all details for it have been retrieved.

Ordinary edits preserve untouched global tags and their targets. A media type change rebuilds the layout.
Only a title edit changes the segment title. If a file has changed on disk since opening or saving,
tagmkv stops before writing. Copy any pending edits you need before reopening the file.

After writing, tagmkv extracts the global tags again and checks them against the requested XML.
MKVToolNix warnings are logged. Failed verification leaves edits pending because the file may already
have been modified. Inspect the file before continuing. Revert Changes only affects in-memory edits.

## XML validation
Keep `matroskatags.dtd` alongside `tagmkv.py`. Before saving, tagmkv validates the generated global tags
offline against this local adaptation of the [MKVToolNix example DTD](https://raw.githubusercontent.com/nmaier/mkvtoolnix/master/examples/matroskatags.dtd).
It adds the missing Name, String and Binary declarations, binary format attributes and newer language fields.
The DTD checks XML structure. MKVToolNix still checks the values when applying the tags.

If tag extraction or parsing fails, tagmkv blocks saving that file to protect its existing tags.
Check the log, resolve the problem and reopen the file. Other files in a batch can still be saved.

This works for me and my layout, feel free to modify and send pull requests for enhancements/fixes.


## Tests
The tests cover filename parsing, the tags written to the file, and the settings. They need no display, no TMDB key and no
mkvtoolnix: mkvextract and TMDB are stubbed, and Qt runs offscreen.

    pip install -r requirements-dev.txt
    pytest
