<img src="packaging/tagmkv.svg" width="96" alt="tagmkv icon">

# tagmkv
Edit global Matroska metadata and artwork for movies and TV episodes.

# Requirements
- python3
- [mkvtoolnix](https://mkvtoolnix.download/) (`mkvextract`, `mkvpropedit` and `mkvmerge` on your PATH or set in Preferences)
- The Python packages listed in [requirements.txt](requirements.txt) (PyQt5, tmdbv3api, lxml, requests)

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
    mkvmerge=mkvmerge

    [paths]
    last_open_dir=/media/videos ; where the Open dialogs start, remembered automatically

    [tmdb]
    api_key=...                 ; overridden by the TMDB_API_KEY environment variable

    [backups]
    keep=10

    [logging]
    level=INFO                  ; DEBUG, INFO, WARNING, ERROR or CRITICAL

The window size and position, and whether the log window is open, are remembered there too.

## Desktop controls

Use **View > Editing toolbar** to show or hide the toolbar. Its position and visibility
are saved with the window. The editor uses the desktop palette, labels controls for
screen readers and marks unsaved files in bold.

**Help > About tagmkv** shows the packaged version, license and project link. Source checkouts
show “Development build”. Run `tagmkv --version` to print the numeric version.
**Help > Check for Updates** looks up the latest published GitHub release. Automatic checks
are off by default. Enable weekly startup checks in **Edit > Preferences** to get a prompt
when a newer version is available. Opening its release page is optional. No downloads or
installations run automatically.

Use **Edit > Keyboard Shortcuts** to record a key combination, clear an assignment or restore
defaults. Conflicting shortcuts are rejected. Accepted changes are saved in `tagmkv.ini`.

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

## Search, credits and metadata exchange

Use **View > Search Library** (Ctrl+F) to combine a title, filename or show search with genre,
release year, media type and metadata findings. The year falls back to the filename when a release
date is missing. Choose **Select listed files** to use those results for another action.

Choose **Edit > Edit Cast** or **Edit > Edit Crew**, or double-click a credit. Add, remove, reorder
and edit rows before choosing **Apply**. A cast row needs an actor. A crew row needs a name and job.
Known jobs become Matroska tags and unofficial jobs use an underscore prefix. Each applied list
is one undo step on the current file.

**File > Export Metadata** exports the current file including pending edits. Choose Matroska global
tag XML, a JSON object, or a CSV header and one data row. JSON and CSV contain editable fields.
CSV stores genres, credits and custom tags as JSON values, and prefixes formula-like text with
an apostrophe. **File > Import Metadata** shows a field comparison before applying any edits.
Import matches the current file type. Switch to TV Show before importing episode data.
Custom tags merge by name, while selected credit and genre lists replace their corresponding lists.
XML import reads supported fields only. These formats exclude artwork and are not backups.

## Reviewing and reusing edits

**View > Pending Changes** (Ctrl+Shift+D) compares each edited field across all open files
with its value when opened or last saved. Select a cell to read the full value. Artwork
entries include the filename, byte count and a short SHA-256 fingerprint.

Select destination files, then choose **Edit > Copy Metadata and Templates**. Choose any open
file as the source and check the nonempty fields to copy. You can also save checked values as
a named template in `tagmkv.ini`, reuse a template after restarting, or delete it.
By default, fields with pending edits are protected. Unreadable files are skipped.
Custom tags merge by name. Lists of genres and credits replace the destination lists.
TV-only fields require TV destinations. Templates exclude artwork and translations.
Apply stages one undoable change per affected file. Save writes those changes to disk.

**Edit > Translations** edits movie and episode titles and descriptions in multiple languages.
Choose a language, edit one or both fields and switch languages to continue. Clear a value
to remove that translation. OK stages the edits together. Primary fields stay in the main
editor. Repeated or nested language tags are protected. New translations carry both
ISO 639-2/B and IETF codes and are marked non-default.

## Tracks and chapters

Choose **Edit > Track Metadata** for the current file to change video, audio and subtitle
track names, languages (for example `en`, `fr-CA` or `und`) and default flags. Track UIDs
identify the streams. Check the other defaults when changing which track should play.

**Edit > Chapters** lets you add or remove chapters and edit their first title, start
and optional end. Enter times as `HH:MM:SS` with up to nine decimal places. New chapters
append to the selected edition. Editing preserves nested chapters and alternate titles.
Removing a parent removes its children after confirmation.

#### Video preview

In **Edit > Chapters**, turn on **Video preview** to watch the current file.
Play, pause or mute the video. Click or drag on the timeline to pause and seek,
or use the 5-second and 0.1-second buttons for finer adjustments. Ticks above
the timeline show chapter starts. Select a chapter in the table to highlight
its tick, then use **Go to start** or **Go to end** to check a boundary.

- **Set start here** and **Set end here** use the playhead position. Moving
  a shared boundary also moves the matching end or start of its neighbor.
- **Add chapter here** inserts a marker in time order in the selected edition.
  Inside a chapter with an explicit end, it splits the chapter and keeps the old
  end on the new chapter. Enter a title in the table.
- Use the table for editions with nested chapters. The preview controls edit flat chapters.
  Choose **Apply** to stage changes, **Save** to write them or **Cancel**
  to discard changes made in the dialog.

Playback uses Qt Multimedia and the codecs installed on your system. Seeking
uses millisecond timestamps. Actual frame accuracy depends on the codec and
playback backend. If preview is unavailable you can still edit chapters manually.
For Linux source installs, install the Qt Multimedia playback dependencies with
`sudo apt install gstreamer1.0-plugins-base gstreamer1.0-plugins-good gstreamer1.0-libav libpulse0 libpulse-mainloop-glib0`.
The Debian package declares these dependencies.

#### Auto Chapters

Choose **Auto Chapters** to divide the main video into evenly spaced chapters.
Set a target length in whole minutes (default 5). The preview rounds the chapter
count to the nearest whole number, with a minimum of one, and shows the resulting
average length. For example, a 47-minute episode gets nine chapters of about 5 minutes
13 seconds each, with no short final chapter.

The editor uses the first enabled default video track, or the first enabled video
track if none is marked as default. When the track has no usable duration tag,
the preview labels the container duration as an estimate. It may include longer
audio or subtitles. Generation requires a video track and allows up to 1,000 chapters.

**Replace all chapters** replaces every edition in the editor, including unsaved
chapter edits. Cancel the preview to keep them. You can edit the generated titles
and times before **Apply**, then use **Save** to write the changes to the file.

**Import XML** replaces the chapter list in the dialog. Use Matroska Chapters XML
without a DTD, up to 16 MiB. **Export XML** writes the current list to an XML file.
Accepting either editor stages changes for Undo, Redo and Save. Save backs up the
affected metadata and verifies the result by reading the file again.

## Working with a library

**File > Recent Folders** remembers up to 12 folders and includes a clear option.
**File > Reopen Previous Library** opens the files listed at the last clean exit,
skipping paths already open. Folder and file paths are stored in `tagmkv.ini`.
Enable **Reopen the previous library at startup** in **Edit > Preferences** for
automatic reopening. Explicit command-line paths take precedence.

**File > Rename Selected Files** previews changes using separate movie and episode
templates. Try `{title} ({year})` or `{show} - S{season:02}E{episode:02} - {title}`.
Use `{original}` for the current filename without its extension. Accepted templates
are saved. Resolve unsaved edits, missing fields and name conflicts before proceeding.

Renames take effect immediately and cannot be undone with Undo. Files stay in the
same directory and keep their extension. Matching backups follow the file. On POSIX
systems the filesystem must support hard links. If a rename fails, the batch stops
and previously completed renames remain in place.

**View > Series Overview** groups open episodes by show name and season, including specials.
It lists duplicate paths and gaps from episode 1 through the highest open episode in each
season. It cannot infer missing finales, entirely absent seasons or episodes outside that range.

**View > Metadata Quality Dashboard** shows each file’s completeness and the filtered average.
A movie gets equal credit for title, description, genres and a valid release date. TV episodes
also need show, season and episode. Unreadable files score zero. These scores include values
inferred from filenames. Duplicate episodes and ID conflicts are separate findings.
The dashboard includes pending edits and suggests fixes for missing fields, invalid dates,
unreadable tags and conflicting metadata.
Double-click a row to visit the file, or filter by a finding and click **Select listed files**
to work on the matching files together. These checks are advisory.

**Edit > Edit Selected Files** (Ctrl+Shift+E) changes only the fields you check. Use `|` between
genres and YYYY-MM-DD for release dates. Clearing a value asks for confirmation. A selection made
entirely of TV episodes also offers show, show summary and season. Each file gets one undo step.
Choose **Fill empty fields only** to preserve populated fields, including season zero.
**Add genres to existing lists** keeps existing genres and ignores case when checking for duplicates.
With both options selected, only empty genre lists receive additions.

When opening 64 or more files, the first result appears immediately. Subsequent results reach the
list in groups of up to 32, with a 50 ms grouping window. File order stays the same.

**Edit > Custom Tags** edits additional text tags on the current movie or episode. Use unique
names such as `IMDB` or `REVIEWER`. Repeated names, translations, binary data, nested tags and fields
handled by the main editor are protected. Changes stay pending until Save.

**Edit > Artwork** previews, adds, replaces or removes images on the current file.
Switch slots to stage a primary cover, two alternate posters (poster2 and poster3), a background
(backdrop) and a thumbnail (small_cover). Each slot uses its own attachment filename and extension.
Choose a JPEG or PNG up to 16 MiB and 24 megapixels. The editor recognizes cover.jpg, cover.jpeg,
cover.png and the equivalent poster names. It refuses ambiguous files with multiple primary covers.
Other attachments are left alone. The preview reports original pixel dimensions and file size.
Choose **Crop image** and drag over the area to keep. Cropping re-encodes the selected image.
With multiple files selected, check **Also assign the displayed image** and confirm to replace
that slot across the selection. Other slots on the destinations stay unchanged. Apply stages
the edits with per-file undo. Save writes and verifies them.

Filename parsing recognizes episodes such as `Show.S2E103.Pilot`, `Show.2x103.Pilot` and
`Show - Season 2 Episode 103 - Pilot`. Common release suffixes such as `2160p.WEB-DL.x265`
are removed from inferred titles. Bracketed numbers such as `Show.[S01E03].Pilot` also work.
Embedded metadata still takes precedence. Season matching skips multi-episode names such as
`S01E03E04` and `S01E03-04`. Individual TMDB searches rank exact names first, then filename year,
and show the release year and TMDB ID to distinguish remakes.

## TMDB artwork and season matching

Successful searches, details, season responses and poster listings are cached in memory for
15 minutes, with up to 128 entries each for the main lookup and the season/artwork tools.
Changing the API key separates the cached results. Failed requests are retried on the next lookup.

In **Edit > Artwork**, choose **TMDB posters**, search by movie or show name, select a title,
and pick a poster by language and dimensions. Preview the downloaded image, then choose **Use poster**
or try another. Apply and save just as for a local image. The API host is `api.themoviedb.org`.
The image host is `image.tmdb.org` and receives no API key.

Select files for one show and season, then choose **Edit > Match Selected Season**. Choose a TMDB
show once. The review lists matches by episode number, including season zero specials. Inspect each
row and uncheck unwanted episodes. Duplicate numbers, unavailable matches and unreadable files are
skipped. Pending edits and blank TMDB fields are protected. This updates the show name and summary,
episode title, description, air date and show ID. Use the individual lookup for episode credits.
**Apply selected** stages the edits. Use **Save** to write them.

## Reviewing TMDB results

**View > Compare with TMDB** requests fresh details for the selected files using
their linked TMDB IDs when available. Otherwise it searches by title or show name.
The review labels missing, different, local-only and pending values. A difference
alone does not establish which value is correct. All fields start unchecked.
Use **Select missing only** to fill gaps while keeping pending edits, then import
the selection and review it before saving.
After you choose a match, compare the current and proposed values side by side. Select a cell to read
its full contents. Check the fields you want and choose **Import selected**. Fields with pending manual
edits and empty replacements start unchecked. Other changed fields start checked. In a batch, **Skip file**
moves on and **Cancel** stops the lookup. Nothing is written to disk until you save.

## Edit history
Use **Edit > Undo** (Ctrl+Z) and **Edit > Redo** (Ctrl+Shift+Z or Ctrl+Y) on the current file.
Each open file keeps up to 100 edits. A TMDB import counts as one edit. Saving keeps that history,
so undoing a saved edit creates a pending change. Close or restore a file to clear its history.

## Saving and restoring backups
Saves run on a worker thread. The progress window blocks further edits during the batch.
**Stop after current file** lets the current write and verification finish. Remaining files stay unsaved.

Before each write, tagmkv automatically backs up the global tags and segment title. It uses
`mkvmerge -J` to read the segment identity and title. If the backup fails, the write is blocked.
**Edit > Preferences > Backups to keep per file** sets the retention count under
`[backups]` as `keep` in `tagmkv.ini`. The default is 10 per file. At least one is required
for recovery. Invalid values fall back to 10. Each new backup prunes older records for that
file under `backups/` beside `tagmkv.ini`. Changing the setting alone deletes nothing.
The JSON records contain the file path and metadata. When artwork changes, the backup also records
the previous image or its absence for each changed slot. Restoring a metadata-only backup leaves existing artwork alone.
Backups do not contain video or audio.

**File > Backup Manager** lists backups for the current file by UTC timestamp. Preview the
saved XML and segment title, review a comparison against disk, or inspect backed-up artwork.
Deleting an individual backup requires confirmation and is permanent. Restore is disabled
while edits are pending. The existing quick restore command remains available.

To roll back, select the file, choose **File > Restore Metadata Backup**, pick a UTC timestamp
and confirm. This writes directly to disk and backs up the current metadata first, so you can
also undo a restore. The file must be at its original path with the same file and segment identity.
Resolve unsaved edits first. After a failed verification, copy any pending edits you need and reopen
the file before restoring. A restore requires a readable MKV.

## Recovering interrupted sessions
tagmkv writes pending edits, including changed artwork, to local JSON drafts in `sessions/`
beside `tagmkv.ini`. Updates are grouped over 750 ms, so the most recent keystrokes may be lost
in a crash. Save, revert or discard edits to clear their drafts. File paths and metadata are
stored unencrypted. Drafts are separate from the backup retention setting.

After an unexpected exit, the next launch offers to recover each draft. **Yes** stages edits
for review without writing to the MKV. **Discard** deletes that draft. **Cancel** keeps it for
later. An active instance's drafts are skipped. If a file is missing or has changed on disk,
the app retains the draft and refuses to apply it. Recovery restores values in one undo step.

## Protecting edits
File > Revert Changes restores the selected files to their last verified save or their state when opened.
Closing files or quitting with unsaved changes offers Save, Discard and Cancel. If a save fails, the files
stay open. TMDB lookups update a file only after all details for it have been retrieved.

Ordinary edits preserve untouched global tags and their targets. A media type change rebuilds the layout.
Only a title edit changes the segment title. If a file has changed on disk since opening or saving,
tagmkv stops before writing. Copy any pending edits you need before reopening the file.

After writing, tagmkv checks the global tags, segment identity and title against the requested values.
MKVToolNix warnings are logged. If a write changes the file but fails or produces a mismatch,
tagmkv attempts one verified restore from the pre-save backup. This requires a readable file,
unchanged file identity, matching segment UID, an expected title and a stable post-write version.
If recovery succeeds, edits remain pending for retry. If it fails or is unsafe, inspect the file
before continuing. Revert Changes only affects in-memory edits.

## XML validation
Keep `matroskatags.dtd` alongside `tagmkv.py`. Before saving, tagmkv validates the generated global tags
offline against this local adaptation of the [MKVToolNix example DTD](https://raw.githubusercontent.com/nmaier/mkvtoolnix/master/examples/matroskatags.dtd).
It adds the missing Name, String and Binary declarations, binary format attributes and newer language fields.
The DTD checks XML structure. MKVToolNix still checks the values when applying the tags.

If tag extraction or parsing fails, tagmkv blocks saving that file to protect its existing tags.
Check the log, resolve the problem and reopen the file. Other files in a batch can still be saved.

This works for me and my layout, feel free to modify and send pull requests for enhancements/fixes.

## Tests
Tests run with Qt offscreen and TMDB stubbed. The artwork integration test uses FFmpeg and
MKVToolNix on a temporary MKV and skips if either is unavailable. CI installs both.

    pip install -r requirements-dev.txt
    pytest

## Desktop installers

The Debian package installs `/usr/bin/tagmkv` as a link to the application in
`/usr/lib/tagmkv/`. The launcher in `/usr/share/applications/` accepts multiple local files
and advertises Matroska and WebM. The AppStream catalog entry in `/usr/share/metainfo/`
and the scalable and raster hicolor icons share the ID `io.github.centove.tagmkv`.
Desktop menus and software centers may refresh their indexes at different times. Installing
the package does not submit it to a distribution repository.

The build renders `packaging/tagmkv.svg` into native Windows and macOS icons and Linux PNGs.

The **Build desktop packages** workflow runs on pull requests changing packaging, its workflow
or runtime requirements. For manual runs in GitHub Actions, provide a numeric version
such as `1.2.3`. It builds an unsigned Debian package, Windows setup executable and macOS disk image
on native runners, then uploads workflow artifacts. Pull requests and manual runs with
**Publish GitHub Release** unchecked stop there.

To publish from the web, open **Actions > Build desktop packages > Run workflow**,
select **main**, enter an unused version such as `0.9.2` without the `v` prefix and check
**Publish GitHub Release**. The placeholder `0.0.0` is for test builds only.
After desktop validation, installer builds and checksum verification succeed, the workflow
creates `v0.9.2` at the exact commit built. Manual publication refuses existing tags and
releases. If publication fails after tag creation, verify the tag and any draft release
before completing publication with the artifacts from that run.

Pushing a new three-part version tag such as `v1.2.3` triggers the native builds using that version.
After all three installers pass verification, the workflow creates a GitHub release with generated
notes, all three installers and `SHA256SUMS`. Download all four assets into one directory and
run `sha256sum --check SHA256SUMS` to verify the downloads. Download only
builds you trust. The Debian package uses system MKVToolNix and `libstdc++6`.
Run `tagmkv --check-install` after upgrading to check that all three tools start. Reopen
files that previously had tag read errors before saving. On Windows and macOS install MKVToolNix
separately and configure tool paths in Preferences if necessary.

For a local build, use Python 3.12 on the target OS. Install dpkg and mkvtoolnix on Debian, Inno Setup 6 on Windows,
or use the system hdiutil on macOS. Run from the root of the checkout.

    python -m pip install -r requirements.txt pyinstaller==6.22.3
    python packaging/build.py

Set `TAGMKV_VERSION` to override the local default `0.0.0`. Output goes in `dist/`.
The build runs `tagmkv --check-install` with Qt offscreen to verify the UI resources and DTD.
On Linux it also runs `mkvextract`, `mkvmerge` and `mkvpropedit` with `--version` using the host library path.
It repeats this check from the extracted Debian package or mounted macOS disk image.
On Windows, only GitHub Actions performs the silent install and checks the installed executable.
Genre lists are now cached in the user's tagmkv settings. Old pickle files are ignored.
