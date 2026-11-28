# tagmkv
Tag a MKV file with global metadata
# Requirements
- python3
- [mkvtoolnix](https://mkvtoolnix.download/) (`mkvextract` and `mkvpropedit` must be on your PATH)
- The Python packages listed in [requirements.txt](requirements.txt) (PyQt5, tmdbv3api, lxml, xmltodict)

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

cd into the tagmkv directory and run tagmkv.py 
point it at some MKV files and you can set the metadata as presented in the UI. [CTRL+S] will save to the mkvfile.

This works for me and my layout, feel free to modify and send pull requests for enhancements/fixes.


## Tests
The tests cover filename parsing and the tags written to the file. They need no display, no TMDB key and no
mkvtoolnix: mkvextract and TMDB are stubbed, and Qt runs offscreen.

    pip install -r requirements-dev.txt
    pytest
