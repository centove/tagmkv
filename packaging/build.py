"""Build a native installer from a fresh PyInstaller bundle on the host OS."""
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile

import icons


ROOT = Path(__file__).resolve().parents[1]
OUTPUT = ROOT / 'dist'
APP_ID = 'io.github.centove.tagmkv'
VERSION = os.environ.get('TAGMKV_VERSION', '0.0.0')
if not re.fullmatch(r'\d+\.\d+\.\d+', VERSION):
    raise SystemExit('Set TAGMKV_VERSION to a three-part version like 1.2.3.')


def run(*args, **kwargs):
    subprocess.run(args, check=True, cwd=ROOT, **kwargs)


def debian(folder, bundle):
    arch = subprocess.check_output(['dpkg', '--print-architecture'], text=True).strip()
    package = folder / 'deb'
    shutil.copytree(bundle, package / 'usr/lib/tagmkv', symlinks=True)
    (package / 'usr/bin').mkdir(parents=True)
    (package / 'usr/bin/tagmkv').symlink_to('../lib/tagmkv/tagmkv')

    def install(source, destination):
        target = package / 'usr/share' / destination
        target.parent.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(source, target)

    for category, suffix in [('applications', '.desktop'), ('metainfo', '.metainfo.xml')]:
        name = APP_ID + suffix
        install(ROOT / 'packaging' / name, f'{category}/{name}')
    install(ROOT / 'packaging/tagmkv.svg', f'icons/hicolor/scalable/apps/{APP_ID}.svg')
    for size in (16, 24, 32, 48, 64, 128, 256, 512):
        install(folder / f'{size}.png', f'icons/hicolor/{size}x{size}/apps/{APP_ID}.png')
    install(ROOT / 'LICENSE', 'doc/tagmkv/copyright')
    (package / 'DEBIAN').mkdir()
    (package / 'DEBIAN/control').write_text(
        f'Package: tagmkv\nVersion: {VERSION}\nArchitecture: {arch}\nSection: video\nPriority: optional\n'
        'Maintainer: tagmkv contributors <centove@users.noreply.github.com>\n'
        'Depends: gstreamer1.0-plugins-base, gstreamer1.0-plugins-good, gstreamer1.0-libav, '
        'libgstreamer-plugins-base1.0-0, libpulse0, libpulse-mainloop-glib0, mkvtoolnix, libstdc++6, libgl1, libegl1, libxkbcommon-x11-0, libxcb-xinerama0, libxcb-cursor0, '
        'libfontconfig1, libdbus-1-3, libxcb-icccm4, libxcb-image0, libxcb-keysyms1, libxcb-render-util0\n'
        'Description: Desktop editor for Matroska metadata and cover artwork\n')
    # Package files must remain readable after dpkg installs them as root.
    for item in [package, *package.rglob('*')]:
        if not item.is_symlink():
            item.chmod(0o755 if item.is_dir() or item.stat().st_mode & 0o111 else 0o644)
    archive = OUTPUT / f'tagmkv_{VERSION}_{arch}.deb'
    run('dpkg-deb', '--root-owner-group', '-Zgzip', '--build', package, archive)
    run('dpkg-deb', '--extract', archive, folder / 'installed')
    if any((folder / 'installed').rglob('libstdc++.so*')):
        raise RuntimeError('Debian package must use the system libstdc++6')
    check(folder / 'installed/usr/bin/tagmkv')


def check(executable):
    run(executable, '--check-install', env=dict(os.environ, QT_QPA_PLATFORM='offscreen'), timeout=60)


def build(folder):
    icons.render(folder)
    (folder / 'VERSION').write_text(VERSION, encoding='ascii')
    native_icon = []
    if sys.platform == 'win32':
        native_icon = ['--icon', folder / 'tagmkv.ico']
    elif sys.platform == 'darwin':
        native_icon = ['--icon', folder / 'tagmkv.icns', '--osx-bundle-identifier', APP_ID]
    resources = [f'--add-data={ROOT}/{asset}' for asset in ('ui:ui', 'matroskatags.dtd:.', 'LICENSE:.')]
    resources.extend([f'--add-data={folder}/VERSION:.', f'--add-data={folder}/256.png:packaging'])
    run(sys.executable, '-m', 'PyInstaller', *native_icon, '--windowed', '--onedir', '--name=tagmkv',
        '--distpath', folder / 'dist', '--workpath', folder / 'work', '--specpath', folder,
        # Supported PyQt5 wheels provide PyQt5.sip instead of legacy top-level sip.
        '--exclude-module=sip', '--hidden-import=PyQt5.sip', '--log-level=WARN', *resources, str(ROOT / 'tagmkv.py'))
    bundle = folder / 'dist/tagmkv'
    executable = bundle / ('tagmkv.exe' if sys.platform == 'win32' else 'tagmkv')
    if sys.platform == 'darwin':
        executable = bundle.with_suffix('.app') / 'Contents/MacOS/tagmkv'
    if sys.platform == 'linux':
        # Use Debian's C++ runtime for Qt and MKVToolNix, even when a launcher
        # already included the PyInstaller directory in LD_LIBRARY_PATH.
        for library in bundle.rglob('libstdc++.so*'):
            library.unlink()
        # System GStreamer plugins need the matching GStreamer and GLib runtimes.
        # Keep Qt's own mediaservice plugins in their subdirectory.
        for pattern in ('libgst*-1.0.so*', 'libglib-2.0.so*', 'libgobject-2.0.so*',
                        'libgmodule-2.0.so*', 'libgio-2.0.so*', 'libpulse*.so*'):
            for library in (bundle / '_internal').glob(pattern):
                library.unlink()
    check(executable)
    OUTPUT.mkdir(exist_ok=True)
    if sys.platform == 'linux':
        debian(folder, bundle)
    elif sys.platform == 'darwin':
        mount = folder / 'image'
        mount.mkdir()
        shutil.move(bundle.with_suffix('.app'), mount / 'tagmkv.app')
        (mount / 'Applications').symlink_to('/Applications')
        run('hdiutil', 'create', '-volname', 'tagmkv', '-srcfolder', mount, '-format', 'UDZO',
            OUTPUT / f'tagmkv-{VERSION}.dmg')
        mounted = folder / 'mounted'
        run('hdiutil', 'attach', OUTPUT / f'tagmkv-{VERSION}.dmg', '-readonly', '-nobrowse', '-mountpoint', mounted)
        try:
            check(mounted / 'tagmkv.app/Contents/MacOS/tagmkv')
        finally:
            run('hdiutil', 'detach', mounted)
    elif sys.platform == 'win32':
        compiler = shutil.which('iscc') or r'C:\Program Files (x86)\Inno Setup 6\ISCC.exe'
        run(compiler, f'/DIcon={folder / "tagmkv.ico"}', f'/DBundle={bundle}', f'/DVersion={VERSION}', f'/O{OUTPUT}', ROOT / 'packaging/windows.iss')

        if os.environ.get('GITHUB_ACTIONS') != 'true':
            return
        installed = folder / 'installed'
        run(OUTPUT / f'tagmkv-{VERSION}-setup.exe', '/VERYSILENT', '/SUPPRESSMSGBOXES', '/NORESTART',
            '/NOICONS', f'/DIR={installed}', timeout=180)
        check(installed / 'tagmkv.exe')


if __name__ == '__main__':
    with tempfile.TemporaryDirectory() as work:
        build(Path(work))
