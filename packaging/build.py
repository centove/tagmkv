"""Build a native installer from a fresh PyInstaller bundle on the host OS."""
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile


ROOT = Path(__file__).resolve().parents[1]
OUTPUT = ROOT / 'dist'
VERSION = os.environ.get('TAGMKV_VERSION', '0.0.0')
if not re.fullmatch(r'\d+\.\d+\.\d+', VERSION):
    raise SystemExit('Set TAGMKV_VERSION to a three-part version like 1.2.3.')


def run(*args, **kwargs):
    subprocess.run(args, check=True, cwd=ROOT, **kwargs)


def debian(folder, bundle):
    arch = subprocess.check_output(['dpkg', '--print-architecture'], text=True).strip()
    package = folder / 'deb'
    shutil.copytree(bundle, package / 'opt/tagmkv', symlinks=True)
    (package / 'usr/bin').mkdir(parents=True)
    (package / 'usr/bin/tagmkv').symlink_to('/opt/tagmkv/tagmkv')
    (package / 'usr/share/applications').mkdir(parents=True)
    (package / 'usr/share/applications/tagmkv.desktop').write_text(
        '[Desktop Entry]\nType=Application\nName=tagmkv\nExec=/opt/tagmkv/tagmkv %F\n'
        'Terminal=false\nCategories=AudioVideo;Video;\nMimeType=video/x-matroska;\n')
    (package / 'DEBIAN').mkdir()
    (package / 'DEBIAN/control').write_text(
        f'Package: tagmkv\nVersion: {VERSION}\nArchitecture: {arch}\nSection: video\nPriority: optional\n'
        'Maintainer: tagmkv contributors <centove@users.noreply.github.com>\n'
        'Depends: mkvtoolnix, libgl1, libegl1, libxkbcommon-x11-0, libxcb-xinerama0, libxcb-cursor0, '
        'libfontconfig1, libdbus-1-3, libxcb-icccm4, libxcb-image0, libxcb-keysyms1, libxcb-render-util0\n'
        'Description: Desktop editor for Matroska metadata and cover artwork\n')
    # Package files must remain readable after dpkg installs them as root.
    for item in [package, *package.rglob('*')]:
        if not item.is_symlink():
            item.chmod(0o755 if item.is_dir() or item.stat().st_mode & 0o111 else 0o644)
    archive = OUTPUT / f'tagmkv_{VERSION}_{arch}.deb'
    run('dpkg-deb', '--root-owner-group', '-Zgzip', '--build', package, archive)
    run('dpkg-deb', '--extract', archive, folder / 'installed')
    check(folder / 'installed/opt/tagmkv/tagmkv')


def check(executable):
    run(executable, '--check-install', env=dict(os.environ, QT_QPA_PLATFORM='offscreen'), timeout=60)


def build(folder):
    resources = [f'--add-data={ROOT}/{asset}' for asset in ('ui:ui', 'matroskatags.dtd:.', 'LICENSE:.')]
    run(sys.executable, '-m', 'PyInstaller', '--windowed', '--onedir', '--name=tagmkv',
        '--distpath', folder / 'dist', '--workpath', folder / 'work', '--specpath', folder,
        # Supported PyQt5 wheels provide PyQt5.sip instead of legacy top-level sip.
        '--exclude-module=sip', '--hidden-import=PyQt5.sip', '--log-level=WARN', *resources, str(ROOT / 'tagmkv.py'))
    bundle = folder / 'dist/tagmkv'
    executable = bundle / ('tagmkv.exe' if sys.platform == 'win32' else 'tagmkv')
    if sys.platform == 'darwin':
        executable = bundle.with_suffix('.app') / 'Contents/MacOS/tagmkv'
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
        run(compiler, f'/DBundle={bundle}', f'/DVersion={VERSION}', f'/O{OUTPUT}', ROOT / 'packaging/windows.iss')

        if os.environ.get('GITHUB_ACTIONS') != 'true':
            return
        installed = folder / 'installed'
        run(OUTPUT / f'tagmkv-{VERSION}-setup.exe', '/VERYSILENT', '/SUPPRESSMSGBOXES', '/NORESTART',
            '/NOICONS', f'/DIR={installed}', timeout=180)
        check(installed / 'tagmkv.exe')


if __name__ == '__main__':
    with tempfile.TemporaryDirectory() as work:
        build(Path(work))
