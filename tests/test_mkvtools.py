import os
import sys

import pytest

from mkvtools import run_tool


@pytest.mark.parametrize('original', [None, '', '/opt/host/lib:/usr/local/lib'])
def test_linux_bundle_restores_host_library_path(monkeypatch, original):
    monkeypatch.setattr(sys, 'platform', 'linux')
    monkeypatch.setattr(sys, 'frozen', True, raising=False)
    monkeypatch.setenv('LD_LIBRARY_PATH', '/usr/lib/tagmkv/_internal')
    if original is None:
        monkeypatch.delenv('LD_LIBRARY_PATH_ORIG', raising=False)
    else:
        monkeypatch.setenv('LD_LIBRARY_PATH_ORIG', original)
    parent = dict(os.environ)
    result = run_tool([sys.executable, '-c',
                       "import os; print(os.getenv('LD_LIBRARY_PATH')); print(os.getenv('LD_LIBRARY_PATH_ORIG'))"],
                      capture_output=True, text=True, check=True)
    assert result.stdout.splitlines() == [original or 'None', 'None']
    assert dict(os.environ) == parent


@pytest.mark.parametrize('platform,frozen', [('linux', False), ('darwin', True), ('win32', True)])
def test_other_launches_inherit_environment(monkeypatch, platform, frozen):
    monkeypatch.setattr(sys, 'platform', platform)
    monkeypatch.setattr(sys, 'frozen', frozen, raising=False)
    monkeypatch.setattr('subprocess.run', lambda command, **kwargs: kwargs)
    assert run_tool(['mkvmerge', '--version'], check=True) == {'check': True}
