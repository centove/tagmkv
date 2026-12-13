"""Launch external MKVToolNix programs with the host's runtime libraries."""
import os
import subprocess
import sys


def run_tool(command, **kwargs):
    if sys.platform.startswith('linux') and getattr(sys, 'frozen', False):
        # PyInstaller prepends its bundle to LD_LIBRARY_PATH. Its libstdc++ may
        # be older than the one required by the host's MKVToolNix. Only change
        # the child's environment, since Qt and other workers share ours.
        env = os.environ.copy()
        original = env.pop('LD_LIBRARY_PATH_ORIG', None)
        if original:
            env['LD_LIBRARY_PATH'] = original
        else:
            env.pop('LD_LIBRARY_PATH', None)
        kwargs['env'] = env
    return subprocess.run(command, **kwargs)
