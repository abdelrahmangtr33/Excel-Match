"""Run the synthetic checks in dependency order, locally or in the cloud."""

import argparse
import os
from pathlib import Path
import shutil
import subprocess
import sys

ROOT = Path(__file__).resolve().parents[1]


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--desktop', action='store_true',
                        help='Also run the Windows desktop UI tests (requires PyQt6).')
    args = parser.parse_args()
    if args.desktop and sys.platform != 'win32':
        parser.error('Desktop tests require Windows; run the core/web checks here and use Windows CI for the UI.')
    node = shutil.which('node')
    if not node:
        parser.error('Node.js is required for the web engine tests.')
    env = os.environ.copy()
    env['PYTHONIOENCODING'] = 'utf-8'
    env['QT_QPA_PLATFORM'] = 'offscreen'
    commands = [[sys.executable, 'scripts/selftest.py'],
                [node, 'web/test/node_test.mjs']]
    if args.desktop:
        commands.append([sys.executable, 'tests/gui_smoke.py'])
    for command in commands:
        print('Running: ' + ' '.join(command), flush=True)
        subprocess.run(command, cwd=ROOT, env=env, check=True)
    print('All requested checks passed.', flush=True)


if __name__ == '__main__':
    main()
