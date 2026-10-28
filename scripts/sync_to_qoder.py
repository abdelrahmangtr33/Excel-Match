"""Sync the master project to the Qoder runtime skills folder.

Refuses to sync if the self-test does not pass.
Run:  python scripts/sync_to_qoder.py
"""

import shutil
import subprocess
import sys
from pathlib import Path

MASTER = Path(__file__).resolve().parent.parent
RUNTIME = Path(r"C:\Users\BinTaleb\.qoder\skills\excel-match-v1")

EXCLUDE_DIRS = {".git", "__pycache__", "run", "dist", "build", "node_modules",
                ".qoder", ".venv-cov", "cov_html", "cov_annotate"}
EXCLUDE_FILES = {"ExcelFill.exe", ".coverage", "cov.json"}
EXCLUDE_SUFFIXES = {".pyc"}


def ignored(directory, names):
    out = []
    for n in names:
        p = Path(directory) / n
        if n in EXCLUDE_DIRS and p.is_dir():
            out.append(n)
        elif n in EXCLUDE_FILES:
            out.append(n)
        elif p.suffix in EXCLUDE_SUFFIXES:
            out.append(n)
    return out


def main():
    result = subprocess.run([sys.executable, str(MASTER / "scripts" / "selftest.py")],
                            capture_output=True, text=True)
    if result.returncode != 0:
        print(result.stdout)
        print(result.stderr)
        raise SystemExit("المزامنة اتمنعت: الاختبار الذاتي فشل. ظبطه الأول.")

    RUNTIME.mkdir(parents=True, exist_ok=True)
    shutil.copytree(MASTER, RUNTIME, ignore=ignored, dirs_exist_ok=True)
    print(f"اتزامن: {MASTER} -> {RUNTIME}")


if __name__ == "__main__":
    main()
