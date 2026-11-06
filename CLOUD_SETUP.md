# Continue Excel Match from mobile

Repository: `abdelrahmangtr33/excel-match-v1` (private), default branch `master`.

## Cloud environment

Create a Codex Cloud environment from the web or desktop, select this repository,
and configure Python 3.14 and Node.js 22. Use this setup command:

```sh
python -m pip install -r requirements-core.txt
python scripts/run_checks.py
```

Allow package installation during setup. Save/publish the environment after the
setup checks pass. On mobile, open Codex and select that cloud environment for
new coding tasks. A normal local chat does not move to the cloud automatically.
Environment creation/publication must be verified separately from a GitHub push.

## Tests

GitHub Actions runs synthetic core/web tests on Linux, plus core/web and the 18
desktop tests on Windows. Python selftest also runs the 29 safety tests.
The workflow can be started manually with Run workflow after it is on GitHub.
Check Actions for a successful run; a saved workflow alone is not proof it ran.

Cloud development does not need access to D: or the user's real Excel files.
The native Windows app and desktop shortcut still run on the laptop. Changes
made remotely must be downloaded/synced before the laptop runs the new version.

## Local handoff

- Current laptop folder: `D:\excel-match-v1`.
- Desktop shortcut: Excel Match, launching Python 3.14 pythonw and app.py.
- Runtime dependencies installed on the laptop; requirements files capture them.
- The ignored desktop index was copied from the existing private web index.
- The initial laptop download was a ZIP, followed by git init and origin setup.
  It is NOT a full clone and has no original Git history. Do not blindly pull,
  reset or overwrite it. Preserve local edits and use a proper clone when syncing.
- No cloud environment is implied by this file; confirm it exists and is runnable.

Example mobile request after environment setup:

> Work on abdelrahmangtr33/excel-match-v1. Read AGENTS.md and CLOUD_SETUP.md,
> implement my requested change, run the appropriate checks, and save the work
> to GitHub so I can download it on my laptop.
