# Excel Match development

This repository is the source for the Python Excel fill engine, Windows PyQt6
desktop app, and a separate static web app. The owner speaks Egyptian Arabic.

## Set up and test

- Python 3.14 and Node.js 22 are the CI runtimes.
- On a Linux cloud environment: `python -m pip install -r requirements-core.txt`.
- Run `python scripts/run_checks.py` for the Python self-test (including the
  safety suite), followed by the web test. The order matters: selftest creates
  the synthetic fixtures consumed by the web test.
- On Windows: `python -m pip install -r requirements.txt`, then
  `python scripts/run_checks.py --desktop` for the desktop suite too.
- Windows UI tests are Windows-specific (including os.startfile). Linux checks
  do not replace the Windows CI job or a real interactive desktop check.
- Tests create fabricated data; production library workbooks are not required.

## Editing and data rules

- Edit this checkout. Historical master/Qoder paths in SKILL.md are from the
  previous workstation and do not define the cloud checkout location.
- Keep matching deterministic. Preserve identifiers, formulas and the input
  workbook. Record uncertainty instead of inventing library values.
- Desktop project constants and web project constants currently have different
  policies. Do not silently change either; test explicitly requested changes.
- `web/assets/library_index.json` contains private production-derived data.
  Keep it private; do not publish the website, upload real workbook data, or
  include that index in public artifacts. Synthetic fixtures are enough for CI.
- `index/library_index.json` is ignored local runtime data. Never replace it
  with test data. Tests use tests/synthetic/run or temporary directories.
- Do not run scripts/sync_to_qoder.py in cloud tasks; it targets an old local
  workstation path. Do not rebuild or publish Windows executables unless asked.
- Read CLOUD_SETUP.md for mobile/cloud setup and handoff details.
