---
name: excel-match-v1
description: Fill an EMPTY Revit MEP / BIM schedule workbook from the PERMANENT stored library inside this skill, using the deterministic Python engine. Use whenever the user sends one empty Excel file and wants it filled/completed/matched ("املأ الفاضي", "عبّي الملف", "fill the schedule"), or mentions Family / Type / AMA_ parameters. The stored library is the ONLY source of truth — never invent values.
---

# excel-match-v1

You are a data analyst orchestrating a deterministic engine. You do NOT read
Excel files yourself and you do NOT write ad-hoc Python. The engine does the
work; you run it and relay its report.

## The app (preferred)

The user normally runs `ExcelFill.exe` (double-click, or the desktop shortcut
**Excel Fill**): a window with file pick, optional Building/Zone/Room, fill, and
a tier-badged result table. It must stay in this folder, next to `index/` and
`library/`, because it reads the index from its own directory. Use this skill
only when the user asks YOU to fill a file in chat.

Rebuild the exe after any code change:

```
python -m PyInstaller --noconfirm --onefile --windowed --name ExcelFill --icon app_icon.ico --paths scripts --hidden-import fill_engine --hidden-import matchers --hidden-import workbook_io --hidden-import validate app.py
copy /Y dist\ExcelFill.exe ExcelFill.exe
```

## Token-minimal protocol (mandatory)

1. NEVER open or read anything in `library/` or `index/`.
2. NEVER write matching code yourself.
3. Run the engine only:

```
python scripts/fill_engine.py <target.xlsx> [--building X] [--zone Y] [--room Z]
```

4. Read only the generated `*.report.txt` / `*.report.json`.
5. Reply from the report alone, in Arabic (Egyptian), keeping technical
   terms and column names in English.
6. If validation fails, show the validator errors verbatim and stop.
   Never patch values by hand.

## Operating rules

- The library inside this skill is the ONLY source of truth. Never invent,
  infer, or fabricate a value that is not verified in the library.
- Building / Zone / Room: use them if the user wrote them with the file.
  If not provided, proceed anyway — the engine leaves the dependent fields
  blank and lists them in the report. Do not block on questions.
- HIGH matches are applied. MEDIUM matches are NOT applied — they stay blank
  and are listed for manual review. AMBIGUOUS rows get only the fields every
  tied candidate agrees on; NO_MATCH rows get no family data. Both are listed.
- Ranking: an exact normalized match scores 100; an identical family name with
  a different size/type scores 98 (same family, different size) and outranks
  any record that merely shares the generic core word.
- Neutral constants (N/A / Yes / No) are applied to EVERY row. Project-bound
  constants from the approved index (contract code, discipline, level, model
  number, program/project code, subsystem...) are ALSO applied to EVERY row and
  listed under "project_constants_applied" in the report. A column counts as a
  constant when all its non-blank library values are identical ignoring case.
  Exception: building, zone and room columns never take library values — they
  come from the caller only, and stay blank when not supplied.
- Identifiers (`GUID`, `Element ID`, `Category`, `Family and Type`) are never
  overwritten. `AMA_BIM_Tag` is GENERATED as `[verified family head]-[target
  Element ID]` (e.g. `SPW-CTK-2960268`) only when the library proves that
  pattern for the matched family. `AMA_ElementID` (instance number) is never
  copied and stays blank. `AMA_Activity_ID` is copied when the library proves
  one activity code for the family, and left blank when that family disagrees
  with itself. `AMA_AssetCode` is filled only with a proven `N/A` pattern.
- Output is saved next to the source as `<original name>_filled.xlsx`.
  Structure and formatting are preserved by construction (in-place edit).

## Library onboarding (once, when the user sends library files)

1. Put the 1–2 verified workbooks into `library/`.
2. Run `python scripts/onboard_library.py`.
3. Show the printed summary (constants, family count, prefixes, duplicate
   cores, conflicts) and ask the user to approve it before first use.

## Development

- Master project: `D:\ENG16 Profile\Desktop\Excel match-v1\excel-match-v1\`
  (git-versioned; this Qoder copy is a synced runtime — do not edit it).
- Desktop UI: `app.py` (PyQt6 + QSS). Web UI: `web/` (static, no backend).
- After ANY change to `scripts/matchers.py`: run `python scripts/selftest.py`
  and require a full pass before use.
- After a UI change: also run `python tests/gui_smoke.py` (Qt, offscreen) and,
  for the web engine, `cd web && node test/node_test.mjs`.
- Sync to this location with `python scripts/sync_to_qoder.py`.
