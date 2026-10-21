"""One-time library onboarding: scan library/*.xlsx and build the index.

Run:  python scripts/onboard_library.py
Reads every workbook in ../library, extracts family records, global constant
columns and verified AMA_ElementID prefixes, writes ../index/library_index.json
and prints a summary the user must approve before the engine goes live.
"""

import json
import re
import sys
from pathlib import Path

from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parent))
import matchers
import workbook_io as wio

SKILL_DIR = Path(__file__).resolve().parent.parent
LIBRARY_DIR = SKILL_DIR / "library"
INDEX_PATH = SKILL_DIR / "index" / "library_index.json"

IDENTIFIER_ROLES = {"guid", "element_id", "category", "family_and_type"}
BUILDING_ROLES = {"building_code", "zone", "room"}
INSTANCE_ROLES = {"ama_element_id", "ama_bim_tag", "ama_asset_code"}

PREFIX_RE = re.compile(r"^SPW-([A-Za-z0-9]+)-", re.IGNORECASE)


def scan_workbooks(library_dir):
    files = sorted(p for p in library_dir.glob("*.xlsx") if not p.name.startswith("~$"))
    if not files:
        raise SystemExit("لا توجد ملفات مكتبة في: " + str(library_dir))
    sheets = {}
    raw_rows = []  # (file, sheet, row_no, {header: value})
    for path in files:
        wb = load_workbook(path, data_only=True)
        for ws in wb.worksheets:
            if ws.sheet_state != "visible":
                continue
            header_row = wio.detect_header_row(ws)
            if header_row is None:
                continue
            headers = wio.read_headers(ws, header_row)
            sheets[ws.title] = {"header_row": header_row, "headers": list(headers.values())}
            for r in wio.data_rows(ws, header_row):
                row = {h: wio.get_cell(ws, r, letter) for letter, h in headers.items()}
                if any(v not in (None, "") for v in row.values()):
                    raw_rows.append((path.name, ws.title, r, row))
        wb.close()
    return [p.name for p in files], sheets, raw_rows


def build_index(library_dir=LIBRARY_DIR, out_path=INDEX_PATH):
    file_names, sheets, raw_rows = scan_workbooks(library_dir)

    all_headers = []
    for info in sheets.values():
        for h in info["headers"]:
            if h not in all_headers:
                all_headers.append(h)

    # Global constants: exactly one distinct non-blank value across the whole
    # library. Any conflict disqualifies the column.
    distinct = {h: set() for h in all_headers}
    for _, _, _, row in raw_rows:
        for h in all_headers:
            v = row.get(h)
            if v not in (None, ""):
                distinct[h].add(str(v).strip())
    constants = {h: next(iter(vals)) for h, vals in distinct.items() if len(vals) == 1}

    # Family records keyed by normalized Family and Type.
    families = {}
    conflicts = []
    for fname, sheet, rno, row in raw_rows:
        fam_val = None
        for h, v in row.items():
            if wio.column_role(h) == "family_and_type" and v not in (None, ""):
                fam_val = str(v).strip()
                break
        if not fam_val:
            continue
        key = matchers.normalize(fam_val)
        values = {}
        for h, v in row.items():
            role = wio.column_role(h)
            if role in IDENTIFIER_ROLES or role in BUILDING_ROLES:
                continue
            if v not in (None, ""):
                values[h] = v
        prefix = None
        for h, v in row.items():
            if wio.column_role(h) == "ama_element_id" and v:
                m = PREFIX_RE.match(str(v).strip())
                if m:
                    prefix = m.group(1).upper()
        if key in families:
            existing = families[key]
            for h, v in values.items():
                if h in existing["values"] and str(existing["values"][h]) != str(v):
                    conflicts.append({"family": fam_val, "column": h,
                                      "kept": str(existing["values"][h]), "dropped": str(v),
                                      "source": f"{fname}/{sheet} row {rno}"})
                else:
                    existing["values"].setdefault(h, v)
            if prefix and not existing.get("prefix"):
                existing["prefix"] = prefix
            continue
        info = matchers.extract_core(fam_val)
        families[key] = {
            "family_and_type_raw": fam_val,
            "family_and_type_norm": key,
            "core": info["core"],
            "cores": info["cores"],
            "core_source": info["core_source"],
            "materials": info["materials"],
            "prefix": prefix,
            "values": values,
            "source": {"file": fname, "sheet": sheet, "row": rno},
        }

    core_table = {}
    for key, rec in families.items():
        if rec["core"]:
            core_table.setdefault(rec["core"], []).append(key)
    duplicate_cores = {c: ks for c, ks in core_table.items() if len(ks) > 1}

    columns = {}
    for h in all_headers:
        role = wio.column_role(h)
        if role in IDENTIFIER_ROLES:
            kind = "identifier"
        elif role in BUILDING_ROLES:
            kind = "building"
        elif h in constants:
            kind = "constant"
        else:
            kind = "family"
        columns[h] = {"role": role or kind, "kind": kind}

    index = {
        "version": 1,
        "generated_from": file_names,
        "sheets": sheets,
        "columns": columns,
        "constants": constants,
        "families": families,
        "core_table": core_table,
        "duplicate_cores": duplicate_cores,
    }
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(json.dumps(index, ensure_ascii=False, indent=2), encoding="utf-8")
    return index, conflicts


def print_summary(index, conflicts):
    print("=" * 60)
    print("ملخص تجهيز المكتبة — راجعه قبل الاعتماد")
    print("=" * 60)
    print("ملفات المكتبة:", ", ".join(index["generated_from"]))
    for name, info in index["sheets"].items():
        print(f"  sheet: {name} | header row {info['header_row']} | {len(info['headers'])} columns")
    print(f"\nعدد العائلات: {len(index['families'])}")
    print(f"\nالأعمدة ثابتة القيمة ({len(index['constants'])}):")
    for h, v in index["constants"].items():
        print(f"  {h} = {v}")
    prefixes = {}
    for rec in index["families"].values():
        if rec.get("prefix"):
            prefixes[rec["prefix"]] = prefixes.get(rec["prefix"], 0) + 1
    print(f"\nبادئات AMA_ElementID المؤكدة: {prefixes or 'لا يوجد'}")
    if index["duplicate_cores"]:
        print(f"\nتحذير — أسماء جوهرية مكررة ({len(index['duplicate_cores'])}):")
        for core, keys in index["duplicate_cores"].items():
            print(f"  {core}: {len(keys)} عائلات")
    if conflicts:
        print(f"\nتعارضات قيم ({len(conflicts)}) — تم الاحتفاظ بأول قيمة:")
        for c in conflicts[:20]:
            print(f"  {c['family']} | {c['column']}: kept {c['kept']!r}, dropped {c['dropped']!r}")
    print("\nعينة من الأسماء الجوهرية المستخرجة:")
    for key, rec in list(index["families"].items())[:15]:
        print(f"  {rec['family_and_type_raw']!r} -> core={rec['core']!r} ({rec['core_source']})")
    print("\nالفهرس اتحفظ في:", INDEX_PATH)


def main():
    index, conflicts = build_index()
    print_summary(index, conflicts)


if __name__ == "__main__":
    main()
