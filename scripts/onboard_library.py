"""One-time library onboarding: scan library/*.xlsx and build the index.

Run:  python scripts/onboard_library.py
Reads every workbook in ../library, extracts family records, global constant
columns and verified AMA_ElementID prefixes, writes ../index/library_index.json
and prints a summary the user must approve before the engine goes live.
"""

import json
import re
import sys
from collections import Counter
from datetime import date, datetime, time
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

# A column is a global constant when every non-blank library row agrees on one
# value, ignoring letter case. Blanks are missing data, not a conflict, so a
# column that is only partly filled (OmniClass codes) still counts — this is
# how the reference workbook behaves. A minimum support keeps a single stray
# value from being spread over the whole schedule.
CONSTANT_MIN_SUPPORT = 0.05
CONSTANT_MIN_FAMILIES = 3
# Neutral constants are safe on any project; everything else is project-bound.
NEUTRAL_VALUES = {"n/a", "na", "yes", "no", "none", "-"}

# Verified instance-tag pattern: HEAD-<row Element ID>, e.g. SPW-CTK-2960268.
TAG_RE = re.compile(r"^([A-Za-z]{2,4}(?:-[A-Za-z0-9]+)+)-(.+)$")
TAG_PATTERN_MIN_SHARE = 0.9


def _plain(value):
    # Dates must survive JSON round-trips identically in memory and on disk.
    if isinstance(value, (datetime, date, time)):
        return value.isoformat()
    return value


def reference_files(library_dir):
    return sorted(p for p in library_dir.glob("*.xlsx")
                  if p.is_file() and not p.name.startswith("~$"))


def scan_workbooks(library_dir):
    files = [library_dir] if library_dir.is_file() else reference_files(library_dir)
    if not files:
        raise SystemExit("لا توجد ملفات مكتبة في: " + str(library_dir))
    sheets = {}
    header_names = {}
    raw_rows = []  # (file, sheet, row_no, {header: value})
    for path in files:
        try:
            wb = load_workbook(path, data_only=True)
        except Exception as exc:
            raise ValueError(f"تعذّر قراءة ملف مرجعي {path.name}: {exc}") from exc
        for ws in wb.worksheets:
            if ws.sheet_state != "visible":
                continue
            header_row = wio.detect_header_row(ws)
            if header_row is None:
                continue
            headers = {letter: header_names.setdefault(wio.canonical_header(name), name)
                       for letter, name in wio.read_headers(ws, header_row).items()}
            sheets[f"{path.name}/{ws.title}"] = {
                "header_row": header_row, "headers": list(headers.values())}
            for r in wio.data_rows(ws, header_row):
                row = {h: _plain(wio.get_cell(ws, r, letter))
                       for letter, h in headers.items()}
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

    def fam_value(row):
        for h, v in row.items():
            if wio.column_role(h) == "family_and_type" and v not in (None, ""):
                return str(v).strip()
        return None

    data_rows = [r for r in raw_rows if fam_value(r[3])]
    if not data_rows:
        raise ValueError("لا توجد صفوف مرجعية قابلة للمطابقة في: " + str(library_dir))
    used_files = {fname for fname, _, _, _ in data_rows}

    # Constants need ONE distinct non-blank value, ignoring case, with enough
    # support to be trusted. Neutral values auto-apply on any project;
    # project-bound values are reported separately and also applied.
    distinct = {h: set() for h in all_headers}
    spellings = {h: Counter() for h in all_headers}
    fam_seen = {h: set() for h in all_headers}
    nonblank = {h: 0 for h in all_headers}
    for _, _, _, row in data_rows:
        fam_key = matchers.normalize(fam_value(row))
        for h in all_headers:
            v = row.get(h)
            if v not in (None, ""):
                distinct[h].add(str(v).strip().lower())
                spellings[h][str(v).strip()] += 1
                fam_seen[h].add(fam_key)
                nonblank[h] += 1
    total = max(1, len(data_rows))
    constants, project_constants = {}, {}
    for h, vals in distinct.items():
        if wio.column_role(h) in BUILDING_ROLES | IDENTIFIER_ROLES | {"ama_element_id", "ama_bim_tag"}:
            continue
        if len(vals) == 1 and nonblank[h] / total >= CONSTANT_MIN_SUPPORT \
                and len(fam_seen[h]) >= CONSTANT_MIN_FAMILIES:
            value = spellings[h].most_common(1)[0][0]
            if value.strip().lower() in NEUTRAL_VALUES:
                constants[h] = value
            else:
                project_constants[h] = value

    # Per-family verified tag pattern: HEAD must be stable and the tail must
    # equal that row's own Element ID (e.g. SPW-CTK-2960268).
    tag_obs = {}
    for fname, sheet, rno, row in data_rows:
        key = matchers.normalize(fam_value(row))
        tag = eid = None
        for h, v in row.items():
            role = wio.column_role(h)
            if role == "ama_bim_tag":
                tag = v
            elif role == "element_id":
                eid = v
        if tag not in (None, ""):
            tag_obs.setdefault(key, []).append((str(tag).strip(), str(eid or "").strip()))

    def verified_tag_head(key):
        obs = tag_obs.get(key) or []
        if not obs:
            return None
        heads = {}
        for tag, eid in obs:
            m = TAG_RE.match(tag)
            if m and eid and m.group(2) == eid:
                heads[m.group(1)] = heads.get(m.group(1), 0) + 1
        if not heads:
            return None
        head, count = max(heads.items(), key=lambda kv: kv[1])
        return head if count / len(obs) >= TAG_PATTERN_MIN_SHARE else None

    # Family records keyed by normalized Family and Type.
    families = {}
    conflicts = []
    value_sources = {}
    for fname, sheet, rno, row in data_rows:
        fam_val = fam_value(row)
        key = matchers.normalize(fam_val)
        values = {}
        for h, v in row.items():
            role = wio.column_role(h)
            if role in IDENTIFIER_ROLES or role in BUILDING_ROLES:
                continue
            # Element numbers and tags belong to one element, so they stay out.
            if role in ("ama_bim_tag", "ama_element_id"):
                continue
            if v not in (None, ""):
                values[h] = v
        tag_head = verified_tag_head(key)
        source = {"file": fname, "sheet": sheet, "row": rno}
        if key in families:
            existing = families[key]
            for h, v in values.items():
                if h in existing["values"] \
                        and str(existing["values"][h]).strip().lower() != str(v).strip().lower():
                    conflicts.append({"family": fam_val, "column": h, "values": [
                        {"value": existing["values"][h], **value_sources[key][h]},
                        {"value": v, **source},
                    ]})
                    existing.setdefault("conflicted_columns", set()).add(h)
                elif h not in existing["values"]:
                    existing["values"][h] = v
                    value_sources[key][h] = source
            if tag_head and not existing.get("tag_head"):
                existing["tag_head"] = tag_head
            continue
        info = matchers.extract_core(fam_val)
        families[key] = {
            "family_and_type_raw": fam_val,
            "family_and_type_norm": key,
            "core": info["core"],
            "cores": info["cores"],
            "core_source": info["core_source"],
            "materials": info["materials"],
            "tag_head": tag_head,
            "values": values,
            "source": source,
        }
        value_sources[key] = dict.fromkeys(values, source)

    for rec in families.values():
        if "conflicted_columns" in rec:
            rec["conflicted_columns"] = sorted(rec["conflicted_columns"])
            for h in rec["conflicted_columns"]:
                rec["values"].pop(h)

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
        elif h in project_constants:
            kind = "project_constant"
        else:
            kind = "family"
        columns[h] = {"role": role or kind, "kind": kind}

    index = {
        "version": 1,
        "generated_from": file_names,
        "skipped_files": [name for name in file_names if name not in used_files],
        "sheets": sheets,
        "columns": columns,
        "constants": constants,
        "project_constants": project_constants,
        "families": families,
        "core_table": core_table,
        "duplicate_cores": duplicate_cores,
        "conflicts": conflicts,
    }
    if out_path is not None:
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
    print(f"\nالأعمدة المحايدة ثابتة القيمة ({len(index['constants'])}) — تتطبق على كل الصفوف:")
    for h, v in index["constants"].items():
        print(f"  {h} = {v}")
    print(f"\nأعمدة ثابتة لكن خاصة بالمشروع ({len(index['project_constants'])}) — تتساب فاضية في الملفات الجديدة:")
    for h, v in index["project_constants"].items():
        print(f"  {h} = {v}")
    heads = {}
    for rec in index["families"].values():
        if rec.get("tag_head"):
            heads[rec["tag_head"]] = heads.get(rec["tag_head"], 0) + 1
    print(f"\nأنماط التاج المؤكدة ({len(heads)}) — تتولد في AMA_BIM_Tag:")
    for head, n in sorted(heads.items(), key=lambda kv: -kv[1]):
        print(f"  {head}-<Element ID>  ({n} عائلة)")
    if index["duplicate_cores"]:
        print(f"\nتحذير — أسماء جوهرية مكررة ({len(index['duplicate_cores'])}):")
        for core, keys in index["duplicate_cores"].items():
            print(f"  {core}: {len(keys)} عائلات")
    if conflicts:
        print(f"\nتعارضات قيم ({len(conflicts)}) — الحقول المتعارضة تحتاج مراجعة:")
        for c in conflicts[:20]:
            print(f"  {c['family']} | {c['column']}: {c['values']}")
    print("\nعينة من الأسماء الجوهرية المستخرجة:")
    for key, rec in list(index["families"].items())[:15]:
        print(f"  {rec['family_and_type_raw']!r} -> core={rec['core']!r} ({rec['core_source']})")
    print("\nالفهرس اتحفظ في:", INDEX_PATH)


def main():
    index, conflicts = build_index()
    print_summary(index, conflicts)


if __name__ == "__main__":
    main()
