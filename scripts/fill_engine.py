"""Deterministic fill engine.

CLI:  python scripts/fill_engine.py <target.xlsx> [--building X] [--zone Y] [--room Z]
Also importable: run(...) -> report dict (used by app.py and selftest.py).

Builds an index for each run from the library folder or a selected workbook.
Installations without a library folder can still use the precomputed index.
"""

import tempfile
import os
import hashlib
import copy
import argparse
import json
import sys
from pathlib import Path

from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parent))
import matchers
import onboard_library
import validate as validate_mod
import workbook_io as wio

SKILL_DIR = Path(__file__).resolve().parent.parent
INDEX_PATH = SKILL_DIR / "index" / "library_index.json"

# ama_asset_code may be filled only with a proven all-N/A library pattern.
INSTANCE_NA_OK = {"ama_asset_code"}
# An element number belongs to the element that owns it; it is never carried
# from a library row into another file. Activity codes are system-level and
# are stored per family only when the library proves one value for that family.
NEVER_FILL = {"ama_element_id": "رقم خاص بكل عنصر في ملفه الأصلي"}
# Building, zone and room are the caller's, never the library's.
LOCATION_ROLES = ("building_code", "zone", "room")


def load_index(index_path=INDEX_PATH):
    if not index_path.exists():
        raise SystemExit(
            "الفهرس مش موجود. شغّل الأول:\n  python scripts/onboard_library.py")
    return json.loads(index_path.read_text(encoding="utf-8"))


def _target_value(row_values, letter):
    return row_values.get(letter)


def _agreed_value(records, lib_header):
    """Return the one value every record proves for this column, else None.

    A record that does not carry the column counts as disagreement: the value
    is not proven for the row, so nothing is written.
    """
    values = []
    for rec in records:
        val = rec.get("values", {}).get(lib_header)
        if val in (None, ""):
            return None
        values.append(val)
    return values[0] if values and all(value == values[0] for value in values) else None


def fill_sheet(ws, index, building, zone, room, report, row_numbers=None):
    header_row = wio.detect_header_row(ws)
    if header_row is None:
        report["sheets_skipped"].append({"sheet": ws.title, "reason": "no header row found"})
        return []
    headers = wio.read_headers(ws, header_row)
    mapping, unmapped = wio.map_columns(headers, list(index["columns"].keys()))
    report["unmapped_columns"].extend(
        {"sheet": ws.title, "column": h} for h in unmapped)

    fam_letter = next((l for l, h in headers.items()
                       if wio.column_role(h) == "family_and_type"), None)
    if fam_letter is None:
        report["sheets_skipped"].append({"sheet": ws.title, "reason": "no Family and Type column"})
        return []
    elem_letter = next((l for l, h in headers.items()
                        if wio.column_role(h) == "element_id"), None)
    ama_elem_letter = next((l for l, h in headers.items()
                            if wio.column_role(h) == "ama_element_id"), None)

    const_letters = {l: mapping[l] for l in headers
                     if l in mapping and mapping[l] in index["constants"]
                     and wio.column_role(headers[l]) not in LOCATION_ROLES}
    project_const_letters = {l: mapping[l] for l in headers
                             if l in mapping
                             and mapping[l] in index.get("project_constants", {})
                             and wio.column_role(headers[l]) not in ("building_code", "zone", "room")}
    building_letters = {l: wio.column_role(headers[l]) for l in headers
                        if wio.column_role(headers[l]) in ("building_code", "zone", "room")}
    skip_cells = wio.merged_non_anchor_cells(ws)
    applied_project = {}
    column_counts = {
        letter: {"sheet": ws.title, "column": letter, "header": header,
                 "populated": 0, "blank": 0, "reasons": {}}
        for letter, header in headers.items()
        if wio.column_role(header) not in ("guid", "element_id", "category", "family_and_type")}

    results = []
    for row in (wio.data_rows(ws, header_row) if row_numbers is None else row_numbers):
        fam_val = wio.get_cell(ws, row, fam_letter)
        if fam_val in (None, ""):
            continue

        res = {"sheet": ws.title, "row": row, "family": str(fam_val).strip(),
               "element_id": (str(wio.get_cell(ws, row, elem_letter)).strip()
                              if elem_letter and wio.get_cell(ws, row, elem_letter) is not None else ""),
               "tier": None, "record_id": None, "score": None,
               "candidates": [], "filled": {}, "generated": {}, "mirrored": {},
               "notes": []}

        # Neutral constants land on EVERY row, matched or not.
        for letter, lib_header in const_letters.items():
            wio.write_cell(ws, row, letter, index["constants"][lib_header], skip_cells)

        # Building fields come only from the caller, never from the library.
        building_inputs = {"building_code": building, "zone": zone, "room": room}
        for letter, role in building_letters.items():
            if building_inputs[role]:
                wio.write_cell(ws, row, letter, building_inputs[role], skip_cells)
            else:
                res["notes"].append(f"blank: {headers[letter]} (not provided)")

        # Project-bound constants come from the approved index. The library's
        # own building/zone/room values never travel — those stay user input.
        for letter, lib_header in project_const_letters.items():
            value = index["project_constants"][lib_header]
            if wio.write_cell(ws, row, letter, value, skip_cells):
                applied_project[lib_header] = value

        # Approved rule: AMA_ElementID mirrors this row's own Element ID on
        # every tier; it never travels from another element's record.
        if ama_elem_letter and elem_letter:
            own = wio.get_cell(ws, row, elem_letter)
            if own not in (None, "") \
                    and wio.get_cell(ws, row, ama_elem_letter) in (None, "") \
                    and wio.write_cell(ws, row, ama_elem_letter, own, skip_cells):
                res["mirrored"][headers[ama_elem_letter]] = own

        res["category"] = next((wio.get_cell(ws, row, l) for l, h in headers.items() if wio.column_role(h) == "category"), None)
        scored = matchers.classify(fam_val, index["families"])
        tier, chosen = matchers.decide(scored)
        res["tier"] = tier
        res["score"] = scored[0][1] if scored else 0.0
        candidates = matchers.review_candidates(scored, tier) if tier in ("AMBIGUOUS", "MEDIUM") else scored[:3]
        res["candidates"] = [
            {"family": index["families"][rid]["family_and_type_raw"], "score": s,
             "record_id": rid, "source": index["families"][rid].get("source", {}),
             "values": index["families"][rid].get("values", {})}
            for rid, s in candidates]

        decision_key = (ws.title, row, res["element_id"])
        approved = report.get("_decisions", {}).get(decision_key)
        if approved is not None:
            if tier not in ("AMBIGUOUS", "MEDIUM") or approved not in {rid for rid, _ in candidates}:
                raise ValueError("اختيار مراجعة غير صالح للصف " + str(row))
            report["_used_decisions"].add(decision_key)
            res["manual_record_id"] = approved
            res["notes"].append("تمت المراجعة يدويًا")
        if approved is not None:
            records = [index["families"][approved]]
        elif tier == "HIGH":
            records = [index["families"][chosen]]
            res["record_id"] = chosen
        elif tier == "AMBIGUOUS":
            records = [index["families"][rid] for rid, _ in candidates]
        else:
            records = []

        if records:
            tag_letter = next((l for l, h in headers.items()
                               if wio.column_role(h) == "ama_bim_tag"), None)
            for letter, t_head in headers.items():
                if letter not in mapping:
                    continue
                lib_header = mapping[letter]
                role = wio.column_role(t_head)
                if role in ("guid", "element_id", "category", "family_and_type") \
                        or role in LOCATION_ROLES:
                    continue
                if lib_header in index["constants"] \
                        or lib_header in index.get("project_constants", {}):
                    continue
                if role in NEVER_FILL:
                    continue
                if role == "ama_bim_tag":
                    continue  # generated below, never copied
                val = _agreed_value(records, lib_header)
                if val is None:
                    continue
                if role in INSTANCE_NA_OK:
                    # Instance-specific: only a proven all-N/A pattern is safe.
                    if str(val).strip().upper() == "N/A":
                        if wio.write_cell(ws, row, letter, "N/A", skip_cells):
                            res["filled"][t_head] = "N/A"
                    elif tier == "HIGH":
                        res["notes"].append(f"blank: {t_head} (instance-specific, no verified pattern)")
                    continue
                if wio.write_cell(ws, row, letter, val, skip_cells):
                    res["filled"][t_head] = val

            # AMA_BIM_Tag is generated from the family's verified head plus the
            # target's own Element ID — never copied from another element.
            if tag_letter:
                heads = {rec.get("tag_head") for rec in records}
                target_elem = wio.get_cell(ws, row, elem_letter) if elem_letter else None
                if len(heads) == 1 and None not in heads and target_elem not in (None, ""):
                    generated = f"{heads.pop()}-{target_elem}"
                    if wio.write_cell(ws, row, tag_letter, generated, skip_cells):
                        res["generated"]["AMA_BIM_Tag"] = generated
                elif tier == "HIGH":
                    res["notes"].append("blank: AMA_BIM_Tag (no verified pattern or no Element ID)")
        elif tier == "MEDIUM":
            res["notes"].append("blank: MEDIUM match left for manual review")
        res["blank_fields"] = {}
        for letter, counts in column_counts.items():
            cell = ws[f"{letter}{row}"]
            if cell.value not in (None, ""):
                counts["populated"] += 1
                continue
            header = headers[letter]
            role = wio.column_role(header)
            lib_header = mapping.get(letter)
            if (row, cell.column) in skip_cells:
                reason = "merged_cell"
            elif role in LOCATION_ROLES:
                reason = "location_not_provided"
            elif role in NEVER_FILL:
                reason = "missing_own_element_id"
            elif lib_header is None:
                reason = "unmapped_column"
            elif tier == "NO_MATCH":
                reason = "no_match"
            elif tier == "MEDIUM":
                reason = "manual_review"
            elif any(lib_header in rec.get("conflicted_columns", ()) for rec in records):
                reason = "library_conflict"
            elif role == "ama_bim_tag":
                reason = "unverified_instance_pattern"
            elif role == "ama_asset_code" and _agreed_value(records, lib_header) is not None:
                reason = "instance_value_not_transferable"
            elif any(rec["values"].get(lib_header) in (None, "") for rec in records):
                reason = "missing_reference_value"
            else:
                reason = "candidate_disagreement"
            res["blank_fields"][header] = reason
            counts["blank"] += 1
            counts["reasons"][reason] = counts["reasons"].get(reason, 0) + 1
        results.append(res)
    report["column_summary"].extend(column_counts.values())
    if applied_project:
        report["project_constants_applied"].update(applied_project)
    return results


def run(target_path, building=None, zone=None, room=None, skill_dir=SKILL_DIR,
        index_path=None, reference_path=None, review_session=None, decisions=None, previous_report=None,
        *, desktop_output=False):
    target_path = Path(target_path)
    fingerprint = hashlib.sha256(target_path.read_bytes()).hexdigest()
    library_dir = Path(skill_dir) / "library"
    if review_session is not None:
        if hashlib.sha256(target_path.read_bytes()).hexdigest() != review_session["fingerprint"]:
            raise ValueError("الملف الأصلي اتغير. شغّل التعبئة من جديد.")
        index = copy.deepcopy(review_session["index"])
        building, zone, room = review_session["inputs"]
    elif reference_path:
        reference_path = Path(reference_path)
        if not reference_path.is_file():
            raise FileNotFoundError("ملف المرجع المحدد غير موجود: " + str(reference_path))
        index, _ = onboard_library.build_index(reference_path, out_path=None)
    elif index_path is None and library_dir.is_dir():
        if target_path.resolve() in {path.resolve() for path in onboard_library.reference_files(library_dir)}:
            raise ValueError("انقل جدول التعبئة خارج فولدر المراجع قبل التشغيل.")
        index, _ = onboard_library.build_index(library_dir, out_path=None)
    else:
        index = load_index(Path(index_path) if index_path
                           else Path(skill_dir) / "index" / "library_index.json")

    report = {"target": str(target_path), "rows": 0, "high": 0, "medium": 0,
              "ambiguous": 0, "no_match": 0, "constants": index["constants"],
              "library_sources": index["generated_from"],
              "library_skipped_files": index.get("skipped_files", []),
              "library_stats": {
                  "families": len(index["families"]),
                  "constants": len(index["constants"]),
                  "tag_patterns": len({r["tag_head"] for r in index["families"].values()
                                       if r.get("tag_head")}),
              },
              "library_conflicts": index.get("conflicts", []),
              "reference_path": str(reference_path) if reference_path else None,
              "column_summary": [], "project_constants_applied": {},
              "unmapped_columns": [], "sheets_skipped": [],
              "results": [], "validation_errors": []}

    report["_decisions"] = decisions or {}
    report["_used_decisions"] = set()
    extension = ".xlsm" if target_path.suffix.lower() == ".xlsm" else ".xlsx"
    out_path = target_path.with_name(target_path.stem + "_filled" + extension)
    if review_session is not None:
        if desktop_output:
            previous_path = Path(previous_report["output"]) if previous_report is not None else None
            if previous_path not in (out_path, out_path.parent / "outputs" / out_path.name):
                raise ValueError("ملف الناتج الحالي غير معروف. شغّل التعبئة من جديد.")
            out_path = previous_path
        else:
            out_path = target_path.with_name(target_path.stem + "_reviewed" + extension)
            suffix = 2
            while out_path.exists():
                out_path = target_path.with_name(target_path.stem + f"_reviewed_{suffix}" + extension)
                suffix += 1
    wb = load_workbook(target_path, keep_vba=extension == ".xlsm")
    for ws in wb.worksheets:
        if ws.sheet_state != "visible":
            continue
        report["results"].extend(fill_sheet(ws, index, building, zone, room, report))

    if report.pop("_used_decisions") != set(report.pop("_decisions")):
        wb.close()
        raise ValueError("قرارات المراجعة تحتوي على صفوف غير موجودة")
    report["reviewed"] = sum("manual_record_id" in row for row in report["results"])
    for res in report["results"]:
        report["rows"] += 1
        key = {"HIGH": "high", "MEDIUM": "medium",
               "AMBIGUOUS": "ambiguous", "NO_MATCH": "no_match"}[res["tier"]]
        report[key] += 1

    published_path = out_path
    if review_session is not None:
        handle, name = tempfile.mkstemp(prefix=".review-", suffix=extension, dir=out_path.parent)
        os.close(handle)
        out_path = Path(name)
    try:
        try:
            wb.save(out_path)
        except PermissionError:
            if review_session is not None:
                raise
            out_dir = target_path.parent / "outputs"
            out_dir.mkdir(exist_ok=True)
            out_path = out_dir / out_path.name
            wb.save(out_path)
    except Exception:
        if review_session is not None:
            out_path.unlink(missing_ok=True)
        raise
    finally:
        wb.close()
        if wb.vba_archive is not None:
            wb.vba_archive.close()
    final_path = published_path if review_session is not None else out_path
    report["output"] = str(final_path)

    errors = validate_mod.validate(target_path, out_path, index, report["results"])
    report["validation_errors"] = errors
    if review_session is not None and errors:
        out_path.unlink(missing_ok=True)
        raise ValueError("فشل التحقق من المراجعة: " + "\n".join(errors))

    if hashlib.sha256(target_path.read_bytes()).hexdigest() != fingerprint:
        if review_session is not None:
            out_path.unlink(missing_ok=True)
        raise ValueError("الملف الأصلي اتغير أثناء التعبئة. أعد التشغيل.")
    report_suffixes = {} if desktop_output else {"report_json": ".report.json", "report_txt": ".report.txt"}
    report_files = {key: out_path.with_suffix(suffix) for key, suffix in report_suffixes.items()}
    try:
        if previous_report is not None:
            report["changes"] = review_changes(previous_report, out_path, report["results"])
        if report_files:
            report_files["report_json"].write_text(
                json.dumps(report, ensure_ascii=False, indent=2, default=str), encoding="utf-8"
            )
            report_files["report_txt"].write_text(render_report(report), encoding="utf-8")
    except Exception:
        if review_session is not None:
            for path in (out_path, *report_files.values()):
                path.unlink(missing_ok=True)
        raise
    if review_session is not None and desktop_output:
        try:
            out_path.replace(final_path)
        except PermissionError as exc:
            raise PermissionError("اتعذّر تحديث ملف الناتج. اقفله في إكسيل وجرّب تطبيق التغييرات تاني.") from exc
        finally:
            out_path.unlink(missing_ok=True)
    elif review_session is not None:
        destinations = [(report_files[key], final_path.with_suffix(suffix))
                        for key, suffix in report_suffixes.items()]
        destinations.append((out_path, final_path))
        moved = []
        try:
            for source, destination in destinations:
                source.rename(destination)
                moved.append(destination)
        except Exception:
            for path in moved:
                path.unlink(missing_ok=True)
            for source, _ in destinations:
                source.unlink(missing_ok=True)
            raise
    report.update({key: str(final_path.with_suffix(suffix)) for key, suffix in report_suffixes.items()})
    report["_review_session"] = {"index": copy.deepcopy(index),
                                 "fingerprint": fingerprint,
                                 "inputs": (building, zone, room)}
    return report


def review_changes(previous, output, results):
    previous_rows = {(r["sheet"], r["row"]): r for r in previous["results"]}
    changes = []
    before = load_workbook(previous["output"])
    try:
        after = load_workbook(output)
        try:
            headers_by_sheet = {}
            for row in results:
                sheet, number = row["sheet"], row["row"]
                old = previous_rows.get((sheet, number), {})
                old_id, new_id = old.get("manual_record_id"), row.get("manual_record_id")
                if old_id == new_id:
                    continue
                ws = after[sheet]
                if sheet not in headers_by_sheet:
                    headers_by_sheet[sheet] = wio.read_headers(ws, wio.detect_header_row(ws))
                selected = next(c for c in row["candidates"] if c["record_id"] == (new_id or old_id))
                for letter, header in headers_by_sheet[sheet].items():
                    prior = before[sheet][f"{letter}{number}"].value
                    current = ws[f"{letter}{number}"].value
                    if prior == current or (prior in (None, "") and current in (None, "")):
                        continue
                    kind = "added" if prior in (None, "") else "removed" if current in (None, "") else "changed"
                    changes.append(dict(sheet=sheet, row=number, element_id=row["element_id"],
                        family=row["family"], category=row.get("category"), field=header,
                        before=prior, after=current, kind=kind,
                        reference=selected["family"], source=selected["source"]))
        finally:
            after.close()
    finally:
        before.close()
    return changes


def preview_review(report, row, record_id):
    return preview_review_group(report, [row], record_id)[0][1]


def preview_review_group(report, rows, record_id):
    from contextlib import closing
    session = report["_review_session"]
    index = session["index"]
    groups = {}
    for row in rows:
        groups.setdefault(row["sheet"], []).append(row)
    previews = []
    with closing(load_workbook(report["target"])) as target, closing(load_workbook(report["output"])) as previous:
        for sheet, group in groups.items():
            ws = target[sheet]
            headers = wio.read_headers(ws, wio.detect_header_row(ws))
            mapping, _ = wio.map_columns(headers, list(index["columns"]))
            trial = {key: [] for key in ("column_summary", "unmapped_columns", "sheets_skipped")}
            trial["project_constants_applied"] = {}
            trial["_used_decisions"] = set()
            trial["_decisions"] = {(sheet, r["row"], r["element_id"]): record_id for r in group}
            numbers = [r["row"] for r in group]
            results = fill_sheet(ws, index, *session["inputs"], trial, numbers)
            reference = index["families"][record_id]["values"]
            for row in results:
                cells = []
                for letter, header in headers.items():
                    address = f"{letter}{row['row']}"
                    cells.append((header, previous[sheet][address].value, ws[address].value,
                                  row.get("blank_fields", {}).get(header, ""),
                                  reference.get(mapping.get(letter))))
                previews.append((row, cells))
    return previews


def render_report(report):
    lines = []
    lines.append("تقرير التعبئة")
    lines.append(f"تمت مراجعتها يدويًا: {report.get('reviewed', 0)}")
    for row in report["results"]:
        if row.get("manual_record_id"):
            selected = next(c for c in row["candidates"] if c["record_id"] == row["manual_record_id"])
            lines.append(f"اعتماد يدوي — {row['sheet']} / {row['row']}: {selected['family']} — {selected['source']}")
    if "changes" in report:
        lines.append(f"فرق الخلايا عن آخر ناتج: {len(report['changes'])}")
        for change in report["changes"]:
            lines.append(
                f"{change['family']} | {change['sheet']} / {change['row']} / {change['element_id']} "
                f"| {change['field']} | {change['before']!s} → {change['after']!s} "
                f"| {change['reference']} | {change['source']}")
    lines.append("=" * 50)
    lines.append(f"إجمالي الصفوف: {report['rows']}")
    lines.append(f"مطابقة مؤكدة: {report['high']}")
    lines.append(f"إجمالي المطابقات المتوسطة: {report['medium']}")
    lines.append(f"إجمالي المطابقات الغامضة: {report['ambiguous']}")
    lines.append(f"بلا مطابقة موثوقة، دون نقل بيانات العائلة: {report['no_match']}")
    lines.append("\nمصادر البيانات المستخدمة:")
    lines.extend(report["library_sources"])
    for name in report.get("library_skipped_files", []):
        lines.append(f"  تم تجاوز {name} — لا توجد صفوف مرجعية قابلة للمطابقة")
    for conflict in report.get("library_conflicts", []):
        lines.append(f"  تعارض في المكتبة: {conflict['family']} / {conflict['column']}")
        for entry in conflict["values"]:
            lines.append(f"    {entry['file']} / {entry['sheet']} / صف {entry['row']}: {entry['value']}")
    reason_labels = {
        "no_match": "لا توجد مطابقة موثوقة في المرجع",
        "manual_review": "المطابقة تحتاج مراجعة",
        "candidate_disagreement": "المرشحون لا يتفقون على قيمة واحدة",
        "library_conflict": "القيم المرجعية لهذا الحقل متعارضة وتحتاج مراجعة",
        "missing_reference_value": "القيمة غير موجودة أو غير موثوقة في سجل المرجع",
        "location_not_provided": "لم تُدخل بيانات الموقع",
        "missing_own_element_id": "رقم العنصر نفسه فاضي في الصف",
        "unmapped_column": "لا يوجد عمود مرجعي مطابق",
        "merged_cell": "خلية تابعة لدمج محفوظ دون تغيير",
        "unverified_instance_pattern": "لا يوجد نمط موثوق أو رقم عنصر لتوليد الوسم",
        "instance_value_not_transferable": "كود عنصر سابق لا يجوز نسخه إلى عنصر جديد",
    }
    lines.append("\nحالة أعمدة البيانات في الناتج:")
    for column in report["column_summary"]:
        lines.append(f"{column['sheet']} / {column['column']} / {column['header']}")
        lines.append(f"  خلايا بها بيانات: {column['populated']}، خلايا فارغة: {column['blank']}")
        for reason, count in column["reasons"].items():
            lines.append(f"  {reason_labels[reason]}: {count}")
    if report["constants"]:
        lines.append("")
        lines.append("الأعمدة ثابتة القيمة (اتطبقت على كل الصفوف):")
        for h, v in report["constants"].items():
            lines.append(f"  {h} = {v}")
    applied = report.get("project_constants_applied") or {}
    if applied:
        lines.append("")
        lines.append("ثوابت المشروع المنقولة من الفهرس المعتمد (اتطبقت على كل الصفوف):")
        for h, v in applied.items():
            lines.append(f"  {h} = {v}")
    medium_rows = [r for r in report["results"] if r["tier"] == "MEDIUM" and not r.get("manual_record_id")]
    if medium_rows:
        lines.append("")
        lines.append("صفوف متوسطة لم تُنقل إليها بيانات العائلة — راجعها:")
        for r in medium_rows:
            lines.append(f"  {r['sheet']} صف {r['row']}: {r['family']} "
                         f"(درجة {r['score']})")
    amb_rows = [r for r in report["results"] if r["tier"] == "AMBIGUOUS" and not r.get("manual_record_id")]
    if amb_rows:
        lines.append("")
        lines.append("صفوف غامضة — محتاجة قرارك:")
        for r in amb_rows:
            lines.append(f"  {r['sheet']} صف {r['row']}: {r['family']}")
            for c in r["candidates"]:
                lines.append(f"      مرشح: {c['family']} (درجة {c['score']})")
    nm_rows = [r for r in report["results"] if r["tier"] == "NO_MATCH"]
    if nm_rows:
        lines.append("")
        lines.append("صفوف غير موجودة في المكتبة:")
        for r in nm_rows:
            lines.append(f"  {r['sheet']} صف {r['row']}: {r['family']}")
    noted = [n for r in report["results"] for n in r["notes"]]
    if noted:
        lines.append("")
        lines.append("حقول اتسابت فاضية:")
        for n in sorted(set(noted)):
            lines.append(f"  {n}")
    if report["unmapped_columns"]:
        lines.append("")
        lines.append("أعمدة ملهاش مصدر موثوق (اتسابت زي ما هي):")
        for u in report["unmapped_columns"]:
            lines.append(f"  {u['sheet']}: {u['column']}")
    if report["sheets_skipped"]:
        lines.append("")
        lines.append("أوراق اتخطت:")
        for s in report["sheets_skipped"]:
            lines.append(f"  {s['sheet']}: {s['reason']}")
    lines.append("")
    if report["validation_errors"]:
        lines.append(f"التحقق فشل — {len(report['validation_errors'])} خطأ:")
        for e in report["validation_errors"][:30]:
            lines.append(f"  {e}")
    else:
        lines.append("التحقق: ناجح، كل الصفوف اتفحصت.")
    lines.append("")
    lines.append("الملف الناتج: " + report.get("output", ""))
    return "\n".join(lines)


def main():
    ap = argparse.ArgumentParser(description="Fill an empty schedule from the stored library")
    ap.add_argument("target")
    ap.add_argument("--building", default=None)
    ap.add_argument("--zone", default=None)
    ap.add_argument("--room", default=None)
    args = ap.parse_args()
    report = run(args.target, building=args.building, zone=args.zone, room=args.room)
    print(render_report(report))
    sys.exit(1 if report["validation_errors"] else 0)


if __name__ == "__main__":
    main()
