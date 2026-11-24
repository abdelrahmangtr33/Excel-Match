"""Full per-row validation of the filled output before delivery.

Every check runs on EVERY row. A failing validation is a bug to fix,
never something to skip.
"""

import re
import sys
from pathlib import Path

from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parent))
import matchers
import workbook_io as wio

TAG_VALUE_RE = re.compile(r"^[A-Za-z]{2,4}(?:-[A-Za-z0-9]+)+-.+$")
LOCATION_ROLES = ("building_code", "zone", "room")


def candidate_records(index, res):
    """Records the engine was allowed to copy from, recomputed independently."""
    if res.get("manual_record_id") is not None:
        scored = matchers.classify(res["family"], index["families"])
        tier, _ = matchers.decide(scored)
        allowed = {rid for rid, _ in matchers.review_candidates(scored, tier)}
        chosen = res["manual_record_id"]
        if tier != res["tier"] or chosen not in allowed:
            return []
        return [index["families"][chosen]]
    if res["tier"] == "HIGH":
        rec = index["families"].get(res.get("record_id") or "")
        return [rec] if rec else []
    if res["tier"] == "AMBIGUOUS":
        scored = matchers.classify(res["family"], index["families"])
        return [index["families"][rid] for rid, _ in matchers.ambiguous_candidates(scored)]
    return []


def _sheet_views(path):
    wb = load_workbook(path)
    views = []
    for ws in wb.worksheets:
        if ws.sheet_state != "visible":
            continue
        header_row = wio.detect_header_row(ws)
        if header_row is None:
            continue
        headers = wio.read_headers(ws, header_row)
        views.append((ws, header_row, headers))
    return wb, views


def validate(original_path, output_path, index, fill_results):
    """Return list of error strings; empty list means the file is valid."""
    errors = []

    try:
        orig_wb, orig_views = _sheet_views(original_path)
    except Exception as exc:
        return [f"cannot re-open original: {exc}"]
    try:
        out_wb, out_views = _sheet_views(output_path)
    except Exception as exc:
        return [f"cannot re-open output: {exc}"]

    if [ws.title for ws, _, _ in orig_views] != [ws.title for ws, _, _ in out_views]:
        errors.append("sheet names changed")

    # Per-row results keyed by (sheet, row).
    results = {(r["sheet"], r["row"]): r for r in fill_results}

    for (ows, oheader, oheaders), (nws, nheader, nheaders) in zip(orig_views, out_views):
        mapping, _ = wio.map_columns(nheaders, list(index["columns"]))
        source_headers = {nheaders[l]: h for l, h in mapping.items()}
        id_letters = {l: h for l, h in nheaders.items()
                      if wio.column_role(h) in ("guid", "element_id", "category", "family_and_type")}
        const_letters = {l: h for l, h in mapping.items() if h in index["constants"]}
        project_const_letters = {l: h for l, h in mapping.items()
                                 if h in index.get("project_constants", {})
                                 and wio.column_role(nheaders[l]) not in ("building_code", "zone", "room")}
        asset_letter = next((l for l, h in nheaders.items()
                             if wio.column_role(h) == "ama_asset_code"), None)
        mirror_letter = next((l for l, h in nheaders.items()
                              if wio.column_role(h) == "ama_element_id"), None)
        own_elem_letter = next((l for l, h in nheaders.items()
                                if wio.column_role(h) == "element_id"), None)
        skip_cells = wio.merged_non_anchor_cells(nws)

        for row in wio.data_rows(nws, nheader):
            res = results.get((nws.title, row))
            if res is None:
                continue  # empty row, skipped by the engine as well

            # 1) identifiers unchanged vs the original file
            for letter in id_letters:
                before = wio.get_cell(ows, row, letter) if letter in oheaders else None
                after = wio.get_cell(nws, row, letter)
                if str(before or "") != str(after or ""):
                    errors.append(f"{nws.title} row {row}: identifier {nheaders[letter]} changed")

            # 2) constants present on every row (building fields are excluded)
            for letter, h in const_letters.items():
                if wio.column_role(nheaders[letter]) in LOCATION_ROLES:
                    continue
                cell = nws[f"{letter}{row}"]
                if cell.data_type == "f":
                    continue
                if str(cell.value or "").strip() != index["constants"][h]:
                    errors.append(f"{nws.title} row {row}: constant {h} missing or wrong")

            # 2b) project constants travel with the approved library values,
            #     but a formula the engine must not touch stays exempt.
            for letter, h in project_const_letters.items():
                cell = nws[f"{letter}{row}"]
                if cell.data_type == "f":
                    continue
                if str(cell.value or "").strip() != index["project_constants"][h]:
                    errors.append(f"{nws.title} row {row}: project constant {h} missing or wrong")

            # 3) every copied value is proven by the record(s) it came from
            if res["tier"] == "MEDIUM" and res["filled"] and not res.get("manual_record_id"):
                errors.append(f"{nws.title} row {row}: MEDIUM row was filled instead of reviewed")
            recs = candidate_records(index, res)
            if res.get("manual_record_id") is not None and not recs:
                errors.append(f"{nws.title} row {row}: invalid manual approval")
            if recs and res["filled"]:
                for h, written in res["filled"].items():
                    lib_header = source_headers.get(h)
                    if lib_header in index["constants"] \
                            or lib_header in index.get("project_constants", {}) \
                            or h in res.get("generated", {}):
                        continue
                    if wio.column_role(h) in LOCATION_ROLES:
                        continue
                    if not recs or any(str(r["values"].get(lib_header, "")) != str(written)
                                       for r in recs):
                        errors.append(f"{nws.title} row {row}: {h} not proven by the library")

            for letter, lib_header in mapping.items():
                role = wio.column_role(nheaders[letter])
                if role in ("guid", "element_id", "category", "family_and_type",
                            "ama_element_id", "ama_bim_tag") or role in LOCATION_ROLES:
                    continue
                if lib_header in index["constants"] or lib_header in index.get("project_constants", {}):
                    continue
                cell = nws[f"{letter}{row}"]
                if (row, cell.column) in skip_cells or ows[f"{letter}{row}"].data_type == "f":
                    continue
                values = [rec["values"].get(lib_header) for rec in recs]
                expected = values[0] if values else None
                if expected in (None, "") or any(value != expected for value in values):
                    before = wio.get_cell(ows, row, letter)
                    if cell.value != before and not (cell.value in (None, "") and before in (None, "")):
                        errors.append(f"{nws.title} row {row}: {nheaders[letter]} changed without library agreement")
                    continue
                if role == "ama_asset_code":
                    if str(expected).strip().upper() != "N/A":
                        continue
                    expected = "N/A"
                if cell.value != expected:
                    errors.append(f"{nws.title} row {row}: {nheaders[letter]} missing or wrong in saved output")

            # 4) NO_MATCH rows carry no family-specific data
            if res["tier"] == "NO_MATCH" and res["filled"]:
                errors.append(f"{nws.title} row {row}: NO_MATCH row has filled values")

            # 5) generated tags follow HEAD-<Element ID>
            for h, val in res.get("generated", {}).items():
                if not TAG_VALUE_RE.match(str(val)):
                    errors.append(f"{nws.title} row {row}: bad generated {h} {val!r}")

            # 6) no duplicated segment in AMA_AssetCode (e.g. X.100-X.100)
            if asset_letter:
                val = wio.get_cell(nws, row, asset_letter)
                if val:
                    segs = re.findall(r"[A-Za-z0-9]+\.\d+", str(val))
                    if len(segs) != len(set(segs)):
                        errors.append(f"{nws.title} row {row}: duplicated asset-code segment {val!r}")

            # 7) AMA_ElementID mirrors the row's own Element ID, unless the
            #    original file already carried a value worth preserving.
            if mirror_letter and own_elem_letter:
                cell = nws[f"{mirror_letter}{row}"]
                if (row, cell.column) not in skip_cells and cell.data_type != "f":
                    before = wio.get_cell(ows, row, mirror_letter) \
                        if mirror_letter in oheaders else None
                    own = wio.get_cell(ows, row, own_elem_letter)
                    if before not in (None, "") or own in (None, ""):
                        if str(before or "") != str(cell.value or ""):
                            errors.append(f"{nws.title} row {row}: "
                                          "existing AMA_ElementID changed")
                    elif cell.value != own:
                        errors.append(f"{nws.title} row {row}: "
                                      "AMA_ElementID must mirror the row's Element ID")

    orig_wb.close()
    out_wb.close()
    return errors
