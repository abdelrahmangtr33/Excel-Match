"""Full per-row validation of the filled output before delivery.

Every check runs on EVERY row. A failing validation is a bug to fix,
never something to skip.
"""

import re
import sys
from pathlib import Path

from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parent))
import workbook_io as wio

TAG_VALUE_RE = re.compile(r"^[A-Za-z]{2,4}(?:-[A-Za-z0-9]+)+-.+$")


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

            # 2) constants present on every row
            for letter, h in const_letters.items():
                val = wio.get_cell(nws, row, letter)
                if str(val or "").strip() != index["constants"][h]:
                    errors.append(f"{nws.title} row {row}: constant {h} missing or wrong")

            # 2b) project constants travel with the approved library values,
            #     but a formula the engine must not touch stays exempt.
            for letter, h in project_const_letters.items():
                cell = nws[f"{letter}{row}"]
                if cell.data_type == "f":
                    continue
                if str(cell.value or "").strip() != index["project_constants"][h]:
                    errors.append(f"{nws.title} row {row}: project constant {h} missing or wrong")

            # 3) every family-specific value exists in the matched record
            rec = index["families"].get(res.get("record_id") or "")
            if res["tier"] in ("HIGH", "MEDIUM") and rec:
                for h, written in res["filled"].items():
                    lib_header = source_headers.get(h)
                    if lib_header in index["constants"] or h in res.get("generated", {}):
                        continue
                    if wio.column_role(h) in ("building_code", "zone", "room"):
                        continue
                    if str(rec["values"].get(lib_header, "")) != str(written):
                        errors.append(f"{nws.title} row {row}: {h} not from library")

            # 4) AMBIGUOUS / NO_MATCH rows carry no family-specific data
            if res["tier"] in ("AMBIGUOUS", "NO_MATCH") and res["filled"]:
                errors.append(f"{nws.title} row {row}: {res['tier']} row has filled values")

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

    orig_wb.close()
    out_wb.close()
    return errors
