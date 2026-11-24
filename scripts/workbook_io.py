"""Workbook reading, header detection, column mapping and safe writes.

All writes go through openpyxl on the original workbook object so sheets,
merges, widths, formats, freeze panes and filters stay untouched.
"""

import re

from openpyxl.utils import get_column_letter

MAX_HEADER_SCAN = 15

# Canonical header aliases -> role. Matching is done on the canonical form
# (lowercase, alphanumerics only), so "Element ID" == "ElementId".
ROLE_ALIASES = {
    "guid": "guid",
    "elementid": "element_id",
    "category": "category",
    "familyandtype": "family_and_type",
    "family": "family_and_type",
    "familytype": "family_and_type",
    "amabuildingcode": "building_code",
    "amaplanningzone": "zone",
    "amaoperationroomnumber": "room",
    "amaelementid": "ama_element_id",
    "amabimtag": "ama_bim_tag",
    "amaassetcode": "ama_asset_code",
    "amaactivityid": "ama_activity_id",
    "amacontractcode": "ama_contract_code",
    "amamodelnumber": "ama_model_number",
    "material": "material",
}


def canonical_header(name):
    return re.sub(r"[^a-z0-9]", "", str(name or "").lower())


def header_first_line(value):
    lines = str(value or "").strip().splitlines()
    first = lines[0].strip() if lines else ""
    return re.sub(r"\s+(?:String|Integer|Double|ElementId)\s+(?:Instance|Type)(?:\s+.+)?$",
                  "", first, flags=re.IGNORECASE)


def _is_metadata_cell(value):
    """Row-1 cells in these exports hold per-column JSON, not headers."""
    return str(value).lstrip().startswith("{")


def detect_header_row(ws):
    """First row whose fill density matches the data that follows it."""
    best_row, best_count = 1, 0
    for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, MAX_HEADER_SCAN)):
        recognized = {role for role in (
            column_role(header_first_line(c.value)) for c in row
            if c.value not in (None, "") and not _is_metadata_cell(c.value)) if role}
        # A lone "Family:" title cell above the real headers is not a header row.
        if "family_and_type" in recognized and len(recognized) >= 2:
            return row[0].row
    for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, MAX_HEADER_SCAN)):
        count = sum(1 for c in row
                    if c.value not in (None, "") and not _is_metadata_cell(c.value))
        if count > best_count:
            best_row, best_count = row[0].row, count
    if best_count == 0:
        return None
    for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, MAX_HEADER_SCAN)):
        count = sum(1 for c in row
                    if c.value not in (None, "") and not _is_metadata_cell(c.value))
        if count >= max(2, best_count * 0.5):
            return row[0].row
    return best_row


def read_headers(ws, header_row):
    """Map column letter -> first-line header text."""
    headers = {}
    for cell in ws[header_row]:
        if cell.value not in (None, "") and not _is_metadata_cell(cell.value):
            headers[cell.column_letter] = header_first_line(cell.value)
    return headers


def map_columns(target_headers, library_headers):
    """Map target column letter -> library header, by name never by position.

    Order: exact text -> canonical text -> role alias. Unmapped target
    columns are returned for the report and stay untouched.
    """
    lib_by_exact = {}
    lib_by_canon = {}
    for h in library_headers:
        lib_by_exact.setdefault(h, h)
        lib_by_canon.setdefault(canonical_header(h), h)

    mapping, unmapped = {}, []
    for letter, t_head in target_headers.items():
        if t_head in lib_by_exact:
            mapping[letter] = lib_by_exact[t_head]
            continue
        canon = canonical_header(t_head)
        if canon in lib_by_canon:
            mapping[letter] = lib_by_canon[canon]
            continue
        role = ROLE_ALIASES.get(canon)
        hit = None
        if role:
            for lh in library_headers:
                if ROLE_ALIASES.get(canonical_header(lh)) == role:
                    hit = lh
                    break
        if hit:
            mapping[letter] = hit
        else:
            unmapped.append(t_head)
    return mapping, unmapped


def column_role(header):
    return ROLE_ALIASES.get(canonical_header(header))


def merged_non_anchor_cells(ws):
    skip = set()
    for rng in ws.merged_cells.ranges:
        for row in ws.iter_rows(min_row=rng.min_row, max_row=rng.max_row,
                                min_col=rng.min_col, max_col=rng.max_col):
            for cell in row:
                if (cell.row, cell.column) != (rng.min_row, rng.min_col):
                    skip.add((cell.row, cell.column))
    return skip


def write_cell(ws, row, col_letter, value, skip_cells):
    """Write only plain, non-merged-anchor cells. Never touch formulas."""
    col_idx = ws[col_letter + "1"].column
    if (row, col_idx) in skip_cells:
        return False
    cell = ws.cell(row=row, column=col_idx)
    if cell.data_type == "f":
        return False
    cell.value = value
    if cell.data_type == "f":
        # Reference text beginning with "=" must stay text in the export.
        cell.data_type = "s"
    return True


def data_rows(ws, header_row):
    for row in range(header_row + 1, ws.max_row + 1):
        yield row


def get_cell(ws, row, col_letter):
    return ws[col_letter + str(row)].value


def col_letter_of(ws, col_idx):
    return get_column_letter(col_idx)
