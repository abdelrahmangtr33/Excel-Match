"""End-to-end self-test with a fabricated library and target.

Covers: cross-prefix hanger match, ballvalve with code/size noise, the
shared-boilerplate trap (Cap/Bend/Reducer), material conflict, duplicate
cores (ambiguous), a medium-confidence fill, neutral vs project constants,
sparse columns excluded from constants, verified tag generation into
AMA_BIM_Tag, identifier preservation, and formatting preservation.

Run:  python scripts/selftest.py
Exit code 0 = all checks passed. Must pass after ANY change to matchers.py.
"""

import shutil
import sys
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parent))
import fill_engine
import onboard_library

RUN_DIR = Path(__file__).resolve().parent.parent / "tests" / "synthetic" / "run"

LIB_HEADERS = ["Family and Type", "Element ID", "Category", "Material",
               "AMA_BIM_Tag", "AMA_ElementID", "AMA_AssetCode",
               "AMA_AirSupplyValue", "AMA_Activity_ID", "AMA_ContractCode",
               "AMA_ModelNumber", "AMA_Planning_Zone",
               "Classification.OmniClass.22.Number", "AMA_BuildingCode", "AMA_OSM_Element"]

MODEL_NO = "1TB02017-017C51-ABT-N3-ZZ-MOD-SP-00001"


def lib_row(fam, eid, cat, mat, tag_head, act, cls=None):
    return [fam, eid, cat, mat, f"{tag_head}-{eid}", str(abs(hash(eid)) % 10**7),
            "N/A", "N/A", act, "017C51", MODEL_NO, "Zone-04", cls, "N/A", "Yes"]


LIB_ROWS = [
    lib_row("AMA-SP-PS-Hange-Unistrut-Support: Hanger", "L1001", "Mechanical", "Steel", "SPW-HS", "ACT-10"),
    lib_row("ABT_WF_PA_BallValve_PRAHER.0001: ME-PA-BallValve63mm", "L1002", "Plumbing", "Brass", "SPW-PA", "ACT-11", cls="22-22 05 23"),
    lib_row("AMA-PD-PC-Cap - PVC - Sch 40 - DWV: Standard", "L1003", "Plumbing", "PVC", "SPW-PC", "ACT-12"),
    lib_row("AMA-PD-PC-Bend - PVC - Sch 40 - DWV: Standard", "L1004", "Plumbing", "PVC", "SPW-PB", "ACT-13"),
    lib_row("AMA-PD-PC-Reducer - PVC - Sch 40 - DWV: Standard", "L1005", "Plumbing", "PVC", "SPW-PR", "ACT-14"),
    lib_row("Floor Finish - Granite: Standard", "L1006", "Finishes", "Granite", "SPW-FG", "ACT-15"),
    lib_row("Floor Finish - Marble: Standard", "L1007", "Finishes", "Marble", "SPW-FM", "ACT-16"),
    lib_row("Duct Silencer - Rectangular - TypeA: Standard", "L1008", "Mechanical", "GI", "SPW-DA", "ACT-17"),
    lib_row("Duct Silencer - Rectangular - TypeB: Standard", "L1009", "Mechanical", "GI", "SPW-DB", "ACT-18"),
    lib_row("Air Diffuser - Square: Standard", "L1010", "Mechanical", "Aluminium", "SPW-AD", "ACT-19"),
    # Exact-match regression: shares the core "casework" with other families, so a
    # perfect library match must still win instead of being called ambiguous.
    lib_row("Casework 21: Casework 31", "L1011", "Finishes", "Wood", "SPW-CW", "ACT-20"),
    lib_row("ABT_WF_CA_Casework 32: Casework 32", "L1012", "Finishes", "Wood", "SPW-CW", "ACT-21"),
]

# Target: shuffled column order, one extra column, AMA_ModelNumber missing.
TGT_HEADERS = ["Element ID", "Family and Type", "Extra Notes", "Category",
               "AMA_AirSupplyValue", "AMA_BIM_Tag", "AMA_ElementID",
               "AMA_AssetCode", "AMA_Activity_ID", "AMA_ContractCode",
               "AMA_Planning_Zone", "Material", "Classification.OmniClass.22.Number"]

TGT_ROWS = [
    ["T-001", "AMA-SP-PS-C-CLAMP: Hanger", None, "Mechanical"],
    ["T-002", "ABT_WF_XX_BallValve_CHINA.0009: ME-PA-BallValve50mm", None, "Plumbing"],
    ["T-003", "XX-Reducer - PVC - Sch 40 - DWV: Standard", None, "Plumbing"],
    ["T-004", "Floor Finish - Granite: Standard", None, "Finishes"],
    ["T-005", "Totally Alien Widget: Quantum", None, "Other"],
    ["T-006", "AMA-PD-PC-Tee - PVC - Sch 40 - DWV: Standard", None, "Plumbing"],
    ["T-007", "Duct Silencer - Rectangular - TypeC: Standard", None, "Mechanical"],
    ["T-008", "Air Diffusor - Square: Standard", None, "Mechanical"],
    ["T-009", "ABT_WF_CA_Casework 32: Casework 32", None, "Finishes"],
]

EXPECTED = {
    "T-001": ("HIGH", "AMA-SP-PS-Hange-Unistrut-Support: Hanger"),
    "T-002": ("HIGH", "ABT_WF_PA_BallValve_PRAHER.0001: ME-PA-BallValve63mm"),
    "T-003": ("HIGH", "AMA-PD-PC-Reducer - PVC - Sch 40 - DWV: Standard"),
    "T-004": ("HIGH", "Floor Finish - Granite: Standard"),
    "T-005": ("NO_MATCH", None),
    "T-006": ("NO_MATCH", None),
    "T-007": ("AMBIGUOUS", None),
    "T-008": ("MEDIUM", "Air Diffuser - Square: Standard"),
    "T-009": ("HIGH", "ABT_WF_CA_Casework 32: Casework 32"),
}


def build_library(path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Schedule A"
    ws.append(['{"meta":"json"}'] * len(LIB_HEADERS))  # metadata row like real exports
    ws.append(LIB_HEADERS)
    for row in LIB_ROWS:
        ws.append(row)
    wb.save(path)
    wb.close()


def build_target(path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Target Sheet"
    ws.merge_cells("A1:K1")
    ws["A1"] = "Project schedule — title row"
    ws.append(TGT_HEADERS)
    for row in TGT_ROWS:
        ws.append(row + [None] * (len(TGT_HEADERS) - len(row)))
    ws.column_dimensions["B"].width = 55
    ws.freeze_panes = "A3"
    wb.save(path)
    wb.close()


def main():
    if RUN_DIR.exists():
        shutil.rmtree(RUN_DIR)
    lib_dir = RUN_DIR / "library"
    lib_dir.mkdir(parents=True)
    lib_path = lib_dir / "lib.xlsx"
    tgt_path = RUN_DIR / "target.xlsx"
    build_library(lib_path)
    build_target(tgt_path)

    failures = []

    def check(name, cond, detail=""):
        print(("PASS " if cond else "FAIL ") + name + (f" — {detail}" if detail and not cond else ""))
        if not cond:
            failures.append(name)

    index, conflicts = onboard_library.build_index(lib_dir, RUN_DIR / "index.json")
    check("neutral constant detected", index["constants"].get("AMA_AirSupplyValue") == "N/A",
          str(index["constants"]))
    check("zone is a building field, never a library constant",
          "AMA_Planning_Zone" not in index["constants"]
          and "AMA_Planning_Zone" not in index["project_constants"]
          and index["columns"]["AMA_Planning_Zone"]["kind"] == "building")
    check("model number is project constant", index["project_constants"].get("AMA_ModelNumber") == MODEL_NO)
    check("sparse column not constant",
          "Classification.OmniClass.22.Number" not in index["constants"]
          and "Classification.OmniClass.22.Number" not in index["project_constants"])
    check("material not constant", "Material" not in index["constants"])
    check("no value conflicts", not conflicts, str(conflicts[:3]))
    check("silencer core duplicated", "silencer" in index["duplicate_cores"])

    report = fill_engine.run(tgt_path, index_path=RUN_DIR / "index.json")

    out_wb = load_workbook(report["output"])
    ws = out_wb["Target Sheet"]

    def col(name):
        return TGT_HEADERS.index(name) + 1

    by_id = {}
    for res in report["results"]:
        by_id[ws.cell(row=res["row"], column=col("Element ID")).value] = res

    for tid, (tier, fam) in EXPECTED.items():
        res = by_id.get(tid)
        ok = res and res["tier"] == tier
        if fam and res and res["record_id"]:
            rec = index["families"].get(res["record_id"] or "")
            ok = ok and rec and rec["family_and_type_raw"] == fam
        check(f"{tid} tier={tier}", ok,
              f"got {res['tier'] if res else None} -> "
              f"{index['families'].get(res['record_id'] or '', {}).get('family_and_type_raw') if res else None}")

    expected_materials = {"T-001": "Steel", "T-002": "Brass", "T-003": "PVC",
                          "T-004": "Granite", "T-005": None, "T-006": None,
                          "T-007": "GI", "T-008": None, "T-009": "Wood"}
    for tid, material in expected_materials.items():
        res = by_id[tid]
        check(f"{tid} saved material", ws.cell(res["row"], col("Material")).value == material)
        check(f"{tid} reported material", res["filled"].get("Material") == material)
    check("sparse classification copied only to matching family",
          all(ws.cell(res["row"], col("Classification.OmniClass.22.Number")).value
              == ("22-22 05 23" if tid == "T-002" else None)
              for tid, res in by_id.items()))

    r1 = by_id["T-001"]
    check("constants on all rows",
          all(ws.cell(row=r["row"], column=col("AMA_AirSupplyValue")).value == "N/A"
              for r in report["results"]))
    check("tag generated in AMA_BIM_Tag",
          ws.cell(row=r1["row"], column=col("AMA_BIM_Tag")).value == "SPW-HS-T-001",
          str(ws.cell(row=r1["row"], column=col("AMA_BIM_Tag")).value))
    check("AMA_ElementID mirrors the row's Element ID",
          ws.cell(row=r1["row"], column=col("AMA_ElementID")).value == "T-001",
          str(ws.cell(row=r1["row"], column=col("AMA_ElementID")).value))
    check("activity id copied from the matched family",
          ws.cell(row=r1["row"], column=col("AMA_Activity_ID")).value == "ACT-10")
    check("asset code N/A for matched",
          ws.cell(row=r1["row"], column=col("AMA_AssetCode")).value == "N/A")
    check("zone stays blank without user input",
          ws.cell(row=r1["row"], column=col("AMA_Planning_Zone")).value in (None, ""))
    check("contract code copied from the approved project constants",
          ws.cell(row=r1["row"], column=col("AMA_ContractCode")).value == "017C51")

    r5 = by_id["T-005"]
    check("NO_MATCH row has no family data",
          ws.cell(row=r5["row"], column=col("AMA_BIM_Tag")).value in (None, ""))
    r7 = by_id["T-007"]
    check("AMBIGUOUS row keeps only what its candidates agree on",
          ws.cell(row=r7["row"], column=col("AMA_BIM_Tag")).value in (None, "")
          and ws.cell(row=r7["row"], column=col("Material")).value == "GI")
    r8 = by_id["T-008"]
    check("MEDIUM row left blank for review",
          ws.cell(row=r8["row"], column=col("Material")).value in (None, "")
          and ws.cell(row=r8["row"], column=col("AMA_BIM_Tag")).value in (None, "")
          and report["medium"] == 1
          and any("manual review" in n for n in r8["notes"]))

    check("identifiers unchanged",
          ws.cell(row=r1["row"], column=2).value == "AMA-SP-PS-C-CLAMP: Hanger")
    check("sheet name preserved", out_wb.sheetnames == ["Target Sheet"])
    check("column width preserved", ws.column_dimensions["B"].width == 55)
    check("freeze panes preserved", ws.freeze_panes == "A3")
    out_wb.close()

    check("validation clean", not report["validation_errors"],
          str(report["validation_errors"][:5]))

    suite = unittest.defaultTestLoader.discover(
        str(Path(__file__).resolve().parent.parent / "tests"), pattern="test_fill_engine.py")
    result = unittest.TextTestRunner(stream=sys.stdout, verbosity=1).run(suite)
    check("extended safety tests", result.testsRun > 0 and result.wasSuccessful())

    print()
    if failures:
        print(f"الاختبار الذاتي فشل في {len(failures)} حالة")
        sys.exit(1)
    print("الاختبار الذاتي نجح بالكامل")


if __name__ == "__main__":
    main()
