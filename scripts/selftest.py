"""End-to-end self-test with a fabricated library and target.

Covers: cross-prefix hanger match, ballvalve with code/size noise, the
shared-boilerplate trap (Cap/Bend/Reducer), material conflict, duplicate
cores (ambiguous), a medium-confidence fill, constants on every row,
identifier preservation, and formatting preservation.

Run:  python scripts/selftest.py
Exit code 0 = all checks passed. Must pass after ANY change to matchers.py.
"""

import shutil
import sys
from pathlib import Path

from openpyxl import Workbook, load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parent))
import fill_engine
import onboard_library

RUN_DIR = Path(__file__).resolve().parent.parent / "tests" / "synthetic" / "run"

LIB_HEADERS = ["Family and Type", "Element ID", "Category", "Material",
               "AMA_ElementID", "AMA_AssetCode", "AMA_AirSupplyValue",
               "AMA_Activity_ID", "AMA_ContractCode", "AMA_ModelNumber"]

LIB_ROWS = [
    ["AMA-SP-PS-Hange-Unistrut-Support: Hanger", "L1001", "Mechanical", "Steel",
     "SPW-HS-1001", "N/A", "N/A", "ACT-10", "1TB.02017", "M-100"],
    ["ABT_WF_PA_BallValve_PRAHER.0001: ME-PA-BallValve63mm", "L1002", "Plumbing", "Brass",
     "SPW-PA-1002", "N/A", "N/A", "ACT-11", "1TB.02017", "M-200"],
    ["AMA-PD-PC-Cap - PVC - Sch 40 - DWV: Standard", "L1003", "Plumbing", "PVC",
     "SPW-PC-1003", "N/A", "N/A", "ACT-12", "1TB.02017", "M-300"],
    ["AMA-PD-PC-Bend - PVC - Sch 40 - DWV: Standard", "L1004", "Plumbing", "PVC",
     "SPW-PB-1004", "N/A", "N/A", "ACT-13", "1TB.02017", "M-301"],
    ["AMA-PD-PC-Reducer - PVC - Sch 40 - DWV: Standard", "L1005", "Plumbing", "PVC",
     "SPW-PR-1005", "N/A", "N/A", "ACT-14", "1TB.02017", "M-302"],
    ["Floor Finish - Granite: Standard", "L1006", "Finishes", "Granite",
     "SPW-FG-1006", "N/A", "N/A", "ACT-15", "1TB.02017", "M-400"],
    ["Floor Finish - Marble: Standard", "L1007", "Finishes", "Marble",
     "SPW-FM-1007", "N/A", "N/A", "ACT-16", "1TB.02017", "M-401"],
    ["Duct Silencer - Rectangular - TypeA: Standard", "L1008", "Mechanical", "GI",
     "SPW-DA-1008", "N/A", "N/A", "ACT-17", "1TB.02017", "M-500"],
    ["Duct Silencer - Rectangular - TypeB: Standard", "L1009", "Mechanical", "GI",
     "SPW-DB-1009", "N/A", "N/A", "ACT-18", "1TB.02017", "M-501"],
    ["Air Diffuser - Square: Standard", "L1010", "Mechanical", "Aluminium",
     "SPW-AD-1010", "N/A", "N/A", "ACT-19", "1TB.02017", "M-600"],
]

# Target: shuffled column order, one extra column, AMA_ModelNumber missing.
TGT_HEADERS = ["Element ID", "Family and Type", "Extra Notes", "Category",
               "AMA_AirSupplyValue", "AMA_ElementID", "AMA_AssetCode",
               "AMA_Activity_ID", "AMA_ContractCode"]

TGT_ROWS = [
    ["T-001", "AMA-SP-PS-C-CLAMP: Hanger", None, "Mechanical"],
    ["T-002", "ABT_WF_XX_BallValve_CHINA.0009: ME-PA-BallValve50mm", None, "Plumbing"],
    ["T-003", "XX-Reducer - PVC - Sch 40 - DWV: Standard", None, "Plumbing"],
    ["T-004", "Floor Finish - Granite: Standard", None, "Finishes"],
    ["T-005", "Totally Alien Widget: Quantum", None, "Other"],
    ["T-006", "AMA-PD-PC-Tee - PVC - Sch 40 - DWV: Standard", None, "Plumbing"],
    ["T-007", "Duct Silencer - Rectangular - TypeC: Standard", None, "Mechanical"],
    ["T-008", "Air Diffusor - Square: Standard", None, "Mechanical"],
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
}


def build_library(path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Schedule A"
    ws.append(LIB_HEADERS)
    for row in LIB_ROWS:
        ws.append(row)
    wb.save(path)
    wb.close()


def build_target(path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Target Sheet"
    ws.merge_cells("A1:H1")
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
    check("constant detected", index["constants"].get("AMA_AirSupplyValue") == "N/A",
          str(index["constants"]))
    check("material not constant", "Material" not in index["constants"])
    check("no value conflicts", not conflicts, str(conflicts[:3]))
    check("duct core duplicated", "duct" in index["duplicate_cores"])

    report = fill_engine.run(tgt_path, index_path=RUN_DIR / "index.json")

    by_id = {}
    for res in report["results"]:
        out_wb = load_workbook(report["output"])
        ws = out_wb[res["sheet"]]
        elem_col = TGT_HEADERS.index("Element ID") + 1
        by_id[ws.cell(row=res["row"], column=elem_col).value] = res
        out_wb.close()

    for tid, (tier, fam) in EXPECTED.items():
        res = by_id.get(tid)
        ok = res and res["tier"] == tier
        if fam and res:
            rec = index["families"].get(res["record_id"] or "")
            ok = ok and rec and rec["family_and_type_raw"] == fam
        check(f"{tid} tier={tier}", ok,
              f"got {res['tier'] if res else None} -> "
              f"{index['families'].get(res['record_id'] or '', {}).get('family_and_type_raw') if res else None}")

    out_wb = load_workbook(report["output"])
    ws = out_wb["Target Sheet"]
    const_col = TGT_HEADERS.index("AMA_AirSupplyValue") + 1
    ama_col = TGT_HEADERS.index("AMA_ElementID") + 1
    asset_col = TGT_HEADERS.index("AMA_AssetCode") + 1
    act_col = TGT_HEADERS.index("AMA_Activity_ID") + 1

    check("constants on all rows",
          all(ws.cell(row=r["row"], column=const_col).value == "N/A"
              for r in report["results"]))
    r1 = by_id["T-001"]
    check("AMA_ElementID generated",
          ws.cell(row=r1["row"], column=ama_col).value == "SPW-HS-T-001",
          str(ws.cell(row=r1["row"], column=ama_col).value))
    check("activity id copied for HIGH",
          ws.cell(row=r1["row"], column=act_col).value == "ACT-10")
    check("asset code N/A for matched",
          ws.cell(row=r1["row"], column=asset_col).value == "N/A")
    r5 = by_id["T-005"]
    check("NO_MATCH row has no family data",
          ws.cell(row=r5["row"], column=act_col).value in (None, ""))
    r7 = by_id["T-007"]
    check("AMBIGUOUS row has no family data",
          ws.cell(row=r7["row"], column=act_col).value in (None, ""))
    r8 = by_id["T-008"]
    check("MEDIUM row filled and flagged",
          ws.cell(row=r8["row"], column=act_col).value == "ACT-19"
          and report["medium"] == 1)

    check("identifiers unchanged",
          ws.cell(row=r1["row"], column=2).value == "AMA-SP-PS-C-CLAMP: Hanger")
    check("sheet name preserved", out_wb.sheetnames == ["Target Sheet"])
    check("column width preserved", ws.column_dimensions["B"].width == 55)
    check("freeze panes preserved", ws.freeze_panes == "A3")
    out_wb.close()

    check("validation clean", not report["validation_errors"],
          str(report["validation_errors"][:5]))

    print()
    if failures:
        print(f"الاختبار الذاتي فشل في {len(failures)} حالة")
        sys.exit(1)
    print("الاختبار الذاتي نجح بالكامل")


if __name__ == "__main__":
    main()
