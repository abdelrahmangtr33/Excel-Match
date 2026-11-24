import hashlib
import json
import sys
import tempfile
import unittest
from contextlib import closing
from copy import deepcopy
from datetime import datetime
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
import fill_engine
import matchers
import onboard_library
import selftest
import validate
import workbook_io as wio


class FillEngineSafetyTests(unittest.TestCase):
    def setUp(self):
        directory = tempfile.TemporaryDirectory(prefix="excel-fill-tests-")
        self.addCleanup(directory.cleanup)
        self.root = Path(directory.name)
        self.library = self.root / "library"
        self.library.mkdir()
        self.library_path = self.library / "library.xlsx"
        self.target = self.root / "target.xlsx"
        self.index_path = self.root / "index.json"
        selftest.build_library(self.library_path)
        selftest.build_target(self.target)
        self.headers = selftest.TGT_HEADERS + ["AMA_BuildingCode", "AMA_OperationRoomNumber", "GUID"]
        self.columns = {name: get_column_letter(i) for i, name in enumerate(self.headers, 1)}
        with closing(load_workbook(self.target)) as wb:
            ws = wb["Target Sheet"]
            for col, name in enumerate(self.headers, 1):
                ws.cell(2, col, name)
            for row in range(3, 12):
                ws[self.address("GUID", row)] = f"target-guid-{row}"
            wb.save(self.target)
        self.rebuild_index()

    def address(self, header, row=3):
        return f"{self.columns[header]}{row}"

    def rebuild_index(self):
        self.index, conflicts = onboard_library.build_index(self.library, self.index_path)
        self.assertEqual(conflicts, [])

    def set_cells(self, path, cells):
        with closing(load_workbook(path)) as wb:
            for address, value in cells.items():
                wb.active[address] = value
            wb.save(path)

    def run_fill(self, **kwargs):
        report = fill_engine.run(self.target, index_path=self.index_path, **kwargs)
        self.assertEqual(report["validation_errors"], [])
        return report

    def validate_corruption(self, report, cells, results):
        corrupted = self.root / "corrupted.xlsx"
        with closing(load_workbook(report["output"])) as wb:
            for address, value in cells.items():
                wb["Target Sheet"][address] = value
            wb.save(corrupted)
        return validate.validate(self.target, corrupted, self.index, results)

    def test_formula_like_reference_text_remains_plain_text(self):
        value = "=1+2"
        with closing(load_workbook(self.target)) as workbook:
            self.assertTrue(wio.write_cell(workbook.active, 3, self.columns["Material"], value, set()))
            workbook.save(self.target)
        with closing(load_workbook(self.target)) as workbook:
            cell = workbook.active[self.address("Material")]
            self.assertEqual(cell.value, value)
            self.assertEqual(cell.data_type, "s")

    def test_validator_rejects_changed_formula_and_saved_tag(self):
        formula = self.address("Material", 3)
        tag = self.address("AMA_BIM_Tag", 4)
        self.set_cells(self.target, {formula: "=1+2"})
        result = self.run_fill()
        errors = self.validate_corruption(result, {formula: 3, tag: "SPW-HS-WRONG"}, result["results"])
        self.assertTrue(any("formula changed" in error for error in errors), errors)
        self.assertTrue(any("generated tag differs" in error for error in errors), errors)

    def test_review_save_failure_removes_partial_workbook_and_can_retry(self):
        initial = self.run_fill()
        session = initial["_review_session"]
        original_save = Workbook.save

        def fail_after_writing(wb, filename):
            if Path(filename).name.startswith(".review-"):
                Path(filename).write_bytes(b"partial")
                raise OSError("disk full")
            return original_save(wb, filename)

        with patch.object(Workbook, "save", fail_after_writing):
            with self.assertRaisesRegex(OSError, "disk full"):
                self.run_fill(review_session=session)
        self.assertEqual(list(self.root.glob(".review-*")), [])
        self.assertTrue(Path(self.run_fill(review_session=session)["output"]).is_file())

    def test_desktop_review_updates_the_filled_workbook_after_a_locked_output(self):
        blocked = self.target.with_name("target_filled.xlsx")
        blocked.write_bytes(b"original destination is busy")
        original_save = Workbook.save

        def save_with_lock(workbook, filename):
            if Path(filename) == blocked:
                raise PermissionError("File in use")
            return original_save(workbook, filename)

        with patch.object(Workbook, "save", save_with_lock):
            report = self.run_fill(desktop_output=True)
        output = Path(report["output"])
        self.assertEqual(output, self.root / "outputs" / blocked.name)
        baseline = output.read_bytes()
        row = next(r for r in report["results"] if r["tier"] == "MEDIUM")
        decisions = {(row["sheet"], row["row"], row["element_id"]): row["candidates"][0]["record_id"]}
        review = dict(desktop_output=True, review_session=report["_review_session"],
                      previous_report=report, decisions=decisions)
        with patch.object(Path, "replace", side_effect=PermissionError("File in use")):
            with self.assertRaisesRegex(PermissionError, "اقفله في إكسيل"):
                self.run_fill(**review)
        self.assertEqual(output.read_bytes(), baseline)
        self.assertEqual(list(output.parent.iterdir()), [output])
        result = self.run_fill(**review)
        self.assertEqual(Path(result["output"]), output)
        self.assertTrue(result["changes"])
        self.assertEqual(list(output.parent.iterdir()), [output])
        self.assertEqual(blocked.read_bytes(), b"original destination is busy")

    def test_macro_enabled_input_preserves_vba_in_normal_and_reviewed_exports(self):
        from zipfile import ZipFile
        macro_target = self.target.with_suffix(".xlsm")
        # A synthetic VBA archive member tests preservation without executable code.
        vba = b"synthetic VBA payload"
        with ZipFile(self.target) as source, ZipFile(macro_target, "w") as target:
            for member in source.namelist():
                data = source.read(member)
                if member == "[Content_Types].xml":
                    data = data.replace(b"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
                                        b"application/vnd.ms-excel.sheet.macroEnabled.main+xml")
                target.writestr(member, data)
            target.writestr("xl/vbaProject.bin", vba)
        initial = fill_engine.run(macro_target, index_path=self.index_path)
        reviewed = fill_engine.run(macro_target, review_session=initial["_review_session"], previous_report=initial)
        for report in (initial, reviewed):
            path = Path(report["output"])
            self.assertEqual(path.suffix, ".xlsm")
            with ZipFile(path) as output:
                self.assertEqual(output.read("xl/vbaProject.bin"), vba)
            self.assertFalse(report["validation_errors"])

    def test_medium_review_records_added_removed_and_unchanged_cells(self):
        base = self.run_fill()
        row = next(r for r in base["results"] if r["tier"] == "MEDIUM")
        key = (row["sheet"], row["row"], row["element_id"])
        decisions = {key: row["candidates"][0]["record_id"]}
        session = base["_review_session"]
        result = self.run_fill(review_session=session, decisions=decisions, previous_report=base)
        self.assertTrue(result["changes"])
        self.assertEqual({c["row"] for c in result["changes"]}, {row["row"]})
        self.assertTrue(any(c["kind"] == "added" for c in result["changes"]))
        repeat = self.run_fill(review_session=session, decisions=decisions, previous_report=result)
        self.assertEqual(repeat["changes"], [])
        reset = self.run_fill(review_session=session, decisions={}, previous_report=result)
        self.assertTrue(any(c["kind"] == "removed" for c in reset["changes"]))
        with closing(load_workbook(reset["output"])) as wb:
            self.assertIsNone(wb[row["sheet"]][self.address("Material", row["row"])].value)

    def test_manual_review_transfers_different_values_and_can_be_revoked(self):
        report = self.run_fill()
        row = next(r for r in report["results"] if r["tier"] == "AMBIGUOUS")
        key = (row["sheet"], row["row"], row["element_id"])
        session = report["_review_session"]
        for i, candidate in enumerate(row["candidates"]):
            session["index"]["families"][candidate["record_id"]]["values"]["Material"] = f"review-material-{i}"
        for i, candidate in enumerate(row["candidates"]):
            result = self.run_fill(review_session=session, decisions={key: candidate["record_id"]})
            with closing(load_workbook(result["output"])) as workbook:
                self.assertEqual(workbook[row["sheet"]][self.address("Material", row["row"])].value,
                                 f"review-material-{i}")
        result = self.run_fill(review_session=session, decisions={})
        self.assertEqual(result["reviewed"], 0)
        with closing(load_workbook(result["output"])) as workbook:
            self.assertIsNone(workbook[row["sheet"]][self.address("Material", row["row"])].value)

    def test_manual_review_selects_candidate_and_rejects_invalid_decisions(self):
        report = self.run_fill()
        row = next(r for r in report["results"] if r["tier"] == "AMBIGUOUS")
        key = (row["sheet"], row["row"], row["element_id"])
        session = report["_review_session"]
        for candidate in row["candidates"]:
            result = self.run_fill(review_session=session, decisions={key: candidate["record_id"]})
            self.assertEqual(result["reviewed"], 1)
            reviewed = next(r for r in result["results"] if r["row"] == row["row"])
            self.assertEqual(reviewed["manual_record_id"], candidate["record_id"])
            self.assertEqual(result["validation_errors"], [])
            self.assertIn("_reviewed", result["output"])
            self.assertTrue(fill_engine.preview_review(report, row, candidate["record_id"]))
        with self.assertRaises(ValueError):
            self.run_fill(review_session=session, decisions={key: "missing-record"})
        with self.assertRaises(ValueError):
            self.run_fill(review_session=session, decisions={("Missing", 999, ""): row["candidates"][0]["record_id"]})
        self.set_cells(self.target, {"C3": "changed"})
        with self.assertRaises(ValueError):
            self.run_fill(review_session=session, decisions={key: row["candidates"][0]["record_id"]})

    def test_high_rows_are_filled_medium_is_reviewed_and_ambiguous_keeps_agreement(self):
        before = hashlib.sha256(self.target.read_bytes()).digest()
        report = self.run_fill()
        # Row 9 is AMBIGUOUS between two duct silencers that agree on "GI".
        # Row 10 is MEDIUM, which the reference workflow leaves for review.
        expected = [(3, "Steel"), (4, "Brass"), (5, "PVC"), (6, "Granite"),
                    (7, None), (8, None), (9, "GI"), (10, None), (11, "Wood")]
        with closing(load_workbook(report["output"])) as wb:
            ws = wb["Target Sheet"]
            for row, material in expected:
                with self.subTest(row=row):
                    self.assertEqual(ws[self.address("Material", row)].value, material)
                    classification = "22-22 05 23" if row == 4 else None
                    self.assertEqual(ws[self.address("Classification.OmniClass.22.Number", row)].value,
                                     classification)
        self.assertEqual(report["results"][7]["tier"], "MEDIUM")
        self.assertEqual(report["results"][7]["filled"], {})
        self.assertTrue(any("manual review" in n for n in report["results"][7]["notes"]))
        self.assertEqual(report["results"][6]["tier"], "AMBIGUOUS")
        self.assertEqual(report["results"][6]["filled"]["Material"], "GI")
        self.assertEqual(hashlib.sha256(self.target.read_bytes()).digest(), before)

    def test_preserves_identifiers_existing_instance_values_and_extra_notes(self):
        self.set_cells(self.target, {
            "A3": "0001234567890123456789", "C3": "Keep this note",
            "G3": "0012345", "I3": "USER-ACTIVITY",
        })
        report = self.run_fill()
        protected = ["Element ID", "Family and Type", "Category", "GUID",
                     "Extra Notes"]
        with closing(load_workbook(self.target)) as source, closing(load_workbook(report["output"])) as output:
            for row in range(3, 12):
                for name in protected:
                    with self.subTest(row=row, column=name):
                        address = self.address(name, row)
                        self.assertEqual(output.active[address].value, source.active[address].value)
            self.assertEqual(output.active["G3"].value, "0012345")
            for row in range(4, 12):
                with self.subTest(row=row, column="AMA_ElementID"):
                    self.assertEqual(output.active[self.address("AMA_ElementID", row)].value,
                                     source.active[self.address("Element ID", row)].value)
            self.assertEqual(output.active["A3"].data_type, "s")
            self.assertEqual(output.active["F3"].value, "SPW-HS-0001234567890123456789")

    def test_user_location_inputs_are_written_on_matched_and_unmatched_rows(self):
        report = self.run_fill(building="B-09", zone="Z-02", room="R-003")
        with closing(load_workbook(report["output"])) as wb:
            for row in range(3, 12):
                for name, value in [("AMA_BuildingCode", "B-09"), ("AMA_Planning_Zone", "Z-02"),
                                    ("AMA_OperationRoomNumber", "R-003")]:
                    with self.subTest(row=row, column=name):
                        self.assertEqual(wb.active[self.address(name, row)].value, value)
                self.assertEqual(wb.active[self.address("AMA_ContractCode", row)].value, "017C51")

    def test_project_constants_from_the_index_are_written_to_every_row(self):
        report = self.run_fill()
        self.assertEqual(report["project_constants_applied"], {"AMA_ContractCode": "017C51"})
        with closing(load_workbook(report["output"])) as wb:
            for row in range(3, 12):
                tier = report["results"][row - 3]["tier"]
                with self.subTest(row=row, tier=tier):
                    self.assertEqual(wb.active[self.address("AMA_ContractCode", row)].value, "017C51")

    def test_library_location_values_stay_out_of_the_project_constant_transfer(self):
        report = self.run_fill()
        self.assertNotIn("AMA_Planning_Zone", report["project_constants_applied"])
        with closing(load_workbook(report["output"])) as wb:
            for row in range(3, 12):
                with self.subTest(row=row):
                    self.assertIsNone(wb.active[self.address("AMA_Planning_Zone", row)].value)
                    self.assertIsNone(wb.active[self.address("AMA_BuildingCode", row)].value)
                    self.assertIsNone(wb.active[self.address("AMA_OperationRoomNumber", row)].value)

    def test_user_zone_input_beats_the_library_project_constant(self):
        report = self.run_fill(zone="Z-02")
        with closing(load_workbook(report["output"])) as wb:
            self.assertEqual(wb.active[self.address("AMA_Planning_Zone", 3)].value, "Z-02")

    def test_activity_code_from_the_matched_family_is_transferred(self):
        report = self.run_fill()
        self.assertEqual(report["results"][0]["filled"]["AMA_Activity_ID"], "ACT-10")
        with closing(load_workbook(report["output"])) as wb:
            self.assertEqual(wb.active[self.address("AMA_Activity_ID", 3)].value, "ACT-10")

    def test_activity_transfer_accepts_export_metadata_header_variants(self):
        for header in ("AMA_Activity_ID\rString\rInstance\rData",
                       "AMA_Activity_ID String Instance Data",
                       "AMA_Activity_ID\nString\nInstance\nData"):
            with self.subTest(header=header):
                self.set_cells(self.target, {self.address("AMA_Activity_ID", 2): header})
                with closing(load_workbook(self.target)) as original:
                    saved_header = original.active[self.address("AMA_Activity_ID", 2)].value
                report = self.run_fill()
                with closing(load_workbook(report["output"])) as wb:
                    self.assertEqual(wb.active[self.address("AMA_Activity_ID")].value, "ACT-10")
                    self.assertEqual(wb.active[self.address("AMA_Activity_ID", 2)].value, saved_header)

    def test_sparse_header_is_not_replaced_by_a_denser_data_row(self):
        with closing(load_workbook(self.target)) as wb:
            for row in range(3, 12):
                for col in range(20, 60):
                    wb.active.cell(row, col, "User data without a heading")
            wb.save(self.target)
        report = self.run_fill()
        self.assertEqual(report["rows"], 9)
        with closing(load_workbook(report["output"])) as wb:
            self.assertEqual(wb.active[self.address("AMA_Activity_ID")].value, "ACT-10")
            self.assertEqual(wb.active["T3"].value, "User data without a heading")

    def test_numbered_types_keep_their_own_activity_codes(self):
        with closing(load_workbook(self.library_path)) as wb:
            for number in (1, 2):
                wb.active.append(selftest.lib_row(
                    f"Equipment: Type {number}", f"L200{number}", "Mechanical",
                    "Steel", "SPW-EQ", f"ACT-TYPE{number}"))
            wb.save(self.library_path)
        self.index, _ = onboard_library.build_index(self.library, self.index_path)
        self.set_cells(self.target, {"B3": "Equipment: Type 1", "B4": "Equipment: Type 2"})
        report = self.run_fill()
        with closing(load_workbook(report["output"])) as wb:
            self.assertEqual(wb.active[self.address("AMA_Activity_ID", 3)].value, "ACT-TYPE1")
            self.assertEqual(wb.active[self.address("AMA_Activity_ID", 4)].value, "ACT-TYPE2")
        self.assertEqual([r["score"] for r in report["results"][:2]], [100.0, 100.0])

    def test_same_sheet_name_in_second_reference_does_not_erase_first_headers(self):
        wb = Workbook()
        wb.active.title = "Schedule A"
        wb.active.append(["Family and Type", "Element ID", "Extra parameter"])
        wb.active.append(["Other device: Standard", "L9999", "Verified"])
        wb.save(self.library / "second.xlsx")
        wb.close()
        self.rebuild_index()
        report = self.run_fill()
        with closing(load_workbook(report["output"])) as wb:
            self.assertEqual(wb.active[self.address("AMA_Activity_ID")].value, "ACT-10")
        self.assertIn("Extra parameter", self.index["columns"])

    def test_equivalent_reference_headers_share_the_same_transfer_column(self):
        wb = Workbook()
        wb.active.title = "Other schedule"
        wb.active.append(["Family and Type", "Element ID", "ama activity id"])
        wb.active.append(["Different device: Standard", "L9999", "ACT-SECOND"])
        wb.save(self.library / "second.xlsx")
        wb.close()
        self.rebuild_index()
        self.set_cells(self.target, {"B3": "Different device: Standard"})
        report = self.run_fill()
        with closing(load_workbook(report["output"])) as wb:
            self.assertEqual(wb.active[self.address("AMA_Activity_ID")].value, "ACT-SECOND")

    def test_family_values_keep_their_source_data_types(self):
        self.set_cells(self.library_path, {"Q2": "AMA_Capacity", "Q3": 12.5})
        self.set_cells(self.target, {"Q2": "AMA_Capacity"})
        self.rebuild_index()
        report = self.run_fill()
        with closing(load_workbook(report["output"])) as wb:
            self.assertEqual(wb.active["Q3"].value, 12.5)
            self.assertEqual(wb.active["Q3"].data_type, "n")

    def test_activity_code_is_copied_without_trimming_source_text(self):
        self.set_cells(self.library_path, {"I3": " 0001-ACT "})
        self.rebuild_index()
        report = self.run_fill()
        with closing(load_workbook(report["output"])) as wb:
            self.assertEqual(wb.active[self.address("AMA_Activity_ID")].value, " 0001-ACT ")

    def test_compound_valve_name_transfers_activity_from_only_that_component(self):
        with closing(load_workbook(self.library_path)) as wb:
            for size in (75, 110):
                wb.active.append(selftest.lib_row(
                    f"ABT_WF_PA_Butterfly_Valve_UPVC_GF+: DN{size}", f"L{size}",
                    "Plumbing", "PVC", "SPW-BF", "ACT-BUTTERFLY"))
            wb.active.append(selftest.lib_row(
                "AMA-SP-PA-Solenoid-VALVE: Solenoidal Valve-32mm", "L0032",
                "Plumbing", "PVC", "SPW-SV", "ACT-SOLENOID"))
            wb.save(self.library_path)
        self.rebuild_index()
        self.set_cells(self.target, {
            "B3": "Plumbing_Valves_Astralpool-Fluidra_BUTTERFLY-VALVE: 32616-BUTTERFLY VALVE DN100"})
        report = self.run_fill()
        with closing(load_workbook(report["output"])) as wb:
            self.assertEqual(wb.active[self.address("AMA_Activity_ID")].value, "ACT-BUTTERFLY")
            self.assertEqual(wb.active[self.address("Material")].value, "PVC")

    def test_uv_component_is_not_discarded_as_a_project_prefix(self):
        with closing(load_workbook(self.library_path)) as wb:
            wb.active.append(selftest.lib_row(
                "ABT_UV-20_spa: ABT_UV Unit_RW", "L0030", "Mechanical",
                "Stainless Steel", "SPW-UV", "ACT-UV"))
            wb.save(self.library_path)
        self.rebuild_index()
        self.set_cells(self.target, {"B3": "ABT_UV_30: UV_340"})
        report = self.run_fill()
        with closing(load_workbook(report["output"])) as wb:
            self.assertEqual(wb.active[self.address("AMA_Activity_ID")].value, "ACT-UV")

    def test_folder_references_are_read_again_after_add_edit_and_remove(self):
        expected_input = self.target.read_bytes()
        saved_index = self.root / "index" / "library_index.json"
        saved_index.parent.mkdir()
        saved_index.write_bytes(self.index_path.read_bytes())
        original_index = saved_index.read_bytes()
        added = self.library / "supplement.xlsx"

        def check_fill(expected_material, expected_sources):
            report = fill_engine.run(self.target, skill_dir=self.root)
            self.assertEqual(report["library_sources"], expected_sources)
            self.assertEqual(report["validation_errors"], [])
            with closing(load_workbook(report["output"])) as wb:
                self.assertEqual(wb.active["L3"].value, "Steel")
                self.assertEqual(wb.active["L7"].value, expected_material)

        check_fill(None, ["library.xlsx"])
        with closing(Workbook()) as wb:
            wb.active.append(selftest.LIB_HEADERS)
            wb.active.append(selftest.lib_row("Totally Alien Widget: Quantum", "L2001",
                                              "Other", "Ceramic", "SPW-XX", "ACT-NEW"))
            wb.save(added)
        (self.library / "~$supplement.xlsx").write_text("Excel lock file", encoding="utf-8")
        check_fill("Ceramic", ["library.xlsx", "supplement.xlsx"])
        self.set_cells(added, {"D2": "Glass"})
        check_fill("Glass", ["library.xlsx", "supplement.xlsx"])
        added.unlink()
        check_fill(None, ["library.xlsx"])
        self.library_path.unlink()
        with self.assertRaisesRegex(SystemExit, "لا توجد ملفات مكتبة"):
            fill_engine.run(self.target, skill_dir=self.root)
        self.assertEqual(saved_index.read_bytes(), original_index)
        self.assertEqual(self.target.read_bytes(), expected_input)

    def test_selected_reference_file_overrides_stored_index_without_modifying_it(self):
        selected = self.root / "selected.xlsx"
        selftest.build_library(selected)
        self.set_cells(selected, {"I3": "SELECTED-ACTIVITY"})
        index_before = self.index_path.read_bytes()
        source_before = selected.read_bytes()
        report = self.run_fill(reference_path=selected)
        with closing(load_workbook(report["output"])) as wb:
            self.assertEqual(wb.active[self.address("AMA_Activity_ID")].value, "SELECTED-ACTIVITY")
        self.assertEqual(report["library_sources"], ["selected.xlsx"])
        self.assertEqual(self.index_path.read_bytes(), index_before)
        self.assertEqual(selected.read_bytes(), source_before)

    def test_missing_selected_reference_never_falls_back_to_the_stored_library(self):
        with self.assertRaises((FileNotFoundError, SystemExit)):
            fill_engine.run(self.target, index_path=self.index_path,
                            reference_path=self.root / "missing.xlsx")
        self.assertFalse(self.target.with_name("target_filled.xlsx").exists())

    def test_reference_with_date_cells_serializes_and_fills(self):
        selected = self.root / "dated.xlsx"
        selftest.build_library(selected)
        self.set_cells(selected, {"I3": "SELECTED-ACTIVITY", "P2": "Install_Date",
                                  "P3": datetime(2020, 1, 2)})
        report = self.run_fill(reference_path=selected)
        with closing(load_workbook(report["output"])) as wb:
            self.assertEqual(wb.active[self.address("AMA_Activity_ID")].value,
                             "SELECTED-ACTIVITY")
        index_path = self.root / "dated-index.json"
        index, _ = onboard_library.build_index(selected, index_path)
        reloaded = json.loads(index_path.read_text(encoding="utf-8"))
        self.assertEqual(index, reloaded)
        key = matchers.normalize("AMA-SP-PS-Hange-Unistrut-Support: Hanger")
        self.assertEqual(index["families"][key]["values"]["Install_Date"],
                         "2020-01-02T00:00:00")

    def test_preamble_family_label_does_not_steal_the_header_row(self):
        preamble = self.root / "preamble.xlsx"
        wb = Workbook()
        ws = wb.active
        ws.title = "Target Sheet"
        ws["A1"] = "Family:"
        ws["A3"] = "Family and Type"
        ws["B3"] = "AMA_Activity_ID"
        ws["A4"] = "AMA-SP-PS-Hange-Unistrut-Support: Hanger"
        wb.save(preamble)
        wb.close()
        with closing(load_workbook(preamble)) as wb:
            self.assertEqual(wio.detect_header_row(wb["Target Sheet"]), 3)
        report = fill_engine.run(preamble, index_path=self.index_path)
        self.assertEqual(report["validation_errors"], [])
        self.assertEqual(report["unmapped_columns"], [])
        with closing(load_workbook(report["output"])) as wb:
            self.assertEqual(wb["Target Sheet"]["B4"].value, "ACT-10")

    def test_sparse_two_column_header_still_detected(self):
        sparse = self.root / "sparse.xlsx"
        wb = Workbook()
        ws = wb.active
        ws["A1"] = "Family and Type"
        ws["B1"] = "Notes"
        ws["A2"] = "X: Y"
        ws["B2"] = "n"
        wb.save(sparse)
        wb.close()
        with closing(load_workbook(sparse)) as wb:
            self.assertEqual(wio.detect_header_row(wb.active), 1)

    def test_flattened_header_without_trailing_token_is_stripped(self):
        self.assertEqual(wio.header_first_line("AMA_Activity_ID String Instance"),
                         "AMA_Activity_ID")

    def test_ama_element_id_mirrors_the_rows_own_element_id_on_every_tier(self):
        report = self.run_fill()
        with closing(load_workbook(self.target)) as wb:
            own = {r: wb.active[self.address("Element ID", r)].value
                   for r in range(3, 12)}
        with closing(load_workbook(report["output"])) as wb:
            for res in report["results"]:
                with self.subTest(row=res["row"], tier=res["tier"]):
                    self.assertEqual(wb.active[self.address("AMA_ElementID", res["row"])].value,
                                     own[res["row"]])
                    self.assertEqual(res["mirrored"]["AMA_ElementID"], own[res["row"]])
        self.assertEqual(report["results"][4]["tier"], "NO_MATCH")
        self.assertEqual(report["results"][7]["tier"], "MEDIUM")

    def test_ama_element_id_preserves_existing_value_and_skips_blank_own(self):
        self.set_cells(self.target, {self.address("AMA_ElementID", 3): "KEEP-ME",
                                     self.address("Element ID", 4): None})
        report = self.run_fill()
        with closing(load_workbook(report["output"])) as wb:
            self.assertEqual(wb.active[self.address("AMA_ElementID", 3)].value, "KEEP-ME")
            self.assertEqual(wb.active[self.address("AMA_ElementID", 4)].value, None)
        self.assertEqual(report["results"][1]["blank_fields"]["AMA_ElementID"],
                         "missing_own_element_id")
        summary = next(c for c in report["column_summary"] if c["header"] == "AMA_ElementID")
        self.assertEqual(summary["reasons"].get("missing_own_element_id"), 1)

    def test_validator_detects_removed_or_wrong_mirror_value(self):
        report = self.run_fill()
        address = self.address("AMA_ElementID", 3)
        for bad in (None, "999"):
            with self.subTest(bad=bad):
                errors = self.validate_corruption(report, {address: bad}, report["results"])
                self.assertTrue(any("AMA_ElementID" in e for e in errors), errors)

    def test_constant_reference_identifiers_never_overwrite_target_identifiers(self):
        self.set_cells(self.library_path, {f"C{row}": "Mechanical" for row in range(3, 15)})
        self.rebuild_index()
        report = self.run_fill()
        with closing(load_workbook(report["output"])) as wb:
            self.assertEqual(wb.active[self.address("Category", 4)].value, "Plumbing")
        self.assertNotIn("Category", self.index["project_constants"])

    def test_report_counts_actual_activity_cells_and_explains_each_blank(self):
        report = self.run_fill()
        summary = next(c for c in report["column_summary"] if c["header"] == "AMA_Activity_ID")
        self.assertEqual(summary["populated"], 5)
        self.assertEqual(summary["blank"], 4)
        self.assertEqual(summary["reasons"], {
            "no_match": 2, "candidate_disagreement": 1, "manual_review": 1})
        self.assertEqual(report["results"][4]["blank_fields"]["AMA_Activity_ID"], "no_match")
        self.assertEqual(report["results"][6]["blank_fields"]["AMA_Activity_ID"], "candidate_disagreement")
        with closing(load_workbook(report["output"])) as wb:
            self.assertEqual(wb.sheetnames, ["Target Sheet"])
            self.assertEqual(wb.active.max_column, len(self.headers))

    def test_report_distinguishes_missing_reference_value_from_missing_location(self):
        self.set_cells(self.library_path, {"I3": None})
        self.rebuild_index()
        report = self.run_fill()
        missing = report["results"][0]["blank_fields"]
        self.assertEqual(missing["AMA_Activity_ID"], "missing_reference_value")
        self.assertEqual(missing["AMA_BuildingCode"], "location_not_provided")
        self.assertNotIn("AMA_ElementID", missing)
        self.assertEqual(report["results"][0]["mirrored"]["AMA_ElementID"], "T-001")

    def test_library_building_values_never_take_the_place_of_user_input(self):
        report = self.run_fill()
        self.assertNotIn("AMA_BuildingCode", self.index["constants"])
        self.assertNotIn("AMA_BuildingCode", self.index["project_constants"])
        with closing(load_workbook(report["output"])) as wb:
            for row in range(3, 12):
                with self.subTest(row=row):
                    self.assertIsNone(wb.active[self.address("AMA_BuildingCode", row)].value)

    def test_user_building_input_still_wins_over_the_library_placeholder(self):
        report = self.run_fill(building="B-09")
        with closing(load_workbook(report["output"])) as wb:
            for row in range(3, 12):
                with self.subTest(row=row):
                    self.assertEqual(wb.active[self.address("AMA_BuildingCode", row)].value, "B-09")

    def test_case_only_spelling_difference_still_counts_as_a_constant(self):
        library_cells = {"O2": "AMA_LeedElement"}
        for row in range(3, 15):
            library_cells[f"O{row}"] = "Yes" if row % 2 else "yes"
        self.set_cells(self.library_path, library_cells)
        self.set_cells(self.target, {"Q2": "AMA_LeedElement"})
        self.rebuild_index()
        self.assertEqual(self.index["constants"].get("AMA_LeedElement"), "Yes")
        report = self.run_fill()
        with closing(load_workbook(report["output"])) as wb:
            for row in range(3, 12):
                with self.subTest(row=row):
                    self.assertEqual(wb.active[f"Q{row}"].value, "Yes")

    def test_existing_project_constant_value_is_replaced_by_the_index_value(self):
        self.set_cells(self.target, {self.address("AMA_ContractCode"): "OTHER-PROJECT"})
        report = self.run_fill()
        with closing(load_workbook(report["output"])) as wb:
            self.assertEqual(wb.active[self.address("AMA_ContractCode", 3)].value, "017C51")
        self.assertIn("AMA_ContractCode", report["project_constants_applied"])
        self.assertNotIn("AMA_ContractCode", report["results"][0]["filled"])

    def test_formula_values_are_not_overwritten_or_reported_as_copies(self):
        cells = {self.address("Material"): '=IF(1=1,"Steel","")',
                 self.address("AMA_BIM_Tag"): '=CONCAT("USER-",A3)'}
        self.set_cells(self.target, cells)
        report = self.run_fill()
        with closing(load_workbook(report["output"])) as wb:
            for address, formula in cells.items():
                with self.subTest(cell=address):
                    self.assertEqual(wb.active[address].value, formula)
                    self.assertEqual(wb.active[address].data_type, "f")
        self.assertNotIn("Material", report["results"][0]["filled"])
        self.assertNotIn("AMA_BIM_Tag", report["results"][0]["generated"])

    def test_merged_non_anchor_is_skipped_but_anchor_is_filled(self):
        merged = f'{self.address("Material", 3)}:{self.address("Material", 4)}'
        with closing(load_workbook(self.target)) as wb:
            wb.active.merge_cells(merged)
            wb.save(self.target)
        report = self.run_fill()
        with closing(load_workbook(report["output"])) as wb:
            self.assertIn(merged, {str(r) for r in wb.active.merged_cells.ranges})
            self.assertEqual(wb.active[self.address("Material", 3)].value, "Steel")
            self.assertIsNone(wb.active[self.address("Material", 4)].value)
        self.assertNotIn("Material", report["results"][1]["filled"])
        self.assertEqual(report["results"][1]["filled"]["Classification.OmniClass.22.Number"], "22-22 05 23")

    def test_formatting_filters_and_validation_rules_survive_filling(self):
        with closing(load_workbook(self.target)) as wb:
            ws = wb.active
            cell = ws[self.address("Material")]
            cell.font = Font(name="Arial", bold=True, color="FF123456")
            cell.fill = PatternFill("solid", fgColor="FFEEDDCC")
            cell.number_format = "@"
            ws.row_dimensions[4].hidden = True
            ws.column_dimensions["C"].hidden = True
            ws.auto_filter.ref = "A2:P11"
            ws.print_area = "A1:P11"
            ws.print_title_rows = "1:2"
            rule = DataValidation(type="list", formula1='"Steel,Brass,PVC"')
            ws.add_data_validation(rule)
            rule.add("L3:L11")
            ws.conditional_formatting.add("L3:L11", CellIsRule(
                operator="equal", formula=['"Steel"'], fill=PatternFill("solid", fgColor="FF00FF00")))
            wb.save(self.target)
        report = self.run_fill()
        with closing(load_workbook(self.target)) as source, closing(load_workbook(report["output"])) as output:
            old, new = source.active, output.active
            self.assertEqual(new["L3"].value, "Steel")
            self.assertEqual(new["L3"].font.name, "Arial")
            self.assertTrue(new["L3"].font.bold)
            self.assertEqual(new["L3"].font.color.rgb, "FF123456")
            self.assertEqual(new["L3"].fill.patternType, "solid")
            self.assertEqual(new["L3"].fill.fgColor.rgb, "FFEEDDCC")
            self.assertEqual(new["L3"].number_format, "@")
            self.assertEqual(new.column_dimensions["B"].width, 55)
            self.assertEqual(new.freeze_panes, "A3")
            self.assertTrue(new.row_dimensions[4].hidden)
            self.assertTrue(new.column_dimensions["C"].hidden)
            self.assertEqual(new.auto_filter.ref, "A2:P11")
            self.assertEqual(new.print_area, old.print_area)
            self.assertEqual(new.print_title_rows, old.print_title_rows)
            self.assertEqual(new.data_validations, old.data_validations)
            self.assertEqual(list(new.conditional_formatting), list(old.conditional_formatting))
            for key in old.conditional_formatting:
                self.assertEqual(new.conditional_formatting[key], old.conditional_formatting[key])

    def test_skips_hidden_sheets_missing_headers_and_blank_family_rows(self):
        with closing(load_workbook(self.target)) as wb:
            hidden = wb.copy_worksheet(wb.active)
            hidden.title = "Hidden schedule"
            hidden.sheet_state = "hidden"
            wb.create_sheet("Empty")
            notes = wb.create_sheet("Notes")
            notes.append(["Heading", "Details"])
            notes.append(["Keep", "Unchanged"])
            wb["Target Sheet"]["A12"] = "No-family"
            wb["Target Sheet"]["C12"] = "Keep this row"
            wb.save(self.target)
        report = self.run_fill()
        self.assertEqual(report["rows"], 9)
        self.assertEqual({r["sheet"] for r in report["results"]}, {"Target Sheet"})
        self.assertEqual({s["sheet"] for s in report["sheets_skipped"]}, {"Empty", "Notes"})
        with closing(load_workbook(report["output"])) as wb:
            self.assertEqual(wb.sheetnames, ["Target Sheet", "Hidden schedule", "Empty", "Notes"])
            self.assertEqual(wb["Hidden schedule"].sheet_state, "hidden")
            self.assertIsNone(wb["Hidden schedule"]["E3"].value)
            self.assertIsNone(wb["Hidden schedule"]["L3"].value)
            self.assertEqual(wb["Notes"]["B2"].value, "Unchanged")
            self.assertIsNone(wb["Target Sheet"]["E12"].value)
            self.assertEqual(wb["Target Sheet"]["C12"].value, "Keep this row")

    def test_asset_codes_require_a_per_family_na_pattern(self):
        self.set_cells(self.library_path, {"G4": "DEVICE.200"})
        self.rebuild_index()
        self.assertNotIn("AMA_AssetCode", self.index["constants"])
        report = self.run_fill()
        with closing(load_workbook(report["output"])) as wb:
            self.assertEqual(wb.active["H3"].value, "N/A")
            self.assertIsNone(wb.active["H4"].value)
        self.assertEqual(report["results"][0]["filled"]["AMA_AssetCode"], "N/A")
        self.assertNotIn("AMA_AssetCode", report["results"][1]["filled"])
        self.assertTrue(any("instance-specific" in n for n in report["results"][1]["notes"]))

    def test_tag_requires_a_verified_library_pattern(self):
        self.set_cells(self.library_path, {"E3": "UNVERIFIED"})
        self.rebuild_index()
        report = self.run_fill()
        with closing(load_workbook(report["output"])) as wb:
            self.assertIsNone(wb.active["F3"].value)
            self.assertEqual(wb.active["L3"].value, "Steel")
        self.assertEqual(report["results"][0]["generated"], {})

    def test_tag_requires_the_targets_element_id(self):
        self.set_cells(self.target, {"A3": None})
        report = self.run_fill()
        with closing(load_workbook(report["output"])) as wb:
            self.assertIsNone(wb.active["F3"].value)
            self.assertEqual(wb.active["L3"].value, "Steel")
        self.assertEqual(report["results"][0]["generated"], {})

    def test_family_without_colon_matches_the_verified_core(self):
        self.set_cells(self.target, {"B3": "Hanger"})
        report = self.run_fill()
        self.assertEqual(report["results"][0]["tier"], "HIGH")
        with closing(load_workbook(report["output"])) as wb:
            self.assertEqual(wb.active["B3"].value, "Hanger")
            self.assertEqual(wb.active["L3"].value, "Steel")
            self.assertEqual(wb.active["F3"].value, "SPW-HS-T-001")

    def test_header_aliases_map_by_name_not_position(self):
        self.set_cells(self.target, {"A2": "ElementId", "B2": "Family", "L2": "material\nDescription"})
        report = self.run_fill()
        with closing(load_workbook(report["output"])) as wb:
            self.assertEqual(wb.active["A3"].value, "T-001")
            self.assertEqual(wb.active["L3"].value, "Steel")
            self.assertEqual(wb.active["L2"].value, "material\nDescription")
        results = deepcopy(report["results"])
        results[0]["filled"]["material"] = "Invented material"
        errors = self.validate_corruption(report, {"L3": "Invented material"}, results)
        self.assertTrue(any("material not proven by the library" in e for e in errors), errors)

    def test_validator_checks_constants_with_equivalent_header_spelling(self):
        self.set_cells(self.target, {"E2": "ama air_supply value\nDescription"})
        report = self.run_fill()
        for value in (None, "WRONG"):
            with self.subTest(value=value):
                errors = self.validate_corruption(report, {"E11": value}, report["results"])
                self.assertTrue(any("constant" in e and "missing or wrong" in e for e in errors), errors)

    def test_locked_output_is_saved_in_outputs_with_reports(self):
        blocked = self.root / "target_filled.xlsx"
        blocked.write_bytes(b"Already open file")
        real_save = Workbook.save

        def save_with_lock(workbook, filename):
            if Path(filename) == blocked:
                raise PermissionError("File in use")
            return real_save(workbook, filename)

        with patch.object(Workbook, "save", save_with_lock):
            report = self.run_fill()
        self.assertEqual(Path(report["output"]), self.root / "outputs" / "target_filled.xlsx")
        self.assertEqual(blocked.read_bytes(), b"Already open file")
        with closing(load_workbook(report["output"])) as wb:
            self.assertEqual(wb.active["L3"].value, "Steel")
        for key in ("report_json", "report_txt"):
            self.assertTrue(Path(report[key]).is_file())
            self.assertEqual(Path(report[key]).parent, self.root / "outputs")

    def test_missing_index_stops_without_creating_output(self):
        with self.assertRaises(SystemExit):
            fill_engine.run(self.target, index_path=self.root / "missing-index.json")
        self.assertFalse((self.root / "target_filled.xlsx").exists())

    def test_validator_detects_changed_identifiers_on_first_and_last_rows(self):
        report = self.run_fill()
        for row in (3, 11):
            for name in ("Element ID", "Family and Type", "Category", "GUID"):
                with self.subTest(row=row, column=name):
                    errors = self.validate_corruption(report, {self.address(name, row): "CHANGED"}, report["results"])
                    self.assertTrue(any(f"row {row}: identifier {name} changed" in e for e in errors), errors)

    def test_validator_detects_wrong_or_missing_constants(self):
        report = self.run_fill()
        for value in (None, "WRONG"):
            with self.subTest(value=value):
                errors = self.validate_corruption(report, {"E11": value}, report["results"])
                self.assertTrue(any("row 11: constant AMA_AirSupplyValue missing or wrong" in e for e in errors), errors)

    def test_validator_detects_activity_missing_from_saved_output(self):
        report = self.run_fill()
        errors = self.validate_corruption(
            report, {self.address("AMA_Activity_ID"): None}, report["results"])
        self.assertTrue(any("AMA_Activity_ID" in error for error in errors), errors)

    def test_validator_detects_activity_missing_from_output_and_report(self):
        report = self.run_fill()
        results = deepcopy(report["results"])
        results[0]["filled"].pop("AMA_Activity_ID")
        errors = self.validate_corruption(
            report, {self.address("AMA_Activity_ID"): None}, results)
        self.assertTrue(any("AMA_Activity_ID" in error for error in errors), errors)

    def test_validator_rejects_nonlibrary_values_in_engine_writes(self):
        report = self.run_fill()
        results = deepcopy(report["results"])
        # Mirror a faulty engine write in both the saved workbook and its report.
        results[0]["filled"]["Material"] = "Invented material"
        errors = self.validate_corruption(report, {"L3": "Invented material"}, results)
        self.assertTrue(any("row 3: Material not proven by the library" in e for e in errors), errors)

    def test_validator_rejects_family_writes_on_ambiguous_or_unmatched_rows(self):
        report = self.run_fill()
        for pos, row, tier in [(4, 7, "NO_MATCH"), (6, 9, "AMBIGUOUS")]:
            with self.subTest(tier=tier):
                results = deepcopy(report["results"])
                self.assertEqual(results[pos]["tier"], tier)
                # "Steel" is not what the competing candidates agree on.
                results[pos]["filled"]["Material"] = "Invented material"
                errors = self.validate_corruption(report, {self.address("Material", row): "Invented material"}, results)
                if tier == "NO_MATCH":
                    self.assertTrue(any(f"row {row}: NO_MATCH row has filled values" in e for e in errors), errors)
                else:
                    self.assertTrue(any(f"row {row}: Material not proven by the library" in e for e in errors), errors)

    def test_validator_rejects_malformed_generated_tags(self):
        report = self.run_fill()
        results = deepcopy(report["results"])
        results[0]["generated"]["AMA_BIM_Tag"] = "INVALID"
        errors = self.validate_corruption(report, {"F3": "INVALID"}, results)
        self.assertTrue(any("row 3: bad generated AMA_BIM_Tag" in e for e in errors), errors)

    def test_validator_detects_duplicate_asset_segments(self):
        report = self.run_fill()
        errors = self.validate_corruption(report, {"H3": "X.100-X.100"}, report["results"])
        self.assertTrue(any("duplicated asset-code segment" in e for e in errors), errors)

    def test_validator_detects_renamed_sheet(self):
        report = self.run_fill()
        with closing(load_workbook(report["output"])) as wb:
            wb.active.title = "Renamed"
            wb.save(report["output"])
        errors = validate.validate(self.target, report["output"], self.index, report["results"])
        self.assertIn("sheet names changed", errors)

    def test_validator_reports_unreadable_original_or_output(self):
        report = self.run_fill()
        missing = self.root / "missing.xlsx"
        for original, output, message in [(missing, report["output"], "cannot re-open original"),
                                          (self.target, missing, "cannot re-open output")]:
            with self.subTest(message=message):
                errors = validate.validate(original, output, self.index, report["results"])
                self.assertTrue(any(message in e for e in errors), errors)

    def test_conflicting_library_values_are_withheld_regardless_of_file_order(self):
        for second_name in ("a-reference.xlsx", "z-reference.xlsx"):
            with self.subTest(second_name=second_name):
                second_path = self.library / second_name
                with closing(load_workbook(self.library_path)) as wb:
                    wb.active["D3"] = "Brass"
                    wb.save(second_path)
                index, conflicts = onboard_library.build_index(self.library, self.index_path)
                self.assertEqual(len(conflicts), 1)
                self.assertEqual(conflicts[0]["column"], "Material")
                self.assertEqual({(v["file"], v["value"]) for v in conflicts[0]["values"]},
                                 {(second_name, "Brass"), ("library.xlsx", "Steel")})
                report = self.run_fill()
                row = report["results"][0]
                self.assertEqual(row["tier"], "HIGH")
                self.assertEqual(row["blank_fields"]["Material"], "library_conflict")
                self.assertNotIn("Material", row["filled"])
                self.assertEqual(report["library_conflicts"], index["conflicts"])
                second_path.unlink()

    def test_ambiguous_matches_require_agreement_from_close_runner_up(self):
        with closing(load_workbook(self.library_path)) as wb:
            rows = []
            for vendor, size, material in (("A", 200, "Steel"), ("B", 300, "Brass")):
                rows.append(selftest.lib_row(f"Vendor {vendor} Duct Silencer: DN{size}",
                                              str(size), "Duct Accessories", material,
                                              f"SP-{vendor}", "COMMON-ACTIVITY"))
            wb.active.delete_rows(3, wb.active.max_row - 2)
            for row in rows:
                wb.active.append(row)
            wb.save(self.library_path)
        self.rebuild_index()
        self.set_cells(self.target, {self.address("Family and Type"): "Vendor A Duct Silencer: DN100"})
        report = self.run_fill()
        row = report["results"][0]
        self.assertEqual(row["tier"], "AMBIGUOUS")
        self.assertEqual([candidate["score"] for candidate in row["candidates"]], [98.0, 97.0])
        self.assertEqual(row["filled"]["AMA_Activity_ID"], "COMMON-ACTIVITY")
        self.assertNotIn("Material", row["filled"])
        self.assertNotIn("AMA_BIM_Tag", row["generated"])
        errors = self.validate_corruption(report, {self.address("Material"): "Steel"}, report["results"])
        self.assertTrue(any("Material changed without library agreement" in e for e in errors), errors)

    def test_onboarding_accepts_case_only_duplicates_without_conflicts(self):
        with closing(load_workbook(self.library_path)) as wb:
            row = list(selftest.LIB_ROWS[0])
            row[3] = "steel"
            wb.active.append(row)
            wb.save(self.library_path)
        self.rebuild_index()
        report = self.run_fill()
        with closing(load_workbook(report["output"])) as wb:
            self.assertEqual(wb.active["L3"].value, "Steel")


    def test_output_keeps_the_workbook_structure_untouched(self):
        report = self.run_fill(building="B-09")
        with closing(load_workbook(self.target)) as src, closing(load_workbook(report["output"])) as out:
            self.assertEqual(src.sheetnames, out.sheetnames)
            a, b = src["Target Sheet"], out["Target Sheet"]
            self.assertEqual(a.freeze_panes, b.freeze_panes)
            self.assertEqual(a.sheet_state, b.sheet_state)
            self.assertEqual({k: v.width for k, v in a.column_dimensions.items()},
                             {k: v.width for k, v in b.column_dimensions.items()})
            self.assertEqual({str(r) for r in a.merged_cells.ranges},
                             {str(r) for r in b.merged_cells.ranges})
            self.assertEqual(a.max_row, b.max_row)
            self.assertEqual(a.max_column, b.max_column)
            self.assertEqual({c.coordinate: c.number_format for row in a.iter_rows() for c in row},
                             {c.coordinate: c.number_format for row in b.iter_rows() for c in row})

    def test_formulas_survive_a_fill_and_the_constant_skips_them(self):
        self.set_cells(self.target, {"Q2": "AMA_OSM_Element", "Q3": '=IF(A3="","",1)'})
        report = self.run_fill()
        with closing(load_workbook(report["output"])) as wb:
            self.assertEqual(wb.active["Q3"].value, '=IF(A3="","",1)')
            self.assertEqual(wb.active["Q3"].data_type, "f")
            self.assertEqual(wb.active["Q4"].value, "Yes")


class FamilyNameRankingTests(unittest.TestCase):
    """The name before the colon identifies the family, not the shared word "valve"."""

    def _record(self, value):
        info = matchers.extract_core(value)
        return {"family_and_type_raw": value, "family_and_type_norm": matchers.normalize(value),
                "core": info["core"], "cores": info["cores"], "materials": info["materials"],
                "values": {}}

    def _records(self):
        return {
            "butterfly75": self._record("ABT_WF_PA_Butterfly_Valve_UPVC_GF+: DN75"),
            "butterfly110": self._record("ABT_WF_PA_Butterfly_Valve_UPVC_GF+: DN110"),
            "ball50": self._record("ABT_WF_PA_BallValve: ME-PA-BallValve50mm"),
            "ball63": self._record("ABT_WF_PA_BallValve: ME-PA-BallValve63mm"),
        }

    def test_same_family_name_outranks_a_different_component_sharing_the_core_word(self):
        records = self._records()
        scored = matchers.classify("ABT_WF_PA_Butterfly_Valve_UPVC_GF+: DN 160", records)
        self.assertTrue(all(rid.startswith("butterfly") for rid, _ in scored[:2]), scored[:4])
        self.assertGreater(scored[1][1], scored[2][1])
        tier, chosen = matchers.decide(scored)
        self.assertEqual(tier, "AMBIGUOUS")
        self.assertIsNone(chosen)

    def test_a_family_name_shared_by_one_record_is_a_high_match_on_a_different_size(self):
        records = {"butterfly75": self._record("ABT_WF_PA_Butterfly_Valve_UPVC_GF+: DN75")}
        scored = matchers.classify("ABT_WF_PA_Butterfly_Valve_UPVC_GF+: DN 160", records)
        self.assertEqual(matchers.decide(scored), ("HIGH", "butterfly75"))

    def test_specific_family_component_wins_over_a_reused_type_label(self):
        records = {
            "ball": self._record("ABT_WF_PA_BallValve: ME-PA-BallValve50mm"),
            "nonreturn": self._record("ABT_WF_PA_Non -Return-Valve: ME-PA-BallValve50mm"),
        }
        scored = matchers.classify("OTHER_BallValve1: ME-PA-BallValve50", records)
        tier, chosen = matchers.decide(scored)
        self.assertEqual((tier, chosen), ("HIGH", "ball"))

    def test_flange_adaptor_does_not_inherit_a_puddle_flange_record(self):
        records = {"puddle": self._record("ABT_Puddle Flange: FET_PUDLE FLANGE")}
        for target in ("FES_MEP_FLANGE_ADAPTOR: FLANGE ADAPTOR PVC-U",
                       "FES_MEP_FLANGE: FLANGE"):
            with self.subTest(target=target):
                tier, _ = matchers.decide(matchers.classify(target, records))
                self.assertNotEqual(tier, "HIGH")

    def test_exact_family_and_type_still_scores_a_hundred(self):
        records = self._records()
        scored = matchers.classify("ABT_WF_PA_Butterfly_Valve_UPVC_GF+: DN75", records)
        self.assertEqual(scored[0], ("butterfly75", 100.0))
        self.assertEqual(matchers.decide(scored), ("HIGH", "butterfly75"))

    def test_conflicting_finish_keyword_still_beats_a_matching_family_name(self):
        records = {"granite": self._record("Floor Finish - Granite: Standard"),
                   "marble": self._record("Floor Finish - Marble: Standard")}
        scored = matchers.classify("Floor Finish - Porcelain: Standard", records)
        self.assertEqual([s for _, s in scored], [0.0, 0.0])


if __name__ == "__main__":
    unittest.main()
