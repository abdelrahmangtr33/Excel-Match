import hashlib
import sys
import tempfile
import unittest
from contextlib import closing
from copy import deepcopy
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
                     "AMA_ElementID", "Extra Notes"]
        with closing(load_workbook(self.target)) as source, closing(load_workbook(report["output"])) as output:
            for row in range(3, 12):
                for name in protected:
                    with self.subTest(row=row, column=name):
                        address = self.address(name, row)
                        self.assertEqual(output.active[address].value, source.active[address].value)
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

    def test_onboarding_reports_conflicting_duplicate_values(self):
        with closing(load_workbook(self.library_path)) as wb:
            row = list(selftest.LIB_ROWS[0])
            row[3] = "Brass"
            wb.active.append(row)
            wb.save(self.library_path)
        index, conflicts = onboard_library.build_index(self.library, self.index_path)
        self.assertEqual(len(conflicts), 1)
        self.assertEqual(conflicts[0]["column"], "Material")
        self.assertEqual(conflicts[0]["kept"], "Steel")
        self.assertEqual(conflicts[0]["dropped"], "Brass")
        record = next(r for r in index["families"].values()
                      if r["family_and_type_raw"] == "AMA-SP-PS-Hange-Unistrut-Support: Hanger")
        self.assertEqual(record["values"]["Material"], "Steel")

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
