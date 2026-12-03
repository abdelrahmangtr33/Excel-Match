"""Exercise the desktop UI with a temporary library and real engine output."""

import os
import subprocess
import sys
import tempfile
import threading
import unittest
from contextlib import closing
from copy import deepcopy
from pathlib import Path
from unittest.mock import patch

from openpyxl import load_workbook

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "scripts"))

from PyQt6.QtCore import QEvent, QMimeData, QPoint, QPointF, Qt, QUrl
from PyQt6.QtGui import QDragEnterEvent, QDropEvent, QEnterEvent, QTextDocument
from PyQt6.QtTest import QSignalSpy, QTest
from PyQt6.QtWidgets import QApplication, QLabel, QProgressBar, QPushButton

import app as app_mod
import fill_engine
import onboard_library
import selftest


class DesktopSafetyTests(unittest.TestCase):
    def test_approved_branding_and_library_details(self):
        window = self.window
        self.assertEqual(window.windowTitle(), 'Excel Match')
        self.assertFalse(window.windowIcon().isNull())
        self.assertEqual(self.widget('title').text(), 'مطابقة وتعبئة الجداول')
        self.assertEqual(self.widget('creatorCredit').text(), 'By Abdo © 2026')
        self.assertEqual(self.widget('creatorCredit').layoutDirection(), Qt.LayoutDirection.LeftToRight)
        self.assertIs(window.library_tag.parentWidget(), window.library_state.details)
        window.on_done(deepcopy(self.report))
        for caption, key in (('عائلات', 'families'), ('ثوابت', 'constants'), ('أنماط تاج', 'tag_patterns')):
            self.assertEqual(window.chips[caption].text(), str(self.report['library_stats'][key]))

    def test_library_details_hover_delay_and_pointer_transfer(self):
        status = self.window.library_state
        self.assertFalse(status.details.isVisible())
        self.qapp.sendEvent(status, QEnterEvent(QPointF(), QPointF(), QPointF()))
        QTest.qWait(180)
        self.assertFalse(status.details.isVisible())
        QTest.qWait(420)
        self.assertTrue(status.details.isVisible())
        self.qapp.sendEvent(status, QEvent(QEvent.Type.Leave))
        self.qapp.sendEvent(status.details, QEnterEvent(QPointF(), QPointF(), QPointF()))
        QTest.qWait(220)
        self.assertTrue(status.details.isVisible())
        self.qapp.sendEvent(status.details, QEvent(QEvent.Type.Leave))
        QTest.qWait(220)
        self.assertFalse(status.details.isVisible())
        self.qapp.sendEvent(status, QEnterEvent(QPointF(), QPointF(), QPointF()))
        QTest.qWait(80)
        self.qapp.sendEvent(status, QEvent(QEvent.Type.Leave))
        QTest.qWait(600)
        self.assertFalse(status.details.isVisible())

    def test_review_cards_open_their_tier_by_mouse_and_keyboard(self):
        window = app_mod.App()
        window.show()
        self.qapp.processEvents()
        try:
            with patch.object(window, "open_review") as open_review:
                window.review_cards["AMBIGUOUS"].setEnabled(True)
                window.review_cards["MEDIUM"].setEnabled(True)
                QTest.mouseMove(window.review_cards["AMBIGUOUS"])
                QTest.mouseClick(window.review_cards["AMBIGUOUS"], Qt.MouseButton.LeftButton)
                window.review_cards["MEDIUM"].setFocus()
                QTest.keyClick(window.review_cards["MEDIUM"], Qt.Key.Key_Space)
                self.assertEqual([call.args for call in open_review.call_args_list],
                                 [("AMBIGUOUS",), ("MEDIUM",)])
        finally:
            window.close()

    def test_manual_review_dialog_applies_and_reopens_choices(self):
        from ui.review import ReviewDialog, row_key
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            library = root / "reference.xlsx"
            target = root / "target.xlsx"
            selftest.build_library(library)
            selftest.build_target(target)
            window = self.window
            window.reference.setText(str(library))
            window.path.setText(str(target))
            QTest.mouseClick(window.fill_btn, Qt.MouseButton.LeftButton)
            self.finish_worker(window.worker)
            report = window.report
            decisions = window.review_decisions
            original_bytes = target.read_bytes()
            baseline = Path(report["output"]).read_bytes()
            self.assertEqual({path.name for path in root.iterdir()},
                             {"reference.xlsx", "target.xlsx", "target_filled.xlsx"})
            self.assertTrue(window.review_gain.isHidden())
            dialog = ReviewDialog(report, decisions)
            dialog.resize(760, 540)
            dialog.show()
            self.qapp.processEvents()
            self.assertGreater(dialog.table.topLevelItemCount(), 0)
            dialog.candidates.setCurrentIndex(1)
            self.assertGreater(dialog.preview.topLevelItemCount(), 0)
            row = dialog.groups[dialog.current_group()][0]
            self.assertEqual(dialog.approve.text(), 'اعتماد النوع بالكامل')
            self.assertFalse(dialog.approve.property('approved'))
            self.assertFalse(dialog.apply.isEnabled())
            QTest.mouseClick(dialog.approve, Qt.MouseButton.LeftButton)
            self.assertIn(row_key(row), decisions)
            self.assertTrue(dialog.approve.property('approved'))
            self.assertEqual(dialog.approve.text(), '✓ تم اعتماد النوع بالكامل')
            self.assertTrue(dialog.apply.isEnabled())
            self.qapp.processEvents()
            apply_border = dialog.apply.grab().toImage()
            self.assertEqual(apply_border.pixelColor(apply_border.width() // 2, 1).name(), '#17663e')
            dialog.approve.setFocus()
            approve_border = dialog.approve.grab().toImage()
            self.assertEqual({approve_border.pixelColor(x, 1).name() for x in range(30, 70)}, {'#146b38'})
            approved_index = dialog.candidates.currentIndex()
            dialog.candidates.setCurrentIndex(0)
            self.assertFalse(dialog.approve.property('approved'))
            dialog.candidates.setCurrentIndex(approved_index)
            self.assertTrue(dialog.approve.property('approved'))
            dialog.apply_review()
            for _ in range(200):
                QTest.qWait(20)
                if dialog.worker is None:
                    break
            self.assertIsNone(dialog.worker)
            self.assertIsNotNone(dialog.result_report)
            self.assertEqual(dialog.result_report["validation_errors"], [])
            self.assertEqual(dialog.result_report["output"], report["output"])
            self.assertEqual({path.name for path in root.iterdir()},
                             {"reference.xlsx", "target.xlsx", "target_filled.xlsx"})
            self.assertNotEqual(Path(report["output"]).read_bytes(), baseline)
            self.assertEqual(target.read_bytes(), original_bytes)
            window.on_done(dialog.result_report)
            self.assertTrue(window.changes_btn.isVisible())
            self.assertIn("فرق الخلايا", window.details.toPlainText())
            self.assertEqual(window.counts["HIGH"].text(), str(report["high"]))
            self.assertEqual(window.review_gain.text(), f"+{len(decisions)}")
            self.assertFalse(window.review_gain.isHidden())
            window.on_done(report)
            self.assertTrue(window.review_gain.isHidden())
            reopened = ReviewDialog(dialog.result_report, decisions)
            self.assertTrue(reopened.approve.property('approved'))
            self.assertFalse(reopened.apply.isEnabled())
            reopened.clear_selected()
            self.assertFalse(decisions)
            self.assertFalse(reopened.approve.property('approved'))
            self.assertTrue(reopened.apply.isEnabled())
            reopened.close()
            dialog.close()

    @classmethod
    def setUpClass(cls):
        cls.qapp = QApplication.instance() or QApplication(sys.argv)
        cls.qapp.setStyle("Fusion")
        cls.qapp.setStyleSheet(app_mod.STYLE)
        cls.qapp.setLayoutDirection(Qt.LayoutDirection.RightToLeft)
        cls.directory = tempfile.TemporaryDirectory(prefix="excel-desktop-tests-")
        cls.addClassCleanup(cls.directory.cleanup)
        cls.root = Path(cls.directory.name)
        (cls.root / "fixtures").mkdir()
        (cls.root / "index").mkdir()
        cls.target = cls.root / "target.xlsx"
        selftest.build_library(cls.root / "fixtures" / "library.xlsx")
        selftest.build_target(cls.target)
        with closing(load_workbook(cls.target)) as workbook:
            workbook.active.cell(2, 14, "AMA_BuildingCode")
            workbook.active.cell(2, 15, "AMA_OperationRoomNumber")
            workbook.save(cls.target)
        onboard_library.build_index(cls.root / "fixtures", cls.root / "index" / "library_index.json")
        cls.report = fill_engine.run(cls.target, skill_dir=cls.root)
        cls.previews = ROOT / "build" / "ui-previews"
        cls.previews.mkdir(parents=True, exist_ok=True)

    def setUp(self):
        self.location = patch.object(app_mod, "SKILL_DIR", self.root)
        self.location.start()
        self.addCleanup(self.location.stop)
        self.window = app_mod.App()
        self.window.show()
        self.qapp.processEvents()
        self.addCleanup(self.close_window)

    def close_window(self):
        worker = self.window.worker
        if worker is not None and worker.isRunning():
            self.assertTrue(worker.wait(10000), "Worker did not finish")
        self.qapp.processEvents()
        self.window.close()
        self.window.deleteLater()
        self.qapp.processEvents()

    def widget(self, name, kind=QLabel):
        widget = self.window.findChild(kind, name)
        self.assertIsNotNone(widget, f"Missing visible UI state: {name}")
        return widget

    def finish_worker(self, worker):
        finished = QSignalSpy(worker.finished)
        if worker.isRunning():
            self.assertTrue(finished.wait(10000), "Timed out waiting for the real engine")
        self.qapp.processEvents()

    def test_idle_explains_next_step_without_fake_results(self):
        self.assertTrue(self.widget("emptyState").isVisible())
        self.assertFalse(self.window.results.isVisible())
        self.assertFalse(self.window.open_btn.isEnabled())
        self.assertFalse(self.window.details_btn.isEnabled())
        self.assertEqual(self.widget("count_HIGH").text(), "—")
        self.assertEqual(self.window.chips["عائلات"].text(), "12")
        self.window.grab().save(str(self.previews / "idle.png"))

    def test_results_grouped_in_summary_order_and_keyboard_expandable(self):
        self.window.on_done(deepcopy(self.report))
        tree = self.window.results
        groups = [tree.topLevelItem(i) for i in range(tree.topLevelItemCount())]
        self.assertEqual([group.text(0) for group in groups],
                         [style[0] for style in app_mod.TIER_STYLE.values()])
        self.assertEqual([group.text(3) for group in groups], ["5", "1", "1", "2"])
        self.assertEqual([group.childCount() - 1 for group in groups], [5, 1, 1, 2])
        self.assertEqual([group.isExpanded() for group in groups], [True, False, False, False])
        self.qapp.processEvents()
        target = tree.visualItemRect(groups[2]).center()
        QTest.mouseClick(tree.viewport(), Qt.MouseButton.LeftButton, pos=target)
        self.assertTrue(groups[2].isExpanded())
        QTest.mouseClick(tree.viewport(), Qt.MouseButton.LeftButton, pos=target)
        self.assertFalse(groups[2].isExpanded())
        tree.setCurrentItem(groups[1])
        QTest.keyClick(tree, Qt.Key.Key_Space)
        self.assertTrue(groups[1].isExpanded())
        self.window.toggle_details()
        self.window.toggle_details()
        self.assertTrue(groups[1].isExpanded())
        self.window.on_done(deepcopy(self.report))
        self.assertFalse(tree.topLevelItem(1).isExpanded())

    def test_large_confirmed_group_leaves_other_groups_in_view(self):
        report = deepcopy(self.report)
        confirmed = next(row for row in report["results"] if row["tier"] == "HIGH")
        report["results"].extend([confirmed] * 250)
        report["high"] += 250
        report["rows"] += 250
        self.window.on_done(report)
        tree = self.window.results
        self.qapp.processEvents()
        self.assertFalse(tree.topLevelItem(0).isExpanded())
        self.assertTrue(tree.viewport().rect().contains(tree.visualItemRect(tree.topLevelItem(3))))
        tree.topLevelItem(0).setExpanded(True)
        self.assertEqual(tree.topLevelItem(0).childCount(), 256)

    def test_initial_layout_matches_approved_preview(self):
        self.assertTrue(self.widget("summary", app_mod.QFrame).isVisible())
        self.assertEqual(self.widget("title").text(), "مطابقة وتعبئة الجداول")
        self.assertTrue(self.window.path.isVisible())
        self.assertTrue(self.window.building.isVisible())
        self.assertFalse(self.window.reference_browse.isVisible())
        self.assertFalse(self.window.status.isVisible())
        self.assertEqual(self.window.source_status.text(), "الفهرس المحفوظ")
        QTest.mouseClick(self.window.reference_toggle, Qt.MouseButton.LeftButton)
        self.assertTrue(self.window.reference_browse.isVisible())

    def test_reference_folder_button_and_fill_use_current_sources(self):
        with tempfile.TemporaryDirectory(dir=self.root) as temp, patch.object(app_mod, "SKILL_DIR", Path(temp)):
            folder = Path(temp) / "library"
            with patch.object(app_mod.os, "startfile") as startfile:
                QTest.mouseClick(self.window.library_browse, Qt.MouseButton.LeftButton)
                startfile.assert_called_once_with(str(folder))
            selftest.build_library(folder / "N3.xlsx")
            with closing(load_workbook(folder / "N3.xlsx")) as wb:
                wb.active.delete_rows(3, len(selftest.LIB_ROWS))
                wb.active.append(selftest.lib_row("Totally Alien Widget: Quantum", "L2001",
                                                  "Other", "Glass", "SPW-XX", "ACT-NEW"))
                wb.save(folder / "Extra.xlsx")
            target = Path(temp) / "W3.xlsx"
            selftest.build_target(target)
            self.window.path.setText(str(target))
            QTest.mouseClick(self.window.fill_btn, Qt.MouseButton.LeftButton)
            self.finish_worker(self.window.worker)
            self.assertEqual(self.window.report["library_sources"], ["Extra.xlsx", "N3.xlsx"])
            self.assertEqual(self.window.report["validation_errors"], [])
            with closing(load_workbook(self.window.report["output"])) as wb:
                self.assertEqual(wb.active["L3"].value, "Steel")
                self.assertEqual(wb.active["L7"].value, "Glass")

    def test_file_selection_updates_name_without_rendering_markup(self):
        name = "<b>schedule.xlsx"
        self.window.path.setText(str(self.root / name))
        label = self.widget("selectedFile")
        tooltip = QTextDocument()
        tooltip.setHtml(label.toolTip())
        self.assertEqual(tooltip.toPlainText(), name)
        self.assertEqual(label.textFormat(), Qt.TextFormat.PlainText)
        self.assertFalse(self.widget("emptyState").isHidden())

    def test_browse_and_cancel_preserve_selected_file(self):
        browse = self.widget("browseButton", QPushButton)
        with patch.object(app_mod.QFileDialog, "getOpenFileName", return_value=(str(self.target), "")):
            QTest.mouseClick(browse, Qt.MouseButton.LeftButton)
        self.assertEqual(Path(self.window.path.text()), self.target)
        with patch.object(app_mod.QFileDialog, "getOpenFileName", return_value=("", "")):
            QTest.mouseClick(browse, Qt.MouseButton.LeftButton)
        self.assertEqual(Path(self.window.path.text()), self.target)

    def test_selected_reference_is_used_by_the_real_worker(self):
        selected = self.root / "selected-reference.xlsx"
        selftest.build_library(selected)
        with closing(load_workbook(selected)) as wb:
            wb.active["I3"] = "SELECTED-ACTIVITY"
            wb.save(selected)
        original_index = (self.root / "index" / "library_index.json").read_bytes()
        self.window.reference_toggle.setChecked(True)
        with patch.object(app_mod.QFileDialog, "getOpenFileName", return_value=(str(selected), "")):
            QTest.mouseClick(self.window.reference_browse, Qt.MouseButton.LeftButton)
        self.assertEqual(Path(self.window.reference.text()), selected)
        self.assertEqual(self.window.source_status.text(), "مرجع واحد")
        self.assertEqual(self.window.reference_name.text(), selected.name)
        self.window.path.setText(str(self.target))
        QTest.mouseClick(self.window.fill_btn, Qt.MouseButton.LeftButton)
        self.finish_worker(self.window.worker)
        self.assertEqual(self.window.report["validation_errors"], [])
        with closing(load_workbook(self.window.output_path)) as wb:
            self.assertEqual(wb.active["I3"].value, "SELECTED-ACTIVITY")
        self.assertIn("selected-reference.xlsx", self.window.details.toPlainText())
        self.assertEqual((self.root / "index" / "library_index.json").read_bytes(), original_index)
        QTest.mouseClick(self.window.clear_reference, Qt.MouseButton.LeftButton)
        self.assertEqual(self.window.source_status.text(), "الفهرس المحفوظ")
        QTest.mouseClick(self.window.fill_btn, Qt.MouseButton.LeftButton)
        self.finish_worker(self.window.worker)
        with closing(load_workbook(self.window.output_path)) as wb:
            self.assertEqual(wb.active["I3"].value, "ACT-10")

    def test_cancel_reference_picker_keeps_the_existing_choice(self):
        self.window.reference_toggle.setChecked(True)
        self.window.reference.setText("chosen.xlsx")
        with patch.object(app_mod.QFileDialog, "getOpenFileName", return_value=("", "")):
            QTest.mouseClick(self.window.reference_browse, Qt.MouseButton.LeftButton)
        self.assertEqual(self.window.reference.text(), "chosen.xlsx")

    def test_drop_accepts_only_local_workbooks(self):
        for url, accepted in ((QUrl.fromLocalFile(str(self.target)), True),
                              (QUrl.fromLocalFile(str(self.root / "notes.txt")), False),
                              (QUrl("https://example.com/schedule.xlsx"), False)):
            with self.subTest(url=url.toString()):
                mime = QMimeData()
                mime.setUrls([url])
                event = QDragEnterEvent(QPoint(20, 20), Qt.DropAction.CopyAction, mime,
                                        Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier)
                self.window.dragEnterEvent(event)
                self.assertEqual(event.isAccepted(), accepted)
        mime = QMimeData()
        mime.setUrls([QUrl.fromLocalFile(str(self.target))])
        drop = QDropEvent(QPointF(20, 20), Qt.DropAction.CopyAction, mime,
                         Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier)
        self.window.dropEvent(drop)
        self.assertEqual(Path(self.window.path.text()), self.target)
        tooltip = QTextDocument()
        tooltip.setHtml(self.widget("selectedFile").toolTip())
        self.assertEqual(tooltip.toPlainText(), "target.xlsx")

    def test_missing_file_input_stays_idle_with_actionable_error(self):
        QTest.mouseClick(self.window.fill_btn, Qt.MouseButton.LeftButton)
        self.assertIsNone(self.window.worker)
        self.assertEqual(self.window.status.property("state"), "bad")
        self.assertTrue(self.window.fill_btn.isEnabled())
        self.assertTrue(self.widget("emptyState").isVisible())

    def test_real_worker_displays_all_rows_counts_and_locations(self):
        self.window.path.setText(str(self.target))
        self.window.building.setText("B-09")
        self.window.zone.setText("Z-02")
        self.window.room.setText("R-003")
        QTest.mouseClick(self.window.fill_btn, Qt.MouseButton.LeftButton)
        self.assertFalse(self.window.fill_btn.isEnabled())
        self.assertTrue(self.widget("busyProgress", QProgressBar).isVisible())
        self.finish_worker(self.window.worker)
        self.assertTrue(self.window.fill_btn.isEnabled())
        self.assertFalse(self.widget("busyProgress", QProgressBar).isVisible())
        self.assertEqual(self.window.report["validation_errors"], [])
        self.assertEqual(sum(group.childCount() - 1 for group in
                             (self.window.results.topLevelItem(i)
                              for i in range(self.window.results.topLevelItemCount()))), 9)
        self.assertEqual(self.window.results.topLevelItem(0).child(1).text(1), "T-001")
        self.assertEqual(self.window.results.topLevelItem(1).text(0), "متوسطة")
        for tier, expected in (("HIGH", "5"), ("MEDIUM", "1"), ("AMBIGUOUS", "1"), ("NO_MATCH", "2")):
            self.assertEqual(self.widget("count_" + tier).text(), expected)
        with closing(load_workbook(self.window.output_path)) as workbook:
            self.assertEqual(workbook.active["K3"].value, "Z-02")
            self.assertEqual(workbook.active["N3"].value, "B-09")
            self.assertEqual(workbook.active["O3"].value, "R-003")
        self.assertTrue(self.window.open_btn.isEnabled())
        self.assertTrue(self.window.details_btn.isEnabled())
        self.assertIn("التحقق", self.window.status.text())
        self.assertTrue(Path(self.window.output_path).is_file())
        self.window.grab().save(str(self.previews / "results.png"))

    def test_busy_prevents_changed_inputs_stale_output_and_unsafe_close(self):
        self.window.on_done(deepcopy(self.report))
        self.window.path.setText(str(self.target))
        entered = threading.Event()
        release = threading.Event()
        real_run = fill_engine.run

        def held_run(*args, **kwargs):
            entered.set()
            if not release.wait(5):
                raise TimeoutError("Test did not release the worker")
            return real_run(*args, **kwargs)

        with patch.object(fill_engine, "run", side_effect=held_run):
            QTest.mouseClick(self.window.fill_btn, Qt.MouseButton.LeftButton)
            worker = self.window.worker
            try:
                self.assertTrue(entered.wait(2))
                self.assertEqual(self.window.empty_title.text(), 'شغال اهو على الجدول اهدى انت بس 😉')
                self.assertEqual(self.window.empty_hint.text(), 'صلّي على النبي')
                for control in (self.window.path, self.window.reference, self.window.reference_browse,
                                self.window.building, self.window.zone,
                                self.window.room, self.window.open_btn, self.window.details_btn,
                                self.widget("browseButton", QPushButton)):
                    self.assertFalse(control.isEnabled())
                self.assertEqual(self.widget("count_HIGH").text(), "—")
                self.window.close()
                self.assertTrue(self.window.isVisible())
                self.window.grab().save(str(self.previews / "busy.png"))
            finally:
                release.set()
                self.finish_worker(worker)
        self.assertTrue(self.window.fill_btn.isEnabled())

    def test_failed_run_clears_old_result_and_allows_retry(self):
        self.window.on_done(deepcopy(self.report))
        self.window.path.setText(str(self.root / "missing.xlsx"))
        QTest.mouseClick(self.window.fill_btn, Qt.MouseButton.LeftButton)
        self.finish_worker(self.window.worker)
        self.assertEqual(self.window.status.property("state"), "bad")
        self.assertFalse(self.window.open_btn.isEnabled())
        self.assertFalse(self.window.details_btn.isEnabled())
        self.assertIsNone(self.window.output_path)
        self.assertEqual(self.window.results.topLevelItemCount(), 0)
        self.assertTrue(self.window.fill_btn.isEnabled())
        self.window.grab().save(str(self.previews / "error.png"))
        self.window.path.setText(str(self.target))
        QTest.mouseClick(self.window.fill_btn, Qt.MouseButton.LeftButton)
        self.finish_worker(self.window.worker)
        self.assertEqual(self.window.status.property("state"), "ok")
        self.assertEqual(sum(group.childCount() - 1 for group in
                             (self.window.results.topLevelItem(i)
                              for i in range(self.window.results.topLevelItemCount()))), 9)

    def test_failed_run_shows_friendly_reason_and_keeps_raw_detail(self):
        self.window.path.setText(str(self.root / "missing.xlsx"))
        QTest.mouseClick(self.window.fill_btn, Qt.MouseButton.LeftButton)
        self.finish_worker(self.window.worker)
        detail = self.widget("errorDetail")
        self.assertTrue(detail.isVisible())
        self.assertIn("FileNotFoundError", detail.text())
        self.assertIn("مش موجود", self.window.status.text())
        self.assertFalse(self.window.details_btn.isEnabled())
        self.window.grab().save(str(self.previews / "error-friendly.png"))

    def test_output_path_hidden_before_any_result(self):
        self.assertFalse(self.widget("outputPath").isVisible())

    def test_output_path_line_shows_saved_location_ltr(self):
        self.window.on_done(deepcopy(self.report))
        line = self.widget("outputPath")
        self.assertTrue(line.isVisible())
        self.assertTrue(line.text().endswith(Path(self.report["output"]).name))
        self.assertIn(self.report["output"], line.toolTip())
        self.assertEqual(line.layoutDirection(), Qt.LayoutDirection.LeftToRight)

    def test_failure_after_success_returns_to_explanation_page(self):
        self.window.on_done(deepcopy(self.report))
        self.window.on_failed("PermissionError: [Errno 13] Permission denied: 'x.xlsx'")
        self.assertIs(self.window.result_stack.currentWidget(), self.window.empty_page)
        self.assertTrue(self.widget("errorDetail").isVisible())
        self.assertIn("مفتوح", self.window.status.text())
        self.assertEqual(self.widget("count_HIGH").text(), "—")

    def test_report_button_toggles_text_and_returns_to_table(self):
        self.window.on_done(deepcopy(self.report))
        QTest.mouseClick(self.window.details_btn, Qt.MouseButton.LeftButton)
        self.assertTrue(self.window.details.isVisible())
        self.assertIn("تقرير التعبئة", self.window.details.toPlainText())
        self.assertEqual(self.window.details_btn.text(), "العودة للنتائج")
        QTest.mouseClick(self.window.details_btn, Qt.MouseButton.LeftButton)
        self.assertFalse(self.window.details.isVisible())
        self.assertTrue(self.window.results.isVisible())
        self.assertEqual(self.window.details_btn.text(), "التقرير الكامل")

    def test_validation_failure_is_not_styled_as_success(self):
        report = deepcopy(self.report)
        report["validation_errors"] = ["identifier changed"]
        self.window.on_done(report)
        self.assertEqual(self.window.status.property("state"), "bad")
        self.assertIn("identifier changed", self.window.details.toPlainText())
        self.assertTrue(self.window.details_btn.isEnabled())
        self.window.grab().save(str(self.previews / "validation-error.png"))

    def test_long_names_and_minimum_window_keep_controls_accessible(self):
        self.window.path.setText(str(self.root / (("Long-schedule-" * 14) + ".xlsx")))
        report = deepcopy(self.report)
        report["results"][0]["family"] = "Long family name " * 35
        self.window.on_done(report)
        for width, height in ((960, 680), (1180, 780)):
            with self.subTest(size=(width, height)):
                self.window.resize(width, height)
                self.qapp.processEvents()
                self.assertLessEqual(self.window.width(), width)
                for control in (self.window.fill_btn, self.window.open_btn, self.window.details_btn,
                                self.window.path, self.window.building, self.window.room):
                    if self.window.setup_scroll.isAncestorOf(control):
                        self.window.setup_scroll.ensureWidgetVisible(control, 0, 0)
                        self.qapp.processEvents()
                    self.assertTrue(control.isVisible())
                    top_left = control.mapTo(self.window, QPoint(0, 0))
                    self.assertTrue(self.window.rect().contains(top_left))
                    self.assertTrue(self.window.rect().contains(top_left + QPoint(control.width() - 1, control.height() - 1)))
                self.assertGreaterEqual(self.window.results.viewport().height(), 150)
                self.window.grab().save(str(self.previews / f"size-{width}.png"))

    def test_zero_row_report_explains_empty_results(self):
        report = deepcopy(self.report)
        report.update(rows=0, high=0, medium=0, ambiguous=0, no_match=0, results=[])
        self.window.on_done(report)
        self.assertTrue(self.widget("emptyState").isVisible())
        self.assertEqual(self.widget("count_HIGH").text(), "0")
        self.assertEqual(self.window.results.topLevelItemCount(), 0)

    def test_missing_library_is_not_reported_ready(self):
        with patch.object(app_mod, "SKILL_DIR", self.root / "missing-library"):
            window = app_mod.App()
        try:
            window.show()
            self.qapp.processEvents()
            self.assertEqual(window.status.property("state"), "bad")
            self.assertEqual(window.chips["عائلات"].text(), "—")
            self.assertFalse(window.open_btn.isEnabled())
            window.grab().save(str(self.previews / "missing-library.png"))
        finally:
            window.close()
            window.deleteLater()

    def test_open_result_passes_the_saved_workbook_to_the_os(self):
        self.window.on_done(deepcopy(self.report))
        with patch.object(app_mod.os, "startfile") as open_file:
            QTest.mouseClick(self.window.open_btn, Qt.MouseButton.LeftButton)
        open_file.assert_called_once_with(self.report["output"])

    def test_keyboard_order_reaches_file_locations_and_fill(self):
        self.window.activateWindow()
        self.widget("browseButton", QPushButton).setFocus()
        self.qapp.processEvents()
        self.window.reference_toggle.setChecked(True)
        for expected in (self.window.path, self.window.reference_toggle, self.window.reference_browse,
                         self.window.reference, self.window.building, self.window.zone,
                         self.window.room, self.window.fill_btn):
            QTest.keyClick(self.qapp.focusWidget(), Qt.Key.Key_Tab)
            self.assertIs(self.qapp.focusWidget(), expected)

    def test_child_fields_do_not_insert_workbook_urls_as_text(self):
        mime = QMimeData()
        mime.setUrls([QUrl.fromLocalFile(str(self.target))])
        mime.setText(QUrl.fromLocalFile(str(self.target)).toString())
        for edit, expected in ((self.window.path, self.target),
                               (self.window.building, "KEEP"),
                               (self.window.zone, "KEEP"),
                               (self.window.room, "KEEP")):
            with self.subTest(field=edit.accessibleName()):
                edit.setText("KEEP")
                enter = QDragEnterEvent(QPoint(5, 5), Qt.DropAction.CopyAction, mime,
                                       Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier)
                drop = QDropEvent(QPointF(5, 5), Qt.DropAction.CopyAction, mime,
                                  Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier)
                self.qapp.sendEvent(edit, enter)
                self.qapp.sendEvent(edit, drop)
                if isinstance(expected, Path):
                    self.assertEqual(Path(edit.text()), expected)
                else:
                    self.assertEqual(edit.text(), expected)
                self.assertNotIn("file://", edit.text())

    def test_tooltips_preserve_literal_workbook_text(self):
        report = deepcopy(self.report)
        name = "<b>Steel</b> & Pipe"
        report["results"][0]["family"] = name
        self.window.on_done(report)
        document = QTextDocument()
        document.setHtml(self.window.results.topLevelItem(0).child(1).toolTip(2))
        self.assertEqual(document.toPlainText(), name)
        self.window.path.setText(str(self.root / "<b>schedule.xlsx"))
        document.setHtml(self.widget("selectedFile").toolTip())
        self.assertEqual(document.toPlainText(), "<b>schedule.xlsx")

    def test_missing_index_during_fill_does_not_terminate_application(self):
        code = '''
import sys
from pathlib import Path
from PyQt6.QtCore import QTimer
from PyQt6.QtWidgets import QApplication
sys.path.insert(0, sys.argv[1])
import app
app.SKILL_DIR = Path(sys.argv[2])
qapp = QApplication([])
window = app.App()
window.path.setText(sys.argv[3])
window.start_fill()
window.worker.finished.connect(qapp.quit)
QTimer.singleShot(5000, qapp.quit)
qapp.exec()
qapp.processEvents()
assert window.status.property("state") == "bad"
assert window.fill_btn.isEnabled()
assert window.output_path is None
assert not window.open_btn.isEnabled()
assert window.worker is None
print("MISSING_INDEX_REPORTED")
'''
        result = subprocess.run([sys.executable, "-c", code, str(ROOT),
                                 str(self.root / "absent-index"), str(self.target)],
                                capture_output=True, text=True, timeout=15)
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        self.assertIn("MISSING_INDEX_REPORTED", result.stdout)


if __name__ == "__main__":
    unittest.main(verbosity=2)
