"""Desktop workspace for the deterministic schedule-filling engine."""

import os
import sys
import traceback
from html import escape
from pathlib import Path

from PyQt6.QtCore import Qt, QThread, pyqtSignal
from PyQt6.QtGui import QIcon
from PyQt6.QtWidgets import (
    QApplication, QFileDialog, QFrame, QGridLayout, QHBoxLayout,
    QLabel, QLineEdit, QProgressBar, QPushButton, QScrollArea, QSizePolicy, QStackedWidget,
    QTextEdit, QVBoxLayout, QWidget,
)

# Frozen builds read the user's library beside the executable, not in the unpack directory.
if getattr(sys, "frozen", False):
    SKILL_DIR = Path(sys.executable).resolve().parent
else:
    SKILL_DIR = Path(__file__).resolve().parent
    sys.path.insert(0, str(SKILL_DIR / "scripts"))
import fill_engine
from onboard_library import reference_files
from ui.messages import friendly_error
from ui.styles import build_stylesheet
from ui.theme import SPACE, TIER_STYLE
from ui.widgets import SchedulePreview, MatchResults
from ui.review import ReviewDialog, show_changes
from ui.library import LibraryStatus

ICON_PATH = Path(getattr(sys, '_MEIPASS', SKILL_DIR)) / "app_icon.ico"
STYLE = build_stylesheet()
TITLE = "مطابقة وتعبئة الجداول"

def literal_tooltip(text):
    return "<qt>" + escape(str(text)).replace("\n", "<br>") + "</qt>"


class FillWorker(QThread):
    done = pyqtSignal(dict)
    failed = pyqtSignal(str)

    def __init__(self, target, building, zone, room, reference=None, parent=None):
        super().__init__(parent)
        self.args = (target, building, zone, room, reference)

    def run(self):
        target, building, zone, room, reference = self.args
        try:
            report = fill_engine.run(target, building=building, zone=zone, room=room,
                                     skill_dir=SKILL_DIR, reference_path=reference, desktop_output=True)
        except (Exception, SystemExit) as exc:
            self.failed.emit(f"{type(exc).__name__}: {exc}")
            return
        self.done.emit(report)


class App(QWidget):
    def __init__(self):
        super().__init__()
        self.setObjectName("appRoot")
        self.setWindowTitle('Excel Match')
        if ICON_PATH.exists():
            self.setWindowIcon(QIcon(str(ICON_PATH)))
        self.resize(1180, 780)
        self.setMinimumSize(960, 680)
        self.setAcceptDrops(True)
        self.output_path = None
        self.worker = None
        self.report = None
        self.review_decisions = {}
        self.busy = False
        self._build_ui()
        self._load_library_stats()

    def _build_ui(self):
        root = QVBoxLayout(self)
        root.setContentsMargins(SPACE["xl"], SPACE["lg"], SPACE["xl"], SPACE["md"])
        root.setSpacing(SPACE["lg"])
        header = QHBoxLayout()
        header.setSpacing(SPACE["md"])
        mark = QLabel("▦")
        mark.setObjectName("brandMark")
        mark.setAlignment(Qt.AlignmentFlag.AlignCenter)
        mark.setFixedSize(52, 52)
        header.addWidget(mark)
        title = QLabel(TITLE)
        title.setObjectName("title")
        header.addWidget(title)
        header.addStretch()
        self.library_state = LibraryStatus(self)
        self.chips = self.library_state.chips
        self.library_tag = self.library_state.source
        self.library_browse = QPushButton("فتح فولدر المراجع")
        self.library_browse.setObjectName("libraryBrowse")
        self.library_browse.setToolTip("حط جداول الإكسيل الممتلئة هنا. التطبيق هيقرأها وقت كل تعبئة.")
        self.library_browse.clicked.connect(self.open_library_folder)
        header.addWidget(self.library_state)
        header.addWidget(self.library_browse)
        root.addLayout(header)

        body = QHBoxLayout()
        body.setSpacing(18)
        self.setup_panel = QFrame()
        self.setup_panel.setObjectName("setupPanel")
        self.setup_panel.setMinimumWidth(260)
        self.setup_panel.setMaximumWidth(340)
        setup_shell = QVBoxLayout(self.setup_panel)
        setup_shell.setContentsMargins(SPACE["lg"], SPACE["lg"], SPACE["lg"], SPACE["lg"])
        setup_shell.setSpacing(SPACE["md"])
        self.setup_scroll = QScrollArea()
        self.setup_scroll.setObjectName("setupScroll")
        self.setup_scroll.setFrameShape(QFrame.Shape.NoFrame)
        self.setup_scroll.setWidgetResizable(True)
        self.setup_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.setup_scroll.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        setup_content = QWidget()
        setup_content.setObjectName("setupContent")
        setup = QVBoxLayout(setup_content)
        setup.setContentsMargins(0, 0, 0, 0)
        setup.setSpacing(SPACE["sm"])
        heading = QLabel("ملف العمل")
        heading.setObjectName("sectionTitle")
        setup.addWidget(heading)

        self.drop_zone = QFrame()
        self.drop_zone.setObjectName("dropZone")
        drop_layout = QVBoxLayout(self.drop_zone)
        drop_layout.setContentsMargins(SPACE["md"], SPACE["md"], SPACE["md"], SPACE["md"])
        drop_layout.setSpacing(SPACE["sm"])
        self.selected_file = QLabel("اسحب ملف الجدول هنا")
        self.selected_file.setObjectName("selectedFile")
        self.selected_file.setTextFormat(Qt.TextFormat.PlainText)
        self.selected_file.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.selected_file.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
        drop_layout.addWidget(self.selected_file)
        extensions = QLabel("XLSX  /  XLSM")
        extensions.setObjectName("fileHint")
        extensions.setAlignment(Qt.AlignmentFlag.AlignCenter)
        drop_layout.addWidget(extensions)
        self.browse = QPushButton("اختار ملف")
        self.browse.setObjectName("browseButton")
        self.browse.clicked.connect(self.pick_file)
        drop_layout.addWidget(self.browse)
        setup.addWidget(self.drop_zone)
        self.path = QLineEdit()
        self.path.setObjectName("path")
        self.path.setAccessibleName("مسار ملف الجدول")
        self.path.setPlaceholderText("أو الصق مسار الملف هنا")
        self.path.setLayoutDirection(Qt.LayoutDirection.LeftToRight)
        self.path.setAlignment(Qt.AlignmentFlag.AlignLeft)
        self.path.setAcceptDrops(False)
        self.path.textChanged.connect(self._update_selected_file)
        setup.addWidget(self.path)
        source_title = QLabel("مصدر التعبئة")
        source_title.setObjectName("optionalSection")
        setup.addWidget(source_title)
        self.source_status = QLabel()
        self.source_status.setObjectName("sourceStatus")
        self.source_status.setTextFormat(Qt.TextFormat.PlainText)
        self.source_status.setWordWrap(True)
        setup.addWidget(self.source_status)
        self.reference_name = QLabel()
        self.reference_name.setTextFormat(Qt.TextFormat.PlainText)
        self.reference_name.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        self.reference_name.setLayoutDirection(Qt.LayoutDirection.LeftToRight)
        self.reference_name.setAlignment(Qt.AlignmentFlag.AlignLeft)
        self.reference_name.setWordWrap(True)
        self.reference_name.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
        self.reference_name.hide()
        setup.addWidget(self.reference_name)
        self.reference_toggle = QPushButton("خيارات المرجع")
        self.reference_toggle.setCheckable(True)
        self.reference_toggle.setObjectName("referenceToggle")
        setup.addWidget(self.reference_toggle)
        reference_options = QWidget()
        options_layout = QVBoxLayout(reference_options)
        options_layout.setContentsMargins(0, 0, 0, 0)
        options_layout.setSpacing(SPACE["sm"])
        self.reference_browse = QPushButton("اختار مرجع واحد")
        self.reference_browse.setObjectName("referenceBrowse")
        self.reference_browse.setToolTip("اختار جدولًا ممتلئًا لاستخدامه لوحده في التعبئة.")
        self.reference_browse.clicked.connect(self.pick_reference)
        options_layout.addWidget(self.reference_browse)
        self.reference = QLineEdit()
        self.reference.setObjectName("referencePath")
        self.reference.setAccessibleName("مسار المرجع المختار")
        self.reference.setPlaceholderText("أو الصق مسار المرجع هنا")
        self.reference.setLayoutDirection(Qt.LayoutDirection.LeftToRight)
        self.reference.setAlignment(Qt.AlignmentFlag.AlignLeft)
        self.reference.setClearButtonEnabled(True)
        self.reference.setAcceptDrops(False)
        self.reference.textChanged.connect(self._update_reference)
        options_layout.addWidget(self.reference)
        self.clear_reference = QPushButton("ارجع للمكتبة")
        self.clear_reference.clicked.connect(self.reference.clear)
        self.clear_reference.hide()
        options_layout.addWidget(self.clear_reference)
        reference_options.hide()
        self.reference_toggle.toggled.connect(reference_options.setVisible)
        setup.addWidget(reference_options)

        location_title = QLabel("بيانات الموقع · اختياري")
        location_title.setObjectName("optionalSection")
        setup.addWidget(location_title)
        self.location_fields = QWidget()
        location_grid = QGridLayout()
        location_grid.setHorizontalSpacing(SPACE["sm"])
        location_grid.setVerticalSpacing(SPACE["sm"])
        self.building = QLineEdit()
        self.zone = QLineEdit()
        self.room = QLineEdit()
        for caption, edit, placeholder in (("كود المبنى", self.building, "N3"),
                                            ("المنطقة", self.zone, "Zone-04"),
                                            ("الغرفة", self.room, "1201")):
            edit.setPlaceholderText(placeholder)
            edit.setAccessibleName(caption)
            edit.setLayoutDirection(Qt.LayoutDirection.LeftToRight)
            edit.setAlignment(Qt.AlignmentFlag.AlignLeft)
            edit.setAcceptDrops(False)
        location_grid.addWidget(QLabel("كود المبنى"), 0, 0, 1, 2)
        location_grid.addWidget(self.building, 1, 0, 1, 2)
        location_grid.addWidget(QLabel("المنطقة"), 2, 0)
        location_grid.addWidget(QLabel("الغرفة"), 2, 1)
        location_grid.addWidget(self.zone, 3, 0)
        location_grid.addWidget(self.room, 3, 1)
        location_grid.setContentsMargins(0, 0, 0, 0)
        self.location_fields.setLayout(location_grid)
        setup.addWidget(self.location_fields)
        setup.addStretch(1)
        self.setup_scroll.setWidget(setup_content)
        setup_shell.addWidget(self.setup_scroll, 1)
        self.fill_btn = QPushButton("عبّي الملف")
        self.fill_btn.setObjectName("fillButton")
        self.fill_btn.clicked.connect(self.start_fill)
        setup_shell.addWidget(self.fill_btn)
        note = QLabel("ملفك الأصلي يفضل زي ما هو.\nالناتج بيتحفظ في نسخة منفصلة.")
        note.setObjectName("trustNote")
        note.setAlignment(Qt.AlignmentFlag.AlignCenter)
        setup_shell.addWidget(note)
        body.addWidget(self.setup_panel)

        result_panel = QFrame()
        result_panel.setObjectName("resultsPanel")
        result_layout = QVBoxLayout(result_panel)
        result_layout.setContentsMargins(SPACE["lg"], SPACE["lg"], SPACE["lg"], SPACE["lg"])
        result_layout.setSpacing(SPACE["lg"])
        result_header = QHBoxLayout()
        result_title = QLabel("نتائج المطابقة")
        result_title.setObjectName("sectionTitle")
        result_header.addWidget(result_title)
        result_header.addStretch()
        self.result_count = QLabel("في انتظار الملف")
        self.result_count.setObjectName("resultCount")
        result_header.addWidget(self.result_count)
        result_layout.addLayout(result_header)
        summary = self.summary = QFrame()
        summary.setObjectName("summary")
        summary_layout = QHBoxLayout(summary)
        summary_layout.setContentsMargins(SPACE["md"], SPACE["md"], SPACE["md"], SPACE["md"])
        summary_layout.setSpacing(0)
        self.counts = {}
        self.review_cards = {}
        for tier, (caption, _, _) in TIER_STYLE.items():
            metric = QVBoxLayout()
            metric.setSpacing(SPACE["xxs"])
            number = QLabel("—")
            number.setObjectName("count_" + tier)
            number.setProperty("metric", True)
            number.setProperty("tier", tier)
            number.setAlignment(Qt.AlignmentFlag.AlignCenter)
            label = QLabel(caption)
            label.setObjectName("metricCaption")
            label.setAlignment(Qt.AlignmentFlag.AlignCenter)
            if tier == "HIGH":
                total = QWidget()
                total.setLayoutDirection(Qt.LayoutDirection.LeftToRight)
                total_layout = QHBoxLayout(total)
                total_layout.setContentsMargins(0, 0, 0, 0)
                total_layout.setSpacing(SPACE["xxs"])
                total_layout.addStretch()
                total_layout.addWidget(number)
                self.review_gain = QLabel()
                self.review_gain.setObjectName("reviewGain")
                self.review_gain.setToolTip("عناصر اتعبّت باعتماد يدوي")
                self.review_gain.hide()
                total_layout.addWidget(self.review_gain, 0, Qt.AlignmentFlag.AlignVCenter)
                total_layout.addStretch()
                metric.addWidget(total)
            else:
                metric.addWidget(number)
            metric.addWidget(label)
            if tier in ("MEDIUM", "AMBIGUOUS"):
                card = QPushButton()
                card.setObjectName("reviewMetric")
                card.setAccessibleName(f"مراجعة المطابقات — {caption}")
                card.setToolTip(f"اضغط لمراجعة المطابقات — {caption}")
                card.setCursor(Qt.CursorShape.PointingHandCursor)
                metric.setContentsMargins(6, 4, 6, 4)
                card.setLayout(metric)
                number.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents)
                label.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents)
                card.clicked.connect(lambda checked=False, match_tier=tier: self.open_review(match_tier))
                card.setEnabled(False)
                card.setStyleSheet("""
                    QPushButton#reviewMetric { min-height: 58px; padding: 0; border: 1px solid transparent;
                        border-radius: 8px; background: transparent; }
                    QPushButton#reviewMetric:hover, QPushButton#reviewMetric:focus {
                        background: #FCEBE9; border-color: #D7928C; }
                """)
                summary_layout.addWidget(card, 1)
                self.review_cards[tier] = card
            else:
                summary_layout.addLayout(metric, 1)
            self.counts[tier] = number
        result_layout.addWidget(summary)
        self.result_stack = QStackedWidget()
        self.empty_page = QWidget()
        empty_layout = QVBoxLayout(self.empty_page)
        empty_layout.setSpacing(SPACE["md"])
        empty_layout.addStretch()
        empty_layout.addWidget(SchedulePreview(), 0, Qt.AlignmentFlag.AlignCenter)
        self.empty_title = QLabel("ملفك جاهز للمطابقة؟")
        self.empty_title.setObjectName("emptyState")
        self.empty_title.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.empty_title.setWordWrap(True)
        empty_layout.addWidget(self.empty_title)
        self.empty_hint = QLabel("اختار الجدول من الجانب، واضغط «عبّي الملف».\nالنتائج وتفاصيل المراجعة هتظهر هنا.")
        self.empty_hint.setObjectName("emptyHint")
        self.empty_hint.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.empty_hint.setWordWrap(True)
        empty_layout.addWidget(self.empty_hint)
        self.error_detail = QLabel()
        self.error_detail.setObjectName("errorDetail")
        self.error_detail.setTextFormat(Qt.TextFormat.PlainText)
        self.error_detail.setWordWrap(True)
        self.error_detail.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.error_detail.hide()
        empty_layout.addWidget(self.error_detail)
        self.progress = QProgressBar()
        self.progress.setObjectName("busyProgress")
        self.progress.setRange(0, 0)
        self.progress.setTextVisible(False)
        self.progress.setFixedWidth(180)
        self.progress.hide()
        empty_layout.addWidget(self.progress, 0, Qt.AlignmentFlag.AlignCenter)
        empty_layout.addStretch()
        self.result_stack.addWidget(self.empty_page)

        self.results = MatchResults()
        self.result_stack.addWidget(self.results)
        self.details = QTextEdit()
        self.details.setReadOnly(True)
        self.result_stack.addWidget(self.details)
        result_layout.addWidget(self.result_stack, 1)

        self.status = QLabel()
        self.status.hide()
        self.status.setObjectName("status")
        self.status.setTextFormat(Qt.TextFormat.PlainText)
        self.status.setWordWrap(True)
        self.status.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
        result_layout.addWidget(self.status)
        self.output_path_label = QLabel()
        self.output_path_label.setObjectName("outputPath")
        self.output_path_label.setTextFormat(Qt.TextFormat.PlainText)
        self.output_path_label.setLayoutDirection(Qt.LayoutDirection.LeftToRight)
        self.output_path_label.setAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
        self.output_path_label.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
        self.output_path_label.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        self.output_path_label.hide()
        result_layout.addWidget(self.output_path_label)
        actions = QHBoxLayout()
        actions.setSpacing(SPACE["sm"])
        self.open_btn = QPushButton("فتح الملف الناتج")
        self.open_btn.setObjectName("openButton")
        self.open_btn.setEnabled(False)
        self.open_btn.clicked.connect(self.open_output)
        self.details_btn = QPushButton("التقرير الكامل")
        self.details_btn.setObjectName("detailsButton")
        self.details_btn.setEnabled(False)
        self.details_btn.clicked.connect(self.toggle_details)
        self.changes_btn = QPushButton("عرض التغييرات")
        self.changes_btn.hide()
        self.changes_btn.clicked.connect(lambda: show_changes(self.report, self))
        actions.addWidget(self.changes_btn)
        actions.addWidget(self.open_btn)
        actions.addWidget(self.details_btn)
        actions.addStretch()
        result_layout.addLayout(actions)
        body.addWidget(result_panel, 1)
        root.addLayout(body, 1)

        footer = QHBoxLayout()
        footer.setSpacing(SPACE["sm"])
        footer.addStretch()
        credit = QLabel('by Abdo © 2026')
        credit.setObjectName('creatorCredit')
        credit.setLayoutDirection(Qt.LayoutDirection.LeftToRight)
        footer.addWidget(credit)
        root.addLayout(footer)
        for button in (self.browse, self.reference_browse, self.library_browse,
                       self.fill_btn, self.open_btn, self.details_btn):
            button.setCursor(Qt.CursorShape.PointingHandCursor)
        controls = (self.library_state, self.library_browse, self.browse, self.path, self.reference_toggle,
                    self.reference_browse, self.reference, self.clear_reference,
                    self.building, self.zone, self.room, self.fill_btn, self.results,
                    self.open_btn, self.details_btn)
        for first, second in zip(controls, controls[1:]):
            self.setTabOrder(first, second)

    def _load_library_stats(self):
        self.library_tag.setText('المكتبة: —')
        self.library_tag.setToolTip('')
        for value in self.chips.values():
            value.setText('—')
        folder = SKILL_DIR / "library"
        if folder.is_dir():
            names = [path.name for path in reference_files(folder)]
            self._show_folder_sources(names)
            return
        index_path = SKILL_DIR / "index" / "library_index.json"
        if not index_path.exists():
            self._set_library_source("المكتبة غير جاهزة", bad=True)
            self.setStatus("افتح فولدر المراجع وحط فيه جداول الإكسيل الممتلئة.", False)
            return
        try:
            index = fill_engine.load_index(index_path)
        except (Exception, SystemExit) as exc:
            self._set_library_source("تعذّر قراءة المكتبة", bad=True)
            self.setStatus(f"الفهرس مقروءش: {exc}", False)
            return
        heads = {rec.get("tag_head") for rec in index["families"].values() if rec.get("tag_head")}
        self.chips["عائلات"].setText(str(len(index["families"])))
        self.chips["ثوابت"].setText(str(len(index["constants"])))
        self.chips["أنماط تاج"].setText(str(len(heads)))
        self._set_library_source("الفهرس المحفوظ")
        sources = ", ".join(index["generated_from"])
        self.library_tag.setText("المكتبة: " + sources)
        self.library_tag.setToolTip(literal_tooltip(sources))

    def _set_library_source(self, name, headline=None, bad=False, show_source=True):
        if show_source:
            self.source_status.setText(name)
        self.library_state.setText(headline or name)
        self.library_state.setProperty("state", "bad" if bad else "")
        self.library_state.style().unpolish(self.library_state)
        self.library_state.style().polish(self.library_state)

    def _show_folder_sources(self, names):
        self._set_library_source("فولدر المراجع" if names else "فولدر المراجع فاضي",
                                 f"المكتبة · {len(names)}" if names else None, bad=not names,
                                 show_source=not self.reference.text().strip())
        sources = ", ".join(names)
        self.library_tag.setText("المكتبة: " + (sources or "—"))
        self.library_tag.setToolTip(literal_tooltip(sources))

    def open_library_folder(self):
        folder = SKILL_DIR / "library"
        try:
            folder.mkdir(exist_ok=True)
            os.startfile(str(folder))
            if not self.reference.text().strip():
                self._load_library_stats()
        except OSError as exc:
            self.setStatus("تعذّر فتح فولدر المراجع.", False)
            self.status.setToolTip(literal_tooltip(str(exc)))

    def _update_selected_file(self):
        name = Path(self.path.text().strip()).name if self.path.text().strip() else ""
        self.selected_file.setToolTip(literal_tooltip(name) if name else "")
        text = name or "اسحب ملف الجدول هنا"
        self.selected_file.setText(self.selected_file.fontMetrics().elidedText(
            text, Qt.TextElideMode.ElideMiddle, max(80, self.selected_file.width())))
        self.path.setToolTip(literal_tooltip(self.path.text()) if self.path.text() else "")
        self.selected_file.setLayoutDirection(Qt.LayoutDirection.LeftToRight if name
                                              else Qt.LayoutDirection.RightToLeft)
        self.browse.setText("تغيير الملف" if name else "اختار ملف")

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self._update_selected_file()
        self._update_output_path()

    def _update_output_path(self):
        full = self.output_path or ""
        if not full:
            self.output_path_label.clear()
            return
        width = max(120, self.result_stack.width() - SPACE["lg"])
        self.output_path_label.setText(self.output_path_label.fontMetrics().elidedText(
            full, Qt.TextElideMode.ElideMiddle, width))

    def pick_file(self):
        path, _ = QFileDialog.getOpenFileName(self, "اختار ملف الإكسل الفاضي", "", "Excel (*.xlsx *.xlsm)")
        if path:
            self.path.setText(path.replace("/", os.sep))

    def pick_reference(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "اختار جدولًا مرجعيًا ممتلئًا", "", "Excel (*.xlsx *.xlsm)")
        if path:
            self.reference.setText(path)

    def _update_reference(self):
        path = self.reference.text().strip()
        self.reference_name.setText(Path(path).name if path else "")
        self.reference_name.setToolTip(literal_tooltip(path) if path else "")
        self.reference_name.setVisible(bool(path))
        self.clear_reference.setVisible(bool(path))
        self.reference.setToolTip(literal_tooltip(path) if path else "")
        if path:
            self._set_library_source('مرجع واحد', headline='المكتبة · 1')
            self.library_tag.setText("المرجع: " + Path(path).name)
            self.library_tag.setToolTip(literal_tooltip(path))
            for value in self.chips.values():
                value.setText("—")
        else:
            self._load_library_stats()

    def _drop_highlight(self, enabled):
        self.drop_zone.setProperty("dragging", enabled)
        self.drop_zone.style().unpolish(self.drop_zone)
        self.drop_zone.style().polish(self.drop_zone)
        self.drop_zone.update()

    def dragEnterEvent(self, event):
        if not self.busy and any(url.isLocalFile() and url.toLocalFile().lower().endswith((".xlsx", ".xlsm"))
                                 for url in event.mimeData().urls()):
            self._drop_highlight(True)
            event.acceptProposedAction()
        else:
            event.ignore()

    def dragLeaveEvent(self, event):
        self._drop_highlight(False)
        event.accept()

    def dropEvent(self, event):
        self._drop_highlight(False)
        if self.busy:
            event.ignore()
            return
        for url in event.mimeData().urls():
            local = url.toLocalFile()
            if url.isLocalFile() and local.lower().endswith((".xlsx", ".xlsm")):
                self.path.setText(local)
                event.acceptProposedAction()
                return
        event.ignore()

    def _set_busy(self, busy):
        self.busy = busy
        for widget in (self.path, self.browse, self.reference, self.reference_browse, self.library_browse,
                       self.clear_reference,
                       self.building, self.zone, self.room, self.fill_btn):
            widget.setEnabled(not busy)
        self.fill_btn.setText("جاري التعبئة…" if busy else "عبّي الملف")
        self.open_btn.setEnabled(not busy and self.output_path is not None)
        self.details_btn.setEnabled(not busy and self.report is not None)
        for tier, card in self.review_cards.items():
            card.setEnabled(not busy and bool(self.report and self.report.get(tier.lower())))
        self.changes_btn.setVisible(not busy and self.report is not None and "changes" in self.report)
        self.progress.setVisible(busy)

    def start_fill(self):
        if self.busy:
            return
        self.review_decisions = {}
        target = self.path.text().strip()
        if not target:
            self.setStatus("اختار الملف الأول — بالسحب أو بزر الاختيار.", False)
            self.browse.setFocus()
            return
        if not self.reference.text().strip() and (SKILL_DIR / "library").is_dir():
            self._load_library_stats()
        self.output_path = None
        self.report = None
        self.results.clear()
        self.details.clear()
        self.error_detail.hide()
        self.output_path_label.hide()
        self.details_btn.setText("التقرير الكامل")
        for number in self.counts.values():
            number.setText("—")
        self.review_gain.hide()
        self.result_count.setText("جاري المطابقة")
        self.empty_title.setText("شغال اهو على الجدول اهدى انت بس 😉")
        self.empty_title.setProperty('busy', True)
        self.empty_title.style().unpolish(self.empty_title)
        self.empty_title.style().polish(self.empty_title)
        self.empty_hint.setText("صلّي على النبي")
        self.result_stack.setCurrentWidget(self.empty_page)
        self._set_busy(True)
        self.setStatus("جاري التعبئة والتحقق…", "busy")
        self.worker = FillWorker(target, self.building.text().strip() or None,
                                 self.zone.text().strip() or None,
                                 self.room.text().strip() or None,
                                 reference=self.reference.text().strip() or None, parent=self)
        self.worker.done.connect(self.on_done)
        self.worker.failed.connect(self.on_failed)
        self.worker.finished.connect(self._worker_finished)
        self.worker.start()

    def _worker_finished(self):
        worker = self.worker
        self.worker = None
        self._set_busy(False)
        worker.deleteLater()

    def on_failed(self, message):
        self.empty_title.setProperty('busy', False)
        self.empty_title.style().unpolish(self.empty_title)
        self.empty_title.style().polish(self.empty_title)
        headline, hint = friendly_error(message)
        self.empty_title.setText("التعبئة ما اكتملتش")
        self.empty_hint.setText(hint)
        self.error_detail.setText(str(message))
        self.error_detail.show()
        self.result_count.setText("تعذّرت التعبئة")
        for number in self.counts.values():
            number.setText("—")
        self.review_gain.hide()
        self.result_stack.setCurrentWidget(self.empty_page)
        self.setStatus(headline, False)
        self.status.setToolTip(literal_tooltip(message))
        if self.worker is None:
            self._set_busy(False)

    def on_done(self, report):
        self.empty_title.setProperty('busy', False)
        self.empty_title.style().unpolish(self.empty_title)
        self.empty_title.style().polish(self.empty_title)
        self.report = report
        self.output_path = report["output"]
        if not report.get("reference_path") and (SKILL_DIR / "library").is_dir():
            skipped = set(report.get("library_skipped_files", []))
            self._show_folder_sources([name for name in report["library_sources"] if name not in skipped])
        stats = report['library_stats']
        for caption, key in (("عائلات", "families"), ("ثوابت", "constants"),
                             ("أنماط تاج", "tag_patterns")):
            self.chips[caption].setText(str(stats[key]))
        if report["rows"]:
            self.results.set_results(report["results"])
        else:
            self.results.clear()
        self.details.setPlainText(fill_engine.render_report(report))
        self.details_btn.setText("التقرير الكامل")
        reviewed = {tier: 0 for tier in self.review_cards}
        for row in report["results"]:
            if row.get("manual_record_id"):
                reviewed[row["tier"]] += 1
        for tier, key in (("HIGH", "high"), ("MEDIUM", "medium"), ("AMBIGUOUS", "ambiguous"), ("NO_MATCH", "no_match")):
            self.counts[tier].setText(str(report[key] - reviewed.get(tier, 0)))
        reviewed_total = sum(reviewed.values())
        self.review_gain.setText(f"+{reviewed_total}")
        self.review_gain.setAccessibleName(f"عناصر اتعبّت باعتماد يدوي: {reviewed_total}")
        self.review_gain.setVisible(reviewed_total > 0 and not report["validation_errors"])
        self.result_count.setText(f"{report['rows']} صف تم فحصه")
        self.result_count.setToolTip(literal_tooltip(self.output_path))
        self.error_detail.hide()
        self.output_path_label.setToolTip(literal_tooltip(self.output_path))
        self.output_path_label.show()
        self._update_output_path()
        self.result_stack.setCurrentWidget(self.results if report["rows"] else self.empty_page)
        if not report["rows"]:
            self.empty_title.setText("مفيش صفوف قابلة للمطابقة")
            self.empty_hint.setText("راجع عناوين الأعمدة والصفوف في الملف.\nالتقرير الكامل فيه تفاصيل الفحص.")
        ok = not report["validation_errors"]
        text = ("التعبئة انتهت — التحقق ناجح. راجع الصفوف المتوسطة والغامضة في التقرير."
                if ok else f"التحقق فشل: {len(report['validation_errors'])} خطأ — راجع التقرير قبل استخدام الناتج.")
        if ok and "changes" in report:
            from ui.review import change_summary
            text = change_summary(report["changes"])
        self.setStatus(text, ok)
        if self.worker is None:
            self._set_busy(False)

    def open_review(self, tier):
        if self.busy or not self.report:
            return
        dialog = ReviewDialog(self.report, self.review_decisions, self, tier)
        dialog.exec()
        if dialog.result_report:
            self.on_done(dialog.result_report)

    def toggle_details(self):
        showing = self.result_stack.currentWidget() is self.details
        self.result_stack.setCurrentWidget((self.results if self.report["rows"] else self.empty_page)
                                           if showing else self.details)
        self.details_btn.setText("التقرير الكامل" if showing else "العودة للنتائج")

    def open_output(self):
        if self.output_path and os.path.exists(self.output_path):
            os.startfile(self.output_path)

    def setStatus(self, text, ok):
        self.status.setText(text)
        self.status.setVisible(bool(text))
        self.status.setToolTip("")
        self.status.setProperty("state", "busy" if ok == "busy" else "ok" if ok else "bad")
        self.status.style().unpolish(self.status)
        self.status.style().polish(self.status)

    def closeEvent(self, event):
        if self.busy:
            self.setStatus("استنى التعبئة تخلص قبل إغلاق التطبيق، عشان الملف يتحفظ كامل.", "busy")
            event.ignore()
        else:
            event.accept()


def main():
    try:
        app = QApplication(sys.argv)
        app.setStyle("Fusion")
        app.setStyleSheet(STYLE)
        app.setLayoutDirection(Qt.LayoutDirection.RightToLeft)
        window = App()
        window.show()
        sys.exit(app.exec())
    except SystemExit:
        raise
    except Exception:
        # A windowed executable has no console; preserve startup failures locally.
        (SKILL_DIR / "excel_fill_error.log").write_text(traceback.format_exc(), encoding="utf-8")
        raise


if __name__ == "__main__":
    main()
