"""Desktop workspace for the deterministic schedule-filling engine."""

import os
import sys
import traceback
from html import escape
from pathlib import Path

from PyQt6.QtCore import QRectF, Qt, QThread, pyqtSignal
from PyQt6.QtGui import QColor, QFont, QIcon, QPainter, QPen
from PyQt6.QtWidgets import (
    QApplication, QFileDialog, QFrame, QGridLayout, QHBoxLayout, QHeaderView,
    QLabel, QLineEdit, QProgressBar, QPushButton, QSizePolicy, QStackedWidget,
    QStyle, QStyledItemDelegate, QStyleOptionViewItem, QTableWidget,
    QTableWidgetItem, QTextEdit, QVBoxLayout, QWidget,
)

# Frozen builds read the user's library beside the executable, not in the unpack directory.
if getattr(sys, "frozen", False):
    SKILL_DIR = Path(sys.executable).resolve().parent
else:
    SKILL_DIR = Path(__file__).resolve().parent
    sys.path.insert(0, str(SKILL_DIR / "scripts"))
import fill_engine

ICON_PATH = SKILL_DIR / "app_icon.ico"
COLORS = {
    "canvas": "#F3F6F7", "paper": "#FFFFFF", "ink": "#20373D",
    "muted": "#647980", "line": "#DAE5E4", "green": "#147D64",
    "green_dark": "#10644F", "mint": "#EAF5F0", "slate": "#F5F8F9",
}
TIER_STYLE = {
    "HIGH": ("مؤكدة", "#14735B", "#E7F4ED"),
    "MEDIUM": ("متوسطة", "#8A590A", "#FCF1DB"),
    "AMBIGUOUS": ("غامضة", "#A33E39", "#FBECE9"),
    "NO_MATCH": ("غير موجودة", "#566B77", "#EDF1F5"),
}

STYLE = """
QWidget { color: %(ink)s; font-family: "Segoe UI", Tahoma; font-size: 14px; }
QWidget#appRoot { background: %(canvas)s; }
QLabel { background: transparent; border: none; }
QLabel#title { font-size: 25px; font-weight: 700; }
QLabel#subtitle, QLabel#muted { color: %(muted)s; font-size: 12px; }
QLabel#sectionTitle { font-size: 17px; font-weight: 700; }
QLabel#brandMark { background: %(green)s; color: white; border-radius: 13px;
                    font-family: "Segoe UI Symbol"; font-size: 29px; }
QLabel#libraryState { color: %(green_dark)s; background: %(mint)s;
                     border-radius: 12px; padding: 5px 12px; font-size: 12px; }
QLabel#libraryState[state="bad"] { background: #FBECE9; color: #A33E39; }
QLabel#optional { color: %(muted)s; background: %(slate)s;
                 border-radius: 8px; padding: 2px 8px; font-size: 11px; }
QFrame#setupPanel, QFrame#resultsPanel { background: %(paper)s;
    border: 1px solid %(line)s; border-radius: 16px; }
QFrame#dropZone { background: #F7FBF9; border: 1px dashed #9CC9B7; border-radius: 11px; }
QFrame#dropZone[dragging="true"] { background: #DDF1E7; border: 2px solid %(green)s; }
QLabel#selectedFile { font-size: 13px; font-weight: 600; }
QLabel#fileHint { color: %(muted)s; font-size: 11px; }
QLineEdit { background: %(paper)s; border: 1px solid %(line)s; border-radius: 8px;
            padding: 7px 10px; min-height: 20px; selection-background-color: %(green)s; }
QLineEdit:hover { border-color: #A8C4BD; }
QLineEdit:focus { border: 1px solid %(green)s; background: #FAFDFB; }
QLineEdit:disabled { background: %(slate)s; color: %(muted)s; }
QLineEdit#path { font-size: 11px; color: %(muted)s; }
QPushButton { background: %(paper)s; border: 1px solid %(line)s; border-radius: 8px;
              padding: 8px 14px; min-height: 20px; font-weight: 600; }
QPushButton:hover { background: %(mint)s; border-color: #A8C4BD; }
QPushButton:pressed { background: #DDEEE6; }
QPushButton:focus { border: 2px solid %(green)s; padding: 7px 13px; }
QPushButton:disabled { color: #8D9D9F; background: %(slate)s; border-color: #E7EDEC; }
QPushButton#fillButton { background: %(green)s; color: white; border-color: %(green)s;
                        font-size: 15px; min-height: 26px; }
QPushButton#fillButton:hover { background: %(green_dark)s; }
QPushButton#fillButton:pressed { background: #0B5442; }
QPushButton#fillButton:focus { border: 2px solid #69C5A1; }
QPushButton#fillButton:disabled { background: #BDCEC7; color: #F8FBF9; border-color: #BDCEC7; }
QPushButton#browseButton { color: %(green_dark)s; background: white; border-color: #C3DDD1; }
QPushButton#browseButton:hover { background: %(mint)s; }
QLabel#trustNote { color: %(muted)s; font-size: 11px; }
QFrame#summary { background: %(slate)s; border-radius: 11px; border: none; }
QLabel[metric="true"] { font-family: "Segoe UI", Tahoma; font-size: 26px; font-weight: 600; }
QLabel[metric="true"][tier="HIGH"] { color: #14735B; }
QLabel[metric="true"][tier="MEDIUM"] { color: #8A590A; }
QLabel[metric="true"][tier="AMBIGUOUS"] { color: #A33E39; }
QLabel[metric="true"][tier="NO_MATCH"] { color: #566B77; }
QLabel#metricCaption { font-size: 12px; color: %(muted)s; }
QLabel#resultCount { color: %(muted)s; font-size: 12px; }
QLabel#emptyState { font-size: 20px; font-weight: 600; }
QLabel#emptyHint { color: %(muted)s; font-size: 13px; }
QLabel#status { border-radius: 9px; background: %(slate)s; color: %(muted)s;
                padding: 9px 12px; font-size: 12px; }
QLabel#status[state="ok"] { background: %(mint)s; color: %(green_dark)s; }
QLabel#status[state="bad"] { background: #FBECE9; color: #A33E39; }
QLabel#status[state="busy"] { background: #EDF4F8; color: #365D72; }
QProgressBar { border: none; background: #DDEAE4; border-radius: 3px; max-height: 6px; }
QProgressBar::chunk { background: %(green)s; border-radius: 3px; }
QTableWidget { background: %(paper)s; alternate-background-color: #F8FAFB; border: none;
               selection-background-color: #E1F0EA; selection-color: %(ink)s; }
QTableWidget::item { border: none; padding: 0px 8px; }
QTableWidget::item:selected { background: #E1F0EA; color: %(ink)s; }
QHeaderView::section { background: #F1F5F6; color: %(muted)s; border: none;
                       border-bottom: 1px solid %(line)s; padding: 10px 8px;
                       font-size: 12px; font-weight: 600; }
QTextEdit { background: #FAFCFB; border: 1px solid %(line)s; border-radius: 9px;
            padding: 12px; font-family: "Segoe UI", Tahoma; font-size: 13px; }
QScrollBar:vertical { background: #F5F8F9; width: 10px; margin: 0; }
QScrollBar::handle:vertical { background: #C5D4D1; border-radius: 5px; min-height: 28px; }
QScrollBar::handle:vertical:hover { background: #9DB7AE; }
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical { height: 0; }
QScrollBar::add-page:vertical, QScrollBar::sub-page:vertical { background: transparent; }
QScrollBar:horizontal { background: #F5F8F9; height: 10px; margin: 0; }
QScrollBar::handle:horizontal { background: #C5D4D1; border-radius: 5px; min-width: 28px; }
QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal { width: 0; }
QScrollBar::add-page:horizontal, QScrollBar::sub-page:horizontal { background: transparent; }
QLabel#footer, QLabel#chipKey { color: %(muted)s; font-size: 11px; }
QLabel#chipValue { font-size: 12px; font-weight: 700; }
QToolTip { background: %(ink)s; color: white; border: none; padding: 6px; }
""" % COLORS


def literal_tooltip(text):
    return "<qt>" + escape(str(text)).replace("\n", "<br>") + "</qt>"


class SchedulePreview(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setFixedSize(210, 116)

    def paintEvent(self, event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        painter.setPen(QPen(QColor(COLORS["line"]), 1))
        painter.setBrush(QColor(COLORS["paper"]))
        painter.drawRoundedRect(QRectF(7, 6, 196, 103), 12, 12)
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(QColor(COLORS["mint"]))
        painter.drawRoundedRect(QRectF(16, 15, 178, 20), 5, 5)
        for row in range(3):
            y = 45 + row * 19
            painter.setBrush(QColor("#E7EEEE"))
            painter.drawRoundedRect(QRectF(83, y, 100 - row * 16, 6), 3, 3)
            painter.setBrush(QColor("#B6DCCB"))
            painter.drawRoundedRect(QRectF(24, y, 34, 6), 3, 3)
        painter.end()


class TierDelegate(QStyledItemDelegate):
    def paint(self, painter, option, index):
        style = QStyleOptionViewItem(option)
        self.initStyleOption(style, index)
        style.text = ""
        option.widget.style().drawControl(QStyle.ControlElement.CE_ItemViewItem, style, painter, option.widget)
        caption, ink, paper = TIER_STYLE[index.data(Qt.ItemDataRole.UserRole)]
        painter.save()
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        font = QFont("Segoe UI", 10)
        painter.setFont(font)
        width = min(option.rect.width() - 8, painter.fontMetrics().horizontalAdvance(caption) + 22)
        rect = QRectF(option.rect.center().x() - width / 2, option.rect.center().y() - 12, width, 24)
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(QColor(paper))
        painter.drawRoundedRect(rect, 11, 11)
        painter.setPen(QColor(ink))
        painter.drawText(rect, Qt.AlignmentFlag.AlignCenter, caption)
        painter.restore()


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
                                     skill_dir=SKILL_DIR, reference_path=reference)
        except (Exception, SystemExit) as exc:
            self.failed.emit(f"{type(exc).__name__}: {exc}")
            return
        self.done.emit(report)


class App(QWidget):
    def __init__(self):
        super().__init__()
        self.setObjectName("appRoot")
        self.setWindowTitle("Excel Fill — excel-match-v1")
        if ICON_PATH.exists():
            self.setWindowIcon(QIcon(str(ICON_PATH)))
        self.resize(1180, 780)
        self.setMinimumSize(960, 680)
        self.setAcceptDrops(True)
        self.output_path = None
        self.worker = None
        self.report = None
        self.busy = False
        self._build_ui()
        self._load_library_stats()

    def _build_ui(self):
        root = QVBoxLayout(self)
        root.setContentsMargins(24, 18, 24, 12)
        root.setSpacing(16)
        header = QHBoxLayout()
        header.setSpacing(13)
        mark = QLabel("▦")
        mark.setObjectName("brandMark")
        mark.setAlignment(Qt.AlignmentFlag.AlignCenter)
        mark.setFixedSize(52, 52)
        header.addWidget(mark)
        titles = QVBoxLayout()
        titles.setSpacing(2)
        title = QLabel("تعبئة الجداول")
        title.setObjectName("title")
        subtitle = QLabel("من مكتبتك الموثّقة، من غير تخمين")
        subtitle.setObjectName("subtitle")
        titles.addWidget(title)
        titles.addWidget(subtitle)
        header.addLayout(titles)
        header.addStretch()
        self.library_state = QLabel("المكتبة")
        self.library_state.setObjectName("libraryState")
        header.addWidget(self.library_state, 0, Qt.AlignmentFlag.AlignVCenter)
        root.addLayout(header)

        body = QHBoxLayout()
        body.setSpacing(18)
        self.setup_panel = QFrame()
        self.setup_panel.setObjectName("setupPanel")
        self.setup_panel.setFixedWidth(292)
        setup = QVBoxLayout(self.setup_panel)
        setup.setContentsMargins(18, 18, 18, 16)
        setup.setSpacing(12)
        heading = QLabel("ملف العمل")
        heading.setObjectName("sectionTitle")
        setup.addWidget(heading)

        self.drop_zone = QFrame()
        self.drop_zone.setObjectName("dropZone")
        drop_layout = QVBoxLayout(self.drop_zone)
        drop_layout.setContentsMargins(12, 14, 12, 14)
        drop_layout.setSpacing(8)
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
        reference_row = QHBoxLayout()
        reference_row.setSpacing(6)
        self.reference_browse = QPushButton("الجدول القديم")
        self.reference_browse.setObjectName("referenceBrowse")
        self.reference_browse.setToolTip("اختياري: اختار جدولًا ممتلئًا بدل المكتبة لهذا التشغيل فقط.")
        self.reference_browse.clicked.connect(self.pick_reference)
        self.reference = QLineEdit()
        self.reference.setObjectName("referencePath")
        self.reference.setAccessibleName("مسار الجدول القديم")
        self.reference.setPlaceholderText("المكتبة الحالية")
        self.reference.setLayoutDirection(Qt.LayoutDirection.LeftToRight)
        self.reference.setClearButtonEnabled(True)
        self.reference.setAcceptDrops(False)
        self.reference.textChanged.connect(self._update_reference)
        reference_row.addWidget(self.reference_browse)
        reference_row.addWidget(self.reference, 1)
        setup.addLayout(reference_row)

        location_title = QHBoxLayout()
        location_label = QLabel("بيانات الموقع")
        location_label.setObjectName("sectionTitle")
        location_title.addWidget(location_label)
        location_title.addStretch()
        optional = QLabel("اختياري")
        optional.setObjectName("optional")
        location_title.addWidget(optional)
        setup.addLayout(location_title)
        location_grid = QGridLayout()
        location_grid.setHorizontalSpacing(10)
        location_grid.setVerticalSpacing(6)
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
        setup.addLayout(location_grid)
        setup.addStretch(1)
        self.fill_btn = QPushButton("عبّي الملف")
        self.fill_btn.setObjectName("fillButton")
        self.fill_btn.clicked.connect(self.start_fill)
        setup.addWidget(self.fill_btn)
        note = QLabel("ملفك الأصلي يفضل زي ما هو.\nالناتج بيتحفظ في نسخة منفصلة.")
        note.setObjectName("trustNote")
        note.setAlignment(Qt.AlignmentFlag.AlignCenter)
        setup.addWidget(note)
        body.addWidget(self.setup_panel)

        result_panel = QFrame()
        result_panel.setObjectName("resultsPanel")
        result_layout = QVBoxLayout(result_panel)
        result_layout.setContentsMargins(18, 18, 18, 16)
        result_layout.setSpacing(14)
        result_header = QHBoxLayout()
        result_title = QLabel("نتائج المطابقة")
        result_title.setObjectName("sectionTitle")
        result_header.addWidget(result_title)
        result_header.addStretch()
        self.result_count = QLabel("في انتظار الملف")
        self.result_count.setObjectName("resultCount")
        result_header.addWidget(self.result_count)
        result_layout.addLayout(result_header)
        summary = QFrame()
        summary.setObjectName("summary")
        summary_layout = QHBoxLayout(summary)
        summary_layout.setContentsMargins(10, 10, 10, 10)
        summary_layout.setSpacing(0)
        self.counts = {}
        for tier, (caption, _, _) in TIER_STYLE.items():
            metric = QVBoxLayout()
            metric.setSpacing(1)
            number = QLabel("—")
            number.setObjectName("count_" + tier)
            number.setProperty("metric", True)
            number.setProperty("tier", tier)
            number.setAlignment(Qt.AlignmentFlag.AlignCenter)
            label = QLabel(caption)
            label.setObjectName("metricCaption")
            label.setAlignment(Qt.AlignmentFlag.AlignCenter)
            metric.addWidget(number)
            metric.addWidget(label)
            summary_layout.addLayout(metric, 1)
            self.counts[tier] = number
        result_layout.addWidget(summary)

        self.result_stack = QStackedWidget()
        self.empty_page = QWidget()
        empty_layout = QVBoxLayout(self.empty_page)
        empty_layout.setSpacing(10)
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
        self.progress = QProgressBar()
        self.progress.setObjectName("busyProgress")
        self.progress.setRange(0, 0)
        self.progress.setTextVisible(False)
        self.progress.setFixedWidth(180)
        self.progress.hide()
        empty_layout.addWidget(self.progress, 0, Qt.AlignmentFlag.AlignCenter)
        empty_layout.addStretch()
        self.result_stack.addWidget(self.empty_page)

        self.table = QTableWidget(0, 5)
        self.table.setHorizontalHeaderLabels(["الصف", "رقم العنصر", "العائلة والنوع", "المطابقة", "الدرجة"])
        header = self.table.horizontalHeader()
        header.setSectionResizeMode(QHeaderView.ResizeMode.Fixed)
        header.setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)
        for col, width in ((0, 48), (1, 96), (3, 106), (4, 58)):
            self.table.setColumnWidth(col, width)
        self.table.verticalHeader().setVisible(False)
        self.table.verticalHeader().setDefaultSectionSize(42)
        self.table.setShowGrid(False)
        self.table.setWordWrap(False)
        self.table.setTextElideMode(Qt.TextElideMode.ElideMiddle)
        self.table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.table.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        self.table.setAlternatingRowColors(True)
        self.table.setItemDelegateForColumn(3, TierDelegate(self.table))
        self.result_stack.addWidget(self.table)
        self.details = QTextEdit()
        self.details.setReadOnly(True)
        self.result_stack.addWidget(self.details)
        result_layout.addWidget(self.result_stack, 1)

        self.status = QLabel("جاهز — التعبئة بتتم على جهازك.")
        self.status.setObjectName("status")
        self.status.setTextFormat(Qt.TextFormat.PlainText)
        self.status.setWordWrap(True)
        self.status.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
        result_layout.addWidget(self.status)
        actions = QHBoxLayout()
        actions.setSpacing(8)
        self.open_btn = QPushButton("فتح الملف الناتج")
        self.open_btn.setEnabled(False)
        self.open_btn.clicked.connect(self.open_output)
        self.details_btn = QPushButton("التقرير الكامل")
        self.details_btn.setEnabled(False)
        self.details_btn.clicked.connect(self.toggle_details)
        actions.addWidget(self.open_btn)
        actions.addWidget(self.details_btn)
        actions.addStretch()
        result_layout.addLayout(actions)
        body.addWidget(result_panel, 1)
        root.addLayout(body, 1)

        footer = QHBoxLayout()
        footer.setSpacing(8)
        self.chips = {}
        for caption in ("عائلات", "ثوابت", "أنماط تاج"):
            value = QLabel("—")
            value.setObjectName("chipValue")
            label = QLabel(caption)
            label.setObjectName("chipKey")
            footer.addWidget(value)
            footer.addWidget(label)
            footer.addSpacing(9)
            self.chips[caption] = value
        footer.addStretch()
        self.library_tag = QLabel("المكتبة: —")
        self.library_tag.setObjectName("footer")
        self.library_tag.setTextFormat(Qt.TextFormat.PlainText)
        self.library_tag.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
        footer.addWidget(self.library_tag, 1)
        root.addLayout(footer)
        for button in (self.browse, self.reference_browse, self.fill_btn, self.open_btn, self.details_btn):
            button.setCursor(Qt.CursorShape.PointingHandCursor)
        controls = (self.browse, self.path, self.reference_browse, self.reference,
                    self.building, self.zone, self.room, self.fill_btn,
                    self.table, self.open_btn, self.details_btn)
        for first, second in zip(controls, controls[1:]):
            self.setTabOrder(first, second)

    def _load_library_stats(self):
        index_path = SKILL_DIR / "index" / "library_index.json"
        if not index_path.exists():
            self.library_state.setText("المكتبة غير جاهزة")
            self.library_state.setProperty("state", "bad")
            self.setStatus("المكتبة مش متجهزة. لازم ملف فهرس المكتبة يبقى موجود جنب التطبيق داخل مجلد الفهرس.", False)
            return
        try:
            index = fill_engine.load_index(index_path)
        except (Exception, SystemExit) as exc:
            self.library_state.setText("تعذّر قراءة المكتبة")
            self.library_state.setProperty("state", "bad")
            self.setStatus(f"الفهرس مقروءش: {exc}", False)
            return
        heads = {rec.get("tag_head") for rec in index["families"].values() if rec.get("tag_head")}
        self.chips["عائلات"].setText(str(len(index["families"])))
        self.chips["ثوابت"].setText(str(len(index["constants"])))
        self.chips["أنماط تاج"].setText(str(len(heads)))
        self.library_state.setText("المكتبة جاهزة")
        sources = ", ".join(index["generated_from"])
        self.library_tag.setText("المكتبة: " + sources)
        self.library_tag.setToolTip(literal_tooltip(sources))

    def _update_selected_file(self):
        name = Path(self.path.text().strip()).name if self.path.text().strip() else ""
        self.selected_file.setToolTip(literal_tooltip(name) if name else "")
        text = name or "اسحب ملف الجدول هنا"
        self.selected_file.setText(self.selected_file.fontMetrics().elidedText(
            text, Qt.TextElideMode.ElideMiddle, max(80, self.selected_file.width())))
        self.path.setToolTip(literal_tooltip(self.path.text()) if self.path.text() else "")

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self._update_selected_file()

    def pick_file(self):
        path, _ = QFileDialog.getOpenFileName(self, "اختار ملف الإكسل الفاضي", "", "Excel (*.xlsx *.xlsm)")
        if path:
            self.path.setText(path.replace("/", os.sep))

    def pick_reference(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "اختار الجدول القديم الممتلئ والموثوق", "", "Excel (*.xlsx *.xlsm)")
        if path:
            self.reference.setText(path)

    def _update_reference(self):
        path = self.reference.text().strip()
        self.reference.setToolTip(literal_tooltip(path) if path else "المكتبة الحالية هي المرجع.")
        if path:
            self.library_state.setText("مرجع مختار لهذا التشغيل")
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
        for widget in (self.path, self.browse, self.reference, self.reference_browse,
                       self.building, self.zone, self.room, self.fill_btn):
            widget.setEnabled(not busy)
        self.fill_btn.setText("جاري التعبئة…" if busy else "عبّي الملف")
        self.open_btn.setEnabled(not busy and self.output_path is not None)
        self.details_btn.setEnabled(not busy and self.report is not None)
        self.progress.setVisible(busy)

    def start_fill(self):
        if self.busy:
            return
        target = self.path.text().strip()
        if not target:
            self.setStatus("اختار الملف الأول — بالسحب أو بزر الاختيار.", False)
            self.browse.setFocus()
            return
        self.output_path = None
        self.report = None
        self.table.setRowCount(0)
        self.details.clear()
        self.details_btn.setText("التقرير الكامل")
        for number in self.counts.values():
            number.setText("—")
        self.result_count.setText("جاري المطابقة")
        self.empty_title.setText("بنطابق صفوف الملف")
        self.empty_hint.setText("التعبئة والتحقق شغالين على جهازك.\nالملفات الكبيرة ممكن تاخد دقيقة.")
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
        self.empty_title.setText("التعبئة ما اكتملتش")
        self.empty_hint.setText("راجع الملف ورسالة الخطأ، وبعدها جرّب تاني.")
        self.result_count.setText("تعذّرت التعبئة")
        self.setStatus(f"المحرك توقف: {message}", False)
        if self.worker is None:
            self._set_busy(False)

    def on_done(self, report):
        self.report = report
        self.output_path = report["output"]
        self._fill_table(report)
        self.details.setPlainText(fill_engine.render_report(report))
        self.details_btn.setText("التقرير الكامل")
        for tier, key in (("HIGH", "high"), ("MEDIUM", "medium"), ("AMBIGUOUS", "ambiguous"), ("NO_MATCH", "no_match")):
            self.counts[tier].setText(str(report[key]))
        self.result_count.setText(f"{report['rows']} صف تم فحصه")
        self.result_count.setToolTip(literal_tooltip(self.output_path))
        self.result_stack.setCurrentWidget(self.table if report["rows"] else self.empty_page)
        if not report["rows"]:
            self.empty_title.setText("مفيش صفوف قابلة للمطابقة")
            self.empty_hint.setText("راجع عناوين الأعمدة والصفوف في الملف.\nالتقرير الكامل فيه تفاصيل الفحص.")
        ok = not report["validation_errors"]
        text = ("التعبئة انتهت — التحقق ناجح. راجع الصفوف المتوسطة والغامضة في التقرير."
                if ok else f"التحقق فشل: {len(report['validation_errors'])} خطأ — راجع التقرير قبل استخدام الناتج.")
        self.setStatus(text, ok)
        if self.worker is None:
            self._set_busy(False)

    def _fill_table(self, report):
        self.table.setRowCount(len(report["results"]))
        for i, res in enumerate(report["results"]):
            caption, ink, _ = TIER_STYLE[res["tier"]]
            cells = [str(res["row"]), res.get("element_id", ""), res["family"], caption, f"{res['score']:.0f}"]
            for col, text in enumerate(cells):
                item = QTableWidgetItem(text)
                item.setToolTip(literal_tooltip(text))
                if col == 3:
                    item.setData(Qt.ItemDataRole.UserRole, res["tier"])
                    item.setForeground(QColor(ink))
                else:
                    item.setFont(QFont("Cascadia Mono", 9))
                item.setTextAlignment(Qt.AlignmentFlag.AlignCenter if col != 2
                                      else Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
                self.table.setItem(i, col, item)

    def toggle_details(self):
        showing = self.result_stack.currentWidget() is self.details
        self.result_stack.setCurrentWidget((self.table if self.report["rows"] else self.empty_page)
                                           if showing else self.details)
        self.details_btn.setText("التقرير الكامل" if showing else "العودة للنتائج")

    def open_output(self):
        if self.output_path and os.path.exists(self.output_path):
            os.startfile(self.output_path)

    def setStatus(self, text, ok):
        self.status.setText(text)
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
