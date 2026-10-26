"""Excel Fill — نافذة التطبيق (Qt).

يشغّل محرك التعبئة الحتمي على ملف فاضي ويعرض نتيجة المطابقة في جدول.
استدعاءات fill_engine نفسها زي الأول: run ثم render_report.
"""

import os
import sys
import traceback
from pathlib import Path

from PyQt6.QtCore import Qt, QThread, pyqtSignal
from PyQt6.QtGui import QColor, QFont, QIcon, QPalette
from PyQt6.QtWidgets import (
    QApplication, QFileDialog, QFrame, QGridLayout, QHBoxLayout, QHeaderView,
    QLabel, QLineEdit, QPushButton, QTableWidget, QTableWidgetItem,
    QTextEdit, QVBoxLayout, QWidget,
)

# A frozen build reads the library index next to the .exe, not from the
# temporary folder PyInstaller unpacks it into, and imports the bundled engine.
if getattr(sys, "frozen", False):
    SKILL_DIR = Path(sys.executable).resolve().parent
else:
    SKILL_DIR = Path(__file__).resolve().parent
    sys.path.insert(0, str(SKILL_DIR / "scripts"))
import fill_engine

DATA_FONT = '"Cascadia Mono", Consolas, monospace'
ICON_PATH = SKILL_DIR / "app_icon.ico"

TIER_STYLE = {
    "HIGH": ("مؤكدة", "#0E6B5A", "#E3F1ED"),
    "MEDIUM": ("متوسطة", "#8A5200", "#FBEEDB"),
    "AMBIGUOUS": ("غامضة", "#8E2C1F", "#F9E5E2"),
    "NO_MATCH": ("غير موجودة", "#445660", "#EBEFF1"),
}

STYLE = """
QWidget { background: #EFF3F4; color: #16262E;
          font-family: "Segoe UI Variable Text", "Segoe UI", Tahoma; font-size: 13px; }
QLabel { background: transparent; }
QLabel#title { font-size: 21px; font-weight: 700; }
QLabel#subtitle { color: #5C7280; }
QLabel#chipValue { font-family: %(data)s; font-size: 17px; font-weight: 600; }
QLabel#chipKey { font-size: 10px; color: #6C838F; }
QLabel#status[state="ok"] { color: #0E6B5A; font-weight: 600; }
QLabel#status[state="bad"] { color: #8E2C1F; font-weight: 600; }
QFrame#panel, QFrame#chip { background: #FFFFFF; border: 1px solid #CBD8DC;
                            border-radius: 3px; }
QLineEdit { background: #FFFFFF; border: 1px solid #CBD8DC; border-radius: 3px;
            padding: 7px 9px; }
QLineEdit:focus { border: 1px solid #0E6B5A; }
QLineEdit#path { font-family: %(data)s; }
QPushButton { background: #16262E; color: #FFFFFF; border: none; border-radius: 3px;
              padding: 10px 18px; font-weight: 600; }
QPushButton:hover { background: #223A46; }
QPushButton:disabled { background: #A9B8BF; }
QPushButton#ghost { background: #FFFFFF; color: #16262E; border: 1px solid #CBD8DC;
                    font-weight: 500; padding: 8px 14px; }
QPushButton#ghost:hover { background: #E3EAEC; }
QTableWidget { background: #FFFFFF; alternate-background-color: #F4F8F9;
               border: 1px solid #CBD8DC; border-radius: 3px;
               gridline-color: #E4EBED; font-family: %(data)s; }
QHeaderView::section { background: #E4EBED; color: #40565F; border: none;
                       padding: 6px 8px;
                       font-family: "Segoe UI", Tahoma; font-weight: 600; }
QTextEdit { background: #FFFFFF; border: 1px solid #CBD8DC; border-radius: 3px;
            font-family: %(data)s; }
""" % {"data": DATA_FONT}


class FillWorker(QThread):
    """Long work stays off the UI thread; results arrive through signals."""

    done = pyqtSignal(dict)
    failed = pyqtSignal(str)

    def __init__(self, target, building, zone, room, parent=None):
        super().__init__(parent)
        self.args = (target, building, zone, room)

    def run(self):
        target, building, zone, room = self.args
        try:
            report = fill_engine.run(target, building=building, zone=zone, room=room,
                                     skill_dir=SKILL_DIR)
        except Exception as exc:
            self.failed.emit(f"{type(exc).__name__}: {exc}")
            return
        self.done.emit(report)


class App(QWidget):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Excel Fill — excel-match-v1")
        if ICON_PATH.exists():
            self.setWindowIcon(QIcon(str(ICON_PATH)))
        self.resize(960, 680)
        self.setAcceptDrops(True)
        self.output_path = None
        self.worker = None
        self.report = None
        self._build_ui()
        self._load_library_stats()

    def _build_ui(self):
        root = QVBoxLayout(self)
        root.setSpacing(12)
        root.setContentsMargins(20, 18, 20, 12)

        title = QLabel("تعبئة الجداول من المكتبة")
        title.setObjectName("title")
        subtitle = QLabel("اختار الملف الفاضي — كل صف بيتطابق مع المكتبة، واللي ملهوش مصدر مؤكد بيتساب فاضي ومكتوب في التقرير.")
        subtitle.setObjectName("subtitle")
        subtitle.setWordWrap(True)
        root.addWidget(title)
        root.addWidget(subtitle)

        chips_row = QHBoxLayout()
        chips_row.setSpacing(10)
        self.chips = {}
        for key, caption in (("families", "عائلات"), ("constants", "ثوابت"),
                             ("tags", "أنماط تاج")):
            chip = QFrame()
            chip.setObjectName("chip")
            inner = QVBoxLayout(chip)
            inner.setContentsMargins(12, 7, 12, 8)
            inner.setSpacing(1)
            value = QLabel("—")
            value.setObjectName("chipValue")
            label = QLabel(caption)
            label.setObjectName("chipKey")
            inner.addWidget(value)
            inner.addWidget(label)
            chips_row.addWidget(chip)
            self.chips[caption] = value
        chips_row.addStretch(1)
        root.addLayout(chips_row)

        panel = QFrame()
        panel.setObjectName("panel")
        grid = QGridLayout(panel)
        grid.setContentsMargins(14, 13, 14, 14)
        grid.setHorizontalSpacing(10)
        grid.setVerticalSpacing(9)

        self.path = QLineEdit()
        self.path.setObjectName("path")
        self.path.setPlaceholderText("اسحب ملف .xlsx هنا، أو اضغط اختار ملف")
        browse = QPushButton("اختار ملف")
        browse.setObjectName("ghost")
        browse.clicked.connect(self.pick_file)
        grid.addWidget(self.path, 0, 0, 1, 3)
        grid.addWidget(browse, 0, 3)

        self.building = QLineEdit()
        self.building.setPlaceholderText("N3")
        self.zone = QLineEdit()
        self.zone.setPlaceholderText("Zone-04")
        self.room = QLineEdit()
        self.room.setPlaceholderText("1201")
        for col, (caption, edit) in enumerate((("كود المبنى", self.building),
                                               ("الزون", self.zone),
                                               ("الروم", self.room))):
            grid.addWidget(QLabel(caption), 1, col)
            grid.addWidget(edit, 2, col)
        self.fill_btn = QPushButton("عبّي الملف")
        self.fill_btn.clicked.connect(self.start_fill)
        grid.addWidget(self.fill_btn, 2, 3)
        root.addWidget(panel)

        self.status = QLabel("جاهز.")
        self.status.setObjectName("status")
        root.addWidget(self.status)

        self.table = QTableWidget(0, 5)
        self.table.setHorizontalHeaderLabels(["صف", "Element ID",
                                              "Family and Type", "المطابقة", "درجة"])
        header = self.table.horizontalHeader()
        header.setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)
        for c in (0, 1, 3, 4):
            header.setSectionResizeMode(c, QHeaderView.ResizeMode.ResizeToContents)
        self.table.verticalHeader().setVisible(False)
        self.table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.table.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        self.table.setAlternatingRowColors(True)
        palette = self.table.palette()
        palette.setColor(QPalette.ColorRole.Base, QColor("#FFFFFF"))
        palette.setColor(QPalette.ColorRole.AlternateBase, QColor("#F4F8F9"))
        self.table.setPalette(palette)
        root.addWidget(self.table, 1)

        actions = QHBoxLayout()
        self.open_btn = QPushButton("فتح الملف الناتج")
        self.open_btn.setObjectName("ghost")
        self.open_btn.setEnabled(False)
        self.open_btn.clicked.connect(self.open_output)
        self.details_btn = QPushButton("التقرير الكامل")
        self.details_btn.setObjectName("ghost")
        self.details_btn.setEnabled(False)
        self.details_btn.clicked.connect(self.toggle_details)
        actions.addWidget(self.open_btn)
        actions.addWidget(self.details_btn)
        actions.addStretch(1)
        root.addLayout(actions)

        self.details = QTextEdit()
        self.details.setReadOnly(True)
        self.details.hide()
        root.addWidget(self.details)

        block = QFrame()
        block.setObjectName("panel")
        block_row = QHBoxLayout(block)
        block_row.setContentsMargins(12, 6, 12, 6)
        version = QLabel("excel-match-v1")
        version.setObjectName("chipKey")
        self.library_tag = QLabel("المكتبة: —")
        self.library_tag.setObjectName("chipKey")
        self.library_tag.setStyleSheet(f"font-family: {DATA_FONT};")
        block_row.addWidget(version)
        block_row.addSpacing(16)
        block_row.addWidget(self.library_tag)
        block_row.addStretch(1)
        root.addWidget(block)

    def _load_library_stats(self):
        index_path = SKILL_DIR / "index" / "library_index.json"
        if not index_path.exists():
            self.setStatus("المكتبة مش متجهزة: حط الملفات في library ثم شغّل scripts/onboard_library.py", False)
            return
        try:
            index = fill_engine.load_index(index_path)
        except Exception as exc:
            self.setStatus(f"الفهرس مقروءش: {exc}", False)
            return
        heads = {rec.get("tag_head") for rec in index["families"].values() if rec.get("tag_head")}
        self.chips["عائلات"].setText(str(len(index["families"])))
        self.chips["ثوابت"].setText(str(len(index["constants"])))
        self.chips["أنماط تاج"].setText(str(len(heads)))
        self.library_tag.setText("المكتبة: " + ", ".join(index["generated_from"]))

    def pick_file(self):
        path, _ = QFileDialog.getOpenFileName(self, "اختار ملف الإكسل الفاضي", "",
                                              "Excel (*.xlsx *.xlsm)")
        if path:
            self.path.setText(path.replace("/", os.sep))

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()

    def dropEvent(self, event):
        for url in event.mimeData().urls():
            local = url.toLocalFile()
            if local.lower().endswith((".xlsx", ".xlsm")):
                self.path.setText(local)
                break

    def start_fill(self):
        target = self.path.text().strip()
        if not target:
            self.setStatus("اختار الملف الأول — بالسحب أو بزر الاختيار.", False)
            return
        self.fill_btn.setEnabled(False)
        self.setStatus("المحرك بيشتغل... الملفات الكبيرة ممكن تاخد دقيقة.", True)
        self.worker = FillWorker(target, self.building.text().strip() or None,
                                 self.zone.text().strip() or None,
                                 self.room.text().strip() or None, self)
        self.worker.done.connect(self.on_done)
        self.worker.failed.connect(self.on_failed)
        self.worker.start()

    def on_failed(self, message):
        self.fill_btn.setEnabled(True)
        self.setStatus(f"المحرك توقف: {message}", False)

    def on_done(self, report):
        self.fill_btn.setEnabled(True)
        self.report = report
        self.output_path = report["output"]
        self._fill_table(report)
        self.details.setPlainText(fill_engine.render_report(report))
        self.details.hide()
        self.open_btn.setEnabled(True)
        self.details_btn.setEnabled(True)
        ok = not report["validation_errors"]
        tail = "التحقق ناجح." if ok else f"التحقق فشل: {len(report['validation_errors'])} خطأ."
        self.setStatus(
            f"{report['rows']} صف — مؤكدة {report['high']} · متوسطة {report['medium']} · "
            f"غامضة {report['ambiguous']} · غير موجودة {report['no_match']} · {tail}", ok)

    def _fill_table(self, report):
        rows = report["results"]
        self.table.setRowCount(len(rows))
        for i, res in enumerate(rows):
            caption, ink, paper = TIER_STYLE[res["tier"]]
            cells = [str(res["row"]), res.get("element_id", ""), res["family"],
                     caption, f"{res['score']:.0f}"]
            for c, text in enumerate(cells):
                item = QTableWidgetItem(text)
                if c == 3:
                    item.setForeground(QColor(ink))
                    item.setBackground(QColor(paper))
                    item.setFont(QFont("Segoe UI", 10))
                if c in (0, 1, 4):
                    item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                self.table.setItem(i, c, item)

    def toggle_details(self):
        self.details.setVisible(not self.details.isVisible())

    def open_output(self):
        if self.output_path and os.path.exists(self.output_path):
            os.startfile(self.output_path)

    def setStatus(self, text, ok):
        self.status.setText(text)
        self.status.setProperty("state", "ok" if ok else "bad")
        self.status.style().unpolish(self.status)
        self.status.style().polish(self.status)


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
        # A windowed .exe has no console; leave a readable trace beside it.
        (SKILL_DIR / "excel_fill_error.log").write_text(traceback.format_exc(),
                                                        encoding="utf-8")
        raise


if __name__ == "__main__":
    main()
