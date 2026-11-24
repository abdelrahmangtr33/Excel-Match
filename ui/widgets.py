"""Reusable painted widgets."""

from html import escape

from PyQt6.QtCore import QRectF, Qt
from PyQt6.QtGui import QColor, QFont, QPainter, QPen
from PyQt6.QtWidgets import (
    QHeaderView, QSizePolicy, QTreeWidget, QTreeWidgetItem, QWidget,
)

from ui.theme import COLORS, TIER_STYLE


class SchedulePreview(QWidget):
    """Empty-state illustration; scales horizontally with the available space."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setMinimumWidth(150)
        self.setMaximumWidth(260)
        self.setFixedHeight(116)
        self.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)

    def paintEvent(self, event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        painter.scale(self.width() / 210.0, 1.0)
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


class MatchResults(QTreeWidget):
    """Show each match tier as a collapsible group in a single scrollable view."""

    COLUMNS = ("الصف", "رقم العنصر", "العائلة والنوع", "الدرجة")

    def __init__(self):
        super().__init__()
        self.setObjectName("matchResults")
        self.setAccessibleName("نتائج المطابقة حسب الفئة")
        self.setHeaderLabels(self.COLUMNS)
        self.setHeaderHidden(True)
        self.setIndentation(16)
        self.setUniformRowHeights(True)
        self.setTextElideMode(Qt.TextElideMode.ElideMiddle)
        header = self.header()
        header.setSectionResizeMode(QHeaderView.ResizeMode.Fixed)
        header.setStretchLastSection(False)
        header.setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)
        self.setColumnWidth(0, 126)
        self.setColumnWidth(1, 100)
        self.setColumnWidth(3, 64)
        self.itemClicked.connect(self._toggle_group)

    def _toggle_group(self, item, _column):
        if item.parent() is None and item.childCount():
            item.setExpanded(not item.isExpanded())

    def keyPressEvent(self, event):
        item = self.currentItem()
        if (event.key() in (Qt.Key.Key_Space, Qt.Key.Key_Return, Qt.Key.Key_Enter)
                and item is not None and item.parent() is None):
            self._toggle_group(item, 0)
            event.accept()
            return
        super().keyPressEvent(event)

    def set_results(self, rows):
        self.clear()
        styles = dict(TIER_STYLE)
        if any(r.get("manual_record_id") for r in rows):
            styles["REVIEWED"] = ("تمت المراجعة يدويًا", "#23734C", "#E3F3E9")
        by_tier = {tier: [] for tier in styles}
        for row in rows:
            by_tier["REVIEWED" if row.get("manual_record_id") else row["tier"]].append(row)

        for tier, (caption, ink, paper) in styles.items():
            matches = by_tier[tier]
            group = QTreeWidgetItem(self, [caption, "", "", str(len(matches))])
            for column in range(self.columnCount()):
                group.setBackground(column, QColor(COLORS["slate"]))
            for column in (0, 3):
                group.setForeground(column, QColor(ink))
                group.setFont(column, QFont("Segoe UI", 10, QFont.Weight.DemiBold))
            group.setBackground(3, QColor(paper))
            group.setTextAlignment(3, Qt.AlignmentFlag.AlignCenter)
            if not matches:
                continue
            headings = QTreeWidgetItem(group, self.COLUMNS)
            headings.setFlags(Qt.ItemFlag.ItemIsEnabled)
            for column in range(self.columnCount()):
                headings.setBackground(column, QColor("#F1F5F6"))
                headings.setForeground(column, QColor(COLORS["muted"]))
                headings.setTextAlignment(column, Qt.AlignmentFlag.AlignLeft if column == 2
                                          else Qt.AlignmentFlag.AlignCenter)
            for index, row in enumerate(matches):
                fields = (str(row["row"]), row.get("element_id", ""), row["family"] + (" — تمت المراجعة يدويًا" if row.get("manual_record_id") else ""), f"{row['score']:.0f}")
                item = QTreeWidgetItem(group, fields)
                for column, value in enumerate(fields):
                    item.setToolTip(column, "<qt>" + escape(value) + "</qt>")
                    item.setFont(column, QFont("Cascadia Mono", 10))
                    item.setTextAlignment(column, Qt.AlignmentFlag.AlignLeft if column == 2
                                          else Qt.AlignmentFlag.AlignCenter)
                    if index % 2:
                        item.setBackground(column, QColor(COLORS["slate"]))
            group.setExpanded(tier == "HIGH" and len(matches) <= 5)
