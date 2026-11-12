"""Reusable painted widgets."""

from PyQt6.QtCore import QRectF, Qt
from PyQt6.QtGui import QColor, QFont, QPainter, QPen
from PyQt6.QtWidgets import (
    QSizePolicy, QStyle, QStyledItemDelegate, QStyleOptionViewItem, QWidget,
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


class TierDelegate(QStyledItemDelegate):
    """Paints the match tier as a text+color badge, never color alone."""

    def paint(self, painter, option, index):
        style = QStyleOptionViewItem(option)
        self.initStyleOption(style, index)
        style.text = ""
        option.widget.style().drawControl(QStyle.ControlElement.CE_ItemViewItem, style, painter, option.widget)
        caption, ink, paper = TIER_STYLE[index.data(Qt.ItemDataRole.UserRole)]
        painter.save()
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        painter.setFont(QFont("Segoe UI", 10))
        width = min(option.rect.width() - 8, painter.fontMetrics().horizontalAdvance(caption) + 22)
        rect = QRectF(option.rect.center().x() - width / 2, option.rect.center().y() - 12, width, 24)
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(QColor(paper))
        painter.drawRoundedRect(rect, 11, 11)
        painter.setPen(QColor(ink))
        painter.drawText(rect, Qt.AlignmentFlag.AlignCenter, caption)
        painter.restore()