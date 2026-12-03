"""Compact reference details revealed by a delayed hover."""

from PyQt6.QtCore import QEvent, QPoint, Qt, QTimer
from PyQt6.QtWidgets import QFrame, QHBoxLayout, QLabel, QVBoxLayout


class LibraryStatus(QLabel):
    def __init__(self, parent):
        super().__init__('المكتبة', parent)
        self.setObjectName('libraryState')
        self.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        self.setAccessibleName('المكتبة، تفاصيل مصدر التعبئة')
        self.details = QFrame(self, Qt.WindowType.ToolTip)
        self.details.setObjectName('libraryDetails')
        self.details.setFixedWidth(268)
        self.details.setAttribute(Qt.WidgetAttribute.WA_ShowWithoutActivating)
        layout = QVBoxLayout(self.details)
        layout.setContentsMargins(9, 7, 9, 7)
        layout.setSpacing(5)
        title = QLabel('تفاصيل المكتبة')
        title.setObjectName('libraryDetailsTitle')
        layout.addWidget(title)
        self.source = QLabel('المكتبة: —')
        self.source.setObjectName('libraryDetailsSource')
        self.source.setTextFormat(Qt.TextFormat.PlainText)
        self.source.setWordWrap(True)
        self.source.setLayoutDirection(Qt.LayoutDirection.LeftToRight)
        layout.addWidget(self.source)
        counts = QHBoxLayout()
        counts.setSpacing(8)
        self.chips = {}
        for caption in ('عائلات', 'ثوابت', 'أنماط تاج'):
            column = QVBoxLayout()
            column.setSpacing(1)
            value = QLabel('—')
            value.setObjectName('chipValue')
            label = QLabel(caption)
            label.setObjectName('chipKey')
            for item in (value, label):
                item.setAlignment(Qt.AlignmentFlag.AlignCenter)
                column.addWidget(item)
            self.chips[caption] = value
            counts.addLayout(column, 1)
        layout.addLayout(counts)
        self.open_timer = QTimer(self)
        self.open_timer.setSingleShot(True)
        self.open_timer.setInterval(500)
        self.open_timer.timeout.connect(self.show_details)
        self.close_timer = QTimer(self)
        self.close_timer.setSingleShot(True)
        self.close_timer.setInterval(150)
        self.close_timer.timeout.connect(self.hide_details)
        for widget in (self, self.details, parent):
            widget.installEventFilter(self)

    def show_details(self):
        self.open_timer.stop()
        if not self.isVisible():
            return
        self.details.adjustSize()
        point = self.mapToGlobal(QPoint(0, self.height() + 5))
        bounds = self.screen().availableGeometry()
        point.setX(max(bounds.left(), min(point.x(), bounds.right() - self.details.width() + 1)))
        if point.y() + self.details.height() > bounds.bottom():
            point.setY(self.mapToGlobal(QPoint(0, 0)).y() - self.details.height() - 5)
        self.details.move(point)
        self.details.show()

    def hide_details(self):
        self.open_timer.stop()
        self.close_timer.stop()
        self.details.hide()

    def eventFilter(self, watched, event):
        kind = event.type()
        if watched in (self, self.details):
            if kind == QEvent.Type.Enter:
                self.close_timer.stop()
                if watched is self and not self.details.isVisible():
                    self.open_timer.start()
            elif kind == QEvent.Type.Leave:
                self.open_timer.stop()
                self.close_timer.start()
            elif kind == QEvent.Type.KeyPress:
                if event.key() == Qt.Key.Key_Escape:
                    self.hide_details()
                    return True
                if event.key() in (Qt.Key.Key_Return, Qt.Key.Key_Enter, Qt.Key.Key_Space):
                    self.show_details()
                    return True
            elif kind == QEvent.Type.FocusOut:
                self.hide_details()
        elif kind in (QEvent.Type.Hide, QEvent.Type.Close, QEvent.Type.Move,
                      QEvent.Type.Resize, QEvent.Type.WindowDeactivate):
            self.hide_details()
        return super().eventFilter(watched, event)
