"""Session-scoped review of ambiguous reference matches."""
from PyQt6.QtCore import Qt, QThread, pyqtSignal
from PyQt6.QtWidgets import (QDialog, QVBoxLayout, QHBoxLayout, QLineEdit, QComboBox,
    QTreeWidget, QTreeWidgetItem, QPushButton, QLabel, QMessageBox, QAbstractItemView, QHeaderView, QSizePolicy)
import fill_engine


def row_key(row):
    return (row['sheet'], row['row'], row['element_id'])


class ReviewWorker(QThread):
    done = pyqtSignal(dict)
    failed = pyqtSignal(str)

    def __init__(self, report, decisions, parent):
        super().__init__(parent)
        self.report = report
        self.decisions = dict(decisions)

    def run(self):
        try:
            result = fill_engine.run(self.report['target'],
                review_session=self.report['_review_session'], decisions=self.decisions,
                reference_path=self.report.get('reference_path'))
            self.done.emit(result)
        except Exception as exc:
            self.failed.emit(str(exc))


class ReviewDialog(QDialog):
    def __init__(self, report, decisions, parent=None):
        super().__init__(parent)
        self.report = report
        self.decisions = decisions
        self.result_report = None
        self.worker = None
        self.rows = [r for r in report['results'] if r['tier'] == 'AMBIGUOUS']
        self.setWindowTitle('مراجعة المطابقات الغامضة')
        self.resize(1100, 720)
        self.setStyleSheet("""
            QDialog { background: #F5F8F7; color: #213C35; }
            QLabel { color: #213C35; }
            QTreeWidget, QComboBox { background: white; color: #213C35;
                border: 1px solid #D4E0DB; selection-background-color: #D8EEE3;
                selection-color: #173C2D; }
            QTreeWidget::item { padding: 4px; }
            QHeaderView::section { background: #EAF1ED; color: #213C35;
                padding: 6px; border: 1px solid #D4E0DB; }
            QComboBox QAbstractItemView { background: white; color: #213C35;
                selection-background-color: #D8EEE3; selection-color: #173C2D; }
        """)
        layout = QVBoxLayout(self)
        self.search = QLineEdit()
        self.search.setPlaceholderText('ابحث باسم العائلة')
        self.filter = QComboBox()
        self.filter.addItems(['الكل', 'بانتظار الاختيار', 'تم اختيار المرجع'])
        top = QHBoxLayout()
        top.addWidget(self.search)
        top.addWidget(self.filter)
        layout.addLayout(top)
        self.status = QLabel()
        layout.addWidget(self.status)
        self.table = QTreeWidget()
        self.table.setHeaderLabels(['العائلة والنوع', 'الشيت', 'الصف', 'معرّف العنصر', 'الحالة'])
        self.table.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        self.table.header().setStretchLastSection(False)
        self.table.header().setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
        for column, width in ((1, 190), (2, 60), (3, 100), (4, 140)):
            self.table.setColumnWidth(column, width)
        layout.addWidget(self.table, 2)
        self.candidates = QComboBox()
        self.candidates.setLayoutDirection(Qt.LayoutDirection.LeftToRight)
        self.candidates.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Fixed)
        self.candidates.setMinimumWidth(0)
        layout.addWidget(self.candidates)
        self.preview = QTreeWidget()
        self.preview.setHeaderLabels(['الحقل', 'القيمة الأصلية', 'قيمة المرجع', 'الناتج', 'سبب تركه فارغًا'])
        self.preview.setColumnWidth(0, 210)
        for column in (1, 2, 3):
            self.preview.setColumnWidth(column, 175)
        layout.addWidget(self.preview, 2)
        self.approve = QPushButton('اعتماد الاختيار للصفوف المحددة')
        self.clear = QPushButton('إلغاء اختيار الصفوف المحددة')
        self.apply = QPushButton('تعبئة الاختيارات المعتمدة')
        buttons = QHBoxLayout()
        for button in (self.approve, self.clear, self.apply):
            buttons.addWidget(button)
        layout.addLayout(buttons)
        self.search.textChanged.connect(self.refresh)
        self.filter.currentIndexChanged.connect(self.refresh)
        self.table.currentItemChanged.connect(self.show_candidates)
        self.candidates.currentIndexChanged.connect(self.show_preview)
        self.approve.clicked.connect(self.approve_selected)
        self.clear.clicked.connect(self.clear_selected)
        self.apply.clicked.connect(self.apply_review)
        self.refresh()

    def refresh(self):
        self.table.clear()
        for row in self.rows:
            approved = row_key(row) in self.decisions
            if self.search.text().casefold() not in row['family'].casefold():
                continue
            if self.filter.currentIndex() == 1 and approved or self.filter.currentIndex() == 2 and not approved:
                continue
            item = QTreeWidgetItem([row['family'], row['sheet'], str(row['row']), row['element_id'],
                                    'تم اختيار المرجع' if approved else 'بانتظار الاختيار'])
            item.setData(0, Qt.ItemDataRole.UserRole, row)
            self.table.addTopLevelItem(item)
        self.status.setText(f'الصفوف الغامضة {len(self.rows)} — الاختيارات المعتمدة {len(self.decisions)}')
        self.apply.setEnabled(bool(self.decisions) or bool(self.report.get("reviewed")))
        if self.table.topLevelItemCount():
            self.table.setCurrentItem(self.table.topLevelItem(0))

    def show_candidates(self, item, previous=None):
        self.candidates.blockSignals(True)
        self.candidates.clear()
        self.preview.clear()
        if item:
            row = item.data(0, Qt.ItemDataRole.UserRole)
            self.candidates.addItem('اختار المرجع المناسب', None)
            for candidate in row['candidates']:
                source = candidate.get('source', {})
                caption = f"{candidate['family']} | {candidate['score']:.1f} | {source.get('file', '')} / {source.get('sheet', '')} / {source.get('row', '')}"
                self.candidates.addItem(caption, candidate)
                if candidate['record_id'] == self.decisions.get(row_key(row)):
                    self.candidates.setCurrentIndex(self.candidates.count() - 1)
        self.candidates.blockSignals(False)
        self.show_preview()

    def show_preview(self):
        self.preview.clear()
        candidate = self.candidates.currentData()
        item = self.table.currentItem()
        self.approve.setEnabled(candidate is not None)
        if not candidate or not item:
            return
        try:
            row = item.data(0, Qt.ItemDataRole.UserRole)
            values = fill_engine.preview_review(self.report, row, candidate['record_id'])
            import workbook_io
            index = self.report['_review_session']['index']
            mapping, _ = workbook_io.map_columns({str(i): v[0] for i, v in enumerate(values)}, list(index['columns']))
            for i, (header, before, after, reason) in enumerate(values):
                source = candidate['values'].get(mapping.get(str(i)), '')
                reason = {'missing_reference_value': 'القيمة ناقصة في المرجع',
                          'candidate_disagreement': 'اختلاف قيم المرجع',
                          'unverified_instance_pattern': 'قيمة خاصة بالعنصر تحتاج مصدرًا موثوقًا',
                          'instance_value_not_transferable': 'قيمة خاصة بالعنصر',
                          'no_match': 'لا توجد مطابقة',
                          'unmapped_column': 'العمود غير مربوط بالمرجع'}.get(reason, reason)
                if isinstance(before, str) and before.startswith('='):
                    reason = 'صيغة محفوظة'
                elif workbook_io.column_role(header) in ('guid', 'element_id', 'category', 'family_and_type'):
                    reason = 'حقل تعريف محفوظ'
                self.preview.addTopLevelItem(QTreeWidgetItem([str(v) if v is not None else ''
                    for v in (header, before, source, after, reason)]))
        except Exception as exc:
            self.approve.setEnabled(False)
            QMessageBox.warning(self, 'تعذرت المعاينة', str(exc))

    def approve_selected(self):
        candidate = self.candidates.currentData()
        current = self.table.currentItem()
        if not candidate or not current:
            return
        anchor = current.data(0, Qt.ItemDataRole.UserRole)
        rows = [item.data(0, Qt.ItemDataRole.UserRole) for item in self.table.selectedItems()]
        signature = {c['record_id'] for c in anchor['candidates']}
        if any(r['family'] != anchor['family'] or r.get('category') != anchor.get('category')
               or {c['record_id'] for c in r['candidates']} != signature for r in rows):
            QMessageBox.warning(self, 'راجع الصفوف المحددة', 'اختار صفوف من نفس العائلة والفئة ولها نفس المرشحين.')
            return
        for row in rows:
            self.decisions[row_key(row)] = candidate['record_id']
        self.refresh()

    def clear_selected(self):
        for item in self.table.selectedItems():
            self.decisions.pop(row_key(item.data(0, Qt.ItemDataRole.UserRole)), None)
        self.refresh()

    def apply_review(self):
        self.worker = ReviewWorker(self.report, self.decisions, self)
        self.worker.done.connect(self.completed)
        self.worker.failed.connect(self.failed)
        self.worker.finished.connect(self.finished_work)
        for widget in (self.table, self.candidates, self.approve, self.clear, self.apply, self.search, self.filter):
            widget.setEnabled(False)
        self.status.setText('جاري التعبئة والتحقق…')
        self.worker.start()

    def completed(self, report):
        self.result_report = report

    def failed(self, message):
        QMessageBox.warning(self, 'تعذرت التعبئة', message)

    def finished_work(self):
        self.worker.deleteLater()
        self.worker = None
        if self.result_report:
            self.accept()
            return
        for widget in (self.table, self.candidates, self.approve, self.clear, self.apply, self.search, self.filter):
            widget.setEnabled(True)
        self.refresh()

    def reject(self):
        if self.worker is None:
            super().reject()

    def closeEvent(self, event):
        if self.worker is not None:
            event.ignore()
        else:
            super().closeEvent(event)
