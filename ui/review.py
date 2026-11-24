"""Session-scoped review of ambiguous reference matches."""
from PyQt6.QtCore import Qt, QThread, pyqtSignal
from PyQt6.QtWidgets import (QDialog, QVBoxLayout, QHBoxLayout, QLineEdit, QComboBox,
    QTreeWidget, QTreeWidgetItem, QPushButton, QLabel, QMessageBox, QHeaderView, QSizePolicy, QSplitter, QWidget)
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
                reference_path=self.report.get('reference_path'), previous_report=self.report,
                desktop_output=True)
            self.done.emit(result)
        except Exception as exc:
            self.failed.emit(str(exc))


class ReviewDialog(QDialog):
    def __init__(self, report, decisions, parent=None, tier="AMBIGUOUS"):
        super().__init__(parent)
        self.report = report
        self.decisions = decisions
        self.result_report = None
        self.worker = None
        self.groups = {}
        for row in report['results']:
            if row['tier'] == tier:
                self.groups.setdefault((row.get('category'), row['family']), []).append(row)
        self.applied = {row_key(r): r['manual_record_id'] for r in report['results'] if r.get('manual_record_id')}
        self.setWindowTitle('مراجعة المطابقات الغامضة' if tier == 'AMBIGUOUS' else 'مراجعة المطابقات المتوسطة')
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
            QPushButton#approveType {
                background: #E7F1EC; color: #153E30; border: 3px solid #718E80;
                border-radius: 8px; padding: 8px 14px; font-weight: bold;
            }
            QPushButton#approveType:hover { background: #D8EBE1; }
            QPushButton#approveType:focus { border-color: #376852; }
            QPushButton#approveType[approved="true"] {
                background: #DCF7E5; color: #15432D; border-color: #218447;
            }
            QPushButton#approveType[approved="true"]:hover { background: #C8F0D6; }
            QPushButton#approveType[approved="true"]:focus { border-color: #146B38; }
            QPushButton#applyReview {
                background: #17663E; color: white; border: 2px solid #17663E;
                border-radius: 8px; padding: 8px 16px; font-weight: bold;
            }
            QPushButton#applyReview:hover { background: #135635; }
            QPushButton#applyReview:pressed { background: #103F29; }
            QPushButton#applyReview:focus { border-color: #092D1C; }
            QPushButton#approveType:disabled, QPushButton#applyReview:disabled {
                background: #F0F3F1; color: #587166; border-color: #CDD9D3;
            }
        """)
        layout = QVBoxLayout(self)
        self.search = QLineEdit()
        self.search.setPlaceholderText('ابحث باسم العائلة')
        self.filter = QComboBox()
        self.filter.addItems(['الكل', 'بانتظار الاختيار', 'تم اختيار المرجع'])
        panes = QSplitter()
        panes.setChildrenCollapsible(False)
        families = QVBoxLayout()
        family_panel = QWidget()
        family_panel.setLayout(families)
        families.addWidget(self.search)
        families.addWidget(self.filter)
        self.status = QLabel()
        self.status.setWordWrap(True)
        families.addWidget(self.status)
        self.table = QTreeWidget()
        self.table.setHeaderLabels(['العائلة والنوع / الفئة', 'العناصر', 'الحالة'])
        self.table.header().setStretchLastSection(False)
        self.table.header().setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
        self.table.setColumnWidth(1, 65)
        self.table.setColumnWidth(2, 107)
        families.addWidget(self.table)
        panes.addWidget(family_panel)
        detail_panel = QWidget()
        details = QVBoxLayout(detail_panel)
        self.family_title = QLabel()
        self.family_title.setTextFormat(Qt.TextFormat.PlainText)
        self.family_title.setWordWrap(True)
        details.addWidget(self.family_title)
        self.candidates = QComboBox()
        self.candidates.setLayoutDirection(Qt.LayoutDirection.LeftToRight)
        self.candidates.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Fixed)
        details.addWidget(self.candidates)
        self.preview = QTreeWidget()
        self.preview.setHeaderLabels(['الحقل', 'القيمة الحالية', 'قيمة المرجع', 'القيمة المقترحة', 'الملاحظات'])
        for column in range(4):
            self.preview.setColumnWidth(column, 135)
        details.addWidget(self.preview)
        self.approve = QPushButton('اعتماد النوع بالكامل')
        self.approve.setObjectName('approveType')
        self.clear = QPushButton('إلغاء اعتماد النوع')
        selection = QHBoxLayout()
        selection.addWidget(self.approve)
        selection.addWidget(self.clear)
        details.addLayout(selection)
        panes.addWidget(detail_panel)
        panes.setSizes([390, 690])
        layout.addWidget(panes, 1)
        self.apply = QPushButton('تعبئة الاختيارات المعتمدة')
        self.apply.setObjectName('applyReview')
        buttons = QHBoxLayout()
        buttons.addStretch()
        buttons.addWidget(self.apply)
        layout.addLayout(buttons)
        self.search.textChanged.connect(self.refresh)
        self.filter.currentIndexChanged.connect(self.refresh)
        self.table.currentItemChanged.connect(self.show_candidates)
        self.candidates.currentIndexChanged.connect(self.show_preview)
        self.approve.clicked.connect(self.approve_selected)
        self.clear.clicked.connect(self.clear_selected)
        self.apply.clicked.connect(self.apply_review)
        self.refresh()

    def current_group(self):
        item = self.table.currentItem()
        return item.data(0, Qt.ItemDataRole.UserRole) if item else None

    def refresh(self):
        current = self.current_group()
        scroll = self.table.verticalScrollBar().value()
        self.table.blockSignals(True)
        self.table.clear()
        selection = None
        for key, rows in self.groups.items():
            approved = all(row_key(row) in self.decisions for row in rows)
            category, family = key
            label = f"{family} · {category}" if category else family
            if self.search.text().casefold() not in label.casefold():
                continue
            index = self.filter.currentIndex()
            if (index == 1 and approved) or (index == 2 and not approved):
                continue
            item = QTreeWidgetItem([label, str(len(rows)), 'تم الاعتماد' if approved else 'بانتظار الاختيار'])
            item.setData(0, Qt.ItemDataRole.UserRole, key)
            item.setToolTip(0, label)
            self.table.addTopLevelItem(item)
            if key == current:
                selection = item
        self.table.setCurrentItem(selection or self.table.topLevelItem(0))
        self.table.verticalScrollBar().setValue(scroll)
        self.table.blockSignals(False)
        self.status.setText(f'{len(self.groups)} نوع للمراجعة')
        changed = {key for key in self.decisions.keys() | self.applied.keys()
                   if self.decisions.get(key) != self.applied.get(key)}
        all_groups = {(row.get('category'), row['family']) for row in self.report['results']
                      if row_key(row) in changed}
        self.apply.setText(f'تطبيق التغييرات: {len(all_groups)} نوع، {len(changed)} عنصر')
        self.apply.setEnabled(bool(changed))
        self.show_candidates(self.table.currentItem())

    def show_candidates(self, item, previous=None):
        self.candidates.blockSignals(True)
        self.candidates.clear()
        key = self.current_group()
        rows = self.groups.get(key, [])
        self.clear.setEnabled(any(row_key(r) in self.decisions for r in rows))
        if rows:
            category, family = key
            self.family_title.setText(f'{family} · {category or "فئة غير محددة"} · {len(rows)} عنصر')
            common = set.intersection(*({c['record_id'] for c in row['candidates']} for row in rows))
            self.candidates.addItem('اختار المرجع المناسب' if common else 'مفيش مرجع مؤهل لكل عناصر النوع', None)
            for candidate in rows[0]['candidates']:
                if candidate['record_id'] not in common:
                    continue
                source = candidate.get('source', {})
                caption = (f"{candidate['family']} | {candidate['score']:.1f} | "
                           f"{source.get('file', '')} / {source.get('sheet', '')} / {source.get('row', '')}")
                self.candidates.addItem(caption, candidate)
                self.candidates.setItemData(self.candidates.count()-1, caption, Qt.ItemDataRole.ToolTipRole)
                if all(candidate['record_id'] == self.decisions.get(row_key(row)) for row in rows):
                    self.candidates.setCurrentIndex(self.candidates.count() - 1)
        else:
            self.family_title.setText('اختار نوع من القائمة' if self.groups else 'مفيش أنواع للمراجعة')
        self.candidates.blockSignals(False)
        self.show_preview()

    def show_preview(self):
        self.preview.clear()
        candidate = self.candidates.currentData()
        rows = self.groups.get(self.current_group(), [])
        approved = bool(candidate and rows) and all(
            self.decisions.get(row_key(row)) == candidate['record_id'] for row in rows
        )
        if self.approve.property('approved') != approved:
            self.approve.setProperty('approved', approved)
            self.approve.setText('✓ تم اعتماد النوع بالكامل' if approved else 'اعتماد النوع بالكامل')
            self.approve.style().unpolish(self.approve)
            self.approve.style().polish(self.approve)
            self.approve.update()
        self.approve.setEnabled(False)
        if not candidate or not rows:
            return
        try:
            previews = fill_engine.preview_review_group(self.report, rows, candidate['record_id'])
        except Exception as exc:
            QMessageBox.warning(self, 'تعذرت المعاينة', str(exc))
            return
        by_field = {}
        for row, cells in previews:
            for header, before, after, reason, reference in cells:
                by_field.setdefault(header, []).append((row, before, reference, after, reason))
        for header, entries in by_field.items():
            values = [tuple('' if value is None else str(value) for value in entry[1:]) for entry in entries]
            summary = [column[0] if len(set(column)) == 1 else 'قيم متعددة' for column in zip(*values)]
            parent = QTreeWidgetItem(self.preview, [header, *summary])
            if len(set(values)) > 1:
                for (row, *_), detail in zip(entries, values):
                    QTreeWidgetItem(parent, [f"{row['sheet']} / {row['row']} / {row['element_id']}", *detail])
        self.approve.setEnabled(True)

    def approve_selected(self):
        candidate = self.candidates.currentData()
        for row in self.groups.get(self.current_group(), []):
            self.decisions[row_key(row)] = candidate['record_id']
        self.refresh()

    def clear_selected(self):
        for row in self.groups.get(self.current_group(), []):
            self.decisions.pop(row_key(row), None)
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


def change_summary(changes):
    if not changes:
        return "جولة المراجعة لم تغيّر أي خلايا"
    counts = {kind: sum(c["kind"] == kind for c in changes) for kind in ("added", "changed", "removed")}
    groups = {(c["family"], c["category"]) for c in changes}
    return (f"اتضافت {counts['added']} قيمة، واتغيّرت {counts['changed']}، "
            f"واتشالت {counts['removed']} في {len(groups)} نوع")


def show_changes(report, parent):
    changes = report["changes"]
    dialog = QDialog(parent)
    dialog.setWindowTitle("تغييرات آخر جولة مراجعة")
    dialog.resize(1050, 640)
    dialog.setStyleSheet("QDialog {background: #F5F8F7;} QLabel {color: #213C35;}"
                         "QTreeWidget {background: white; color: #213C35;}"
                         "QHeaderView::section {background: #EAF1ED; color: #213C35; padding: 5px;}")
    layout = QVBoxLayout(dialog)
    layout.addWidget(QLabel(change_summary(changes)))
    table = QTreeWidget()
    columns = (("العائلة والنوع", "family"), ("الشيت", "sheet"), ("الصف", "row"),
               ("معرّف العنصر", "element_id"), ("الحقل", "field"), ("قبل", "before"),
               ("بعد", "after"), ("المرجع", "reference"))
    table.setHeaderLabels([label for label, _ in columns])
    for change in changes:
        values = [str(change[key]) if change[key] is not None else "" for _, key in columns]
        item = QTreeWidgetItem(table, values)
        for index, value in enumerate(values):
            item.setToolTip(index, value)
        source = change["source"]
        item.setToolTip(7, f"{change['reference']} | {source.get('file', '')} / {source.get('sheet', '')}")
    layout.addWidget(table)
    dialog.exec()
