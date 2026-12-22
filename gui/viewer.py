from pathlib import Path
import pandas as pd
from PySide6.QtCore import Qt, QAbstractTableModel, QModelIndex
from PySide6.QtGui import QColor
from PySide6.QtWidgets import (
    QAbstractItemView, QTableView, QDialog, QVBoxLayout, QLineEdit,
    QTabBar, QComboBox, QFrame, QTextBrowser
)
from html import escape
from gui.design import box, button, label, COLORS, STATES, icon


class TableModel(QAbstractTableModel):
    def __init__(self, frame):
        super().__init__()
        self.frame = frame.astype("string").fillna("")
        self.rows = self.frame.to_numpy()
        self.headers = list(self.frame.columns)

    def rowCount(self, parent=QModelIndex()):
        return len(self.rows)

    def columnCount(self, parent=QModelIndex()):
        return len(self.headers)

    def headerData(self, section, orientation, role):
        if role == Qt.DisplayRole and orientation == Qt.Horizontal:
            return self.headers[section]

    def data(self, index, role):
        if not index.isValid():
            return None
        value = self.rows[index.row(), index.column()]
        if role in (Qt.DisplayRole, Qt.ToolTipRole):
            return value
        if role == Qt.ForegroundRole and self.headers[index.column()] == "판정" and value in STATES:
            return QColor(COLORS[STATES.index(value)])


def table():
    view = QTableView()
    view.verticalHeader().hide()
    view.verticalHeader().setDefaultSectionSize(40)
    view.setSelectionBehavior(QAbstractItemView.SelectRows)
    view.setSelectionMode(QAbstractItemView.SingleSelection)
    view.setShowGrid(False)
    view.setWordWrap(False)
    view.setAlternatingRowColors(True)
    view.horizontalHeader().setDefaultAlignment(Qt.AlignLeft | Qt.AlignVCenter)
    view.horizontalHeader().setStretchLastSection(True)
    return view


def display_frame(frame, raw, hidden):
    result = frame.copy()
    if "원본 파일" in frame and not raw:
        result["원본 파일"] = frame["원본 파일"].map(lambda s: Path(s).name)
    if hidden and raw:
        visible = {"회원ID", "주문ID", "기록ID", "주문일", "결제일", "가입일", "탈퇴일",
                   "처리일", "광고일", "접수일", "기간 만료일", "적용 규칙", "근거",
                   "처리상태", "주문상태", "공급완료일", "주문금액"}
        for col in result.columns:
            if col not in visible:
                result[col] = result[col].map(lambda v: "••••" if str(v).strip() else "")
    return result


class Viewer(QFrame):
    def __init__(self, export):
        super().__init__()
        self.setObjectName("card")
        self.pages = []
        self.page = 0
        self.sort_col = -1
        layout = QVBoxLayout(self)
        layout.setContentsMargins(20, 16, 20, 16)
        layout.setSpacing(14)
        self.tabs = QTabBar()
        self.tabs.setExpanding(False)
        self.tabs.currentChanged.connect(self.select)
        layout.addWidget(self.tabs)
        toolbar, bar = box(True, gap=8)
        self.search = QLineEdit()
        self.search.setPlaceholderText("ID 또는 표시된 내용 검색")
        self.search.addAction(icon("search"), QLineEdit.LeadingPosition)
        self.search.setClearButtonEnabled(True)
        self.search.textChanged.connect(self.refresh)
        self.filter = QComboBox()
        self.filter.currentIndexChanged.connect(self.refresh)
        self.visibility = button("값 표시", self.toggle, "eye")
        self.visibility.setCheckable(True)
        bar.addWidget(self.search, 1)
        bar.addWidget(self.filter)
        bar.addWidget(self.visibility)
        bar.addWidget(button("조회 결과 저장", lambda: export(self.filtered), "download"))
        layout.addWidget(toolbar)
        self.view = table()
        self.view.doubleClicked.connect(self.details)
        self.view.horizontalHeader().sectionClicked.connect(self.sort)
        layout.addWidget(self.view, 1)
        footer, bar = box(True)
        self.count = label("")
        bar.addWidget(self.count)
        bar.addWidget(label("행을 더블클릭하면 상세 정보를 볼 수 있어요.", 12, "#72839A"))
        bar.addStretch()
        self.prev = button("이전", lambda: self.move(-1))
        self.next = button("다음", lambda: self.move(1))
        self.number = label("")
        for item in (self.prev, self.number, self.next):
            bar.addWidget(item)
        layout.addWidget(footer)

    def open_pages(self, pages):
        self.pages = pages
        self.tabs.blockSignals(True)
        while self.tabs.count():
            self.tabs.removeTab(0)
        for title, frame, raw in pages:
            self.tabs.addTab(f"{title}   {len(frame):,}")
        self.tabs.blockSignals(False)
        self.select(0)

    def select(self, i):
        if i < 0:
            return
        _, self.source, self.raw = self.pages[i]
        self.sort_col = -1
        self.view.horizontalHeader().setSortIndicatorShown(False)
        self.visibility.setVisible(self.raw)
        self.visibility.setChecked(False)
        self.visibility.setText("값 표시")
        self.search.blockSignals(True)
        self.search.clear()
        self.search.blockSignals(False)
        self.filter.blockSignals(True)
        self.filter.clear()
        self.category = next((key for key in ["판정", "적용 규칙", "주문상태", "처리상태"]
                              if key in self.source and self.source[key].nunique() > 1), None)
        self.filter.setVisible(bool(self.category))
        if self.category:
            self.filter.addItems([self.category+" 전체"] + sorted(set(self.source[self.category]) - {""}))
        self.filter.blockSignals(False)
        self.toggle()

    def toggle(self):
        visible = self.visibility.isChecked()
        self.visibility.setText("값 숨김" if visible else "값 표시")
        self.frame = display_frame(self.source, self.raw, not visible)
        self.refresh()

    def sort(self, col):
        self.ascending = self.sort_col != col or not self.ascending
        self.sort_col = col
        header = self.view.horizontalHeader()
        header.setSortIndicatorShown(True)
        header.setSortIndicator(col, Qt.AscendingOrder if self.ascending else Qt.DescendingOrder)
        self.refresh()

    def refresh(self, *_):
        frame = self.frame
        if self.category and self.filter.currentIndex() > 0:
            frame = frame[frame[self.category] == self.filter.currentText()]
        text = self.search.text().strip()
        if text and not frame.empty:
            matches = frame.astype("string").apply(
                lambda col: col.str.contains(text, case=False, regex=False, na=False))
            frame = frame[matches.any(axis=1)]
        if self.sort_col >= 0:
            col = frame.columns[self.sort_col]
            numeric = pd.to_numeric(frame[col], errors="coerce")
            key = (lambda s: pd.to_numeric(s, errors="coerce")) if numeric.count() == frame[col].count() else None
            frame = frame.sort_values(col, ascending=self.ascending, key=key, kind="stable")
        self.filtered = frame
        self.page = 0
        self.move(0)
        for i, col in enumerate(frame):
            self.view.setColumnWidth(i, max(110, min(320, self.view.sizeHintForColumn(i)+26), len(col)*16+45))

    def move(self, delta):
        self.page += delta
        total = len(self.filtered)
        pages = max(1, (total+99)//100)
        self.prev.setEnabled(self.page > 0)
        self.next.setEnabled(self.page+1 < pages)
        self.number.setText(f"{self.page+1} / {pages}")
        self.count.setText(f"조회 {total:,}건")
        self.model = TableModel(self.filtered.iloc[self.page*100:self.page*100+100])
        self.view.setModel(self.model)
        self.view.scrollToTop()

    def details(self, index):
        dialog = QDialog(self)
        dialog.setWindowTitle("기록 상세")
        dialog.resize(560, 600)
        layout = QVBoxLayout(dialog)
        info = QTextBrowser()
        values = self.model.rows[index.row()]
        rows = "".join(f'<tr><td width="145" bgcolor="#eff4fa"><b>{escape(k)}</b></td>'
                       f'<td>{escape(v) or "—"}</td></tr>' for k, v in zip(self.model.headers, values))
        info.setHtml(f'<table width="100%" cellpadding="9">{rows}</table>')
        layout.addWidget(info)
        layout.addWidget(button("닫기", dialog.accept, style="primary"))
        dialog.exec()
