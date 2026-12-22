from PySide6.QtCore import Qt, QSize
from PySide6.QtWidgets import QHeaderView
from gui.design import box, label, button, icon, Chart, COLORS, STATES, KINDS
from gui.viewer import TableModel, table


def dashboard(summary, navigate):
    page, layout = box(gap=16)
    cards, row = box(True, gap=12)
    for i, (name, color, symbol) in enumerate(zip(
            ["전체"] + STATES, ["#344F86"] + COLORS, ["list", "delete", "archive", "shield", "hold"])):
        card, col = box(margin=16, gap=6, name="card")
        top, line = box(True, gap=6)
        badge = label("")
        badge.setPixmap(icon(symbol, color, 20).pixmap(QSize(20,20)))
        line.addWidget(badge)
        line.addWidget(label("전체 기록" if i == 0 else name, 14, "#51647E", True))
        line.addStretch()
        line.addWidget(label("›", 19, "#8C9DB6"))
        col.addWidget(top)
        col.addWidget(label(f"{summary[name].sum():,}", 28, color, True))
        card.setCursor(Qt.PointingHandCursor)
        card.setStyleSheet(f"QFrame#card:hover {{border:1px solid {color};}}")
        card.mouseReleaseEvent = lambda e, n=i: navigate(n or 5)
        row.addWidget(card, 1)
    layout.addWidget(cards)
    charts, row = box(True, gap=16)
    for donut, title in [(True, "판정 비율"), (False, "파일별 판정 현황")]:
        card, col = box(margin=20, gap=8, name="card")
        col.addWidget(label(title, 16, bold=True))
        col.addWidget(Chart(summary, donut), 1)
        row.addWidget(card, 9 if donut else 11)
    layout.addWidget(charts, 4)
    card, col = box(margin=18, gap=8, name="card")
    header, line = box(True)
    line.addWidget(label("파일별 점검 결과", 16, bold=True))
    line.addStretch()
    line.addWidget(button("전체 기록 보기  →", lambda: navigate(5), style="link"))
    col.addWidget(header)
    frame = summary[["전체"]+STATES].copy()
    frame.insert(0, "구분", list(KINDS.values()))
    view = table()
    view.verticalHeader().setDefaultSectionSize(34)
    view.model_ref = TableModel(frame)
    view.setModel(view.model_ref)
    view.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
    view.setMinimumHeight(182)
    view.doubleClicked.connect(lambda index: navigate(5, index.row()+1))
    col.addWidget(view)
    layout.addWidget(card, 5)
    return page
