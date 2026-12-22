from PySide6.QtCore import Qt, QRectF, QSize
from PySide6.QtGui import QColor, QIcon, QPainter, QPen, QPixmap, QFont
from PySide6.QtSvg import QSvgRenderer
from PySide6.QtWidgets import (
    QFrame, QLabel, QPushButton, QVBoxLayout, QHBoxLayout, QWidget
)

STATES = ["파기 검토", "분리보관", "유지", "보류"]
COLORS = ["#E45D69", "#4979EE", "#0CAC91", "#E89C32"]
KINDS = {"members": "회원", "orders": "주문", "disputes": "분쟁", "ads": "광고"}

PATHS = {
    "shield": "M12 2L21 6V11Q21 18 12 22Q3 18 3 11V6Z M8 12L11 15L16 9",
    "grid": "M3 3H10V10H3Z M14 3H21V10H14Z M3 14H10V21H3Z M14 14H21V21H14Z",
    "folder": "M2 19V5Q2 4 4 4H9L12 7H20Q22 7 22 9V19Q22 20 20 20H4Q2 20 2 19Z M3 10H21",
    "file": "M5 2H14L19 7V22H5Z M14 2V7H19 M8 12H16M8 16H14",
    "download": "M12 3V16M7 11L12 16L17 11 M3 15V21H21V15",
    "archive": "M2 4H22V9H2Z M4 9V21H20V9 M10 13H14",
    "hold": "M10 9V15M14 9V15 M12 2A10 10 0 1 0 12 22A10 10 0 1 0 12 2",
    "check": "M5 12L10 17L19 7",
    "delete": "M3 6H21M9 6V3H15V6 M6 6L7 21H17L18 6 M10 10V17M14 10V17",
    "list": "M8 5H21M8 12H21M8 19H21 M3 5H4M3 12H4M3 19H4",
    "again": "M3 4V10H9 M3 10A9 9 0 1 1 4 17",
    "arrow": "M4 12H20M14 6L20 12L14 18",
    "eye": "M2 12Q12 -3 22 12Q12 27 2 12Z M12 9A3 3 0 1 1 12 15A3 3 0 1 1 12 9",
    "calendar": "M3 5H21V21H3Z M3 10H21 M8 3V7M16 3V7",
    "search": "M10 3A7 7 0 1 1 10 17A7 7 0 1 1 10 3 M15 15L21 21",
}


def icon(name, color="#526785", size=20):
    svg = (f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24">'
           f'<path d="{PATHS[name]}" fill="none" stroke="{color}" stroke-width="1.8" '
           'stroke-linecap="round" stroke-linejoin="round"/></svg>')
    pix = QPixmap(size*2, size*2)
    pix.fill(Qt.transparent)
    painter = QPainter(pix)
    QSvgRenderer(svg.encode()).render(painter)
    painter.end()
    pix.setDevicePixelRatio(2)
    return QIcon(pix)


def box(horizontal=False, margin=0, gap=12, name=""):
    widget = QFrame()
    widget.setObjectName(name)
    layout = (QHBoxLayout if horizontal else QVBoxLayout)(widget)
    layout.setContentsMargins(margin, margin, margin, margin)
    layout.setSpacing(gap)
    return widget, layout


def label(text, size=14, color="#192E49", bold=False):
    item = QLabel(str(text))
    item.setTextFormat(Qt.PlainText)
    item.setStyleSheet(f"color:{color}; font-size:{size}px; font-weight:{700 if bold else 400};")
    return item


def button(text, slot, symbol=None, style="", color=None):
    item = QPushButton(text)
    item.setObjectName(style)
    item.setCursor(Qt.PointingHandCursor)
    if symbol:
        item.setIcon(icon(symbol, color or ("white" if style == "primary" else "#536682")))
        item.setIconSize(QSize(18, 18))
    item.clicked.connect(slot)
    return item


class Chart(QWidget):
    def __init__(self, summary, donut=False):
        super().__init__()
        self.rows = summary[STATES].values.tolist()
        self.donut = donut
        self.setMinimumHeight(172)

    def paintEvent(self, event):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        w, h = self.width(), self.height()
        totals = [sum(col) for col in zip(*self.rows)]
        total = sum(totals)
        font = QFont("Malgun Gothic")
        font.setPixelSize(13)
        p.setFont(font)
        if self.donut:
            d = min(h-30, w*0.41, 176)
            rect = QRectF(15, (h-d)/2, d, d)
            angle = 90*16
            p.setPen(QPen(QColor("#EFF3FA"), 20))
            p.drawEllipse(rect)
            for i, value in enumerate(totals):
                arc = round(5760*value/max(total, 1))
                p.setPen(QPen(QColor(COLORS[i]), 20, Qt.SolidLine, Qt.FlatCap))
                if arc:
                    p.drawArc(rect, angle, -max(arc-28, 4))
                angle -= arc
                x, y = d+46, h/2-52+i*34
                p.fillRect(QRectF(x, y-4, 9, 9), QColor(COLORS[i]))
                p.setPen(QColor("#52637B"))
                p.drawText(QRectF(x+16, y-14, 75, 28), Qt.AlignVCenter, STATES[i])
                p.drawText(QRectF(w-74, y-14, 70, 28), Qt.AlignRight|Qt.AlignVCenter,
                           f"{value/max(1,total):.1%}")
            p.drawText(rect.adjusted(0, 36, 0, 0), Qt.AlignCenter, "전체 기록")
            font.setPixelSize(23)
            font.setBold(True)
            p.setFont(font)
            p.setPen(QColor("#142B48"))
            p.drawText(rect.adjusted(0, -25, 0, 0), Qt.AlignCenter, f"{total:,}")
        else:
            peak = max(1, *map(sum, self.rows))
            for i, (name, row) in enumerate(zip(KINDS.values(), self.rows)):
                y = (i+.5)*h/4
                p.setPen(QColor("#52637B"))
                p.drawText(QRectF(0, y-14, 44, 28), Qt.AlignVCenter, name)
                p.drawText(QRectF(w-70, y-14, 68, 28), Qt.AlignRight|Qt.AlignVCenter, f"{sum(row):,}")
                x = 48
                p.fillRect(QRectF(x, y-8, w-122, 16), QColor("#F0F4FA"))
                for count, color in zip(row, COLORS):
                    width = (w-122)*count/peak
                    p.fillRect(QRectF(x, y-8, width, 16), QColor(color))
                    x += width
        p.end()


STYLE = """
QWidget {font: 14px "Malgun Gothic"; color:#192E49;}
QFrame, QLabel {background:transparent; border:none;}
QMainWindow, QStackedWidget, #base {background:#F3F6FB;}
#card {background:white; border:1px solid #DFE6EF; border-radius:15px;}
#side {background:#11243F;}
#banner {background:qlineargradient(x1:0,y1:0,x2:1,y2:1, stop:0 #112847,stop:1 #1A4865); border-radius:18px;}
#drop {background:#F2F7FF; border:1px dashed #80A7EC; border-radius:14px;}
QPushButton, QLineEdit, QDateEdit, QComboBox {
    background:white; border:1px solid #D6E0ED; border-radius:8px;
    padding:0 13px; min-height:38px; font-weight:600;
}
QPushButton:hover {background:#EDF4FF; border-color:#80A7EC;}
QPushButton:disabled {color:#96A5B9; background:#E8EEF5; border:none;}
QPushButton#primary:enabled {color:white; background:#305FE6; border:none;}
QPushButton#primary:hover {background:#214ED1;}
QPushButton#nav {text-align:left; border:none; background:transparent; color:#C5D1E2; min-height:43px;}
QPushButton#nav:hover {background:#1C3556;}
QPushButton#nav:checked {background:#294668; color:white; font-weight:700;}
QPushButton#link {background:transparent; color:#305FE6; border:none;}
QPushButton#link:hover {background:#EEF4FF;}
QLineEdit:focus,QComboBox:focus,QDateEdit:focus {border-color:#3B71ED;}
QTableView {background:white; alternate-background-color:#F8FAFE; border:none;
    selection-background-color:#E0EDFF; selection-color:#193F87; outline:none;}
QTableView::item {padding:0 8px; border-bottom:1px solid #EBF0F6;}
QHeaderView::section {background:#EFF4FA; color:#536983; border:none; padding:11px 8px; font-weight:600;}
QTabWidget::pane {border:0;}
QTabBar::tab {background:transparent; padding:10px 14px; color:#677D98; border-bottom:2px solid #EFF2F7;}
QTabBar::tab:selected {color:#315FE5; border-bottom:2px solid #315FE5; font-weight:700;}
QProgressBar {border:none; border-radius:5px; background:#E9F0FB; max-height:10px; min-height:10px;}
QProgressBar::chunk {background:#3469EE; border-radius:5px;}
QCalendarWidget QToolButton {color:white;}
QToolTip {background:white; color:#122C46; padding:5px;}
"""
