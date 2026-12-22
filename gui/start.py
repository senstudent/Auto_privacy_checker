from PySide6.QtCore import Qt, QSize, QDate
from PySide6.QtWidgets import QDateEdit, QFileDialog, QProgressBar, QListWidget, QFrame, QVBoxLayout
from gui.design import box, label, button, icon
from gui.jobs import DEMO


def logo():
    line, row = box(True, gap=9)
    badge = label("")
    badge.setPixmap(icon("shield", "#53E2CD", 32).pixmap(QSize(32,32)))
    row.addWidget(badge)
    row.addWidget(label("Privacy Manager", 17, "white", True))
    row.addStretch()
    return line


class Start(QFrame):
    def __init__(self, scan):
        super().__init__()
        self.setAcceptDrops(True)
        self.folder = None
        layout = QVBoxLayout(self)
        layout.setContentsMargins(38, 20, 38, 20)
        wrap, row = box(True, gap=0, name="card")
        wrap.setMaximumWidth(1010)
        wrap.setFixedHeight(568)
        banner, left = box(margin=36, name="banner")
        banner.setFixedWidth(374)
        left.addWidget(logo())
        left.addStretch()
        left.addWidget(label("RETENTION   /   WORKSPACE", 12, "#69E3CE", True))
        left.addWidget(label("개인정보 보유기간\n점검 센터", 32, "white", True))
        left.addWidget(label("회원과 거래 기록을 연결해\n파기 검토와 분리보관 대상을 확인하세요.", 14, "#CDDBEB"))
        left.addSpacing(26)
        for symbol, text in [("folder","폴더 한 번으로 4개 파일 점검"), ("grid","판정별 통계와 상세 기록 조회"),
                             ("download","엑셀 보고서 및 관리대장 저장")]:
            item, line = box(True)
            mark = label("")
            mark.setPixmap(icon(symbol, "#69E3CE").pixmap(QSize(20,20)))
            line.addWidget(mark)
            line.addWidget(label(text, 14, "#EAF3FF"))
            line.addStretch()
            left.addWidget(item)
        left.addStretch()
        left.addWidget(label("LOCAL PROCESSING     /     01", 11, "#96B4CB", True))
        row.addWidget(banner)
        form, col = box(margin=38, gap=12)
        col.addWidget(label("새 점검 시작", 24, bold=True))
        col.addWidget(label("회원 · 주문 · 분쟁 · 광고 엑셀이 있는 폴더를 선택하세요.", 14, "#687B95"))
        col.addSpacing(6)
        drop, stack = box(margin=14, gap=7, name="drop")
        drop.setFixedHeight(166)
        drop.setCursor(Qt.PointingHandCursor)
        drop.mouseReleaseEvent = lambda e: self.choose()
        self.mark = label("")
        self.mark.setPixmap(icon("folder", "#3464E5", 36).pixmap(QSize(36,36)))
        self.path = label("여기에 폴더를 끌어다 놓으세요", 14, "#394F72", True)
        self.pick = button("폴더 선택하기", self.choose)
        for item in (self.mark, self.path, self.pick):
            stack.addWidget(item, alignment=Qt.AlignCenter)
        col.addWidget(drop)
        datebar, line = box(True)
        self.date = QDateEdit(QDate.currentDate())
        self.date.setCalendarPopup(True)
        self.date.setDisplayFormat("yyyy-MM-dd")
        self.date.setMinimumWidth(165)
        line.addWidget(label("검사 기준일", bold=True))
        line.addStretch()
        line.addWidget(button("오늘", lambda: self.date.setDate(QDate.currentDate()), style="link"))
        line.addWidget(self.date)
        col.addWidget(datebar)
        self.go = button("점검 시작하기   →", lambda: scan(self.folder, self.date.date().toPython(), False), style="primary")
        self.go.setMinimumHeight(48)
        self.go.setEnabled(False)
        col.addWidget(self.go)
        self.demo = button("예시 데이터로 체험하기", lambda: scan(DEMO, QDate(2026,12,17).toPython(), True), style="link")
        col.addWidget(self.demo)
        col.addStretch()
        col.addWidget(label("원본 파일을 변경하지 않으며 이 PC 안에서만 처리합니다.", 12, "#6C8098"), alignment=Qt.AlignCenter)
        row.addWidget(form, 1)
        layout.addWidget(wrap, alignment=Qt.AlignCenter)

    def choose(self):
        path = QFileDialog.getExistingDirectory(self, "점검할 폴더 선택")
        if path:
            self.set_folder(path)

    def set_folder(self, path):
        from pathlib import Path
        self.folder = Path(path)
        self.path.setText(self.path.fontMetrics().elidedText(str(path), Qt.ElideMiddle, 350))
        self.path.setToolTip(str(path))
        self.pick.setText("폴더 변경")
        self.go.setEnabled(True)

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()

    def dropEvent(self, event):
        from pathlib import Path
        path = event.mimeData().urls()[0].toLocalFile()
        if path and Path(path).is_dir():
            self.set_folder(path)
            event.acceptProposedAction()


class Loading(QFrame):
    def __init__(self):
        super().__init__()
        layout = QVBoxLayout(self)
        card, col = box(margin=36, gap=20, name="card")
        card.setFixedSize(600, 520)
        self.title = label("", 22, bold=True)
        self.progress = QProgressBar()
        self.progress.setTextVisible(False)
        self.log = QListWidget()
        self.log.setStyleSheet("QListWidget {background:#F5F8FC; border:none; padding:8px;} QListWidget::item {padding:5px;}")
        col.addWidget(self.title)
        col.addWidget(self.progress)
        col.addWidget(self.log)
        layout.addWidget(card, alignment=Qt.AlignCenter)

    def advance(self, value, text):
        self.progress.setValue(value)
        self.log.addItem(f"  {value:3d}%     {text}")
        self.log.scrollToBottom()
