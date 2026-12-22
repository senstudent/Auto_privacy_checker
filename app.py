"""Windows용 개인정보 보유기간 점검 앱."""
import sys
from pathlib import Path
from time import monotonic

from PySide6.QtCore import Qt, QTimer
from PySide6.QtWidgets import (
    QApplication, QFileDialog, QMainWindow, QMessageBox, QScrollArea, QStackedWidget,
)
from gui.dashboard import dashboard
from gui.design import box, button, icon, label, COLORS, STATES, KINDS, STYLE
from gui.jobs import Job, scan, export
from gui.start import Start, Loading, logo
from gui.viewer import Viewer


class Window(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Privacy Manager  |  개인정보 보유기간 점검")
        self.setWindowIcon(icon("shield", "#315FE5", 48))
        self.resize(1320, 870)
        self.setMinimumSize(980, 660)
        self.stack = QStackedWidget()
        self.setCentralWidget(self.stack)
        self.start = Start(self.inspect)
        self.loading = Loading()
        self.stack.addWidget(self.start)
        self.stack.addWidget(self.loading)
        self.results = None
        self.busy = False

    def closeEvent(self, event):
        if self.busy:
            event.ignore()
            self.statusBar().showMessage("진행 중인 작업이 끝나면 창을 닫을 수 있습니다.", 3000)

    def run_job(self, title, function, callback, *args):
        if self.busy:
            return
        self.busy = True
        previous = self.stack.currentWidget()
        self.loading.log.clear()
        self.loading.title.setText(title)
        self.loading.advance(0, "작업 준비 중")
        self.stack.setCurrentWidget(self.loading)
        self.job = Job(function, *args)
        self.job.update.connect(self.loading.advance)

        def finish():
            self.busy = False
            if self.job.error:
                self.stack.setCurrentWidget(previous)
                QMessageBox.warning(self, "작업을 완료하지 못했습니다", self.job.error)
            else:
                callback(self.job.result)
            self.job.deleteLater()

        self.job.finished.connect(lambda: QTimer.singleShot(350, self, finish))
        self.job.start()

    def inspect(self, folder, reference, demo):
        self.reference = reference
        self.demo = demo
        self.started = monotonic()
        self.folder = folder
        self.run_job("보유기간 점검 중", scan, self.show_results, folder, reference, demo)

    def show_results(self, books):
        self.books = books
        self.report = books["retention_report.xlsx"]
        summary = self.report["실행 요약"]
        self.results, row = box(True, gap=0)
        side, nav = box(margin=16, gap=6, name="side")
        side.setFixedWidth(222)
        nav.addSpacing(10)
        nav.addWidget(logo())
        nav.addSpacing(29)
        self.titles = ["대시보드"] + STATES + ["전체 판정", "잔여 사본", "파기 관리대장 초안", "실행 요약"]
        symbols = ["grid", "delete", "archive", "shield", "hold", "list", "folder", "file", "list"]
        self.nav = []
        for i, name in enumerate(self.titles):
            if i in [0, 1, 6]:
                nav.addSpacing(13)
                nav.addWidget(label(["  점검 현황", "  판정별 조회", "  결과 파일"][[0,1,6].index(i)], 12, "#89A1BF", True))
            color = COLORS[i-1] if 1 <= i <= 4 else "#C6D6EC"
            item = button("  "+name, lambda checked=False, n=i: self.navigate(n), symbols[i], "nav", color)
            item.setCheckable(True)
            nav.addWidget(item)
            self.nav.append(item)
        nav.addStretch()
        nav.addWidget(button("  새 점검", self.reset, "again", "nav", "#63DCC4"))
        nav.addWidget(label("   원본 보존  ·  사본 생성", 12, "#98B3CF"))
        side_scroll = QScrollArea()
        side_scroll.setFrameShape(QScrollArea.NoFrame)
        side_scroll.setWidgetResizable(True)
        side_scroll.setWidget(side)
        side_scroll.setFixedWidth(222)
        side_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        row.addWidget(side_scroll)
        body, col = box(margin=26, gap=18, name="base")
        bar, line = box(True)
        names, text = box(gap=4)
        self.heading = label("", 25, bold=True)
        text.addWidget(self.heading)
        caption = "예시 데이터" if self.demo else self.folder.name
        self.caption = label("", 13, "#617592")
        self.caption.setText(f"{caption[:18]}   /   {self.reference} 기준   ·   4개 파일   ·   {monotonic()-self.started:.1f}초")
        self.caption.setToolTip(str(self.folder) if not self.demo else "체험용 가짜 데이터")
        text.addWidget(self.caption)
        line.addWidget(names, 1)
        line.addWidget(button(" 전체 내보내기", self.export_all, "download", "primary"))
        col.addWidget(bar)
        self.content = QStackedWidget()
        scroll = QScrollArea()
        scroll.setFrameShape(QScrollArea.NoFrame)
        scroll.setWidgetResizable(True)
        scroll.setStyleSheet("QScrollArea {background:transparent;}")
        self.home = dashboard(summary, self.navigate)
        self.home.setMinimumWidth(900)
        scroll.setWidget(self.home)
        self.content.addWidget(scroll)
        self.viewer = Viewer(self.export_filtered)
        self.content.addWidget(self.viewer)
        col.addWidget(self.content, 1)
        row.addWidget(body, 1)
        self.stack.addWidget(self.results)
        self.stack.setCurrentWidget(self.results)
        self.navigate(0)

    def navigate(self, n, tab=0):
        self.heading.setText(self.titles[n])
        for i, item in enumerate(self.nav):
            item.setChecked(i == n)
        self.content.setCurrentIndex(0 if n == 0 else 1)
        if not n:
            return
        audit = self.report["대상 판정"]
        if n == 6:
            pages = [(title, self.books[f"remaining_{kind}.xlsx"]["Sheet1"], True)
                     for kind, title in KINDS.items()]
        elif n > 6:
            pages = [(self.titles[n], self.report[self.titles[n]], False)]
        else:
            data = audit if n == 5 else audit[audit["판정"] == STATES[n-1]]
            first = ["판정", "회원ID", "주문ID", "기록ID", "판정 사유", "기간 만료일"]
            data = data[first + [k for k in data if k not in first]]
            pages = [("전체", data, False)]
            if n == 2:
                pages.extend((KINDS[kind], frame, True)
                             for kind, frame in self.books["separate_storage.xlsx"].items())
            else:
                for name, path in zip(KINDS.values(), self.report["실행 요약"]["원본 파일"]):
                    pages.append((name, data[data["원본 파일"] == path], False))
        self.viewer.open_pages(pages)
        self.viewer.tabs.setCurrentIndex(tab)

    def reset(self):
        self.stack.setCurrentWidget(self.start)
        self.stack.removeWidget(self.results)
        self.results.deleteLater()
        self.results = self.report = self.books = None
        self.viewer = self.home = self.content = self.nav = None

    def export_all(self):
        reply = QMessageBox.question(self, "전체 엑셀 내보내기",
            "화면에서 가린 값을 포함한 엑셀 6개를 새 폴더에 저장합니다. 계속할까요?",
            QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
        if reply == QMessageBox.Yes:
            self.save(self.books)

    def export_filtered(self, frame):
        self.save({"조회결과.xlsx": {"조회 결과": frame}})

    def save(self, books):
        folder = QFileDialog.getExistingDirectory(self, "결과를 저장할 상위 폴더 선택")
        if folder:
            self.run_job("엑셀 저장 중", export, self.saved, Path(folder), books)

    def saved(self, path):
        self.stack.setCurrentWidget(self.results)
        QMessageBox.information(self, "저장 완료", f"결과를 저장했습니다.\n{path}")


if __name__ == "__main__":
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    app.setStyleSheet(STYLE)
    window = Window()
    if sys.argv[1:] == ["--self-test"]:
        # 배포 폴더 안의 예시 데이터와 규칙만으로 패키징 결과를 검증합니다.
        from tempfile import TemporaryDirectory
        from gui.jobs import DEMO, RULES
        from datetime import date
        if not RULES.is_file():
            sys.exit(2)
        window.setAttribute(Qt.WA_DontShowOnScreen)
        window.show()
        window.inspect(DEMO, date(2026, 12, 17), True)

        def verify():
            if window.busy:
                QTimer.singleShot(100, verify)
                return
            if not window.results:
                app.exit(3)
                return
            for i in range(len(window.nav)):
                window.navigate(i)
            with TemporaryDirectory() as directory:
                dest = export(lambda *_: None, Path(directory), window.books)
                app.exit(0 if len(list(dest.glob("*.xlsx"))) == 6 else 4)

        QMessageBox.warning = lambda *args: app.exit(5)
        QTimer.singleShot(100, verify)
        QTimer.singleShot(90000, lambda: app.exit(6))
    else:
        window.show()
    sys.exit(app.exec())
