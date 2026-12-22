import sys
from pathlib import Path
from datetime import datetime
from tempfile import TemporaryDirectory

from PySide6.QtCore import QThread, Signal
from connect.process_retention_targets import analyze_retention, write_workbook

ROOT = Path(__file__).resolve().parent.parent
PACKAGED = getattr(sys, "frozen", False)
DEMO = ROOT / "build" / "demo"
RULES = (Path(sys.executable).parent if PACKAGED else ROOT) / "json" / "rules_application.json"


def scan(progress, folder, reference, demo):
    paths = sorted(p for p in folder.iterdir()
                   if p.is_file() and p.suffix.lower() == ".xlsx" and not p.name.startswith("~$"))
    if len(paths) != 4:
        raise ValueError(f"선택한 폴더에 엑셀 파일이 {len(paths)}개 있습니다.\n"
                         "회원·주문·분쟁·광고 .xlsx 파일이 하나씩 있는 폴더를 선택하세요.")
    progress(5, "엑셀 파일 4개 확인")
    rules = ROOT / "json" / "rules_application.json" if demo else RULES
    books = analyze_retention(paths, rules, reference, progress)
    if demo:
        for frame in books["retention_report.xlsx"].values():
            frame["원본 파일"] = frame["원본 파일"].map(lambda value: Path(value).name)
    progress(100, "보고서 및 관리대장 준비 완료")
    return books


def export(progress, folder, books):
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    dest = folder / f"PrivacyManager_{stamp}"
    with TemporaryDirectory(dir=folder) as staging:
        for i, (name, sheets) in enumerate(books.items(), 1):
            write_workbook(Path(staging) / name, sheets)
            progress(i*100//len(books), name + " 저장 완료")
        Path(staging).rename(dest)
    return dest


class Job(QThread):
    update = Signal(int, str)

    def __init__(self, function, *args):
        super().__init__()
        self.function = function
        self.args = args
        self.error = None

    def run(self):
        try:
            self.result = self.function(self.update.emit, *self.args)
        except Exception as exc:
            self.error = str(exc) or type(exc).__name__
