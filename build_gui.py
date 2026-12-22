"""프로젝트 루트에서 python build_gui.py 로 실행합니다."""
from pathlib import Path
from shutil import copy2, make_archive
from subprocess import run
import sys

from PySide6.QtWidgets import QApplication
from PySide6.QtGui import QPainter, QColor, QPixmap
from PySide6.QtCore import Qt, QRect
from gui.design import icon


def main():
    demo = Path("build/demo")
    files = [demo / f"fake_{key}.xlsx" for key in ("members", "orders", "disputes", "ads")]
    if not all(path.is_file() for path in files):
        raise SystemExit("python -m fake_directory.make_fake_db --date 2026-12-17 --output build/demo/fake_members.xlsx")
    app = QApplication([])
    image = QPixmap(128, 128)
    image.fill(Qt.transparent)
    painter = QPainter(image)
    painter.setRenderHint(QPainter.Antialiasing)
    painter.setPen(Qt.NoPen)
    painter.setBrush(QColor("#112847"))
    painter.drawRoundedRect(0, 0, 128, 128, 28, 28)
    icon("shield", "#53E2CD", 96).paint(painter, QRect(16, 16, 96, 96))
    painter.end()
    if not image.save("build/shield.ico", "ICO"):
        raise RuntimeError("아이콘 저장 실패")

    args = [sys.executable, "-m", "PyInstaller", "--windowed", "--onedir",
            "--name", "PrivacyManager", "--specpath", "build", "--icon", str(Path("build/shield.ico").resolve()),
            "--log-level", "WARN", "--add-data", f"{Path('json/rules_application.json').resolve()};json"]
    for path in files:
        args.extend(["--add-data", f"{path.resolve()};build/demo"])
    run([*args, "app.py"], check=True)
    release = Path("dist/PrivacyManager")
    (release / "json").mkdir(exist_ok=True)
    copy2("json/rules_application.json", release / "json")
    run([release / "PrivacyManager.exe", "--self-test"], check=True, timeout=150)
    make_archive(str(release), "zip", root_dir=release.parent, base_dir=release.name)
    print("PrivacyManager.zip ready")


if __name__ == "__main__":
    main()
