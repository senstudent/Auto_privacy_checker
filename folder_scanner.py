from pathlib import Path

TARGET_EXTS = [".txt", ".csv", ".xlsx"]   # 검사할 확장자 목록

folder = Path("sample_files")             # 검사할 폴더

for p in folder.rglob("*"):               # 하위 폴더까지 전부 훑기
    if p.suffix.lower() in TARGET_EXTS:   # 확장자가 목록에 있는 경우
        print(p)                          # 경로 출력