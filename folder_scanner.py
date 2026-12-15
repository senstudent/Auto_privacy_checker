from pathlib import Path

TARGET_EXTS = [".txt", ".csv", ".xlsx"]   # 검사할 확장자 목록

def search_file_items(dir_path):
    folder = Path(dir_path)                   # 검사할 폴더
    file_items = []                           # 찾은 파일 경로를 담을 목록 바구니
    for p in folder.rglob("*"):               # 하위 폴더까지 전부 훑기
        if p.suffix.lower() in TARGET_EXTS:   # 확장자가 목록에 있는 경우
            file_items.append(p)              # 목록 바구니에 추가
    return file_items


print(search_file_items("sample_files"))      # 확인용 출력, 타 파일과 연동 시 삭제 필요