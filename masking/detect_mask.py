"""회원·주문·분쟁·광고 엑셀을 읽어 마스킹 파일과 탐지 보고서를 저장합니다.

실행: python detect_mask.py --input test_data/fake_members.xlsx test_data/fake_orders.xlsx
각 파일의 첫 번째 시트를 처리합니다. 원본 개인정보는 콘솔에 출력하지 않습니다.

input 파일 :

    개인정보 마스킹 전 엑셀
        test_data/fake_members.xlsx : 회원ID, 이름, 이메일, 전화번호, 주소, 주민등록번호

    주문 정보 마스킹 전 엑셀
        test_data/fake_orders.xlsx : 회원ID, 주문ID, 주문일, 배송완료일, 취소일, 반품일

    불만분쟁 마스킹 전 엑셀
        test_data/fake_disputes.xlsx : 회원ID, 주문ID, 기록ID, 접수일, 불만분쟁유형, 불만분쟁내용, 처리결과, 처리상태
        
    광고 마스킹 전 엑셀
        test_data/fake_ads.xlsx : 회원ID, 광고명, 광고유형, 게시시작일, 게시종료일, 광고내용

output 파일 :
    
    개인정보 마스킹 후 저장된 엑셀
        masked_data/masked_members.xlsx : 회원ID, 이름, 이메일, 전화번호, 주소, 주민등록번호

    주문 정보 마스킹 후 저장된 엑셀
        masked_data/masked_orders.xlsx : 회원ID, 주문ID, 주문일, 배송완료일, 취소일, 반품일 

    불만분쟁 마스킹 후 저장된 엑셀    
        masked_data/masked_disputes.xlsx : 회원ID, 주문ID, 기록ID, 접수일, 불만분쟁유형, 불만분쟁내용, 처리결과, 처리상태

    광고 마스킹 후 저장된 엑셀
        masked_data/masked_ads.xlsx : 회원ID, 광고명, 광고유형, 게시시작일, 게시종료일, 광고내용

    탐지 보고서
        masked_data/detect_report.xlsx : 파일별 요약과 열별 탐지 결과 시트 포함

            파일별 요약 시트 : 각 입력 파일의 행 수와 탐지 건수 합계를 보여 준다.

            열별 탐지 결과 시트 : 각 입력 파일의 열별 탐지 건수를 보여 준다.

"""

import argparse
from pathlib import Path

import pandas as pd

from common.config import MASKED_DATA_DIR, RAW_FILES
from common.constants import Sheet

from masking.pii_engine import mask_personal_data


DEFAULT_INPUTS = list(RAW_FILES.values())
DEFAULT_OUTPUT = MASKED_DATA_DIR
SUMMARY_COLUMNS = ["원본 파일", "결과 파일", "행 수", "탐지 항목 수", "종류별 탐지 건수 합계"]


def masked_filename(input_path: Path) -> str:
    """fake_members.xlsx → masked_members.xlsx, 그 외에는 masked_를 붙입니다."""
    stem = input_path.stem
    if stem.startswith("fake_"):
        stem = stem[len("fake_"):]
    return f"masked_{stem}.xlsx"


def validate_paths(input_paths: list[Path], output_dir: Path) -> None:
    """파일을 쓰기 전에 원본 덮어쓰기와 결과 이름 충돌을 확인합니다."""
    sources = [path.resolve() for path in input_paths]
    outputs = [output_dir / masked_filename(path) for path in input_paths]
    outputs.append(output_dir / "detect_report.xlsx")
    destinations = [path.resolve() for path in outputs]
    if len(set(sources)) != len(sources):
        raise ValueError("같은 입력 파일을 두 번 지정할 수 없습니다.")
    if len(set(destinations)) != len(destinations):
        raise ValueError("결과 파일 이름이 겹칩니다. 입력 파일 이름을 다르게 지정해 주세요.")
    if set(sources) & set(destinations):
        raise ValueError("원본 보존을 위해 결과 폴더를 다른 위치로 지정해 주세요.")
    for path in input_paths:
        if not path.is_file():
            raise FileNotFoundError(f"입력 파일을 찾을 수 없습니다: {path}")
        if path.suffix.lower() != ".xlsx":
            raise ValueError(f"xlsx 파일만 지원합니다: {path}")


def run_masking(input_paths: list[str | Path], output_dir: str | Path = DEFAULT_OUTPUT) -> pd.DataFrame:
    """파일별 결과와 통합 보고서를 저장하고 파일별 요약을 반환합니다."""
    paths = [Path(path) for path in input_paths]
    if not paths:
        raise ValueError("입력 파일을 하나 이상 지정해 주세요.")
    output_dir = Path(output_dir)
    validate_paths(paths, output_dir)

    # 모든 입력을 먼저 읽어 입력 오류로 일부 파일만 저장되는 일을 줄입니다.
    results = []
    reports = []
    summaries = []
    for path in paths:
        source = pd.read_excel(path, dtype=str, keep_default_na=False)
        masked, report = mask_personal_data(source)
        destination = output_dir / masked_filename(path)
        results.append((masked, destination))
        report.insert(0, "원본 파일", str(path))
        reports.append(report)
        summaries.append({
            "원본 파일": str(path),
            "결과 파일": str(destination),
            "행 수": len(source),
            "탐지 항목 수": len(report),
            "종류별 탐지 건수 합계": int(report["탐지 건수"].sum()),
        })

    output_dir.mkdir(parents=True, exist_ok=True)
    for masked, destination in results:
        masked.to_excel(destination, sheet_name=Sheet.MASKED, index=False)
    summary = pd.DataFrame(summaries, columns=SUMMARY_COLUMNS)
    with pd.ExcelWriter(output_dir / "detect_report.xlsx", engine="openpyxl") as writer:
        summary.to_excel(writer, sheet_name=Sheet.FILES, index=False)
        pd.concat(reports, ignore_index=True).to_excel(writer, sheet_name=Sheet.DETECTIONS, index=False)
    return summary


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", type=Path, nargs="+", default=DEFAULT_INPUTS, help="검사할 엑셀 경로 (여러 개 가능)")
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT, help="결과 폴더 (기본: masked_data)")
    args = parser.parse_args()
    try:
        summary = run_masking(args.input, args.output)
    except (ValueError, OSError) as error:
        parser.error(str(error))
    print(summary.to_string(index=False))
    print(f"탐지 보고서: {args.output / 'detect_report.xlsx'}")


if __name__ == "__main__":
    main()
