"""개인정보 탐지, 보유기간 점검, 파기·분리보관 결과를 집계하여 통합 점검 보고서를 생성합니다.

input 파일 :
    개인정보 탐지 및 마스킹 결과 엑셀
        masked_data/detect_report.xlsx : 파일별 요약, 열별 탐지 결과 시트 사용

            파일별 요약 시트 : 원본 파일, 결과 파일, 행 수, 탐지 항목 수, 종류별 탐지 건수 합계를 확인합니다.

            열별 탐지 결과 시트 : 원본 파일, 컬럼, 개인정보 종류, 탐지 건수를 확인합니다.

    보유기간 점검 결과 엑셀
        review_data/date_report.xlsx : 전체 점검 결과, 규칙 적용 현황 시트 사용

            전체 점검 결과 시트 : R01~R05 규칙에 따른 날짜 판정 결과, 검토 시작일, 기간 만료일,
                처리 기준일, 검토 상태 및 관련 근거를 확인합니다.

            규칙 적용 현황 시트 : 원본 파일별 적용 규칙, 전체 행 수, 빈 날짜 수, 점검 건수,
                검토 후보 수 및 확인 필요 수를 확인합니다.

    파기 및 분리보관 처리 결과 엑셀
        retention_data/retention_report.xlsx : 실행 요약, 대상 판정 시트 사용

            실행 요약 시트 : 원본 파일별 전체 행 수, 파기 검토, 분리보관, 유지, 보류 건수를 확인합니다.

            대상 판정 시트 : 원본 파일, 원본 엑셀 행, 회원ID, 주문ID, 기록ID, 판정, 판정 사유,
                적용 규칙, 기간 만료일, 보관예외사유, 분쟁 기록 일치 여부 및 결과 파일 위치를 확인합니다.

    보유기간 점검 규칙 설정 파일
        json/rules_application.json : 규칙 버전, 규칙 ID, 점검 대상, 기준 날짜 칼럼, 검토 시작 시점,
            보유기간, 처리기한, 조치 내용 및 관련 법적 근거를 확인합니다.
            R01~R05 규칙만 사용하며 수신동의 관련 C01, C02 규칙은 제외합니다.

output 파일 :
    개인정보 처리실태 자체점검 결과보고서
        report_data/integrated_report.xlsx : 점검결과 총괄, 점검대상 현황, 개인정보 탐지 현황,
            보유기간 점검 결과, 파기 및 분리보관 검토, 검토 및 조치관리, 점검기준 및 관련 근거 시트 포함

            01_점검결과 총괄 시트 : 보고서 번호, 검사 기준일, 생성 일시, 규칙 버전, 점검 범위,
                파일별 판정 결과 및 주요 점검 통계를 보여 줍니다.
                개인정보 탐지 현황과 처리 판정별 분포를 차트로 표시하고 주요 확인 사항과 검토 의견란을 제공합니다.

            02_점검대상 현황 시트 : 원본 파일별 전체 행 수, 개인정보 탐지 건수, 파기 검토,
                분리보관, 유지, 보류 건수 및 마스킹 결과 파일명을 보여 줍니다.

            03_개인정보 탐지 현황 시트 : 개인정보 종류별 탐지 건수와 원본 파일 및 칼럼별 탐지 결과를 보여 줍니다.
                탐지 건수는 해당 개인정보 종류가 발견된 셀을 기준으로 집계합니다.

            04_보유기간 점검 결과 시트 : R01~R05 규칙별 점검 건수, 검토 후보, 기간 미도래,
                날짜 이상 및 빈 날짜 수를 보여 줍니다.
                각 기록의 날짜 판정 결과와 파기·분리보관 모듈의 최종 판정을 함께 표시합니다.

            05_파기 및 분리보관 검토 시트 : 원본 행별 파기 검토, 분리보관, 유지, 보류 판정 결과와
                판정 사유, 적용 규칙, 기간 만료일, 보관예외사유 및 결과 파일 위치를 보여 줍니다.

            06_검토 및 조치관리 시트 : 보류 또는 날짜 이상으로 추가 확인이 필요한 기록을 중복 없이 추출합니다.
                판정 사유와 권장 확인 사항을 표시하고 담당자, 조치 예정일, 확인 상태,
                담당자 검토 의견 및 조치 내용과 증빙을 작성할 수 있는 항목을 제공합니다.

            07_점검기준 및 관련 근거 시트 : rules_application.json에 설정된 R01~R05 규칙별 점검 대상,
                기준 날짜 칼럼, 검토 시작 시점, 기준 기간, 조치 내용 및 관련 법적 근거를 보여 줍니다.

주의사항 :
    각 모듈의 결과 보고서를 먼저 생성한 후 실행합니다.
    날짜 점검과 파기·분리보관 점검은 동일한 원본 데이터와 검사 기준일을 사용해야 합니다.
    개인정보 탐지는 셀과 개인정보 종류별로, 날짜 점검은 적용 규칙별로, 최종 판정은 원본 행별로 집계합니다.
    파기 검토 대상은 실제 원본 데이터의 파기 완료를 의미하지 않습니다.
    동일한 출력 경로로 재실행하면 기존 보고서와 수기로 작성한 검토 내용이 교체됩니다.

"""

import argparse
import json
from pathlib import Path
from tempfile import TemporaryDirectory

import pandas as pd

from common.config import DATE_REPORT, DEFAULT_RULES, DETECT_REPORT, INTEGRATED_REPORT, RETENTION_REPORT
from common.constants import Sheet
from report.report_summary import build_summary


def read_tables(path, *names):
    path = Path(path)
    if not path.is_file():
        raise FileNotFoundError(f"입력 보고서가 없습니다. {path}")
    with pd.ExcelFile(path) as book:
        missing = set(names) - set(book.sheet_names)
        if missing:
            raise ValueError(f"{path.name}에 필요한 시트가 없습니다. {', '.join(sorted(missing))}")
        return [book.parse(name, keep_default_na=False, dtype=object) for name in names]


def load_summary(detect=DETECT_REPORT, dates=DATE_REPORT, retention=RETENTION_REPORT, rules=DEFAULT_RULES):
    """GUI에서 파일 세 개를 읽어 집계할 때는 엑셀을 저장할 필요가 없다."""
    files, hits = read_tables(detect, Sheet.FILES, Sheet.DETECTIONS)
    decisions, records = read_tables(retention, Sheet.SUMMARY, Sheet.DECISIONS)
    checks, application = read_tables(dates, Sheet.ALL, Sheet.APPLICATION)
    config = json.loads(Path(rules).read_text(encoding="utf-8-sig"))
    try:
        return build_summary(files, hits, decisions, records, checks, application, config)
    except KeyError as exc:
        raise ValueError(f"보고서 열 또는 규칙 설정을 확인하세요. 누락된 값 {exc}") from exc


def run_report(detect=DETECT_REPORT, dates=DATE_REPORT, retention=RETENTION_REPORT,
               rules=DEFAULT_RULES, output=INTEGRATED_REPORT):
    from report.excel_style import make_workbook

    output = Path(output)
    if output.suffix.lower() != ".xlsx":
        raise ValueError("출력 파일은 .xlsx 형식이어야 합니다.")
    if output.resolve() in {Path(p).resolve() for p in (detect, dates, retention, rules)}:
        raise ValueError("입력 보고서와 출력 경로가 같습니다.")
    summary = load_summary(detect, dates, retention, rules)
    workbook = make_workbook(summary)
    output.parent.mkdir(parents=True, exist_ok=True)
    # 저장이 끝난 파일만 교체해 기존 보고서를 보호한다.
    with TemporaryDirectory(dir=output.parent) as temp:
        draft = Path(temp) / output.name
        workbook.save(draft)
        draft.replace(output)
    return summary


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--detect", type=Path, default=DETECT_REPORT, help="탐지 보고서")
    parser.add_argument("--dates", type=Path, default=DATE_REPORT, help="날짜 보고서")
    parser.add_argument("--retention", type=Path, default=RETENTION_REPORT, help="파기 판정 보고서")
    parser.add_argument("--rules", type=Path, default=DEFAULT_RULES, help="점검에 사용한 규칙 JSON")
    parser.add_argument("--output", type=Path, default=INTEGRATED_REPORT, help="통합 보고서 저장 경로")
    args = parser.parse_args()
    try:
        result = run_report(**vars(args))
    except (OSError, ValueError) as exc:
        parser.error(str(exc))
    print(f"{result.reference_date} | 전체 {len(result.records):,}행 | 확인 필요 {len(result.issues):,}행")
    print(args.output)


if __name__ == "__main__":
    main()
