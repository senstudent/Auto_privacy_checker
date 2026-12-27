"""마스킹된 엑셀에서 R01~R05의 날짜 조건에 맞는 검토 후보를 추출합니다.

input 파일 :
    개인정보 마스킹 후 저장된 엑셀
        masked_data/masked_members.xlsx : 회원ID, 탈퇴일, 탈퇴사유, 탈퇴사유상세, 탈퇴사유코드, 탈퇴사유코드상세

    주문 정보 마스킹 후 저장된 엑셀
        masked_data/masked_orders.xlsx : 회원ID, 주문ID, 주문일, 배송완료일, 취소일, 반품일

    불만분쟁 마스킹 후 저장된 엑셀
        masked_data/masked_disputes.xlsx : 회원ID, 주문ID, 기록ID, 접수일, 불만분쟁유형, 불만분쟁내용, 처리결과, 처리상태

    광고 마스킹 후 저장된 엑셀
        masked_data/masked_ads.xlsx : 회원ID, 광고명, 광고유형, 게시시작일, 게시종료일, 광고내용

output 파일 :
    파기 대상 검토 및 확인 필요 기록을 포함한 엑셀
        review_data/date_report.xlsx : 검토 대상, 확인 필요, 전체 점검 결과, 규칙 적용 현황 시트 포함

            검토 대상 시트 : R01~R05 규칙에 따라 검토가 필요한 기록만 추출합니다. 실제 삭제 여부를 확정하지 않습니다.

            확인 필요 시트 : 날짜 판정이 불확실한 기록만 추출합니다. 실제 삭제 여부를 확정하지 않습니다.

            전체 점검 결과 시트 : 모든 기록과 날짜 판정 결과를 포함합니다.

"""

import argparse
from datetime import date
from pathlib import Path

import pandas as pd

from common.config import DATE_REPORT, DEFAULT_RULES, MASKED_FILES
from common.constants import RETENTION_RULE_IDS, Column, Rule, Sheet
from common.enums import DATE_ISSUE_STATUSES, DateStatus, ReviewStage

from date.date_engine import check_dates, load_rules, parse_date


DEFAULT_INPUTS = list(MASKED_FILES.values())
DEFAULT_OUTPUT = DATE_REPORT

# 날짜 판정은 엔진에 맡기고, 검토할 때 필요한 원본 설명만 실행 모듈에서 붙입니다.
RECORD_DETAIL_COLUMNS = [
    "접수일", "불만분쟁유형", "불만분쟁내용", "처리결과", Column.DISPUTE_STATUS,
    "광고명", "광고유형", "게시시작일", "게시종료일", "광고내용",
]
APPLICATION_COLUMNS = [
    "원본 파일", Column.RULE_ID, "규칙", "필요 날짜 열", "적용 상태", "전체 행 수",
    "빈 날짜 수", "점검 건수", "검토 후보 수", "확인 필요 수",
]


def select_retention_rules(rules: list[dict]) -> list[dict]:
    """R01~R05만 선택합니다. ID 없는 기존 보유기간 형식도 지원합니다."""
    return [rule for rule in rules if rule.get("id") in RETENTION_RULE_IDS or not rule.get("id")]


def extract_review_targets(report: pd.DataFrame) -> pd.DataFrame:
    """사전 검토를 포함한 후보를 추출합니다. 파기 여부를 확정하지 않습니다."""
    if not {Column.STATUS, Column.RULE_ID}.issubset(report.columns):
        raise ValueError("보고서에 상태와 규칙 ID 열이 필요합니다.")
    ids = report[Column.RULE_ID]
    retention = ids.isin(RETENTION_RULE_IDS) | ids.isna() | ids.eq("")
    return report.loc[retention & report[Column.STATUS].eq(DateStatus.REVIEW.value)].copy().reset_index(drop=True)


def add_record_details(source: pd.DataFrame, report: pd.DataFrame) -> pd.DataFrame:
    """행 위치로 분쟁·광고 설명을 붙입니다. 같은 회원의 여러 기록도 섞이지 않습니다."""
    result = report.copy()
    for column in RECORD_DETAIL_COLUMNS:
        result[column] = ""
        if column in source.columns and not result.empty:
            positions = result["행 위치"].astype(int)
            result[column] = source.iloc[positions][column].to_numpy()
    return result


def describe_retention_stage(report: pd.DataFrame) -> pd.DataFrame:
    """같은 기준일도 R01은 처리기한, R02~R05는 보존기간으로 구분합니다."""
    result = report.copy()
    result["기간 판단"] = ""
    result["검토 시 확인사항"] = ""
    for index, row in result.iterrows():
        if row[Column.STATUS] not in {DateStatus.REVIEW.value, DateStatus.NOT_DUE.value}:
            continue
        stage = row["검토 단계"]
        if row[Column.RULE_ID] == Rule.WITHDRAWAL:
            labels = {
                ReviewStage.BEFORE.value: "처리기한 전",
                ReviewStage.DUE.value: "처리기한 당일",
                ReviewStage.OVERDUE.value: "처리기한 경과",
            }
            result.at[index, "기간 판단"] = labels.get(stage, ReviewStage.NOT_STARTED.value)
            note = "탈퇴 시점부터 보관 예외와 처리 여부 확인. 5일을 기다리는 보유기간으로 해석하지 않음."
        elif row[Column.RULE_ID] in RETENTION_RULE_IDS:
            if row["기간 만료일"]:
                if row["기간 충족 여부"] == "Y":
                    judgment = "보존기간 충족"
                elif stage == ReviewStage.DUE.value:
                    judgment = "보존기간 만료일 (종료 전)"
                else:
                    judgment = "보존기간 충족 전"
            else:
                judgment = "기준일 도달 (기간 계산 방식 확인 필요)"
                if stage in {ReviewStage.NOT_STARTED.value, ReviewStage.BEFORE.value}:
                    judgment = ReviewStage.BEFORE.value
            result.at[index, "기간 판단"] = judgment
            note = "사전 검토와 실제 파기 구분. 보존기간 충족 및 별도 보관 사유 확인 후 처리 판단."
        else:
            result.at[index, "기간 판단"] = stage
            note = "기존 규칙의 조치와 보관 예외 확인."
        if row[Column.STATUS] == DateStatus.REVIEW.value:
            result.at[index, "검토 시 확인사항"] = note + " 완료 이력 별도 확인 필요."
            if row[Column.RULE_ID] == Rule.DISPUTE:
                result.at[index, "검토 시 확인사항"] += " 분쟁 처리완료는 개인정보 검토 완료를 뜻하지 않음."
    return result


def rule_application(source: pd.DataFrame, rules: list[dict], report: pd.DataFrame,
                     source_name: str) -> list[dict]:
    """대상이 없는 경우와 입력 열 자체가 없는 경우를 구분합니다."""
    rows = []
    for rule in rules:
        column = rule["date_column"]
        available = column in source.columns
        if available:
            text = source[column].fillna("").astype(str)
            empty_count = int(text.str.strip().eq("").sum())
            found = report.loc[(report[Column.RULE_ID] == rule.get("id", "")) & (report["규칙"] == rule["name"])]
        else:
            empty_count = ""
            found = report.iloc[:0]
        rows.append({
            "원본 파일": source_name, Column.RULE_ID: rule.get("id", ""), "규칙": rule["name"],
            "필요 날짜 열": column, "적용 상태": "적용" if available else "날짜 열 없음",
            "전체 행 수": len(source), "빈 날짜 수": empty_count, "점검 건수": len(found),
            "검토 후보 수": int(found[Column.STATUS].eq(DateStatus.REVIEW.value).sum()),
            "확인 필요 수": int(found[Column.STATUS].isin(DATE_ISSUE_STATUSES).sum()),
        })
    return rows


def format_workbook(writer: pd.ExcelWriter) -> None:
    """긴 설명은 너비를 제한하고, 필터와 고정 헤더로 검토하기 편하게 만듭니다."""
    from openpyxl.styles import Alignment, Font, PatternFill

    for sheet in writer.book.worksheets:
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        for cell in sheet[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="305496")
        for column in sheet.columns:
            max_length = max(len(str(cell.value or "")) for cell in column)
            sheet.column_dimensions[column[0].column_letter].width = min(max(max_length + 3, 12), 50)
            if max_length > 47:
                for cell in column[1:]:
                    cell.alignment = Alignment(wrap_text=True, vertical="top")


def run_date_check(input_path, output_path=DEFAULT_OUTPUT, rules_path=DEFAULT_RULES,
                   reference_date=None) -> tuple[pd.DataFrame, pd.DataFrame]:
    """여러 입력 파일을 점검해 검토 후보·확인 필요·전체 결과·적용 현황을 저장합니다."""
    if isinstance(input_path, (str, Path)):
        input_path = [input_path]
    paths = [Path(path) for path in input_path]
    if not paths:
        raise ValueError("입력 파일을 하나 이상 지정해 주세요.")
    output_path = Path(output_path)
    sources = [path.resolve() for path in paths]
    if len(set(sources)) != len(sources):
        raise ValueError("같은 입력 파일을 두 번 지정할 수 없습니다.")
    if output_path.resolve() in {*sources, Path(rules_path).resolve()}:
        raise ValueError("결과 파일은 입력 파일 및 규칙 파일과 경로가 달라야 합니다.")
    if output_path.suffix.lower() != ".xlsx":
        raise ValueError("결과 파일 확장자는 .xlsx여야 합니다.")
    reference = date.today() if reference_date is None else parse_date(reference_date)
    rules = select_retention_rules(load_rules(rules_path))
    if not rules:
        raise ValueError("보유기간 검토 규칙이 없습니다.")
    if any(rule["repeat"] for rule in rules):
        raise ValueError("보유기간 실행 파일에서는 반복 규칙을 지원하지 않습니다.")
    reports = []
    applications = []
    for path in paths:
        if path.suffix.lower() != ".xlsx":
            raise ValueError(f"xlsx 파일만 지원합니다: {path}")
        source = pd.read_excel(path, dtype=str, keep_default_na=False)
        applicable = [rule for rule in rules if rule["date_column"] in source.columns]
        report = check_dates(source, applicable, reference)
        applications.extend(rule_application(source, rules, report, str(path)))
        report = add_record_details(source, report)
        report = describe_retention_stage(report)
        report.insert(0, "원본 파일", str(path))
        reports.append(report)
    report = pd.concat(reports, ignore_index=True)
    targets = extract_review_targets(report)
    issues = report.loc[report[Column.STATUS].isin(DATE_ISSUE_STATUSES)].copy()
    application = pd.DataFrame(applications, columns=APPLICATION_COLUMNS)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        targets.to_excel(writer, sheet_name=Sheet.REVIEW, index=False)
        issues.to_excel(writer, sheet_name=Sheet.ISSUES, index=False)
        report.to_excel(writer, sheet_name=Sheet.ALL, index=False)
        application.to_excel(writer, sheet_name=Sheet.APPLICATION, index=False)
        format_workbook(writer)
    return report, targets


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", type=Path, nargs="+", default=DEFAULT_INPUTS, help="마스킹된 입력 엑셀 (여러 개 가능)")
    parser.add_argument("--rules", type=Path, default=DEFAULT_RULES, help="기본: rules_application.json")
    parser.add_argument("--date", type=date.fromisoformat, help="검사 기준일 YYYY-MM-DD, 생략하면 오늘")
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT, help="결과 엑셀 경로")
    args = parser.parse_args()
    try:
        report, targets = run_date_check(args.input, args.output, args.rules, args.date)
    except (ValueError, OSError) as error:
        parser.error(str(error))
    issues = int(report[Column.STATUS].isin(DATE_ISSUE_STATUSES).sum())
    print(f"점검 {len(report)}건 / 검토 후보 {len(targets)}건 / 확인 필요 {issues}건 → {args.output}")
    print("검토 후보 수는 사람 수가 아닌 기록·규칙 조합 수입니다. 완료 이력과 보관 예외는 별도 확인하세요.")


if __name__ == "__main__":
    main()
