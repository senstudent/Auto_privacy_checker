"""날짜 엔진으로 보유기간을 점검하고 전체 결과와 만료 대상을 엑셀로 저장합니다."""

import argparse
from pathlib import Path

import pandas as pd

from date_engine import DEFAULT_RULES, check_dates, load_rules


# 업무 범위는 엔진/JSON이 아닌 이 추출 모듈에서 선택합니다.
# 보유기간 규칙을 새로 추가하면 이 목록도 갱신합니다.
RETENTION_RULE_IDS = frozenset({"R01", "R02", "R03", "R04", "R05"})


def select_retention_rules(rules):
    """현재 보유기간 업무의 규칙만 선택합니다. ID 없는 기존 형식도 지원합니다."""
    return [rule for rule in rules if rule.get("id") in RETENTION_RULE_IDS or not rule.get("id")]


def extract_expired_targets(report: pd.DataFrame) -> pd.DataFrame:
    """보유기간 규칙의 검토 대상만 복사합니다. 실제 파기를 확정하지는 않습니다."""
    if not {"상태", "규칙 ID"}.issubset(report.columns):
        raise ValueError("추출할 보고서에는 상태와 규칙 ID 열이 필요합니다.")
    ids = report["규칙 ID"]
    # 구형 규칙은 ID가 비어 있으므로 기존 동작을 유지합니다.
    retention = ids.isin(RETENTION_RULE_IDS) | ids.isna() | ids.eq("")
    return report.loc[retention & report["상태"].eq("검토 대상")].copy().reset_index(drop=True)


def run_date_check(input_path, output_path="date_report.xlsx", rules_path=DEFAULT_RULES,
                   reference_date=None):
    """규칙 선택·대상 추출·파일 저장은 여기서, 공통 날짜 계산은 엔진에서 수행합니다."""
    if Path(input_path).resolve() == Path(output_path).resolve():
        raise ValueError("원본을 보존하려면 입력과 출력 경로가 달라야 합니다.")
    df = pd.read_excel(input_path, dtype=str)  # 기본으로 첫 번째 시트를 읽습니다.
    rules = select_retention_rules(load_rules(rules_path))
    report = check_dates(df, rules, reference_date)
    expired = extract_expired_targets(report)
    # 대상이 없어도 두 시트를 만들어 검사 결과를 같은 위치에서 확인할 수 있게 합니다.
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        report.to_excel(writer, sheet_name="전체 점검 결과", index=False)
        expired.to_excel(writer, sheet_name="보유기간 만료 대상", index=False)
    return report, expired


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", default="fake_members.xlsx")
    parser.add_argument("--rules", default=str(DEFAULT_RULES))
    parser.add_argument("--date", help="검사 기준일 YYYY-MM-DD, 생략하면 오늘")
    parser.add_argument("--output", default="date_report.xlsx")
    args = parser.parse_args()
    report, expired = run_date_check(args.input, args.output, args.rules, args.date)
    print(f"날짜 점검 완료: 전체 {len(report)}건 / 보유기간 만료 검토 {len(expired)}건 → {args.output}")


if __name__ == "__main__":
    main()
