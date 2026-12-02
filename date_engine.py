"""JSON 규칙으로 날짜를 점검합니다. 원본 데이터는 변경하지 않습니다."""

import argparse
import json
from datetime import date, datetime
from pathlib import Path

import pandas as pd


DEFAULT_RULES = Path(__file__).with_name("date_rules.json")
REPORT_COLUMNS = ["행 위치", "규칙", "날짜 컬럼", "기준 날짜", "검사 기준일", "경과 일수", "상태", "조치"]


def load_rules(path: str | Path = DEFAULT_RULES) -> list[dict]:
    """UTF-8 JSON 파일 경로를 받아 검증된 규칙 목록을 반환합니다.

    필수 항목: name(규칙 이름), date_column(열 이름), after_days(0 이상의
    정수), action(검토할 조치). 잘못된 구조는 ValueError로 알립니다.
    """
    with Path(path).open(encoding="utf-8") as file:
        config = json.load(file)
    if not isinstance(config, dict) or not isinstance(config.get("rules"), list):
        raise ValueError("규칙 파일에는 rules 배열이 필요합니다.")
    for rule in config["rules"]:
        if not isinstance(rule, dict):
            raise ValueError("각 규칙은 JSON 객체여야 합니다.")
        for key in ("name", "date_column", "action"):
            if not isinstance(rule.get(key), str) or not rule[key].strip():
                raise ValueError(f"규칙의 {key}에는 비어 있지 않은 문자열이 필요합니다.")
        days = rule.get("after_days")
        if type(days) is not int or days < 0:
            raise ValueError("after_days는 0 이상의 정수여야 합니다.")
    return config["rules"]


def _parse_date(value) -> date:
    """엑셀 날짜 객체 또는 ISO 날짜 문자열을 달력 날짜로 변환합니다."""
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, str):
        return datetime.fromisoformat(value.strip()).date()
    raise ValueError("날짜 객체 또는 YYYY-MM-DD 형식의 문자열이 필요합니다.")


def check_dates(
    df: pd.DataFrame,
    rules: list[dict],
    reference_date: str | date | None = None,
) -> pd.DataFrame:
    """표와 load_rules()로 읽은 규칙을 받아 날짜 점검 보고서를 반환합니다.

    reference_date는 YYYY-MM-DD 문자열 또는 date이며 생략하면 실행 환경의
    오늘을 사용합니다. 경과 일수가 after_days 이상이면 검토 대상으로 표시합니다.
    빈 날짜는 건너뛰고, 잘못된 날짜와 미래 날짜는 별도 상태로 보고합니다.
    규칙에 지정한 열이 없으면 ValueError가 발생합니다. 행 위치는 0부터 시작하며
    기본 엑셀 헤더가 1행이면 실제 엑셀 행 번호는 행 위치 + 2입니다.
    """
    today = date.today() if reference_date is None else _parse_date(reference_date)
    missing = {rule["date_column"] for rule in rules} - set(df.columns)
    if missing:
        raise ValueError(f"날짜 컬럼이 없습니다: {', '.join(sorted(missing))}")
    rows = []
    for rule in rules:
        for position, value in enumerate(df[rule["date_column"]]):
            if pd.isna(value) or (isinstance(value, str) and not value.strip()):
                continue
            elapsed = None
            try:
                parsed = _parse_date(value)
                elapsed = (today - parsed).days
                if elapsed < 0:
                    status = "미래 날짜"
                elif elapsed >= rule["after_days"]:
                    status = "검토 대상"
                else:
                    status = "기간 미도래"
                source_date = parsed.isoformat()
            except (ValueError, TypeError, OverflowError):
                source_date = str(value)
                status = "날짜 형식 오류"
            rows.append({
                "행 위치": position,
                "규칙": rule["name"],
                "날짜 컬럼": rule["date_column"],
                "기준 날짜": source_date,
                "검사 기준일": today.isoformat(),
                "경과 일수": elapsed,
                "상태": status,
                "조치": rule["action"] if status == "검토 대상" else "",
            })
    return pd.DataFrame(rows, columns=REPORT_COLUMNS)


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", default="fake_members.xlsx")
    parser.add_argument("--rules", default=str(DEFAULT_RULES))
    parser.add_argument("--date", help="검사 기준일 (YYYY-MM-DD)")
    parser.add_argument("--output", default="date_report.xlsx")
    args = parser.parse_args()
    report = check_dates(
        pd.read_excel(args.input, dtype=str), load_rules(args.rules), args.date
    )
    report.to_excel(args.output, index=False)
    print(f"날짜 점검 완료: {len(report)}건 → {args.output}")


if __name__ == "__main__":
    main()
