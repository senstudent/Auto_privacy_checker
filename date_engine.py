"""JSON 규칙으로 날짜를 점검합니다. 원본 데이터는 변경하지 않습니다."""

import json  # JSON 규칙 파일을 파이썬 딕셔너리와 리스트로 읽습니다.
import calendar  # 월별 마지막 날짜를 구해 월말과 윤년을 처리합니다.
import warnings  # 전체 작업을 중단하지 않고 건너뛴 규칙을 알립니다.
from datetime import date, datetime, timedelta
from pathlib import Path

import pandas as pd  # 엑셀 읽기·저장과 표(DataFrame) 처리를 담당합니다.


# 터미널 위치가 달라도 이 파이썬 파일 옆의 규칙 파일을 찾도록 합니다.
DEFAULT_RULES = Path(__file__).with_name("rules.json")
# 보고서가 비어 있어도 같은 열과 순서를 유지합니다.
REPORT_COLUMNS = ["행 위치", "규칙 ID", "규칙", "날짜 컬럼", "기준 날짜", "검사 기준일", "만료일", "경과 일수", "상태", "조치", "근거", "비고"]
REPORT_COLUMNS += ["회원ID"]

def load_rules(path: str | Path = DEFAULT_RULES) -> list[dict]:
    """UTF-8 JSON 파일 경로를 받아 검증된 규칙 목록을 반환합니다.

    새 형식(id, target, base_column, period, action)과 기존 형식을 지원합니다.
    엔진 및 기존 호출부가 사용할 name, date_column도 함께 제공합니다.

    예: target='탈퇴 회원 정보', base_column='탈퇴일',
    period={'value': 5, 'unit': 'days'}를 읽으면 탈퇴일 + 5일을 계산합니다.
    str | Path는 받을 수 있는 경로 자료형, list[dict]는 반환 자료형 표시입니다.
    규칙 오류는 모든 행의 판단에 영향을 주므로 여기서는 즉시 오류로 알립니다.
    """
    # with 블록이 끝나면 파일은 자동으로 닫힙니다.
    with Path(path).open(encoding="utf-8") as file:
        config = json.load(file)
    if not isinstance(config, dict) or not isinstance(config.get("rules"), list):
        raise ValueError("규칙 파일에는 rules 배열이 필요합니다.")
    normalized = []  # 새 형식과 기존 형식을 공통 구조로 맞춘 규칙 목록
    ids = set()  # 같은 ID가 두 번 사용됐는지 빠르게 검사하는 집합
    for source in config["rules"]:
        # 읽어 둔 원래 딕셔너리에 내부용 이름을 직접 추가하지 않도록 복사합니다.
        rule = source.copy() if isinstance(source, dict) else source
        if not isinstance(rule, dict):
            raise ValueError("각 규칙은 JSON 객체여야 합니다.")
        # 새 형식의 키가 하나라도 있으면 새 형식으로 검증합니다.
        if any(key in rule for key in ("period", "base_column", "target", "id")):
            for key in ("id", "target", "base_column"):
                if not isinstance(rule.get(key), str) or not rule[key].strip():
                    raise ValueError(f"규칙의 {key}에는 비어 있지 않은 문자열이 필요합니다.")
            if rule["id"] in ids:
                raise ValueError(f"중복 규칙 ID: {rule['id']}")
            ids.add(rule["id"])
            # 내부 처리 이름을 통일해 검사 함수에 새/기존 형식 분기가 늘지 않게 합니다.
            rule["name"] = rule["target"]
            rule["date_column"] = rule["base_column"]
        else:
            # 기존 after_days=30도 period={'value': 30, 'unit': 'days'}로 통일합니다.
            days = rule.get("after_days")
            if type(days) is not int or days < 0:
                raise ValueError("after_days는 0 이상의 정수여야 합니다.")
            rule["period"] = {"value": days, "unit": "days"}
        # strip()으로 공백뿐인 문자열도 걸러냅니다. 실제 값의 공백을 수정하지는 않습니다.
        for key in ("name", "date_column", "action"):
            if not isinstance(rule.get(key), str) or not rule[key].strip():
                raise ValueError(f"규칙의 {key}에는 비어 있지 않은 문자열이 필요합니다.")
        period = rule.get("period")
        # type(...) is int는 정수처럼 취급되는 True/False까지 허용하지 않기 위함입니다.
        # or는 앞 조건이 참이면 뒤를 평가하지 않아 잘못된 자료형의 접근도 막습니다.
        if (not isinstance(period, dict) or type(period.get("value")) is not int
                or period["value"] < 0 or period.get("unit") not in ("days", "months", "years")):
            raise ValueError("period에는 0 이상의 정수 value와 days/months/years unit이 필요합니다.")
        # 근거와 비고는 선택 항목입니다. 법적 타당성을 판단하지 않고 그대로 전달합니다.
        for key in ("law", "note"):
            if key in rule and not isinstance(rule[key], str):
                raise ValueError(f"{key}는 문자열이어야 합니다.")
        normalized.append(rule)
    return normalized


def _expiry_date(start: date, period: dict) -> date:
    """원본 날짜에 규칙 기간을 더해 만료일을 반환합니다.

    월을 30일, 년을 365일로 고정하면 월 길이와 윤년 때문에 오차가 생깁니다.
    그래서 월·년은 달력으로 계산하고 없는 날짜는 해당 월 말일로 맞춥니다.
    예: 2024-08-31 + 6개월 = 2025-02-28.
    이름 앞의 _는 이 파일 내부에서 쓰는 보조 함수라는 관례입니다.
    """
    value, unit = period["value"], period["unit"]
    if unit == "days":
        return start + timedelta(days=value)
    # 5년과 60개월을 같은 계산으로 처리합니다.
    months = value * 12 if unit == "years" else value
    # 연·월을 누적 개월 수로 바꿔 더한 뒤, 12로 나눈 몫과 나머지로 되돌립니다.
    # divmod(숫자, 12)는 (몫, 나머지)를 반환합니다.
    # month - 1로 월을 0~11로 바꿔야 12월에서 다음 해 1월로 정확히 넘어갑니다.
    year, month = divmod(start.year * 12 + start.month - 1 + months, 12)
    month += 1
    # monthrange(...)[1]은 해당 월의 일수입니다. 31일이 없는 달이면 말일을 씁니다.
    return date(year, month, min(start.day, calendar.monthrange(year, month)[1]))


def _parse_date(value) -> date:
    """엑셀 날짜 객체 또는 ISO 날짜 문자열을 달력 날짜로 변환합니다."""
    # datetime도 date의 한 종류이므로 먼저 검사해서 시간 부분을 제거합니다.
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, str):
        # '2026-12-05' 같은 문자열을 날짜로 해석합니다. 잘못된 값은 오류가 납니다.
        return datetime.fromisoformat(value.strip()).date()
    raise ValueError("날짜 객체 또는 YYYY-MM-DD 형식의 문자열이 필요합니다.")



def check_dates(
    df: pd.DataFrame,
    rules: list[dict],
    reference_date: str | date | None = None,
) -> pd.DataFrame:
    """표와 load_rules()로 읽은 규칙을 받아 날짜 점검 보고서를 반환합니다.

    reference_date는 YYYY-MM-DD 문자열 또는 date이며 생략하면 실행 환경의
    오늘을 사용합니다. 기간 도달일부터 검토 대상으로 표시합니다.
    규칙 ID와 업무 종류를 구분하지 않고 전달받은 모든 규칙을 같은 방식으로 계산합니다.
    업무별 규칙 선택과 반복 안내 같은 추가 판단은 호출하는 추출 모듈에서 담당합니다.
    빈 날짜는 건너뛰고 날짜 형식 오류와 미래 날짜는 별도로 보고합니다.
    규칙에 지정한 열이 없으면 경고 후 해당 규칙을 건너뜁니다. 행 위치는 0부터 시작하며
    기본 엑셀 헤더가 1행이면 실제 엑셀 행 번호는 행 위치 + 2입니다.
    """
    # 기준일을 외부에서 지정할 수 있어야 같은 날짜로 테스트와 과거 검사를 재현합니다.
    today = date.today() if reference_date is None else _parse_date(reference_date)
    # 규칙이 요구하는 열 집합 - 실제 엑셀 열 집합 = 없는 열 목록
    missing = {rule["date_column"] for rule in rules} - set(df.columns)
    if missing:
        # 회원 파일에는 주문일 등이 없을 수 있으므로 가능한 규칙만 검사합니다.
        # stacklevel=2는 경고 위치를 이 함수를 호출한 쪽으로 표시합니다.
        warnings.warn(f"날짜 컬럼이 없어 해당 규칙을 건너뜁니다: {', '.join(sorted(missing))}", stacklevel=2)
    rows = []  # 원본 df는 수정하지 않고 결과 행만 별도로 쌓습니다.
    for rule in rules:
        if rule["date_column"] not in df.columns:
            continue
        # enumerate는 (0부터 시작하는 행 위치, 셀 값)을 함께 제공합니다.
        # 규칙별 반복이므로 같은 원본 행에 여러 규칙의 결과가 생길 수 있습니다.
        for position, value in enumerate(df[rule["date_column"]]):
            if pd.isna(value) or (isinstance(value, str) and not value.strip()):
                continue  # 탈퇴일이 없는 회원처럼 기준 날짜가 없으면 결과 행도 생략합니다.
            elapsed = None  # 날짜 변환 실패 시 경과 일수는 빈 값으로 남습니다.
            expiry = ""
            try:
                parsed = _parse_date(value)
                elapsed = (today - parsed).days
                # load_rules() 결과는 period를 사용합니다. 기존 형식 직접 호출도 지원합니다.
                period = rule.get("period", {"value": rule.get("after_days"), "unit": "days"})
                expires_on = _expiry_date(parsed, period)
                expiry = expires_on.isoformat()  # 엑셀에는 YYYY-MM-DD 문자열로 기록합니다.
                # 미래 날짜를 먼저 분리하고, 만료일 당일부터 검토 대상으로 표시합니다.
                # 이 경계 기준은 현재 구현 정책이며 법적 기간 계산을 자동 확정하지 않습니다.
                if elapsed < 0:
                    status = "미래 날짜"
                elif today >= expires_on:
                    status = "검토 대상"
                else:
                    status = "기간 미도래"
                source_date = parsed.isoformat()
            except (ValueError, TypeError, OverflowError):
                # 한 셀의 날짜 변환/계산 오류 때문에 나머지 행 검사가 중단되지 않게 합니다.
                source_date = str(value)
                status = "날짜 형식 오류"
            # 검토 대상의 조치 문구는 규칙에서 가져올 뿐, 실제 파기나 마스킹은 하지 않습니다.
            rows.append({
                "행 위치": position,
                "회원ID": df.iloc[position].get("회원ID", ""),
                "규칙 ID": rule.get("id", ""),
                "규칙": rule["name"],
                "날짜 컬럼": rule["date_column"],
                "기준 날짜": source_date,
                "검사 기준일": today.isoformat(),
                "만료일": expiry,
                "경과 일수": elapsed,
                "상태": status,
                "조치": rule["action"] if status == "검토 대상" else "",
                "근거": rule.get("law", ""),
                "비고": rule.get("note", ""),
            })
    # 결과 건수는 파기 대상 수가 아니라 기록된 모든 점검 행의 수입니다.
    return pd.DataFrame(rows, columns=REPORT_COLUMNS)
