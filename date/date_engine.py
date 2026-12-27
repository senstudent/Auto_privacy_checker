"""규칙의 날짜를 계산하고 점검합니다. 업무별 대상 선택과 파일 저장은 담당하지 않습니다."""

import calendar
from copy import deepcopy
from datetime import date, datetime, timedelta
import json
from pathlib import Path
import warnings

import pandas as pd

from common.config import DEFAULT_RULES
from common.constants import Column
from common.enums import DATE_ISSUE_STATUSES, DateStatus, ReviewStage


REPORT_COLUMNS = [
    "행 위치", "엑셀 행", Column.MEMBER_ID, Column.ORDER_ID, Column.RECORD_ID, Column.EVENT_ID,
    Column.RULE_ID, "규칙", "날짜 컬럼", "기준 날짜", "검사 기준일", "주기",
    "기간 계산 기준", "기산일", "기간 만료일", "기간 충족일", "기간 충족 여부",
    "검토 시작일", "처리 기준일", "재점검일", "기준일까지 남은 일수",
    "경과 일수", Column.STATUS, "검토 단계", "재점검 대상", "조치", "근거", "비고",
]


def validate_period(period: dict, label: str) -> None:
    if (not isinstance(period, dict) or type(period.get("value")) is not int
            or period["value"] < 0 or period.get("unit") not in {"days", "months", "years"}):
        raise ValueError(f"{label}: 0 이상의 정수 value와 days/months/years unit이 필요합니다.")


def validate_schedule(schedule: dict, label: str) -> None:
    validate_period(schedule.get("period"), f"{label}.period")
    if type(schedule.get("offset_days", 0)) is not int:
        raise ValueError(f"{label}.offset_days는 정수여야 합니다.")
    if type(schedule.get("repeat", False)) is not bool:
        raise ValueError(f"{label}.repeat는 true 또는 false여야 합니다.")
    if schedule.get("repeat") and schedule["period"]["value"] == 0:
        raise ValueError(f"{label}: 반복 기간은 0보다 커야 합니다.")


def validate_date_calculation(rule: dict, label: str) -> None:
    setting = rule["date_calculation"]
    if not isinstance(setting, dict) or setting.get("method") not in {"calendar", "civil_period"}:
        raise ValueError(f"{label}.date_calculation.method는 calendar 또는 civil_period여야 합니다.")
    if setting["method"] == "calendar":
        if set(setting) != {"method"}:
            raise ValueError(f"{label}: calendar 계산에 기간 만료 설정을 섞을 수 없습니다.")
        return
    if type(setting.get("include_start_day")) is not bool:
        raise ValueError(f"{label}: 초일 산입 여부 include_start_day를 명시해야 합니다.")
    # 공휴일 달력 없이 휴일을 추정하지 않습니다. 지원 범위를 설정에 드러냅니다.
    if setting.get("holiday_adjustment") != "none":
        raise ValueError(f"{label}: 현재 holiday_adjustment는 none만 지원합니다.")
    if rule["deadline_offset_days"] != 0:
        raise ValueError(f"{label}: 기간 만료일에 deadline_offset_days를 적용할 수 없습니다.")
    periods = [rule["period"], rule["deadline_period"]]
    if "follow_up" in rule:
        periods.append(rule["follow_up"]["period"])
    if any(period["value"] == 0 for period in periods):
        raise ValueError(f"{label}: 기간 만료 계산에는 0보다 큰 기간이 필요합니다.")


def normalize_rule(source: dict) -> dict:
    """운영 설정과 기존 after_days 형식을 공통 구조로 맞춥니다."""
    if not isinstance(source, dict):
        raise ValueError("각 규칙은 JSON 객체여야 합니다.")
    rule = deepcopy(source)
    if any(key in rule for key in ("id", "target", "base_column")):
        for key in ("id", "target", "base_column"):
            if not isinstance(rule.get(key), str) or not rule[key].strip():
                raise ValueError(f"규칙의 {key}에는 비어 있지 않은 문자열이 필요합니다.")
        rule["name"] = rule["target"]
        rule["date_column"] = rule["base_column"]
    elif "period" not in rule:
        rule["period"] = {"value": rule.get("after_days"), "unit": "days"}
    for key in ("name", "date_column", "action"):
        if not isinstance(rule.get(key), str) or not rule[key].strip():
            raise ValueError(f"규칙의 {key}에는 비어 있지 않은 문자열이 필요합니다.")
    validate_period(rule.get("period"), "period")
    rule.setdefault("offset_days", 0)
    rule.setdefault("deadline_period", deepcopy(rule["period"]))
    rule.setdefault("deadline_offset_days", 0)
    rule.setdefault("repeat", False)
    label = rule.get("id", rule["name"])
    validate_schedule(rule, label)
    validate_period(rule["deadline_period"], f"{label}.deadline_period")
    if type(rule["deadline_offset_days"]) is not int:
        raise ValueError(f"{label}.deadline_offset_days는 정수여야 합니다.")
    if "follow_up" in rule:
        if not isinstance(rule["follow_up"], dict):
            raise ValueError(f"{label}.follow_up은 객체여야 합니다.")
        validate_schedule(rule["follow_up"], f"{label}.follow_up")
        if rule["follow_up"].get("repeat") and not rule["repeat"]:
            raise ValueError(f"{label}: 재점검만 별도로 반복하는 설정은 지원하지 않습니다.")
    for key in ("law", "note"):
        if key in rule and not isinstance(rule[key], str):
            raise ValueError(f"{label}.{key}는 문자열이어야 합니다.")
    rule.setdefault("date_calculation", {"method": "calendar"})
    validate_date_calculation(rule, label)
    return rule


def load_rules(path: str | Path = DEFAULT_RULES) -> list[dict]:
    """규칙 파일 전체를 검증합니다. 사용할 업무 규칙은 실행 모듈에서 선택합니다."""
    with Path(path).open(encoding="utf-8-sig") as file:
        config = json.load(file)
    if not isinstance(config, dict) or not isinstance(config.get("rules"), list):
        raise ValueError("규칙 파일에는 rules 배열이 필요합니다.")
    rules = [normalize_rule(source) for source in config["rules"]]
    ids = [rule["id"] for rule in rules if rule.get("id")]
    if len(ids) != len(set(ids)):
        raise ValueError("중복된 규칙 ID가 있습니다.")
    return rules


def parse_date(value) -> date:
    """엑셀 날짜 또는 ISO 날짜·시간 문자열을 달력 날짜로 변환합니다."""
    if pd.isna(value):
        raise ValueError("빈 날짜입니다.")
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, str):
        return datetime.fromisoformat(value.strip()).date()
    raise ValueError("날짜 객체 또는 YYYY-MM-DD 문자열이 필요합니다.")


def add_period(start: date, period: dict, multiplier: int = 1) -> date:
    """기념일 등 일반 날짜 덧셈입니다. 법정 기간의 만료일 계산은 아닙니다."""
    value = period["value"] * multiplier
    if period["unit"] == "days":
        return start + timedelta(days=value)
    months = value * 12 if period["unit"] == "years" else value
    year, month = divmod(start.year * 12 + start.month - 1 + months, 12)
    month += 1
    return date(year, month, min(start.day, calendar.monthrange(year, month)[1]))


def calculate_period_end(base: date, period: dict, *, include_start_day: bool = False,
                         multiplier: int = 1) -> date:
    """초일 산입과 역법에 따른 기간의 마지막 날을 계산합니다.

    민법 제157·159·160조에 따른 날짜 계산 부분입니다. 만료는 반환한 날의
    종료 시점이며, 제161조의 토요일·공휴일 연장은 이 함수에 포함하지 않습니다.
    오전 0시부터 시작하는 기간 등은 호출부가 include_start_day=True로 지정합니다.
    """
    validate_period(period, "period")
    if period["value"] == 0 or type(multiplier) is not int or multiplier < 1:
        raise ValueError("기간과 배수는 1 이상의 정수여야 합니다.")
    if type(include_start_day) is not bool:
        raise ValueError("include_start_day는 bool이어야 합니다.")
    start = base if include_start_day else base + timedelta(days=1)
    amount = period["value"] * multiplier
    if period["unit"] == "days":
        return start + timedelta(days=amount - 1)
    months = amount * 12 if period["unit"] == "years" else amount
    year, month = divmod(start.year * 12 + start.month - 1 + months, 12)
    month += 1
    last_day = calendar.monthrange(year, month)[1]
    # 기산일의 해당일이 없으면 그 달 말일. 있으면 해당일의 전날에 만료합니다.
    if start.day > last_day:
        return date(year, month, last_day)
    return date(year, month, start.day) - timedelta(days=1)


def schedule_anchor(base: date, period: dict, setting: dict, cycle: int) -> date:
    """설정에 따라 기념일 또는 기간 만료일을 선택합니다."""
    if setting["method"] == "civil_period":
        return calculate_period_end(base, period, include_start_day=setting["include_start_day"],
                                    multiplier=cycle)
    return add_period(base, period, cycle)


def calculate_rule_dates(base: date, rule: dict, cycle: int = 1) -> dict:
    """지정 주기의 검토 시작일·처리 기준일·재점검일을 계산합니다.

    반복 날짜는 직전 발송일이 아닌 최초 기준일에 기간 × 주기를 더합니다.
    어떤 주기를 검사할지, 이미 안내했는지는 호출하는 업무 모듈이 결정합니다.
    rule은 load_rules 또는 normalize_rule로 검증한 규칙입니다.
    """
    if type(cycle) is not int or cycle < 1:
        raise ValueError("주기는 1 이상의 정수여야 합니다.")
    if not rule["repeat"] and cycle != 1:
        raise ValueError("반복하지 않는 규칙은 1주기만 계산할 수 있습니다.")
    setting = rule["date_calculation"]
    review = schedule_anchor(base, rule["period"], setting, cycle) + timedelta(days=rule["offset_days"])
    deadline = schedule_anchor(base, rule["deadline_period"], setting, cycle) + timedelta(days=rule["deadline_offset_days"])
    start = period_end = qualified = None
    if setting["method"] == "civil_period":
        start = base if setting["include_start_day"] else base + timedelta(days=1)
        period_end = deadline
        qualified = period_end + timedelta(days=1)
    follow_up = None
    if "follow_up" in rule:
        follow_setting = rule["follow_up"]
        follow_cycle = cycle if follow_setting.get("repeat") else 1
        follow_up = schedule_anchor(base, follow_setting["period"], setting, follow_cycle)
        follow_up += timedelta(days=follow_setting.get("offset_days", 0))
    if deadline < review:
        raise ValueError("처리 기준일이 검토 시작일보다 빠릅니다.")
    if follow_up is not None and not review <= follow_up <= deadline:
        raise ValueError("재점검일은 검토 시작일과 처리 기준일 사이여야 합니다.")
    return {
        "검토 시작일": review, "처리 기준일": deadline, "재점검일": follow_up,
        "기산일": start, "기간 만료일": period_end, "기간 충족일": qualified,
    }


def review_stage(reference: date, dates: dict) -> str:
    if reference < dates["검토 시작일"]:
        return ReviewStage.NOT_STARTED.value
    if reference < dates["처리 기준일"]:
        return ReviewStage.BEFORE.value
    if reference == dates["처리 기준일"]:
        return ReviewStage.DUE.value
    return ReviewStage.OVERDUE.value


def check_dates(df: pd.DataFrame, rules: list[dict], reference_date: str | date | None = None,
                *, cycle: int | None = None) -> pd.DataFrame:
    """날짜 조건만 점검합니다. 완료 이력·동의 여부·보관 예외는 판단하지 않습니다.

    빈 날짜는 건너뛰고 형식 오류와 미래 날짜는 별도 상태로 남깁니다.
    반복 규칙은 호출부가 cycle을 명시해야 하며, 지나간 여러 주기를 자동으로 합치지 않습니다.
    재점검 대상 역시 날짜 조건이며 실제 미완료·실패 여부는 업무 모듈에서 확인해야 합니다.
    """
    reference = date.today() if reference_date is None else parse_date(reference_date)
    rules = [normalize_rule(rule) for rule in rules]
    if any(rule["repeat"] for rule in rules) and cycle is None:
        raise ValueError("반복 규칙은 검사할 cycle을 명시해야 합니다. 완료 이력은 별도로 확인하세요.")
    if cycle is not None and (type(cycle) is not int or cycle < 1):
        raise ValueError("주기는 1 이상의 정수여야 합니다.")
    missing = {rule["date_column"] for rule in rules} - set(df.columns)
    if missing:
        warnings.warn(f"날짜 컬럼이 없어 해당 규칙을 건너뜁니다: {', '.join(sorted(missing))}", stacklevel=2)
    rows = []
    for rule in rules:
        column = rule["date_column"]
        if column not in df.columns:
            continue
        rule_cycle = cycle if rule["repeat"] else 1
        for position, value in enumerate(df[column]):
            if pd.isna(value) or (isinstance(value, str) and not value.strip()):
                continue
            source = df.iloc[position]
            row = dict.fromkeys(REPORT_COLUMNS, "")
            row.update({
                "행 위치": position, "엑셀 행": position + 2,
                Column.RULE_ID: rule.get("id", ""), "규칙": rule["name"], "날짜 컬럼": column,
                "기준 날짜": str(value), "검사 기준일": reference.isoformat(), "주기": rule_cycle,
                "재점검 대상": "N", "근거": rule.get("law", ""), "비고": rule.get("note", ""),
            })
            setting = rule["date_calculation"]
            row["기간 계산 기준"] = "기념일·일반 날짜 덧셈"
            if setting["method"] == "civil_period":
                start_policy = "초일 산입" if setting["include_start_day"] else "초일 불산입"
                row["기간 계산 기준"] = f"{start_policy} / 만료일 종료 후 충족 / 휴일 연장 미적용"
            for key in (Column.MEMBER_ID, Column.ORDER_ID, Column.RECORD_ID, Column.EVENT_ID):
                row[key] = source.get(key, "")
            try:
                base = parse_date(value)
            except (ValueError, TypeError, OverflowError):
                row[Column.STATUS] = DateStatus.INVALID.value
                rows.append(row)
                continue
            row["기준 날짜"] = base.isoformat()
            row["경과 일수"] = (reference - base).days
            if base > reference:
                row[Column.STATUS] = DateStatus.FUTURE.value
                rows.append(row)
                continue
            try:
                dates = calculate_rule_dates(base, rule, rule_cycle)
            except (ValueError, TypeError, OverflowError) as error:
                row[Column.STATUS] = DateStatus.CALCULATION_ERROR.value
                row["비고"] = f"{row['비고']} / 계산 오류: {error}"
                rows.append(row)
                continue
            for key, value in dates.items():
                row[key] = value.isoformat() if value is not None else ""
            if dates["기간 충족일"] is not None:
                row["기간 충족 여부"] = "Y" if reference >= dates["기간 충족일"] else "N"
            row["기준일까지 남은 일수"] = (dates["처리 기준일"] - reference).days
            row["검토 단계"] = review_stage(reference, dates)
            if reference >= dates["검토 시작일"]:
                row[Column.STATUS] = DateStatus.REVIEW.value
                row["조치"] = rule["action"]
                if dates["재점검일"] is not None and reference >= dates["재점검일"]:
                    row["재점검 대상"] = "Y"
            else:
                row[Column.STATUS] = DateStatus.NOT_DUE.value
            rows.append(row)
    return pd.DataFrame(rows, columns=REPORT_COLUMNS)
