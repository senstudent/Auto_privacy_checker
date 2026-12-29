"""개인정보 탐지, 보유기간 점검, 파기·분리보관 결과를 검증하고 통합 보고서에 필요한 데이터를 집계합니다.

input 데이터 :
    integrated_report.py에서 엑셀 파일과 JSON 파일을 읽어 전달한 데이터를 사용합니다.

    개인정보 탐지 결과 (masked_data/detect_report.xlsx)
        files : 파일별 요약 시트의 데이터입니다.
            원본 파일, 결과 파일, 행 수, 탐지 항목 수, 종류별 탐지 건수 합계를 포함합니다.

        detections : 열별 탐지 결과 시트의 데이터입니다.
            원본 파일, 컬럼, 개인정보 종류, 탐지 건수를 포함합니다.

    보유기간 점검 결과 (review_data/date_report.xlsx)
        dates : 전체 점검 결과 시트의 데이터입니다.
            원본 파일, 엑셀 행, 회원ID, 주문ID, 기록ID, 규칙 ID, 기준 날짜,
            검토 시작일, 기간 만료일, 처리 기준일, 상태 및 관련 근거를 포함합니다.

        application : 규칙 적용 현황 시트의 데이터입니다.
            원본 파일, 규칙 ID, 적용 상태, 전체 행 수, 빈 날짜 수, 점검 건수,
            검토 후보 수 및 확인 필요 수를 포함합니다.

    파기 및 분리보관 처리 결과 (retention_data/retention_report.xlsx)
        decisions : 실행 요약 시트의 데이터입니다.
            원본 파일, 검사 기준일, 전체 행 수, 파기 검토, 분리보관, 유지, 보류 건수를 포함합니다.

        records : 대상 판정 시트의 데이터입니다.
            원본 파일, 원본 엑셀 행, 회원ID, 주문ID, 기록ID, 판정, 판정 사유,
            적용 규칙, 기간 만료일 및 결과 파일 위치를 포함합니다.

    보유기간 점검 규칙 설정 (json/rules_application.json)
        config : 규칙 설정 파일을 읽어 저장한 딕셔너리입니다.
            규칙 버전, 규칙 ID, 점검 대상, 기준 날짜 칼럼, 검토 시작 시점,
            보유기간, 처리기한, 조치 내용 및 관련 법적 근거를 포함합니다.

처리 내용 :
    파일별 원본 행 수, 개인정보 탐지 건수 및 최종 판정 건수의 일치 여부를 검증합니다.

    날짜 점검 결과와 파기·분리보관 결과의 검사 기준일이 동일한지 확인합니다.

    원본 파일명과 마스킹 결과 파일명을 연결하고 원본 엑셀 행, 회원ID, 주문ID,
    기록ID를 기준으로 날짜 점검 결과와 최종 처리 판정을 연결합니다.

    R01~R05 규칙별 점검 결과를 집계하고 동일한 원본 행에 여러 규칙이 적용된 경우
    중복을 제거하여 실제 검토 대상 기록 수를 계산합니다.

    보류 및 날짜 이상 기록을 추출하고 판정 사유에 따른 권장 확인 사항을 지정합니다.

output 데이터 :
    ReportSummary : 통합 점검 결과를 저장한 객체를 반환합니다.

        reference_date : 검사 기준일

        rules_version : 적용한 규칙 설정 파일의 버전

        files : 파일별 전체 행 수, 개인정보 탐지 및 최종 판정 집계 결과

        detections : 원본 파일 및 칼럼별 개인정보 탐지 결과

        by_type : 개인정보 종류별 탐지 건수 합계

        dates : 날짜 규칙별 점검 결과와 최종 처리 판정을 연결한 데이터

        rules : R01~R05 규칙별 점검 통계, 검토 기준 및 관련 법적 근거

        records : 원본 행별 파기 검토, 분리보관, 유지, 보류 판정 결과

        issues : 보류 및 날짜 이상으로 추가 확인이 필요한 기록과 권장 확인 사항

        review_records : 동일한 원본 행의 중복을 제거한 날짜 검토 대상 기록 수

        metrics : 전체 점검 결과를 요약한 주요 통계

        issue_counts : 판정 사유와 권장 확인 사항별 발생 건수

주의사항 :
    이 파일에서는 엑셀 파일을 직접 읽거나 저장하지 않습니다.
    개인정보 탐지는 셀과 개인정보 종류별로, 날짜 점검은 적용 규칙별로,
    최종 처리 판정은 원본 행별로 집계합니다.
    집계 결과는 엑셀 보고서 생성 및 향후 GUI 대시보드에서 공통으로 사용할 수 있습니다.

"""

from dataclasses import dataclass
from pathlib import PureWindowsPath

import pandas as pd

from common.constants import Column, RULE_IDS, RETENTION_RULE_IDS
from common.enums import DATE_ISSUE_STATUSES, DateStatus, RetentionStatus
from common.messages import KNOWN_REASONS, RetentionReason as Reason

ROW_KEY = ["원본 파일", "원본 엑셀 행"]
IDS = [Column.MEMBER_ID, Column.ORDER_ID, Column.RECORD_ID]
DECISIONS = [item.value for item in RetentionStatus]
DATE_FIELDS = ["규칙 ID", "상태", "기간 판단", "기준 날짜", "검토 시작일", "기간 만료일", "처리 기준일"]
RECORD_FIELDS = ["판정", "판정 사유", *ROW_KEY, *IDS, "적용 규칙", "기간 만료일",
                 "주문상태", "보관예외사유", "분쟁 기록 일치 여부", "결과 파일", "결과 엑셀 행"]


@dataclass
class ReportSummary:
    reference_date: str
    files: pd.DataFrame
    detections: pd.DataFrame
    by_type: pd.Series
    dates: pd.DataFrame
    rules: pd.DataFrame
    records: pd.DataFrame
    issues: pd.DataFrame
    review_records: int
    rules_version: str = "버전 미기재"

    @property
    def metrics(self):
        return {
            "원본 파일": len(self.files),
            "원본 행": len(self.records),
            "개인정보 탐지": int(self.by_type.sum()),
            "날짜 규칙 점검": len(self.dates),
            **{name: int(self.files[name].sum()) for name in DECISIONS},
            "검토 후보": int(self.rules["검토 후보"].sum()),
            "날짜 이상": int(self.rules["날짜 이상"].sum()),
            "검토 대상 행": self.review_records,
            "확인 필요": len(self.issues),
        }

    @property
    def issue_counts(self):
        return self.issues.groupby(["판정 사유", "권장 확인 사항"]).size().sort_values(ascending=False)


def filename(path):
    # 보고서를 만든 PC와 읽는 PC의 경로 구분자가 다를 수 있다.
    return PureWindowsPath(str(path)).name


def check_counts(files, detections, records):
    if files["원본 파일"].duplicated().any() or files["결과 파일"].duplicated().any():
        raise ValueError("같은 파일명이 여러 번 나와 원본을 구분할 수 없습니다.")
    if records.duplicated(ROW_KEY).any() or not records["판정"].isin(DECISIONS).all():
        raise ValueError("대상 판정에 중복 행이나 알 수 없는 판정이 있습니다.")
    names = set(files["원본 파일"])
    if not set(records["원본 파일"]).union(detections["원본 파일"]).issubset(names):
        raise ValueError("탐지 보고서와 판정 보고서의 원본 목록이 다릅니다.")
    if not detections["탐지 건수"].ge(0).all():
        raise ValueError("탐지 건수는 음수일 수 없습니다.")
    for _, item in files.iterrows():
        name = item["원본 파일"]
        rows = records.loc[records["원본 파일"] == name]
        if set(rows["원본 엑셀 행"]) != set(range(2, item["행 수"] + 2)):
            raise ValueError(f"{name}의 원본 행 수 또는 행 번호가 다릅니다.")
        if (rows["판정"].value_counts().reindex(DECISIONS, fill_value=0) != item[DECISIONS]).any():
            raise ValueError(f"{name}의 실행 요약과 대상 판정이 다릅니다.")
        hits = detections.loc[detections["원본 파일"] == name, "탐지 건수"]
        if hits.sum() != item["탐지 건수"]:
            raise ValueError(f"{name}의 열별 탐지 합계가 다릅니다.")


def connect_dates(files, records, dates, application):
    originals = dict(zip(files["결과 파일"], files["원본 파일"]))
    dates = dates.rename(columns={"엑셀 행": "원본 엑셀 행"})
    for frame in (dates, application):
        frame["원본 파일"] = frame["원본 파일"].map(originals)
        if frame["원본 파일"].isna().any():
            raise ValueError("날짜 보고서의 입력 파일을 마스킹 결과와 연결할 수 없습니다.")

    # 날짜가 비어 점검에서 빠지는 행이 있어 전체 행 수는 규칙 적용 현황에서 비교한다.
    expected = files.set_index("원본 파일")["행 수"]
    if set(application["원본 파일"]) != set(expected.index) or not (
        application["원본 파일"].map(expected) == application["전체 행 수"]
    ).all():
        raise ValueError("날짜 점검 파일 목록 또는 전체 행 수가 다릅니다.")
    keys = ["원본 파일", "규칙 ID"]
    counts = dates.groupby(keys).size()
    applied = application.set_index(keys)
    if not applied.index.is_unique or not counts.index.isin(applied.index).all() or not (
        counts.reindex(applied.index, fill_value=0) == applied["점검 건수"]
    ).all():
        raise ValueError("규칙 적용 현황과 날짜 상세 건수가 다릅니다.")
    if dates.duplicated([*ROW_KEY, "규칙 ID"]).any():
        raise ValueError("같은 원본 행에 동일한 날짜 규칙이 중복 적용됐습니다.")
    if not dates["상태"].isin([s.value for s in DateStatus]).all():
        raise ValueError("날짜 점검에 알 수 없는 상태가 있습니다.")

    # 회원ID만으로 연결하면 같은 회원의 다른 주문까지 섞인다.
    joined = dates.merge(records[[*ROW_KEY, *IDS, "판정"]], on=[*ROW_KEY, *IDS],
                         how="left", validate="many_to_one")
    if joined["판정"].isna().any():
        raise ValueError("날짜와 판정 보고서의 원본 행 또는 ID가 다릅니다. 같은 원본으로 다시 점검하세요.")
    return joined


def period(value):
    unit = {"days": "일", "months": "개월", "years": "년"}[value["unit"]]
    return f'{value["value"]}{unit}'


def summarize_rules(config, dates, application):
    rows = []
    for rule in config["rules"]:
        key = rule["id"]
        if key not in RETENTION_RULE_IDS:
            continue
        subset = dates.loc[dates["규칙 ID"] == key]
        if not (subset["근거"].eq(rule["law"]) & subset["날짜 컬럼"].eq(rule["base_column"])).all():
            raise ValueError(f"{key}의 날짜 열 또는 근거가 현재 규칙 파일과 다릅니다.")
        status = subset["상태"]
        applied = application.loc[(application["규칙 ID"] == key) & (application["적용 상태"] == "적용")]
        if applied.empty:
            raise ValueError(f"{key} 적용 내역이 없습니다. 날짜 열과 규칙 파일을 확인하세요.")
        start = period(rule["period"])
        offset = rule.get("offset_days", 0)
        if offset:
            direction = "전" if offset < 0 else "후"
            start = f"{start} 기준 {abs(offset)}일 {direction}"
        elif rule["period"]["value"] == 0:
            start = "당일"
        rows.append({
            "규칙 ID": key, "대상": rule["target"], "날짜 열": rule["base_column"],
            "점검": len(status), "검토 후보": status.eq(DateStatus.REVIEW.value).sum(),
            "미도래": status.eq(DateStatus.NOT_DUE.value).sum(),
            "날짜 이상": status.isin(DATE_ISSUE_STATUSES).sum(),
            "빈 날짜": pd.to_numeric(applied["빈 날짜 수"]).sum(),
            "검토 시작": start, "기준 기간": period(rule["deadline_period"]),
            "조치": rule["action"], "근거": rule["law"], "비고": rule["note"],
        })
    if sorted(row["규칙 ID"] for row in rows) != sorted(RETENTION_RULE_IDS):
        raise ValueError("R01~R05 설정이 누락되거나 중복됐습니다.")
    return pd.DataFrame(rows)


def follow_up(reason):
    if reason == Reason.MISSING_DATE:
        return "날짜 누락", "결제 여부와 기준 날짜 입력 내역 확인"
    if reason == Reason.DATE_ERROR:
        return "날짜 이상", "기준일과 원본 날짜 형식 확인"
    if reason == Reason.PARTIAL_PERIODS_EXPIRED:
        return "기간 확인", "남은 보유기간의 만료일 확인"
    if reason == Reason.OPEN_DISPUTE:
        return "분쟁 진행", "분쟁 종료 여부와 처리일 확인"
    if reason in KNOWN_REASONS or reason == Reason.OTHER_EXCEPTION:
        return "보관 예외", "보관 근거 및 예외 종료 조건 확인"
    if "분쟁" in reason:
        return "분쟁 확인", "주문과 분쟁 기록의 연결 및 진행 상태 확인"
    return "기록 확인", "원본 식별자와 판정 사유 확인"


def collect_issues(records, dates):
    errors = dates.loc[dates["상태"].isin(DATE_ISSUE_STATUSES)]
    problems = errors.groupby(ROW_KEY)["상태"].agg(lambda s: ", ".join(s.unique()))
    rows = records.join(problems.rename("날짜 이상"), on=ROW_KEY)
    rows = rows.loc[rows["판정"].eq(RetentionStatus.HOLD.value) | rows["날짜 이상"].notna()].copy()
    actions = [follow_up(reason) for reason in rows["판정 사유"]]
    rows["구분"] = [category for category, _ in actions]
    rows["권장 확인 사항"] = [action for _, action in actions]
    rows["날짜 이상"] = rows["날짜 이상"].fillna("")
    return rows[["구분", "판정 사유", "권장 확인 사항", "적용 규칙", "날짜 이상", *ROW_KEY, *IDS, "판정"]].sort_values(
        ["구분", *ROW_KEY]
    )


def build_summary(files, detections, decisions, records, dates, application, config):
    """입력 표를 변경하지 않고 집계한다. 파일별 요약의 결과 파일명으로 원본과 사본을 연결한다."""
    files, detections, decisions, records, dates, application = [
        frame.copy() for frame in (files, detections, decisions, records, dates, application)
    ]
    for frame in (files, detections, decisions, records, dates, application):
        frame["원본 파일"] = frame["원본 파일"].map(filename)
    # 날짜 보고서에 다른 모듈의 규칙이 함께 들어와도 보유기간 점검만 집계한다.
    dates = dates.loc[dates["규칙 ID"].isin(RETENTION_RULE_IDS)].copy()
    application = application.loc[application["규칙 ID"].isin(RETENTION_RULE_IDS)].copy()
    files["결과 파일"] = files["결과 파일"].map(filename)
    files = files.rename(columns={"종류별 탐지 건수 합계": "탐지 건수"})
    if set(files["원본 파일"]) != set(decisions["원본 파일"]) or len(files) != len(RULE_IDS):
        raise ValueError("원본 네 파일의 마스킹 결과와 판정 결과를 함께 준비하세요.")
    days = set().union(*(set(df["검사 기준일"]) for df in (decisions, records, dates)))
    if len(days) != 1 or not all(days):
        raise ValueError("검사 기준일이 다르거나 비어 있습니다. 날짜 점검과 파기 판정을 같은 날짜로 실행하세요.")
    day = days.pop()
    try:
        day = pd.Timestamp(day).date().isoformat()
    except (ValueError, TypeError) as exc:
        raise ValueError("검사 기준일의 날짜 형식을 확인하세요.") from exc
    files = files.merge(decisions, on="원본 파일", validate="one_to_one")
    if not files["행 수"].eq(files["전체"]).all():
        raise ValueError("마스킹과 판정 보고서의 행 수가 다릅니다.")
    check_counts(files, detections, records)
    dates = connect_dates(files, records, dates, application)
    rules = summarize_rules(config, dates, application)
    candidates = dates.loc[dates["상태"] == DateStatus.REVIEW.value]
    by_type = detections.groupby("개인정보 종류")["탐지 건수"].sum().sort_values(ascending=False)
    issues = collect_issues(records, dates)
    return ReportSummary(
        reference_date=day, rules_version=config.get("version") or "버전 미기재",
        files=files[["원본 파일", "행 수", "탐지 건수", *DECISIONS, "결과 파일"]],
        detections=detections, by_type=by_type, rules=rules, issues=issues,
        dates=dates[[*DATE_FIELDS, "판정", *ROW_KEY, *IDS]],
        records=records[RECORD_FIELDS], review_records=len(candidates.drop_duplicates(ROW_KEY)),
    )
