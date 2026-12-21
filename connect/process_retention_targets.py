"""보유기간 대상 원본 기록을 선택해 별도의 마스킹 결과로 저장합니다.

실행: python mask_retention_targets.py --date 2026-12-16
기존 date_report.xlsx는 읽거나 변경하지 않습니다. 실제 삭제 없이 결과 파일만 만듭니다.


input 파일 :
    개인정보 원본 엑셀
        test_data/fake_members.xlsx : 회원ID, 이름, 이메일, 전화번호, 주소, 주민등록번호
    
    주문 정보 원본 엑셀
        test_data/fake_orders.xlsx : 회원ID, 주문ID, 주문일, 배송완료일, 취소일, 반품일
    
    불만 분쟁 원본 엑셀
        test_data/fake_disputes.xlsx : 회원ID, 주문ID, 기록ID, 접수일, 불만분쟁유형, 불만분쟁내용, 처리결과, 처리상태
    
    광고 기록 원본 엑셀
        test_data/fake_ads.xlsx : 회원ID, 광고명, 광고유형, 게시시작일, 게시종료일, 광고내용

output 파일 :
    보유기간 대상 마스킹 결과 엑셀
        retention_masked_data/retention_masked_members.xlsx : 회원ID, 이름, 이메일, 전화번호, 주소, 주민등록번호
    
        retention_masked_data/retention_masked_orders.xlsx : 회원ID, 주문ID, 주문일, 배송완료일, 취소일, 반품일
    
        retention_masked_data/retention_masked_disputes.xlsx : 회원ID, 주문ID, 기록ID, 접수일, 불만분쟁유형, 불만분쟁내용, 처리결과, 처리상태
    
        retention_masked_data/retention_masked_ads.xlsx : 회원ID, 광고명, 광고유형, 게시시작일, 게시종료일, 광고내용
        
        retention_masked_data/target_masking_report.xlsx : 실행 요약, 대상 판정, 개인정보 탐지 시트 포함
            실행 요약 시트 : 각 입력 파일의 행 수와 마스킹 대상 행 수, 개인정보 탐지 건수 합계를 보여 줍니다.
            
            대상 판정 시트 : 각 입력 파일의 행별 판정 결과를 보여 줍니다. 마스킹 대상, 보류, 대상 아님으로 구분합니다.
            
            개인정보 탐지 시트 : 각 입력 파일의 행별 개인정보 탐지 건수를 보여 줍니다. 마스킹 대상이 아니더라도 탐지 건수가 있을 수 있습니다.

"""

import argparse
from datetime import date
from pathlib import Path

import pandas as pd

from date.date_check import RETENTION_RULE_IDS, format_workbook, select_retention_rules
from date.date_engine import DATE_ISSUE_STATUSES, DEFAULT_RULES, check_dates, load_rules, parse_date
from masking.pii_engine import mask_personal_data


DEFAULT_INPUTS = [
    Path("test_data/fake_members.xlsx"), Path("test_data/fake_orders.xlsx"),
    Path("test_data/fake_disputes.xlsx"), Path("test_data/fake_ads.xlsx"),
]
DEFAULT_OUTPUT = Path("retention_masked_data")
AUDIT_COLUMNS = [
    "원본 파일", "행 위치", "원본 엑셀 행", "회원ID", "주문ID", "기록ID",
    "검사 기준일", "판정", "기간 조건 충족 규칙", "판정 사유", "보관 예외 확인",
    "결과 파일", "결과 엑셀 행", "마스킹 결과",
]


def target_filename(path: Path) -> str:
    stem = path.stem.removeprefix("fake_")
    return f"retention_masked_{stem}.xlsx"


def validate_paths(paths: list[Path], output_dir: Path, rules_path: Path) -> None:
    if not paths:
        raise ValueError("입력 파일을 하나 이상 지정해 주세요.")
    inputs = [path.resolve() for path in paths]
    outputs = [output_dir / target_filename(path) for path in paths]
    outputs.append(output_dir / "target_masking_report.xlsx")
    destinations = [path.resolve() for path in outputs]
    if len(set(inputs)) != len(inputs):
        raise ValueError("같은 입력 파일을 두 번 지정할 수 없습니다.")
    if len(set(destinations)) != len(destinations):
        raise ValueError("결과 이름이 겹칩니다. 입력 파일 이름을 다르게 지정해 주세요.")
    if set(destinations) & {*inputs, rules_path.resolve()}:
        raise ValueError("원본 또는 규칙 파일과 결과 경로가 겹칩니다.")
    for path in paths:
        if path.suffix.lower() != ".xlsx":
            raise ValueError(f"xlsx 파일만 지원합니다: {path}")
        if not path.is_file():
            raise FileNotFoundError(f"입력 파일을 찾을 수 없습니다: {path}")


def meets_retention_condition(row: pd.Series) -> bool:
    """R01은 검토 시작일부터, 나머지는 기간이 끝난 다음 날부터 선택합니다."""
    if row["상태"] != "검토 대상":
        return False
    if row["규칙 ID"] == "R01":
        return True
    return row["기간 충족 여부"] == "Y"


def decide_record(source_row: pd.Series, findings: pd.DataFrame,
                  expected_rule_ids: set[str]) -> tuple[str, str, str]:
    """같은 원본 행의 모든 보존 조건을 확인합니다. 회원 단위로 범위를 넓히지 않습니다."""
    eligible = findings.loc[findings.apply(meets_retention_condition, axis=1)] if not findings.empty else findings
    rule_ids = ", ".join(eligible["규칙 ID"].tolist())
    if findings["상태"].isin(DATE_ISSUE_STATUSES).any():
        return "보류", rule_ids, "기준 날짜 또는 날짜 계산 확인 필요"
    if findings.empty:
        if expected_rule_ids == {"R01"}:
            return "대상 아님", rule_ids, "탈퇴일이 없는 회원"
        if expected_rule_ids == {"R04"} and source_row.get("처리상태", "") in {"처리중", "접수", "진행중"}:
            return "대상 아님", rule_ids, "처리 중인 분쟁: 처리일 기준 기간 미산정"
        if expected_rule_ids == {"R05"} and "게시종료일" in source_row and not str(source_row["게시종료일"]).strip():
            return "대상 아님", rule_ids, "게시종료일과 광고일이 없는 광고: 기간 미산정"
        return "보류", rule_ids, "기준 날짜 없음: 미발생 기록인지 누락인지 확인 필요"
    if eligible.empty:
        return "대상 아님", rule_ids, "사전 검토 중이거나 기간 조건 미충족"
    if len(findings) < len(expected_rule_ids):
        return "보류", rule_ids, "같은 기록의 다른 규칙에 기준 날짜가 없음"
    if len(eligible) != len(findings):
        return "보류", rule_ids, "같은 기록에 아직 충족하지 않은 보존 조건이 있음"
    if str(source_row.get("보관예외사유", "")).strip():
        return "보류", rule_ids, "보관예외사유가 기재된 기록"
    if str(source_row.get("분쟁진행여부", "")).strip().upper() == "Y":
        return "보류", rule_ids, "진행 중인 분쟁이 표시된 기록"
    if "R04" in findings["규칙 ID"].values:
        if str(source_row.get("처리상태", "")).strip() in {"처리중", "접수", "진행중"}:
            return "보류", rule_ids, "분쟁 처리상태와 처리일 확인 필요"
    return "마스킹 대상", rule_ids, "날짜 조건 충족: 프로젝트 마스킹 결과 생성"


def select_source_records(source: pd.DataFrame, rules: list[dict], reference: date,
                          source_name: str) -> tuple[pd.DataFrame, pd.DataFrame]:
    applicable = [rule for rule in rules if rule["date_column"] in source.columns]
    expected_rule_ids = {rule["id"] for rule in applicable}
    report = check_dates(source, applicable, reference)
    groups = {int(position): group for position, group in report.groupby("행 위치")}
    audit_rows = []
    selected = []
    for position in range(len(source)):
        row = source.iloc[position]
        findings = groups.get(position, report.iloc[:0])
        if applicable:
            decision, rule_ids, reason = decide_record(row, findings, expected_rule_ids)
        else:
            decision, rule_ids, reason = "보류", "", "적용할 날짜 열이 없음"
        if decision == "마스킹 대상":
            selected.append(position)
        audit_rows.append({
            "원본 파일": source_name, "행 위치": position, "원본 엑셀 행": position + 2,
            "회원ID": row.get("회원ID", ""), "주문ID": row.get("주문ID", ""), "기록ID": row.get("기록ID", ""),
            "검사 기준일": reference.isoformat(), "판정": decision,
            "기간 조건 충족 규칙": rule_ids, "판정 사유": reason,
            "보관 예외 확인": "별도 확인 필요 (프로젝트 시연)",
            "결과 파일": "", "결과 엑셀 행": pd.NA, "마스킹 결과": "",
        })
    audit = pd.DataFrame(audit_rows, columns=AUDIT_COLUMNS)
    # 행 번호는 빈 값을 허용하는 정수형으로 지정해 pandas의 문자열 추론에 의존하지 않습니다.
    audit["결과 엑셀 행"] = pd.Series(pd.NA, index=audit.index, dtype="Int64")
    return source.iloc[selected].copy().reset_index(drop=True), audit


def run_target_masking(input_paths: list[str | Path], output_dir: str | Path = DEFAULT_OUTPUT,
                       rules_path: str | Path = DEFAULT_RULES, reference_date=None) -> pd.DataFrame:
    """원본 선택 → 마스킹 → 별도 저장을 연결합니다. 검토 보고서 생성과는 독립 실행입니다."""
    paths = [Path(path) for path in input_paths]
    output_dir = Path(output_dir)
    validate_paths(paths, output_dir, Path(rules_path))
    reference = date.today() if reference_date is None else parse_date(reference_date)
    rules = [rule for rule in select_retention_rules(load_rules(rules_path)) if rule.get("id") in RETENTION_RULE_IDS]
    if not rules or any(rule["repeat"] for rule in rules):
        raise ValueError("반복하지 않는 R01~R05 규칙이 필요합니다.")
    for rule in rules:
        if rule["id"] != "R01" and rule["date_calculation"]["method"] != "civil_period":
            raise ValueError(f"{rule['id']}: 기간 충족일을 판단하려면 civil_period 설정이 필요합니다.")
    results, audits, detections, summaries = [], [], [], []
    for path in paths:
        source = pd.read_excel(path, dtype=str, keep_default_na=False)
        targets, audit = select_source_records(source, rules, reference, str(path))
        masked, detected = mask_personal_data(targets)
        destination = output_dir / target_filename(path)
        changed = masked.ne(targets).any(axis=1).tolist()
        indices = audit.index[audit["판정"].eq("마스킹 대상")]
        for output_position, audit_index in enumerate(indices):
            audit.at[audit_index, "결과 파일"] = str(destination)
            audit.at[audit_index, "결과 엑셀 행"] = output_position + 2
            audit.at[audit_index, "마스킹 결과"] = "개인정보 마스킹" if changed[output_position] else "탐지된 개인정보 없음"
        detected.insert(0, "원본 파일", str(path))
        audits.append(audit)
        detections.append(detected)
        results.append((masked, destination))
        summaries.append({
            "원본 파일": str(path), "결과 파일": str(destination), "검사 기준일": reference.isoformat(),
            "전체 행 수": len(source), "마스킹 대상 행 수": len(targets),
            "보류 행 수": int(audit["판정"].eq("보류").sum()),
            "대상 아닌 행 수": int(audit["판정"].eq("대상 아님").sum()),
            "개인정보 변경 행 수": sum(changed), "종류별 탐지 건수 합계": int(detected["탐지 건수"].sum()),
        })
    # 입력을 모두 읽고 판정한 다음 저장합니다. 대상이 없어도 열 제목은 남깁니다.
    output_dir.mkdir(parents=True, exist_ok=True)
    for masked, destination in results:
        masked.to_excel(destination, sheet_name="대상 마스킹 결과", index=False)
    summary = pd.DataFrame(summaries)
    with pd.ExcelWriter(output_dir / "target_masking_report.xlsx", engine="openpyxl") as writer:
        summary.to_excel(writer, sheet_name="실행 요약", index=False)
        pd.concat(audits, ignore_index=True).to_excel(writer, sheet_name="대상 판정", index=False)
        pd.concat(detections, ignore_index=True).to_excel(writer, sheet_name="개인정보 탐지", index=False)
        format_workbook(writer)
    return summary


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", type=Path, nargs="+", default=DEFAULT_INPUTS, help="마스킹 전 원본 엑셀")
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT, help="결과 폴더")
    parser.add_argument("--rules", type=Path, default=DEFAULT_RULES)
    parser.add_argument("--date", type=date.fromisoformat, help="검사 기준일 YYYY-MM-DD, 생략하면 오늘")
    args = parser.parse_args()
    try:
        summary = run_target_masking(args.input, args.output, args.rules, args.date)
    except (ValueError, OSError) as error:
        parser.error(str(error))
    print(summary.to_string(index=False))
    print(f"대상 판정 및 마스킹 보고서: {args.output / 'target_masking_report.xlsx'}")


if __name__ == "__main__":
    main()
