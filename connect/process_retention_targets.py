"""원본을 보존하고 파기 검토·분리보관 판정을 반영한 사본을 만듭니다.

실행: python -m connect.process_retention_targets --date 2026-12-17

input 파일 :
    개인정보 원본 엑셀
        test_data/fake_members.xlsx : 회원ID, 이름, 주민등록번호, 전화번호, 이메일, 주소, 가입일, 탈퇴일, 광고수신동의, 수신동의일, 메모

    주문 정보 원본 엑셀
        test_data/fake_orders.xlsx : 주문ID, 회원ID, 주문일, 결제일, 공급완료일, 주문상태, 주문금액

    불만 분쟁 원본 엑셀
        test_data/fake_disputes.xlsx : 기록ID, 회원ID, 주문ID, 접수일, 불만분쟁유형, 불만분쟁내용, 처리결과, 처리상태, 처리일

    광고 기록 원본 엑셀
        test_data/fake_ads.xlsx : 기록ID, 광고명, 광고유형, 게시시작일, 게시종료일, 광고일, 광고내용

    날짜 및 보유기간 규칙 설정 파일
        json/rules_application.json : 규칙 ID, 기준 날짜, 보유기간, 검토 시작일 및 처리 기준일 계산 설정, 법적 근거 등


판정 기준 :
    파기 검토 : 탈퇴 회원 중 별도 보존 사유가 확인되지 않거나 해당 기록의 보유기간이 모두 충족된 경우

    분리보관 : 탈퇴 회원의 주문 및 처리 완료된 분쟁 기록 중 보유기간이 남아 있는 경우

    유지 : 탈퇴하지 않은 회원 정보 및 보유기간이 남아 있는 일반 기록 등

    보류 : 날짜 오류, 필수 날짜 누락, 회원ID 또는 주문ID 연결 오류, 보관 예외 사유,
           진행 중인 분쟁, 동일 기록의 일부 보유기간만 충족된 경우 등


output 파일 :
    파기 검토 및 분리보관 대상 제외 사본 엑셀
        유지·보류 행은 그대로 저장합니다. 파기 검토와 분리보관 대상은 행 전체를 제외합니다.

        retention_data/remaining_members.xlsx : 회원ID, 이름, 주민등록번호, 전화번호, 이메일, 주소, 가입일, 탈퇴일, 광고수신동의, 수신동의일, 메모

        retention_data/remaining_orders.xlsx : 주문ID, 회원ID, 주문일, 결제일, 공급완료일, 주문상태, 주문금액

        retention_data/remaining_disputes.xlsx : 기록ID, 회원ID, 주문ID, 접수일, 불만분쟁유형, 불만분쟁내용, 처리결과, 처리상태, 처리일

        retention_data/remaining_ads.xlsx : 기록ID, 광고명, 광고유형, 게시시작일, 게시종료일, 광고일, 광고내용


    분리보관 대상 엑셀
        retention_data/separate_storage.xlsx : orders, disputes 시트 포함

            orders 시트 : 탈퇴 회원의 주문 기록 중 보유기간이 남아 있는 기록을 별도로 저장합니다.
                주문 원본의 모든 열, 적용 규칙, 근거, 기간 만료일

            disputes 시트 : 탈퇴 회원의 불만 분쟁 기록 중 보유기간이 남아 있는 기록을 별도로 저장합니다.
                분쟁 원본의 모든 열, 적용 규칙, 근거, 기간 만료일


    보유기간 판정 결과 및 파기 관리대장 엑셀
        retention_data/retention_report.xlsx : 실행 요약, 대상 판정, 파기 관리대장 초안 시트 포함

            실행 요약 시트 : 각 입력 파일의 전체 행 수와 파기 검토, 분리보관, 유지, 보류 대상 건수를 보여 줍니다.

            대상 판정 시트 : 각 입력 파일의 행별 판정 결과와 판정 사유를 보여 줍니다.
                원본 파일, 원본 엑셀 행, 회원ID, 주문ID, 기록ID, 검사 기준일, 판정, 판정 사유,
                적용 규칙, 근거, 기간 만료일, 결과 파일, 결과 엑셀 행

            파기 관리대장 초안 시트 : 파기 검토 대상으로 판정된 기록의 처리 내역을 보여 줍니다.
                원본 파일, 원본 엑셀 행, 회원ID, 주문ID, 기록ID, 검사 기준일, 판정, 판정 사유,
                적용 규칙, 근거, 기간 만료일, 결과 파일, 사본 처리, 원본 처리 상태, 실제 파기 완료일, 확인자
"""

import argparse
from datetime import date
from pathlib import Path
from tempfile import TemporaryDirectory

import pandas as pd

from date.date_check import format_workbook, select_retention_rules
from date.date_engine import DATE_ISSUE_STATUSES, DEFAULT_RULES, check_dates, load_rules, parse_date


DEFAULT_INPUTS = [
    Path("test_data/fake_members.xlsx"), Path("test_data/fake_orders.xlsx"),
    Path("test_data/fake_disputes.xlsx"), Path("test_data/fake_ads.xlsx"),
]
DEFAULT_OUTPUT = Path("retention_data")
RULE_IDS = {
    "members": {"R01"}, "orders": {"R02", "R03"},
    "disputes": {"R04"}, "ads": {"R05"},
}
KEYS = {"members": "회원ID", "orders": "주문ID", "disputes": "기록ID", "ads": "기록ID"}
TRANSACTION_TYPES = {"orders", "disputes"}
OPEN_STATUSES = {"처리중", "접수", "진행중"}
AUDIT_COLUMNS = [
    "원본 파일", "원본 엑셀 행", "회원ID", "주문ID", "기록ID", "검사 기준일",
    "판정", "판정 사유", "적용 규칙", "근거", "기간 만료일", "결과 파일", "결과 엑셀 행",
]


def read_sources(paths, rules, progress=None):
    """날짜 열로 파일을 구분합니다. 연결에 필요한 자료가 빠지면 실행을 중단합니다."""
    sources = {}
    for path in paths:
        if path.suffix.lower() != ".xlsx":
            raise ValueError(f"xlsx 파일만 지원합니다: {path}")
        frame = pd.read_excel(path, dtype=str, keep_default_na=False)
        ids = {key for key, rule in rules.items() if rule["date_column"] in frame}
        kinds = [kind for kind, expected in RULE_IDS.items() if ids == expected]
        if not kinds:
            raise ValueError(f"{path}: 날짜 열이 빠졌거나 여러 종류의 기록이 섞여 있습니다.")
        kind = kinds[0]
        if kind in sources:
            raise ValueError(f"{kind} 입력 파일이 중복되었습니다.")
        required = {KEYS[kind]}
        if kind in TRANSACTION_TYPES:
            required.update(["회원ID", "주문ID"])
        if kind == "disputes":
            required.add("처리상태")
        missing = required.difference(frame.columns)
        if missing:
            raise ValueError(f"{path}: 필수 열 누락 {sorted(missing)}")
        sources[kind] = (path, frame)
        if progress:
            progress(5 + len(sources) * 10, f"{path.name}  ·  {len(frame):,}건 확인")

    missing = set(RULE_IDS) - sources.keys()
    if missing:
        raise ValueError(f"입력 파일 누락: {sorted(missing)}")
    return sources


def hold_reason(row):
    if str(row.get("보관예외사유", "")).strip():
        return "보관예외사유가 기재된 기록"
    if str(row.get("분쟁진행여부", "")).strip().upper() == "Y":
        return "진행 중인 분쟁이 표시된 기록"
    return ""


def check_links(sources):
    """회원ID와 주문ID를 함께 확인해 다른 주문으로 보류가 번지지 않게 합니다."""
    members = sources["members"][1]
    orders = sources["orders"][1]
    disputes = sources["disputes"][1]
    member_counts = members["회원ID"].value_counts()
    order_counts = orders["주문ID"].value_counts()
    owners = dict(zip(orders["주문ID"], orders["회원ID"]))
    holds = {}
    blocked_orders = set()
    blocked_members = set()

    for kind, (_, frame) in sources.items():
        key = KEYS[kind]
        invalid = frame[key].str.strip().eq("") | frame[key].duplicated(keep=False)
        for i in frame.index[invalid]:
            holds[kind, i] = f"{key} 누락 또는 중복"
        for i, row in frame.iterrows():
            reason = hold_reason(row)
            if reason:
                holds[kind, i] = reason
            if kind in TRANSACTION_TYPES:
                member = row["회원ID"]
                if not member.strip() or member_counts.get(member, 0) != 1:
                    holds[kind, i] = "회원ID 연결 확인 필요"

    for i, row in disputes.iterrows():
        order, member = row["주문ID"], row["회원ID"]
        if not order.strip() or order_counts.get(order, 0) != 1 or owners.get(order) != member:
            holds["disputes", i] = "주문ID 또는 주문의 회원ID 불일치"
        elif row["처리상태"].strip() in OPEN_STATUSES:
            holds["disputes", i] = "진행 중인 분쟁"
        elif not row["처리상태"].strip():
            holds["disputes", i] = "분쟁 처리상태 누락"
        if ("disputes", i) in holds:
            blocked_orders.add(order)
            blocked_members.update([member, owners.get(order)])

    for i, row in orders.iterrows():
        if row["주문ID"] in blocked_orders:
            holds.setdefault(("orders", i), "연결된 분쟁 확인 필요")
        if ("orders", i) in holds:
            blocked_members.add(row["회원ID"])
    return holds, blocked_members


def decide_record(kind, row, findings, member_status, reason):
    if reason:
        return "보류", reason
    if findings["상태"].isin(DATE_ISSUE_STATUSES).any():
        return "보류", "기준 날짜 또는 날짜 계산 확인 필요"
    if kind == "members":
        if findings.empty:
            return "유지", "탈퇴일이 없는 회원"
        if findings.iloc[0]["상태"] == "검토 대상":
            return "파기 검토", "탈퇴 회원 정보 (시연 기준상 별도 보존 근거 없음)"
        return "유지", "검토 시작일 전"
    if kind == "ads" and findings.empty and not str(row.get("게시종료일", "")).strip():
        return "유지", "게시종료일과 광고일이 없는 광고"
    if set(findings["규칙 ID"]) != RULE_IDS[kind]:
        return "보류", "보유기간 계산에 필요한 날짜 누락"

    if kind in TRANSACTION_TYPES and member_status.get(row["회원ID"]) == "보류":
        return "보류", "회원 상태 확인 필요"
    expired = findings["기간 충족 여부"].eq("Y")
    if expired.all():
        return "파기 검토", "모든 보유기간 충족"
    if expired.any():
        return "보류", "같은 기록의 일부 보유기간만 충족"
    if kind in TRANSACTION_TYPES and member_status.get(row["회원ID"]) == "파기 검토":
        return "분리보관", "탈퇴 회원의 보유기간이 남은 기록"
    return "유지", "보유기간 미충족"


def review_records(kind, path, source, rules, reference, holds, member_status):
    applicable = [rule for key, rule in rules.items() if key in RULE_IDS[kind]]
    report = check_dates(source, applicable, reference)
    groups = {i: group for i, group in report.groupby("행 위치")}
    rows = []
    for i, row in source.iterrows():
        findings = groups.get(i, report.iloc[:0])
        decision, reason = decide_record(kind, row, findings, member_status, holds.get((kind, i)))
        rows.append({
            "원본 파일": str(path), "원본 엑셀 행": i + 2,
            "회원ID": row.get("회원ID", ""), "주문ID": row.get("주문ID", ""),
            "기록ID": row.get("기록ID", ""), "검사 기준일": reference.isoformat(),
            "판정": decision, "판정 사유": reason,
            "적용 규칙": ", ".join(findings["규칙 ID"]),
            "근거": " / ".join(findings["근거"].dropna()),
            "기간 만료일": max(findings["기간 만료일"].dropna(), default=""),
        })
    audit = pd.DataFrame(rows, columns=AUDIT_COLUMNS)
    audit["결과 엑셀 행"] = pd.Series(pd.NA, index=audit.index, dtype="Int64")
    audit["결과 파일"] = ""
    return audit


def build_workbooks(sources, audits, summary):
    """GUI와 명령행에서 같은 시트 데이터를 사용합니다."""
    books = {}
    archives = {}
    for kind, audit in audits.items():
        source = sources[kind][1]
        keep = audit["판정"].isin(["유지", "보류"])
        filename = f"remaining_{kind}.xlsx"
        books[filename] = {"Sheet1": source.loc[keep].reset_index(drop=True)}
        audit.loc[keep, "결과 파일"] = filename
        audit.loc[keep, "결과 엑셀 행"] = range(2, 2 + int(keep.sum()))

        if kind in TRANSACTION_TYPES:
            separate = audit["판정"].eq("분리보관")
            archive = source.loc[separate].copy()
            for name in ["적용 규칙", "근거", "기간 만료일"]:
                label = name
                while label in archive.columns:
                    label = f"판정 {label}"
                archive[label] = audit.loc[separate, name]
            archives[kind] = archive
            audit.loc[separate, "결과 파일"] = f"separate_storage.xlsx ({kind})"
            audit.loc[separate, "결과 엑셀 행"] = range(2, 2 + len(archive))

    books["separate_storage.xlsx"] = archives

    report = pd.concat(audits.values(), ignore_index=True)
    ledger = report.loc[report["판정"].eq("파기 검토")].copy()
    ledger["사본 처리"] = "사본에서 행 제외"
    ledger["결과 파일"] = ledger["원본 파일"].map({
        str(path): f"remaining_{kind}.xlsx" for kind, (path, _) in sources.items()
    })
    ledger.drop(columns="결과 엑셀 행", inplace=True)
    ledger["원본 처리 상태"] = "원본 미처리"
    ledger["실제 파기 완료일"] = ""
    ledger["확인자"] = ""
    books["retention_report.xlsx"] = {
        "실행 요약": summary, "대상 판정": report, "파기 관리대장 초안": ledger,
    }
    return books


def write_workbook(path, sheets):
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        for name, frame in sheets.items():
            frame.to_excel(writer, sheet_name=name, index=False)
        format_workbook(writer)
        for sheet in writer.book.worksheets:
            for row in sheet:
                for cell in row:
                    if cell.data_type == "f":
                        cell.data_type = "s"


def analyze_retention(input_paths, rules_path=DEFAULT_RULES, reference_date=None, progress=None):
    paths = [Path(path) for path in input_paths]
    reference = date.today() if reference_date is None else parse_date(reference_date)
    rules = {r["id"]: r for r in select_retention_rules(load_rules(rules_path)) if r.get("id")}
    for key in set.union(*RULE_IDS.values()):
        if key not in rules or rules[key]["repeat"]:
            raise ValueError(f"{key}: 반복하지 않는 보유기간 규칙이 필요합니다.")
        if key != "R01" and rules[key]["date_calculation"]["method"] != "civil_period":
            raise ValueError(f"{key}: civil_period 설정이 필요합니다.")

    sources = read_sources(paths, rules, progress)
    holds, blocked_members = check_links(sources)
    if progress:
        progress(51, "회원·주문·분쟁 연결 확인")
    audits, member_status, summaries = {}, {}, []
    # 입력 순서와 관계없이 회원을 먼저 판정하고, 주문과 분쟁은 각각의 날짜로 판단합니다.
    for kind in RULE_IDS:
        path, source = sources[kind]
        audit = review_records(kind, path, source, rules, reference, holds, member_status)
        audits[kind] = audit
        if progress:
            progress(51 + len(audits) * 10, f"{path.name}  ·  판정 완료")
        if kind == "members":
            member_status = dict(zip(source["회원ID"], audit["판정"]))
            # 연결된 분쟁은 회원 정보와 해당 주문만 보류합니다. 다른 주문에는 전파하지 않습니다.
            blocked = audit["회원ID"].isin(blocked_members) & audit["판정"].eq("파기 검토")
            audit.loc[blocked, "판정"] = "보류"
            audit.loc[blocked, "판정 사유"] = "연결된 주문 또는 분쟁 확인 필요"
        counts = audit["판정"].value_counts()
        summaries.append({
            "원본 파일": str(path), "검사 기준일": reference.isoformat(), "전체": len(source),
            **{name: int(counts.get(name, 0)) for name in ["파기 검토", "분리보관", "유지", "보류"]},
        })

    return build_workbooks(sources, audits, pd.DataFrame(summaries))


def run_retention(input_paths, output_dir=DEFAULT_OUTPUT, rules_path=DEFAULT_RULES,
                  reference_date=None):
    paths = [Path(path) for path in input_paths]
    output_dir = Path(output_dir)
    books = analyze_retention(paths, rules_path, reference_date)
    output_dir.mkdir(parents=True, exist_ok=True)
    # 모든 엑셀이 만들어진 뒤에만 기존 결과를 교체합니다.
    with TemporaryDirectory(dir=output_dir) as temp:
        folder = Path(temp)
        for name, sheets in books.items():
            write_workbook(folder / name, sheets)
        protected = {path.resolve() for path in paths} | {Path(rules_path).resolve()}
        if any((output_dir / file.name).resolve() in protected for file in folder.iterdir()):
            raise ValueError("원본 또는 규칙 파일과 결과 경로가 겹칩니다.")
        for file in list(folder.iterdir()):
            file.replace(output_dir / file.name)
    return books["retention_report.xlsx"]["실행 요약"]


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", type=Path, nargs="+", default=DEFAULT_INPUTS, help="회원·주문·분쟁·광고 원본")
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT, help="결과 폴더")
    parser.add_argument("--rules", type=Path, default=DEFAULT_RULES)
    parser.add_argument("--date", type=date.fromisoformat, help="검사 기준일 YYYY-MM-DD, 생략하면 오늘")
    args = parser.parse_args()
    try:
        summary = run_retention(args.input, args.output, args.rules, args.date)
    except (ValueError, OSError) as error:
        parser.error(str(error))
    print(summary.to_string(index=False))
    print(f"시연용 사본과 관리대장 초안 저장 (원본 미처리): {args.output}")


if __name__ == "__main__":
    main()
