"""회원·주문·불만분쟁·광고 기록을 모사한 테스트용 엑셀을 만듭니다.

실행: python make_fake_db.py --date 2026-12-16 --seed 42
분쟁의 회원ID·주문ID는 실제 생성된 주문에서 가져옵니다. 광고는 독립 기록입니다.


output 파일:
    개인 정보 회원 엑셀
        test_date/fake_members.xlsx : 회원ID, 이름, 주민등록번호, 전화번호, 이메일, 주소, 가입일, 탈퇴일, 광고수신동의, 수신동의일, 메모

    주문 정보 기록 엑셀
        test_date/fake_orders.xlsx : 주문ID, 회원ID, 주문일, 결제일, 공급완료일, 주문상태, 주문금액

    불만분쟁 기록 엑셀
        test_date/fake_disputes.xlsx : 기록ID, 회원ID, 주문ID, 접수일, 불만분쟁유형, 불만분쟁내용, 처리결과, 처리상태, 처리일

    광고 기록 엑셀
        test_date/fake_ads.xlsx : 기록ID, 광고명, 광고유형, 게시시작일, 게시종료일, 광고일, 광고내용
"""

import argparse
import random
from datetime import date, timedelta
from pathlib import Path

import pandas as pd
from faker import Faker

from common.config import DEFAULT_RULES, RAW_FILES
from common.constants import Column, FileType, Rule, Sheet
from common.enums import DisputeStatus, OrderStatus
from common.messages import KNOWN_REASONS
from date.date_engine import calculate_rule_dates, load_rules


NUM_MEMBERS = 100
MIN_MEMBERS = 12
MEMBER_COLUMNS = [
    Column.MEMBER_ID, "이름", "주민등록번호", "전화번호", "이메일", "주소",
    "가입일", "탈퇴일", "광고수신동의", "수신동의일", "메모",
]
ORDER_COLUMNS = [
    Column.ORDER_ID, Column.MEMBER_ID, "주문일", "결제일", "공급완료일", Column.ORDER_STATUS, "주문금액",
]
DISPUTE_COLUMNS = [
    Column.RECORD_ID, Column.MEMBER_ID, Column.ORDER_ID, "접수일", "불만분쟁유형", "불만분쟁내용",
    "처리결과", Column.DISPUTE_STATUS, "처리일",
]
AD_COLUMNS = [
    Column.RECORD_ID, "광고명", "광고유형", "게시시작일", "게시종료일", "광고일", "광고내용",
]
DISPUTE_CASES = [
    ("배송 지연", "배송 예정일이 지났으나 상품이 도착하지 않음", "배송 확인 후 고객 안내"),
    ("상품 파손", "배송된 상품의 포장이 훼손되고 상품 일부가 파손됨", "파손 확인 후 교환 처리"),
    ("환불 지연", "반품 회수가 완료되었으나 환불 내역이 확인되지 않음", "반품 확인 후 환불 처리"),
    ("오배송", "주문한 상품과 다른 상품이 배송됨", "상품 회수 후 정상 상품 재배송"),
    ("결제 오류", "동일 주문의 결제가 중복으로 승인됨", "결제 내역 확인 후 중복 승인 취소"),
]
AD_CASES = [
    ("시즌 할인", "이벤트 배너", "행사 대상 상품 할인 및 행사 기간 안내"),
    ("신상품 안내", "상품 상세페이지", "신상품의 구성과 주요 특징 안내"),
    ("배송 혜택", "이벤트 페이지", "행사 기간 내 무료 배송 조건 안내"),
    ("기획전", "메인 배너", "기획전 대상 상품과 적용 조건 안내"),
]


def add_period(start: date, period: dict, multiplier: int = 1) -> date:
    """월·년은 달력으로 계산하고, 없는 날짜는 월말로 맞춥니다."""
    amount = period["value"] * multiplier
    return (pd.Timestamp(start) + pd.DateOffset(**{period["unit"]: amount})).date()


def boundary_dates(reference: date, rule: dict) -> list[date]:
    """검토 시작과 처리 기준의 전날·당일·다음날에 해당하는 원본 날짜입니다.

    월말은 단순 역산이 성립하지 않을 수 있어 정방향 계산으로 확인합니다.
    정확한 경계일을 만들 수 없으면 인접 사례를 사용합니다.
    """
    result = []
    for date_key, period_key, offset_key in (
        ("검토 시작일", "period", "offset_days"),
        ("처리 기준일", "deadline_period", "deadline_offset_days"),
    ):
        period = rule[period_key]
        offset = timedelta(days=rule.get(offset_key, 0))
        for delta in (1, 0, -1):
            target = reference + timedelta(days=delta)
            guess = add_period(target - offset, period, -1)
            base = guess
            for difference in (0, -1, 1, -2, 2, -3, 3, -4, 4):
                candidate = guess + timedelta(days=difference)
                if calculate_rule_dates(candidate, rule)[date_key] == target:
                    base = candidate
                    break
            result.append(base)
    return result


def random_date(start: date, end: date, rng: random.Random) -> date:
    return start + timedelta(days=rng.randint(0, (end - start).days))


def make_members(reference: date, count: int, fake: Faker,
                 rng: random.Random, rules: dict) -> pd.DataFrame:
    """회원 한 명당 한 행을 만들고 탈퇴·동의 날짜 경계를 포함합니다."""
    leave_dates = boundary_dates(reference, rules[Rule.WITHDRAWAL])
    consent_dates = boundary_dates(reference, rules[Rule.CONSENT])
    rows = []
    for number in range(1, count + 1):
        join = random_date(
            add_period(reference, {"value": 12, "unit": "years"}, -1),
            add_period(reference, {"value": 10, "unit": "years"}, -1), rng,
        )
        leave = None
        consent = None
        agreed = rng.random() < 0.6
        if number <= 6:
            leave = leave_dates[number - 1]
        elif number <= MIN_MEMBERS:
            consent = consent_dates[number - 7]
            agreed = True
        elif rng.random() < 0.3:
            leave = random_date(join, reference, rng)
        end = min(leave or reference, reference)
        if consent is None and agreed:
            consent = random_date(join, end, rng)
        # 탈퇴 회원의 과거 동의일은 남겨 두되 현재 수신 상태는 N으로 둡니다.
        memo = rng.choice([
            "", "배송 전 연락 요망", "VIP 고객",
            f"보호자 연락처 {fake.phone_number()}",
            f"세금계산서 메일 {fake.email()}",
            "테스트 카드 1234-5678-9012-3456",
        ])
        rows.append({
            Column.MEMBER_ID: f"M{number:04d}",
            "이름": fake.name(),
            "주민등록번호": fake.ssn(),
            "전화번호": fake.phone_number(),
            "이메일": fake.email(),
            "주소": fake.address(),
            "가입일": join.isoformat(),
            "탈퇴일": leave.isoformat() if leave else "",
            "광고수신동의": "Y" if agreed and leave is None else "N",
            "수신동의일": consent.isoformat() if consent else "",
            "메모": memo,
        })
    return pd.DataFrame(rows, columns=MEMBER_COLUMNS)


def make_order(number: int, member_id: str, ordered: date, paid: date | None,
               supplied: date | None, rng: random.Random) -> dict:
    status = OrderStatus.UNPAID.value
    if supplied is not None:
        status = OrderStatus.DELIVERED.value
    elif paid is not None:
        status = OrderStatus.PAID.value
    return {
        Column.ORDER_ID: f"O{number:06d}",
        Column.MEMBER_ID: member_id,
        "주문일": ordered.isoformat(),
        "결제일": paid.isoformat() if paid else "",
        "공급완료일": supplied.isoformat() if supplied else "",
        Column.ORDER_STATUS: status,
        "주문금액": rng.randint(1, 100) * 1000,
    }


def make_orders(reference: date, members: pd.DataFrame,
                rng: random.Random, rules: dict) -> pd.DataFrame:
    """한 회원의 여러 주문과 주문이 없는 회원을 함께 만듭니다."""
    rows = []
    # M0007은 활동 회원입니다. 서로 다른 주문에 R02/R03 경계를 배치합니다.
    member_id = members.iloc[6][Column.MEMBER_ID]
    for ordered in boundary_dates(reference, rules[Rule.ORDER]):
        paid = ordered + timedelta(days=1)
        supplied = paid + timedelta(days=2)
        rows.append(make_order(len(rows) + 1, member_id, ordered, paid, supplied, rng))
    for paid in boundary_dates(reference, rules[Rule.PAYMENT]):
        ordered = paid - timedelta(days=2)
        supplied = paid + timedelta(days=3)
        rows.append(make_order(len(rows) + 1, member_id, ordered, paid, supplied, rng))

    # 앞의 여섯 회원은 주문 없는 사례로 남깁니다.
    for member in members.iloc[6:].to_dict("records"):
        start = date.fromisoformat(member["가입일"])
        end = date.fromisoformat(member["탈퇴일"]) if member["탈퇴일"] else reference
        for _ in range(rng.randint(0, 5)):
            ordered = random_date(start, end, rng)
            paid = None
            supplied = None
            if rng.random() < 0.85:
                paid = ordered + timedelta(days=rng.randint(0, min(2, (end - ordered).days)))
                if rng.random() < 0.9:
                    supplied = paid + timedelta(days=rng.randint(0, min(5, (end - paid).days)))
            rows.append(make_order(len(rows) + 1, member[Column.MEMBER_ID], ordered, paid, supplied, rng))

    # 미결제 주문을 반드시 포함해 결제일이 빈 경우도 확인합니다.
    rows.append(make_order(len(rows) + 1, member_id, reference, None, None, rng))
    return pd.DataFrame(rows, columns=ORDER_COLUMNS)


def make_disputes(reference: date, members: pd.DataFrame, orders: pd.DataFrame,
                  count: int, rng: random.Random, rule: dict) -> pd.DataFrame:
    """실제 결제 주문에 연결된 분쟁을 만듭니다. 한 주문에 여러 건이 생길 수 있습니다."""
    member_lookup = members.set_index(Column.MEMBER_ID).to_dict("index")
    paid_orders = orders.loc[orders["결제일"].ne("")].to_dict("records")
    if not paid_orders:
        raise ValueError("분쟁 기록을 만들려면 결제된 주문이 필요합니다.")
    completed_dates = boundary_dates(reference, rule)
    rows = []
    for position in range(count):
        processed = None
        if position < len(completed_dates):
            processed = completed_dates[position]
            received = processed - timedelta(days=rng.randint(1, 7))
            candidates = []
            for order in paid_orders:
                member = member_lookup[order[Column.MEMBER_ID]]
                end = date.fromisoformat(member["탈퇴일"]) if member["탈퇴일"] else reference
                if date.fromisoformat(order["결제일"]) <= received and processed <= end:
                    candidates.append(order)
            if not candidates:
                raise ValueError("R04 경계 날짜 이전에 결제된 주문과 처리 가능한 회원이 필요합니다.")
            order = rng.choice(candidates)
        else:
            order = rng.choice(paid_orders)
            member = member_lookup[order[Column.MEMBER_ID]]
            end = date.fromisoformat(member["탈퇴일"]) if member["탈퇴일"] else reference
            received = random_date(date.fromisoformat(order["결제일"]), end, rng)
            # 일곱 번째 기록은 처리중 사례로 고정합니다. 처리일과 처리결과는 비워 둡니다.
            if position != 6 and rng.random() >= 0.2:
                processed = random_date(received, end, rng)
        member = member_lookup[order[Column.MEMBER_ID]]
        kind, description, resolution = DISPUTE_CASES[position % len(DISPUTE_CASES)]
        if processed is None:
            resolution = ""
        elif position % 4 == 0:
            resolution += f". 결과 안내 연락처 {member['전화번호']}"
        elif position % 4 == 1:
            resolution += f". 결과 안내 이메일 {member['이메일']}"
        rows.append({
            Column.RECORD_ID: f"D{position + 1:06d}",
            Column.MEMBER_ID: order[Column.MEMBER_ID],
            Column.ORDER_ID: order[Column.ORDER_ID],
            "접수일": received.isoformat(), "불만분쟁유형": kind, "불만분쟁내용": description,
            "처리결과": resolution,
            Column.DISPUTE_STATUS: DisputeStatus.CLOSED.value if processed else DisputeStatus.PROCESSING.value,
            "처리일": processed.isoformat() if processed else "",
        })
    return pd.DataFrame(rows, columns=DISPUTE_COLUMNS)


def add_order_details(orders: pd.DataFrame, members: pd.DataFrame,
                      disputes: pd.DataFrame, seed: int) -> pd.DataFrame:
    """주문에 배송·결제 정보와 보관예외 칼럼을 추가합니다. 기존 칼럼은 바꾸지 않습니다."""
    fake = Faker("ko_KR")
    fake.seed_instance(seed + 1)
    rng = random.Random(seed + 1)
    member_lookup = members.set_index(Column.MEMBER_ID).to_dict("index")
    rows = []
    for order in orders.to_dict("records"):
        member = member_lookup[order[Column.MEMBER_ID]]
        order["수령인"] = member["이름"]
        order["수령인연락처"] = member["전화번호"]
        order["배송주소"] = member["주소"]
        # 열 건 중 세 건은 선물처럼 다른 사람이 받는 주문입니다.
        if rng.random() < 0.3:
            order["수령인"] = fake.name()
            order["수령인연락처"] = fake.phone_number()
            order["배송주소"] = fake.address()
        order["카드번호일부"] = ""
        if order["결제일"]:
            order["카드번호일부"] = f"{rng.randint(1000, 9999)}-****-****-{rng.randint(1000, 9999)}"
        order["배송메모"] = rng.choice([
            "", "문 앞에 놓아 주세요", f"공동현관 비밀번호 {rng.randint(1000, 9999)}",
            f"부재 시 {fake.phone_number()}로 연락",
        ])
        order[Column.EXCEPTION] = ""
        order[Column.DISPUTE_FLAG] = "N"
        rows.append(order)
    result = pd.DataFrame(rows)

    # 처리중인 분쟁이 있는 주문은 Y로 맞춥니다.
    processing = disputes[Column.DISPUTE_STATUS].eq(DisputeStatus.PROCESSING.value)
    open_orders = disputes.loc[processing, Column.ORDER_ID]
    result.loc[result[Column.ORDER_ID].isin(open_orders), Column.DISPUTE_FLAG] = "Y"

    # 보류 시험용: 분쟁 기록이 없는 가장 오래된 결제 주문 다섯 건에 표시합니다.
    paid = result["결제일"].ne("")
    no_dispute = ~result[Column.ORDER_ID].isin(disputes[Column.ORDER_ID])
    oldest = result[paid & no_dispute].sort_values("주문일").index[:5]
    for index, reason in zip(oldest[:3], KNOWN_REASONS):
        result.loc[index, Column.EXCEPTION] = reason
    result.loc[oldest[3:], Column.DISPUTE_FLAG] = "Y"
    return result


def make_ads(reference: date, count: int, rng: random.Random, rule: dict) -> pd.DataFrame:
    """회원과 독립된 광고 이력을 만듭니다. 이 테스트에서는 게시종료일을 광고일로 씁니다."""
    ended_dates = boundary_dates(reference, rule)
    rows = []
    for position in range(count):
        ended = None
        if position < len(ended_dates):
            ended = ended_dates[position]
        elif position != 6 and rng.random() >= 0.2:
            oldest = add_period(reference, {"value": 12, "unit": "months"}, -1)
            ended = random_date(oldest, reference, rng)
        start = (ended or reference) - timedelta(days=rng.randint(7, 60))
        title, kind, description = AD_CASES[position % len(AD_CASES)]
        rows.append({
            Column.RECORD_ID: f"A{position + 1:06d}", "광고명": f"{title} {position + 1:03d}",
            "광고유형": kind, "게시시작일": start.isoformat(),
            "게시종료일": ended.isoformat() if ended else "",
            "광고일": ended.isoformat() if ended else "", "광고내용": description,
        })
    return pd.DataFrame(rows, columns=AD_COLUMNS)


def build_fake_db(reference: date, count: int = NUM_MEMBERS, seed: int = 42,
                  rules_path: str | Path = DEFAULT_RULES, *, dispute_count: int = 60,
                  ad_count: int = 30) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """회원 → 주문 → 분쟁 순서로 연결하고 독립된 광고 기록을 함께 반환합니다."""
    if count < MIN_MEMBERS:
        raise ValueError(f"경계 사례를 포함하려면 --count는 {MIN_MEMBERS} 이상이어야 합니다.")
    if dispute_count < 7 or ad_count < 7:
        raise ValueError("경계 사례와 진행중 사례를 포함하려면 분쟁·광고 건수는 각각 7 이상이어야 합니다.")
    rules = {rule["id"]: rule for rule in load_rules(rules_path)}
    expected_columns = {
        Rule.WITHDRAWAL: "탈퇴일", Rule.ORDER: "주문일", Rule.PAYMENT: "결제일", Rule.DISPUTE: "처리일",
        Rule.AD: "광고일", Rule.CONSENT: "수신동의일",
    }
    for rule_id, column in expected_columns.items():
        if rule_id not in rules:
            raise ValueError(f"필요한 규칙이 없습니다: {rule_id}")
        if rules[rule_id]["base_column"] != column:
            raise ValueError(f"{rule_id}의 base_column은 {column}이어야 합니다.")
    fake = Faker("ko_KR")
    fake.seed_instance(seed)
    rng = random.Random(seed)
    members = make_members(reference, count, fake, rng, rules)
    orders = make_orders(reference, members, rng, rules)
    disputes = make_disputes(reference, members, orders, dispute_count, rng, rules[Rule.DISPUTE])
    ads = make_ads(reference, ad_count, rng, rules[Rule.AD])
    orders = add_order_details(orders, members, disputes, seed)
    return members, orders, disputes, ads


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--date", type=date.fromisoformat, default=date.today(), help="검사 기준일 YYYY-MM-DD")
    parser.add_argument("--count", type=int, default=NUM_MEMBERS, help="회원 수 (최소 12명)")
    parser.add_argument("--seed", type=int, default=42)
    parser.add_argument("--rules", type=Path, default=DEFAULT_RULES)
    parser.add_argument("--output", type=Path, default=RAW_FILES[FileType.MEMBERS], help="회원 엑셀 경로 (기본: test_data/fake_members.xlsx)")
    parser.add_argument("--orders-output", type=Path, help="주문 엑셀 경로 (기본: 회원 파일 옆 fake_orders.xlsx)")
    parser.add_argument("--disputes-output", type=Path, help="분쟁 엑셀 경로 (기본: 회원 파일 옆 fake_disputes.xlsx)")
    parser.add_argument("--ads-output", type=Path, help="광고 엑셀 경로 (기본: 회원 파일 옆 fake_ads.xlsx)")
    parser.add_argument("--disputes-count", type=int, default=60, help="분쟁 건수 (최소 7건)")
    parser.add_argument("--ads-count", type=int, default=30, help="광고 건수 (최소 7건)")
    args = parser.parse_args()
    orders_path = args.orders_output or args.output.with_name(RAW_FILES[FileType.ORDERS].name)
    disputes_path = args.disputes_output or args.output.with_name(RAW_FILES[FileType.DISPUTES].name)
    ads_path = args.ads_output or args.output.with_name(RAW_FILES[FileType.ADS].name)
    output_paths = [args.output, orders_path, disputes_path, ads_path]
    if len({path.resolve() for path in [*output_paths, args.rules]}) != 5:
        parser.error("회원·주문·분쟁·광고·규칙 파일 경로는 서로 달라야 합니다.")
    if any(path.suffix.lower() != ".xlsx" for path in output_paths):
        parser.error("생성할 파일의 확장자는 .xlsx여야 합니다.")
    try:
        members, orders, disputes, ads = build_fake_db(
            args.date, args.count, args.seed, args.rules,
            dispute_count=args.disputes_count, ad_count=args.ads_count,
        )
    except ValueError as error:
        parser.error(str(error))
    for frame, path, sheet in (
        (members, args.output, Sheet.MEMBERS),
        (orders, orders_path, Sheet.ORDERS),
        (disputes, disputes_path, Sheet.DISPUTES),
        (ads, ads_path, Sheet.ADS),
    ):
        path.parent.mkdir(parents=True, exist_ok=True)
        frame.to_excel(path, sheet_name=sheet, index=False)
        print(f"{sheet} {len(frame)}건 → {path}")
    print(f"검사 기준일: {args.date} / seed: {args.seed}")


if __name__ == "__main__":
    main()
