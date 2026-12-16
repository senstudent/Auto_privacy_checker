"""사이트의 회원 정보와 주문 내역을 모사한 테스트용 엑셀을 만듭니다.

실행: python make_fake_db.py --date 2026-12-16 --seed 42
회원과 주문은 회원ID로 연결하며, 검토·안내 이력은 생성하지 않습니다.
"""

import argparse
import random
from datetime import date, timedelta
from pathlib import Path

import pandas as pd
from faker import Faker

from date_engine import calculate_rule_dates, load_rules


DEFAULT_RULES = Path(__file__).with_name("rules_application.json")
NUM_MEMBERS = 100
MIN_MEMBERS = 12
MEMBER_COLUMNS = [
    "회원ID", "이름", "주민등록번호", "전화번호", "이메일", "주소",
    "가입일", "탈퇴일", "광고수신동의", "수신동의일", "메모",
]
ORDER_COLUMNS = [
    "주문ID", "회원ID", "주문일", "결제일", "공급완료일", "주문상태", "주문금액",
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
    leave_dates = boundary_dates(reference, rules["R01"])
    consent_dates = boundary_dates(reference, rules["C01"])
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
            "회원ID": f"M{number:04d}",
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
    status = "미결제"
    if supplied is not None:
        status = "공급완료"
    elif paid is not None:
        status = "결제완료"
    return {
        "주문ID": f"O{number:06d}",
        "회원ID": member_id,
        "주문일": ordered.isoformat(),
        "결제일": paid.isoformat() if paid else "",
        "공급완료일": supplied.isoformat() if supplied else "",
        "주문상태": status,
        "주문금액": rng.randint(1, 100) * 1000,
    }


def make_orders(reference: date, members: pd.DataFrame,
                rng: random.Random, rules: dict) -> pd.DataFrame:
    """한 회원의 여러 주문과 주문이 없는 회원을 함께 만듭니다."""
    rows = []
    # M0007은 활동 회원입니다. 서로 다른 주문에 R02/R03 경계를 배치합니다.
    member_id = members.iloc[6]["회원ID"]
    for ordered in boundary_dates(reference, rules["R02"]):
        paid = ordered + timedelta(days=1)
        supplied = paid + timedelta(days=2)
        rows.append(make_order(len(rows) + 1, member_id, ordered, paid, supplied, rng))
    for paid in boundary_dates(reference, rules["R03"]):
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
            rows.append(make_order(len(rows) + 1, member["회원ID"], ordered, paid, supplied, rng))

    # 미결제 주문을 반드시 포함해 결제일이 빈 경우도 확인합니다.
    rows.append(make_order(len(rows) + 1, member_id, reference, None, None, rng))
    return pd.DataFrame(rows, columns=ORDER_COLUMNS)


def build_fake_db(reference: date, count: int = NUM_MEMBERS, seed: int = 42,
                  rules_path: str | Path = DEFAULT_RULES) -> tuple[pd.DataFrame, pd.DataFrame]:
    """같은 기준일·시드·설정으로 같은 회원 표와 주문 표를 반환합니다."""
    if count < MIN_MEMBERS:
        raise ValueError(f"경계 사례를 포함하려면 --count는 {MIN_MEMBERS} 이상이어야 합니다.")
    rules = {rule["id"]: rule for rule in load_rules(rules_path)}
    expected_columns = {"R01": "탈퇴일", "R02": "주문일", "R03": "결제일", "C01": "수신동의일"}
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
    return members, orders


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--date", type=date.fromisoformat, default=date.today(), help="검사 기준일 YYYY-MM-DD")
    parser.add_argument("--count", type=int, default=NUM_MEMBERS, help="회원 수 (최소 12명)")
    parser.add_argument("--seed", type=int, default=42)
    parser.add_argument("--rules", type=Path, default=DEFAULT_RULES)
    parser.add_argument("--output", type=Path, default=Path("fake_members.xlsx"), help="회원 엑셀 경로")
    parser.add_argument("--orders-output", type=Path, help="주문 엑셀 경로 (기본: 회원 파일 옆 fake_orders.xlsx)")
    args = parser.parse_args()
    orders_path = args.orders_output or args.output.with_name("fake_orders.xlsx")
    if len({args.output.resolve(), orders_path.resolve(), args.rules.resolve()}) != 3:
        parser.error("회원 파일, 주문 파일, 규칙 파일 경로는 서로 달라야 합니다.")
    try:
        members, orders = build_fake_db(args.date, args.count, args.seed, args.rules)
    except ValueError as error:
        parser.error(str(error))
    for frame, path, sheet in (
        (members, args.output, "회원 데이터"),
        (orders, orders_path, "주문 데이터"),
    ):
        path.parent.mkdir(parents=True, exist_ok=True)
        frame.to_excel(path, sheet_name=sheet, index=False)
    print(f"회원 {len(members)}명 → {args.output}")
    print(f"주문 {len(orders)}건 → {orders_path}")
    print(f"검사 기준일: {args.date} / seed: {args.seed}")


if __name__ == "__main__":
    main()
