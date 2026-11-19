"""
0단계: 가짜 회원 DB 만들기
- 실제 개인정보 대신 Faker로 만든 가짜 데이터를 사용합니다.
- 결과: fake_members.xlsx (네 개 프로젝트가 공통으로 사용)

실행 전 설치:  pip install pandas faker openpyxl
실행:          python make_fake_db.py
"""

import random
from datetime import timedelta

import pandas as pd
from faker import Faker

fake = Faker("ko_KR")   # 한국어 가짜 데이터
Faker.seed(42)          # 실행할 때마다 같은 결과가 나오도록 고정
random.seed(42)

NUM_MEMBERS = 100       # 만들 회원 수

rows = []
for i in range(1, NUM_MEMBERS + 1):
    # 가입일: 최근 5년 안의 아무 날짜
    join_date = fake.date_between(start_date="-5y", end_date="-30d")

    # 탈퇴일: 30% 정도만 탈퇴한 회원으로 설정
    if random.random() < 0.3:
        leave_date = fake.date_between(start_date=join_date, end_date="today")
    else:
        leave_date = None

    # 광고 수신동의: 60% 정도만 동의, 동의일은 가입일 이후
    agreed = random.random() < 0.6
    agree_date = (
        fake.date_between(start_date=join_date, end_date="today") if agreed else None
    )

    # 메모: 가끔 개인정보가 섞여 들어간 자유 입력 칸 (1번 탐지 연습용)
    memo_options = [
        "",
        "배송 전 연락 요망",
        f"보호자 연락처 {fake.phone_number()}",
        f"세금계산서 메일 {fake.email()}",
        "VIP 고객",
    ]

    rows.append({
        "회원ID": f"M{i:04d}",
        "이름": fake.name(),
        "주민등록번호": fake.ssn(),
        "전화번호": fake.phone_number(),
        "이메일": fake.email(),
        "주소": fake.address(),
        "가입일": join_date,
        "탈퇴일": leave_date,
        "광고수신동의": "Y" if agreed else "N",
        "수신동의일": agree_date,
        "메모": random.choice(memo_options),
    })

df = pd.DataFrame(rows)
df.to_excel("fake_members.xlsx", index=False)

print(f"완료! 회원 {len(df)}명 → fake_members.xlsx")
print(df.head())
