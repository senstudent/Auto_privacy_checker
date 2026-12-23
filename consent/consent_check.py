from pathlib import Path

import pandas as pd

from date.date_engine import check_dates, load_rules

CHECK_DATE = "2026-12-17"                          # 검사 기준일
OUTPUT = Path("review_data/consent_report.xlsx")   # 결과 파일

# 1단계: 광고에 동의했고 탈퇴하지 않은 회원 고르기
members = pd.read_excel("test_data/fake_members.xlsx")
agreed = members["광고수신동의"] == "Y"
active = members["탈퇴일"].isna()
targets = members[agreed & active]

# 2단계: 수신동의 규칙(C01)으로 2년, 4년, 6년... 차례를 모두 점검하기
consent_rules = [rule for rule in load_rules() if rule["id"] == "C01"]
results = []
for cycle in range(1, 11):
    results.append(check_dates(targets, consent_rules, CHECK_DATE, cycle=cycle))
result = pd.concat(results)

# 3단계: 안내가 시작된 차례 중 가장 최근 것만 회원마다 한 줄씩 남기기
started = result[result["상태"] == "검토 대상"]
latest = started.drop_duplicates("회원ID", keep="last").copy()

# 검토 단계를 알아보기 쉬운 판정으로 바꾸기
latest["판정"] = latest["검토 단계"].map({
    "기준일 전": "안내 대상",
    "기준일 당일": "안내 대상",
    "기준일 경과": "확인 필요",   # 안내 기록이 없어 위반으로 단정하지 않음
})

# 엑셀로 저장하기
columns = ["회원ID", "기준 날짜", "주기", "검토 시작일", "처리 기준일",
           "기준일까지 남은 일수", "판정", "근거"]
OUTPUT.parent.mkdir(exist_ok=True)
latest[columns].sort_values("회원ID").to_excel(OUTPUT, index=False)

print(latest["판정"].value_counts())
print("저장:", OUTPUT)