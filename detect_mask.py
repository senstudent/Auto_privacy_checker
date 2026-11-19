"""
1단계: 엑셀 속 개인정보 탐지·마스킹기
- fake_members.xlsx의 모든 칸을 훑어 주민등록번호, 전화번호, 이메일, 카드번호를 찾습니다.
- 찾은 값은 가린(마스킹) 형태로 바꿔 새 파일로 저장합니다.
- 어느 컬럼에서 무엇이 몇 건 나왔는지 리포트를 만듭니다.

결과: masked_members.xlsx (마스킹된 명단), detect_report.xlsx (탐지 리포트)
실행: python detect_mask.py
"""

import re

import pandas as pd

INPUT_FILE = "fake_members.xlsx"
OUTPUT_FILE = "masked_members.xlsx"
REPORT_FILE = "detect_report.xlsx"

# ── 1. 찾을 패턴(정규식) 모음 ─────────────────────────────
# (?<!\d), (?!\d) : 앞뒤에 숫자가 더 붙어 있으면 무시 (긴 숫자 일부를 잘못 잡지 않도록)
PATTERNS = {
    "주민등록번호": re.compile(r"(?<!\d)(\d{6})-([1-8])\d{6}(?!\d)"),
    "전화번호": re.compile(r"(?<!\d)(0\d{1,2})-(\d{3,4})-(\d{4})(?!\d)"),
    "이메일": re.compile(r"([A-Za-z0-9._%+-]+)@([A-Za-z0-9.-]+\.[A-Za-z]{2,})"),
    "카드번호": re.compile(r"(?<!\d)(\d{4})-(\d{4})-(\d{4})-(\d{4})(?!\d)"),
}


# ── 2. 종류별 가리는 방법 ──────────────────────────────────
def mask_rrn(m):    # 860327-2940265 → 860327-2******
    return f"{m.group(1)}-{m.group(2)}******"


def mask_phone(m):  # 010-1234-5678 → 010-****-****
    return f"{m.group(1)}-{'*' * len(m.group(2))}-{'*' * len(m.group(3))}"


def mask_email(m):  # hong123@example.com → ho*****@example.com
    user = m.group(1)
    return f"{user[:2]}{'*' * max(len(user) - 2, 1)}@{m.group(2)}" #앞에서 2글자 자르고,나머지는 별(최소 1개) + @도메인

def mask_card(m): # 1234-1234-1234-1234 > 1234-****-****-1234
    return f"{m.group(1)}-****-****-{m.group(4)}"


MASKERS = {"주민등록번호": mask_rrn, "전화번호": mask_phone, "이메일": mask_email, "카드번호": mask_card}


def mask_name(name):  # 홍길동 → 홍*동, 김철 → 김*
    name = str(name)
    if len(name) <= 2:
        return name[0] + "*"
    return name[0] + "*" * (len(name) - 2) + name[-1]


# 이름은 패턴으로 찾기 어려워서, 컬럼 이름으로 지정해서 가립니다.
NAME_COLUMNS = ["이름"]


# ── 3. 실행 ───────────────────────────────────────────────
df = pd.read_excel(INPUT_FILE, dtype=str)   # 모든 칸을 글자로 읽기
masked = df.copy()
report = []   # (컬럼, 종류, 건수)를 모아 둘 목록

for col in df.columns:
    for kind, pattern in PATTERNS.items():
        # 이 컬럼에서 이 종류가 몇 칸에서 나왔는지 세기
        found = df[col].fillna("").apply(lambda v: bool(pattern.search(v)))
        count = int(found.sum())
        if count > 0:
            report.append({"컬럼": col, "개인정보 종류": kind, "탐지 건수": count})
            # 해당 칸들의 값만 가린 값으로 바꾸기
            masked[col] = masked[col].fillna("").str.replace(
                pattern, MASKERS[kind], regex=True
            )

for col in NAME_COLUMNS:
    if col in masked.columns:
        report.append({"컬럼": col, "개인정보 종류": "이름", "탐지 건수": int(df[col].notna().sum())})
        masked[col] = masked[col].dropna().apply(mask_name)

masked.to_excel(OUTPUT_FILE, index=False)
report_df = pd.DataFrame(report)
report_df.to_excel(REPORT_FILE, index=False)

# ── 4. 화면에 결과 보여주기 ───────────────────────────────
print("=== 탐지 리포트 ===")
print(report_df.to_string(index=False))
print(f"\n마스킹 전/후 비교 (앞 3명):")
cols = ["이름", "주민등록번호", "전화번호", "이메일", "메모"]
for i in range(3):
    print(f"  전: {df.loc[i, cols].tolist()}")
    print(f"  후: {masked.loc[i, cols].tolist()}\n")
print(f"저장 완료 → {OUTPUT_FILE}, {REPORT_FILE}")
