"""
1단계: 엑셀 속 개인정보 탐지·마스킹기
- fake_members.xlsx의 모든 칸을 훑어 주민등록번호, 전화번호, 이메일, 카드번호를 찾습니다.
- 찾은 값은 가린(마스킹) 형태로 바꿔 새 파일로 저장합니다.
- 어느 컬럼에서 무엇이 몇 건 나왔는지 리포트를 만듭니다.

결과: masked_members.xlsx (마스킹된 명단), detect_report.xlsx (탐지 리포트)
실행: python detect_mask.py
"""

import pandas as pd

from pii_engine import INPUT_FILE, OUTPUT_FILE, REPORT_FILE, PATTERNS, MASKERS, mask_name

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
