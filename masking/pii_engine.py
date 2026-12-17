"""표 안의 개인정보를 탐지하고 가립니다. 파일 입출력은 실행 모듈에서 담당합니다."""

import re

import pandas as pd


# 앞뒤에 숫자가 붙은 긴 번호의 일부를 개인정보로 잘못 잡지 않도록 합니다.
# 하이픈이 있는 형식과 숫자만 있는 형식을 모두 지원합니다.
PATTERNS = {
    "주민등록번호": re.compile(r"(?<!\d)(\d{6})-?([1-8])\d{6}(?!\d)"),
    "전화번호": re.compile(r"(?<!\d)(01[016789]|02|0[3-6]\d|070|080)-?(\d{3,4})-?(\d{4})(?!\d)"),
    "이메일": re.compile(r"([A-Za-z0-9._%+-]+)@([A-Za-z0-9.-]+\.[A-Za-z]{2,})"),
    "카드번호": re.compile(r"(?<!\d)(\d{4})-?(\d{4})-?(\d{4})-?(\d{4})(?!\d)"),
}

# 이름과 주소는 자유 문장에서 정확히 찾기 어려워 열 이름으로 구분합니다.
NAME_COLUMNS = frozenset({"이름", "주문자명", "수령인", "수령인명"})
ADDRESS_COLUMNS = frozenset({"주소", "배송주소", "배송지주소", "상세주소"})
# 회원·주문·분쟁·광고의 연결 키와 기록 식별자는 그대로 유지합니다.
IDENTIFIER_COLUMNS = frozenset({"회원ID", "주문ID", "기록ID"})
REPORT_COLUMNS = ["컬럼", "개인정보 종류", "탐지 건수"]


def mask_rrn(match: re.Match) -> str:
    """860327-2940265 → 860327-2******"""
    return f"{match.group(1)}-{match.group(2)}******"


def mask_phone(match: re.Match) -> str:
    """지역·통신망 번호를 남기고 나머지를 가립니다."""
    return f"{match.group(1)}-{'*' * len(match.group(2))}-{'*' * len(match.group(3))}"


def mask_email(match: re.Match) -> str:
    """계정 앞 두 글자와 도메인을 남기되, 짧은 계정도 일부는 가립니다."""
    account, domain = match.group(1), match.group(2)
    visible = min(2, len(account) - 1)
    return f"{account[:visible]}{'*' * (len(account) - visible)}@{domain}"


def mask_card(match: re.Match) -> str:
    """1234-5678-9012-3456 → 1234-****-****-3456"""
    return f"{match.group(1)}-****-****-{match.group(4)}"


MASKERS = {
    "주민등록번호": mask_rrn,
    "전화번호": mask_phone,
    "이메일": mask_email,
    "카드번호": mask_card,
}


def mask_name(value: str) -> str:
    """홍길동 → 홍*동, 김철 → 김*, 한 글자 이름 → *. 빈칸은 유지합니다."""
    if not value.strip():
        return value
    if len(value) == 1:
        return "*"
    if len(value) == 2:
        return value[0] + "*"
    return value[0] + "*" * (len(value) - 2) + value[-1]


def mask_address(value: str) -> str:
    """주소는 형식이 다양하므로 값 전체를 가립니다."""
    if not value.strip():
        return value
    return "*" * len(value)


def mask_personal_data(source: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    """원본을 변경하지 않고 마스킹 표와 열별 탐지 건수를 반환합니다.

    탐지 건수는 값의 개수가 아니라 해당 종류가 있는 셀 수입니다.
    한 메모에 전화번호가 두 개 있어도 전화번호 탐지는 한 건입니다.
    분쟁내용·처리결과·광고내용도 다른 일반 텍스트 열과 동일하게 검사합니다.
    이름·주소는 지정된 열에서만 처리하며, 다른 개인정보는 연결 키를 제외한
    모든 열에서 찾습니다. 형식의 일치 여부를 확인할 뿐 실제 유효성은 검사하지 않습니다.
    """
    masked = source.copy(deep=True)
    report = []
    for column in source.columns:
        if column in IDENTIFIER_COLUMNS:
            continue
        text = source[column].fillna("").astype(str)
        populated = text.str.strip().ne("")
        if column in NAME_COLUMNS or column in ADDRESS_COLUMNS:
            kind = "이름" if column in NAME_COLUMNS else "주소"
            masker = mask_name if kind == "이름" else mask_address
            count = int(populated.sum())
            if count:
                masked[column] = masked[column].astype(object)
                masked.loc[populated, column] = text.loc[populated].map(masker)
                report.append({"컬럼": column, "개인정보 종류": kind, "탐지 건수": count})
            continue
        for kind, pattern in PATTERNS.items():
            found = text.map(lambda value: bool(pattern.search(value)))
            count = int(found.sum())
            if not count:
                continue
            masked[column] = masked[column].astype(object)
            # 다른 종류를 먼저 가린 결과 위에 이어서 적용합니다.
            current = masked.loc[found, column].astype(str)
            masked.loc[found, column] = current.str.replace(pattern, MASKERS[kind], regex=True)
            report.append({"컬럼": column, "개인정보 종류": kind, "탐지 건수": count})
    return masked, pd.DataFrame(report, columns=REPORT_COLUMNS)
