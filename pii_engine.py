
import re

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
    """
    주민등록번호는 앞부분 6글자와 뒷부분 첫 글자만 남기고, 나머지는 별(*)로 바꿉니다.
    
    Args:
        m : 주민등록번호를 찾은 정규식 매치 객체
    
    Returns:
        str: 마스킹된 주민등록번호

    """
    return f"{m.group(1)}-{m.group(2)}******"


def mask_phone(m):  # 010-1234-5678 → 010-****-****
    """
    전화번호는 앞부분 3글자만 남기고, 나머지는 별(*)로 바꿉니다.
    
    Args:
        m : 전화번호를 찾은 정규식 매치 객체

    Returns:
        str: 마스킹된 전화번호

    """
    return f"{m.group(1)}-{'*' * len(m.group(2))}-{'*' * len(m.group(3))}"


def mask_email(m):  # hong123@example.com → ho*****@example.com
    """
    이메일은 앞부분 2글자만 남기고, 나머지는 별(*)로 바꿉니다.

    단, 앞부분이 2글자보다 짧으면 1글자만 남기고 나머지는 별(*)로 바꿉니다.

    Args:
        m : 이메일 주소를 찾은 정규식 매치 객체
    
    Returns:
        str: 마스킹된 이메일 주소

    """
    user = m.group(1)
    return f"{user[:2]}{'*' * max(len(user) - 2, 1)}@{m.group(2)}" #앞에서 2글자 자르고,나머지는 별(최소 1개) + @도메인

def mask_card(m): # 1234-1234-1234-1234 > 1234-****-****-1234
    """
    카드번호는 앞부분 4글자와 뒷부분 4글자만 남기고, 나머지는 별(*)로 바꿉니다.
    
    Args:
        m : 카드번호를 찾은 정규식 매치 객체

    Returns:
        str: 마스킹된 카드번호

    """
    return f"{m.group(1)}-****-****-{m.group(4)}"


MASKERS = {"주민등록번호": mask_rrn, "전화번호": mask_phone, "이메일": mask_email, "카드번호": mask_card}


def mask_name(name):  # 홍길동 → 홍*동, 김철 → 김*
    """
    이름은 첫 글자와 마지막 글자만 남기고, 나머지는 별(*)로 바꿉니다.
    
    Args:
        name (str): 이름 문자열
    
    Returns:
        str: 마스킹된 이름

    """
    name = str(name)
    if len(name) <= 2:
        return name[0] + "*"
    return name[0] + "*" * (len(name) - 2) + name[-1]

