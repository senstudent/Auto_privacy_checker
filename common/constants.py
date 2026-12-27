"""입력 파일과 보고서를 연결하는 공통 이름. 보유기간 설정은 JSON에서 관리합니다."""

class Rule:
    WITHDRAWAL = "R01"
    ORDER = "R02"
    PAYMENT = "R03"
    DISPUTE = "R04"
    AD = "R05"
    CONSENT = "C01"
    NOTIFICATION = "C02"


class FileType:
    MEMBERS = "members"
    ORDERS = "orders"
    DISPUTES = "disputes"
    ADS = "ads"


class Column:
    MEMBER_ID = "회원ID"
    ORDER_ID = "주문ID"
    RECORD_ID = "기록ID"
    EVENT_ID = "이벤트ID"
    RULE_ID = "규칙 ID"
    STATUS = "상태"
    DECISION = "판정"
    REASON = "판정 사유"
    DISPUTE_STATUS = "처리상태"
    DISPUTE_FLAG = "분쟁진행여부"
    EXCEPTION = "보관예외사유"
    ORDER_STATUS = "주문상태"
    DISPUTE_CHECK = "분쟁 기록 일치 여부"


class Sheet:
    SUMMARY = "실행 요약"
    DECISIONS = "대상 판정"
    LEDGER = "파기 관리대장 초안"
    REVIEW = "검토 대상"
    ISSUES = "확인 필요"
    ALL = "전체 점검 결과"
    APPLICATION = "규칙 적용 현황"
    MASKED = "마스킹 결과"
    FILES = "파일별 요약"
    DETECTIONS = "열별 탐지 결과"
    MEMBERS = "회원 데이터"
    ORDERS = "주문 데이터"
    DISPUTES = "분쟁 기록"
    ADS = "광고 기록"


RULE_IDS = {
    FileType.MEMBERS: {Rule.WITHDRAWAL},
    FileType.ORDERS: {Rule.ORDER, Rule.PAYMENT},
    FileType.DISPUTES: {Rule.DISPUTE},
    FileType.ADS: {Rule.AD},
}
RETENTION_RULE_IDS = frozenset().union(*RULE_IDS.values())
CONSENT_RULE_IDS = frozenset({Rule.CONSENT, Rule.NOTIFICATION})
TRANSACTION_TYPES = frozenset({FileType.ORDERS, FileType.DISPUTES})
KEYS = {
    FileType.MEMBERS: Column.MEMBER_ID,
    FileType.ORDERS: Column.ORDER_ID,
    FileType.DISPUTES: Column.RECORD_ID,
    FileType.ADS: Column.RECORD_ID,
}
IDENTIFIER_COLUMNS = frozenset(KEYS.values())
