"""판정과 날짜 점검 상태. 표와 엑셀에는 .value로 한글 값을 전달합니다."""

from enum import Enum


class RetentionStatus(str, Enum):
    DISPOSAL_REVIEW = "파기 검토"
    SEPARATE_STORAGE = "분리보관"
    KEEP = "유지"
    HOLD = "보류"


class DateStatus(str, Enum):
    REVIEW = "검토 대상"
    NOT_DUE = "기간 미도래"
    FUTURE = "미래 날짜"
    INVALID = "날짜 형식 오류"
    CALCULATION_ERROR = "날짜 계산 오류"


class ReviewStage(str, Enum):
    NOT_STARTED = "검토 시작 전"
    BEFORE = "기준일 전"
    DUE = "기준일 당일"
    OVERDUE = "기준일 경과"


class DisputeStatus(str, Enum):
    PROCESSING = "처리중"
    RECEIVED = "접수"
    IN_PROGRESS = "진행중"
    CLOSED = "처리완료"


class DisputeCheck(str, Enum):
    NO_COLUMN = "비교 불가 (열 없음)"
    MISSING = "입력 누락"
    INVALID = "입력 오류"
    MISMATCH = "불일치"
    MATCH = "일치"
    REVIEW = "확인 필요"
    NO_RECORD = "연결 기록 없음"
    NOT_APPLICABLE = "해당 없음"
    LINK_ERROR = "연결 오류"


class OrderStatus(str, Enum):
    UNPAID = "미결제"
    PAID = "결제완료"
    DELIVERED = "공급완료"


DATE_ISSUE_STATUSES = frozenset({
    DateStatus.FUTURE.value, DateStatus.INVALID.value, DateStatus.CALCULATION_ERROR.value,
})
OPEN_STATUSES = frozenset({
    DisputeStatus.PROCESSING.value, DisputeStatus.RECEIVED.value, DisputeStatus.IN_PROGRESS.value,
})
