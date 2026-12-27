"""점검 보고서에 표시하는 판정 사유와 보관 예외 문구."""

# 가짜 데이터의 시험 사례이자 보고서에 그대로 표시할 수 있는 사유입니다.
KNOWN_REASONS = ("소송 진행 중", "수사기관 자료 요청", "환불 정산 미완료")


class RetentionReason:
    OTHER_EXCEPTION = "기타 보관 예외 (원본 확인 필요)"
    FLAG_MISSING = "분쟁진행여부 누락"
    FLAG_INVALID = "분쟁진행여부 입력 오류 (Y/N 확인)"
    UNFLAGGED_DISPUTE = "주문은 N이나 진행 중인 분쟁이 있음"
    OPEN_DISPUTE = "진행 중인 분쟁"
    CHECK_DISPUTE = "분쟁 처리상태 확인 필요"
    NO_DISPUTE_RECORD = "주문은 Y이나 연결된 분쟁 기록 없음"
    ALL_DISPUTES_CLOSED = "주문은 Y이나 연결된 분쟁이 모두 처리완료"
    FLAGGED = "진행 중인 분쟁이 표시된 기록"
    MEMBER_LINK = "회원ID 연결 확인 필요"
    ORDER_MISMATCH = "주문ID 또는 주문의 회원ID 불일치"
    INVALID_STATUS = "분쟁 처리상태 오류"
    MISSING_STATUS = "분쟁 처리상태 누락"
    ORDER_LINK = "주문·분쟁 연결 확인 필요"
    RELATED_DISPUTE = "연결된 분쟁 확인 필요"
    DATE_ERROR = "기준 날짜 또는 날짜 계산 확인 필요"
    ACTIVE_MEMBER = "탈퇴일이 없는 회원"
    WITHDRAWN = "탈퇴 회원 정보 (시연 기준상 별도 보존 근거 없음)"
    REVIEW_NOT_STARTED = "검토 시작일 전"
    ONGOING_AD = "게시종료일과 광고일이 없는 광고"
    MISSING_DATE = "보유기간 계산에 필요한 날짜 누락"
    MEMBER_STATUS = "회원 상태 확인 필요"
    ALL_PERIODS_EXPIRED = "모든 보유기간 충족"
    PARTIAL_PERIODS_EXPIRED = "같은 기록의 일부 보유기간만 충족"
    ARCHIVE_TRANSACTION = "탈퇴 회원의 보유기간이 남은 기록"
    PERIOD_NOT_EXPIRED = "보유기간 미충족"
    RELATED_RECORD = "연결된 주문 또는 분쟁 확인 필요"
