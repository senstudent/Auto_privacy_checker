"""프로젝트 기본 경로. 명령행에서 지정한 경로는 실행 위치를 기준으로 해석합니다."""

from pathlib import Path

from common.constants import RULE_IDS

BASE_DIR = Path(__file__).resolve().parent.parent
DEFAULT_RULES = BASE_DIR / "json" / "rules_application.json"
TEST_DATA_DIR = BASE_DIR / "test_data"
MASKED_DATA_DIR = BASE_DIR / "masked_data"
REVIEW_DATA_DIR = BASE_DIR / "review_data"
RETENTION_DATA_DIR = BASE_DIR / "retention_data"

RAW_FILES = {kind: TEST_DATA_DIR / f"fake_{kind}.xlsx" for kind in RULE_IDS}
MASKED_FILES = {kind: MASKED_DATA_DIR / f"masked_{kind}.xlsx" for kind in RULE_IDS}
DATE_REPORT = REVIEW_DATA_DIR / "date_report.xlsx"
DETECT_REPORT = MASKED_DATA_DIR / "detect_report.xlsx"
RETENTION_REPORT = RETENTION_DATA_DIR / "retention_report.xlsx"
INTEGRATED_REPORT = BASE_DIR / "report_data" / "integrated_report.xlsx"
