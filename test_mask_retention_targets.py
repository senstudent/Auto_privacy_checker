"""검토 대상만 선택해 마스킹하고 원본·기존 보고서를 보존하는지 확인합니다."""

from datetime import date
from pathlib import Path
import tempfile
import unittest

import pandas as pd

from date_engine import load_rules
from mask_retention_targets import run_target_masking, select_source_records, validate_paths


class RetentionTargetMaskingTests(unittest.TestCase):
    def setUp(self):
        self.reference = date(2026, 12, 16)
        self.rules = [rule for rule in load_rules() if rule["id"].startswith("R")]

    def test_r01_immediate_masking_without_affecting_other_member(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            source_path = root / "fake_members.xlsx"
            source = pd.DataFrame({
                "회원ID": ["M0001", "M0002", "M0003"],
                "이름": ["홍길동", "김철수", "이영희"],
                "탈퇴일": ["2026-12-16", "2026-12-17", ""],
                "전화번호": ["010-1234-5678"] * 3,
                "주소": ["서울 테스트로 123"] * 3,
            })
            source.to_excel(source_path, index=False)
            original = source_path.read_bytes()
            old_report = root / "date_report.xlsx"
            old_report.write_bytes(b"existing review report")
            output = root / "result"
            summary = run_target_masking([source_path], output, reference_date=self.reference)
            result = pd.read_excel(output / "retention_masked_members.xlsx", dtype=str)
            self.assertEqual(result["회원ID"].tolist(), ["M0001"])
            self.assertEqual(result.iloc[0]["이름"], "홍*동")
            self.assertEqual(result.iloc[0]["전화번호"], "010-****-****")
            self.assertEqual(set(result.iloc[0]["주소"]), {"*"})
            self.assertEqual(summary.iloc[0]["마스킹 대상 행 수"], 1)
            self.assertEqual(source_path.read_bytes(), original)
            self.assertEqual(old_report.read_bytes(), b"existing review report")

    def test_order_rules_must_all_be_satisfied_and_rows_are_not_joined_by_member(self):
        source = pd.DataFrame({
            "회원ID": ["M0001"] * 5,
            "주문ID": ["O1", "O2", "O3", "O4", "O5"],
            "주문일": ["2020-12-01", "2020-12-01", "2021-12-20", "2021-12-16", "2020-12-01"],
            "결제일": ["2020-12-02", "2024-12-02", "2021-12-20", "2021-12-16", ""],
        })
        targets, audit = select_source_records(source, self.rules, self.reference, "orders.xlsx")
        self.assertEqual(targets["주문ID"].tolist(), ["O1"])
        decisions = audit.set_index("주문ID")["판정"]
        self.assertEqual(decisions["O2"], "보류")
        self.assertEqual(decisions["O3"], "대상 아님")
        self.assertEqual(decisions["O4"], "대상 아님")
        self.assertEqual(decisions["O5"], "보류")
        # 만료일 다음 날에는 같은 날짜의 주문도 선택됩니다.
        after, _ = select_source_records(source.iloc[[3]], self.rules, date(2026, 12, 17), "orders.xlsx")
        self.assertEqual(after["주문ID"].tolist(), ["O4"])

    def test_dispute_completion_does_not_mean_privacy_completion(self):
        source = pd.DataFrame({
            "기록ID": ["D1", "D2", "D3", "D4"],
            "처리일": ["2022-01-01", "2022-01-01", "", "2026-02-30"],
            "처리상태": ["처리완료", "처리완료", "처리중", "처리완료"],
            "분쟁진행여부": ["N", "Y", "Y", "N"],
        })
        targets, audit = select_source_records(source, self.rules, self.reference, "disputes.xlsx")
        self.assertEqual(targets["기록ID"].tolist(), ["D1"])
        self.assertEqual(audit["판정"].tolist(), ["마스킹 대상", "보류", "대상 아님", "보류"])
        source.loc[0, "보관예외사유"] = "별도 보관 검토 중"
        targets, _ = select_source_records(source.fillna(""), self.rules, self.reference, "disputes.xlsx")
        self.assertTrue(targets.empty)

    def test_ads_without_personal_data_and_empty_results_are_reported(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            ads = root / "fake_ads.xlsx"
            pd.DataFrame({"기록ID": ["A1"], "광고일": ["2025-01-01"], "광고명": ["기획전"]}).to_excel(ads, index=False)
            recent = root / "recent.xlsx"
            pd.DataFrame({"회원ID": ["M1"], "탈퇴일": [""]}).to_excel(recent, index=False)
            output = root / "result"
            summary = run_target_masking([ads, recent], output, reference_date=self.reference)
            self.assertEqual(summary["마스킹 대상 행 수"].tolist(), [1, 0])
            self.assertEqual(summary["개인정보 변경 행 수"].tolist(), [0, 0])
            empty = pd.read_excel(output / "retention_masked_recent.xlsx")
            self.assertTrue(empty.empty)
            self.assertIn("회원ID", empty.columns)
            audit = pd.read_excel(output / "target_masking_report.xlsx", sheet_name="대상 판정")
            self.assertEqual(audit.iloc[0]["마스킹 결과"], "탐지된 개인정보 없음")

    def test_output_collisions_and_missing_inputs_do_not_overwrite_files(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            with self.assertRaises(ValueError):
                validate_paths([root / "fake_ads.xlsx", root / "ads.xlsx"], root / "result", root / "rules.json")
            with self.assertRaises(FileNotFoundError):
                run_target_masking([root / "missing.xlsx"], root / "result")
            self.assertFalse((root / "result").exists())


if __name__ == "__main__":
    unittest.main()
