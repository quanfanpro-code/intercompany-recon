import unittest
from pathlib import Path
from unittest import mock

from scripts.balance_reader import inventory_files
from scripts.run_recon import ReconError, build, validate_batch, validate_output_path


FIXTURES = Path(__file__).parent / "fixtures"


class WorkflowSafetyTests(unittest.TestCase):
    def test_inventory_is_top_level_and_marks_duplicate_content(self):
        files = inventory_files(FIXTURES / "inventory")
        self.assertEqual(len(files), 3)
        self.assertEqual(sum(item.status == "duplicate" for item in files), 2)
        self.assertEqual(sum(item.status == "pending" for item in files), 1)
        self.assertFalse(any("临时" in item.path.name or "不读取" in item.path.name for item in files))

    def test_duplicate_content_blocks_batch(self):
        files = inventory_files(FIXTURES / "inventory")
        with self.assertRaisesRegex(ReconError, "重复"):
            validate_batch(files, "2026-12-31", "ending")

    def test_period_and_balance_scope_must_be_explicit(self):
        file = next(item for item in inventory_files(FIXTURES / "inventory") if item.status == "pending")
        with self.assertRaisesRegex(ReconError, "同一时点"):
            validate_batch([file], "", "ending")
        with self.assertRaisesRegex(ReconError, "余额口径"):
            validate_batch([file], "2026-12-31", "")

    def test_same_input_and_output_is_rejected(self):
        source = Path("目录/示例甲公司.xlsx")
        with self.assertRaisesRegex(ReconError, "不能覆盖.*源余额表"):
            validate_output_path(source, [source])

    def test_existing_output_requires_a_new_name(self):
        with mock.patch.object(Path, "exists", return_value=True):
            with self.assertRaisesRegex(ReconError, "已存在"):
                validate_output_path(Path("目录/已有报告.xlsx"), [])

    def test_build_both_scopes_produces_independent_results(self):
        data = build(
            FIXTURES / "batch", {}, "2026-12-31", "both", 0.01, set(),
            nonstandard_confirmed=True,
        )
        self.assertEqual(len(data["recon"]), 2)
        statuses = {item.balance_type: item.status for item in data["recon"]}
        self.assertEqual(statuses, {"opening": "金额差异", "ending": "金额相符"})
        self.assertEqual(data["quality"], "完整")

    def test_same_company_multiple_files_is_rejected(self):
        mapping = {
            "2026年_示例甲公司_科目余额表.xlsx": "同一家公司",
            "2026年_示例乙公司_科目余额表.xlsx": "同一家公司",
        }
        with self.assertRaisesRegex(ReconError, "同一公司"):
            build(
                FIXTURES / "batch", mapping, "2026-12-31", "ending", 0.01, set(),
                nonstandard_confirmed=True,
            )

    def test_nonstandard_internal_account_requires_confirmation(self):
        with self.assertRaisesRegex(ReconError, "非标准.*确认"):
            build(
                FIXTURES / "nonstandard", {}, "2026-12-31", "ending", 0.01, set(),
                nonstandard_confirmed=False,
            )


if __name__ == "__main__":
    unittest.main()
