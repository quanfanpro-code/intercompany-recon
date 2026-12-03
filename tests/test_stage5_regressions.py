import unittest
from pathlib import Path

from scripts.recon_lib import classify_pair, pair_reconcile
from scripts.run_recon import ReconError, build, preflight
from tests.test_reconciliation import summary_row
from tests.test_report_writer import empty_data, save_and_load


FIXTURES = Path(__file__).parent / "fixtures"


class StageFiveRegressionTests(unittest.TestCase):
    def test_formula_nets_each_root_before_classifying_debit_or_credit(self):
        a, b = "示例甲公司", "示例乙公司"
        first = summary_row(a, "1221", b, dr=100)
        first.code = "122101"
        second = summary_row(a, "1221", b, cr=20)
        second.code = "122102"
        summary = [first, second, summary_row(b, "2241", a, cr=80)]
        recon = pair_reconcile(summary, known_companies={a, b})
        for pair in recon:
            pair.status, pair.message, pair.advice = classify_pair(pair)
        pair = recon[0]
        actual_claims = pair.left_claims if pair.left_co == a else pair.right_claims
        actual_debts = pair.left_debts if pair.left_co == a else pair.right_debts
        self.assertEqual(actual_claims, 80)
        self.assertEqual(actual_debts, 0)
        claim_cell = "E5" if pair.left_co == a else "G5"
        debt_cell = "F5" if pair.left_co == a else "H5"
        data = empty_data()
        data.update(summary=summary, recon=recon)
        wb = save_and_load(data)
        self.assertIn("MAX(SUM(", wb["03 关联往来核对表"][claim_cell].value)
        self.assertIn("MAX(-SUM(", wb["03 关联往来核对表"][debt_cell].value)

    def test_one_workbook_can_contain_multiple_group_companies(self):
        data = build(
            FIXTURES / "combined", {}, "2026-12-31", "ending", 0.01, set(),
            nonstandard_confirmed=True,
        )
        self.assertEqual(set(data["names"]), {"示例甲公司", "示例乙公司"})
        self.assertEqual(len(data["recon"]), 1)
        self.assertEqual(data["recon"][0].status, "金额相符")

    def test_conflicting_header_periods_are_rejected(self):
        with self.assertRaisesRegex(ReconError, "时点不一致"):
            build(
                FIXTURES / "period_mismatch", {}, "2026-12-31", "ending", 0.01, set(),
                nonstandard_confirmed=True,
            )

    def test_other_nonstandard_wanglai_name_is_surfaced(self):
        result = preflight(FIXTURES / "nonstandard_group", {})
        self.assertEqual(result["nonstandard_roots"], ["1223"])


if __name__ == "__main__":
    unittest.main()
