import unittest

from scripts.balance_reader import SourceRef
from scripts.recon_lib import PartySummary, classify_pair, pair_reconcile


A = "示例甲公司"
B = "示例乙公司"


def summary_row(company, root, party, dr=0, cr=0, opening_dr=None, opening_cr=None, rel="internal"):
    return PartySummary(
        company=company, code=f"{root}01", name=root, party_code="2002",
        party=party, raw_party=party, rel=rel, root=root,
        opening_dr=dr / 2 if opening_dr is None else opening_dr,
        opening_cr=cr / 2 if opening_cr is None else opening_cr,
        ending_dr=dr, ending_cr=cr,
        sources=[SourceRef(f"{company}.xlsx", "余额表", 5)],
    )


def reconcile(rows, balance_type="ending", known=None):
    pairs = pair_reconcile(rows, balance_type=balance_type, known_companies=known)
    for pair in pairs:
        pair.status, pair.message, pair.advice = classify_pair(pair)
    return pairs


class ReconciliationTests(unittest.TestCase):
    def test_same_subject_amounts_match(self):
        pairs = reconcile([
            summary_row(A, "1122", B, dr=100),
            summary_row(B, "2202", A, cr=100),
        ])
        self.assertEqual(len(pairs), 1)
        self.assertEqual(pairs[0].status, "金额相符")
        self.assertEqual(pairs[0].direct_matched, 100)
        self.assertEqual(pairs[0].net_difference, 0)

    def test_receivable_matches_other_payable_across_subjects(self):
        pairs = reconcile([
            summary_row(A, "1122", B, dr=100),
            summary_row(B, "2241", A, cr=100),
        ])
        self.assertEqual(len(pairs), 1)
        self.assertEqual(pairs[0].status, "金额相符、科目不同")
        self.assertEqual(pairs[0].direct_matched, 100)
        self.assertNotEqual(pairs[0].status, "真正单边挂账")

    def test_internal_offset_produces_only_net_match(self):
        pairs = reconcile([
            summary_row(A, "1122", B, dr=100),
            summary_row(A, "2241", B, cr=20),
            summary_row(B, "2202", A, cr=80),
        ])
        self.assertEqual(pairs[0].status, "仅净额相符")
        self.assertEqual(pairs[0].direct_matched, 80)
        self.assertEqual(pairs[0].gross_claims, 100)
        self.assertEqual(pairs[0].net_difference, 0)

    def test_zero_net_does_not_hide_unilateral_gross_balances(self):
        pairs = reconcile([
            summary_row(A, "1122", B, dr=100),
            summary_row(A, "2241", B, cr=100),
        ], known={A, B})
        self.assertEqual(len(pairs), 1)
        self.assertEqual(pairs[0].status, "真正单边挂账")
        self.assertEqual(pairs[0].direct_matched, 0)
        self.assertEqual(pairs[0].gross_claims, 100)

    def test_both_companies_recording_claims_is_direction_anomaly(self):
        pairs = reconcile([
            summary_row(A, "1122", B, dr=100),
            summary_row(B, "1221", A, dr=80),
        ])
        self.assertEqual(pairs[0].status, "方向异常")

    def test_missing_counterparty_file_is_not_true_unilateral(self):
        rows = [summary_row(A, "1122", B, dr=100)]
        self.assertEqual(reconcile(rows, known={A})[0].status, "对手方资料待补")
        self.assertEqual(reconcile(rows, known={A, B})[0].status, "真正单边挂账")

    def test_opening_and_ending_are_independent(self):
        rows = [
            summary_row(A, "1122", B, dr=100, opening_dr=50),
            summary_row(B, "2202", A, cr=100, opening_cr=40),
        ]
        opening = reconcile(rows, balance_type="opening")[0]
        ending = reconcile(rows, balance_type="ending")[0]
        self.assertEqual(opening.status, "金额差异")
        self.assertEqual(opening.net_difference, 10)
        self.assertEqual(ending.status, "金额相符")
        self.assertEqual(opening.balance_type, "opening")
        self.assertEqual(ending.balance_type, "ending")

    def test_tolerance_boundary(self):
        within = reconcile([
            summary_row(A, "1122", B, dr=100),
            summary_row(B, "2202", A, cr=99.995),
        ])
        outside = reconcile([
            summary_row(A, "1122", B, dr=100),
            summary_row(B, "2202", A, cr=99.98),
        ])
        self.assertEqual(within[0].status, "金额相符")
        self.assertEqual(outside[0].status, "金额差异")

    def test_self_is_listed_once(self):
        pairs = reconcile([summary_row(A, "1122", A, dr=100, rel="self")])
        self.assertEqual(len(pairs), 1)
        self.assertEqual(pairs[0].status, "自挂自")
        self.assertEqual(pairs[0].asset_co, A)
        self.assertEqual(pairs[0].liab_co, A)

    def test_external_rows_do_not_enter_pairing(self):
        self.assertEqual(reconcile([summary_row(A, "1122", "外部公司", dr=100, rel="external")]), [])


if __name__ == "__main__":
    unittest.main()
