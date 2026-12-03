import unittest

from scripts.balance_reader import BalanceRow, SourceRef
import scripts.recon_lib as lib


A = "示例甲资产管理有限公司"
B = "示例乙资产管理有限公司"


def make_row(company, code, name, party="", dr=100, cr=0, level="detail", row=5):
    dims = {"客商": f"2002,{party}"} if party else {}
    return BalanceRow(
        company=company, code=code, name=name, dims=dims,
        dim_raw=f"客商:2002,{party}" if party else "", level=level,
        opening_dr=dr / 2, opening_cr=cr / 2, ending_dr=dr, ending_cr=cr,
        source=SourceRef(f"{company}.xlsx", "余额表", row),
    )


class ScopeAndPartyTests(unittest.TestCase):
    def test_default_scope_has_six_groups_and_excludes_bills_and_internal(self):
        roots = lib.default_roots()
        self.assertTrue({"1122", "2202", "1221", "2241", "1123", "2203", "1481", "2205", "1131", "2232", "1132", "2231"} <= roots)
        self.assertNotIn("1121", roots)
        self.assertNotIn("2201", roots)
        self.assertNotIn("1222", roots)

    def test_contract_name_is_recognized_when_code_is_not_standard(self):
        row = make_row(A, "9999", "合同资产", B)
        summary, _ = lib.build_party_summary([row], lib.PartyResolver([A, B]))
        self.assertEqual(len(summary), 1)
        self.assertEqual(summary[0].root, "1481")

    def test_bad_debt_provision_is_not_other_receivable(self):
        row = make_row(A, "12310203", "坏账准备_个别认定_其他应收款坏账准备", B)
        summary, _ = lib.build_party_summary([row], lib.PartyResolver([A, B]))
        self.assertEqual(summary, [])

    def test_alias_returns_canonical_name(self):
        resolver = lib.PartyResolver([A, B], aliases={"示例乙资产管理": B})
        relation, canonical, candidates = resolver.resolve("2002", "示例乙资产管理")
        self.assertEqual(relation, "internal")
        self.assertEqual(canonical, B)
        self.assertEqual(candidates, [B])

    def test_exact_name_wins_and_ambiguous_norm_returns_all_candidates(self):
        north = "四川示例资产管理有限公司"
        south = "成都示例资产管理有限公司"
        resolver = lib.PartyResolver([north, south])
        _, exact, _ = resolver.resolve("", south)
        relation, canonical, candidates = resolver.resolve("", "示例资产管理")
        self.assertEqual(exact, south)
        self.assertEqual(relation, "ambiguous")
        self.assertEqual(canonical, "")
        self.assertEqual(set(candidates), {north, south})

    def test_self_is_identified_against_current_company(self):
        relation, canonical, _ = lib.PartyResolver([A, B]).resolve("2001", A, company=A)
        self.assertEqual(relation, "self")
        self.assertEqual(canonical, A)

    def test_summary_uses_canonical_party_and_preserves_source(self):
        resolver = lib.PartyResolver([A, B], aliases={"乙简称": B})
        row = make_row(A, "1122", "应收账款", "乙简称")
        summary, _ = lib.build_party_summary([row], resolver)
        self.assertEqual(len(summary), 1)
        self.assertEqual(summary[0].party, B)
        self.assertEqual(summary[0].raw_party, "乙简称")
        self.assertEqual(summary[0].sources, [row.source])
        self.assertEqual(summary[0].opening_dr, 50)
        self.assertEqual(summary[0].ending_dr, 100)

    def test_internal_account_requires_explicit_confirmation(self):
        row = make_row(A, "1222", "内部往来", B)
        without, _ = lib.build_party_summary([row], lib.PartyResolver([A, B]))
        with_internal, _ = lib.build_party_summary([row], lib.PartyResolver([A, B]), extra_roots={"1222"})
        self.assertEqual(without, [])
        self.assertEqual(len(with_internal), 1)

    def test_parent_and_detail_are_counted_once_and_residual_is_visible(self):
        parent = make_row(A, "1221", "其他应收款", dr=100, level="company", row=4)
        detail = make_row(A, "122101", "其他应收款_单位", B, dr=60, row=5)
        summary, issues = lib.build_party_summary([parent, detail], lib.PartyResolver([A, B]))
        self.assertEqual(round(sum(x.ending_dr - x.ending_cr for x in summary), 2), 100)
        known = next(x for x in summary if x.rel == "internal")
        blind = next(x for x in summary if x.rel == "unknown")
        self.assertEqual(known.ending_dr, 60)
        self.assertEqual(blind.ending_dr, 40)
        self.assertEqual(blind.root, "1221")
        self.assertEqual(issues[0]["ending_net"], 40)
        self.assertIn(parent.source, blind.sources)


if __name__ == "__main__":
    unittest.main()
