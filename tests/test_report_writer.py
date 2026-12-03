import io
import unittest
from pathlib import Path

import openpyxl

from scripts.recon_lib import classify_pair, pair_reconcile
from scripts.run_recon import build
from scripts.report_writer import write_workbook
from tests.test_reconciliation import summary_row


FIXTURES = Path(__file__).parent / "fixtures"
SHEETS = [
    "00 结论总览", "01 待处理清单", "02 逐户核对", "03 科目构成",
    "04 数据校验", "05 计算明细", "06 来源追溯",
]


def save_and_load(data):
    stream = io.BytesIO()
    write_workbook(data, stream, data.get("tolerance", 0.01))
    stream.seek(0)
    return openpyxl.load_workbook(stream, data_only=False)


def batch_data(scope="ending"):
    return build(
        FIXTURES / "batch", {}, "2026-12-31", scope, 0.01, set(),
        nonstandard_confirmed=True,
    )


def empty_data():
    return {
        "directory": "示例目录", "period": "2026-12-31", "balance_scope": "ending",
        "tolerance": 0.01, "files": [], "metas": [], "rows": [],
        "names": ["示例甲公司", "示例乙公司"], "summary": [], "issues": [],
        "recon": [], "quality": "完整", "extra_roots": set(),
    }


class ReportWriterTests(unittest.TestCase):
    def test_empty_reconciliation_still_writes_seven_sheets(self):
        wb = save_and_load(empty_data())
        self.assertEqual(wb.sheetnames, SHEETS)
        self.assertIn("没有需要核查的往来差异", wb["00 结论总览"]["A5"].value)

    def test_formulas_and_complete_source_references_are_written(self):
        wb = save_and_load(batch_data())
        party = wb["06 来源追溯"]
        recon = wb["05 计算明细"]
        self.assertEqual(recon["A5"].value, "期末")
        self.assertEqual(recon["D5"].value, "金额相符")
        self.assertTrue(str(recon["E5"].value).startswith("=MAX(SUM("))
        self.assertEqual(recon["L5"].value, "=J5+K5")
        start = next(row for row in range(1, party.max_row + 1) if party.cell(row, 1).value == "完整来源明细行")
        end = next(row for row in range(start + 1, party.max_row + 1) if party.cell(row, 1).value == "公司层控制数")
        sources = [
            (party.cell(row, 5).value, party.cell(row, 6).value, party.cell(row, 7).value)
            for row in range(start + 2, end)
            if str(party.cell(row, 1).value or "").startswith("S")
        ]
        self.assertEqual(len(sources), 2)
        self.assertTrue(all(all(value is not None for value in source) for source in sources))
        self.assertTrue(all(str(source[0]).endswith(".xlsx") for source in sources))
        self.assertTrue(all(source[1] == "余额表" for source in sources))

    def test_limited_quality_cannot_claim_direct_elimination_basis(self):
        data = batch_data()
        data["quality"] = "受限"
        data["issues"].append({"kind": "ambiguous_party", "company": "示例甲公司", "raw_party": "歧义名称"})
        wb = save_and_load(data)
        text = "\n".join(str(cell.value) for row in wb["00 结论总览"].iter_rows() for cell in row if cell.value)
        self.assertIn("受限", text)
        self.assertNotIn("直接依据", text)

    def test_both_scopes_have_separate_rows_and_formula_columns(self):
        wb = save_and_load(batch_data("both"))
        recon = wb["05 计算明细"]
        self.assertEqual([recon["A5"].value, recon["A6"].value], ["期初", "期末"])
        self.assertIn("$I$", recon["E5"].value)
        self.assertIn("$L$", recon["E6"].value)
        self.assertEqual(recon["D5"].value, "金额差异")
        self.assertEqual(recon["D6"].value, "金额相符")

    def test_cross_subject_match_is_visible_in_recon_and_difference_sheet(self):
        a, b = "示例甲公司", "示例乙公司"
        summary = [
            summary_row(a, "1122", b, dr=100),
            summary_row(b, "2241", a, cr=100),
        ]
        recon = pair_reconcile(summary, known_companies={a, b})
        for pair in recon:
            pair.status, pair.message, pair.advice = classify_pair(pair)
        data = empty_data()
        data.update(summary=summary, recon=recon)
        wb = save_and_load(data)
        self.assertEqual(wb["05 计算明细"]["D5"].value, "金额相符、科目不同")
        self.assertEqual(wb["03 科目构成"]["B5"].value, "金额相符、科目不同")


if __name__ == "__main__":
    unittest.main()
