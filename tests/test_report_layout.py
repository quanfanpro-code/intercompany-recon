import unittest
from pathlib import Path

from scripts.balance_reader import FileInfo
from scripts.recon_lib import classify_pair, pair_reconcile
from scripts.report_writer import build_action_items, summarize_report
from tests.test_reconciliation import summary_row
from tests.test_report_writer import empty_data, save_and_load


def make_mixed_data():
    a, b, c, d, e, f, g, h, i, j, k = (
        "甲公司", "乙公司", "丙公司", "丁公司", "戊公司", "己公司",
        "庚公司", "辛公司", "壬公司", "癸公司", "子企业",
    )
    rows = [
        summary_row(a, "1122", b, dr=100), summary_row(b, "2202", a, cr=100),
        summary_row(c, "1122", d, dr=100), summary_row(d, "2241", c, cr=100),
        summary_row(e, "1122", f, dr=100), summary_row(e, "2241", f, cr=20),
        summary_row(f, "2202", e, cr=80),
        summary_row(g, "1122", h, dr=100), summary_row(h, "2202", g, cr=80),
        summary_row(i, "1122", i, dr=100, rel="self"),
        summary_row(j, "1122", k, dr=100),
    ]
    known = {a, b, c, d, e, f, g, h, i, j}
    recon = pair_reconcile(rows, known_companies=known)
    for pair in recon:
        pair.status, pair.message, pair.advice = classify_pair(pair)
    data = empty_data()
    data.update(
        names=[a, b, c, d, e, f, g, h, i, j, k], summary=rows, recon=recon,
        quality="受限",
        issues=[{"kind": "ambiguous_party", "company": a, "raw_party": "歧义单位", "candidates": [b, c]}],
    )
    return data


class ReportLayoutTests(unittest.TestCase):
    def test_action_items_exclude_pure_matches_and_keep_categories(self):
        items = build_action_items(make_mixed_data())
        self.assertNotIn("金额相符", {item["category"] for item in items})
        self.assertEqual({item["category"] for item in items}, {"需要处理", "科目关注", "资料问题"})
        self.assertEqual(len(items), 6)
        self.assertEqual(items[0]["category"], "需要处理")
        self.assertGreaterEqual(abs(items[0]["difference"]), abs(items[1]["difference"]))

    def test_summary_counts_and_limited_conclusion_are_consistent(self):
        summary = summarize_report(make_mixed_data())
        self.assertEqual(summary["total"], 6)
        self.assertEqual(summary["matched"], 1)
        self.assertEqual(summary["subject_attention"], 1)
        self.assertEqual(summary["needs_action"], 3)
        self.assertEqual(summary["data_issues"], 2)
        self.assertIn("受限", summary["conclusion"])

    def test_no_action_state_is_explicit(self):
        data = empty_data()
        self.assertEqual(build_action_items(data), [])
        self.assertIn("没有需要核查的往来差异", summarize_report(data)["conclusion"])


    def test_no_action_state_is_explicit(self):
        data = empty_data()
        self.assertEqual(build_action_items(data), [])
        self.assertIn("没有需要核查的往来差异", summarize_report(data)["conclusion"])
        wb = save_and_load(data)
        self.assertIn("没有需要处理", wb["01 待处理清单"]["A5"].value)

    def test_front_sheets_answer_result_and_next_action(self):
        wb = save_and_load(make_mixed_data())
        self.assertEqual(wb.sheetnames[:2], ["00 结论总览", "01 待处理清单"])
        self.assertIn("需要处理", wb["00 结论总览"]["A5"].value)
        self.assertLessEqual(wb["02 逐户核对"].max_column, 10)
        self.assertEqual(wb["00 结论总览"]["B7"].value, 6)
        self.assertEqual(wb["00 结论总览"]["B8"].value, 1)
        self.assertEqual(wb["00 结论总览"]["B9"].value, 1)
        self.assertEqual(wb["00 结论总览"]["B10"].value, 3)
        self.assertEqual(wb["00 结论总览"]["B11"].value, 2)

    def test_recon_is_partitioned_without_filtering(self):
        data = make_mixed_data()
        wb = save_and_load(data)
        ws = wb["02 逐户核对"]
        scope_rows = [row for row in range(5, ws.max_row + 1) if ws.cell(row, 1).value in ("期初", "期末")]
        self.assertEqual(len(scope_rows), len(data["recon"]))
        self.assertLessEqual(ws.max_column, 10)
        statuses = [ws.cell(row, 7).value for row in scope_rows]
        self.assertIn("金额差异", statuses)
        self.assertIn("金额相符、科目不同", statuses)
        self.assertIn("金额相符", statuses)

    def test_balance_cells_are_formulas_and_internal_links_exist(self):
        wb = save_and_load(make_mixed_data())
        ws = wb["02 逐户核对"]
        first = next(row for row in range(5, ws.max_row + 1) if ws.cell(row, 1).value in ("期初", "期末"))
        self.assertTrue(str(ws.cell(first, 4).value).startswith("="))
        self.assertTrue(str(ws.cell(first, 5).value).startswith("="))
        self.assertTrue(str(ws.cell(first, 6).value).startswith("="))
        action = wb["01 待处理清单"]
        links = [action.cell(row, 9).hyperlink for row in range(5, action.max_row + 1) if action.cell(row, 9).hyperlink]
        self.assertTrue(links)
        self.assertTrue(all(link.target.startswith("#") for link in links))


def make_many_sources_data(count):
    a, b = "示例甲公司", "示例乙公司"
    first = summary_row(a, "1122", b, dr=100)
    from scripts.balance_reader import SourceRef
    first.sources = [SourceRef("示例甲公司.xlsx", "余额表", row) for row in range(2, count + 2)]
    rows = [first, summary_row(b, "2202", a, cr=100)]
    recon = pair_reconcile(rows, known_companies={a, b})
    for pair in recon:
        pair.status, pair.message, pair.advice = classify_pair(pair)
    data = empty_data()
    data.update(summary=rows, recon=recon)
    return data


def max_cell_text_length(ws):
    return max(len(str(cell.value or "")) for row in ws.iter_rows() for cell in row)


def count_source_detail_rows(ws):
    start = next(row for row in range(1, ws.max_row + 1) if ws.cell(row, 1).value == "完整来源明细行")
    end = next(row for row in range(start + 1, ws.max_row + 1) if ws.cell(row, 1).value == "公司层控制数")
    return sum(str(ws.cell(row, 1).value or "").startswith("S") for row in range(start + 1, end))


def count_amount_rows(ws):
    start = next(row for row in range(1, ws.max_row + 1) if ws.cell(row, 1).value == "往来汇总金额行")
    end = next(row for row in range(start + 1, ws.max_row + 1) if ws.cell(row, 1).value == "完整来源明细行")
    return sum(str(ws.cell(row, 1).value or "").startswith("S") and bool(ws.cell(row, 2).value)
               for row in range(start + 1, end))


class ReportSourceLayoutTests(unittest.TestCase):
    def test_many_sources_are_complete_without_giant_cells_or_duplicate_amounts(self):
        wb = save_and_load(make_many_sources_data(1500))
        self.assertLess(max_cell_text_length(wb["06 来源追溯"]), 1000)
        self.assertEqual(count_source_detail_rows(wb["06 来源追溯"]), 1501)
        self.assertEqual(count_amount_rows(wb["06 来源追溯"]), 2)

    def test_pure_matches_are_excluded_from_subject_details(self):
        wb = save_and_load(make_mixed_data())
        ws = wb["03 科目构成"]
        statuses = [ws.cell(row, 2).value for row in range(5, ws.max_row + 1)]
        self.assertNotIn("金额相符", statuses)
        self.assertIn("金额相符、科目不同", statuses)

    def test_file_statuses_are_chinese(self):
        data = make_mixed_data()
        data["files"] = [
            FileInfo(Path("示例甲.xlsx"), "示例甲公司", "hash-a", status="pending"),
            FileInfo(Path("示例乙.xlsx"), "示例乙公司", "hash-b", status="duplicate"),
        ]
        wb = save_and_load(data)
        text = "\n".join(str(cell.value) for row in wb["04 数据校验"].iter_rows() for cell in row if cell.value)
        self.assertNotIn("pending", text)
        self.assertIn("待核对", text)
        self.assertIn("内容重复", text)

    def test_front_sheets_print_on_one_page_width(self):
        wb = save_and_load(make_mixed_data())
        for name in ("00 结论总览", "01 待处理清单", "02 逐户核对"):
            ws = wb[name]
            self.assertEqual(ws.page_setup.orientation, "landscape")
            self.assertEqual(ws.page_setup.fitToWidth, 1)
            self.assertTrue(ws.sheet_properties.pageSetUpPr.fitToPage)

    def test_issue_link_targets_exact_source_detail(self):
        from scripts.balance_reader import SourceRef
        source = SourceRef("示例甲公司.xlsx", "余额表", 42)
        row = summary_row("示例甲公司", "2241", "", cr=100, rel="unknown")
        row.party = ""
        row.sources = [source]
        data = empty_data()
        data.update(
            summary=[row],
            issues=[{"kind": "no_party", "company": row.company, "code": row.code,
                     "ending_net": -100, "sources": [source]}],
        )
        wb = save_and_load(data)
        ws = wb["06 来源追溯"]
        expected = next(row for row in range(1, ws.max_row + 1)
                        if ws.cell(row, 5).value == source.file and ws.cell(row, 7).value == source.row)
        links = [wb["01 待处理清单"].cell(row, 9).hyperlink.target
                 for row in range(5, wb["01 待处理清单"].max_row + 1)
                 if wb["01 待处理清单"].cell(row, 9).hyperlink]
        self.assertIn(f"#'06 来源追溯'!A{expected}", links)

    def test_all_internal_links_have_existing_targets(self):
        wb = save_and_load(make_mixed_data())
        links = []
        for ws in wb.worksheets:
            for row in ws.iter_rows():
                for cell in row:
                    if cell.hyperlink:
                        links.append(cell.hyperlink.target)
        self.assertTrue(links)
        for target in links:
            self.assertTrue(target.startswith("#'"))
            sheet = target.split("'")[1]
            self.assertIn(sheet, wb.sheetnames)


if __name__ == "__main__":
    unittest.main()
