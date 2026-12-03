import unittest
from pathlib import Path

from openpyxl import Workbook

from scripts.run_recon import preflight
from tests.test_report_writer import batch_data, save_and_load

from scripts.balance_reader import analyze_balance_structure, load_balance_table
from tests.helpers import as_stream


def stream_of(ws):
    return as_stream(ws.parent)


def make_double_header_with_merges():
    wb = Workbook()
    ws = wb.active
    ws.title = "余额表"
    ws.append(["科目余额表"])
    ws.append(["开始期间：2026年1期; 结束期间：2026年12期"])
    ws.append(["序号", "科目编码", "科目名称", "核算组织", "核算维度", "计量单位",
               "期初余额", None, "本期发生额", None, "期末余额", None])
    ws.append([None, None, None, None, None, None,
               "借方金额", "贷方金额", "借方金额", "贷方金额", "借方金额", "贷方金额"])
    for col in "ABCDEF":
        ws.merge_cells(f"{col}3:{col}4")
    ws.merge_cells("G3:H3")
    ws.merge_cells("I3:J3")
    ws.merge_cells("K3:L3")
    ws.append([1, "1122", "应收账款", "示例甲公司", None, None, 50, 0, 100, 50, 100, 0])
    return ws


def make_repeated_header(changed=False):
    wb = Workbook()
    ws = wb.active
    ws.title = "余额表"
    ws.append(["科目余额表"])
    ws.append(["开始期间：2026年1期; 结束期间：2026年12期"])
    ws.append(["序号", "科目编码", "科目名称", "核算组织", "核算维度", "计量单位",
               "期初余额", None, "本期发生额", None, "期末余额", None])
    ws.append([None, None, None, None, None, None,
               "借方金额", "贷方金额", "借方金额", "贷方金额", "借方金额", "贷方金额"])
    ws.append([1, "1122", "应收账款", "示例甲公司", None, None, 50, 0, 100, 50, 100, 0])
    ws.append([2, "1122", "应收账款", "示例甲公司", None, None, 0, 0, 0, 0, 25, 0])
    for _ in range(3):
        ws.append([None] * 12)
    ws.append(["序号", "科目编码", "科目名称" if not changed else "改名科目", "核算组织", "核算维度", "计量单位",
               "期初余额", None, "本期发生额", None, "期末余额", None])
    ws.append([None, None, None, None, None, None,
               "借方金额", "贷方金额", "借方金额", "贷方金额", "借方金额", "贷方金额"])
    ws.append([3, "1122", "应收账款", "示例甲公司", None, None, 0, 0, 0, 0, 25, 0])
    return ws


class BalanceStructureTests(unittest.TestCase):
    def test_merged_headers_keep_spans_and_amounts_are_read(self):
        ws = make_double_header_with_merges()
        structure = analyze_balance_structure(ws)
        self.assertIn("G3:H3", structure["merged_ranges"])
        self.assertEqual(structure["merged_ranges"]["G3:H3"]["rows"], 1)
        self.assertEqual(structure["merged_ranges"]["G3:H3"]["cols"], 2)
        self.assertEqual(structure["first_data_row"], 5)
        rows, meta = load_balance_table(stream_of(ws), company="示例甲公司")
        self.assertEqual(rows[0].ending_dr, 100)
        self.assertEqual(meta["structure"]["first_data_row"], 5)

    def test_identical_repeated_header_is_skipped_as_continuation(self):
        ws = make_repeated_header()
        structure = analyze_balance_structure(ws)
        self.assertIn(10, structure["repeated_headers"])
        self.assertIn(10, structure["continuation_rows"])
        self.assertIn(11, structure["continuation_rows"])
        rows, _ = load_balance_table(stream_of(ws), company="示例甲公司")
        self.assertEqual(len(rows), 3)
        self.assertEqual([row.src_row for row in rows], [5, 6, 12])

    def test_changed_repeated_header_stops_calculation(self):
        with self.assertRaisesRegex(ValueError, "结构冲突.*第 10 行"):
            load_balance_table(stream_of(make_repeated_header(changed=True)), company="示例甲公司")


class StructureSummaryTests(unittest.TestCase):
    def test_preflight_exposes_structure_summary(self):
        result = preflight(Path(__file__).parent / "fixtures" / "batch")
        self.assertEqual(len(result["files"]), 2)
        for file in result["files"]:
            structure = file["structure"]
            self.assertEqual(structure["header_type"], "single")
            self.assertEqual(structure["first_data_row"], 2)
            self.assertIn("boundary", structure)
            self.assertIn("merged_ranges", structure)
            self.assertIn("repeated_headers", structure)
            self.assertIn("warnings", structure)

    def test_data_checks_include_structure_summary(self):
        wb = save_and_load(batch_data())
        text = "\n".join(str(cell.value) for row in wb["04 数据校验"].iter_rows() for cell in row if cell.value)
        self.assertIn("结构识别摘要", text)
        self.assertIn("单行表头", text)
        self.assertIn("数据起始行", text)
        self.assertIn("合并区域", text)


if __name__ == "__main__":
    unittest.main()
