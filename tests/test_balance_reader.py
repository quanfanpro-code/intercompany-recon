import unittest

from scripts.balance_reader import load_balance_table
from tests.helpers import (
    make_double_header_workbook,
    make_formula_without_cache,
    make_org_single_header_workbook,
    make_split_auxiliary_workbook,
    make_two_balance_sheets,
)


class BalanceReaderTests(unittest.TestCase):
    def test_split_auxiliary_single_header_reads_first_row(self):
        source = make_split_auxiliary_workbook()

        rows, meta = load_balance_table(
            source, company="示例甲公司", source_name="示例甲公司.xlsx"
        )

        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0].ending_dr, 100)
        self.assertEqual(rows[0].opening_dr, 50)
        self.assertEqual(rows[0].source.row, 2)
        self.assertEqual(rows[0].dims["客商"], "2002,示例乙公司")
        self.assertEqual(meta["period_label"], "累计发生额")

    def test_org_single_header_reads_first_data_row(self):
        rows, _ = load_balance_table(
            make_org_single_header_workbook(), source_name="示例甲公司.xlsx"
        )
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0].company, "示例甲公司")
        self.assertEqual(rows[0].source.row, 2)
        self.assertEqual(rows[0].dims["客商"], "2002,示例乙公司")

    def test_double_header_reads_first_data_row_after_both_headers(self):
        rows, _ = load_balance_table(
            make_double_header_workbook(), source_name="示例甲公司.xlsx"
        )
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0].level, "company")
        self.assertEqual(rows[0].source.row, 5)
        self.assertEqual(rows[0].ending_dr, 100)

    def test_non_numeric_amount_is_not_silently_zero(self):
        with self.assertRaisesRegex(
            ValueError, "示例甲公司.xlsx.*余额表.*第 2 行.*期末借方.*错误金额"
        ):
            load_balance_table(
                make_split_auxiliary_workbook(ending_debit="错误金额"),
                company="示例甲公司", source_name="示例甲公司.xlsx",
            )

    def test_formula_without_cached_value_requires_excel_recalculation(self):
        with self.assertRaisesRegex(ValueError, "重算并保存"):
            load_balance_table(
                make_formula_without_cache(),
                company="示例甲公司", source_name="示例甲公司.xlsx",
            )

    def test_multiple_balance_sheets_require_selection(self):
        with self.assertRaisesRegex(ValueError, "多个.*余额表"):
            load_balance_table(
                make_two_balance_sheets(),
                company="示例甲公司", source_name="示例甲公司.xlsx",
            )

    def test_split_auxiliary_requires_company_name(self):
        with self.assertRaisesRegex(ValueError, "无法确定公司"):
            load_balance_table(
                make_split_auxiliary_workbook(), source_name="示例甲公司.xlsx"
            )

    def test_company_name_is_inferred_from_generic_filename_parts(self):
        from scripts.balance_reader import infer_company_from_filename

        self.assertEqual(
            infer_company_from_filename("2026年_示例甲公司_科目余额表.xlsx"),
            "示例甲公司",
        )
        self.assertEqual(
            infer_company_from_filename("示例乙公司-科目余额表-2026.xlsx"),
            "示例乙公司",
        )


if __name__ == "__main__":
    unittest.main()
