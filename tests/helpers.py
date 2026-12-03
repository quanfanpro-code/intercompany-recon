import io

import openpyxl
from openpyxl import Workbook


def as_stream(wb):
    stream = io.BytesIO()
    wb.save(stream)
    stream.seek(0)
    return stream


def make_split_auxiliary_workbook(ending_debit="100", ending_credit="0"):
    wb = Workbook()
    ws = wb.active
    ws.title = "余额表"
    ws.append([
        "科目编码", "科目名称", "辅助核算编码", "辅助核算名称",
        "期初余额(借方)", "期初余额(贷方)",
        "累计发生额(借方)", "累计发生额(贷方)",
        "期末余额(借方)", "期末余额(贷方)", "科目级次",
    ])
    ws.append([
        "1122", "应收账款", "2002", "示例乙公司",
        "50", "0", "100", "50", ending_debit, ending_credit, None,
    ])
    return as_stream(wb)


def make_org_single_header_workbook():
    wb = Workbook()
    ws = wb.active
    ws.title = "余额表"
    ws.append([
        "科目编码", "科目名称", "核算组织", "核算维度",
        "期初余额借方金额", "期初余额贷方金额",
        "本期发生额借方金额", "本期发生额贷方金额",
        "期末余额借方金额", "期末余额贷方金额",
    ])
    ws.append([
        "1122", "应收账款", "示例甲公司", "客商:2002,示例乙公司",
        50, 0, 100, 50, 100, 0,
    ])
    return as_stream(wb)


def make_double_header_workbook():
    wb = Workbook()
    ws = wb.active
    ws.title = "余额表"
    ws.append(["科目余额表"])
    ws.append(["开始期间：2026年1期; 结束期间：2026年12期"])
    ws.append([
        "序号", "科目编码", "科目名称", "核算组织", "核算维度", "计量单位",
        "期初余额", None, "本期发生额", None, "期末余额", None,
    ])
    ws.append([
        None, None, None, None, None, None,
        "借方金额", "贷方金额", "借方金额", "贷方金额", "借方金额", "贷方金额",
    ])
    ws.append([1, "1122", "应收账款", "示例甲公司", None, None, 50, 0, 100, 50, 100, 0])
    return as_stream(wb)


def make_formula_without_cache():
    wb = openpyxl.load_workbook(make_split_auxiliary_workbook())
    wb.active["I2"] = "=50*2"
    return as_stream(wb)


def make_two_balance_sheets():
    wb = openpyxl.load_workbook(make_split_auxiliary_workbook())
    copied = wb.copy_worksheet(wb.active)
    copied.title = "另一张余额表"
    return as_stream(wb)
