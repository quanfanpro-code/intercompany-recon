from __future__ import annotations

from collections import Counter, defaultdict
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


SHEET_NAMES = [
    "00 说明", "01 往来汇总表", "02 科目余额汇总表",
    "03 关联往来核对表", "04 差异明细", "05 抵销汇总", "06 数据校验",
]
FONT = "微软雅黑"
MONEY = "#,##0.00;[Red]-#,##0.00"
HEADER_FILL = PatternFill("solid", fgColor="1F3864")
SUB_FILL = PatternFill("solid", fgColor="D9E2F3")
STATUS_LABELS = {"opening": "期初", "ending": "期末"}
SCOPE_LABELS = {"opening": "只核对期初", "ending": "只核对期末", "both": "同时核对期初和期末"}


def _title(ws, text: str, subtitle: str, span: int):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=span)
    ws.cell(1, 1, text).font = Font(name=FONT, size=15, bold=True, color="1F3864")
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=span)
    ws.cell(2, 1, subtitle).font = Font(name=FONT, size=9, color="595959")
    ws.cell(2, 1).alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[2].height = 30


def _header(ws, labels: list[str], row: int = 4):
    for col, label in enumerate(labels, 1):
        cell = ws.cell(row, col, label)
        cell.font = Font(name=FONT, size=9, bold=True, color="FFFFFF")
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 30


def _money(ws, row: int, col: int, value):
    cell = ws.cell(row, col, value)
    cell.number_format = MONEY
    cell.font = Font(name="宋体", size=10)
    return cell


def _finish(ws, widths: dict[int, float], last_row: int, last_col: int):
    for col, width in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = width
    if last_row >= 5:
        ws.auto_filter.ref = f"A4:{get_column_letter(last_col)}{last_row}"
    ws.freeze_panes = "A5"


def _source_text(sources) -> str:
    return "；".join(f"{source.file}｜{source.sheet}｜第{source.row}行" for source in sources)


def _write_summary(wb, data):
    ws = wb["01 往来汇总表"]
    labels = [
        "公司", "规范对方单位", "原始对方名称", "一级科目", "明细科目", "关联属性",
        "期初借方", "期初贷方", "期初净额", "期末借方", "期末贷方", "期末净额",
        "源文件", "工作表", "源行号",
    ]
    _title(ws, "往来汇总表", "所有金额保留完整来源；净额统一为借方减贷方。", len(labels))
    _header(ws, labels)
    rows = sorted(data["summary"], key=lambda item: (
        item.company, item.party, item.root, item.code, item.raw_party, item.rel
    ))
    ranges = defaultdict(list)
    root_ranges = defaultdict(list)
    for row_number, item in enumerate(rows, 5):
        values = [
            item.company, item.party, item.raw_party, item.root, item.code,
            {"internal": "集团内", "self": "自挂自", "related": "名单外",
             "external": "集团外", "unknown": "无法识别对方", "ambiguous": "名称待确认"}.get(item.rel, item.rel),
            item.opening_dr, item.opening_cr, f"=G{row_number}-H{row_number}",
            item.ending_dr, item.ending_cr, f"=J{row_number}-K{row_number}",
            "、".join(dict.fromkeys(source.file for source in item.sources)),
            "、".join(dict.fromkeys(source.sheet for source in item.sources)),
            ",".join(str(source.row) for source in item.sources),
        ]
        for col, value in enumerate(values, 1):
            if col in (7, 8, 9, 10, 11, 12):
                _money(ws, row_number, col, value)
            else:
                ws.cell(row_number, col, value)
        ws.cell(row_number, 13).alignment = Alignment(wrap_text=True, vertical="top")
        ranges[(item.company, item.party)].append(row_number)
        root_ranges[(item.company, item.party, item.root)].append(row_number)
    _finish(ws, {1: 30, 2: 30, 3: 28, 4: 10, 5: 14, 6: 16,
                 7: 16, 8: 16, 9: 16, 10: 16, 11: 16, 12: 16,
                 13: 70, 14: 16, 15: 14}, 4 + len(rows), len(labels))
    combined = {key: (min(value), max(value)) for key, value in ranges.items()}
    combined.update({key: (min(value), max(value)) for key, value in root_ranges.items()})
    return combined


def _write_controls(wb, data):
    ws = wb["02 科目余额汇总表"]
    labels = ["公司", "科目编码", "科目名称", "期初借方", "期初贷方", "发生额借方",
              "发生额贷方", "期末借方", "期末贷方", "源文件", "工作表", "源行号"]
    _title(ws, "科目余额汇总表", "公司层控制数，用于回查解析结果，不与辅助明细重复相加。", len(labels))
    _header(ws, labels)
    rows = sorted((row for row in data["rows"] if row.level == "company"),
                  key=lambda row: (row.company, row.code, row.src_row))
    for row_number, item in enumerate(rows, 5):
        values = [item.company, item.code, item.name, item.opening_dr, item.opening_cr,
                  item.period_dr, item.period_cr, item.ending_dr, item.ending_cr,
                  item.src_file, item.source.sheet, item.src_row]
        for col, value in enumerate(values, 1):
            if 4 <= col <= 9:
                _money(ws, row_number, col, value)
            else:
                ws.cell(row_number, col, value)
    _finish(ws, {1: 30, 2: 14, 3: 30, 4: 17, 5: 17, 6: 17, 7: 17,
                 8: 17, 9: 17, 10: 60, 11: 16, 12: 12}, 4 + len(rows), len(labels))


def _range_ref(ranges, key, net_column: str):
    rows = ranges.get(key)
    if not rows:
        return ""
    start, end = rows
    return f"'01 往来汇总表'!${net_column}${start}:${net_column}${end}"


def _direction_formula(ranges, key, roots, net_column: str, positive: bool) -> str:
    terms = []
    for root in sorted(roots):
        reference = _range_ref(ranges, key + (root,), net_column)
        if reference:
            sign = "" if positive else "-"
            terms.append(f"MAX({sign}SUM({reference}),0)")
    return "=" + "+".join(terms) if terms else "=0"


def _subject_text(pair) -> str:
    return "；".join(
        f"{item['root']}：{pair.left_co} {item['left_net']:,.2f}，{pair.right_co} {item['right_net']:,.2f}"
        for item in pair.subject_details
    )


def _write_recon(wb, data, ranges):
    ws = wb["03 关联往来核对表"]
    labels = [
        "余额口径", "公司一", "公司二", "核对状态", "公司一债权", "公司一债务",
        "公司二债权", "公司二债务", "直接对应金额", "公司一净额", "公司二净额", "净额差异",
        "债权总额", "债务总额", "公司一引用", "公司二引用", "差异分析", "建议处理", "科目构成",
    ]
    _title(ws, "集团内部关联往来核对表", "同科目优先但不强制，跨科目共同核对；总额、直接对应金额和净额同时保留。", len(labels))
    _header(ws, labels)
    recon = sorted(data["recon"], key=lambda pair: (
        0 if pair.balance_type == "opening" else 1, pair.left_co, pair.right_co
    ))
    positions = {}
    for row_number, pair in enumerate(recon, 5):
        net_column = "I" if pair.balance_type == "opening" else "L"
        left_ref = _range_ref(ranges, (pair.left_co, pair.right_co), net_column)
        right_ref = "" if pair.left_co == pair.right_co else _range_ref(
            ranges, (pair.right_co, pair.left_co), net_column
        )
        ws.cell(row_number, 1, STATUS_LABELS[pair.balance_type])
        ws.cell(row_number, 2, pair.left_co)
        ws.cell(row_number, 3, pair.right_co)
        ws.cell(row_number, 4, pair.status)
        left_key = (pair.left_co, pair.right_co)
        right_key = (pair.right_co, pair.left_co)
        _money(ws, row_number, 5, _direction_formula(ranges, left_key, pair.left_subjects, net_column, True))
        _money(ws, row_number, 6, _direction_formula(ranges, left_key, pair.left_subjects, net_column, False))
        _money(ws, row_number, 7, _direction_formula(ranges, right_key, pair.right_subjects, net_column, True))
        _money(ws, row_number, 8, _direction_formula(ranges, right_key, pair.right_subjects, net_column, False))
        _money(ws, row_number, 9, f"=MIN(E{row_number},H{row_number})+MIN(G{row_number},F{row_number})")
        _money(ws, row_number, 10, f"=E{row_number}-F{row_number}")
        _money(ws, row_number, 11, f"=G{row_number}-H{row_number}")
        _money(ws, row_number, 12, f"=J{row_number}+K{row_number}")
        _money(ws, row_number, 13, f"=E{row_number}+G{row_number}")
        _money(ws, row_number, 14, f"=F{row_number}+H{row_number}")
        ws.cell(row_number, 15, left_ref or "无记录")
        ws.cell(row_number, 16, right_ref or "无记录")
        ws.cell(row_number, 17, pair.message)
        ws.cell(row_number, 18, pair.advice)
        ws.cell(row_number, 19, _subject_text(pair))
        for col in (15, 16, 17, 18, 19):
            ws.cell(row_number, col).alignment = Alignment(wrap_text=True, vertical="top")
        positions[id(pair)] = row_number
    _finish(ws, {1: 11, 2: 28, 3: 28, 4: 22, 5: 17, 6: 17, 7: 17, 8: 17,
                 9: 18, 10: 17, 11: 17, 12: 17, 13: 17, 14: 17, 15: 32, 16: 32,
                 17: 46, 18: 46, 19: 65}, 4 + len(recon), len(labels))
    return positions


def _write_differences(wb, data, positions):
    ws = wb["04 差异明细"]
    labels = ["余额口径", "核对状态", "公司一", "公司二", "净额差异", "直接对应金额",
              "差异分析", "建议处理", "完整来源"]
    _title(ws, "差异与科目构成明细", "纯金额相符不列入；跨科目、仅净额相符及其他异常均保留。", len(labels))
    _header(ws, labels)
    rows = [pair for pair in data["recon"] if pair.status != "金额相符"]
    rows.sort(key=lambda pair: (0 if pair.balance_type == "opening" else 1, -abs(pair.net_difference)))
    if not rows:
        ws.cell(5, 1, "未发现需列示的差异或跨科目事项")
    for row_number, pair in enumerate(rows, 5):
        source_row = positions[id(pair)]
        values = [STATUS_LABELS[pair.balance_type], pair.status, pair.left_co, pair.right_co]
        for col, value in enumerate(values, 1):
            ws.cell(row_number, col, value)
        _money(ws, row_number, 5, f"='03 关联往来核对表'!L{source_row}")
        _money(ws, row_number, 6, f"='03 关联往来核对表'!I{source_row}")
        ws.cell(row_number, 7, pair.message)
        ws.cell(row_number, 8, pair.advice)
        ws.cell(row_number, 9, _source_text(pair.sources))
        for col in (7, 8, 9):
            ws.cell(row_number, col).alignment = Alignment(wrap_text=True, vertical="top")
    _finish(ws, {1: 11, 2: 22, 3: 28, 4: 28, 5: 18, 6: 18, 7: 48, 8: 48, 9: 75},
            4 + len(rows), len(labels))


def _write_totals(wb, data):
    ws = wb["05 抵销汇总"]
    labels = ["余额口径", "核对状态", "对数", "净额差异合计", "直接对应金额合计"]
    _title(ws, "抵销汇总", "净额为零或相符不证明全部属于集团内，也不替代逐户和总额核对。", len(labels))
    _header(ws, labels)
    groups = defaultdict(list)
    for pair in data["recon"]:
        groups[(pair.balance_type, pair.status)].append(pair)
    row_number = 5
    for (balance_type, status), pairs in sorted(groups.items()):
        ws.cell(row_number, 1, STATUS_LABELS[balance_type])
        ws.cell(row_number, 2, status)
        ws.cell(row_number, 3, len(pairs))
        _money(ws, row_number, 4, round(sum(pair.net_difference for pair in pairs), 2))
        _money(ws, row_number, 5, round(sum(pair.direct_matched for pair in pairs), 2))
        row_number += 1
    unknown = [item for item in data["summary"] if item.rel == "unknown"]
    for balance_type, label in STATUS_LABELS.items():
        if data["balance_scope"] not in (balance_type, "both"):
            continue
        net = round(sum((item.amounts(balance_type)[0] - item.amounts(balance_type)[1]) for item in unknown), 2)
        ws.cell(row_number, 1, label)
        ws.cell(row_number, 2, "无法识别对方单位的净额")
        ws.cell(row_number, 3, len(unknown))
        _money(ws, row_number, 4, net)
        row_number += 1
    _finish(ws, {1: 12, 2: 34, 3: 12, 4: 22, 5: 24}, row_number - 1, len(labels))


def _write_checks(wb, data):
    ws = wb["06 数据校验"]
    _title(ws, "数据校验与目录清单", "先看本页。任何漏读、重复、时点或名称歧义都限制核对结论。", 8)
    row = 4

    def block(title, headers, rows):
        nonlocal row
        ws.cell(row, 1, title).font = Font(name=FONT, size=11, bold=True, color="1F3864")
        ws.cell(row, 1).fill = SUB_FILL
        row += 1
        for col, label in enumerate(headers, 1):
            cell = ws.cell(row, col, label)
            cell.font = Font(name=FONT, size=9, bold=True, color="FFFFFF")
            cell.fill = HEADER_FILL
        row += 1
        if not rows:
            ws.cell(row, 1, "无")
            row += 1
        for values in rows:
            for col, value in enumerate(values, 1):
                ws.cell(row, col, value)
                ws.cell(row, col).alignment = Alignment(wrap_text=True, vertical="top")
            row += 1
        row += 2

    block("一、目录文件清单", ["源文件", "公司", "状态", "问题"], [
        [str(item.path), item.company, item.status, "；".join(item.issues)] for item in data["files"]
    ])
    block("二、集团单位清单", ["序号", "规范公司名称"], [[index, name] for index, name in enumerate(data["names"], 1)])
    block("三、核对口径", ["项目", "内容"], [
        ["同一时点", data["period"]],
        ["余额口径", SCOPE_LABELS[data["balance_scope"]]],
        ["容差", data.get("tolerance", 0.01)],
        ["额外纳入一级科目", "、".join(sorted(data.get("extra_roots", set()))) or "无"],
        ["确认后排除的非标准科目", "、".join(data.get("excluded_nonstandard", [])) or "无"],
    ])
    block("四、未解决事项与数据提示", ["类型", "公司", "名称或科目", "候选", "期初净额", "期末净额", "完整来源"], [
        [
            issue.get("kind", "提示"), issue.get("company", ""),
            issue.get("raw_party", issue.get("name", issue.get("code", ""))),
            "、".join(issue.get("candidates", [])),
            issue.get("opening_net", ""), issue.get("ending_net", ""),
            _source_text(issue.get("sources", [])),
        ] for issue in data["issues"]
    ])
    for col, width in {1: 24, 2: 32, 3: 28, 4: 40, 5: 18, 6: 18, 7: 80, 8: 18}.items():
        ws.column_dimensions[get_column_letter(col)].width = width
    ws.freeze_panes = "A4"


def write_workbook(data: dict, target, tol: float = 0.01, overwrite: bool = False):
    if isinstance(target, (str, Path)):
        target = Path(target)
        if target.exists() and not overwrite:
            raise ValueError(f"输出文件已存在，请另选新文件名：{target}")
        target.parent.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    wb.remove(wb.active)
    for name in SHEET_NAMES:
        wb.create_sheet(name)
    ws = wb["00 说明"]
    _title(ws, "集团内部往来核对", f"时点：{data['period']}｜余额口径：{SCOPE_LABELS[data['balance_scope']]}｜容差：{tol:,.2f} 元", 6)
    ws.cell(4, 1, "核对结论").font = Font(name=FONT, size=12, bold=True, color="FFFFFF")
    ws.cell(4, 1).fill = HEADER_FILL
    if not data["recon"]:
        conclusion = "未发现可逐户核对的集团内挂账；这不等于全部往来为零，请结合数据校验和无法识别对方单位的余额判断。"
    elif data["quality"] == "完整":
        conclusion = "目录及数据预检完整；逐户差异仍需核查，金额相符不替代审计证据。"
    elif data["quality"] == "受限":
        conclusion = "结果受限：存在未解决事项，不得视为完整抵销依据。"
    else:
        conclusion = "结果不可用：关键数据未通过校验。"
    ws.cell(5, 1, conclusion)
    ws.merge_cells(start_row=5, start_column=1, end_row=5, end_column=6)
    ws.cell(5, 1).alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[5].height = 38
    status_counts = Counter(pair.status for pair in data["recon"])
    facts = [
        ("源目录", data["directory"]),
        ("公司数", len(data["names"])),
        ("文件数", len(data["files"])),
        ("数据完整性", data["quality"]),
        ("逐户状态", "；".join(f"{key} {value} 对" for key, value in sorted(status_counts.items())) or "无"),
        ("未解决事项", len(data["issues"])),
        ("阅读顺序", "先看 06 数据校验，再看 03 逐户核对和 04 差异明细。"),
    ]
    for row, (label, value) in enumerate(facts, 7):
        ws.cell(row, 1, label).font = Font(name=FONT, size=10, bold=True)
        ws.cell(row, 2, value)
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=6)
        ws.cell(row, 2).alignment = Alignment(wrap_text=True, vertical="top")
    ws.column_dimensions["A"].width = 20
    ws.column_dimensions["B"].width = 80

    ranges = _write_summary(wb, data)
    _write_controls(wb, data)
    positions = _write_recon(wb, data, ranges)
    _write_differences(wb, data, positions)
    _write_totals(wb, data)
    _write_checks(wb, data)
    wb.calculation.fullCalcOnLoad = True
    wb.save(target)
    return target
