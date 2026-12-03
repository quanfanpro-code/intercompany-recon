from __future__ import annotations

from collections import defaultdict
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


SHEET_NAMES = [
    "00 结论总览", "01 待处理清单", "02 逐户核对", "03 科目构成",
    "04 数据校验", "05 计算明细", "06 来源追溯",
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


def _write_summary(wb, data):
    ws = wb["06 来源追溯"]
    labels = ["汇总编号", "公司", "规范对方单位", "原始对方名称", "一级科目", "明细科目", "关联属性",
              "期初借方", "期初净额", "期初贷方", "期末借方", "期末净额", "期末贷方", "来源数量", "定位"]
    _title(ws, "来源追溯", f"目录：{data['directory']}｜金额行参与计算，来源明细只定位、不重复计算。", len(labels))
    rows = sorted(data["summary"], key=lambda item: (
        item.company, item.party, item.root, item.code, item.raw_party, item.rel
    ))
    ranges = defaultdict(list)
    root_ranges = defaultdict(list)
    source_positions = {}
    amount_links = {}

    ws.cell(4, 1, "往来汇总金额行")
    _header(ws, labels, 5)
    for index, item in enumerate(rows, 1):
        row_number = 5 + index
        sid = f"S{index:04d}"
        values = [
            sid, item.company, item.party, item.raw_party, item.root, item.code,
            {"internal": "集团内", "self": "自挂自", "related": "名单外",
             "external": "集团外", "unknown": "无法识别对方", "ambiguous": "名称待确认"}.get(item.rel, item.rel),
            item.opening_dr, f"=H{row_number}-J{row_number}", item.opening_cr,
            item.ending_dr, f"=K{row_number}-M{row_number}", item.ending_cr,
            len(item.sources), "",
        ]
        for col, value in enumerate(values, 1):
            if col in (8, 9, 10, 11, 12, 13):
                _money(ws, row_number, col, value)
            else:
                ws.cell(row_number, col, value)
        ranges[(item.company, item.party)].append(row_number)
        root_ranges[(item.company, item.party, item.root)].append(row_number)
        if item.sources:
            amount_links[row_number] = sid

    row = 5 + len(rows) + 2
    ws.cell(row, 1, "完整来源明细行")
    detail_labels = ["汇总编号", "公司", "对方单位", "明细科目", "源文件", "工作表", "源行号"]
    _header(ws, detail_labels, row + 1)
    row += 2
    first_detail = {}
    for index, item in enumerate(rows, 1):
        sid = f"S{index:04d}"
        for source in item.sources:
            source_positions[source] = row
            first_detail.setdefault(sid, row)
            values = [sid, item.company, item.party or item.raw_party, item.code,
                      Path(source.file).name, source.sheet, source.row]
            for col, value in enumerate(values, 1):
                ws.cell(row, col, value)
            row += 1
    for row_number, sid in amount_links.items():
        _link(ws.cell(row_number, 15), "06 来源追溯", first_detail[sid], "查看来源")

    row += 2
    ws.cell(row, 1, "公司层控制数")
    control_labels = ["公司", "科目编码", "科目名称", "期初借方", "期初贷方", "发生额借方",
                      "发生额贷方", "期末借方", "期末贷方", "源文件", "工作表", "源行号"]
    _header(ws, control_labels, row + 1)
    row += 2
    controls = sorted((item for item in data["rows"] if item.level == "company"),
                      key=lambda item: (item.company, item.code, item.src_row))
    for item in controls:
        values = [item.company, item.code, item.name, item.opening_dr, item.opening_cr,
                  item.period_dr, item.period_cr, item.ending_dr, item.ending_cr,
                  Path(item.src_file).name, item.source.sheet, item.src_row]
        for col, value in enumerate(values, 1):
            if 4 <= col <= 9:
                _money(ws, row, col, value)
            else:
                ws.cell(row, col, value)
        row += 1

    for col, width in {1: 12, 2: 30, 3: 28, 4: 28, 5: 14, 6: 16, 7: 16,
                       8: 16, 9: 16, 10: 16, 11: 16, 12: 16, 13: 16, 14: 12, 15: 14}.items():
        ws.column_dimensions[get_column_letter(col)].width = width
    ws.freeze_panes = "A6"
    combined = {key: (min(value), max(value)) for key, value in ranges.items()}
    combined.update({key: (min(value), max(value)) for key, value in root_ranges.items()})
    return combined, source_positions


def _range_ref(ranges, key, net_column: str):
    rows = ranges.get(key)
    if not rows:
        return ""
    start, end = rows
    return f"'06 来源追溯'!${net_column}${start}:${net_column}${end}"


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
    ws = wb["05 计算明细"]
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


def _write_differences(wb, data, positions, ranges):
    ws = wb["03 科目构成"]
    labels = ["余额口径", "核对状态", "公司一", "公司二", "净额差异", "直接对应金额",
              "差异分析", "建议处理", "定位"]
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
        _money(ws, row_number, 5, f"='05 计算明细'!L{source_row}")
        _money(ws, row_number, 6, f"='05 计算明细'!I{source_row}")
        ws.cell(row_number, 7, pair.message)
        ws.cell(row_number, 8, pair.advice)
        source_range = ranges.get((pair.left_co, pair.right_co))
        if source_range:
            _link(ws.cell(row_number, 9), "06 来源追溯", source_range[0], "查看来源")
        else:
            ws.cell(row_number, 9, "无记录")
        for col in (7, 8, 9):
            ws.cell(row_number, col).alignment = Alignment(wrap_text=True, vertical="top")
    _finish(ws, {1: 11, 2: 22, 3: 28, 4: 28, 5: 18, 6: 18, 7: 48, 8: 48, 9: 75},
            4 + len(rows), len(labels))


def _write_checks(wb, data, source_positions):
    ws = wb["04 数据校验"]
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
                if isinstance(value, tuple) and value[0] == "link":
                    _link(ws.cell(row, col), value[1], value[2], value[3])
                else:
                    ws.cell(row, col, value)
                    ws.cell(row, col).alignment = Alignment(wrap_text=True, vertical="top")
            row += 1
        row += 2

    status_labels = {"pending": "待核对", "duplicate": "内容重复"}
    structure_rows = []
    for meta in data["metas"]:
        structure = meta.get("structure", {})
        structure_rows.append([
            Path(meta["file"]).name,
            "双行表头" if structure.get("header_type") == "double" else "单行表头",
            structure.get("first_data_row", ""),
            structure.get("boundary", ""),
            f"{len(structure.get('merged_ranges', {}))} 处",
            "、".join(str(row) for row in structure.get("repeated_headers", [])) or "无",
            "；".join(structure.get("warnings", [])) or "无",
        ])
    block("一、结构识别摘要", ["源文件", "表头类型", "数据起始行", "表格边界", "合并区域", "续表表头", "警告"], structure_rows)
    block("二、目录文件清单", ["源文件", "公司", "状态", "问题"], [
        [str(item.path), item.company, status_labels.get(item.status, item.status), "；".join(item.issues)] for item in data["files"]
    ])
    block("三、集团单位清单", ["序号", "规范公司名称"], [[index, name] for index, name in enumerate(data["names"], 1)])
    block("四、核对口径", ["项目", "内容"], [
        ["同一时点", data["period"]],
        ["余额口径", SCOPE_LABELS[data["balance_scope"]]],
        ["容差", data.get("tolerance", 0.01)],
        ["额外纳入一级科目", "、".join(sorted(data.get("extra_roots", set()))) or "无"],
        ["确认后排除的非标准科目", "、".join(data.get("excluded_nonstandard", [])) or "无"],
    ])
    issue_kind_labels = {"no_party": "无法识别对方单位", "ambiguous_party": "名称待确认"}
    block("五、未解决事项与数据提示", ["类型", "公司", "名称或科目", "候选", "期初净额", "期末净额", "定位"], [
        [
            issue_kind_labels.get(issue.get("kind"), "资料提示"), issue.get("company", ""),
            issue.get("raw_party", issue.get("name", issue.get("code", ""))),
            "、".join(issue.get("candidates", [])),
            issue.get("opening_net", ""), issue.get("ending_net", ""),
            ("link", "06 来源追溯", source_positions[issue["sources"][0]], "查看来源") if issue.get("sources") else "无来源",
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
    ranges, source_positions = _write_summary(wb, data)
    calc_positions = _write_recon(wb, data, ranges)
    pair_positions = _write_human_recon(wb, data, ranges, calc_positions)
    _write_actions(wb, data, pair_positions, calc_positions, source_positions)
    _write_overview(wb, data)
    _write_differences(wb, data, calc_positions, ranges)
    _write_checks(wb, data, source_positions)
    wb.calculation.fullCalcOnLoad = True
    wb.save(target)
    return target


_ACTION_STATUSES = {"金额差异", "方向异常", "真正单边挂账", "仅净额相符", "自挂自"}


def _action_subject(pair) -> str:
    return "；".join(item["root"] for item in pair.subject_details)


def build_action_items(data: dict) -> list[dict]:
    items = []
    for pair in data["recon"]:
        if pair.status in _ACTION_STATUSES:
            category, priority = "需要处理", "高"
        elif pair.status == "金额相符、科目不同":
            category, priority = "科目关注", "中"
        elif pair.status == "对手方资料待补":
            category, priority = "资料问题", "待补"
        else:
            continue
        items.append({
            "category": category,
            "priority": priority,
            "balance_type": pair.balance_type,
            "pair": pair,
            "issue": None,
            "difference": pair.net_difference,
            "involved": max(pair.gross_claims, pair.gross_debts),
            "subjects": _action_subject(pair),
            "advice": pair.advice,
        })
    for issue in data["issues"]:
        opening = abs(issue.get("opening_net", 0) or 0)
        ending = abs(issue.get("ending_net", 0) or 0)
        items.append({
            "category": "资料问题",
            "priority": "待补",
            "balance_type": data["balance_scope"],
            "pair": None,
            "issue": issue,
            "difference": ending or opening,
            "involved": max(opening, ending),
            "subjects": issue.get("code", issue.get("raw_party", "")),
            "advice": "补充资料或确认无法识别原因，再判断对核对结论的影响",
        })
    order = {"需要处理": 0, "科目关注": 1, "资料问题": 2}
    items.sort(key=lambda item: (order[item["category"]], -abs(item["difference"])))
    return items


def summarize_report(data: dict) -> dict:
    items = build_action_items(data)
    matched = sum(pair.status == "金额相符" for pair in data["recon"])
    attention = sum(pair.status == "金额相符、科目不同" for pair in data["recon"])
    needs_action = sum(pair.status in _ACTION_STATUSES for pair in data["recon"])
    data_issues = len(items) - needs_action - attention
    if data["quality"] != "完整":
        conclusion = "结果受限：先核实未解决资料问题，再使用核对结果。"
        if needs_action:
            conclusion = f"结果受限：需要处理 {needs_action} 项往来异常，另有资料问题需核实。"
    elif needs_action:
        conclusion = f"需要处理 {needs_action} 项往来异常，请从待处理清单开始。"
    elif attention:
        conclusion = f"未发现金额差异，但有 {attention} 项金额相符但科目不同，需要查看抵销科目构成。"
    elif data_issues:
        conclusion = f"有 {data_issues} 项资料问题需要补充或确认。"
    else:
        conclusion = "本次没有需要核查的往来差异。"
    return {
        "total": len(data["recon"]),
        "matched": matched,
        "subject_attention": attention,
        "needs_action": needs_action,
        "data_issues": data_issues,
        "conclusion": conclusion,
    }


def _link(cell, sheet: str, row: int, text: str):
    cell.value = text
    cell.hyperlink = f"#'{sheet}'!A{row}"
    cell.style = "Hyperlink"


def _fit_page(ws):
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_margins.left = 0.25
    ws.page_margins.right = 0.25
    ws.page_margins.top = 0.4
    ws.page_margins.bottom = 0.4


def _write_overview(wb, data):
    ws = wb["00 结论总览"]
    summary = summarize_report(data)
    _title(ws, "集团内部往来核对结论", f"时点：{data['period']}｜余额口径：{SCOPE_LABELS[data['balance_scope']]}｜容差：{data.get('tolerance', 0.01):,.2f} 元", 6)
    ws.cell(4, 1, "核对结论与下一步").font = Font(name=FONT, size=12, bold=True, color="FFFFFF")
    ws.cell(4, 1).fill = HEADER_FILL
    ws.merge_cells(start_row=5, start_column=1, end_row=5, end_column=6)
    ws.cell(5, 1, summary["conclusion"])
    ws.cell(5, 1).font = Font(name=FONT, size=12, bold=True)
    ws.cell(5, 1).alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[5].height = 34
    facts = [
        (7, "逐户核对总对数", summary["total"]),
        (8, "金额相符", summary["matched"]),
        (9, "金额相符、科目不同", summary["subject_attention"]),
        (10, "需要处理", summary["needs_action"]),
        (11, "资料问题", summary["data_issues"]),
        (12, "数据完整性", data["quality"]),
        (13, "单位数 / 文件数", f"{len(data['names'])} 家 / {len(data['files'])} 份"),
    ]
    for row, label, value in facts:
        ws.cell(row, 1, label).font = Font(name=FONT, size=11, bold=True)
        ws.cell(row, 2, value).font = Font(name=FONT, size=11)
    _link(ws.cell(15, 1), "01 待处理清单", 4, "先看待处理清单")
    _link(ws.cell(15, 3), "02 逐户核对", 4, "查看全部逐户结果")
    _link(ws.cell(15, 5), "04 数据校验", 4, "查看数据校验")
    ws.column_dimensions["A"].width = 30
    for col in "BCDEF":
        ws.column_dimensions[col].width = 22
    ws.sheet_view.showGridLines = False
    _fit_page(ws)


def _write_actions(wb, data, pair_positions, calc_positions, source_positions):
    ws = wb["01 待处理清单"]
    labels = ["优先级", "余额口径", "事项", "挂账双方", "净额差异", "涉及总额",
              "双方科目", "处理建议", "定位", "处理状态"]
    _title(ws, "待处理清单", "需要处理、科目关注和资料问题已分别排列，纯金额相符不列入。", len(labels))
    _header(ws, labels)
    items = build_action_items(data)
    if not items:
        ws.merge_cells(start_row=5, start_column=1, end_row=5, end_column=len(labels))
        ws.cell(5, 1, "本次没有需要处理或关注的事项；全部逐户结果可在下一张表查看。")
        _link(ws.cell(7, 1), "02 逐户核对", 4, "查看全部逐户结果")
    row = 5
    for category in ("需要处理", "科目关注", "资料问题"):
        group = [item for item in items if item["category"] == category]
        if not group:
            continue
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=len(labels))
        ws.cell(row, 1, f"{category}（{len(group)} 项）")
        ws.cell(row, 1).font = Font(name=FONT, size=10, bold=True, color="1F3864")
        ws.cell(row, 1).fill = SUB_FILL
        row += 1
        for item in group:
            pair = item["pair"]
            if pair:
                scope = STATUS_LABELS[pair.balance_type]
                subject = pair.status
                companies = f"{pair.left_co} ↔ {pair.right_co}"
                calc_row = calc_positions[id(pair)]
                difference = f"='05 计算明细'!L{calc_row}"
                involved = f"=MAX('05 计算明细'!M{calc_row},'05 计算明细'!N{calc_row})"
            else:
                issue = item["issue"]
                scope = SCOPE_LABELS[data["balance_scope"]]
                subject = {"no_party": "无法识别对方单位", "ambiguous_party": "名称待确认"}.get(issue.get("kind"), "资料问题")
                companies = issue.get("company", "")
                difference = item["difference"]
                involved = item["involved"]
            values = [item["priority"], scope, subject, companies]
            for col, value in enumerate(values, 1):
                ws.cell(row, col, value)
            _money(ws, row, 5, difference)
            _money(ws, row, 6, involved)
            ws.cell(row, 7, item["subjects"])
            ws.cell(row, 8, item["advice"])
            if pair:
                _link(ws.cell(row, 9), "02 逐户核对", pair_positions[id(pair)][1], "查看逐户")
            elif issue.get("sources"):
                _link(ws.cell(row, 9), "06 来源追溯", source_positions[issue["sources"][0]], "查看来源")
            else:
                ws.cell(row, 9, "无来源")
            ws.cell(row, 10, "待处理")
            for col in (3, 4, 7, 8):
                ws.cell(row, col).alignment = Alignment(wrap_text=True, vertical="top")
            row += 1
    _finish(ws, {1: 10, 2: 12, 3: 23, 4: 42, 5: 17, 6: 17, 7: 22, 8: 52, 9: 14, 10: 12}, row - 1, len(labels))
    _fit_page(ws)


def _write_human_recon(wb, data, ranges, calc_positions):
    ws = wb["02 逐户核对"]
    labels = ["余额口径", "公司一", "公司二", "公司一挂账", "公司二挂账", "净额差异", "核对结果", "双方科目", "定位"]
    _title(ws, "逐户核对结果", "全部记录按需要处理、科目关注、资料问题和金额相符分区，无需筛选。", len(labels))
    _header(ws, labels)
    positions = {}
    row = 5
    groups = [
        ("需要处理", [pair for pair in data["recon"] if pair.status in _ACTION_STATUSES]),
        ("科目关注", [pair for pair in data["recon"] if pair.status == "金额相符、科目不同"]),
        ("资料问题", [pair for pair in data["recon"] if pair.status == "对手方资料待补"]),
        ("金额相符", [pair for pair in data["recon"] if pair.status == "金额相符"]),
    ]
    for category, pairs in groups:
        if not pairs:
            continue
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=len(labels))
        ws.cell(row, 1, f"{category}（{len(pairs)} 对）")
        ws.cell(row, 1).font = Font(name=FONT, size=10, bold=True, color="1F3864")
        ws.cell(row, 1).fill = SUB_FILL
        row += 1
        for pair in pairs:
            calc_row = calc_positions[id(pair)]
            positions[id(pair)] = ("02 逐户核对", row)
            ws.cell(row, 1, STATUS_LABELS[pair.balance_type])
            ws.cell(row, 2, pair.left_co)
            ws.cell(row, 3, pair.right_co)
            ws.cell(row, 4, f'="债权 "&TEXT(\'05 计算明细\'!E{calc_row},"#,##0.00")&"｜债务 "&TEXT(\'05 计算明细\'!F{calc_row},"#,##0.00")')
            ws.cell(row, 5, f'="债权 "&TEXT(\'05 计算明细\'!G{calc_row},"#,##0.00")&"｜债务 "&TEXT(\'05 计算明细\'!H{calc_row},"#,##0.00")')
            _money(ws, row, 6, f"='05 计算明细'!L{calc_row}")
            ws.cell(row, 7, pair.status)
            ws.cell(row, 8, _action_subject(pair))
            source_range = ranges.get((pair.left_co, pair.right_co))
            _link(ws.cell(row, 9), "06 来源追溯", source_range[0] if source_range else 1, "查看来源")
            for col in (2, 3, 4, 5, 7, 8):
                ws.cell(row, col).alignment = Alignment(wrap_text=True, vertical="top")
            row += 1
    if not data["recon"]:
        ws.cell(5, 1, "未发现可逐户核对的集团内挂账；请结合数据校验判断范围。")
    _finish(ws, {1: 11, 2: 30, 3: 30, 4: 32, 5: 32, 6: 17, 7: 23, 8: 22, 9: 14}, row - 1, len(labels))
    _fit_page(ws)
    return positions
