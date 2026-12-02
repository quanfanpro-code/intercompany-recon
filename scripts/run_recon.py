# -*- coding: utf-8 -*-
"""
集团内部往来核对 —— 命令行入口

用法：
  python run_recon.py --input "2025=<输入目录>/科目余额表-2025-全部公司.xlsx" \
                      --input "2026=<输入目录>/科目余额表-2026-全部公司.xlsx" \
                      --out "<输入目录>/集团内部往来核对.xlsx"

  python run_recon.py --dir "<输入目录>/余额表目录" --out out.xlsx
  python run_recon.py --input a.xlsx --input b.xlsx --out out.xlsx --tolerance 0.01
  python run_recon.py ... --companies 公司名单.xlsx
"""
from __future__ import annotations

import argparse
import math
import os
import re
import sys
import traceback
from collections import defaultdict
from datetime import datetime
from typing import Dict, List, Optional, Tuple

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import CellIsRule
from openpyxl.worksheet.dimensions import ColumnDimension

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from recon_lib import (  # noqa: E402
    ASSET_SIDE, LIAB_SIDE, PAIR_LABEL, PAIR_OF,
    BalanceRow, PartyResolver, PartySummary, ReconsRow,
    build_party_summary, check_integrity, classify, cross_subject_check, root_of,
    internal_account_check, load_balance_table, pair_reconcile, scope_variance,
    total_balance_check,
)

NUM = "#,##0.00;[Red]-#,##0.00"
FONT = "微软雅黑"
C_HEAD_FILL = PatternFill("solid", fgColor="1F3864")
C_SUB_FILL = PatternFill("solid", fgColor="D9E2F3")
C_TOTAL_FILL = PatternFill("solid", fgColor="F2F2F2")
C_WARN_FILL = PatternFill("solid", fgColor="FFF2CC")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
STATUS_COLOR = {
    "可抵销": ("C6EFCE", "006100"),
    "金额差异": ("FFEB9C", "9C6500"),
    "单边挂账": ("FCE4D6", "C00000"),
    "方向异常": ("FFC7CE", "9C0006"),
    "自挂自": ("E4DFEC", "5B2C6F"),
    "对手方未纳入导出": ("DDEBF7", "1F4E79"),
    "无余额": ("F2F2F2", "808080"),
}

S_PARTY = "01 往来汇总表"        # 公司×科目×客商 —— 主表，公式底座
S_BAL = "02 科目余额汇总表"      # 公司×科目（全科目）—— 控制数，证明 01 未漏数
S03 = "03 关联往来核对表"
S04 = "04 差异明细"
S05 = "05 抵销汇总"
S06 = "06 数据校验"
S00 = "00 说明"


def merge_fill(ws, r0: int, c0: int, r1: int, c1: int, color: str):
    """合并单元格后逐格填充 —— 只给左上角设 fill，Excel 导出 PDF 时合并区不会铺满。"""
    ws.merge_cells(start_row=r0, start_column=c0, end_row=r1, end_column=c1)
    for rr in range(r0, r1 + 1):
        for cc in range(c0, c1 + 1):
            ws.cell(row=rr, column=cc).fill = PatternFill("solid", fgColor=color)


def _text_units(s) -> int:
    """按显示宽度折算：全角字符（含中文）计 2，半角计 1。"""
    return sum(2 if ord(ch) > 0x2E80 else 1 for ch in str(s or ""))


def calc_lines(text, width_chars: float) -> int:
    if not text:
        return 1
    per = max(6.0, width_chars * 1.02)
    return max(1, math.ceil(_text_units(text) / per))


def fit_row(ws, row: int, specs, base: float = 13.5, min_h: float = 18.0):
    """
    specs: [(文本, 所占列宽合计)]。按最长的一格折算行数并设行高。
    openpyxl 不会触发 Excel 自动行高，不显式设置的话长文本会被裁掉。
    """
    n = 1
    for text, width in specs:
        n = max(n, calc_lines(text, width))
    ws.row_dimensions[row].height = max(min_h, n * base + 4)


def q(name: str) -> str:
    """Excel sheet 引用名（含空格/中文一律加单引号）"""
    return "'" + name.replace("'", "''") + "'"


def ref_formula(rows: List[int], sign: int = 1) -> str:
    """生成指向「01 往来汇总表」净额列的公式。单行直接引用，多行 SUM，均带工作表名。

    01 的净额列统一是「借−贷」，所以负债方余额要取相反数（sign=-1）。
    """
    body = (f"{q(S_PARTY)}!K{rows[0]}" if len(rows) == 1
            else "SUM(" + ",".join(f"{q(S_PARTY)}!K{i}" for i in rows) + ")")
    return f"={body}" if sign > 0 else f"=-{body}"


def money(ws, r: int, c: int, v, fmt=NUM):
    cell = ws.cell(row=r, column=c, value=v)
    cell.number_format = fmt
    # 金额统一宋体：导出 PDF 时微软雅黑会被替换成更宽的字体，导致长数字变 ####
    cell.font = Font(name="宋体", size=10)
    return cell


def header(ws, row: int, cols: List[Tuple[str, int, int]], height: int = 30):
    """cols: [(标题, 起列, 止列)]"""
    for title, c0, c1 in cols:
        if c1 > c0:
            ws.merge_cells(start_row=row, start_column=c0, end_row=row, end_column=c1)
        cell = ws.cell(row=row, column=c0, value=title)
        cell.font = Font(name=FONT, size=10, bold=True, color="FFFFFF")
        cell.fill = C_HEAD_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for c in range(c0, c1 + 1):
            ws.cell(row=row, column=c).border = BORDER
            ws.cell(row=row, column=c).fill = C_HEAD_FILL
    ws.row_dimensions[row].height = height


def autosize(ws, widths: Dict[int, float]):
    for c, w in widths.items():
        ws.column_dimensions[get_column_letter(c)].width = w


def sheet_title(ws, text: str, span: int, sub: str = ""):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=span)
    c = ws.cell(row=1, column=1, value=text)
    c.font = Font(name=FONT, size=14, bold=True, color="1F3864")
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 26
    if sub:
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=span)
        c2 = ws.cell(row=2, column=1, value=sub)
        c2.font = Font(name=FONT, size=9, color="595959")
        c2.alignment = Alignment(horizontal="left", vertical="center")


# ---------------------------------------------------------------------------
# 输入
# ---------------------------------------------------------------------------

def parse_inputs(args) -> List[Tuple[Optional[int], str]]:
    files: List[Tuple[Optional[int], str]] = []
    for spec in (args.input or []):
        if "=" in spec:
            y, p = spec.split("=", 1)
            files.append((int(y.strip()), p.strip().strip('"')))
        else:
            files.append((None, spec.strip().strip('"')))
    if args.dir:
        pat = (args.pattern or "").strip()
        for fn in sorted(os.listdir(args.dir)):
            if not fn.lower().endswith((".xlsx", ".xlsm")) or fn.startswith("~$"):
                continue
            if pat and pat not in fn:
                continue
            files.append((None, os.path.join(args.dir, fn)))
    return files


def infer_year(path: str, meta_text: str) -> int:
    m = re.search(r"(20\d{2})", os.path.basename(path))
    if m:
        return int(m.group(1))
    m = re.search(r"(20\d{2})\s*年", meta_text or "")
    return int(m.group(1)) if m else 0


def read_company_list(path: str) -> List[str]:
    if not path:
        return []
    if path.lower().endswith((".xlsx", ".xlsm")):
        wb = __import__("openpyxl").load_workbook(path, data_only=True)
        ws = wb.worksheets[0]
        out = []
        for r in range(1, ws.max_row + 1):
            v = ws.cell(row=r, column=1).value
            if v and str(v).strip() and str(v).strip() not in ("公司名称", "公司", "名称"):
                out.append(str(v).strip())
        wb.close()
        return out
    with open(path, encoding="utf-8-sig") as f:
        return [ln.strip() for ln in f if ln.strip()]


# ---------------------------------------------------------------------------
# 主流程
# ---------------------------------------------------------------------------

def build(paths: List[Tuple[Optional[int], str]], company_list: List[str], tol: float,
          include_external: bool):
    all_rows: List[BalanceRow] = []
    metas = []
    skipped = []
    for year, p in paths:
        try:
            rows, meta = load_balance_table(p, year)
        except Exception as e:
            # 目录里常混着非余额表的文件，跳过而不是整体失败
            skipped.append((os.path.basename(p), str(e).split("\n")[0][:120]))
            print(f"  [跳过] {os.path.basename(p)}  {str(e).split(chr(10))[0][:80]}")
            continue
        if not meta["year"]:
            meta["year"] = infer_year(p, meta["meta_text"])
            for r in rows:
                r.year = meta["year"]
        all_rows.extend(rows)
        metas.append(meta)
        print(f"  [解析] {os.path.basename(p)}  年度={meta['year']}  行数={len(rows)}  "
              f"公司={len(meta['companies'])}")

    if not all_rows:
        raise SystemExit("没有任何文件能被解析为科目余额表。请确认：① 表头含『科目编码』与『科目名称』；"
                         "② 文件未被密码保护。详见 references/余额表格式适配.md")

    # 集团主体名单 = 用户名单 ∪ 全部核算组织
    orgs = sorted({r.company for r in all_rows if r.company})
    names = list(dict.fromkeys(company_list + orgs))
    resolver = PartyResolver(names)
    resolver.learn(all_rows)

    integ = check_integrity(all_rows, tol)
    summary, no_party = build_party_summary(all_rows, resolver, include_external=True)
    # 每一年各自的核算组织名单 —— 各年导出范围不一致时，缺的那一方不是「单边挂账」
    year_orgs: Dict[int, set] = {}
    for r in all_rows:
        if r.company:
            year_orgs.setdefault(r.year, set()).add(r.company)
    detail_cnt: Dict[Tuple[int, str], int] = defaultdict(int)
    for r in all_rows:
        rt = root_of(r.code)
        if r.level == "detail" and (rt in ASSET_SIDE or rt in LIAB_SIDE):
            detail_cnt[(r.year, rt)] += 1
    scope = scope_variance(year_orgs)
    recon = pair_reconcile(summary, tol, year_orgs)
    cross = cross_subject_check(recon, tol)
    for r in recon:
        st, msg, adv = classify(r, tol)
        setattr(r, "status", st)
        setattr(r, "msg", msg)
        setattr(r, "advice", adv)
    total_chk = total_balance_check(summary, tol)
    ia_chk = internal_account_check(summary, tol)
    return dict(rows=all_rows, metas=metas, orgs=orgs, names=names, resolver=resolver,
                integ=integ, summary=summary, no_party=no_party, recon=recon, cross=cross,
                total_chk=total_chk, ia_chk=ia_chk, skipped=skipped,
                year_orgs=year_orgs, scope=scope, detail_cnt=detail_cnt)


def _same_co(x) -> bool:
    """资产方与负债方是同一家（自挂自），缺的那一侧不是「未挂账」，而是压根只有一笔。"""
    return str(getattr(x, "asset_co", "")).strip() == str(getattr(x, "liab_co", "")).strip()


def write_workbook(data: dict, out: str, tol: float, include_external: bool):
    wb = Workbook()
    wb.remove(wb.active)
    rows: List[BalanceRow] = data["rows"]
    summary: List[PartySummary] = data["summary"]
    recon: List[ReconsRow] = data["recon"]
    years = sorted({r.year for r in rows})

    # ============ 00 说明 ============
    ws = wb.create_sheet(S00)
    ws.sheet_view.showGridLines = False
    sheet_title(ws, "集团内部往来核对", 6,
                f"编制时间：{datetime.now():%Y-%m-%d %H:%M}　容差：{tol:,.2f} 元　口径：科目余额表期末余额")
    r = 4

    # ---- 结论摘要（结论前置）----
    n_ok = sum(1 for x in recon if getattr(x, "status", "") == "可抵销")
    n_oos = sum(1 for x in recon if getattr(x, "status", "") == "对手方未纳入导出")
    n_bad = len(recon) - n_ok - n_oos
    amt_int = round(sum(abs(x.asset_amt) + abs(x.liab_amt) for x in recon), 2)
    amt_oos = round(sum(abs(x.asset_amt) + abs(x.liab_amt) for x in recon
                        if getattr(x, "status", "") == "对手方未纳入导出"), 2)
    blind_amt = round(sum(abs(t["a_unknown"]) + abs(t["l_unknown"]) for t in data["total_chk"]), 2)
    cover = (amt_int / (amt_int + blind_amt)) if (amt_int + blind_amt) else 0.0
    ia_txt = "；".join(f"{y} 年 {v['net']:,.2f}" for y, v in sorted(data["ia_chk"].items())) or "无"
    scope = data.get("scope") or {}
    scope_bad = not scope.get("consistent", True)

    c = ws.cell(row=r, column=1, value="核对结论")
    c.font = Font(name=FONT, size=12, bold=True, color="FFFFFF")
    c.alignment = Alignment(horizontal="left", vertical="center")
    merge_fill(ws, r, 1, r, 6, "1F3864")
    ws.row_dimensions[r].height = 24
    r += 1
    # 盲区按成因拆两类：导出粒度问题 vs 账务录入问题，结论里必须分开说。
    # 这里只给行数、不给金额 —— 总额是「按科目族净额轧差」，逐行绝对额之和必然大于它，
    # 两个口径放在一句话里会自相矛盾。逐行金额见「06 数据校验」三-A / 三-B。
    _np = data.get("no_party") or []
    gap_y: Dict[int, Dict[str, int]] = defaultdict(lambda: {"no_sub": 0, "no_party": 0})
    for x in _np:
        gap_y[x["year"]]["no_party" if x.get("has_sub") else "no_sub"] += 1
    gap_parts = []
    for y, g in sorted(gap_y.items()):
        a, b = g["no_sub"], g["no_party"]
        if a and b:
            gap_parts.append(f"{y} 年 {a} 行属「导出只到一级科目、下级未展开」、"
                             f"{b} 行属「下级科目未挂客商」")
        elif a:
            gap_parts.append(f"{y} 年 {a} 行属「导出只到一级科目、下级未展开」")
        elif b:
            gap_parts.append(f"{y} 年 {b} 行属「下级科目未挂客商」")
    conclusions = [
        f"识别到集团内关联往来 {len(recon)} 对、金额 {amt_int:,.2f} 元；其中可完全抵销 {n_ok} 对，"
        f"存在差异 {n_bad} 对"
        + (f"，另有 {n_oos} 对（{amt_oos:,.2f} 元）因对手方未纳入导出而无法核对" if n_oos else "")
        + "。",
        f"另有 {blind_amt:,.2f} 元往来没有对方单位，本次核对对往来金额的覆盖率为 {cover:.2%}"
        f"（按科目族净额轧差，与「{S05}」统计一致）。按成因：" + ("；".join(gap_parts) + "。" if gap_parts else "无。")
        + (("；".join(
            [("「导出未展开下级」属数据粒度问题，重导时勾选「显示下级科目」即可，不必让客户补账"
              if any(g["no_sub"] for g in gap_y.values()) else ""),
             ("「下级科目未挂客商」属账务录入缺失，须客户补录客商或提供往来明细账"
              if any(g["no_party"] for g in gap_y.values()) else "")]).strip("；") + "。")
           if gap_y else "")
        + "逐行金额见「06 数据校验」三-A / 三-B。",
        f"内部往来（1222）各年轧差净额：{ia_txt}。该科目合计本应趋近于零，不为零说明含合并范围外主体"
        f"或抵销不完整，详见「{S05}」第二张表。",
    ]
    if scope_bad:
        cnt = "、".join(f"{y} 年 {n} 家" for y, n in sorted(scope.get("counts", {}).items()))
        miss_txt = []
        for y, lst in sorted((scope.get("missing") or {}).items()):
            if lst:
                miss_txt.append(f"{y} 年缺 {len(lst)} 家")
        conclusions.append(
            f"数据范围提示：各年余额表的核算组织数量不一致（{cnt}）。"
            + ("其中 " + "；".join(miss_txt) + "。" if miss_txt else "")
            + "这类缺口的往来已单独标记为「对手方未纳入导出」，未计入单边挂账；"
              "跨年度比较前应先统一导出范围。")
    if cover < 0.10:
        conclusions.append(
            "结论：可精确核对的部分不足往来总额的 10%，剩余金额全部集中在没有客商的行上。"
            "当前结果只能证明「已识别部分」的抵销情况，不能作为合并抵销的完整依据。")
    elif cover < 0.90:
        blind_y: Dict[int, float] = defaultdict(float)
        for t in data["total_chk"]:
            blind_y[t["year"]] += abs(t["a_unknown"]) + abs(t["l_unknown"])
        tot_blind = sum(blind_y.values()) or 1.0
        worst = max(blind_y.items(), key=lambda kv: kv[1]) if blind_y else (0, 0.0)
        if worst[1] / tot_blind > 0.80:
            wy = worst[0]
            wy_nosub = round(sum(abs(x["ending_dr"] - x["ending_cr"]) for x in _np
                                if x["year"] == wy and not x.get("has_sub")), 2)
            wy_nopty = round(sum(abs(x["ending_dr"] - x["ending_cr"]) for x in _np
                                 if x["year"] == wy and x.get("has_sub")), 2)
            if wy_nosub and wy_nosub >= wy_nopty:
                why = ("该年余额表的往来科目只导到 4 位一级科目、没有任何下级科目 —— "
                       "一级科目行本来就是 122101/122102 这些下级的汇总，它没有客商是数据结构决定的，"
                       "属「导出粒度」问题而不是账务问题。按同一模板重新导出（勾选显示下级科目、"
                       "保留辅助核算维度）即可逐户核对，不必让客户补账。")
            else:
                why = (f"该年已展开下级科目，但 {wy_nopty:,.2f} 元的下级科目没有挂客商，"
                       f"属账务录入缺失，需客户补录客商或提供往来明细账。")
            conclusions.append(
                f"结论：核对覆盖率 {cover:.2%}，盲区 {blind_amt:,.2f} 元中 {worst[1] / tot_blind:.0%} "
                f"集中在 {wy} 年 —— {why}")
        else:
            conclusions.append(
                f"结论：核对覆盖率 {cover:.2%}，盲区 {blind_amt:,.2f} 元分散在各年，"
                "需逐科目区分是导出未展开下级、还是下级科目未录客商，否则合并抵销分录缺少支撑。")
    else:
        conclusions.append("结论：往来科目基本具备客商辅助核算，核对结果可作为合并抵销的直接依据。")
    for t in conclusions:
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
        c = ws.cell(row=r, column=1, value="· " + t)
        c.font = Font(name=FONT, size=10, color="000000")
        c.alignment = Alignment(vertical="top", wrap_text=True)
        fit_row(ws, r, [("· " + t, 20 + 118 + 33.7)], base=14.5, min_h=20)
        r += 1
    r += 1

    lines = [
        ("一、数据源", ""),
    ]
    for m in data["metas"]:
        lines.append((f"  {m['year']} 年", f"{os.path.basename(m['file'])}　（{m['meta_text'][:70]}）"))
    if data.get("skipped"):
        lines.append(("  ⚠ 未纳入的文件", "；".join(f"{fn}（{err}）" for fn, err in data["skipped"][:5])
                     + (f" 等 {len(data['skipped'])} 个" if len(data["skipped"]) > 5 else "")))
    lines += [
        ("二、怎么看这几张表", ""),
        (f"  {S_PARTY}", "主表。每行＝某家公司·某个往来科目·某个客商（对方单位），"
                        "列的是该公司挂在这个客商头上的期末借/贷/净额。"
                        "看「哪家公司挂谁、挂多少、是不是集团内」只看这张。按关联属性分段——"
                        "集团内（要抵销的）排最前，然后自挂自、关联方名单外、未见客商（盲区）、集团外，"
                        "每段末尾一行灰底小计。冻结点在 D5，可按公司/科目/对方单位筛选。"),
        (f"  {S_BAL}", "控制数。每行＝某家公司·某个科目，含库存现金、固定资产这些非往来科目，"
                      "没有客商维度（原表「公司层」行本来就没有核算维度）。它的作用不是核对往来，"
                      "而是证明 01 没有漏数——01 里同一公司同一科目的各行相加，应等于 02 对应行。"),
        (f"  {S03}", "核对结果。一行＝一对公司。先把 01 里同一对手方名下所有往来科目的「借−贷」净额加总"
                       "（甲记 1221、乙记 1222 也能配上），再按「谁净额为借、谁是债权人」分成资产方/负债方。"
                       "余额列是公式引用 01 的单元格，差额＝资产方－负债方，0 即可完全抵销。"),
        ("三、核对范围", ""),
        ("  合并/核算主体", "　".join(f"{y} 年 {n} 家" for y, n in sorted(scope.get("counts", {}).items()))
                     + (f"（两年并集 {len(data['orgs'])} 家）" if len(scope.get("counts", {})) > 1 else "")),
        ("  往来科目", "　".join(f"{k} {ASSET_SIDE[k]}" for k in sorted(ASSET_SIDE)) + "　｜　"
                       + "　".join(f"{k} {LIAB_SIDE[k]}" for k in sorted(LIAB_SIDE) if k not in ASSET_SIDE)),
        ("  配对规则", "；".join(f"{a}({ASSET_SIDE[a]}) ↔ {b}" for a, b in PAIR_OF.items())),
        ("四、口径提醒", ""),
        ("  余额表汇总行", "原表每科目顶部的『汇总行』（核算组织与维度均为空）是借贷相抵后的净额，"
                          "不等于各公司明细行之和，本表一律按公司层及明细层重新汇总，不引用汇总行。"),
        ("  客商取自哪一列", "原表「核算维度」列的 `客商:编码,名称` 段。该列同时含款项性质、业务性质、"
                          "项目、人员档案等维度，本表只摘客商，其余维度不展开（会导致同一客商被拆成多行）。"),
        ("  没有对方单位的两种情形", "①「仅到一级科目·下级未展开」：该科目在该年只导到 4 位一级科目，"
                                    "一行下级科目（122101/122102…）都没有。一级科目行本来就是下级的汇总，"
                                    "它没有客商是数据结构决定的，属导出粒度问题，重导即可，不是账务缺陷。"
                                    "②「下级科目未设客商」：已经展开到下级科目，但下级科目的余额没录客商，"
                                    "属账务录入缺失，需客户补录。两者在 01 的「对方单位」列分别标注，"
                                    "在「06 数据校验」第三节 A/B 分表列示。"),
        ("  上级科目与下级科目不能相加", "1221 行的余额＝122101+122102+… 之和，1222、2241 同理。"
                                        "本表按族处理：族总额只取最短编码的公司层行，再减去全部明细行，"
                                        "残差才是真正的缺口，不会把父行与子行重复计入。"
                                        "02 表新增「下级科目数」列，可直接看出该科目在这一年展开到了几级。"),
        ("  公式链条", f"「{S03}」的余额列、差额列全部为公式；余额单元格直接引用「{S_PARTY}」对应行的净额，"
                       "「引用位置」列写明被引用的单元格（K 列＝期末净额，可加号并列多个来源），全部指向 01 表。"),
        ("  差异定性", "可抵销＝差额≤容差；金额差异＝双边均有但不等；单边挂账＝一方未挂；"
                       "方向异常＝双方同记债权或同记债务（同一笔钱被记了两边同一侧，必须有一方转列）；"
                       "自挂自＝客商选成本公司；"
                       "对手方未纳入导出＝缺的那一方本年不在核算组织名单内，属数据范围问题而非账务差异。"),
        ("  配对口径", "一行一对公司，金额是该对手方名下所有往来科目（1122/1123/1221/1222/2202/2203/2241）的「借−贷」净额合计。"
                       "不按科目对分桶，是因为同一笔往来一方可能记 1221、另一方记 1222，"
                       "按科目对分会把一笔完全能抵销的往来拆成两笔「单边挂账」。"
                       "双方记账科目不同的情形另列于「04 差异明细」的附表。"),
    ]
    if scope_bad:
        lines.append(("  各年范围不一致", "；".join(
            f"{y} 年未纳入：{'、'.join(lst[:12])}" + (f" 等 {len(lst)} 家" if len(lst) > 12 else "")
            for y, lst in sorted((scope.get("missing") or {}).items()) if lst) or "—"))
    for k, v in lines:
        if v == "":
            c = ws.cell(row=r, column=1, value=k)
            c.font = Font(name=FONT, size=11, bold=True, color="1F3864")
            c.alignment = Alignment(horizontal="left", vertical="center")
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
            ws.row_dimensions[r].height = 28
        else:
            c = ws.cell(row=r, column=1, value=k)
            c.font = Font(name=FONT, size=10, bold=True)
            c.alignment = Alignment(horizontal="left", vertical="top")
            ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=6)
            c2 = ws.cell(row=r, column=2, value=v)
            c2.font = Font(name=FONT, size=10)
            c2.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
            fit_row(ws, r, [(v, 118 + 33.7), (k, 20)], base=14.5, min_h=20)
        r += 1
    autosize(ws, {1: 20, 2: 118})

    # ============ 01 往来汇总表（公司×科目×客商，主表/公式底座）============
    ws = wb.create_sheet(S_PARTY)
    cols = [("年度", 1, 1), ("挂账公司", 2, 2), ("科目编码", 3, 3), ("科目名称", 4, 4),
            ("科目方向", 5, 5), ("对方编码", 6, 6), ("对方单位（客商）", 7, 7), ("关联属性", 8, 8),
            ("期末借方", 9, 9), ("期末贷方", 10, 10), ("净额（借−贷）", 11, 11),
            ("明细行数", 12, 12), ("源行号", 13, 13)]
    sheet_title(ws, "往来汇总表（挂账公司 × 科目 × 客商）",
                13, "每行＝某家公司·某个往来科目·某个客商（取自原表「核算维度」的客商段）；"
                    "按关联属性分段（集团内→自挂自→关联方名单外→未见客商→集团外），段尾灰底行为该段小计；"
                    "净额列统一为「借−贷」，贷方余额显示为负数——这样 03 核对表引用时不必再判断科目方向")
    header(ws, 4, cols)
    rel_label = {"internal": "集团内", "related": "关联方·名单外", "self": "自挂自",
                 "unknown": "未见客商", "external": "集团外"}
    r = 5
    # 集团外按 (年,公司,科目) 合并，避免几万行长表
    ext: Dict[Tuple, dict] = {}
    idx: Dict[Tuple, int] = {}
    body: List[PartySummary] = []
    for s in summary:
        if s.rel == "external" and not include_external:
            k = (s.year, s.company, s.code)
            e = ext.setdefault(k, {"dr": 0.0, "cr": 0.0, "n": 0, "name": s.name, "side": s.side})
            e["dr"] += s.ending_dr
            e["cr"] += s.ending_cr
            e["n"] += 1
        else:
            body.append(s)
    rel_order = {"internal": 0, "self": 1, "related": 2, "unknown": 3, "external": 4}
    # 关联属性优先（集团内排最前），段内再按 年度→挂账公司→科目→客商
    body.sort(key=lambda x: (rel_order.get(x.rel, 9), x.year, x.company, x.code, x.party))

    def emit(year, company, code, name, side, pcode, party, rel, dr, cr, n, src=None, root=""):
        nonlocal r
        ws.cell(row=r, column=1, value=year).alignment = Alignment(horizontal="center")
        ws.cell(row=r, column=2, value=company)
        ws.cell(row=r, column=3, value=code).alignment = Alignment(horizontal="left")
        ws.cell(row=r, column=4, value=name)
        dir_label = "双向" if (root or code[:4]) == "1222" else ("资产" if side == "asset" else "负债")
        ws.cell(row=r, column=5, value=dir_label).alignment = Alignment(horizontal="center")
        ws.cell(row=r, column=6, value=pcode).font = Font(name=FONT, size=9, color="808080")
        ws.cell(row=r, column=7, value=party)
        c8 = ws.cell(row=r, column=8, value=rel_label.get(rel, rel))
        if rel == "internal":
            c8.font = Font(name=FONT, size=9, bold=True, color="006100")
        elif rel in ("related", "self"):
            c8.font = Font(name=FONT, size=9, bold=True, color="C00000")
        elif rel == "unknown":
            c8.font = Font(name=FONT, size=9, bold=True, color="9C6500")
        money(ws, r, 9, round(dr, 2))
        money(ws, r, 10, round(cr, 2))
        # 净额统一为「借−贷」，不按科目方向翻转：
        # 1222 内部往来借贷两向都常见，按科目翻转会让同一科目出现两套符号，
        # 核对表引用时无法判断该不该取相反数。统一口径后，负债方余额＝−Σ净额。
        money(ws, r, 11, f"=I{r}-J{r}")
        ws.cell(row=r, column=12, value=n).alignment = Alignment(horizontal="center")
        if src:
            ws.cell(row=r, column=13, value=src).font = Font(name=FONT, size=8, color="808080")
        idx[(year, company, code, party)] = r
        r += 1

    def subtotal(label: str, r0: int, r1: int):
        """分段小计：只小计借/贷金额（净额方向混杂，加总会误导），不参与任何公式引用。"""
        nonlocal r
        c = ws.cell(row=r, column=1, value="合计")
        c.font = Font(name=FONT, size=9, bold=True)
        c.alignment = Alignment(horizontal="center")
        ws.cell(row=r, column=4, value=f"{label}　小计").font = Font(name=FONT, size=9, bold=True, color="1F3864")
        money(ws, r, 9, f"=SUM(I{r0}:I{r1})")
        money(ws, r, 10, f"=SUM(J{r0}:J{r1})")
        ws.cell(row=r, column=11, value="—").alignment = Alignment(horizontal="center")
        ws.cell(row=r, column=12, value=f"=SUM(L{r0}:L{r1})").alignment = Alignment(horizontal="center")
        for cc in range(1, 14):
            ws.cell(row=r, column=cc).fill = PatternFill("solid", fgColor="E4EAF2")
        r += 1

    def emit_seg(items: List[PartySummary], label: str):
        """把同一关联属性的一组行连续输出，段尾一行小计。段内按 年度→公司→科目→客商 排。"""
        nonlocal r
        if not items:
            return
        seg_start = r
        for s in items:
            emit(s.year, s.company, s.code, s.name, s.side, s.party_code, s.party, s.rel,
                 s.ending_dr, s.ending_cr, len(s.src_rows),
                 ",".join(str(x) for x in s.src_rows[:6]) + ("..." if len(s.src_rows) > 6 else ""),
                 root=s.root)
        subtotal(label, seg_start, r - 1)

    # 按关联属性分段：集团内（要抵销的）→ 自挂自 → 关联方名单外 → 未见客商（盲区）
    for rel_key in ("internal", "self", "related", "unknown"):
        emit_seg([x for x in body if x.rel == rel_key], rel_label[rel_key])

    # 集团外按 (年,公司,科目) 轧差合并，单独一段
    if ext:
        ext_start = r
        for k in sorted(ext):
            e = ext[k]
            emit(k[0], k[1], k[2], e["name"], e["side"], "", "（集团外合计）", "external",
                 e["dr"], e["cr"], e["n"])
        subtotal(rel_label["external"], ext_start, r - 1)
    ws.freeze_panes = "D5"
    ws.auto_filter.ref = f"A4:M{r-1}"
    autosize(ws, {1: 7, 2: 38, 3: 10, 4: 22, 5: 9, 6: 10, 7: 44, 8: 15, 9: 24, 10: 24, 11: 25, 12: 10, 13: 14})
    s_party_last = r - 1

    # ============ 02 科目余额汇总表（公司×科目 全科目，控制数）============
    ws = wb.create_sheet(S_BAL)
    cols = [("年度", 1, 1), ("核算公司", 2, 2), ("科目编码", 3, 3), ("科目名称", 4, 4),
            ("科目类别", 5, 5), ("期初借方", 6, 6), ("期初贷方", 7, 7),
            ("本期借方", 8, 8), ("本期贷方", 9, 9), ("期末借方", 10, 10),
            ("期末贷方", 11, 11), ("期末净额", 12, 12), ("余额方向", 13, 13),
            ("下级科目数", 14, 14), ("源表行号", 15, 15)]
    sheet_title(ws, "科目余额汇总表（全科目 · 控制数）",
                15, "本表不含客商维度——它取的是原表「公司层」行（核算组织有值、核算维度为空），"
                    "原表这一层本来就没有客商。用途：①证明「01 往来汇总表」没漏数；"
                    "②「下级科目数」列显示该科目在该年展开到几级——为 0 说明只导到 4 位一级科目、下级未展开，"
                    "这时一级科目行是下级科目的汇总，不能据此认定企业未设辅助核算。"
                    "期末净额＝借方－贷方；源表行号可回查至原始余额表")
    header(ws, 4, cols)
    r = 5
    comp_rows = [x for x in rows if x.level == "company"]
    comp_rows.sort(key=lambda x: (x.year, x.company, x.code))
    # 每个 (年,公司,编码) 之下有多少个更长编码的下级科目（公司层行）
    _sub_cnt: Dict[Tuple, int] = defaultdict(int)
    _by_yc: Dict[Tuple, List[str]] = defaultdict(list)
    for x in comp_rows:
        _by_yc[(x.year, x.company)].append(x.code)
    for x in comp_rows:
        _sub_cnt[(x.year, x.company, x.code)] = sum(
            1 for c in _by_yc[(x.year, x.company)]
            if len(c) > len(x.code) and c.startswith(x.code))
    for x in comp_rows:
        ws.cell(row=r, column=1, value=x.year).alignment = Alignment(horizontal="center")
        ws.cell(row=r, column=2, value=x.company)
        ws.cell(row=r, column=3, value=x.code).alignment = Alignment(horizontal="left")
        ws.cell(row=r, column=4, value=x.name)
        cat = ("往来-资产" if x.code in ASSET_SIDE else
               "往来-负债" if x.code in LIAB_SIDE else "非往来")
        ws.cell(row=r, column=5, value=cat)
        money(ws, r, 6, x.opening_dr)
        money(ws, r, 7, x.opening_cr)
        money(ws, r, 8, x.period_dr)
        money(ws, r, 9, x.period_cr)
        money(ws, r, 10, x.ending_dr)
        money(ws, r, 11, x.ending_cr)
        money(ws, r, 12, f"=J{r}-K{r}")
        ws.cell(row=r, column=13, value=f'=IF(L{r}>0,"借",IF(L{r}<0,"贷","平"))').alignment = Alignment(horizontal="center")
        nsub = _sub_cnt[(x.year, x.company, x.code)]
        c14 = ws.cell(row=r, column=14, value=nsub)
        c14.alignment = Alignment(horizontal="center")
        if cat.startswith("往来"):
            c14.font = Font(name=FONT, size=9, bold=True,
                            color="9C6500" if nsub == 0 else "006100")
        ws.cell(row=r, column=15, value=x.src_row).font = Font(name=FONT, size=8, color="808080")
        if cat.startswith("往来"):
            for c in range(1, 16):
                ws.cell(row=r, column=c).fill = PatternFill("solid", fgColor="FBFCFE")
        r += 1
    ws.freeze_panes = "C5"
    ws.auto_filter.ref = f"A4:O{r-1}"
    autosize(ws, {1: 7, 2: 38, 3: 10, 4: 24, 5: 11, 6: 24, 7: 24, 8: 24, 9: 24,
                  10: 24, 11: 24, 12: 24, 13: 9, 14: 11, 15: 9})
    s_bal_last = r - 1

    # ============ 03 关联往来核对表 ============
    ws = wb.create_sheet(S03)
    cols = [("年度", 1, 1), ("资产方（债权人）", 2, 2), ("负债方（债务人）", 3, 3),
            ("往来类别", 4, 4), ("资产方科目", 5, 5), ("资产方余额", 6, 6), ("引用位置（01 表）", 7, 7),
            ("负债方科目", 8, 8), ("负债方余额", 9, 9), ("引用位置（01 表）", 10, 10),
            ("差额", 11, 11), ("核对状态", 12, 12), ("差异分析", 13, 13), ("建议处理", 14, 14)]
    sheet_title(ws, "集团内部关联往来核对表",
                14, "一行＝一对公司。余额是把该对手方名下 1221/1222/2241 等往来科目的「借−贷」净额加起来，"
                    "不是按单个科目对配，避免一方记 1221、另一方记 1222 时被误报成两笔单边挂账；"
                    "余额与差额均为公式，逐格引用「01 往来汇总表」；差额＝资产方－负债方，为 0 即可完全抵销")
    header(ws, 4, cols, height=34)
    r = 5
    cross_set = {(x["year"], x["asset_co"], x["liab_co"]) for x in (data.get("cross") or [])}
    recon_sorted = sorted(recon, key=lambda x: (x.year, -abs(x.diff), x.asset_co))
    for x in recon_sorted:
        ws.cell(row=r, column=1, value=x.year).alignment = Alignment(horizontal="center")
        ws.cell(row=r, column=2, value=x.asset_co)
        ws.cell(row=r, column=3, value=x.liab_co)
        ws.cell(row=r, column=4, value=PAIR_LABEL.get(x.pair_key, x.pair_key))

        arows = []
        for party, code, _, amt in x.asset_refs:
            rr = idx.get((x.year, x.asset_co, code, party))
            if rr:
                arows.append(rr)
        ws.cell(row=r, column=5, value=x.asset_code).alignment = Alignment(horizontal="center")
        if arows:
            money(ws, r, 6, ref_formula(arows, getattr(x, "asset_sign", 1)))
            ws.cell(row=r, column=7, value=(
                ("" if getattr(x, "asset_sign", 1) > 0 else "-")
                + "+".join(f"K{i}" for i in arows)))
        else:
            money(ws, r, 6, "=0")
            ws.cell(row=r, column=7, value="同一侧" if _same_co(x) else "未挂账")
        ws.cell(row=r, column=7).font = Font(name=FONT, size=8, color="808080")

        lrows = []
        for party, code, _, amt in x.liab_refs:
            rr = idx.get((x.year, x.liab_co, code, party))
            if rr:
                lrows.append(rr)
        ws.cell(row=r, column=8, value=x.liab_code).alignment = Alignment(horizontal="center")
        if lrows:
            money(ws, r, 9, ref_formula(lrows, getattr(x, "liab_sign", -1)))
            ws.cell(row=r, column=10, value=(
                ("" if getattr(x, "liab_sign", -1) > 0 else "-")
                + "+".join(f"K{i}" for i in lrows)))
        else:
            money(ws, r, 9, "=0")
            ws.cell(row=r, column=10, value="同一侧" if _same_co(x) else "未挂账")
        ws.cell(row=r, column=10).font = Font(name=FONT, size=8, color="808080")

        money(ws, r, 11, f"=F{r}-I{r}")
        st = getattr(x, "status", "")
        cs = ws.cell(row=r, column=12, value=st)
        cs.alignment = Alignment(horizontal="center")
        fg, fc = STATUS_COLOR.get(st, ("FFFFFF", "000000"))
        cs.fill = PatternFill("solid", fgColor=fg)
        cs.font = Font(name=FONT, size=9, bold=True, color=fc)
        c13 = ws.cell(row=r, column=13, value=(getattr(x, "msg", "") or "")
                      + ("　〔跨科目：双方记账科目不同，金额能对平，见「04 差异明细」附表〕"
                         if (x.year, x.asset_co, x.liab_co) in cross_set else ""))
        c13.alignment = Alignment(vertical="top", wrap_text=True)
        c13.font = Font(name=FONT, size=9)
        c14 = ws.cell(row=r, column=14, value=getattr(x, "advice", ""))
        c14.alignment = Alignment(vertical="top", wrap_text=True)
        c14.font = Font(name=FONT, size=9)
        fit_row(ws, r, [(c13.value or "", 46), (getattr(x, "advice", ""), 40)],
                base=13.0, min_h=22)
        r += 1
    ws.freeze_panes = "E5"
    ws.auto_filter.ref = f"A4:N{r-1}"
    autosize(ws, {1: 7, 2: 38, 3: 38, 4: 24, 5: 15, 6: 21, 7: 17, 8: 15, 9: 21,
                  10: 17, 11: 21, 12: 12, 13: 46, 14: 40})
    red = PatternFill("solid", fgColor="FFC7CE")
    ws.conditional_formatting.add(f"K5:K{r-1}", CellIsRule(operator="notEqual", formula=["0"], fill=red))
    s03_last = r - 1

    # ============ 04 差异明细 ============
    ws = wb.create_sheet(S04)
    cols = [("优先级", 1, 1), ("年度", 2, 2), ("核对状态", 3, 3), ("资产方", 4, 4), ("负债方", 5, 5),
            ("往来类别", 6, 6), ("资产方余额", 7, 7), ("负债方余额", 8, 8), ("差额", 9, 9),
            ("占集团内部往来比重", 10, 10), ("差异分析", 11, 11), ("建议处理", 12, 12)]
    sheet_title(ws, "差异明细与调整建议",
                12, "仅列不可直接抵销的对手方；金额列引用「03 关联往来核对表」公式单元格，按差额绝对值降序")
    header(ws, 4, cols, height=34)
    r = 5
    diff_rows = [x for x in recon if getattr(x, "status", "") not in ("可抵销", "")]
    diff_rows.sort(key=lambda x: (x.year, -abs(x.diff)))
    pos03 = {}
    for i, x in enumerate(recon_sorted):
        pos03[id(x)] = 5 + i
    total_internal = defaultdict(float)
    for x in recon:
        total_internal[x.year] += max(abs(x.asset_amt), abs(x.liab_amt))
    n = 0
    for x in diff_rows:
        n += 1
        st = getattr(x, "status", "")
        if st == "对手方未纳入导出":
            pr = "待补数据"
        else:
            pr = "高" if st in ("自挂自", "方向异常") or abs(x.diff) >= 1_000_000 else (
                "中" if abs(x.diff) >= 100_000 else "低")
        ws.cell(row=r, column=1, value=pr).alignment = Alignment(horizontal="center")
        ws.cell(row=r, column=2, value=x.year).alignment = Alignment(horizontal="center")
        cs = ws.cell(row=r, column=3, value=st)
        fg, fc = STATUS_COLOR.get(st, ("FFFFFF", "000000"))
        cs.fill = PatternFill("solid", fgColor=fg)
        cs.font = Font(name=FONT, size=9, bold=True, color=fc)
        cs.alignment = Alignment(horizontal="center")
        ws.cell(row=r, column=4, value=x.asset_co)
        ws.cell(row=r, column=5, value=x.liab_co)
        ws.cell(row=r, column=6, value=PAIR_LABEL.get(x.pair_key, x.pair_key))
        src = pos03.get(id(x))
        money(ws, r, 7, f"={q(S03)}!F{src}")
        money(ws, r, 8, f"={q(S03)}!I{src}")
        money(ws, r, 9, f"={q(S03)}!K{src}")
        denom = total_internal.get(x.year, 0) or 1
        money(ws, r, 10, f"=IF({denom}=0,0,ABS(I{r})/{denom})", "0.00%")
        c11 = ws.cell(row=r, column=11, value=getattr(x, "msg", ""))
        c11.alignment = Alignment(vertical="top", wrap_text=True)
        c11.font = Font(name=FONT, size=9)
        c12 = ws.cell(row=r, column=12, value=getattr(x, "advice", ""))
        c12.alignment = Alignment(vertical="top", wrap_text=True)
        c12.font = Font(name=FONT, size=9)
        fit_row(ws, r, [(getattr(x, "msg", ""), 50), (getattr(x, "advice", ""), 42)],
                base=13.0, min_h=22)
        r += 1
    ws.freeze_panes = "D5"
    ws.auto_filter.ref = f"A4:L{r-1}"
    autosize(ws, {1: 7, 2: 7, 3: 12, 4: 38, 5: 38, 6: 18, 7: 24, 8: 24, 9: 24, 10: 13, 11: 50, 12: 42})

    # 跨科目错配
    r += 2
    if data["cross"]:
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=12)
        c = ws.cell(row=r, column=1, value="附：跨科目抵销（金额能对平，但双方记账科目不同，抵销分录的科目对不上）")
        c.font = Font(name=FONT, size=10, bold=True, color="C00000")
        r += 1
        for title, c0 in [("年度", 1), ("资产方", 2), ("负债方", 3), ("资产侧净额（借−贷）", 4),
                          ("负债侧净额（借−贷）", 5), ("差额构成", 6), ("判断", 9), ("说明", 10)]:
            cc = ws.cell(row=r, column=c0, value=title)
            cc.font = Font(name=FONT, size=9, bold=True)
            cc.fill = C_SUB_FILL
            cc.border = BORDER
        ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=8)
        ws.merge_cells(start_row=r, start_column=10, end_row=r, end_column=12)
        r += 1
        for x in sorted(data["cross"], key=lambda y: -abs(y["total_asset"])):
            ws.cell(row=r, column=1, value=x["year"]).alignment = Alignment(horizontal="center")
            ws.cell(row=r, column=2, value=x["asset_co"])
            ws.cell(row=r, column=3, value=x["liab_co"])
            money(ws, r, 4, x["total_asset"])
            money(ws, r, 5, x["total_liab"])
            ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=8)
            ws.cell(row=r, column=6, value=x["detail"]).font = Font(name=FONT, size=9)
            cl = ws.cell(row=r, column=9, value=x.get("level", ""))
            cl.font = Font(name=FONT, size=9, bold=True, color="C00000")
            ws.merge_cells(start_row=r, start_column=10, end_row=r, end_column=12)
            ws.cell(row=r, column=10, value=x["note"]).font = Font(name=FONT, size=9)
            r += 1
    else:
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=12)
        ws.cell(row=r, column=1, value="未发现跨科目抵销：所有可抵销的对手方，双方记账科目一一对应。").font = Font(name=FONT, size=9, color="808080")

    # ============ 05 抵销汇总 ============
    ws = wb.create_sheet(S05)
    ws.sheet_view.showGridLines = False
    sheet_title(ws, "抵销汇总", 10,
                "先看第一张表：它是「能不能完全抵消」的总体答案；第二张表是内部往来专项；第三张表按公司落到户")
    r = 4

    # ---- 表 A：科目对总量平衡 ----
    c = ws.cell(row=r, column=1, value="一、按科目对：总量层面能否完全抵消")
    c.font = Font(name=FONT, size=11, bold=True, color="1F3864")
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=10)
    r += 1
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=10)
    c = ws.cell(row=r, column=1,
                value="「已识别」= 客商能定位到集团内主体的部分，可精确核对；"
                      "「无客商」= 这些行没有对方单位（可能是导出只到一级科目、下级未展开，也可能是下级科目没录客商，"
                      "两种情形的区分见「06 数据校验」三-A / 三-B），只能看科目级余额，无法配对；"
                      "盲区净额＝无客商资产侧－无客商负债侧，是合并抵销时可能残留的差额。")
    c.font = Font(name=FONT, size=9, color="595959")
    c.alignment = Alignment(vertical="top", wrap_text=True)
    ws.row_dimensions[r].height = 28
    r += 1
    header(ws, r, [("年度", 1, 1), ("往来类别", 2, 2), ("资产侧（已识别）", 3, 3),
                   ("负债侧（已识别）", 4, 4), ("已识别差额", 5, 5),
                   ("无客商·资产侧", 6, 6), ("无客商·负债侧", 7, 7), ("盲区净额", 8, 8),
                   ("核对覆盖率", 9, 9), ("判断", 10, 10)], height=34)
    r += 1
    for x in data["total_chk"]:
        ws.cell(row=r, column=1, value=x["year"]).alignment = Alignment(horizontal="center")
        ws.cell(row=r, column=2, value=x["label"])
        money(ws, r, 3, x["a_internal"])
        money(ws, r, 4, x["l_internal"])
        money(ws, r, 5, x["diff_internal"])
        money(ws, r, 6, x["a_unknown"])
        money(ws, r, 7, x["l_unknown"])
        money(ws, r, 8, round(x["a_unknown"] - x["l_unknown"], 2))
        money(ws, r, 9, x["coverage"], "0.0%")
        cc = ws.cell(row=r, column=10, value=x["verdict"])
        cc.alignment = Alignment(vertical="center", wrap_text=True)
        if x["coverage"] < 0.1 and (abs(x["a_unknown"]) + abs(x["l_unknown"])) > 0:
            cc.font = Font(name=FONT, size=9, bold=True, color="C00000")
        elif abs(x["diff_internal"]) > 0.01:
            cc.font = Font(name=FONT, size=9, bold=True, color="9C6500")
        else:
            cc.font = Font(name=FONT, size=9, color="006100")
        r += 1
    # 说明：本表按科目对分别比对，必然比 03 表「按对手方轧差」悲观
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=10)
    _nd = [x for x in recon if getattr(x, "status", "") not in ("可抵销", "无余额")]
    c = ws.cell(row=r, column=1, value=(
        f"注：上表是按「科目对」分别比对的，同一笔往来若一方记 1221、另一方记 1222，"
        f"在表内会被算成两笔差额，因此看起来比实际严重。"
        f"按对手方把科目轧差后（即「{S03}」），{len(recon)} 对里可完全抵销 {len(recon) - len(_nd)} 对，"
        f"真正对不上的只有 {len(_nd)} 对、合计 {round(sum(abs(x.diff) for x in _nd), 2):,.2f} 元。"
        f"判断抵销是否完整，以 03 表为准；本表用来看「哪个科目本身缺了对方」。"))
    c.font = Font(name=FONT, size=9, color="595959")
    c.alignment = Alignment(vertical="top", wrap_text=True)
    ws.row_dimensions[r].height = 30
    r += 3
    c = ws.cell(row=r, column=1, value="二、内部往来（1222）专项：合计应趋近于零")
    c.font = Font(name=FONT, size=11, bold=True, color="1F3864")
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=10)
    r += 1
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=10)
    c = ws.cell(row=r, column=1,
                value="1222 按科目性质必然是集团内部往来，一借一贷在合并层面天然对冲。"
                      "各公司余额轧差后若不为零，差额只可能来自：① 含合并范围外主体（上级集团、兄弟公司、已处置主体）的往来；"
                      "② 合并抵销未做或做错。需按明细账拆出对方单位后确认。")
    c.font = Font(name=FONT, size=9, color="595959")
    c.alignment = Alignment(vertical="top", wrap_text=True)
    ws.row_dimensions[r].height = 28
    r += 1
    header(ws, r, [("年度", 1, 1), ("公司", 2, 2), ("期末借方", 3, 3), ("期末贷方", 4, 4),
                   ("净额（借正贷负）", 5, 6)], height=28)
    r += 1
    for y in sorted(data["ia_chk"]):
        info = data["ia_chk"][y]
        start = r
        for x in info["rows"]:
            ws.cell(row=r, column=1, value=y).alignment = Alignment(horizontal="center")
            ws.cell(row=r, column=2, value=x["company"])
            money(ws, r, 3, x["ending_dr"])
            money(ws, r, 4, x["ending_cr"])
            money(ws, r, 5, f"=C{r}-D{r}")
            r += 1
        ws.cell(row=r, column=2, value=f"{y} 年合计").font = Font(name=FONT, size=10, bold=True)
        money(ws, r, 3, f"=SUM(C{start}:C{r-1})")
        money(ws, r, 4, f"=SUM(D{start}:D{r-1})")
        money(ws, r, 5, f"=SUM(E{start}:E{r-1})")
        for cc_ in range(1, 11):
            ws.cell(row=r, column=cc_).fill = C_TOTAL_FILL
            ws.cell(row=r, column=cc_).font = Font(name=FONT, size=10, bold=True)
        r += 1
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=10)
        if info["balanced"]:
            c = ws.cell(row=r, column=1,
                        value=f"结论：{y} 年内部往来合计为零，集团内部资金往来已完全对冲，"
                              f"说明 1222 全部为合并范围内主体之间的往来。")
            c.font = Font(name=FONT, size=9, bold=True, color="006100")
        else:
            c = ws.cell(row=r, column=1,
                        value=f"结论：{y} 年内部往来轧差后净额 {info['net']:,.2f} 元（"
                              f"{'贷方' if info['net'] < 0 else '借方'}），未清零。"
                              f"该金额不是「错误」，而是提示其中含非合并范围内主体的往来，或合并抵销未完整，"
                              f"必须按明细账定位对方后判定归属。")
            c.font = Font(name=FONT, size=9, bold=True, color="C00000")
        c.alignment = Alignment(vertical="top", wrap_text=True)
        ws.row_dimensions[r].height = 28
        r += 2

    # ---- 表 C：按公司 ----
    c = ws.cell(row=r, column=1, value="三、按公司汇总（已识别部分＋无客商盲区）")
    c.font = Font(name=FONT, size=11, bold=True, color="1F3864")
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=10)
    r += 1
    header(ws, r, [("年度", 1, 1), ("公司", 2, 2), ("已识别内部债权", 3, 3), ("已识别内部债务", 4, 4),
                   ("无客商·资产侧", 5, 5), ("无客商·负债侧", 6, 6), ("往来净额", 7, 7),
                   ("差额（本司为债权方）", 8, 8), ("差异笔数", 9, 9), ("核对结论", 10, 10)], height=34)
    r += 1
    for y in years:
        y_start = r
        cos = sorted({x.asset_co for x in recon if x.year == y} |
                     {x.liab_co for x in recon if x.year == y} |
                     {s.company for s in summary if s.year == y and s.rel == "unknown"})
        if not cos:
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=10)
            ws.cell(row=r, column=1, value=f"{y} 年：未识别到任何集团内挂账，本表无数据。").font = \
                Font(name=FONT, size=9, color="808080")
            r += 2
            continue
        for co in cos:
            sub = [x for x in recon if x.year == y and (x.asset_co == co or x.liab_co == co)]
            bad = [x for x in sub if getattr(x, "status", "") not in ("可抵销", "", "对手方未纳入导出")]
            oos = [x for x in sub if getattr(x, "status", "") == "对手方未纳入导出"]
            ws.cell(row=r, column=1, value=y).alignment = Alignment(horizontal="center")
            ws.cell(row=r, column=2, value=co)
            money(ws, r, 3, f'=SUMIFS({q(S03)}!$F$5:$F${s03_last},{q(S03)}!$A$5:$A${s03_last},A{r},'
                            f'{q(S03)}!$B$5:$B${s03_last},B{r})')
            money(ws, r, 4, f'=SUMIFS({q(S03)}!$I$5:$I${s03_last},{q(S03)}!$A$5:$A${s03_last},A{r},'
                            f'{q(S03)}!$C$5:$C${s03_last},B{r})')
            money(ws, r, 5, f'=SUMIFS({q(S_PARTY)}!$I$5:$I${s_party_last},{q(S_PARTY)}!$A$5:$A${s_party_last},A{r},'
                            f'{q(S_PARTY)}!$B$5:$B${s_party_last},B{r},{q(S_PARTY)}!$H$5:$H${s_party_last},"未见客商")')
            money(ws, r, 6, f'=SUMIFS({q(S_PARTY)}!$J$5:$J${s_party_last},{q(S_PARTY)}!$A$5:$A${s_party_last},A{r},'
                            f'{q(S_PARTY)}!$B$5:$B${s_party_last},B{r},{q(S_PARTY)}!$H$5:$H${s_party_last},"未见客商")')
            money(ws, r, 7, f"=(C{r}+E{r})-(D{r}+F{r})")
            money(ws, r, 8, f'=SUMIFS({q(S03)}!$K$5:$K${s03_last},{q(S03)}!$A$5:$A${s03_last},A{r},'
                            f'{q(S03)}!$B$5:$B${s03_last},B{r})')
            ws.cell(row=r, column=9, value=len(bad)).alignment = Alignment(horizontal="center")
            concl = "全部可抵销" if not bad and not oos else (
                f"{len(bad)} 笔需调整" if bad else "")
            if oos:
                concl = (concl + "；" if concl else "") + f"{len(oos)} 笔待补数据"
            cc = ws.cell(row=r, column=10, value=concl)
            cc.alignment = Alignment(horizontal="center")
            if bad:
                cc.font = Font(name=FONT, size=9, bold=True, color="C00000")
            elif oos:
                cc.font = Font(name=FONT, size=9, bold=True, color="1F4E79")
            r += 1
        ws.cell(row=r, column=2, value=f"{y} 年合计").font = Font(name=FONT, size=10, bold=True)
        for cc_ in (3, 4, 5, 6, 7, 8):
            money(ws, r, cc_, f"=SUM({get_column_letter(cc_)}{y_start}:{get_column_letter(cc_)}{r-1})")
        for cc_ in range(1, 11):
            ws.cell(row=r, column=cc_).fill = C_TOTAL_FILL
            ws.cell(row=r, column=cc_).font = Font(name=FONT, size=10, bold=True)
        r += 2

    autosize(ws, {1: 8, 2: 28, 3: 24, 4: 24, 5: 24, 6: 24, 7: 24, 8: 24, 9: 13, 10: 32})

    # ============ 06 数据校验 ============
    ws = wb.create_sheet(S06)
    r = 1
    ws.sheet_view.showGridLines = False
    sheet_title(ws, "数据校验与口径提示", 8,
                "生成核对表前必须先看这一页：勾稽不平、无客商辅助、名单外关联方都会直接影响核对结论")

    def block(title, note, cols_, rows_, color="1F3864"):
        nonlocal r
        r += 1
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(cols_))
        c = ws.cell(row=r, column=1, value=title)
        c.font = Font(name=FONT, size=11, bold=True, color=color)
        c.fill = C_SUB_FILL
        c.alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[r].height = 22
        r += 1
        if note:
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(cols_))
            c = ws.cell(row=r, column=1, value=note)
            c.font = Font(name=FONT, size=9, color="595959")
            c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
            ws.row_dimensions[r].height = 15 * (1 + len(note) // 70)
            r += 1
        for i, h in enumerate(cols_, start=1):
            cc = ws.cell(row=r, column=i, value=h)
            cc.font = Font(name=FONT, size=9, bold=True, color="FFFFFF")
            cc.fill = C_HEAD_FILL
            cc.alignment = Alignment(horizontal="center", vertical="center")
            cc.border = BORDER
        r += 1
        start = r
        for item in rows_:
            for i, v in enumerate(item, start=1):
                cc = ws.cell(row=r, column=i, value=v)
                cc.font = Font(name=FONT, size=9)
                cc.border = BORDER
                cc.alignment = Alignment(vertical="top", wrap_text=(i == len(item)))
            widths = [8, 34, 20, 18, 18, 18, 18, 18, 18, 16]
            last_w = widths[len(item) - 1] if len(item) <= len(widths) else 14
            fit_row(ws, r, [(item[-1], last_w)], base=12.5, min_h=16)
            r += 1
        return start, r - 1

    integ = data["integ"]

    scope = data.get("scope") or {}
    yrs = scope.get("years") or []
    scope_bad_here = not scope.get("consistent", True)
    if scope_bad_here:
        yo = data.get("year_orgs") or {}
        srows = []
        for i, c in enumerate(scope.get("union") or [], 1):
            marks = ["√" if c in (yo.get(y) or set()) else "×" for y in yrs]
            miss = "、".join(str(y) for y, m in zip(yrs, marks) if m == "×") or "—"
            srows.append([i, c] + marks + [miss])
        # 缺失的年份后面若还有列，用「—」补齐，保证列数一致
        ncol = 2 + len(yrs) + 1
        srows = [x + ["—"] * (ncol - len(x)) for x in srows]
        block("一、各年核算组织范围一致性",
              "多年度余额表常出现某年漏导子公司。后果很直接：漏掉的主体在本年没有账面，"
              "对手方挂的往来会被误判成「单边挂账」。必须先把导出范围统一，跨年度比较才有意义。"
              "标记 √ 表示该主体在该年余额表中出现，× 表示缺失。",
              ["序号", "核算主体"] + [f"{y} 年" for y in yrs] + ["缺失年度"],
              srows)

    oos = [x for x in recon if getattr(x, "status", "") == "对手方未纳入导出"]
    # 各年往来科目的明细行数 —— 直接反映「辅助核算到底启没启用」，
    # 没有明细行的科目，那一年就只能做总量层面核对。
    dc = data.get("detail_cnt") or {}
    roots = sorted({k[1] for k in dc})
    if roots:
        pref = "一之二" if scope_bad_here else "一"
        drows = []
        for rt in roots:
            lab = ASSET_SIDE.get(rt) or LIAB_SIDE.get(rt) or rt
            cnts = [dc.get((y, rt), 0) for y in yrs]
            flag = "全部年度均无明细" if not any(cnts) else (
                "、".join(f"{y} 年无明细" for y, n in zip(yrs, cnts) if n == 0) or "—")
            drows.append([rt, lab] + cnts + [flag])
        block(f"{pref}、各年往来科目明细行数（辅助核算启用程度）",
              "0 行表示该年这个科目没有任何下级明细，只有公司层合计 —— 这种情况下无法判断对方是谁，"
              "只能做总量核对。同一集团不同年度导出模板不一致时，跨年度比较会失真。",
              ["科目", "名称"] + [f"{y} 年" for y in yrs] + ["提示"],
              drows)
    if oos:
        pref = "一之三" if scope_bad_here else "一之二"
        block(f"{pref}、因对手方未纳入导出而无法核对的往来",
              "这些往来本身存在，但缺的那一方本年没有提供余额表，无法确认其账面金额。"
              "它们不是账务差异，补导出即可核对；若该主体本年已出合并范围，应按处置单独说明。",
              ["年度", "挂账公司", "对手方（未导出）", "科目", "金额", "结论"],
              [[x.year, (x.liab_co if x.out_of_scope == x.asset_co else x.asset_co),
                x.out_of_scope, x.pair_key,
                round(abs(x.liab_amt) if x.out_of_scope == x.asset_co else abs(x.asset_amt), 2),
                "待补导出对手方余额表"] for x in oos[:200]])

    block("二、明细层与公司层勾稽",
          "仅比较同时具备公司层行与明细行的科目，且比的是净额（借－贷）——公司层行按净额列示，"
          "明细层借贷分列，分别比借贷会误报。净额不平说明源表有漏行、合并层级行混入或明细被截断，"
          "核对结果不可直接采信。没有明细行的科目不在此表，见下方第二节。",
          ["年度", "公司", "科目", "公司层借方", "公司层贷方", "公司层净额",
           "明细层借方", "明细层贷方", "明细层净额", "净额差异"],
          [[x["year"], x["company"], x["code"], x["company_dr"], x["company_cr"], x["company_net"],
            x["detail_dr"], x["detail_cr"], x["detail_net"], x["diff"]] for x in integ]
          or [["—"] * 10])
    if not integ:
        ws.cell(row=r - 1, column=1, value="全部往来科目明细层与公司层勾稽一致。").font = Font(name=FONT, size=9, color="006100")

    no_party = data["no_party"]
    # ★ 两种「没有对方单位」性质完全不同，必须分表列，否则会把导出问题说成账务问题
    np_nosub = [x for x in no_party if not x.get("has_sub", False)]
    np_nopty = [x for x in no_party if x.get("has_sub", False)]

    def _np(x):
        return [x["year"], x["company"], x["code"], x["name"],
                x["ending_dr"], x["ending_cr"], round(x["ending_dr"] - x["ending_cr"], 2)]

    tot_nosub = round(sum(abs(x["ending_dr"] - x["ending_cr"]) for x in np_nosub), 2)
    tot_nopty = round(sum(abs(x["ending_dr"] - x["ending_cr"]) for x in np_nopty), 2)
    # 三-B 还要收「有明细行、但明细行本身没填客商」的情况（01 里对方单位显示「明细未标客商」），
    # 否则这批钱在两张表上都找不到，等于凭空消失。
    _detail_nopty = [s for s in summary
                     if s.rel == "unknown" and s.party == "（明细未标客商）"]
    _npt_extra = round(sum(abs(s.ending_dr - s.ending_cr) for s in _detail_nopty), 2)

    block("三-A、仅到一级科目·导出未展开下级（数据粒度问题，不是账务问题）",
          ("这些科目在该年度的余额表里只有 4 位一级科目行，一行都没有下级科目（122101/122102…）。"
           "一级科目行本来就是下级科目的汇总，它没有客商是数据结构决定的，不能据此认定企业未设辅助核算。"
           "处理办法：重新导出时勾选「显示下级科目」并保留辅助核算维度，本表即可逐户核对，无需客户补账。"
           f"合计净额 {tot_nosub:,.2f} 元。") if np_nosub else
          "本次各年余额表均已展开到下级科目（有 122101/122202 这样的明细行），不存在「只导到一级科目」的情形，"
          "故本段为空。换句话说：没有客商的余额不是导出设置造成的，全部落在下面的三-B。",
          ["年度", "公司", "科目编码", "科目名称", "期末借方", "期末贷方", "净额"],
          [_np(x) for x in sorted(np_nosub, key=lambda z: (z["year"], -abs(z["ending_dr"] - z["ending_cr"])))]
          or [["—"] * 7])

    _npt_rows = [_np(x) for x in sorted(np_nopty, key=lambda z: (z["year"], -abs(z["ending_dr"] - z["ending_cr"])))]
    _npt_rows += [[s.year, s.company, s.code,
                   f"{s.name}（明细行未填客商）", s.ending_dr, s.ending_cr, s.signed]
                  for s in sorted(_detail_nopty, key=lambda z: (z.year, z.company, z.code))]
    _fam_np: Dict[Tuple, float] = defaultdict(float)
    for x in np_nopty:
        _fam_np[(x["year"], x["code"])] += (x["ending_dr"] - x["ending_cr"])
    netted_nopty = round(sum(abs(v) for v in _fam_np.values()), 2)
    block("三-B、已展开下级、但余额没有对应客商（账务问题，需客户补录）",
          "分两种：①残差——下级科目的余额比它的客商明细多出来一块，差额就是没录客商的部分；"
          "②明细行本身没填客商——有明细、金额也有，但「核算维度」里只有款项性质/项目、没有客商段。"
          "两种都属于账务录入缺失，无法判断对方是谁，应要求子公司补录客商，或取明细账逐笔核对。"
          f"逐行相加 {round(tot_nopty + _npt_extra, 2):,.2f} 元（残差 {tot_nopty:,.2f}、明细未填 {_npt_extra:,.2f}）；"
          f"同一科目族跨公司一借一贷轧差后 {netted_nopty:,.2f} 元，加上明细行未填客商的部分，"
          f"就是结论里的盲区金额 {blind_amt:,.2f} 元。两个数不一样是因为逐行取了绝对值，"
          "合并抵销看的是轧差后的数。",
          ["年度", "公司", "科目编码", "科目名称", "期末借方", "期末贷方", "净额"],
          _npt_rows or [["—"] * 7])

    related = [s for s in summary if s.rel == "related"]
    block("四、客商编码落在内部段、但不在集团名单内（疑似关联方）",
          "客商编码 20xx 段通常预留给集团内主体。这些单位未出现在核算组织名单中，"
          "可能是母公司、兄弟公司或已注销主体 —— 不属于合并抵销范围，但属于关联方披露范围，需单独确认。",
          ["年度", "挂账公司", "科目", "对方编码", "对方单位", "期末借方", "期末贷方", "净额"],
          [[s.year, s.company, f"{s.code} {s.name}", s.party_code, s.party,
            s.ending_dr, s.ending_cr, s.signed] for s in related[:200]] or [["—"] * 8])

    self_rows = [s for s in summary if s.rel == "self"]
    block("五、客商档案选成本公司（自挂自）",
          "同一主体在自己账上既挂应收又挂应付，多为客商档案误选。这类余额在合并层面无法抵销，必须重分类。",
          ["年度", "公司", "科目", "期末借方", "期末贷方", "净额"],
          [[s.year, s.company, f"{s.code} {s.name}", s.ending_dr, s.ending_cr, s.signed] for s in self_rows[:200]]
          or [["—"] * 6])

    autosize(ws, {1: 8, 2: 40, 3: 20, 4: 18, 5: 18, 6: 18, 7: 18, 8: 18, 9: 18, 10: 16})

    wb.calculation.fullCalcOnLoad = True
    wb.save(out)
    return out


def main():
    ap = argparse.ArgumentParser(description="集团内部往来核对")
    ap.add_argument("--input", action="append", help="YEAR=路径，或直接给路径（从文件名/表头推断年度）")
    ap.add_argument("--dir", help="目录：批量读取目录下所有 xlsx")
    ap.add_argument("--pattern", help="配合 --dir：只读文件名包含该子串的文件，如 --pattern 示例集团")
    ap.add_argument("--out", required=True, help="输出 xlsx 路径")
    ap.add_argument("--tolerance", type=float, default=0.01, help="容差，默认 0.01 元")
    ap.add_argument("--companies", help="集团主体名单（xlsx 单列或 txt 每行一个），不传则取源表全部核算组织")
    ap.add_argument("--include-external", action="store_true", help="01 往来汇总表中逐户列出集团外单位（默认按年·公司·科目轧差合并）")
    args = ap.parse_args()

    paths = parse_inputs(args)
    if not paths:
        ap.error("必须提供 --input 或 --dir")

    print("读取数据源…")
    data = build(paths, read_company_list(args.companies), args.tolerance, args.include_external)
    print(f"  合计行={len(data['rows'])}  集团主体={len(data['orgs'])}  "
          f"往来明细={len(data['summary'])}  核对行={len(data['recon'])}")
    if data.get("skipped"):
        print(f"  ⚠ 跳过 {len(data['skipped'])} 个无法解析的文件：")
        for fn, err in data["skipped"]:
            print(f"    - {fn}")

    out = args.out
    os.makedirs(os.path.dirname(os.path.abspath(out)) or ".", exist_ok=True)
    write_workbook(data, out, args.tolerance, args.include_external)

    st = defaultdict(int)
    for x in data["recon"]:
        st[getattr(x, "status", "")] += 1
    print("\n核对结果：")
    for k, v in sorted(st.items(), key=lambda kv: -kv[1]):
        print(f"  {k or '—':<8} {v:>4} 行")
    print(f"\n输出：{out}")


if __name__ == "__main__":
    try:
        main()
    except Exception:
        traceback.print_exc()
        sys.exit(1)
