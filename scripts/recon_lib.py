# -*- coding: utf-8 -*-
"""
集团内部往来核对 —— 核心库

职责：
  1. 解析用友/金蝶导出的「科目余额表」（识别双行表头，兼容列序变化）
  2. 分层识别：汇总行 / 公司层行 / 明细行，并做公司层与明细层的勾稽校验
  3. 解析核算维度（客商:编码,名称;业务性质:xx;项目:xx）
  4. 集团内主体判定（名称规范化 + 客商编码段 + 排除词）
  5. 按「资产方 ↔ 负债方」配对，计算差额并定性

设计原则：任何金额都来自源文件，绝不推算；无法判定的一律标注「待人工确认」。
"""
from __future__ import annotations

import os
import re
import unicodedata
from collections import defaultdict
from dataclasses import dataclass, field
from typing import Dict, Iterable, List, Optional, Tuple

import openpyxl

# ---------------------------------------------------------------------------
# 科目配对规则
# ---------------------------------------------------------------------------

# 资产侧（挂账方为债权人，正常为借方余额）
ASSET_SIDE: Dict[str, str] = {
    "1121": "应收票据",
    "1122": "应收账款",
    "1123": "预付款项",
    "1131": "应收股利",
    "1132": "应收利息",
    "1221": "其他应收款",
    "1222": "内部往来",
}

# 负债侧（挂账方为债务人，正常为贷方余额）
LIAB_SIDE: Dict[str, str] = {
    "2201": "应付票据",
    "2202": "应付账款",
    "2203": "预收款项",
    "2231": "应付利息",
    "2232": "应付股利",
    "2241": "其他应付款",
    "1222": "内部往来",
}

# 同质科目对：资产科目 -> 负债科目
PAIR_OF: Dict[str, str] = {
    "1121": "2201",
    "1122": "2202",
    "1123": "2203",
    "1131": "2232",
    "1132": "2231",
    "1221": "2241",
    "1222": "1222",
}

# 反向映射（负债科目 → 对应资产科目），判断「跨科目」时两侧都要查
_REV_PAIR: Dict[str, str] = {v: k for k, v in PAIR_OF.items()}

# 配对组的规范名称（用于输出"往来类别"列）
PAIR_LABEL: Dict[str, str] = {
    "1121-2201": "应收/应付票据",
    "1122-2202": "应收/应付账款",
    "1123-2203": "预付/预收款项",
    "1131-2232": "应收/应付股利",
    "1132-2231": "应收/应付利息",
    "1221-2241": "其他应收/其他应付",
    "1222-1222": "内部往来",
}

# 需要提示「该科目未启用客商辅助核算」的清单
NO_PARTY_HINT = "该科目明细层未启用客商辅助核算，无法按对方单位配对"

# 「内部往来」：科目性质决定其必然是集团内部往来，一借一贷在合并层面天然对冲
INTERNAL_ONLY_CODE = "1222"

# 各软件对「对方单位」这个辅助核算项的叫法不同，按优先级取第一个命中的
PARTY_KEYS = ("客商", "客户", "供应商", "往来单位", "对方单位", "单位")


def get_party(dims: Dict[str, str]) -> str:
    for k in PARTY_KEYS:
        if k in dims and dims[k]:
            return dims[k]
    return ""

# ---------------------------------------------------------------------------
# 名称规范化
# ---------------------------------------------------------------------------

# 从长到短，避免「有限公司」先被「公司」截掉
_SUFFIXES = [
    "有限责任公司", "股份有限公司", "有限公司", "有限", "公司", "集团",
    "厂", "中心", "经营部", "商店", "门市部",
]
_PREFIXES = ["成都市", "成都", "四川省", "四川", "中国"]

# 这些后缀说明主体不是同一个法人，命中即排除（工会/食堂/党委多为独立核算的其他主体）。
# 注意：「项目部」「分公司」「办公室」不在排除之列 —— 它们与母公司同一法人，
# 与母公司的往来在合并层面必须抵销，归到母公司反而是正确做法。
_EXCLUDE_TOKENS = [
    "工会", "委员会", "食堂", "党支部", "党委", "职工",
    "筹备组", "清算组", "管委会",
]

# 「办公室」在集团名单里是真实主体（军队转业干部住房开发办公室），
# 所以排除词只对「客商名 ≠ 名单名」时生效，见 resolve_party。

_PUNCT_RE = re.compile(r"[\s\u3000（）()\[\]【】、,，.。·\-—_/\\]+")


def _nfkc(s: str) -> str:
    return unicodedata.normalize("NFKC", str(s or "")).strip()


def norm_name(s: str) -> str:
    """去标点、去括号内容、去地域前缀、去企业后缀，用于宽松比对。"""
    s = _nfkc(s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)  # 去掉括号及内容（如「（合并）」）
    s = _PUNCT_RE.sub("", s)
    changed = True
    while changed:
        changed = False
        for suf in _SUFFIXES:
            if len(s) > len(suf) + 2 and s.endswith(suf):
                s = s[: -len(suf)]
                changed = True
                break
    for pre in _PREFIXES:
        if len(s) > len(pre) + 2 and s.startswith(pre):
            s = s[len(pre):]
            break
    return s


def looks_like_same_legal_entity(party: str, target: str) -> bool:
    """party 是否就是 target（同一法人），而不是 target 的工会/食堂/项目部。"""
    if _nfkc(party) == _nfkc(target):
        return True
    pt = _nfkc(party)
    # 客商名 = 目标名 + 排除词后缀  → 不是同一主体
    for tok in _EXCLUDE_TOKENS:
        if tok in pt and tok not in _nfkc(target):
            return False
    # 目标名完整出现在客商名里，且没有多余实义成分
    if _nfkc(target) in pt:
        extra = pt.replace(_nfkc(target), "")
        extra = _PUNCT_RE.sub("", extra)
        return len(extra) <= 4
    return norm_name(party) == norm_name(target) and len(norm_name(target)) >= 4


# ---------------------------------------------------------------------------
# 数据结构
# ---------------------------------------------------------------------------

@dataclass
class BalanceRow:
    year: int
    company: str            # 核算组织（挂账方）
    code: str               # 科目编码
    name: str               # 科目名称
    dim_raw: str            # 核算维度原文
    dims: Dict[str, str]    # 解析后的维度
    level: str              # 'total' | 'company' | 'detail'
    opening_dr: float = 0.0
    opening_cr: float = 0.0
    period_dr: float = 0.0
    period_cr: float = 0.0
    ending_dr: float = 0.0
    ending_cr: float = 0.0
    src_file: str = ""
    src_row: int = 0


@dataclass
class ReconsRow:
    """核对表一行 = 一个 (年度, 资产方, 负债方)，金额为该公司对该对手方全部往来科目的净额"""
    year: int
    asset_co: str
    liab_co: str
    pair_key: str
    asset_code: str
    liab_code: str
    asset_amt: float = 0.0
    liab_amt: float = 0.0
    asset_refs: List[Tuple[str, str, int, float]] = field(default_factory=list)
    liab_refs: List[Tuple[str, str, int, float]] = field(default_factory=list)
    # refs 元素：(对方单位, 科目编码, 汇总表行号, 金额)
    asset_sub: Dict[str, float] = field(default_factory=dict)   # 资产方按一级科目拆的净额
    liab_sub: Dict[str, float] = field(default_factory=dict)    # 负债方按一级科目拆的净额
    asset_net: float = 0.0   # 资产方对该对手方的净额（借−贷，正=债权）
    liab_net: float = 0.0    # 负债方对该对手方的净额（借−贷，负=债务）
    asset_sign: int = 1      # 03 表公式取数符号：余额＝sign×Σ(01 净额)
    liab_sign: int = -1
    out_of_scope: str = ""   # 缺失的那一方本年不在核算组织名单内（数据范围问题，非账务差异）

    @property
    def diff(self) -> float:
        return round(self.asset_amt - self.liab_amt, 2)


# ---------------------------------------------------------------------------
# 余额表解析
# ---------------------------------------------------------------------------

_NUM_CLEAN = re.compile(r"[,\s¥￥]")


def _to_num(v) -> float:
    if v is None:
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = _NUM_CLEAN.sub("", str(v))
    if s in ("", "-", "—", "--", "nan", "None"):
        return 0.0
    try:
        return float(s)
    except ValueError:
        return 0.0


def _is_blank(v) -> bool:
    return v is None or str(v).strip() == ""


def locate_headers(ws) -> Tuple[int, Dict[Tuple[str, str], int], Dict[str, int]]:
    """
    返回 (表头主行号, {(分组名, 子列名): 列号}, {基础列名: 列号})

    兼容两种导出：
      A. 第3行分组（年初余额/期初余额/本期发生额/本年累计/期末余额），第4行 借/贷 数量/金额
      B. 单行表头，列名自带「期末余额借方」之类
    """
    base_names = ["序号", "科目编码", "科目名称", "核算组织", "核算维度", "计量单位"]
    hdr_row = None
    for r in range(1, min(ws.max_row, 20) + 1):
        vals = [str(ws.cell(row=r, column=c).value or "").strip() for c in range(1, min(ws.max_column, 40) + 1)]
        if "科目编码" in vals and "科目名称" in vals:
            hdr_row = r
            break
    if hdr_row is None:
        raise ValueError("未找到表头行（需包含『科目编码』与『科目名称』）")

    maxc = ws.max_column
    base: Dict[str, int] = {}
    for c in range(1, maxc + 1):
        v = str(ws.cell(row=hdr_row, column=c).value or "").strip()
        if v in base_names and v not in base:
            base[v] = c

    groups: Dict[Tuple[str, str], int] = {}
    group_row_vals = {}
    for c in range(1, maxc + 1):
        v = str(ws.cell(row=hdr_row, column=c).value or "").strip()
        if v:
            group_row_vals[c] = v

    # 分组列的右边界
    group_cols = sorted(group_row_vals.items())
    sub_row = hdr_row + 1
    has_sub = any(
        str(ws.cell(row=sub_row, column=c).value or "").strip() in ("借方金额", "贷方金额")
        for c in range(1, maxc + 1)
    )

    if has_sub:
        for i, (c0, gname) in enumerate(group_cols):
            if gname in base_names:
                continue
            c1 = group_cols[i + 1][0] - 1 if i + 1 < len(group_cols) else maxc
            for c in range(c0, c1 + 1):
                sub = str(ws.cell(row=sub_row, column=c).value or "").strip()
                if sub:
                    groups[(gname, sub)] = c
    else:
        # 单行表头：列名形如「期末余额借方金额」
        for c in range(1, maxc + 1):
            v = str(ws.cell(row=hdr_row, column=c).value or "").strip()
            for g in ("年初余额", "期初余额", "本期发生额", "本年累计", "期末余额"):
                if v.startswith(g) and len(v) > len(g):
                    sub = v[len(g):]
                    if sub in ("借方金额", "贷方金额", "借方数量", "贷方数量"):
                        groups[(g, sub)] = c

    if ("期末余额", "借方金额") not in groups:
        raise ValueError(f"未定位到『期末余额-借方金额』列，已识别：{list(groups)}")
    return hdr_row, groups, base


def load_balance_table(path: str, year: Optional[int] = None) -> Tuple[List[BalanceRow], dict]:
    """解析单个余额表文件，返回 (行列表, 元信息)。"""
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.worksheets[0]

    hdr_row, groups, base = locate_headers(ws)

    def gcol(g: str, sub: str) -> Optional[int]:
        return groups.get((g, sub))

    c_code = base["科目编码"]
    c_name = base["科目名称"]
    c_org = base.get("核算组织")
    c_dim = base.get("核算维度")

    # 期间信息（表头第2行通常写「核算组织：xx; 开始期间：2025年1期; ...」）
    meta_txt = ""
    for r in range(1, hdr_row):
        v = str(ws.cell(row=r, column=1).value or "")
        if "期间" in v or "核算组织" in v:
            meta_txt = v
            break
    if year is None:
        m = re.search(r"(\d{4})\s*年", meta_txt)
        year = int(m.group(1)) if m else 0

    rows: List[BalanceRow] = []
    for r in range(hdr_row + 2, ws.max_row + 1):
        code = ws.cell(row=r, column=c_code).value
        name = ws.cell(row=r, column=c_name).value
        if _is_blank(code):
            continue
        code = str(code).strip()
        name = str(name or "").strip()
        if code == "" or name in ("合计", "总计"):
            continue
        # 只保留明细科目（编码不重复的全科目表里，父级科目也可能出现，按编码位数判断不可靠，全部保留）
        org = str(ws.cell(row=r, column=c_org).value or "").strip() if c_org else ""
        dim_raw = str(ws.cell(row=r, column=c_dim).value or "").strip() if c_dim else ""

        if _is_blank(org) and _is_blank(dim_raw):
            level = "total"
        elif not _is_blank(org) and _is_blank(dim_raw):
            level = "company"
        else:
            level = "detail"

        row = BalanceRow(
            year=year,
            company=org,
            code=code,
            name=name,
            dim_raw=dim_raw,
            dims=parse_dims(dim_raw),
            level=level,
            opening_dr=_to_num(ws.cell(row=r, column=gcol("期初余额", "借方金额")).value) if gcol("期初余额", "借方金额") else 0.0,
            opening_cr=_to_num(ws.cell(row=r, column=gcol("期初余额", "贷方金额")).value) if gcol("期初余额", "贷方金额") else 0.0,
            period_dr=_to_num(ws.cell(row=r, column=gcol("本期发生额", "借方金额")).value) if gcol("本期发生额", "借方金额") else 0.0,
            period_cr=_to_num(ws.cell(row=r, column=gcol("本期发生额", "贷方金额")).value) if gcol("本期发生额", "贷方金额") else 0.0,
            ending_dr=_to_num(ws.cell(row=r, column=gcol("期末余额", "借方金额")).value),
            ending_cr=_to_num(ws.cell(row=r, column=gcol("期末余额", "贷方金额")).value),
            src_file=os.path.basename(path),
            src_row=r,
        )
        rows.append(row)

    meta = {
        "file": path,
        "sheet": ws.title,
        "year": year,
        "header_row": hdr_row,
        "meta_text": meta_txt,
        "companies": sorted({x.company for x in rows if x.company}),
    }
    wb.close()
    return rows, meta


def parse_dims(s: str) -> Dict[str, str]:
    """『客商:2001,示例集团甲公司;业务性质:其他』 -> dict"""
    out: Dict[str, str] = {}
    if not s:
        return out
    s = _nfkc(s).replace("：", ":")
    for seg in re.split(r"[;；]", s):
        seg = seg.strip()
        if not seg or ":" not in seg:
            continue
        k, v = seg.split(":", 1)
        out[k.strip()] = v.strip()
    return out


def split_party(v: str) -> Tuple[str, str]:
    """『2001,示例集团甲公司』 -> ('2001','示例集团甲公司')"""
    v = str(v or "").strip()
    if "," in v:
        a, b = v.split(",", 1)
        return a.strip(), b.strip()
    return "", v


# ---------------------------------------------------------------------------
# 集团内主体判定
# ---------------------------------------------------------------------------

class PartyResolver:
    def __init__(self, group_names: Iterable[str], internal_code_pattern: str = r"^20\d{2}$"):
        cleaned = [_nfkc(n) for n in group_names if n and str(n).strip()]
        self.group = list(dict.fromkeys(cleaned))
        self.norm_map = {}
        for n in self.group:
            self.norm_map.setdefault(norm_name(n), n)
        self.code_re = re.compile(internal_code_pattern)
        # 已知的内部客商编码 -> 名称（从数据里学习）
        self.learned_codes: Dict[str, str] = {}

    def learn(self, rows: Iterable[BalanceRow]):
        for r in rows:
            if r.level != "detail":
                continue
            pv = get_party(r.dims)
            if not pv:
                continue
            code, name = split_party(pv)
            if code and self.code_re.match(code):
                self.learned_codes.setdefault(code, name)

    def resolve(self, code: str, name: str) -> Tuple[str, str]:
        """
        返回 (判定, 命中的集团主体名)
        判定取值：
          'internal'   集团内（在合并/核算范围内）
          'related'    关联方但不在名单内（客商编码 2xxx 却不在集团名单）
          'external'   集团外
        """
        name = _nfkc(name)
        if not name:
            return "external", ""

        # 1) 编码段是强证据
        code_hit = bool(code and self.code_re.match(code))
        # 2) 名称精确/规范化命中
        exact = name if name in self.group else None
        normed = self.norm_map.get(norm_name(name))

        for cand in self.group:
            if looks_like_same_legal_entity(name, cand):
                return "internal", cand
        if exact:
            return "internal", exact
        if normed:
            return "internal", normed
        if code_hit:
            # 编码在内部段，但名称对不上名单 —— 关联方但不在合并范围
            return "related", name
        return "external", name


# ---------------------------------------------------------------------------
# 汇总与配对
# ---------------------------------------------------------------------------

def check_integrity(rows: List[BalanceRow], tol: float = 0.01,
                    only_intercompany: bool = True) -> List[dict]:
    """
    勾稽校验：明细层按（公司,科目）汇总 应等于 公司层行。

    只比较「两侧都有行」的科目 —— 若某科目根本没有明细行（未启用辅助核算），
    明细合计必然为 0，那不是勾稽不平，而是无明细，已在「无客商辅助」清单中单列。
    默认只校验往来科目，其余科目的勾稽与往来核对无关，避免噪音。
    """
    comp: Dict[Tuple, Dict[str, float]] = defaultdict(lambda: defaultdict(float))
    detail: Dict[Tuple, Dict[str, float]] = defaultdict(lambda: defaultdict(float))
    for r in rows:
        if only_intercompany:
            rt = root_of(r.code)
            if rt not in ASSET_SIDE and rt not in LIAB_SIDE:
                continue
        k = (r.year, r.company, r.code)
        if r.level == "company":
            comp[k]["dr"] += r.ending_dr
            comp[k]["cr"] += r.ending_cr
        elif r.level == "detail":
            detail[k]["dr"] += r.ending_dr
            detail[k]["cr"] += r.ending_cr

    out = []
    for k in sorted(set(comp) & set(detail)):
        c, d = comp[k], detail[k]
        cdr, ccr = round(c.get("dr", 0.0), 2), round(c.get("cr", 0.0), 2)
        ddr, dcr = round(d.get("dr", 0.0), 2), round(d.get("cr", 0.0), 2)
        # 必须比净额：公司层行是按净额列示的，明细层则借贷分列。
        # 示例丁公司 2203 公司层借 208,745.61，明细层借 352,769.40/贷 144,023.79，
        # 分别比借贷会误报，比净额才一致。
        cnet, dnet = round(cdr - ccr, 2), round(ddr - dcr, 2)
        if abs(cnet - dnet) > tol:
            out.append({
                "year": k[0], "company": k[1], "code": k[2],
                "company_dr": cdr, "company_cr": ccr, "company_net": cnet,
                "detail_dr": ddr, "detail_cr": dcr, "detail_net": dnet,
                "diff": round(dnet - cnet, 2),
            })
    return out


def root_of(code: str) -> str:
    """
    取 4 位一级科目。余额表的辅助核算常常挂在下级明细科目上
    （1222 内部往来 的客商挂在 122202 上，一级科目本身没有明细行），
    只认 4 位编码会把这类往来全部漏掉。
    """
    c = (code or "").strip()
    return c[:4] if len(c) >= 4 else c


@dataclass
class PartySummary:
    """往来汇总（公司×科目×客商，核对表的公式底座）"""
    year: int
    company: str
    code: str
    name: str
    party_code: str
    party: str
    rel: str           # internal / related / external / self / unknown
    ending_dr: float
    ending_cr: float
    side: str          # 'asset' / 'liab'
    root: str = ""     # 4 位一级科目，配对与方向判定都按它
    src_rows: List[int] = field(default_factory=list)

    @property
    def signed(self) -> float:
        """按科目正常方向取正数：资产类=借-贷，负债类=贷-借"""
        if self.side == "asset":
            return round(self.ending_dr - self.ending_cr, 2)
        return round(self.ending_cr - self.ending_dr, 2)


def build_party_summary(
    rows: List[BalanceRow],
    resolver: PartyResolver,
    include_external: bool = True,
) -> Tuple[List[PartySummary], List[dict]]:
    """
    构建往来汇总（公司×科目×客商）。只处理往来科目（按 4 位一级科目归族）。

    科目常常是多级的（1222 内部往来 → 122201 / 122202，客商挂在下级），
    因此必须按族处理，不能按 4 位编码逐条过滤：

      · 明细行（有客商）→ 按 (公司, 下级科目, 对方) 汇总
      · 族总额 = 族内「最短编码」的公司层行（父行 = 子行之和，不能同时累加）
      · 残差 = 族总额 − 全部明细行 → 即该族里没设辅助核算的部分，记为盲区

    残差这一步不能省：2241 下 224102、224199 只有公司层行没有明细，
    若只取明细，这部分钱会静默消失，盲区被严重低估。
    返回 (汇总列表, 无客商/残差的提示列表)
    """
    agg: Dict[Tuple, PartySummary] = {}
    no_party: List[dict] = []

    # 按 (年, 公司, 4位科目) 分族
    fam: Dict[Tuple, List[BalanceRow]] = defaultdict(list)
    for r in rows:
        root = root_of(r.code)
        if root not in ASSET_SIDE and root not in LIAB_SIDE:
            continue
        fam[(r.year, r.company, root)].append(r)

    for (year, company, root), grp in fam.items():
        side = "asset" if root in ASSET_SIDE else "liab"
        label = (ASSET_SIDE if side == "asset" else LIAB_SIDE).get(root, root)

        comp = [r for r in grp if r.level == "company"]
        details = [r for r in grp if r.level == "detail"]

        # 族总额取最短编码的公司层行；没有公司层行则退回明细合计
        total_dr = total_cr = 0.0
        if comp:
            tmin = min(len(r.code) for r in comp)
            total_dr = sum(r.ending_dr for r in comp if len(r.code) == tmin)
            total_cr = sum(r.ending_cr for r in comp if len(r.code) == tmin)

        def put(code, cname, pcode, pname, rel, dr, cr, srcs):
            key = (year, company, code, pname)
            if key not in agg:
                agg[key] = PartySummary(
                    year=year, company=company, code=code, name=cname,
                    party_code=pcode, party=pname, rel=rel,
                    ending_dr=0.0, ending_cr=0.0, side=side, root=root,
                )
            a = agg[key]
            a.ending_dr = round(a.ending_dr + dr, 2)
            a.ending_cr = round(a.ending_cr + cr, 2)
            a.src_rows.extend(srcs)

        explained_dr = explained_cr = 0.0
        for r in details:
            pv = get_party(r.dims)
            pcode, pname = split_party(pv)
            if not pname:
                # 明细存在但没有客商（只有业务性质/项目），记为未指明
                pname, pcode, rel = "（明细未标客商）", "", "unknown"
            else:
                rel, hit = resolver.resolve(pcode, pname)
                if hit and _nfkc(hit) == _nfkc(company):
                    rel = "self"
            put(r.code, r.name, pcode, pname, rel, r.ending_dr, r.ending_cr, [r.src_row])
            explained_dr += r.ending_dr
            explained_cr += r.ending_cr

        if comp:
            # 只能用净额算残差：公司层行按净额列示，明细行借贷分列，
            # 借贷分别相减会得到负数「伪列」（某公司父行借 0、明细却含借方发生额）。
            res = round((total_dr - total_cr) - (explained_dr - explained_cr), 2)
            if abs(res) > 0.004:
                # ★ 两种「没有对方单位」必须分开，定性完全不同：
                #   no_sub   该族只有 4 位一级科目行，没有任何下级科目行
                #            → 是「导出没展开下级科目」，不是企业没设辅助核算。
                #              一级科目行本来就是 122101/122102 那几行的汇总，
                #              它当然没有客商，这是数据结构决定的，不是账务缺陷。
                #   no_party 该族有下级科目行，但下级科目没挂客商
                #            → 是账务上确实没录辅助核算，要客户补。
                has_sub = any(len(r.code) > 4 for r in grp)
                if not has_sub:
                    tag = "（仅到一级科目·下级未展开）"
                    gap = "no_sub"
                elif details:
                    tag = "（下级科目未设客商）"
                    gap = "no_party"
                else:
                    tag = "（下级科目未设客商）"
                    gap = "no_party"
                put(root, label, "", tag, "unknown",
                    max(res, 0.0), max(-res, 0.0), [])
                no_party.append({
                    "year": year, "company": company, "code": root, "name": label,
                    "ending_dr": max(res, 0.0), "ending_cr": max(-res, 0.0),
                    "has_detail": bool(details),
                    "has_sub": has_sub,
                    "gap": gap,
                    "n_sub": len({r.code for r in grp if len(r.code) > 4}),
                })

    out = [v for v in agg.values() if abs(v.ending_dr) > 0.004 or abs(v.ending_cr) > 0.004]
    if not include_external:
        out = [v for v in out if v.rel != "external"]
    out.sort(key=lambda x: (x.year, x.company, x.root, x.code, x.party))
    return out, no_party


def pair_reconcile(
    summary: List[PartySummary],
    tol: float = 0.01,
    year_orgs: Optional[Dict[int, set]] = None,
) -> List[ReconsRow]:
    """
    配对：按「对手方」轧差，一行 = 一家公司对另一家公司的全部往来净额。

    ★ 为什么不按科目对分桶（2026-12 用真实数据验证后改的）：
      同一个经济往来，甲公司可能记 1221 其他应收、乙公司记 1222 内部往来。
      若按「1221↔2241」「1222↔1222」分桶，这两行永远进不了同一个桶，
      结果就是同一对公司被报成两笔「单边挂账」，且金额一正一负刚好抵掉 ——
      看着像两笔问题，其实是一笔完全能抵销的往来被科目口径拆开了。
      合并抵销本来就是按对手方净额抵，所以这里先按 (年, 公司, 对方) 把
      1122/1123/1221/1222/2202/2203/2241 的「借−贷」全部相加，再配对。

    净额为正 = 对方欠本公司（债权）；为负 = 本公司欠对方（债务）。
    一对公司只需一行：资产方（债权人）余额取正的净额，负债方（债务人）余额取负净额的相反数。
    year_orgs 给出「每一年各自的核算组织名单」，用来识别「对手方未纳入导出」。
    """
    # 第一步：按 (年, 公司, 对方) 汇总净额，同时留下可回溯的行号
    agg: Dict[Tuple, dict] = {}
    order: List[Tuple] = []

    for s in summary:
        if s.rel not in ("internal", "self"):
            continue  # 集团外、名单外关联方、无客商辅助的余额不参与配对
        key = (s.year, s.company, s.party)
        d = agg.get(key)
        if d is None:
            d = agg[key] = {"net": 0.0, "refs": [], "roots": [], "sub": {}}
            order.append(key)
        net = round(s.ending_dr - s.ending_cr, 2)
        d["net"] = round(d["net"] + net, 2)
        d["refs"].append((s.party, s.code, 0, net))
        if s.root not in d["roots"]:
            d["roots"].append(s.root)
        d["sub"][s.root] = round(d["sub"].get(s.root, 0.0) + net, 2)

    # 第二步：把 A→B 与 B→A 合成一对
    out: List[ReconsRow] = []
    done: set = set()

    def label_of(roots: List[str]) -> str:
        rs = set(roots)
        if rs <= {"1222"}:
            return "内部往来"
        if rs <= {"1122", "2202"}:
            return "购销往来"
        if rs <= {"1123", "2203"}:
            return "预付/预收"
        if rs <= {"1221", "2241"}:
            return "其他应收/其他应付"
        if rs <= {"1131", "1132", "2231", "2232"}:
            return "应收/应付利息股利"
        return "跨科目"   # 具体科目见 03 的资产方/负债方科目两列，这里不再重复，否则列宽放不下

    for key in order:
        if key in done:
            continue
        year, co, party = key
        d = agg[key]
        rev = (year, party, co)
        e = agg.get(rev)
        done.add(key)
        done.add(rev)

        a, b = d["net"], (e["net"] if e else 0.0)
        if abs(a) <= tol / 2 and abs(b) <= tol / 2:
            continue

        # 自挂自：客商档案选成本公司，只有一笔余额，不能左右两边各记一次（会凭空翻倍）
        if _nfkc(co) == _nfkc(party):
            asset_amt = a if a > 0 else 0.0
            liab_amt = -a if a < 0 else 0.0
            row = ReconsRow(year=year, asset_co=co, liab_co=co, pair_key="自挂自",
                            asset_code="+".join(sorted(d["roots"])) or "—",
                            liab_code="+".join(sorted(d["roots"])) or "—",
                            asset_amt=round(asset_amt, 2), liab_amt=round(liab_amt, 2),
                            asset_sub=dict(d["sub"]), liab_sub=dict(d["sub"]),
                            asset_net=round(a, 2), liab_net=round(a, 2))
            # 只挂在有余额的那一侧，另一侧留空（否则同一笔钱会被引用两次）
            if a > 0:
                row.asset_refs, row.asset_sign = list(d["refs"]), 1
            else:
                row.liab_refs, row.liab_sign = list(d["refs"]), -1
            out.append(row)
            continue

        # 谁欠谁：b 为负说明对方欠本公司。双方同向时按金额大的一方列示，
        # 状态会在 classify 里判成「方向异常」，不会混进可抵销。
        if b < -tol / 2 and a >= -tol / 2:
            asset_co, liab_co = co, party
        elif a < -tol / 2 and b >= -tol / 2:
            asset_co, liab_co = party, co
        else:
            # 双方同向：按金额大的一方当「资产方」，仅为列示稳定，状态会判成方向异常
            asset_co, liab_co = (co, party) if abs(a) >= abs(b) else (party, co)

        # 两边都按正数列示（差额＝大数－小数），符号留给 asset_sign/liab_sign 去还原，
        # 这样 03 的公式（F＝±ΣK、I＝±ΣK）与 Python 侧金额严格一致。
        asset_amt, liab_amt = abs(a), abs(b)
        asset_sign = 1 if a >= 0 else -1
        liab_sign = 1 if b >= 0 else -1
        if _nfkc(asset_co) != _nfkc(co):      # 方向对调过，符号也要跟着换
            asset_amt, liab_amt = abs(b), abs(a)
            asset_sign = 1 if b >= 0 else -1
            liab_sign = 1 if a >= 0 else -1

        ad = d if _nfkc(asset_co) == _nfkc(co) else e
        ld = e if _nfkc(liab_co) == _nfkc(party) else d
        a_roots = (ad or {}).get("roots", [])
        l_roots = (ld or {}).get("roots", [])

        row = ReconsRow(
            year=year, asset_co=asset_co, liab_co=liab_co,
            pair_key=label_of(a_roots + l_roots),
            asset_code="+".join(sorted(a_roots)) or "—",
            liab_code="+".join(sorted(l_roots)) or "—",
            asset_amt=round(asset_amt, 2), liab_amt=round(liab_amt, 2),
        )
        row.asset_sign, row.liab_sign = asset_sign, liab_sign
        if ad:
            row.asset_refs = list(ad["refs"])
            row.asset_sub = dict(ad["sub"])
            row.asset_net = round(a if _nfkc(asset_co) == _nfkc(co) else b, 2)
        if ld:
            row.liab_refs = list(ld["refs"])
            row.liab_sub = dict(ld["sub"])
            row.liab_net = round(b if _nfkc(liab_co) == _nfkc(party) else a, 2)
        out.append(row)

    if year_orgs:
        scope = {y: {_nfkc(c) for c in cs} for y, cs in year_orgs.items()}
        for v in out:
            ys = scope.get(v.year) or set()
            if not ys:
                continue
            if abs(v.asset_amt) <= tol / 2 and _nfkc(v.asset_co) not in ys:
                v.out_of_scope = v.asset_co
            elif abs(v.liab_amt) <= tol / 2 and _nfkc(v.liab_co) not in ys:
                v.out_of_scope = v.liab_co

    out.sort(key=lambda x: (x.year, x.asset_co, x.liab_co, x.pair_key))
    return out


def scope_variance(year_orgs: Dict[int, set]) -> dict:
    """
    检查各年核算组织名单是否一致。多年度余额表常出现某年漏导子公司，
    后果是那一年的往来会被大量误判为「单边挂账」。返回不一致的明细。
    """
    ys = sorted(year_orgs)
    if len(ys) < 2:
        return {"years": ys, "consistent": True, "counts": {y: len(year_orgs[y]) for y in ys},
                "only": {}, "union": sorted({c for s in year_orgs.values() for c in s})}

    union = {_nfkc(c) for s in year_orgs.values() for c in s}
    base = {_nfkc(c) for c in year_orgs[ys[0]]}
    consistent = all({_nfkc(c) for c in year_orgs[y]} == base for y in ys)

    only: Dict[int, List[str]] = {}
    for y in ys:
        others = set().union(*[{_nfkc(c) for c in year_orgs[o]} for o in ys if o != y])
        mine = {_nfkc(c): c for c in year_orgs[y]}
        only[y] = sorted(mine[k] for k in mine if k not in others)

    return {
        "years": ys,
        "consistent": consistent,
        "counts": {y: len(year_orgs[y]) for y in ys},
        "only": {y: v for y, v in only.items() if v},
        "union": sorted({c for s in year_orgs.values() for c in s}),
        "missing": {y: sorted({c for s in year_orgs.values() for c in s}
                              - year_orgs[y]) for y in ys},
    }


def classify(r: ReconsRow, tol: float = 0.01) -> Tuple[str, str, str]:
    """
    返回 (状态, 差异性质说明, 建议)
    """
    same = _nfkc(r.asset_co) == _nfkc(r.liab_co)
    a, l, d = r.asset_amt, r.liab_amt, r.diff

    if same:
        return ("自挂自",
                f"{r.asset_co} 的客商档案选成了本公司，同一主体既挂应收又挂应付，不构成内部往来",
                "更正客商档案，重分类至真实对方单位；若确为内部资金归集，改用 1222 内部往来核算")
    if abs(a) <= tol / 2 and abs(l) <= tol / 2:
        return ("无余额", "", "")
    # 双方同向：都挂债权或都挂债务 —— 同一笔钱被记在两边同一侧，抵销时必然抵不平
    an, ln = getattr(r, "asset_net", 0.0), getattr(r, "liab_net", 0.0)
    if (an > tol and ln > tol) or (an < -tol and ln < -tol):
        art = "债权（应收）" if an > 0 else "债务（应付）"
        adj = "应收转应付" if an > 0 else "应付转应收"
        return ("方向异常",
                f"双方都把这笔钱记成了{art}：{r.asset_co} {abs(an):,.2f}、{r.liab_co} {abs(ln):,.2f}，"
                f"同一笔往来被两边同向挂账",
                f"核实资金实际流向，将其中一方{adj}（金额约 {min(abs(an), abs(ln)):,.2f}）后再抵销；"
                f"不调整则合并报表的{'资产' if an > 0 else '负债'}虚增同样金额")
    if r.out_of_scope:
        miss = r.out_of_scope
        present = r.liab_co if _nfkc(miss) == _nfkc(r.asset_co) else r.asset_co
        amt = abs(r.liab_amt) if _nfkc(miss) == _nfkc(r.asset_co) else abs(r.asset_amt)
        return ("对手方未纳入导出",
                f"{present} 挂了对 {miss} 的余额 {amt:,.2f}，但 {miss} 不在本年余额表的核算组织名单内，"
                f"无从核对其账面",
                "这不是账务差异而是数据范围问题：补导出该主体同年度的余额表即可核对；"
                "若该主体本年确已不在合并范围，则属合并范围变动，应按新增/处置单独说明，"
                "其往来余额在抵销时不得作为内部往来处理")
    if abs(a) <= tol / 2:
        return ("单边挂账",
                f"仅 {r.liab_co} 挂了对 {r.asset_co} 的负债 {l:,.2f}，{r.asset_co} 未挂对应债权",
                f"核实 {r.asset_co} 是否已收款未核销、或以其他科目挂账；必要时补记资产")
    if abs(l) <= tol / 2:
        return ("单边挂账",
                f"仅 {r.asset_co} 挂了对 {r.liab_co} 的债权 {a:,.2f}，{r.liab_co} 未挂对应债务",
                f"核实 {r.liab_co} 是否已付款未核销、或以其他科目挂账；必要时补记负债")
    if a < 0 and l > 0:
        return ("方向异常",
                f"{r.asset_co} 的资产类科目出现贷方余额 {a:,.2f}，疑似预收误挂应收或收款超额",
                "核查明细账收付款方向，重分类至预收/其他应付")
    if l < 0 and a > 0:
        return ("方向异常",
                f"{r.liab_co} 的负债类科目出现借方余额 {l:,.2f}，疑似预付误挂应付或付款超额",
                "核查明细账收付款方向，重分类至预付/其他应收")
    if abs(d) <= tol:
        return ("可抵销", "", "")
    return ("金额差异",
            f"双边均有挂账但不等：{r.asset_co} 债权 {a:,.2f}，{r.liab_co} 债务 {l:,.2f}，差额 {d:,.2f}",
            "逐笔核对合同/结算单：常见于含税与不含税口径不一致、部分收付未同步、代垫费用单边入账、"
            "一方按净额结算另一方按全额挂账")


# ---------------------------------------------------------------------------
# 总量层面核对（客商辅助缺失时的唯一可行路径）
# ---------------------------------------------------------------------------

def total_balance_check(
    summary: List[PartySummary],
    tol: float = 0.01,
) -> List[dict]:
    """
    按「年度 × 科目对」汇总四个口径的金额：
      已识别集团内（可精确核对） / 无客商辅助（盲区） / 名单外关联方 / 集团外
    给出「若盲区全为集团内往来，则未抵销差异为多少」的上限估计。
    """
    agg: Dict[Tuple, Dict[str, float]] = defaultdict(lambda: defaultdict(float))
    for s in summary:
        if s.side == "asset":
            pk = f"{s.root}-{PAIR_OF.get(s.root, '?')}"
        else:
            acode = next((a for a, l in PAIR_OF.items() if l == s.root), "?")
            pk = f"{acode}-{s.root}"

        if s.root == INTERNAL_ONLY_CODE:
            # 1222 是双向科目，必须拆成借方/贷方两列，否则「盲区净额」会显示成一个巨额负数。
            # 但它同样可能挂了客商辅助 —— 已识别的部分要计入「可精确核对」，不能一律算盲区。
            tag = "internal" if s.rel in ("internal", "self") else s.rel
            agg[(s.year, pk)][f"a_{tag}"] += s.ending_dr
            agg[(s.year, pk)][f"l_{tag}"] += s.ending_cr
            continue

        agg[(s.year, pk)][f"a_{s.rel}"] += s.signed if s.side == "asset" else 0.0
        agg[(s.year, pk)][f"l_{s.rel}"] += s.signed if s.side == "liab" else 0.0

    out = []
    for (year, pk), d in sorted(agg.items()):
        a_int, l_int = round(d.get("a_internal", 0) + d.get("a_self", 0), 2), round(d.get("l_internal", 0) + d.get("l_self", 0), 2)
        a_unk, l_unk = round(d.get("a_unknown", 0), 2), round(d.get("l_unknown", 0), 2)
        a_rel, l_rel = round(d.get("a_related", 0), 2), round(d.get("l_related", 0), 2)
        a_ext, l_ext = round(d.get("a_external", 0), 2), round(d.get("l_external", 0), 2)

        gross = abs(a_int) + abs(l_int) + abs(a_unk) + abs(l_unk)
        coverage = (abs(a_int) + abs(l_int)) / gross if gross > tol else 0.0
        blind_net = round(a_unk - l_unk, 2)

        if gross <= tol:
            verdict = "无往来余额"
        elif pk == f"{INTERNAL_ONLY_CODE}-{INTERNAL_ONLY_CODE}":
            net_i = round((a_int + a_unk) - (l_int + l_unk), 2)
            extra = round((a_rel + a_ext) - (l_rel + l_ext), 2)
            if abs(net_i) <= tol and abs(extra) <= tol:
                verdict = "内部往来已完全对冲"
            elif abs(net_i) <= tol:
                verdict = f"集团内已对冲，另有名单外/集团外 {extra:,.2f} 需按关联方披露"
            else:
                verdict = f"集团内配对后仍差 {net_i:,.2f} 未清零" + (
                    f"（另有名单外/集团外 {extra:,.2f}）" if abs(extra) > tol else "")
        elif abs(a_unk) + abs(l_unk) <= tol:
            verdict = "可完全核对" if abs(a_int - l_int) <= tol else "存在未抵销差异"
        elif coverage < 0.1:
            verdict = "几乎全部无法定位对方，需补录客商辅助核算"
        else:
            verdict = "部分可核对，盲区金额较大"

        out.append({
            "year": year, "pair_key": pk, "label": PAIR_LABEL.get(pk, pk),
            "a_internal": a_int, "l_internal": l_int, "diff_internal": round(a_int - l_int, 2),
            "a_unknown": a_unk, "l_unknown": l_unk, "blind_net": blind_net,
            "a_related": a_rel, "l_related": l_rel,
            "a_external": a_ext, "l_external": l_ext,
            "coverage": round(coverage, 4), "verdict": verdict,
        })
    return out


def internal_account_check(summary: List[PartySummary], tol: float = 0.01) -> Dict[str, object]:
    """
    「内部往来」(1222) 专项：该科目一借一贷天然对冲，全集团合计应趋近于 0。
    合计不为 0，说明其中含合并范围外主体（上级集团、兄弟公司）或抵销不完整。
    """
    rows = [s for s in summary if s.root == INTERNAL_ONLY_CODE]
    # 1222 一旦挂了客商辅助，同一个公司会有多行（一家对手一行），本表要按公司合计
    acc: Dict[int, Dict[str, dict]] = defaultdict(dict)
    for s in rows:
        d = acc[s.year].setdefault(s.company, {
            "company": s.company, "ending_dr": 0.0, "ending_cr": 0.0, "net": 0.0})
        d["ending_dr"] = round(d["ending_dr"] + s.ending_dr, 2)
        d["ending_cr"] = round(d["ending_cr"] + s.ending_cr, 2)
    by_year: Dict[int, List[dict]] = {}
    for y, d in acc.items():
        lst = list(d.values())
        for x in lst:
            x["net"] = round(x["ending_dr"] - x["ending_cr"], 2)
        by_year[y] = sorted(lst, key=lambda z: -abs(z["net"]))
    out: Dict[str, object] = {}
    for y, lst in by_year.items():
        net = round(sum(x["net"] for x in lst), 2)
        out[y] = {
            "rows": sorted(lst, key=lambda z: -abs(z["net"])),
            "total_dr": round(sum(x["ending_dr"] for x in lst), 2),
            "total_cr": round(sum(x["ending_cr"] for x in lst), 2),
            "net": net,
            "balanced": abs(net) <= tol,
        }
    return out


def cross_subject_check(rows: List[ReconsRow], tol: float = 0.01) -> List[dict]:
    """
    同一对公司，金额合计能完全抵销，但双方把这笔钱记在了不同的科目上
    （甲记 1221 其他应收、乙记 1222 内部往来）—— 输出「跨科目」名单。

    按对手方轧差之后，这类问题不再表现为金额差（差额为 0，核对状态是「可抵销」），
    但抵销分录的科目对仍然对不上，必须单独列出来，否则会被「可抵销」三个字盖过去。
    """
    out = []
    for r in rows:
        if abs(r.diff) > tol:
            continue
        if _nfkc(r.asset_co) == _nfkc(r.liab_co):
            continue  # 自挂自，已在 03 单独标记，不放这里
        a_sub = {k: v for k, v in (getattr(r, "asset_sub", {}) or {}).items() if abs(v) > tol / 2}
        l_sub = {k: v for k, v in (getattr(r, "liab_sub", {}) or {}).items() if abs(v) > tol / 2}
        if not a_sub or not l_sub:
            continue
        # 一一对应：资产侧每个科目的借方净额，应能在负债侧找到金额相等的贷方净额
        # （两侧都是「借−贷」，所以镜像关系是相加为零，不是相等）
        matched = True
        for root, amt in a_sub.items():
            opp = PAIR_OF.get(root) or _REV_PAIR.get(root) or root
            if abs(round(amt + l_sub.get(opp, 0.0), 2)) > tol:
                matched = False
                break
        if matched:
            continue
        ta = round(sum(a_sub.values()), 2)
        tl = round(sum(l_sub.values()), 2)
        out.append({
            "year": r.year, "asset_co": r.asset_co, "liab_co": r.liab_co,
            "level": "合计可抵销·科目不同",
            "total_asset": ta, "total_liab": tl, "gap": round(ta - tl, 2),
            "detail": "；".join(
                [f"{r.asset_co}：" + "、".join(f"{k} {v:,.2f}" for k, v in sorted(a_sub.items())),
                 f"{r.liab_co}：" + "、".join(f"{k} {v:,.2f}" for k, v in sorted(l_sub.items()))]),
            "note": f"同一笔往来双方记在不同科目（{r.asset_co} 用 {'/'.join(sorted(a_sub))}，"
                    f"{r.liab_co} 用 {'/'.join(sorted(l_sub))}）。金额能对平，但抵销分录的科目对不上，"
                    "合并报表会出现「其他应收款」与「其他应付款」同时虚增；建议统一内部往来的核算科目，"
                    "或按对方科目逐笔抵销。",
        })
    return out
