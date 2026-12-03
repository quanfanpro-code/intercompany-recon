from __future__ import annotations

import re
import unicodedata
from collections import defaultdict
from dataclasses import dataclass, field
from typing import Dict, Iterable, List, Optional, Tuple

try:
    from .balance_reader import BalanceRow, SourceRef, load_balance_table, parse_dims
except ImportError:
    from balance_reader import BalanceRow, SourceRef, load_balance_table, parse_dims


DEFAULT_ACCOUNT_GROUPS = {
    "购销往来": (("1122", "应收账款"), ("2202", "应付账款")),
    "其他往来": (("1221", "其他应收款"), ("2241", "其他应付款")),
    "预付预收": (("1123", "预付款项"), ("2203", "预收款项")),
    "合同往来": (("1481", "合同资产"), ("2205", "合同负债")),
    "股利往来": (("1131", "应收股利"), ("2232", "应付股利")),
    "利息往来": (("1132", "应收利息"), ("2231", "应付利息")),
}
ASSET_SIDE = {code: name for pair in DEFAULT_ACCOUNT_GROUPS.values() for code, name in pair[:1]}
LIAB_SIDE = {code: name for pair in DEFAULT_ACCOUNT_GROUPS.values() for code, name in pair[1:]}
PAIR_OF = {pair[0][0]: pair[1][0] for pair in DEFAULT_ACCOUNT_GROUPS.values()}
PAIR_LABEL = {f"{pair[0][0]}-{pair[1][0]}": label for label, pair in DEFAULT_ACCOUNT_GROUPS.items()}
PARTY_KEYS = ("客商", "客户", "供应商", "往来单位", "对方单位", "单位")
_NAME_TO_ROOT = {
    name: code
    for pair in DEFAULT_ACCOUNT_GROUPS.values()
    for code, name in pair
}
_NAME_TO_ROOT.update({"预付账款": "1123", "预收账款": "2203"})

_SUFFIXES = ("有限责任公司", "股份有限公司", "有限公司", "公司", "集团")
_PREFIXES = ("成都市", "成都", "四川省", "四川", "中国")
_EXCLUDE_TOKENS = ("工会", "委员会", "食堂", "党支部", "党委", "职工", "筹备组", "清算组", "管委会")
_PUNCT_RE = re.compile(r"[\s\u3000（）()\[\]【】、,，.。·\-—_/\\]+")


def _nfkc(value) -> str:
    return unicodedata.normalize("NFKC", str(value or "")).strip()


def norm_name(value: str) -> str:
    text = re.sub(r"[（(][^）)]*[）)]", "", _nfkc(value))
    text = _PUNCT_RE.sub("", text)
    changed = True
    while changed:
        changed = False
        for suffix in _SUFFIXES:
            if len(text) > len(suffix) + 2 and text.endswith(suffix):
                text = text[:-len(suffix)]
                changed = True
                break
    for prefix in _PREFIXES:
        if len(text) > len(prefix) + 2 and text.startswith(prefix):
            return text[len(prefix):]
    return text


def root_of(code: str) -> str:
    code = str(code or "").strip()
    return code[:4] if len(code) >= 4 else code


def default_roots() -> set:
    return set(ASSET_SIDE) | set(LIAB_SIDE)


def get_party(dims: Dict[str, str]) -> str:
    for key in PARTY_KEYS:
        if dims.get(key):
            return dims[key]
    return ""


def split_party(value: str) -> Tuple[str, str]:
    parts = re.split(r"[,，]", _nfkc(value), maxsplit=1)
    if len(parts) == 1:
        return "", parts[0].strip()
    return parts[0].strip(), parts[1].strip()


class PartyResolver:
    def __init__(self, group_names: Iterable[str], aliases: Optional[Dict[str, str]] = None,
                 internal_code_pattern: str = r"^20\d{2}$"):
        self.group = list(dict.fromkeys(_nfkc(name) for name in group_names if _nfkc(name)))
        self.exact = {name: name for name in self.group}
        self.norm_map = defaultdict(list)
        for name in self.group:
            key = norm_name(name)
            if name not in self.norm_map[key]:
                self.norm_map[key].append(name)
        self.aliases = {
            _nfkc(alias): canonical
            for alias, canonical in (aliases or {}).items()
            if _nfkc(alias) and canonical in self.exact
        }
        self.code_re = re.compile(internal_code_pattern)

    def resolve(self, code: str, name: str, company: str = "") -> Tuple[str, str, List[str]]:
        code, name = _nfkc(code), _nfkc(name)
        if not name:
            return "unknown", "", []
        if any(token in name for token in _EXCLUDE_TOKENS) and name not in self.exact:
            return "external", name, []
        canonical = self.exact.get(name) or self.aliases.get(name)
        candidates = [canonical] if canonical else list(self.norm_map.get(norm_name(name), []))
        if canonical is None and len(candidates) == 1:
            canonical = candidates[0]
        if canonical is None and len(candidates) > 1:
            return "ambiguous", "", candidates
        if canonical is None:
            if code and self.code_re.match(code):
                return "related", name, []
            return "external", name, []
        if company and _nfkc(company) == canonical:
            return "self", canonical, candidates
        return "internal", canonical, candidates


@dataclass
class PartySummary:
    company: str
    code: str
    name: str
    party_code: str
    party: str
    raw_party: str
    rel: str
    opening_dr: float = 0.0
    opening_cr: float = 0.0
    ending_dr: float = 0.0
    ending_cr: float = 0.0
    side: str = "asset"
    root: str = ""
    sources: List[SourceRef] = field(default_factory=list)

    def amounts(self, balance_type: str) -> Tuple[float, float]:
        if balance_type == "opening":
            return self.opening_dr, self.opening_cr
        if balance_type == "ending":
            return self.ending_dr, self.ending_cr
        raise ValueError("余额口径必须是 opening 或 ending")

    @property
    def signed(self) -> float:
        return round(self.ending_dr - self.ending_cr, 2)

    @property
    def src_rows(self) -> List[int]:
        return [source.row for source in self.sources]


def _row_root(row: BalanceRow, extra_roots: set) -> str:
    root = root_of(row.code)
    if root in default_roots() | extra_roots:
        return root
    base_name = re.split(r"[_｜|]", _nfkc(row.name))[0].strip()
    return _NAME_TO_ROOT.get(base_name, "")


def _add_amounts(target: PartySummary, opening_dr: float, opening_cr: float,
                 ending_dr: float, ending_cr: float, sources: Iterable[SourceRef]):
    target.opening_dr = round(target.opening_dr + opening_dr, 2)
    target.opening_cr = round(target.opening_cr + opening_cr, 2)
    target.ending_dr = round(target.ending_dr + ending_dr, 2)
    target.ending_cr = round(target.ending_cr + ending_cr, 2)
    known = set(target.sources)
    for source in sources:
        if source not in known:
            target.sources.append(source)
            known.add(source)


def build_party_summary(rows: List[BalanceRow], resolver: PartyResolver,
                        extra_roots: Optional[set] = None) -> Tuple[List[PartySummary], List[dict]]:
    extra_roots = set(extra_roots or set())
    families = defaultdict(list)
    for row in rows:
        if not row.company:
            continue
        root = _row_root(row, extra_roots)
        if root:
            families[(row.company, root)].append(row)

    aggregated = {}
    issues = []

    def put(family_row: BalanceRow, root: str, party_code: str, party: str, raw_party: str,
            rel: str, opening_dr: float, opening_cr: float, ending_dr: float, ending_cr: float,
            sources: Iterable[SourceRef]):
        key = (family_row.company, root, family_row.code, party, rel)
        if key not in aggregated:
            side = "asset" if root in ASSET_SIDE else "liab" if root in LIAB_SIDE else "both"
            aggregated[key] = PartySummary(
                company=family_row.company, code=family_row.code, name=family_row.name,
                party_code=party_code, party=party, raw_party=raw_party, rel=rel,
                side=side, root=root,
            )
        _add_amounts(aggregated[key], opening_dr, opening_cr, ending_dr, ending_cr, sources)

    for (company, root), family in families.items():
        company_rows = [row for row in family if row.level == "company"]
        details = [row for row in family if row.level == "detail"]
        for row in details:
            party_code, raw_party = split_party(get_party(row.dims))
            if not raw_party:
                put(row, root, "", "", "（明细未标客商）", "unknown",
                    row.opening_dr, row.opening_cr, row.ending_dr, row.ending_cr, [row.source])
                continue
            rel, canonical, candidates = resolver.resolve(party_code, raw_party, company=company)
            party = canonical if canonical else ("" if rel in ("unknown", "ambiguous") else raw_party)
            put(row, root, party_code, party, raw_party, rel,
                row.opening_dr, row.opening_cr, row.ending_dr, row.ending_cr, [row.source])
            if rel == "ambiguous":
                issues.append({
                    "kind": "ambiguous_party", "company": company, "raw_party": raw_party,
                    "candidates": candidates, "sources": [row.source],
                })

        if not company_rows:
            continue
        shortest = min(len(row.code) for row in company_rows)
        parents = [row for row in company_rows if len(row.code) == shortest]
        opening_net = round(sum(row.opening_dr - row.opening_cr for row in parents)
                            - sum(row.opening_dr - row.opening_cr for row in details), 2)
        ending_net = round(sum(row.ending_dr - row.ending_cr for row in parents)
                           - sum(row.ending_dr - row.ending_cr for row in details), 2)
        if abs(opening_net) <= 0.004 and abs(ending_net) <= 0.004:
            continue
        parent = parents[0]
        sources = [row.source for row in parents + details]
        put(parent, root, "", "", "（无法识别对方单位）", "unknown",
            max(opening_net, 0), max(-opening_net, 0),
            max(ending_net, 0), max(-ending_net, 0), sources)
        issues.append({
            "kind": "no_party", "company": company, "code": parent.code,
            "name": parent.name, "root": root,
            "opening_net": opening_net, "ending_net": ending_net,
            "sources": sources,
        })

    result = [
        row for row in aggregated.values()
        if any(abs(value) > 0.004 for value in (
            row.opening_dr, row.opening_cr, row.ending_dr, row.ending_cr
        ))
    ]
    result.sort(key=lambda row: (row.company, row.party, row.root, row.code, row.raw_party))
    return result, issues


@dataclass
class PairResult:
    balance_type: str
    left_co: str
    right_co: str
    asset_co: str
    liab_co: str
    asset_amt: float
    liab_amt: float
    gross_claims: float
    gross_debts: float
    direct_matched: float
    left_net: float
    right_net: float
    net_difference: float
    raw_net_difference: float = field(repr=False)
    left_claims: float = 0.0
    left_debts: float = 0.0
    right_claims: float = 0.0
    right_debts: float = 0.0
    left_subjects: Dict[str, float] = field(default_factory=dict)
    right_subjects: Dict[str, float] = field(default_factory=dict)
    subject_details: List[dict] = field(default_factory=list)
    sources: List[SourceRef] = field(default_factory=list)
    left_present: bool = True
    right_present: bool = True
    scope_missing: str = ""
    status: str = ""
    message: str = ""
    advice: str = ""

    @property
    def diff(self) -> float:
        return self.net_difference


def _side_amounts(rows: List[PartySummary], balance_type: str) -> dict:
    subjects = {}
    for row in rows:
        dr, cr = row.amounts(balance_type)
        item = subjects.setdefault(row.root, {"dr": 0.0, "cr": 0.0, "net": 0.0, "sources": []})
        item["dr"] = round(item["dr"] + dr, 2)
        item["cr"] = round(item["cr"] + cr, 2)
        item["net"] = round(item["dr"] - item["cr"], 2)
        for source in row.sources:
            if source not in item["sources"]:
                item["sources"].append(source)
    return subjects


def _usual_subjects_match(left: Dict[str, float], right: Dict[str, float], tol: float) -> bool:
    for asset_root, liab_root in PAIR_OF.items():
        total = left.get(asset_root, 0) + right.get(asset_root, 0)
        total += left.get(liab_root, 0) + right.get(liab_root, 0)
        if abs(total) > tol:
            return False
    standard = set(PAIR_OF) | set(PAIR_OF.values())
    for root in (set(left) | set(right)) - standard:
        if abs(left.get(root, 0) + right.get(root, 0)) > tol:
            return False
    return True


def pair_reconcile(summary: List[PartySummary], balance_type: str = "ending",
                   tol: float = 0.01, known_companies: Optional[set] = None) -> List[PairResult]:
    if balance_type not in ("opening", "ending"):
        raise ValueError("余额口径必须明确选择期初或期末")
    grouped = defaultdict(list)
    for row in summary:
        if row.rel in ("internal", "self") and row.party:
            grouped[(row.company, row.party)].append(row)

    pair_keys = set()
    for left, right in grouped:
        pair_keys.add((left, right) if left <= right else (right, left))

    results = []
    for left_co, right_co in sorted(pair_keys):
        left_rows = grouped.get((left_co, right_co), [])
        right_rows = [] if left_co == right_co else grouped.get((right_co, left_co), [])
        left = _side_amounts(left_rows, balance_type)
        right = _side_amounts(right_rows, balance_type)
        left_subjects = {root: item["net"] for root, item in left.items()}
        right_subjects = {root: item["net"] for root, item in right.items()}
        left_claims = round(sum(max(value, 0) for value in left_subjects.values()), 2)
        left_debts = round(sum(max(-value, 0) for value in left_subjects.values()), 2)
        right_claims = round(sum(max(value, 0) for value in right_subjects.values()), 2)
        right_debts = round(sum(max(-value, 0) for value in right_subjects.values()), 2)
        left_net = round(left_claims - left_debts, 2)
        right_net = round(right_claims - right_debts, 2)
        raw_difference = left_net + right_net
        direct = round(min(left_claims, right_debts) + min(right_claims, left_debts), 2)
        gross_claims = round(left_claims + right_claims, 2)
        gross_debts = round(left_debts + right_debts, 2)
        left_present = any(abs(item["dr"]) > 0.004 or abs(item["cr"]) > 0.004 for item in left.values())
        right_present = any(abs(item["dr"]) > 0.004 or abs(item["cr"]) > 0.004 for item in right.values())
        if not left_present and not right_present:
            continue

        if left_co == right_co:
            asset_co = liab_co = left_co
        elif left_net > tol / 2 and right_net <= tol / 2:
            asset_co, liab_co = left_co, right_co
        elif right_net > tol / 2 and left_net <= tol / 2:
            asset_co, liab_co = right_co, left_co
        elif left_net < -tol / 2 and right_net >= -tol / 2:
            asset_co, liab_co = right_co, left_co
        elif right_net < -tol / 2 and left_net >= -tol / 2:
            asset_co, liab_co = left_co, right_co
        else:
            asset_co, liab_co = (left_co, right_co) if abs(left_net) >= abs(right_net) else (right_co, left_co)

        asset_amt = left_claims if asset_co == left_co else right_claims
        liab_amt = right_debts if liab_co == right_co else left_debts
        scope_missing = ""
        if known_companies is not None:
            if not left_present and left_co not in known_companies:
                scope_missing = left_co
            elif not right_present and right_co not in known_companies:
                scope_missing = right_co

        subject_details = []
        for root in sorted(set(left) | set(right)):
            subject_details.append({
                "root": root,
                "left_net": left_subjects.get(root, 0.0),
                "right_net": right_subjects.get(root, 0.0),
                "left_sources": left.get(root, {}).get("sources", []),
                "right_sources": right.get(root, {}).get("sources", []),
            })
        sources = []
        for row in left_rows + right_rows:
            for source in row.sources:
                if source not in sources:
                    sources.append(source)
        results.append(PairResult(
            balance_type=balance_type,
            left_co=left_co, right_co=right_co,
            asset_co=asset_co, liab_co=liab_co,
            asset_amt=round(asset_amt, 2), liab_amt=round(liab_amt, 2),
            gross_claims=gross_claims, gross_debts=gross_debts,
            direct_matched=direct, left_net=left_net, right_net=right_net,
            net_difference=round(raw_difference, 2), raw_net_difference=raw_difference,
            left_claims=left_claims, left_debts=left_debts,
            right_claims=right_claims, right_debts=right_debts,
            left_subjects=left_subjects, right_subjects=right_subjects,
            subject_details=subject_details, sources=sources,
            left_present=left_present, right_present=right_present,
            scope_missing=scope_missing,
        ))
    return results


def classify_pair(pair: PairResult, tol: float = 0.01) -> Tuple[str, str, str]:
    if pair.left_co == pair.right_co:
        return "自挂自", f"{pair.left_co} 的对方单位选成了本公司", "核实真实对方单位并重分类"
    if pair.scope_missing:
        return "对手方资料待补", f"缺少 {pair.scope_missing} 的余额表，不能判断为真正单边", "补充同目录、同时点的对方余额表"
    if not pair.left_present or not pair.right_present:
        present = pair.left_co if pair.left_present else pair.right_co
        missing = pair.right_co if pair.left_present else pair.left_co
        return "真正单边挂账", f"{present} 有对 {missing} 的挂账，对方没有对应记录", "结合总额和科目构成核实未入账、核销或方向原因"
    if (pair.left_net > tol and pair.right_net > tol) or (pair.left_net < -tol and pair.right_net < -tol):
        return "方向异常", "双方净额方向相同，不能按普通债权债务对应", "核实双方实际债权债务方向"
    if abs(pair.raw_net_difference) > tol:
        return "金额差异", f"双方按对手方净额核对相差 {pair.net_difference:,.2f} 元", "逐科目核查合同、结算和入账期间"
    if pair.direct_matched < pair.gross_claims - tol:
        return "仅净额相符", "整体净额相符，但债权债务总额不能直接对应", "检查一方内部借贷互抵及未对应总额，不直接作为可抵销金额"
    if _usual_subjects_match(pair.left_subjects, pair.right_subjects, tol):
        return "金额相符", "双方金额相符，通常科目构成也能够对应", "保留双方来源并复核抵销金额"
    return "金额相符、科目不同", "双方金额能够直接对应，但使用的往来科目不同", "核对科目构成；这不是单边，也不自动等于错账"
