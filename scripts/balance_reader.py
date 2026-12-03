from __future__ import annotations

import math
import re
import unicodedata
from collections import defaultdict
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import openpyxl


@dataclass(frozen=True)
class SourceRef:
    file: str
    sheet: str
    row: int


@dataclass
class BalanceRow:
    company: str
    code: str
    name: str
    dim_raw: str = ""
    dims: Dict[str, str] = field(default_factory=dict)
    level: str = "company"
    opening_dr: float = 0.0
    opening_cr: float = 0.0
    period_dr: float = 0.0
    period_cr: float = 0.0
    ending_dr: float = 0.0
    ending_cr: float = 0.0
    source: Optional[SourceRef] = None

    @property
    def src_file(self) -> str:
        return self.source.file if self.source else ""

    @property
    def src_row(self) -> int:
        return self.source.row if self.source else 0


_AMOUNT_GROUPS = {
    "期初余额": "opening",
    "本期发生额": "period",
    "累计发生额": "period",
    "期末余额": "ending",
}
_AMOUNT_SIDES = {"借方": "dr", "借方金额": "dr", "贷方": "cr", "贷方金额": "cr"}
_BASE_COLUMNS = {
    "科目编码": "code",
    "科目名称": "name",
    "辅助核算编码": "aux_code",
    "辅助核算名称": "aux_name",
    "核算组织": "org",
    "核算维度": "dim",
}
_AMOUNT_LABELS = {
    "opening_dr": "期初借方", "opening_cr": "期初贷方",
    "period_dr": "本期借方", "period_cr": "本期贷方",
    "ending_dr": "期末借方", "ending_cr": "期末贷方",
}


def _header_key(value) -> str:
    text = unicodedata.normalize("NFKC", str(value or "")).strip()
    return re.sub(r"[\s()（）\[\]【】_-]", "", text)


def parse_dims(value: str) -> Dict[str, str]:
    text = unicodedata.normalize("NFKC", str(value or "")).replace("：", ":")
    dims = {}
    for segment in re.split(r"[;；]", text):
        if ":" not in segment:
            continue
        key, item = segment.split(":", 1)
        if key.strip() and item.strip():
            dims[key.strip()] = item.strip()
    return dims


def locate_headers(ws) -> Tuple[int, int, Dict[str, int], dict]:
    header_row = None
    keys = []
    for row in range(1, min(ws.max_row, 20) + 1):
        keys = [_header_key(ws.cell(row, col).value) for col in range(1, ws.max_column + 1)]
        if "科目编码" in keys and "科目名称" in keys:
            header_row = row
            break
    if header_row is None:
        raise ValueError("未找到包含『科目编码』和『科目名称』的表头")

    columns = {}
    for col, key in enumerate(keys, 1):
        if key in _BASE_COLUMNS and _BASE_COLUMNS[key] not in columns:
            columns[_BASE_COLUMNS[key]] = col

    sub_keys = [_header_key(ws.cell(header_row + 1, col).value) for col in range(1, ws.max_column + 1)]
    has_sub = any(key in _AMOUNT_SIDES for key in sub_keys)
    if has_sub:
        group = ""
        for col, key in enumerate(keys, 1):
            if key:
                group = key
            side = _AMOUNT_SIDES.get(sub_keys[col - 1])
            if group in _AMOUNT_GROUPS and side:
                columns[f"{_AMOUNT_GROUPS[group]}_{side}"] = col
        first_data_row = header_row + 2
    else:
        for col, key in enumerate(keys, 1):
            for group, prefix in _AMOUNT_GROUPS.items():
                if not key.startswith(group):
                    continue
                side = _AMOUNT_SIDES.get(key[len(group):])
                if side:
                    columns[f"{prefix}_{side}"] = col
        first_data_row = header_row + 1

    if "ending_dr" not in columns or "ending_cr" not in columns:
        raise ValueError("未定位到『期末余额』的借方和贷方金额列")
    period_label = "累计发生额" if any(key.startswith("累计发生额") for key in keys) else "本期发生额"
    period_lines = []
    for row in range(1, header_row):
        text = " ".join(
            str(ws.cell(row, col).value).strip()
            for col in range(1, ws.max_column + 1)
            if ws.cell(row, col).value is not None
        )
        if "期间" in text or re.search(r"20\d{2}\s*年\s*\d{1,2}\s*期", text):
            period_lines.append(text)
    return header_row, first_data_row, columns, {
        "period_label": period_label,
        "period_text": "；".join(period_lines),
        "amount_fields": sorted(columns.keys() & _AMOUNT_LABELS.keys()),
    }


def _number(value, field_name: str, source_name: str, sheet: str, row: int) -> float:
    if value is None or str(value).strip() in ("", "-", "—", "--"):
        return 0.0
    try:
        number = float(re.sub(r"[,\s¥￥]", "", str(value)))
        if not math.isfinite(number):
            raise ValueError
        return number
    except (TypeError, ValueError):
        raise ValueError(
            f"{source_name}｜{sheet}｜第 {row} 行｜{_AMOUNT_LABELS[field_name]}："
            f"无法识别金额『{value}』，请修正源表后重试"
        ) from None


def _load_workbook(source, data_only: bool):
    if hasattr(source, "seek"):
        source.seek(0)
    return openpyxl.load_workbook(source, data_only=data_only)


def infer_company_from_filename(path) -> str:
    name = Path(str(path)).stem
    name = unicodedata.normalize("NFKC", name)
    name = re.sub(r"20\d{2}(?:年|(?:[.\-]\d{1,2}){1,2})?", "", name)
    name = re.sub(r"科目余额表|余额表", "", name)
    return re.sub(r"^[\s_\-—–()（）]+|[\s_\-—–()（）]+$", "", name)


def load_balance_table(source, company: str = "", source_name: str = "") -> Tuple[List[BalanceRow], dict]:
    source_name = source_name or getattr(source, "name", "未命名工作簿")
    wb = _load_workbook(source, data_only=True)
    formula_wb = _load_workbook(source, data_only=False)

    candidates = []
    for ws in wb.worksheets:
        try:
            layout = locate_headers(ws)
        except ValueError:
            continue
        candidates.append((ws, layout))
    if not candidates:
        wb.close()
        formula_wb.close()
        raise ValueError(f"{source_name}：未找到可识别的科目余额表")
    if len(candidates) > 1:
        wb.close()
        formula_wb.close()
        raise ValueError(f"{source_name}：发现多个可能的余额表工作表，请确认使用哪一张")

    ws, (header_row, first_data_row, columns, metadata) = candidates[0]
    formula_ws = formula_wb[ws.title]
    if "org" not in columns and not company.strip():
        wb.close()
        formula_wb.close()
        raise ValueError(f"{source_name}：无法确定公司，请确认文件名与公司的对应关系")

    rows = []
    for row in range(first_data_row, ws.max_row + 1):
        code = ws.cell(row, columns["code"]).value
        name = ws.cell(row, columns["name"]).value
        if code is None or not str(code).strip() or str(name or "").strip() in ("合计", "总计"):
            continue

        aux_code = str(ws.cell(row, columns["aux_code"]).value or "").strip() if "aux_code" in columns else ""
        aux_name = str(ws.cell(row, columns["aux_name"]).value or "").strip() if "aux_name" in columns else ""
        dim_raw = str(ws.cell(row, columns["dim"]).value or "").strip() if "dim" in columns else ""
        if aux_code or aux_name:
            dims = {"客商": f"{aux_code},{aux_name}" if aux_code else aux_name}
            dim_raw = f"客商:{dims['客商']}"
        else:
            dims = parse_dims(dim_raw)

        org = str(ws.cell(row, columns["org"]).value or "").strip() if "org" in columns else ""
        if "org" in columns:
            row_company = org or (company if dims else "")
            level = "detail" if dims else ("company" if org else "total")
        else:
            row_company = company.strip()
            level = "detail" if dims else "company"

        values = {}
        for field_name, col in columns.items():
            if field_name not in _AMOUNT_LABELS:
                continue
            cached = ws.cell(row, col).value
            original = formula_ws.cell(row, col)
            if original.data_type == "f" and cached is None:
                wb.close()
                formula_wb.close()
                raise ValueError(
                    f"{source_name}｜{ws.title}｜第 {row} 行｜{_AMOUNT_LABELS[field_name]}："
                    "公式没有计算结果，请用 Excel 打开源文件，重算并保存后再试"
                )
            values[field_name] = _number(cached, field_name, source_name, ws.title, row)

        rows.append(BalanceRow(
            company=row_company,
            code=str(code).strip(),
            name=str(name or "").strip(),
            dim_raw=dim_raw,
            dims=dims,
            level=level,
            source=SourceRef(source_name, ws.title, row),
            **values,
        ))

    meta = {
        "file": source_name,
        "sheet": ws.title,
        "header_row": header_row,
        "companies": sorted({row.company for row in rows if row.company}),
        **metadata,
    }
    wb.close()
    formula_wb.close()
    return rows, meta


@dataclass
class FileInfo:
    path: Path
    company: str
    sha256: str
    status: str = "pending"
    issues: List[str] = field(default_factory=list)

    @property
    def name(self) -> str:
        return self.path.name


def inventory_files(directory) -> List[FileInfo]:
    import hashlib

    directory = Path(directory)
    files = []
    for path in sorted(directory.iterdir(), key=lambda item: item.name):
        if not path.is_file() or path.name.startswith("~$"):
            continue
        if path.suffix.lower() not in (".xlsx", ".xlsm"):
            continue
        files.append(FileInfo(
            path=path,
            company=infer_company_from_filename(path.name),
            sha256=hashlib.sha256(path.read_bytes()).hexdigest(),
        ))
    by_hash = defaultdict(list)
    for item in files:
        by_hash[item.sha256].append(item)
    for duplicates in by_hash.values():
        if len(duplicates) < 2:
            continue
        for item in duplicates:
            item.status = "duplicate"
            item.issues.append("文件内容与目录内其他文件完全重复")
    return files
