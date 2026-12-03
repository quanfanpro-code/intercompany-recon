from __future__ import annotations

import argparse
from pathlib import Path
from typing import Optional

try:
    from .balance_reader import FileInfo, inventory_files, load_balance_table
    from .recon_lib import (
        PartyResolver, build_party_summary, classify_pair, default_roots,
        pair_reconcile, root_of,
    )
except ImportError:
    from balance_reader import FileInfo, inventory_files, load_balance_table
    from recon_lib import (
        PartyResolver, build_party_summary, classify_pair, default_roots,
        pair_reconcile, root_of,
    )


class ReconError(ValueError):
    pass


def validate_batch(files: list[FileInfo], confirmed_period: str, balance_scope: str) -> list:
    if not str(confirmed_period or "").strip():
        raise ReconError("请先确认本目录全部单位对应的同一时点")
    if balance_scope not in ("opening", "ending", "both"):
        raise ReconError("请先选择余额口径：只核对期初、只核对期末，或同时核对期初和期末")
    if not files:
        raise ReconError("目录第一层没有可核对的 xlsx 或 xlsm 文件")
    duplicates = [item.name for item in files if item.status == "duplicate"]
    if duplicates:
        raise ReconError("目录存在内容重复的文件，请先保留唯一版本：" + "、".join(duplicates))
    blocked = [item.name for item in files if item.status != "pending"]
    if blocked:
        raise ReconError("以下文件未通过目录预检：" + "、".join(blocked))
    by_company = {}
    for item in files:
        if not item.company:
            raise ReconError(f"{item.name}：无法确定公司，请确认文件与公司的对应关系")
        by_company.setdefault(item.company, []).append(item.name)
    repeated = {company: names for company, names in by_company.items() if len(names) > 1}
    if repeated:
        details = "；".join(f"{company}：{'、'.join(names)}" for company, names in repeated.items())
        raise ReconError("同一公司对应多个文件，不能直接相加：" + details)
    return []


def validate_output_path(output, inputs, overwrite: bool = False) -> None:
    output = Path(output).resolve()
    for source in inputs:
        source_path = source.path if isinstance(source, FileInfo) else source
        if output == Path(source_path).resolve():
            raise ReconError(f"输出路径不能覆盖源余额表：{output}")
    if output.exists() and not overwrite:
        raise ReconError(f"输出文件已存在，请另选新文件名：{output}")


def _nonstandard_roots(rows, extra_roots: set) -> set:
    return {
        root_of(row.code) for row in rows
        if "往来" in row.name
        and root_of(row.code) not in default_roots()
        and root_of(row.code) not in extra_roots
    }


def build(directory, company_map: dict, period: str, balance_scope: str,
          tolerance: float = 0.01, extra_roots: Optional[set] = None,
          aliases: Optional[dict] = None, nonstandard_confirmed: bool = False) -> dict:
    extra_roots = set(extra_roots or set())
    files = inventory_files(directory)
    for item in files:
        item.company = company_map.get(item.name, company_map.get(str(item.path), item.company))
    validate_batch(files, period, balance_scope)

    rows = []
    metas = []
    for item in files:
        try:
            loaded, meta = load_balance_table(item.path, company=item.company, source_name=str(item.path))
        except Exception as exc:
            raise ReconError(f"{item.name} 读取失败：{exc}") from None
        if not loaded:
            raise ReconError(f"{item.name}：没有可核对的数据行")
        if balance_scope in ("opening", "both") and not {"opening_dr", "opening_cr"} <= set(meta["amount_fields"]):
            raise ReconError(f"{item.name}：选择了期初口径，但文件缺少完整的期初借方和贷方列")
        rows.extend(loaded)
        metas.append(meta)

    periods = {}
    for item, meta in zip(files, metas):
        if meta.get("period_text"):
            periods.setdefault(meta["period_text"], []).append(item.name)
    if len(periods) > 1:
        details = "；".join(f"{text}：{'、'.join(names)} " for text, names in periods.items())
        raise ReconError("源表时点不一致，请统一同时点文件：" + details)

    company_files = {}
    for item, meta in zip(files, metas):
        actual_companies = meta["companies"] or [item.company]
        if len(actual_companies) > 1:
            item.company = "、".join(actual_companies)
        for company in actual_companies:
            company_files.setdefault(company, set()).add(item.name)
    repeated = {company: names for company, names in company_files.items() if len(names) > 1}
    if repeated:
        details = "；".join(f"{company}：{'、'.join(sorted(names))}" for company, names in repeated.items())
        raise ReconError("同一公司出现在多个文件中，不能直接相加：" + details)
    names = sorted(company_files)

    unconfirmed = _nonstandard_roots(rows, extra_roots)
    if unconfirmed and not nonstandard_confirmed:
        raise ReconError("发现非标准往来科目，请先确认是否纳入：" + "、".join(sorted(unconfirmed)))

    resolver = PartyResolver(names, aliases=aliases)
    summary, issues = build_party_summary(rows, resolver, extra_roots=extra_roots)
    scopes = ("opening", "ending") if balance_scope == "both" else (balance_scope,)
    recon = []
    for scope in scopes:
        pairs = pair_reconcile(summary, balance_type=scope, tol=tolerance, known_companies=set(names))
        for pair in pairs:
            pair.status, pair.message, pair.advice = classify_pair(pair, tolerance)
        recon.extend(pairs)

    quality = "受限" if issues else "完整"
    return {
        "directory": str(Path(directory).resolve()),
        "period": period,
        "balance_scope": balance_scope,
        "tolerance": tolerance,
        "files": files,
        "metas": metas,
        "rows": rows,
        "names": names,
        "orgs": names,
        "summary": summary,
        "issues": issues,
        "recon": recon,
        "quality": quality,
        "extra_roots": extra_roots,
        "excluded_nonstandard": sorted(unconfirmed),
    }


def preflight(directory, company_map: Optional[dict] = None) -> dict:
    data = build(
        directory, company_map or {}, "只读预检", "ending", 0.01, set(),
        nonstandard_confirmed=True,
    )
    files = []
    for item, meta in zip(data["files"], data["metas"]):
        structure = meta.get("structure", {})
        files.append({
            "file": item.name,
            "company": item.company,
            "amount_fields": meta["amount_fields"],
            "rows": len([row for row in data["rows"] if row.src_file == str(item.path)]),
            "structure": {
                "header_type": structure.get("header_type"),
                "first_data_row": structure.get("first_data_row"),
                "boundary": structure.get("boundary"),
                "merged_ranges": list(structure.get("merged_ranges", {}).keys()),
                "repeated_headers": structure.get("repeated_headers", []),
                "warnings": structure.get("warnings", []),
            },
        })
    return {
        "files": files,
        "companies": data["names"],
        "nonstandard_roots": data["excluded_nonstandard"],
        "ambiguous_parties": [
            {"company": issue.get("company"), "raw_party": issue.get("raw_party"),
             "candidates": issue.get("candidates", [])}
            for issue in data["issues"] if issue.get("kind") == "ambiguous_party"
        ],
        "no_party_count": sum(issue.get("kind") == "no_party" for issue in data["issues"]),
    }


def _mapping(values: list[str]) -> dict:
    result = {}
    for value in values or []:
        if "=" not in value:
            raise ReconError(f"映射应采用『原名称=确认名称』：{value}")
        key, item = value.split("=", 1)
        result[key.strip()] = item.strip()
    return result


def main() -> None:
    parser = argparse.ArgumentParser(description="单目录集团内部往来核对")
    parser.add_argument("--dir", required=True, help="同一集团同一时点全部单位余额表所在目录")
    parser.add_argument("--out", help="新的核对报告路径")
    parser.add_argument("--period", help="经确认的同一时点")
    parser.add_argument("--balance-scope", choices=("opening", "ending", "both"), help="期初、期末或两者")
    parser.add_argument("--preflight", action="store_true", help="只读预检并输出文件、公司和待确认事项")
    parser.add_argument("--tolerance", type=float, default=0.01)
    parser.add_argument("--company", action="append", help="文件名=确认公司名")
    parser.add_argument("--alias", action="append", help="对方别名=规范公司名")
    parser.add_argument("--extra-root", action="append", default=[], help="经确认纳入的非标准一级科目")
    parser.add_argument("--confirm-nonstandard", action="store_true", help="已确认非标准科目的纳入或排除")
    args = parser.parse_args()
    try:
        if args.preflight:
            import json
            print(json.dumps(preflight(args.dir, _mapping(args.company)), ensure_ascii=False))
            return
        if not args.out or not args.period or not args.balance_scope:
            raise ReconError("正式核对必须确认时点、余额口径和新的输出路径")
        data = build(
            args.dir, _mapping(args.company), args.period, args.balance_scope,
            args.tolerance, set(args.extra_root), _mapping(args.alias), args.confirm_nonstandard,
        )
        validate_output_path(args.out, data["files"])
        try:
            from .report_writer import write_workbook
        except ImportError:
            from report_writer import write_workbook
        write_workbook(data, args.out, args.tolerance)
    except (ReconError, ValueError, OSError) as exc:
        parser.exit(1, f"核对未完成：{exc}\n")
    print(f"报告已生成：{args.out}")
    print("请先查看『00 结论总览』和『01 待处理清单』，再按需查看其他工作表。")


if __name__ == "__main__":
    main()
