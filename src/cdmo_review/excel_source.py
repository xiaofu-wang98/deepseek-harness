"""Bounded, read-only XLSX extraction for ADQC source-data trace review.

Only compact result-shaped regions are materialized. Large vendor-detail sheets
remain source-addressable and can be queried by terms without producing a dense
workbook grid or a per-cell evidence ledger.
"""
from __future__ import annotations

import json
import re
from datetime import date, datetime, time
from decimal import Decimal
from collections import deque
from itertools import zip_longest
from pathlib import Path
from typing import Any, Iterable

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter


IDENTITY_RE = re.compile(
    r"样品|批次|项目|名称|编号|时间|条件|位点|肽段|连接|"
    r"sample|batch|item|name|time|condition|site|peptide|sequence|link",
    re.I,
)
RESULT_RE = re.compile(
    r"结果|理论|实测|偏差|含量|均值|平均|标准差|比值|接受标准|判定|"
    r"result|theoretical|measured|observed|mass|ppm|value|mean|average|"
    r"\brsd\b|\bsd\b|ratio|acceptance|criterion|主峰|纯度|保留时间|峰面积|覆盖率|回收率|滴度|主成分|"
    r"\b(?:hmw|lmw|rt|area|purity|coverage|recovery|titer)\b",
    re.I,
)
RESULT_NAME_RE = re.compile(r"结果|汇总|人工|result|summary|manual|final", re.I)
MAX_INLINE_ROWS = 300
MAX_INLINE_COLUMNS = 120
MAX_INLINE_CELLS = 30_000
MAX_HEADER_HITS = 12


def _text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, (datetime, date, time)):
        return value.isoformat()
    if isinstance(value, float):
        return str(Decimal(str(value)))
    return str(value)


def _groups(values: Iterable[int]) -> list[tuple[int, int]]:
    ordered = sorted(set(values))
    if not ordered:
        return []
    output: list[tuple[int, int]] = []
    start = previous = ordered[0]
    for value in ordered[1:]:
        if value != previous + 1:
            output.append((start, previous))
            start = value
        previous = value
    output.append((start, previous))
    return output


def _region_gate(grid: list[list[str]], title: str) -> tuple[bool, dict[str, bool]]:
    text = " ".join(value for row in grid[:8] for value in row if value)
    identity = bool(IDENTITY_RE.search(text))
    result = bool(RESULT_RE.search(text))
    named_result = bool(RESULT_NAME_RE.search(title))
    return identity and result, {"identity_fields": identity, "result_fields": result,
                                 "result_name_hint": named_result}


def _split_small_sheet(grid: list[list[str]], sheet: str) -> list[dict[str, Any]]:
    active_columns = [column for column in range(len(grid[0]) if grid else 0)
                      if any(column < len(row) and row[column] for row in grid)]
    regions: list[dict[str, Any]] = []
    for col_start, col_end in _groups(active_columns):
        active_rows = [row for row, values in enumerate(grid)
                       if any(values[column] for column in range(col_start, col_end + 1))]
        for row_start, row_end in _groups(active_rows):
            block = [row[col_start:col_end + 1] for row in grid[row_start:row_end + 1]]
            qualified, gate = _region_gate(block, sheet)
            if qualified:
                regions.append({"grid": block, "source_row_start": row_start + 1,
                                "source_row_end": row_end + 1, "source_col_start": col_start + 1,
                                "source_col_end": col_end + 1, "gate": gate})
    return regions


def _paired_rows(formula_ws, cached_ws):
    # Worksheet dimensions can be absent or stale. Read the actual sparse row widths.
    formula_ws.reset_dimensions()
    cached_ws.reset_dimensions()
    for row_number, pair in enumerate(zip_longest(formula_ws.iter_rows(), cached_ws.iter_rows(), fillvalue=()), 1):
        formula_row, cached_row = pair
        yield row_number, formula_row, cached_row


def extract_xlsx(path: Path, prefix: str = "X01") -> dict[str, Any]:
    path = path.resolve()
    formulas_wb = load_workbook(path, data_only=False, read_only=True, keep_links=False)
    try:
        cached_wb = load_workbook(path, data_only=True, read_only=True, keep_links=False)
    except Exception:
        formulas_wb.close()
        raise
    tables: list[dict[str, Any]] = []
    inventory: list[dict[str, Any]] = []
    limitations: list[dict[str, str]] = []
    markdown = [f"# Excel原始数据目录：{path.name}", "", "> 只读扫描；仅内联确定性识别的结果区域，大型明细按需查询。", ""]
    total_nonempty = total_formulas = total_missing_cache = 0
    try:
        for ws in formulas_wb.worksheets:
            cached_ws = cached_wb[ws.title]
            declared_rows = int(ws.max_row or 0)
            declared_columns = int(ws.max_column or 0)
            compact = (declared_rows <= MAX_INLINE_ROWS and declared_columns <= MAX_INLINE_COLUMNS
                       and declared_rows * declared_columns <= MAX_INLINE_CELLS)
            sparse_rows: list[dict[int, str]] = []
            sparse_meta: dict[tuple[int, int], dict[str, Any]] = {}
            header_hits: list[int] = []
            used_row = used_column = nonempty = formulas = missing_cache = 0
            for row_number, formula_row, cached_row in _paired_rows(ws, cached_ws):
                width = max(used_column, len(formula_row), len(cached_row))
                if compact and (row_number > MAX_INLINE_ROWS or width > MAX_INLINE_COLUMNS
                                or row_number * width > MAX_INLINE_CELLS):
                    compact = False
                    sparse_rows.clear()
                    sparse_meta.clear()
                values: dict[int, str] = {}
                for column, (cell, cached_cell) in enumerate(zip_longest(formula_row, cached_row, fillvalue=None), 1):
                    value = cell.value if cell is not None else None
                    cached = cached_cell.value if cached_cell is not None else None
                    if value is None and cached is None:
                        continue
                    formula = value if isinstance(value, str) and value.startswith("=") else None
                    if formula:
                        formulas += 1
                        if cached is None:
                            missing_cache += 1
                        display = _text(cached) if cached is not None else formula
                    else:
                        display = _text(value)
                    values[column] = display
                    nonempty += 1
                    used_row = max(used_row, row_number)
                    used_column = max(used_column, column)
                    if compact:
                        sparse_meta[(row_number, column)] = {
                            "source_row": row_number, "source_column": column,
                            "coordinate": f"{get_column_letter(column)}{row_number}",
                            "value": _text(value), "cached_value": _text(cached) if cached is not None else None,
                            "formula": formula,
                            "number_format": getattr(cell, "number_format", "General") if cell is not None else "General",
                        }
                row_text = " ".join(values.values())
                if len(header_hits) < MAX_HEADER_HITS and IDENTITY_RE.search(row_text) and RESULT_RE.search(row_text):
                    header_hits.append(row_number)
                if compact:
                    sparse_rows.append(values)
            total_nonempty += nonempty
            total_formulas += formulas
            total_missing_cache += missing_cache
            regions: list[dict[str, Any]] = []
            if compact and used_row and used_column:
                grid = [[sparse_rows[row].get(column, "") if row < len(sparse_rows) else ""
                         for column in range(1, used_column + 1)] for row in range(used_row)]
                regions = _split_small_sheet(grid, ws.title)
            inventory_item = {
                "sheet": ws.title, "sheet_state": ws.sheet_state,
                "declared_rows": declared_rows, "declared_columns": declared_columns,
                "used_rows": used_row, "used_columns": used_column, "nonempty_cells": nonempty,
                "formula_count": formulas, "missing_formula_cache_count": missing_cache,
                "header_candidate_rows": header_hits, "inline_eligible": compact,
                "result_region_count": len(regions), "detail_query_available": bool(used_row and used_column),
            }
            inventory.append(inventory_item)
            markdown.extend([f"## {ws.title}", "",
                f"范围：A1:{get_column_letter(used_column)}{used_row}" if used_row and used_column else "空工作表",
                f"非空单元格：{nonempty}；公式：{formulas}；结果区域：{len(regions)}；大型明细：{'是' if not compact else '否'}", ""])
            if missing_cache:
                limitations.append({"scope": f"{path.name} / {ws.title}",
                    "reason": f"{missing_cache}个公式单元格没有缓存结果；保留公式文本但不将其当作已计算数值比较。"})
            for region in regions:
                tid = f"{prefix}-T{len(tables)+1:03d}"
                row_start, col_start = region["source_row_start"], region["source_col_start"]
                cell_meta = []
                for local_row in range(1, len(region["grid"]) + 1):
                    for local_col in range(1, len(region["grid"][local_row - 1]) + 1):
                        source_key = (row_start + local_row - 1, col_start + local_col - 1)
                        if source_key in sparse_meta:
                            cell_meta.append({**sparse_meta[source_key], "row": local_row, "column": local_col})
                source_range = (f"{get_column_letter(col_start)}{row_start}:"
                                f"{get_column_letter(region['source_col_end'])}{region['source_row_end']}")
                table = {"id": tid, "kind": "table", "source_role": "raw_data",
                    "source_name": path.name, "sheet": ws.title, "sheet_state": ws.sheet_state,
                    "title": f"{ws.title}!{source_range}", "original_number": None,
                    "heading_path": ["Excel原始数据", path.name, ws.title, source_range],
                    "project_id": "GLOBAL_CROSS_CHECK",
                    "location": {"source_role": "raw_data", "source_name": path.name,
                                 "sheet": ws.title, "range": source_range, "table_id": tid},
                    "rows": len(region["grid"]),
                    "columns": max((len(row) for row in region["grid"]), default=0),
                    "source_row_start": row_start, "source_col_start": col_start,
                    "header_row_count": 0, "footnote_row_numbers": [], "grid": region["grid"],
                    "merges": [], "footnotes": "", "cell_metadata": cell_meta,
                    "formula_count": sum(1 for item in cell_meta if item.get("formula")),
                    "missing_formula_cache_count": sum(1 for item in cell_meta if item.get("formula") and item.get("cached_value") is None),
                    "selection_gate": region["gate"]}
                tables.append(table)
                markdown.extend([f"### {tid} · {table['title']}", "",
                    "| " + " | ".join(value.replace("|", "\\|") for value in table["grid"][0]) + " |",
                    "| " + " | ".join("---" for _ in range(table["columns"])) + " |",
                    *("| " + " | ".join(value.replace("|", "\\|") for value in row) + " |" for row in table["grid"][1:]), ""])
    finally:
        formulas_wb.close()
        cached_wb.close()
    return {"source": str(path), "tables": tables, "inventory": inventory,
            "limitations": limitations, "markdown": "\n".join(markdown),
            "statistics": {"worksheets": len(inventory), "nonempty_cells_scanned": total_nonempty,
                           "result_regions": len(tables), "formulas": total_formulas,
                           "missing_formula_cache": total_missing_cache}}


def _query_values(formula_row, cached_row):
    values, formulas = [], {}
    for index, (cell, cached_cell) in enumerate(zip_longest(formula_row, cached_row)):
        original = cell.value if cell is not None else None
        cached = cached_cell.value if cached_cell is not None else None
        if isinstance(original, str) and original.startswith("="):
            displayed = original if cached is None else _text(cached)
            formulas[index] = {"formula": original, "cached_value": None if cached is None else displayed}
        else:
            displayed = _text(original)
        values.append(displayed)
    return values, formulas


def _row_payload(row_number, values, formulas, matched_terms=None):
    result = {"row": row_number,
              "values": [{"column": index + 1, "coordinate": f"{get_column_letter(index+1)}{row_number}",
                          "value": value, **formulas.get(index, {})}
                         for index, value in enumerate(values) if value or index in formulas]}
    if matched_terms is not None:
        result["matched_terms"] = matched_terms
    return result


def _query_workbooks(path):
    formulas = load_workbook(path.resolve(), data_only=False, read_only=True, keep_links=False)
    try:
        return formulas, load_workbook(path.resolve(), data_only=True, read_only=True, keep_links=False)
    except Exception:
        formulas.close()
        raise


def query_rows(path: Path, sheet: str, terms: list[str], limit: int = 40,
               match_mode: str = "any", context_rows: int = 0) -> dict[str, Any]:
    """Return bounded original rows matching any or all terms, with optional neighbor rows."""
    term_pairs = [(term, term.casefold().strip()) for term in terms if term and term.strip()]
    normalized = [folded for _, folded in term_pairs]
    if not normalized or len(normalized) > 8:
        raise ValueError("Provide 1-8 non-empty raw-data query terms")
    if match_mode not in ("any", "all"):
        raise ValueError("raw_match_mode must be any or all")
    limit = min(80, max(1, int(limit)))
    context_rows = min(2, max(0, int(context_rows)))
    workbook, cached = _query_workbooks(path)
    try:
        if sheet not in workbook.sheetnames:
            raise ValueError(f"Unknown raw-data worksheet {sheet!r}; available: " + "；".join(workbook.sheetnames))
        ws = workbook[sheet]
        matches: list[dict[str, Any]] = []
        context: dict[int, dict[str, Any]] = {}
        header_candidates = []
        previous: deque[dict[str, Any]] = deque(maxlen=context_rows)
        following = 0
        for row_number, row, cached_row in _paired_rows(ws, cached[sheet]):
            values, formulas = _query_values(row, cached_row)
            text = " ".join(value for value in values if value)
            if len(header_candidates) < 5 and IDENTITY_RE.search(text) and RESULT_RE.search(text):
                header_candidates.append(_row_payload(row_number, values, formulas))
            folded = (text + " " + " ".join(item["formula"] for item in formulas.values())).casefold()
            hit_terms = [original for original, term in term_pairs if term in folded]
            hit = len(hit_terms) == len(normalized) if match_mode == "all" else bool(hit_terms)
            payload = _row_payload(row_number, values, formulas)
            if following:
                context[row_number] = payload
                following -= 1
            if hit and len(matches) < limit:
                match_payload = _row_payload(row_number, values, formulas, hit_terms)
                matches.append(match_payload)
                context[row_number] = match_payload
                for prior in previous:
                    context[prior["row"]] = prior
                following = context_rows
            previous.append(payload)
            if len(matches) >= limit and following == 0:
                break
        return {"source": str(path.resolve()), "sheet": sheet, "terms": terms, "match_mode": match_mode,
                "matches": matches, "rows": [context[key] for key in sorted(context)], "context_rows": context_rows,
                "header_candidates": header_candidates,
                "truncated": len(matches) >= limit,
                "note": "Rows are original worksheet rows; values were not recopied or recalculated by the model."}
    finally:
        workbook.close()
        cached.close()


def read_row_window(path: Path, sheet: str, row_start: int, limit: int = 40) -> dict[str, Any]:
    """Read an exact bounded worksheet row window after a query locates relevant coordinates."""
    row_start = max(1, int(row_start))
    limit = min(80, max(1, int(limit)))
    workbook, cached = _query_workbooks(path)
    try:
        if sheet not in workbook.sheetnames:
            raise ValueError(f"Unknown raw-data worksheet {sheet!r}; available: " + "；".join(workbook.sheetnames))
        ws = workbook[sheet]
        rows = []
        header_candidates = []
        row_end = row_start + limit - 1
        for row_number, row, cached_row in _paired_rows(ws, cached[sheet]):
            values, formulas = _query_values(row, cached_row)
            text = " ".join(value for value in values if value)
            if len(header_candidates) < 5 and IDENTITY_RE.search(text) and RESULT_RE.search(text):
                header_candidates.append(_row_payload(row_number, values, formulas))
            if row_start <= row_number <= row_end:
                rows.append(_row_payload(row_number, values, formulas))
            if row_number >= row_end:
                break
        return {"source": str(path.resolve()), "sheet": sheet, "row_start": row_start,
                "row_end": rows[-1]["row"] if rows else None, "rows": rows,
                "header_candidates": header_candidates,
                "note": "Rows are original worksheet rows; values were not recopied or recalculated by the model."}
    finally:
        workbook.close()
        cached.close()


def write_extraction(result: dict[str, Any], output: Path) -> dict[str, str]:
    output.mkdir(parents=True, exist_ok=True)
    markdown = output / "workbook.md"
    mapping = output / "workbook_map.json"
    data = output / "sheet_data.json"
    markdown.write_text(result["markdown"], encoding="utf-8")
    mapping.write_text(json.dumps({"source": result["source"], "statistics": result["statistics"],
        "limitations": result["limitations"], "inventory": result["inventory"],
        "tables": [{k: v for k, v in table.items() if k not in ("grid", "cell_metadata")}
                   for table in result["tables"]]}, ensure_ascii=False, indent=2), encoding="utf-8")
    data.write_text(json.dumps({table["id"]: {"grid": table["grid"], "cell_metadata": table["cell_metadata"]}
        for table in result["tables"]}, ensure_ascii=False, indent=2), encoding="utf-8")
    return {"workbook_md": str(markdown), "workbook_map": str(mapping), "sheet_data": str(data)}
