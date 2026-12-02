"""Lightweight, source-first CDMO report preprocessing and review state.

The module deliberately keeps model orchestration small: one immutable source
representation, project-sized reads, deterministic calculations, and findings
only.  It does not create per-paragraph evidence obligations.
"""
from __future__ import annotations

import hashlib
import html
import json
import math
import os
import re
import statistics
import subprocess
import sys
import time
from collections import defaultdict
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
import excel_source

ROOT = Path(__file__).resolve().parents[2]
STORE = Path(os.environ.get("CDMO_WORKSPACE_ROOT") or ROOT).resolve() / "workspace/output/harness"
CAPTION_RE = re.compile(r"(?:表|Table)\s*([A-Za-z]?\d+(?:[.\-]\d+)*)\s*[:：.、\-]?", re.I)
TABLE_REF_RE = re.compile(r"(?:表|Table)\s*([A-Za-z]?\d+(?:[.\-]\d+)*)", re.I)
CLAIM_RE = re.compile(
    r"结论|结果表明|综上|趋势|上升|下降|增加|降低|减少|一致|相同|符合|差异|稳定性|重复性|专属性|"
    r"conclusion|results? (?:show|indicate)|trend|increas|decreas|consistent|identical|compl|difference|stability|repeatability|specificity",
    re.I,
)
SUMMARY_RE = re.compile(r"摘要|汇总|总结|结论|abstract|summary|conclusion", re.I)
GLOBAL_CONTEXT_RE = re.compile(r"目的|范围|样品|目录|摘要|汇总|总结|结论|purpose|scope|sample|contents|abstract|summary|conclusion", re.I)
UP_RE = re.compile(r"上升|增加|升高|呈上升趋势|increas|upward|rose|higher", re.I)
DOWN_RE = re.compile(r"下降|降低|减少|呈下降趋势|decreas|downward|fell|lower", re.I)
IDENTICAL_RE = re.compile(
    r"(?:结果|数据|数值|谱图|样品|批次).{0,16}(?:完全相同|全部相同|一致无差异)|"
    r"(?:results?|data|values?|profiles?|samples?|batches?).{0,24}(?:are|were|is|was)?\s*(?:identical|exactly the same)",
    re.I,
)
RESULT_ASSERTION_RE = re.compile(
    r"结果(?:表明|显示|提示|呈)|数据(?:表明|显示|提示|呈)|(?:含量|水平|数值|信号|活性|温度).{0,12}(?:总体|整体|呈).{0,8}(?:上升|下降|增加|降低|减少)|"
    r"results?\s+(?:show|indicate|demonstrate)|data\s+(?:show|indicate)|(?:values?|levels?|activity).{0,16}(?:overall|trend).{0,12}(?:increase|decrease|rose|fell)",
    re.I,
)
STAT_NONSIG_RE = re.compile(r"无显著(?:性)?差异|not statistically significant|no significant difference", re.I)
ALL_PASS_RE = re.compile(r"均符合|全部符合|均满足|全部满足|all (?:comply|meet|pass)", re.I)
LIMIT_RE = re.compile(r"(?:接受标准|可接受标准|标准|限度|criterion|acceptance|limit)\s*[:：]?\s*(<=|>=|<|>|≤|≥)\s*([+-]?(?:\d+(?:\.\d*)?|\.\d+))", re.I)
NUMBER_RE = re.compile(r"^\s*([+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?)\s*([^\d\s].*)?\s*$")
TOKEN_RE = re.compile(r"[A-Za-z][A-Za-z0-9_-]{2,}|[\u3400-\u9fff]{2,8}|\d+(?:\.\d+)?\s*(?:h|hr|d|day|天|月|℃|°C)", re.I)


def _atomic_json(path: Path, value: Any) -> None:
    temp = path.with_suffix(path.suffix + ".tmp")
    temp.write_text(json.dumps(value, ensure_ascii=False, indent=2), encoding="utf-8")
    temp.replace(path)


def _lookup(doc: dict[str, Any]) -> dict[str, dict[str, Any]]:
    return {item["evidence_id"]: item for item in doc["evidence"]}


def _cell_text(cell: dict[str, Any], lookup: dict[str, dict[str, Any]]) -> str:
    return "\n".join(lookup[e].get("text", "") for e in cell.get("paragraph_evidence_ids", [])).strip()


def rectangular_table(table: dict[str, Any], lookup: dict[str, dict[str, Any]]) -> tuple[list[list[str]], list[dict[str, Any]]]:
    """Return a rectangular display grid plus explicit merge metadata.

    Continuation cells are marked instead of silently filled. Original strings
    remain untouched in their anchor cell.
    """
    width = max((cell["col_start"] + cell.get("col_span", 1) - 1 for row in table.get("rows", []) for cell in row["cells"]), default=0)
    grid: list[list[str]] = []
    merges: list[dict[str, Any]] = []
    vertical_anchor: dict[int, tuple[int, int]] = {}
    for row in table.get("rows", []):
        r = int(row["row_index"])
        values = [""] * width
        for cell in row["cells"]:
            c = int(cell["col_start"])
            span = int(cell.get("col_span", 1))
            text = _cell_text(cell, lookup)
            vm = cell.get("vertical_merge")
            if vm == "restart":
                vertical_anchor[c] = (r, span)
            elif vm == "continue":
                anchor = vertical_anchor.get(c)
                values[c - 1] = f"[纵向合并延续自 R{anchor[0]}C{c}]" if anchor else "[纵向合并延续]"
                merges.append({"kind": "vertical_continue", "row": r, "col": c, "anchor_row": anchor[0] if anchor else None, "span": span})
                continue
            values[c - 1] = text
            if span > 1:
                merges.append({"kind": "horizontal", "row": r, "col": c, "span": span})
                for offset in range(1, span):
                    values[c + offset - 1] = f"[横向合并延续自 R{r}C{c}]"
        grid.append(values)
    return grid, merges


def _markdown_table(grid: list[list[str]]) -> str:
    if not grid:
        return "_空表_"
    def esc(value: str) -> str:
        return value.replace("|", "\\|").replace("\n", "<br>")
    width = max(len(row) for row in grid)
    rows = [row + [""] * (width - len(row)) for row in grid]
    return "\n".join([
        "| " + " | ".join(esc(v) for v in rows[0]) + " |",
        "| " + " | ".join("---" for _ in range(width)) + " |",
        *("| " + " | ".join(esc(v) for v in row) + " |" for row in rows[1:]),
    ])


def _original_caption(elements: list[dict[str, Any]], index: int, lookup: dict[str, dict[str, Any]]) -> tuple[str | None, str | None, str | None]:
    for distance in (1, 2):
        for candidate in (index - distance, index + distance):
            if 0 <= candidate < len(elements) and elements[candidate]["kind"] == "paragraph":
                eid = elements[candidate]["evidence_id"]
                text = lookup[eid].get("text", "")
                match = CAPTION_RE.search(text)
                if match:
                    return match.group(1), text, eid
    return None, None, None


def _tokens(text: str) -> set[str]:
    stop = {"结果", "结论", "表明", "符合", "一致", "summary", "result", "conclusion", "table"}
    return {m.group(0).lower() for m in TOKEN_RE.finditer(text) if m.group(0).lower() not in stop}


def _number(text: str) -> tuple[Decimal, str, int] | None:
    match = NUMBER_RE.fullmatch(text or "")
    if not match:
        return None
    try:
        value = Decimal(match.group(1))
    except InvalidOperation:
        return None
    decimals = max(0, -value.as_tuple().exponent)
    return value, (match.group(2) or "").strip(), decimals


def infer_header_row_count(grid: list[list[str]]) -> int:
    if not grid:
        return 0
    width = max(len(row) for row in grid)
    for index, row in enumerate(grid[:10]):
        numeric = sum(_number(value) is not None for value in row)
        nonblank = sum(bool(value and not value.startswith("[")) for value in row)
        # A data row normally has at least one numeric result plus a label, or
        # numeric values in a meaningful fraction of the columns.
        if index > 0 and numeric and (nonblank >= 2 or numeric >= max(1, width // 3)):
            return index
    return min(3, len(grid))


def profile_table(table: dict[str, Any]) -> dict[str, Any]:
    grid = table["grid"]
    if not grid:
        return {"series": [], "numeric_cell_count": 0}
    width = max(len(row) for row in grid); header_count = int(table.get("header_row_count", infer_header_row_count(grid)))
    series = []
    for c in range(width):
        points = []
        for r, row in enumerate(grid, 1):
            if r <= header_count: continue
            if c >= len(row):
                continue
            parsed = _number(row[c])
            if parsed:
                points.append({"row": r, "value": str(parsed[0]), "raw": row[c], "unit": parsed[1], "decimals": parsed[2]})
        if len(points) < 2:
            continue
        vals = [Decimal(p["value"]) for p in points]
        diffs = [b - a for a, b in zip(vals, vals[1:])]
        direction = "flat" if vals[-1] == vals[0] else ("up" if vals[-1] > vals[0] else "down")
        monotonic = "flat" if all(d == 0 for d in diffs) else ("up" if all(d >= 0 for d in diffs) else ("down" if all(d <= 0 for d in diffs) else "fluctuating"))
        relative = None if vals[0] == 0 else (vals[-1] - vals[0]) / abs(vals[0])
        header_text = " ".join(row[c] for row in grid[:header_count] if c < len(row))
        role = "dimension" if re.search(r"序号|编号|批次|样品|时间|天|月份|condition|time|day|month|batch|sample|no\.?", header_text, re.I) else "data"
        series.append({
            "column": c + 1, "count": len(vals), "rows": [p["row"] for p in points],
            "header": header_text, "role": role,
            "min": str(min(vals)), "max": str(max(vals)), "start": str(vals[0]), "end": str(vals[-1]),
            "difference": str(vals[-1] - vals[0]), "relative_change": str(relative) if relative is not None else None,
            "overall_direction": direction, "monotonic": monotonic,
            "step_changes": [str(d) for d in diffs], "values": points,
        })
    return {"numeric_cell_count": sum(len(s["values"]) for s in series), "series": series}


def _resolved_header_value(table: dict[str, Any], row: int, column: int) -> str:
    grid = table["grid"]
    value = grid[row - 1][column - 1] if row <= len(grid) and column <= len(grid[row - 1]) else ""
    match = re.match(r"\[(?:(?:横向|纵向))?合并延续自 R(\d+)C(\d+)\]", value)
    if match:
        anchor_row, anchor_column = int(match.group(1)), int(match.group(2))
        return grid[anchor_row - 1][anchor_column - 1]
    return value


def _column_header(table: dict[str, Any], column: int) -> str:
    values = []
    for row in range(1, int(table.get("header_row_count", 0)) + 1):
        value = _resolved_header_value(table, row, column).strip()
        if value and value not in values:
            values.append(value)
    return " | ".join(values)


def _display_interval(parsed: tuple[Decimal, str, int]) -> tuple[Decimal, Decimal]:
    value, _, decimals = parsed
    half = Decimal(5).scaleb(-(decimals + 1))
    return value - half, value + half


def _ratio_interval(numerator: tuple[Decimal, Decimal], denominator: tuple[Decimal, Decimal], scale: Decimal = Decimal(1)) -> tuple[Decimal, Decimal] | None:
    if denominator[0] <= 0 <= denominator[1]:
        return None
    values = [n / d * scale for n in numerator for d in denominator]
    return min(values), max(values)


def _intervals_overlap(left: tuple[Decimal, Decimal], right: tuple[Decimal, Decimal]) -> bool:
    return left[0] <= right[1] and right[0] <= left[1]


def _calculation_candidate(output: list[dict[str, Any]], table: dict[str, Any], row: int, kind: str,
                           calculation: dict[str, Any], reason: str) -> None:
    raw_row = table["grid"][row - 1]
    output.append({"candidate_id": f"CALC{len(output)+1:04d}", "kind": kind, "project_id": table["project_id"],
        "table_ids": [table["id"]], "location": {"table_id": table["id"], "row": row, "section": table["heading_path"]},
        "original_text": " | ".join(value for value in raw_row if value and not value.startswith("[")),
        "headers": [_column_header(table, column) for column in range(1, table["columns"] + 1)],
        "source_row": {"row": row, "values": raw_row}, "footnotes": table.get("footnotes", ""),
        "calculation": calculation, "reason": reason, "status": "candidate"})


def _scan_ppm(table: dict[str, Any], output: list[dict[str, Any]]) -> dict[str, Any]:
    headers = {column: _column_header(table, column) for column in range(1, table["columns"] + 1)}
    theoretical = [c for c, h in headers.items() if re.search(r"理论.*(?:分子量|质量)|theoretical\s+(?:mass|weight)", h, re.I)]
    ppm_columns = [c for c, h in headers.items() if re.search(r"偏差|mass\s*error", h, re.I) and re.search(r"ppm", h, re.I)]
    checked = skipped = anomalies = 0
    mappings = []
    for reported_column in ppm_columns:
        measured_column = reported_column - 1
        if measured_column < 1 or not re.search(r"实测|measured", headers.get(measured_column, ""), re.I):
            skipped += max(0, table["rows"] - table["header_row_count"]); continue
        prior = [c for c in theoretical if c < measured_column]
        if not prior:
            skipped += max(0, table["rows"] - table["header_row_count"]); continue
        theoretical_column = max(prior)
        mappings.append({"theoretical": theoretical_column, "measured": measured_column, "reported": reported_column})
        for row in range(table["header_row_count"] + 1, table["rows"] + 1):
            if row in table.get("footnote_row_numbers", []): continue
            parsed = [_number(table["grid"][row - 1][column - 1]) for column in (theoretical_column, measured_column, reported_column)]
            if not all(parsed): skipped += 1; continue
            theory, measured, reported = parsed
            if theory[1] != measured[1] and theory[1] and measured[1]: skipped += 1; continue
            expected = (measured[0] - theory[0]) / theory[0] * Decimal(1000000) if theory[0] else None
            interval = _ratio_interval((_display_interval(measured)[0] - _display_interval(theory)[1],
                                        _display_interval(measured)[1] - _display_interval(theory)[0]),
                                       _display_interval(theory), Decimal(1000000))
            checked += 1
            if expected is not None and interval is not None and not _intervals_overlap(interval, _display_interval(reported)):
                anomalies += 1
                _calculation_candidate(output, table, row, "ppm_mismatch", {
                    "formula": "(measured - theoretical) / theoretical * 1,000,000",
                    "columns": mappings[-1], "theoretical": table["grid"][row-1][theoretical_column-1],
                    "measured": table["grid"][row-1][measured_column-1], "reported_ppm": table["grid"][row-1][reported_column-1],
                    "calculated_ppm": str(expected), "calculated_interval": [str(interval[0]), str(interval[1])]},
                    "报告 ppm 与同一行理论值、实测值的复算区间不相交；需结合表头、单位和脚注确认。")
    return {"checker": "ppm", "status": "completed" if mappings else "not_applicable", "checked": checked, "skipped": skipped, "anomalies": anomalies, "mappings": mappings}


def _scan_rrt(table: dict[str, Any], output: list[dict[str, Any]]) -> dict[str, Any]:
    headers = {column: _column_header(table, column) for column in range(1, table["columns"] + 1)}
    rrt_columns = [c for c, h in headers.items() if re.search(r"相对保留时间|\bRRT\b", h, re.I)]
    rt_columns = [c for c, h in headers.items() if re.search(r"保留时间|\bRT\b", h, re.I) and c not in rrt_columns]
    if len(rrt_columns) != 1 or len(rt_columns) != 1:
        return {"checker": "rrt", "status": "not_applicable", "checked": 0, "skipped": 0, "anomalies": 0}
    rt_column, rrt_column = rt_columns[0], rrt_columns[0]
    references = []
    for row in range(table["header_row_count"] + 1, table["rows"] + 1):
        rt = _number(table["grid"][row-1][rt_column-1]); rrt = _number(table["grid"][row-1][rrt_column-1])
        if rt and not rrt: references.append((row, rt))
    if len(references) != 1:
        return {"checker": "rrt", "status": "ambiguous", "checked": 0, "skipped": 0, "anomalies": 0, "reason": "reference row is not unique"}
    _, reference = references[0]; checked = skipped = anomalies = 0
    for row in range(table["header_row_count"] + 1, table["rows"] + 1):
        rt = _number(table["grid"][row-1][rt_column-1]); reported = _number(table["grid"][row-1][rrt_column-1])
        if not rt or not reported: skipped += 1; continue
        expected = rt[0] / reference[0] if reference[0] else None
        interval = _ratio_interval(_display_interval(rt), _display_interval(reference))
        checked += 1
        if expected is not None and interval is not None and not _intervals_overlap(interval, _display_interval(reported)):
            anomalies += 1
            _calculation_candidate(output, table, row, "rrt_mismatch", {"formula": "RT / reference RT", "rt": rt[0].to_eng_string(),
                "reference_rt": reference[0].to_eng_string(), "reported_rrt": reported[0].to_eng_string(), "calculated_rrt": str(expected),
                "calculated_interval": [str(interval[0]), str(interval[1])]}, "报告 RRT 与同表唯一参照峰复算结果不一致；需确认参照峰和显示精度。")
    return {"checker": "rrt", "status": "completed", "checked": checked, "skipped": skipped, "anomalies": anomalies,
            "mapping": {"rt": rt_column, "rrt": rrt_column, "reference_row": references[0][0]}}


def _scan_sd_rsd(table: dict[str, Any], output: list[dict[str, Any]]) -> dict[str, Any]:
    checked = ambiguous = anomalies = 0
    for row in range(table["header_row_count"] + 2, table["rows"] + 1):
        labels = [(column, value.strip().upper()) for column, value in enumerate(table["grid"][row-1], 1) if value.strip().upper() in ("SD", "RSD", "RSD%")]
        if len(labels) != 1: continue
        label_column, label = labels[0]
        for column in range(1, table["columns"] + 1):
            reported = _number(table["grid"][row-1][column-1])
            if column == label_column or not reported: continue
            observations = [_number(table["grid"][r-1][column-1]) for r in range(table["header_row_count"] + 1, row)]
            values = [x[0] for x in observations if x]
            if len(values) < 2: continue
            mean = sum(values) / Decimal(len(values)); pop = (sum((x-mean)**2 for x in values) / Decimal(len(values))).sqrt()
            sample = (sum((x-mean)**2 for x in values) / Decimal(len(values)-1)).sqrt()
            if label.startswith("RSD"):
                if mean == 0: continue
                pop, sample = pop / abs(mean) * Decimal(100), sample / abs(mean) * Decimal(100)
            reported_interval = _display_interval(reported)
            quantum_half = Decimal(5).scaleb(-(reported[2] + 1))
            pop_match = reported_interval[0] <= pop <= reported_interval[1]
            sample_match = reported_interval[0] <= sample <= reported_interval[1]
            checked += 1
            if pop_match != sample_match:
                ambiguous += 1; continue
            if not pop_match and not sample_match and min(abs(reported[0]-pop), abs(reported[0]-sample)) > quantum_half:
                anomalies += 1
                _calculation_candidate(output, table, row, "sd_rsd_mismatch", {"statistic": label, "column": column,
                    "observations": [str(x) for x in values], "reported": str(reported[0]), "population": str(pop), "sample": str(sample)},
                    "报告统计量与 sample/population 两种固定约定均不一致；仍需排除未显示精度或排除行。")
    status = "completed" if checked else "not_applicable"
    return {"checker": "sd_rsd", "status": status, "checked": checked, "ambiguous_convention": ambiguous, "anomalies": anomalies}


def _scan_difference(table: dict[str, Any], output: list[dict[str, Any]], absolute_d_defined: bool) -> dict[str, Any]:
    if not absolute_d_defined:
        return {"checker": "difference", "status": "ambiguous", "checked": 0, "anomalies": 0,
                "reason": "D is not explicitly defined as an absolute difference"}
    time_re = re.compile(r"\d+(?:\.\d+)?\s*h", re.I)
    row_times: dict[int, list[str]] = {}
    for row in range(table["header_row_count"] + 1, table["rows"] + 1):
        row_times[row] = [x.replace(" ", "").lower() for x in time_re.findall(" ".join(table["grid"][row-1]))]
    checked = anomalies = ambiguous = 0
    for row, tokens in row_times.items():
        label = table["grid"][row-1][0] if table["grid"][row-1] else ""
        if not re.match(r"\s*(?:D|Δ)", label, re.I) or len(tokens) != 2:
            continue
        source_rows = []
        for token in tokens:
            matches = [candidate for candidate, candidate_tokens in row_times.items() if candidate != row and token in candidate_tokens and not re.match(r"\s*(?:D|Δ)", table["grid"][candidate-1][0], re.I)]
            if len(matches) != 1:
                source_rows = []; ambiguous += 1; break
            source_rows.append(matches[0])
        if len(source_rows) != 2: continue
        for column in range(2, table["columns"] + 1):
            first = _number(table["grid"][source_rows[0]-1][column-1]); second = _number(table["grid"][source_rows[1]-1][column-1]); reported = _number(table["grid"][row-1][column-1])
            if not first or not second or not reported: continue
            first_interval, second_interval = _display_interval(first), _display_interval(second)
            corners = [abs(a-b) for a in first_interval for b in second_interval]
            minimum = Decimal(0) if _intervals_overlap(first_interval, second_interval) else min(corners)
            interval = (minimum, max(corners)); expected = abs(second[0] - first[0]); checked += 1
            if not _intervals_overlap(interval, _display_interval(reported)):
                anomalies += 1
                _calculation_candidate(output, table, row, "absolute_difference_mismatch", {"formula": "abs(value_b - value_a)",
                    "column": column, "source_rows": source_rows, "source_values": [str(first[0]), str(second[0])],
                    "reported": str(reported[0]), "calculated": str(expected), "calculated_interval": [str(interval[0]), str(interval[1])]},
                    "报告已将 D 定义为绝对差值，但该行与对应时间点显示值的复算区间不一致。")
    return {"checker": "difference", "status": "completed" if checked else ("ambiguous" if ambiguous else "not_applicable"),
            "checked": checked, "ambiguous_mappings": ambiguous, "anomalies": anomalies}


def scan_calculations(tables: list[dict[str, Any]], paragraphs: list[dict[str, Any]]) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    mode = os.environ.get("CDMO_CALC_SCANNER_MODE", "candidate").lower()
    if mode not in ("off", "shadow", "candidate"):
        mode = "candidate"
    candidates: list[dict[str, Any]] = []; coverage: list[dict[str, Any]] = []
    if mode != "off":
        absolute_d_defined = any(len(row) >= 2 and row[0].strip().upper() == "D" and re.search(r"绝对差|absolute\s+difference", row[1], re.I)
                                 for table in tables for row in table["grid"])
        for table in tables:
            checks = [_scan_ppm(table, candidates), _scan_rrt(table, candidates), _scan_sd_rsd(table, candidates),
                      _scan_difference(table, candidates, absolute_d_defined),
                      {"checker": "r2", "status": "unsupported", "reason": "requires explicit x/y range, weighting, intercept and transformations"}]
            coverage.append({"table_id": table["id"], "project_id": table["project_id"], "checks": checks})
    return candidates, coverage


ASSAY_DOMAIN_RE = re.compile(
    r"一级结构|高级结构|糖基化|生物学活性|primary structure|higher[- ]order structure|glycosylation|biological activity",
    re.I,
)
GENERIC_SUBHEADING_RE = re.compile(
    r"^(?:实验|分析|检测)?\s*(?:原理|方法|结果|结论|条件|步骤)|^(?:experimental?|analytical?|test)?\s*(?:principle|method|procedure|results?|conclusions?|conditions?|steps?)\b",
    re.I,
)
GLOBAL_SECTION_RE = re.compile(
    r"目的|范围|摘要|目录|缩略语|定义|程序$|实验材料|实验样品|实验设备|关键耗材|分子信息|结果汇总|结论|溯源|参考资料|记录|附录|变更历史|"
    r"purpose|scope|abstract|contents|abbreviations?|definitions?|procedure$|experiment materials?|samples?|instruments?|consumables?|molecular information|summary|conclusions?|traceability|references?|records?|appendix|revision history",
    re.I,
)


def _domain_index(path: list[str]) -> int | None:
    for index, value in enumerate(path):
        if ASSAY_DOMAIN_RE.search(value):
            return index
    return None


def assign_review_units(items: list[dict[str, Any]]) -> None:
    """Assign source-ordered content to coarse assay units.

    A unit is a checkpoint, not an evidence ledger. Generic method/result
    headings remain attached to the most recent assay even when the source Word
    styles accidentally place them at the same level as the assay title.
    """
    active_by_domain: dict[str, str] = {}
    fallback_active: str | None = None
    for item in items:
        path = list(item.get("heading_path", []))
        domain_index = _domain_index(path)
        project_id = None
        if domain_index is not None:
            domain = " / ".join(path[:domain_index + 1])
            tail = path[domain_index + 1:]
            candidate = tail[0].strip() if tail else ""
            if candidate and not GENERIC_SUBHEADING_RE.search(candidate):
                project_id = f"{domain} / {candidate}"
                active_by_domain[domain] = project_id
            else:
                project_id = active_by_domain.get(domain)
        elif path:
            candidate = path[-1].strip()
            if GLOBAL_SECTION_RE.search(candidate):
                fallback_active = None
            elif not GENERIC_SUBHEADING_RE.search(candidate):
                fallback_active = " / ".join(path)
            project_id = fallback_active
        item["project_id"] = project_id or "GLOBAL_CROSS_CHECK"


def _is_review_subheading(style: str) -> bool:
    """Use source Word level-three headings as real review-project boundaries."""
    return bool(re.search(r"(?:三级标题|heading\s*3|标题\s*3)", style or "", re.I))


def _merge_spans(spans: list[list[int]], start: int, end: int) -> list[list[int]]:
    if end <= start:
        return spans
    merged: list[list[int]] = []
    for lo, hi in sorted([*spans, [start, end]]):
        if merged and lo <= merged[-1][1]:
            merged[-1][1] = max(merged[-1][1], hi)
        else:
            merged.append([lo, hi])
    return merged


def _span_complete(spans: list[list[int]], total: int) -> bool:
    return total == 0 or bool(spans and spans[0][0] == 0 and spans[0][1] >= total)


def build_relations(paragraphs: list[dict[str, Any]], tables: list[dict[str, Any]]) -> list[dict[str, Any]]:
    by_number: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for table in tables:
        if table.get("original_number"):
            by_number[table["original_number"].lower()].append(table)
    relations = []
    for para in paragraphs:
        if para.get("is_structure") or not CLAIM_RE.search(para["text"]):
            continue
        candidates: dict[str, dict[str, Any]] = {}
        refs = [m.group(1).lower() for m in TABLE_REF_RE.finditer(para["text"])]
        for ref in refs:
            for table in by_number.get(ref, []):
                candidates[table["id"]] = {"table_id": table["id"], "score": 100, "reasons": [f"显式引用表{ref}"]}
        p_tokens = _tokens(para["text"] + " " + " ".join(para["heading_path"]))
        for table in tables:
            if para.get("source_table_id") == table["id"]:
                continue
            score = 0
            reasons = []
            if para["project_id"] == table["project_id"]:
                score += 25; reasons.append("同一检测项目")
            common = p_tokens & _tokens((table.get("title") or "") + " " + " ".join(table["heading_path"]))
            if common:
                score += min(30, 8 * len(common)); reasons.append("项目/条件/时间点词匹配: " + ", ".join(sorted(common)[:5]))
            if SUMMARY_RE.search(" ".join(para["heading_path"])):
                score += 5; reasons.append("摘要或结论的跨章节候选")
            if para.get("source_table_id"):
                score += 10; reasons.append("汇总表文字与明细表的跨表候选")
            if score >= 20:
                current = candidates.setdefault(table["id"], {"table_id": table["id"], "score": 0, "reasons": []})
                current["score"] = max(current["score"], score)
                current["reasons"] = list(dict.fromkeys(current["reasons"] + reasons))
        ranked = sorted(candidates.values(), key=lambda x: (-x["score"], x["table_id"]))
        relations.append({"claim_id": para["id"], "claim_text": para["text"], "candidates": ranked[:8], "ambiguous": not ranked or (len(ranked) > 1 and ranked[0]["score"] == ranked[1]["score"])})
    return relations


def deterministic_candidates(paragraphs: list[dict[str, Any]], tables: list[dict[str, Any]], relations: list[dict[str, Any]]) -> list[dict[str, Any]]:
    para_by_id = {p["id"]: p for p in paragraphs}
    table_by_id = {t["id"]: t for t in tables}
    output = []
    for rel in relations:
        para = para_by_id[rel["claim_id"]]
        text = para["text"]
        # Method/principle prose often contains words such as "increase" or
        # "identical" without making a result claim. It must never be compared
        # with arbitrary numeric columns as if it were the table conclusion.
        if GENERIC_SUBHEADING_RE.search((para.get("heading_path") or [""])[-1]) and not RESULT_ASSERTION_RE.search(text):
            continue
        linked = [table_by_id[c["table_id"]] for c in rel["candidates"] if c["table_id"] in table_by_id]
        if not linked:
            continue
        primary = linked[0]
        series = primary["profile"]["series"]
        directions = {s["overall_direction"] for s in series if s["count"] >= 2 and s.get("role") != "dimension"}
        result_assertion = bool(RESULT_ASSERTION_RE.search(text))
        says_up, says_down = result_assertion and bool(UP_RE.search(text)), result_assertion and bool(DOWN_RE.search(text))
        if says_up and says_down:
            output.append({"candidate_id": f"C{len(output)+1:04d}", "kind": "bilingual_or_scope_direction_conflict", "claim_id": para["id"], "table_ids": [primary["id"]],
                "location": para["location"], "original_text": text, "calculation": {"table_id": primary["id"], "series": series},
                "reason": "同一结论范围出现相反方向用语；需确认是中英文不一致还是分别描述不同对象。", "status": "candidate"})
        if (says_up and directions == {"down"}) or (says_down and directions == {"up"}):
            output.append({"candidate_id": f"C{len(output)+1:04d}", "kind": "direction_mismatch", "claim_id": para["id"], "table_ids": [primary["id"]],
                "location": para["location"], "original_text": text,
                "calculation": {"table_id": primary["id"], "series": series},
                "reason": "文字方向与对应表格所有可用数值序列的总体方向相反。需结合列含义、条件和脚注确认。", "status": "candidate"})
        if IDENTICAL_RE.search(text) and not STAT_NONSIG_RE.search(text):
            differing = []
            for s in series:
                vals = [Decimal(p["value"]) for p in s["values"]]
                if vals and min(vals) != max(vals):
                    differing.append({"column": s["column"], "min": str(min(vals)), "max": str(max(vals)), "difference": str(max(vals)-min(vals))})
            context = text + " " + (primary.get("footnotes") or "")
            rounding = re.search(r"舍入|四舍五入|显示精度|rounded|decimal place", context, re.I)
            explained = re.search(r"不同条件|条件不同|批次不同|见脚注|different condition|footnote", context, re.I)
            if differing and not rounding and not explained:
                output.append({"candidate_id": f"C{len(output)+1:04d}", "kind": "universal_claim_counterexample", "claim_id": para["id"], "table_ids": [primary["id"]],
                    "location": para["location"], "original_text": text, "calculation": {"differing_columns": differing},
                    "reason": "“完全相同”属于全称陈述，表中存在显示值反例；这不是统计显著性判断。", "status": "candidate"})
        if ALL_PASS_RE.search(text):
            nearby = text + " " + (primary.get("title") or "") + " " + (primary.get("footnotes") or "") + " " + " ".join(" ".join(r) for r in primary["grid"][:3])
            limit = LIMIT_RE.search(nearby)
            if limit:
                op, raw = limit.group(1), Decimal(limit.group(2)); failures = []
                comparator = {"<": lambda v: v < raw, "<=": lambda v: v <= raw, "≤": lambda v: v <= raw,
                              ">": lambda v: v > raw, ">=": lambda v: v >= raw, "≥": lambda v: v >= raw}[op]
                for s in series:
                    for point in s["values"]:
                        value = Decimal(point["value"])
                        if not comparator(value): failures.append({"row": point["row"], "column": s["column"], "value": point["raw"], "criterion": f"{op}{raw}"})
                if failures:
                    output.append({"candidate_id": f"C{len(output)+1:04d}", "kind": "all_pass_counterexample", "claim_id": para["id"], "table_ids": [primary["id"]],
                        "location": para["location"], "original_text": text, "calculation": {"failures": failures[:20]},
                        "reason": "报告明确标准下存在至少一个反例，与“全部符合”冲突。", "status": "candidate"})
    return output


def _match_score(left: str, right: str) -> int:
    left_compact = re.sub(r"[^a-z0-9\u3400-\u9fff]", "", left.lower())
    right_compact = re.sub(r"[^a-z0-9\u3400-\u9fff]", "", right.lower())
    if not left_compact or not right_compact:
        return 0
    score = 60 if left_compact in right_compact or right_compact in left_compact else 0
    left_tokens, right_tokens = _tokens(left), _tokens(right)
    score += 12 * len(left_tokens & right_tokens)
    score += sum(3 for token in left_tokens if len(token) >= 3 and token in right.lower())
    score += sum(3 for token in right_tokens if len(token) >= 3 and token in left.lower())
    return score


def _best_project(label: str, projects: list[dict[str, Any]]) -> tuple[str, int]:
    ranked = sorted(((_match_score(label, p["project_id"]), p["project_id"]) for p in projects
                     if p["project_id"] != "GLOBAL_CROSS_CHECK"), reverse=True)
    if not ranked or ranked[0][0] <= 0 or (len(ranked) > 1 and ranked[0][0] == ranked[1][0]):
        return "GLOBAL_CROSS_CHECK", 0
    return ranked[0][1], ranked[0][0]


def _prefix_location(location: dict[str, Any], prefix: str, role: str, source_name: str) -> dict[str, Any]:
    result = {**location, "source_role": role, "source_name": source_name}
    if result.get("paragraph_id"):
        result["paragraph_id"] = prefix + "-" + result["paragraph_id"]
    if result.get("table_id"):
        result["table_id"] = prefix + "-" + result["table_id"]
    return result


def _header_key(value: str) -> str:
    value = re.sub(r"\[(?:横向|纵向)?合并延续[^]]*\]", "", value or "")
    return re.sub(r"[^a-z0-9\u3400-\u9fff%]", "", value.lower())


def _row_key_value(value: str) -> str:
    """Normalize whitespace only; punctuation can distinguish sample IDs or time points."""
    return re.sub(r"\s+", "", (value or "").strip().lower())


def _header_roles(table: dict[str, Any]) -> tuple[set[str], set[str]]:
    text = " ".join(_column_header(table, column) for column in range(1, table["columns"] + 1))
    identity_patterns = {
        "sample_batch": r"样品|批次|sample|batch",
        "peptide": r"肽段|连接肽|peptide|sequence",
        "site": r"位点|site",
        "time": r"时间|time|day|hour|\bh\b",
        "condition": r"条件|condition|温度|temperature",
        "analyte": r"项目|名称|编号|item|name|analyte|检测",
    }
    value_patterns = {
        "theoretical_mass": r"理论.*(?:质量|分子量)|theoretical.*mass",
        "measured_mass": r"实测.*(?:质量|分子量)|measured.*mass|observed.*mass",
        "ppm": r"ppm|质量偏差|mass error|delta",
        "result": r"结果|result|value|含量|content|activity",
        "mean": r"均值|平均|mean|average",
        "sd": r"标准差|\bsd\b",
        "rsd": r"\brsd\b|相对标准偏差",
        "ratio": r"比值|ratio|rrt",
        "acceptance": r"接受标准|判定|acceptance|criterion",
    }
    identities = {role for role, pattern in identity_patterns.items() if re.search(pattern, text, re.I)}
    values = {role for role, pattern in value_patterns.items() if re.search(pattern, text, re.I)}
    return identities, values


def _assay_cues(table: dict[str, Any]) -> set[str]:
    """Recognize a few explicit assay labels; this is a gate, not a score."""
    text = " ".join([
        str(table.get("source_name", "")), str(table.get("sheet", "")),
        str(table.get("title", "")), " ".join(table.get("heading_path", [])),
        " ".join(value for row in table.get("grid", [])[:12] for value in row if value),
    ])
    patterns = {
        "disulfide": r"二硫|disulfide|(?:^|[_\-\s])ss(?:[_\-\s]|$)|\b1ss\b",
        "n_glycosylation": r"n[- ]?glyco|n糖基|n糖|n-糖",
        "n_terminal": r"n[- ]?terminal|n端氨基酸",
        "c_terminal": r"c[- ]?terminal|c端氨基酸",
        "sequence_coverage": r"sequence coverage|肽段覆盖|序列覆盖",
    }
    return {name for name, pattern in patterns.items() if re.search(pattern, text, re.I)}


def _table_relation_candidates(report_tables: list[dict[str, Any]], raw: dict[str, Any]) -> list[dict[str, Any]]:
    """Return every table passing the fixed identity+result semantic gate.

    No weighted score or top-N ranking is used. Automatic mapping is allowed
    only when the gate yields exactly one report table.
    """
    raw_identity, raw_values = _header_roles(raw)
    raw_cues = _assay_cues(raw)
    candidates = []
    for report in report_tables:
        report_identity, report_values = _header_roles(report)
        key_roles = sorted(raw_identity & report_identity)
        value_roles = sorted(raw_values & report_values)
        if key_roles and value_roles:
            candidates.append({"report_table_id": report["id"], "report_project_id": report["project_id"],
                               "key_roles": key_roles, "value_roles": value_roles,
                               "assay_cues": sorted(raw_cues & _assay_cues(report))})
    cue_matches = [candidate for candidate in candidates if candidate["assay_cues"]]
    if cue_matches:
        return cue_matches
    return candidates


def _excel_comparison_candidates(report_tables: list[dict[str, Any]], raw_tables: list[dict[str, Any]],
                                 relations: list[dict[str, Any]]) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    output: list[dict[str, Any]] = []
    coverage: list[dict[str, Any]] = []
    report_by_id = {table["id"]: table for table in report_tables}
    raw_by_id = {table["id"]: table for table in raw_tables}
    dimension_re = re.compile(r"样品|批次|项目|名称|编号|时间|条件|sample|batch|item|name|time|condition", re.I)
    for relation in relations:
        raw = raw_by_id[relation["source_table_id"]]
        if not relation["candidates"]:
            coverage.append({"raw_table_id": raw["id"], "status": "unmapped", "compared": 0, "differences": 0})
            continue
        if len(relation["candidates"]) > 1:
            coverage.append({"raw_table_id": raw["id"], "status": "ambiguous_table_mapping", "compared": 0,
                             "differences": 0, "candidate_table_ids": [item["report_table_id"] for item in relation["candidates"]]})
            continue
        report = report_by_id[relation["candidates"][0]["report_table_id"]]
        def headers(table: dict[str, Any]) -> tuple[dict[str, int], set[str]]:
            result: dict[str, int] = {}; duplicate: set[str] = set()
            for column in range(1, table["columns"] + 1):
                key = _header_key(_column_header(table, column))
                if not key:
                    continue
                if key in result:
                    duplicate.add(key)
                else:
                    result[key] = column
            return result, duplicate
        report_headers, report_header_duplicates = headers(report)
        raw_headers, raw_header_duplicates = headers(raw)
        common = [key for key in report_headers if key in raw_headers]
        if (report_header_duplicates | raw_header_duplicates) & set(common):
            coverage.append({"raw_table_id": raw["id"], "report_table_id": report["id"], "status": "duplicate_headers",
                             "compared": 0, "differences": 0,
                             "duplicate_headers": sorted((report_header_duplicates | raw_header_duplicates) & set(common))})
            continue
        key_headers = [key for key in common if dimension_re.search(_column_header(report, report_headers[key]))]
        value_headers = [key for key in common if key not in key_headers]
        if not key_headers or not value_headers:
            coverage.append({"raw_table_id": raw["id"], "report_table_id": report["id"], "status": "ambiguous_columns", "compared": 0, "differences": 0})
            continue
        def rows_by_key(table: dict[str, Any], headers: dict[str, int]) -> tuple[dict[tuple[str, ...], int], bool]:
            found: dict[tuple[str, ...], int] = {}; duplicate = False
            for row in range(table["header_row_count"] + 1, table["rows"] + 1):
                key = tuple(_row_key_value(table["grid"][row-1][headers[h]-1]) for h in key_headers)
                if not any(key):
                    continue
                if key in found:
                    duplicate = True
                found[key] = row
            return found, duplicate
        report_rows, report_duplicate = rows_by_key(report, report_headers)
        raw_rows, raw_duplicate = rows_by_key(raw, raw_headers)
        if report_duplicate or raw_duplicate:
            coverage.append({"raw_table_id": raw["id"], "report_table_id": report["id"], "status": "duplicate_keys", "compared": 0, "differences": 0})
            continue
        unavailable_formula_cells = {(item["row"], item["column"]) for item in raw.get("cell_metadata", [])
                                     if item.get("formula") and item.get("cached_value") is None}
        compared = differences = 0
        for key in sorted(set(report_rows) & set(raw_rows)):
            report_row, raw_row = report_rows[key], raw_rows[key]
            for header in value_headers:
                report_column, raw_column = report_headers[header], raw_headers[header]
                if (raw_row, raw_column) in unavailable_formula_cells:
                    continue
                report_value = report["grid"][report_row-1][report_column-1]
                raw_value = raw["grid"][raw_row-1][raw_column-1]
                if not report_value or not raw_value or report_value.startswith("[") or raw_value.startswith("["):
                    continue
                compared += 1
                left, right = _number(report_value), _number(raw_value)
                equal = _header_key(report_value) == _header_key(raw_value)
                detail: dict[str, Any] = {"report": report_value, "raw_data": raw_value}
                if left and right:
                    same_unit = not left[1] or not right[1] or _header_key(left[1]) == _header_key(right[1])
                    equal = same_unit and _intervals_overlap(_display_interval(left), _display_interval(right))
                    detail.update({"report_display_interval": [str(x) for x in _display_interval(left)],
                                   "raw_display_interval": [str(x) for x in _display_interval(right)], "unit_compatible": same_unit})
                if equal:
                    continue
                differences += 1
                output.append({"candidate_id": f"SRC{len(output)+1:04d}", "kind": "raw_data_report_difference",
                    "project_id": report["project_id"], "table_ids": [report["id"], raw["id"]],
                    "location": {"source_role": "report", "table_id": report["id"], "row": report_row, "column": report_column,
                                 "section": report.get("heading_path", [])},
                    "related_locations": [{"source_role": "raw_data", "source_name": raw.get("source_name"), "sheet": raw.get("sheet"),
                                           "table_id": raw["id"],
                                           "row": raw.get("source_row_start", 1) + raw_row - 1,
                                           "column": raw.get("source_col_start", 1) + raw_column - 1}],
                    "original_text": " | ".join(report["grid"][report_row-1]), "calculation": {"matched_key": key, "header": header, **detail},
                    "reason": "唯一行键和同名列已匹配，但报告值与Excel原始数据值/显示精度不一致；仍需核对条件、单位、脚注和版本。", "status": "candidate"})
        unmatched_report = sorted(set(report_rows) - set(raw_rows))
        unmatched_raw = sorted(set(raw_rows) - set(report_rows))
        coverage.append({"raw_table_id": raw["id"], "report_table_id": report["id"], "status": "completed",
                         "key_headers": key_headers, "value_headers": value_headers, "compared": compared, "differences": differences,
                         "unmatched_report_rows": len(unmatched_report), "unmatched_raw_rows": len(unmatched_raw)})
    return output, coverage


def preprocess(source: Path, output: Path) -> dict[str, Any]:
    source, output = source.resolve(), output.resolve()
    output.mkdir(parents=True, exist_ok=True)
    subprocess.run([sys.executable, str(ROOT / "src/cdmo_review/extract_docx.py"), str(source), "-o", str(output)], check=True, capture_output=True)
    doc = json.loads((output / "document.json").read_text(encoding="utf-8"))
    lookup = _lookup(doc)
    rel_to_media = {rid: media for media in doc.get("media", []) for rid in media.get("relationship_ids", [])}
    paragraphs, tables, ordered_records, markdown = [], [], [], [f"# {source.name}", "", "> 来源为同一 DOCX；位置使用段落/表格/行列，不伪造页码。", ""]
    paragraph_n = table_n = 0
    active_heading_path: tuple[str, ...] | None = None
    active_review_subheading: str | None = None
    elements = doc["elements"]
    for index, element in enumerate(elements):
        if element["kind"] == "paragraph":
            evidence = lookup[element["evidence_id"]]
            text = evidence.get("text", "")
            if not text and not evidence.get("image_relationship_ids"):
                continue
            paragraph_n += 1
            pid = f"P{paragraph_n:06d}"
            source_path = list(evidence.get("heading_path", []))
            source_key = tuple(source_path)
            if source_key != active_heading_path:
                active_heading_path = source_key
                active_review_subheading = None
            if text and _is_review_subheading(evidence.get("style", "")):
                active_review_subheading = text
            path = source_path + ([active_review_subheading] if active_review_subheading and active_review_subheading not in source_path else [])
            is_caption = bool(CAPTION_RE.search(text)) and (bool(re.search(r"caption|题注", evidence.get("style", ""), re.I)) or not bool(re.search(r"[。；;!?！？]", text)))
            record = {"id": pid, "source_evidence_id": element["evidence_id"], "kind": "paragraph", "text": text,
                      "heading_path": path, "style": evidence.get("style", ""),
                      "is_structure": bool(evidence.get("heading_level")) or bool(re.search(r"TOC|目录", evidence.get("style", ""), re.I)) or is_caption,
                      "project_id": "GLOBAL_CROSS_CHECK", "location": {"paragraph_id": pid, "section": path}}
            paragraphs.append(record); ordered_records.append(record)
            if evidence.get("heading_level") and text:
                markdown.extend(["#" * min(6, int(evidence["heading_level"]) + 1) + f" {text} {{#{pid}}}", ""])
            elif text:
                markdown.extend([f"<!-- {pid} -->", text, ""])
            for rid in evidence.get("image_relationship_ids", []):
                media = rel_to_media.get(rid)
                if media:
                    markdown.extend([f"![图片内容未审核：{media['filename']}](media/{media['filename']}) <!-- {pid}; relationship={rid} -->", ""])
                    record.setdefault("images", []).append({"relationship_id": rid, "path": media["path"], "review_status": "not_reviewed"})
            continue
        table_n += 1
        tid = f"T{table_n:03d}"
        grid, merges = rectangular_table(element, lookup)
        number, title, caption_eid = _original_caption(elements, index, lookup)
        source_path = list(element.get("heading_path", []))
        source_key = tuple(source_path)
        if source_key != active_heading_path:
            active_heading_path = source_key
            active_review_subheading = None
        heading_path = source_path + ([active_review_subheading] if active_review_subheading and active_review_subheading not in source_path else [])
        header_count = infer_header_row_count(grid)
        footnote_row_numbers = [i + 1 for i, row in enumerate(grid) if re.search(r"(?:^|\s)(?:注|Note|脚注)\s*[:：]?", " ".join(row), re.I)]
        footnote_rows = [" | ".join(grid[i-1]) for i in footnote_row_numbers]
        for adjacent in elements[index+1:index+3]:
            if adjacent["kind"] != "paragraph": break
            note = lookup[adjacent["evidence_id"]].get("text", "")
            if re.match(r"\s*(?:注|Note|脚注)\s*[:：]?", note, re.I): footnote_rows.append(note)
            elif note: break
        record = {"id": tid, "source_table_id": element["table_id"], "kind": "table", "original_number": number,
                  "title": title, "caption_evidence_id": caption_eid, "heading_path": heading_path, "project_id": "GLOBAL_CROSS_CHECK",
                  "location": {"table_id": tid, "section": heading_path}, "rows": len(grid), "columns": max((len(r) for r in grid), default=0),
                  "header_row_count": header_count, "footnote_row_numbers": footnote_row_numbers,
                  "grid": grid, "merges": merges, "footnotes": "\n".join(footnote_rows)}
        record["profile"] = profile_table(record)
        tables.append(record); ordered_records.append(record)
        label = f"{tid}" + (f"；原文表号 {number}" if number else "；未识别原文表号") + (f"；{title}" if title else "")
        markdown.extend([f"### 表格 {label}", "", _markdown_table(grid), "", f"<!-- source={element['table_id']}; merges={json.dumps(merges, ensure_ascii=False)} -->", ""])

    assign_review_units(ordered_records)
    map_elements = [{k: v for k, v in item.items() if k not in ("grid", "profile")} for item in ordered_records]
    table_claims = []
    for table in tables:
        for row_number, row in enumerate(table["grid"], 1):
            row_text = " | ".join(value for value in row if value and not value.startswith("["))
            for column_number, value in enumerate(row, 1):
                if value and CLAIM_RE.search(value):
                    table_claims.append({"id": f"{table['id']}:R{row_number}C{column_number}", "kind": "table_claim", "text": row_text,
                        "heading_path": table["heading_path"], "project_id": table["project_id"], "source_table_id": table["id"],
                        "location": {"table_id": table["id"], "row": row_number, "column": column_number, "section": table["heading_path"]}})
    claims = paragraphs + table_claims
    relations = build_relations(claims, tables)
    candidates = deterministic_candidates(claims, tables, relations)
    calculation_candidates, calculation_coverage = scan_calculations(tables, paragraphs)
    calculation_mode = os.environ.get("CDMO_CALC_SCANNER_MODE", "candidate").lower()
    if calculation_mode not in ("off", "shadow", "candidate"): calculation_mode = "candidate"
    projects: dict[str, dict[str, Any]] = {}
    for item in paragraphs + tables:
        if item["project_id"] == "GLOBAL_CROSS_CHECK":
            continue
        project = projects.setdefault(item["project_id"], {"project_id": item["project_id"], "paragraph_ids": [], "table_ids": [], "status": "pending"})
        project["paragraph_ids" if item["kind"] == "paragraph" else "table_ids"].append(item["id"])
    global_project_ids = [p["id"] for p in paragraphs if p["project_id"] == "GLOBAL_CROSS_CHECK"]
    global_ids = [p["id"] for p in paragraphs
                  if p["project_id"] == "GLOBAL_CROSS_CHECK"
                  and GLOBAL_CONTEXT_RE.search(" ".join(p["heading_path"]) + " " + p["text"])][:80]
    global_table_ids = [t["id"] for t in tables if t["project_id"] == "GLOBAL_CROSS_CHECK"]
    projects["GLOBAL_CROSS_CHECK"] = {"project_id": "GLOBAL_CROSS_CHECK", "kind": "global_cross_check",
        "paragraph_ids": global_project_ids, "table_ids": [], "linked_table_ids": [t["id"] for t in tables],
        "global_table_ids": global_table_ids, "status": "pending"}
    report_text = "\n".join(markdown)
    context_window = max(16000, int(os.environ.get('CDMO_CONTEXT_WINDOW', '131072')))
    output_reserve = max(4096, int(os.environ.get('CDMO_MAX_OUTPUT_TOKENS', '8192')))
    inline_bytes = max(50000, int(os.environ.get('CDMO_TOOL_RESULT_INLINE_BYTES', '196608')))
    input_budget = max(8000, context_window - output_reserve - 8000)
    estimated_tokens = math.ceil(len(report_text) / 2)
    estimated_inline_bytes = len(json.dumps({"report_markdown": report_text}, ensure_ascii=False).encode("utf-8")) + 4096
    document_map = {"schema_version": "1.0-light", "source": doc["source"], "capabilities": doc["capabilities"],
                    "statistics": {**doc["statistics"], "paragraphs": len(paragraphs), "review_units": len(projects),
                                   "assay_projects": sum(1 for p in projects.values() if p.get("kind") != "global_cross_check"),
                                   "relations": len(relations), "deterministic_candidates": len(candidates),
                                   "calculation_candidates": len(calculation_candidates)},
                    "elements": map_elements, "paragraphs": paragraphs, "table_claims": table_claims, "tables": [{k: v for k, v in t.items() if k != "grid"} for t in tables],
                    "relations": relations, "projects": list(projects.values()), "global_context_paragraph_ids": global_ids,
                    "images": doc.get("media", []), "calculation_scanner": {"mode": calculation_mode, "candidate_count": len(calculation_candidates)},
                     "context_budget": {"context_window": context_window, "reserved_output_tokens": output_reserve,
                     "reserved_prompt_tool_tokens": 8000, "input_budget_tokens": input_budget, "estimated_report_tokens": estimated_tokens,
                     "tool_result_inline_bytes": inline_bytes, "estimated_complete_document_bytes": estimated_inline_bytes,
                     "complete_document_fits": estimated_tokens <= input_budget and estimated_inline_bytes <= inline_bytes}}
    (output / "report.md").write_text(report_text, encoding="utf-8")
    _atomic_json(output / "document_map.json", document_map)
    _atomic_json(output / "table_data.json", {t["id"]: {"grid": t["grid"], "profile": t["profile"], "footnotes": t["footnotes"]} for t in tables})
    _atomic_json(output / "candidates.json", candidates)
    _atomic_json(output / "calculation_candidates.json", calculation_candidates)
    _atomic_json(output / "calculation_coverage.json", calculation_coverage)
    export_xlsx(tables, output / "tables.xlsx")
    return {"report_md": str(output / "report.md"), "tables_xlsx": str(output / "tables.xlsx"), "document_map": str(output / "document_map.json"),
            "statistics": document_map["statistics"], "projects": list(projects.values()), "candidate_count": len(candidates),
            "calculation_mode": calculation_mode, "calculation_candidate_count": len(calculation_candidates)}


def augment_supporting_sources(output: Path, protocol: Path | None, raw_paths: list[Path],
                               reference_report: Path | None = None) -> dict[str, Any]:
    """Attach supporting sources to report projects without creating a second audit queue."""
    mapping = json.loads((output / "document_map.json").read_text(encoding="utf-8"))
    data = json.loads((output / "table_data.json").read_text(encoding="utf-8"))
    project_index = {project["project_id"]: project for project in mapping["projects"]}
    report_projects = list(project_index.values())
    report_tables = []
    for meta in mapping["tables"]:
        report_tables.append({**meta, "grid": data[meta["id"]]["grid"], "profile": data[meta["id"]]["profile"],
                              "footnotes": data[meta["id"]].get("footnotes", ""), "source_role": "report"})
    report_source_name = mapping["source"].get("filename", "report.docx") if isinstance(mapping["source"], dict) else Path(mapping["source"]).name
    for paragraph in mapping["paragraphs"]:
        paragraph.setdefault("source_role", "report")
        paragraph.setdefault("source_name", report_source_name)
        paragraph["location"].setdefault("source_role", "report")
    for table in mapping["tables"]:
        table.setdefault("source_role", "report")
        table.setdefault("source_name", report_source_name)
        table["location"].setdefault("source_role", "report")
    relations: list[dict[str, Any]] = []
    artifacts: dict[str, str] = {}
    limitations: list[dict[str, str]] = []
    active_project_ids: set[str] = {"GLOBAL_CROSS_CHECK"}
    raw_workbook_inventory: list[dict[str, Any]] = []

    document_coverage: list[dict[str, Any]] = []
    support_document = protocol or reference_report
    if support_document:
        source_role = "protocol" if protocol else "reference_report"
        prefix = "PRT" if protocol else "REF"
        relation_kind = "protocol_report" if protocol else "reference_report"
        document_output = output / f"sources/{source_role}"
        document_result = preprocess(support_document, document_output)
        document_map = json.loads((document_output / "document_map.json").read_text(encoding="utf-8"))
        document_data = json.loads((document_output / "table_data.json").read_text(encoding="utf-8"))
        document_project_targets: dict[str, tuple[str, int]] = {}
        for project in document_map["projects"]:
            document_project_targets[project["project_id"]] = _best_project(project["project_id"], report_projects)
        paragraph_ids: dict[str, str] = {}
        for paragraph in document_map["paragraphs"]:
            old_id = paragraph["id"]; new_id = prefix + "-" + old_id; paragraph_ids[old_id] = new_id
            target, score = document_project_targets.get(paragraph["project_id"], ("GLOBAL_CROSS_CHECK", 0))
            copied = {**paragraph, "id": new_id, "source_role": source_role, "source_name": support_document.name,
                      "project_id": target, "location": _prefix_location(paragraph["location"], prefix, source_role, support_document.name)}
            mapping["paragraphs"].append(copied); mapping["elements"].append({k: v for k, v in copied.items() if k != "profile"})
            project_index[target]["paragraph_ids"].append(new_id)
            if target == "GLOBAL_CROSS_CHECK" and len(mapping["global_context_paragraph_ids"]) < 160:
                mapping["global_context_paragraph_ids"].append(new_id)
        table_ids: dict[str, str] = {}
        for meta in document_map["tables"]:
            old_id = meta["id"]; new_id = prefix + "-" + old_id; table_ids[old_id] = new_id
            target, score = document_project_targets.get(meta["project_id"], ("GLOBAL_CROSS_CHECK", 0))
            copied = {**meta, "id": new_id, "source_role": source_role, "source_name": support_document.name,
                      "project_id": target, "location": _prefix_location(meta["location"], prefix, source_role, support_document.name)}
            mapping["tables"].append(copied); mapping["elements"].append(copied)
            pdata = document_data[old_id]
            data[new_id] = {**pdata}
            project_index[target]["table_ids"].append(new_id)
        for source_project, (target, score) in document_project_targets.items():
            source = next(p for p in document_map["projects"] if p["project_id"] == source_project)
            relations.append({"kind": relation_kind, "source_role": source_role, "source_name": support_document.name,
                "source_project_id": source_project, "report_project_id": target, "score": score,
                "paragraph_ids": [paragraph_ids[x] for x in source.get("paragraph_ids", []) if x in paragraph_ids],
                "table_ids": [table_ids[x] for x in source.get("table_ids", []) if x in table_ids],
                "reason": "检测项目/章节文字候选关联；只有样品/批次、条件、时间点和单位能够唯一对应时才能判定跨来源冲突。"})
            document_coverage.append({"source_role": source_role, "source_project_id": source_project,
                                      "report_project_id": target, "score": score,
                                      "status": "mapped" if score > 0 else "unmapped"})
            if score > 0:
                active_project_ids.add(target)
        artifacts.update({f"{source_role}_md": document_result["report_md"],
                          f"{source_role}_tables_xlsx": document_result["tables_xlsx"],
                          f"{source_role}_document_map": document_result["document_map"]})

    raw_tables: list[dict[str, Any]] = []
    raw_relations: list[dict[str, Any]] = []
    for file_index, raw_path in enumerate(raw_paths, 1):
        prefix = f"X{file_index:02d}"
        extracted = excel_source.extract_xlsx(raw_path, prefix)
        raw_output = output / f"sources/raw/{prefix}"
        raw_artifacts = excel_source.write_extraction(extracted, raw_output)
        artifacts.update({f"raw_{file_index}_{key}": value for key, value in raw_artifacts.items()})
        limitations.extend(extracted["limitations"])
        raw_workbook_inventory.append({"source_role": f"raw_data_{file_index}", "source_name": raw_path.name,
                                       "statistics": extracted["statistics"], "worksheets": extracted["inventory"]})
        for raw in extracted["tables"]:
            raw["header_row_count"] = infer_header_row_count(raw["grid"])
            raw["profile"] = profile_table(raw)
            candidates = _table_relation_candidates(report_tables, raw)
            target = candidates[0]["report_project_id"] if len(candidates) == 1 else "GLOBAL_CROSS_CHECK"
            if len(candidates) == 1:
                active_project_ids.add(target)
            raw["project_id"] = target
            raw["location"]["section"] = raw["heading_path"]
            meta = {k: v for k, v in raw.items() if k not in ("grid", "profile", "cell_metadata")}
            mapping["tables"].append(meta); mapping["elements"].append(meta)
            data[raw["id"]] = {"grid": raw["grid"], "profile": raw["profile"], "footnotes": raw.get("footnotes", ""),
                               "cell_metadata": raw.get("cell_metadata", [])}
            project_index[target]["table_ids"].append(raw["id"])
            relation = {"kind": "raw_data_report", "source_role": "raw_data", "source_name": raw_path.name,
                        "source_table_id": raw["id"], "report_project_id": target, "candidates": candidates,
                        "reason": "固定语义门槛关联：对象字段和结果字段均匹配且只有一个报告表候选时自动挂接；零个或多个候选不自动判差异。"}
            relations.append(relation); raw_relations.append(relation); raw_tables.append(raw)
    comparison_candidates, comparison_coverage = _excel_comparison_candidates(report_tables, raw_tables, raw_relations)
    mapping["cross_source_relations"] = relations
    mapping["comparison_coverage"] = comparison_coverage
    mapping["document_comparison_coverage"] = document_coverage
    mapping["raw_workbook_inventory"] = raw_workbook_inventory
    mapping["supporting_sources"] = ({"protocol": str(protocol)} if protocol else {}) | \
        ({"reference_report": str(reference_report)} if reference_report else {}) | \
        ({"raw_data": [str(p) for p in raw_paths]} if raw_paths else {})
    unmapped_document_projects = sum(1 for item in document_coverage if item["status"] != "mapped")
    unmapped_excel_tables = sum(1 for item in comparison_coverage
                                if item.get("status") in ("unmapped", "ambiguous_table_mapping"))
    mapping["comparison_gap_summary"] = {"unmapped_document_projects": unmapped_document_projects,
                                         "unmapped_excel_tables": unmapped_excel_tables,
                                         "classification": "excluded_by_route",
                                         "note": "固定对照任务未纳入的来源范围仅保留技术覆盖计数，不作为审核问题或运行限制。"}
    if support_document or raw_paths:
        mapping["context_budget"]["complete_document_fits"] = False
        mapping["context_budget"]["multi_source_requires_project_reads"] = True
    mapping["statistics"].update({"supporting_sources": (1 if support_document else 0) + len(raw_paths),
                                  "cross_source_relations": len(relations), "comparison_candidates": len(comparison_candidates)})
    if support_document or raw_paths:
        mapping["projects"] = [project for project in mapping["projects"] if project["project_id"] in active_project_ids]
    _atomic_json(output / "document_map.json", mapping)
    _atomic_json(output / "table_data.json", data)
    _atomic_json(output / "comparison_candidates.json", comparison_candidates)
    _atomic_json(output / "comparison_coverage.json", comparison_coverage)
    return {"projects": mapping["projects"], "statistics": mapping["statistics"], "artifacts": artifacts,
            "limitations": limitations, "comparison_candidate_count": len(comparison_candidates)}


def export_xlsx(tables: list[dict[str, Any]], path: Path) -> None:
    wb = Workbook(); wb.remove(wb.active)
    index = wb.create_sheet("索引")
    index.append(["内部ID", "原文表号", "标题", "章节", "行数", "列数"])
    for cell in index[1]: cell.font = Font(bold=True); cell.fill = PatternFill("solid", fgColor="D9EAF7")
    for table in tables:
        index.append([table["id"], table.get("original_number") or "", table.get("title") or "", " / ".join(table["heading_path"]), table["rows"], table["columns"]])
        ws = wb.create_sheet(table["id"])
        for r, row in enumerate(table["grid"], 1):
            for c, value in enumerate(row, 1):
                if value.startswith("[横向合并延续") or value.startswith("[纵向合并延续"):
                    continue
                cell = ws.cell(r, c, value=value); cell.number_format = "@"; cell.alignment = Alignment(wrap_text=True, vertical="top")
        vertical: dict[tuple[int, int, int], int] = {}
        for merge in table["merges"]:
            if merge["kind"] == "vertical_continue" and merge.get("anchor_row"):
                vertical[(merge["anchor_row"], merge["col"], merge["span"])] = max(merge["row"], vertical.get((merge["anchor_row"], merge["col"], merge["span"]), merge["anchor_row"]))
        vertical_anchors = {(r, c) for r, c, _ in vertical}
        for merge in table["merges"]:
            if merge["kind"] == "horizontal" and merge["span"] > 1 and (merge["row"], merge["col"]) not in vertical_anchors:
                ws.merge_cells(start_row=merge["row"], start_column=merge["col"], end_row=merge["row"], end_column=merge["col"] + merge["span"] - 1)
        for (start_row, start_col, span), end_row in vertical.items():
            ws.merge_cells(start_row=start_row, start_column=start_col, end_row=end_row, end_column=start_col + span - 1)
        for c in range(1, table["columns"] + 1): ws.column_dimensions[get_column_letter(c)].width = 18
        ws.freeze_panes = "A2"
    for c, width in enumerate((12, 14, 45, 45, 10, 10), 1): index.column_dimensions[get_column_letter(c)].width = width
    wb.save(path)


def load_light_state(folder: Path) -> tuple[dict[str, Any], dict[str, Any], dict[str, Any]]:
    state = json.loads((folder / "light_state.json").read_text(encoding="utf-8"))
    mapping = json.loads((folder / "light/document_map.json").read_text(encoding="utf-8"))
    data = json.loads((folder / "light/table_data.json").read_text(encoding="utf-8"))
    return state, mapping, data


def _route_metadata(protocol: Path | None, reference_report: Path | None,
                    raw_data: list[Path]) -> tuple[str, bool, str]:
    route = "protocol_report" if protocol else "reference_report" if reference_report else "single_report"
    raw_enabled = bool(raw_data)
    if protocol and raw_enabled:
        task = "protocol_and_raw_trace"
    elif reference_report and raw_enabled:
        task = "reference_and_raw_trace"
    elif protocol:
        task = "protocol_execution"
    elif reference_report:
        task = "reference_comparison"
    elif raw_enabled:
        task = "raw_data_trace"
    else:
        task = "report_comprehensive"
    return route, raw_enabled, task


def _route_instruction(document_route: str, raw_data_enabled: bool) -> str | None:
    instructions = []
    if document_route == "protocol_report":
        instructions.append("本任务只核验方案要求是否在报告中正确执行和记录，不开展与方案无关的报告全面自审。只有角色和项目能够明确对应的要求冲突才保存为 protocol_deviation；无法唯一映射的预定排除内容不纳入对照，也不写为运行限制。")
    elif document_route == "reference_report":
        instructions.append("本任务只核查参考报告与目标报告之间项目、样品/批次、条件、时间点、单位、数值、表头及结论的复制差异，不开展目标报告全面自审。只有这些键能够唯一对应的明确冲突才保存为 reference_report_difference；无法唯一映射的预定排除内容不写为运行限制，参考报告内部冲突时不替其选边。")
    if raw_data_enabled:
        instructions.append("Excel 模块只核验报告结果、关键计算和相关结论是否可追溯到原始数据，不开展无关的报告全面自审。仅在工作表/结果区、对象键、条件、时间点和单位唯一对应后保存 raw_data_difference；无法唯一映射的预定排除内容不写为运行限制。大型明细先用 any 定位候选行，需要同一行同时命中时用 all，再按行号窗口复核。")
    return " ".join(instructions) or None


def _add_route_context(result: dict[str, Any], state: dict[str, Any]) -> dict[str, Any]:
    result["document_route"] = state.get("document_route", "single_report")
    result["raw_data_enabled"] = bool(state.get("raw_data_enabled", False))
    result["review_task"] = state.get("review_task", "report_comprehensive")
    instruction = _route_instruction(result["document_route"], result["raw_data_enabled"])
    if instruction:
        result["route_instruction"] = instruction
    return result


def open_light(source: Path, owner: str, protocol: Path | None = None, raw_data: list[Path] | None = None,
               inputs_confirmed: bool = False, reference_report: Path | None = None) -> dict[str, Any]:
    raw_data = raw_data or []
    if protocol and reference_report:
        raise ValueError("protocol and reference_report are mutually exclusive")
    document_route, raw_data_enabled, review_task = _route_metadata(protocol, reference_report, raw_data)
    sources = {"report": source, **({"protocol": protocol} if protocol else {}),
               **({"reference_report": reference_report} if reference_report else {}),
               **{f"raw_data_{index}": path for index, path in enumerate(raw_data, 1)}}
    hashes = {role: hashlib.sha256(path.read_bytes()).hexdigest() for role, path in sources.items()}
    if (protocol or reference_report or raw_data) and not inputs_confirmed:
        return {"confirmation_required": True,
                "document_route": document_route, "raw_data_enabled": raw_data_enabled,
                "review_task": review_task,
                "proposed_sources": {role: {"path": str(path), "sha256": hashes[role], "size": path.stat().st_size}
                                     for role, path in sources.items()},
                "instruction": "向用户逐项确认主报告和实际提供的支持来源角色；只有用户明确确认后，才用相同路径和 inputs_confirmed=true 再次调用 lightweight_open。"}
    digest = json.dumps(hashes, sort_keys=True)
    rid = hashlib.sha256(("adqc-v11" + owner + digest).encode()).hexdigest()[:24]
    folder = STORE / rid; folder.mkdir(parents=True, exist_ok=True)
    state_path = folder / "light_state.json"
    if state_path.exists():
        state, mapping, _ = load_light_state(folder)
        requested_mode = os.environ.get("CDMO_CALC_SCANNER_MODE", "candidate").lower()
        state["calculation_mode"] = requested_mode if requested_mode in ("off", "shadow", "candidate") else "candidate"
        _save_light_state(folder, state)
        visible_statistics = dict(mapping["statistics"])
        if state["calculation_mode"] != "candidate": visible_statistics.pop("calculation_candidates", None)
        result = {"run_id": rid, "resumed": True, "artifacts": state["artifacts"], "progress": progress(state), "statistics": visible_statistics,
                  "calculation_mode": state["calculation_mode"], "source_roles": list(state.get("sources", {"report": state["source"]}))}
        if state["calculation_mode"] == "candidate": result["calculation_candidate_count"] = mapping["statistics"].get("calculation_candidates", 0)
        return _add_route_context(result, state)
    started = time.time(); result = preprocess(source, folder / "light")
    supporting = augment_supporting_sources(folder / "light", protocol, raw_data, reference_report) if protocol or reference_report or raw_data else {
        "projects": result["projects"], "statistics": result["statistics"], "artifacts": {}, "limitations": [], "comparison_candidate_count": 0}
    if not (folder / "light/comparison_candidates.json").exists():
        _atomic_json(folder / "light/comparison_candidates.json", [])
        _atomic_json(folder / "light/comparison_coverage.json", [])
    artifacts = {k: v for k, v in result.items() if k in ("report_md", "tables_xlsx", "document_map")}
    artifacts.update(supporting["artifacts"])
    state = {"version": "adqc-11", "owner": owner, "source": str(source), "sha256": hashes["report"],
             "sources": {role: str(path) for role, path in sources.items()}, "hashes": hashes, "opened_at": started,
             "document_route": document_route, "raw_data_enabled": raw_data_enabled,
             "review_task": review_task,
             "projects": {p["project_id"]: {**p, "status": "pending", "saved_at": None,
                 "read_coverage": {"paragraph_spans": [], "table_row_spans": {tid: [] for tid in p.get("table_ids", [])}}}
                 for p in supporting["projects"]},
             "findings": [], "limitations": supporting["limitations"], "calls": 1, "tool_counts": {"lightweight_open": 1}, "model_requests": None, "retries": 0,
             "last_progress_at": time.time(), "calculation_mode": result["calculation_mode"],
             "artifacts": artifacts}
    _atomic_json(state_path, state)
    visible_statistics = dict(supporting["statistics"])
    if result["calculation_mode"] != "candidate": visible_statistics.pop("calculation_candidates", None)
    response = {"run_id": rid, "resumed": False, "artifacts": state["artifacts"], "progress": progress(state), "statistics": visible_statistics,
                "candidate_count": result["candidate_count"], "comparison_candidate_count": supporting["comparison_candidate_count"],
                "calculation_mode": result["calculation_mode"], "source_roles": list(sources),
                "elapsed_seconds": round(time.time() - started, 3),
                "instruction": ("按项目完整读取并完成报告自身的数据—描述—结论核验；完成判断后保存可行动问题或空 findings，然后继续下一项目。"
                                if review_task == "report_comprehensive" else
                                "按当前固定对照任务读取已映射项目；完成该项目的对照判断后保存明确冲突或空 findings，然后继续下一项目。")}
    if result["calculation_mode"] == "candidate": response["calculation_candidate_count"] = result["calculation_candidate_count"]
    return _add_route_context(response, state)


def progress(state: dict[str, Any]) -> dict[str, Any]:
    counts = defaultdict(int)
    for project in state["projects"].values(): counts[project["status"]] += 1
    return {"project_count": len(state["projects"]), "completed_projects": counts["complete"], "blocked_projects": counts["blocked"],
            "pending_projects": counts["pending"], "finding_count": len(state["findings"]), "limitation_count": len(state["limitations"]),
            "finalized": bool(state.get("finalized_at"))}


def _coverage_status(project: dict[str, Any], data: dict[str, Any]) -> dict[str, Any]:
    coverage = project.get("read_coverage", {})
    paragraph_spans = coverage.get("paragraph_spans", [])
    missing_tables = []
    for tid in project.get("table_ids", []):
        total = len(data.get(tid, {}).get("grid", []))
        spans = coverage.get("table_row_spans", {}).get(tid, [])
        if not _span_complete(spans, total):
            missing_tables.append({"table_id": tid, "rows": total, "read_spans": spans})
    return {"paragraphs": {"total": len(project.get("paragraph_ids", [])), "read_spans": paragraph_spans,
                            "complete": _span_complete(paragraph_spans, len(project.get("paragraph_ids", [])))},
            "missing_tables": missing_tables,
            "complete": _span_complete(paragraph_spans, len(project.get("paragraph_ids", []))) and not missing_tables}


def _save_light_state(folder: Path, state: dict[str, Any]) -> None:
    _atomic_json(folder / "light_state.json", state)


def _resolve_raw_role(state: dict[str, Any], requested: str | None) -> str:
    raw_roles = [role for role in state.get("sources", {}) if role.startswith("raw_data_")]
    if not requested and len(raw_roles) == 1:
        return raw_roles[0]
    folded = str(requested or "").strip().strip('"').replace("\\", "/").casefold()
    matches = []
    for role in raw_roles:
        source = Path(state["sources"][role])
        accepted = {role.casefold(), source.name.casefold(), str(source).replace("\\", "/").casefold()}
        try:
            accepted.add(source.resolve().as_posix().casefold())
        except OSError:
            pass
        if folded in accepted:
            matches.append(role)
    if len(matches) == 1:
        return matches[0]
    choices = "；".join(f"{role} ({Path(state['sources'][role]).name})" for role in raw_roles)
    if len(matches) > 1:
        raise ValueError("raw_source is ambiguous; select one registered source: " + choices)
    raise ValueError("Select raw_source by alias, registered filename, or registered path: " + choices)


def read_light(folder: Path, args: dict[str, Any]) -> dict[str, Any]:
    state, mapping, data = load_light_state(folder)
    para = {p["id"]: p for p in mapping["paragraphs"]}; tables = {t["id"]: t for t in mapping["tables"]}
    if args.get("raw_sheet") or args.get("raw_terms") or args.get("raw_row_start"):
        if not state.get("raw_data_enabled"):
            raise ValueError("This run has no Excel raw-data source")
        requested_role = _resolve_raw_role(state, args.get("raw_source"))
        if not args.get("raw_sheet"):
            raise ValueError("raw_sheet is required for a raw-data detail query")
        if args.get("raw_row_start") is not None:
            result = excel_source.read_row_window(Path(state["sources"][requested_role]), args["raw_sheet"],
                                                  args["raw_row_start"], args.get("raw_limit", 40))
        else:
            result = excel_source.query_rows(Path(state["sources"][requested_role]), args["raw_sheet"],
                                             args.get("raw_terms", []), args.get("raw_limit", 40),
                                             args.get("raw_match_mode", "any"), args.get("raw_context_rows", 0))
        result["raw_source"] = requested_role
        result["raw_sources"] = [{"alias": role, "filename": Path(state["sources"][role]).name}
                                 for role in state.get("sources", {}) if role.startswith("raw_data_")]
        result["workbook_inventory"] = next((item for item in mapping.get("raw_workbook_inventory", [])
                                               if item.get("source_role") == requested_role), None)
        return _add_route_context(result, state)
    if args.get("complete_document"):
        if not mapping["context_budget"]["complete_document_fits"]:
            raise ValueError("Complete document exceeds calculated input budget; read global context then projects")
        for project_id, project in state["projects"].items():
            project["read_coverage"]["paragraph_spans"] = [[0, len(project.get("paragraph_ids", []))]] if project.get("paragraph_ids") else []
            for tid in project.get("table_ids", []):
                project["read_coverage"]["table_row_spans"][tid] = [[0, len(data[tid]["grid"])]] if data[tid]["grid"] else []
        _save_light_state(folder, state)
        result = {"report_markdown": (folder / "light/report.md").read_text(encoding="utf-8"),
                  "context_budget": mapping["context_budget"], "coverage": "all source paragraphs and table rows delivered",
                  "progress": progress(state)}
        if state.get("calculation_mode") == "candidate" and state.get("review_task") == "report_comprehensive":
            result["calculation_candidates"] = json.loads((folder / "light/calculation_candidates.json").read_text(encoding="utf-8"))
        return _add_route_context(result, state)
    if args.get("global_context"):
        ids = mapping["global_context_paragraph_ids"]
        for pid in ids:
            owner = state["projects"].get(para[pid]["project_id"])
            if owner:
                index = owner["paragraph_ids"].index(pid)
                owner["read_coverage"]["paragraph_spans"] = _merge_spans(owner["read_coverage"]["paragraph_spans"], index, index + 1)
        _save_light_state(folder, state)
        return _add_route_context({"global_context": [para[i] for i in ids], "project_index": [
                    {"project_id": value["project_id"], "kind": value.get("kind", "assay"),
                     "paragraph_count": len(value.get("paragraph_ids", [])), "table_ids": value.get("table_ids", []),
                     "linked_table_ids": value.get("global_table_ids", [])}
                    for value in mapping["projects"]],
                "supporting_sources": mapping.get("supporting_sources", {}),
                "raw_workbook_inventory": mapping.get("raw_workbook_inventory", []),
                "comparison_gap_summary": mapping.get("comparison_gap_summary", {}),
                "cross_source_relations": mapping.get("cross_source_relations", [])[:30],
                "context_budget": mapping["context_budget"], "recommended_read": "complete_document" if mapping["context_budget"]["complete_document_fits"] else "project", "progress": progress(state)}, state)
    project_id = args.get("project_id")
    table_filter = args.get("table_id")
    if table_filter and not project_id:
        matches = [pid for pid, value in state["projects"].items() if table_filter in value.get("table_ids", [])]
        if not matches:
            matches = [pid for pid, value in state["projects"].items() if table_filter in value.get("linked_table_ids", [])]
        if len(matches) != 1:
            raise ValueError(f"Unknown or ambiguous table_id {table_filter}; use lightweight_read with global_context=true")
        project_id = matches[0]
    if project_id not in state["projects"]: raise ValueError("Unknown project_id; use lightweight_read with global_context=true")
    project = state["projects"][project_id]
    paragraph_offset = max(0, int(args.get("paragraph_offset", 0)))
    paragraph_limit = min(200, max(1, int(args.get("paragraph_limit", 80))))
    paragraph_end = min(len(project["paragraph_ids"]), paragraph_offset + paragraph_limit)
    # A standalone table read is deliberately table-only. Project reads page paragraphs independently.
    selected_para = [] if table_filter and not args.get("include_paragraphs") else [para[i] for i in project["paragraph_ids"][paragraph_offset:paragraph_end]]
    if selected_para:
        project["read_coverage"]["paragraph_spans"] = _merge_spans(project["read_coverage"]["paragraph_spans"], paragraph_offset, paragraph_end)
    selected_tables = []
    row_offset = max(0, int(args.get("row_offset", 0))); row_limit = min(80, max(1, int(args.get("row_limit", 30))))
    available_table_ids = project.get("table_ids", [])
    if table_filter:
        available_table_ids = list(dict.fromkeys(available_table_ids + project.get("linked_table_ids", [])))
    for tid in available_table_ids:
        if table_filter and tid != table_filter: continue
        grid = data[tid]["grid"]; end = min(len(grid), row_offset + row_limit)
        # Every batch carries the first three rows as header candidates and the final footnote rows.
        header_count = int(tables[tid].get("header_row_count", infer_header_row_count(grid)))
        footnote_indices = [i-1 for i in tables[tid].get("footnote_row_numbers", []) if 1 <= i <= len(grid)]
        rows = list(dict.fromkeys(list(range(header_count)) + list(range(row_offset, end)) + footnote_indices))
        selected_tables.append({**tables[tid], "rows_data": [{"row": i+1, "values": grid[i]} for i in rows], "profile": data[tid]["profile"],
                                "row_offset": row_offset, "next_row_offset": end if end < len(grid) else None, "footnotes": data[tid]["footnotes"]})
        spans = project["read_coverage"]["table_row_spans"].setdefault(tid, [])
        project["read_coverage"]["table_row_spans"][tid] = _merge_spans(spans, row_offset, end)
    selected_para_ids = {p["id"] for p in selected_para}
    selected_table_ids = {t["id"] for t in selected_tables}
    relations = []
    if args.get("include_relations", True):
        relations = [r for r in mapping["relations"] if r["claim_id"] in selected_para_ids or any(c["table_id"] in selected_table_ids for c in r["candidates"])]
        relations = [{**r, "candidates": r["candidates"][:3]} for r in relations[:20]]
    candidates = []
    if state.get("review_task") == "report_comprehensive":
        candidates = json.loads((folder / "light/candidates.json").read_text(encoding="utf-8"))
    comparison_path = folder / "light/comparison_candidates.json"
    if comparison_path.exists():
        candidates += json.loads(comparison_path.read_text(encoding="utf-8"))
    candidates = [c for c in candidates if c.get("claim_id") in selected_para_ids or any(t in selected_table_ids for t in c.get("table_ids", []))]
    calculation_candidates = []
    if state.get("calculation_mode") == "candidate" and state.get("review_task") in ("report_comprehensive", "raw_data_trace", "protocol_and_raw_trace", "reference_and_raw_trace"):
        calculation_candidates = json.loads((folder / "light/calculation_candidates.json").read_text(encoding="utf-8"))
        calculation_candidates = [c for c in calculation_candidates if c["project_id"] == project_id and (not selected_table_ids or any(t in selected_table_ids for t in c["table_ids"]))]
    project_calculation_coverage = []
    if state.get("calculation_mode") == "candidate" and state.get("review_task") in ("report_comprehensive", "raw_data_trace", "protocol_and_raw_trace", "reference_and_raw_trace"):
        calculation_coverage = json.loads((folder / "light/calculation_coverage.json").read_text(encoding="utf-8"))
        project_calculation_coverage = [x for x in calculation_coverage if x["project_id"] == project_id]
    cross_source_relations = [relation for relation in mapping.get("cross_source_relations", [])
                              if relation.get("report_project_id") == project_id
                              or relation.get("source_table_id") in selected_table_ids
                              or any(tid in selected_table_ids for tid in relation.get("table_ids", []))]
    comparison_coverage = [item for item in mapping.get("comparison_coverage", [])
                           if item.get("raw_table_id") in selected_table_ids or item.get("report_table_id") in selected_table_ids]
    _save_light_state(folder, state)
    instruction = ("完成本项目报告自身的表格—正文—结论判断；候选必须结合原始行、表头、单位、条件、脚注和版本确认，没有候选不等于已完成审核。"
                   if state.get("review_task") == "report_comprehensive" else
                   "只完成当前固定对照任务；结合双方原始内容、表头、对象、条件、时间点、单位和脚注判断。无法唯一映射的预定排除内容不写为问题或运行限制，也不扩展读取无关章节；只有本应完成却因技术原因未完成的范围才记录限制。")
    return _add_route_context({"project": project, "paragraphs": selected_para, "tables": selected_tables, "relations": relations, "deterministic_candidates": candidates,
            "calculation_candidates": calculation_candidates, "calculation_coverage": project_calculation_coverage,
            "cross_source_relations": cross_source_relations, "comparison_coverage": comparison_coverage,
            "paragraph_offset": paragraph_offset, "next_paragraph_offset": paragraph_end if paragraph_end < len(project["paragraph_ids"]) else None,
            "coverage": _coverage_status(project, data),
            "instruction": instruction}, state)


def compute_light(folder: Path, args: dict[str, Any]) -> dict[str, Any]:
    _, mapping, data = load_light_state(folder); table_ids = {t["id"] for t in mapping["tables"]}
    operations = args.get("operations", [])
    if not operations or len(operations) > 50: raise ValueError("Provide 1-50 operations")
    results = []
    for index, op in enumerate(operations, 1):
        operation = op.get("operation"); refs = op.get("cells", [])
        if not refs: raise ValueError(f"operations[{index}].cells is empty")
        values = []
        for ref in refs:
            tid, row, col = ref.get("table_id"), int(ref.get("row", 0)), int(ref.get("column", 0))
            if tid not in table_ids: raise ValueError(f"Unknown table_id {tid}")
            grid = data[tid]["grid"]
            if row < 1 or row > len(grid) or col < 1 or col > len(grid[row-1]): raise ValueError(f"Cell out of range: {tid} R{row}C{col}")
            raw = grid[row-1][col-1]; parsed = _number(raw)
            if not parsed: raise ValueError(f"Non-numeric cell: {tid} R{row}C{col}={raw!r}")
            values.append({"ref": {"table_id": tid, "row": row, "column": col}, "raw": raw, "value": parsed[0], "unit": parsed[1]})
        nums = [x["value"] for x in values]
        if operation == "difference": value = nums[-1] - nums[0]
        elif operation == "absolute_difference": value = abs(nums[-1] - nums[0])
        elif operation == "relative_change": value = None if nums[0] == 0 else (nums[-1] - nums[0]) / abs(nums[0])
        elif operation == "ratio": value = nums[0] / nums[1] if len(nums) == 2 and nums[1] != 0 else None
        elif operation == "rrt": value = nums[0] / nums[1] if len(nums) == 2 and nums[1] != 0 else None
        elif operation == "mean": value = sum(nums) / Decimal(len(nums))
        elif operation in ("sd_sample", "sd_population", "rsd_sample", "rsd_population"):
            if len(nums) < (2 if "sample" in operation else 1): raise ValueError(f"{operation} has insufficient observations")
            mean = sum(nums) / Decimal(len(nums)); divisor = len(nums)-1 if "sample" in operation else len(nums)
            sd = (sum((v-mean)**2 for v in nums) / Decimal(divisor)).sqrt()
            value = sd if operation.startswith("sd_") else (None if mean == 0 else sd / abs(mean) * Decimal(100))
        elif operation == "min": value = min(nums)
        elif operation == "max": value = max(nums)
        elif operation == "range": value = max(nums) - min(nums)
        else: raise ValueError(f"Unsupported operation {operation}; supported: difference, absolute_difference, relative_change, ratio, rrt, mean, sd_sample, sd_population, rsd_sample, rsd_population, min, max, range")
        results.append({"operation": operation, "cells": [{**x["ref"], "raw": x["raw"], "unit": x["unit"]} for x in values], "result": None if value is None else str(value), "convention": operation})
    return {"results": results, "note": "Values were read directly from parsed table_data.json; no model transcription or spreadsheet formula execution."}


def save_light(folder: Path, args: dict[str, Any]) -> dict[str, Any]:
    batch = args.get("items")
    if batch:
        if len(batch) > 12:
            project_ids = [str(item.get("project_id", "<missing>")) for item in batch]
            raise ValueError("At most 12 review-unit checkpoints are allowed; received " +
                             str(len(batch)) + ": " + "；".join(project_ids))
        results = [save_light(folder, item) for item in batch]
        state, _, _ = load_light_state(folder)
        return {"saved_units": len(results),
                "saved_findings": sum(result.get("saved_findings", 0) for result in results),
                "duplicate_findings_skipped": sum(result.get("duplicate_findings_skipped", 0) for result in results),
                "not_ready": [result for result in results if result.get("status") == "not_ready"],
                "next_project_id": next((pid for pid, value in state["projects"].items() if value["status"] == "pending"), None),
                "progress": progress(state), "checkpoint": str(folder / "light_state.json")}
    if batch == [] and not args.get("project_id"):
        raise ValueError("Empty items requires a top-level project_id and status for a single-project checkpoint")
    state, mapping, data = load_light_state(folder); project_id = args.get("project_id")
    if project_id not in state["projects"]:
        raise ValueError(f"Unknown project_id {project_id!r}; available: " + "；".join(state["projects"]))
    status = args.get("status")
    if status not in ("complete", "blocked"): raise ValueError("status must be complete or blocked")
    if status == "blocked" and not args.get("limitations"):
        raise ValueError("Blocked project requires a concrete limitation")
    was_complete = state["projects"][project_id]["status"] == "complete"
    if status == "complete" and project_id != "GLOBAL_CROSS_CHECK":
        coverage = _coverage_status(state["projects"][project_id], data)
        if not coverage["complete"]:
            return {"status": "not_ready", "reason": "PROJECT_NOT_FULLY_READ", "project_id": project_id,
                    "coverage": coverage, "next_step": "Continue lightweight_read with the returned cursors, then save this project again; or save blocked with a concrete limitation.",
                    "progress": progress(state)}
    if status == "complete" and project_id == "GLOBAL_CROSS_CHECK":
        pending = [pid for pid, value in state["projects"].items() if pid != project_id and value["status"] == "pending"]
        if pending:
            return {"status": "not_ready", "reason": "GLOBAL_CROSS_CHECK_NOT_READY", "project_id": project_id,
                    "pending_project_ids": pending, "next_project_id": pending[0],
                    "next_step": "Complete the returned pending project before saving the global cross-check.",
                    "progress": progress(state)}
        coverage = _coverage_status(state["projects"][project_id], data)
        if not coverage["complete"]:
            return {"status": "not_ready", "reason": "GLOBAL_CROSS_CHECK_NOT_FULLY_READ", "project_id": project_id,
                    "coverage": coverage, "next_step": "Read the remaining global paragraphs, then save again.",
                    "progress": progress(state)}
    findings = args.get("findings", [])
    existing = {(f["classification"], str(f["location"]), f["original_text"], f["mismatch"]) for f in state["findings"]}
    candidate_items = []
    if state.get("review_task") == "report_comprehensive":
        candidate_items = json.loads((folder / "light/candidates.json").read_text(encoding="utf-8"))
    comparison_path = folder / "light/comparison_candidates.json"
    if comparison_path.exists():
        candidate_items += json.loads(comparison_path.read_text(encoding="utf-8"))
    if state.get("calculation_mode") == "candidate":
        candidate_items += json.loads((folder / "light/calculation_candidates.json").read_text(encoding="utf-8"))
    candidates = {c["candidate_id"]: c for c in candidate_items}
    source_nodes = mapping["paragraphs"] + mapping.get("table_claims", [])
    saved_count = 0
    for item in findings:
        if item.get("classification") not in ("confirmed_issue", "actionable_confirmation"): raise ValueError("Only confirmed_issue or actionable_confirmation may be saved")
        if item.get("issue_type") in ("protocol_deviation", "reference_report_difference", "raw_data_difference") and item["classification"] != "confirmed_issue":
            raise ValueError("Cross-source findings require a uniquely mapped confirmed conflict; ambiguous mappings belong only in the aggregated unfinished scope")
        if not item.get("original_text") or not item.get("mismatch") or not item.get("suggestion"):
            raise ValueError("Finding requires original_text, mismatch and suggestion")
        candidate = candidates.get(item.get("candidate_id"))
        if candidate:
            item.setdefault("location", candidate["location"])
            item.setdefault("data_or_calculation", json.dumps(candidate.get("calculation", {}), ensure_ascii=False))
            item.setdefault("related_table_ids", candidate.get("table_ids", []))
            item.setdefault("related_locations", candidate.get("related_locations", []))
            item.setdefault("issue_type", "raw_data_difference" if str(candidate.get("kind", "")).startswith("raw_data_") else "report_internal")
        if not item.get("location"):
            matches = [node["location"] for node in source_nodes if node.get("text") == item["original_text"]]
            if matches: item["location"] = matches[0] if len(matches)==1 else matches
        if not item.get("location"):
            raise ValueError("Original text was not found uniquely enough to auto-attach a source location; provide candidate_id or exact source text")
        if item["classification"] == "confirmed_issue" and item.get("severity") not in ("major", "minor"):
            raise ValueError("Confirmed issue requires severity major or minor")
        if item.get("severity") == "major" and not item.get("impact_reason"):
            raise ValueError("Major issue requires a concrete impact_reason")
        signature = (item["classification"], str(item["location"]), item["original_text"], item["mismatch"])
        if signature in existing:
            continue
        item["id"] = f"F{len(state['findings'])+1:04d}"; item["project_id"] = project_id; item["saved_at"] = time.time()
        state["findings"].append(item)
        existing.add(signature); saved_count += 1
    existing_limitations = {(item.get("scope"), item.get("reason"), item.get("project_id")) for item in state["limitations"]}
    saved_limitations = 0
    for limitation in args.get("limitations", []):
        if not limitation.get("scope") or not limitation.get("reason"): raise ValueError("Limitation requires scope and reason")
        signature = (limitation["scope"], limitation["reason"], project_id)
        if signature not in existing_limitations:
            state["limitations"].append({**limitation, "project_id": project_id})
            existing_limitations.add(signature); saved_limitations += 1
    project = state["projects"][project_id]; project["status"] = status; project["saved_at"] = time.time()
    state["last_progress_at"] = time.time(); state.setdefault("first_project_saved_at", time.time()); state.pop("finalized_at", None)
    _atomic_json(folder / "light_state.json", state)
    render_light(folder, state)
    next_project_id = next((pid for pid, value in state["projects"].items() if value["status"] == "pending"), None)
    return {"saved_findings": saved_count, "duplicate_findings_skipped": len(findings)-saved_count,
            "saved_limitations": saved_limitations,
            "already_complete": was_complete and status == "complete" and saved_count == 0 and saved_limitations == 0,
            "next_project_id": next_project_id, "progress": progress(state), "checkpoint": str(folder / "light_state.json")}


def record_tool_call(folder: Path, name: str) -> None:
    state = json.loads((folder / "light_state.json").read_text(encoding="utf-8"))
    state["calls"] = int(state.get("calls", 0)) + 1
    state.setdefault("tool_counts", {})[name] = state.setdefault("tool_counts", {}).get(name, 0) + 1
    _atomic_json(folder / "light_state.json", state)


def render_light(folder: Path, state: dict[str, Any]) -> None:
    def e(value: Any) -> str: return html.escape(str(value or ""))
    confirmed = [f for f in state["findings"] if f["classification"] == "confirmed_issue"]
    confirm = [f for f in state["findings"] if f["classification"] == "actionable_confirmation"]
    def cards(items: list[dict[str, Any]]) -> str:
        return "".join(f"<article><h3>{e(x['id'])} · {e(x.get('severity','待确认'))} · {e(x.get('issue_type','未分类'))}</h3><p><b>位置：</b>{e(x['location'])}</p><p><b>关联位置：</b>{e(x.get('related_locations'))}</p><p><b>原文：</b>{e(x['original_text'])}</p><p><b>数据/计算：</b>{e(x.get('data_or_calculation'))}</p><p><b>不匹配：</b>{e(x['mismatch'])}</p><p><b>建议：</b>{e(x['suggestion'])}</p><p><b>影响依据：</b>{e(x.get('impact_reason'))}</p></article>" for x in items) or "<p>无。</p>"
    pending = [p["project_id"] for p in state["projects"].values() if p["status"] != "complete"]
    limitations = state["limitations"] + ([{"scope": "未完成审核单元", "reason": "；".join(pending)}] if pending else [])
    if state.get("calculation_mode") == "candidate":
        recorded = {f.get("candidate_id") for f in state["findings"]}
        candidates_path = folder / "light/calculation_candidates.json"
        candidates = json.loads(candidates_path.read_text(encoding="utf-8")) if candidates_path.exists() else []
        awaiting = [c for c in candidates if c["candidate_id"] not in recorded and c.get("project_id") in pending]
        for candidate in awaiting:
            calculation = candidate.get("calculation", {})
            limitations.append({"scope": f"待模型核验的程序计算候选 {candidate['candidate_id']}",
                                "reason": f"位置 {candidate['location']}；原始数据：{candidate.get('original_text','')}；复算：{json.dumps(calculation, ensure_ascii=False)}"})
    source_text = "；".join(f"{role}={path}" for role, path in state.get("sources", {"report": state["source"]}).items())
    body = f"""<!doctype html><meta charset='utf-8'><title>ADQC报告数据溯源审核结果</title><style>body{{font-family:Arial,'Microsoft YaHei';max-width:1050px;margin:32px auto;color:#172033}}article{{border:1px solid #ccd5df;border-radius:8px;padding:14px;margin:12px 0}}h1,h2{{color:#123d66}}code{{white-space:pre-wrap}}</style><h1>ADQC报告数据溯源审核结果</h1><p>来源：{e(source_text)}</p><h2>已确认问题（{len(confirmed)}）</h2>{cards(confirmed)}<h2>值得采取行动的待确认事项（{len(confirm)}）</h2>{cards(confirm)}<h2>未完成或不支持范围（{len(limitations)}）</h2>{''.join(f'<article><b>{e(x["scope"])}</b><p>{e(x["reason"])}</p></article>' for x in limitations) or '<p>无。</p>'}"""
    (folder / "review.html").write_text(body, encoding="utf-8")
    md = ["# ADQC报告数据溯源审核结果", "", f"来源：{source_text}", "", f"## 已确认问题（{len(confirmed)}）", ""]
    for group, items in (("confirmed", confirmed), ("confirmation", confirm)):
        if group == "confirmation": md += [f"## 值得采取行动的待确认事项（{len(items)}）", ""]
        for x in items: md += [f"### {x['id']} · {x.get('severity','待确认')} · {x.get('issue_type','未分类')}", "", f"- 位置：{x['location']}", f"- 关联位置：{x.get('related_locations','')}", f"- 原文：{x['original_text']}", f"- 数据/计算：{x.get('data_or_calculation','')}", f"- 不匹配：{x['mismatch']}", f"- 修改建议：{x['suggestion']}", f"- 影响依据：{x.get('impact_reason','')}", ""]
    md += [f"## 未完成或不支持范围（{len(limitations)}）", ""] + [f"- {x['scope']}：{x['reason']}" for x in limitations]
    (folder / "review.md").write_text("\n".join(md), encoding="utf-8")


def _light_result(folder: Path, state: dict[str, Any]) -> dict[str, Any]:
    p = progress(state); status = "complete" if p["pending_projects"] == 0 and p["blocked_projects"] == 0 else "partial"
    confirmed = [item for item in state["findings"] if item["classification"] == "confirmed_issue"]
    actionable = [item for item in state["findings"] if item["classification"] == "actionable_confirmation"]
    major = [item for item in confirmed if item.get("severity") == "major"]
    minor = [item for item in confirmed if item.get("severity") == "minor"]
    priority = major + minor + actionable
    final_summary = {
        "confirmed_issues": len(confirmed), "major": len(major), "minor": len(minor),
        "actionable_confirmations": len(actionable), "limitations": len(state["limitations"]),
        "priority_findings": [{key: item.get(key, "") for key in
            ("id", "classification", "issue_type", "severity", "location", "mismatch", "suggestion", "impact_reason")}
            for item in priority[:6]],
    }
    metrics = {"status": status, **p, "elapsed_seconds": round(time.time()-state["opened_at"], 3),
               "first_project_seconds": round(state["first_project_saved_at"]-state["opened_at"],3) if state.get("first_project_saved_at") else None,
               "tool_calls": state["calls"], "tool_counts": state.get("tool_counts", {}),
               "model_requests": state.get("model_requests"), "retries": state.get("retries"), "unfinished_projects": [x["project_id"] for x in state["projects"].values() if x["status"] != "complete"]}
    _atomic_json(folder / "light_metrics.json", metrics)
    return {**metrics, "final_summary": final_summary, "html_path": str(folder / "review.html"), "markdown_path": str(folder / "review.md"), "artifacts": state["artifacts"]}


def snapshot_light(folder: Path) -> dict[str, Any]:
    state, _, _ = load_light_state(folder)
    render_light(folder, state)
    return _light_result(folder, state)


def finalize_light(folder: Path) -> dict[str, Any]:
    state, _, _ = load_light_state(folder)
    pending = [item["project_id"] for item in state["projects"].values() if item["status"] == "pending"]
    if pending:
        return {"status": "not_ready", "reason": "FINALIZE_BLOCKED", "pending_project_ids": pending,
                "next_project_id": pending[0], "next_step": "Read, judge and save the returned pending project, then call lightweight_finalize again.",
                "progress": progress(state)}
    state["finalized_at"] = time.time(); _save_light_state(folder, state); render_light(folder, state)
    return _light_result(folder, state)
