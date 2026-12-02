#!/usr/bin/env python3
"""Extract a DOCX into a provider-neutral, evidence-addressable JSON document.

The script intentionally does not call an LLM. Evidence IDs are derived from
document order so a later renderer can reopen the same DOCX and anchor comments.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import re
import shutil
import sys
import zipfile
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Iterable

try:
    import docx
    from docx import Document
    from docx.oxml.ns import qn
    from docx.table import Table, _Cell
    from docx.text.paragraph import Paragraph
except ImportError as exc:  # pragma: no cover - dependency error path
    raise SystemExit("python-docx>=1.2.0 is required: pip install -r requirements.txt") from exc

try:
    from PIL import Image
except ImportError:  # Pillow is optional
    Image = None


SCHEMA_VERSION = "2.0"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
HEADING_RE = re.compile(r"^(?:heading|标题)\s*([1-9])$", re.IGNORECASE)
CN_HEADING_RE = re.compile(r"^([一二三四五六七八九])级标题$")
CN_HEADING_LEVELS = {value: index for index, value in enumerate("一二三四五六七八九", 1)}
SCOPE_HEADING_RE = re.compile(
    r"目的|范围|摘要|结论|可接受标准|接受标准|purpose|scope|abstract|summary|conclusion|acceptance",
    re.IGNORECASE,
)


def compact(text: str) -> str:
    return re.sub(r"[\t\r\n ]+", " ", text or "").strip()


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def heading_level(paragraph: Paragraph) -> int | None:
    style_name = paragraph.style.name if paragraph.style else ""
    match = HEADING_RE.match(style_name.strip())
    if match:
        return int(match.group(1))
    chinese = CN_HEADING_RE.match(style_name.strip())
    if chinese:
        return CN_HEADING_LEVELS[chinese.group(1)]
    ppr = paragraph._p.pPr
    if ppr is not None and ppr.outlineLvl is not None:
        try:
            value = int(ppr.outlineLvl.val)
            if 0 <= value <= 8:
                return value + 1
        except (TypeError, ValueError):
            pass
    return None


def _paragraph_text(paragraph: Paragraph) -> tuple[str, str, str]:
    result = {"visible": [], "deleted": [], "inserted": []}
    tags = {qn(f"w:{text}") for text in ("t", "delText", "tab", "br", "cr")}
    choice_tag, fallback_tag = (f"{{{MC}}}{v}" for v in ("Choice", "Fallback"))
    for node in paragraph._p.iter():
        if node.tag not in tags:
            continue
        parents = list(node.iterancestors())
        if any(parent.tag in {choice_tag, fallback_tag} and
               parent is not next((c for c in parent.getparent() if c.tag == choice_tag),
                                  next((c for c in parent.getparent() if c.tag == fallback_tag), None))
               for parent in parents):
            continue
        names = {p.tag for p in parents}
        kind = ("deleted" if node.tag == qn("w:delText") or names & {qn("w:del"), qn("w:moveFrom")} else
                "inserted" if names & {qn("w:ins"), qn("w:moveTo")} else "visible")
        value = node.text or "" if node.tag in {qn("w:t"), qn("w:delText")} else " "
        result[kind].append(value)
    return tuple(compact("".join(result[k])) for k in ("visible", "deleted", "inserted"))


def paragraph_raw_text(paragraph: Paragraph) -> tuple[str, str]:
    visible, deleted, _ = _paragraph_text(paragraph)
    return visible, deleted


def paragraph_comment_ids(paragraph: Paragraph) -> list[int]:
    ids: set[int] = set()
    for xpath in (".//w:commentRangeStart", ".//w:commentReference"):
        for node in paragraph._p.xpath(xpath):
            raw = node.get(qn("w:id"))
            if raw is not None:
                try:
                    ids.add(int(raw))
                except ValueError:
                    continue
    return sorted(ids)


def paragraph_image_refs(paragraph: Paragraph) -> list[str]:
    refs: list[str] = []
    for blip in paragraph._p.xpath(".//a:blip"):
        rid = blip.get(qn("r:embed")) or blip.get(qn("r:link"))
        if rid and rid not in refs:
            refs.append(rid)
    return refs


def paragraph_revision_flags(paragraph: Paragraph) -> dict[str, bool]:
    return {
        "has_insertions": bool(paragraph._p.xpath(".//w:ins")),
        "has_deletions": bool(paragraph._p.xpath(".//w:del")),
    }


def paragraph_to_evidence(
    paragraph: Paragraph,
    evidence_id: str,
    location: dict[str, Any],
    heading_path: list[str],
    annotatable: bool = True,
) -> dict[str, Any]:
    text, deleted_text, inserted_text = _paragraph_text(paragraph)
    runs = []
    for index, run in enumerate(paragraph.runs, start=1):
        run_text = compact(run.text)
        if run_text:
            runs.append({"run_index": index, "text": run_text})
    level = heading_level(paragraph)
    return {
        "evidence_id": evidence_id,
        "kind": "paragraph",
        "text": text,
        "deleted_text": deleted_text,
        "inserted_text": inserted_text,
        "style": paragraph.style.name if paragraph.style else "",
        "heading_level": level,
        "heading_path": list(heading_path),
        "location": location,
        "runs": runs,
        "existing_comment_ids": paragraph_comment_ids(paragraph),
        "image_relationship_ids": paragraph_image_refs(paragraph),
        "revision_flags": paragraph_revision_flags(paragraph),
        "annotatable": annotatable,
    }


def iter_body_blocks(document) -> Iterable[Paragraph | Table]:
    for child in document.element.body.iterchildren():
        if child.tag == qn("w:p"):
            yield Paragraph(child, document)
        elif child.tag == qn("w:tbl"):
            yield Table(child, document)


def _extract_table(table, table_id, location, heading_path, *, index=None, annotatable=True):
    record = {"kind": "table", "table_id": table_id, "heading_path": list(heading_path), "rows": [],
              **({"block_index": location["block_index"]} if "block_index" in location else {})}
    nested = []
    evidence = []
    for row_index, tr in enumerate(table._tbl.tr_lst, start=1):
        row = {"row_index": row_index, "cells": []}
        col_cursor = tr.grid_before + 1
        for cell_index, tc in enumerate(tr.tc_lst, start=1):
            cell = _Cell(tc, table)
            try:
                grid_span = tc.grid_span
            except (TypeError, ValueError):
                grid_span = 1
            vmerge = tc.vMerge
            current = {"cell_index": cell_index, "col_start": col_cursor, "col_span": grid_span,
                       "vertical_merge": vmerge, "paragraph_evidence_ids": []}
            row["cells"].append(current)
            cell_id = f"{table_id}-r{row_index:04d}-c{col_cursor:04d}"
            cell_location = {**location, "table_id": table_id, "row_index": row_index,
                             "cell_index": cell_index, "col_start": col_cursor}
            if index is not None:
                cell_location["table_index"] = index
            para_index = nested_index = 0
            for child in cell.iter_inner_content():
                if isinstance(child, Paragraph):
                    para_index += 1
                    evidence_id = f"{cell_id}-p{para_index:03d}"
                    evidence.append(paragraph_to_evidence(child, evidence_id,
                                    {**cell_location, "paragraph_index": para_index}, heading_path,
                                    annotatable=annotatable))
                    current["paragraph_evidence_ids"].append(evidence_id)
                else:
                    nested_index += 1
                    sub_id = f"{cell_id}-t{nested_index:03d}"
                    current.setdefault("nested_table_ids", []).append(sub_id)
                    children, paragraphs = _extract_table(child, sub_id,
                        {**location, "parent_cell": cell_id}, heading_path, annotatable=annotatable)
                    nested.extend(children)
                    evidence.extend(paragraphs)
            col_cursor += grid_span
        record["rows"].append(row)
    return [record, *nested], evidence


def extract_body(document) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    elements: list[dict[str, Any]] = []
    evidence: list[dict[str, Any]] = []
    heading_stack: list[tuple[int, str]] = []
    body_paragraph_index = table_index = 0

    for block_index, block in enumerate(iter_body_blocks(document), start=1):
        if isinstance(block, Paragraph):
            body_paragraph_index += 1
            level = heading_level(block)
            text, _ = paragraph_raw_text(block)
            if level and text:
                while heading_stack and heading_stack[-1][0] >= level:
                    heading_stack.pop()
                heading_stack.append((level, text))
            evidence_id = f"p-{body_paragraph_index:06d}"
            item = paragraph_to_evidence(
                block, evidence_id,
                {"container": "body", "block_index": block_index, "paragraph_index": body_paragraph_index},
                [value for _, value in heading_stack],
            )
            evidence.append(item)
            elements.append({"kind": "paragraph", "evidence_id": evidence_id})
        else:
            table_index += 1
            tables, paragraphs = _extract_table(block, f"tbl-{table_index:04d}",
                {"container": "table_cell", "block_index": block_index}, [value for _, value in heading_stack],
                index=table_index)
            elements.extend(tables)
            evidence.extend(paragraphs)
    return elements, evidence


def extract_header_footer(document) -> list[dict[str, Any]]:
    evidence: list[dict[str, Any]] = []
    seen_parts: set[str] = set()
    for section_index, section in enumerate(document.sections, start=1):
        for container_name in ("header", "footer", "first_page_header", "first_page_footer", "even_page_header", "even_page_footer"):
            container = getattr(section, container_name)
            if container.is_linked_to_previous:
                continue
            part_name = str(container.part.partname)
            if part_name in seen_parts:
                continue
            seen_parts.add(part_name)
            prefix = f"{container_name}-s{section_index:03d}"
            location = {"container": container_name, "section_index": section_index}
            for para_index, paragraph in enumerate(container.paragraphs, start=1):
                evidence.append(paragraph_to_evidence(paragraph, f"{prefix}-p{para_index:04d}",
                    {**location, "paragraph_index": para_index}, [], annotatable=False))
            for table_index, table in enumerate(container.tables, start=1):
                _, paragraphs = _extract_table(table, f"{prefix}-t{table_index:04d}", location, [],
                                               index=table_index, annotatable=False)
                evidence.extend(paragraphs)
    return evidence


def extract_comments(document) -> list[dict[str, Any]]:
    comments: list[dict[str, Any]] = []
    if not hasattr(document, "comments"):
        return comments
    for comment in document.comments:
        timestamp = getattr(comment, "timestamp", None)
        comments.append(
            {
                "comment_id": int(comment.comment_id),
                "author": comment.author,
                "initials": comment.initials,
                "timestamp": timestamp.isoformat() if timestamp else None,
                "text": compact(comment.text),
            }
        )
    return comments


def extract_media(docx_path: Path, output_dir: Path, document) -> list[dict[str, Any]]:
    media_dir = output_dir / "media"
    media_dir.mkdir(parents=True, exist_ok=True)
    rel_by_target: dict[str, list[str]] = {}
    for rel_id, rel in document.part.rels.items():
        if "image" in rel.reltype:
            target = Path(rel.target_ref).name
            rel_by_target.setdefault(target, []).append(rel_id)

    records: list[dict[str, Any]] = []
    with zipfile.ZipFile(docx_path) as package:
        for member in sorted(name for name in package.namelist() if name.startswith("word/media/")):
            filename = Path(member).name
            target = media_dir / filename
            with package.open(member) as source, target.open("wb") as destination:
                shutil.copyfileobj(source, destination)
            width = height = None
            if Image is not None:
                try:
                    with Image.open(target) as image:
                        width, height = image.size
                except Exception:
                    pass
            records.append(
                {
                    "filename": filename,
                    "path": str(target.resolve()),
                    "sha256": sha256_file(target),
                    "width_px": width,
                    "height_px": height,
                    "relationship_ids": rel_by_target.get(filename, []),
                    "visual_review_status": "not_reviewed",
                }
            )
    return records


def build_scope_slices(evidence: list[dict[str, Any]]) -> list[str]:
    selected: list[str] = []
    active = False
    for item in evidence:
        if item["location"].get("container") != "body":
            continue
        heading_text = item["text"] if item.get("heading_level") else ""
        if heading_text:
            active = bool(SCOPE_HEADING_RE.search(heading_text))
        path_text = " > ".join(item.get("heading_path", []))
        if active or SCOPE_HEADING_RE.search(path_text):
            selected.append(item["evidence_id"])
    return selected


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("docx_path", type=Path)
    parser.add_argument("-o", "--output", required=True, type=Path)
    parser.add_argument(
        "--vision-mode",
        choices=("none", "metadata", "ocr", "vision"),
        default="none",
        help="Declare available image capability; extraction itself never invokes vision.",
    )
    args = parser.parse_args()

    source = args.docx_path.resolve()
    if not source.is_file() or source.suffix.lower() != ".docx":
        parser.error(f"DOCX file not found: {source}")
    args.output.mkdir(parents=True, exist_ok=True)

    document = Document(source)
    elements, body_evidence = extract_body(document)
    header_footer_evidence = extract_header_footer(document)
    evidence = body_evidence + header_footer_evidence
    media = extract_media(source, args.output, document)
    comments = extract_comments(document)

    payload = {
        "schema_version": SCHEMA_VERSION,
        "generator": {
            "name": "cdmo-report-review-gpt5-6-v2/extract_docx.py",
            "python_docx_version": getattr(docx, "__version__", "unknown"),
            "generated_at": datetime.now(timezone.utc).isoformat(),
        },
        "source": {
            "path": str(source),
            "filename": source.name,
            "sha256": sha256_file(source),
        },
        "capabilities": {
            "vision_mode": args.vision_mode,
            "image_content_reviewed": False,
            "stable_page_numbers": False,
        },
        "statistics": {
            "evidence_items": len(evidence),
            "tables": sum(1 for element in elements if element["kind"] == "table"),
            "images": len(media),
            "existing_comments": len(comments),
        },
        "elements": elements,
        "evidence": evidence,
        "evidence_index": {item["evidence_id"]: index for index, item in enumerate(evidence)},
        "scope_slice_evidence_ids": build_scope_slices(evidence),
        "media": media,
        "existing_comments": comments,
    }

    output_path = args.output / "document.json"
    output_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"Wrote {output_path}")
    print(json.dumps(payload["statistics"], ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())
