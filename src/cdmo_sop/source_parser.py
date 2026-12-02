"""Read Office text and table evidence without loading images or remote links."""
from __future__ import annotations

import posixpath
import re
from pathlib import Path
from zipfile import ZipFile

from lxml import etree as ET

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PR = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
NS = {"w": W, "p": P, "a": A, "r": R}
REVISIONS = {"ins", "del", "moveFrom", "moveTo", "rPrChange", "pPrChange",
             "tcPrChange", "trPrChange", "tblPrChange", "cellIns", "cellDel", "cellMerge"}


def w(name):
    return f"{{{W}}}{name}"


REVISION_TAGS = {w(name) for name in REVISIONS}


def xml(data):
    parser = ET.XMLParser(resolve_entities=False, no_network=True)
    root = ET.fromstring(data, parser)
    if root.getroottree().docinfo.doctype:
        raise ValueError("Office XML must not contain a DTD")
    return root


def xp(node, query):
    return node.xpath(query, namespaces=NS)


def word_text(node):
    pieces = []
    for token in xp(node, ".//w:t | .//w:tab[ancestor::w:r] | .//w:br"):
        if any(a.tag in {w("del"), w("moveFrom"), w("drawing"), w("pict")} for a in token.iterancestors()):
            continue
        pieces.append(token.text or "" if token.tag == w("t") else " ")
    return "".join(pieces)


def revision(node):
    return any(n.tag in REVISION_TAGS for n in node.iterancestors()) or any(
        n.tag in REVISION_TAGS for n in node.iter())


def relationship_part(part):
    return posixpath.join(posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels")


def relations(package, part):
    rel = relationship_part(part)
    if rel not in package.namelist():
        return {}
    result = {}
    for item in xml(package.read(rel)):
        target = item.get("Target", "")
        if item.get("TargetMode") == "External":
            continue
        resolved = posixpath.normpath(target.lstrip("/") if target.startswith("/")
                                      else posixpath.join(posixpath.dirname(part), target))
        if resolved.startswith("../") or "\\" in resolved or resolved.startswith("/"):
            raise ValueError("Invalid Office package relationship")
        result[item.get("Id")] = (item.get("Type", ""), resolved)
    return result


def word_heading(node, styles):
    values = xp(node, "./w:pPr/w:pStyle/@w:val")
    if xp(node, "./w:pPr/w:outlineLvl"):
        return True
    if values and re.match(r"heading\s*[1-9]|标题\s*[1-9]", styles.get(values[0], values[0]), re.I):
        return True
    return bool(re.match(r"^\s*(?:\d+(?:\.\d+)*[、.]|\d+(?:\.\d+)+\s+)\s*\D", word_text(node))) and len(word_text(node)) < 105


def style_names(package):
    if "word/styles.xml" not in package.namelist():
        return {}
    return {s.get(w("styleId")): n.get(w("val"), "") for s in xml(package.read("word/styles.xml"))
            if (n := s.find(w("name"))) is not None}


def method_identity(*texts):
    text = " ".join(texts).casefold()
    candidates = set()
    for pattern, name in [
        (r"肽图|peptide\s+mapping", "peptide-mapping"),
        (r"聚山梨酯\s*(?:80|８０)|polysorbate\s*(?:80|８０)", "polysorbate-80"),
        (r"蛋白质含量|蛋白含量|protein\s+(?:content|concentration)", "protein-content"),
    ]:
        if re.search(pattern, text):
            candidates.add(name)
    if len(candidates) == 1:
        return candidates.pop()
    return None


def docx_source(path, alias="REPORT"):
    items = {}
    outline = []
    first_text = []
    with ZipFile(path) as package:
        document = xml(package.read("word/document.xml"))
        styles = style_names(package)
        body = document.find(w("body"))
        for number, paragraph in enumerate(xp(body, ".//w:p[not(ancestor::w:tc) and not(ancestor::w:txbxContent)]"), 1):
            value = word_text(paragraph).strip()
            if not value:
                continue
            ref = f"{alias}:P{number}"
            items[ref] = {"source_ref": ref, "kind": "paragraph", "text": value, "revision_pending": revision(paragraph)}
            if len(first_text) < 8:
                first_text.append(value)
            if word_heading(paragraph, styles):
                outline.append(ref)
        for number, table in enumerate(xp(body, ".//w:tbl[not(ancestor::w:txbxContent)]"), 1):
            ref = f"{alias}:T{number}"
            rows = []
            for row_number, row in enumerate(xp(table, "./w:tr | ./w:ins/w:tr | ./w:del/w:tr"), 1):
                row_ref = f"{ref}:R{row_number}"
                cells = []
                for cell in row.findall(w("tc")):
                    span = xp(cell, "./w:tcPr/w:gridSpan/@w:val")
                    merge = xp(cell, "./w:tcPr/w:vMerge")
                    value = "\n".join(word_text(p) for p in cell.findall(w("p"))).strip()
                    cells.append({"text": value, "span": int(span[0]) if span else 1,
                                  "vertical_merge": merge[0].get(w("val"), "continue") if merge else None})
                item = {"kind": "table_row", "source_ref": row_ref, "cells": cells,
                        "text": " | ".join(cell["text"] for cell in cells), "revision_pending": revision(row)}
                items[row_ref] = item
                rows.append(row_ref)
            items[ref] = {"kind": "table", "source_ref": ref, "rows": rows,
                          "revision_pending": any(items[r]["revision_pending"] for r in rows)}
            outline.append(ref)
    return {"alias": alias, "name": path.name, "items": items, "outline": outline,
            "method": method_identity(path.stem) or next((m for t in first_text if (m := method_identity(t))), None)}


def _ppt_order(package):
    part = "ppt/presentation.xml"
    rels = relations(package, part)
    root = xml(package.read(part))
    for entry in xp(root, "./p:sldIdLst/p:sldId"):
        kind, target = rels[entry.get(f"{{{R}}}id")]
        if not kind.endswith("/slide"):
            raise ValueError("Invalid presentation slide relationship")
        yield target


def _ppt_slide(package, part):
    slide = xml(package.read(part))
    slides_text = ["".join(xp(node, ".//a:t/text()")) for node in xp(slide, ".//p:sp/p:txBody/a:p")]
    tables = [
        [["\n".join("".join(xp(p, ".//a:t/text()")) for p in xp(c, "./a:txBody/a:p"))
          for c in xp(row, "./a:tc")] for row in xp(t, "./a:tr")]
        for t in xp(slide, ".//a:tbl")
    ]
    notes = []
    for kind, target in relations(package, part).values():
        if kind.endswith("/notesSlide"):
            root = xml(package.read(target))
            notes.extend("".join(xp(node, ".//a:t/text()")) for node in xp(
                root, ".//p:sp[p:nvSpPr/p:nvPr/p:ph[@type='body']]/p:txBody/a:p"))
    return slides_text, tables, notes


def pptx_source(path, alias="PPT1", *, force_ooxml=False):
    # Both paths use the same XML representation, so aliases and evidence are identical.
    slides = None
    if not force_ooxml:
        try:
            from pptx import Presentation
            presentation = Presentation(path)
            slides = [str(slide.part.partname).lstrip("/") for slide in presentation.slides]
        except (ImportError, ValueError, KeyError, OSError, AttributeError):
            pass
    items = {}
    outline = []
    with ZipFile(path) as package:
        for idx, part in enumerate(slides if slides is not None else _ppt_order(package), 1):
            ref = f"{alias}:S{idx}"
            text, tables, notes = _ppt_slide(package, part)
            items[ref] = {"kind": "slide", "source_ref": ref, "text": "\n".join(text),
                          "tables": tables, "notes": "\n".join(notes), "revision_pending": False}
            outline.append(ref)
    return {"alias": alias, "name": path.name, "items": items, "outline": outline,
            "method": method_identity(path.stem)}


def evidence_text(source, ref):
    item = source["items"][ref]
    if item["kind"] == "table":
        return "\n".join(evidence_text(source, row) for row in item["rows"])
    return "\n".join([item.get("text", ""), item.get("notes", ""),
                      *(" | ".join(row) for table in item.get("tables", []) for row in table)]).strip()


def _preview(item, limit=1100):
    result = {key: value for key, value in item.items() if key not in {"cells", "tables", "rows"}}
    result["text"] = result.get("text", "")[:limit]
    if "notes" in result:
        result["notes"] = result["notes"][:limit]
    if "tables" in item:
        result["tables"] = [[[v[:180] for v in row[:10]] for row in table[:8]] for table in item["tables"][:3]]
    if "cells" in item:
        result["cells"] = [dict(c, text=c["text"][:200]) for c in item["cells"][:18]]
    if "rows" in item:
        result["row_count"] = len(item["rows"])
    return result


def read_source(source, mode, selection=None, *, offset=0, limit=5, keyword=None, text_offset=0):
    items = source["items"]
    if mode == "table":
        ref = str(selection)
        if ref.isdecimal():
            ref = f'{source["alias"]}:T{ref}'
        item = items.get(ref)
        if not item or item["kind"] != "table":
            raise ValueError("Use a table source_ref from the outline")
        refs = item["rows"]
    elif mode == "outline":
        refs = source["outline"] or list(items)
    elif mode in {"slide", "paragraphs"}:
        kind = "slide" if mode == "slide" else "paragraph"
        refs = [r for r, value in items.items() if value["kind"] == kind]
        if selection is not None:
            match = re.fullmatch(r"(\d+)(?:-(\d+))?", str(selection))
            if not match:
                raise ValueError("Use a one-based index or start-end range")
            first, last = int(match[1]), int(match[2] or match[1])
            refs = [r for r in refs if first <= int(re.search(r"\d+$", r)[0]) <= last]
    elif mode == "search":
        if not keyword or not keyword.strip():
            raise ValueError("Search requires a keyword")
        refs = [r for r, value in items.items()
                if value["kind"] != "table" and keyword.casefold() in evidence_text(source, r).casefold()]
    else:
        raise ValueError("Unknown evidence read mode")
    chosen = refs[offset:offset + max(1, min(limit, 8 if mode == "outline" else 4))]
    result = [_preview(items[r], 260 if mode == "outline" else 1800) for r in chosen]
    if mode != "outline":
        for preview, ref in zip(result, chosen):
            full = evidence_text(source, ref)
            if text_offset or len(full) > 1800:
                preview["text"] = full[text_offset:text_offset + 1800]
                preview["next_text_offset"] = text_offset + 1800 if text_offset + 1800 < len(full) else None
    return {"items": result, "total": len(refs),
            "next_offset": offset + len(chosen) if offset + len(chosen) < len(refs) else None}
