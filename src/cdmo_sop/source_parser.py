"""Read Office text and table evidence without loading images or remote links."""
from __future__ import annotations

import posixpath
import re
from pathlib import Path
from zipfile import ZipFile

from lxml import etree as ET

from .rules import load_rules

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PR = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
DGM = "http://schemas.openxmlformats.org/drawingml/2006/diagram"
NS = {"w": W, "p": P, "a": A, "r": R, "mc": MC, "dgm": DGM,
      "v": "urn:schemas-microsoft-com:vml"}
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


def prefer_alternate_content(node):
    """Choose one representation of each compatibility branch in an evidence copy."""
    for alternate in reversed(xp(node, ".//mc:AlternateContent")):
        choice = next(iter(xp(alternate, "./mc:Choice | ./mc:Fallback")), None)
        parent = alternate.getparent()
        if choice is not None:
            for item in list(choice):
                alternate.addprevious(item)
        parent.remove(alternate)
    return node


def word_text(node, *, shape_text=False):
    pieces = []
    for token in xp(node, ".//w:t | .//w:tab[ancestor::w:r] | .//w:br | .//w:cr"):
        tags = {a.tag for a in token.iterancestors()}
        if tags & {w("del"), w("moveFrom"), f"{{{MC}}}Fallback"}:
            continue
        if not shape_text and tags & {w("txbxContent"), w("drawing"), w("pict")}:
            continue
        pieces.append(token.text or "" if token.tag == w("t") else "\t" if token.tag == w("tab") else "\n")
    return "".join(pieces)


def _word_images(node):
    return bool(xp(node, ".//a:blip | .//v:imagedata | .//w:drawing[not(.//w:txbxContent)] "
                         "| .//w:pict[not(.//w:txbxContent)]"))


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


def _heading_level(node, styles):
    level = xp(node, "./w:pPr/w:outlineLvl/@w:val")
    if level:
        return int(level[0]) + 1 if level[0].isdigit() and int(level[0]) < 9 else None
    names = xp(node, "./w:pPr/w:pStyle/@w:val")
    if names and (match := re.fullmatch(r"(?:heading|标题)\s*([1-9])", styles.get(names[0], names[0]), re.I)):
        return int(match[1])
    value = word_text(node)
    if len(value) < 105 and (match := re.match(r"^\s*(\d+(?:\.\d+)*)([、.]|\s+)\s*[^\d.]", value)):
        if match[2].strip() or "." in match[1]:
            return 1 + match[1].count(".")
    return None


def word_heading(node, styles):
    return _heading_level(node, styles) is not None


def style_names(package):
    if "word/styles.xml" not in package.namelist():
        return {}
    return {s.get(w("styleId")): n.get(w("val"), "") for s in xml(package.read("word/styles.xml"))
            if (n := s.find(w("name"))) is not None}


def method_identity(*texts, rules=None):
    text = " ".join(texts)
    matches = []
    for name, pattern in (rules or load_rules()).methods.items():
        found = pattern.search(text)
        if found:
            matches.append((found, name))
    if len(matches) == 1:
        return matches[0][1]
    # A method title can describe a more specific technique (for example iCIEF charge variants).
    if len(matches) == 2 and any(name == "charge-variants" for _, name in matches):
        return next((name for _, name in matches if name == "icief-cief"), None)
    return None


def _register_word_part(part, alias, items, outline, styles, *, body=False):
    chapters = []
    first_text = []
    caption = None
    p_number = t_number = x_number = 0
    for node in part.iter():
        if node.tag not in {w("p"), w("tbl"), w("txbxContent")}:
            continue
        parents = set(a.tag for a in node.iterancestors())
        if w("txbxContent") in parents:
            continue
        if node.tag == w("txbxContent"):
            x_number += 1
            ref = f"{alias}:X{x_number}"
            value = "\n".join(word_text(p, shape_text=True) for p in xp(node, ".//w:p")).strip()
            if value:
                items[ref] = {"source_ref": ref, "kind": "textbox", "text": value, "has_images": _word_images(node),
                              "section_path": [title for _, title in chapters], "revision_pending": revision(node)}
                outline.append(ref)
            continue
        if node.tag == w("p"):
            if w("tc") in parents:
                continue
            p_number += 1
            ref = f"{alias}:P{p_number}"
            value = word_text(node).strip()
            images = _word_images(node)
            if not value and not images:
                continue
            if value and len(first_text) < 8:
                first_text.append(value)
            level = _heading_level(node, styles) if body and value else None
            paragraph_styles = xp(node, "./w:pPr/w:pStyle/@w:val")
            styled_caption = any(styles.get(k, k).casefold() in {"caption", "题注"} for k in paragraph_styles)
            is_caption = styled_caption or bool(re.search(r"(?:^|\s)(?:表\s*\d+|table\s*\d+)", value, re.I))
            if level and not is_caption:
                chapters = [(n, title) for n, title in chapters if n < level]
                chapters.append((level, value))
                caption = None
            elif is_caption:
                caption = value
            items[ref] = {"source_ref": ref, "kind": "paragraph", "text": value, "has_images": images,
                          "section_path": [title for _, title in chapters], "revision_pending": revision(node)}
            if level or is_caption or images or not body:
                outline.append(ref)
            continue

        t_number += 1
        ref = f"{alias}:T{t_number}"
        rows = []
        for row_number, row in enumerate(xp(node, "./w:tr | ./w:ins/w:tr | ./w:del/w:tr"), 1):
            row_ref = f"{ref}:R{row_number}"
            cells = []
            for cell in row.findall(w("tc")):
                span = xp(cell, "./w:tcPr/w:gridSpan/@w:val")
                merge = xp(cell, "./w:tcPr/w:vMerge")
                value = "\n".join(word_text(p) for p in cell.findall(w("p"))).strip()
                cells.append({"text": value, "span": int(span[0]) if span else 1,
                              "vertical_merge": merge[0].get(w("val"), "continue") if merge else None})
            items[row_ref] = {"kind": "table_row", "source_ref": row_ref, "cells": cells,
                              "text": " | ".join(cell["text"] for cell in cells),
                              "has_images": _word_images(row), "revision_pending": revision(row)}
            rows.append(row_ref)
        headers = items[rows[0]]["cells"] if rows else []
        items[ref] = {"kind": "table", "source_ref": ref, "rows": rows, "title": caption,
                      "section_path": [title for _, title in chapters],
                      "header_preview": [c["text"][:140] for c in headers[:18]], "has_images": _word_images(node),
                      "revision_pending": any(items[r]["revision_pending"] for r in rows)}
        outline.append(ref)
        caption = None
    return first_text


def docx_source(path, alias="REPORT", *, rules=None):
    items = {}
    outline = []
    with ZipFile(path) as package:
        document = prefer_alternate_content(xml(package.read("word/document.xml")))
        styles = style_names(package)
        body = document.find(w("body"))
        first_text = _register_word_part(body, alias, items, outline, styles, body=True)
        for part in sorted(package.namelist()):
            if not (match := re.fullmatch(r"word/(header|footer)(\d*)\.xml", part)):
                continue
            name = match[1][0].upper() + (match[2] or "0")
            region = prefer_alternate_content(xml(package.read(part)))
            first_text.extend(_register_word_part(region, f"{alias}:{name}", items, outline, styles))
    return {"alias": alias, "name": path.name, "items": items, "outline": outline,
            "method": method_identity(path.stem, rules=rules) or
            next((m for t in first_text if (m := method_identity(t, rules=rules))), None)}


def _ppt_order(package):
    part = "ppt/presentation.xml"
    rels = relations(package, part)
    root = xml(package.read(part))
    for entry in xp(root, "./p:sldIdLst/p:sldId"):
        kind, target = rels[entry.get(f"{{{R}}}id")]
        if not kind.endswith("/slide"):
            raise ValueError("Invalid presentation slide relationship")
        yield target


def _drawing_text(paragraph):
    return "".join(n.text or "" if n.tag == f"{{{A}}}t" else "\n"
                   for n in xp(paragraph, ".//a:t | .//a:br"))


def _ppt_slide(package, part):
    slide = prefer_alternate_content(xml(package.read(part)))
    slides_text = [_drawing_text(node) for node in xp(slide, ".//p:sp/p:txBody/a:p")]
    tables = [
        [[_drawing_text(c).strip() if not xp(c, "./a:txBody/a:p") else
          "\n".join(map(_drawing_text, xp(c, "./a:txBody/a:p")))
          for c in xp(row, "./a:tc")] for row in xp(t, "./a:tr")]
        for t in xp(slide, ".//a:tbl")
    ]
    notes = []
    links = relations(package, part)
    diagrams = set(xp(slide, ".//dgm:relIds/@r:dm"))
    for rel_id, (kind, target) in links.items():
        if kind.endswith("/notesSlide"):
            root = prefer_alternate_content(xml(package.read(target)))
            notes.extend(map(_drawing_text, xp(root, ".//p:sp[p:nvSpPr/p:nvPr/p:ph[@type='body']]/p:txBody/a:p")))
        elif rel_id in diagrams and kind.endswith("/diagramData"):
            root = prefer_alternate_content(xml(package.read(target)))
            slides_text.extend(map(_drawing_text, xp(root, ".//dgm:pt/dgm:t/a:p")))
    return list(dict.fromkeys(slides_text)), tables, notes, bool(xp(slide, ".//p:pic | .//a:blip"))


def pptx_source(path, alias="PPT1", *, force_ooxml=False, rules=None):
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
            text, tables, notes, has_images = _ppt_slide(package, part)
            table_refs = []
            for index, table in enumerate(tables, 1):
                key = f"{ref}:T{index}"
                rows = []
                for row_index, row in enumerate(table, 1):
                    rid = f"{key}:R{row_index}"
                    items[rid] = {"kind": "table_row", "source_ref": rid, "text": " | ".join(row),
                                  "cells": [{"text": value, "span": 1, "vertical_merge": None} for value in row],
                                  "has_images": has_images, "revision_pending": False}
                    rows.append(rid)
                table_refs.append({"source_ref": key, "row_count": len(rows)})
                items[key] = {"kind": "table", "source_ref": key, "rows": rows, "has_images": has_images,
                              "revision_pending": False, "header_preview": table[0] if table else []}
            items[ref] = {"kind": "slide", "source_ref": ref, "text": "\n".join(text), "tables": tables,
                          "table_refs": table_refs, "notes": "\n".join(notes), "has_images": has_images,
                          "revision_pending": False}
            outline.append(ref)
    return {"alias": alias, "name": path.name, "items": items, "outline": outline,
            "method": method_identity(path.stem, rules=rules)}


def evidence_text(source, ref):
    item = source["items"][ref]
    if item["kind"] == "table":
        return "\n".join(evidence_text(source, row) for row in item["rows"])
    return "\n".join([item.get("text", ""), item.get("notes", ""),
                      *(" | ".join(row) for table in item.get("tables", []) for row in table)]).strip()


def _preview(item, limit=1100, *, compact=False):
    result = {key: value for key, value in item.items() if key not in {"cells", "tables", "rows"}}
    result["text"] = result.get("text", "")[:limit]
    if "notes" in result:
        result["notes"] = result["notes"][:limit]
    if "tables" in item:
        tables = item["tables"]
        size = sum(len(value) + 1 for table in tables for row in table for value in row)
        if not compact and size <= 3500:
            result["tables"] = tables
        elif tables:
            result["truncated"] = True
    if "cells" in item:
        result["cells"] = [dict(c, text=c["text"][:200]) for c in item["cells"][:32]]
        if len(item["cells"]) > 32 or any(len(c["text"]) > 200 for c in item["cells"]):
            result["truncated"] = True
    if "rows" in item:
        result["row_count"] = len(item["rows"])
    return result


def _search_terms(value, rules):
    if isinstance(value, str):
        text = value.strip().casefold()
        phrases = sorted({w for group in rules.synonyms for w in group if " " in w}, key=len, reverse=True)
        pieces = re.findall("|".join([*(re.escape(p) for p in phrases), r"\S+"]), text)
    else:
        pieces = [w.strip().casefold() for w in value if w.strip()] if value else []
    if not pieces or len(pieces) > 16:
        raise ValueError("Search requires one to sixteen keywords")
    return [next((group for group in rules.synonyms if word in group), [word]) for word in pieces]


def _matches_term(text, terms):
    for term in terms:
        if term.isascii() and re.fullmatch(r"[a-z0-9 -]+", term):
            if re.search(r"(?<![a-z0-9])" + re.escape(term) + r"(?![a-z0-9])", text):
                return True
        elif term in text:
            return True
    return False


def read_source(source, mode, selection=None, *, offset=0, limit=None, keyword=None, keywords=None,
                text_offset=0, rules=None):
    items = source["items"]
    terms = None
    if mode == "table":
        ref = str(selection)
        if ref.isdecimal():
            ref = f'{source["alias"]}:T{ref}'
        item = items.get(ref)
        if not item or item["kind"] != "table":
            raise ValueError("Use a table source_ref from the outline or slide table_refs")
        refs = item["rows"]
    elif mode == "outline":
        refs = source["outline"] or list(items)
    elif mode in {"slide", "paragraphs"}:
        kinds = {"slide"} if mode == "slide" else {"paragraph", "textbox"}
        refs = [r for r, value in items.items() if value["kind"] in kinds]
        if selection is not None:
            match = re.fullmatch(r"(\d+)(?:-(\d+))?", str(selection))
            if not match:
                raise ValueError("Use a one-based index or start-end range")
            first, last = int(match[1]), int(match[2] or match[1])
            refs = [r for r in refs if first <= int(re.search(r"\d+$", r)[0]) <= last]
    elif mode == "search":
        terms = _search_terms(keywords if keywords is not None else keyword, rules or load_rules())
        refs = []
        for ref, item in items.items():
            if item["kind"] != "table":
                text = evidence_text(source, ref).casefold()
                if all(_matches_term(text, alternatives) for alternatives in terms):
                    refs.append(ref)
    else:
        raise ValueError("Unknown evidence read mode")
    maximum = 30 if mode == "table" else 8 if mode == "outline" else 4
    page_size = max(1, min(limit if limit is not None else (20 if mode == "table" else maximum), maximum))
    chosen = refs[offset:offset + page_size]
    result = [_preview(items[r], 260 if mode == "outline" else 1800, compact=mode == "outline") for r in chosen]
    if mode != "outline":
        for preview, ref in zip(result, chosen):
            full = evidence_text(source, ref)
            visible = full[text_offset:text_offset + 1800]
            if text_offset or len(full) > 1800:
                preview["text"] = visible
                preview["next_text_offset"] = text_offset + 1800 if text_offset + 1800 < len(full) else None
                preview["truncated"] = len(full) > len(visible)
    return {"items": result, "total": len(refs),
            "next_offset": offset + len(chosen) if offset + len(chosen) < len(refs) else None,
            **({"keyword_expansions": terms} if terms else {})}
