"""Modify selected XML in copies of Word templates."""
from __future__ import annotations

from copy import deepcopy
import re
from zipfile import ZIP_DEFLATED, ZipFile

from lxml import etree as ET

from .ooxml_comments import Comments
from .source_parser import PR, R, relations, revision, w, word_text, xml, xp
from .rules import IDENTIFIER_BOUNDARY, load_rules
from .source_parser import style_names, word_heading
from .template_inspector import has_control

MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}AlternateContent"
DOC = "word/document.xml"
REL = "word/_rels/document.xml.rels"
TYPES = "[Content_Types].xml"
SPACE = "{http://www.w3.org/XML/1998/namespace}space"
BLANK_ANCHOR = "\u00a0"
MISSING_NUMBER = "文件编号缺失"


def _dump(node):
    return ET.tostring(node, encoding="UTF-8", xml_declaration=True, standalone=True)


def locate(parts, slot):
    part = parts[slot["part"]]
    if slot["part"] != DOC:
        return xp(part, ".//w:p")[slot["address"][0]]
    idx, *coords = slot["address"]
    base = part.find(w("body"))[idx]
    if coords:
        row, col, *paragraph = coords
        base = base.findall(w("tr"))[row].findall(w("tc"))[col]
        if paragraph:
            base = base.findall(w("p"))[paragraph[0]]
    return base


def _new_run(paragraph, value, *, yellow=False, previous=None):
    run = ET.Element(w("r"))
    if previous is not None and (properties := previous.find(w("rPr"))) is not None:
        run.append(deepcopy(properties))
    if yellow:
        props = run.find(w("rPr"))
        if props is None:
            props = ET.SubElement(run, w("rPr"))
        found = props.find(w("highlight"))
        if found is None:
            found = ET.Element(w("highlight"))
            after = {w(k) for k in ("u", "effect", "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang",
                                    "eastAsianLayout", "specVanish", "oMath", "rPrChange")}
            anchor = next((child for child in props if child.tag in after), None)
            if anchor is None:
                props.append(found)
            else:
                anchor.addprevious(found)
        found.set(w("val"), "yellow")
    for i, line in enumerate(value.split("\n")):
        if i:
            ET.SubElement(run, w("br"))
        token = ET.SubElement(run, w("t"))
        token.set(SPACE, "preserve")
        token.text = line
    if previous is not None and previous.getparent() is paragraph:
        previous.addprevious(run)
    else:
        paragraph.append(run)
    return run


def _write_paragraph(paragraph, value, yellow=False):
    old = next(iter(xp(paragraph, "./w:r[w:t]")), None)
    new = _new_run(paragraph, value, yellow=yellow, previous=old)
    for token in xp(paragraph, "./w:r/w:t | ./w:r/w:tab | ./w:r/w:br | ./w:hyperlink/w:r/w:t"):
        if token.getparent() is not new:
            token.getparent().remove(token)
    return new


def _shade(cell):
    properties = cell.find(w("tcPr"))
    if properties is None:
        properties = ET.Element(w("tcPr"))
        cell.insert(0, properties)
    shade = properties.find(w("shd"))
    if shade is None:
        shade = ET.Element(w("shd"))
        after = {w(k) for k in ("noWrap", "tcMar", "textDirection", "tcFitText", "vAlign", "hideMark", "headers",
                                "cellIns", "cellDel", "cellMerge", "tcPrChange")}
        anchor = next((child for child in properties if child.tag in after), None)
        if anchor is None:
            properties.append(shade)
        else:
            anchor.addprevious(shade)
    shade.attrib.update({w("val"): "clear", w("fill"): "FFF200"})


def _write_cell(cell, value, yellow=False):
    paragraphs = cell.findall(w("p"))
    if not paragraphs:
        paragraphs = [ET.SubElement(cell, w("p"))]
    anchor = _write_paragraph(paragraphs[0], value, yellow)
    preserve = (".//w:sectPr | .//w:bookmarkStart | .//w:bookmarkEnd | .//w:drawing | .//w:pict "
                "| .//w:commentRangeStart | .//w:commentReference | .//w:commentRangeEnd")
    for paragraph in paragraphs[1:]:
        if not has_control(paragraph) and not xp(paragraph, preserve):
            cell.remove(paragraph)
    if yellow:
        _shade(cell)
    return paragraphs[0], anchor


def _replace(paragraph, pattern, replacement):
    """Replace a match across split runs while retaining unaffected formatting."""
    tokens = [t for t in xp(paragraph, ".//w:t") if not any(
        a.tag in {w("drawing"), w("pict"), w("del"), w("moveFrom")} for a in t.iterancestors())]
    combined = "".join(token.text or "" for token in tokens)
    locations = []
    offset = 0
    for token in tokens:
        end = offset + len(token.text or "")
        locations.append((token, offset, end))
        offset = end
    missing = False
    for match in reversed(list(pattern.finditer(combined))):
        value = replacement(match) if callable(replacement) else replacement
        if value == match[0]:
            continue
        missing |= value is None
        first = True
        for token, start, end in locations:
            if start >= match.end() or end <= match.start():
                continue
            original = token.text or ""
            token.text = (original[:max(match.start() - start, 0)] + ((value or "") if first else "")
                          + original[min(match.end() - start, len(original)):])
            token.set(SPACE, "preserve")
            first = False
    return missing


def _metadata(paragraph, meta, known_template_projects, rules):
    missing = _replace(paragraph, rules.document_template, lambda match: meta.get(
        "record_doc_no" if match["record"] else "sop_doc_no"))
    report_no = meta.get("report_doc_no")
    if report_no or rules.unresolved_number(word_text(paragraph)):
        missing |= _replace(paragraph, rules.report_template, lambda match: report_no or (
            match[0] if rules.report.fullmatch(match[0]) else None))
    _replace(paragraph, rules.placeholder, meta["project_code"])
    for old in known_template_projects:
        if old.upper() != meta["project_code"]:
            pattern = re.compile(rf"(?<!{IDENTIFIER_BOUNDARY}){re.escape(old)}(?!{IDENTIFIER_BOUNDARY})", re.I)
            _replace(paragraph, pattern, meta["project_code"])
    return missing


def _remove_figures(paragraph):
    nodes = xp(paragraph, ".//w:drawing | .//w:pict")
    roots = {next((ancestor for ancestor in n.iterancestors() if ancestor.tag == MC), n) for n in nodes}
    ids = set()
    for node in roots:
        ids.update(v for n in node.iter() for k, v in n.attrib.items() if k.startswith("{" + R + "}"))
        node.getparent().remove(node)
    return ids


def _clear_clone_identifiers(row):
    for element in row.iter():
        for name in list(element.attrib):
            if name.rsplit("}", 1)[-1] in {"paraId", "textId", "rsidR", "rsidRPr", "rsidRDefault"}:
                del element.attrib[name]


def _populate_table(table, slot, rows):
    row_elements = table.findall(w("tr"))
    data = row_elements[1:slot["data_end"]]
    if not data:
        raise ValueError("No safe prototype row")
    for existing in data[len(rows):]:
        table.remove(existing)
    updated = data[:len(rows)]
    while len(updated) < len(rows):
        clone = deepcopy(data[-1])
        _clear_clone_identifiers(clone)
        updated[-1].addnext(clone)
        updated.append(clone)
    first = None
    missing = []
    for ri, (row, values) in enumerate(zip(updated, rows, strict=True), 1):
        for ci, (cell, value) in enumerate(zip(row.findall(w("tc")), values, strict=True)):
            empty = not value.strip()
            if ci in slot.get("preserve_critical", []) and ri == 1 and value and "*" not in value:
                value += " *"
            anchor = _write_cell(cell, value if not empty else BLANK_ANCHOR, empty)
            first = first or anchor
            if empty:
                missing.append((ri, ci + 1, anchor))
    return first, missing


def _check_protected(locked):
    for node, before in locked:
        if node.getparent() is None or ET.tostring(node, with_tail=False) != before:
            raise ValueError("A protected template area was modified")


def write_document(template_path, template, decisions, meta, destination, *, rules=None):
    rules = rules or load_rules()
    with ZipFile(template_path) as source:
        names = source.namelist()
        parts = {n: xml(source.read(n)) for n in names
                 if n == DOC or re.fullmatch(r"word/(?:header|footer)\d+\.xml", n)}
        rels = xml(source.read(REL)) if REL in names else ET.Element(f"{{{PR}}}Relationships", nsmap={None: PR})
        types = xml(source.read(TYPES))
        comment_part = next((target for kind, target in relations(source, DOC).values()
                             if kind == R + "/comments"), "word/comments.xml")
        existing = xml(source.read(comment_part)) if comment_part in names else None
        comments = Comments(existing, rels, types, comment_part.removeprefix("word/"))
        targets = [(slot, locate(parts, slot)) for slot in template["slots"]]
        locked = [(node, ET.tostring(node, with_tail=False)) for slot, node in targets if slot["protected"]]
        body = parts[DOC].find(w("body"))
        role = template["role"]
        identity_text = [template_path.stem, *(word_text(p) for name, node in parts.items() if name != DOC
                                               for p in xp(node, ".//w:p"))]
        template_projects = {m["project"] for value in identity_text for m in rules.document_template.finditer(value)}
        template_projects.update(token for token in re.split(r"[^A-Za-z0-9]+", template_path.stem)
                                 if token.upper().startswith("IP") and rules.project.fullmatch(token))
        removed = set()
        written = {}
        marked = []
        body_anchor = next((p for p in body.findall(w("p")) if word_text(p).strip()
                            and all(p is not node for node, _ in locked) and not revision(p)), None)

        def add_comment(paragraph, run, text, *, metadata=False):
            if metadata:
                if body_anchor is None:
                    anchor_paragraph = ET.Element(w("p"))
                    body.insert(0, anchor_paragraph)
                    paragraph = anchor_paragraph
                    run = _new_run(paragraph, BLANK_ANCHOR, yellow=True)
                else:
                    paragraph = body_anchor
                    run = next(iter(xp(paragraph, "./w:r[w:t]")), None)
                    if run is None:
                        run = _new_run(paragraph, BLANK_ANCHOR, yellow=True)
            comments.add(paragraph, run, run, text)

        processed = set()
        locked_nodes = {node for node, _ in locked}

        def rewrite_metadata(paragraph, sid, *, header=False):
            if paragraph in processed or paragraph in locked_nodes:
                return
            processed.add(paragraph)
            if _metadata(paragraph, meta, template_projects, rules):
                run = _new_run(paragraph, BLANK_ANCHOR, yellow=True)
                add_comment(paragraph, run, MISSING_NUMBER, metadata=header)
                marked.append({"slot_id": sid, "reason": MISSING_NUMBER})

        for slot, node in targets:
            sid = slot["slot_id"]
            change = decisions.get(sid)
            if slot["protected"]:
                if change:
                    raise ValueError(f"Protected slot: {sid}")
                continue
            if slot.get("default") == "keep_template" and not revision(node):
                paragraphs = [node] if node.tag == w("p") else xp(node, ".//w:p")
                for paragraph in paragraphs:
                    rewrite_metadata(paragraph, sid, header=slot["part"] != DOC)
            if slot["kind"] == "figure_placeholder":
                if revision(node):
                    raise ValueError(f"Historical figure has unresolved template revisions: {sid}")
                removed |= _remove_figures(node)
                note = change.get("missing_reason") if change else "请插入与本报告对应的原始图谱"
                if change and change.get("source_refs"):
                    note += " | 来源 " + "、".join(change["source_refs"])
                if slot.get("caption_only"):
                    placeholder = ET.Element(w("p"))
                    node.addprevious(placeholder)
                    node = placeholder
                run = _write_paragraph(node, BLANK_ANCHOR, yellow=True)
                add_comment(node, run, note)
                marked.append({"slot_id": sid, "reason": note})
                continue
            if not change or change["action"] == "keep_template":
                continue
            action = change["action"]
            if action == "missing_manual":
                why = change["missing_reason"]
                value = BLANK_ANCHOR
                comment = why + (" | 来源 " + "、".join(change["source_refs"]) if change.get("source_refs") else "")
                marked.append({"slot_id": sid, "reason": why})
            else:
                value = change["content"]
                comment = "[溯源] " + "、".join(change["source_refs"])
                if change.get("source_quote"):
                    comment += " | " + change["source_quote"]
                if change.get("linked_sop_slot_id"):
                    comment += " | 主 SOP " + change["linked_sop_slot_id"]
            yellow = action == "missing_manual"
            if node.tag == w("tbl"):
                if yellow:
                    for j, row in enumerate(node.findall(w("tr"))[1:slot["data_end"]], 1):
                        if j > 1:
                            node.remove(row)
                    anchors = [_write_cell(cell, BLANK_ANCHOR, True)
                               for cell in node.findall(w("tr"))[1].findall(w("tc"))]
                    paragraph, run = anchors[0]
                    for extra_paragraph, extra_run in anchors[1:]:
                        add_comment(extra_paragraph, extra_run, comment)
                else:
                    (paragraph, run), missing_cells = _populate_table(node, slot, value)
                    for ri, ci, (p, r) in missing_cells:
                        missing_reason = f"表格第 {ri} 行第 {ci} 列缺少证据"
                        add_comment(p, r, missing_reason)
                        marked.append({"slot_id": sid, "reason": missing_reason})
            elif node.tag == w("tc"):
                paragraph, run = _write_cell(node, value, yellow)
            else:
                paragraph, run = node, _write_paragraph(node, value, yellow)
            add_comment(paragraph, run, comment, metadata=slot["part"] != DOC)
            if action == "fill":
                written[sid] = (row_values(node) if node.tag == w("tbl")
                                else (word_text(run) if node.tag == w("p") else word_text(node)).strip())
        # Older open runs did not map headings, but still need metadata replacement.
        styles = style_names(source)
        for paragraph in body.findall(w("p")):
            if word_heading(paragraph, styles) and not revision(paragraph) and not has_control(paragraph):
                rewrite_metadata(paragraph, None)
        for name, part in parts.items():
            if name == DOC:
                continue
            for paragraph in xp(part, ".//w:p"):
                if not revision(paragraph) and not has_control(paragraph):
                    rewrite_metadata(paragraph, None, header=True)
        if not meta.get("record_doc_no" if role == "record" else "sop_doc_no") and not any(
                item["reason"] == MISSING_NUMBER for item in marked):
            paragraph = ET.Element(w("p"))
            body.insert(0, paragraph)
            run = _new_run(paragraph, BLANK_ANCHOR, yellow=True)
            comments.add(paragraph, run, run, MISSING_NUMBER)
            marked.append({"slot_id": None, "reason": MISSING_NUMBER})
        _check_protected(locked)
        comments.register(comment_part)
        removed_parts = set()
        available_refs = {v for el in parts[DOC].iter() for k, v in el.attrib.items() if k.startswith("{" + R + "}")}
        document_links = relations(source, DOC)
        other_targets = set()
        for rel_part in (n for n in names if n != REL and n.endswith(".rels") and "/_rels/" in n):
            folder, base = rel_part.rsplit("/_rels/", 1)
            other_targets.update(target for _, target in relations(source, folder + "/" + base[:-5]).values())
        for rel in list(rels):
            rid = rel.get("Id")
            if rid not in removed - available_refs or not rel.get("Type", "").endswith("/image"):
                continue
            rels.remove(rel)
            if rid in document_links:
                removed_parts.add(document_links[rid][1])
        retained_targets = {document_links[r.get("Id")][1] for r in rels if r.get("Id") in document_links}
        removed_parts -= other_targets | retained_targets
        for override in list(types):
            if (override.get("PartName") or "").lstrip("/") in removed_parts:
                types.remove(override)
        updates = {part: _dump(node) for part, node in parts.items()}
        if comments.count:
            updates[comment_part] = _dump(comments.root)
        if comments.count or removed:
            updates[REL] = _dump(rels)
            updates[TYPES] = _dump(types)
        with ZipFile(destination, "w", compression=ZIP_DEFLATED) as output:
            for part in names:
                if part not in removed_parts:
                    output.writestr(part, updates.pop(part) if part in updates else source.read(part))
            for part, data in updates.items():
                output.writestr(part, data)
    return {"missing": marked, "written": written}


def row_values(table):
    rows = table.findall(w("tr"))[1:]
    return [[word_text(c).strip() for c in row.findall(w("tc"))] for row in rows
            if not any(re.match(r"^\s*(?:备注|注[:：]|note\b)", word_text(c), re.I)
                       for c in row.findall(w("tc"))[:1])]
