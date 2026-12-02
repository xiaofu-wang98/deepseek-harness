"""Review drafts and fail closed on invalid document packages."""
from collections import Counter
from zipfile import ZipFile

from docx import Document

from .rules import MISSING_TEXT, load_rules
from .source_parser import R, relations, w, word_text, xml, xp


def validate_word(path, *, rules=None):
    rules = rules or load_rules()
    Document(path)
    with ZipFile(path) as package:
        if package.testzip():
            raise ValueError("Failed ZIP CRC check")
        documents = {}
        for name in package.namelist():
            if name.endswith((".xml", ".rels")):
                node = xml(package.read(name))
                if name.startswith(("word/document.xml", "word/header", "word/footer")):
                    documents[name] = node
        for name, document in documents.items():
            rendered = "\n".join(word_text(p, shape_text=True) for p in xp(document, ".//w:p"))
            if rules.unresolved_number(rendered) or MISSING_TEXT.search(rendered):
                raise ValueError(f"Unresolved SOP placeholder in {name}")
        main = documents["word/document.xml"]
        references = [item.get(w("id")) for item in xp(main, ".//w:commentReference")]
        if references:
            part = next((p for kind, p in relations(package, "word/document.xml").values() if kind == R + "/comments"), None)
            if part is None:
                raise ValueError("Word comment relationship missing")
            types = xml(package.read("[Content_Types].xml"))
            if not any(t.get("PartName") == "/" + part and t.get("ContentType", "").endswith("comments+xml") for t in types):
                raise ValueError("Word comments content type missing")
            definitions = [c.get(w("id")) for c in xml(package.read(part)).findall(w("comment"))]
            if len(set(definitions)) != len(definitions) or not set(references) <= set(definitions):
                raise ValueError("Unresolved or duplicate Word comment ids")
            starts = Counter(item.get(w("id")) for item in xp(main, ".//w:commentRangeStart"))
            ends = Counter(item.get(w("id")) for item in xp(main, ".//w:commentRangeEnd"))
            if starts != ends or not set(starts) <= set(references):
                raise ValueError("Unbalanced Word comment anchors")


def cross_check(maps, decisions, outputs, meta, *, rules=None):
    rules = rules or load_rules()
    if "record" not in maps:
        return []
    warnings = []
    metadata = {
        role: next((slot["slot_id"] for slot in template["slots"]
                    if slot.get("kind") in {"header_footer", "metadata"} and not slot.get("protected")), None)
        for role, template in maps.items()
    }
    number_location = {"target": "record", "slot_id": metadata.get("record"),
                       "linked_sop_slot_id": metadata.get("sop")}
    main_number = meta.get("sop_doc_no")
    record_number = meta.get("record_doc_no")
    record_match = rules.document.fullmatch(record_number) if record_number else None
    suffix = record_match["record"] if record_match else None
    if main_number and record_number and (not suffix or record_number.upper() != main_number.upper() + suffix.upper()):
        warnings.append({"code": "document_number_mismatch", "message": "SOP 与 R01 文件编号不匹配", **number_location})
    main_match = rules.document.fullmatch(main_number) if main_number else None
    if meta.get("project_code") and any(match and match["project"].upper() != meta["project_code"].upper()
                                       for match in (main_match, record_match)):
        warnings.append({"code": "project_mismatch", "message": "文件编号与项目号不匹配", **number_location})
    sop = outputs["sop"]["written"]
    sop_slots = {s["slot_id"]: s for s in maps.get("sop", {}).get("slots", [])}
    record = outputs["record"]["written"]
    for slot in maps["record"]["slots"]:
        sid = slot["slot_id"]
        if slot.get("sync_group") and sid not in record:
            warnings.append({"code": "record_parameter_missing", "slot_id": sid,
                             "message": "尚未同步 " + slot["label"]})
        change = decisions["record"].get(sid, {})
        linked = change.get("linked_sop_slot_id")
        if not linked or sid not in record:
            continue
        expected = sop.get(linked)
        selector = change.get("linked_sop_cell")
        if selector and isinstance(expected, list):
            ri, ci = selector
            expected = expected[ri - 1][ci - 1] if ri <= len(expected) and ci <= len(expected[ri - 1]) else None
        actual = record[sid]
        if (selector and selector[0] == 1 and selector[1] - 1 in sop_slots.get(linked, {}).get("preserve_critical", [])
                and isinstance(expected, str) and isinstance(actual, str)):
            expected = expected.rstrip().removesuffix("*").rstrip()
            actual = actual.rstrip().removesuffix("*").rstrip()
        if expected != actual:
            warnings.append({"code": "linked_value_mismatch", "slot_id": sid,
                             "message": "与主 SOP 参数不一致", "linked_sop_slot_id": linked})
    return warnings
