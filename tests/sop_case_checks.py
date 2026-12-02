"""Read-only validation of local cases and generated dry-run documents."""
import json
from pathlib import Path
import sys
from zipfile import ZipFile

from docx import Document
from lxml import etree as ET

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))
from cdmo_sop.qa_validator import validate_word
from cdmo_sop.sop_writer import locate
from cdmo_sop.source_parser import docx_source, method_identity, word_text, xml, xp
from cdmo_sop.template_inspector import inspect_template


def names_for(directory, pattern):
    paths = sorted(directory.rglob(pattern))
    assert paths, f"No matching case: {pattern}"
    return paths


def real_cases(directory):
    docx = sorted(directory.rglob("*.docx"))
    methods = {"protein-content", "polysorbate-80"}
    data = {}
    for path in docx:
        if not path.name.upper().startswith("TR("):
            continue
        report = docx_source(path)
        method = report["method"]
        if method not in methods:
            continue
        assert method not in data, f"Multiple source reports for {method}"
        sources = list(report["items"].values())
        assert sum(item["kind"] == "table" for item in sources) > 5
        data[method] = {"evidence_blocks": len(sources),
                        "pending_revisions": sum(item["revision_pending"] for item in sources)}
    assert set(data) == methods, "Expected both method development reports in the case directory"
    for identity in sorted(methods):
        refs = [p for p in docx if not p.name.upper().startswith("TR(") and "IPXXX" not in p.name
                and method_identity(p.stem) == identity]
        refs = {("record" if "检验记录" in p.name or "检测记录" in p.name else "sop"): p for p in refs}
        assert set(refs) == {"sop", "record"}
        for role, path in refs.items():
            template = inspect_template(path, role)
            assert template["method"] == identity and len(template["tables"]) >= 8
            data[identity][role] = {"tables": len(template["tables"]), "sections": len(Document(path).sections),
                                    "protected": sum(slot["protected"] for slot in template["slots"])}
        assert data[identity]["record"]["protected"] >= 20
    examples = names_for(directory, "*IPXXX*.docx")
    sop = next(p for p in examples if "-R01-" not in p.name)
    r01 = next(p for p in examples if "-R01-" in p.name)
    template = inspect_template(sop, "sop")
    record = inspect_template(r01, "record")
    figures = sum(slot["kind"] == "figure_placeholder" for slot in template["slots"])
    protected = sum(slot["protected"] for slot in record["slots"])
    with ZipFile(r01) as z:
        body = xml(z.read("word/document.xml"))
        assert xp(body, "//w:vMerge") and "□" in word_text(body)
        for slot in record["slots"]:
            if slot["kind"] == "table_kv":
                assert "□" not in word_text(locate({"word/document.xml": body}, slot))
    assert figures >= 1 and protected > 50 and len(Document(sop).sections) >= 3
    data["peptide_template"] = {"historical_figure_slots": figures, "protected_record_areas": protected,
                                "sections": len(Document(sop).sections)}
    print(json.dumps(data, ensure_ascii=False))


def bundle(sop, record, original):
    for path in (sop, record):
        validate_word(path)
    with ZipFile(sop) as z:
        body = xml(z.read("word/document.xml"))
        assert not xp(body, "//w:drawing | //w:pict")
        assert "Figure 1 Original caption" in word_text(body)
        assert xp(body, "//w:highlight[@w:val='yellow']")
        assert xp(body, "//w:commentReference")
        assert "word/comments.xml" in z.namelist()
    template = inspect_template(Path(original), "record")
    with ZipFile(original) as before, ZipFile(record) as after:
        part = "word/document.xml"
        before_parts = {part: xml(before.read(part))}
        after_parts = {part: xml(after.read(part))}
        for slot in template["slots"]:
            if slot["protected"]:
                get_bytes = lambda parts: ET.tostring(locate(parts, slot), with_tail=False)
                assert get_bytes(before_parts) == get_bytes(after_parts), slot["slot_id"]
    assert Document(record).tables[0].cell(1, 1).text == "Mock A"
    print("DOCX integrity, figure removal, comments and protected R01 XML verified")


if __name__ == "__main__":
    if sys.argv[1] == "case":
        real_cases(Path(sys.argv[2]))
    elif sys.argv[1] == "bundle":
        bundle(*sys.argv[2:])
