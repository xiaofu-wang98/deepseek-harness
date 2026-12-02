import base64
from io import BytesIO
from pathlib import Path
import sys
from zipfile import ZipFile

from docx import Document

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))
from cdmo_sop.qa_validator import validate_word
from cdmo_sop.source_parser import A, P, PR, R, docx_source, pptx_source, word_text, xml, xp
from cdmo_sop.worker import Engine

PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jD1sAAAAASUVORK5CYII="


def grid(document, rows):
    table = document.add_table(rows=len(rows), cols=len(rows[0]))
    table.style = "Table Grid"
    for row, values in zip(table.rows, rows):
        for cell, value in zip(row.cells, values):
            cell.text = value
            cell.paragraphs[0].runs[0].bold = True
    return table


def ppt_fixture(path):
    presentation = f'<p:presentation xmlns:p="{P}" xmlns:r="{R}"><p:sldIdLst><p:sldId id="256" r:id="rId7"/><p:sldId id="257" r:id="rId2"/></p:sldIdLst></p:presentation>'
    def rel(rows):
        return f'<Relationships xmlns="{PR}">' + "".join(
            f'<Relationship Id="{i}" Type="{R}/{kind}" Target="{target}"/>' for i, kind, target in rows
        ) + "</Relationships>"
    with ZipFile(path, "w") as z:
        z.writestr("ppt/presentation.xml", presentation)
        z.writestr("ppt/_rels/presentation.xml.rels", rel([
            ("rId7", "slide", "slides/slide9.xml"), ("rId2", "slide", "slides/slide2.xml")]))
        for number, label in [(9, "Alternate condition"), (2, "Review criteria")]:
            z.writestr(f"ppt/slides/slide{number}.xml",
                       f'<p:sld xmlns:p="{P}" xmlns:a="{A}"><p:sp><p:txBody><a:p><a:r><a:t>{label}</a:t></a:r></a:p>'
                       f'</p:txBody></p:sp><a:tbl><a:tr><a:tc><a:txBody><a:p><a:r><a:t>6.5</a:t></a:r>'
                       f'</a:p></a:txBody></a:tc></a:tr></a:tbl></p:sld>')
        z.writestr("ppt/slides/_rels/slide9.xml.rels", rel([("rIdA", "notesSlide", "../notesSlides/notesSlide16.xml")]))
        z.writestr("ppt/notesSlides/notesSlide16.xml",
                   f'<p:notes xmlns:p="{P}" xmlns:a="{A}"><p:sp><p:nvSpPr><p:nvPr><p:ph type="body"/>'
                   f'</p:nvPr></p:nvSpPr><p:txBody><a:p><a:r><a:t>Speaker note</a:t></a:r></a:p>'
                   f'</p:txBody></p:sp></p:notes>')


def make_cases(root):
    inputs = root / "workspace/input"
    templates = root / "workspace/templates/sop"
    inputs.mkdir(parents=True)
    templates.mkdir(parents=True)
    report_path = inputs / "TR(G)-AD-IP999-1-001 Protein Content.docx"
    report = Document()
    report.add_heading("蛋白质含量 HPLC / Protein Content", 1)
    report.add_paragraph("Use validated chromatographic equipment for measurement.")
    grid(report, [["名称 Name", "型号 Model"], ["HPLC", "Mock A"], ["Detector", "Mock B"]])
    report.save(report_path)
    ppt_fixture(inputs / "Supplement.pptx")

    sop = Document()
    header = sop.sections[0].header.paragraphs[0]
    header.add_run("文件编号 Document No. SOP(C)-QC-IP")
    header.add_run("XXX-1-XXX")
    purpose = sop.add_heading("IPXXX 目的 Purpose", 1)
    sop.add_comment(purpose.runs[0], text="Existing reviewer comment", author="Human reviewer")
    sop.add_paragraph("Placeholder example method text.")
    sop.add_heading("关键设备 Critical Equipment", 1)
    grid(sop, [["名称 Name", "型号 Model"], ["Previous apparatus *", "Old Model"], ["备注 Note", "Template footer"]])
    sop.add_heading("注意事项 Precautions", 1)
    sop.add_paragraph("Example missing data.")
    sop.add_picture(BytesIO(base64.b64decode(PNG)))
    sop.add_paragraph("Figure 1 Original caption")
    sop.save(templates / "Protein Content SOP.docx")

    record = Document()
    rheader = record.sections[0].header.paragraphs[0]
    rheader.add_run("文件编号 Document No. SOP(C)-QC-IPXXX-1-XXX-R01")
    record.add_heading("关键设备 Critical Equipment", 1)
    table = grid(record, [["名称 Name", "型号 Model", "批号 Batch No.", "判定 Judgement"],
                          ["", "", "", "□合格 □不合格"],
                          ["", "", "", "□合格 □不合格"]])
    table.cell(1, 2).merge(table.cell(2, 2))
    record.add_heading("记录 Record", 1)
    record.add_paragraph("")
    record.save(templates / "Protein Content R01.docx")
    return {
        "source_docx": report_path.name, "extra_pptx": "Supplement.pptx",
        "sop_template_docx": "Protein Content SOP.docx", "record_template_docx": "Protein Content R01.docx",
        "project_code": "IP999", "sop_doc_no": "SOP(C)-QC-IP999-1-003",
    }


def test_engine(tmp_path):
    import pytest
    args = make_cases(tmp_path)
    engine = Engine(tmp_path)
    owner = "test owner"
    def call(tool, payload):
        return engine.run("sop_" + tool, payload, owner)["result"]
    assert len(call("list_assets", {})["templates"]) == 2
    opened = call("open_session", args)
    run = {"run_id": opened["run_id"]}
    with pytest.raises(ValueError, match="another session"):
        engine.run("sop_open_session", {"resume_run_id": run["run_id"]}, "another owner")
    report = call("read_source", {**run, "file_alias": "REPORT", "mode": "table", "index_or_range": 1})
    assert report["items"][1]["source_ref"] == "REPORT:T1:R2"
    ppt = pptx_source(tmp_path / "workspace/input/Supplement.pptx", force_ooxml=True)
    assert ppt["items"]["PPT1:S1"]["notes"] == "Speaker note"
    assert ppt["items"]["PPT1:S1"]["tables"] == [[["6.5"]]]
    assert ppt["items"]["PPT1:S2"]["text"] == "Review criteria"
    maps = call("get_template_map", {**run, "include_protected": True, "limit": 32})
    assert call("finalize_bundle", run)["status"] == "pending_slots"
    list_slot = next(s for s in maps["sop"]["slots"] if s["kind"] == "table_list")
    protected = next(s for s in maps["record"]["slots"] if s["protected"])
    with pytest.raises(ValueError, match="Protected"):
        call("fill_slot", {**run, "target": "record", "slot_id": protected["slot_id"], "action": "missing_manual"})
    with pytest.raises(ValueError, match="numbers"):
        call("fill_slot", {**run, "target": "sop", "slot_id": list_slot["slot_id"], "action": "fill",
                           "content": [["HPLC", "99.4"]], "source_refs": ["REPORT:T1:R2"]})
    call("fill_slot", {**run, "target": "sop", "slot_id": list_slot["slot_id"], "action": "fill",
                       "content": [["HPLC", "Mock A"], ["Detector", "Mock B"], ["Detector", "Mock B"]],
                       "source_refs": ["REPORT:T1:R2", "REPORT:T1:R3"]})
    for slot in maps["sop"]["slots"]:
        if not slot["protected"] and not slot.get("default") and slot != list_slot:
            call("fill_slot", {**run, "target": "sop", "slot_id": slot["slot_id"], "action": "missing_manual",
                               "missing_reason": "示例需要复核"})
    for index, slot in enumerate(s for s in maps["record"]["slots"] if s.get("sync_group")):
        call("fill_slot", {**run, "target": "record", "slot_id": slot["slot_id"], "action": "fill",
                           "linked_sop_slot_id": list_slot["slot_id"],
                           "linked_sop_cell": [index // 2 + 1, index % 2 + 1]})
    assert Engine(tmp_path).run("sop_open_session", {"resume_run_id": run["run_id"]}, owner)["result"]["resumed"]
    bundle = call("finalize_bundle", run)
    assert bundle["status"] == "draft_needs_review"
    assert bundle["cross_check_warnings"] == []
    assert call("finalize_bundle", run) == bundle
    for output in bundle["paths"].values():
        validate_word(output)
    sop = Document(bundle["paths"]["sop"])
    assert len(sop.tables[0].rows) == 5
    assert sop.tables[0].rows[-1].cells[0].text == "备注 Note"
    assert sop.tables[0].rows[1].cells[1].paragraphs[0].runs[0].bold
    with ZipFile(bundle["paths"]["sop"]) as z:
        main = xml(z.read("word/document.xml"))
        assert not xp(main, "//w:drawing | //w:pict")
        assert "Figure 1 Original caption" in word_text(main)
        assert "IP999 目的 Purpose" in word_text(main)
        assert not any(marker in word_text(main) for marker in ("IPXXX", "[待补录]", "[待人工补录", "[待人工插入图谱"))
        assert sop.tables[0].rows[1].cells[0].text == "HPLC *"
        assert not any(n.startswith("word/media/") for n in z.namelist())
        assert xp(main, "//w:highlight[@w:val='yellow']")
        assert "Existing reviewer comment" in word_text(xml(z.read("word/comments.xml")))
    record = Document(bundle["paths"]["record"])
    assert record.tables[0].cell(1, 0).text == "HPLC"
    assert record.tables[0].cell(1, 1).text == "Mock A"
    original = Document(tmp_path / "workspace/templates/sop/Protein Content R01.docx")
    assert record.tables[0].cell(1, 2).text == original.tables[0].cell(1, 2).text
    assert record.tables[0].cell(1, 3).text == "□合格 □不合格"
    assert record.tables[0].cell(1, 2)._tc is record.tables[0].cell(2, 2)._tc
    assert "SOP(C)-QC-IP999-1-003-R01" in record.sections[0].header.paragraphs[0].text


def test_method_mismatch_and_fingerprint(tmp_path):
    import pytest
    args = make_cases(tmp_path)
    template = tmp_path / "workspace/templates/sop"
    (template / args["sop_template_docx"]).rename(template / "肽图 SOP.docx")
    engine = Engine(tmp_path)
    with pytest.raises(ValueError, match="identities differ"):
        engine.run("sop_open_session", {**args, "sop_template_docx": "肽图 SOP.docx"}, "owner")
    (template / "肽图 SOP.docx").rename(template / args["sop_template_docx"])
    opened = engine.run("sop_open_session", args, "owner")["result"]
    (template / args["sop_template_docx"]).write_bytes(b"changed")
    with pytest.raises(ValueError, match="fingerprint changed"):
        engine.run("sop_open_session", {"resume_run_id": opened["run_id"]}, "owner")


def test_single_document_requires_figure_disposition(tmp_path):
    args = make_cases(tmp_path)
    args.pop("record_template_docx")
    args.pop("sop_doc_no")
    engine = Engine(tmp_path)
    opened = engine.run("sop_open_session", args, "owner")["result"]
    assert opened["targets"] == ["sop"]
    run = {"run_id": opened["run_id"]}
    mapping = engine.run("sop_get_template_map", run, "owner")["result"]["sop"]["slots"]
    figure = next(s["slot_id"] for s in mapping if s["kind"] == "figure_placeholder")
    for slot in mapping:
        if slot.get("default") or slot["slot_id"] == figure:
            continue
        change = {**run, "target": "sop", "slot_id": slot["slot_id"], "action": "missing_manual",
                  "missing_reason": "Needs source review"}
        engine.run("sop_fill_slot", change, "owner")
    waiting = engine.run("sop_finalize_bundle", run, "owner")["result"]
    assert waiting["unclosed_slots"] == {"sop": [figure]}
    engine.run("sop_fill_slot", {**run, "target": "sop", "slot_id": figure, "action": "missing_manual",
                                "missing_reason": "Insert correct figure"}, "owner")
    bundle = engine.run("sop_finalize_bundle", run, "owner")["result"]
    assert set(bundle["paths"]) == {"sop"}
    assert any(item["reason"] == "文件编号缺失" for item in bundle["missing"])
    validate_word(bundle["paths"]["sop"])


def test_resuming_a_finalized_run_blocks_a_legacy_placeholder(tmp_path):
    import pytest
    args = make_cases(tmp_path)
    args.pop("record_template_docx")
    engine = Engine(tmp_path)
    opened = engine.run("sop_open_session", args, "owner")["result"]
    run = {"run_id": opened["run_id"]}
    slots = engine.run("sop_get_template_map", run, "owner")["result"]["sop"]["slots"]
    for slot in slots:
        if not slot.get("default"):
            engine.run("sop_fill_slot", {**run, "target": "sop", "slot_id": slot["slot_id"],
                       "action": "missing_manual", "missing_reason": "Needs source review"}, "owner")
    bundle = engine.run("sop_finalize_bundle", run, "owner")["result"]
    legacy = Document(bundle["paths"]["sop"])
    legacy.add_paragraph("[待补录]")
    legacy.save(bundle["paths"]["sop"])
    with pytest.raises(ValueError, match="Unresolved SOP placeholder"):
        engine.run("sop_open_session", {"resume_run_id": run["run_id"]}, "owner")
    with pytest.raises(ValueError, match="Unresolved SOP placeholder"):
        engine.run("sop_finalize_bundle", run, "owner")


def test_deleted_text_is_excluded_and_pending_source_is_flagged(tmp_path):
    from docx.oxml import OxmlElement
    doc = Document()
    paragraph = doc.add_paragraph("Confirmed")
    for tag, content in [("ins", " tracked-new"), ("del", " tracked-deleted")]:
        revision = OxmlElement("w:" + tag)
        run = OxmlElement("w:r")
        value = OxmlElement("w:t" if tag == "ins" else "w:delText")
        value.text = content
        run.append(value)
        revision.append(run)
        paragraph._p.append(revision)
    report = tmp_path / "Report.docx"
    doc.save(report)
    first = docx_source(report)["items"]["REPORT:P1"]
    assert first["text"] == "Confirmed tracked-new"
    assert first["revision_pending"] is True


def test_qa_detects_changed_link_and_document_pair():
    from cdmo_sop.qa_validator import cross_check
    maps = {"sop": {"slots": [{"slot_id": "SOP:0020", "kind": "metadata"}]},
            "record": {"slots": [{"slot_id": "RECORD:0001", "sync_group": "equipment"},
                                 {"slot_id": "RECORD:0020", "kind": "header_footer"}]}}
    decisions = {"record": {"RECORD:0001": {"linked_sop_slot_id": "SOP:0001", "linked_sop_cell": [2, 1]}}}
    outputs = {"sop": {"written": {"SOP:0001": [["Current row"]]}},
               "record": {"written": {"RECORD:0001": "Previously linked value"}}}
    metadata = {"sop_doc_no": "SOP(C)-QC-IP999-1-003", "record_doc_no": "SOP(C)-QC-IP999-1-004-R01",
                "project_code": "IP999"}
    warnings = {warning["code"]: warning for warning in cross_check(maps, decisions, outputs, metadata)}
    assert set(warnings) == {"document_number_mismatch", "linked_value_mismatch"}
    number_warning = warnings["document_number_mismatch"]
    assert (number_warning["target"], number_warning["slot_id"], number_warning["linked_sop_slot_id"]) == (
        "record", "RECORD:0020", "SOP:0020")
    project_warning = next(warning for warning in cross_check(
        maps, decisions, outputs, {**metadata, "project_code": "IP998"})
        if warning["code"] == "project_mismatch")
    assert (project_warning["slot_id"], project_warning["linked_sop_slot_id"]) == ("RECORD:0020", "SOP:0020")


def test_decimal_evidence_whole_numbers_grouping_ranges_and_steps():
    from decimal import Decimal
    from cdmo_sop.worker import _number_values
    assert _number_values("1. Add 10.0\n2) Hold 20-30\n（3）Read 1,000") == {
        Decimal(10), Decimal(20), Decimal(30), Decimal(1000)
    }
    assert _number_values("10 1000 20–30") == _number_values("（1）10.0 1,000 20-30")
    assert _number_values("-20--10 0,5 +0.5") == {Decimal(-20), Decimal(-10), Decimal("0.5")}


def test_source_order_caption_header_image_search_and_long_table(tmp_path):
    from cdmo_sop.source_parser import read_source
    doc = Document()
    doc.sections[0].header.add_table(1, 1, doc.sections[0].page_width).cell(0, 0).text = "Header Flow rate"
    doc.add_heading("Conditions", 1)
    doc.add_paragraph("表 1 Parameters", style="Caption")
    grid(doc, [["名称 Name", "流速 Flow rate"]] + [["流动相", str(i)] for i in range(35)])
    doc.add_heading("Confirmation", 1)
    doc.add_picture(BytesIO(base64.b64decode(PNG)))
    saved = tmp_path / "source.docx"
    doc.save(saved)
    source = docx_source(saved)
    table = source["items"]["REPORT:T1"]
    assert source["outline"].index("REPORT:T1") < source["outline"].index("REPORT:P3")
    assert table["title"] == "表 1 Parameters" and table["section_path"] == ["Conditions"]
    assert table["header_preview"] == ["名称 Name", "流速 Flow rate"]
    assert source["items"]["REPORT:P4"]["has_images"]
    assert "Header Flow rate" in source["items"]["REPORT:H1:T1:R1"]["text"]
    assert read_source(source, "search", keywords=["流速", "header"])["items"][0]["source_ref"] == "REPORT:H1:T1:R1"
    first = read_source(source, "table", 1)
    assert len(first["items"]) == 20 and first["next_offset"] == 20
    assert len(read_source(source, "table", 1, limit=99)["items"]) == 30


def test_blank_shading_native_comments_and_legacy_text_rejected(tmp_path):
    import pytest
    from cdmo_sop.sop_writer import write_document
    from cdmo_sop.template_inspector import inspect_template
    template = tmp_path / "blank SOP.docx"
    document = Document()
    table = grid(document, [["名称 Name", "值 Value"], ["Flow", "old value"]])
    table.cell(1, 1).add_paragraph("old paragraph")
    document.save(template)
    maps = inspect_template(template, "sop")
    position = next(s for s in maps["slots"] if s["address"] == [0, 1, 1])
    out = tmp_path / "draft.docx"
    write_document(template, maps, {position["slot_id"]: {"action": "missing_manual", "missing_reason": "conflict",
                   "source_refs": ["REPORT:P1", "PPT1:S1"]}}, {"project_code": "PX3B"}, out)
    validate_word(out)
    with ZipFile(out) as package:
        main = xml(package.read("word/document.xml"))
        target = xp(main, "//w:tr[2]/w:tc[2]")[0]
        assert not word_text(target).strip()
        assert len(xp(target, "./w:p")) == 1
        assert xp(target, "./w:tcPr/w:shd/@w:fill") == ["FFF200"]
        assert xp(target, ".//w:highlight/@w:val") == ["yellow"]
        assert xp(target, "./w:p/w:commentRangeStart")
        assert "conflict | 来源 REPORT:P1、PPT1:S1" in word_text(xml(package.read("word/comments.xml")))
    broken = Document()
    broken.add_paragraph("[待人工补录：旧占位符]")
    broken.save(out)
    with pytest.raises(ValueError, match="SOP placeholder"):
        validate_word(out)


def test_config_loaded_on_match_and_record_r02(tmp_path, monkeypatch):
    from cdmo_sop.rules import load_rules
    from cdmo_sop.worker import _metadata
    config = tmp_path / "rules.json"
    config.write_text('{"methods":{"custom-method":"匹配自定义检测"},"default_record_suffix":"-R02"}',
                      encoding="utf-8")
    monkeypatch.setenv("CDMO_SOP_RULES_PATH", str(config))
    assert docx_source(make_rule_report(tmp_path))["method"] == "custom-method"
    result = _metadata({"project_code": "PX3B", "sop_doc_no": "SOP(C)-QC-PX3B-1-009",
                        "record_template_docx": "record.docx"}, tmp_path / "x.docx", load_rules())
    assert result["record_doc_no"] == "SOP(C)-QC-PX3B-1-009-R02"


def make_rule_report(root):
    doc = Document()
    doc.add_heading("匹配自定义检测", 1)
    path = root / "method.docx"
    doc.save(path)
    return path


def test_worker_event_cursor_sends_delta_only(tmp_path):
    args = make_cases(tmp_path)
    engine = Engine(tmp_path)
    session = engine.run("sop_open_session", args, "owner")
    assert [e["seq"] for e in session["new_events"]] == [1]
    run = {"run_id": session["result"]["run_id"]}
    read = engine.run("sop_read_source", {**run, "file_alias": "REPORT", "mode": "outline"},
                      "owner", event_after=1)
    assert [e["seq"] for e in read["new_events"]] == [2]
    assert "decisions" not in read["snapshot"] and "templates" not in read["snapshot"]


def test_ppt_groups_smartart_images_and_explicit_table_pagination(tmp_path):
    from cdmo_sop.source_parser import DGM, MC, read_source
    original = tmp_path / "fixture.pptx"
    ppt_fixture(original)
    with ZipFile(original) as package:
        entries = {name: package.read(name) for name in package.namelist()}
    slide_name = "ppt/slides/slide9.xml"
    slide = entries[slide_name].decode()
    many = "".join(f"<a:tr><a:tc><a:txBody><a:p><a:r><a:t>{i}-{'x' * 160}</a:t></a:r></a:p>"
                   "</a:txBody></a:tc></a:tr>" for i in range(34))
    extra = (f'<p:grpSp><p:sp><p:txBody><a:p><a:r><a:t>Group flow rate</a:t></a:r></a:p></p:txBody></p:sp></p:grpSp>'
             f'<mc:AlternateContent xmlns:mc="{MC}"><mc:Choice><p:pic/></mc:Choice>'
             f'<mc:Fallback><p:sp><p:txBody><a:p><a:r><a:t>Fallback copy</a:t></a:r></a:p>'
             f'</p:txBody></p:sp></mc:Fallback></mc:AlternateContent>'
             f'<dgm:relIds xmlns:dgm="{DGM}" xmlns:r="{R}" r:dm="rIdB"/><a:tbl>{many}</a:tbl>')
    entries[slide_name] = slide.replace("</p:sld>", extra + "</p:sld>").encode()
    rel_path = "ppt/slides/_rels/slide9.xml.rels"
    entries[rel_path] = entries[rel_path].replace(b"</Relationships>",
        f'<Relationship Id="rIdB" Type="{R}/diagramData" Target="../diagrams/data4.xml"/></Relationships>'.encode())
    entries["ppt/diagrams/data4.xml"] = (f'<dgm:dataModel xmlns:dgm="{DGM}" xmlns:a="{A}"><dgm:ptLst><dgm:pt>'
        '<dgm:t><a:p><a:r><a:t>SmartArt Signal</a:t></a:r></a:p></dgm:t></dgm:pt></dgm:ptLst></dgm:dataModel>').encode()
    with ZipFile(original, "w") as package:
        for key, value in entries.items():
            package.writestr(key, value)
    source = pptx_source(original, force_ooxml=True)
    slide = read_source(source, "slide", 1)["items"][0]
    assert slide["has_images"] and slide["truncated"]
    assert "Group flow rate" in slide["text"] and "SmartArt Signal" in slide["text"]
    assert "Fallback copy" not in slide["text"]
    key = slide["table_refs"][1]["source_ref"]
    assert read_source(source, "table", key, offset=30)["total"] == 34
    assert len(read_source(source, "table", key, offset=30)["items"]) == 4


if __name__ == "__main__":
    make_cases(Path(sys.argv[1]))
