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
    purpose = sop.add_heading("目的 Purpose", 1)
    sop.add_comment(purpose.runs[0], text="Existing reviewer comment", author="Human reviewer")
    sop.add_paragraph("Placeholder example method text.")
    sop.add_heading("关键设备 Critical Equipment", 1)
    grid(sop, [["名称 Name", "型号 Model"], ["Previous apparatus", "Old Model"], ["备注 Note", "Template footer"]])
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
                          ["HPLC", "Previous model", "", "□合格 □不合格"],
                          ["Detector", "Old detector", "", "□合格 □不合格"]])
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
        assert "[待人工插入图谱" in word_text(main)
        assert not any(n.startswith("word/media/") for n in z.namelist())
        assert xp(main, "//w:highlight[@w:val='yellow']")
        assert "Existing reviewer comment" in word_text(xml(z.read("word/comments.xml")))
    record = Document(bundle["paths"]["record"])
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
    maps = {"record": {"slots": [{"slot_id": "RECORD:0001", "sync_group": "equipment"}]}}
    decisions = {"record": {"RECORD:0001": {"linked_sop_slot_id": "SOP:0001", "linked_sop_cell": [2, 1]}}}
    outputs = {"sop": {"written": {"SOP:0001": [["Current row"]]}},
               "record": {"written": {"RECORD:0001": "Previously linked value"}}}
    metadata = {"sop_doc_no": "SOP(C)-QC-IP999-1-003", "record_doc_no": "SOP(C)-QC-IP999-1-004-R01",
                "project_code": "IP999"}
    assert {w["code"] for w in cross_check(maps, decisions, outputs, metadata)} == {
        "document_number_mismatch", "linked_value_mismatch"
    }


if __name__ == "__main__":
    make_cases(Path(sys.argv[1]))
