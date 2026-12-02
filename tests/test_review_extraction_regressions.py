from hashlib import sha256
import json
from pathlib import Path
import sys
from zipfile import ZipFile

from docx import Document
from lxml import etree
from openpyxl import Workbook
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src/cdmo_review"))
import extract_docx
import excel_source
import harness_engine


def test_word_soft_breaks_alternate_branches_and_nested_tables():
    doc = Document()
    part = doc.sections[0].first_page_header
    part.add_table(1, 1, doc.sections[0].page_width).cell(0, 0).text = "Header table evidence"
    outer = doc.add_table(rows=1, cols=1)
    cell = outer.cell(0, 0)
    p = cell.paragraphs[0]
    p.add_run("Paragraph\tline").add_break()
    p.add_run("continued")
    el = etree.fromstring(f'''<mc:AlternateContent xmlns:mc="{extract_docx.MC}"
        xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <mc:Choice><w:r><w:t> chosen</w:t></w:r></mc:Choice>
      <mc:Fallback><w:r><w:t> unwanted duplicate</w:t></w:r></mc:Fallback>
    </mc:AlternateContent>'''.encode())
    p._p.append(el)
    p._p.append(etree.fromstring(b'''<w:ins xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:r><w:t>unaccepted</w:t></w:r></w:ins>'''))
    cell.add_table(rows=1, cols=1).cell(0, 0).text = "nested parameter"
    elements, evidence = extract_docx.extract_body(doc)
    assert len(elements) == 2
    assert elements[0]["rows"][0]["cells"][0]["nested_table_ids"] == [elements[1]["table_id"]]
    assert evidence[0]["text"] == "Paragraph line continued chosen"
    assert evidence[0]["inserted_text"] == "unaccepted"
    assert any(e["text"] == "nested parameter" and "parent_cell" in e["location"] for e in evidence)
    row = next(e for e in extract_docx.extract_header_footer(doc) if "Header table evidence" == e["text"])
    assert row["location"]["container"] == "first_page_header" and not row["annotatable"]


def workbook_with_cache(path, rows=2):
    workbook = Workbook()
    ws = workbook.active
    ws.title = "Results"
    ws.append(["Sample", "Peak Area"])
    ws.append(["A", "=AVERAGE(2,6)"])
    for i in range(3, rows + 1):
        ws.append([f"S{i}", i])
    workbook.save(path)
    with ZipFile(path) as source:
        files = {name: source.read(name) for name in source.namelist()}
    key = "xl/worksheets/sheet1.xml"
    sheet = etree.fromstring(files[key])
    ns = {"s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    sheet.remove(sheet.xpath("./s:dimension", namespaces=ns)[0])
    sheet.xpath(".//s:c[@r='B2']/s:v", namespaces=ns)[0].text = "4"
    files[key] = etree.tostring(sheet)
    with ZipFile(path, "w") as out:
        for name, value in files.items():
            out.writestr(name, value)


def test_query_and_window_expose_formula_cache(tmp_path):
    path = tmp_path / "cache.xlsx"
    workbook_with_cache(path)
    for row in (
            excel_source.query_rows(path, "Results", ["4"])["matches"][0],
            excel_source.read_row_window(path, "Results", 2, 1)["rows"][0]):
        assert row["values"][1] == {
            "coordinate": "B2", "column": 2, "value": "4", "formula": "=AVERAGE(2,6)", "cached_value": "4"
        }
    assert excel_source.query_rows(path, "Results", ["AVERAGE"])["matches"][0]["row"] == 2


def test_dimensionless_sheet_degrades_at_dynamic_row_limit(tmp_path):
    path = tmp_path / "big.xlsx"
    workbook_with_cache(path, rows=350)
    extracted = excel_source.extract_xlsx(path)
    inventory = next(item for item in extracted["inventory"] if item["sheet"] == "Results")
    assert inventory["declared_rows"] == 0 and inventory["used_rows"] == 350
    assert not inventory["inline_eligible"] and inventory["result_region_count"] == 0
    assert excel_source.read_row_window(path, "Results", 350, 1)["rows"][0]["values"][1]["value"] == "350"


def test_review_resume_filters_final_and_fingerprints_reuse(tmp_path, monkeypatch):
    monkeypatch.setattr(harness_engine, "ROOT", tmp_path)
    store = tmp_path / "output"
    monkeypatch.setattr(harness_engine, "STORE", store)
    nested = tmp_path / "workspace/input/team"
    nested.mkdir(parents=True)
    source = nested / "report.docx"
    source.write_bytes(b"original")
    assert harness_engine.execute("list_inputs", {}, "owner")["files"][0]["path"].endswith("/team/report.docx")

    run, final = "a" * 24, "b" * 24
    draft = {"owner": "owner", "version": harness_engine.CURRENT_STATE_VERSION,
             "sources": {"report": str(source)}, "hashes": {"report": sha256(b"original").hexdigest()}, "opened_at": 1}
    for run_id, snapshot in ((run, draft), (final, {**draft, "finalized_at": 2, "opened_at": 2})):
        folder = store / run_id
        folder.mkdir(parents=True)
        (folder / "light_state.json").write_text(json.dumps(snapshot), encoding="utf-8")
    assert harness_engine.execute("_find_owned_run", {}, "owner") == {"run_id": run}
    monkeypatch.setattr(harness_engine.review, "load_light_state", lambda folder: (draft, {}, {}))
    harness_engine._verified_digest.cache_clear()
    assert harness_engine._owned_folder(run, "owner") == store / run
    assert harness_engine._owned_folder(run, "owner") == store / run
    assert harness_engine._verified_digest.cache_info().hits == 1
    source.write_bytes(b"modified source")
    with pytest.raises(ValueError, match="source changed"):
        harness_engine._owned_folder(run, "owner")
