import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from openpyxl import load_workbook, Workbook

import sys
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src/cdmo_review"))
import lightweight_review as light


def paragraph(text, project="项目A", pid="P000001"):
    return {"id": pid, "text": text, "heading_path": [project], "project_id": project,
            "location": {"paragraph_id": pid, "section": [project]}, "kind": "paragraph"}


def table(grid, project="项目A", tid="T001", number="1", title="结果"):
    item = {"id": tid, "grid": grid, "heading_path": [project], "project_id": project,
            "original_number": number, "title": title, "footnotes": "", "kind": "table",
            "location": {"table_id": tid, "section": [project]}}
    item["profile"] = light.profile_table(item)
    return item


def detect(text, grid, **kwargs):
    p = paragraph(text, kwargs.get("paragraph_project", "项目A"))
    t = table(grid, kwargs.get("table_project", "项目A"), number=kwargs.get("number", "1"))
    t["footnotes"] = kwargs.get("footnotes", "")
    relations = light.build_relations([p], [t])
    return light.deterministic_candidates([p], [t], relations), relations


class HiddenConclusionCases(unittest.TestCase):
    def test_01_overall_decline_but_chinese_and_english_claim_increase(self):
        found, _ = detect("结果呈上升趋势。The results increased.", [["时间", "结果"], ["T0", "10"], ["T1", "8"], ["T2", "6"]])
        self.assertIn("direction_mismatch", {x["kind"] for x in found})

    def test_02_identical_is_not_statistical_non_significance(self):
        bad, _ = detect("表1结果完全相同。", [["样品", "结果"], ["A", "10.0"], ["B", "12.0"]])
        normal, _ = detect("表1结果一致，差异无显著统计意义。", [["样品", "结果"], ["A", "10.0"], ["B", "12.0"]])
        self.assertIn("universal_claim_counterexample", {x["kind"] for x in bad})
        self.assertNotIn("universal_claim_counterexample", {x["kind"] for x in normal})

    def test_03_all_pass_claim_has_explicit_standard_counterexample(self):
        found, _ = detect("表1接受标准≤5，结果均符合。", [["样品", "结果"], ["A", "4"], ["B", "6"]])
        item = next(x for x in found if x["kind"] == "all_pass_counterexample")
        self.assertEqual(item["calculation"]["failures"][-1]["value"], "6")

    def test_04_footnoted_condition_difference_is_not_auto_reported(self):
        found, _ = detect("表1结果完全相同；不同条件造成的差异见脚注。", [["条件", "结果"], ["A", "10"], ["B", "15"]], footnotes="注：B为高温条件")
        self.assertNotIn("universal_claim_counterexample", {x["kind"] for x in found})

    def test_05_rounding_explanation_is_not_auto_reported(self):
        found, _ = detect("表1结果完全相同（显示精度为1位小数，原始值已四舍五入）。", [["样品", "结果"], ["A", "10.04"], ["B", "10.05"]])
        self.assertNotIn("universal_claim_counterexample", {x["kind"] for x in found})

    def test_06_explicit_reference_links_across_sections(self):
        found, relations = detect("最终结论见表1，结果呈下降趋势。", [["时间", "结果"], ["T0", "1"], ["T1", "2"]], paragraph_project="最终结论", table_project="实验结果")
        self.assertEqual(relations[0]["candidates"][0]["score"], 100)
        self.assertIn("direction_mismatch", {x["kind"] for x in found})

    def test_07_bilingual_direction_reversal_is_candidate_even_when_math_is_correct(self):
        found, _ = detect("结果呈上升趋势。The results decreased.", [["时间", "结果"], ["T0", "10"], ["T1", "8"]])
        self.assertIn("bilingual_or_scope_direction_conflict", {x["kind"] for x in found})

    def test_08_last_row_of_large_table_is_not_skipped(self):
        grid = [["样品", "结果"]] + [[f"S{i}", "4"] for i in range(1, 100)] + [["S100", "9"]]
        found, _ = detect("表1接受标准≤5，全部符合。", grid)
        failures = next(x for x in found if x["kind"] == "all_pass_counterexample")["calculation"]["failures"]
        self.assertTrue(any(x["row"] == 101 and x["value"] == "9" for x in failures))

    def test_method_mechanism_is_not_treated_as_a_result_direction(self):
        found, _ = detect("随着温度上升，蛋白展开并使荧光信号增加。", [["样品", "Tm"], ["A", "59.0"], ["B", "58.6"]])
        self.assertNotIn("direction_mismatch", {x["kind"] for x in found})

    def test_identical_method_wording_is_not_a_data_claim(self):
        found, _ = detect("The experimental procedure was identical to the N-terminal method.", [["样品", "结果"], ["A", "10"], ["B", "15"]])
        self.assertNotIn("universal_claim_counterexample", {x["kind"] for x in found})


class CalculationScannerTests(unittest.TestCase):
    def test_disulfide_ppm_error_is_the_only_anomaly(self):
        grid = [
            ["连接肽段", "连接位点", "理论分子量Theoretical mass (Da)", "批次RS", "[横向合并延续自 R1C4]", "批次DS", "[横向合并延续自 R1C6]"],
            ["[纵向合并延续自 R1C1]", "[纵向合并延续自 R1C2]", "[纵向合并延续自 R1C3]", "实测分子量Measured mass (Da)", "偏差Mass error (ppm)", "实测分子量Measured mass (Da)", "偏差Mass error (ppm)"],
            ["A/B", "C1/C2", "1250.0000", "1250.0075", "6.0", "1250.0050", "4.0"],
            ["C/D", "C3/C4", "2500.0000", "2500.0050", "2.0", "2500.0100", "-4.0"],
        ]
        item = table(grid, project="二硫键", tid="T001", number="1", title="二硫键鉴定")
        item.update({"rows": len(grid), "columns": len(grid[0]), "header_row_count": 2, "footnote_row_numbers": [], "merges": []})
        candidates, coverage = light.scan_calculations([item], [])
        ppm = [x for x in candidates if x["kind"] == "ppm_mismatch"]
        self.assertEqual(len(ppm), 1)
        self.assertEqual(ppm[0]["location"]["row"], 4)
        self.assertEqual(ppm[0]["calculation"]["reported_ppm"], "-4.0")
        self.assertAlmostEqual(float(ppm[0]["calculation"]["calculated_ppm"]), 4.0, places=3)
        ppm_coverage = next(x for x in coverage[0]["checks"] if x["checker"] == "ppm")
        self.assertEqual(ppm_coverage["checked"], 4)
        self.assertEqual(ppm_coverage["anomalies"], 1)

    def test_ppm_rounding_interval_does_not_create_false_candidate(self):
        grid = [["理论分子量Theoretical mass (Da)", "实测分子量Measured mass (Da)", "偏差Mass error (ppm)"],
                ["1000.0", "1000.1", "100.0"]]
        item = table(grid, project="质量", tid="T001")
        item.update({"rows": 2, "columns": 3, "header_row_count": 1, "footnote_row_numbers": [], "merges": []})
        candidates, _ = light.scan_calculations([item], [])
        self.assertFalse([x for x in candidates if x["kind"] == "ppm_mismatch"])

    def test_explicit_absolute_difference_is_checked_but_undefined_d_is_not(self):
        definition = table([["缩写", "定义"], ["D", "Absolute Difference绝对差值"]], project="定义", tid="T001")
        definition.update({"rows": 2, "columns": 2, "header_row_count": 1, "footnote_row_numbers": [], "merges": []})
        result = table([["时间", "结果"], ["0h", "1.00"], ["24h", "1.20"], ["D0h-24h", "0.10"]], project="稳定性", tid="T002")
        result.update({"rows": 4, "columns": 2, "header_row_count": 1, "footnote_row_numbers": [], "merges": []})
        candidates, _ = light.scan_calculations([definition, result], [])
        self.assertEqual(len([x for x in candidates if x["kind"] == "absolute_difference_mismatch"]), 1)
        candidates_without_definition, coverage = light.scan_calculations([result], [])
        self.assertFalse([x for x in candidates_without_definition if x["kind"] == "absolute_difference_mismatch"])
        check = next(x for x in coverage[0]["checks"] if x["checker"] == "difference")
        self.assertEqual(check["status"], "ambiguous")


class LightweightArtifactsTests(unittest.TestCase):
    def _comparison_sources(self, folder):
        report = folder / "report.docx"
        doc = Document(); doc.add_heading("程序", level=1); doc.add_heading("一级结构", level=2); doc.add_heading("含量测定", level=3)
        doc.add_paragraph("表1结果显示呈下降趋势。")
        doc.add_paragraph("表1 含量结果")
        tab = doc.add_table(rows=3, cols=2)
        for r, values in enumerate((("样品", "结果"), ("A", "10.0"), ("B", "12.0"))):
            for c, value in enumerate(values): tab.cell(r, c).text = value
        doc.save(report)
        protocol = folder / "protocol.docx"
        doc = Document(); doc.add_heading("程序", level=1); doc.add_heading("一级结构", level=2); doc.add_heading("含量测定", level=3)
        doc.add_paragraph("样品A和B均应进行含量测定，结果按批准标准评价。")
        doc.save(protocol)
        raw = folder / "raw.xlsx"; wb = Workbook(); ws = wb.active; ws.title = "含量测定"
        ws.append(["样品", "结果"]); ws.append(["A", 10.0]); ws.append(["B", 13.0]); wb.save(raw)
        return report, protocol, raw

    def test_multi_source_requires_confirmation_before_run_creation(self):
        with tempfile.TemporaryDirectory() as td:
            folder = Path(td); report, protocol, raw = self._comparison_sources(folder)
            with patch.object(light, "STORE", folder / "runs"):
                proposed = light.open_light(report, "owner", protocol, [raw], False)
                self.assertTrue(proposed["confirmation_required"])
                self.assertEqual(proposed["document_route"], "protocol_report")
                self.assertTrue(proposed["raw_data_enabled"])
                self.assertEqual(set(proposed["proposed_sources"]), {"report", "protocol", "raw_data_1"})
                self.assertFalse((folder / "runs").exists())

    def test_protocol_and_excel_are_attached_but_internal_review_is_not_exposed(self):
        with tempfile.TemporaryDirectory() as td:
            folder = Path(td); report, protocol, raw = self._comparison_sources(folder)
            with patch.object(light, "STORE", folder / "runs"):
                opened = light.open_light(report, "owner", protocol, [raw], True)
                run = folder / "runs" / opened["run_id"]
                state, mapping, data = light.load_light_state(run)
                self.assertEqual(state["version"], "adqc-11")
                self.assertEqual(state["review_task"], "protocol_and_raw_trace")
                self.assertEqual(opened["document_route"], "protocol_report")
                self.assertIn("protocol_deviation", opened["route_instruction"])
                self.assertEqual(set(opened["source_roles"]), {"report", "protocol", "raw_data_1"})
                self.assertFalse(mapping["context_budget"]["complete_document_fits"])
                self.assertTrue(any(p.get("source_role") == "protocol" for p in mapping["paragraphs"]))
                self.assertTrue(any(t.get("source_role") == "raw_data" for t in mapping["tables"]))
                internal = json.loads((run / "light/candidates.json").read_text(encoding="utf-8"))
                self.assertIn("direction_mismatch", {item["kind"] for item in internal})
                comparisons = json.loads((run / "light/comparison_candidates.json").read_text(encoding="utf-8"))
                self.assertEqual(len(comparisons), 1)
                self.assertEqual(comparisons[0]["calculation"]["report"], "12.0")
                self.assertEqual(comparisons[0]["calculation"]["raw_data"], "13")
                project_id = comparisons[0]["project_id"]
                page = light.read_light(run, {"project_id": project_id, "paragraph_limit": 80, "row_limit": 30})
                self.assertTrue(page["cross_source_relations"])
                self.assertIn("raw_data_report_difference", {item["kind"] for item in page["deterministic_candidates"]})
                self.assertNotIn("direction_mismatch", {item["kind"] for item in page["deterministic_candidates"]})
                self.assertTrue(any(t["id"].startswith("PRT-") for t in page["tables"]) or
                                any(p["id"].startswith("PRT-") for p in page["paragraphs"]))
                self.assertIn("X01-T001", data)
                for pid in [p for p in state["projects"] if p != "GLOBAL_CROSS_CHECK"]:
                    light.read_light(run, {"project_id": pid, "paragraph_limit": 200, "row_limit": 80})
                    light.save_light(run, {"project_id": pid, "status": "complete"})
                light.read_light(run, {"project_id": "GLOBAL_CROSS_CHECK", "paragraph_limit": 200, "row_limit": 80})
                light.save_light(run, {"project_id": "GLOBAL_CROSS_CHECK", "status": "complete"})
                self.assertTrue(light.finalize_light(run)["finalized"])

    def test_single_report_route_has_no_cross_source_instruction(self):
        with tempfile.TemporaryDirectory() as td:
            folder = Path(td); report, _, _ = self._comparison_sources(folder)
            with patch.object(light, "STORE", folder / "runs"):
                opened = light.open_light(report, "owner")
                self.assertEqual(opened["document_route"], "single_report")
                self.assertFalse(opened["raw_data_enabled"])
                self.assertEqual(opened["review_task"], "report_comprehensive")
                self.assertNotIn("route_instruction", opened)
                page = light.read_light(folder / "runs" / opened["run_id"], {"global_context": True})
                self.assertEqual(page["document_route"], "single_report")
                self.assertNotIn("route_instruction", page)

    def test_reference_report_is_attached_to_same_run_with_ref_ids(self):
        with tempfile.TemporaryDirectory() as td:
            folder = Path(td); report, reference, _ = self._comparison_sources(folder)
            with patch.object(light, "STORE", folder / "runs"):
                proposed = light.open_light(report, "owner", reference_report=reference)
                self.assertTrue(proposed["confirmation_required"])
                opened = light.open_light(report, "owner", inputs_confirmed=True, reference_report=reference)
                run = folder / "runs" / opened["run_id"]
                state, mapping, _ = light.load_light_state(run)
                self.assertEqual(opened["document_route"], "reference_report")
                self.assertEqual(opened["review_task"], "reference_comparison")
                self.assertEqual(set(opened["source_roles"]), {"report", "reference_report"})
                self.assertIn("reference_report_difference", opened["route_instruction"])
                self.assertTrue(any(p["id"].startswith("REF-") for p in mapping["paragraphs"]))
                self.assertTrue(any(r["kind"] == "reference_report" for r in mapping["cross_source_relations"]))
                self.assertEqual(state["projects"][next(iter(state["projects"]))]["status"], "pending")

    def test_protocol_and_reference_report_are_mutually_exclusive(self):
        with tempfile.TemporaryDirectory() as td:
            folder = Path(td); report, support, _ = self._comparison_sources(folder)
            with self.assertRaisesRegex(ValueError, "mutually exclusive"):
                light.open_light(report, "owner", protocol=support, reference_report=support)

    def test_unmatched_excel_rows_remain_coverage_not_automatic_user_limitation(self):
        with tempfile.TemporaryDirectory() as td:
            folder = Path(td); report, _, raw = self._comparison_sources(folder)
            wb = load_workbook(raw); wb.active.append(["C", 14.0]); wb.save(raw)
            with patch.object(light, "STORE", folder / "runs"):
                opened = light.open_light(report, "owner", raw_data=[raw], inputs_confirmed=True)
                run = folder / "runs" / opened["run_id"]
                state, mapping, _ = light.load_light_state(run)
                gaps = [item for item in state["limitations"] if item["scope"] == "跨来源未完成范围"]
                self.assertEqual(gaps, [])
                self.assertEqual(mapping["comparison_gap_summary"]["unmapped_excel_tables"], 0)
                self.assertEqual(mapping["comparison_coverage"][0]["unmatched_raw_rows"], 1)
                candidates = json.loads((run / "light/comparison_candidates.json").read_text(encoding="utf-8"))
                self.assertFalse(any(item.get("kind") == "raw_data_unmatched_rows" for item in candidates))

    def test_reference_report_can_be_combined_with_excel(self):
        with tempfile.TemporaryDirectory() as td:
            folder = Path(td); report, reference, raw = self._comparison_sources(folder)
            with patch.object(light, "STORE", folder / "runs"):
                opened = light.open_light(report, "owner", raw_data=[raw], inputs_confirmed=True,
                                          reference_report=reference)
                self.assertEqual(opened["document_route"], "reference_report")
                self.assertTrue(opened["raw_data_enabled"])
                self.assertEqual(opened["review_task"], "reference_and_raw_trace")
                self.assertIn("reference_report_difference", opened["route_instruction"])
                self.assertIn("raw_data_difference", opened["route_instruction"])

    def test_excel_formula_without_cached_result_is_a_limitation_not_zero(self):
        with tempfile.TemporaryDirectory() as td:
            folder = Path(td); raw = folder / "formula.xlsx"; wb = Workbook(); ws = wb.active
            ws.append(["样品", "结果"]); ws.append(["A", "=1+1"]); wb.save(raw)
            import excel_source
            extracted = excel_source.extract_xlsx(raw)
            self.assertEqual(extracted["statistics"]["formulas"], 1)
            self.assertEqual(extracted["statistics"]["missing_formula_cache"], 1)
            self.assertEqual(extracted["tables"][0]["grid"][1][1], "=1+1")
            self.assertTrue(extracted["limitations"])

    def test_large_excel_is_inventory_only_and_supports_bounded_query(self):
        with tempfile.TemporaryDirectory() as td:
            folder = Path(td); raw = folder / "vendor.xlsx"; wb = Workbook(); ws = wb.active; ws.title = "Detail"
            ws.append(["样品", "项目", "结果"])
            for index in range(1, 350):
                ws.append([f"S{index}", "含量", index])
            wb.save(raw)
            import excel_source
            extracted = excel_source.extract_xlsx(raw)
            self.assertEqual(extracted["tables"], [])
            self.assertFalse(extracted["inventory"][0]["inline_eligible"])
            rows = excel_source.query_rows(raw, "Detail", ["S349", "含量"], match_mode="all")
            self.assertEqual(rows["matches"][0]["row"], 350)
            self.assertEqual(rows["matches"][0]["values"][0]["coordinate"], "A350")
            alternatives = excel_source.query_rows(raw, "Detail", ["S348", "S349"], match_mode="any", context_rows=1)
            self.assertEqual([item["row"] for item in alternatives["matches"]], [349, 350])
            self.assertIn("S349", alternatives["matches"][1]["matched_terms"])
            window = excel_source.read_row_window(raw, "Detail", 348, 3)
            self.assertEqual([item["row"] for item in window["rows"]], [348, 349, 350])

    def test_raw_source_accepts_alias_filename_and_registered_path(self):
        with tempfile.TemporaryDirectory() as td:
            source = Path(td) / "原始结果.xlsx"
            state = {"sources": {"report": str(Path(td) / "report.docx"), "raw_data_1": str(source)}}
            self.assertEqual(light._resolve_raw_role(state, "raw_data_1"), "raw_data_1")
            self.assertEqual(light._resolve_raw_role(state, source.name), "raw_data_1")
            self.assertEqual(light._resolve_raw_role(state, str(source)), "raw_data_1")

    def test_small_non_result_sheet_is_not_materialized(self):
        with tempfile.TemporaryDirectory() as td:
            raw = Path(td) / "notes.xlsx"; wb = Workbook(); ws = wb.active; ws.title = "说明"
            ws.append(["日期", "操作员"]); ws.append(["2026-01-01", "A"]); wb.save(raw)
            import excel_source
            extracted = excel_source.extract_xlsx(raw)
            self.assertEqual(extracted["tables"], [])
            self.assertEqual(extracted["inventory"][0]["result_region_count"], 0)

    def test_excel_duplicate_keys_are_not_arbitrarily_matched(self):
        report = table([["样品", "结果"], ["A", "10.0"], ["A", "11.0"]], project="含量", tid="T001")
        report.update({"rows": 3, "columns": 2, "header_row_count": 1})
        raw = table([["样品", "结果"], ["A", "12.0"]], project="含量", tid="X01-T001")
        raw.update({"rows": 2, "columns": 2, "header_row_count": 1, "source_name": "raw.xlsx", "sheet": "含量"})
        relation = [{"source_table_id": raw["id"], "candidates": [{"report_table_id": report["id"], "score": 100}]}]
        candidates, coverage = light._excel_comparison_candidates([report], [raw], relation)
        self.assertEqual(candidates, [])
        self.assertEqual(coverage[0]["status"], "duplicate_keys")

    def test_excel_duplicate_headers_are_not_arbitrarily_matched(self):
        report = table([["样品", "结果", "结果"], ["A", "10", "11"]], project="含量", tid="T001")
        report.update({"rows": 2, "columns": 3, "header_row_count": 1})
        raw = table([["样品", "结果"], ["A", "12"]], project="含量", tid="X01-T001")
        raw.update({"rows": 2, "columns": 2, "header_row_count": 1, "source_name": "raw.xlsx", "sheet": "含量"})
        relation = [{"source_table_id": raw["id"], "candidates": [{"report_table_id": report["id"], "score": 100}]}]
        candidates, coverage = light._excel_comparison_candidates([report], [raw], relation)
        self.assertEqual(candidates, [])
        self.assertEqual(coverage[0]["status"], "duplicate_headers")

    def test_excel_display_rounding_overlap_is_not_a_difference(self):
        report = table([["样品", "结果"], ["A", "10.0"]], project="含量", tid="T001")
        report.update({"rows": 2, "columns": 2, "header_row_count": 1})
        raw = table([["样品", "结果"], ["A", "10.04"]], project="含量", tid="X01-T001")
        raw.update({"rows": 2, "columns": 2, "header_row_count": 1, "source_name": "raw.xlsx", "sheet": "含量"})
        relation = [{"source_table_id": raw["id"], "candidates": [{"report_table_id": report["id"], "score": 100}]}]
        candidates, coverage = light._excel_comparison_candidates([report], [raw], relation)
        self.assertEqual(candidates, [])
        self.assertEqual(coverage[0]["differences"], 0)

    def test_excel_ambiguous_table_mapping_is_not_compared(self):
        report_a = table([["样品", "结果"], ["A", "10"]], project="项目A", tid="T001")
        report_b = table([["样品", "结果"], ["A", "20"]], project="项目B", tid="T002")
        for item in (report_a, report_b): item.update({"rows": 2, "columns": 2, "header_row_count": 1})
        raw = table([["样品", "结果"], ["A", "30"]], project="原始数据", tid="X01-T001")
        raw.update({"rows": 2, "columns": 2, "header_row_count": 1, "source_name": "raw.xlsx", "sheet": "结果"})
        relation = [{"source_table_id": raw["id"], "candidates": [
            {"report_table_id": report_a["id"], "score": 40}, {"report_table_id": report_b["id"], "score": 40}]}]
        candidates, coverage = light._excel_comparison_candidates([report_a, report_b], [raw], relation)
        self.assertEqual(candidates, [])
        self.assertEqual(coverage[0]["status"], "ambiguous_table_mapping")

    def test_excel_uncached_formula_is_not_compared_as_text(self):
        report = table([["样品", "结果"], ["A", "2"]], project="含量", tid="T001")
        report.update({"rows": 2, "columns": 2, "header_row_count": 1})
        raw = table([["样品", "结果"], ["A", "=1+1"]], project="含量", tid="X01-T001")
        raw.update({"rows": 2, "columns": 2, "header_row_count": 1, "source_name": "raw.xlsx", "sheet": "含量",
                    "cell_metadata": [{"row": 2, "column": 2, "formula": "=1+1", "cached_value": None}]})
        relation = [{"source_table_id": raw["id"], "candidates": [{"report_table_id": report["id"], "score": 100}]}]
        candidates, coverage = light._excel_comparison_candidates([report], [raw], relation)
        self.assertEqual(candidates, [])
        self.assertEqual(coverage[0]["compared"], 0)

    def test_generic_method_and_result_headings_stay_in_the_current_assay(self):
        items = [
            {"heading_path": ["程序", "生物学活性", "亲和力（BLI）"], "project_id": ""},
            {"heading_path": ["程序", "生物学活性", "实验方法"], "project_id": ""},
            {"heading_path": ["程序", "生物学活性", "实验结果"], "project_id": ""},
            {"heading_path": ["程序", "结论"], "project_id": ""},
        ]
        light.assign_review_units(items)
        self.assertEqual(items[0]["project_id"], items[1]["project_id"])
        self.assertEqual(items[0]["project_id"], items[2]["project_id"])
        self.assertEqual(items[3]["project_id"], "GLOBAL_CROSS_CHECK")

    def test_preprocess_preserves_order_strings_heading_and_excel(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td); source = root / "source.docx"; out = root / "light"
            doc = Document(); doc.add_heading("检测项目A", level=1); doc.add_paragraph("结果见表1。")
            doc.add_paragraph("表1 原始字符串")
            tab = doc.add_table(rows=3, cols=4)
            tab.cell(0, 0).text = "合并表头"; tab.cell(0, 0).merge(tab.cell(0, 1)); tab.cell(0, 2).text = "低值"; tab.cell(0, 3).text = "其他"
            for c, value in enumerate(("样品", "原值", "限度", "科学计数")): tab.cell(1, c).text = value
            for c, value in enumerate(("A", "0.00", "<0.1", "1.0E-3")): tab.cell(2, c).text = value
            doc.add_paragraph("注：ND保持为文本。")
            doc.save(source)
            result = light.preprocess(source, out)
            report = Path(result["report_md"]).read_text(encoding="utf-8")
            mapping = json.loads(Path(result["document_map"]).read_text(encoding="utf-8"))
            data = json.loads((out / "table_data.json").read_text(encoding="utf-8"))
            self.assertIn("0.00", report); self.assertIn("<0.1", report); self.assertIn("1.0E-3", report)
            self.assertIn("检测项目A", mapping["paragraphs"][1]["heading_path"])
            self.assertEqual(data["T001"]["grid"][2][1:], ["0.00", "<0.1", "1.0E-3"])
            wb = load_workbook(result["tables_xlsx"], data_only=False)
            self.assertEqual(wb["T001"]["B3"].value, "0.00")
            self.assertEqual(wb["T001"]["C3"].value, "<0.1")
            self.assertEqual(wb["T001"].merged_cells.ranges.pop().coord, "A1:B1")

    def test_compute_reads_cross_row_and_cross_column_source_cells(self):
        with tempfile.TemporaryDirectory() as td:
            folder = Path(td); source = folder / "source.docx"
            doc = Document(); tab = doc.add_table(rows=3, cols=2)
            for r, values in enumerate((("项目", "值"), ("A", "10"), ("B", "15"))):
                for c, value in enumerate(values): tab.cell(r, c).text = value
            doc.save(source); result = light.preprocess(source, folder / "light")
            (folder / "light_state.json").write_text(json.dumps({"projects": {}, "findings": [], "limitations": []}), encoding="utf-8")
            answer = light.compute_light(folder, {"operations": [{"operation": "difference", "cells": [
                {"table_id": "T001", "row": 2, "column": 2}, {"table_id": "T001", "row": 3, "column": 2}]}]})
            self.assertEqual(answer["results"][0]["result"], "5")

    def test_save_auto_attaches_candidate_location_and_deduplicates(self):
        with tempfile.TemporaryDirectory() as td:
            folder = Path(td); source = folder / "source.docx"
            doc = Document(); doc.add_heading("趋势", level=1); doc.add_paragraph("表1结果呈上升趋势。")
            doc.add_paragraph("表1 数据"); tab = doc.add_table(rows=3, cols=2)
            for r, values in enumerate((("时间", "结果"), ("0 h", "10"), ("24 h", "8"))):
                for c, value in enumerate(values): tab.cell(r, c).text = value
            doc.save(source); generated = light.preprocess(source, folder / "light")
            state = {"version": "light-8", "owner": "test", "source": str(source), "sha256": "x", "opened_at": 1,
                     "projects": {p["project_id"]: {**p, "status": "pending",
                         "read_coverage": {"paragraph_spans": [], "table_row_spans": {tid: [] for tid in p.get("table_ids", [])}}}
                         for p in generated["projects"]},
                     "findings": [], "limitations": [], "calls": 0, "artifacts": {}}
            (folder / "light_state.json").write_text(json.dumps(state), encoding="utf-8")
            project = next(p["project_id"] for p in generated["projects"] if p["project_id"] != "GLOBAL_CROSS_CHECK")
            light.read_light(folder, {"project_id": project})
            item = {"classification": "confirmed_issue", "candidate_id": "C0001", "severity": "minor",
                    "original_text": "表1结果呈上升趋势。", "mismatch": "数据从10降到8", "suggestion": "改为下降"}
            first = light.save_light(folder, {"project_id": project, "status": "complete", "findings": [dict(item)]})
            second = light.save_light(folder, {"project_id": project, "status": "complete", "findings": [dict(item)]})
            saved = json.loads((folder / "light_state.json").read_text(encoding="utf-8"))["findings"]
            self.assertEqual(first["saved_findings"], 1); self.assertEqual(second["duplicate_findings_skipped"], 1)
            self.assertTrue(second["already_complete"])
            self.assertEqual(saved[0]["location"]["paragraph_id"], "P000002")

    def test_chinese_level_three_heading_creates_real_project_and_table_read_is_isolated(self):
        with tempfile.TemporaryDirectory() as td:
            folder = Path(td); source = folder / "source.docx"
            doc = Document(); doc.add_heading("程序", level=1); doc.add_heading("一级结构", level=2)
            style = doc.styles.add_style("三级标题", WD_STYLE_TYPE.PARAGRAPH)
            doc.add_paragraph("二硫键连接", style=style)
            for index in range(90): doc.add_paragraph(f"段落{index}")
            tab = doc.add_table(rows=3, cols=3)
            for r, values in enumerate((("样品", "理论值", "实测值"), ("A", "10", "11"), ("B", "12", "13"))):
                for c, value in enumerate(values): tab.cell(r, c).text = value
            doc.save(source); generated = light.preprocess(source, folder / "light")
            project = next(p for p in generated["projects"] if "二硫键连接" in p["project_id"])
            self.assertEqual(project["table_ids"], ["T001"])
            state = {"version": "light-8", "owner": "test", "source": str(source), "sha256": "x", "opened_at": 1,
                     "projects": {p["project_id"]: {**p, "status": "pending",
                         "read_coverage": {"paragraph_spans": [], "table_row_spans": {tid: [] for tid in p.get("table_ids", [])}}}
                         for p in generated["projects"]}, "findings": [], "limitations": [], "calls": 0, "artifacts": {}}
            (folder / "light_state.json").write_text(json.dumps(state), encoding="utf-8")
            table_page = light.read_light(folder, {"table_id": "T001"})
            self.assertEqual(table_page["paragraphs"], [])
            self.assertEqual([x["id"] for x in table_page["tables"]], ["T001"])
            not_ready = light.save_light(folder, {"project_id": project["project_id"], "status": "complete"})
            self.assertEqual(not_ready["reason"], "PROJECT_NOT_FULLY_READ")
            first = light.read_light(folder, {"project_id": project["project_id"], "paragraph_limit": 50, "include_relations": False})
            self.assertEqual(len(first["paragraphs"]), 50)
            self.assertEqual(first["next_paragraph_offset"], 50)
            second = light.read_light(folder, {"project_id": project["project_id"], "paragraph_offset": 50, "paragraph_limit": 50, "include_relations": False})
            self.assertIsNone(second["next_paragraph_offset"])
            self.assertTrue(second["coverage"]["complete"])
            light.save_light(folder, {"project_id": project["project_id"], "status": "complete"})

    def test_batch_save_checkpoints_multiple_review_units(self):
        with tempfile.TemporaryDirectory() as td:
            folder = Path(td); source = folder / "source.docx"
            doc = Document(); doc.add_heading("程序", level=1); doc.add_heading("一级结构", level=2)
            style = doc.styles.add_style("三级标题", WD_STYLE_TYPE.PARAGRAPH)
            for title in ("检测A", "检测B"):
                doc.add_paragraph(title, style=style); doc.add_paragraph("结果无异常。")
            doc.save(source); generated = light.preprocess(source, folder / "light")
            state = {"version": "light-8", "owner": "test", "source": str(source), "sha256": "x", "opened_at": 1,
                     "projects": {p["project_id"]: {**p, "status": "pending", "saved_at": None,
                         "read_coverage": {"paragraph_spans": [], "table_row_spans": {tid: [] for tid in p.get("table_ids", [])}}}
                         for p in generated["projects"]}, "findings": [], "limitations": [], "calls": 0,
                     "calculation_mode": "off", "artifacts": {}}
            (folder / "light_state.json").write_text(json.dumps(state), encoding="utf-8")
            light.read_light(folder, {"complete_document": True})
            pending_after_read = json.loads((folder / "light_state.json").read_text(encoding="utf-8"))["projects"]
            self.assertTrue(all(project["status"] == "pending" for project in pending_after_read.values()))
            assays = [p for p in generated["projects"] if p["project_id"] != "GLOBAL_CROSS_CHECK"]
            result = light.save_light(folder, {"items": [{"project_id": p["project_id"], "status": "complete"} for p in assays]})
            self.assertEqual(result["saved_units"], 2)
            self.assertEqual(result["progress"]["pending_projects"], 1)
            self.assertEqual(result["next_project_id"], "GLOBAL_CROSS_CHECK")
            snapshot = light.snapshot_light(folder)
            self.assertFalse(snapshot["finalized"])
            self.assertEqual(light.finalize_light(folder)["reason"], "FINALIZE_BLOCKED")
            light.save_light(folder, {"project_id": "GLOBAL_CROSS_CHECK", "status": "complete"})
            finalized = light.finalize_light(folder)
            self.assertTrue(finalized["finalized"])
            self.assertIn("final_summary", finalized)
            self.assertEqual(finalized["final_summary"]["confirmed_issues"], 0)
            self.assertEqual(finalized["final_summary"]["priority_findings"], [])

    def test_empty_items_with_top_level_checkpoint_is_allowed_and_idempotent(self):
        with tempfile.TemporaryDirectory() as td:
            folder = Path(td); source = folder / "source.docx"
            doc = Document(); doc.add_heading("检测A", level=3); doc.add_paragraph("结果无异常。"); doc.save(source)
            generated = light.preprocess(source, folder / "light")
            state = {"version": "light-10", "owner": "test", "source": str(source), "sha256": "x", "opened_at": 1,
                     "projects": {p["project_id"]: {**p, "status": "pending", "saved_at": None,
                         "read_coverage": {"paragraph_spans": [], "table_row_spans": {tid: [] for tid in p.get("table_ids", [])}}}
                         for p in generated["projects"]}, "findings": [], "limitations": [], "calls": 0,
                     "calculation_mode": "off", "artifacts": {}}
            (folder / "light_state.json").write_text(json.dumps(state), encoding="utf-8")
            project = next(p for p in state["projects"] if p != "GLOBAL_CROSS_CHECK")
            light.read_light(folder, {"project_id": project})
            first = light.save_light(folder, {"items": [], "project_id": project, "status": "complete", "findings": []})
            second = light.save_light(folder, {"items": [], "project_id": project, "status": "complete", "findings": []})
            self.assertEqual(first["saved_findings"], 0)
            self.assertTrue(second["already_complete"])
            self.assertEqual(second["next_project_id"], "GLOBAL_CROSS_CHECK")


if __name__ == "__main__": unittest.main()
