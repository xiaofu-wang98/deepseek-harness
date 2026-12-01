import shutil
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from docx import Document
from openpyxl import Workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src/cdmo_review"))
import harness_engine as engine
import lightweight_review


class HarnessTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.store = Path(self.tmp.name)
        self.input = engine.ROOT / "workspace/input/harness-test-isolated.docx"
        self.input.parent.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(engine.ROOT / "tests/fixtures/implanted-errors.docx", self.input)
        self.engine_patch = patch.object(engine, "STORE", self.store)
        self.light_patch = patch.object(lightweight_review, "STORE", self.store)
        self.engine_patch.start(); self.light_patch.start()

    def tearDown(self):
        self.light_patch.stop(); self.engine_patch.stop(); self.tmp.cleanup()
        self.input.unlink(missing_ok=True)

    def test_only_current_entry_is_executable(self):
        with self.assertRaisesRegex(ValueError, "Unknown ADQC"):
            engine.execute("review_open", {"report": str(self.input)}, "owner")
        opened = engine.execute("lightweight_open", {"report": str(self.input)}, "owner")
        state = engine.read_json(self.store / opened["run_id"] / "light_state.json")
        self.assertEqual(state["version"], engine.CURRENT_STATE_VERSION)
        self.assertEqual(opened["review_task"], "report_comprehensive")

    def test_multi_source_requires_confirmation_and_is_fixed_scope(self):
        protocol = engine.ROOT / "workspace/input/harness-test-protocol.docx"
        raw = engine.ROOT / "workspace/input/harness-test-raw.xlsx"
        try:
            doc = Document(); doc.add_heading("含量测定", level=3); doc.add_paragraph("样品A应测定含量。"); doc.save(protocol)
            wb = Workbook(); ws = wb.active; ws.title = "含量结果"; ws.append(["样品", "结果"]); ws.append(["A", 1]); wb.save(raw)
            args = {"report": str(self.input), "protocol": str(protocol), "raw_data": [str(raw)]}
            proposed = engine.execute("lightweight_open", args, "owner")
            self.assertTrue(proposed["confirmation_required"])
            self.assertEqual(proposed["review_task"], "protocol_and_raw_trace")
            opened = engine.execute("lightweight_open", {**args, "inputs_confirmed": True}, "owner")
            self.assertEqual(opened["review_task"], "protocol_and_raw_trace")
            self.assertNotIn("全面自审", opened["instruction"])
        finally:
            protocol.unlink(missing_ok=True); raw.unlink(missing_ok=True)

    def test_owner_resume_and_source_integrity(self):
        opened = engine.execute("lightweight_open", {"report": str(self.input)}, "owner")
        self.assertEqual(engine.execute("_find_owned_run", {}, "owner")["run_id"], opened["run_id"])
        with self.assertRaisesRegex(ValueError, "another session"):
            engine.execute("_lightweight_snapshot", {"run_id": opened["run_id"]}, "other")
        with self.input.open("ab") as stream:
            stream.write(b"changed")
        with self.assertRaisesRegex(ValueError, "source changed"):
            engine.execute("lightweight_read", {"run_id": opened["run_id"], "global_context": True}, "owner")

    def test_list_inputs_and_directory_guard(self):
        files = engine.execute("list_inputs", {}, "owner")["files"]
        self.assertTrue(any(item["path"].endswith(self.input.name) for item in files))
        self.assertEqual(engine.input_path(self.input.name), self.input.resolve())
        nested_form = f"CDMO-release/workspace/input/{self.input.name}"
        self.assertEqual(engine.input_path(nested_form), self.input.resolve())
        with self.assertRaises(ValueError):
            engine.input_path("config/review-rules.json")
        with self.assertRaises(ValueError):
            engine.input_path("release/workspace/input/../../config/review-rules.json")


if __name__ == "__main__":
    unittest.main()
