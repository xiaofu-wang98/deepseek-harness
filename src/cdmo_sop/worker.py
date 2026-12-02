"""Local JSON-lines worker for resumable SOP drafting."""
from __future__ import annotations

from contextlib import contextmanager
from decimal import Decimal
import hashlib
import json
import os
from pathlib import Path
import re
import secrets
import sys
import tempfile
import time
import unicodedata
from zipfile import BadZipFile, ZipFile

from .rules import MISSING_TEXT, SopRules, load_rules
from .qa_validator import cross_check, validate_word
from .sop_writer import write_document
from .source_parser import docx_source, evidence_text, pptx_source, read_source
from .template_inspector import canvas_map, inspect_template

ROOT = Path(__file__).resolve().parents[2]
RUN_ID = re.compile(r"[a-f0-9]{24}")
UPLOAD_ID = re.compile(r"[a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12}")
NUMBER_TOKEN = re.compile(r"(?<![A-Za-z0-9])[-+]?(?:\d{1,3}(?:,\d{3})+(?:\.\d+)?|"
                          r"\d+(?:[.,]\d+)?|[.,]\d+)(?:[eE][-+]?\d+)?")
STEP_PREFIX = re.compile(r"(?m)^\s*(?:\(\d+\)|\d+[)．、]|\d+\.(?!\d))\s*")
RANGE_SEPARATOR = re.compile(r"(?<=\d)\s*-\s*(?=[+-]?\d)")
OUTPUT_NAMES = {"sop": "SOP.docx", "record": "R01.docx"}
TOOLS = {"sop_list_assets", "sop_open_session", "sop_read_source", "sop_get_template_map",
         "sop_fill_slot", "sop_finalize_bundle"}
MAX_PACKAGE_BYTES = 75 * 1024 * 1024
MAX_EXPANDED_BYTES = 250 * 1024 * 1024


def read_json(path):
    return json.loads(path.read_text(encoding="utf-8"))


def write_json(path, data):
    with tempfile.NamedTemporaryFile(mode="w", encoding="utf-8", dir=path.parent, delete=False) as temp:
        name = Path(temp.name)
        try:
            json.dump(data, temp, ensure_ascii=False, separators=(",", ":"))
            temp.flush()
            os.fsync(temp.fileno())
        except BaseException:
            temp.close()
            name.unlink(missing_ok=True)
            raise
    try:
        os.replace(name, path)
    finally:
        name.unlink(missing_ok=True)


@contextmanager
def run_lock(folder):
    with (folder / ".lock").open("a+b") as handle:
        if os.name == "nt":
            import msvcrt
            handle.seek(0)
            msvcrt.locking(handle.fileno(), msvcrt.LK_LOCK, 1)
            try:
                yield
            finally:
                handle.seek(0)
                msvcrt.locking(handle.fileno(), msvcrt.LK_UNLCK, 1)
        else:
            import fcntl
            fcntl.flock(handle, fcntl.LOCK_EX)
            try:
                yield
            finally:
                fcntl.flock(handle, fcntl.LOCK_UN)


def checksum(path):
    with path.open("rb") as handle:
        hash_obj = hashlib.sha256()
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            hash_obj.update(chunk)
        return hash_obj.hexdigest()


def files_in(root, directory, extensions):
    if not directory.is_dir():
        return []
    entries = []
    for p in sorted(directory.rglob("*")):
        if p.suffix.lower() in extensions and p.is_file() and p.resolve().is_relative_to(directory.resolve()):
            entries.append({"path": p.relative_to(root).as_posix(), "name": p.name, "type": p.suffix.lower()[1:]})
    return entries


def input_file(root, directory, raw, extensions, *, uploads, upload_role):
    if not isinstance(raw, str) or not raw.strip():
        raise ValueError("Select a file returned by sop_list_assets")
    path = Path(raw.strip().strip('"').removeprefix("@"))
    allowed = directory.resolve()
    candidates = [((root / path) if not path.is_absolute() else path).resolve()]
    if len(path.parts) == 1:
        matches = [p.resolve() for p in directory.rglob(path.name)
                   if p.is_file() and p.resolve().is_relative_to(allowed)]
        if len(matches) > 1:
            raise ValueError("File name is ambiguous. Use the canonical workspace path.")
        candidates.extend(matches)
    for candidate in candidates:
        valid_location = candidate.is_relative_to(allowed) or uploaded_asset(candidate, uploads, upload_role)
        if valid_location and candidate.suffix.lower() in extensions and candidate.is_file():
            return candidate
    raise ValueError("Select an uploaded file for this SOP role or use its permitted workspace path")


def uploaded_asset(candidate, uploads, role):
    base = uploads.resolve()
    if not candidate.is_relative_to(base):
        return False
    parts = candidate.relative_to(base).parts
    return len(parts) == 3 and parts[0] == role and bool(UPLOAD_ID.fullmatch(parts[1]))


def check_package(path):
    if path.stat().st_size > MAX_PACKAGE_BYTES:
        raise ValueError("Office package is too large")
    with ZipFile(path) as package:
        parts = package.infolist()
        if len(parts) > 12000 or sum(part.file_size for part in parts) > MAX_EXPANDED_BYTES:
            raise ValueError("Expanded Office package is too large")
        if len({part.filename for part in parts}) != len(parts):
            raise ValueError("Office package has duplicate members")


def _event(state, event_type, data):
    event = {"seq": len(state["events"]) + 1, "time": int(time.time() * 1000), "type": event_type, **data}
    state["events"].append(event)
    return event


def _counts(state, maps):
    result = {}
    for role, template in maps.items():
        summary = {"filled": 0, "missing": 0, "kept": 0, "protected": 0, "pending": 0}
        for slot in template["slots"]:
            change = state["decisions"][role].get(slot["slot_id"], {})
            status = ("protected" if slot["protected"] else {"fill": "filled", "missing_manual": "missing",
                       "keep_template": "kept"}.get(change.get("action") or slot.get("default"), "pending"))
            summary[status] += 1
        result[role] = summary
    return result


def _canvas(template, meta, rules):
    canvas = canvas_map(template)
    for slot in canvas["slots"]:
        if slot["kind"] not in {"metadata", "header_footer"}:
            continue
        label = rules.document_template.sub(lambda match: meta.get(
            "record_doc_no" if match["record"] else "sop_doc_no", "文号待补录"), slot["label"])
        label = rules.placeholder.sub(meta["project_code"], label)
        slot["rendered_label"] = label
    return canvas


def _snapshot(state, maps, *, full, rules):
    return {"run_id": state["run_id"], "project_code": state["meta"]["project_code"],
            "status": state["status"], "document_numbers": {role: state["meta"].get(role + "_doc_no") for role in maps},
            **({"templates": {role: _canvas(tm, state["meta"], rules) for role, tm in maps.items()},
                "decisions": state["decisions"]} if full else {}),
            "counts": _counts(state, maps), "qa": state.get("qa"),
            "last_event_id": len(state["events"])}


def _envelope(state, maps, result, event_after=0, *, rules):
    return {"result": result, "snapshot": _snapshot(state, maps, full=event_after == 0, rules=rules),
            "new_events": state["events"][event_after:]}


def _metadata(args, report, rules):
    project = str(args.get("project_code", "")).upper()
    if not rules.project.fullmatch(project):
        raise ValueError("project_code must match the configured project identifier format")
    result = {"project_code": project}
    for kind in ("sop", "record"):
        key = kind + "_doc_no"
        value = str(args.get(key, "")).strip().upper()
        match = rules.document.fullmatch(value)
        if value and (not match or bool(match["record"]) != (kind == "record")):
            raise ValueError(f"Invalid {key}; provide the document identifier without the version")
        if value:
            result[key] = value
    if "sop_doc_no" in result and args.get("record_template_docx") and "record_doc_no" not in result:
        result["record_doc_no"] = result["sop_doc_no"] + rules.default_record_suffix
    found = rules.report.search(report.name)
    if found:
        result["report_doc_no"] = found[0]
    return result


def _assert_identity(source, templates):
    named = [(s["name"], s["method"]) for s in [source, *templates.values()] if s.get("method")]
    if len({method for _, method in named}) > 1:
        raise ValueError("Report and template method identities differ: " + ", ".join(method for _, method in named))


def _assert_slot(template, sid):
    for slot in template["slots"]:
        if slot["slot_id"] == sid:
            return slot
    raise ValueError("Unknown slot_id for this document")


def _number_values(value):
    strings = [value] if isinstance(value, str) else [c for row in value for c in row]
    numbers = set()
    for string in strings:
        text = unicodedata.normalize("NFKC", string).replace("−", "-")
        text = RANGE_SEPARATOR.sub(" – ", STEP_PREFIX.sub("", text))
        for match in NUMBER_TOKEN.finditer(text):
            token = match[0]
            if "," in token:
                token = token.replace(",", "") if re.fullmatch(
                    r"[+-]?\d{1,3}(?:,\d{3})+(?:\.\d+)?(?:[eE][+-]?\d+)?", token) else token.replace(",", ".")
            numbers.add(Decimal(token))
    return numbers


def _check_text(value, field, maximum):
    if not isinstance(value, str) or len(value) > maximum or any(ord(c) < 32 and c not in "\n\t\r" for c in value):
        raise ValueError(f"Invalid {field}")
    return value.strip()


def _linked(state, maps, slot, args):
    link = args.get("linked_sop_slot_id")
    if not link:
        raise ValueError("An R01 method slot requires linked_sop_slot_id")
    matching = _assert_slot(maps["sop"], link)
    if not slot.get("sync_group") or matching.get("sync_group") != slot["sync_group"]:
        raise ValueError("Select a SOP slot for the same method parameter group")
    original = state["decisions"]["sop"].get(link)
    if not original or original["action"] != "fill":
        raise ValueError("Fill the linked SOP slot first")
    value = original["content"]
    selector = args.get("linked_sop_cell")
    if isinstance(value, list):
        if not isinstance(selector, list) or len(selector) != 2 or not all(isinstance(c, int) and c > 0 for c in selector):
            raise ValueError("A SOP table link requires linked_sop_cell [data row, column]")
        ri, ci = selector
        if ri > len(value) or ci > len(value[ri - 1]):
            raise ValueError("Invalid linked_sop_cell")
        value = value[ri - 1][ci - 1]
    elif selector is not None:
        raise ValueError("linked_sop_cell only applies to table links")
    if not value.strip():
        raise ValueError("The linked SOP value is missing")
    return value, original


def _decision(state, maps, sources, target, slot, args):
    action = args.get("action")
    if slot["protected"]:
        raise ValueError("Protected record/template area")
    if slot["kind"] == "figure_placeholder" and action != "missing_manual":
        raise ValueError("Historical figure slots require missing_manual")
    if action == "keep_template":
        if slot.get("default") != "keep_template":
            raise ValueError("Only static template slots may keep existing text")
        return {"action": action}
    if slot["kind"] in {"header_footer", "metadata"}:
        raise ValueError("Document metadata is supplied when opening a run")
    if action == "missing_manual":
        reason = _check_text(args.get("missing_reason", ""), "missing_reason", 350)
        if not reason:
            raise ValueError("missing_reason is required")
        refs = list(dict.fromkeys(args.get("source_refs", [])))
        if len(refs) > 12 or any(ref not in sources.get(ref.split(":", 1)[0], {}).get("items", {}) for ref in refs):
            raise ValueError("Use valid source_refs to document missing or conflicting evidence")
        return {"action": action, "missing_reason": reason, **({"source_refs": refs} if refs else {})}
    if action != "fill":
        raise ValueError("Unknown slot action")
    if slot.get("default") == "keep_template":
        raise ValueError("An institutional label or fixed template slot cannot be overwritten")
    value = args.get("content")
    refs = list(dict.fromkeys(args.get("source_refs", [])))
    quote = _check_text(args.get("source_quote", ""), "source_quote", 600)
    change = {"action": action}
    if target == "record":
        expected, linked = _linked(state, maps, slot, args)
        if value is not None and value != expected:
            raise ValueError("R01 value differs from linked SOP parameter")
        refs, quote, value = linked["source_refs"], linked.get("source_quote", ""), expected
        change["linked_sop_slot_id"] = args["linked_sop_slot_id"]
        if args.get("linked_sop_cell"):
            change["linked_sop_cell"] = args["linked_sop_cell"]
    if not refs or len(refs) > 12:
        raise ValueError("Supply one to twelve source_refs")
    evidence = []
    for ref in refs:
        source = sources.get(ref.split(":", 1)[0])
        if not source or ref not in source["items"]:
            raise ValueError("Unknown source_ref")
        if source["items"][ref]["revision_pending"]:
            raise ValueError("Source contains unresolved revisions; cite confirmed evidence or mark missing")
        evidence.append(evidence_text(source, ref))
    if quote and not any(" ".join(quote.split()) in " ".join(text.split()) for text in evidence):
        raise ValueError("source_quote is not present in the cited source")
    if slot["kind"] == "table_list":
        if not isinstance(value, list) or not 1 <= len(value) <= 80:
            raise ValueError("List table content must contain one to eighty rows")
        if any(not isinstance(row, list) or len(row) != len(slot["headers"]) for row in value):
            raise ValueError("List rows must match the template column count")
        value = [[_check_text(c, "table cell", 950) for c in row] for row in value]
    else:
        value = _check_text(value, "content", 4500)
        if not value:
            raise ValueError("Use missing_manual for empty content")
    values = [value] if isinstance(value, str) else [c for row in value for c in row]
    if any(MISSING_TEXT.search(cell) for cell in values):
        raise ValueError("Use missing_manual instead of inserting placeholder text")
    unmatched = _number_values(value) - _number_values("\n".join(evidence))
    if unmatched:
        raise ValueError("Method numbers require direct source evidence: " + ", ".join(str(item) for item in sorted(unmatched)[:8]))
    return {**change, "content": value, "source_refs": refs, **({"source_quote": quote} if quote else {})}


class Engine:
    def __init__(self, root=ROOT, *, rules=None):
        self.rules = rules or load_rules()
        self.root = Path(root).resolve()
        self.inputs = self.root / "workspace/input"
        self.templates = self.root / "workspace/templates/sop"
        self.uploads = self.root / "workspace/uploads/sop"
        self.store = self.root / "workspace/output/sop"

    @staticmethod
    def _upload_role(role):
        return "report" if role == "REPORT" else "ppt" if role.startswith("PPT") else role

    def _allowed_existing_asset(self, role, file):
        directory = self.templates if role in {"sop", "record"} else self.inputs
        return file.is_relative_to(directory.resolve()) or uploaded_asset(file, self.uploads, self._upload_role(role))

    def _open(self, args, owner):
        required = {"source_docx", "sop_template_docx", "project_code"}
        if missing := required - args.keys():
            raise ValueError("Missing fields to open SOP: " + ", ".join(sorted(missing)))
        requested = {"REPORT": (self.inputs, args["source_docx"], {".docx"}),
                     "sop": (self.templates, args["sop_template_docx"], {".docx"})}
        extra = args.get("extra_pptx")
        if extra:
            files = [extra] if isinstance(extra, str) else extra
            if len(files) > 5:
                raise ValueError("Select at most five supplementary presentations")
            for idx, path in enumerate(files, 1):
                requested[f"PPT{idx}"] = (self.inputs, path, {".pptx"})
        if args.get("record_template_docx"):
            requested["record"] = (self.templates, args["record_template_docx"], {".docx"})
        assets = {
            role: input_file(self.root, *value, uploads=self.uploads, upload_role=self._upload_role(role))
            for role, value in requested.items()
        }
        for file in assets.values():
            check_package(file)
        hashes = {role: checksum(file) for role, file in assets.items()}
        sources = {role: (docx_source(file, rules=self.rules) if role == "REPORT" else pptx_source(file, role, rules=self.rules))
                   for role, file in assets.items() if role == "REPORT" or role.startswith("PPT")}
        maps = {role: inspect_template(file, role, rules=self.rules) for role, file in assets.items() if role in {"sop", "record"}}
        _assert_identity(sources["REPORT"], maps)
        for alias in sources:
            if alias != "REPORT":
                _assert_identity(sources[alias], {"report": sources["REPORT"]})
        meta = _metadata(args, assets["REPORT"], self.rules)
        if any(checksum(file) != hashes[role] for role, file in assets.items()):
            raise ValueError("An input changed while opening the session")
        run_id = secrets.token_hex(12)
        folder = self.store / run_id
        folder.mkdir(parents=True)
        state = {"version": 1, "run_id": run_id, "owner": owner, "meta": meta, "status": "draft",
                 "assets": {role: file.relative_to(self.root).as_posix() for role, file in assets.items()},
                 "hashes": hashes, "rules": self.rules.data, "decisions": {role: {} for role in maps}, "events": []}
        _event(state, "session_opened", {"sources": [{"alias": key, "name": data["name"]} for key, data in sources.items()]})
        write_json(folder / "template_map.json", maps)
        write_json(folder / "sources.json", sources)
        write_json(folder / "state.json", state)
        return _envelope(state, maps, {"run_id": run_id, "status": "draft", "source_aliases": list(sources),
                                       "targets": list(maps), "counts": _counts(state, maps)}, rules=self.rules)

    def run(self, tool, args, owner, *, event_after=0):
        if tool not in TOOLS:
            raise ValueError("Unknown SOP tool")
        if tool == "sop_list_assets":
            return {"result": {"sources": files_in(self.root, self.inputs, {".docx", ".pptx"}),
                               "templates": files_in(self.root, self.templates, {".docx"})}}
        if tool == "sop_open_session":
            if "resume_run_id" not in args:
                return self._open(args, owner)
            if len(args) != 1:
                raise ValueError("Supply only resume_run_id when resuming")
        run_id = args.get("resume_run_id") if tool == "sop_open_session" else args.get("run_id")
        if not isinstance(run_id, str) or not RUN_ID.fullmatch(run_id):
            raise ValueError("Invalid SOP run ID")
        folder = self.store / run_id
        if not folder.is_dir() or not (folder / "state.json").is_file():
            raise ValueError("SOP run not found")
        with run_lock(folder):
            state = read_json(folder / "state.json")
            if state["owner"] != owner:
                raise ValueError("SOP run belongs to another session")
            if not isinstance(event_after, int) or not 0 <= event_after <= len(state["events"]):
                raise ValueError("Invalid SOP event cursor")
            rules = SopRules(state["rules"]) if "rules" in state else self.rules
            files = {role: (self.root / file).resolve() for role, file in state["assets"].items()}
            if any(not self._allowed_existing_asset(role, file)
                   or not file.is_file() or checksum(file) != state["hashes"][role] for role, file in files.items()):
                raise ValueError("SOP input fingerprint changed; open a new run")
            maps = read_json(folder / "template_map.json")
            if state["status"] != "draft" and tool in {"sop_open_session", "sop_finalize_bundle"}:
                for role in maps:
                    validate_word(folder / OUTPUT_NAMES[role], rules=rules)
            if tool == "sop_open_session":
                result = {"run_id": run_id, "status": state["status"], "source_aliases": [k for k in files if k not in maps],
                          "targets": list(maps), "counts": _counts(state, maps), "resumed": True}
                return _envelope(state, maps, result, event_after, rules=rules)
            if tool in {"sop_get_template_map", "sop_read_source"}:
                if args.get("offset", 0) < 0 or args.get("limit", 1) < 1 or args.get("text_offset", 0) < 0:
                    raise ValueError("Use nonnegative offsets and a positive limit")
            if tool == "sop_get_template_map":
                target, offset = args.get("target", "all"), args.get("offset", 0)
                selected = {role: tm for role, tm in maps.items() if target in (role, "all")}
                if not selected:
                    raise ValueError("Target template is not in this run")
                limit = min(32, args.get("limit", 14))
                result = {}
                for role, tm in selected.items():
                    slots = [s for s in tm["slots"] if args.get("include_protected") or not s["protected"]]
                    result[role] = {"name": tm["name"], "method": tm["method"], "table_count": len(tm["tables"]),
                                    "total_slots": len(slots), "slots": slots[offset:offset + limit],
                                    "next_offset": offset + limit if offset + limit < len(slots) else None,
                                    "counts": _counts(state, maps)[role]}
                return _envelope(state, maps, result, event_after, rules=rules)
            if tool == "sop_finalize_bundle":
                return self._finalize(state, maps, files, folder, rules, event_after)
            if state["status"] != "draft":
                raise ValueError("This run has already been finalized")
            sources = read_json(folder / "sources.json")
            if tool == "sop_read_source":
                alias = args["file_alias"].upper()
                if alias not in sources:
                    raise ValueError("Unknown source alias")
                result = read_source(sources[alias], args["mode"], args.get("index_or_range"),
                                     offset=args.get("offset", 0), limit=args.get("limit"),
                                     keyword=args.get("keyword"), keywords=args.get("keywords"),
                                     text_offset=args.get("text_offset", 0), rules=rules)
                summary = [{"source_ref": item["source_ref"], "kind": item["kind"],
                            "text": (item.get("text") or item.get("notes", ""))[:220], "revision_pending": item["revision_pending"], "has_images": item.get("has_images", False)}
                           for item in result["items"]]
                _event(state, "source_read", {"file_alias": alias, "items": summary})
            else:
                target = args["target"]
                if target not in maps:
                    raise ValueError("Target template is not in this run")
                sid = args["slot_id"]
                slot = _assert_slot(maps[target], sid)
                decision = _decision(state, maps, sources, target, slot, args)
                if state["decisions"][target].get(sid) == decision:
                    return _envelope(state, maps, {"slot_id": sid, "target": target, "unchanged": True}, event_after, rules=rules)
                state["decisions"][target][sid] = decision
                _event(state, "slot_updated", {"target": target, "slot_id": sid, "label": slot["label"], **decision})
                result = {"slot_id": sid, "target": target, "action": decision["action"]}
            write_json(folder / "state.json", state)
            return _envelope(state, maps, result, event_after, rules=rules)

    def _finalize(self, state, maps, files, folder, rules, event_after):
        if state["status"] != "draft":
            return _envelope(state, maps, state["qa"], event_after, rules=rules)
        unclosed = {role: [slot["slot_id"] for slot in tm["slots"]
                           if not slot["protected"] and not slot.get("default")
                           and slot["slot_id"] not in state["decisions"][role]]
                    for role, tm in maps.items()}
        if any(unclosed.values()):
            return _envelope(state, maps, {"status": "pending_slots", "unclosed_slots": unclosed}, event_after, rules=rules)
        outputs = {}
        with tempfile.TemporaryDirectory(prefix=".staging-", dir=folder) as temp:
            stage = Path(temp)
            for role, tm in maps.items():
                dest = stage / OUTPUT_NAMES[role]
                outputs[role] = write_document(files[role], tm, state["decisions"][role], state["meta"], dest, rules=rules)
                validate_word(dest, rules=rules)
            if any(checksum(file) != state["hashes"][role] for role, file in files.items()):
                raise ValueError("An input changed while generating the bundle")
            warnings = cross_check(maps, state["decisions"], outputs, state["meta"], rules=rules)
            missing = [{"target": role, **item} for role, product in outputs.items() for item in product["missing"]]
            # A document is only eligible for publication once the state commit below succeeds.
            for role in maps:
                os.replace(stage / OUTPUT_NAMES[role], folder / OUTPUT_NAMES[role])
            result = {"status": "draft_needs_review" if warnings or missing else "draft_ready",
                      "paths": {role: str(folder / OUTPUT_NAMES[role]) for role in maps},
                      "counts": _counts(state, maps), "missing": missing, "cross_check_warnings": warnings}
            state["status"] = result["status"]
            state["qa"] = result
            _event(state, "bundle_finalized", {"status": result["status"], "missing_count": len(missing),
                                               "warning_count": len(warnings)})
            write_json(folder / "state.json", state)
        return _envelope(state, maps, result, event_after, rules=rules)


def main():
    engine = Engine(os.environ.get("CDMO_SOP_WORKSPACE_ROOT") or os.environ.get("CDMO_WORKSPACE_ROOT") or ROOT)
    for line in sys.stdin:
        try:
            request = json.loads(line)
            answer = engine.run(request["tool"], request["args"], request["owner"], event_after=request.get("event_after", 0))
            response = {"ok": True, **answer}
        except (ValueError, KeyError, OSError, BadZipFile, RuntimeError) as exc:
            response = {"ok": False, "error": str(exc).replace(str(engine.root), "<workspace>")[:420]}
        except Exception as exc:
            response = {"ok": False, "error": f"Office processing failed ({type(exc).__name__})"}
        print(json.dumps(response, ensure_ascii=False, separators=(",", ":")), flush=True)


if __name__ == "__main__":
    main()
