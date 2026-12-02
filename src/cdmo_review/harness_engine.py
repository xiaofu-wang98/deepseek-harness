"""ADQC report review tools for the native DeepSeek Harness agent loop."""
from __future__ import annotations

from functools import lru_cache
import hashlib
import json
import os
import re
import sys
from pathlib import Path

import lightweight_review as review

ROOT = Path(os.environ.get("CDMO_WORKSPACE_ROOT") or Path(__file__).resolve().parents[2]).resolve()
STORE = ROOT / "workspace/output/harness"
CURRENT_STATE_VERSION = "adqc-11"


def read_json(path: Path):
    return json.loads(path.read_text(encoding="utf-8"))


def input_path(value: str, suffixes: tuple[str, ...] = (".docx",)) -> Path:
    allowed = (ROOT / "workspace/input").resolve()
    raw_text = str(value or "").strip().strip('"').replace("\\", "/")
    if not raw_text:
        raise ValueError("Input path is empty")
    raw = Path(raw_text)
    candidates: list[Path] = []
    if raw.is_absolute():
        candidates.append(raw.resolve())
    else:
        candidates.append((ROOT / raw).resolve())
        parts = [part for part in raw_text.split("/") if part not in ("", ".")]
        markers = [index for index in range(len(parts) - 1)
                   if parts[index].casefold() == "workspace" and parts[index + 1].casefold() == "input"]
        marker = markers[-1] if markers else None
        if marker is not None:
            candidates.append((allowed.joinpath(*parts[marker + 2:])).resolve())
        if len(parts) == 1:
            matches = [path.resolve() for path in allowed.rglob(parts[0])
                       if path.is_file() and path.resolve().is_relative_to(allowed)] if allowed.exists() else []
            if len(matches) > 1:
                choices = "；".join(path.relative_to(ROOT).as_posix() for path in matches[:10])
                raise ValueError(f"Input filename {parts[0]!r} is ambiguous; use one canonical path: {choices}")
            candidates.extend(matches)
    path = next((candidate for candidate in candidates
                 if candidate.is_relative_to(allowed) and candidate.suffix.lower() in suffixes and candidate.is_file()), None)
    if path is None:
        raise ValueError("Input must resolve to an existing supported file inside workspace/input: " + ", ".join(suffixes))
    return path


def _fingerprint_signature(file):
    stat = file.stat()
    return stat.st_size, stat.st_mtime_ns, stat.st_ctime_ns, stat.st_ino


@lru_cache(maxsize=64)
def _verified_digest(file, signature):
    digest = hashlib.sha256()
    with file.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    if _fingerprint_signature(file) != signature:
        raise ValueError("Source changed while its fingerprint was being checked")
    return digest.hexdigest()


def _owned_folder(run_id: str, owner: str) -> Path:
    if not re.fullmatch(r"[a-f0-9]{24}", run_id):
        raise ValueError("Invalid run ID")
    folder = STORE / run_id
    state, _, _ = review.load_light_state(folder)
    if state.get("owner") != owner:
        raise ValueError("Run belongs to another session")
    sources = state.get("sources") or {"report": state["source"]}
    hashes = state.get("hashes") or {"report": state["sha256"]}
    for role, source in sources.items():
        expected = hashes[role]
        file = Path(source)
        if _verified_digest(file, _fingerprint_signature(file)) != expected:
            raise ValueError(f"{role} source changed; open a new run")
    return folder


def execute(name: str, args: dict, owner: str, runtime_budget=None):
    del runtime_budget
    known = {"_find_owned_run", "_lightweight_snapshot", "list_inputs", "lightweight_open",
             "lightweight_read", "lightweight_compute", "lightweight_save", "lightweight_finalize"}
    if name not in known:
        raise ValueError("Unknown ADQC review tool")
    if name == "_find_owned_run":
        matches = []
        for path in STORE.glob("*/light_state.json"):
            try:
                state = read_json(path)
                if (state.get("owner") == owner and state.get("version") == CURRENT_STATE_VERSION
                        and not state.get("finalized_at") and not state.get("finalized")):
                    matches.append((state.get("opened_at", 0), path.parent.name))
            except (OSError, ValueError, KeyError):
                continue
        return {"run_id": max(matches)[1] if matches else None}
    if name == "list_inputs":
        input_dir = ROOT / "workspace/input"
        files = [] if not input_dir.exists() else [
            {"path": path.relative_to(ROOT).as_posix(), "size": path.stat().st_size,
             "type": "excel" if path.suffix.lower() == ".xlsx" else "word"}
            for path in sorted(input_dir.rglob("*"))
            if path.is_file() and path.suffix.lower() in {".docx", ".xlsx"}
            and path.resolve().is_relative_to(input_dir.resolve())
        ]
        return {"files": files,
                "instruction": "Use only user-named files. Show the proposed report/protocol/reference/raw-data roles and wait for explicit confirmation before opening a multi-source task."}
    if name == "lightweight_open":
        report = input_path(args["report"])
        protocol = input_path(args["protocol"]) if args.get("protocol") else None
        reference_report = input_path(args["reference_report"]) if args.get("reference_report") else None
        if protocol and reference_report:
            raise ValueError("Provide either protocol or reference_report, not both")
        raw = [input_path(path, (".xlsx",)) for path in args.get("raw_data", [])]
        if len(raw) > 5:
            raise ValueError("Provide no more than five XLSX raw-data files per review run")
        return review.open_light(report, owner, protocol, raw, bool(args.get("inputs_confirmed")), reference_report)

    folder = _owned_folder(args.get("run_id", ""), owner)
    if name == "_lightweight_snapshot":
        return review.snapshot_light(folder)
    review.record_tool_call(folder, name)
    if name == "lightweight_read":
        return review.read_light(folder, args)
    if name == "lightweight_compute":
        return review.compute_light(folder, args)
    if name == "lightweight_save":
        return review.save_light(folder, args)
    if name == "lightweight_finalize":
        return review.finalize_light(folder)
    raise ValueError("Unknown ADQC review tool")


if __name__ == "__main__":
    if "--server" in sys.argv:
        for line in sys.stdin:
            try:
                request = json.loads(line)
                answer = execute(request["tool"], request["args"], request["owner"], request.get("runtime_budget"))
                response = {"ok": True, "result": answer}
            except Exception as exc:
                response = {"ok": False, "error": str(exc)}
            print(json.dumps(response, ensure_ascii=False), flush=True)
    else:
        try:
            request = json.load(sys.stdin)
            answer = execute(request["tool"], request["args"], request["owner"], request.get("runtime_budget"))
            print(json.dumps(answer, ensure_ascii=False))
        except Exception as exc:
            print(json.dumps({"error": str(exc)}, ensure_ascii=False))
            sys.exit(1)
