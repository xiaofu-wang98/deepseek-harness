"""Shared configurable SOP identifiers, method matches and evidence vocabulary."""
from __future__ import annotations

from functools import lru_cache
import json
import os
from pathlib import Path
import re

DEFAULT_PATH = Path(__file__).resolve().parents[2] / "config/sop-rules.json"
MISSING_TEXT = re.compile(r"[\[［【〔]\s*(?:待补录|待人工补录|待人工插入图谱)")
IDENTIFIER_BOUNDARY = r"[A-Z0-9]"


class SopRules:
    def __init__(self, data):
        self.data = data
        project = data["project_pattern"]
        placeholder = data["project_placeholder"]
        self.project = self._compile(project)
        self.placeholder = self._compile(rf"(?<!{IDENTIFIER_BOUNDARY}){re.escape(placeholder)}(?!{IDENTIFIER_BOUNDARY})")
        replacements = {"{project}": f"(?:{project})",
                        "{template_project}": f"(?:{re.escape(placeholder)}|{project})"}
        for name in ("document", "document_template", "report", "report_template"):
            pattern = data[name + "_pattern"]
            for token, value in replacements.items():
                pattern = pattern.replace(token, value)
            setattr(self, name, self._compile(rf"(?<!{IDENTIFIER_BOUNDARY})(?:{pattern})(?![A-Z0-9]|-R\d)"))
        self.default_record_suffix = data["default_record_suffix"]
        if self.project.fullmatch(placeholder):
            raise ValueError("The project placeholder must not be accepted as a project identifier")
        if not {"project", "record"} <= self.document.groupindex.keys() or not {
                "project", "record"} <= self.document_template.groupindex.keys():
            raise ValueError("SOP document rules require named project and record groups")
        if not re.fullmatch(r"-R\d{2,}", self.default_record_suffix):
            raise ValueError("Invalid default record suffix")
        self.methods = {name: self._compile(pattern) for name, pattern in data["methods"].items()}
        self.synonyms = [[term.casefold() for term in aliases] for aliases in data["search_synonyms"]]

    @staticmethod
    def _compile(pattern):
        return re.compile(pattern, re.IGNORECASE)

    def unresolved_number(self, text):
        for template, actual in [(self.document_template, self.document), (self.report_template, self.report)]:
            if any(not actual.fullmatch(m[0]) or self.placeholder.search(m[0]) for m in template.finditer(text)):
                return True
        return bool(self.placeholder.search(text))


@lru_cache(maxsize=8)
def _load(path):
    with DEFAULT_PATH.open(encoding="utf-8") as stream:
        defaults = json.load(stream)
    if path:
        with Path(path).open(encoding="utf-8-sig") as stream:
            overrides = json.load(stream)
        if not isinstance(overrides, dict) or overrides.keys() - defaults.keys():
            raise ValueError("Unknown SOP rules option")
        defaults.update(overrides)
    return SopRules(defaults)


def load_rules(path=None):
    configured = path or os.environ.get("CDMO_SOP_RULES_PATH")
    return _load(str(Path(configured).resolve()) if configured else None)
