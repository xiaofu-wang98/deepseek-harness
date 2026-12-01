#!/usr/bin/env python3
"""Generate report.md, tables.xlsx and document_map.json without a model call."""
import argparse
import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src/cdmo_review"))
from lightweight_review import preprocess

parser = argparse.ArgumentParser()
parser.add_argument("report", type=Path)
parser.add_argument("--output", "-o", type=Path, required=True)
args = parser.parse_args()
print(json.dumps(preprocess(args.report, args.output), ensure_ascii=False, indent=2))
