# -*- coding: utf-8 -*-
"""Reproduce the whole paper from the local data in this repository and check the numbers quoted in it.

    python scripts/run_all.py                # Excel workbook and Figure 2 in English and Ukrainian
    python scripts/run_all.py --lang en      # only in English (or --lang uk)

Steps: build_data.py -> build_security_groups.py -> compute_regional.py -> build_charts_xlsx.py -> check_xlsx.py, then every number listed in
data/results/paper_numbers.json (the values quoted in the text of the paper) is compared with the fresh results.
Uses only data/raw/; no internet access is needed. Exit code 0 means everything matches.
"""
import json
import subprocess
import sys
from pathlib import Path

from translations import LANGUAGES, languages_from_args

ROOT = Path(__file__).resolve().parents[1]
STEPS = ["build_data.py", "build_security_groups.py", "compute_regional.py", "build_charts_xlsx.py", "check_xlsx.py"]
STEPS_WITH_LANGUAGE = ["compute_regional.py", "build_charts_xlsx.py", "check_xlsx.py"]

languages = languages_from_args()
language_option = ["--lang", "all" if languages == LANGUAGES else languages[0]]

for step in STEPS:
    print(f"\n=== {step}")
    options = language_option if step in STEPS_WITH_LANGUAGE else []
    completed = subprocess.run([sys.executable, "-W", "ignore", str(ROOT / "scripts" / step), *options], cwd=ROOT)
    if completed.returncode:
        sys.exit(f"{step} failed (exit code {completed.returncode})")

results = json.loads((ROOT / "data" / "results" / "results.json").read_text(encoding="utf-8"))
paper_numbers = json.loads((ROOT / "data" / "results" / "paper_numbers.json").read_text(encoding="utf-8"))


def value_at(path):
    """Follow a path of keys in results.json; a dict step picks the list element whose fields match it."""
    node = results
    for step in path:
        if isinstance(node, list) and isinstance(step, dict):
            node = next(element for element in node if all(element.get(key) == value for key, value in step.items()))
        else:
            node = node[step]
    return node


n_mismatches = 0
print("\n=== numbers quoted in the paper")
for number in paper_numbers["numbers"]:
    recomputed = value_at(number["path"])
    matches = abs(float(recomputed) - float(number["value"])) <= number.get("tol", 0)
    n_mismatches += not matches
    print(f"  {'OK ' if matches else 'BAD'} {number['what']}: paper {number['value']}, recomputed {recomputed}")
print(f"\n{len(paper_numbers['numbers']) - n_mismatches} of {len(paper_numbers['numbers'])} numbers match.")
sys.exit(1 if n_mismatches else 0)
