"""Run after any change to the matching rules:  python dev/test_matching.py
Every known product pair must behave as expected (match / no match). Add new cases to health.MATCH_CASES
whenever you find a wrong match in a report.
"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import compare_prices as cp  # noqa: E402
from health import MATCH_CASES, case_matches  # noqa: E402

bad = 0
for case in MATCH_CASES:
    ours, brand, theirs, expect = case[:4]
    score = cp.match_score(ours, brand, theirs)
    ok = case_matches(case) == expect
    bad += not ok
    print(("OK   " if ok else "WRONG"), f"{score:.2f}", ours[:40].ljust(40), "vs", theirs[:50],
          "" if ok else f"(should {'match' if expect else 'not match'})")
from health import AUTO_CASES, auto_cases_ok  # noqa: E402
auto_bad = auto_cases_ok()
for o, theirs, exp, got in auto_bad:
    print("WRONG checklist:", o[:40], "vs", theirs[:50], f"expected {exp}, got {got}")
print(f"\n{len(MATCH_CASES) - bad} of {len(MATCH_CASES)} matching cases correct, "
      f"{len(AUTO_CASES) - len(auto_bad)} of {len(AUTO_CASES)} checklist cases correct")
sys.exit(1 if bad or auto_bad else 0)
