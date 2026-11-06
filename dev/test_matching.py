"""Run after any change to the matching rules:  python dev/test_matching.py
Every known product pair must behave as expected (match / no match). Add new cases to health.MATCH_CASES
whenever you find a wrong match in a report.
"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import compare_prices as cp  # noqa: E402
from health import MATCH_CASES  # noqa: E402

bad = 0
for ours, brand, theirs, expect in MATCH_CASES:
    score = cp.match_score(ours, brand, theirs)
    ok = (score >= cp.MIN_SCORE) == expect
    bad += not ok
    print(("OK   " if ok else "WRONG"), f"{score:.2f}", ours[:40].ljust(40), "vs", theirs[:50],
          "" if ok else f"(should {'match' if expect else 'not match'})")
print(f"\n{len(MATCH_CASES) - bad} of {len(MATCH_CASES)} correct")
sys.exit(1 if bad else 0)
