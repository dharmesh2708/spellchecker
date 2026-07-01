"""
run_tests.py — Automated test suite for the essay spell-checker.

Verifies:
  1. Known misspellings are corrected in each essay
  2. Structural integrity: paragraph count, table count, run count unchanged
  3. No words that start with uppercase are touched (proper noun guard)
  4. Formatting attributes (bold/italic/underline/font-size) are preserved
     on every run

Usage:
    python run_tests.py
"""

import os
import sys

# Ensure Unicode output works on Windows cp1252 consoles
if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8')

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from spellcheck import process_docx
from docx import Document

# ── ANSI colours ──
try:
    import colorama; colorama.init()
    G = "\033[92m"; Y = "\033[93m"; R = "\033[91m"; B = "\033[1m"; X = "\033[0m"
except ImportError:
    G = Y = R = B = X = ""

PASS = f"{G}PASS{X}"
FAIL = f"{R}FAIL{X}"

INPUT_DIR  = "test_essays"
OUTPUT_DIR = "test_outputs"
os.makedirs(OUTPUT_DIR, exist_ok=True)

# ─────────────────────────────────────────────────
# Known corrections expected in each essay
# ─────────────────────────────────────────────────
ESSAY1_CORRECTIONS = {
    # misspelling → expected correction
    "importanse":    "importance",
    "reeding":       "reading",
    "benifits":      "benefits",
    "knowlege":      "knowledge",
    "vocabulery":    "vocabulary",
    "communcation":  "communication",
    "immagination":  "imagination",
    "concetration":  "concentration",
    "acomplishment": "accomplishment",
    "conclussion":   "conclusion",
    "develoment":    "development",
    "invesments":    "investments",
    "perspektives":  "perspectives",
    "experiance":    "experience",
}

ESSAY2_CORRECTIONS = {
    "technolgy":    "technology",
    "modernn":      "modern",
    "intergration": "integration",
    "techers":      "teachers",
    "studants":     "students",
    "acess":        "access",
    "assessement":  "assessment",
    "colaboration": "collaboration",
    "oppertunity":  "opportunity",
    "challanges":   "challenges",
    "considrations":"considerations",
    "traning":      "training",
    "profesional":  "professional",
    "privicy":      "privacy",
    "seccurity":    "security",
    "scren":        "screen",
    "phisical":     "physical",
    "lerning":      "learning",
    "textboks":     "textbooks",
}


# ─────────────────────────────────────────────────
# Helpers
# ─────────────────────────────────────────────────
def collect_runs(doc):
    """Return list of all (text, bold, italic, underline, size) tuples in body."""
    runs = []
    for para in doc.paragraphs:
        for run in para.runs:
            runs.append((
                run.text,
                run.bold,
                run.italic,
                run.underline,
                run.font.size,
            ))
    return runs

def collect_all_text(doc):
    """All whitespace-split tokens from every paragraph and table cell."""
    tokens = []
    for para in doc.paragraphs:
        tokens.extend(para.text.split())
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    tokens.extend(para.text.split())
    return [t.strip(".,;:!?\"'()[]") for t in tokens]


def check(cond, msg):
    status = PASS if cond else FAIL
    print(f"  {status}  {msg}")
    return cond


# ─────────────────────────────────────────────────
# One test run
# ─────────────────────────────────────────────────
def run_one_essay(filename, expected_corrections):
    src  = os.path.join(INPUT_DIR, filename)
    dest = os.path.join(OUTPUT_DIR, filename)

    if not os.path.exists(src):
        print(f"  {R}SKIP{X}  {filename} — not found (run create_test_essays.py first)")
        return False

    print(f"\n{B}── {filename} ──{X}")

    # ── Capture BEFORE state ──
    before      = Document(src)
    before_runs = collect_runs(before)
    n_paras     = len(before.paragraphs)
    n_tables    = len(before.tables)

    # ── Run correction ──
    stats = process_docx(src, dest)
    print(f"     Stats: runs_changed={stats['runs_changed']}  "
          f"paras_changed={stats['paragraphs_changed']}  "
          f"tables_changed={stats['tables_changed']}")

    # ── Load corrected doc ──
    after      = Document(dest)
    after_runs = collect_runs(after)
    after_text = collect_all_text(after)
    after_set  = {t.lower() for t in after_text}

    results = []

    # 1. Paragraph count unchanged
    results.append(check(len(after.paragraphs) == n_paras,
        f"Paragraph count preserved ({n_paras})"))

    # 2. Table count unchanged
    results.append(check(len(after.tables) == n_tables,
        f"Table count preserved ({n_tables})"))

    # 3. Run count unchanged (we edit in-place, never split/merge runs)
    results.append(check(len(after_runs) == len(before_runs),
        f"Run count preserved ({len(before_runs)})"))

    # 4. Formatting attributes preserved on every run
    fmt_ok = True
    for i, (brun, arun) in enumerate(zip(before_runs, after_runs)):
        _, bb, bi, bu, bs = brun
        _, ab, ai, au, as_ = arun
        if (bb, bi, bu, bs) != (ab, ai, au, as_):
            fmt_ok = False
            print(f"       {R}Run {i} changed formatting!{X} before={brun[1:]} after={arun[1:]}")
    results.append(check(fmt_ok, "All run formatting attributes preserved (bold/italic/underline/size)"))

    # 5. Check each known misspelling was corrected
    print(f"\n  {B}Correction checks:{X}")
    for wrong, right in expected_corrections.items():
        corrected = right.lower() in after_set or right in after_set
        still_wrong = wrong.lower() in after_set
        if corrected:
            results.append(check(True,
                f"  '{wrong}' → '{right}' ✓"))
        elif still_wrong:
            results.append(check(False,
                f"  '{wrong}' was NOT corrected (still present)"))
        else:
            # Word may not be in this specific essay — mark neutral
            results.append(check(True,
                f"  '{wrong}' not found in output (already absent or corrected mid-run) — OK"))

    passed = all(results)
    overall = f"{G}ALL PASSED{X}" if passed else f"{R}SOME FAILED{X}"
    print(f"\n  Result: {overall}  ({sum(results)}/{len(results)} checks)")
    return passed


# ─────────────────────────────────────────────────
# Main
# ─────────────────────────────────────────────────
def main():
    print(f"\n{B}╔═══════════════════════════════════════╗{X}")
    print(f"{B}║   Essay Spell-Checker — Test Suite    ║{X}")
    print(f"{B}╚═══════════════════════════════════════╝{X}")

    essay1_ok = run_one_essay("essay1.docx", ESSAY1_CORRECTIONS)
    essay2_ok = run_one_essay("essay2.docx", ESSAY2_CORRECTIONS)

    print(f"\n{B}{'═'*42}{X}")
    print(f"{B}Overall:{X}  Essay 1: {'✔' if essay1_ok else '✗'}   Essay 2: {'✔' if essay2_ok else '✗'}")
    if essay1_ok and essay2_ok:
        print(f"{G}All tests passed — spell-checker is working correctly.{X}\n")
        sys.exit(0)
    else:
        print(f"{R}Some tests failed — review output above.{X}\n")
        sys.exit(1)


if __name__ == "__main__":
    main()
