"""
batch_correct.py — Command-line batch spell-corrector for essay .docx files.

Usage
-----
    python batch_correct.py --input essays/ --output corrected/

Options
-------
    --input   PATH   Folder containing .docx files to process (default: input/)
    --output  PATH   Folder to write corrected copies to      (default: output/)
    --recurse        Also search sub-folders of --input
    --dry-run        Report what WOULD be changed without writing any files

Examples
--------
    # Process a single folder
    python batch_correct.py --input my_essays --output fixed

    # Recursively process nested folders
    python batch_correct.py --input semester_work --output semester_fixed --recurse

    # Preview without touching files
    python batch_correct.py --input essays --dry-run
"""

import argparse
import os
import sys
import time

# Ensure spellcheck.py in the same directory is importable regardless of cwd
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from spellcheck import process_docx  # noqa: E402


# ---------------------------------------------------------------------------
# ANSI colours (disabled on Windows if colorama not available)
# ---------------------------------------------------------------------------
try:
    import colorama  # type: ignore
    colorama.init()
    GREEN  = "\033[92m"
    YELLOW = "\033[93m"
    RED    = "\033[91m"
    CYAN   = "\033[96m"
    BOLD   = "\033[1m"
    RESET  = "\033[0m"
except ImportError:
    GREEN = YELLOW = RED = CYAN = BOLD = RESET = ""


def find_docx_files(folder: str, recurse: bool) -> list[str]:
    """Return sorted list of absolute paths to .docx files."""
    results = []
    if recurse:
        for root, _, files in os.walk(folder):
            for f in files:
                if f.lower().endswith(".docx") and not f.startswith("~$"):
                    results.append(os.path.join(root, f))
    else:
        for f in os.listdir(folder):
            if f.lower().endswith(".docx") and not f.startswith("~$"):
                results.append(os.path.join(folder, f))
    return sorted(results)


def build_output_path(input_file: str, input_root: str, output_root: str) -> str:
    """Mirror the relative path of input_file inside output_root."""
    rel = os.path.relpath(input_file, input_root)
    dest = os.path.join(output_root, rel)
    os.makedirs(os.path.dirname(dest), exist_ok=True)
    return dest


def print_header():
    print(f"\n{BOLD}{CYAN}╔══════════════════════════════════════════════╗{RESET}")
    print(f"{BOLD}{CYAN}║   Essay Spell-Checker  —  Batch Processor     ║{RESET}")
    print(f"{BOLD}{CYAN}╚══════════════════════════════════════════════╝{RESET}\n")


def main():
    parser = argparse.ArgumentParser(
        description="Batch spell-correct .docx essays (spelling only, formatting preserved).",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=__doc__,
    )
    parser.add_argument("--input",   default="input",  metavar="PATH",
                        help="Folder with source .docx files (default: input/)")
    parser.add_argument("--output",  default="output", metavar="PATH",
                        help="Folder to write corrected files to  (default: output/)")
    parser.add_argument("--recurse", action="store_true",
                        help="Recursively process sub-folders")
    parser.add_argument("--dry-run", action="store_true",
                        help="Show what would change without saving files")
    args = parser.parse_args()

    print_header()

    # ---- Validate input folder ----
    if not os.path.isdir(args.input):
        print(f"{RED}✗  Input folder not found: {args.input}{RESET}")
        sys.exit(1)

    files = find_docx_files(args.input, args.recurse)

    if not files:
        print(f"{YELLOW}⚠  No .docx files found in '{args.input}'.{RESET}")
        sys.exit(0)

    if not args.dry_run:
        os.makedirs(args.output, exist_ok=True)

    mode_label = f"{YELLOW}[DRY RUN]{RESET} " if args.dry_run else ""
    print(f"{mode_label}Found {BOLD}{len(files)}{RESET} file(s) to process.\n")

    # ---- Process each file ----
    total_runs  = 0
    total_paras = 0
    total_tbls  = 0
    failed      = []

    for idx, src in enumerate(files, 1):
        rel_src = os.path.relpath(src, args.input)
        label   = f"[{idx}/{len(files)}] {rel_src}"

        if args.dry_run:
            dest = None
        else:
            dest = build_output_path(src, args.input, args.output)

        try:
            t0    = time.perf_counter()
            stats = process_docx(src, dest or src)   # dry-run still parses
            elapsed = time.perf_counter() - t0

            total_runs  += stats["runs_changed"]
            total_paras += stats["paragraphs_changed"]
            total_tbls  += stats["tables_changed"]

            summary = (
                f"paragraphs={stats['paragraphs_changed']}  "
                f"runs={stats['runs_changed']}  "
                f"tables={stats['tables_changed']}"
            )
            status_icon = GREEN + "✔" + RESET if not args.dry_run else YELLOW + "~" + RESET
            print(f"  {status_icon}  {label}")
            print(f"       Changes: {summary}   ({elapsed:.2f}s)")
            if dest:
                print(f"       → {os.path.relpath(dest)}")

        except Exception as exc:
            print(f"  {RED}✗  {label}{RESET}")
            print(f"       Error: {exc}")
            failed.append(rel_src)

        print()

    # ---- Summary ----
    print(f"{BOLD}{'─'*50}{RESET}")
    print(f"{BOLD}Summary{RESET}")
    print(f"  Files processed : {len(files) - len(failed)}/{len(files)}")
    print(f"  Runs corrected  : {total_runs}")
    print(f"  Paragraphs hit  : {total_paras}")
    print(f"  Tables hit      : {total_tbls}")
    if failed:
        print(f"\n{RED}Failed files:{RESET}")
        for f in failed:
            print(f"  • {f}")
    else:
        print(f"\n{GREEN}All files processed successfully.{RESET}")


if __name__ == "__main__":
    main()
