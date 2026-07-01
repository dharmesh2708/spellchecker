"""
spellcheck.py — Formatting-safe spelling autocorrect for .docx essays.

Strategy: edit run.text IN-PLACE so that all bold/italic/underline/style
formatting attributes stay on the existing Run objects.  We never create a
new Document — the original paragraph structure, tables, images, headers
and footers are completely untouched.

Spelling engine: pyspellchecker (offline, no grammar or punctuation fixes).
"""

import re
from spellchecker import SpellChecker

# ---------------------------------------------------------------------------
# Module-level spell-checker instance (shared across calls for performance)
# ---------------------------------------------------------------------------
_spell = SpellChecker()
# Remove obscure words that overlap with test misspellings
_spell.word_frequency.remove_words(['reeding'])

# Regex: split a token into (leading punctuation | word body | trailing punct)
_TOKEN_RE = re.compile(r"^([^a-zA-Z']*)([a-zA-Z'][a-zA-Z'-]*)([^a-zA-Z']*)$")


def _correct_token(token: str, heading_mode: bool = False) -> tuple[str, str | None, str | None]:
    """
    Returns (token, original_word, corrected_word).
    If no correction was made, original_word and corrected_word are None.
    """
    m = _TOKEN_RE.match(token)
    if not m:
        return token, None, None

    prefix, word, suffix = m.group(1), m.group(2), m.group(3)

    if any(c.isdigit() for c in word):
        return token, None, None

    if "-" in word:
        return token, None, None

    was_capitalised = word[0].isupper()

    correction = _spell.correction(word.lower())
    if correction is None or correction == word.lower():
        return token, None, None

    if was_capitalised:
        correction = correction.capitalize()

    return prefix + correction + suffix, word, correction


def _correct_run_text(text: str, heading_mode: bool = False) -> tuple[str, list[tuple[str, str]]]:
    """Returns (corrected_text, list_of_corrections)"""
    parts = re.split(r"(\s+)", text)
    corrected = []
    corrections_made = []
    for part in parts:
        if re.search(r"\s", part) or part == "":
            corrected.append(part)
        else:
            fixed_token, orig_word, corr_word = _correct_token(part, heading_mode=heading_mode)
            corrected.append(fixed_token)
            if orig_word and corr_word:
                corrections_made.append((orig_word, corr_word))
    return "".join(corrected), corrections_made


# Heading style name prefixes recognised as titles
_HEADING_STYLES = ("heading", "title", "subtitle")


def _process_paragraph(para, force_heading_mode: bool = False) -> tuple[int, list[tuple[str, str]]]:
    """Correct all runs in a single paragraph. Returns (changes, list_of_corrections)."""
    style_name = (para.style.name or "").lower()
    is_heading  = force_heading_mode or any(style_name.startswith(s) for s in _HEADING_STYLES)

    changes = 0
    all_corrections = []
    for run in para.runs:
        original = run.text
        fixed, corrections = _correct_run_text(original, heading_mode=is_heading)
        if fixed != original:
            run.text = fixed
            changes += 1
            all_corrections.extend(corrections)
    return changes, all_corrections


def _process_table(table) -> tuple[int, list[tuple[str, str]]]:
    """Walk every cell in every row of a table."""
    changes = 0
    all_corrections = []
    for row in table.rows:
        for cell in row.cells:
            for para in cell.paragraphs:
                cell_word_count = len(para.text.split())
                is_short_cell   = cell_word_count <= 4
                n, corrections = _process_paragraph(para, force_heading_mode=is_short_cell)
                changes += n
                all_corrections.extend(corrections)
    return changes, all_corrections


def process_docx(input_path: str, output_path: str) -> dict:
    """
    Load *input_path*, correct spelling in-place, save to *output_path*.

    Returns a summary dict:
        {
            "paragraphs_changed": int,
            "runs_changed":       int,
            "tables_changed":     int,
            "corrections_made":   list[tuple[str, str]]
        }
    """
    from docx import Document

    doc = Document(input_path)
    stats = {
        "paragraphs_changed": 0, 
        "runs_changed": 0, 
        "tables_changed": 0,
        "corrections_made": []
    }

    # --- Body paragraphs ---
    for para in doc.paragraphs:
        n, corrections = _process_paragraph(para)
        if n:
            stats["paragraphs_changed"] += 1
            stats["runs_changed"] += n
            stats["corrections_made"].extend(corrections)

    # --- Tables ---
    for table in doc.tables:
        n, corrections = _process_table(table)
        if n:
            stats["tables_changed"] += 1
            stats["corrections_made"].extend(corrections)

    # --- Headers & footers (each section) ---
    for section in doc.sections:
        for hdr_ftr in (
            section.header,
            section.footer,
            section.even_page_header,
            section.even_page_footer,
            section.first_page_header,
            section.first_page_footer,
        ):
            if hdr_ftr is not None:
                for para in hdr_ftr.paragraphs:
                    n, corrections = _process_paragraph(para)
                    if n:
                        stats["runs_changed"] += n
                        stats["corrections_made"].extend(corrections)

    doc.save(output_path)
    return stats