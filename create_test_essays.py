"""
create_test_essays.py — Generate two sample essays with deliberate spelling
errors AND rich formatting to prove the spell-checker preserves everything.

Run once:
    python create_test_essays.py

Output: test_essays/essay1.docx  and  test_essays/essay2.docx
"""

import os
from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

OUT = "test_essays"
os.makedirs(OUT, exist_ok=True)


# ────────────────────────────────────────────────────────────
# Helpers
# ────────────────────────────────────────────────────────────
def add_heading(doc, text, level=1):
    doc.add_heading(text, level=level)


def add_para_mixed(doc, runs_data, align=None):
    """
    runs_data: list of (text, bold, italic, underline, font_size, color_rgb)
    color_rgb: None or (r,g,b)
    """
    para = doc.add_paragraph()
    if align:
        para.alignment = align
    for text, bold, italic, underline, size, color in runs_data:
        run = para.add_run(text)
        run.bold      = bold
        run.italic    = italic
        run.underline = underline
        if size:
            run.font.size = Pt(size)
        if color:
            run.font.color.rgb = RGBColor(*color)
    return para


# ────────────────────────────────────────────────────────────
# Essay 1 — "The Importanse of Reeding"
# (deliberately misspelled: importanse→importance, reeding→reading,
#  knowlege→knowledge, benifits→benefits, communcation→communication,
#  acomplishment→accomplishment, vocabulery→vocabulary, immagination→imagination)
# ────────────────────────────────────────────────────────────
def make_essay1():
    doc = Document()

    add_heading(doc, "The Importanse of Reeding", level=1)

    # Introduction — mixed bold and italic
    add_para_mixed(doc, [
        ("Reading is one of the most powerful habits a person can develop. ",
         False, False, False, 12, None),
        ("The benifits of reeding", True, False, False, 12, None),
        (" extend far beyond simple entertainment — they encompass ", False, False, False, 12, None),
        ("knowlege", False, True, False, 12, (100, 60, 200)),
        (", critical thinking, and personal growth.", False, False, False, 12, None),
    ])

    # Body 1 — underlined section heading (h2)
    add_heading(doc, "Cognitive Benifits", level=2)

    add_para_mixed(doc, [
        ("Regular reading strengthens the brain. Studies show that people who read daily have ",
         False, False, False, 12, None),
        ("superior vocabulery", False, False, True, 12, None),
        (" and better communcation skills. Furthermore, reading stimulates ", False, False, False, 12, None),
        ("immagination", True, True, False, 12, (200, 50, 50)),
        (" and encourages creative problem-solving.", False, False, False, 12, None),
    ])

    # Bullet list
    add_heading(doc, "Key Advantages", level=2)
    for item in [
        "Expands vocabulery and language skills",
        "Improves focus and concetration",
        "Provides acomplishment and satisfaction",
        "Reduces stres and anxiety",
    ]:
        p = doc.add_paragraph(item, style="List Bullet")

    # Body 2
    add_heading(doc, "Social and Emotional Growth", level=2)
    doc.add_paragraph(
        "Reading also fosters empathy. When we immerse ourselves in a story, we walk in "
        "another person's shooes and experiance their world. This cultivates a deeper "
        "understanding of human communcation and diverse perspektives."
    )

    # Conclusion
    add_heading(doc, "Conclusion", level=2)
    add_para_mixed(doc, [
        ("In conclussion, ", False, False, False, 12, None),
        ("reeding is an indispensable tool", True, False, False, 12, None),
        (" for personal and professional develoment. Cultivating a habit of daily "
         "reading is one of the best invesments a person can make in themselves.",
         False, False, False, 12, None),
    ])

    doc.save(os.path.join(OUT, "essay1.docx"))
    print("  [OK]  essay1.docx created")


# ────────────────────────────────────────────────────────────
# Essay 2 — "Technolgy in Modernn Education"
# (misspelled: technolgy→technology, modernn→modern,
#  studants→students, techers→teachers, assessement→assessment,
#  colaboration→collaboration, acess→access, intergration→integration)
# ────────────────────────────────────────────────────────────
def make_essay2():
    doc = Document()

    add_heading(doc, "Technolgy in Modernn Education", level=1)

    doc.add_paragraph(
        "The 21st century has witnessed an unprecedented intergration of technolgy into "
        "educational environments. From interactive whiteboards to artificial intelligence, "
        "techers and studants alike are discovering new ways to teach and learn."
    )

    add_heading(doc, "Acess to Information", level=2)
    add_para_mixed(doc, [
        ("The internet gives studants ", False, False, False, 12, None),
        ("instant acess", True, False, False, 12, None),
        (" to an almost limitless library of knowlege. This democratises education and ensures "
         "that geography or income no longer determines a child's oppertunity to learn.",
         False, False, False, 12, None),
    ])

    # Table
    add_heading(doc, "Comparison: Traditional vs. Digital Learning", level=2)
    table = doc.add_table(rows=1, cols=3)
    table.style = "Table Grid"

    hdr_cells = table.rows[0].cells
    hdr_cells[0].text = "Aspect"
    hdr_cells[1].text = "Traditional"
    hdr_cells[2].text = "Digital"
    for cell in hdr_cells:
        run = cell.paragraphs[0].runs[0]
        run.bold = True

    rows = [
        ("Acess to resources",   "Limited to textboks",   "Global, instant acess"),
        ("Assessement",          "Periodic exams",         "Continuos feedback"),
        ("Colaboration",         "Classroom only",         "Global colaboration"),
        ("Personalisation",      "One-size-fits-all",      "Adaptive lerning paths"),
    ]
    for aspect, trad, dig in rows:
        row_cells = table.add_row().cells
        row_cells[0].text = aspect
        row_cells[1].text = trad
        row_cells[2].text = dig

    add_heading(doc, "Challanges and Considrations", level=2)
    for item in [
        "Equitable acess for all studants",
        "Teacher traning and profesional develoment",
        "Data privicy and seccurity",
        "Balancing scren time with phisical activity",
    ]:
        doc.add_paragraph(item, style="List Bullet")

    add_heading(doc, "Conclusion", level=2)
    add_para_mixed(doc, [
        ("Technolgy, when used thoughtfully, ", False, True, False, 12, None),
        ("transforms education", True, False, False, 12, (50, 120, 200)),
        (". The key lies in ensuring that every studant and techer has the skills and "
         "acess needed to fully benefit from these remarkable tools.",
         False, False, False, 12, None),
    ])

    doc.save(os.path.join(OUT, "essay2.docx"))
    print("  [OK]  essay2.docx created")


if __name__ == "__main__":
    print("Creating test essays...")
    make_essay1()
    make_essay2()
    print("Done - files are in test_essays/")
