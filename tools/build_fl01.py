from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


ROOT = Path(__file__).resolve().parents[1]
OUT_DIR = ROOT / "FL-01-workflow-audit"
DOCX_PATH = OUT_DIR / "workflow-audit.docx"

BLUE = "2E74B5"
DARK_BLUE = "1F4D78"
INK = "172B4D"
MUTED = "5B6573"
LIGHT_BLUE = "E8EEF5"
LIGHT_GRAY = "F2F4F7"
WHITE = "FFFFFF"

ROWS = [
    ("Attend lectures and participate in class or group discussions", "Just me", "Presence, attention, and direct human interaction cannot be delegated."),
    ("Complete graded quizzes and examinations", "Just me", "These must demonstrate my own knowledge and follow academic-integrity rules."),
    ("Plan and complete written university assignments", "Collaborate with AI", "AI can help with ideas and structure, but I must understand and verify the final work."),
    ("Implement, test, and debug university coding assignments", "Collaborate with AI", "AI can suggest causes and fixes while I test the code and explain the solution."),
    ("Study difficult CS concepts and prepare for quizzes or exams", "Collaborate with AI", "AI can provide explanations and practice questions while I actively learn the material."),
    ("Build frontend and backend features for personal projects", "Collaborate with AI", "I can combine AI suggestions with my own architecture, coding, and testing decisions."),
    ("Install and configure local GPU-based AI projects", "Collaborate with AI", "AI can interpret errors, but I must verify compatibility, security, and system changes."),
    ("Research technical problems, libraries, and documentation", "Delegate to AI with review", "AI can summarize options quickly, but I must check official sources and test recommendations."),
    ("Complete FlyRank internship assignments and learning activities", "Collaborate with AI", "AI can structure and critique the work, but reflection and final responsibility remain mine."),
    ("Edit CapCut videos, reels, AI media, and creative content", "Collaborate with AI", "AI can suggest cuts, captions, and styles while I retain final creative control."),
    ("Plan Instagram posts and creative-portfolio content", "Delegate to AI with review", "AI can draft ideas and captions, but I choose what represents my identity and audience."),
    ("Create and improve my Fiverr profile and service listings", "Collaborate with AI", "AI can improve positioning, but every claim about my abilities must remain truthful."),
    ("Draft freelance proposals, applications, emails, and messages", "Delegate to AI with review", "AI can draft clear text, but I must personalize and approve it before sending."),
    ("Plan my weekly study, project, exercise, and personal schedule", "Collaborate with AI", "AI can suggest a schedule while I set priorities based on deadlines and energy."),
    ("Send fixed reminders for lectures, deadlines, and workouts", "Fully automate", "Once rules and dates are confirmed, low-risk notifications can run automatically."),
]

TARGETS = [
    (
        "1. Debug a full-stack coding problem",
        "Within 45 minutes, identify and explain the root cause, apply the smallest appropriate fix, pass all relevant tests, introduce no new console errors, and explain the final solution in my own words.",
    ),
    (
        "2. Create honest freelance or client material",
        "Within 30 minutes, produce one tailored Fiverr description, proposal, or client response that addresses every stated requirement, contains no fabricated experience, clearly defines deliverables and next steps, has no obvious language errors, and is manually reviewed before sending.",
    ),
    (
        "3. Build an AI subtitle automation prototype",
        "A clear one-minute sample video produces an SRT file or captioned video in under five minutes, reaches at least 90% correct words by manual comparison, keeps subtitle timing within approximately one second of speech, and supports at least two visual styles and two languages.",
    ),
]


def set_run_font(run, size=None, bold=None, color=INK, italic=None):
    run.font.name = "Calibri"
    run._element.get_or_add_rPr().rFonts.set(qn("w:ascii"), "Calibri")
    run._element.get_or_add_rPr().rFonts.set(qn("w:hAnsi"), "Calibri")
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic
    if color:
        run.font.color.rgb = RGBColor.from_string(color)


def set_cell_shading(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_margins(cell, top=55, start=80, bottom=55, end=80):
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for tag, value in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = tc_mar.find(qn(f"w:{tag}"))
        if node is None:
            node = OxmlElement(f"w:{tag}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")


def set_table_borders(table, color="D7DCE2", size=4):
    tbl_pr = table._tbl.tblPr
    borders = tbl_pr.find(qn("w:tblBorders"))
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tbl_pr.append(borders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        element = borders.find(qn(f"w:{edge}"))
        if element is None:
            element = OxmlElement(f"w:{edge}")
            borders.append(element)
        element.set(qn("w:val"), "single")
        element.set(qn("w:sz"), str(size))
        element.set(qn("w:space"), "0")
        element.set(qn("w:color"), color)


def set_table_geometry(table, widths_dxa):
    table.autofit = False
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    tbl_pr = table._tbl.tblPr
    tbl_w = tbl_pr.find(qn("w:tblW"))
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    tbl_w.set(qn("w:w"), str(sum(widths_dxa)))
    tbl_w.set(qn("w:type"), "dxa")

    tbl_ind = tbl_pr.find(qn("w:tblInd"))
    if tbl_ind is None:
        tbl_ind = OxmlElement("w:tblInd")
        tbl_pr.append(tbl_ind)
    tbl_ind.set(qn("w:w"), "80")
    tbl_ind.set(qn("w:type"), "dxa")

    grid = table._tbl.tblGrid
    for child in list(grid):
        grid.remove(child)
    for width in widths_dxa:
        col = OxmlElement("w:gridCol")
        col.set(qn("w:w"), str(width))
        grid.append(col)

    for row in table.rows:
        for cell, width in zip(row.cells, widths_dxa):
            tc_pr = cell._tc.get_or_add_tcPr()
            tc_w = tc_pr.find(qn("w:tcW"))
            if tc_w is None:
                tc_w = OxmlElement("w:tcW")
                tc_pr.append(tc_w)
            tc_w.set(qn("w:w"), str(width))
            tc_w.set(qn("w:type"), "dxa")


def prevent_row_split(row):
    tr_pr = row._tr.get_or_add_trPr()
    cant_split = OxmlElement("w:cantSplit")
    tr_pr.append(cant_split)


def repeat_table_header(row):
    tr_pr = row._tr.get_or_add_trPr()
    tbl_header = OxmlElement("w:tblHeader")
    tbl_header.set(qn("w:val"), "true")
    tr_pr.append(tbl_header)


def add_page_field(paragraph):
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = paragraph.add_run("FL-01 Workflow Audit  |  Page ")
    set_run_font(run, 8, color=MUTED)
    fld_char_1 = OxmlElement("w:fldChar")
    fld_char_1.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    fld_char_2 = OxmlElement("w:fldChar")
    fld_char_2.set(qn("w:fldCharType"), "end")
    run._r.append(fld_char_1)
    run._r.append(instr)
    run._r.append(fld_char_2)


def style_document(doc):
    section = doc.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(11)
    section.top_margin = Inches(0.72)
    section.bottom_margin = Inches(0.72)
    section.left_margin = Inches(0.72)
    section.right_margin = Inches(0.72)
    section.header_distance = Inches(0.35)
    section.footer_distance = Inches(0.35)

    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal._element.rPr.rFonts.set(qn("w:ascii"), "Calibri")
    normal._element.rPr.rFonts.set(qn("w:hAnsi"), "Calibri")
    normal.font.size = Pt(9.6)
    normal.font.color.rgb = RGBColor.from_string(INK)
    normal.paragraph_format.space_after = Pt(5)
    normal.paragraph_format.line_spacing = 1.1

    for name, size, color, before, after in (
        ("Heading 1", 16, BLUE, 12, 6),
        ("Heading 2", 12.5, BLUE, 9, 4),
        ("Heading 3", 10.5, DARK_BLUE, 6, 3),
    ):
        style = doc.styles[name]
        style.font.name = "Calibri"
        style._element.rPr.rFonts.set(qn("w:ascii"), "Calibri")
        style._element.rPr.rFonts.set(qn("w:hAnsi"), "Calibri")
        style.font.size = Pt(size)
        style.font.bold = True
        style.font.color.rgb = RGBColor.from_string(color)
        style.paragraph_format.space_before = Pt(before)
        style.paragraph_format.space_after = Pt(after)
        style.paragraph_format.keep_with_next = True

    footer = section.footer
    add_page_field(footer.paragraphs[0])


def add_title_block(doc):
    kicker = doc.add_paragraph()
    kicker.paragraph_format.space_after = Pt(1)
    run = kicker.add_run("FLYRANK AI INTERNSHIP  |  WEEK 1")
    set_run_font(run, 8.5, bold=True, color=BLUE)

    title = doc.add_paragraph()
    title.paragraph_format.space_after = Pt(1)
    title.paragraph_format.keep_with_next = True
    run = title.add_run("Personal AI Workflow Audit")
    set_run_font(run, 21, bold=True, color=INK)

    subtitle = doc.add_paragraph()
    subtitle.paragraph_format.space_after = Pt(7)
    subtitle.paragraph_format.keep_with_next = True
    run = subtitle.add_run("Student: Muhammad Umar Nawaz  |  BS Computer Science, COMSATS University Lahore  |  August 17, 2026")
    set_run_font(run, 8.8, color=MUTED)

    intro = doc.add_paragraph()
    intro.paragraph_format.space_after = Pt(7)
    intro.paragraph_format.keep_with_next = True
    run = intro.add_run(
        "My week combines university study, full-stack development, AI projects, creative work, freelance preparation, and personal planning. This audit maps where AI should assist, where review is essential, and where responsibility must remain human."
    )
    set_run_font(run, 9.3, color=INK)


def add_audit_table(doc):
    heading = doc.add_paragraph(style="Heading 1")
    heading.paragraph_format.space_before = Pt(0)
    heading.add_run("Workflow audit")

    table = doc.add_table(rows=1, cols=4)
    # Named dense-audit-table override: 7.0 in / 10,080 DXA inside
    # the compact 0.72 in page margins.
    widths = [400, 2500, 1580, 5600]
    headers = ("#", "Recurring task", "Classification", "Rationale")
    for cell, label in zip(table.rows[0].cells, headers):
        set_cell_shading(cell, BLUE)
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        set_cell_margins(cell, top=65, bottom=65)
        p = cell.paragraphs[0]
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.0
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER if label in ("#", "Classification") else WD_ALIGN_PARAGRAPH.LEFT
        run = p.add_run(label)
        set_run_font(run, 8.2, bold=True, color=WHITE)
    repeat_table_header(table.rows[0])

    for index, (task, classification, rationale) in enumerate(ROWS, start=1):
        cells = table.add_row().cells
        if index % 2 == 0:
            for cell in cells:
                set_cell_shading(cell, LIGHT_GRAY)
        values = (str(index), task, classification, rationale)
        for column, (cell, value) in enumerate(zip(cells, values)):
            set_cell_margins(cell)
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.0
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if column in (0, 2) else WD_ALIGN_PARAGRAPH.LEFT
            run = p.add_run(value)
            set_run_font(run, 7.8, bold=(column == 2), color=INK)
        prevent_row_split(table.rows[-1])

    set_table_geometry(table, widths)
    set_table_borders(table)

    source = doc.add_paragraph()
    source.paragraph_format.space_before = Pt(4)
    source.paragraph_format.space_after = Pt(0)
    run = source.add_run(
        "Method note: classifications follow Ethan Mollick's Just Me, Delegated, Centaur/Collaborative, and Automated task framework."
    )
    set_run_font(run, 7.8, italic=True, color=MUTED)


def add_target_tasks(doc):
    doc.add_page_break()
    heading = doc.add_paragraph(style="Heading 1")
    heading.paragraph_format.space_before = Pt(0)
    heading.add_run("Three target tasks and success definitions")

    lead = doc.add_paragraph()
    lead.paragraph_format.space_after = Pt(9)
    run = lead.add_run(
        "These tasks will be reused in FL-02 through FL-04. Each definition combines a measurable result with human verification."
    )
    set_run_font(run, 9.6)

    for title, definition in TARGETS:
        p = doc.add_paragraph(style="Heading 2")
        p.add_run(title)
        detail = doc.add_paragraph()
        detail.paragraph_format.left_indent = Inches(0.18)
        detail.paragraph_format.right_indent = Inches(0.08)
        detail.paragraph_format.space_after = Pt(9)
        run = detail.add_run("Done well: ")
        set_run_font(run, 9.6, bold=True, color=DARK_BLUE)
        run = detail.add_run(definition)
        set_run_font(run, 9.6)

    note = doc.add_paragraph()
    note.paragraph_format.space_before = Pt(6)
    note.paragraph_format.space_after = Pt(5)
    run = note.add_run("Evidence submitted separately")
    set_run_font(run, 10.5, bold=True, color=BLUE)

    evidence = [
        "Configured Codex project showing that AGENTS.md instructions were loaded.",
        "Anthropic Academy enrollment in AI Fluency: Framework & Foundations.",
        "Completion of at least the first course module.",
        "Additional account evidence if requested by the submission portal.",
    ]
    for item in evidence:
        p = doc.add_paragraph(style="List Bullet")
        p.paragraph_format.left_indent = Inches(0.35)
        p.paragraph_format.first_line_indent = Inches(-0.16)
        p.paragraph_format.space_after = Pt(3)
        run = p.add_run(item)
        set_run_font(run, 9.2)

    declaration = doc.add_paragraph()
    declaration.paragraph_format.space_before = Pt(8)
    declaration.paragraph_format.space_after = Pt(0)
    run = declaration.add_run("AI tool note: ")
    set_run_font(run, 8.8, bold=True, color=DARK_BLUE)
    run = declaration.add_run(
        "Codex was used as the permitted alternative to Claude. Persistent project instructions are stored in AGENTS.md."
    )
    set_run_font(run, 8.8, color=MUTED)


def build():
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    doc = Document()
    doc.core_properties.title = "FL-01 Personal AI Workflow Audit"
    doc.core_properties.subject = "FlyRank AI Internship Week 1"
    doc.core_properties.author = "Muhammad Umar Nawaz"
    doc.core_properties.keywords = "AI workflow audit, FlyRank, Codex, AI fluency"

    style_document(doc)
    add_title_block(doc)
    add_audit_table(doc)
    add_target_tasks(doc)
    doc.save(DOCX_PATH)
    print(DOCX_PATH)


if __name__ == "__main__":
    build()
