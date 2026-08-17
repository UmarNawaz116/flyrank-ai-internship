from pathlib import Path

from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT
from reportlab.lib.pagesizes import LETTER
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import inch
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfbase import pdfmetrics
from reportlab.platypus import (
    KeepTogether,
    PageBreak,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)


ROOT = Path(__file__).resolve().parents[1]
OUT_DIR = ROOT / "FL-01-workflow-audit"
PDF_PATH = OUT_DIR / "workflow-audit.pdf"

BLUE = colors.HexColor("#2E74B5")
DARK_BLUE = colors.HexColor("#1F4D78")
INK = colors.HexColor("#172B4D")
MUTED = colors.HexColor("#5B6573")
LIGHT_GRAY = colors.HexColor("#F2F4F7")
GRID = colors.HexColor("#D7DCE2")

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


def register_fonts():
    candidates = [
        ("Calibri", Path("C:/Windows/Fonts/calibri.ttf"), Path("C:/Windows/Fonts/calibrib.ttf")),
        ("Arial", Path("C:/Windows/Fonts/arial.ttf"), Path("C:/Windows/Fonts/arialbd.ttf")),
    ]
    for family, regular, bold in candidates:
        if regular.exists() and bold.exists():
            pdfmetrics.registerFont(TTFont(family, str(regular)))
            pdfmetrics.registerFont(TTFont(f"{family}-Bold", str(bold)))
            return family, f"{family}-Bold"
    return "Helvetica", "Helvetica-Bold"


FONT, FONT_BOLD = register_fonts()


def footer(canvas, doc):
    canvas.saveState()
    canvas.setStrokeColor(colors.HexColor("#D7DCE2"))
    canvas.setLineWidth(0.5)
    canvas.line(doc.leftMargin, 0.53 * inch, LETTER[0] - doc.rightMargin, 0.53 * inch)
    canvas.setFont(FONT, 7.5)
    canvas.setFillColor(MUTED)
    canvas.drawString(doc.leftMargin, 0.35 * inch, "FL-01 Workflow Audit")
    canvas.drawRightString(LETTER[0] - doc.rightMargin, 0.35 * inch, f"Page {doc.page}")
    canvas.restoreState()


def build():
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    doc = SimpleDocTemplate(
        str(PDF_PATH),
        pagesize=LETTER,
        leftMargin=0.62 * inch,
        rightMargin=0.62 * inch,
        topMargin=0.55 * inch,
        bottomMargin=0.68 * inch,
        title="FL-01 Personal AI Workflow Audit",
        author="Muhammad Umar Nawaz",
        subject="FlyRank AI Internship Week 1",
    )

    styles = getSampleStyleSheet()
    kicker = ParagraphStyle(
        "Kicker",
        parent=styles["Normal"],
        fontName=FONT_BOLD,
        fontSize=8,
        leading=9.5,
        textColor=BLUE,
        spaceAfter=2,
    )
    title = ParagraphStyle(
        "TitleCompact",
        parent=styles["Title"],
        fontName=FONT_BOLD,
        fontSize=20,
        leading=22,
        alignment=TA_LEFT,
        textColor=INK,
        spaceAfter=2,
    )
    meta = ParagraphStyle(
        "Meta",
        parent=styles["Normal"],
        fontName=FONT,
        fontSize=8,
        leading=9.5,
        textColor=MUTED,
        spaceAfter=7,
    )
    body = ParagraphStyle(
        "BodyCompact",
        parent=styles["BodyText"],
        fontName=FONT,
        fontSize=9,
        leading=11,
        textColor=INK,
        spaceAfter=6,
    )
    h1 = ParagraphStyle(
        "H1Compact",
        parent=styles["Heading1"],
        fontName=FONT_BOLD,
        fontSize=14,
        leading=16,
        textColor=BLUE,
        spaceBefore=5,
        spaceAfter=5,
    )
    h2 = ParagraphStyle(
        "H2Compact",
        parent=styles["Heading2"],
        fontName=FONT_BOLD,
        fontSize=11.5,
        leading=13.5,
        textColor=DARK_BLUE,
        spaceBefore=4,
        spaceAfter=3,
    )
    table_text = ParagraphStyle(
        "TableText",
        parent=body,
        fontSize=7.15,
        leading=8.25,
        spaceAfter=0,
    )
    table_center = ParagraphStyle(
        "TableCenter",
        parent=table_text,
        alignment=TA_CENTER,
    )
    table_class = ParagraphStyle(
        "TableClass",
        parent=table_center,
        fontName=FONT_BOLD,
        textColor=DARK_BLUE,
    )
    table_header = ParagraphStyle(
        "TableHeader",
        parent=table_center,
        fontName=FONT_BOLD,
        fontSize=7.4,
        leading=8.4,
        textColor=colors.white,
    )
    source_style = ParagraphStyle(
        "SourceNote",
        parent=body,
        fontName=FONT,
        fontSize=7.3,
        leading=8.5,
        textColor=MUTED,
        spaceBefore=4,
    )
    target_body = ParagraphStyle(
        "TargetBody",
        parent=body,
        fontSize=9.5,
        leading=12.2,
        leftIndent=0.15 * inch,
        rightIndent=0.08 * inch,
        spaceAfter=8,
    )
    bullet = ParagraphStyle(
        "BulletCompact",
        parent=body,
        fontSize=9,
        leading=11,
        leftIndent=0.22 * inch,
        firstLineIndent=-0.12 * inch,
        bulletIndent=0.03 * inch,
        spaceAfter=3,
    )

    story = [
        Paragraph("FLYRANK AI INTERNSHIP  |  WEEK 1", kicker),
        Paragraph("Personal AI Workflow Audit", title),
        Paragraph(
            "Student: Muhammad Umar Nawaz  |  BS Computer Science, COMSATS University Lahore  |  August 17, 2026",
            meta,
        ),
        Paragraph(
            "My week combines university study, full-stack development, AI projects, creative work, freelance preparation, and personal planning. This audit maps where AI should assist, where review is essential, and where responsibility must remain human.",
            body,
        ),
        Paragraph("Workflow audit", h1),
    ]

    data = [[
        Paragraph("#", table_header),
        Paragraph("Recurring task", table_header),
        Paragraph("Classification", table_header),
        Paragraph("Rationale", table_header),
    ]]
    for index, (task, classification, rationale) in enumerate(ROWS, start=1):
        data.append([
            Paragraph(str(index), table_center),
            Paragraph(task, table_text),
            Paragraph(classification, table_class),
            Paragraph(rationale, table_text),
        ])

    table = Table(
        data,
        colWidths=[0.28 * inch, 2.03 * inch, 1.16 * inch, 3.79 * inch],
        repeatRows=1,
        hAlign="LEFT",
    )
    commands = [
        ("BACKGROUND", (0, 0), (-1, 0), BLUE),
        ("GRID", (0, 0), (-1, -1), 0.35, GRID),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 3.5),
        ("RIGHTPADDING", (0, 0), (-1, -1), 3.5),
        ("TOPPADDING", (0, 0), (-1, -1), 2.5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 2.5),
    ]
    for row in range(2, len(data), 2):
        commands.append(("BACKGROUND", (0, row), (-1, row), LIGHT_GRAY))
    table.setStyle(TableStyle(commands))
    story.extend([
        table,
        Paragraph(
            "Method note: classifications follow Ethan Mollick's Just Me, Delegated, Centaur/Collaborative, and Automated task framework.",
            source_style,
        ),
        PageBreak(),
        Paragraph("Three target tasks and success definitions", h1),
        Paragraph(
            "These tasks will be reused in FL-02 through FL-04. Each definition combines a measurable result with human verification.",
            body,
        ),
    ])

    for heading, definition in TARGETS:
        story.append(KeepTogether([
            Paragraph(heading, h2),
            Paragraph(f"<b>Done well:</b> {definition}", target_body),
        ]))

    story.extend([
        Spacer(1, 4),
        Paragraph("Evidence submitted separately", h2),
        Paragraph("- Configured Codex project showing that AGENTS.md instructions were loaded.", bullet),
        Paragraph("- Anthropic Academy enrollment in AI Fluency: Framework & Foundations.", bullet),
        Paragraph("- Completion of at least the first course module.", bullet),
        Paragraph("- Additional account evidence if requested by the submission portal.", bullet),
        Spacer(1, 5),
        Paragraph(
            "<b>AI tool note:</b> Codex was used as the permitted alternative to Claude. Persistent project instructions are stored in AGENTS.md.",
            source_style,
        ),
    ])

    doc.build(story, onFirstPage=footer, onLaterPages=footer)
    print(PDF_PATH)


if __name__ == "__main__":
    build()
