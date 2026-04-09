from reportlab.lib import colors
from reportlab.lib.pagesizes import landscape, legal
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, PageBreak
from reportlab.lib.enums import TA_CENTER, TA_LEFT
from reportlab.lib.units import inch

OUTPUT_FILE = "sample_pr_table_3_tables.pdf"

styles = getSampleStyleSheet()

body = ParagraphStyle(
    "body",
    parent=styles["BodyText"],
    fontName="Helvetica",
    fontSize=7,
    leading=9,
    alignment=TA_LEFT,
)

header = ParagraphStyle(
    "header",
    parent=styles["BodyText"],
    fontName="Helvetica-Bold",
    fontSize=7,
    leading=8,
    alignment=TA_CENTER,
    textColor=colors.white,
)

section_title = ParagraphStyle(
    "section_title",
    parent=styles["Heading2"],
    fontName="Helvetica-Bold",
    fontSize=11,
    leading=13,
    alignment=TA_LEFT,
    spaceAfter=6,
)

columns = [
    "#",
    "PR ID",
    "Title",
    "Description",
    "Priority",
    "Justification",
    "Safety Level",
    "Safety Random Level",
    "Security Level",
    "Notes",
    "Workflow State",
]

# Three separate tables
table_1_rows = [
    columns,
    ["1", "PR-001", "Login Issue", "User cannot login after password reset.", "High",
     "Critical production bug affecting multiple users.", "S3", "", "Low", "Needs fix ASAP", "Open"],
    ["2", "PR-002", "UI Update", "Improve dashboard layout and chart readability.", "Medium",
     "UX improvement requested by product team.", "S1", "Low", "Low", "", "In Progress"],
]

table_2_rows = [
    columns,
    ["3", "PR-003", "Crash on Start", "App crashes on launch on Windows after update.", "High",
     "Blocks usage for a subset of customers.", "S4", "High", "High", "Reproducible in lab", "Open"],
    ["4", "PR-004", "Performance", "Slow response time on reporting page under heavy load.", "Low",
     "", "S2", "", "Medium", "", "Closed"],
]

table_3_rows = [
    columns,
    ["5", "PR-005", "Security Patch", "Fix authentication bypass vulnerability in admin API.", "High",
     "Security risk with externally reachable endpoint.", "S5", "High", "Critical", "Urgent", "Open"],
    ["6", "PR-006", "Telemetry Cleanup", "Remove duplicate metrics and standardize field names.", "Low",
     "Reduce noise in dashboards and alerts.", "S1", "", "Low", "Can be batched with next release", "Backlog"],
]

all_tables = [
    ("Table 1 - Product Issues", table_1_rows),
    ("Table 2 - Stability Issues", table_2_rows),
    ("Table 3 - Security and Cleanup", table_3_rows),
]

col_widths = [
    0.35 * inch,  # #
    0.75 * inch,  # PR ID
    1.2 * inch,   # Title
    2.25 * inch,  # Description
    0.7 * inch,   # Priority
    1.6 * inch,   # Justification
    0.95 * inch,  # Safety Level
    1.15 * inch,  # Safety Random Level
    0.95 * inch,  # Security Level
    1.45 * inch,  # Notes
    1.0 * inch,   # Workflow State
]


def format_rows(rows):
    formatted_rows = []
    for r_i, row in enumerate(rows):
        formatted = []
        for cell in row:
            text = "" if cell is None else str(cell)
            if r_i == 0:
                display_text = text.replace(" ", "<br/>") if len(text) > 10 else text
                formatted.append(Paragraph(display_text, header))
            else:
                formatted.append(Paragraph(text, body))
        formatted_rows.append(formatted)
    return formatted_rows


def make_table(rows):
    table = Table(format_rows(rows), colWidths=col_widths, repeatRows=1)
    table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F4E78")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.black),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("ALIGN", (0, 0), (1, -1), "CENTER"),
        ("ALIGN", (4, 1), (4, -1), "CENTER"),
        ("ALIGN", (6, 1), (8, -1), "CENTER"),
        ("ALIGN", (10, 1), (10, -1), "CENTER"),
        ("LEFTPADDING", (0, 0), (-1, -1), 4),
        ("RIGHTPADDING", (0, 0), (-1, -1), 4),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.whitesmoke, colors.HexColor("#EAF1F8")]),
    ]))
    return table


doc = SimpleDocTemplate(
    OUTPUT_FILE,
    pagesize=landscape(legal),
    leftMargin=24,
    rightMargin=24,
    topMargin=28,
    bottomMargin=24,
)

story = [Paragraph("Sample PDF with Three Separate Tables", styles["Title"]), Spacer(1, 10)]

for idx, (title, rows) in enumerate(all_tables):
    story.append(Paragraph(title, section_title))
    story.append(make_table(rows))
    if idx < len(all_tables) - 1:
        story.append(Spacer(1, 18))

doc.build(story)

print(f"Generated: {OUTPUT_FILE}")