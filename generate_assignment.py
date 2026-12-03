from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
from reportlab.lib.colors import HexColor as ReportLabHexColor
from reportlab.lib.enums import TA_LEFT
from reportlab.lib.pagesizes import landscape, letter
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import inch
from reportlab.pdfbase.pdfmetrics import stringWidth
from reportlab.pdfgen import canvas
from reportlab.platypus import Paragraph


ROOT = Path(r"C:\Users\Chityala.Srakshin\Desktop\Project_Battle")
OUT = Path(r"C:\Users\Chityala.Srakshin\Desktop\New folder")
OUT.mkdir(parents=True, exist_ok=True)

NAVY = "10255A"
BLUE = "185ADB"
CYAN = "19A9C5"
RED = "F05A42"
LIGHT = "F3F6FC"
MID = "DDE7F7"
TEXT = "17233C"
GREY = "5E6A7D"
WHITE = "FFFFFF"


def rgb(hex_value):
    value = hex_value.lstrip("#")
    return RGBColor(int(value[0:2], 16), int(value[2:4], 16), int(value[4:6], 16))


def HexColor(hex_value):
    return ReportLabHexColor("#" + hex_value.lstrip("#"))


def add_text(slide, text, left, top, width, height, size=18, color=TEXT,
             bold=False, font="Aptos", align=PP_ALIGN.LEFT):
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    frame = box.text_frame
    frame.clear()
    frame.margin_left = 0
    frame.margin_right = 0
    frame.margin_top = 0
    frame.margin_bottom = 0
    p = frame.paragraphs[0]
    p.text = text
    p.alignment = align
    r = p.runs[0]
    r.font.name = font
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.color.rgb = rgb(color)
    return box


def add_header(slide, title, page_number):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(0.18))
    shape.fill.solid()
    shape.fill.fore_color.rgb = rgb(BLUE)
    shape.line.fill.background()
    add_text(slide, title, 0.65, 0.38, 11.2, 0.55, 25, NAVY, True)
    add_text(slide, f"{page_number} / 2", 12.15, 0.48, 0.55, 0.25, 9, GREY, True, align=PP_ALIGN.RIGHT)
    line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.65), Inches(1.02), Inches(12.03), Inches(0.02))
    line.fill.solid()
    line.fill.fore_color.rgb = rgb(MID)
    line.line.fill.background()


def create_pptx(path):
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    # Page 1: prompt trail
    slide = prs.slides.add_slide(blank)
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = rgb(WHITE)
    add_header(slide, "Prompt Trail | AI-Native Transformation", 1)

    prompts = [
        ("01", "Initial synthesis",
         "Study the supplied All Hands summary and the Cereleon Learning Hub. Explain the purpose of the transformation, the relationship among Cereleon, Momentum Blue and delivery, and the role-based learning and assessment journey."),
        ("02", "Executive synthesis",
         "Refine the findings into an executive slide: distinguish the purpose of the All Hands, summarize Cereleon and Momentum Blue, list key Q&A themes, and state the most important messages for employees and leaders."),
        ("03", "Role grounding",
         "Cross-check the role-specific learning paths for AI Engineering, AI Architecture and AI Engineering Management; preserve only themes supported by the role materials and the townhall summary."),
        ("04", "Clarity and brevity",
         "Make the output concise and decision-oriented. Use plain language, remove repetition, and organize it so an executive can scan purpose, operating model, journey and call to action."),
        ("05", "Final quality check",
         "Validate that every required topic appears, no unsupported details are introduced, the page has exactly two sections, and the wording is suitable for a leadership audience."),
    ]

    y = 1.28
    for number, label, prompt in prompts:
        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.65), Inches(y),
                                      Inches(12.03), Inches(0.94))
        card.fill.solid()
        card.fill.fore_color.rgb = rgb(LIGHT if int(number) % 2 else "EDF3FB")
        card.line.color.rgb = rgb(MID)

        badge = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(0.82), Inches(y + 0.22),
                                       Inches(0.46), Inches(0.46))
        badge.fill.solid()
        badge.fill.fore_color.rgb = rgb(RED)
        badge.line.fill.background()
        add_text(slide, number, 0.82, y + 0.30, 0.46, 0.18, 8, WHITE, True, align=PP_ALIGN.CENTER)
        add_text(slide, label, 1.48, y + 0.12, 2.05, 0.22, 11, BLUE, True)
        add_text(slide, prompt, 1.48, y + 0.37, 10.80, 0.44, 10.5, TEXT)
        y += 1.02

    add_text(slide, "Refinement principle: every follow-up increased specificity, leadership relevance and evidence discipline.",
             0.65, 6.62, 12.03, 0.32, 9.5, GREY, False)

    # Page 2: executive slide
    slide = prs.slides.add_slide(blank)
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = rgb(WHITE)
    add_header(slide, "AI-Native Transformation | Executive Summary", 2)

    # Purpose panel
    panel = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.65), Inches(1.28),
                                   Inches(3.72), Inches(2.02))
    panel.fill.solid()
    panel.fill.fore_color.rgb = rgb(NAVY)
    panel.line.fill.background()
    add_text(slide, "WHY THE TOWNHALL", 0.95, 1.55, 2.8, 0.22, 11, "79CFE5", True)
    add_text(slide, "Move from isolated AI activity to a firm-wide capability that changes offerings and customer value.",
             0.95, 1.94, 3.12, 0.92, 16, WHITE, True)
    add_text(slide, "Leaders translate this direction into action across their teams.", 0.95, 2.98,
             3.12, 0.24, 9.5, "D7E3F8")

    # Cereleon / Momentum Blue panel
    panel = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(4.55), Inches(1.28),
                                   Inches(8.13), Inches(2.02))
    panel.fill.solid()
    panel.fill.fore_color.rgb = rgb(LIGHT)
    panel.line.color.rgb = rgb(MID)
    add_text(slide, "OPERATING MODEL", 4.87, 1.55, 2.8, 0.22, 11, BLUE, True)
    add_text(slide, "CERELEON", 4.87, 1.92, 1.55, 0.28, 16, NAVY, True)
    add_text(slide, "Specialized AI-native engineering\nDeep technical expertise + reusable capability",
             4.87, 2.25, 3.18, 0.67, 11.5, TEXT)
    add_text(slide, "+", 8.12, 2.12, 0.35, 0.35, 22, RED, True, align=PP_ALIGN.CENTER)
    add_text(slide, "MOMENTUM BLUE", 8.60, 1.92, 2.55, 0.28, 16, NAVY, True)
    add_text(slide, "Forward Deployed Engineer model\nBusiness context + enterprise delivery",
             8.60, 2.25, 3.45, 0.67, 11.5, TEXT)

    # Journey panel
    panel = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.65), Inches(3.48),
                                   Inches(7.30), Inches(2.34))
    panel.fill.solid()
    panel.fill.fore_color.rgb = rgb("F7F9FD")
    panel.line.color.rgb = rgb(MID)
    add_text(slide, "LEARNING & ASSESSMENT JOURNEY", 0.95, 3.76, 4.3, 0.22, 11, BLUE, True)

    stages = [
        ("1", "LEARN", "Role-specific journeys"),
        ("2", "ASSESS", "Supervised / proctored"),
        ("3", "GAP", "Individual feedback"),
        ("4", "UPS KILL", "Reassess capability"),
    ]
    x = 0.96
    for i, (n, title, subtitle) in enumerate(stages):
        dot = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(4.22), Inches(0.44), Inches(0.44))
        dot.fill.solid()
        dot.fill.fore_color.rgb = rgb(BLUE if i < 3 else RED)
        dot.line.fill.background()
        add_text(slide, n, x, 4.32, 0.44, 0.16, 8, WHITE, True, align=PP_ALIGN.CENTER)
        add_text(slide, title, x + 0.52, 4.18, 1.18, 0.24, 10.5, NAVY, True)
        add_text(slide, subtitle, x + 0.52, 4.48, 1.05, 0.48, 9, GREY)
        x += 1.72
    add_text(slide, "Initial roles: AI Engineers  |  AI Architects  |  AI Engineering Managers",
             0.95, 5.27, 6.35, 0.28, 10.5, TEXT, True)

    # Q&A / call to action panel
    panel = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(8.13), Inches(3.48),
                                   Inches(4.55), Inches(2.34))
    panel.fill.solid()
    panel.fill.fore_color.rgb = rgb("FFF8F6")
    panel.line.color.rgb = rgb("F3D4CD")
    add_text(slide, "KEY Q&A THEMES", 8.45, 3.76, 3.0, 0.22, 11, RED, True)
    add_text(slide,
             "• Construct and role opportunities\n"
             "• Learning access and skill gaps\n"
             "• Assessment methodology\n"
             "• Day 2 operations and governance\n"
             "• Adoption across teams and accounts",
             8.45, 4.12, 3.65, 1.43, 10.5, TEXT)

    add_text(slide, "LEADERS  |  Share the direction, enable learning and prepare teams for assessment",
             0.65, 6.18, 12.03, 0.33, 12.5, NAVY, True)
    add_text(slide, "EMPLOYEES  |  Begin continuous learning now; use feedback to close gaps and reassess",
             0.65, 6.56, 12.03, 0.33, 12.5, RED, True)

    prs.save(path)


def draw_wrapped(c, text, x, y, width, size, color, leading=None, font="Helvetica"):
    c.setFont(font, size)
    c.setFillColor(HexColor(color))
    leading = leading or size * 1.25
    words = text.split()
    line = ""
    yy = y
    for word in words:
        candidate = f"{line} {word}".strip()
        if stringWidth(candidate, font, size) <= width:
            line = candidate
        else:
            c.drawString(x, yy, line)
            yy -= leading
            line = word
    if line:
        c.drawString(x, yy, line)
    return yy - leading


def create_pdf(path):
    c = canvas.Canvas(str(path), pagesize=landscape(letter))
    w, h = landscape(letter)

    # Page 1
    c.setFillColor(HexColor(WHITE))
    c.rect(0, 0, w, h, fill=1)
    c.setFillColor(HexColor(BLUE))
    c.rect(0, h - 13, w, 13, fill=1)
    c.setFillColor(HexColor(NAVY))
    c.setFont("Helvetica-Bold", 22)
    c.drawString(42, h - 52, "Prompt Trail | AI-Native Transformation")
    c.setFont("Helvetica", 9)
    c.setFillColor(HexColor(GREY))
    c.drawRightString(w - 42, h - 52, "1 / 2")
    c.setStrokeColor(HexColor(MID))
    c.line(42, h - 66, w - 42, h - 66)

    prompts = [
        ("01", "Initial synthesis", "Study the supplied All Hands summary and the Cereleon Learning Hub. Explain the purpose of the transformation, the relationship among Cereleon, Momentum Blue and delivery, and the role-based learning and assessment journey."),
        ("02", "Executive synthesis", "Refine the findings into an executive slide: distinguish the purpose of the All Hands, summarize Cereleon and Momentum Blue, list key Q&A themes, and state the most important messages for employees and leaders."),
        ("03", "Role grounding", "Cross-check the role-specific learning paths for AI Engineering, AI Architecture and AI Engineering Management; preserve only themes supported by the role materials and the townhall summary."),
        ("04", "Clarity and brevity", "Make the output concise and decision-oriented. Use plain language, remove repetition, and organize it so an executive can scan purpose, operating model, journey and call to action."),
        ("05", "Final quality check", "Validate that every required topic appears, no unsupported details are introduced, the page has exactly two sections, and the wording is suitable for a leadership audience."),
    ]
    y = h - 92
    for i, (num, label, prompt) in enumerate(prompts):
        c.setFillColor(HexColor("F3F6FC" if i % 2 == 0 else "EDF3FB"))
        c.roundRect(42, y - 49, w - 84, 56, 7, fill=1, stroke=0)
        c.setFillColor(HexColor(RED))
        c.circle(65, y - 20, 12, fill=1, stroke=0)
        c.setFillColor(HexColor(WHITE))
        c.setFont("Helvetica-Bold", 8)
        c.drawCentredString(65, y - 23, num)
        c.setFillColor(HexColor(BLUE))
        c.setFont("Helvetica-Bold", 10)
        c.drawString(88, y - 12, label)
        c.setFillColor(HexColor(TEXT))
        c.setFont("Helvetica", 9)
        draw_wrapped(c, prompt, 88, y - 29, w - 145, 9, TEXT, 12)
        y -= 67
    c.setFillColor(HexColor(GREY))
    c.setFont("Helvetica", 9)
    c.drawString(42, 24, "Refinement principle: every follow-up increased specificity, leadership relevance and evidence discipline.")
    c.showPage()

    # Page 2
    c.setFillColor(HexColor(WHITE))
    c.rect(0, 0, w, h, fill=1)
    c.setFillColor(HexColor(BLUE))
    c.rect(0, h - 13, w, 13, fill=1)
    c.setFillColor(HexColor(NAVY))
    c.setFont("Helvetica-Bold", 22)
    c.drawString(42, h - 52, "AI-Native Transformation | Executive Summary")
    c.setFont("Helvetica", 9)
    c.setFillColor(HexColor(GREY))
    c.drawRightString(w - 42, h - 52, "2 / 2")
    c.setStrokeColor(HexColor(MID))
    c.line(42, h - 66, w - 42, h - 66)

    # Purpose
    c.setFillColor(HexColor(NAVY))
    c.roundRect(42, h - 205, 235, 118, 8, fill=1, stroke=0)
    c.setFillColor(HexColor("79CFE5"))
    c.setFont("Helvetica-Bold", 9)
    c.drawString(60, h - 112, "WHY THE TOWNHALL")
    c.setFillColor(HexColor(WHITE))
    c.setFont("Helvetica-Bold", 12)
    draw_wrapped(c, "Move from isolated AI activity to a firm-wide capability that changes offerings and customer value.",
                 60, h - 132, 195, 12, WHITE, 15)

    # Operating model
    c.setFillColor(HexColor(LIGHT))
    c.roundRect(294, h - 205, w - 336, 118, 8, fill=1, stroke=0)
    c.setFillColor(HexColor(BLUE))
    c.setFont("Helvetica-Bold", 9)
    c.drawString(312, h - 112, "OPERATING MODEL")
    c.setFillColor(HexColor(NAVY))
    c.setFont("Helvetica-Bold", 13)
    c.drawString(312, h - 139, "CERELEON")
    c.setFont("Helvetica", 9)
    c.setFillColor(HexColor(TEXT))
    draw_wrapped(c, "Specialized AI-native engineering. Deep technical expertise and reusable capability.",
                 312, h - 157, 200, 9, TEXT, 12)
    c.setFillColor(HexColor(RED))
    c.setFont("Helvetica-Bold", 15)
    c.drawCentredString(525, h - 150, "+")
    c.setFillColor(HexColor(NAVY))
    c.setFont("Helvetica-Bold", 13)
    c.drawString(548, h - 139, "MOMENTUM BLUE")
    c.setFont("Helvetica", 9)
    c.setFillColor(HexColor(TEXT))
    draw_wrapped(c, "Forward Deployed Engineer model. Business context and enterprise delivery.",
                 548, h - 157, 200, 9, TEXT, 12)

    # Journey
    c.setFillColor(HexColor("F7F9FD"))
    c.roundRect(42, 125, 450, 140, 8, fill=1, stroke=0)
    c.setFillColor(HexColor(BLUE))
    c.setFont("Helvetica-Bold", 9)
    c.drawString(60, 243, "LEARNING & ASSESSMENT JOURNEY")
    stages = [("1", "LEARN", "Role-specific journeys"),
              ("2", "ASSESS", "Supervised / proctored"),
              ("3", "GAP", "Individual feedback"),
              ("4", "UPSKILL", "Reassess capability")]
    x = 60
    for i, (num, title, sub) in enumerate(stages):
        c.setFillColor(HexColor(BLUE if i < 3 else RED))
        c.circle(x + 13, 202, 13, fill=1, stroke=0)
        c.setFillColor(HexColor(WHITE))
        c.setFont("Helvetica-Bold", 8)
        c.drawCentredString(x + 13, 199, num)
        c.setFillColor(HexColor(NAVY))
        c.setFont("Helvetica-Bold", 9)
        c.drawString(x + 34, 207, title)
        c.setFillColor(HexColor(GREY))
        c.setFont("Helvetica", 8)
        draw_wrapped(c, sub, x + 34, 192, 70, 8, GREY, 10)
        x += 108
    c.setFillColor(HexColor(TEXT))
    c.setFont("Helvetica-Bold", 8.5)
    c.drawString(60, 151, "Initial roles: AI Engineers  |  AI Architects  |  AI Engineering Managers")

    # Q&A
    c.setFillColor(HexColor("FFF8F6"))
    c.roundRect(508, 125, w - 550, 140, 8, fill=1, stroke=0)
    c.setFillColor(HexColor(RED))
    c.setFont("Helvetica-Bold", 9)
    c.drawString(526, 243, "KEY Q&A THEMES")
    c.setFillColor(HexColor(TEXT))
    c.setFont("Helvetica", 9)
    qa = ["Construct and role opportunities",
          "Learning access and skill gaps",
          "Assessment methodology",
          "Day 2 operations and governance",
          "Adoption across teams and accounts"]
    yy = 221
    for item in qa:
        c.drawString(526, yy, "• " + item)
        yy -= 16

    c.setFillColor(HexColor(NAVY))
    c.setFont("Helvetica-Bold", 11)
    c.drawString(42, 94, "LEADERS  |  Share the direction, enable learning and prepare teams for assessment")
    c.setFillColor(HexColor(RED))
    c.drawString(42, 70, "EMPLOYEES  |  Begin continuous learning now; use feedback to close gaps and reassess")
    c.save()


if __name__ == "__main__":
    create_pptx(OUT / "AI_Native_Transformation_Assignment.pptx")
    create_pdf(OUT / "AI_Native_Transformation_Assignment.pdf")
    print(OUT)
