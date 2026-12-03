from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from lxml import etree
import math

ROOT = "/workspace"
OUT = f"{ROOT}/decks/compass-team-meeting-2026-12-03.pptx"
LOGO = f"{ROOT}/assets/compass-logo.png"

NAVY = RGBColor(0x0E, 0x21, 0x40)
NAVY_SOFT = RGBColor(0x1B, 0x33, 0x5C)
TEAL = RGBColor(0x00, 0xB1, 0xA0)
TEAL_DARK = RGBColor(0x00, 0x7A, 0x7B)
INK = RGBColor(0x1C, 0x2B, 0x3A)
MUTED = RGBColor(0x5B, 0x6B, 0x7D)
RULE = RGBColor(0xD5, 0xDE, 0xE6)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
PALE_TEAL = RGBColor(0xE6, 0xF7, 0xF5)

FONT = "Arial"
FOOTER = "Compass Robotics | FRC #3894"

SLIDE_W = 13.333
SLIDE_H = 7.5
MARGIN_X = 0.6
CONTENT_TOP = 2.05
FOOTER_Y = 6.92

prs = Presentation()
prs.slide_width = Inches(SLIDE_W)
prs.slide_height = Inches(SLIDE_H)
BLANK = prs.slide_layouts[6]


def est_lines(text, width_in, size_pt):
    char_w_in = size_pt * 0.58 / 72
    per_line = max(8, int(width_in / char_w_in))
    return sum(max(1, math.ceil(len(part) / per_line)) for part in text.split("\n"))


def rect(slide, x, y, w, h, fill, shape=MSO_SHAPE.RECTANGLE, line=None):
    shp = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    shp.fill.solid()
    shp.fill.fore_color.rgb = fill
    if line is None:
        shp.line.fill.background()
    else:
        shp.line.color.rgb = line
        shp.line.width = Pt(1.5)
    shp.shadow.inherit = False
    return shp


def textbox(slide, x, y, w, h, text, size, color, bold=False, anchor=MSO_ANCHOR.TOP, align=PP_ALIGN.LEFT):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = 0
    tf.margin_top = tf.margin_bottom = 0
    lines = text.split("\n")
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        r = p.add_run()
        r.text = line
        r.font.name = FONT
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.color.rgb = color
    return tb


def set_bullet(paragraph, char, color_hex, indent_in, size_pt):
    pPr = paragraph._p.get_or_add_pPr()
    pPr.set("marL", str(int(Inches(indent_in))))
    pPr.set("indent", str(-int(Inches(indent_in))))
    for tag in ("a:buClr", "a:buSzPct", "a:buFont", "a:buChar", "a:buNone"):
        for el in pPr.findall(qn(tag)):
            pPr.remove(el)
    buClr = etree.SubElement(pPr, qn("a:buClr"))
    srgb = etree.SubElement(buClr, qn("a:srgbClr"))
    srgb.set("val", color_hex)
    buFont = etree.SubElement(pPr, qn("a:buFont"))
    buFont.set("typeface", "Arial")
    buChar = etree.SubElement(pPr, qn("a:buChar"))
    buChar.set("char", char)


def bullets(slide, items, x, y, w, size=28):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(SLIDE_H - y - 0.9))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = 0
    tf.margin_top = tf.margin_bottom = 0
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(14)
        p.line_spacing = 1.05
        set_bullet(p, "\u25A0", "00B1A0", 0.42, size)
        r = p.add_run()
        r.text = item
        r.font.name = FONT
        r.font.size = Pt(size)
        r.font.color.rgb = INK
    return tb


def footer(slide, number):
    line = slide.shapes.add_connector(1, Inches(MARGIN_X), Inches(FOOTER_Y - 0.14),
                                      Inches(SLIDE_W - MARGIN_X), Inches(FOOTER_Y - 0.14))
    line.line.color.rgb = RULE
    line.line.width = Pt(1)
    textbox(slide, MARGIN_X, FOOTER_Y, 8, 0.35, FOOTER, 13, MUTED, bold=True)
    textbox(slide, SLIDE_W - MARGIN_X - 2, FOOTER_Y, 2, 0.35, str(number), 13, MUTED,
            align=PP_ALIGN.RIGHT)


def header(slide, title, number):
    rect(slide, MARGIN_X, 0.55, 0.9, 0.09, TEAL)
    textbox(slide, MARGIN_X, 0.8, SLIDE_W - 2 * MARGIN_X, 0.9, title, 40, NAVY, bold=True)
    footer(slide, number)


def callout(slide, kind, text, x, y, w):
    is_decide = kind == "DECIDE"
    fill = NAVY if is_decide else TEAL
    label_color = TEAL if is_decide else NAVY
    body_color = WHITE if is_decide else NAVY
    pad = 0.3
    label_h = 0.36
    body_size = 24
    body_lines = est_lines(text, w - 2 * pad, body_size)
    h = pad + label_h + body_lines * body_size * 1.3 / 72 + pad
    rect(slide, x, y, w, h, fill, shape=MSO_SHAPE.ROUNDED_RECTANGLE).adjustments[0] = 0.08
    textbox(slide, x + pad, y + pad, w - 2 * pad, label_h, kind, 16, label_color, bold=True)
    textbox(slide, x + pad, y + pad + label_h, w - 2 * pad, h - pad - label_h - pad,
            text, body_size, body_color, bold=True)
    return y + h


def callouts(slide, items, x=8.85, w=3.9, y=CONTENT_TOP):
    for kind, text in items:
        y = callout(slide, kind, text, x, y, w) + 0.3


def notes(slide, text):
    slide.notes_slide.notes_text_frame.text = text


def content_slide(number, title, items, callout_items, note):
    s = prs.slides.add_slide(BLANK)
    header(s, title, number)
    bullets(s, items, MARGIN_X, CONTENT_TOP, 8.0)
    if callout_items:
        callouts(s, callout_items)
    notes(s, note)
    return s


# 1. Title
s = prs.slides.add_slide(BLANK)
rect(s, 0, 0, SLIDE_W, SLIDE_H, NAVY)
rect(s, 0, 0, 0.28, SLIDE_H, TEAL)
s.shapes.add_picture(LOGO, Inches(8.7), Inches(1.15), Inches(4.2), Inches(4.2))
textbox(s, 0.9, 1.35, 7.4, 0.5, "COMPASS ROBOTICS", 20, TEAL, bold=True)
textbox(s, 0.9, 1.95, 7.6, 1.9, "Team Meeting", 60, WHITE, bold=True)
textbox(s, 0.9, 3.0, 7.6, 0.8, "Thursday, Dec 3, 2026", 36, TEAL, bold=True)
textbox(s, 0.9, 3.95, 7.6, 0.5, "FRC #3894  |  Sarasota", 24, RGBColor(0xC9, 0xD6, 0xE3))
reminder = rect(s, 0.9, 4.9, 6.9, 1.0, NAVY_SOFT, shape=MSO_SHAPE.ROUNDED_RECTANGLE, line=TEAL)
reminder.adjustments[0] = 0.15
textbox(s, 1.2, 5.08, 6.4, 0.35, "REMINDER", 16, TEAL, bold=True)
textbox(s, 1.2, 5.42, 6.4, 0.45, "Meeting is in the portable", 24, WHITE, bold=True)
textbox(s, MARGIN_X + 0.3, FOOTER_Y, 8, 0.35, FOOTER, 13, RGBColor(0xC9, 0xD6, 0xE3), bold=True)
textbox(s, SLIDE_W - MARGIN_X - 2, FOOTER_Y, 2, 0.35, "1", 13, RGBColor(0xC9, 0xD6, 0xE3),
        align=PP_ALIGN.RIGHT)
notes(s, "Welcome. Today is a quick run through the upcoming events and open decisions. "
         "Quick reminder: we meet in the portable today.")

# 2. Orlando Regional
content_slide(
    2,
    "Orlando Regional: Member Count",
    [
        "Need a firm count of who's going",
        "Cost: $275 per member; chaperones up to $595",
        "Checks due Feb 17",
        "Fab Lab waiver still pending",
    ],
    [("ACTION", "Confirm attendance and get waivers in")],
    "We need a firm headcount for Orlando. Each member is $275, and chaperones are up to $595. "
    "Checks are due Feb 17. The Fab Lab waiver is still pending. Action: confirm your attendance and get waivers in.",
)

# 3. CMO
content_slide(
    3,
    "Chief Materials Officer (CMO)",
    [
        "Mentors proposed Shri for CMO",
        "Option raised: split the role between Shri and Gurbaj (Mr. Wirt said it could be split)",
        "Not decided yet",
        "Related: keep bringing #2 plastics (HDPE), like bottle caps and detergent bottles",
    ],
    [("DECIDE", "Shri alone, or a split role?")],
    "Mentors proposed Shri for CMO. Mr. Wirt said the role could be split with Gurbaj, so that is an option on the table. "
    "Nothing is decided yet. Decide whether Shri takes it alone or the role is split. "
    "Also, keep bringing #2 plastics (HDPE) like bottle caps and detergent bottles.",
)

# 4. Tallahassee
content_slide(
    4,
    "Tallahassee Regional: Apr 15–18",
    [
        "10 rooms held at Tru by Hilton, about $300",
        "Need a firm attendee list to lock rooms",
    ],
    [("ACTION", "Get names in by the next meeting")],
    "We are holding 10 rooms at Tru by Hilton, about $300. To lock them in we need a firm attendee list. "
    "Action: get names in by the next meeting.",
)

# 5. Kickoff
content_slide(
    5,
    "Kickoff: Sat Jan 9, Noon",
    [
        "Kit of Parts pickup is in Tampa",
        "We need drivers for the pickup",
    ],
    [
        ("DECIDE", "Where do we watch kickoff?"),
        ("ACTION", "Volunteers for KOP pickup"),
    ],
    "Kickoff is Saturday Jan 9 at noon. We need to decide where we watch it. "
    "The Kit of Parts pickup is in Tampa, and we need drivers. Action: volunteer for KOP pickup.",
)

# 6. Community FIRST
content_slide(
    6,
    "Community FIRST: Tue Dec 15",
    [
        "Need to choose an activity",
        "Fab Lab is closed Tuesdays, so we need another location or plan",
    ],
    [("DECIDE", "Activity and owner")],
    "Community FIRST is Tuesday Dec 15. We need to choose an activity. The Fab Lab is closed on Tuesdays, "
    "so we need another location or a plan. Decide the activity and who owns it.",
)

# 7. Subteam communication
content_slide(
    7,
    "Subteam Communication",
    [
        "Proposal: share design brainstorms and mechanical build progress across subteams",
        "Goal: fewer surprises, faster builds",
    ],
    [("DECIDE", "How and where updates get posted (e.g., Discord channel or weekly check-in)")],
    "The proposal is to share design brainstorms and mechanical build progress across subteams. "
    "The goal is fewer surprises and faster builds. Decide how and where updates get posted, "
    "for example a Discord channel or a weekly check-in.",
)

# 8. RoboRumble
content_slide(
    8,
    "RoboRumble: Sun Dec 6",
    [
        "Goals for the event",
        "Team bonding with Spectre and Ultronic",
        "Volunteer and table logistics",
    ],
    [("ACTION", "Confirm who's attending and helping")],
    "RoboRumble is Sunday Dec 6. We want team bonding with Spectre and Ultronic, and we need volunteers "
    "for table logistics. Action: confirm who's attending and helping.",
)

# 9. Open items
content_slide(
    9,
    "Open Items / Wrap-Up",
    [
        "Shirts/hoodies: pay Mr. Wirt",
        "Competition shirt style",
        "Mr. Wirt: Protobots (15 min)",
        "Scrum: Mech is working on the battery cart",
        "Questions, then wrap up",
    ],
    [("ACTION", "Pay Mr. Wirt for shirts/hoodies")],
    "Quick open items. Pay Mr. Wirt for shirts and hoodies. We still need to settle the competition shirt style. "
    "Mr. Wirt has a 15-minute Protobots segment. Scrum: Mech is working on the battery cart. "
    "Take questions, then wrap up.",
)

prs.save(OUT)
print("saved", OUT, len(prs.slides), "slides")
