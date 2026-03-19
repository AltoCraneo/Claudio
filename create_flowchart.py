from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
from pptx.oxml.ns import qn
from pptx.oxml import parse_xml
import lxml.etree as etree
from copy import deepcopy

prs = Presentation()
prs.slide_width = Inches(10)
prs.slide_height = Inches(14)

slide_layout = prs.slide_layouts[6]  # blank
slide = prs.slides.add_slide(slide_layout)

# Colors
GREEN_BG = RGBColor(0xC8, 0xE6, 0xDA)       # light green box bg
GREEN_TEXT = RGBColor(0x1A, 0x6B, 0x4A)      # dark green text
GREEN_BORDER = RGBColor(0x5A, 0xB0, 0x8A)    # green border
OLIVE_BG = RGBColor(0xB8, 0xCC, 0xA8)        # all-no box bg
OLIVE_TEXT = RGBColor(0x2E, 0x5A, 0x1E)      # all-no text
RED_BG = RGBColor(0xF5, 0xD5, 0xCC)          # pink/red box bg
RED_TEXT = RGBColor(0x8B, 0x2E, 0x1E)        # dark red text
RED_BORDER = RGBColor(0xC0, 0x70, 0x60)      # red border
TAN_BG = RGBColor(0xF0, 0xE8, 0xCC)          # tan/wheat box bg
TAN_TEXT = RGBColor(0x7A, 0x5A, 0x1A)        # tan text
GRAY_BG = RGBColor(0xE8, 0xE4, 0xDC)         # gray box bg
GRAY_TEXT = RGBColor(0x50, 0x50, 0x50)       # gray text
ARROW_COLOR = RGBColor(0x80, 0x80, 0x80)     # arrow color
BLACK = RGBColor(0x20, 0x20, 0x20)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)


def add_rounded_textbox(slide, left, top, width, height,
                        bold_text, sub_text=None,
                        bg_color=GREEN_BG, bold_color=GREEN_TEXT,
                        sub_color=GREEN_TEXT, border_color=GREEN_BORDER,
                        font_size_bold=13, font_size_sub=11,
                        border_width=Pt(1.5), radius_emu=Emu(120000)):
    """Add a rounded rectangle with bold title and optional subtitle."""
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True

    # Set fill and border via XML
    sp = txBox._element
    spPr = sp.find(qn('p:spPr'))
    if spPr is None:
        spPr = etree.SubElement(sp, qn('p:spPr'))

    # Solid fill
    solidFill = etree.SubElement(spPr, qn('a:solidFill'))
    srgbClr = etree.SubElement(solidFill, qn('a:srgbClr'))
    srgbClr.set('val', '{:02X}{:02X}{:02X}'.format(*bg_color))

    # Rounded corners
    prstGeom = etree.SubElement(spPr, qn('a:prstGeom'))
    prstGeom.set('prst', 'roundRect')
    avLst = etree.SubElement(prstGeom, qn('a:avLst'))
    gd = etree.SubElement(avLst, qn('a:gd'))
    gd.set('name', 'adj')
    gd.set('fmla', 'val 15000')

    # Border
    ln = etree.SubElement(spPr, qn('a:ln'))
    ln.set('w', str(int(border_width)))
    solidFillLn = etree.SubElement(ln, qn('a:solidFill'))
    srgbClrLn = etree.SubElement(solidFillLn, qn('a:srgbClr'))
    srgbClrLn.set('val', '{:02X}{:02X}{:02X}'.format(*border_color))

    # Bold text paragraph
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    run = p.add_run()
    run.text = bold_text
    run.font.bold = True
    run.font.size = Pt(font_size_bold)
    run.font.color.rgb = bold_color

    # Subtitle paragraph
    if sub_text:
        from pptx.util import Pt as PPt
        p2 = tf.add_paragraph()
        p2.alignment = PP_ALIGN.CENTER
        run2 = p2.add_run()
        run2.text = sub_text
        run2.font.bold = False
        run2.font.size = Pt(font_size_sub)
        run2.font.color.rgb = sub_color

    # Vertical centering
    tf.auto_size = None
    txBox.text_frame.margin_top = Pt(8)
    txBox.text_frame.margin_bottom = Pt(8)
    txBox.text_frame.margin_left = Pt(10)
    txBox.text_frame.margin_right = Pt(10)

    return txBox


def add_vertical_rotated_textbox(slide, left, top, width, height,
                                  text, bg_color, text_color, border_color):
    """Add a vertically-rotated label box (for 'First aid cover required')."""
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = False

    sp = txBox._element
    spPr = sp.find(qn('p:spPr'))
    if spPr is None:
        spPr = etree.SubElement(sp, qn('p:spPr'))

    # Solid fill
    solidFill = etree.SubElement(spPr, qn('a:solidFill'))
    srgbClr = etree.SubElement(solidFill, qn('a:srgbClr'))
    srgbClr.set('val', '{:02X}{:02X}{:02X}'.format(*bg_color))

    # Rounded corners
    prstGeom = etree.SubElement(spPr, qn('a:prstGeom'))
    prstGeom.set('prst', 'roundRect')
    avLst = etree.SubElement(prstGeom, qn('a:avLst'))
    gd = etree.SubElement(avLst, qn('a:gd'))
    gd.set('name', 'adj')
    gd.set('fmla', 'val 10000')

    # Border
    ln = etree.SubElement(spPr, qn('a:ln'))
    ln.set('w', str(int(Pt(1.5))))
    solidFillLn = etree.SubElement(ln, qn('a:solidFill'))
    srgbClrLn = etree.SubElement(solidFillLn, qn('a:srgbClr'))
    srgbClrLn.set('val', '{:02X}{:02X}{:02X}'.format(*border_color))

    # Rotation: -90 degrees = 270 degrees in EMU (21600000 = 360 deg)
    xfrm = spPr.find(qn('a:xfrm'))
    if xfrm is None:
        xfrm = etree.SubElement(spPr, qn('a:xfrm'))
        xfrm.insert(0, etree.fromstring(
            f'<a:off xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" x="{left}" y="{top}"/>'))
        xfrm.insert(1, etree.fromstring(
            f'<a:ext xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" cx="{width}" cy="{height}"/>'))
    xfrm.set('rot', '-5400000')  # -90 degrees

    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    run = p.add_run()
    run.text = text
    run.font.bold = True
    run.font.size = Pt(12)
    run.font.color.rgb = text_color

    tf.margin_top = Pt(6)
    tf.margin_bottom = Pt(6)
    tf.margin_left = Pt(6)
    tf.margin_right = Pt(6)

    return txBox


def add_arrow(slide, x1, y1, x2, y2, label=None, label_left=False):
    """Add a line with arrowhead from (x1,y1) to (x2,y2)."""
    from pptx.util import Emu
    from pptx.oxml.ns import qn
    import lxml.etree as etree

    connector = slide.shapes.add_connector(
        1,  # MSO_CONNECTOR.STRAIGHT
        x1, y1, x2, y2
    )
    connector.line.color.rgb = ARROW_COLOR
    connector.line.width = Pt(1.2)

    # Add arrowhead to end
    ln = connector._element.find('.//' + qn('p:spPr') + '//' + qn('a:ln'))
    if ln is None:
        sp = connector._element
        spPr = sp.find(qn('p:spPr'))
        if spPr is None:
            spPr = etree.SubElement(sp, qn('p:spPr'))
        ln = spPr.find(qn('a:ln'))
        if ln is None:
            ln = etree.SubElement(spPr, qn('a:ln'))

    # Find or create the line element on the connector
    cxnSp = connector._element
    spPr = cxnSp.find(qn('p:spPr'))
    if spPr is not None:
        ln_elem = spPr.find(qn('a:ln'))
        if ln_elem is not None:
            # Add tail arrow
            tailEnd = etree.SubElement(ln_elem, qn('a:tailEnd'))
            tailEnd.set('type', 'arrow')
            tailEnd.set('w', 'med')
            tailEnd.set('len', 'med')

    if label:
        # Place label near middle of arrow
        mid_x = (x1 + x2) // 2
        mid_y = (y1 + y2) // 2
        offset = Inches(-0.5) if label_left else Inches(0.05)
        lbl = slide.shapes.add_textbox(mid_x + offset, mid_y - Inches(0.15),
                                        Inches(0.5), Inches(0.3))
        lbl.text_frame.paragraphs[0].text = label
        lbl.text_frame.paragraphs[0].runs[0].font.size = Pt(9)
        lbl.text_frame.paragraphs[0].runs[0].font.color.rgb = GRAY_TEXT


# ─── Layout constants ─────────────────────────────────────────────────────────
L = Inches(1.0)          # left edge of question boxes
W = Inches(5.8)          # width of question boxes
H = Inches(0.75)         # height of each box
GAP = Inches(0.75)       # vertical gap between boxes
START_Y = Inches(1.6)    # y of first question box
R_LEFT = Inches(7.5)     # left of right-side "First aid cover required" strip
R_W = Inches(1.2)        # width of that strip
R_H = Inches(4.2)        # height of that strip
R_TOP = Inches(1.6)      # top of that strip

CENTER_X = L + W / 2    # horizontal center of question column

# ─── Header text ──────────────────────────────────────────────────────────────
hdr = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(9), Inches(0.9))
hdr_tf = hdr.text_frame
hdr_tf.word_wrap = True
p1 = hdr_tf.paragraphs[0]
p1.alignment = PP_ALIGN.CENTER
r1 = p1.add_run()
r1.text = "Before mobilising to any field task, work through each question below."
r1.font.size = Pt(11)
r1.font.color.rgb = GRAY_TEXT
p2 = hdr_tf.add_paragraph()
p2.alignment = PP_ALIGN.CENTER
r2 = p2.add_run()
r2.text = "If ANY answer is YES \u2014 confirm first aid cover before proceeding."
r2.font.size = Pt(11)
r2.font.color.rgb = GRAY_TEXT

# ─── Question boxes ────────────────────────────────────────────────────────────
q_tops = []
for i in range(4):
    y = START_Y + i * (H + GAP)
    q_tops.append(y)

questions = [
    ("1. Will anyone be working alone?", "No buddy, no team on site"),
    ("2. More than 20 min from EMS?", "Ambulance, hospital, urgent care"),
    ("3. High-risk work after controls?", "e.g. heights, confined space, live services"),
    ("4. No verified first aid on site?", "Can\u2019t confirm trained FA + kit on site"),
]

for i, (bold, sub) in enumerate(questions):
    add_rounded_textbox(slide, L, q_tops[i], W, H,
                        bold, sub,
                        bg_color=GREEN_BG, bold_color=GREEN_TEXT,
                        sub_color=GREEN_TEXT, border_color=GREEN_BORDER)

# ─── "First aid cover required" vertical strip ────────────────────────────────
# We'll simulate it with a rotated textbox
add_vertical_rotated_textbox(
    slide,
    left=R_LEFT, top=R_TOP, width=R_W, height=R_H,
    text="First aid cover required",
    bg_color=RED_BG,
    text_color=RED_TEXT,
    border_color=RED_BORDER
)

# ─── "All No" box ─────────────────────────────────────────────────────────────
ALL_NO_TOP = q_tops[3] + H + GAP
add_rounded_textbox(slide, L, ALL_NO_TOP, W, H,
                    "All No \u2014 existing arrangements adequate",
                    "Document your assessment",
                    bg_color=OLIVE_BG, bold_color=OLIVE_TEXT,
                    sub_color=OLIVE_TEXT, border_color=GREEN_BORDER)

# ─── "Confirm FA cover" box ───────────────────────────────────────────────────
CONFIRM_TOP = ALL_NO_TOP + Inches(0.1)
CONFIRM_LEFT = Inches(6.8)
CONFIRM_W = Inches(2.0)
CONFIRM_H = Inches(0.8)
add_rounded_textbox(slide, CONFIRM_LEFT, CONFIRM_TOP, CONFIRM_W, CONFIRM_H,
                    "Confirm FA cover", "Before mobilising",
                    bg_color=RED_BG, bold_color=RED_TEXT,
                    sub_color=RED_TEXT, border_color=RED_BORDER,
                    font_size_bold=11, font_size_sub=9)

# ─── "If unsure" box ──────────────────────────────────────────────────────────
UNSURE_TOP = ALL_NO_TOP + H + GAP + Inches(0.3)
add_rounded_textbox(slide, L, UNSURE_TOP, W, H,
                    "If unsure at any point",
                    "Contact your H&S Business Partner",
                    bg_color=TAN_BG, bold_color=BLACK,
                    sub_color=TAN_TEXT, border_color=RGBColor(0xC8, 0xB8, 0x80))

# ─── Accountability box ────────────────────────────────────────────────────────
ACCT_TOP = UNSURE_TOP + H + GAP
add_rounded_textbox(slide, L, ACCT_TOP, W, Inches(0.9),
                    "Accountability",
                    "The PM/TL coordinating the work is responsible\nfor confirming adequate FA cover before mobilising.",
                    bg_color=GRAY_BG, bold_color=BLACK,
                    sub_color=GRAY_TEXT, border_color=RGBColor(0xB0, 0xA8, 0x98),
                    font_size_sub=10)

# ─── Footer ────────────────────────────────────────────────────────────────────
FTR_TOP = ACCT_TOP + Inches(1.1)
ftr = slide.shapes.add_textbox(Inches(0.5), FTR_TOP, Inches(9), Inches(0.4))
ftr_p = ftr.text_frame.paragraphs[0]
ftr_p.alignment = PP_ALIGN.CENTER
ftr_r = ftr_p.add_run()
ftr_r.text = "Interim guidance \u2014 T+T HSW team \u2014 March 2026"
ftr_r.font.size = Pt(9)
ftr_r.font.color.rgb = GRAY_TEXT

# ─── Arrows: vertical "No" arrows between question boxes ──────────────────────
for i in range(3):
    x = int(CENTER_X)
    y1 = int(q_tops[i] + H)
    y2 = int(q_tops[i + 1])
    add_arrow(slide, x, y1, x, y2, label="No", label_left=True)

# Arrow from Q4 to All-No box
add_arrow(slide,
          int(CENTER_X), int(q_tops[3] + H),
          int(CENTER_X), int(ALL_NO_TOP),
          label="No", label_left=True)

# Arrow from All-No down to Unsure
add_arrow(slide,
          int(CENTER_X), int(ALL_NO_TOP + H),
          int(CENTER_X), int(UNSURE_TOP))

# ─── Arrows: horizontal "Yes" arrows to right strip ───────────────────────────
strip_center_x = int(R_LEFT + R_W / 2)
for i in range(4):
    y = int(q_tops[i] + H / 2)
    x1 = int(L + W)
    x2 = int(R_LEFT)
    add_arrow(slide, x1, y, x2, y, label="Yes")

# Arrow from right strip down to Confirm FA box
confirm_center_y = int(CONFIRM_TOP + CONFIRM_H / 2)
strip_bottom = int(R_TOP + R_H)
add_arrow(slide, strip_center_x, strip_bottom,
          strip_center_x, int(CONFIRM_TOP))

# Arrow from Confirm FA box to Unsure box (left and down)
confirm_bottom_y = int(CONFIRM_TOP + CONFIRM_H)
confirm_center_x = int(CONFIRM_LEFT + CONFIRM_W / 2)
# Go down then left
unsure_right_x = int(L + W)
unsure_center_y = int(UNSURE_TOP + H / 2)
add_arrow(slide, confirm_center_x, confirm_bottom_y,
          confirm_center_x, unsure_center_y)
add_arrow(slide, confirm_center_x, unsure_center_y,
          unsure_right_x, unsure_center_y)

# ─── Save ──────────────────────────────────────────────────────────────────────
out_path = "/home/user/Claudio/first_aid_flowchart.pptx"
prs.save(out_path)
print(f"Saved: {out_path}")
