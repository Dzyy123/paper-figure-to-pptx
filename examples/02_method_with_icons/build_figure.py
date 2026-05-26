"""
Build a 4-panel method figure (with custom vector icons and an embedded
scatter plot) as an editable .pptx using python-pptx.

Layout (16:9 slide):
- Title bar
- 4 panels: (1) Input — pink, (2) Backbone — blue,
            (3) Probe — purple, (4) Diagnosis — green
- Inter-panel arrows: "feed (image, question)" / "extract h_l" / "compute (VS, FE)"
- Bottom italic caption

Run:
    python build_figure.py
"""

from __future__ import annotations

import math
import random
from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt


# --- Palette ---------------------------------------------------------------
PINK_FILL = RGBColor(0xFD, 0xE0, 0xCB)
PINK_BORDER = RGBColor(0xE2, 0x96, 0x6C)
BLUE_FILL = RGBColor(0xD6, 0xE0, 0xEE)
BLUE_BORDER = RGBColor(0x6F, 0x95, 0xB8)
PURPLE_FILL = RGBColor(0xE2, 0xD3, 0xEC)
PURPLE_BORDER = RGBColor(0x95, 0x7B, 0xB2)
GREEN_FILL = RGBColor(0xD8, 0xE8, 0xD2)
GREEN_BORDER = RGBColor(0x8A, 0xB8, 0x88)

YELLOW_FILL = RGBColor(0xFF, 0xF1, 0xC8)
YELLOW_BORDER = RGBColor(0xD8, 0xBB, 0x65)

OUTCOME_GREEN_FILL = RGBColor(0xCD, 0xE6, 0xC8)
OUTCOME_GREEN_BORDER = RGBColor(0x57, 0x9C, 0x4F)
OUTCOME_GRAY_FILL = RGBColor(0xE3, 0xE3, 0xE3)
OUTCOME_GRAY_BORDER = RGBColor(0x9E, 0x9E, 0x9E)
OUTCOME_ORANGE_FILL = RGBColor(0xFF, 0xCE, 0xBA)
OUTCOME_ORANGE_BORDER = RGBColor(0xD5, 0x6E, 0x3E)

LABEL_PILL_FILL = RGBColor(0xE8, 0xF3, 0xDC)
LABEL_PILL_BORDER = RGBColor(0x8A, 0xB8, 0x88)
LABEL_PILL_TEXT = RGBColor(0x3F, 0x71, 0x3F)

VISION_REGION = RGBColor(0xFF, 0xEF, 0xD5)
FUSION_REGION = RGBColor(0xFE, 0xDC, 0xD0)
BALANCED_REGION = RGBColor(0xFA, 0xFA, 0xFA)

RED_LINE = RGBColor(0xD9, 0x4F, 0x3D)
BLUE_LINE = RGBColor(0x3E, 0x86, 0xBD)
DOT_BLUE = RGBColor(0x3F, 0x6F, 0xA8)
PLUS_GREEN = RGBColor(0x4C, 0x9B, 0x53)

DARK = RGBColor(0x1F, 0x1F, 0x1F)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
BLACK = RGBColor(0x00, 0x00, 0x00)
GRAY_LINE = RGBColor(0xA0, 0xA0, 0xA0)

SERIF = "Cambria"
SANS = "Calibri"


# --- OOXML helpers (copied verbatim from example 01) -----------------------
def _ln(line_shape):
    spPr = line_shape._element.spPr
    ln = spPr.find(qn("a:ln"))
    if ln is None:
        ln = etree.SubElement(spPr, qn("a:ln"))
    return ln


def _set_dash(line_shape, val="dash"):
    ln = _ln(line_shape)
    for d in ln.findall(qn("a:prstDash")):
        ln.remove(d)
    el = etree.SubElement(ln, qn("a:prstDash"))
    el.set("val", val)


def _set_arrow(line_shape, *, head=False, tail=False, kind="triangle",
               w="med", length="med"):
    ln = _ln(line_shape)
    for spec_head, spec_tag in ((head, "a:headEnd"), (tail, "a:tailEnd")):
        if not spec_head:
            continue
        for e in ln.findall(qn(spec_tag)):
            ln.remove(e)
        e = etree.SubElement(ln, qn(spec_tag))
        e.set("type", kind); e.set("w", w); e.set("len", length)


def _set_baseline(run, value_pct):
    rPr = run._r.get_or_add_rPr()
    rPr.set("baseline", str(value_pct))


# --- Text + shape helpers --------------------------------------------------
def add_text(slide, x, y, w, h, text, *, size=11, bold=False, italic=False,
             align="center", color=DARK, anchor="middle", font=SANS):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = 0
    tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE,
                          "bottom": MSO_ANCHOR.BOTTOM}[anchor]
    lines = text.split("\n")
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER,
                       "right": PP_ALIGN.RIGHT}[align]
        run = p.add_run()
        run.text = line
        run.font.size = Pt(size); run.font.bold = bold; run.font.italic = italic
        run.font.color.rgb = color; run.font.name = font
    return tb


def add_runs(slide, x, y, w, h, runs, *, size=11, align="center", color=DARK,
             anchor="middle", font=SANS):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = 0
    tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE,
                          "bottom": MSO_ANCHOR.BOTTOM}[anchor]
    paragraphs_data = [runs] if not (runs and isinstance(runs[0], list)) else runs
    for pi, prun in enumerate(paragraphs_data):
        p = tf.paragraphs[0] if pi == 0 else tf.add_paragraph()
        p.alignment = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER,
                       "right": PP_ALIGN.RIGHT}[align]
        for r in prun:
            run = p.add_run()
            run.text = r["t"]
            run.font.size = Pt(r.get("size", size))
            run.font.bold = r.get("bold", False)
            run.font.italic = r.get("italic", False)
            run.font.color.rgb = r.get("color", color)
            run.font.name = r.get("font", font)
            if r.get("sub"):
                _set_baseline(run, -25000)
            if r.get("sup"):
                _set_baseline(run, 30000)
    return tb


def add_panel(slide, x, y, w, h, fill, border, *, border_pt=2.2, corner=0.05):
    s = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                               Inches(x), Inches(y), Inches(w), Inches(h))
    s.adjustments[0] = corner
    s.fill.solid(); s.fill.fore_color.rgb = fill
    s.line.color.rgb = border; s.line.width = Pt(border_pt)
    s.shadow.inherit = False
    return s


def add_rect(slide, x, y, w, h, fill, border, *, border_pt=1.2, corner=0.10):
    s = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                               Inches(x), Inches(y), Inches(w), Inches(h))
    s.adjustments[0] = corner
    s.fill.solid(); s.fill.fore_color.rgb = fill
    s.line.color.rgb = border; s.line.width = Pt(border_pt)
    s.shadow.inherit = False
    return s


def add_label_box(slide, x, y, w, h, text, *, size=10, bold=False, italic=False,
                  fill=WHITE, border=DARK, border_pt=1.0, corner=0.18,
                  color=DARK, font=SANS):
    add_rect(slide, x, y, w, h, fill, border, border_pt=border_pt, corner=corner)
    add_text(slide, x, y, w, h, text, size=size, bold=bold, italic=italic,
             color=color, align="center", anchor="middle", font=font)


def add_label_pill(slide, x, y, w, h, text):
    """Small pill-shaped label (used for vis_mid / llm_early / ... tags)."""
    s = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                               Inches(x), Inches(y), Inches(w), Inches(h))
    s.adjustments[0] = 0.50
    s.fill.solid(); s.fill.fore_color.rgb = LABEL_PILL_FILL
    s.line.color.rgb = LABEL_PILL_BORDER; s.line.width = Pt(1.0)
    s.shadow.inherit = False
    add_text(slide, x, y, w, h, text, size=8, italic=True,
             color=LABEL_PILL_TEXT, align="center", anchor="middle", font=SERIF)


def add_line(slide, x1, y1, x2, y2, *, color=BLACK, width=1.2):
    line = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,
                                      Inches(x1), Inches(y1),
                                      Inches(x2), Inches(y2))
    line.line.color.rgb = color
    line.line.width = Pt(width)
    return line


def add_arrow(slide, x1, y1, x2, y2, *, color=DARK, width=1.4, dashed=False):
    line = add_line(slide, x1, y1, x2, y2, color=color, width=width)
    if dashed:
        _set_dash(line)
    _set_arrow(line, tail=True)
    return line


def add_oval(slide, cx, cy, rx, ry, *, fill=WHITE, border=BLACK, border_pt=1.0):
    s = slide.shapes.add_shape(MSO_SHAPE.OVAL,
                               Inches(cx - rx), Inches(cy - ry),
                               Inches(rx * 2), Inches(ry * 2))
    s.fill.solid(); s.fill.fore_color.rgb = fill
    s.line.color.rgb = border; s.line.width = Pt(border_pt)
    s.shadow.inherit = False
    return s


def add_plus_marker(slide, cx, cy, size=0.045, *, color=PLUS_GREEN, width=1.5):
    add_line(slide, cx - size, cy, cx + size, cy, color=color, width=width)
    add_line(slide, cx, cy - size, cx, cy + size, color=color, width=width)


def add_freeform_triangle(slide, points, fill, border=None):
    """Fill a triangle via FREEFORM."""
    ff = slide.shapes.build_freeform(
        Inches(points[0][0]), Inches(points[0][1]), scale=914400.0
    )
    ff.add_line_segments([(Inches(x), Inches(y)) for (x, y) in points[1:]],
                         close=True)
    s = ff.convert_to_shape()
    s.fill.solid(); s.fill.fore_color.rgb = fill
    if border is None:
        s.line.fill.background()
    else:
        s.line.color.rgb = border
    s.shadow.inherit = False
    return s


# --- Icons (pendulum / water flow / circuit) -------------------------------
def draw_pendulum(slide, cx, cy):
    """A simple pendulum: anchor bar + string + bob."""
    bar_y = cy - 0.30
    add_line(slide, cx - 0.30, bar_y, cx + 0.30, bar_y, color=DARK, width=2.4)
    # 3 hatching marks on the bar
    for off in (-0.20, -0.10, 0.0, 0.10, 0.20):
        add_line(slide, cx + off, bar_y - 0.05, cx + off + 0.04, bar_y,
                 color=DARK, width=0.8)
    # string (slightly tilted right)
    bob_x = cx + 0.10
    bob_y = cy + 0.18
    add_line(slide, cx, bar_y, bob_x, bob_y, color=DARK, width=1.4)
    # bob
    add_oval(slide, bob_x, bob_y + 0.06, 0.08, 0.08,
             fill=DARK, border=DARK, border_pt=1.0)


def draw_water_flow(slide, cx, cy):
    """Three stacked sine-wave-like curves."""
    n = 8
    half = 0.32
    span = half * 2
    amp = 0.05
    for row in range(3):
        y0 = cy - 0.13 + row * 0.13
        x_prev = cx - half
        y_prev = y0
        for k in range(1, n + 1):
            t = k / n
            x = cx - half + t * span
            y = y0 + amp * math.sin(2 * math.pi * t + row * 0.6)
            add_line(slide, x_prev, y_prev, x, y, color=DARK, width=1.6)
            x_prev, y_prev = x, y


def draw_circuit(slide, cx, cy):
    """Simple RLC-like loop: rectangle + zigzag resistor + battery cells."""
    w, h = 0.62, 0.36
    x0, y0 = cx - w / 2, cy - h / 2
    # outer rectangle frame
    add_line(slide, x0, y0, x0 + w, y0, color=DARK, width=1.6)
    add_line(slide, x0 + w, y0, x0 + w, y0 + h, color=DARK, width=1.6)
    add_line(slide, x0 + w, y0 + h, x0, y0 + h, color=DARK, width=1.6)
    add_line(slide, x0, y0 + h, x0, y0, color=DARK, width=1.6)
    # zigzag resistor on top edge
    seg = 0.06
    zig_xs = [x0 + 0.16 + i * seg for i in range(6)]
    zig_ys = [y0 + (0.03 if i % 2 == 0 else -0.04) for i in range(6)]
    for i in range(len(zig_xs) - 1):
        add_line(slide, zig_xs[i], zig_ys[i], zig_xs[i + 1], zig_ys[i + 1],
                 color=DARK, width=1.6)
    # battery cells on bottom edge (two parallel lines)
    bx = x0 + w / 2
    by = y0 + h
    add_line(slide, bx - 0.06, by - 0.04, bx - 0.06, by + 0.04,
             color=DARK, width=2.6)
    add_line(slide, bx + 0.02, by - 0.07, bx + 0.02, by + 0.07,
             color=DARK, width=2.6)


# --- Build slide -----------------------------------------------------------
def build():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # Title
    add_text(slide, 0.20, 0.05, 12.95, 0.50,
             "Causal Interventional Probing (CIP): "
             "A Layer-wise Diagnostic Framework for VLMs",
             size=20, bold=True, font=SERIF)

    # Panel geometry ----------------------------------------------------
    PY, PH = 0.62, 5.60
    PA_X, PA_W = 0.20, 2.10                # Input
    PB_X, PB_W = 2.50, 3.45                # VLM Backbone
    PC_X, PC_W = 6.15, 3.50                # CIP Probe
    PD_X, PD_W = 9.85, 3.30                # Diagnosis

    add_panel(slide, PA_X, PY, PA_W, PH, PINK_FILL, PINK_BORDER)
    add_panel(slide, PB_X, PY, PB_W, PH, BLUE_FILL, BLUE_BORDER)
    add_panel(slide, PC_X, PY, PC_W, PH, PURPLE_FILL, PURPLE_BORDER)
    add_panel(slide, PD_X, PY, PD_W, PH, GREEN_FILL, GREEN_BORDER)

    # Panel headers
    add_text(slide, PA_X, PY + 0.06, PA_W, 0.36, "1. Input",
             size=14, bold=True, font=SERIF)
    add_text(slide, PB_X, PY + 0.06, PB_W, 0.36, "2. VLM Backbone",
             size=14, bold=True, font=SERIF)
    add_text(slide, PC_X, PY + 0.06, PC_W, 0.36, "3. CIP Probe",
             size=14, bold=True, font=SERIF)
    add_text(slide, PD_X, PY + 0.06, PD_W, 0.36, "4. Diagnosis",
             size=14, bold=True, font=SERIF)

    # ============================================================
    # Panel 1: Input (icons + task box)
    # ============================================================
    icon_cx = PA_X + PA_W / 2
    draw_pendulum(slide, icon_cx, 1.45)
    add_text(slide, PA_X, 1.85, PA_W, 0.24, "Pendulum",
             size=10, bold=True, font=SERIF)

    draw_water_flow(slide, icon_cx, 2.55)
    add_text(slide, PA_X, 2.85, PA_W, 0.24, "Water Flow",
             size=10, bold=True, font=SERIF)

    draw_circuit(slide, icon_cx, 3.60)
    add_text(slide, PA_X, 3.95, PA_W, 0.24, "Circuit",
             size=10, bold=True, font=SERIF)

    # Task box
    tb_x = PA_X + 0.12; tb_y = 4.55; tb_w = PA_W - 0.24; tb_h = 1.15
    add_rect(slide, tb_x, tb_y, tb_w, tb_h, WHITE, DARK,
             border_pt=1.2, corner=0.06)
    add_text(slide, tb_x, tb_y + 0.05, tb_w, 0.24,
             "5 tasks / 3 scenarios", size=9, bold=True, font=SERIF)
    add_text(slide, tb_x, tb_y + 0.30, tb_w, 0.22,
             "4 causal + 1 perception", size=9, italic=True, font=SERIF)
    add_rect(slide, tb_x + 0.08, tb_y + 0.62, tb_w - 0.16, 0.40,
             WHITE, DARK, border_pt=1.0, corner=0.10)
    add_runs(slide, tb_x + 0.08, tb_y + 0.62, tb_w - 0.16, 0.40,
             [{"t": "D", "italic": True, "bold": True, "font": SERIF},
              {"t": " = {("},
              {"t": "x", "italic": True, "font": SERIF},
              {"t": "v", "sub": True, "italic": True, "size": 8},
              {"t": ", "},
              {"t": "x", "italic": True, "font": SERIF},
              {"t": "t", "sub": True, "italic": True, "size": 8},
              {"t": ", "},
              {"t": "A", "italic": True, "font": SERIF},
              {"t": ", "},
              {"t": "C", "italic": True, "font": SERIF},
              {"t": ")}"}],
             size=10, align="center", anchor="middle")

    # ============================================================
    # Panel 2: VLM Backbone
    # ============================================================
    # Yellow Core innovation header
    ci_x = PB_X + 0.25; ci_y = 0.97; ci_w = PB_W - 0.50; ci_h = 0.50
    add_rect(slide, ci_x, ci_y, ci_w, ci_h, YELLOW_FILL, YELLOW_BORDER,
             border_pt=1.4, corner=0.18)
    add_text(slide, ci_x, ci_y + 0.02, ci_w, 0.22,
             "Core innovation:", size=9, bold=True, font=SERIF)
    add_text(slide, ci_x, ci_y + 0.24, ci_w, 0.22,
             "probe 6 hidden-state taps", size=10, italic=True, font=SERIF)

    # Two-column: Question x_t | Image x_v
    col1_x = PB_X + 0.18; col2_x = PB_X + PB_W / 2 + 0.10
    col_w = (PB_W - 0.60) / 2

    add_rect(slide, col1_x, 1.65, col_w, 0.34, WHITE, DARK,
             border_pt=1.0, corner=0.12)
    add_runs(slide, col1_x, 1.65, col_w, 0.34,
             [{"t": "Question "},
              {"t": "x", "italic": True, "font": SERIF},
              {"t": "t", "sub": True, "italic": True, "size": 8}],
             size=10, align="center", anchor="middle")

    add_rect(slide, col2_x, 1.65, col_w, 0.34, WHITE, DARK,
             border_pt=1.0, corner=0.12)
    add_runs(slide, col2_x, 1.65, col_w, 0.34,
             [{"t": "Image "},
              {"t": "x", "italic": True, "font": SERIF},
              {"t": "v", "sub": True, "italic": True, "size": 8}],
             size=10, align="center", anchor="middle")

    # arrows down to next row
    add_arrow(slide, col1_x + col_w / 2, 2.00, col1_x + col_w / 2, 2.18,
              color=DARK, width=1.2)
    add_arrow(slide, col2_x + col_w / 2, 2.00, col2_x + col_w / 2, 2.18,
              color=DARK, width=1.2)

    # Text Embed | Vision Encoder
    add_rect(slide, col1_x, 2.20, col_w, 0.42, WHITE, DARK,
             border_pt=1.0, corner=0.10)
    add_text(slide, col1_x, 2.20, col_w, 0.42,
             "Text\nEmbed", size=10, bold=True, font=SERIF)

    add_rect(slide, col2_x, 2.20, col_w, 0.42, WHITE, DARK,
             border_pt=1.0, corner=0.10)
    add_text(slide, col2_x, 2.20, col_w, 0.42,
             "Vision\nEncoder", size=10, bold=True, font=SERIF)

    # vis_mid / vis_out pills (to the right of Vision Encoder)
    pill_x = col2_x + col_w + 0.05; pill_w = 0.62; pill_h = 0.18
    add_label_pill(slide, pill_x, 2.20, pill_w, pill_h, "vis_mid")
    add_label_pill(slide, pill_x, 2.42, pill_w, pill_h, "vis_out")

    # arrows down
    add_arrow(slide, col1_x + col_w / 2, 2.64, col1_x + col_w / 2, 2.80,
              color=DARK, width=1.2)
    add_arrow(slide, col2_x + col_w / 2, 2.64, col2_x + col_w / 2, 2.80,
              color=DARK, width=1.2)

    # Projector† (right column)
    proj_x = col2_x; proj_y = 2.82
    add_rect(slide, proj_x, proj_y, col_w, 0.40, WHITE, DARK,
             border_pt=1.0, corner=0.10)
    add_runs(slide, proj_x, proj_y, col_w, 0.40,
             [{"t": "Projector", "bold": True, "font": SERIF},
              {"t": "†", "sup": True, "size": 8}],
             size=10, align="center", anchor="middle")
    add_label_pill(slide, pill_x, proj_y + 0.10, pill_w, pill_h, "vis_proj")

    # Fuse (circle with plus) — combine text + visual
    fuse_y = 3.45
    fuse_x = (col1_x + col_w / 2 + col2_x + col_w / 2) / 2
    # arrows from text-embed and projector to fuse
    add_line(slide, col1_x + col_w / 2, 2.62, col1_x + col_w / 2, fuse_y,
             color=DARK, width=1.2)
    add_line(slide, col1_x + col_w / 2, fuse_y, fuse_x - 0.10, fuse_y,
             color=DARK, width=1.2)
    add_line(slide, col2_x + col_w / 2, proj_y + 0.40, col2_x + col_w / 2, fuse_y,
             color=DARK, width=1.2)
    add_line(slide, col2_x + col_w / 2, fuse_y, fuse_x + 0.10, fuse_y,
             color=DARK, width=1.2)
    add_oval(slide, fuse_x, fuse_y, 0.10, 0.10,
             fill=WHITE, border=DARK, border_pt=1.4)
    add_text(slide, fuse_x - 0.08, fuse_y - 0.10, 0.16, 0.20, "+",
             size=12, bold=True, align="center", anchor="middle")
    add_runs(slide, fuse_x + 0.15, fuse_y - 0.10, 1.10, 0.20,
             [{"t": "fuse ["},
              {"t": "h", "italic": True, "font": SERIF},
              {"t": "p", "sub": True, "italic": True, "size": 8},
              {"t": " ; "},
              {"t": "h", "italic": True, "font": SERIF},
              {"t": "t", "sub": True, "italic": True, "size": 8},
              {"t": "]"}],
             size=10, align="left", anchor="middle")

    # arrow from fuse down to LLM Decoder
    add_arrow(slide, fuse_x, fuse_y + 0.10, fuse_x, fuse_y + 0.36,
              color=DARK, width=1.2)

    # LLM Decoder
    llm_y = fuse_y + 0.36; llm_w = PB_W - 0.60
    add_rect(slide, PB_X + 0.30, llm_y, llm_w, 0.50, WHITE, DARK,
             border_pt=1.0, corner=0.10)
    add_text(slide, PB_X + 0.30, llm_y, llm_w, 0.50,
             "LLM Decoder", size=11, bold=True, font=SERIF)

    # llm_early / llm_mid / llm_late pills
    lp_x = PB_X + 0.30 + llm_w + 0.05
    add_label_pill(slide, lp_x, llm_y - 0.02, pill_w, pill_h, "llm_early")
    add_label_pill(slide, lp_x, llm_y + 0.20, pill_w, pill_h, "llm_mid")
    add_label_pill(slide, lp_x, llm_y + 0.42, pill_w, pill_h, "llm_late")

    # Panel 2 italic caption
    add_runs(slide, PB_X + 0.10, PY + PH - 0.65, PB_W - 0.20, 0.55,
             [[{"t": "extract ", "italic": True},
               {"t": "h", "italic": True, "font": SERIF},
               {"t": "l", "sub": True, "italic": True, "size": 8},
               {"t": " at any of the 6 hidden-state taps", "italic": True}],
              [{"t": "† projector skipped on Gemma-4 / Phi-4-MM",
                "italic": True}]],
             size=8, align="center", anchor="top", font=SERIF)

    # ============================================================
    # Panel 3: CIP Probe
    # ============================================================
    # Yellow Core innovation header
    ci2_x = PC_X + 0.25; ci2_y = 0.97; ci2_w = PC_W - 0.50; ci2_h = 0.50
    add_rect(slide, ci2_x, ci2_y, ci2_w, ci2_h, YELLOW_FILL, YELLOW_BORDER,
             border_pt=1.4, corner=0.18)
    add_text(slide, ci2_x, ci2_y + 0.02, ci2_w, 0.22,
             "Core innovation:", size=9, bold=True, font=SERIF)
    add_text(slide, ci2_x, ci2_y + 0.24, ci2_w, 0.22,
             "disjoint splits + Haar null", size=10, italic=True, font=SERIF)

    # h_l hidden state header
    hs_y = 1.62
    add_rect(slide, PC_X + 1.05, hs_y, PC_W - 2.10, 0.36, WHITE, DARK,
             border_pt=1.0, corner=0.12)
    add_runs(slide, PC_X + 1.05, hs_y, PC_W - 2.10, 0.36,
             [{"t": "h", "italic": True, "font": SERIF},
              {"t": "l", "sub": True, "italic": True, "size": 8},
              {"t": "   hidden state at any tap"}],
             size=10, align="center", anchor="middle")

    # Two split branches
    sp_y = 2.15
    spl_x = PC_X + 0.18; spr_x = PC_X + PC_W / 2 + 0.05
    sp_w = (PC_W - 0.50) / 2

    add_rect(slide, spl_x, sp_y, sp_w, 0.34, WHITE, DARK,
             border_pt=1.0, corner=0.12)
    add_runs(slide, spl_x, sp_y, sp_w, 0.34,
             [{"t": "[Split A: "},
              {"t": "D", "italic": True, "font": SERIF},
              {"t": "A", "sub": True, "italic": True, "size": 8},
              {"t": "]"}],
             size=10, align="center", anchor="middle")

    add_rect(slide, spr_x, sp_y, sp_w, 0.34, WHITE, DARK,
             border_pt=1.0, corner=0.12)
    add_runs(slide, spr_x, sp_y, sp_w, 0.34,
             [{"t": "[Split B: "},
              {"t": "D", "italic": True, "font": SERIF},
              {"t": "B", "sub": True, "italic": True, "size": 8},
              {"t": "]"}],
             size=10, align="center", anchor="middle")

    # "disjoint partition" tag between
    add_text(slide, PC_X + PC_W / 2 - 0.55, sp_y - 0.05, 1.10, 0.16,
             "disjoint", size=7, italic=True, font=SERIF)
    add_text(slide, PC_X + PC_W / 2 - 0.55, sp_y + 0.10, 1.10, 0.16,
             "partition", size=7, italic=True, font=SERIF)

    # Step 1 (left) / Step 2 (right)
    st_y = 2.65; st_h = 0.66
    add_rect(slide, spl_x, st_y, sp_w, st_h, WHITE, DARK,
             border_pt=1.0, corner=0.08)
    add_text(slide, spl_x, st_y + 0.02, sp_w, 0.24,
             "Step 1 —", size=9, bold=True, font=SERIF)
    add_runs(slide, spl_x + 0.04, st_y + 0.24, sp_w - 0.08, 0.42,
             [[{"t": "Direction probe"}],
              [{"t": "on "},
               {"t": "D", "italic": True, "font": SERIF},
               {"t": "A", "sub": True, "italic": True, "size": 7},
               {"t": ": "},
               {"t": "A", "italic": True, "font": SERIF},
               {"t": " → "},
               {"t": "W", "italic": True, "font": SERIF},
               {"t": "A", "sub": True, "italic": True, "size": 7},
               {"t": " → "},
               {"t": "V", "italic": True, "font": SERIF},
               {"t": "A", "sub": True, "italic": True, "size": 7}]],
             size=8, align="center", anchor="top", font=SERIF)

    add_rect(slide, spr_x, st_y, sp_w, st_h, WHITE, DARK,
             border_pt=1.0, corner=0.08)
    add_text(slide, spr_x, st_y + 0.02, sp_w, 0.24,
             "Step 2 —", size=9, bold=True, font=SERIF)
    add_runs(slide, spr_x + 0.04, st_y + 0.24, sp_w - 0.08, 0.42,
             [[{"t": "Effect probe on "},
               {"t": "D", "italic": True, "font": SERIF},
               {"t": "B", "sub": True, "italic": True, "size": 7},
               {"t": ":"}],
              [{"t": "C", "italic": True, "font": SERIF},
               {"t": " → "},
               {"t": "W", "italic": True, "font": SERIF},
               {"t": "C", "sub": True, "italic": True, "size": 7},
               {"t": "  (independent of "},
               {"t": "W", "italic": True, "font": SERIF},
               {"t": "A", "sub": True, "italic": True, "size": 7},
               {"t": ")"}]],
             size=8, align="center", anchor="top", font=SERIF)

    # Step 3 closed-form alignment
    s3_y = 3.45; s3_h = 0.92
    add_rect(slide, PC_X + 0.18, s3_y, PC_W - 0.36, s3_h, WHITE, DARK,
             border_pt=1.0, corner=0.08)
    add_text(slide, PC_X + 0.18, s3_y + 0.02, PC_W - 0.36, 0.24,
             "Step 3 — closed-form alignment", size=9, bold=True, font=SERIF)
    # CIP formula: CIP(l;A,C) = ||W_C V_A^(k)||_F / (||W_C||_F * sqrt(k/d))
    add_runs(slide, PC_X + 0.20, s3_y + 0.28, PC_W - 0.40, 0.30,
             [{"t": "CIP", "bold": True, "font": SERIF},
              {"t": "("},
              {"t": "l", "italic": True, "font": SERIF},
              {"t": "; "},
              {"t": "A", "italic": True, "font": SERIF},
              {"t": ", "},
              {"t": "C", "italic": True, "font": SERIF},
              {"t": ")  =  "},
              {"t": "‖", "size": 11},
              {"t": "W", "italic": True, "font": SERIF},
              {"t": "C", "sub": True, "italic": True, "size": 7},
              {"t": " V", "italic": True, "font": SERIF},
              {"t": "A", "sub": True, "italic": True, "size": 7},
              {"t": "(k)", "sup": True, "italic": True, "size": 7},
              {"t": "‖", "size": 11},
              {"t": "F", "sub": True, "size": 7},
              {"t": "  /  "},
              {"t": "‖", "size": 11},
              {"t": "W", "italic": True, "font": SERIF},
              {"t": "C", "sub": True, "italic": True, "size": 7},
              {"t": "‖", "size": 11},
              {"t": "F", "sub": True, "size": 7},
              {"t": " · "},
              {"t": "√(", "size": 11},
              {"t": "k/d", "italic": True, "font": SERIF},
              {"t": ")", "size": 11}],
             size=10, align="center", anchor="middle", font=SERIF)

    # Three outcome chips
    out_y = 4.50; out_h = 0.55
    out_w = (PC_W - 0.50) / 3
    out_x0 = PC_X + 0.15

    add_label_box(slide, out_x0, out_y, out_w, out_h,
                  "CIP ≫ 1\naligned", size=9, bold=True,
                  fill=OUTCOME_GREEN_FILL, border=OUTCOME_GREEN_BORDER,
                  border_pt=1.2, corner=0.18, font=SERIF)
    add_label_box(slide, out_x0 + out_w + 0.10, out_y, out_w, out_h,
                  "CIP ≈ 1\nnull", size=9, bold=True,
                  fill=OUTCOME_GRAY_FILL, border=OUTCOME_GRAY_BORDER,
                  border_pt=1.2, corner=0.18, font=SERIF)
    add_label_box(slide, out_x0 + 2 * (out_w + 0.10), out_y, out_w, out_h,
                  "CIP < 1\nanti-aligned", size=9, bold=True,
                  fill=OUTCOME_ORANGE_FILL, border=OUTCOME_ORANGE_BORDER,
                  border_pt=1.2, corner=0.18, font=SERIF)

    # Panel 3 italic caption
    add_text(slide, PC_X + 0.10, PY + PH - 0.40, PC_W - 0.20, 0.30,
             "Haar baseline: CIP ≈ 1 by construction",
             size=9, italic=True, anchor="middle", font=SERIF)

    # ============================================================
    # Panel 4: Diagnosis
    # ============================================================
    # Two formula sub-boxes: Visual Sufficiency / Fusion Efficiency
    fb_y = 0.95; fb_h = 0.85
    fb_w = (PD_W - 0.40) / 2 - 0.04
    fb_x0 = PD_X + 0.16

    add_rect(slide, fb_x0, fb_y, fb_w, fb_h, WHITE, DARK,
             border_pt=1.0, corner=0.08)
    add_text(slide, fb_x0, fb_y + 0.02, fb_w, 0.42,
             "Visual\nSufficiency", size=9, bold=True, font=SERIF)
    add_runs(slide, fb_x0, fb_y + 0.46, fb_w, 0.36,
             [{"t": "VS", "bold": True, "font": SERIF},
              {"t": " = "},
              {"t": "CIP", "bold": True, "font": SERIF},
              {"t": "("},
              {"t": "h", "italic": True, "font": SERIF},
              {"t": "vis_proj", "sub": True, "italic": True, "size": 6},
              {"t": ")"}],
             size=8, align="center", anchor="top", font=SERIF)
    add_runs(slide, fb_x0, fb_y + 0.66, fb_w, 0.18,
             [{"t": "/ max", "size": 7},
              {"t": "l", "sub": True, "italic": True, "size": 6},
              {"t": " CIP", "size": 8, "bold": True, "font": SERIF},
              {"t": "("},
              {"t": "h", "italic": True, "font": SERIF},
              {"t": "l", "sub": True, "italic": True, "size": 6},
              {"t": ")"}],
             size=8, align="center", anchor="top", font=SERIF)

    fb_x1 = fb_x0 + fb_w + 0.08
    add_rect(slide, fb_x1, fb_y, fb_w, fb_h, WHITE, DARK,
             border_pt=1.0, corner=0.08)
    add_text(slide, fb_x1, fb_y + 0.02, fb_w, 0.42,
             "Fusion\nEfficiency", size=9, bold=True, font=SERIF)
    add_runs(slide, fb_x1, fb_y + 0.46, fb_w, 0.36,
             [{"t": "FE", "bold": True, "font": SERIF},
              {"t": " = "},
              {"t": "CIP", "bold": True, "font": SERIF},
              {"t": "("},
              {"t": "h", "italic": True, "font": SERIF},
              {"t": "llm_early", "sub": True, "italic": True, "size": 6},
              {"t": ")"}],
             size=8, align="center", anchor="top", font=SERIF)
    add_runs(slide, fb_x1, fb_y + 0.66, fb_w, 0.18,
             [{"t": "/ "},
              {"t": "CIP", "bold": True, "font": SERIF, "size": 8},
              {"t": "("},
              {"t": "h", "italic": True, "font": SERIF},
              {"t": "vis_proj", "sub": True, "italic": True, "size": 6},
              {"t": ")"}],
             size=8, align="center", anchor="top", font=SERIF)

    # Scatter plot
    pl_x0 = PD_X + 0.40; pl_y0 = 2.10
    pl_x1 = PD_X + PD_W - 0.20; pl_y1 = 4.20

    # axes
    add_line(slide, pl_x0, pl_y1, pl_x1, pl_y1, color=DARK, width=1.0)
    add_line(slide, pl_x0, pl_y0, pl_x0, pl_y1, color=DARK, width=1.0)
    # Tick labels
    add_text(slide, pl_x0 - 0.10, pl_y1 - 0.02, 0.20, 0.16, "0",
             size=7, align="center", anchor="middle")
    add_text(slide, pl_x1 - 0.10, pl_y1 + 0.02, 0.20, 0.16, "1",
             size=7, align="center", anchor="top")
    add_text(slide, pl_x0 - 0.20, pl_y0 - 0.08, 0.20, 0.16, "1",
             size=7, align="center", anchor="middle")
    add_text(slide, pl_x1 + 0.02, pl_y1 - 0.08, 0.20, 0.16, "VS",
             size=8, italic=True, bold=True, anchor="middle", font=SERIF)
    add_text(slide, pl_x0 - 0.22, pl_y0 + 0.08, 0.20, 0.16, "FE",
             size=8, italic=True, bold=True, anchor="middle", font=SERIF)

    # Region triangles
    tau = 0.7

    def to_px(vx, vy):
        """data (vx, vy) in [0,1]^2 → slide coords (x, y) with y flipped."""
        x = pl_x0 + vx * (pl_x1 - pl_x0)
        y = pl_y1 - vy * (pl_y1 - pl_y0)
        return (x, y)

    # VISION-BOUND (upper triangle: FE > VS / tau)
    p_origin = to_px(0, 0); p_topL = to_px(0, 1); p_diagU = to_px(tau, 1)
    add_freeform_triangle(slide, [p_origin, p_topL, p_diagU], VISION_REGION)

    # FUSION-BOUND (lower triangle: FE < tau * VS)
    p_botR = to_px(1, 0); p_diagL = to_px(1, tau)
    add_freeform_triangle(slide, [p_origin, p_botR, p_diagL], FUSION_REGION)

    # The two diagonal lines
    diag_up = add_line(slide, *p_origin, *p_diagU,
                       color=RED_LINE, width=1.3)
    _set_dash(diag_up)
    diag_lo = add_line(slide, *p_origin, *p_diagL,
                       color=BLUE_LINE, width=1.3)
    _set_dash(diag_lo)

    # Diagonal labels
    add_runs(slide, pl_x1 - 1.05, pl_y0 + 0.02, 1.05, 0.20,
             [{"t": "VS", "bold": True, "italic": True, "font": SERIF},
              {"t": " = τ · "},
              {"t": "FE", "bold": True, "italic": True, "font": SERIF}],
             size=7, align="right", color=RED_LINE, anchor="middle")
    add_runs(slide, pl_x1 - 1.05, pl_y1 - 0.45, 1.05, 0.20,
             [{"t": "FE", "bold": True, "italic": True, "font": SERIF},
              {"t": " = τ · "},
              {"t": "VS", "bold": True, "italic": True, "font": SERIF}],
             size=7, align="right", color=BLUE_LINE, anchor="middle")

    # Region labels (vertical center of each region)
    add_text(slide, pl_x0 + 0.05, pl_y0 + 0.35, 1.20, 0.18,
             "VISION-BOUND", size=7, bold=True, color=DARK, align="left",
             font=SERIF)
    add_text(slide, pl_x0 + 0.40, pl_y0 + 0.92, 1.50, 0.18,
             "BALANCED", size=7, bold=True, color=DARK, align="left",
             font=SERIF)
    add_text(slide, pl_x0 + 0.65, pl_y1 - 0.38, 1.50, 0.18,
             "FUSION-BOUND", size=7, bold=True, color=DARK, align="left",
             font=SERIF)

    # Scatter dots
    random.seed(13)
    # 24 blue dots in VISION-BOUND region (above upper diagonal)
    blue_pts = []
    while len(blue_pts) < 24:
        vx = random.uniform(0.05, 0.78)
        vy = random.uniform(0.18, 0.97)
        if vy > vx / tau + 0.02:  # strictly above upper diagonal
            blue_pts.append((vx, vy))
    for vx, vy in blue_pts:
        cx, cy = to_px(vx, vy)
        add_oval(slide, cx, cy, 0.04, 0.04,
                 fill=DOT_BLUE, border=DOT_BLUE, border_pt=0.5)

    # 6 green plus markers in BALANCED region
    plus_pts = []
    while len(plus_pts) < 6:
        vx = random.uniform(0.30, 0.80)
        vy = random.uniform(0.30, 0.80)
        if tau * vx < vy < vx / tau:
            plus_pts.append((vx, vy))
    for vx, vy in plus_pts:
        cx, cy = to_px(vx, vy)
        add_plus_marker(slide, cx, cy, size=0.045)

    # "with τ = 0.7" inside plot bottom-right
    add_text(slide, pl_x1 - 0.78, pl_y1 - 0.20, 0.78, 0.16,
             "with τ = 0.7", size=7, italic=True, align="right", font=SERIF)

    # Below-plot caption
    add_text(slide, PD_X, 4.28, PD_W, 0.20,
             "30 (model, task) cells — schematic",
             size=8, italic=True, align="center", font=SERIF)

    # Selective Causal Blindness bullet list
    sb_y = 4.55
    add_rect(slide, PD_X + 0.15, sb_y, PD_W - 0.30, 1.32, WHITE, DARK,
             border_pt=1.0, corner=0.06)
    add_text(slide, PD_X + 0.15, sb_y + 0.04, PD_W - 0.30, 0.24,
             "Selective Causal Blindness", size=9, bold=True, font=SERIF)
    bullets = [
        ("24 causal cells → vision-bound", DOT_BLUE),
        ("6 perception cells → balanced", PLUS_GREEN),
        ("0 cells → fusion-bound", OUTCOME_ORANGE_BORDER),
        ("⇒ vision encodes pixels, not causality", DARK),
    ]
    for i, (text, color) in enumerate(bullets):
        add_text(slide, PD_X + 0.22, sb_y + 0.28 + i * 0.22, PD_W - 0.40, 0.22,
                 ("• " if i < 3 else "") + text,
                 size=8, italic=(i == 3), bold=(i == 3), color=color,
                 align="left", font=SERIF)

    # ============================================================
    # Inter-panel arrows
    # ============================================================
    ay = 3.50
    a1 = add_arrow(slide, PA_X + PA_W + 0.01, ay, PB_X - 0.01, ay,
                   color=DARK, width=1.5)
    add_text(slide, PA_X + PA_W - 0.20, ay - 0.30, 0.60, 0.18,
             "feed", size=7, italic=True, font=SERIF)
    add_text(slide, PA_X + PA_W - 0.30, ay - 0.16, 0.80, 0.16,
             "(image, question)", size=6, italic=True, font=SERIF)

    a2 = add_arrow(slide, PB_X + PB_W + 0.01, ay, PC_X - 0.01, ay,
                   color=DARK, width=1.5)
    add_runs(slide, PB_X + PB_W - 0.25, ay - 0.24, 0.70, 0.18,
             [{"t": "extract ", "italic": True},
              {"t": "h", "italic": True, "font": SERIF},
              {"t": "l", "sub": True, "italic": True, "size": 6}],
             size=7, align="center", anchor="middle", font=SERIF)

    a3 = add_arrow(slide, PC_X + PC_W + 0.01, ay, PD_X - 0.01, ay,
                   color=DARK, width=1.5)
    add_text(slide, PC_X + PC_W - 0.30, ay - 0.30, 0.80, 0.18,
             "compute", size=7, italic=True, font=SERIF)
    add_text(slide, PC_X + PC_W - 0.30, ay - 0.16, 0.80, 0.16,
             "(VS, FE)", size=6, italic=True, font=SERIF)

    # ============================================================
    # Bottom caption
    # ============================================================
    add_runs(slide, 0.40, PY + PH + 0.18, 12.55, 0.66,
             [{"t": "CIP", "bold": True, "italic": True, "font": SERIF},
              {"t": " combines a per-layer linear probe (Steps 1–2) with a "
                    "closed-form Haar baseline (Step 3) to localize the "
                    "causal-information bottleneck across the VLM's vision "
                    "encoder, projector, and LLM decoder.",
               "italic": True, "font": SERIF}],
             size=10, align="center", anchor="top")

    out = Path(__file__).parent / "figure.pptx"
    prs.save(str(out))
    print(f"saved: {out}")
    return out


if __name__ == "__main__":
    build()
