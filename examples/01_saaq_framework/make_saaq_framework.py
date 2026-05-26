"""
Recreate the "SAAQ Framework" figure as an editable .pptx using python-pptx.

Layout (16:9 slide, 13.333" x 7.5"):
- Top title bar
- Three colored panels: (a) pink — Input CPDAG/PAG, (b) blue — Mark Selection + SPRT,
  (c) green — Propagation + Output
- Inter-panel arrows: "feed", "decided mark"
- Bottom italic caption

Run:
    python make_saaq_framework_pptx.py
Output:
    saaq_framework.pptx  (same directory)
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


# ---------------------------------------------------------------------------
# Palette (approximate match to the source figure)
# ---------------------------------------------------------------------------
PINK_FILL = RGBColor(0xFC, 0xE3, 0xDA)
PINK_BORDER = RGBColor(0xE4, 0xA6, 0x96)
BLUE_FILL = RGBColor(0xDA, 0xE4, 0xEE)
BLUE_BORDER = RGBColor(0x88, 0xA4, 0xBE)
GREEN_FILL = RGBColor(0xDA, 0xE8, 0xD4)
GREEN_BORDER = RGBColor(0x95, 0xB8, 0x90)
YELLOW_FILL = RGBColor(0xFF, 0xF2, 0xCB)
YELLOW_BORDER = RGBColor(0xD9, 0xBC, 0x68)

ORANGE = RGBColor(0xE2, 0x67, 0x29)
GREEN_LINE = RGBColor(0x2E, 0x7F, 0x3B)
GRAY_LINE = RGBColor(0xA8, 0xA8, 0xA8)
DARK = RGBColor(0x1F, 0x1F, 0x1F)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
BLACK = RGBColor(0x00, 0x00, 0x00)

SERIF = "Cambria"
SANS = "Calibri"


# ---------------------------------------------------------------------------
# XML helpers (arrows, dashes, baseline)
# ---------------------------------------------------------------------------
def _ln(line_shape):
    spPr = line_shape._element.spPr
    ln = spPr.find(qn("a:ln"))
    if ln is None:
        ln = etree.SubElement(spPr, qn("a:ln"))
    return ln


def _set_dash(line_shape, val: str = "dash"):
    ln = _ln(line_shape)
    for d in ln.findall(qn("a:prstDash")):
        ln.remove(d)
    el = etree.SubElement(ln, qn("a:prstDash"))
    el.set("val", val)


def _set_arrow(line_shape, *, head: bool = False, tail: bool = False,
               kind: str = "triangle", w: str = "med", length: str = "med"):
    ln = _ln(line_shape)
    if head:
        for e in ln.findall(qn("a:headEnd")):
            ln.remove(e)
        e = etree.SubElement(ln, qn("a:headEnd"))
        e.set("type", kind); e.set("w", w); e.set("len", length)
    if tail:
        for e in ln.findall(qn("a:tailEnd")):
            ln.remove(e)
        e = etree.SubElement(ln, qn("a:tailEnd"))
        e.set("type", kind); e.set("w", w); e.set("len", length)


def _set_baseline(run, value_pct: int):
    rPr = run._r.get_or_add_rPr()
    rPr.set("baseline", str(value_pct))


# ---------------------------------------------------------------------------
# Text + shape helpers
# ---------------------------------------------------------------------------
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
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.italic = italic
        run.font.color.rgb = color
        run.font.name = font
    return tb


def add_runs(slide, x, y, w, h, runs, *, size=11, align="center", color=DARK,
             anchor="middle", font=SANS):
    """runs: iterable of dicts with keys
       {'t': text, 'bold', 'italic', 'size', 'sub', 'sup', 'color', 'font'}"""
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = 0
    tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE,
                          "bottom": MSO_ANCHOR.BOTTOM}[anchor]
    p = tf.paragraphs[0]
    p.alignment = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER,
                   "right": PP_ALIGN.RIGHT}[align]
    for r in runs:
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


def add_node(slide, cx, cy, r, base: str, sub: str = "", *, size=11):
    s = slide.shapes.add_shape(MSO_SHAPE.OVAL,
                               Inches(cx - r), Inches(cy - r),
                               Inches(r * 2), Inches(r * 2))
    s.fill.solid(); s.fill.fore_color.rgb = WHITE
    s.line.color.rgb = BLACK; s.line.width = Pt(1.1)
    s.shadow.inherit = False

    tf = s.text_frame
    tf.margin_left = tf.margin_right = 0
    tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r1 = p.add_run(); r1.text = base
    r1.font.italic = True; r1.font.size = Pt(size); r1.font.color.rgb = BLACK
    r1.font.name = SERIF
    if sub:
        r2 = p.add_run(); r2.text = sub
        r2.font.italic = False; r2.font.size = Pt(size); r2.font.color.rgb = BLACK
        r2.font.name = SERIF
        _set_baseline(r2, -25000)
    return s


def add_line(slide, x1, y1, x2, y2, *, color=BLACK, width=1.2):
    line = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,
                                      Inches(x1), Inches(y1),
                                      Inches(x2), Inches(y2))
    line.line.color.rgb = color
    line.line.width = Pt(width)
    return line


def _endpoints(c1, c2, r1, r2):
    x1, y1 = c1; x2, y2 = c2
    dx = x2 - x1; dy = y2 - y1
    d = math.hypot(dx, dy)
    if d == 0:
        return c1, c2
    ux = dx / d; uy = dy / d
    return (x1 + ux * r1, y1 + uy * r1), (x2 - ux * r2, y2 - uy * r2)


def add_edge(slide, n1, n2, r=0.17, *, color=BLACK, width=1.2, dashed=False,
             head=False, tail=False, shrink=0.0):
    p1, p2 = _endpoints(n1, n2, r + shrink, r + shrink)
    line = add_line(slide, *p1, *p2, color=color, width=width)
    if dashed:
        _set_dash(line)
    if head or tail:
        _set_arrow(line, head=head, tail=tail)
    return line


def add_circle_mark(slide, cx, cy, r=0.055):
    s = slide.shapes.add_shape(MSO_SHAPE.OVAL,
                               Inches(cx - r), Inches(cy - r),
                               Inches(r * 2), Inches(r * 2))
    s.fill.solid(); s.fill.fore_color.rgb = WHITE
    s.line.color.rgb = BLACK; s.line.width = Pt(1.1)
    s.shadow.inherit = False
    return s


def add_circle_edge(slide, n1, n2, r=0.17, *, color=BLACK, width=1.4, cm_r=0.055):
    dx = n2[0] - n1[0]; dy = n2[1] - n1[1]
    d = math.hypot(dx, dy)
    ux = dx / d; uy = dy / d
    c1 = (n1[0] + ux * (r + cm_r), n1[1] + uy * (r + cm_r))
    c2 = (n2[0] - ux * (r + cm_r), n2[1] - uy * (r + cm_r))
    lp1 = (c1[0] + ux * cm_r, c1[1] + uy * cm_r)
    lp2 = (c2[0] - ux * cm_r, c2[1] - uy * cm_r)
    add_line(slide, *lp1, *lp2, color=color, width=width)
    add_circle_mark(slide, *c1, r=cm_r)
    add_circle_mark(slide, *c2, r=cm_r)


# ---------------------------------------------------------------------------
# Build the slide
# ---------------------------------------------------------------------------
def build():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # Title --------------------------------------------------------------
    add_text(slide, 0.20, 0.06, 12.95, 0.55,
             "SAAQ Framework: A Unified Pipeline for CPDAG and PAG Orientation",
             size=22, bold=True, align="center", anchor="middle", font=SERIF)

    # Panel geometry -----------------------------------------------------
    PANEL_Y, PANEL_H = 0.72, 5.55
    PA_X, PA_W = 0.20, 3.95
    PB_X, PB_W = 4.45, 4.45
    PC_X, PC_W = 9.20, 3.95

    add_panel(slide, PA_X, PANEL_Y, PA_W, PANEL_H, PINK_FILL, PINK_BORDER)
    add_panel(slide, PB_X, PANEL_Y, PB_W, PANEL_H, BLUE_FILL, BLUE_BORDER)
    add_panel(slide, PC_X, PANEL_Y, PC_W, PANEL_H, GREEN_FILL, GREEN_BORDER)

    add_text(slide, PA_X, PANEL_Y + 0.05, PA_W, 0.35,
             "(a) Input: CPDAG or PAG", size=15, bold=True, font=SERIF)
    add_text(slide, PB_X, PANEL_Y + 0.05, PB_W, 0.35,
             "(b) Mark Selection + SPRT (online loop)", size=15, bold=True, font=SERIF)
    add_text(slide, PC_X, PANEL_Y + 0.05, PC_W, 0.35,
             "(c) Propagation + Output", size=15, bold=True, font=SERIF)

    R = 0.17
    NODES = {"X1": ("X", "1"), "X2": ("X", "2"), "X3": ("X", "3"),
             "X4": ("X", "4"), "X5": ("X", "5")}

    def place_xset(coords, node_size=11):
        for k, (cx, cy) in coords.items():
            b, s = NODES[k]
            add_node(slide, cx, cy, R, b, s, size=node_size)

    # ============================================================
    # Panel A: CPDAG (top) + PAG (bottom)
    # ============================================================
    cx_a = PA_X + PA_W / 2
    add_text(slide, PA_X, 1.08, PA_W, 0.28, "CPDAG (no latent confounders)",
             size=12, bold=True, font=SERIF)

    cpdag = {
        "X1": (cx_a - 0.55, 1.62),
        "X2": (cx_a + 0.55, 1.62),
        "X3": (cx_a,        2.16),
        "X4": (cx_a,        2.74),
        "X5": (cx_a + 0.78, 2.74),
    }
    place_xset(cpdag)
    add_edge(slide, cpdag["X1"], cpdag["X3"], r=R, tail=True, width=1.5)
    add_edge(slide, cpdag["X2"], cpdag["X3"], r=R, tail=True, width=1.5)
    add_edge(slide, cpdag["X3"], cpdag["X4"], r=R, color=GRAY_LINE, width=4.2)
    add_edge(slide, cpdag["X4"], cpdag["X5"], r=R, color=GRAY_LINE, width=4.2)

    add_text(slide, PA_X, 3.12, PA_W, 0.28, "PAG (with latent confounders)",
             size=12, bold=True, font=SERIF)
    pag = {
        "X1": (cx_a - 0.55, 3.66),
        "X2": (cx_a + 0.55, 3.66),
        "X3": (cx_a,        4.20),
        "X4": (cx_a,        4.78),
        "X5": (cx_a + 0.78, 4.78),
    }
    place_xset(pag)
    add_edge(slide, pag["X1"], pag["X3"], r=R, head=True, tail=True, width=1.5)
    add_edge(slide, pag["X2"], pag["X3"], r=R, head=True, tail=True, width=1.5)
    add_circle_edge(slide, pag["X3"], pag["X4"], r=R, color=DARK, width=1.4)
    add_circle_edge(slide, pag["X4"], pag["X5"], r=R, color=DARK, width=1.4)

    add_text(slide, PA_X + 0.10, PANEL_Y + PANEL_H - 0.95, PA_W - 0.20, 0.85,
             "CPDAG: directed and undirected edges. "
             "PAG: directed, bidirected (↔, single shaft with arrowheads at both "
             "ends) and circle-mark (○) edges.",
             size=8, italic=True, align="left", anchor="top")

    # ============================================================
    # Panel B: Yellow Phase-1 + score formula + center graph + SPRT plot
    # ============================================================
    # Yellow Phase-1 box
    yb_x, yb_y, yb_w, yb_h = PB_X + 0.30, 1.08, PB_W - 0.60, 0.88
    add_panel(slide, yb_x, yb_y, yb_w, yb_h, YELLOW_FILL, YELLOW_BORDER,
              border_pt=1.4, corner=0.10)
    add_text(slide, yb_x, yb_y + 0.04, yb_w, 0.30,
             "Phase 1: Calibrate", size=13, bold=True, font=SERIF)
    add_runs(slide, yb_x + 0.10, yb_y + 0.36, yb_w - 0.20, 0.50,
             [
                 {"t": "Query each edge "},
                 {"t": "q", "italic": True},
                 {"t": "cal", "sub": True, "size": 8},
                 {"t": " times → estimate per-edge "},
                 {"t": "ε", "italic": True},
                 {"t": "e", "sub": True, "italic": True, "size": 8},
                 {"t": " per mark, skip if "},
                 {"t": "a", "italic": True},
                 {"t": "e", "sub": True, "italic": True, "size": 8},
                 {"t": " ≤ 0.5"},
             ],
             size=10, align="center", anchor="top")

    # Formula
    add_runs(slide, PB_X + 0.20, 2.05, PB_W - 0.40, 0.32,
             [
                 {"t": "score", "italic": True},
                 {"t": "("},
                 {"t": "c", "italic": True},
                 {"t": ") = "},
                 {"t": "a", "italic": True},
                 {"t": "c", "sub": True, "italic": True, "size": 9},
                 {"t": " × (1 + min-reach("},
                 {"t": "c", "italic": True},
                 {"t": "))"},
             ],
             size=12, align="center", anchor="middle", font=SERIF)

    # Center graph
    cx_b = PB_X + PB_W / 2
    gb = {
        "X1": (cx_b - 0.55, 2.65),
        "X2": (cx_b + 0.55, 2.65),
        "X3": (cx_b,        3.19),
        "X4": (cx_b,        3.77),
        "X5": (cx_b + 0.78, 3.77),
    }
    place_xset(gb)
    add_edge(slide, gb["X1"], gb["X3"], r=R, tail=True, width=1.5)
    add_edge(slide, gb["X2"], gb["X3"], r=R, tail=True, width=1.5)
    add_edge(slide, gb["X3"], gb["X4"], r=R, tail=True, color=ORANGE, width=3.0)
    add_edge(slide, gb["X4"], gb["X5"], r=R, color=GRAY_LINE, width=4.2)

    add_text(slide, gb["X4"][0] + 0.20, (gb["X3"][1] + gb["X4"][1]) / 2 - 0.10,
             1.20, 0.22,
             "argmax score", size=9, italic=True, color=ORANGE, align="left",
             font=SERIF)

    # SPRT subplot --------------------------------------------------------
    sp_x = PB_X + 0.30; sp_y = 4.45
    sp_w = PB_W - 0.60; sp_h = 1.35
    ax_x0 = sp_x + 0.34; ax_x1 = sp_x + sp_w - 0.18
    ax_y0 = sp_y + 0.08; ax_y1 = sp_y + sp_h - 0.20

    # x-axis & y-axis
    add_line(slide, ax_x0, ax_y1, ax_x1, ax_y1, color=DARK, width=1.0)
    add_line(slide, ax_x0, ax_y0, ax_x0, ax_y1, color=DARK, width=1.0)

    yu = ax_y0 + 0.12          # upper threshold (smaller y = higher on slide)
    yl = ax_y1 - 0.12          # lower threshold
    mid = (yu + yl) / 2

    upper = add_line(slide, ax_x0, yu, ax_x1, yu, color=DARK, width=0.9)
    _set_dash(upper)
    lower = add_line(slide, ax_x0, yl, ax_x1, yl, color=DARK, width=0.9)
    _set_dash(lower)

    # Threshold labels (right side, inside plot)
    add_runs(slide, ax_x1 - 1.55, yu - 0.20, 1.50, 0.18,
             [
                 {"t": "+log(1/"}, {"t": "δ", "italic": True}, {"t": ") accept "},
                 {"t": "H", "italic": True},
                 {"t": "1", "sub": True, "size": 7},
             ],
             size=8, align="right", anchor="middle")
    add_runs(slide, ax_x1 - 1.55, yl + 0.02, 1.50, 0.18,
             [
                 {"t": "−log(1/"}, {"t": "δ", "italic": True}, {"t": ") accept "},
                 {"t": "H", "italic": True},
                 {"t": "0", "sub": True, "size": 7},
             ],
             size=8, align="right", anchor="middle")

    # Random walk (drifting upward = decreasing y), crosses upper threshold
    random.seed(11)
    n = 12
    x_step = (ax_x1 - ax_x0 - 0.10) / n
    pts = [(ax_x0 + 0.05, mid + 0.05)]
    for i in range(1, n + 1):
        prev_y = pts[-1][1]
        drift = -0.045
        noise = (random.random() - 0.50) * 0.10
        y = prev_y + drift + noise
        y = max(y, yu - 0.04)  # just past upper threshold
        pts.append((ax_x0 + 0.05 + i * x_step, y))
    for (x1, y1), (x2, y2) in zip(pts[:-1], pts[1:]):
        add_line(slide, x1, y1, x2, y2, color=DARK, width=1.3)

    # green check mark near crossing
    last_x, last_y = pts[-1]
    add_text(slide, last_x - 0.06, yu - 0.30, 0.32, 0.26,
             "✓", size=16, bold=True, color=GREEN_LINE, align="center")

    # axis labels
    add_text(slide, ax_x0 - 0.18, ax_y0 - 0.20, 0.36, 0.18,
             "Λ", size=10, italic=True, bold=True, align="center", font=SERIF)
    add_text(slide, (ax_x0 + ax_x1) / 2 - 0.30, ax_y1 + 0.02, 0.60, 0.18,
             "queries k", size=8, italic=True, align="center", font=SERIF)

    add_text(slide, PB_X + 0.20, PANEL_Y + PANEL_H - 0.45, PB_W - 0.40, 0.30,
             "Min-reach selection (works for CPDAG and PAG).",
             size=9, italic=True, align="center", anchor="middle")

    # ============================================================
    # Panel C: Propagation graph + DAG/MAG outputs
    # ============================================================
    # Two header chips
    hbw = (PC_W - 0.50) / 2 - 0.06
    add_panel(slide, PC_X + 0.20, 1.05, hbw, 0.46, WHITE, GREEN_BORDER,
              border_pt=1.3, corner=0.18)
    add_panel(slide, PC_X + 0.30 + hbw, 1.05, hbw, 0.46, WHITE, GREEN_BORDER,
              border_pt=1.3, corner=0.18)
    add_text(slide, PC_X + 0.20, 1.08, hbw, 0.40,
             "Meek R1–R4\n(for CPDAG)", size=9, bold=True, align="center",
             anchor="middle", font=SERIF)
    add_text(slide, PC_X + 0.30 + hbw, 1.08, hbw, 0.40,
             "Zhang R1–R10\n(for PAG)", size=9, bold=True, align="center",
             anchor="middle", font=SERIF)

    # Propagation graph (Meek R1 cascade)
    cx_c = PC_X + PC_W / 2 - 0.15
    gc = {
        "X1": (cx_c - 0.55, 1.85),
        "X2": (cx_c + 0.55, 1.85),
        "X3": (cx_c,        2.39),
        "X4": (cx_c,        2.97),
        "X5": (cx_c + 0.78, 2.97),
    }
    place_xset(gc)
    add_edge(slide, gc["X1"], gc["X3"], r=R, tail=True, width=1.5)
    add_edge(slide, gc["X2"], gc["X3"], r=R, tail=True, width=1.5)
    add_edge(slide, gc["X3"], gc["X4"], r=R, tail=True, color=ORANGE, width=3.0)
    add_edge(slide, gc["X4"], gc["X5"], r=R, tail=True, color=GREEN_LINE,
             width=2.4, dashed=True)
    add_text(slide, gc["X5"][0] + 0.05, gc["X3"][1] + 0.15, 1.05, 0.50,
             "Meek R1\ncascade", size=8, italic=True, align="left",
             anchor="top", font=SERIF)

    add_text(slide, PC_X + 0.20, 3.45, PC_W - 0.40, 0.22,
             "if uncertain marks remain, return to (b)",
             size=9, italic=True, align="center")

    # DAG (from CPDAG)
    sub_y_label = 3.85
    sub_y_top = 4.30
    sub_R = 0.14
    dag_cx = PC_X + 0.05 + (PC_W - 0.20) / 4
    dag = {
        "X1": (dag_cx - 0.42, sub_y_top),
        "X2": (dag_cx + 0.42, sub_y_top),
        "X3": (dag_cx,        sub_y_top + 0.50),
        "X4": (dag_cx,        sub_y_top + 1.00),
        "X5": (dag_cx + 0.65, sub_y_top + 1.00),
    }
    for k, (cx, cy) in dag.items():
        b, s = NODES[k]
        add_node(slide, cx, cy, sub_R, b, s, size=9)
    add_edge(slide, dag["X1"], dag["X3"], r=sub_R, tail=True, width=1.2)
    add_edge(slide, dag["X2"], dag["X3"], r=sub_R, tail=True, width=1.2)
    add_edge(slide, dag["X3"], dag["X4"], r=sub_R, tail=True, width=1.2)
    add_edge(slide, dag["X4"], dag["X5"], r=sub_R, tail=True, width=1.2)
    add_text(slide, PC_X, sub_y_label, (PC_W - 0.20) / 2 + 0.20, 0.26,
             "DAG (from CPDAG)", size=10, bold=True, align="center", font=SERIF)

    mag_cx = PC_X + 0.05 + 3 * (PC_W - 0.20) / 4
    mag = {
        "X1": (mag_cx - 0.42, sub_y_top),
        "X2": (mag_cx + 0.42, sub_y_top),
        "X3": (mag_cx,        sub_y_top + 0.50),
        "X4": (mag_cx,        sub_y_top + 1.00),
        "X5": (mag_cx + 0.65, sub_y_top + 1.00),
    }
    for k, (cx, cy) in mag.items():
        b, s = NODES[k]
        add_node(slide, cx, cy, sub_R, b, s, size=9)
    add_edge(slide, mag["X1"], mag["X3"], r=sub_R, head=True, tail=True, width=1.2)
    add_edge(slide, mag["X2"], mag["X3"], r=sub_R, head=True, tail=True, width=1.2)
    add_edge(slide, mag["X3"], mag["X4"], r=sub_R, tail=True, width=1.2)
    add_edge(slide, mag["X4"], mag["X5"], r=sub_R, tail=True, width=1.2)
    add_text(slide, PC_X + (PC_W - 0.20) / 2, sub_y_label,
             (PC_W - 0.20) / 2 + 0.20, 0.26,
             "MAG (from PAG)", size=10, bold=True, align="center", font=SERIF)

    add_text(slide, PC_X + 0.10, PANEL_Y + PANEL_H - 0.65, PC_W - 0.20, 0.55,
             "Output is fully oriented: DAG (CPDAG case) or\n"
             "MAG (PAG case, bidirected edges preserved).",
             size=8, italic=True, align="center", anchor="middle")

    # ============================================================
    # Inter-panel arrows: "feed" (A→B), "decided mark" (B→C)
    # ============================================================
    arrow_y = 3.95

    a1 = add_line(slide, PA_X + PA_W + 0.02, arrow_y, PB_X - 0.02, arrow_y,
                  color=DARK, width=1.5)
    _set_arrow(a1, tail=True)
    add_text(slide, PA_X + PA_W - 0.20, arrow_y - 0.24, 0.70, 0.18,
             "feed", size=8, italic=True, align="center", font=SERIF)

    a2 = add_line(slide, PB_X + PB_W + 0.02, arrow_y, PC_X - 0.02, arrow_y,
                  color=DARK, width=1.5)
    _set_arrow(a2, tail=True)
    add_text(slide, PB_X + PB_W - 0.40, arrow_y - 0.24, 1.10, 0.18,
             "decided mark", size=8, italic=True, align="center", font=SERIF)

    # ============================================================
    # Bottom caption
    # ============================================================
    add_runs(slide, 0.30, PANEL_Y + PANEL_H + 0.16, 12.75, 0.70,
             [
                 {"t": "SAAQ", "bold": True, "italic": True, "font": SERIF},
                 {"t": " is a single calibrated algorithm: it always runs Phase-1 "
                       "calibration, then iteratively selects high-score marks "
                       "(min-reach × calibration) and resolves them via SPRT. BSC "
                       "noise is the degenerate case where calibration estimates a "
                       "single global ", "italic": True, "font": SERIF},
                 {"t": "ε", "italic": True, "font": SERIF},
                 {"t": ". Outputs: oriented DAG (CPDAG case) or MAG (PAG case).",
                  "italic": True, "font": SERIF},
             ],
             size=10, align="center", anchor="top")

    out = Path(__file__).parent / "saaq_framework.pptx"
    prs.save(str(out))
    print(f"saved: {out}")
    return out


if __name__ == "__main__":
    build()
