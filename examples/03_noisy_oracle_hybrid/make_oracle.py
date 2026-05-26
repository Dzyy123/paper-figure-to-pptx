"""
Demo: replicate the "Noisy Oracle Models for Causal Orientation" figure
using the cartoon robot PNGs extracted by extract_robot.py.

Demonstrates that the figure-to-pptx workflow can hybrid-mix:
  - native pptx vector shapes (panels, nodes, edges, text, math)
  - bitmap cutouts embedded via add_picture (the Oracle robot)

The result is still editable in WPS / PowerPoint / Keynote.
"""

from __future__ import annotations

import math
import sys
from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

# ---- palette ----
GREEN_FILL = RGBColor(0xDC, 0xEF, 0xE5)
GREEN_BORDER = RGBColor(0x6F, 0xA8, 0x8E)
ORANGE_FILL = RGBColor(0xFD, 0xE3, 0xCC)
ORANGE_BORDER = RGBColor(0xE1, 0x9F, 0x6F)
EASY = RGBColor(0x4C, 0xA3, 0x5C)   # green
MED = RGBColor(0xE2, 0xA8, 0x36)    # yellow-orange
HARD = RGBColor(0xD5, 0x4D, 0x3C)   # red
DARK = RGBColor(0x1F, 0x1F, 0x1F)
GRAY = RGBColor(0xA0, 0xA0, 0xA0)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
BLACK = RGBColor(0x00, 0x00, 0x00)
CORRECT = RGBColor(0x2E, 0x7F, 0x3B)
WRONG = RGBColor(0xC0, 0x39, 0x2B)
SERIF = "Cambria"
SANS = "Calibri"


# ---- OOXML helpers (same as saaq / cip skill) ----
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


def _set_arrow(line_shape, *, head=False, tail=False, kind="triangle"):
    ln = _ln(line_shape)
    for ok, tag in ((head, "a:headEnd"), (tail, "a:tailEnd")):
        if not ok:
            continue
        for e in ln.findall(qn(tag)):
            ln.remove(e)
        e = etree.SubElement(ln, qn(tag))
        e.set("type", kind); e.set("w", "med"); e.set("len", "med")


def _set_baseline(run, value_pct):
    rPr = run._r.get_or_add_rPr()
    rPr.set("baseline", str(value_pct))


def add_text(slide, x, y, w, h, text, *, size=11, bold=False, italic=False,
             align="center", color=DARK, anchor="middle", font=SANS):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = 0
    tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE,
                          "bottom": MSO_ANCHOR.BOTTOM}[anchor]
    for i, line in enumerate(text.split("\n")):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER,
                       "right": PP_ALIGN.RIGHT}[align]
        run = p.add_run()
        run.text = line
        run.font.size = Pt(size); run.font.bold = bold; run.font.italic = italic
        run.font.color.rgb = color; run.font.name = font
    return tb


def add_runs(slide, x, y, w, h, runs, *, size=11, align="center",
             color=DARK, anchor="middle", font=SANS):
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


def add_panel(slide, x, y, w, h, fill, border, *, border_pt=2.0, dashed=True):
    s = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                               Inches(x), Inches(y), Inches(w), Inches(h))
    s.adjustments[0] = 0.05
    s.fill.solid(); s.fill.fore_color.rgb = fill
    s.line.color.rgb = border; s.line.width = Pt(border_pt)
    if dashed:
        _set_dash(s, "dash")
    s.shadow.inherit = False
    return s


def add_rect(slide, x, y, w, h, fill, border, *, border_pt=1.1, corner=0.10):
    s = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                               Inches(x), Inches(y), Inches(w), Inches(h))
    s.adjustments[0] = corner
    s.fill.solid(); s.fill.fore_color.rgb = fill
    s.line.color.rgb = border; s.line.width = Pt(border_pt)
    s.shadow.inherit = False
    return s


def add_line(slide, x1, y1, x2, y2, *, color=BLACK, width=1.2):
    line = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,
                                      Inches(x1), Inches(y1),
                                      Inches(x2), Inches(y2))
    line.line.color.rgb = color; line.line.width = Pt(width)
    return line


def add_arrow(slide, x1, y1, x2, y2, *, color=DARK, width=1.4, dashed=False):
    line = add_line(slide, x1, y1, x2, y2, color=color, width=width)
    if dashed:
        _set_dash(line)
    _set_arrow(line, tail=True)
    return line


def add_node(slide, cx, cy, r, *, fill=WHITE, border=DARK, border_pt=1.4):
    s = slide.shapes.add_shape(MSO_SHAPE.OVAL,
                               Inches(cx - r), Inches(cy - r),
                               Inches(r * 2), Inches(r * 2))
    s.fill.solid(); s.fill.fore_color.rgb = fill
    s.line.color.rgb = border; s.line.width = Pt(border_pt)
    s.shadow.inherit = False
    return s


def hexagon_vertices(cx, cy, R):
    """6 vertices of a flat-top hexagon (top/bottom edges horizontal),
    going clockwise from top-right."""
    pts = []
    for i in range(6):
        a = math.radians(60 * i - 90)
        pts.append((cx + R * math.cos(a), cy + R * math.sin(a)))
    return pts


def add_picture(slide, path, x, y, w):
    """Embed a bitmap image. Height auto-scaled from PNG aspect ratio."""
    return slide.shapes.add_picture(str(path), Inches(x), Inches(y),
                                    width=Inches(w))


def build():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # title
    add_text(slide, 0.20, 0.05, 12.95, 0.55,
             "Noisy Oracle Models for Causal Orientation",
             size=22, bold=True, font=SERIF)

    # panels
    PA_X, PA_W = 0.30, 6.30
    PB_X, PB_W = 6.85, 6.20
    PY, PH = 0.70, 5.55

    add_panel(slide, PA_X, PY, PA_W, PH, GREEN_FILL, GREEN_BORDER)
    add_panel(slide, PB_X, PY, PB_W, PH, ORANGE_FILL, ORANGE_BORDER)

    add_runs(slide, PA_X, PY + 0.10, PA_W, 0.35,
             [{"t": "(a) Uniform Noise: BSC", "size": 16, "font": SERIF},
              {"t": "(", "size": 16, "font": SERIF},
              {"t": "ε", "italic": True, "size": 16, "font": SERIF},
              {"t": ")", "size": 16, "font": SERIF}],
             size=16, align="center")
    add_runs(slide, PB_X, PY + 0.10, PB_W, 0.35,
             [{"t": "(b) Heterogeneous Noise: per-edge ", "size": 16, "font": SERIF},
              {"t": "ε", "italic": True, "size": 16, "font": SERIF},
              {"t": "e", "sub": True, "italic": True, "size": 11},
              {"t": " ", "size": 16, "font": SERIF}],
             size=16, align="center")

    here = Path(__file__).parent
    robot_a = here / "oracle_robot_a.png"
    robot_b = here / "oracle_robot_b.png"
    if not robot_a.exists() or not robot_b.exists():
        sys.exit("missing oracle_robot_*.png — run extract_robot.py first")

    # =================================================================
    # Panel A — uniform noise
    # =================================================================
    add_picture(slide, robot_a, PA_X + 0.20, PY + 0.65, 1.10)
    add_text(slide, PA_X + 0.20, PY + 1.80, 1.10, 0.24, "Oracle",
             size=11, bold=True, font=SERIF)

    # arrow + label "true direction  u→v"
    arr_y = PY + 1.10
    add_arrow(slide, PA_X + 1.45, arr_y, PA_X + 2.45, arr_y,
              color=DARK, width=1.6)
    add_text(slide, PA_X + 1.45, arr_y - 0.34, 1.05, 0.20,
             "true direction", size=10, italic=True, font=SERIF)
    add_runs(slide, PA_X + 1.55, arr_y + 0.05, 0.95, 0.22,
             [{"t": "u", "italic": True, "font": SERIF},
              {"t": " → "},
              {"t": "v", "italic": True, "font": SERIF}],
             size=11, align="center")

    # epsilon box (corrupting channel)
    add_rect(slide, PA_X + 2.55, arr_y - 0.30, 0.62, 0.62, WHITE, DARK,
             border_pt=1.3, corner=0.10)
    add_text(slide, PA_X + 2.55, arr_y - 0.30, 0.62, 0.62,
             "ε", size=22, italic=True, font=SERIF)

    # two outputs: 1-ε correct, ε wrong
    add_arrow(slide, PA_X + 3.18, arr_y - 0.10, PA_X + 3.65, arr_y - 0.30,
              color=DARK, width=1.4)
    add_runs(slide, PA_X + 3.70, arr_y - 0.45, 2.40, 0.26,
             [{"t": "1 − ", "font": SERIF},
              {"t": "ε", "italic": True, "font": SERIF},
              {"t": ": correct ", "font": SERIF},
              {"t": "✓", "color": CORRECT, "bold": True, "size": 13}],
             size=11, align="left")

    add_arrow(slide, PA_X + 3.18, arr_y + 0.20, PA_X + 3.65, arr_y + 0.42,
              color=DARK, width=1.4)
    add_runs(slide, PA_X + 3.70, arr_y + 0.32, 2.40, 0.26,
             [{"t": "ε", "italic": True, "font": SERIF},
              {"t": ": wrong ", "font": SERIF},
              {"t": "✗", "color": WRONG, "bold": True, "size": 13}],
             size=11, align="left")

    # hexagon graph
    hex_cx_a = PA_X + PA_W / 2
    hex_cy_a = PY + 3.50
    R = 0.95
    nodes_a = hexagon_vertices(hex_cx_a, hex_cy_a, R)
    for cx, cy in nodes_a:
        add_node(slide, cx, cy, 0.13, fill=WHITE, border=DARK)
    edges_a = [(0, 1), (1, 2), (2, 3), (3, 4), (4, 5), (5, 0)]
    for i, j in edges_a:
        x1, y1 = nodes_a[i]; x2, y2 = nodes_a[j]
        add_line(slide, x1, y1, x2, y2, color=GRAY, width=2.4)
    # ε = 0.2 labels outside each edge
    eps_labels_offsets = [
        (0, -0.30),    # top edge — above
        (0.32, -0.10), # top-right
        (0.32, 0.10),  # bottom-right
        (0, 0.28),     # bottom — below
        (-0.32, 0.10), # bottom-left
        (-0.32, -0.10),# top-left
    ]
    for (i, j), (dx, dy) in zip(edges_a, eps_labels_offsets):
        mx = (nodes_a[i][0] + nodes_a[j][0]) / 2 + dx
        my = (nodes_a[i][1] + nodes_a[j][1]) / 2 + dy
        add_runs(slide, mx - 0.30, my - 0.10, 0.60, 0.20,
                 [{"t": "ε", "italic": True, "font": SERIF},
                  {"t": " = 0.2", "font": SERIF}],
                 size=9, align="center", anchor="middle")

    # Panel A italic caption
    add_runs(slide, PA_X + 0.50, PY + PH - 0.72, PA_W - 1.00, 0.65,
             [{"t": "Same ", "italic": True, "font": SERIF},
              {"t": "ε", "italic": True, "font": SERIF},
              {"t": " for every edge —\nclassical noisy hypothesis testing",
               "italic": True, "font": SERIF}],
             size=11, align="center", anchor="middle", color=GRAY)

    # =================================================================
    # Panel B — heterogeneous noise
    # =================================================================
    add_picture(slide, robot_b, PB_X + 0.20, PY + 0.65, 1.10)
    add_text(slide, PB_X + 0.20, PY + 1.80, 1.10, 0.24, "Oracle",
             size=11, bold=True, font=SERIF)

    # dashed arrow + label
    add_arrow(slide, PB_X + 1.30, PY + 1.05, PB_X + 2.85, PY + 1.65,
              color=ORANGE_BORDER, width=1.6, dashed=True)
    add_runs(slide, PB_X + 1.45, PY + 0.62, 4.20, 0.22,
             [{"t": "queries each edge", "italic": True, "font": SERIF}],
             size=11, align="left")
    add_runs(slide, PB_X + 1.45, PY + 0.82, 4.20, 0.22,
             [{"t": "with its own ", "italic": True, "font": SERIF},
              {"t": "ε", "italic": True, "font": SERIF}],
             size=11, align="left")

    # hexagon with colored edges
    hex_cx_b = PB_X + PB_W / 2
    hex_cy_b = PY + 3.50
    nodes_b = hexagon_vertices(hex_cx_b, hex_cy_b, R)
    for cx, cy in nodes_b:
        add_node(slide, cx, cy, 0.13, fill=WHITE, border=DARK)
    # edge difficulty colour + per-edge ε
    #   edge index : 0=top, 1=top-right, 2=bot-right, 3=bottom, 4=bot-left, 5=top-left
    edge_styles = {
        5: (EASY,  "easy: ", "0.1"),
        1: (HARD,  "hard: ", "0.7"),
        2: (MED,   "medium: ", "0.4"),
    }
    for i, j in [(0, 1), (1, 2), (2, 3), (3, 4), (4, 5), (5, 0)]:
        x1, y1 = nodes_b[i]; x2, y2 = nodes_b[j]
        if i in edge_styles:
            color, _, _ = edge_styles[i]
            add_line(slide, x1, y1, x2, y2, color=color, width=4.0)
        else:
            add_line(slide, x1, y1, x2, y2, color=GRAY, width=2.4)

    # difficulty labels outside the coloured edges
    label_positions = {
        5: (-1.20, -0.10, "left"),   # top-left edge — to the left
        1: (0.10, -0.10, "left"),    # top-right edge — to the right
        2: (0.10, 0.10, "left"),     # bottom-right edge — to the right
    }
    for idx, (dx, dy, align) in label_positions.items():
        i, j = idx, (idx + 1) % 6
        mx = (nodes_b[i][0] + nodes_b[j][0]) / 2 + dx
        my = (nodes_b[i][1] + nodes_b[j][1]) / 2 + dy
        color, prefix, val = edge_styles[idx]
        add_runs(slide, mx, my - 0.10, 1.15, 0.22,
                 [{"t": prefix, "color": color, "bold": True, "font": SERIF},
                  {"t": "ε", "italic": True, "color": color, "font": SERIF},
                  {"t": "e", "sub": True, "italic": True, "size": 8,
                   "color": color},
                  {"t": f" = {val}", "color": color, "font": SERIF}],
                 size=10, align=align, anchor="middle")

    # Panel B italic caption
    add_runs(slide, PB_X + 0.30, PY + PH - 0.72, PB_W - 0.60, 0.65,
             [{"t": "Same oracle, different per-edge difficulty\n"
                   "— matches real LLM behavior",
               "italic": True, "font": SERIF}],
             size=11, align="center", anchor="middle", color=GRAY)

    # =================================================================
    # Bottom caption
    # =================================================================
    add_runs(slide, 0.30, PY + PH + 0.15, 12.75, 0.65,
             [{"t": "Both models share the same oracle interface ",
               "italic": True, "font": SERIF},
              {"t": "query", "italic": True, "bold": True, "font": SERIF},
              {"t": "(", "italic": True, "font": SERIF},
              {"t": "u", "italic": True, "font": SERIF},
              {"t": ", ", "italic": True, "font": SERIF},
              {"t": "v", "italic": True, "font": SERIF},
              {"t": ") returning a reported direction. In the heterogeneous "
                    "model, the same oracle has different per-edge accuracy "
                    "because some causal questions are intrinsically harder "
                    "than others.",
               "italic": True, "font": SERIF}],
             size=11, align="center", anchor="top")

    out = Path(__file__).parent / "noisy_oracle.pptx"
    prs.save(str(out))
    print(f"saved: {out}")
    return out


if __name__ == "__main__":
    build()
