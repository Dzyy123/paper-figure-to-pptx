---
name: figure-to-pptx
description: Recreate a paper / method / network-architecture figure as an editable PowerPoint (.pptx) — real PPT shapes/connectors/text-runs, not embedded raster. Supports hybrid mode where hard-to-vectorise cartoons / icons / illustrations are chroma-keyed into transparent PNGs and embedded via add_picture(), while all other elements stay vector. Use when the user gives a figure screenshot and asks to recreate / replicate / redraw / 复刻 it as an editable PPT (PowerPoint / WPS / Keynote), wants a vector-editable copy of a diagram, asks to "use python-pptx to redraw this", references a Codex / PowerShell COM PowerPoint workflow they want to replicate on macOS, or wants to extract (抠图) a cartoon/icon from a source figure for reuse. Workflow — visually decompose → plan coordinates → python-pptx helpers → QuickLook preview → 1–3 iterations → ship. With cartoons in the source, add a chroma-key step.
---

# Figure → Editable PowerPoint

A methodology and scaffolding for turning a figure screenshot into an
editable `.pptx`. The output contains real PPT primitives
(`MSO_SHAPE.OVAL`, `MSO_CONNECTOR.STRAIGHT`, text runs, …), so the user
keeps editing in WPS / PowerPoint / Keynote.

## Core insight

**There is no automatic extraction.** The agent reads the figure with its
own multimodal vision, decomposes it into "the minimal set of PPT
primitives that can express it", then draws each primitive with
`python-pptx`. This step relies on vision + experience, not on any
CV / OCR / SVG-tracing tool.

The workflow runs locally (each script run < 1 s, each QuickLook preview
< 1 s) and is firmly inside the **green zone** of local execution — no
need to ship it to a remote GPU/CPU.

## Overall workflow (5 mandatory + 1 optional step)

```
1. Visually decompose → list every primitive element
2. Plan coordinates  → slide size + (x, y, w, h) per panel/node
3. Write the script  → assemble from the helper library
4. Render            → qlmanage preview → read it back, compare to source
5. 1–3 micro-iterations → stop and ship
6. (Optional) Hybrid mode → chroma-key the cartoons → add_picture()
```

Each iteration is < 30 seconds. **Pixel-perfect is not the goal.** Stop
when the structure is right and the output is editable; the user will do
the last 5 % in PowerPoint anyway.

## Step 1 — Visually decompose

Read the source figure, work down this checklist, and write the inventory
as comments at the top of your script (or in your head, if you trust it):

- [ ] **Aspect ratio** → slide size (16:9 → `Inches(13.333, 7.5)`, 4:3 →
      `(10, 7.5)`)
- [ ] **Overall layout** → title bar, N panels, footer caption
- [ ] **For each panel**: background hex (eyeballed), border colour, corner
      radius, internal sub-regions
- [ ] **Repeated primitives**:
      - Node shapes (circle / box / rounded box / diamond)
      - Node label style (plain, italic, with subscripts, Greek letters)
      - Edge styles in use: directed, undirected, bidirected ↔, circle-
        marked ○-○, dashed, highlighted-colour
- [ ] **Special elements**: embedded mini-plots (axes + lines +
      thresholds), formulas, check marks, loop markers
- [ ] **Text hierarchy**: title (~22 pt) / panel header (~15 pt) /
      subtitle (~12 pt) / body (~10 pt) / caption (~8 pt italic)
- [ ] **Inter-panel connectors**: arrows + small italic labels above them

**Key habit:** finalise the inventory *before* writing code. The
temptation to "just start drawing and we'll see" leads to ten rewrites.

## Step 2 — Plan coordinates

Sketch the layout in comments at the top of the script:

```python
# Slide: 13.333" × 7.5"
# Title:     x=0.2,  y=0.06,  w=12.95, h=0.55
# Panel A:   x=0.20, y=0.72,  w=3.95,  h=5.55   (pink)
# Panel B:   x=4.45, y=0.72,  w=4.45,  h=5.55   (blue)
# Panel C:   x=9.20, y=0.72,  w=3.95,  h=5.55   (green)
# Caption:   x=0.30, y=6.43,  w=12.75, h=0.70   (italic)
#
# Inside Panel A:
#   "CPDAG"  subtitle  y=1.08
#   nodes:   X1/X2 y=1.62 (spread 1.1"),  X3 y=2.16,  X4 y=2.74, ...
```

Express node positions as `centre + offset` so global rescaling is easy:

```python
cx_a = PA_X + PA_W / 2
nodes = {
    "X1": (cx_a - 0.55, 1.62),
    "X2": (cx_a + 0.55, 1.62),
    "X3": (cx_a,        2.16),
}
```

## Step 3 — Scaffolding (start from a working example)

The canonical helper library lives in
[`examples/01_saaq_framework/make_saaq_framework.py`](examples/01_saaq_framework/make_saaq_framework.py).
For a new figure, **copy that script** and rewrite only the body of
`build()`. The helpers cover ~95 % of what you need.

### The 5 % python-pptx doesn't expose — small OOXML helpers

`python-pptx` doesn't directly expose arrowheads, dash patterns, or
subscript baseline shifts. Three tiny helpers handle them:

```python
from lxml import etree
from pptx.oxml.ns import qn

def _ln(line_shape):
    """Get-or-create the <a:ln> element of a connector."""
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
    """head = arrow at line start, tail = arrow at line end."""
    ln = _ln(line_shape)
    for tag in (["a:headEnd"] if head else []) + (["a:tailEnd"] if tail else []):
        for e in ln.findall(qn(tag)):
            ln.remove(e)
        e = etree.SubElement(ln, qn(tag))
        e.set("type", kind); e.set("w", "med"); e.set("len", "med")

def _set_baseline(run, value_pct):
    """value_pct = -25000 for subscript, 30000 for superscript."""
    rPr = run._r.get_or_add_rPr()
    rPr.set("baseline", str(value_pct))
```

### Gotchas

| Pitfall | Fix |
|---|---|
| `add_connector` has no arrow by default | Use `_set_arrow` above |
| Default lines have no `<a:ln>` element | `_ln()` uses `etree.SubElement` to create it safely |
| Arrowhead hidden inside node disk | Clip endpoints to `centre + radius * unit_vec` (see `_endpoints` below) |
| PAG circle-mark edges (○-○) have no built-in style | One connector + two small white ovals at the ends |
| Unicode subscripts (`X₁`, `X₂`) only exist for digits | Letter subscripts (`a_c`, `ε_e`) need multi-run + `baseline=-25000` |
| Multi-paragraph text frames default-align inconsistently | Set `alignment` per paragraph |
| `ROUNDED_RECTANGLE` corner is too aggressive | `shape.adjustments[0] = 0.05` (subtle) or `0.18` (rounded) |
| Default shape shadow is on | `shape.shadow.inherit = False` |

### The standard "node = circle + italic letter + subscript" recipe

```python
def add_node(slide, cx, cy, r, base: str, sub: str = "", *, size=11):
    s = slide.shapes.add_shape(MSO_SHAPE.OVAL,
                               Inches(cx - r), Inches(cy - r),
                               Inches(r * 2), Inches(r * 2))
    s.fill.solid(); s.fill.fore_color.rgb = WHITE
    s.line.color.rgb = BLACK; s.line.width = Pt(1.1)
    s.shadow.inherit = False

    p = s.text_frame.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r1 = p.add_run(); r1.text = base
    r1.font.italic = True; r1.font.size = Pt(size); r1.font.name = "Cambria"
    if sub:
        r2 = p.add_run(); r2.text = sub
        r2.font.size = Pt(size); r2.font.name = "Cambria"
        _set_baseline(r2, -25000)
    return s
```

### The standard "edge with arrow / dash / endpoint clipping" recipe

```python
import math

def _endpoints(c1, c2, r1, r2):
    """Connector from c1 to c2, with r1 / r2 trimmed off the ends so the
    arrowhead doesn't disappear inside a node disk."""
    x1, y1 = c1; x2, y2 = c2
    dx = x2 - x1; dy = y2 - y1
    d = math.hypot(dx, dy)
    if d == 0:
        return c1, c2
    ux, uy = dx / d, dy / d
    return (x1 + ux * r1, y1 + uy * r1), (x2 - ux * r2, y2 - uy * r2)

def add_edge(slide, n1, n2, r=0.17, *, color=BLACK, width=1.2,
             dashed=False, head=False, tail=False):
    p1, p2 = _endpoints(n1, n2, r, r)
    line = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,
                                      Inches(p1[0]), Inches(p1[1]),
                                      Inches(p2[0]), Inches(p2[1]))
    line.line.color.rgb = color
    line.line.width = Pt(width)
    if dashed: _set_dash(line)
    if head or tail: _set_arrow(line, head=head, tail=tail)
    return line
```

## Step 4 — Render + preview loop

```bash
python make_xxx.py

# macOS — QuickLook to PNG
qlmanage -t -s 1600 -o . xxx.pptx          # → xxx.pptx.png

# Linux — LibreOffice headless
soffice --headless --convert-to png xxx.pptx
```

Then **read the preview PNG back in** with the multimodal tool and compare
to the source:

- Text getting wrapped? → widen the textbox or shrink the font.
- Elements overlapping? → adjust coordinates.
- Colour off? → fix the hex (rarely needed; the first pass is usually
  close).
- Subscript missing? → the run didn't actually get `baseline` set; verify.

Each round is < 30 seconds. **Stop after 1–3 rounds.** The user will
polish the rest in PowerPoint.

## Step 5 — Ship

```
your-figure/
├── make_<name>.py        # script
├── <name>.pptx           # output (user opens in WPS / PowerPoint / Keynote)
└── preview.png           # QuickLook preview (optional, useful for README)
```

## Step 6 (optional) — Hybrid mode: chroma-key cartoons, embed via add_picture

When the source figure contains hand-drawn cartoons / icons / detailed
illustrations that are not worth vectorising:

1. **Crop the ROI** containing the illustration.
2. **Sample the background colour** from a corner of the ROI.
3. **Chroma-key**: pixels within `threshold` Euclidean RGB distance of
   that background become alpha-zero.
4. **Keep the largest connected component** (drops stray text /
   arrows / dashed borders that happened to survive the key).
5. **Tight-crop** to the surviving alpha-positive bounding box.
6. **`slide.shapes.add_picture(...)`** the resulting transparent PNG
   into the slide at the planned `(x, y, w)`.

### Pipeline (all local, < 1 s)

```python
from PIL import Image, ImageFilter
import numpy as np
from scipy import ndimage

arr = np.array(Image.open(SRC).convert("RGBA"))
crop = arr[y0:y1, x0:x1].copy()

bg_rgb = np.median(arr[by0:by1, bx0:bx1].reshape(-1, 4)[:, :3], axis=0)

dist = np.linalg.norm(crop[:, :, :3].astype(int) - bg_rgb, axis=2)
alpha = np.where(dist < 30, 0, 255).astype(np.uint8)

fg = ndimage.binary_dilation(alpha > 0, iterations=2)
labels, n = ndimage.label(fg)
sizes = ndimage.sum(alpha > 0, labels, range(1, n + 1))
keep = int(np.argmax(sizes)) + 1
alpha = np.where(labels == keep, alpha, 0).astype(np.uint8)

out = Image.fromarray(np.dstack([crop[:, :, :3], alpha]).astype(np.uint8))
ys, xs = np.where(alpha > 0)
out = out.crop((xs.min(), ys.min(), xs.max() + 1, ys.max() + 1))
out.save("cutout.png")

slide.shapes.add_picture("cutout.png", Inches(x), Inches(y), width=Inches(w))
```

### Knobs

| Parameter | Too low / too small | Too high / too large |
|---|---|---|
| `threshold` (RGB distance) | Halo of background colour | Object interior pixels keyed out |
| `feather_radius` (alpha blur) | Pixelated edge | Edge melts into background |
| `dilation_iters` (before labelling) | Antennae / thin arms split off the body | Stray fragments rejoin main blob |

Rule of thumb for pastel-background cartoons: `threshold=30,
feather=0.6, dilation=2` works on the first try.

### Capability boundaries of chroma-keying

| Source figure | Chroma-key works? | Fallback |
|---|---|---|
| Pastel background + cartoon | ✅ Perfect | — |
| White background + sketch | ✅ Perfect | — |
| Gradient / shadowed background | ⚠️ Colour bleed at edges | `pip install rembg` |
| Real photograph | ❌ Fails | `rembg` / SAM |
| Already an alpha-PNG | ✅ Skip extraction, just `add_picture` | — |

## Anti-patterns

- ❌ **Embedding the entire source PNG as a slide background.** That's
  what we're avoiding. Hybrid mode embeds *only the local cutout*, not
  the whole image.
- ❌ **Drawing the figure in matplotlib and embedding the PDF/PNG.** You
  lose the vector editability that's the entire point.
- ❌ **Chasing pixel-perfection.** Eyeballed coordinates always carry a
  small error. Stop after 1–3 micro-iterations.
- ❌ **Skipping the preview step.** Skipped previews always hide a
  wrapped line, an overlap, or a missing subscript.
- ❌ **Trying OCR / CV to auto-recognise the figure's elements.**
  Unreliable. Multimodal visual decomposition is faster.
- ❌ **Hard-coding every number in the body of `build()`.** Name
  coordinates (`PA_X`, `cx_a`, `R`); future-you needs to rescale.
- ❌ **In hybrid mode, skipping the "largest connected component" step.**
  Surviving title fragments / arrows / dashed borders will infect the
  cutout.
- ❌ **In hybrid mode, chroma-keying real photographs.** Install
  `rembg` and stop fighting the threshold.

## Applicability

| Type | Suitable? |
|---|---|
| Network diagram, architecture diagram, pipeline | ✅ Ideal |
| State machine, decision tree, CPDAG / PAG-style node-and-edge graphs | ✅ Ideal |
| Multi-panel framework figure for a paper | ✅ Ideal (see SAAQ / CIP examples) |
| Framework figure with cartoons / icons | ✅ Ideal (use hybrid mode — see Noisy Oracle example) |
| Math-heavy formulas with subscripts / superscripts / norms | ✅ Ideal (multi-run + baseline) |
| Plots (line, bar, heatmap, big scatter) | ❌ Use matplotlib → embed PDF |
| Real photographs, complex gradient backgrounds | ⚠️ Use hybrid mode + `rembg`, or just don't |
| Whole hand-drawn comics / illustrations | ❌ Use a real graphics tool |

## Reference implementation 1 (pure vector)

[`examples/01_saaq_framework/make_saaq_framework.py`](examples/01_saaq_framework/make_saaq_framework.py)
— complete 3-panel framework figure. **Use it as the helper-library
template.** It contains:

- Palette constants.
- `_set_dash` / `_set_arrow` / `_set_baseline` OOXML helpers.
- `add_panel` / `add_node` / `add_edge` / `add_circle_edge` / `add_text` /
  `add_runs`.
- Inter-panel arrows and small italic labels.
- An SPRT mini-plot (axes + double-dashed thresholds + line + check mark).
- Math subscripts, Greek letters, special symbols (↔, ○, ✓, ε, δ, Λ)
  done correctly.

## Reference implementation 2 (more complex pure vector, 4 panels + icons + scatter)

[`examples/02_cip_framework/make_cip.py`](examples/02_cip_framework/make_cip.py)
— a 4-panel "CIP" method figure. New primitives demonstrated:

- `draw_pendulum` / `draw_water_flow` / `draw_circuit` — small vector
  icons assembled from the most basic line / oval primitives.
- `add_label_pill` — pill-shaped little tags (`vis_mid`, `llm_early`, …).
- `add_freeform_triangle` — filled triangular regions for the
  three-region background of the scatter plot.
- A 30-point scatter with two diagonals — drawn directly as connectors +
  small ovals, no matplotlib.
- Norm symbols `‖·‖_F`, superscripts `^(k)`, complex inline expressions.

## Reference implementation 3 (hybrid mode, chroma-key + add_picture)

[`examples/03_noisy_oracle_hybrid/extract_robot.py`](examples/03_noisy_oracle_hybrid/extract_robot.py)
— chroma-keys two cartoon robots out of a paper figure into transparent
PNGs. Exposes `chroma_key_cutout(...)`: ROI + background sample box +
threshold + feather + connected-component filter, all in one call.

[`examples/03_noisy_oracle_hybrid/make_oracle.py`](examples/03_noisy_oracle_hybrid/make_oracle.py)
— uses the extracted robot PNGs to recreate the *Noisy Oracle Models for
Causal Orientation* figure, showing `add_picture` and vector elements
(hexagonal causal graphs, dashed arrows, coloured edges, ε formulas)
coexisting in a single slide. **This is the end-to-end hybrid-mode
example.**
