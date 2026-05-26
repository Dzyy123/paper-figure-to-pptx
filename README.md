# paper-figure-to-pptx

> Recreate paper / method / network-architecture figures as **fully editable
> PowerPoint** files (`.pptx`) — not raster screenshots — using `python-pptx`,
> with a hybrid chroma-key workflow for the occasional cartoon icon that is
> too tedious to redraw by hand.

[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)
[![Python 3.10+](https://img.shields.io/badge/python-3.10%2B-blue.svg)](#installation)
[![python-pptx](https://img.shields.io/badge/built%20on-python--pptx-orange.svg)](https://python-pptx.readthedocs.io)

<p align="center">
  <img src="examples/03_noisy_oracle_hybrid/preview.png"
       width="780"
       alt="Noisy Oracle Models — recreated as an editable .pptx with two
            chroma-keyed robot icons embedded as transparent PNGs and
            everything else as native PPT shapes/text/connectors.">
</p>

<p align="center">
  <em>Example 03 — <a href="examples/03_noisy_oracle_hybrid/">Noisy Oracle
  Models for Causal Orientation</a>. Every node, hexagonal graph, arrow,
  formula and label is a real PPT shape; only the two cartoon robots are
  embedded PNGs (auto-extracted by chroma-key from the source figure).</em>
</p>

---

## Why this project exists

Most paper figures end their life as a flat `.png` or `.pdf`. That's fine for
the camera-ready, but it is **terrible** for everything that happens before
it:

- The reviewer asks "swap panel B and C" → you redo the figure from scratch.
- Your slides need the same figure with three nodes highlighted → you fire
  up Illustrator / Inkscape / OmniGraffle / Keynote and rebuild it by hand.
- You want it in your group's PPT slide template with one consistent font →
  not possible from a raster image.
- A coauthor asks "send me the editable source" → "...uhh."

The two common alternatives have their own problems:

| Tool | Problem |
|---|---|
| **Illustrator / Figma / Inkscape** | Heavy GUI, mouse-driven, no git diff, painful to script for variants. |
| **TikZ / matplotlib** | Outputs PDF/SVG, not editable in PowerPoint where 90 % of slide-deck collaboration actually happens. |
| **PowerPoint by hand** | Tedious; aligning 30 nodes on a grid by drag-and-drop is a war crime. |

This project gives you a **fourth option**: write a 200-line Python script,
get a `.pptx` whose every node / edge / arrow / formula is a first-class
PowerPoint element that any coauthor can edit in WPS, Keynote or PowerPoint
365.

## Advantages at a glance

- **🟢 Truly editable output.** Every shape is a real PPT primitive
  (`MSO_SHAPE.OVAL`, `MSO_CONNECTOR.STRAIGHT`, `TextRun`, …). Coauthors edit
  in PowerPoint / WPS / Keynote like any other slide.
- **🟢 Git-friendly.** The figure source is a Python script; diffs are
  reviewable, variants are branches, "swap two panels" is a function call.
- **🟢 Fast iteration loop.** Edit Python → run script (< 1 s) → QuickLook
  preview (< 1 s) → tweak. No CAD muscle memory required.
- **🟢 Mixed vector + bitmap mode.** Got a cartoon robot or hand-drawn icon
  in the source figure you'd rather not redraw? Use the bundled
  [`chroma_key_cutout`](examples/03_noisy_oracle_hybrid/extract_robot.py)
  helper to lift it to a transparent PNG in < 1 s, then `add_picture()` it
  into your slide alongside the vector shapes.
- **🟢 Math with sub/superscripts that PowerPoint actually understands.**
  Helpers handle the OOXML for `baseline=-25000` (subscript), Greek letters,
  italic variables, and norm bars — so `‖h^(k)_l − h^(k)_h‖_F` renders
  correctly and stays selectable.
- **🟢 LLM / agent-friendly.** Ships with a [Cursor Skill](SKILL.md)
  describing the full workflow, so an AI agent (e.g. inside Cursor) can
  apply the pattern to a new figure end-to-end — given just a screenshot
  and the instruction *"recreate this as an editable pptx"*.

## When this is the right tool — and when it isn't

| Figure type | Right tool? |
|---|---|
| Network / pipeline / architecture diagram | ✅ Ideal |
| Method overview with N panels + arrows between them | ✅ Ideal |
| Causal graphs (CPDAG, PAG, MAG, DAG) | ✅ Ideal |
| State machine / decision tree | ✅ Ideal |
| Framework figure that mixes vector shapes with one or two cartoon icons | ✅ Ideal (use hybrid mode) |
| Math-heavy diagram with subscripts/superscripts/Greek letters | ✅ Ideal |
| Plots: line / bar / heatmap / 1000-point scatter | ❌ Use matplotlib → embed PDF |
| Photographs, complex gradients, oil-painting backgrounds | ❌ Use a real editor |
| Whole comic / hand-drawn illustration | ❌ Use a real editor |

## Installation

Requires Python 3.10+.

```bash
git clone https://github.com/Dzyy123/paper-figure-to-pptx.git
cd paper-figure-to-pptx
pip install -r requirements.txt
```

`requirements.txt` is small:

```
python-pptx>=0.6.21
Pillow>=10.0
numpy>=1.24
scipy>=1.11
lxml>=4.9
```

## 60-second quickstart

Build all three example figures:

```bash
python examples/01_saaq_framework/make_saaq_framework.py
python examples/02_cip_framework/make_cip.py
python examples/03_noisy_oracle_hybrid/make_oracle.py
```

Open any of the resulting `.pptx` files in PowerPoint / WPS / Keynote and
click on any shape — it's a real shape, with a real handle, that you can
recolour, move, group, or copy out to your slide deck.

## Examples

### 1 · SAAQ Framework — pure vector, 3-panel method figure

[`examples/01_saaq_framework/`](examples/01_saaq_framework/)

<p align="center">
  <img src="examples/01_saaq_framework/preview.png" width="780"
       alt="SAAQ Framework preview">
</p>

3 panels (CPDAG / score & SPRT / propagation), a half-dozen edge styles
(directed, undirected, bidirected ↔, circle-marked ○-○, dashed), an
embedded mini-plot with thresholds, and a dozen italic-with-subscript
labels. Single ~700-line script. **This is the cleanest example of every
helper function in the library** — copy it as a starting point.

### 2 · CIP Framework — complex 4-panel with custom icons and a scatter plot

[`examples/02_cip_framework/`](examples/02_cip_framework/)

<p align="center">
  <img src="examples/02_cip_framework/preview.png" width="780"
       alt="CIP Framework preview">
</p>

Adds three custom mini-icons drawn from PPT primitives (a pendulum, a
water-flow diagram, a circuit), pill-shaped label tags, a scatter plot
with triangular colored regions, and norm/superscript heavy formulas
(`h^(k)_l`, `‖·‖_F`). Demonstrates that quite ornate figures are within
reach without ever leaving Python.

### 3 · Noisy Oracle Models — **hybrid mode (chroma-key + vector)** ★

[`examples/03_noisy_oracle_hybrid/`](examples/03_noisy_oracle_hybrid/)

<p align="center">
  <img src="examples/03_noisy_oracle_hybrid/preview.png" width="780"
       alt="Noisy Oracle Models preview">
</p>

The flagship demo. The source figure for the *Noisy Oracle Models for
Causal Orientation* method has two hand-drawn cartoon robots that would
take an hour each to vectorise by hand. So we don't:

1. [`extract_robot.py`](examples/03_noisy_oracle_hybrid/extract_robot.py)
   chroma-keys both robots out of the source figure (PIL ⊕ NumPy ⊕ SciPy
   connected-component cleanup) into two crisp transparent PNGs.
2. [`make_oracle.py`](examples/03_noisy_oracle_hybrid/make_oracle.py)
   builds the two panels — hexagonal causal graphs, arrows, ε-formulas,
   colored edge highlights, headers — as native PPT shapes, then
   `slide.shapes.add_picture()` drops the two robot cutouts into the
   right spots.

Result: a `.pptx` where every node, edge, label, and equation is
selectable and editable; only the two cartoon robots are PNGs (and even
those are independently positionable / scalable).

> **Both pre-extracted PNGs ship in this repo** — you can re-run
> `make_oracle.py` immediately without owning the source figure.

## The hybrid-mode pipeline in one diagram

```
              ╔══════════════════════════════════════════╗
              ║   Source figure (paper screenshot)       ║
              ║   pastel background + cartoon icon       ║
              ╚══════════════════════════════════════════╝
                                  │
              ┌───────────────────┴───────────────────┐
              ▼                                       ▼
   ╔═══════════════════════╗               ╔═══════════════════════╗
   ║  Eyeball-decompose    ║               ║  ROI crop of icon     ║
   ║  vector elements      ║               ║  ↓                    ║
   ║  ↓                    ║               ║  chroma-key bg colour ║
   ║  python-pptx          ║               ║  ↓                    ║
   ║  shapes/edges/text    ║               ║  largest connected    ║
   ║                       ║               ║  component (drops     ║
   ║                       ║               ║  stray titles/dashes) ║
   ║                       ║               ║  ↓                    ║
   ║                       ║               ║  transparent PNG      ║
   ╚═══════════╤═══════════╝               ╚═══════════╤═══════════╝
               └────────────────┬──────────────────────┘
                                ▼
                  ╔═══════════════════════════╗
                  ║  slide.shapes.add_shape() ║
                  ║  slide.shapes.add_picture() ║
                  ║         ↓                 ║
                  ║   single .pptx            ║
                  ║   every element editable  ║
                  ╚═══════════════════════════╝
```

## The Cursor Skill — let an AI agent recreate figures for you

If you use [Cursor](https://cursor.com), drop [`SKILL.md`](SKILL.md) into
either:

- **Project scope:** `<your-repo>/.cursor/skills/figure-to-pptx/SKILL.md`
- **User scope:** `~/.cursor/skills/figure-to-pptx/SKILL.md`

After that, an agent prompt like

> *"Here's a screenshot of a paper figure. Recreate it as an editable
> .pptx with the figure-to-pptx workflow."*

will trigger the agent to:

1. Visually decompose the figure into primitives.
2. Lay out coordinates panel-by-panel.
3. Copy this repo's helper functions.
4. Generate the script, run it, preview the PPTX via QuickLook /
   LibreOffice, and iterate 1–3 times.
5. (If the figure contains cartoons) auto-extract them with
   `chroma_key_cutout` and embed them.

The skill encodes the workflow the same way these examples were built — so
the agent's output looks like, and is structured like, the examples in
this repo.

## Workflow overview (manual version)

Even without an agent, the human workflow is short:

1. **Visually decompose** the source figure into the minimal set of PPT
   primitives that can express it (read [SKILL.md](SKILL.md) §"Step 1").
2. **Plan coordinates** in inches at the top of your script — panel
   bounding boxes first, then node centres relative to panel.
3. **Copy `examples/01_saaq_framework/make_saaq_framework.py`** as a
   template. It contains every helper (`add_panel`, `add_node`,
   `add_edge`, `add_text`, `add_runs`, `_set_arrow`, `_set_dash`,
   `_set_baseline`, …).
4. **Rewrite the `build()` body** for your figure.
5. **Run + preview** (`python your_script.py && qlmanage -t -s 1600
   -o . your_figure.pptx`).
6. **Iterate 1–3 times** against the source — stop when structure is
   right; pixel-perfect not required because the user will tweak in
   PowerPoint.
7. **(Optional)** Got a cartoon/icon in the source? Add a chroma-key
   step using `extract_robot.py` as a template.

## FAQ

**Q: Does it work on Windows / Linux?**
Yes — the Python code is pure-Python. Previewing on Linux uses
`libreoffice --headless --convert-to png file.pptx`; on Windows just
double-click the `.pptx`.

**Q: Can I use this with WPS Office?**
Yes. All output is standard OOXML; WPS opens and edits it natively.

**Q: Why python-pptx and not python-docx-style raw OOXML?**
`python-pptx` covers ~95 % of what figures need. The remaining 5 %
(arrows, dash patterns, baseline shift for subscripts) we wrap in tiny
`lxml` helpers — see `_set_arrow`, `_set_dash`, `_set_baseline` in every
example.

**Q: Can it auto-import an existing PPTX and modify it?**
That's not the use case — the project assumes you start from a figure
*screenshot* and generate a *new* PPTX. `python-pptx` can of course
read and modify existing decks, but that's standard `python-pptx`
territory.

**Q: My chroma-key cutout has fuzzy edges / stray pixels — what do I
tune?**

| Symptom | Knob |
|---|---|
| Background colour halo around the object | raise `threshold` |
| Pieces of object becoming transparent | lower `threshold` |
| Edge looks pixelated | raise `feather_radius` |
| Edge melts into background | lower `feather_radius` |
| Thin features (antenna, arms) disconnected from main body | raise `dilation_iters` |
| Stray text/border fragments survive | keep `keep_largest_component=True` (the default) |

See the docstring of `chroma_key_cutout()` in
[`extract_robot.py`](examples/03_noisy_oracle_hybrid/extract_robot.py) for
the full API.

## Contributing

Issues and PRs welcome. The easiest way to add value is to contribute
another `examples/NN_your_figure/` that exercises a new figure pattern
(e.g. a Sankey, a confusion matrix overlay, a tikz-style commutative
diagram). Please keep examples self-contained: one script + one output
`.pptx` + one `preview.png`.

## License

[MIT](LICENSE). Use it, fork it, ship it. Attribution appreciated but
not required.
