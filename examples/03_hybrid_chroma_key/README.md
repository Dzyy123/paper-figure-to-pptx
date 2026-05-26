# Example 03 — Hybrid Mode: Chroma-Key + Vector ★

The flagship example. Demonstrates **hybrid mode**: most elements are
PPT primitives, but two cartoon icons from a source figure are extracted
by chroma-key into transparent PNGs and embedded via `add_picture()`.

<p align="center">
  <img src="preview.png" width="780" alt="Hybrid mode preview">
</p>

## What this example demonstrates

The two-panel figure recreated here pairs hexagonal causal graphs with
cartoon icons:

- **Panel A — uniform-noise variant.** A single noise level ε applies to
  every query of the underlying graph. The hexagonal graph is drawn as
  vector nodes and edges; one cartoon icon sits in the top-left and is
  labelled accordingly.
- **Panel B — heterogeneous-noise variant.** Different ε per edge,
  depicted by coloured edge highlights on the same hexagonal graph;
  the cartoon icon is repositioned with a dashed-arrow connector
  pointing at a specific node.

The two cartoon icons originally come from a hand-drawn source figure.
Vectorising them by hand would be hours of bezier-curve work for little
benefit, so we don't:

1. [`extract_cutout.py`](extract_cutout.py) chroma-keys both cartoons
   out of the source figure into transparent PNGs (the *only* place we
   touch raster pixels).
2. [`build_figure.py`](build_figure.py) draws everything else — the
   hexagonal graphs, edges, arrows, ε boxes, headers, footer — as PPT
   primitives, then `slide.shapes.add_picture()` drops the two
   transparent cutouts at the planned positions.

End result: a `.pptx` where every node / edge / arrow / formula /
heading is selectable and editable; only the two cartoons are PNGs (and
even those remain independently movable / scalable / replaceable).

## Quick start (no source image needed)

The two extracted PNGs (`cutout_a.png`, `cutout_b.png`) ship in this
directory, so you can build the figure immediately:

```bash
python build_figure.py
```

Output: `figure.pptx` next to the script.

## Reproducing the extraction (optional)

If you want to re-run the chroma-key step on your own copy of a similar
source figure (cartoons on a pastel background):

```bash
python extract_cutout.py /path/to/your_source_figure.png
```

This overwrites `cutout_a.png` and `cutout_b.png`. The script's `main()`
has the ROI / background-sample-box coordinates that work for a
1024×571 version of the figure; for a different resolution you may need
to scale them.

For reuse on a *different* source image with a different cartoon, edit
the two `chroma_key_cutout(...)` calls in `main()` — or import the
function directly:

```python
from extract_cutout import chroma_key_cutout
from PIL import Image

cutout = chroma_key_cutout(
    Image.open("your_figure.png"),
    roi=(x0, y0, x1, y1),                  # bbox of the icon (+small margin)
    bg_sample_box=(bx0, by0, bx1, by1),    # small patch of clean background
    threshold=30,                          # raise if background bleeds in
    feather_radius=0.6,                    # raise to soften the edge
    dilation_iters=2,                      # raise if thin features split off
)
cutout.save("cutout.png")
```

See `extract_cutout.py`'s docstrings for the full API surface and tuning
guidance.

## Files

| File | Description |
|---|---|
| `extract_cutout.py` | Chroma-key extractor with the reusable `chroma_key_cutout()` API. |
| `build_figure.py` | Generator script for the figure. |
| `cutout_a.png` | Pre-extracted cartoon for Panel A (transparent PNG). |
| `cutout_b.png` | Pre-extracted cartoon for Panel B (transparent PNG). |
| `figure.pptx` | The final editable PPTX. |
| `preview.png` | A QuickLook snapshot used in the project README. |
