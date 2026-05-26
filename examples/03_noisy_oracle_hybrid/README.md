# Example 03 — Noisy Oracle Models (hybrid mode) ★

The flagship example. Demonstrates **hybrid mode**: most elements are
PPT primitives, but two cartoon robot icons from the source figure are
extracted by chroma-key into transparent PNGs and embedded via
`add_picture()`.

<p align="center">
  <img src="preview.png" width="780" alt="Noisy Oracle Models preview">
</p>

## The figure recreated here

This recreates the *Noisy Oracle Models for Causal Orientation* figure
from the SAAQ project, which has two panels:

- **Panel A — Uniform Noise.** A single noise level ε applies to every
  query of the oracle; the underlying hexagonal causal graph is drawn as
  vector nodes + edges, with one cartoon robot icon labelled
  "Noisy Oracle".
- **Panel B — Heterogeneous Noise.** Different ε per edge, depicted by
  coloured edge highlights on the same hexagonal graph; the cartoon
  robot is repositioned with the dashed-arrow connector landing on a
  specific node.

The two cartoon robots originally come from a hand-drawn paper figure.
Vectorising them by hand would be hours of bezier-curve work for
little benefit, so we don't:

1. [`extract_robot.py`](extract_robot.py) chroma-keys both robots out of
   the source PNG (the *only* place we touch raster pixels).
2. [`make_oracle.py`](make_oracle.py) draws everything else — the
   hexagonal graphs, edges, arrows, ε boxes, headers, footer — as PPT
   primitives, then `slide.shapes.add_picture()` drops the two
   transparent robot PNGs at the planned positions.

End result: a `.pptx` where every node / edge / arrow / formula /
heading is selectable and editable; only the two robots are PNGs (and
even those remain independently movable / scalable / replaceable).

## Quick start (no source image needed)

The two extracted PNGs (`oracle_robot_a.png`, `oracle_robot_b.png`) ship
in this directory, so you can build the figure immediately:

```bash
python make_oracle.py
```

Output: `noisy_oracle.pptx` next to the script.

## Reproducing the extraction (optional)

If you want to re-run the chroma-key step on your own copy of the source
figure (e.g. from the SAAQ paper):

```bash
python extract_robot.py /path/to/saaq_noisy_oracle_source.png
```

This overwrites `oracle_robot_a.png` and `oracle_robot_b.png`. The
script's `main()` has the ROI / background-sample-box coordinates that
work for a 1024×571 version of the figure; for a different resolution
you may need to scale them.

For reuse on a *different* source image with a different cartoon, edit
the two `chroma_key_cutout(...)` calls in `main()` — or import the
function directly:

```python
from extract_robot import chroma_key_cutout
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

See `extract_robot.py`'s docstrings for the full API surface and tuning
guidance.

## Files

| File | Description |
|---|---|
| `extract_robot.py` | Chroma-key extractor with the reusable `chroma_key_cutout()` API. |
| `make_oracle.py` | Generator script for the figure. |
| `oracle_robot_a.png` | Pre-extracted robot for Panel A (transparent). |
| `oracle_robot_b.png` | Pre-extracted robot for Panel B (transparent). |
| `noisy_oracle.pptx` | The final editable PPTX. |
| `preview.png` | A QuickLook snapshot used in the project README. |
