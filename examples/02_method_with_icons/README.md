# Example 02 — Multi-Panel Method Figure with Custom Icons

A 4-panel method figure recreated as PPT primitives. Demonstrates custom
vector icons, pill-shaped label tags, filled triangular regions, and a
30-point scatter plot — all drawn directly in PPT without matplotlib.

<p align="center">
  <img src="preview.png" width="780" alt="Multi-panel method figure preview">
</p>

## What this example demonstrates

Building on Example 01's helpers, this script adds:

- **Small vector icons** assembled from primitives:
  `draw_pendulum`, `draw_water_flow`, `draw_circuit`. Every line and
  circle is a real PPT shape.
- **Pill-shaped label tags** (`add_label_pill`) used for the six tap
  labels (`vis_mid`, `llm_early`, `vis_late`, …).
- **Filled-triangle background regions** (`add_freeform_triangle`) — used
  to colour the three regions behind the scatter plot.
- **A 30-point scatter plot with two diagonals**, drawn directly as PPT
  connectors and tiny ovals — no matplotlib, no embedded PDF.
- **Norm symbols and superscripts**: `‖h^(k)_l − h^(k)_h‖_F`,
  `R^(k)_lh ∈ [0, 1]`, parenthesised superscripts (`^(k)`), italic
  variables.
- **Multi-paragraph text frames** with per-paragraph alignment for
  caption-style explanatory text.

## Run it

```bash
python build_figure.py
```

Output: `figure.pptx` next to the script.

## Files

| File | Description |
|---|---|
| `build_figure.py` | The generator script. |
| `figure.pptx` | The generated, editable PPTX. |
| `preview.png` | A QuickLook snapshot used in the project README. |
