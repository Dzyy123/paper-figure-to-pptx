# Example 01 — Three-Panel Method Framework (pure vector)

A 3-panel method framework figure recreated entirely from PPT primitives.
Showcases causal-graph notation, an embedded mini-plot, and the full
helper library that the other examples build on.

<p align="center">
  <img src="preview.png" width="780" alt="Three-panel framework preview">
</p>

## What this example demonstrates

- Multi-panel layout (3 coloured panels with rounded corners and shadowed
  borders).
- Causal-graph notation: directed edges, undirected edges, bidirected ↔,
  circle-marked edges ○-○, dashed edges.
- Embedded mini-plot inside Panel B (axes + two dashed thresholds + a
  step-style line + a green check mark) — drawn directly as PPT
  connectors and shapes, no matplotlib.
- Math labels with italics, Greek letters (ε, δ, Λ) and proper
  subscripts (`Λ_n`, `X_i`).
- Inter-panel arrows with small italic labels above them
  (`feed`, `decided mark`, `Meek R1 cascade`).
- Footer caption in italic, full-width text frame.

This script also contains **the canonical helper library** — every other
example in this repo was kick-started by copy-pasting its
`add_panel` / `add_node` / `add_edge` / `add_circle_edge` / `add_text` /
`add_runs` / `_set_arrow` / `_set_dash` / `_set_baseline` functions. For
a new figure, start here.

## Run it

```bash
python build_figure.py
```

Output: `figure.pptx` next to the script.

Preview on macOS:

```bash
qlmanage -t -s 1600 -o . figure.pptx
open figure.pptx.png
```

Or just `open figure.pptx` to edit the slide directly in
PowerPoint / Keynote / WPS.

## Files

| File | Description |
|---|---|
| `build_figure.py` | The generator script. ~700 lines, all self-contained. |
| `figure.pptx` | The generated, editable PPTX. |
| `preview.png` | A QuickLook snapshot used in the project README. |
