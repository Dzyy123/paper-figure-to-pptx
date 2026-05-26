"""
extract_robot.py — chroma-key extraction of cartoon icons from a pastel
background, producing transparent PNGs ready to embed into a .pptx via
python-pptx's slide.shapes.add_picture(...).

This script is the working example behind the *hybrid mode* of the
figure-to-pptx skill. The same pipeline works for any cartoon / icon /
illustration drawn on a near-uniform pastel background:

    PIL crop ROI
       │
       ▼
    sample background colour (median RGB of a corner patch)
       │
       ▼
    chroma key  (RGB distance < threshold  →  alpha = 0)
       │
       ▼
    scipy connected-components, keep the largest one
    (auto-drops stray title/arrow/border fragments that survived the key)
       │
       ▼
    tight bbox crop around non-zero alpha
       │
       ▼
    save transparent PNG

USAGE
-----
    # Reproduce the bundled cutouts from your own copy of the SAAQ figure:
    python extract_robot.py path/to/saaq_02_oracle_models.png

    # Or import the reusable API:
    from extract_robot import chroma_key_cutout
    cutout = chroma_key_cutout(
        Image.open("src.png"),
        roi=(28, 115, 152, 245),
        bg_sample_box=(135, 120, 150, 135),
        threshold=30,
    )

Already-extracted PNGs (oracle_robot_a.png, oracle_robot_b.png) sit next to
this file; you do not need to re-run extraction to try make_oracle.py.
"""

from __future__ import annotations

import argparse
from pathlib import Path

import numpy as np
from PIL import Image, ImageFilter
from scipy import ndimage


def chroma_key_cutout(
    pil_img: Image.Image,
    roi: tuple[int, int, int, int],
    bg_sample_box: tuple[int, int, int, int],
    *,
    threshold: int = 30,
    feather_radius: float = 0.6,
    dilation_iters: int = 2,
    keep_largest_component: bool = True,
    verbose: bool = True,
) -> Image.Image:
    """Cut an object out of ``roi`` by alpha-keying pixels close to the median
    colour sampled inside ``bg_sample_box``.

    Args:
        pil_img: source image (RGB or RGBA).
        roi: (x0, y0, x1, y1) bounding box containing the object plus a small
            margin. Pixel coordinates of the *source* image.
        bg_sample_box: (x0, y0, x1, y1) small patch known to be pure
            background. Pixel coordinates of the *source* image.
        threshold: max Euclidean RGB distance from the sampled background that
            still counts as background. Typical: 25–35.
        feather_radius: Gaussian-blur radius (in pixels) applied to the alpha
            mask to soften the cut edge.
        dilation_iters: how many morphological dilation steps to apply *before*
            running connected components. Higher = thin antennae / legs are
            less likely to be split into separate components.
        keep_largest_component: if True, only the largest connected foreground
            region survives. This is what drops stray titles / arrows / dashed
            borders that survived the chroma key.
        verbose: print step-by-step diagnostics.

    Returns:
        Tight-cropped RGBA Pillow image of the object on a transparent
        background.
    """
    img = pil_img.convert("RGBA")
    arr = np.array(img)

    x0, y0, x1, y1 = roi
    crop = arr[y0:y1, x0:x1].copy()

    bx0, by0, bx1, by1 = bg_sample_box
    bg_pixels = arr[by0:by1, bx0:bx1].reshape(-1, 4)[:, :3]
    bg_rgb = np.median(bg_pixels, axis=0)
    if verbose:
        print(f"  background sample → RGB ≈ {bg_rgb.astype(int).tolist()}")

    dist = np.linalg.norm(crop[:, :, :3].astype(int) - bg_rgb, axis=2)
    alpha = np.where(dist < threshold, 0, 255).astype(np.uint8)

    if keep_largest_component:
        fg = alpha > 0
        fg_dilated = ndimage.binary_dilation(fg, iterations=dilation_iters)
        labels, n = ndimage.label(fg_dilated)
        if n > 1:
            sizes = ndimage.sum(fg, labels, range(1, n + 1))
            keep = int(np.argmax(sizes)) + 1
            alpha = np.where(labels == keep, alpha, 0).astype(np.uint8)
            if verbose:
                print(f"  components: {n} → kept #{keep} "
                      f"({int(sizes[keep - 1])} px)")

    cutout = Image.fromarray(
        np.dstack([crop[:, :, :3], alpha]).astype(np.uint8)
    )

    if feather_radius > 0:
        a = cutout.split()[3].filter(
            ImageFilter.GaussianBlur(radius=feather_radius)
        )
        cutout.putalpha(a)

    final_alpha = np.array(cutout)[:, :, 3] > 0
    if not final_alpha.any():
        raise RuntimeError(
            "nothing survived the chroma key — try raising the threshold"
        )
    ys, xs = np.where(final_alpha)
    return cutout.crop((xs.min(), ys.min(), xs.max() + 1, ys.max() + 1))


def main():
    parser = argparse.ArgumentParser(
        description="Extract the two cartoon Oracle robots from the SAAQ "
                    "noisy-oracle-models figure into transparent PNGs."
    )
    parser.add_argument(
        "source",
        type=Path,
        nargs="?",
        help="Path to the SAAQ noisy oracle source PNG (1024x571). "
             "If omitted, the script just prints usage info.",
    )
    parser.add_argument(
        "--outdir",
        type=Path,
        default=Path(__file__).parent,
        help="Where to write oracle_robot_a.png / oracle_robot_b.png "
             "(default: alongside this script).",
    )
    args = parser.parse_args()

    if args.source is None:
        print(__doc__)
        return

    src = Image.open(args.source)
    print(f"source: {args.source}  size={src.size}")

    out_a = args.outdir / "oracle_robot_a.png"
    out_b = args.outdir / "oracle_robot_b.png"

    print("extracting left-panel robot ...")
    robot_a = chroma_key_cutout(
        src,
        roi=(28, 115, 152, 245),
        bg_sample_box=(135, 120, 150, 135),
        threshold=30,
        feather_radius=0.6,
    )
    robot_a.save(out_a)
    print(f"  → {out_a}  {robot_a.size}")

    print("extracting right-panel robot ...")
    robot_b = chroma_key_cutout(
        src,
        roi=(536, 120, 656, 250),
        bg_sample_box=(640, 125, 655, 140),
        threshold=30,
        feather_radius=0.6,
    )
    robot_b.save(out_b)
    print(f"  → {out_b}  {robot_b.size}")


if __name__ == "__main__":
    main()
