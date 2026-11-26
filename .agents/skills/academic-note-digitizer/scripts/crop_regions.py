#!/usr/bin/env python3
"""
Vision-guided precise cropping for academic-note-digitizer.

CONCEPT
-------
An automated pixel heuristic CANNOT reliably tell a chemical reaction scheme
from cursive prose in a scanned handwritten note.  So the *agent's vision*
decides WHERE a figure is; this tool only does the precise pixel cutting.

The agent workflow is:

  1. Render the page WITH a coordinate grid burned in (so the agent can read
     off exact positions of the figure instead of guessing).
  2. The agent looks at that grid image and names the figure's box using
     either normalized coordinates (0..1) or the printed grid labels.
  3. The agent asks for the crop with `crop_region.py --box x0,y0,x1,y1`.

Because the grid is burned in, the agent's reading of "the reaction scheme sits
from x=0.05 to x=0.95 and y=0.40 to y=0.62" is accurate instead of a guess.

Commands
--------
  grid      Render page(s) with a labeled coordinate grid for visual inspection
  crop      Cut one region given normalized coords -> PNG
  batch     Cut many regions from a JSON spec -> PNGs (names include page no.)
  preview   Render a page with the proposed boxes drawn, so the agent can
            VERIFY before committing crops

Usage
-----
  python3 crop_regions.py grid --pdf doc.pdf --page 12 --out /tmp/p12_grid.png
  python3 crop_regions.py crop --pdf doc.pdf --page 12 \
      --box 0.05,0.40,0.95,0.62 --out "out/page_012_ester_hydrolysis.png"
  python3 crop_regions.py batch --pdf doc.pdf \
      --spec spec.json --out_dir "out dir"
  python3 crop_regions.py preview --pdf doc.pdf --page 12 --spec spec.json \
      --out /tmp/p12_preview.png
"""

import argparse
import json
import os

import cv2
import fitz
import numpy as np

GRID_COLORS = {
    0.1: (60, 160, 255),
    0.2: (60, 160, 255),
    0.3: (80, 200, 120),
    0.4: (80, 200, 120),
    0.5: (40, 90, 240),
    0.6: (80, 200, 120),
    0.7: (80, 200, 120),
    0.8: (60, 160, 255),
    0.9: (60, 160, 255),
}


# --------------------------------------------------------------------------
def render_page(doc, page_no, dpi):
    page = doc[page_no - 1]
    pix = page.get_pixmap(dpi=dpi)
    img = np.frombuffer(pix.samples, dtype=np.uint8)
    img = img.reshape(pix.height, pix.width, pix.n)
    if pix.n == 4:
        img = cv2.cvtColor(img, cv2.COLOR_RGBA2BGR)
    else:
        img = cv2.cvtColor(img, cv2.COLOR_RGB2BGR)
    return img


def draw_grid(img, step=0.1):
    """Burn a labeled normalized-coordinate grid into the image."""
    out = img.copy()
    h, w = out.shape[:2]
    for frac in np.arange(step, 1.0, step):
        x = int(frac * w)
        y = int(frac * h)
        color = GRID_COLORS.get(round(float(frac), 2), (200, 200, 200))
        cv2.line(out, (x, 0), (x, h), color, 2)
        cv2.line(out, (0, y), (w, y), color, 2)
        label = f"{frac:.1f}"
        # vertical axis label near top, horizontal near left
        cv2.putText(out, label, (x + 4, 26), cv2.FONT_HERSHEY_SIMPLEX, 0.9, color, 2)
        cv2.putText(out, label, (6, y - 6), cv2.FONT_HERSHEY_SIMPLEX, 0.9, color, 2)
    cv2.rectangle(out, (0, 0), (w - 1, h - 1), (0, 0, 0), 4)
    return out


def norm_to_px(box, w, h):
    x0, y0, x1, y1 = box
    return (
        max(0, int(round(x0 * w))),
        max(0, int(round(y0 * h))),
        min(w, int(round(x1 * w))),
        min(h, int(round(y1 * h))),
    )


def add_caption(img, text):
    """Burn a small caption strip under the crop so the file is self-describing."""
    h, w = img.shape[:2]
    strip = 46
    canvas = np.full((h + strip, w, 3), 255, dtype=np.uint8)
    canvas[:h] = img
    cv2.putText(
        canvas, text[:150], (10, h + 30),
        cv2.FONT_HERSHEY_SIMPLEX, 0.85, (20, 20, 20), 2, cv2.LINE_AA
    )
    return canvas


# --------------------------------------------------------------------------
def cmd_grid(args):
    doc = fitz.open(args.pdf)
    for page_no in args.pages:
        img = render_page(doc, page_no, args.dpi)
        out = draw_grid(img)
        path = args.out if len(args.pages) == 1 else args.out.replace(
            ".png", f"_p{page_no:03d}.png"
        )
        os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
        cv2.imwrite(path, out)
        print(f"Wrote grid for page {page_no}: {path}  ({out.shape[1]}x{out.shape[0]})")


def cmd_crop(args):
    doc = fitz.open(args.pdf)
    img = render_page(doc, args.page, args.dpi)
    h, w = img.shape[:2]
    x0, y0, x1, y1 = [float(v) for v in args.box.split(",")]
    px = norm_to_px((x0, y0, x1, y1), w, h)
    crop = img[px[1]:px[3], px[0]:px[2]]
    if crop.size == 0:
        print("ERROR: empty crop")
        return
    if args.caption:
        crop = add_caption(crop, args.caption)
    os.makedirs(os.path.dirname(args.out) or ".", exist_ok=True)
    cv2.imwrite(args.out, crop)
    print(f"Wrote {args.out}  ({crop.shape[1]}x{crop.shape[0]})  src_px={px}")


def cmd_batch(args):
    doc = fitz.open(args.pdf)
    with open(args.spec) as f:
        spec = json.load(f)
    for item in spec:
        page_no = item["page"]
        img = render_page(doc, page_no, args.dpi)
        h, w = img.shape[:2]
        x0, y0, x1, y1 = item["box"]
        px = norm_to_px((x0, y0, x1, y1), w, h)
        crop = img[px[1]:px[3], px[0]:px[2]]
        if crop.size == 0:
            print(f"SKIP (empty) page {page_no}: {item.get('name')}")
            continue
        name = item.get("name", f"region_{page_no:03d}")
        out = os.path.join(args.out_dir, name if name.endswith(".png") else name + ".png")
        os.makedirs(args.out_dir, exist_ok=True)
        cv2.imwrite(out, crop)
        print(f"Wrote {out}  ({crop.shape[1]}x{crop.shape[0]})")


def cmd_preview(args):
    doc = fitz.open(args.pdf)
    with open(args.spec) as f:
        spec = json.load(f)
    for page_no in sorted({it["page"] for it in spec}):
        img = render_page(doc, page_no, args.dpi)
        h, w = img.shape[:2]
        preview = img.copy()
        for item in [it for it in spec if it["page"] == page_no]:
            px = norm_to_px(item["box"], w, h)
            cv2.rectangle(preview, (px[0], px[1]), (px[2], px[3]), (0, 0, 255), 6)
            cv2.putText(
                preview, item.get("name", ""), (px[0] + 6, max(30, px[1] - 12)),
                cv2.FONT_HERSHEY_SIMPLEX, 1.1, (0, 0, 255), 3
            )
        out = args.out.replace(".png", f"_p{page_no:03d}.png")
        os.makedirs(os.path.dirname(out) or ".", exist_ok=True)
        cv2.imwrite(out, preview)
        print(f"Wrote preview: {out}")


def main():
    ap = argparse.ArgumentParser(description="Vision-guided precise cropping")
    sub = ap.add_subparsers(dest="cmd", required=True)

    g = sub.add_parser("grid", help="Render page(s) with a labeled coordinate grid")
    g.add_argument("--pdf", required=True)
    g.add_argument("--page", type=int, required=True)
    g.add_argument("--pages", type=int, nargs="*", help="multiple pages")
    g.add_argument("--dpi", type=int, default=150)
    g.add_argument("--out", required=True)
    g.set_defaults(func=cmd_grid)

    c = sub.add_parser("crop", help="Crop one region by normalized coords")
    c.add_argument("--pdf", required=True)
    c.add_argument("--page", type=int, required=True)
    c.add_argument("--dpi", type=int, default=300)
    c.add_argument("--box", required=True, help="x0,y0,x1,y1 normalized 0..1")
    c.add_argument("--out", required=True)
    c.add_argument("--caption", default="")
    c.set_defaults(func=cmd_crop)

    b = sub.add_parser("batch", help="Crop many regions from a JSON spec")
    b.add_argument("--pdf", required=True)
    b.add_argument("--dpi", type=int, default=300)
    b.add_argument("--spec", required=True)
    b.add_argument("--out_dir", required=True)
    b.set_defaults(func=cmd_batch)

    p = sub.add_parser("preview", help="Draw proposed boxes to verify")
    p.add_argument("--pdf", required=True)
    p.add_argument("--spec", required=True)
    p.add_argument("--out", required=True)
    p.set_defaults(func=cmd_preview)

    args = ap.parse_args()
    if args.cmd == "grid" and not args.pages:
        args.pages = [args.page]
    args.func(args)


if __name__ == "__main__":
    main()
