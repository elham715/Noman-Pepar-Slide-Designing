#!/usr/bin/env python3
"""
Helper utility for academic-note-digitizer skill.
Renders arbitrary page ranges from a PDF at 300 DPI for high-precision vision OCR and cropping.

Usage:
    python3 render_pages.py --pdf path/to/document.pdf --start 1 --end 5 --out_dir ./temp_renders
"""

import argparse
import os
import fitz

def main():
    parser = argparse.ArgumentParser(description="Render PDF pages to high-res images")
    parser.add_argument("--pdf", required=True, help="Path to input PDF")
    parser.add_argument("--start", type=int, default=1, help="Start page number (1-indexed)")
    parser.add_argument("--end", type=int, default=5, help="End page number (1-indexed, inclusive)")
    parser.add_argument("--dpi", type=int, default=300, help="Rendering DPI (default 300)")
    parser.add_argument("--out_dir", default="./preview_renders", help="Output directory")

    args = parser.parse_args()
    os.makedirs(args.out_dir, exist_ok=True)

    doc = fitz.open(args.pdf)
    total_pages = len(doc)
    start_idx = max(0, args.start - 1)
    end_idx = min(total_pages, args.end)

    print(f"Rendering pages {start_idx + 1} to {end_idx} of {total_pages} at {args.dpi} DPI...")
    for idx in range(start_idx, end_idx):
        page = doc[idx]
        pix = page.get_pixmap(dpi=args.dpi)
        out_path = os.path.join(args.out_dir, f"page_{idx + 1:03d}_hires.png")
        pix.save(out_path)
        print(f"Saved: {out_path}")

    print("Rendering complete.")

if __name__ == "__main__":
    main()
