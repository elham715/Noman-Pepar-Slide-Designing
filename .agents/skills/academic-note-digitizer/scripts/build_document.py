#!/usr/bin/env python3
"""
build_document.py — Assemble Markdown chunks into one styled PDF document.

Merges a run of 5-page chunk files into a single continuous document (with a
generated Table of Contents), then renders it to PDF via the bundled
`build_pdf.js` (MathJax + headless Chrome).

Usage:
    python3 build_document.py --pdf "../../302 final note - roja 71.pdf" \
        --md_dir . --out "../../302 Spectroscopy - Pages 46 to 80.pdf" \
        --start 46 --end 80 --section "Spectroscopy — UV, IR, Mass and NMR"

Or with an explicit file list:
    python3 build_document.py --pdf src.pdf --out out.pdf \
        --files pages_046_to_050.md pages_051_to_055.md ...
"""

import argparse
import os
import re
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
BUILD_JS = os.path.join(HERE, "build_pdf.js")


def strip_front_matter(txt):
    """Remove title block / TOC / source footer from a chunk file."""
    lines = txt.split("\n")
    start = 0
    for i, l in enumerate(lines):
        if re.match(r"^##\s+Page\b", l):
            start = i
            break
    body = "\n".join(lines[start:])
    body = re.sub(r"\n---\s*\n\*\*Source:\*\*.*$", "", body, flags=re.S)
    return body.strip("\n")


def build_toc(txt):
    """Derive a TOC from the H2/H3 headings in the merged body."""
    entries = []
    page = None
    for line in txt.split("\n"):
        m = re.match(r"^##\s+Page\s+(\d+)", line)
        if m:
            page = int(m.group(1))
            continue
        m = re.match(r"^###\s+(.+)$", line)
        if m and page:
            title = m.group(1).strip()
            if title.lower().startswith("page"):
                continue
            entries.append((title, page))
    # de-duplicate consecutive identical (title,page)
    out = []
    for e in entries:
        if not out or out[-1] != e:
            out.append(e)
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", required=True, help="Source PDF (for provenance line)")
    ap.add_argument("--md_dir", default=".", help="Directory holding the chunk .md files")
    ap.add_argument("--out", required=True, help="Output PDF path")
    ap.add_argument("--files", nargs="*", help="Explicit chunk file list")
    ap.add_argument("--start", type=int, help="First source page (for auto file list)")
    ap.add_argument("--end", type=int, help="Last source page")
    ap.add_argument("--title", default=None)
    ap.add_argument("--section", default="", help="Section subtitle for the cover block")
    ap.add_argument("--total_pages", type=int, default=0)
    args = ap.parse_args()

    md_dir = os.path.abspath(args.md_dir)
    files = args.files or []
    if not files:
        if args.start is None or args.end is None:
            ap.error("provide --files or --start/--end")
        for s in range(args.start, args.end + 1, 5):
            e = min(s + 4, args.end)
            name = f"pages_{s:03d}_to_{e:03d}.md"
            p = os.path.join(md_dir, name)
            if os.path.exists(p):
                files.append(name)
            else:
                print(f"WARNING: missing {name}")

    bodies = []
    for f in files:
        p = os.path.join(md_dir, f)
        if not os.path.exists(p):
            print(f"WARNING: skipping missing {f}")
            continue
        with open(p) as fh:
            bodies.append(strip_front_matter(fh.read()))

    merged = "\n\n---\n\n".join(bodies)
    toc = build_toc(merged)

    src_name = os.path.basename(args.pdf)
    page_range = f"{args.start} to {args.end}" if args.start else ""
    total = args.total_pages or "124"

    out = []
    out.append(f"# {args.title or 'Course Document'}")
    out.append("")
    if args.section:
        out.append(f"**Section:** {args.section}")
    out.append(f"**Source File:** `{src_name}`")
    if page_range:
        out.append(f"**Page Range:** {page_range}")
    out.append(f"**Total Pages in source:** {total}")
    out.append("")
    out.append("## Table of Contents")
    out.append("")
    for i, (t, p) in enumerate(toc, 1):
        out.append(f"{i}. **{t}** … {p}")
    out.append("")
    out.append("---")
    out.append("")
    out.append(merged)
    out.append("")
    out.append("---")
    out.append("")
    out.append(f"**Source:** `{src_name}`" + (f" — pages {page_range}" if page_range else ""))
    out.append(
        "*Transcribed by vision from a scanned handwritten original; "
        "diagrams extracted to `extracted images and diagrams/`.*"
    )

    merged_path = os.path.join(md_dir, "_merged_build.md")
    with open(merged_path, "w") as fh:
        fh.write("\n".join(out))

    cmd = [
        "node", BUILD_JS,
        "--md", merged_path,
        "--pdf", os.path.abspath(args.out),
        "--title", args.title or "Course Document",
    ]
    print("Building PDF...")
    res = subprocess.run(cmd, cwd=os.path.dirname(os.path.dirname(HERE)))
    if res.returncode != 0:
        sys.exit(res.returncode)
    os.remove(merged_path)
    print("Done:", args.out)


if __name__ == "__main__":
    main()
