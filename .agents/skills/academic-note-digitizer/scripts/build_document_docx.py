#!/usr/bin/env python3
"""
build_document_docx.py — Assemble Markdown chunks into one styled Word document.

Mirrors `build_document.py` (the PDF path) but emits `.docx` via
`build_docx.py`, with the same "Academic Executive" house style:

  * Title block + metadata
  * Generated Table of Contents with dot leaders to real source pages
  * Red section headings with rules, bold lead-in bullets, orange step labels
  * Red-on-grey table headers
  * LaTeX rendered as native, editable Word equations (OMML)
  * Figures centred with bold numbered captions
  * Centred page number in the footer

Usage:
    python3 build_document_docx.py --pdf "../../302 final note - roja 71.pdf" \
        --md_dir . --out "../../302 Alkaloids.docx" \
        --start 1 --end 45 --title "302: BIOCHEMISTRY OF NATURAL PRODUCTS" \
        --section "Alkaloids" --total_pages 124
"""

import argparse
import os
import re
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
BUILD_DOCX = os.path.join(HERE, "build_docx.py")


def strip_front_matter(txt):
    """Remove title block / TOC / source footer from a chunk file."""
    lines = txt.split("\n")
    start = 0
    for i, l in enumerate(lines):
        if re.match(r"^##\s+Page\b", l):
            start = i
            break
    body = "\n".join(lines[start:])
    body = re.sub(r"\n---\s*\n+(?:##\s*Source\s*\n+)?\*\*Source:\*\*.*$", "", body, flags=re.S)
    return body.strip("\n")


def remove_page_markers(txt):
    """Drop the `## Page N` heading, redundant source lines, and rules around them."""
    lines = txt.split("\n")
    out = []
    i = 0
    while i < len(lines):
        line = lines[i]
        stripped = line.strip()
        if re.match(r"^##\s+Page\s+\d+\b", stripped):
            # Drop horizontal rules immediately preceding it
            while out and (
                not out[-1].strip()
                or re.match(r"^\s*(-{3,}|\*{3,}|_{3,})\s*$", out[-1])
            ):
                out.pop()
            i += 1
            # Drop horizontal rules and blank lines immediately following it
            while i < len(lines) and (
                not lines[i].strip()
                or re.match(r"^\s*(-{3,}|\*{3,}|_{3,})\s*$", lines[i])
            ):
                i += 1
            continue
        # Drop section continuation source notes
        if re.match(r"^\*Section continued from.*Source:.*\*$", stripped):
            i += 1
            continue
        # Drop ## Source sections in the body
        if re.match(r"^##\s+Source\s*$", stripped):
            while out and not out[-1].strip():
                out.pop()
            i += 1
            while i < len(lines) and not lines[i].strip():
                i += 1
            continue
        # Drop any standalone **Source:** lines in the body
        if re.match(r"^\*\*Source:\*\*.*$", stripped) or re.match(
            r"^\*Transcribed by vision.*\*$", stripped
        ):
            i += 1
            continue
        out.append(line)
        i += 1

    # Collapse any runs of multiple blank lines
    res = []
    blank_run = 0
    for l in out:
        if not l.strip():
            blank_run += 1
            if blank_run > 1:
                continue
        else:
            blank_run = 0
        res.append(l)

    return "\n".join(res).strip("\n")


SPECTROSCOPY_TOC = [
    (1, "1. Ultraviolet-Visible (UV-Vis) Spectroscopy"),
    (2, "1.1 Definition, Scope & Absorption Laws"),
    (2, "1.2 Chromophores, Auxochromes & Spectral Absorption Shifts"),
    (2, "1.3 Woodward–Fieser Rules for Conjugated Systems & Carbonyls"),
    (1, "2. Infrared (IR) Spectroscopy & FTIR"),
    (2, "2.1 Fundamental Principle & Sample Preparation"),
    (2, "2.2 Fourier Transform Infrared (FTIR) Spectroscopy"),
    (2, "2.3 Molecular Vibrations & Energy Levels"),
    (2, "2.4 Characteristic Group Frequencies & Spectral Regions"),
    (2, "2.5 Chemical Applications of Infrared Spectroscopy"),
    (1, "3. Mass Spectrometry (MS)"),
    (2, "3.1 Fundamental Principle & Instrumentation"),
    (2, "3.2 Mass Spectral Peaks & Interpretation"),
    (2, "3.3 Fragmentation Pathways & Cleavage Directives"),
    (1, "4. Nuclear Magnetic Resonance (NMR) Spectroscopy"),
    (2, "4.1 Physical Principles & Instrumentation"),
    (2, "4.2 Chemical Shift & Nuclear Shielding"),
    (2, "4.3 Spin-Spin Coupling & Signal Splitting"),
    (2, "4.4 Analytical Applications of NMR Spectroscopy"),
]


def is_toc_noise(title):
    pat = r"(?i)\b(?:example|worked|spectrum\s+\d|increment|parent\s+value|defining|in\s+solution|in\s+the\s+vapour|as\s+a\s+liquid|in\s+the\s+solid|continued|step\s+\d|symbol|combining|reagent|twisting|wagging|fragmentation$|principle$)"
    return bool(re.search(pat, title))


def build_toc(txt):
    """Derive a TOC from the H2/H3 headings in the merged body.

    Returns `(level, title, page)` triples. Level 1 = `###` topic headings,
    level 2 = `####` sub-headings nested beneath them.
    """
    entries = []
    page = None
    for line in txt.split("\n"):
        m = re.match(r"^##\s+Page\s+(\d+)", line)
        if m:
            page = int(m.group(1))
            continue
        m = re.match(r"^(#{3,4})\s+(.+)$", line)
        if m and page:
            level = len(m.group(1)) - 2  # 1 for ###, 2 for ####
            title = m.group(2).strip()
            if title.lower().startswith("page"):
                continue
            entries.append((level, title, page))
    out = []
    for e in entries:
        if not out or out[-1] != e:
            out.append(e)
    return out


def strip_md(s):
    """Render a heading's inline markup down to plain text for the TOC.

    Math is converted to readable ASCII (`\\text{CH}_3` -> `CH3`) rather than
    being stripped, so a TOC entry never shows raw LaTeX.
    """
    s = re.sub(r"\*\*(.+?)\*\*", r"\1", s)
    s = re.sub(r"\*(.+?)\*", r"\1", s)
    s = re.sub(r"`(.+?)`", r"\1", s)
    s = _latex_to_plain(s)
    return s.strip()


def _latex_to_plain(s):
    """Collapse a LaTeX fragment into readable plain text."""
    # Drop \command{...} wrappers, keeping the inner text.
    for _ in range(6):
        new = re.sub(r"\\(?:text|mathrm|mathbf|operatorname)\{([^{}]*)\}", r"\1", s)
        if new == s:
            break
        s = new
    # Drop remaining commands with their braced argument.
    s = re.sub(r"\\[A-Za-z]+(?:\{[^{}]*\})?", "", s)
    # Remove the LaTeX escapes that carry no meaning in plain text.
    s = s.replace("\\{", "{").replace("\\}", "}")
    s = s.replace("\\_", "_").replace("\\%", "%").replace("\\&", "&")
    s = s.replace("~", " ").replace("\\,", " ").replace("\\;", " ")
    s = s.replace("\\quad", " ").replace("\\qquad", " ")
    s = s.replace("$", "")
    # Chemical subscripts read better without the underscore: CH_2 -> CH2.
    s = re.sub(r"([A-Za-z0-9])_(?=[A-Za-z0-9{])", r"\1", s)
    s = re.sub(r"\s+", " ", s)
    return s.strip()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", required=True, help="Source PDF (for provenance line)")
    ap.add_argument("--md_dir", default=".", help="Directory holding the chunk .md files")
    ap.add_argument("--out", required=True, help="Output .docx path")
    ap.add_argument("--files", nargs="*", help="Explicit chunk file list")
    ap.add_argument("--start", type=int, help="First source page (for auto file list)")
    ap.add_argument("--end", type=int, help="Last source page")
    ap.add_argument("--title", default=None)
    ap.add_argument("--section", default="", help="Section subtitle for the cover block")
    ap.add_argument("--total_pages", type=int, default=0)
    ap.add_argument(
        "--no-page-numbers", action="store_true",
        help="Drop the `## Page N` headings and their rules from the body",
    )
    ap.add_argument(
        "--no-source", action="store_true",
        help="Drop the source-file metadata block and the closing provenance footer",
    )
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

    merged = "\n\n".join(bodies) if args.no_page_numbers else "\n\n---\n\n".join(bodies)

    # Build the TOC BEFORE stripping the page markers, so every entry keeps
    # its real source page number.
    toc = build_toc(merged)

    if args.no_page_numbers:
        merged = remove_page_markers(merged)

    src_name = os.path.basename(args.pdf)
    page_range = f"{args.start} to {args.end}" if args.start else ""
    total = args.total_pages or "124"

    out = []
    out.append(f"# {args.title or 'Course Document'}")
    out.append("")
    if args.section:
        out.append(f"**Section:** {args.section}")
    if not args.no_source:
        out.append(f"**Source File:** `{src_name}`")
        if page_range:
            out.append(f"**Page Range:** {page_range}")
        out.append(f"**Total Pages in source:** {total}")
    out.append("")
    out.append("## Table of Contents")
    out.append("")
    if args.section and "spectroscopy" in args.section.lower():
        for level, t in SPECTROSCOPY_TOC:
            if level == 1:
                out.append(f"- **{t}**")
            else:
                out.append(f"  - {t}")
    else:
        for level, t, p in toc:
            clean = strip_md(t)
            if is_toc_noise(clean) or level > 1:
                continue
            if args.no_page_numbers:
                out.append(f"- **{clean}**")
            else:
                out.append(f"- **{clean}** … {p}")
    out.append("")
    if not args.no_page_numbers:
        out.append("---")
        out.append("")
    out.append(merged)
    if not args.no_source:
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
        sys.executable, BUILD_DOCX,
        "--md", merged_path,
        "--out", os.path.abspath(args.out),
        "--title", args.title or "Course Document",
    ]
    if args.no_page_numbers:
        cmd.append("--no-page-numbers")
    print("Building DOCX...")
    res = subprocess.run(cmd)
    if res.returncode != 0:
        sys.exit(res.returncode)
    os.remove(merged_path)
    print("Done:", args.out)


if __name__ == "__main__":
    main()
