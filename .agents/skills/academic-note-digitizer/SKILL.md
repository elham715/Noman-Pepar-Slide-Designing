---
name: academic-note-digitizer
description: >-
  Master rules, multimodal vision workflow, diagram extraction, LaTeX chemical/mathematical
  transcription, and executive document design system for converting scanned or handwritten
  academic PDFs (CamScanner notes, university lectures, medical & science handouts) into
  structured, executive-grade Word (.docx) or PDF documents.
---

# Academic Note & PDF Digitizer System

This skill codifies the standard protocol for reading, extracting, and transcribing academic lecture notes, CamScanner PDFs, and scanned science documents into structured Markdown documents with extracted diagrams and LaTeX formulas.

**Authoritative design reference:** `302/Pancreatic Hormones (2).pdf` — the house style for every document produced by this skill. All layout, colour, typography and table rules below are derived from it.

---

## 1. Directory & File Architecture

For any target PDF folder (e.g., `302/`), always establish this standard directory structure:

```text
<course_or_topic_folder>/
├── <document_name>.pdf                  # Source PDF (scanned or handwritten)
├── extracted images and diagrams/       # High-resolution crops of structures, diagrams & charts
│   ├── page_001_nicotine.png
│   ├── page_001_adrenaline.png
│   └── page_005_mayers_reagent_reaction.png
└── texts of the pdf/                    # Sequenced transcription markdown documents
    ├── pages_001_to_005.md
    ├── pages_006_to_010.md
    └── ...
```

---

## 2. Chunking & Batching Protocol

* **Chunk Size:** Always transcribe in strict **5-page chunks** (e.g., `pages_001_to_005.md`, `pages_006_to_010.md`).
* **Why:** Scanned academic notes contain heavy density, complex chemical structures, and varied handwriting. Batching prevents hallucination, ensures zero skipped diagrams, and allows high-fidelity visual QA.
* **Naming Convention:**
  * File: `pages_XXX_to_YYY.md` (3-digit zero-padded for clean alphabetical sorting).

---

## 3. High-Resolution Visual Extraction Workflow

Scanned CamScanner notes typically lack text streams (`get_text()` returns empty). The agent must use multimodal vision rendering.

### Step 1: Render Pages at 300 DPI
Use the bundled `scripts/render_pages.py` helper:
```bash
python3 scripts/render_pages.py --pdf notes.pdf --start 6 --end 10 --out_dir ./temp_renders
```

### Step 2: Locate Figures by VISION, Then Cut Precisely

> **CRITICAL RULE:** An automated pixel heuristic CANNOT reliably distinguish a
> chemical reaction scheme from cursive prose in a scanned handwritten note.
> Underlines, table rules and long cursive strokes all mimic reaction arrows.
> **The agent's vision decides WHERE a figure is.** The script only cuts pixels.

**Never eyeball a bounding box from a plain page render.** Instead:

1. **Render the page with a labeled coordinate grid** so positions are readable, not guessed:
   ```bash
   python3 scripts/crop_regions.py grid --pdf notes.pdf --page 12 --out /tmp/p12_grid.png
   ```
   The grid prints normalized coordinates (`0.1` … `0.9`) along the top and left
   edges. The agent reads the figure's position off the grid.

2. **Write the figure's box** as normalized `x0,y0,x1,y1` and crop it:
   ```bash
   python3 scripts/crop_regions.py crop --pdf notes.pdf --page 12 \
     --box 0.06,0.31,0.99,0.43 \
     --out "../extracted images and diagrams/page_012_amine_methylation.png"
   ```

3. **VERIFY the crop** by reading the output image. It must contain the complete
   figure — molecules, arrows, reagent labels, conditions — and **no prose
   lines**. If prose is bleeding in or the figure is clipped, adjust the box
   and re-cut. Never ship an unverified crop.

**What counts as a figure (crop these):**
* Multi-step reaction schemes with reaction arrows (`→`, `⇌`) and reagents above/below the arrow.
* Individual chemical structures drawn as ring systems / skeletal formulas.
* Mechanism diagrams, pathways, biosynthetic schemes, comparative side-by-side structures.
* Hand-drawn charts, tables-as-diagrams, or labelled arrows.

**What does NOT count (do NOT crop these):**
* Ordinary prose paragraphs, headings, bullet lists.
* Underlined words, table rules, page borders, the CamScanner logo/stamp.
* A bare formula written inline in a sentence with no structural drawing.

### Step 3: Crop All Diagrams, Reaction Schemes & Structures
* **Bounding Box:** Tight, but MUST include reagent labels above/below arrows,
  charges, and any condition text attached to the drawing.
* **Naming:** `page_<page_number>_<descriptor>.png` — e.g. `page_012_amine_methylation.png`.
  The page number is **mandatory** in the filename.
* **Clean up:** Delete intermediate full-page renders and grid images after cropping.

### Step 4: Batch Verification (when a batch has >3 figures)
Write a JSON spec and preview the boxes on the page before committing:
```bash
# spec.json:  [{"page":12,"box":[0.06,0.31,0.99,0.43],"name":"page_012_amine_methylation.png"}]
python3 scripts/crop_regions.py preview --pdf notes.pdf --spec spec.json --out /tmp/prev.png
python3 scripts/crop_regions.py batch  --pdf notes.pdf --spec spec.json --out_dir "../extracted images and diagrams"
```
Read the preview image and confirm every red box lands on a real figure.

---

## 4. Transcription & Typography Standards

### A. Chemical Formulas & Mathematics
Never write crude plain text for chemistry or math. Always use LaTeX:

1. **Inline Formulas:**
   * Use `$ \text{HgCl}_2 $`, `$ \text{KI} $`, `$ \text{K}_2[\text{HgI}_4] $`, `$ \text{H}_2\text{SO}_4 $`.
   * Keep chemical elemental symbols upright using `\text{...}`.
2. **Display / Block Reactions:**
   * Use `$$ ... $$` blocks:
     $$\text{HgCl}_2 + 2\text{KI} \longrightarrow \text{HgI}_2 \downarrow + 2\text{KCl}$$
     $$\text{HgI}_2 + 2\text{KI} \longrightarrow \text{K}_2[\text{HgI}_4]$$
3. **Arrows & Conditions:**
   * Forward reaction: `\longrightarrow` ($\longrightarrow$)
   * Equilibrium: `\rightleftharpoons` ($\rightleftharpoons$)
   * Precipitate: `\downarrow` ($\downarrow$)
   * Gas evolution: `\uparrow` ($\uparrow$)
   * Catalysts / Heat: `\xrightarrow[\Delta]{\text{catalyst}}`

### B. Image Embedding & Side-by-Side Comparison
* Single structure:
  ```markdown
  ![Description](../extracted%20images%20and%20diagrams/page_005_mayers_reagent_reaction.png)
  ```
* Comparative structures (e.g., Page 1 isomers or functional families):
  Use Markdown tables to align structures side-by-side:
  ```markdown
  | Nicotine | Adrenaline | Thiamine |
  | :---: | :---: | :---: |
  | ![Nicotine](../extracted%20images%20and%20diagrams/page_001_nicotine.png) | ![Adrenaline](../extracted%20images%20and%20diagrams/page_001_adrenaline.png) | ![Thiamine](../extracted%20images%20and%20diagrams/page_001_thiamine.png) |
  | *Heterocyclic nitrogen* | *Aliphatic nitrogen* | *Vitamin B1 (non-alkaloid)* |
  ```

### C. Academic Clarifications & Correction of Handwriting
Handwritten notes often contain informal student shorthand or phonetic misspellings:
* Preserved Intent: Clarify the formal scientific term while indicating the student's handwritten wording (e.g., "*Terpenoids (noted as Tarpinoids)*", "*Flavonoids (noted as Phlabonoids)*", "*amino acid (abbreviated as aa)*").
* Organize cluttered margin notes into structured sub-bullets under the relevant topic.

---

## 5. DOCUMENT DESIGN SYSTEM — "Academic Executive"

> Derived from `302/Pancreatic Hormones (2).pdf`. Every document produced by this
> skill MUST follow these rules so all course folders look like one publication.

### 5.1 Colour Palette (exact hex)

| Role | Hex | Used for |
|---|---|---|
| **Primary Red** | `#C00000` | Document title, major section headings (H1/H2), table header text, emphasis |
| **Accent Blue** | `#2E74B5` | Sub-headings, "Table of Contents" label, inline accent labels, figure captions |
| **Accent Orange** | `#C45911` / `#C55A11` | Numbered steps ("Step 1:", "Step 2:"), procedural sub-labels |
| **Body Black** | `#000000` | All body text, bullet text |
| **Muted Grey** | `#424244` | Footnotes, source lines, minor annotations |
| **Table Head Fill** | `#F2F2F2` | Table header row background |
| **Table Border** | `#BFBFBF` | Table grid lines |

**Colour discipline:**
* Red is for *structure* (title + section headings) — never for inline body emphasis.
* Blue is for *navigation* (sub-headings, TOC, captions).
* Orange is for *sequence* (Step 1/2/3, ordered procedures).
* Inline emphasis inside a sentence is **bold black**, never coloured.

### 5.2 Typography

| Element | Size | Weight | Colour |
|---|---|---|---|
| Document Title (H1) | 20 pt | Bold | Red `#C00000`, centred, uppercase |
| "Table of Contents" label | 16 pt | Bold | Blue `#2E74B5`, centred |
| Section Heading (H2) | 16 pt | Bold | Red `#C00000`, left |
| Sub-heading (H3) | 12 pt | Bold | Red `#C00000`, left |
| Minor label (H4) | 11 pt | Bold | Blue `#2E74B5` |
| Body text | 12 pt | Regular | Black |
| Bullet / list text | 12 pt | Regular | Black |
| Table body | 10–11 pt | Regular | Black |
| Table header | 11 pt | Bold | Red `#C00000` on `#F2F2F2` |
| Footnote / source | 8–9 pt | Regular | Grey `#424244` |

* **Font family:** Arial (Regular / Bold / Italic) for everything; Calibri only for
  mathematical spans; Cambria Math for equations.
* **Line spacing:** generous — roughly 1.15–1.4×. White space is a feature.
* **Margins:** ~100 pt left/right on A4 (595 × 842 pt). Content never bleeds to the edge.
* **Bullet glyph:** standard solid disc `•`, with a space before the bold lead-in phrase.

### 5.3 Section Hierarchy

```text
# DOCUMENT TITLE IN UPPERCASE          ← 20pt Bold Red, centred
## Table of Contents                   ← 16pt Bold Blue, centred
## Section Heading                     ← 16pt Bold Red, left
### Sub-heading                        ← 12pt Bold Red, left
#### Minor Label                       ← 11pt Bold Blue
• Bullet with **bold lead-in phrase** then regular continuation
• **Bold lead-in phrase.** Sentence continues in regular weight.
```

**Bullet writing rule (from the reference document):** every bullet opens with a
**bold phrase** that carries the key term, then the rest of the sentence in
regular weight. Example:

> • **Mixed Gland = Exocrine + Endocrine**
> • Long, slender organ, most of which is **located posterior to the bottom half of the stomach**

### 5.4 Body & Emphasis Rules

* **Bold** marks the scientifically load-bearing terms: names, counts, locations,
  key definitions, drugs, cell types, quantities.
* Use **bold sparingly** — roughly 1–2 bold spans per bullet, never a whole sentence.
* Chemical symbols inside prose are written with LaTeX inline math, e.g. $\text{Zn}^{2+}$,
  $\text{Ca}^{2+}$, $\text{HCO}_3^-$, $\text{PaCO}_2$. Unicode superscripts are
  acceptable for simple ions ($\text{Zn}^{2+}$ as `Zn²⁺` is used in the reference).
* Numbers with units get a space: `200 – 250 units`, `300 – 350 nm`, `3 %`, `1 g`.
  Use an en-dash `–` (with spaces) for numeric ranges, matching the reference.

### 5.5 Numbered Steps (Orange)

Procedural or staged content uses orange step labels, left-aligned, no bullet:

```markdown
**Step 1: Glucose rises**

Plasma glucose increases because of –
```

Use bold for the step label so it still survives a plain-Markdown render.

### 5.6 Tables

* Header row: bold **red** text on a light grey (`#F2F2F2`) fill.
* Thin grey (`#BFBFBF`) grid borders.
* Cells left-aligned; numeric columns may be centred.
* Markdown source:

```markdown
| Cells | Amount | Secrete |
|---|---|---|
| α cell | ~ 20 % | Glucagon |
| β cell | ~ 75 % | Insulin |
```

* **Wide comparison tables** (structures, properties, classes) are a signature
  element of the reference — use them liberally to replace long bullet runs.

### 5.7 Figures

* Every figure is embedded **directly beneath the topic it illustrates**, never
  in a separate gallery at the end.
* Always carry a **caption** under the figure, in italic, prefixed with a bold
  label and figure number, mirroring the reference's `**Fig. 32.12**` style:
  ```markdown
  ![Mayer's Reagent Complex Formation](../extracted%20images%20and%20diagrams/page_005_mayers_reagent_reaction.png)

  **Fig. 5.1** Mayer's reagent reacting with an alkaloid to form the cream-coloured
  potassium-alkaloid coordination complex.
  ```
* Captions are explanatory — one sentence on *what the figure shows*, not just a
  restatement of the filename.

### 5.8 Footnotes & Source Lines

Use a superscript marker and a grey footnote line at the end of the page section:

```markdown
<sup>1</sup> SNARE¹ proteins are specialised membrane proteins that help vesicles dock and fuse with the cell membrane.

---

**Source:** `302 final note - roja 71.pdf`, pages 6–10
```

### 5.9 Document Front Matter

The first chunk of a document opens with a title block and a table of contents:

```markdown
# 302: BIOCHEMISTRY OF NATURAL PRODUCTS

**Source File:** `302 final note - roja 71.pdf`
**Course Section:** 302 — Biochemistry of Natural Products
**Total Pages:** 124

## Table of Contents

1. **Alkaloids** — definition, occurrence, biological functions, classification, identification … 6
2. **Antibiotics** … 45
3. **Terpenoids** *(noted as Tarpinoids)* … 62
4. **Steroids** … 78
5. **Flavonoids** *(noted as Phlabonoids)* … 92
6. **Spectroscopy** — UV, IR, Mass, NMR … 101
```

Numbered TOC entries with bold titles and dot leaders to page numbers.

### 5.10 Section Ending

Each 5-page chunk file ends with a source line so the provenance is always clear:

```markdown
---

**Source:** `302 final note - roja 71.pdf` — pages 6 to 10
*Transcribed by vision from a scanned handwritten original; diagrams extracted to `extracted images and diagrams/`.*
```

---

## 6. BUILDING THE FINAL DOCUMENT

> The Markdown chunks are the working format. The **deliverable is a styled
> document** — Word (`.docx`) or PDF. Never hand over a raw `.md` file as the
> finished document.

Two interchangeable output paths, both driven by the same Markdown chunks
and both applying the identical **Document Design System** (§5):

| Path | Assembler | Renderer | Math | Best for |
|---|---|---|---|---|
| **Word (`.docx`)** | `scripts/build_document_docx.py` | `scripts/build_docx.py` | OMML — native, editable Word equations | Editing, collaboration, printing from Word |
| **PDF** | `scripts/build_document.py` | `scripts/build_pdf.js` | MathJax 3 SVG | Sharing, archiving, fixed layout |

### 6.1 Word (`.docx`) — the primary deliverable

#### 6.1.1 Tooling

| Requirement | Detail |
|---|---|
| Assembler | `scripts/build_document_docx.py` — merges 5-page chunks into one document with a generated TOC |
| Renderer | `scripts/build_docx.py` — Markdown → styled Word document via `python-docx` |
| Math | `scripts/latex_omml.py` — LaTeX → Office MathML (OMML), so equations are **native, editable Word objects** |
| Python dep | `python-docx` (`pip install python-docx`) |

#### 6.1.2 Build a Document from a Page Range

```bash
cd "302/texts of the pdf"

python3 ../../.agents/skills/academic-note-digitizer/scripts/build_document_docx.py \
  --pdf "../../302 final note - roja 71.pdf" \
  --md_dir . \
  --out "../302 Spectroscopy - Pages 46 to 80.docx" \
  --start 46 --end 80 \
  --title "302: BIOCHEMISTRY OF NATURAL PRODUCTS" \
  --section "Spectroscopy — UV, IR, Mass Spectrometry and NMR" \
  --total_pages 124
```

The assembler:
1. Strips the title block / TOC / source footer from each chunk.
2. Concatenates the bodies with `---` separators.
3. Derives a Table of Contents from the `###` headings, tracking the current
   `## Page N` so every entry gets a real page number, and strips inline
   markdown markers from the entry text.
4. Writes a temporary merged Markdown, then calls `build_docx.py`.
5. Deletes the temporary file.

> **Path note:** `--out` is resolved relative to the **current working
> directory**, not to `--md_dir`. From inside `texts of the pdf/`, use
> `--out "../<file>.docx"` to land the file in the course folder. Getting
> this wrong silently scatters files into the parent directory.

#### 6.1.3 Output Options

| Flag | Effect |
|---|---|
| `--no-page-numbers` | Drops the `## Page N` headings and the rule that follows each one, so the body reads as a continuous lecture text. The TOC keeps its real source page numbers (the TOC is derived *before* the markers are stripped). |
| `--no-source` | Drops the `**Source File:**` / `**Page Range:**` / `**Total Pages in source:**` metadata block and the closing `**Source:**` provenance footer. Use it when the finished document should not advertise which scan it came from. |

Both flags are independent — combine them to get a document that is purely
the lecture content:

```bash
python3 scripts/build_document_docx.py --pdf src.pdf --md_dir . --out out.docx \
  --start 46 --end 80 --title "302: BIOCHEMISTRY OF NATURAL PRODUCTS" \
  --section "Spectroscopy — UV, IR, Mass Spectrometry and NMR" \
  --total_pages 124 --no-page-numbers --no-source
```

#### 6.1.4 Build from an Explicit File List

```bash
python3 scripts/build_document_docx.py --pdf src.pdf --out out.docx \
  --files pages_046_to_050.md pages_051_to_055.md ...
```

#### 6.1.5 Render a Single Markdown File

```bash
python3 scripts/build_docx.py --md doc.md --out doc.docx --title "Document Title"
```

#### 6.1.6 What the Word Output Gives You

| Feature | Implementation |
|---|---|
| Title | 19 pt Arial Bold, red `#C00000`, centred, uppercase |
| Section heading (H2) | 13.6 pt bold red with a red bottom rule |
| Sub-heading (H3) | 11.3 pt bold red |
| Minor label (H4) | 10.5 pt bold blue `#2E74B5` |
| Body | Arial 10.2 pt, justified, 1.28 line spacing |
| Tables | `Table Grid` + explicit `#BFBFBF` borders, header red on `#F2F2F2`, proportional column widths |
| Equations | OMML — clickable and editable in Word's equation editor |
| Figures | Centred, 15 cm wide, followed by the bold numbered caption |
| Page numbers | Centred `PAGE` field in the footer |
| Page setup | A4, 2.2 cm side/top margins, 1.9 cm bottom |

#### 6.1.7 LaTeX → OMML Coverage

`latex_omml.py` supports the subset the notes actually use:

* Sub/superscripts, including the combined `m:sSubSup` form.
* `\frac`, `\dfrac`, `\tfrac`, `\binom`, `\sqrt`.
* `\text{}`, `\mathrm{}` — upright chemical text.
* Greek letters, arrows, operators, `\therefore`, `\circ`, `\checkmark`.
* `\overset{}` / `\underset{}` — used for the carbonyl and charge notation.
* `\xrightarrow[below]{above}` — rendered as an arrow with stacked labels.
* `\left( \right)`, `\quad`, `\qquad`.
* Operator names kept upright: `\log`, `\ln`, `\sin`, `\max`, …

An **orphan script** (a superscript with no preceding base, e.g. `$^{1}\text{H}$`
for an isotope) is attached to the element that *follows* it, so the isotope
number becomes a true superscript of the atom rather than a superscript of
nothing.

### 6.2 PDF

#### 6.2.1 Tooling

| Requirement | Detail |
|---|---|
| Renderer | `scripts/build_pdf.js` — Markdown → styled HTML → MathJax → headless Chrome → A4 PDF |
| Assembler | `scripts/build_document.py` — merges 5-page chunks into one document with a generated TOC |
| Math | MathJax 3 (CDN), SVG output — renders `$$...$$` and `$...$` LaTeX |
| Browser | Google Chrome at `/Applications/Google Chrome.app/Contents/MacOS/Google Chrome` |
| Node dep | `puppeteer-core` (npm, dev-time only — not part of the document) |

#### 6.2.2 Build a Document from a Page Range

```bash
cd "302/texts of the pdf"

python3 ../../.agents/skills/academic-note-digitizer/scripts/build_document.py \
  --pdf "../../302 final note - roja 71.pdf" \
  --md_dir . \
  --out "../../302/302 Spectroscopy - Pages 46 to 80.pdf" \
  --start 46 --end 80 \
  --title "302: BIOCHEMISTRY OF NATURAL PRODUCTS" \
  --section "Spectroscopy — UV, IR, Mass and NMR" \
  --total_pages 124
```

#### 6.2.3 Build from an Explicit File List

```bash
python3 scripts/build_document.py --pdf src.pdf --out out.pdf \
  --files pages_046_to_050.md pages_051_to_055.md ...
```

#### 6.2.4 Render a Single Markdown File

```bash
node scripts/build_pdf.js --md doc.md --pdf out.pdf --title "Document Title"
```

### 6.3 The Rendered Output Must Match

* Title in uppercase red, centred.
* Metadata block (`**Source File:**`, `**Page Range:**`) directly under it —
  one line per item, never merged into a single run-on paragraph.
* Table of Contents with bold entries and dot leaders to page numbers.
* Red section headings with a red rule underneath.
* Bullets with bold lead-in phrases.
* Tables with red-on-grey headers and borders that fit inside the margins.
* **All LaTeX rendered as typeset math** — never raw `$$\lambda_{\max}...$$`.
* Figures centred, scaled to fit, each with its bold numbered caption.
* Page number centred in the footer.

### 6.4 Verifying the Build

#### 6.4.1 Word (`.docx`)

Inspect the package directly — this catches LaTeX leakage, missing images and
malformed equations without needing Word installed:

```bash
python3 - <<'PY'
import zipfile, re
z = zipfile.ZipFile('out.docx')
doc = z.read('word/document.xml').decode('utf-8')
print('images   :', len([n for n in z.namelist() if n.startswith('word/media/')]))
print('oMath    :', doc.count('<m:oMath'))
print('tables   :', doc.count('<w:tbl>'))
print('raw $    :', doc.count('$'))
print('latex    :', len(re.findall(r'\\text\{|\\frac|\\longrightarrow', doc)))
PY
```

Expected: `raw $` and `latex` both **0**, `oMath` in the hundreds for a
chemistry document, and a non-zero image count.

Then render a visual preview with QuickLook and read the image:

```bash
qlmanage -t -s 1400 -o /tmp/qlprev out.docx
```

Confirm: title is red and centred, headings are red with rules, table headers
are red-on-grey, figures are present and not stretched, equations are typeset.

#### 6.4.2 PDF

Always open the generated PDF and read pages back:

```bash
python3 -c "
import fitz
d = fitz.open('out.pdf')
print('pages:', len(d))
d[0].get_pixmap(dpi=90).save('/tmp/v1.png')   # cover / TOC
d[len(d)//2].get_pixmap(dpi=90).save('/tmp/v2.png')  # body with math + figures
"
```

Then read `/tmp/v1.png` and `/tmp/v2.png` with the Read tool and confirm:
* Math is typeset, not raw LaTeX.
* Images are present and legible, not stretched or clipped.
* Tables fit inside the margins.
* No orphaned headings at the foot of a page.

### 6.5 Common Build Failures

| Symptom | Cause | Fix |
|---|---|---|
| Raw `$$...$$` visible in PDF | Display-math branch not matching | Ensure `$$` delimiters are stripped as `slice(2,-2)` |
| Math inline but not centred (PDF) | Missing `.math-block` class | Wrap display math in `<div class="math-block">` |
| Images missing | Relative path not resolved against the `.md` location | `path.resolve(path.dirname(mdPath), decodeURIComponent(src))` (PDF) / `os.path.normpath(os.path.join(md_base, urllib.parse.unquote(src)))` (DOCX) |
| Two page numbers (PDF) | Both `@page` CSS and Chrome footer drawing one | Remove the `@page @bottom-center` rule from CSS |
| Chrome not found | Wrong executable path | Hard-code `/Applications/Google Chrome.app/Contents/MacOS/Google Chrome` |
| Metadata merged into one run-on line | Front-matter lines joined into a single paragraph | Emit each `**Label:** value` line as its own paragraph |
| Table columns cramped | Word re-flows columns unless the layout is fixed | Set `w:tblLayout` to `fixed` and give every `w:gridCol` / `w:tcW` an explicit width |
| Table columns ignore the width | `tblGrid` missing or stale | Rebuild `w:tblGrid` from the computed widths, then apply `w:tcW` per cell |
| Literal `**` in a TOC entry | Heading text carried inline markdown | Strip `**`, `*`, `` ` `` and `$` from TOC entry titles |
| Output landed in the wrong folder | `--out` is relative to the CWD, not `--md_dir` | From `texts of the pdf/`, use `--out "../<file>.docx"` |
| Subscript with no base in the equation | Base character sat outside the `$…$` span | Move the base inside the math span, e.g. `$\text{CH}_2$` not `CH$_2$` |
| An unknown LaTeX macro vanishes silently | The OMML converter drops unrecognised commands | Add the command to `SYMBOLS`, `OPERATOR_NAMES` or `TEXT_COMMANDS` in `latex_omml.py` |

---

## 7. Execution Checklist for Each Batch

1. [ ] Check the target 5-page range in the PDF.
2. [ ] Render the 5 pages to 300 DPI images.
3. [ ] Read every page with the vision model — transcribe ALL handwriting, including margin notes.
4. [ ] Scan for all diagrams, reaction schemes, mechanisms, and chemical structures.
5. [ ] Crop and save each graphic to `<folder>/extracted images and diagrams/`.
6. [ ] Transcribe every page with clear `## Page X` headings, bullet points, and LaTeX equations.
7. [ ] Apply the **Document Design System** (§5): red/blue/orange hierarchy, bold lead-in bullets, orange step labels, red-on-grey table headers.
8. [ ] Embed the cropped graphics directly under their corresponding topics, each with a **bold numbered caption**.
9. [ ] Remove temporary full-page renders to conserve disk space.
10. [ ] Deliver the clean `pages_XXX_to_YYY.md` file.
11. [ ] When a page range is complete, **build the document** (§6) — `.docx` via
    `build_document_docx.py`, `.pdf` via `build_document.py` — and **verify it**
    by inspecting the package / rendering pages back.

---

## 8. Quick Reference — All Scripts

| Script | Purpose | Command |
|---|---|---|
| `render_pages.py` | Render PDF page ranges to PNG at a given DPI | `python3 scripts/render_pages.py --pdf src.pdf --start 1 --end 5 --out_dir ./tmp` |
| `crop_regions.py grid` | Render a page with a labelled coordinate grid | `python3 scripts/crop_regions.py grid --pdf src.pdf --page 12 --out /tmp/g.png` |
| `crop_regions.py crop` | Cut one figure using a normalized box | `python3 scripts/crop_regions.py crop --pdf src.pdf --page 12 --box 0.06,0.31,0.99,0.43 --out out.png` |
| `crop_regions.py preview` | Draw candidate boxes onto the page for checking | `python3 scripts/crop_regions.py preview --pdf src.pdf --spec spec.json --out /tmp/p.png` |
| `crop_regions.py batch` | Cut every region in a JSON spec | `python3 scripts/crop_regions.py batch --pdf src.pdf --spec spec.json --out_dir "extracted images and diagrams"` |
| `latex_omml.py` | LaTeX → Office MathML (used by the DOCX renderer) | `python3 scripts/latex_omml.py '\text{H}_2\text{O}'` |
| `build_docx.py` | Markdown → styled Word document | `python3 scripts/build_docx.py --md doc.md --out doc.docx` |
| `build_document_docx.py` | Merge chunks → styled Word document with TOC | `python3 scripts/build_document_docx.py --pdf src.pdf --md_dir . --out out.docx --start 1 --end 45` |
| `build_pdf.js` | Markdown → styled PDF (MathJax + headless Chrome) | `node scripts/build_pdf.js --md doc.md --pdf out.pdf` |
| `build_document.py` | Merge chunks → styled PDF with TOC | `python3 scripts/build_document.py --pdf src.pdf --md_dir . --out out.pdf --start 1 --end 45` |

