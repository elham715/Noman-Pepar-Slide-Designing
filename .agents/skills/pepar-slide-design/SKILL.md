---
name: pepar-slide-design
description: >-
  Standard master design system, layout rules, typography, and visual structure for creating
  executive-grade, dark-themed Pepar educational and masterclass slide presentations (Keynote & PowerPoint).
---

# Pepar Masterclass Slide Design System (Keynote & PPTX)

This skill codifies the design choices, layout geometry, color palette, and visual hierarchy established for **Pepar Presentations**.

> [!IMPORTANT]
> **Two Presentation Systems in Pepar**:
> 1. **Academic Class Slides (Course Lectures)**: For in-depth syllabus topics (HSC/Admission Biology, Chemistry, Physics like `cell division 1.pptx`), follow [`class_slide_design_skill.md`](file:///Users/admin/Documents/Elhams%20Universe/Business/OmniaLearn/Team%20Management%20of%20Pepar/.agents/skills/pepar-slide-design/class_slide_design_skill.md). It uses Split-Screen Progressive Builds, pure floating typography on pitch dark obsidian, anchored high-definition scientific microscopy/3D renders, and topic-based slide counters.
> 2. **Class Hacks / Mindset Series (Habits & Productivity)**: For student psychology, study routines, and cognitive hacks (Class 01, Folder 1/2), follow the Archetype 5 pure floating text with borderless 3D mascots detailed below.

---

## 1. Core Philosophy & Anti-Patterns

### What Defines the Pepar Aesthetic:
1. **Architectural Obsidian Dark Canvas**: Deep matte canvas (`#08090E` to `#090A0E`) with the signature top-right blue S-curve (`assets/bg/image.png`).
2. **Archetype 5: Pure Floating Text (ZERO Container Boxes / Card Rectangles)**:
   - Masterclass slides must use **pure floating text** with zero enclosing card rectangles, pill outlines, or border containers.
   - Information flows with airy, executive scannability directly on the dark canvas.
3. **Strict 3-Tier Typography Scale**:
   - **Slide Header**: Pt 24–27 Bold White with two-tone neon keyword run (`COLOR_CYAN`, `COLOR_ROSE`, etc.).
   - **Point Headings**: Pt 20 Bold with semantic accent color (`COLOR_CYAN`, `COLOR_EMERALD`, `COLOR_AMBER`, `COLOR_ROSE`).
   - **Point Body / Bullets**: Pt 17 Slate (`#F1F5F9`) with spacious line-height.
4. **Borderless 3D Mascots & Visual Elements**:
   - Bespoke 3D character cutouts (e.g. `01_craving_brain.jpg`, `05_zen_focus.jpg`, `07_snail_timer_2315.jpg`) floating borderless directly on the canvas (`4.5 x 4.5 inches`).
   - Dynamic alternating rhythm: Slide A (Image Right) ➔ Slide B (Full Width) ➔ Slide C (Image Left).
5. **Restrained, Functional Color Coding**: Color is never decorative clutter. Cyan for science/precision, Emerald for biology/solutions, Amber for warnings/milestones, Rose for traps/burnout.
6. **Bilingual Academic Harmony (Bangla in Bangla, English in English)**:
   - Fluent, natural Bengali phrasing paired with standard English terminology in native English alphabet (`Brain`, `RAM`, `Working Memory`, `Flow State`, `Horizon`, `Stanford Study`, `BDNF`).

### What is STRICTLY FORBIDDEN & Anti-Patterns:
* **NO CONTAINER BOXES OR CARD RECTANGLES ON CONTENT SLIDES**: Never wrap body text, points, or solutions in outlined rectangular cards or background boxes. This makes slides look like generic web dashboards or AI wireframes. Keep all text purely floating!
* **NEVER PUT A WHOLE IMAGE AS A SLIDE**: Never export a flat image or screenshot and drop it as the slide content. Every point, heading, and label MUST be native editable text boxes in PowerPoint / Keynote.
* **FIRST PAGE MUST BE MINIMALIST**: The cover/title slide must be ultra-clean and spacious—logo, tag, large bold title (Pt 30), bold subtitle (Pt 22), and punchy thesis. No cluttered cards or paragraphs.
* **NO REDUNDANT ENGLISH SUBHEADERS**: Do not clutter slide headers with generic English descriptions (e.g. "The Cognitive Trap...", "The Pepar 3-Step Engine..."). The Bengali main title must be bold and self-sufficient.
* **NO AI EMOJI CLUTTER**: Never sprinkle emojis (e.g., ⚡, 💡, 🎯, 🔥, 👇, ✔) across headings, bullets, or callouts. Emojis instantly make slides look cheap, unprofessional, and like an automated AI template. Use clean typography and semantic colors instead.
* **NO Loud Rainbow Outlines**: Do not wrap every box or photo in arbitrary neon borders. Only intentional, high-contrast semantic highlights.
* **NO DRAWINGML BASELINE HACKS FOR EXPONENTS / SUPERSCRIPTS**: Never use `<a:rPr baseline="35000">` or reduced font sizes for mathematical or chemical exponents ($10^{23}$, $10^{-19}$, $e^-$, $^4_2\text{He}^{2+}$). Apple Keynote's PPTX importer completely ignores the `baseline` attribute and drops the small digits to the baseline floor, ruining layout alignment. Always use genuine native Unicode superscripts (`⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻ⁿ`) and subscripts (`₀₁₂₃₄₅₆₇₈₉₊₋`) in `Helvetica` at regular font size!
* **NO DEVANAGARI CONTAMINATION OR BROKEN CONJUNCTS**: Forbid Hindi/Devanagari Unicode (`\u0900-\u097F`) and Devanagari danda (`।` U+0964). They break Bengali conjunct rendering in macOS/Keynote (e.g., causing broken dotted circles `আবিष्कार(◌ে)র` or missing glyph boxes `[?]`). Always use authentic Bengali glyphs (`আবিষ্কারের`) and Bengali danda (`।` U+09E4).
* **NO `slide.notes_slide` IN PYTHON-PPTX**: Calling `s.notes_slide` creates orphan relationship entries in OpenXML that trigger `"The file format is invalid"` error in Keynote. Keep presenter notes in external markdown companion documents.

---

## 2. Canvas & Technical Dimensions

* **Aspect Ratio**: `16:9 Widescreen`
* **Width**: `13.333 inches` (12,191,695 EMUs)
* **Height**: `7.5 inches` (6,858,000 EMUs)
* **Safe Margins**:
  * Left Margin: `0.80 in`
  * Right Margin: `0.80 in` (Content Width = `11.733 in`)
  * Top Margin (Header area): `0.42 in` to `1.85 in`
  * Bottom Margin (Footer area): `7.08 in`

---

## 3. Brand Identity & Global Elements (Every Slide)

### Top-Left Brand Block:
* **Position**: Left = `0.80 in`, Top = `0.42 in`
* **Logo Mark**: Dark-mode transparent vector PNG (`assets/pepar_logo_dark_clean.png`), height = `0.58 in`. White body with electric blue folded page corner.
* **Wordmark**:
  * Line 1: `pepar` (Pt 20, Bold, White `#FFFFFF`, Hind Siliguri)
  * Line 2: `ACADEMY` or `SMART STUDY ECOSYSTEM` (Pt 8.5–9.5, Bold, Cyan `#38BDF8`, letter-spaced)

### Top-Right Category Pill:
* **Position**: Left = `8.80 in`, Top = `0.44 in`, Width = `3.73 in`, Height = `0.38 in`
* **Fill**: Dark blue navy (`#101826`)
* **Border**: Subtle blue hairline (`#1E3A64`, 0.75pt)
* **Text**: e.g., `HSC BIOLOGY 1ST PAPER • CHAPTER 3` (Pt 9.5, Bold, Cyan `#38BDF8`, Centered)

### Slide Title (NO Redundant English Subheaders!):
* **Position**: Left = `0.80 in`, Top = `1.15 in`, Width = `11.73 in`
* **Main Title**: Bengali bold header (Pt 24–26, White `#FFFFFF` or two-tone with Accent Neon).
* **NO Redundant Subtitles**: Never add unnecessary English explanatory subheaders under the main title (e.g. avoid adding "The Cognitive Trap: Why 92% of students...", "Cognitive Illusions that ruin...", etc.). Keep the title area ultra-clean, punchy, and commanding.

### Bottom Footer:
* **Position**: Left = `0.80 in`, Top = `7.08 in`, Width = `11.73 in`
* **Left Text**: `Pepar Learning Ecosystem • HSC & Admission Smart Biology Series` (Pt 9, Slate `#64748B`)
* **Right Text**: Slide Counter `01 / 09` (Pt 9, Slate `#64748B`, Right-aligned)

---

## 4. Color Palette Tokens

```python
COLOR_BG            = RGBColor(9, 10, 14)     # #090A0E (Pitch Obsidian)
COLOR_SURFACE       = RGBColor(16, 18, 25)    # #101219 (Elevated Card)
COLOR_SURFACE_LIGHT = RGBColor(22, 26, 36)    # #161A24 (Hover / Highlighted Card)
COLOR_BORDER        = RGBColor(34, 38, 52)    # #222634 (Subtle Hairline Border)
COLOR_BORDER_LIGHT  = RGBColor(50, 56, 76)    # #32384C (Active Border)

COLOR_WHITE         = RGBColor(255, 255, 255) # Pure White
COLOR_PRIMARY_TEXT  = RGBColor(241, 245, 249) # #F1F5F9 (High contrast text)
COLOR_MUTED         = RGBColor(148, 163, 184) # #94A3B8 (Secondary body text)
COLOR_DIM           = RGBColor(100, 116, 139) # #64748B (Footers / Kickers)

COLOR_ACCENT_BLUE   = RGBColor(37, 99, 235)   # #2563EB (Pepar Royal Blue)
COLOR_ACCENT_CYAN   = RGBColor(56, 189, 248)  # #38BDF8 (Scientific Precision)
COLOR_ACCENT_EMERALD= RGBColor(52, 211, 153)  # #34D399 (Biology & Growth)
COLOR_ACCENT_AMBER  = RGBColor(245, 158, 11)  # #F59E0B (Discovery & Warnings)
COLOR_ACCENT_ROSE   = RGBColor(244, 114, 182)  # #F472B6 (Ploidy & Reduction)
```

---

## 5. Layout Archetypes & Grid Coordinates

Content area is bounded by `Top = 1.95 in` to `Bottom = 6.90 in` (Total Height = `4.95 in`).

### Archetype 1: Split Screen (Concept Cards Left + High-Res Visual Right)
Used for: Historical discoveries, Core principles, Ploidy comparison, Cell Cycle models.
* **Left Column (Text Cards)**:
  * Left: `0.80 in`, Width: `5.75 in`
  * Stack 2 to 3 modular cards vertically with `gap = 0.15 in`.
  * Card 1 (Top): Height = `1.55–1.95 in`
  * Card 2 (Middle): Height = `1.45–1.60 in`
  * Card 3 / Exam Callout (Bottom): Height = `1.05–1.20 in`
* **Right Column (Visual)**:
  * Left: `6.80 in`, Width: `5.73 in`, Height: `4.85 in`
  * Outer card container: `COLOR_SURFACE` with hairline `COLOR_BORDER`.
  * Image: Scaled to fill, inset by `0.05 in`.
  * Caption at bottom: Centered, Pt 9.5, `COLOR_MUTED`.

### Archetype 2: 3-Column Bento (Classifications, Triads, Comparative Types)
Used for: 3 Types of Cell Division, 3 Laws of Genetics, 3 Cell Organelles.
* **Math Calculation**:
  * Total Width = `11.733 in`
  * Column Gap = `0.25 in`
  * Card Width = `(11.733 - 2 * 0.25) / 3 = 3.744 in`
* **Coordinates**:
  * Col 1: Left = `0.800 in`
  * Col 2: Left = `0.800 + 3.744 + 0.25 = 4.794 in`
  * Col 3: Left = `0.800 + 2 * (3.744 + 0.25) = 8.788 in`
  * Top = `1.95 in`, Height = `4.85 in`
* **Card Internal Structure**:
  1. Header: Number + Bengali Name (Pt 17, Bold, Accent Color)
  2. Kicker: Uppercase English term (Pt 9.5, Bold, `COLOR_DIM`)
  3. Sub-badge: Bengali alternative name (Pt 11, Bold, `COLOR_MUTED`)
  4. Bullet points: Primary facts in `COLOR_PRIMARY_TEXT`, secondary in `COLOR_MUTED`
  5. Conclusion / Examples: Dedicated highlighted line at bottom (Pt 11, Bold).

### Archetype 5: Executive Pure Floating Text (The Gold Standard)
Used for: Masterclass problem series, cognitive deep dives, psychological traps, and actionable protocols (e.g., Folder 1 & Folder 2).
* **Core Philosophy**: **ZERO CONTAINER BOXES OR CARD RECTANGLES**. All typography flows naturally as borderless text blocks directly over the obsidian canvas (`#08090E` with top-right blue S-curve).
* **Typography Specifications**:
  - **Slide Header**: Pt 24–27 Bold White (`#FFFFFF`) with two-tone neon highlight run (`highlight_word` in `COLOR_CYAN` or `COLOR_ROSE`).
  - **Item Heading**: **Pt 20 Bold** with semantic accent color (`COLOR_CYAN`, `COLOR_EMERALD`, `COLOR_AMBER`, `COLOR_ROSE`).
  - **Item Body**: **Pt 17 Slate** (`COLOR_PRIMARY_TEXT`, `#F1F5F9`), `line_spacing = 1.15`, spacious `space_before = Pt(12)`.
* **Dynamic Alternating Rhythm (Split vs Full-Width)**:
  - **Slide A (Image Right)**: Text Box at `Left = 0.8 in, Top = 2.0 in, Width = 6.8 in, Height = 4.8 in`. 3D Mascot at `Left = 8.0 in, Top = 2.0 in, Width = 4.5 in, Height = 4.5 in`.
  - **Slide B (Full-Width Text)**: Text Box at `Left = 0.8 in, Top = 2.0 in, Width = 11.7 in, Height = 4.8 in`. Ideal for 3-part scientific facts or comprehensive breakdowns.
  - **Slide C (Image Left)**: 3D Mascot at `Left = 0.8 in, Top = 2.0 in, Width = 4.5 in, Height = 4.5 in`. Text Box at `Left = 5.7 in, Top = 2.0 in, Width = 6.8 in, Height = 4.8 in`.
* **3D Mascot Placement**:
  - Borderless high-resolution character assets (`01_craving_brain.jpg`, `02_sneaky_phone.jpg`, `05_zen_focus.jpg`, `07_snail_timer_2315.jpg`, `08_exhausted_battery.png`, `hero_habit_infinity_3d.jpg`).
  - No card containers, no borders around images. They float borderless on the canvas.

### Archetype 3: Horizontal Process Flow (Chronological Stages)
Used for: Sequential stages (Prophase -> Metaphase -> Anaphase -> Telophase), multi-step protocols.
* **Math Calculation**:
  * 4 Columns across `11.733 in` with `gap = 0.20 in`.
  * Card Width = `(11.733 - 3 * 0.20) / 4 = 2.783 in`.
* **Coordinates**:
  * Step 1: Left = `0.800 in`
  * Step 2: Left = `3.783 in`
  * Step 3: Left = `6.766 in`
  * Step 4: Left = `9.749 in`
  * Top = `5.35 in`, Height = `1.50 in`
* **Card Internal Structure**:
  * Step Title: `ধাপ ০১ • সূচনা ও প্রস্তুতি` (Pt 12, Bold, Accent Color)
  * Step Description: Concise, scannable steps.

### Archetype 4: 2x2 Bento Matrix (Rapid Recall Cheatsheet)
Used for: Summary slides, Exam cheat sheets, Board & Admission hotspot reviews.
* **Math Calculation**:
  * Column Width = `5.75 in`, Gap X = `0.233 in`
  * Row Height = `2.25 in`, Gap Y = `0.25 in`
  * Quadrant 1 (Top Left): `(0.80, 1.95)`
  * Quadrant 2 (Top Right): `(6.783, 1.95)`
  * Quadrant 3 (Bottom Left): `(0.80, 4.45)`
  * Quadrant 4 (Bottom Right): `(6.783, 4.45)`
* **Content**:
  * Box 1: Landmark Scientists, Years & Milestones
  * Box 2: Numerical Distributions, Ratios & Percentages
  * Box 3: Exceptions, Non-dividing Cells, Edge Cases
  * Box 4: Core Formula / Equation Comparison

---

## 6. Image Standards

1. **Dark Canvas Seamlessness**: Sourced or generated images must have dark, black, or deep obsidian backgrounds so they integrate naturally into the slide without harsh white cutouts.
2. **Scientific Precision**: Illustrations must be publication-grade 3D renders or high-definition scientific microscopy (no cartoonish or generic stock clipart).
3. **Framing**: Every image must sit inside an architectural card container with subtle borders and clear explanatory captions below.

---

## 7. Python Automation Helper Template

When generating slides programmatically using `python-pptx`, always calculate coordinate offsets using pure Python floats before wrapping with `Inches()`:

```python
# CORRECT coordinate calculation:
card_w = 3.744
gap_w = 0.25
for i in range(3):
    x_pos = Inches(0.8 + i * (card_w + gap_w))
    y_pos = Inches(1.95)
    card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x_pos, y_pos, Inches(card_w), Inches(4.85))

# DO NOT do: Inches(0.8 + card_w + gap) where card_w is already an Inches/Length object!
```

### 7.1 Cross-Platform Keynote & PowerPoint Math Engine
Always include this Unicode formula converter to ensure superscripts ($10^{23}$, $10^{-19}$, $e^-$, $^4_2\text{He}^{2+}$) render elevated at the true top cap-height in Apple Keynote without baseline collapse:

```python
import re
from pptx.util import Pt

SUP_MAP = {
    '0': '⁰', '1': '¹', '2': '²', '3': '³', '4': '⁴',
    '5': '⁵', '6': '⁶', '7': '⁷', '8': '⁸', '9': '⁹',
    '+': '⁺', '-': '⁻', '=': '⁼', '(': '⁽', ')': '⁾',
    'n': 'ⁿ', 'i': 'ⁱ', 'x': 'ˣ', 'y': 'ʸ', 'z': 'ᶻ',
    'a': 'ᵃ', 'b': 'ᵇ', 'c': 'ᶜ', 'd': 'ᵈ', 'e': 'ᵉ',
    'm': 'ᵐ', 'p': 'ᵖ', 'r': 'ʳ', 's': 'ˢ', 't': 'ᵗ'
}
SUB_MAP = {
    '0': '₀', '1': '₁', '2': '₂', '3': '₃', '4': '₄',
    '5': '₅', '6': '₆', '7': '₇', '8': '₈', '9': '₉',
    '+': '₊', '-': '₋', '=': '₌', '(': '₍', ')': '₎',
    'a': 'ₐ', 'e': 'ₑ', 'o': 'ₒ', 'x': 'ₓ', 'h': 'ₕ',
    'k': 'ₖ', 'l': 'ₗ', 'm': 'ₘ', 'n': 'ₙ', 'p': 'ₚ',
    's': 'ₛ', 't': 'ₜ', 'i': 'ᵢ', 'j': 'ⱼ', 'r': 'ᵣ'
}

def smart_format(text):
    if not isinstance(text, str):
        return text
    text = re.sub(r'\^\{([^}]+)\}', lambda m: ''.join(SUP_MAP.get(c, c) for c in m.group(1)), text)
    text = re.sub(r'_\{([^}]+)\}', lambda m: ''.join(SUB_MAP.get(c, c) for c in m.group(1)), text)
    text = re.sub(r'\^([0-9\+\-nA-Za-z])', lambda m: SUP_MAP.get(m.group(1), m.group(1)), text)
    text = re.sub(r'_([0-9\+\-nA-Za-z])', lambda m: SUB_MAP.get(m.group(1), m.group(1)), text)
    return text

def add_smart_runs(para, text, base_size, base_color, bold=False):
    text = smart_format(text)
    pattern = re.compile(r'([\u0980-\u09FF]+|[^\u0980-\u09FF]+)')
    tokens = pattern.findall(text)
    for tok in tokens:
        if not tok:
            continue
        r = para.add_run()
        r.text = tok
        r.font.size = Pt(base_size)
        r.font.bold = bold
        r.font.color.rgb = base_color
        is_bangla = any(0x0980 <= ord(c) <= 0x09FF for c in tok)
        r.font.name = "Kohinoor Bangla" if is_bangla else "Helvetica"
```
