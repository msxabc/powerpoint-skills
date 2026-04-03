---
name: pptx-designer
description: Create, edit, and design professional PowerPoint presentations with research integration, data visualization, brand consistency, and Manus-level design quality. Supports from-scratch creation via PptxGenJS and template-based editing via XML manipulation.
version: 1.0.0
metadata:
  openclaw:
    requires:
      bins:
        - node
        - python3
    install:
      node:
        - pptxgenjs
        - react-icons
        - react
        - react-dom
        - sharp
      uv:
        - markitdown[pptx]
        - Pillow
        - defusedxml
        - lxml
    emoji: "\U0001F3A8"
    homepage: https://github.com/openclaw-skills/pptx-designer
    tags:
      - presentation
      - powerpoint
      - pptx
      - slides
      - design
      - data-visualization
---

# PowerPoint Designer

Create stunning, professional presentations that rival Manus-quality output. This skill handles everything from research-driven content to data visualization to brand-consistent template editing.

## Quick Reference

| Task | Guide |
|------|-------|
| Read/analyze content | `python -m markitdown presentation.pptx` |
| Edit or create from template | Read [editing.md](editing.md) |
| Create from scratch | Read [pptxgenjs.md](pptxgenjs.md) |
| Data visualization | Read [data-viz.md](data-viz.md) |
| Research-to-slides | Read [research-slides.md](research-slides.md) |

---

## Workflow Decision Tree

```
User request
  |
  +-- Has existing .pptx template? --> Read editing.md
  |
  +-- Needs data charts/graphs from CSV/Excel? --> Read data-viz.md
  |
  +-- Needs web research first? --> Read research-slides.md
  |
  +-- Creating from scratch? --> Read pptxgenjs.md
```

---

## Reading Content

```bash
# Text extraction
python -m markitdown presentation.pptx

# Visual overview (thumbnail grid)
python scripts/thumbnail.py presentation.pptx

# Raw XML inspection
python scripts/office/unpack.py presentation.pptx unpacked/
```

---

## Design Philosophy

**Don't create boring slides.** Plain bullets on white backgrounds won't impress anyone. Every presentation should feel intentionally designed for its specific topic.

### Before Starting Any Presentation

1. **Pick a bold, content-informed color palette**: The palette should feel designed for THIS topic. If swapping your colors into a completely different presentation would still "work," you haven't made specific enough choices.

2. **Dominance over equality**: One color should dominate (60-70% visual weight), with 1-2 supporting tones and one sharp accent. Never give all colors equal weight.

3. **Dark/light contrast**: Dark backgrounds for title + conclusion slides, light for content ("sandwich" structure). Or commit to dark throughout for a premium feel.

4. **Commit to a visual motif**: Pick ONE distinctive element and repeat it -- rounded image frames, icons in colored circles, thick single-side borders. Carry it across every slide.

5. **Research the topic**: Before designing, understand the subject matter. Pull key stats, quotes, and facts that will make the content authoritative and data-rich.

### Color Palettes

Choose colors that match your topic -- don't default to generic blue:

| Theme | Primary | Secondary | Accent |
|-------|---------|-----------|--------|
| **Midnight Executive** | `1E2761` (navy) | `CADCFC` (ice blue) | `FFFFFF` (white) |
| **Forest & Moss** | `2C5F2D` (forest) | `97BC62` (moss) | `F5F5F5` (cream) |
| **Coral Energy** | `F96167` (coral) | `F9E795` (gold) | `2F3C7E` (navy) |
| **Warm Terracotta** | `B85042` (terracotta) | `E7E8D1` (sand) | `A7BEAE` (sage) |
| **Ocean Gradient** | `065A82` (deep blue) | `1C7293` (teal) | `21295C` (midnight) |
| **Charcoal Minimal** | `36454F` (charcoal) | `F2F2F2` (off-white) | `212121` (black) |
| **Teal Trust** | `028090` (teal) | `00A896` (seafoam) | `02C39A` (mint) |
| **Berry & Cream** | `6D2E46` (berry) | `A26769` (dusty rose) | `ECE2D0` (cream) |
| **Sage Calm** | `84B59F` (sage) | `69A297` (eucalyptus) | `50808E` (slate) |
| **Cherry Bold** | `990011` (cherry) | `FCF6F5` (off-white) | `2F3C7E` (navy) |

### Slide Design Principles

**Every slide needs a visual element** -- image, chart, icon, or shape. Text-only slides are forgettable.

**Layout options:**
- Two-column (text left, illustration on right)
- Icon + text rows (icon in colored circle, bold header, description below)
- 2x2 or 2x3 grid (image on one side, grid of content blocks on other)
- Half-bleed image (full left or right side) with content overlay
- Large stat callouts (big numbers 60-72pt with small labels below)
- Comparison columns (before/after, pros/cons, side-by-side)
- Timeline or process flow (numbered steps, arrows)

**Typography:**

| Header Font | Body Font |
|-------------|-----------|
| Georgia | Calibri |
| Arial Black | Arial |
| Trebuchet MS | Calibri |
| Impact | Arial |
| Palatino | Garamond |

| Element | Size |
|---------|------|
| Slide title | 36-44pt bold |
| Section header | 20-24pt bold |
| Body text | 14-16pt |
| Captions | 10-12pt muted |

### Avoid (Common Mistakes)

- **Don't repeat the same layout** -- vary columns, cards, and callouts across slides
- **Don't center body text** -- left-align paragraphs and lists; center only titles
- **Don't skimp on size contrast** -- titles need 36pt+ to stand out from 14-16pt body
- **Don't default to blue** -- pick colors that reflect the specific topic
- **Don't create text-only slides** -- add images, icons, charts, or visual elements
- **Don't use low-contrast elements** -- icons AND text need strong contrast against backgrounds
- **NEVER use accent lines under titles** -- hallmark of AI-generated slides; use whitespace or background color instead

---

## Manus-Level Features

### 1. Research Integration
When creating content-driven presentations, research the topic first:
- Search multiple sources for key facts, statistics, and quotes
- Include citations for all claims
- Structure content with clear hierarchy (main point -> supporting evidence -> visual)

### 2. Data Visualization
Transform raw data into compelling visual stories:
- Read CSV/Excel files and generate professional charts
- Use PptxGenJS chart API (BAR, LINE, PIE, DOUGHNUT, SCATTER)
- Apply presentation color palette to chart colors
- See [data-viz.md](data-viz.md) for full guide

### 3. Brand Consistency
When a template or brand guidelines are provided:
- Extract color palette from template
- Match typography choices
- Maintain layout patterns
- Apply brand colors to all new elements

### 4. Content Hierarchy
Structure every slide with clear visual hierarchy:
- One main takeaway per slide
- Supporting data/evidence below
- Visual element reinforcing the message

---

## QA (Required)

**Assume there are problems. Your job is to find them.**

### Content QA

```bash
python -m markitdown output.pptx
```

Check for missing content, typos, wrong order.

### Visual QA

Convert slides to images, then visually inspect:

```bash
python scripts/office/soffice.py --headless --convert-to pdf output.pptx
rm -f slide-*.jpg
pdftoppm -jpeg -r 150 output.pdf slide
ls -1 "$PWD"/slide-*.jpg
```

**Inspection checklist:**
- Overlapping elements (text through shapes, stacked elements)
- Text overflow or cut off at edges
- Elements too close (< 0.3" gaps)
- Uneven gaps or cramped areas
- Insufficient margin from slide edges (< 0.5")
- Low-contrast text or icons
- Leftover placeholder content

### Verification Loop

1. Generate slides -> Convert to images -> Inspect
2. List issues found (if none, look again more critically)
3. Fix issues
4. Re-verify affected slides
5. Repeat until a full pass reveals no new issues

**Do not declare success until you've completed at least one fix-and-verify cycle.**

---

## Dependencies

```bash
# Node.js (PptxGenJS + icons)
npm install -g pptxgenjs react-icons react react-dom sharp

# Python (reading + validation)
pip install "markitdown[pptx]" Pillow defusedxml lxml

# System tools
# LibreOffice (soffice) - PDF conversion
# Poppler (pdftoppm) - PDF to images
```
