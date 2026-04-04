---
name: pptx-designer
description: Create, edit, and design professional PowerPoint presentations with research integration, data visualization, brand consistency, and Manus-level design quality using PptxGenJS and XML manipulation.
version: 1.0.0
platforms: [macos, linux, windows]
metadata:
  hermes:
    tags: [presentation, powerpoint, pptx, slides, design, data-visualization, pptxgenjs]
    category: productivity
    requires_toolsets: [terminal]
---

# PowerPoint Designer

Create stunning, professional presentations that rival Manus-quality output. Handles research-driven content, data visualization, template editing, and from-scratch creation.

## When to Use

Trigger this skill when the user:
- Asks to create a PowerPoint, presentation, slide deck, or pitch deck
- Wants to edit or modify an existing .pptx file
- Needs data visualized in slides (charts, graphs from CSV/Excel/JSON)
- Requests a research-driven presentation on any topic
- Mentions "slides," "deck," "presentation," or ".pptx"
- Wants to convert content (document, report, data) into a presentation
- Needs brand-consistent slides from a corporate template
- Asks for "Manus-style" or "professional" presentation quality

**Also trigger when:**
- User uploads a .pptx file for any reason (reading, editing, extracting)
- User provides data files (CSV, Excel) and wants visual output
- User asks to "present" findings or research

## Procedure

### Step 1: Understand the Request

Determine which workflow to follow:

| Situation | Action |
|-----------|--------|
| Has existing .pptx template | Read [editing.md](editing.md) |
| Needs data charts from CSV/Excel | Read [data-viz.md](data-viz.md) |
| Needs web research first | Read [research-slides.md](research-slides.md) |
| Creating from scratch | Read [pptxgenjs.md](pptxgenjs.md) |

### Step 2: Research & Content Planning

Before touching any code:

1. **Research the topic** (if content-driven):
   - Search 3-5 authoritative sources
   - Extract key statistics with specific numbers
   - Collect citations for all claims
   - Identify data suitable for charts

2. **Plan the narrative arc**:
   ```
   1. HOOK (1 slide) - Striking stat or bold claim
   2. CONTEXT (1-2 slides) - Background
   3. CORE CONTENT (3-6 slides) - Main findings with data
   4. IMPLICATIONS (1-2 slides) - What it means
   5. CONCLUSION (1 slide) - Key takeaway + call to action
   ```

3. **Plan each slide** before building:

   | # | Title | Content Type | Visual Treatment | Data Source |
   |---|-------|-------------|-----------------|-------------|
   | 1 | [Hook] | Big stat | Large number callout | [source] |
   | 2 | ... | ... | ... | ... |

### Step 3: Design Decisions

**Pick a bold, content-informed color palette.** Don't default to generic blue. Choose colors that match THIS topic:

| Theme | Primary | Secondary | Accent |
|-------|---------|-----------|--------|
| **Midnight Executive** | `1E2761` | `CADCFC` | `FFFFFF` |
| **Forest & Moss** | `2C5F2D` | `97BC62` | `F5F5F5` |
| **Coral Energy** | `F96167` | `F9E795` | `2F3C7E` |
| **Warm Terracotta** | `B85042` | `E7E8D1` | `A7BEAE` |
| **Ocean Gradient** | `065A82` | `1C7293` | `21295C` |
| **Charcoal Minimal** | `36454F` | `F2F2F2` | `212121` |
| **Teal Trust** | `028090` | `00A896` | `02C39A` |
| **Berry & Cream** | `6D2E46` | `A26769` | `ECE2D0` |
| **Sage Calm** | `84B59F` | `69A297` | `50808E` |
| **Cherry Bold** | `990011` | `FCF6F5` | `2F3C7E` |

**Design principles:**
- One color dominates (60-70% visual weight), 1-2 supporting, one sharp accent
- Dark backgrounds for title + conclusion ("sandwich" structure)
- Commit to ONE visual motif and repeat it across every slide
- Every slide needs a visual element -- no text-only slides

**Font pairing:**

| Header | Body |
|--------|------|
| Georgia | Calibri |
| Arial Black | Arial |
| Trebuchet MS | Calibri |
| Impact | Arial |

**Size guide:** Titles 36-44pt, section headers 20-24pt, body 14-16pt, captions 10-12pt.

### Step 4: Build the Presentation

**From scratch (PptxGenJS):**

```bash
# Ensure dependencies
npm install -g pptxgenjs react-icons react react-dom sharp
```

See [pptxgenjs.md](pptxgenjs.md) for the full API reference.

**From template (XML editing):**

```bash
# Analyze template
python scripts/thumbnail.py template.pptx
python -m markitdown template.pptx

# Unpack -> edit -> clean -> pack
python scripts/office/unpack.py template.pptx unpacked/
# ... edit slides ...
python scripts/clean.py unpacked/
python scripts/office/pack.py unpacked/ output.pptx --original template.pptx
```

See [editing.md](editing.md) for the full workflow.

### Step 5: Add Data Visualizations

If the presentation includes data:

```javascript
// Modern bar chart example
slide.addChart(pres.charts.BAR, [{
  name: "Revenue",
  labels: ["Q1", "Q2", "Q3", "Q4"],
  values: [4500, 5500, 6200, 7100]
}], {
  x: 0.5, y: 1.2, w: 9, h: 3.8,
  barDir: "col",
  chartColors: [PALETTE.primary],
  chartArea: { fill: { color: "FFFFFF" }, roundedCorners: true },
  valGridLine: { color: "E2E8F0", size: 0.5 },
  catGridLine: { style: "none" },
  showValue: true,
  dataLabelPosition: "outEnd",
  showLegend: false,
});
```

See [data-viz.md](data-viz.md) for the complete data visualization guide.

### Step 6: QA & Visual Verification

**This step is mandatory. Never skip it.**

```bash
# Convert to images for inspection
python scripts/office/soffice.py --headless --convert-to pdf output.pptx
rm -f slide-*.jpg
pdftoppm -jpeg -r 150 output.pdf slide
ls -1 "$PWD"/slide-*.jpg
```

Inspect every slide image. Look for:
- Overlapping elements
- Text overflow or cut-off
- Low contrast text/icons
- Uneven spacing
- Leftover placeholders

**Fix any issues found, then re-verify.** Repeat until clean.

## Pitfalls

### PptxGenJS-Specific

- **NEVER use "#" with hex colors** -- causes file corruption. Use `"FF0000"` not `"#FF0000"`.
- **NEVER encode opacity in hex strings** -- `"00000020"` corrupts files. Use `opacity: 0.12` separately.
- **NEVER use unicode bullet characters** like "*" -- creates double bullets. Use `bullet: true`.
- **NEVER reuse option objects** across multiple `addShape`/`addText` calls -- PptxGenJS mutates them in-place. Use factory functions instead.
- **Always use `breakLine: true`** between items in text arrays or they'll render on one line.
- **Avoid `lineSpacing` with bullets** -- causes excessive gaps. Use `paraSpaceAfter` instead.
- **Don't use `ROUNDED_RECTANGLE` with accent borders** -- rectangular overlays won't cover rounded corners.
- **Each presentation needs a fresh `pptxgen()` instance** -- never reuse across presentations.
- **Don't use `letterSpacing`** -- it's silently ignored. Use `charSpacing` instead.

### Template Editing

- **Remove excess elements entirely** when source has fewer items than template -- don't just clear text.
- **Create separate `<a:p>` elements** for multi-item content -- never concatenate into one string.
- **Use XML entities for smart quotes** (`&#x201C;` etc.) -- the Edit tool converts them to ASCII.
- **Use `defusedxml.minidom`** for XML parsing, not `xml.etree.ElementTree` (corrupts namespaces).
- **Use `xml:space="preserve"`** on `<a:t>` elements with leading/trailing spaces.

### Design

- **Don't repeat the same layout** -- vary columns, cards, and callouts across slides.
- **Don't center body text** -- left-align paragraphs and lists; center only titles.
- **Don't default to blue** -- pick colors matching the specific topic.
- **Don't create text-only slides** -- every slide needs a visual element.
- **NEVER use accent lines under titles** -- hallmark of AI-generated slides.
- **Don't skimp on size contrast** -- titles need 36pt+ to stand apart from 14-16pt body.
- **Maintain 0.5" minimum margins** from slide edges.
- **Ensure strong contrast** for both icons and text against backgrounds.

### Data Visualization

- **Cross-check chart values** against source data before finalizing.
- **Ensure axis labels** aren't truncated or overlapping.
- **Use presentation palette colors** for charts, not defaults.
- **Limit pie charts to < 6 segments** -- more becomes unreadable.

## Verification

After generating the presentation:

### 1. Content Verification

```bash
python -m markitdown output.pptx
```

- All planned slides are present in correct order
- No placeholder text remains
- All claims have citations
- Statistics match source data

### 2. Visual Verification

```bash
python scripts/office/soffice.py --headless --convert-to pdf output.pptx
rm -f slide-*.jpg
pdftoppm -jpeg -r 150 output.pdf slide
ls -1 "$PWD"/slide-*.jpg
```

Inspect each slide image for:
- No overlapping elements
- No text overflow or truncation
- Consistent spacing (0.3-0.5" gaps between elements)
- Adequate margins (0.5" from edges)
- Strong contrast for all text and icons
- Varied layouts across slides (no monotony)
- Color palette applied consistently

### 3. Verification Loop

1. Generate -> convert to images -> inspect
2. List ALL issues (if none found, look again more critically)
3. Fix issues
4. Re-generate images and re-verify
5. Repeat until clean pass

**Do not declare success until at least one fix-and-verify cycle is complete.**

### 4. File Integrity

```bash
# Quick corruption check -- open in LibreOffice
python scripts/office/soffice.py --headless --convert-to pdf output.pptx
# If conversion succeeds without errors, file is structurally valid
```

---

## Dependencies

```bash
# Node.js
npm install -g pptxgenjs react-icons react react-dom sharp

# Python
pip install "markitdown[pptx]" Pillow defusedxml lxml

# System: LibreOffice (soffice), Poppler (pdftoppm)
```

## Sub-Guides

- [pptxgenjs.md](pptxgenjs.md) -- Full PptxGenJS API reference
- [editing.md](editing.md) -- Template-based editing workflow
- [data-viz.md](data-viz.md) -- Data visualization guide
- [research-slides.md](research-slides.md) -- Research-to-slides workflow
