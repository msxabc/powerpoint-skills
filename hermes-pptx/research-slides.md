# Research-to-Slides Workflow

Create authoritative, data-rich presentations by researching a topic before designing slides. This matches Manus's approach of multi-source research with citations.

## Workflow

```
User topic/prompt
  |
  +-- 1. Research Phase
  |     +-- Search multiple sources
  |     +-- Extract key facts, stats, quotes
  |     +-- Identify data for visualization
  |     +-- Collect citations
  |
  +-- 2. Content Architecture
  |     +-- Define narrative arc
  |     +-- Structure into slide sections
  |     +-- Assign visual treatment per slide
  |
  +-- 3. Design Phase
  |     +-- Pick color palette matching topic
  |     +-- Create slides with PptxGenJS
  |     +-- Embed charts from data
  |     +-- Add citations as footnotes
  |
  +-- 4. QA & Polish
        +-- Visual inspection
        +-- Fact-check claims
        +-- Verify citations
```

---

## 1. Research Phase

### Gathering Information

Search for the topic using available tools (web search, file reading, API calls). Aim for:

- **3-5 authoritative sources** minimum
- **Key statistics** with specific numbers (not vague claims)
- **Recent data** (prefer last 2 years)
- **Expert quotes** or notable findings
- **Contrasting viewpoints** for balanced coverage

### Organizing Research

Structure findings into a research brief:

```
TOPIC: [Main subject]

KEY FACTS:
1. [Fact] - Source: [citation]
2. [Fact] - Source: [citation]

KEY STATISTICS:
- [Metric]: [Value] (Source: [citation])
- [Metric]: [Value] (Source: [citation])

DATA FOR VISUALIZATION:
- [Dataset description] -> Chart type: [bar/line/pie]

QUOTES:
- "[Quote]" - [Speaker], [Context]

SOURCES:
1. [Title], [Author/Org], [Date], [URL]
2. [Title], [Author/Org], [Date], [URL]
```

---

## 2. Content Architecture

### Narrative Arc

Every presentation needs a story structure:

```
1. HOOK (1 slide)
   - Striking stat, provocative question, or bold claim
   - Sets the stage for why this matters

2. CONTEXT (1-2 slides)
   - Background information
   - Current state of affairs

3. CORE CONTENT (3-6 slides)
   - Main findings/arguments
   - Supporting data and evidence
   - One key idea per slide

4. IMPLICATIONS (1-2 slides)
   - What this means for the audience
   - Trends, predictions, opportunities

5. CONCLUSION (1 slide)
   - Key takeaway
   - Call to action or next steps
```

### Slide Planning Table

Before creating any slides, plan each one:

| # | Title | Content Type | Visual Treatment | Data Source |
|---|-------|-------------|-----------------|-------------|
| 1 | [Hook title] | Big stat | Large number callout | [source] |
| 2 | [Context] | Overview | Icon grid | Research |
| 3 | [Finding 1] | Data | Bar chart | [dataset] |
| 4 | [Finding 2] | Comparison | Two-column | Research |
| ... | | | | |

---

## 3. Design Phase

### Citation Formatting

Add source citations as small footnotes on each slide:

```javascript
// Source footnote (bottom of slide)
slide.addText("Source: World Economic Forum, 2025", {
  x: 0.5, y: 5.1, w: 9, h: 0.3,
  fontSize: 8, color: "94A3B8", fontFace: "Calibri",
  italic: true
});
```

For multiple sources on one slide:

```javascript
slide.addText([
  { text: "Sources: ", options: { bold: true, fontSize: 8, color: "94A3B8", italic: true } },
  { text: "WHO Global Health Report 2025; McKinsey Digital Health Survey 2024", options: { fontSize: 8, color: "94A3B8", italic: true } }
], { x: 0.5, y: 5.1, w: 9, h: 0.3 });
```

### Research-Driven Slide Types

**Stat Callout Slide**:
- Giant number (60-72pt) as the hero element
- Context sentence below (16pt)
- Source citation at bottom (8pt)

**Evidence Slide**:
- Chart or data visualization taking 60% of slide
- 2-3 bullet insights on the side
- Source citation

**Quote Slide**:
- Large quote text (24-28pt, italic)
- Speaker attribution below
- Subtle background or accent color

**Comparison Slide**:
- Side-by-side columns
- Before/After or Option A/Option B
- Consistent formatting between sides

**Timeline Slide**:
- Horizontal or vertical timeline
- Key events/milestones with dates
- Icons for each milestone

---

## 4. QA & Polish

### Fact-Checking

Before finalizing:
- Verify all statistics against source material
- Confirm quotes are accurately attributed
- Check that chart data matches cited sources
- Ensure dates and figures haven't been transposed

### Citation Completeness

Every slide with a claim should have a source:
```bash
# After generating, extract text and check for unsourced claims
python -m markitdown output.pptx | grep -i "source\|citation"
```

### Visual QA

See SKILL.md for the full visual QA process (convert to images, inspect, fix, re-verify).

---

## Example: Complete Research Presentation

```javascript
const pptxgen = require("pptxgenjs");
let pres = new pptxgen();
pres.layout = "LAYOUT_16x9";
pres.title = "The State of AI in Healthcare 2025";

const P = {
  primary: "1E2761",
  secondary: "CADCFC",
  accent: "F96167",
  text: "1E293B",
  muted: "64748B",
  light: "F8FAFC",
  grid: "E2E8F0"
};

// Slide 1: Hook
let s1 = pres.addSlide();
s1.background = { color: P.primary };
s1.addText("92%", {
  x: 1, y: 0.8, w: 8, h: 2.5,
  fontSize: 96, bold: true, color: "FFFFFF", align: "center", fontFace: "Georgia"
});
s1.addText([
  { text: "of healthcare executives say AI will be", options: { breakLine: true } },
  { text: "essential to their operations by 2027" }
], {
  x: 1, y: 3, w: 8, h: 1.2,
  fontSize: 20, color: P.secondary, align: "center", fontFace: "Calibri"
});
s1.addText("Source: Accenture Healthcare Technology Vision 2025", {
  x: 0.5, y: 5.1, w: 9, h: 0.3,
  fontSize: 8, color: "7B8EAF", italic: true
});

// Slide 2: Market Overview (chart)
let s2 = pres.addSlide();
s2.addText("AI in Healthcare Market Size", {
  x: 0.5, y: 0.3, w: 9, h: 0.6,
  fontSize: 28, bold: true, color: P.text, fontFace: "Georgia", margin: 0
});
s2.addChart(pres.charts.BAR, [{
  name: "Market Size ($B)",
  labels: ["2021", "2022", "2023", "2024", "2025E"],
  values: [11.1, 15.4, 20.9, 28.3, 38.5]
}], {
  x: 0.5, y: 1.2, w: 9, h: 3.8, barDir: "col",
  chartColors: [P.primary],
  valGridLine: { color: P.grid, size: 0.5 },
  catGridLine: { style: "none" },
  showValue: true, dataLabelPosition: "outEnd",
  showLegend: false
});
s2.addText("Source: Grand View Research, 2025", {
  x: 0.5, y: 5.1, w: 9, h: 0.3,
  fontSize: 8, color: P.muted, italic: true
});

pres.writeFile({ fileName: "AI_Healthcare_2025.pptx" });
```
