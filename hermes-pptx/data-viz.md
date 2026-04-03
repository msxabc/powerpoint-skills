# Data Visualization for Presentations

Transform raw data from CSV, Excel, or JSON into professional charts and visual data stories within PowerPoint slides.

## Workflow

```
Data file (CSV/Excel/JSON)
  |
  +-- Parse data with Node.js or Python
  |
  +-- Clean and structure for charting
  |
  +-- Generate charts via PptxGenJS chart API
  |
  +-- Style charts to match presentation palette
  |
  +-- Add contextual labels, callouts, and annotations
```

---

## Reading Data Files

### CSV with Node.js

```javascript
const fs = require("fs");

function parseCSV(filepath) {
  const content = fs.readFileSync(filepath, "utf-8");
  const lines = content.trim().split("\n");
  const headers = lines[0].split(",").map(h => h.trim().replace(/^"|"$/g, ""));
  const rows = lines.slice(1).map(line => {
    const values = line.split(",").map(v => v.trim().replace(/^"|"$/g, ""));
    return Object.fromEntries(headers.map((h, i) => [h, values[i]]));
  });
  return { headers, rows };
}
```

### Excel with Python (pre-processing)

```bash
# Convert Excel to CSV first
python3 -c "
import openpyxl, csv, sys
wb = openpyxl.load_workbook(sys.argv[1], data_only=True)
ws = wb.active
with open('data.csv', 'w', newline='') as f:
    writer = csv.writer(f)
    for row in ws.iter_rows(values_only=True):
        writer.writerow(row)
" input.xlsx
```

### JSON

```javascript
const data = JSON.parse(fs.readFileSync("data.json", "utf-8"));
```

---

## Chart Types & When to Use Them

| Chart Type | Best For | PptxGenJS Type |
|------------|----------|----------------|
| Bar (vertical) | Comparing categories | `pres.charts.BAR` with `barDir: "col"` |
| Bar (horizontal) | Long category names | `pres.charts.BAR` with `barDir: "bar"` |
| Line | Trends over time | `pres.charts.LINE` |
| Pie | Part-of-whole (< 6 segments) | `pres.charts.PIE` |
| Doughnut | Part-of-whole (modern look) | `pres.charts.DOUGHNUT` |
| Scatter | Correlation between variables | `pres.charts.SCATTER` |

---

## Professional Chart Styling

### Color Palette Integration

Always match chart colors to the presentation palette:

```javascript
// Extract from your presentation's color scheme
const PALETTE = {
  primary: "1E2761",
  secondary: "CADCFC",
  accent: "F96167",
  muted: "64748B",
  gridLine: "E2E8F0",
  background: "FFFFFF"
};

// Apply to charts
const chartColors = [PALETTE.primary, PALETTE.accent, PALETTE.secondary];
```

### Modern Bar Chart

```javascript
slide.addChart(pres.charts.BAR, [{
  name: "Revenue",
  labels: data.map(d => d.quarter),
  values: data.map(d => parseFloat(d.revenue))
}], {
  x: 0.5, y: 1.2, w: 9, h: 3.8,
  barDir: "col",
  barGapWidthPct: 80,

  // Colors
  chartColors: [PALETTE.primary],
  chartArea: { fill: { color: PALETTE.background }, roundedCorners: true },

  // Axes
  catAxisLabelColor: PALETTE.muted,
  catAxisLabelFontSize: 10,
  valAxisLabelColor: PALETTE.muted,
  valAxisLabelFontSize: 9,
  valAxisHidden: false,

  // Grid
  valGridLine: { color: PALETTE.gridLine, size: 0.5 },
  catGridLine: { style: "none" },

  // Data labels
  showValue: true,
  dataLabelPosition: "outEnd",
  dataLabelColor: PALETTE.primary,
  dataLabelFontSize: 10,

  // Clean look
  showLegend: false,
  showTitle: false,
});
```

### Modern Line Chart

```javascript
slide.addChart(pres.charts.LINE, [{
  name: "Growth",
  labels: months,
  values: growthData
}], {
  x: 0.5, y: 1.2, w: 9, h: 3.8,
  lineSize: 3,
  lineSmooth: true,
  lineDataSymbol: "circle",
  lineDataSymbolSize: 8,

  chartColors: [PALETTE.primary],
  chartArea: { fill: { color: PALETTE.background } },

  catAxisLabelColor: PALETTE.muted,
  valAxisLabelColor: PALETTE.muted,
  valGridLine: { color: PALETTE.gridLine, size: 0.5 },
  catGridLine: { style: "none" },

  showLegend: false,
});
```

### Modern Pie/Doughnut Chart

```javascript
slide.addChart(pres.charts.DOUGHNUT, [{
  name: "Market Share",
  labels: categories,
  values: shares
}], {
  x: 2, y: 1, w: 6, h: 4,
  showPercent: true,
  showLegend: true,
  legendPos: "b",
  legendFontSize: 10,
  legendColor: PALETTE.muted,

  chartColors: [PALETTE.primary, PALETTE.accent, PALETTE.secondary, PALETTE.muted],
  dataLabelColor: "FFFFFF",
  dataLabelFontSize: 11,
  dataLabelFontBold: true,
});
```

---

## Data-Driven Slide Patterns

### Big Number Callout

When data has a key metric, make it the hero:

```javascript
// Giant stat
slide.addText("$4.2M", {
  x: 0.5, y: 1, w: 9, h: 2,
  fontSize: 72, fontFace: "Georgia", bold: true,
  color: PALETTE.primary, align: "center"
});

// Context label
slide.addText("Total Revenue Q4 2025 (+18% YoY)", {
  x: 0.5, y: 2.8, w: 9, h: 0.6,
  fontSize: 16, fontFace: "Calibri",
  color: PALETTE.muted, align: "center"
});
```

### Comparison Grid (2x2)

```javascript
const metrics = [
  { label: "Revenue", value: "$4.2M", change: "+18%" },
  { label: "Users", value: "1.2M", change: "+32%" },
  { label: "NPS", value: "72", change: "+5pts" },
  { label: "Churn", value: "2.1%", change: "-0.3%" }
];

metrics.forEach((m, i) => {
  const col = i % 2;
  const row = Math.floor(i / 2);
  const x = 0.5 + col * 4.75;
  const y = 1.2 + row * 2;

  // Card background
  slide.addShape(pres.shapes.RECTANGLE, {
    x, y, w: 4.25, h: 1.6,
    fill: { color: "F8FAFC" },
    shadow: { type: "outer", color: "000000", blur: 4, offset: 1, angle: 135, opacity: 0.08 }
  });

  // Value
  slide.addText(m.value, {
    x: x + 0.3, y: y + 0.2, w: 3, h: 0.7,
    fontSize: 36, bold: true, color: PALETTE.primary, margin: 0
  });

  // Label + change
  slide.addText([
    { text: m.label, options: { fontSize: 12, color: PALETTE.muted, breakLine: true } },
    { text: m.change, options: { fontSize: 14, bold: true, color: m.change.startsWith("+") ? "16A34A" : "DC2626" } }
  ], { x: x + 0.3, y: y + 0.9, w: 3, h: 0.5, margin: 0 });
});
```

### Chart + Insight Split

Two-column layout: chart on left, key insights on right.

```javascript
// Left: Chart (60% width)
slide.addChart(pres.charts.BAR, chartData, {
  x: 0.5, y: 1.2, w: 5.5, h: 3.8,
  barDir: "col",
  chartColors: [PALETTE.primary],
  // ... styling options
});

// Right: Key insights (40% width)
const insights = [
  { icon: "FaArrowUp", text: "Revenue grew 18% year-over-year" },
  { icon: "FaUsers", text: "Customer base expanded to 1.2M" },
  { icon: "FaStar", text: "NPS score reached all-time high of 72" }
];

insights.forEach((item, i) => {
  slide.addText(item.text, {
    x: 6.3, y: 1.5 + i * 1.1, w: 3.2, h: 0.8,
    fontSize: 13, color: "334155", fontFace: "Calibri",
    valign: "middle"
  });
});
```

---

## Data Processing Tips

### Aggregation

```javascript
// Group and sum
function groupBy(data, key, sumField) {
  const groups = {};
  data.forEach(row => {
    const k = row[key];
    groups[k] = (groups[k] || 0) + parseFloat(row[sumField] || 0);
  });
  return Object.entries(groups).map(([label, value]) => ({ label, value }));
}
```

### Sorting

```javascript
// Sort descending for bar charts
const sorted = grouped.sort((a, b) => b.value - a.value);
```

### Formatting Numbers

```javascript
function formatNumber(n) {
  if (n >= 1e9) return (n / 1e9).toFixed(1) + "B";
  if (n >= 1e6) return (n / 1e6).toFixed(1) + "M";
  if (n >= 1e3) return (n / 1e3).toFixed(1) + "K";
  return n.toString();
}
```

---

## QA for Data Slides

1. **Verify data accuracy**: Cross-check chart values against source data
2. **Check label readability**: Ensure axis labels aren't truncated or overlapping
3. **Validate color contrast**: Chart segments must be distinguishable
4. **Test with real data**: Don't assume sample data behavior matches production data
5. **Convert to images and visually inspect** -- see SKILL.md QA section
