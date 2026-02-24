const pptxgen = require("pptxgenjs");
const fs = require("fs");
const path = require("path");

const data = JSON.parse(fs.readFileSync("outputs/_pptdata.json", "utf8"));

// ─── PALETTE ───────────────────────────────
const C = {
  dark:    "1E2761",
  accent:  "4472C4",
  accent2: "70AD47",
  accent3: "ED7D31",
  light:   "EEF2FF",
  white:   "FFFFFF",
  gray:    "64748B",
  text:    "1E293B",
};

const makeShadow = () => ({
  type: "outer", blur: 8, offset: 3, angle: 135,
  color: "000000", opacity: 0.12,
});

// ─── HELPERS ───────────────────────────────
function fmt(num) {
  if (num >= 1_000_000) return (num / 1_000_000).toFixed(1) + "M";
  if (num >= 1_000)     return (num / 1_000).toFixed(1) + "K";
  return num.toLocaleString();
}

function addSlideHeader(slide, title) {
  // Top accent bar
  slide.addShape(pptxgen.shapes ? pptxgen.shapes.RECTANGLE : "rect", {
    x: 0, y: 0, w: 10, h: 0.55,
    fill: { color: C.dark }, line: { color: C.dark },
  });
  slide.addText(title, {
    x: 0.35, y: 0, w: 9.3, h: 0.55,
    fontSize: 18, bold: true, color: C.white,
    fontFace: "Calibri", valign: "middle", margin: 0,
  });
}

// ─── SLIDE 1: TITLE ────────────────────────
function addTitleSlide(prs) {
  const slide = prs.addSlide();
  slide.background = { color: C.dark };

  // Decorative shapes
  slide.addShape("rect", {
    x: 0, y: 0, w: 0.25, h: 5.625,
    fill: { color: C.accent }, line: { color: C.accent },
  });
  slide.addShape("rect", {
    x: 0.25, y: 0, w: 0.08, h: 5.625,
    fill: { color: C.accent2 }, line: { color: C.accent2 },
  });

  // Main title
  slide.addText(data.title, {
    x: 0.7, y: 1.6, w: 8.5, h: 1.4,
    fontSize: 36, bold: true, color: C.white,
    fontFace: "Calibri", align: "left",
  });
  slide.addText("Comprehensive Data Analysis & Insights", {
    x: 0.7, y: 3.1, w: 8, h: 0.5,
    fontSize: 15, color: "CADCFC", fontFace: "Calibri", align: "left",
  });
  slide.addText("2024  |  Full Year Report", {
    x: 0.7, y: 4.8, w: 6, h: 0.4,
    fontSize: 11, color: "99AABB", fontFace: "Calibri", align: "left",
  });
}

// ─── SLIDE 2: KPI OVERVIEW ─────────────────
function addKPISlide(prs) {
  const slide = prs.addSlide();
  slide.background = { color: "F8FAFF" };
  addSlideHeader(slide, "Key Performance Indicators");

  const kpis = [
    { label: "Total Value",     value: fmt(data.kpi.total_value),    color: C.dark },
    { label: "Total Quantity",  value: fmt(data.kpi.total_quantity),  color: C.accent },
    { label: "Avg Value",       value: fmt(data.kpi.avg_value),       color: C.accent2 },
    { label: "Total Records",   value: data.kpi.total_records.toLocaleString(), color: C.accent3 },
  ];

  kpis.forEach((k, i) => {
    const x = 0.35 + i * 2.35;
    const y = 0.8;
    slide.addShape("rect", {
      x, y, w: 2.15, h: 1.6,
      fill: { color: C.white },
      shadow: makeShadow(),
      line: { color: "E2E8F0", width: 0.5 },
    });
    slide.addShape("rect", {
      x, y, w: 2.15, h: 0.08,
      fill: { color: k.color }, line: { color: k.color },
    });
    slide.addText(k.value, {
      x, y: y + 0.2, w: 2.15, h: 0.9,
      fontSize: 26, bold: true, color: k.color,
      fontFace: "Calibri", align: "center", valign: "middle",
    });
    slide.addText(k.label, {
      x, y: y + 1.1, w: 2.15, h: 0.45,
      fontSize: 10, color: C.gray,
      fontFace: "Calibri", align: "center", valign: "middle",
    });
  });

  // Top performers
  const topY = 2.7;
  slide.addText("Top Performers", {
    x: 0.35, y: topY, w: 9.3, h: 0.38,
    fontSize: 13, bold: true, color: C.dark, fontFace: "Calibri",
  });

  const performers = [
    { label: "Best Category", value: data.kpi.top_category, sub: fmt(data.kpi.top_category_value) },
    { label: "Best Region",   value: data.kpi.top_region,   sub: fmt(data.kpi.top_region_value) },
  ];
  performers.forEach((p, i) => {
    const x = 0.35 + i * 4.75;
    slide.addShape("rect", {
      x, y: topY + 0.45, w: 4.55, h: 1.5,
      fill: { color: C.light }, shadow: makeShadow(),
      line: { color: "CBD5E1", width: 0.5 },
    });
    slide.addShape("rect", {
      x, y: topY + 0.45, w: 0.08, h: 1.5,
      fill: { color: C.accent }, line: { color: C.accent },
    });
    slide.addText(p.label, {
      x: x + 0.2, y: topY + 0.55, w: 4.1, h: 0.35,
      fontSize: 10, color: C.gray, fontFace: "Calibri",
    });
    slide.addText(p.value, {
      x: x + 0.2, y: topY + 0.9, w: 4.1, h: 0.5,
      fontSize: 18, bold: true, color: C.dark, fontFace: "Calibri",
    });
    slide.addText("Value: " + p.sub, {
      x: x + 0.2, y: topY + 1.4, w: 4.1, h: 0.35,
      fontSize: 10, color: C.accent, fontFace: "Calibri",
    });
  });
}

// ─── SLIDE 3: BY CATEGORY ──────────────────
function addCategorySlide(prs) {
  const slide = prs.addSlide();
  slide.background = { color: "F8FAFF" };
  addSlideHeader(slide, "Performance by Category");

  const sorted = [...data.by_category].sort((a, b) => b.value - a.value);
  const colors = [C.dark, C.accent, C.accent2, C.accent3];

  slide.addChart("bar", [
    {
      name: "Total Value",
      labels: sorted.map(d => d.name),
      values: sorted.map(d => d.value),
    },
  ], {
    x: 0.3, y: 0.65, w: 5.5, h: 4.6,
    barDir: "col",
    chartColors: colors,
    chartArea: { fill: { color: C.white }, roundedCorners: true },
    catAxisLabelColor: C.gray,
    valAxisLabelColor: C.gray,
    valGridLine: { color: "E2E8F0", size: 0.5 },
    catGridLine: { style: "none" },
    showValue: true,
    dataLabelColor: C.text,
    showLegend: false,
    showTitle: false,
  });

  // Table on the right
  slide.addText("Detail Breakdown", {
    x: 6.1, y: 0.65, w: 3.5, h: 0.38,
    fontSize: 12, bold: true, color: C.dark, fontFace: "Calibri",
  });

  const tableRows = [
    [
      { text: "Category",  options: { bold: true, color: C.white, fill: { color: C.dark }, fontSize: 10 } },
      { text: "Value",     options: { bold: true, color: C.white, fill: { color: C.dark }, fontSize: 10 } },
      { text: "Qty",       options: { bold: true, color: C.white, fill: { color: C.dark }, fontSize: 10 } },
    ],
    ...sorted.map(d => [
      { text: d.name,        options: { fontSize: 10, color: C.text } },
      { text: fmt(d.value),  options: { fontSize: 10, color: C.text } },
      { text: fmt(d.quantity), options: { fontSize: 10, color: C.text } },
    ]),
  ];

  slide.addTable(tableRows, {
    x: 6.1, y: 1.1, w: 3.5, h: tableRows.length * 0.44,
    border: { pt: 0.5, color: "E2E8F0" },
    align: "center",
    colW: [1.5, 1.1, 0.9],
  });
}

// ─── SLIDE 4: BY REGION ────────────────────
function addRegionSlide(prs) {
  const slide = prs.addSlide();
  slide.background = { color: "F8FAFF" };
  addSlideHeader(slide, "Performance by Region");

  const sorted = [...data.by_region].sort((a, b) => b.value - a.value);
  const total = sorted.reduce((s, d) => s + d.value, 0);
  const colors = [C.dark, C.accent, C.accent2, C.accent3];

  slide.addChart("pie", [
    {
      name: "Value by Region",
      labels: sorted.map(d => d.name),
      values: sorted.map(d => d.value),
    },
  ], {
    x: 0.3, y: 0.65, w: 5, h: 4.5,
    chartColors: colors,
    chartArea: { fill: { color: C.white }, roundedCorners: true },
    showPercent: true,
    showLegend: true,
    legendPos: "b",
    showTitle: false,
    dataLabelColor: C.white,
    dataLabelFontSize: 11,
  });

  // Region cards on the right
  slide.addText("Regional Breakdown", {
    x: 5.7, y: 0.65, w: 4, h: 0.38,
    fontSize: 12, bold: true, color: C.dark, fontFace: "Calibri",
  });

  sorted.forEach((d, i) => {
    const y = 1.15 + i * 1.05;
    const pct = ((d.value / total) * 100).toFixed(1);
    const barW = 3.5 * (d.value / total);
    const col = colors[i % colors.length];

    slide.addShape("rect", {
      x: 5.7, y, w: 3.5, h: 0.9,
      fill: { color: C.white }, shadow: makeShadow(),
      line: { color: "E2E8F0", width: 0.5 },
    });
    slide.addShape("rect", {
      x: 5.7, y, w: 0.07, h: 0.9,
      fill: { color: col }, line: { color: col },
    });
    slide.addText(d.name, {
      x: 5.9, y: y + 0.08, w: 2.5, h: 0.3,
      fontSize: 11, bold: true, color: C.dark, fontFace: "Calibri",
    });
    slide.addText(pct + "%", {
      x: 8.5, y: y + 0.08, w: 0.7, h: 0.3,
      fontSize: 11, bold: true, color: col, fontFace: "Calibri", align: "right",
    });
    // Progress bar bg
    slide.addShape("rect", {
      x: 5.9, y: y + 0.52, w: 3.3, h: 0.18,
      fill: { color: "E2E8F0" }, line: { color: "E2E8F0" },
    });
    slide.addShape("rect", {
      x: 5.9, y: y + 0.52, w: Math.max(barW, 0.05), h: 0.18,
      fill: { color: col }, line: { color: col },
    });
  });
}

// ─── SLIDE 5: MONTHLY TREND ────────────────
function addTrendSlide(prs) {
  const slide = prs.addSlide();
  slide.background = { color: "F8FAFF" };
  addSlideHeader(slide, "Monthly Trend Analysis");

  const months = data.by_month.map(d => d.month);
  const values = data.by_month.map(d => d.value);

  slide.addChart("line", [
    { name: "Value", labels: months, values },
  ], {
    x: 0.3, y: 0.65, w: 9.4, h: 3.5,
    chartColors: [C.accent],
    lineSize: 3,
    lineSmooth: true,
    chartArea: { fill: { color: C.white }, roundedCorners: true },
    catAxisLabelColor: C.gray,
    valAxisLabelColor: C.gray,
    valGridLine: { color: "E2E8F0", size: 0.5 },
    catGridLine: { style: "none" },
    showValue: true,
    dataLabelColor: C.text,
    dataLabelFontSize: 9,
    showLegend: false,
    showTitle: false,
  });

  // Quarter summary
  slide.addText("Quarterly Summary", {
    x: 0.35, y: 4.3, w: 4, h: 0.38,
    fontSize: 12, bold: true, color: C.dark, fontFace: "Calibri",
  });

  const qColors = [C.dark, C.accent, C.accent2, C.accent3];
  data.by_quarter.forEach((q, i) => {
    const x = 0.35 + i * 2.35;
    slide.addShape("rect", {
      x, y: 4.7, w: 2.15, h: 0.75,
      fill: { color: qColors[i] }, shadow: makeShadow(),
      line: { color: qColors[i] },
    });
    slide.addText(q.quarter, {
      x, y: 4.72, w: 2.15, h: 0.28,
      fontSize: 10, color: C.white, fontFace: "Calibri",
      align: "center", bold: true,
    });
    slide.addText(fmt(q.value), {
      x, y: 5.0, w: 2.15, h: 0.36,
      fontSize: 14, bold: true, color: C.white, fontFace: "Calibri",
      align: "center",
    });
  });
}

// ─── SLIDE 6: CLOSING ──────────────────────
function addClosingSlide(prs) {
  const slide = prs.addSlide();
  slide.background = { color: C.dark };

  slide.addShape("rect", {
    x: 9.7, y: 0, w: 0.3, h: 5.625,
    fill: { color: C.accent }, line: { color: C.accent },
  });

  slide.addText("Thank You", {
    x: 0.5, y: 1.8, w: 9, h: 1.2,
    fontSize: 42, bold: true, color: C.white,
    fontFace: "Calibri", align: "center",
  });
  slide.addText("Data drives better decisions.", {
    x: 0.5, y: 3.1, w: 9, h: 0.5,
    fontSize: 16, color: "CADCFC", fontFace: "Calibri", align: "center",
  });
}

// ─── BUILD DECK ────────────────────────────
(async () => {
  const prs = new pptxgen();
  prs.layout = "LAYOUT_16x9";
  prs.title   = data.title;
  prs.author  = "Data Pipeline";

  addTitleSlide(prs);
  addKPISlide(prs);
  addCategorySlide(prs);
  addRegionSlide(prs);
  addTrendSlide(prs);
  addClosingSlide(prs);

  await prs.writeFile({ fileName: data.output_path });
  console.log("PPT written to", data.output_path);
})();
