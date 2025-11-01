const pptxgen = require("pptxgenjs");

// Create a new presentation
const pptx = new pptxgen();

// Slide 1: Title Slide
const slide1 = pptx.addSlide();
slide1.background = { color: "1F4788" };
slide1.addText("Welcome to Your Presentation", {
  x: 0.5,
  y: 1.5,
  w: 9,
  h: 1.5,
  fontSize: 44,
  bold: true,
  color: "FFFFFF",
  align: "center",
});
slide1.addText("Generated with PptxGenJS", {
  x: 0.5,
  y: 3.5,
  w: 9,
  h: 0.5,
  fontSize: 24,
  color: "FFFFFF",
  align: "center",
});
slide1.addText(new Date().toLocaleDateString(), {
  x: 0.5,
  y: 4.5,
  w: 9,
  h: 0.3,
  fontSize: 16,
  color: "CCCCCC",
  align: "center",
});

// Slide 2: About
const slide2 = pptx.addSlide();
slide2.background = { color: "FFFFFF" };
slide2.addText("About This Presentation", {
  x: 0.5,
  y: 0.5,
  w: 9,
  h: 0.8,
  fontSize: 36,
  bold: true,
  color: "1F4788",
});
slide2.addText(
  [
    { text: "Key Features:\n\n", options: { bold: true, fontSize: 20 } },
    { text: "• Easy to customize\n", options: { fontSize: 18 } },
    { text: "• Professional design\n", options: { fontSize: 18 } },
    { text: "• Multiple slide layouts\n", options: { fontSize: 18 } },
    { text: "• Export to PowerPoint format\n", options: { fontSize: 18 } },
  ],
  {
    x: 1,
    y: 1.8,
    w: 8,
    h: 3,
    color: "333333",
  }
);

// Slide 3: Data Visualization
const slide3 = pptx.addSlide();
slide3.background = { color: "F5F5F5" };
slide3.addText("Sample Data Chart", {
  x: 0.5,
  y: 0.5,
  w: 9,
  h: 0.8,
  fontSize: 36,
  bold: true,
  color: "1F4788",
});

// Add a chart
const chartData = [
  {
    name: "Q1",
    labels: ["January", "February", "March"],
    values: [1500, 4600, 5156],
  },
  {
    name: "Q2",
    labels: ["January", "February", "March"],
    values: [2000, 3000, 4000],
  },
];

slide3.addChart(pptx.ChartType.bar, chartData, {
  x: 1,
  y: 1.5,
  w: 8,
  h: 4,
  chartColors: ["1F4788", "4472C4"],
  showTitle: false,
  showLegend: true,
});

// Slide 4: Table Example
const slide4 = pptx.addSlide();
slide4.background = { color: "FFFFFF" };
slide4.addText("Sample Data Table", {
  x: 0.5,
  y: 0.5,
  w: 9,
  h: 0.8,
  fontSize: 36,
  bold: true,
  color: "1F4788",
});

const rows = [
  [
    { text: "Item", options: { bold: true, color: "FFFFFF", fill: "1F4788" } },
    { text: "Q1", options: { bold: true, color: "FFFFFF", fill: "1F4788" } },
    { text: "Q2", options: { bold: true, color: "FFFFFF", fill: "1F4788" } },
    { text: "Q3", options: { bold: true, color: "FFFFFF", fill: "1F4788" } },
    { text: "Q4", options: { bold: true, color: "FFFFFF", fill: "1F4788" } },
  ],
  ["Product A", "1,200", "1,500", "1,800", "2,100"],
  ["Product B", "2,300", "2,600", "2,900", "3,200"],
  ["Product C", "3,400", "3,700", "4,000", "4,300"],
  ["Total", "6,900", "7,800", "8,700", "9,600"],
];

slide4.addTable(rows, {
  x: 1,
  y: 1.8,
  w: 8,
  h: 3,
  fontSize: 16,
  border: { pt: 1, color: "CCCCCC" },
  align: "center",
  valign: "middle",
});

// Slide 5: Image Placeholder
const slide5 = pptx.addSlide();
slide5.background = { color: "FFFFFF" };
slide5.addText("Visual Content", {
  x: 0.5,
  y: 0.5,
  w: 9,
  h: 0.8,
  fontSize: 36,
  bold: true,
  color: "1F4788",
});

// Add a shape as placeholder
slide5.addShape(pptx.ShapeType.rect, {
  x: 2,
  y: 2,
  w: 6,
  h: 3.5,
  fill: { color: "E8E8E8" },
  line: { color: "1F4788", width: 2, dashType: "dash" },
});

slide5.addText("Image Placeholder", {
  x: 2,
  y: 3.5,
  w: 6,
  h: 0.5,
  fontSize: 20,
  color: "666666",
  align: "center",
});

// Slide 6: Conclusion
const slide6 = pptx.addSlide();
slide6.background = { color: "1F4788" };
slide6.addText("Thank You!", {
  x: 0.5,
  y: 2,
  w: 9,
  h: 1.5,
  fontSize: 48,
  bold: true,
  color: "FFFFFF",
  align: "center",
});
slide6.addText("Questions?", {
  x: 0.5,
  y: 3.8,
  w: 9,
  h: 0.5,
  fontSize: 28,
  color: "FFFFFF",
  align: "center",
});

// Save the presentation
const fileName = "presentation.pptx";
pptx
  .writeFile({ fileName: fileName })
  .then(() => {
    console.log(`✅ PowerPoint presentation created successfully: ${fileName}`);
  })
  .catch((err) => {
    console.error("❌ Error creating presentation:", err);
  });
