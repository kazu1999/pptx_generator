const PptxGenJS = require("pptxgenjs");

// Create a new presentation
let prs = new PptxGenJS();
prs.layout = "LAYOUT_WIDE"; // 13.33" x 7.5"

// ── Slide 1: Title Slide ──────────────────────────────────────────────────────
let slide1 = prs.addSlide();

// Background color
slide1.background = { color: "1E3A5F" };

// Title text
slide1.addText("Hello, PptxGenJS!", {
  x: 1, y: 2.5,
  w: 11, h: 1.5,
  fontSize: 48,
  bold: true,
  color: "FFFFFF",
  align: "center",
});

// Subtitle text
slide1.addText("A simple example presentation", {
  x: 1, y: 4.2,
  w: 11, h: 0.8,
  fontSize: 24,
  color: "A8C8E8",
  align: "center",
});

// ── Slide 2: Bullet Points ────────────────────────────────────────────────────
let slide2 = prs.addSlide();
slide2.background = { color: "F5F5F5" };

slide2.addText("Key Features", {
  x: 0.5, y: 0.3,
  w: 12, h: 0.8,
  fontSize: 32,
  bold: true,
  color: "1E3A5F",
});

const bullets = [
  "✅ Works in Node.js and browsers",
  "✅ Add text, images, shapes & charts",
  "✅ Full TypeScript support",
  "✅ Export directly to .pptx",
];

slide2.addText(
  bullets.map((b) => ({ text: b, options: { bullet: false } })),
  {
    x: 0.8, y: 1.4,
    w: 11, h: 4,
    fontSize: 22,
    color: "333333",
    lineSpacingMultiple: 1.6,
  }
);

// ── Slide 3: Shape + Table ────────────────────────────────────────────────────
let slide3 = prs.addSlide();
slide3.background = { color: "FFFFFF" };

slide3.addText("Data Table", {
  x: 0.5, y: 0.3,
  w: 12, h: 0.8,
  fontSize: 32,
  bold: true,
  color: "1E3A5F",
});

// Colored rectangle as accent bar
slide3.addShape(prs.ShapeType.rect, {
  x: 0.5, y: 1.0,
  w: 12, h: 0.08,
  fill: { color: "1E3A5F" },
  line: { color: "1E3A5F" },
});

// Table
const tableRows = [
  [
    { text: "Name",  options: { bold: true, color: "FFFFFF", fill: { color: "1E3A5F" } } },
    { text: "Role",  options: { bold: true, color: "FFFFFF", fill: { color: "1E3A5F" } } },
    { text: "Score", options: { bold: true, color: "FFFFFF", fill: { color: "1E3A5F" } } },
  ],
  ["Alice", "Engineer", "95"],
  ["Bob",   "Designer", "88"],
  ["Carol", "Manager",  "91"],
];

slide3.addTable(tableRows, {
  x: 1.5, y: 1.5,
  w: 10,
  fontSize: 18,
  border: { type: "solid", color: "CCCCCC" },
  rowH: 0.6,
});

// ── Save the file ─────────────────────────────────────────────────────────────
prs.writeFile({ fileName: "example.pptx" }).then(() => {
  console.log("✅ example.pptx created successfully!");
});
