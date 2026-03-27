/**
 * Roku-branded memo generator using docx-js.
 * Called from Python: node scripts/make_docx.js config.json
 */

const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  Header, Footer, AlignmentType, BorderStyle, WidthType, ShadingType,
  VerticalAlign, PageNumber, PageBreak, ImageRun, LevelFormat,
  HeadingLevel, UnderlineType,
} = require("docx");
const fs = require("fs");

// ── Config ─────────────────────────────────────────────────────────────────
const config  = JSON.parse(fs.readFileSync(process.argv[2], "utf8"));
const { memo_text, chart_paths, output_path, generated_date } = config;

// ── Roku brand palette (hex strings for docx) ─────────────────────────────
const R_PURPLE  = "6C1BCA";   // Roku purple
const R_LIGHT   = "F0EBF8";   // Very light purple background
const R_DARK    = "1A1A2E";   // Near-black for text
const R_GRAY    = "F5F5F5";   // Light gray background
const R_BORDER  = "DDDDDD";   // Table/rule gray
const R_WARNING = "FFF3E0";   // Soft amber for risks section

// Page geometry (US Letter, 1" margins except left = 1.25")
const PAGE_W   = 12240;
const PAGE_H   = 15840;
const MARGIN_T = 1440;
const MARGIN_B = 1440;
const MARGIN_L = 1800;  // 1.25 in
const MARGIN_R = 1440;
const CONTENT_W = PAGE_W - MARGIN_L - MARGIN_R;  // 9000 DXA

// ── Helpers ────────────────────────────────────────────────────────────────

/** Split text on **bold** markdown into TextRun array */
function boldRuns(text, opts = {}) {
  const { size = 22, color = R_DARK, italic = false } = opts;
  const runs = [];
  const parts = text.split(/(\*\*[^*]+\*\*)/);
  for (const part of parts) {
    if (!part) continue;
    if (part.startsWith("**") && part.endsWith("**")) {
      runs.push(new TextRun({ text: part.slice(2, -2), bold: true, font: "Arial", size, color, italics: italic }));
    } else {
      runs.push(new TextRun({ text: part, font: "Arial", size, color, italics: italic }));
    }
  }
  return runs.length ? runs : [new TextRun({ text, font: "Arial", size, color })];
}

/** Thin horizontal rule in Roku purple */
function rule(color = R_PURPLE, thickness = 6) {
  return new Paragraph({
    border: { bottom: { style: BorderStyle.SINGLE, size: thickness, color, space: 1 } },
    spacing: { after: 0 },
  });
}

/** Empty spacer paragraph */
function space(after = 120) {
  return new Paragraph({ spacing: { after } });
}

/** Section header — Roku purple bold text + underline rule */
function sectionHeader(label) {
  return [
    new Paragraph({
      children: [new TextRun({ text: label, bold: true, font: "Arial", size: 26, color: R_PURPLE })],
      spacing: { before: 280, after: 60 },
    }),
    rule(R_PURPLE, 4),
    space(100),
  ];
}

/** Callout box using a 1-cell table with colored background */
function calloutBox(paragraphs, bgColor = R_LIGHT, borderColor = R_PURPLE) {
  const border = { style: BorderStyle.SINGLE, size: 4, color: borderColor };
  return new Table({
    width: { size: CONTENT_W, type: WidthType.DXA },
    columnWidths: [CONTENT_W],
    rows: [
      new TableRow({
        children: [
          new TableCell({
            width: { size: CONTENT_W, type: WidthType.DXA },
            shading: { fill: bgColor, type: ShadingType.CLEAR },
            borders: {
              top: border, bottom: border,
              left: { style: BorderStyle.SINGLE, size: 18, color: borderColor },
              right: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
            },
            margins: { top: 120, bottom: 120, left: 180, right: 180 },
            children: paragraphs,
          }),
        ],
      }),
    ],
  });
}

// ── Parse memo text into structured sections ───────────────────────────────

function parseMemo(text) {
  const lines = text.replace(/\r\n/g, "\n").split("\n");
  const sections = [];
  let current = { header: null, items: [] };

  for (const raw of lines) {
    const line = raw.trim();

    if (!line || line === "---") {
      current.items.push({ type: "space" });
      continue;
    }

    // ALL CAPS section header detection
    const letters = line.replace(/[^A-Za-z]/g, "");
    const isHeader = letters.length >= 3
      && letters === letters.toUpperCase()
      && !line.startsWith("**")
      && !line.startsWith("-")
      && !/^\d+\./.test(line)
      && !/^TO:|^FROM:|^DATE:|^SUBJECT:/.test(line);

    if (isHeader) {
      sections.push(current);
      current = { header: line, items: [] };
      continue;
    }

    // Metadata lines (TO:, FROM:, etc.)
    if (/^(TO|FROM|DATE|SUBJECT):/i.test(line)) {
      current.items.push({ type: "meta", text: line });
      continue;
    }

    // Bullet
    if (line.startsWith("- ") || line.startsWith("• ")) {
      current.items.push({ type: "bullet", text: line.slice(2) });
      continue;
    }

    // Numbered
    const numMatch = line.match(/^(\d+)\.\s+(.*)/);
    if (numMatch) {
      current.items.push({ type: "numbered", num: parseInt(numMatch[1]), text: numMatch[2] });
      continue;
    }

    current.items.push({ type: "para", text: line });
  }
  sections.push(current);
  return sections.filter(s => s.header || s.items.some(i => i.type !== "space"));
}

// ── Build document body ────────────────────────────────────────────────────

function buildBody(sections) {
  const children = [];

  // Bullet numbering config
  const NUMBERING_CONFIG = {
    config: [
      {
        reference: "bullets",
        levels: [{
          level: 0, format: LevelFormat.BULLET, text: "\u2022",
          alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 540, hanging: 360 } } },
        }],
      },
      {
        reference: "numbers",
        levels: [{
          level: 0, format: LevelFormat.DECIMAL, text: "%1.",
          alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 540, hanging: 360 } } },
        }],
      },
    ],
  };

  for (const section of sections) {
    if (!section.header && !section.items.length) continue;

    const h = section.header;
    const items = section.items.filter(i => i.type !== "space");
    if (!items.length && !h) continue;

    // ── MEMORANDUM / header metadata block ──────────────────────────────
    if (!h || h === "MEMORANDUM") {
      const metaItems = section.items.filter(i => i.type === "meta");
      if (metaItems.length) {
        const borderStyle = { style: BorderStyle.SINGLE, size: 1, color: R_BORDER };
        const metaRows = metaItems.map(item => {
          const [label, ...rest] = item.text.split(":");
          const value = rest.join(":").trim();
          return new TableRow({
            children: [
              new TableCell({
                width: { size: 1800, type: WidthType.DXA },
                shading: { fill: R_GRAY, type: ShadingType.CLEAR },
                borders: { top: borderStyle, bottom: borderStyle, left: borderStyle, right: borderStyle },
                margins: { top: 80, bottom: 80, left: 120, right: 120 },
                children: [new Paragraph({
                  children: [new TextRun({ text: label.toUpperCase(), bold: true, font: "Arial", size: 20, color: R_PURPLE })],
                })],
              }),
              new TableCell({
                width: { size: CONTENT_W - 1800, type: WidthType.DXA },
                borders: { top: borderStyle, bottom: borderStyle, left: borderStyle, right: borderStyle },
                margins: { top: 80, bottom: 80, left: 120, right: 120 },
                children: [new Paragraph({
                  children: boldRuns(value, { size: 20 }),
                })],
              }),
            ],
          });
        });
        children.push(
          new Table({
            width: { size: CONTENT_W, type: WidthType.DXA },
            columnWidths: [1800, CONTENT_W - 1800],
            rows: metaRows,
          }),
          space(200),
        );
      }
      continue;
    }

    // ── EXECUTIVE SUMMARY → purple callout box ──────────────────────────
    if (h === "EXECUTIVE SUMMARY") {
      children.push(...sectionHeader("EXECUTIVE SUMMARY"));
      const paras = items.filter(i => i.type === "para").map(i =>
        new Paragraph({
          children: boldRuns(i.text, { size: 22, italic: true }),
          spacing: { after: 80 },
        })
      );
      if (paras.length) {
        children.push(calloutBox(paras, R_LIGHT, R_PURPLE), space(200));
      }
      continue;
    }

    // ── BOTTOM LINE → dark purple callout ────────────────────────────────
    if (h === "BOTTOM LINE") {
      children.push(...sectionHeader("BOTTOM LINE"));
      const paras = items.filter(i => i.type === "para").map(i =>
        new Paragraph({
          children: boldRuns(i.text, { size: 22, color: R_DARK }),
          spacing: { after: 0 },
        })
      );
      if (paras.length) {
        children.push(calloutBox(paras, R_LIGHT, R_PURPLE));
      }
      continue;
    }

    // ── RISKS → amber callout ─────────────────────────────────────────────
    const isRisks = /RISK|WATCH/i.test(h);
    if (isRisks) {
      children.push(...sectionHeader(h));
      const bullets = items.filter(i => i.type === "bullet" || i.type === "para");
      const paras = bullets.map(i =>
        new Paragraph({
          numbering: i.type === "bullet" ? { reference: "bullets", level: 0 } : undefined,
          children: boldRuns(i.text, { size: 22 }),
          spacing: { after: 80 },
        })
      );
      if (paras.length) {
        children.push(calloutBox(paras, R_WARNING, "E67E22"), space(200));
      }
      continue;
    }

    // ── All other sections ────────────────────────────────────────────────
    children.push(...sectionHeader(h));

    for (const item of items) {
      if (item.type === "bullet") {
        children.push(new Paragraph({
          numbering: { reference: "bullets", level: 0 },
          children: boldRuns(item.text, { size: 22 }),
          spacing: { after: 80 },
        }));
      } else if (item.type === "numbered") {
        children.push(new Paragraph({
          numbering: { reference: "numbers", level: 0 },
          children: boldRuns(item.text, { size: 22 }),
          spacing: { after: 100 },
        }));
      } else if (item.type === "para") {
        children.push(new Paragraph({
          children: boldRuns(item.text, { size: 22 }),
          spacing: { after: 100 },
          alignment: AlignmentType.JUSTIFIED,
        }));
      }
    }
    children.push(space(100));
  }

  return { children, numbering: NUMBERING_CONFIG };
}

// ── Header & Footer ────────────────────────────────────────────────────────

function makeHeader() {
  const borderStyle = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
  return new Header({
    children: [
      new Table({
        width: { size: CONTENT_W, type: WidthType.DXA },
        columnWidths: [CONTENT_W * 0.65 | 0, CONTENT_W - (CONTENT_W * 0.65 | 0)],
        rows: [
          new TableRow({
            children: [
              new TableCell({
                width: { size: CONTENT_W * 0.65 | 0, type: WidthType.DXA },
                shading: { fill: R_PURPLE, type: ShadingType.CLEAR },
                borders: { top: borderStyle, bottom: borderStyle, left: borderStyle, right: borderStyle },
                margins: { top: 100, bottom: 100, left: 140, right: 140 },
                verticalAlign: VerticalAlign.CENTER,
                children: [new Paragraph({
                  children: [new TextRun({ text: "THE ROKU CHANNEL", bold: true, font: "Arial", size: 20, color: "FFFFFF" })],
                })],
              }),
              new TableCell({
                width: { size: CONTENT_W - (CONTENT_W * 0.65 | 0), type: WidthType.DXA },
                shading: { fill: R_PURPLE, type: ShadingType.CLEAR },
                borders: { top: borderStyle, bottom: borderStyle, left: borderStyle, right: borderStyle },
                margins: { top: 100, bottom: 100, left: 140, right: 140 },
                verticalAlign: VerticalAlign.CENTER,
                children: [new Paragraph({
                  alignment: AlignmentType.RIGHT,
                  children: [new TextRun({ text: "Strategy Intelligence", font: "Arial", size: 18, color: "E0D0F5", italics: true })],
                })],
              }),
            ],
          }),
        ],
      }),
    ],
  });
}

function makeFooter() {
  return new Footer({
    children: [
      rule(R_BORDER, 2),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        children: [
          new TextRun({ text: `Confidential  |  ${generated_date}  |  Page `, font: "Arial", size: 16, color: "888888" }),
          new TextRun({ children: [PageNumber.CURRENT], font: "Arial", size: 16, color: "888888" }),
          new TextRun({ text: " of ", font: "Arial", size: 16, color: "888888" }),
          new TextRun({ children: [PageNumber.TOTAL_PAGES], font: "Arial", size: 16, color: "888888" }),
        ],
        spacing: { before: 80 },
      }),
    ],
  });
}

// ── Charts page ────────────────────────────────────────────────────────────

function buildChartsPage(chartPaths) {
  if (!chartPaths || !chartPaths.length) return [];

  const children = [
    new Paragraph({ children: [new PageBreak()] }),
    new Paragraph({
      children: [new TextRun({ text: "DATA VISUALIZATIONS", bold: true, font: "Arial", size: 28, color: R_PURPLE })],
      spacing: { after: 60 },
    }),
    rule(R_PURPLE, 6),
    space(160),
    new Paragraph({
      children: [new TextRun({ text: "Supporting charts generated from uploaded dataset.", font: "Arial", size: 20, color: "888888", italics: true })],
      spacing: { after: 240 },
    }),
  ];

  for (const { title, path: imgPath } of chartPaths) {
    if (!fs.existsSync(imgPath)) continue;
    const imgData = fs.readFileSync(imgPath);

    children.push(
      new Paragraph({
        children: [new TextRun({ text: title, bold: true, font: "Arial", size: 22, color: R_DARK })],
        spacing: { before: 200, after: 80 },
        border: { bottom: { style: BorderStyle.SINGLE, size: 2, color: R_BORDER, space: 1 } },
      }),
      space(80),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        children: [
          new ImageRun({
            type: "png",
            data: imgData,
            transformation: { width: 540, height: 340 },
            altText: { title, description: `Chart: ${title}`, name: title },
          }),
        ],
        spacing: { after: 240 },
      }),
    );
  }

  return children;
}

// ── Assemble document ──────────────────────────────────────────────────────

const sections_parsed = parseMemo(memo_text);
const { children: bodyChildren, numbering } = buildBody(sections_parsed);
const chartsChildren = buildChartsPage(chart_paths || []);

const doc = new Document({
  numbering,
  styles: {
    default: {
      document: { run: { font: "Arial", size: 22, color: R_DARK } },
    },
  },
  sections: [{
    properties: {
      page: {
        size: { width: PAGE_W, height: PAGE_H },
        margin: { top: MARGIN_T, bottom: MARGIN_B, left: MARGIN_L, right: MARGIN_R,
                  header: 400, footer: 400 },
      },
    },
    headers: { default: makeHeader() },
    footers: { default: makeFooter() },
    children: [
      // Document title block
      space(200),
      new Paragraph({
        children: [new TextRun({ text: "Strategy Intelligence Memo", bold: true, font: "Arial", size: 40, color: R_DARK })],
        spacing: { after: 40 },
      }),
      rule(R_PURPLE, 8),
      space(200),
      ...bodyChildren,
      ...chartsChildren,
    ],
  }],
});

Packer.toBuffer(doc).then(buf => {
  fs.writeFileSync(output_path, buf);
  process.stdout.write("OK:" + output_path);
}).catch(err => {
  process.stderr.write("ERROR:" + err.message);
  process.exit(1);
});
