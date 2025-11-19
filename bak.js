/**
 * DOCX Export Server v15-Pro-Final
 * Supports: text, list, image, table, page-break
 * ZERO CORRUPT | Base64 SAFE | Dynamic Numbering
 */
const express = require("express");
const cors = require("cors");
const bodyParser = require("body-parser");
const he = require("he");

const {
  Document,
  Packer,
  Paragraph,
  TextRun,
  HeadingLevel,
  ImageRun,
  Table,
  TableRow,
  TableCell,
  WidthType,
  PageBreak,
  LevelFormat,
  AlignmentType,
} = require("docx");

const app = express();
app.use(cors());
app.use(bodyParser.json({ limit: "50mb" }));

// =====================
// LIST FORMAT MAP
// =====================
const LIST_MAP = {
  6: LevelFormat.DECIMAL,
  7: LevelFormat.DECIMAL,
  8: LevelFormat.UPPER_ROMAN,
  12: LevelFormat.LOWER_ROMAN,
  9: LevelFormat.UPPER_LETTER,
  10: LevelFormat.LOWER_LETTER,
  11: LevelFormat.LOWER_LETTER,
  0: LevelFormat.BULLET,
  1: LevelFormat.BULLET,
  2: LevelFormat.BULLET,
};

const getListText = (format) => {
  switch (format) {
    case 7:
    case 10:
      return "%1)"; // 1), a)
    default:
      return "%1."; // 1., I., A., a., i.
  }
};

// =====================
// HELPERS
// =====================
const safeParagraph = (txt) => new Paragraph(String(txt ?? "").trim() || " ");
const decodeHTML = (html) => he.decode((html || "").replace(/<[^>]+>/g, "")).trim();

// =====================
// NUMBERING CONFIG
// =====================
const buildNumbering = (format) => ({
  config: [
    {
      reference: "subList",
      levels: [
        {
          level: 0,
          format: LIST_MAP[format] ?? LevelFormat.DECIMAL,
          text: getListText(format),
          alignment: AlignmentType.LEFT,
          indent: { left: 720, hanging: 360 },
        },
      ],
    },
  ],
});

// =====================
// IMAGE
// =====================
const buildImage = (html) => {
  const match = html?.match(/src="([^"]+)"/);
  if (!match) return safeParagraph("[INVALID IMAGE TAG]");

  const base64Url = match[1];
  if (!base64Url.startsWith("data:"))
    return safeParagraph("[EXTERNAL IMAGE UNSUPPORTED]");

  const base64 = base64Url.split(",")[1]?.replace(/\s+/g, "");
  if (!base64) return safeParagraph("[INVALID BASE64 DATA]");

  let buffer;
  try {
    buffer = Buffer.from(base64, "base64");
  } catch {
    return safeParagraph("[BASE64 PARSE ERROR]");
  }

  return new Paragraph({
    children: [
      new ImageRun({
        data: buffer,
        type: "jpg",
        transformation: { width: 480, height: 300 },
      }),
    ],
  });
};

// =====================
// TABLE
// =====================
const buildTable = (tbl) => {
  if (!tbl?.data) return safeParagraph("[INVALID TABLE]");

  const rows = [];

  if (Array.isArray(tbl.header)) {
    rows.push(
      new TableRow({
        children: tbl.header.map(
          (h) =>
            new TableCell({
              children: [new Paragraph(new TextRun({ text: h, bold: true }))],
            })
        ),
      })
    );
  }

  tbl.data.forEach((row) =>
    rows.push(
      new TableRow({
        children: row.map(
          (cell) => new TableCell({ children: [safeParagraph(cell)] })
        ),
      })
    )
  );

  return new Table({ width: { size: 100, type: WidthType.PERCENTAGE }, rows });
};

const buildPageBreak = () => new Paragraph({ children: [new PageBreak()] });

// =====================
// DOC BUILDER
// =====================
function buildDoc(json) {
  const children = [];
  const format = json.listFormat ?? 6;

  const numbering = buildNumbering(format);

  if (json.title) {
    children.push(new Paragraph({ text: json.title, heading: HeadingLevel.HEADING_1 }));
  }

  json.paragraphs?.forEach((p) =>
    p.columns?.forEach((col) =>
      col.blocks?.forEach((block) => {
        if (!block?.type) return;
        if (block.type === "text") {
          if (block.content.includes("<img")) children.push(buildImage(block.content));
          else children.push(safeParagraph(decodeHTML(block.content)));
        }
        if (block.type === "image") children.push(buildImage(block.content));
        if (block.type === "table") children.push(buildTable(block.content));
        if (block.type === "page-break") children.push(buildPageBreak());
      })
    )
  );

  json.children?.forEach((sub) =>
    children.push(
      new Paragraph({
        text: sub.title,
        numbering: { reference: "subList", level: 0 },
      })
    )
  );

  return new Document({
    numbering,
    styles: {
      default: {
        document: {
          run: { font: "Arial", size: 24 }, // 12px
        },
      },
    },
    sections: [{ children }],
  });
}

// =====================
// API
// =====================
app.post("/export-docx", async (req, res) => {
  try {
    const buffer = await Packer.toBuffer(buildDoc(req.body));

    res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.wordprocessingml.document");
    res.setHeader("Content-Disposition", "attachment; filename=contract.docx");
    res.send(buffer);
  } catch (err) {
    console.error("❌ Export failed:", err);
    res.status(500).send("Export failed");
  }
});

app.listen(3100, () => console.log("🚀 DOCX Export v15-Pro-Final running at http://localhost:3100"));
