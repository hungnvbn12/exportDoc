/**
 * DOCX Export Server v15-Pro-Dynamic-Fix
 * Supports: text, list, image, table, page-break
 * ZERO CORRUPT | Base64 SAFE | Dynamic Numbering | 12px Style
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
  Header,
  Footer,
  PageNumber,
  NumberFormat,
} = require("docx");

const app = express();
app.use(cors());
app.use(bodyParser.json({ limit: "50mb" }));

// Numbering Mapping (MATCHES ANGULAR EXACTLY)
// =============================================
const LIST_MAP = {
  6: { format: LevelFormat.DECIMAL, glyph: "" }, // 1.
  7: { format: LevelFormat.DECIMAL, glyph: "" }, // 1)
  8: { format: LevelFormat.UPPER_ROMAN, glyph: "" }, // I.
  12: { format: LevelFormat.LOWER_ROMAN, glyph: "" }, // i.
  9: { format: LevelFormat.UPPER_LETTER, glyph: "" }, // A.
  10: { format: LevelFormat.LOWER_LETTER, glyph: "" }, // a)
  11: { format: LevelFormat.LOWER_LETTER, glyph: "" }, // a.
  0: { format: LevelFormat.BULLET, glyph: "•" }, // Disk
  1: { format: LevelFormat.BULLET, glyph: "○" }, // Circle
  2: { format: LevelFormat.BULLET, glyph: "▪" }, // Square
};

// =============================================
// Numbering Text Mapping (Fix "." vs ")")
// =============================================
const getListText = (format) => {
  const map = LIST_MAP[format];
  if (!map) return "%1.";

  // Bullet = glyph
  if (map.format === LevelFormat.BULLET) {
    return map.glyph;
  }

  // Number formatted
  switch (format) {
    case 7:
    case 10:
      return "%1)";
    default:
      return "%1.";
  }
};

// SAFE HELPERS
const safeParagraph = (text) => new Paragraph(String(text ?? "").trim() || " ");

const decodeHTML = (html) =>
  he.decode((html || "").replace(/<[^>]+>/g, "")).trim();

// MIME TYPE MAP
const mimeToType = (mime) => {
  if (!mime) return "jpg";
  const lower = mime.toLowerCase();
  if (lower.includes("png")) return "png";
  if (lower.includes("jpeg") || lower.includes("jpg")) return "jpg";
  return "jpg";
};

// ==============================================================
// BUILD NUMBERING (SAME STRUCTURE AS THE OFFICIAL DOCX EXAMPLE)
// ==============================================================

const buildNumbering = (format) => {
  const map = LIST_MAP[format];
  console.log("format", format);

  console.log("map", map);
  const ref = `customList_${format}`;

  return {
    reference: ref,
    config: [
      {
        reference: ref,
        levels: [
          {
            level: 0,
            format: map.format,
            text: getListText(format),
            alignment: AlignmentType.START,
            style: {
              paragraph: {
                indent: { left: 720, hanging: 360 },
              },
            },
          },
        ],
      },
    ],
  };
};

// IMAGE
const buildImage = (html) => {
  const match = html?.match(/src="([^"]+)"/);
  if (!match) return safeParagraph("[INVALID IMAGE]");

  const base64Url = match[1];
  if (!base64Url.startsWith("data:"))
    return safeParagraph("[EXTERNAL IMAGE NOT SUPPORTED]");

  const mimeMatch = base64Url.match(/data:([^;]+);base64,/);
  const mime = mimeMatch?.[1] || "";

  const base64 = base64Url.split(",")[1]?.replace(/\s+/g, "");
  if (!base64) return safeParagraph("[INVALID BASE64]");

  let buffer;
  try {
    buffer = Buffer.from(base64, "base64");
  } catch {
    return safeParagraph("[BASE64 DECODE FAILED]");
  }

  return new Paragraph({
    children: [
      new ImageRun({
        type: mimeToType(mime),
        data: buffer,
        transformation: { width: 400, height: 300 },
      }),
    ],
  });
};

// TABLE
function buildTable(tbl) {
  if (!tbl?.data || !Array.isArray(tbl.data))
    return safeParagraph("[INVALID TABLE]");

  const rows = [];

  if (Array.isArray(tbl.header)) {
    rows.push(
      new TableRow({
        children: tbl.header.map(
          (h) =>
            new TableCell({
              children: [
                new Paragraph({
                  children: [new TextRun({ text: h, bold: true })],
                }),
              ],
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

  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows,
  });
}

function buildMultiColumnTable(paragraph) {
  const colCount = paragraph.layout ?? 1;

  // layout = 1 → không dựng bảng
  if (colCount <= 1 || !paragraph.columns) return null;

  const cells = paragraph.columns.map((col) => {
    const contentParagraphs = [];

    col.blocks?.forEach((block) => {
      switch (block.type) {
        case "text":
          if (block.content?.includes("<img")) {
            contentParagraphs.push(buildImage(block.content));
          } else {
            contentParagraphs.push(safeParagraph(decodeHTML(block.content)));
          }
          break;

        case "image":
          contentParagraphs.push(buildImage(block.content));
          break;

        case "table":
          contentParagraphs.push(buildTable(block.content));
          break;

        case "page-break":
          contentParagraphs.push(buildPageBreak());
          break;
      }
    });

    return new TableCell({
      children: contentParagraphs.length
        ? contentParagraphs
        : [safeParagraph(" ")],
      width: { size: 100 / colCount, type: WidthType.PERCENTAGE },
      borders: {
        top: { style: "none", size: 0, color: "FFFFFF" },
        bottom: { style: "none", size: 0, color: "FFFFFF" },
        left: { style: "none", size: 0, color: "FFFFFF" },
        right: { style: "none", size: 0, color: "FFFFFF" },
      },
    });
  });

  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    borders: {
      top: { style: "none", size: 0, color: "FFFFFF" },
      bottom: { style: "none", size: 0, color: "FFFFFF" },
      left: { style: "none", size: 0, color: "FFFFFF" },
      right: { style: "none", size: 0, color: "FFFFFF" },
      insideHorizontal: { style: "none", size: 0, color: "FFFFFF" },
      insideVertical: { style: "none", size: 0, color: "FFFFFF" },
    },
    rows: [
      new TableRow({
        children: cells,
      }),
    ],
  });
}

const buildPageBreak = () =>
  new Paragraph({
    children: [new PageBreak()],
  });

function buildHeader(json) {
  if (!json.header?.enabled || !json.header.content) return undefined;

  const alignMap = {
    left: AlignmentType.LEFT,
    center: AlignmentType.CENTER,
    right: AlignmentType.RIGHT,
  };

  const align = alignMap[json.header.align] ?? AlignmentType.LEFT;

  // replace {page} + {total}
  const runs = [];
  const parts = json.header.content.split(/(\{page\}|\{total\})/g);

  parts.forEach((p) => {
    if (p === "{page}") {
      runs.push(PageNumber.CURRENT);
    } else if (p === "{total}") {
      runs.push(PageNumber.TOTAL_PAGES);
    } else {
      runs.push(new TextRun(p));
    }
  });

  return new Header({
    children: [
      new Paragraph({
        alignment: align,
        children: runs,
      }),
    ],
  });
}

function buildFooter(json) {
  if (!json.footer?.enabled || !json.footer.content) return undefined;

  const alignMap = {
    left: AlignmentType.LEFT,
    center: AlignmentType.CENTER,
    right: AlignmentType.RIGHT,
  };

  const align = alignMap[json.footer.align] ?? AlignmentType.CENTER;

  const runs = [];
  const parts = json.footer.content.split(/(\{page\}|\{total\})/g);

  parts.forEach((p) => {
    if (p === "{page}") {
      runs.push(PageNumber.CURRENT);
    } else if (p === "{total}") {
      runs.push(PageNumber.TOTAL_PAGES);
    } else {
      runs.push(new TextRun(p));
    }
  });

  return new Footer({
    children: [
      new Paragraph({
        alignment: align,
        children: runs,
      }),
    ],
  });
}

// ======================================================
// DOC BUILDER
// ======================================================
function buildDoc(json) {
  const children = [];
  const rawFormat = json.listFormat ?? -1;
  const listFormat = Number(rawFormat);

  const numbering = buildNumbering(listFormat);

  // TITLE
  if (json.title) {
    children.push(
      new Paragraph({
        text: json.title,
        heading: HeadingLevel.HEADING_1,
      })
    );
  }

  // CONTENT
  json.paragraphs?.forEach((paragraph) => {
    const tbl = buildMultiColumnTable(paragraph);

    // Nếu layout >= 2 → dùng bảng
    if (tbl) {
      children.push(tbl);
      return;
    }

    // layout = 1 → xử lý như cũ
    paragraph.columns?.forEach((col) =>
      col.blocks?.forEach((block) => {
        switch (block.type) {
          case "text":
            if (block.content?.includes("<img")) {
              children.push(buildImage(block.content));
            } else {
              children.push(safeParagraph(decodeHTML(block.content)));
            }
            break;

          case "image":
            children.push(buildImage(block.content));
            break;

          case "table":
            children.push(buildTable(block.content));
            break;

          case "page-break":
            children.push(buildPageBreak());
            break;
        }
      })
    );
  });

  // LIST (dynamic)
  json.children?.forEach((sub) =>
    children.push(
      new Paragraph({
        text: sub.title,
        numbering: {
          reference: numbering.reference,
          level: 0,
        },
      })
    )
  );

  const header = buildHeader(json);
  const footer = buildFooter(json);

  const imagedata =
    "data:image/jpeg;base64,/9j/4AAQSkZJRgABAQAAAQABAAD/" +
    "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";

  const base641 = imagedata.split(",")[1];
  const buffer1 = Buffer.from(base641, "base64");
  return new Document({
    styles: {
      default: {
        document: { run: { font: "Arial", size: 24 } },
      },
    },
    numbering: {
      config: numbering.config,
    },
    sections: [
      {
        properties: {
          page: {
            pageNumbers: {
              start: 1,
              formatType: NumberFormat.DECIMAL,
            },
          },
        },
        headers: {
          default: new Header({
            children: [
              new Paragraph({
                children: [
                  new ImageRun({
                    type: "png",
                    data: buffer1,
                    transformation: {
                      width: 40,
                      height: 40,
                    },
                  }),
                  new TextRun("Foo Bar corp. "),
                  new TextRun({
                    children: ["Page Number ", PageNumber.CURRENT],
                  }),
                  new TextRun({
                    children: [" to ", PageNumber.TOTAL_PAGES],
                  }),
                ],
                border: {
                  bottom: {
                    color: "auto",
                    space: 1,
                    style: "single",
                    size: 6,
                  },
                },
              }),
            ],
          }),
        },
        footers: {
          default: new Footer({
            children: [
              new Paragraph({
                alignment: AlignmentType.CENTER,
                children: [
                  new TextRun("Foo Bar corp. "),
                  new TextRun({
                    children: ["Page Number: ", PageNumber.CURRENT],
                  }),
                  new TextRun({
                    children: [" to ", PageNumber.TOTAL_PAGES],
                  }),
                ],
              }),
            ],
          }),
        },
        children,
      },
    ],
  });
}

// API
app.post("/export-docx", async (req, res) => {
  try {
    const doc = buildDoc(req.body);
    const buffer = await Packer.toBuffer(doc);

    res.setHeader(
      "Content-Type",
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    );
    res.setHeader("Content-Disposition", "attachment; filename=contract.docx");
    res.send(buffer);
  } catch (err) {
    console.error("❌ Export failed:", err);
    res.status(500).send("Export failed");
  }
});

app.listen(3100, () =>
  console.log(
    "🚀 DOCX Export v15-Pro-Dynamic-Fix running at http://localhost:3100"
  )
);
