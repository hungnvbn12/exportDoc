const express = require("express");
const bodyParser = require("body-parser");
const { Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType } = require("docx");

const app = express();
app.use(bodyParser.json({ limit: "5mb" }));

app.post("/export/docx", async (req, res) => {
    const { title, sections = [] } = req.body;

    const doc = new Document({
        sections: [
            {
                children: [
                    new Paragraph({
                        text: title ?? "HỢP ĐỒNG MẪU",
                        heading: HeadingLevel.TITLE,
                        alignment: AlignmentType.CENTER,
                    }),
                    ...sections.map(s =>
                        new Paragraph({
                            text: s,
                            spacing: { after: 300 }
                        })
                    )
                ],
            },
        ],
    });

    const buffer = await Packer.toBuffer(doc);
    
    res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.wordprocessingml.document");
    res.setHeader("Content-Disposition", "attachment; filename=export.docx");
    res.send(buffer);
});

app.listen(3001, () => console.log("DOCX server running on 3001"));
