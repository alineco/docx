// Bookmarks between blocks: around paragraphs and tables, between table rows, and inside a table cell

import * as fs from "fs";
import {
    BookmarkEnd,
    BookmarkStart,
    Document,
    InternalHyperlink,
    Packer,
    Paragraph,
    Table,
    TableCell,
    TableRow,
    TextRun,
    WidthType,
} from "docx";

// A bookmark's start and end share a numeric id, which must be unique within the document
const doc = new Document({
    sections: [
        {
            children: [
                new Paragraph({
                    children: [
                        new InternalHyperlink({
                            anchor: "results",
                            children: [new TextRun({ text: "Go to the results", style: "Hyperlink" })],
                        }),
                    ],
                }),
                // Around a paragraph and a table
                new BookmarkStart("results", 1),
                new Paragraph("Results"),
                new Table({
                    width: { size: 100, type: WidthType.PERCENTAGE },
                    rows: [
                        new TableRow({ children: [new TableCell({ children: [new Paragraph("Header row")] })] }),
                        // Between table rows
                        new BookmarkStart("firstResult", 2),
                        new TableRow({
                            children: [
                                // Inside a cell, around its paragraph
                                new TableCell({ children: [new BookmarkStart("firstValue", 3), new Paragraph("42"), new BookmarkEnd(3)] }),
                            ],
                        }),
                        new BookmarkEnd(2),
                    ],
                }),
                new BookmarkEnd(1),
            ],
        },
    ],
});

Packer.toBuffer(doc).then((buffer) => {
    fs.writeFileSync("102-block-level-bookmarks.docx", buffer);
});
