import { describe, expect, it } from "vitest";

import { Formatter } from "@export/formatter";
import { Body } from "@file/document/body";
import { Header } from "@file/header/header";
import { Table, TableCell, TableRow } from "@file/table";
import type { IXmlableObject } from "@file/xml-components";

import { Paragraph } from "../paragraph";
import { BookmarkEnd, BookmarkStart, isBlockRangeMarkup } from "./bookmark";

/** The element names directly inside `name`, in order, without its attributes. */
const childNames = (tree: IXmlableObject, name: string): readonly string[] => {
    const children: unknown = tree[name];
    if (!Array.isArray(children)) {
        return [];
    }
    return children.flatMap((child) => Object.keys(child).filter((key) => key !== "_attr"));
};

const row = (text: string): TableRow => new TableRow({ children: [new TableCell({ children: [new Paragraph(text)] })] });

describe("bookmark markup between blocks and rows", () => {
    it("tells bookmark markup apart from content", () => {
        expect(isBlockRangeMarkup(new BookmarkStart("a", 1))).to.equal(true);
        expect(isBlockRangeMarkup(new BookmarkEnd(1))).to.equal(true);
        expect(isBlockRangeMarkup(new Paragraph("text"))).to.equal(false);
    });

    it("writes a bookmark end between rows in place", () => {
        const table = new Table({ rows: [row("one"), new BookmarkEnd(1), row("two")] });

        expect(childNames(new Formatter().format(table), "w:tbl")).to.deep.equal(["w:tblPr", "w:tblGrid", "w:tr", "w:bookmarkEnd", "w:tr"]);
    });

    it("counts only rows for the default column widths", () => {
        const table = new Table({
            rows: [
                new TableRow({
                    children: [new TableCell({ children: [new Paragraph("a")] }), new TableCell({ children: [new Paragraph("b")] })],
                }),
                new BookmarkEnd(1),
            ],
        });
        const tree = new Formatter().format(table);
        const grid = (tree["w:tbl"] as readonly IXmlableObject[]).find((child) => "w:tblGrid" in child);

        expect(childNames(grid ?? {}, "w:tblGrid")).to.deep.equal(["w:gridCol", "w:gridCol"]);
    });

    it("carries a row span past a bookmark between the rows", () => {
        const table = new Table({
            rows: [
                new TableRow({ children: [new TableCell({ children: [new Paragraph("spans")], rowSpan: 2 })] }),
                new BookmarkEnd(1),
                new TableRow({ children: [] }),
            ],
        });
        const children = new Formatter().format(table)["w:tbl"] as readonly IXmlableObject[];
        const lastRow = children.at(-1) ?? {};

        expect(childNames(lastRow, "w:tr")).to.deep.equal(["w:tc"]);
    });

    it("adds no paragraph to a cell that ends with a paragraph and a bookmark end", () => {
        const cell = new TableCell({ children: [new Paragraph("text"), new BookmarkEnd(1)] });

        expect(childNames(new Formatter().format(cell), "w:tc")).to.deep.equal(["w:p", "w:bookmarkEnd"]);
    });

    it("still ends a cell with a paragraph when a table comes before the bookmark end", () => {
        const cell = new TableCell({ children: [new Table({ rows: [row("nested")] }), new BookmarkEnd(1)] });

        expect(childNames(new Formatter().format(cell), "w:tc")).to.deep.equal(["w:tbl", "w:bookmarkEnd", "w:p"]);
    });

    it("writes bookmark markup between blocks in a header", () => {
        const header = new Header(1);
        header.add(new Paragraph("first"));
        header.add(new BookmarkEnd(1));
        header.add(new Paragraph("second"));

        expect(childNames(new Formatter().format(header), "w:hdr")).to.deep.equal(["w:p", "w:bookmarkEnd", "w:p"]);
    });

    it("writes bookmark markup between blocks in the body", () => {
        const body = new Body();
        body.push(new Paragraph("first"));
        body.push(new BookmarkEnd(1));
        body.push(new Paragraph("second"));

        expect(childNames(new Formatter().format(body), "w:body")).to.deep.equal(["w:p", "w:bookmarkEnd", "w:p"]);
    });
});
