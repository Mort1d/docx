/* eslint-disable @typescript-eslint/naming-convention -- The keys of objects here are paths of parts in a package */
import { describe, expect, it } from "vitest";

import { Packer } from "@export/packer/packer";
import { File } from "@file/file";
import { Paragraph, TextRun } from "@file/paragraph";
import { Table, TableCell, TableRow } from "@file/table";

import { ChartRun } from "../charts";
import { textOf, unzip, zip } from "../tests/zip";
import { type IPatch, type PatchDocumentOptions, PatchType, type TableRowsPatch, patchDocument } from "./from-docx";

const OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const CHART_EX = "http://schemas.microsoft.com/office/2014/relationships/chartEx";
const CHART_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";

const relationship = (id: string, type: string, target: string, mode = ""): string =>
    `<Relationship Id="${id}" Type="${type}" Target="${target}"${mode}/>`;
const relationshipsPart = (...relationships: readonly string[]): string =>
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${relationships.join("")}</Relationships>`;
const contentTypes = (...overrides: readonly string[]): string =>
    `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">${overrides.join("")}</Types>`;
const override = (path: string, contentType: string): string => `<Override PartName="${path}" ContentType="${contentType}"/>`;

const drawing = (id = "rId1", element = "c:chart"): string =>
    `<w:drawing><wp:inline><a:graphic><a:graphicData><${element} r:id="${id}"/></a:graphicData></a:graphic></wp:inline></w:drawing>`;
const FIELD = `<w:r><w:t>{{items.name}}</w:t></w:r>`;
const row = (content: string): string => `<w:tr><w:tc><w:p>${FIELD}<w:r>${content}</w:r></w:p></w:tc></w:tr>`;
const documentWith = (content: string): string =>
    `<w:document><w:body><w:tbl><w:tblPr/><w:tblGrid/>${content}</w:tbl><w:p/></w:body></w:document>`;

const text = (value: string): IPatch => ({ type: PatchType.PARAGRAPH, children: [new TextRun(value)] });
const items = (...names: readonly string[]): { readonly items: TableRowsPatch } => ({
    items: { type: PatchType.TABLE_ROWS, rows: names.map((name) => ({ name: text(name) })) },
});

const patch = async (
    data: Uint8Array,
    options: Pick<PatchDocumentOptions, "patches" | "comments">,
): Promise<ReadonlyMap<string, Uint8Array>> => unzip(await patchDocument({ outputType: "uint8array", data, ...options }));

const pathsIn = (files: ReadonlyMap<string, Uint8Array>, folder: string): readonly string[] =>
    [...files.keys()].filter((path) => path.startsWith(folder)).sort();

// The targets of the relationships that the charts in a part's XML refer to, in the order they are in it
const chartsOf = (files: ReadonlyMap<string, Uint8Array>, name = "document.xml"): readonly string[] => {
    const relationships = textOf(files, `word/_rels/${name}.rels`)!;
    return [...textOf(files, `word/${name}`)!.matchAll(/<cx?:chart [^>]*r:id="([^"]+)"/g)].map(([, id]) => {
        const targets = [...relationships.matchAll(/<Relationship [^>]*>/g)].filter(([found]) => found.includes(` Id="${id}"`));
        expect(targets).to.have.length(1);
        return / Target="([^"]+)"/.exec(targets[0][0])![1];
    });
};

const chart = (title: string): ChartRun =>
    new ChartRun({ type: "column", title, categories: ["Jan"], series: [{ name: "Sales", values: [10] }] });

describe("copyRepeatedCharts", () => {
    it("should give each copy of a repeated row its own copy of the row's chart, with the parts it refers to but its images", async () => {
        const workbook = new Uint8Array([0x50, 0x4b, 0x03, 0x04]);
        const files = await patch(
            zip({
                "[Content_Types].xml": contentTypes(
                    `<Default Extension="xlsx" ContentType="application/xlsx"/>`,
                    override("/word/charts/chart1.xml", CHART_CONTENT_TYPE),
                    override("/word/charts/Colors1.xml", "application/colors"),
                ),
                "word/document.xml": documentWith(row(drawing())),
                "word/_rels/document.xml.rels": relationshipsPart(relationship("rId1", `${OFFICE}/chart`, "charts/chart1.xml")),
                "word/charts/chart1.xml": `<c:chartSpace><c:externalData r:id="rId1"/></c:chartSpace>`,
                "word/charts/_rels/chart1.xml.rels": relationshipsPart(
                    relationship("rId1", `${OFFICE}/package`, "../embeddings/Sheet.xlsx"),
                    relationship("rId2", "urn:colors", "colors1.xml"),
                    relationship("rId3", `${OFFICE}/image`, "../media/image1.png"),
                    relationship("rId4", `${OFFICE}/hyperlink`, "https://example.com", ' TargetMode="External"'),
                    relationship("rId5", "urn:missing", "missing.xml"),
                ),
                "word/charts/Colors1.xml": "<colors/>",
                "word/embeddings/Sheet.xlsx": workbook,
                "word/media/image1.png": new Uint8Array([1]),
            }),
            { patches: items("Apples", "Pears", "Figs") },
        );

        expect(chartsOf(files)).to.deep.equal(["charts/chart1.xml", "charts/chart2.xml", "charts/chart3.xml"]);
        expect(pathsIn(files, "word/embeddings/")).to.deep.equal([
            "word/embeddings/Sheet.xlsx",
            "word/embeddings/Sheet1.xlsx",
            "word/embeddings/Sheet2.xlsx",
        ]);
        expect(files.get("word/embeddings/Sheet2.xlsx")).to.deep.equal(workbook);
        expect(pathsIn(files, "word/media/")).to.have.length(1);
        expect(textOf(files, "word/charts/chart3.xml")).to.equal(textOf(files, "word/charts/chart1.xml"));
        expect(textOf(files, "word/charts/_rels/chart3.xml.rels")).to.equal(
            relationshipsPart(
                relationship("rId1", `${OFFICE}/package`, "../embeddings/Sheet2.xlsx"),
                relationship("rId2", "urn:colors", "Colors3.xml"),
                relationship("rId3", `${OFFICE}/image`, "../media/image1.png"),
                relationship("rId4", `${OFFICE}/hyperlink`, "https://example.com", ' TargetMode="External"'),
                relationship("rId5", "urn:missing", "missing.xml"),
            ),
        );
        // The workbooks have the content type of their extension
        const types = textOf(files, "[Content_Types].xml")!;
        for (const index of [1, 2, 3]) {
            expect(types).to.contain(override(`/word/charts/chart${index}.xml`, CHART_CONTENT_TYPE));
            expect(types).to.contain(override(`/word/charts/Colors${index}.xml`, "application/colors"));
        }
        expect(types.match(/<Override /g)).to.have.length(6);
    });

    it("should copy docx's own charts, which patches put in a row that is repeated, or in more than one place", async () => {
        const template = await Packer.toBuffer(
            new File({
                sections: [
                    {
                        children: [
                            new Table({
                                rows: [
                                    new TableRow({
                                        children: [new TableCell({ children: [new Paragraph("{{orders.sales}} {{orders.items.name}}")] })],
                                    }),
                                ],
                            }),
                            new Paragraph("{{chart}}"),
                            new Paragraph("{{chart}}"),
                        ],
                    },
                ],
            }),
        );
        const files = await patch(template, {
            patches: {
                chart: { type: PatchType.PARAGRAPH, children: [chart("Twice")] },
                orders: {
                    type: PatchType.TABLE_ROWS,
                    rows: [{ sales: { type: PatchType.PARAGRAPH, children: [chart("Order")] }, ...items("Apples", "Pears") }],
                },
            },
        });

        const charts = chartsOf(files);
        expect(charts.map((path) => />(Order|Twice)</.exec(textOf(files, `word/${path}`)!)![1])).to.deep.equal([
            "Order",
            "Order",
            "Twice",
            "Twice",
        ]);
        const workbooks = charts.map(
            (path) => /Target="\.\.\/([^"]+\.xlsx)"/.exec(textOf(files, `word/${path.replace("charts/", "charts/_rels/")}.rels`)!)![1],
        );
        const types = textOf(files, "[Content_Types].xml")!;
        expect(new Set(charts).size).to.equal(4);
        expect(new Set(workbooks).size).to.equal(4);
        for (const path of [...charts, ...workbooks]) {
            expect(files.has(`word/${path}`)).to.equal(true);
            expect(types.split(`PartName="/word/${path}"`)).to.have.length(2);
        }
    });

    it("should copy the chart in a comment for each place the comment is on", async () => {
        const template = await Packer.toBuffer(new File({ sections: [{ children: [new Paragraph("here and here")] }] }));
        const files = await patch(template, {
            patches: {},
            comments: [{ text: "here", children: [new Paragraph({ children: [chart("Sales")] })] }],
        });

        expect(chartsOf(files, "comments.xml")).to.deep.equal(["charts/chart1.xml", "charts/chart2.xml"]);
    });

    it("should copy a chart once for a choice and its fallback, which are the same drawing", async () => {
        const both = (content: string): string =>
            `<mc:AlternateContent><mc:Choice>${content}</mc:Choice><mc:Fallback>${content}</mc:Fallback></mc:AlternateContent>`;
        const files = await patch(
            zip({
                "word/document.xml": documentWith(row(both(drawing() + drawing()) + both(drawing("rId2")))),
                "word/_rels/document.xml.rels": relationshipsPart(
                    relationship("rId1", `${OFFICE}/chart`, "charts/chart1.xml"),
                    relationship("rId2", `${OFFICE}/chart`, "charts/chart2.xml"),
                ),
                "word/charts/chart1.xml": "<c:chartSpace/>",
                "word/charts/chart2.xml": "<c:chartSpace/>",
            }),
            { patches: items("Apples", "Pears") },
        );

        // Each row has two drawings of the first chart, and then one of the second, each written as a choice and its fallback
        expect(chartsOf(files).map((path) => Number(/\d+/.exec(path)![0]))).to.deep.equal([1, 3, 1, 3, 2, 2, 4, 5, 4, 5, 6, 6]);
    });

    it("should copy the kinds of charts Office 2016 added, and what a chart refers to twice once, wherever the package keeps them", async () => {
        const files = await patch(
            zip({
                "word/document.xml": documentWith(row(drawing("rId1", "cx:chart"))),
                "word/_rels/document.xml.rels": relationshipsPart(relationship("rId1", CHART_EX, "/chartEx1.xml")),
                "chartEx1.xml": "<cx:chartSpace/>",
                "_rels/chartEx1.xml.rels": relationshipsPart(
                    relationship("rId1", `${OFFICE}/package`, "book.xlsx"),
                    relationship("rId2", `${OFFICE}/package`, "book.xlsx"),
                ),
                "book.xlsx": new Uint8Array([1]),
            }),
            { patches: items("Apples", "Pears") },
        );

        expect(chartsOf(files)).to.deep.equal(["/chartEx1.xml", "charts/chartEx1.xml"]);
        expect(textOf(files, "word/charts/_rels/chartEx1.xml.rels")!.match(/Target="[^"]+"/g)).to.deep.equal([
            'Target="book1.xlsx"',
            'Target="book1.xlsx"',
        ]);
    });

    it("should leave the drawings of a chart that the package doesn't have, and a document without charts, as they are", async () => {
        const template = (relationships: string): Uint8Array =>
            zip({ "word/document.xml": documentWith(row(drawing())), "word/_rels/document.xml.rels": relationships });

        for (const relationships of [
            relationshipsPart(relationship("rId1", `${OFFICE}/chart`, "charts/chart1.xml")),
            relationshipsPart(relationship("rId1", `${OFFICE}/settings`, "settings.xml")),
        ]) {
            const files = await patch(template(relationships), { patches: items("Apples", "Pears") });
            expect(textOf(files, "word/_rels/document.xml.rels")).to.equal(relationships);
            expect(textOf(files, "word/document.xml")!.match(/r:id="rId1"/g)).to.have.length(2);
        }
    });
});
