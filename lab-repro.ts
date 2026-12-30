import * as fs from "fs";
import {
    CommentRangeEnd,
    CommentRangeStart,
    CommentReference,
    Document,
    FootnoteReferenceRun,
    IPatch,
    Packer,
    Paragraph,
    PatchType,
    Table,
    TableCell,
    TableRow,
    TextRun,
    patchDocument,
} from "docx";
import { strFromU8, unzipSync } from "fflate";

const xmlOf = (file: Uint8Array, path: string) => strFromU8(unzipSync(file)[path]);

const template = new Document({
    footnotes: { 1: { children: [new Paragraph("Excluding VAT")] } },
    comments: { children: [{ id: 0, author: "Ann", children: [new Paragraph("Is this the list price?")] }] },
    sections: [
        {
            children: [
                new Table({
                    rows: [
                        new TableRow({
                            children: [
                                new TableCell({
                                    children: [
                                        new Paragraph({
                                            children: [
                                                new CommentRangeStart(0),
                                                new TextRun("{{items.price}}"),
                                                new CommentRangeEnd(0),
                                                new TextRun({ children: [new CommentReference(0)] }),
                                                new FootnoteReferenceRun(1),
                                            ],
                                        }),
                                    ],
                                }),
                            ],
                        }),
                    ],
                }),
            ],
        },
    ],
});

const price = (text: string): { readonly price: IPatch } => ({ price: { type: PatchType.PARAGRAPH, children: [new TextRun(text)] } });
const OUT = ".";
for (const prices of [["1.20"], ["1.20", "0.90", "2.10"]]) {
    const output = await patchDocument({
        outputType: "nodebuffer",
        data: await Packer.toBuffer(template),
        patches: { items: { type: PatchType.TABLE_ROWS, rows: prices.map(price) } },
    });
    fs.writeFileSync(`${OUT}/repro-${prices.length}-rows.docx`, output);
    const ids = (path: string, tag: string) => [...xmlOf(output, path).matchAll(new RegExp(`<${tag} [^>]*w:id="(-?\\d+)"`, "g"))].map((m) => m[1]);
    console.log(`${prices.length} row(s): footnoteReference ${ids("word/document.xml", "w:footnoteReference")} -> footnotes ${ids("word/footnotes.xml", "w:footnote")}`);
    console.log(`          commentReference ${ids("word/document.xml", "w:commentReference")} -> comments ${ids("word/comments.xml", "w:comment")}`);
}
