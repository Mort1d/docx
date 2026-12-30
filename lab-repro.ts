import { writeFileSync } from "node:fs";
import { Document, Footer, FootnoteReferenceRun, Header, Packer, Paragraph } from "docx";
import { ChartRun } from "docx/charts";

const sales = new ChartRun({ type: "column", title: "Sales", categories: ["Jan", "Feb"], series: [{ name: "2026", values: [10, 20] }] });
const chart = (): Paragraph => new Paragraph({ children: [sales] });
const doc = new Document({
    footnotes: { 1: { children: [chart()] } },
    sections: [
        {
            headers: { default: new Header({ children: [chart()] }) },
            footers: { default: new Footer({ children: [chart()] }) },
            children: [chart(), chart(), new Paragraph({ children: [sales, sales, new FootnoteReferenceRun(1)] })],
        },
    ],
});
writeFileSync("output.docx", await Packer.toBuffer(doc));
