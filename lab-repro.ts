import * as fs from "fs";
import { Document, Packer, Paragraph, patchDocument, PatchType, Table, TableCell, TableRow, TextRun } from "docx";
import { ChartRun } from "docx/charts";

const sales = new ChartRun({ type: "column", title: "Sales", categories: ["Jan", "Feb"], series: [{ name: "2026", values: [10, 20] }] });

const template = new Document({
    sections: [
        {
            children: [
                new Table({
                    rows: [
                        new TableRow({
                            children: [new TableCell({ children: [new Paragraph({ children: [new TextRun("{{items.name}}"), sales] })] })],
                        }),
                    ],
                }),
            ],
        },
    ],
});

const name = (text: string) => ({ name: { type: PatchType.PARAGRAPH, children: [new TextRun(text)] } });

const output = await patchDocument({
    outputType: "nodebuffer",
    data: await Packer.toBuffer(template),
    patches: { items: { type: PatchType.TABLE_ROWS, rows: [name("Apples"), name("Pears")] } },
});
fs.writeFileSync("output.docx", output);
