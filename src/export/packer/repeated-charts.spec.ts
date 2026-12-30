import { describe, expect, it } from "vitest";

import { File } from "@file/file";
import { FootnoteReferenceRun } from "@file/footnotes";
import { Header } from "@file/header";
import { Paragraph, TextRun } from "@file/paragraph";

import { ChartRun } from "../../charts";
import { textOf, unzip } from "../../tests/zip";
import { Compiler } from "./next-compiler";
import { Packer } from "./packer";
import { copyRepeatedCharts } from "./repeated-charts";

const chart = (title: string): ChartRun =>
    new ChartRun({ type: "column", title, categories: ["Jan"], series: [{ name: "Sales", values: [10] }] });
const paragraph = (...children: readonly (ChartRun | FootnoteReferenceRun)[]): Paragraph => new Paragraph({ children });

const pack = async (file: File): Promise<ReadonlyMap<string, Uint8Array>> => unzip(await Packer.toBuffer(file));

// The charts that a part draws, in order, each with its title and its workbook
const chartsIn = (files: ReadonlyMap<string, Uint8Array>, name: string): readonly (readonly string[])[] => {
    const targetOf = (relationships: string, id: string): string => {
        const [found, ...others] = [...relationships.matchAll(/<Relationship [^>]*>/g)].filter(([tag]) => tag.includes(` Id="${id}"`));
        expect(others).to.have.length(0);
        return / Target="([^"]+)"/.exec(found[0])![1];
    };
    return [...textOf(files, `word/${name}`)!.matchAll(/<c:chart [^>]*r:id="([^"]+)"/g)].map(([, id]) => {
        const path = targetOf(textOf(files, `word/_rels/${name}.rels`)!, id);
        const xml = textOf(files, `word/${path}`)!;
        const [, workbookId] = /<c:externalData [^>]*r:id="([^"]+)"/.exec(xml)!;
        const workbook = targetOf(textOf(files, `word/${path.replace("charts/", "charts/_rels/")}.rels`)!, workbookId);
        expect(files.has(`word/${workbook.replace("../", "")}`)).to.equal(true);
        return [path, /<a:t>([^<]+)/.exec(xml)![1], workbook];
    });
};

describe("copyRepeatedCharts", () => {
    it("should give each place a ChartRun is in a chart and a workbook of its own", async () => {
        const sales = chart("Sales");
        const files = await pack(
            new File({ sections: [{ children: [paragraph(sales), paragraph(chart("Costs")), paragraph(sales, sales)] }] }),
        );

        const charts = chartsIn(files, "document.xml");
        expect(charts.map(([path, title]) => [path, title])).to.deep.equal([
            ["charts/chart1.xml", "Sales"],
            ["charts/chart2.xml", "Costs"],
            ["charts/chart3.xml", "Sales"],
            ["charts/chart4.xml", "Sales"],
        ]);
        expect(new Set(charts.map(([, , workbook]) => workbook)).size).to.equal(4);

        // Each part has a content type, once
        const types = textOf(files, "[Content_Types].xml")!;
        for (const [path, , workbook] of charts) {
            expect(types.split(`PartName="/word/${path}"`)).to.have.length(2);
            expect(types.split(`PartName="/word/${workbook.replace("../", "")}"`)).to.have.length(2);
        }
    });

    it("should do so when the places are in different parts, and the same each time the document is packed", async () => {
        const sales = chart("Sales");
        const file = new File({
            footnotes: { 1: { children: [paragraph(sales)] } },
            sections: [
                {
                    headers: { default: new Header({ children: [paragraph(sales)] }) },
                    children: [paragraph(sales, new FootnoteReferenceRun(1))],
                },
            ],
        });
        const files = await pack(file);

        const charts = ["document.xml", "header1.xml", "footnotes.xml"].flatMap((name) => chartsIn(files, name));
        expect(charts).to.have.length(3);
        expect(new Set(charts.map(([path]) => path)).size).to.equal(3);
        expect(new Set(charts.map(([, , workbook]) => workbook)).size).to.equal(3);
        expect([...(await pack(file)).keys()]).to.deep.equal([...files.keys()]);
        expect(textOf(await pack(file), "word/_rels/header1.xml.rels")).to.equal(textOf(files, "word/_rels/header1.xml.rels"));
    });

    it("should leave the files of a document without a chart in more than one place as they are", () => {
        for (const children of [
            [new Paragraph({ children: [new TextRun("No charts")] })],
            [paragraph(chart("Sales")), paragraph(chart("Sales"))],
        ]) {
            const file = new File({ sections: [{ children }] });
            const files = new Compiler().compile(file);
            expect(copyRepeatedCharts(files, file.ContentTypes)).to.equal(files);
        }
    });
});
