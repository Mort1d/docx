/**
 * Copies of the charts that a patched document has more than once, such as in each copy of a row that a patch repeats.
 *
 * @module
 */
import {
    isRelationshipsPath,
    pathIn,
    relationshipsPathOf,
    relativeTarget,
    resolveTarget,
    sourceOfRelationships,
} from "@util/package-paths";
import type { XmlElement as Element } from "@util/xml";

import { copyContentTypeOverride } from "./content-types-manager";
import { getNextRelationshipIndex, relationshipsOf } from "./relationship-manager";
import { localName, packageElementsOf, toJson } from "./util";

/**
 * A document's package, which is about to be written.
 */
// eslint-disable-next-line functional/no-mixed-types -- the copies are added to the parts, at the paths it takes
type ChartPackage = {
    /** Its XML parts, parsed, by their paths, which the copies are added to */
    readonly parts: Map<string, Element>;
    /** Its other parts, by their paths, which the copies are added to */
    readonly binaryParts: Map<string, Uint8Array>;
    /** The parts that content added to it, such as docx's own charts, by their paths */
    readonly addedParts: ReadonlyMap<string, string | Uint8Array>;
    /** Its content types, if it has them */
    readonly contentTypes: Element | undefined;
    /** Takes a path under word/ that no part has, such as "charts/chart2.xml" for "charts", "chart" and "xml" */
    readonly takePath: (folder: string, name: string, extension: string) => string;
};

// Charts, and those of the kinds Office 2016 added, such as waterfall charts, which are parts of another type
const CHARTS: ReadonlySet<unknown> = new Set([
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart",
    "http://schemas.microsoft.com/office/2014/relationships/chartEx",
]);
const IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";

const copyOf = (element: Element): Element => JSON.parse(JSON.stringify(element)) as Element;

/**
 * Gives each drawing of a chart, after the first, a chart of its own: a copy of the chart's part and of those it refers
 * to, such as its workbook, style and colors, with their content types and relationships. Only images are shared.
 *
 * Word can't open a document with two drawings of one chart, nor with two charts of one workbook. It copies the chart and
 * its workbook when a drawing of it is copied.
 */
export const copyRepeatedCharts = ({ parts, binaryParts, addedParts, contentTypes, takePath }: ChartPackage): void => {
    /* eslint-disable functional/immutable-data -- the copies are put in the package in place */
    /** The path the package has the part of a relationship at, if it is in the package */
    const partOf = (from: string, { attributes }: Element): string | undefined => {
        const path = pathIn(resolveTarget(from, String(attributes?.Target)), parts, binaryParts, addedParts);
        const isInPackage = attributes?.TargetMode !== "External" && [parts, binaryParts, addedParts].some((some) => some.has(path));
        return isInPackage ? path : undefined;
    };

    /** Puts a copy of a part, and of those it refers to, in the package, and returns its path */
    const copyPart = (path: string, copies: Map<string, string>): string => {
        const existing = copies.get(path);
        if (existing !== undefined) {
            return existing;
        }
        // Numbered after those there are, such as word/charts/chart2.xml for word/charts/chart1.xml
        const [, folder = "charts", name, extension] = /(?:([^/]+)\/)?([^/]*?)\d*\.([^./]+)$/.exec(path)!;
        const newPath = `word/${takePath(folder, name, extension)}`;
        copies.set(path, newPath);

        const content = parts.get(path) ?? binaryParts.get(path) ?? addedParts.get(path)!;
        if (content instanceof Uint8Array) {
            binaryParts.set(newPath, content);
        } else {
            parts.set(newPath, typeof content === "string" ? toJson(content) : copyOf(content));
        }
        copyContentTypeOverride(contentTypes ?? {}, `/${path}`, `/${newPath}`);

        const relationshipsPath = pathIn(relationshipsPathOf(path), parts, addedParts);
        const added = addedParts.get(relationshipsPath);
        const relationships = added === undefined ? parts.get(relationshipsPath) : toJson(String(added));
        if (relationships) {
            const copy = copyOf(relationships);
            for (const relationship of relationshipsOf(copy)) {
                const target = partOf(path, relationship);
                if (target !== undefined) {
                    const isShared = relationship.attributes!.Type === IMAGE;
                    relationship.attributes!.Target = relativeTarget(newPath, isShared ? target : copyPart(target, copies));
                }
            }
            parts.set(relationshipsPathOf(newPath), copy);
        }
        return newPath;
    };

    for (const [relationshipsPath, relationships] of [...parts]) {
        const charts = new Map(
            (isRelationshipsPath(relationshipsPath) ? relationshipsOf(relationships) : [])
                .filter(({ attributes }) => CHARTS.has(attributes?.Type))
                .map((relationship) => [String(relationship.attributes!.Id), relationship]),
        );
        const path = pathIn(sourceOfRelationships(relationshipsPath), parts);
        const part = charts.size > 0 ? parts.get(path) : undefined;
        if (!part) {
            continue;
        }

        // The ids of the relationships to charts that are drawn already
        const drawn = new Set<string>();
        /** The id a drawing refers to its chart by: the one it has, or that of a copy, if the chart is drawn already */
        const idFor = (id: string): string => {
            const relationship = charts.get(id)!;
            const chart = drawn.has(id) ? partOf(path, relationship) : undefined;
            drawn.add(id);
            if (chart === undefined) {
                return id;
            }
            const newId = `rId${getNextRelationshipIndex(relationships)}`;
            const Target = relativeTarget(path, copyPart(chart, new Map()));
            packageElementsOf(relationships, "Relationships").elements.push({
                ...relationship,
                attributes: { ...relationship.attributes, Id: newId, Target },
            });
            return newId;
        };

        const visit = (element: Element, idOf: (id: string) => string): void => {
            const { attributes = {}, elements = [] } = element;
            const name =
                localName(element) === "chart"
                    ? Object.keys(attributes).find((key) => key.endsWith(":id") && charts.has(String(attributes[key])))
                    : undefined;
            if (name !== undefined) {
                attributes[name] = idOf(String(attributes[name]));
            }

            if (element.name !== "mc:AlternateContent" || idOf !== idFor) {
                elements.forEach((child) => visit(child, idOf));
                return;
            }
            // A choice and its fallback are one thing written in two ways, so the first drawing of a chart in the one is
            // the first in the other
            const ids = new Map<string, string>();
            for (const alternative of elements) {
                const counts = new Map<string, number>();
                visit(alternative, (id) => {
                    const count = (counts.get(id) ?? 0) + 1;
                    counts.set(id, count);
                    const drawing = `${id} ${count}`;
                    const newId = ids.get(drawing) ?? idFor(id);
                    ids.set(drawing, newId);
                    return newId;
                });
            }
        };
        visit(part, idFor);
    }
    /* eslint-enable functional/immutable-data */
};
