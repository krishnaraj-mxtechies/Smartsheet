import { strFromU8, strToU8, Unzipped } from "fflate";
import { zip } from "./zip";
import Papa from "papaparse";
import { formatSerial, isDateFormat } from "./dates";
import { appendFormats, DEFAULT_STYLES_XML } from "./styles";
import {
    CellKind,
    CellRange,
    CellValue,
    K_BOOL,
    K_DATE,
    K_EMPTY,
    K_ERR,
    K_NUM,
    K_STR,
    ParsedSheet,
    ParsedWorkbook,
    SaveRequest,
    SheetSnapshot
} from "./types";
import { colName, escapeXml } from "./xml";

/* ------------------------------------------------------------------ */
/* Cell access for a snapshot                                          */
/* ------------------------------------------------------------------ */

type CellGetter = (physRow: number, physCol: number) => CellValue & { style: number };

const KEY = 16384;

function snapshotGetter(base: ParsedWorkbook, sheet: ParsedSheet | undefined, snap: SheetSnapshot): CellGetter {
    const edits = new Map<number, CellValue>();
    snap.edits.forEach(([r, c, k, n, s]) => edits.set(r * KEY + c, { k, n, s: s ?? undefined }));
    const styles = new Map<number, number>();
    (snap.styles ?? []).forEach(([r, c, st]) => styles.set(r * KEY + c, st));
    return (r, c) => {
        const inBase = !!sheet && r < sheet.rowCount && c < sheet.colCount;
        const key = r * KEY + c;
        const styleOverride = styles.get(key);
        const style = styleOverride !== undefined ? styleOverride : inBase ? sheet!.columns[c].styles[r] : 0;
        const edited = edits.get(key);
        if (edited) {
            return { ...edited, style };
        }
        if (!inBase) {
            return { k: K_EMPTY, style };
        }
        const col = sheet!.columns[c];
        const k = col.kinds[r] as CellKind;
        if (k === K_STR || k === K_ERR) {
            return { k, s: base.strings[col.strs[r]], style };
        }
        return { k, n: col.nums[r], style };
    };
}

function identity(n: number): Int32Array {
    const a = new Int32Array(n);
    for (let i = 0; i < n; i++) {
        a[i] = i;
    }
    return a;
}

/** Snapshot of an unedited sheet. */
export function identitySnapshot(sheet: ParsedSheet, sheetIndex: number): SheetSnapshot {
    return {
        sheetIndex,
        name: sheet.name,
        order: identity(sheet.rowCount),
        colOrder: identity(sheet.colCount),
        edits: [],
        styles: [],
        formulas: sheet.formulas,
        rowHeights: sheet.rowHeights,
        colWidths: sheet.colWidths.map((w, i) => [i, w] as [number, number]).filter(x => x[1] !== undefined),
        hiddenRows: sheet.hiddenRows,
        hiddenCols: sheet.hiddenCols,
        merges: sheet.merges,
        freezeRows: sheet.freezeRows,
        freezeCols: sheet.freezeCols,
        structureChanged: false
    };
}

/* ------------------------------------------------------------------ */
/* Cell XML                                                            */
/* ------------------------------------------------------------------ */

function numberText(n: number): string | undefined {
    if (!Number.isFinite(n)) {
        return undefined;
    }
    return String(n);
}

const VALID_ERRORS = new Set(["#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A"]);

function cellXml(
    ref: string,
    cell: CellValue,
    style: number,
    formula: string | undefined,
    dateFallbackStyle: number | undefined,
    dateStyles: Set<number>
): string {
    let s = style ? ` s="${style}"` : "";
    const f = formula !== undefined ? `<f>${escapeXml(formula)}</f>` : "";
    switch (cell.k) {
        case K_NUM: {
            const v = numberText(cell.n ?? 0);
            return v === undefined
                ? f
                    ? `<c r="${ref}"${s} t="e">${f}<v>#NUM!</v></c>`
                    : ""
                : `<c r="${ref}"${s}>${f}<v>${v}</v></c>`;
        }
        case K_DATE: {
            const v = numberText(cell.n ?? 0);
            if (v === undefined) {
                return "";
            }
            if (!dateStyles.has(style)) {
                if (dateFallbackStyle === undefined) {
                    const text = escapeXml(formatSerial(cell.n ?? 0));
                    return `<c r="${ref}"${s} t="inlineStr"><is><t>${text}</t></is></c>`;
                }
                s = ` s="${dateFallbackStyle}"`;
            }
            return `<c r="${ref}"${s}>${f}<v>${v}</v></c>`;
        }
        case K_BOOL:
            return `<c r="${ref}"${s} t="b">${f}<v>${cell.n ? 1 : 0}</v></c>`;
        case K_ERR: {
            const code = VALID_ERRORS.has(cell.s ?? "") ? cell.s! : "#N/A";
            return `<c r="${ref}"${s} t="e">${f}<v>${code}</v></c>`;
        }
        case K_STR: {
            const text = escapeXml(cell.s ?? "");
            if (f) {
                return `<c r="${ref}"${s} t="str">${f}<v>${text}</v></c>`;
            }
            return `<c r="${ref}"${s} t="inlineStr"><is><t xml:space="preserve">${text}</t></is></c>`;
        }
        default:
            if (f) {
                return `<c r="${ref}"${s}>${f}</c>`;
            }
            return style ? `<c r="${ref}"${s}/>` : "";
    }
}

interface SheetDataResult {
    xml: string;
    lastRow: number;
    lastCol: number;
}

function buildSheetData(
    base: ParsedWorkbook,
    sheet: ParsedSheet | undefined,
    snap: SheetSnapshot,
    options: { dateFallbackStyle?: number; dateStyles: Set<number> }
): SheetDataResult {
    const get = snapshotGetter(base, sheet, snap);
    const rowAttrs = new Map<number, string>(sheet?.rowAttrs ?? []);
    const formulas = new Map<number, string>();
    (snap.formulas ?? []).forEach(([r, c, f]) => formulas.set(r * KEY + c, f));
    const heights = new Map<number, number>(snap.rowHeights ?? []);
    const hidden = new Set(snap.hiddenRows ?? []);
    const parts: string[] = ["<sheetData>"];
    let lastRow = 0;
    let lastCol = 0;
    const colRefs = Array.from(snap.colOrder, (_, j) => colName(j));

    for (let i = 0; i < snap.order.length; i++) {
        const phys = snap.order[i];
        const rowNumber = i + 1;
        let cells = "";
        for (let j = 0; j < snap.colOrder.length; j++) {
            const physCol = snap.colOrder[j];
            const cell = get(phys, physCol);
            const xml = cellXml(
                colRefs[j] + rowNumber,
                cell,
                cell.style,
                formulas.get(phys * KEY + physCol),
                options.dateFallbackStyle,
                options.dateStyles
            );
            if (xml) {
                cells += xml;
                if (j + 1 > lastCol) {
                    lastCol = j + 1;
                }
            }
        }
        let attrs = rowAttrs.get(phys) ?? "";
        const ht = heights.get(i);
        if (ht !== undefined) {
            attrs += ` ht="${Math.round(ht * 100) / 100}" customHeight="1"`;
        }
        if (hidden.has(i)) {
            attrs += ' hidden="1"';
        }
        attrs = attrs.trim();
        if (cells || attrs) {
            parts.push(`<row r="${rowNumber}"${attrs ? " " + attrs : ""}>${cells}</row>`);
            lastRow = rowNumber;
        }
    }
    parts.push("</sheetData>");
    return { xml: parts.join(""), lastRow, lastCol };
}

function dimensionRef(lastRow: number, lastCol: number): string {
    return lastRow === 0 || lastCol === 0 ? "A1" : `A1:${colName(lastCol - 1)}${lastRow}`;
}

function colsFromSnapshot(snap: SheetSnapshot): string {
    const widths = new Map<number, number>(snap.colWidths ?? []);
    const hidden = new Set(snap.hiddenCols ?? []);
    const positions = new Set<number>([...widths.keys(), ...hidden]);
    const cols = Array.from(positions)
        .sort((a, b) => a - b)
        .map(j => {
            const w = widths.get(j);
            return (
                `<col min="${j + 1}" max="${j + 1}"` +
                (w !== undefined ? ` width="${Math.round(w * 1000) / 1000}" customWidth="1"` : ' width="8.43"') +
                (hidden.has(j) ? ' hidden="1"' : "") +
                "/>"
            );
        });
    return cols.length ? `<cols>${cols.join("")}</cols>` : "";
}

function colsXml(widths: number[], colOrder: Int32Array): string {
    const cols: string[] = [];
    colOrder.forEach((phys, j) => {
        const w = widths[phys];
        if (w) {
            cols.push(`<col min="${j + 1}" max="${j + 1}" width="${w}" customWidth="1"/>`);
        }
    });
    return cols.length ? `<cols>${cols.join("")}</cols>` : "";
}

function rangeRef(m: CellRange): string {
    return `${colName(m.c0)}${m.r0 + 1}:${colName(m.c1)}${m.r1 + 1}`;
}

const AFTER_MERGES = [
    "<phoneticPr",
    "<conditionalFormatting",
    "<dataValidations",
    "<hyperlinks",
    "<printOptions",
    "<pageMargins",
    "<pageSetup",
    "<headerFooter",
    "<rowBreaks",
    "<colBreaks",
    "<customProperties",
    "<cellWatches",
    "<ignoredErrors",
    "<smartTags",
    "<drawing",
    "<legacyDrawing",
    "<picture",
    "<oleObjects",
    "<controls",
    "<webPublishItems",
    "<tableParts",
    "<extLst",
    "</worksheet>"
];

function insertBeforeFirst(xml: string, markers: string[], insert: string, from = 0): string {
    for (const m of markers) {
        const at = xml.indexOf(m, from);
        if (at >= 0) {
            return xml.slice(0, at) + insert + xml.slice(at);
        }
    }
    return xml + insert;
}

function paneXml(rows: number, cols: number): string {
    if (rows <= 0 && cols <= 0) {
        return "";
    }
    const active = rows > 0 && cols > 0 ? "bottomRight" : rows > 0 ? "bottomLeft" : "topRight";
    return (
        "<pane" +
        (cols > 0 ? ` xSplit="${cols}"` : "") +
        (rows > 0 ? ` ySplit="${rows}"` : "") +
        ` topLeftCell="${colName(Math.max(0, cols))}${Math.max(0, rows) + 1}" activePane="${active}" state="frozen"/>` +
        `<selection pane="${active}"/>`
    );
}

function setPane(xml: string, rows: number, cols: number): string {
    const pane = paneXml(rows, cols);
    const viewAt = xml.indexOf("<sheetView");
    const viewsAt = xml.indexOf("<sheetViews");
    if (viewAt < 0 || viewsAt < 0) {
        if (!pane) {
            return xml;
        }
        const views = `<sheetViews><sheetView workbookViewId="0">${pane}</sheetView></sheetViews>`;
        return insertBeforeFirst(xml, ["<sheetFormatPr", "<cols", "<sheetData"], views);
    }
    // first <sheetView ...> element (not <sheetViews>)
    let at = viewAt;
    while (at >= 0 && xml.charCodeAt(at + 10) === 115) {
        at = xml.indexOf("<sheetView", at + 1);
    }
    if (at < 0) {
        return xml;
    }
    const headEnd = xml.indexOf(">", at);
    if (xml.charCodeAt(headEnd - 1) === 47) {
        const head = xml.slice(at, headEnd - 1).trimEnd();
        return (
            xml.slice(0, at) +
            (pane ? `${head}>${pane}</sheetView>` : xml.slice(at, headEnd + 1)) +
            xml.slice(headEnd + 1)
        );
    }
    const close = xml.indexOf("</sheetView>", headEnd);
    const body = xml
        .slice(headEnd + 1, close)
        .replace(/<pane\b[^>]*\/>/g, "")
        .replace(/<selection\b[^>]*\/>/g, "");
    return xml.slice(0, headEnd + 1) + pane + body + xml.slice(close);
}

/* ------------------------------------------------------------------ */
/* Patch an existing workbook                                          */
/* ------------------------------------------------------------------ */

function patchSheetXml(
    xml: string,
    base: ParsedWorkbook,
    sheet: ParsedSheet | undefined,
    snap: SheetSnapshot,
    dateStyles: Set<number>
): string {
    const data = buildSheetData(base, sheet, snap, {
        dateFallbackStyle: base.dateStyles[0],
        dateStyles
    });

    const start = xml.indexOf("<sheetData");
    let out: string;
    if (start < 0) {
        const close = xml.lastIndexOf("</worksheet>");
        out = xml.slice(0, close) + data.xml + xml.slice(close);
    } else {
        const tagEnd = xml.indexOf(">", start);
        const selfClosing = xml.charCodeAt(tagEnd - 1) === 47;
        const end = selfClosing ? tagEnd + 1 : xml.indexOf("</sheetData>", tagEnd) + "</sheetData>".length;
        out = xml.slice(0, start) + data.xml + xml.slice(end);
    }

    out = out.replace(
        /<dimension\s+ref="[^"]*"\s*\/>/,
        `<dimension ref="${dimensionRef(data.lastRow, data.lastCol)}"/>`
    );

    // columns: widths and hidden flags by position
    out = out.replace(/<cols>[\s\S]*?<\/cols>|<cols\/>/, "");
    const cols = colsFromSnapshot(snap);
    if (cols) {
        out = out.replace("<sheetData>", cols + "<sheetData>");
    }

    // merged cells
    const merges = (snap.merges ?? []).filter(m => m.r1 > m.r0 || m.c1 > m.c0);
    const mergeXml = merges.length
        ? `<mergeCells count="${merges.length}">${merges
              .map(m => `<mergeCell ref="${rangeRef(m)}"/>`)
              .join("")}</mergeCells>`
        : "";
    if (/<mergeCells[\s\S]*?<\/mergeCells>/.test(out)) {
        out = out.replace(/<mergeCells[\s\S]*?<\/mergeCells>/, mergeXml);
    } else if (mergeXml) {
        out = insertBeforeFirst(out, AFTER_MERGES, mergeXml, out.indexOf("</sheetData>"));
    }

    if (snap.structureChanged) {
        // these point at old cell positions
        out = out.replace(/<conditionalFormatting[\s\S]*?<\/conditionalFormatting>/g, "");
        out = out.replace(/<dataValidations[\s\S]*?<\/dataValidations>/, "");
    }

    out = setPane(out, snap.freezeRows ?? 0, snap.freezeCols ?? 0);
    return out;
}

function removeCalcChain(files: Unzipped): void {
    if (!files["xl/calcChain.xml"]) {
        return;
    }
    delete files["xl/calcChain.xml"];
    const relsPath = "xl/_rels/workbook.xml.rels";
    if (files[relsPath]) {
        const rels = strFromU8(files[relsPath]).replace(/<Relationship[^>]*calcChain[^>]*\/>/g, "");
        files[relsPath] = strToU8(rels);
    }
    const ct = "[Content_Types].xml";
    if (files[ct]) {
        files[ct] = strToU8(strFromU8(files[ct]).replace(/<Override[^>]*calcChain[^>]*\/>/g, ""));
    }
}

function forceRecalc(files: Unzipped): void {
    const path = "xl/workbook.xml";
    if (!files[path]) {
        return;
    }
    let xml = strFromU8(files[path]);
    if (/<calcPr[^>]*>/.test(xml)) {
        xml = xml.replace(/<calcPr([^>]*?)\/?>/, (_m, attrs: string) => {
            const cleaned = attrs.replace(/\sfullCalcOnLoad="[^"]*"/, "");
            return `<calcPr${cleaned} fullCalcOnLoad="1"/>`;
        });
    } else {
        xml = xml.replace("</workbook>", '<calcPr fullCalcOnLoad="1"/></workbook>');
    }
    files[path] = strToU8(xml);
}

const EMPTY_SHEET_XML =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    '<dimension ref="A1"/><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/>' +
    '<sheetData/><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>';

const WS_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet";
const WS_CT = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";

function quoteAttr(text: string): string {
    return escapeXml(text);
}

/** Adds a worksheet part to the package and returns its path. */
function addSheetPart(files: Unzipped, name: string, hidden: boolean): string {
    let n = 1;
    while (files[`xl/worksheets/sheet${n}.xml`]) {
        n++;
    }
    const path = `xl/worksheets/sheet${n}.xml`;
    files[path] = strToU8(EMPTY_SHEET_XML);

    const relsPath = "xl/_rels/workbook.xml.rels";
    let rels = files[relsPath]
        ? strFromU8(files[relsPath])
        : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
    let rid = 1;
    while (rels.includes(`Id="rId${rid}"`)) {
        rid++;
    }
    rels = rels.replace(
        "</Relationships>",
        `<Relationship Id="rId${rid}" Type="${WS_TYPE}" Target="worksheets/sheet${n}.xml"/></Relationships>`
    );
    files[relsPath] = strToU8(rels);

    const ctPath = "[Content_Types].xml";
    if (files[ctPath]) {
        files[ctPath] = strToU8(
            strFromU8(files[ctPath]).replace(
                "</Types>",
                `<Override PartName="/${path}" ContentType="${WS_CT}"/></Types>`
            )
        );
    }

    let wb = strFromU8(files["xl/workbook.xml"]);
    const ids = Array.from(wb.matchAll(/sheetId="(\d+)"/g)).map(m => Number(m[1]));
    const sheetId = (ids.length ? Math.max(...ids) : 0) + 1;
    wb = wb.replace(
        "</sheets>",
        `<sheet name="${quoteAttr(name)}" sheetId="${sheetId}"${
            hidden ? ' state="hidden"' : ""
        } r:id="rId${rid}"/></sheets>`
    );
    files["xl/workbook.xml"] = strToU8(wb);
    return path;
}

function ensureStyles(files: Unzipped): void {
    if (files["xl/styles.xml"]) {
        return;
    }
    files["xl/styles.xml"] = strToU8(DEFAULT_STYLES_XML);
    const relsPath = "xl/_rels/workbook.xml.rels";
    if (files[relsPath]) {
        let rels = strFromU8(files[relsPath]);
        let rid = 1;
        while (rels.includes(`Id="rId${rid}"`)) {
            rid++;
        }
        rels = rels.replace(
            "</Relationships>",
            `<Relationship Id="rId${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`
        );
        files[relsPath] = strToU8(rels);
    }
    const ctPath = "[Content_Types].xml";
    if (files[ctPath]) {
        files[ctPath] = strToU8(
            strFromU8(files[ctPath]).replace(
                "</Types>",
                '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>'
            )
        );
    }
}

function escapeRegExp(text: string): string {
    return text.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

/** Removes original sheets from the package (descending order keeps localSheetId shifts simple). */
function removeSheets(files: Unzipped, base: ParsedWorkbook, deleted: number[]): void {
    if (!deleted.length || !files["xl/workbook.xml"]) {
        return;
    }
    let wb = strFromU8(files["xl/workbook.xml"]);
    const relsPath = "xl/_rels/workbook.xml.rels";
    let rels = files[relsPath] ? strFromU8(files[relsPath]) : "";
    const ctPath = "[Content_Types].xml";
    let ct = files[ctPath] ? strFromU8(files[ctPath]) : "";
    [...deleted]
        .sort((a, b) => b - a)
        .forEach(index => {
            const sheet = base.sheets[index];
            if (!sheet) {
                return;
            }
            const tagRe = new RegExp(`<sheet\\b[^>]*name="${escapeRegExp(escapeXml(sheet.name))}"[^>]*/>`);
            const tag = tagRe.exec(wb)?.[0];
            if (!tag) {
                return;
            }
            wb = wb.replace(tag, "");
            const rid = /r:id="([^"]+)"/.exec(tag)?.[1];
            if (rid) {
                rels = rels.replace(new RegExp(`<Relationship\\b[^>]*Id="${escapeRegExp(rid)}"[^>]*/>`), "");
            }
            if (sheet.path) {
                delete files[sheet.path];
                const slash = sheet.path.lastIndexOf("/");
                delete files[`${sheet.path.slice(0, slash)}/_rels/${sheet.path.slice(slash + 1)}.rels`];
                ct = ct.replace(new RegExp(`<Override\\b[^>]*PartName="/${escapeRegExp(sheet.path)}"[^>]*/>`), "");
            }
            // sheet-scoped names: drop this sheet's, shift the ones after it
            wb = wb.replace(/<definedName\b([^>]*)>([\s\S]*?)<\/definedName>/g, (whole, attrs: string) => {
                const m = /localSheetId="(\d+)"/.exec(attrs);
                if (!m) {
                    return whole;
                }
                const id = Number(m[1]);
                if (id === index) {
                    return "";
                }
                return id > index ? whole.replace(`localSheetId="${id}"`, `localSheetId="${id - 1}"`) : whole;
            });
        });
    wb = wb.replace(/<definedNames>\s*<\/definedNames>/, "");
    wb = wb
        .replace(/(<workbookView\b[^>]*?)\sactiveTab="\d+"/, "$1")
        .replace(/(<workbookView\b[^>]*?)\sfirstSheet="\d+"/, "$1");
    files["xl/workbook.xml"] = strToU8(wb);
    if (rels) {
        files[relsPath] = strToU8(rels);
    }
    if (ct) {
        files[ctPath] = strToU8(ct);
    }
}

/** Renames sheets and sets their visibility in workbook.xml. */
function updateSheetEntries(files: Unzipped, base: ParsedWorkbook, order: SaveRequest["sheetOrder"]): void {
    if (!files["xl/workbook.xml"]) {
        return;
    }
    let wb = strFromU8(files["xl/workbook.xml"]);
    order.forEach(entry => {
        const sheet = base.sheets[entry.index];
        if (!sheet || (sheet.name === entry.name && sheet.hidden === entry.hidden)) {
            return;
        }
        const re = new RegExp(`<sheet\\b[^>]*name="${escapeRegExp(escapeXml(sheet.name))}"[^>]*/>`);
        wb = wb.replace(re, tag => {
            let t = tag.replace(/name="[^"]*"/, `name="${quoteAttr(entry.name)}"`);
            t = t.replace(/\sstate="[^"]*"/, "");
            if (entry.hidden) {
                t = t.replace(/\/>$/, ' state="hidden"/>');
            }
            return t;
        });
    });
    files["xl/workbook.xml"] = strToU8(wb);
}

/**
 * Writes an edited workbook. Only sheets with a snapshot are rewritten; every other part of the
 * original package (other sheets, charts, images, defined names) is kept byte for byte.
 */
export function writePatchedXlsx(files: Unzipped, base: ParsedWorkbook, req: SaveRequest): Promise<Uint8Array> {
    const out: Unzipped = { ...files };
    ensureStyles(out);
    if (req.newFormats.length) {
        out["xl/styles.xml"] = strToU8(appendFormats(strFromU8(out["xl/styles.xml"]), req.newFormats));
    }
    const allFormats = [...base.formats, ...req.newFormats];
    const dateStyles = new Set<number>();
    allFormats.forEach((f, i) => {
        if (isDateFormat(f.numFmtId, f.numFmt)) {
            dateStyles.add(i);
        }
    });
    removeSheets(out, base, req.deletedSheets ?? []);
    updateSheetEntries(out, base, req.sheetOrder);
    req.snapshots.forEach(snap => {
        const sheet = base.sheets[snap.sheetIndex];
        let path = sheet?.path;
        if (!sheet || !path || !out[path]) {
            const entry = req.sheetOrder.find(e => e.index === snap.sheetIndex);
            path = addSheetPart(out, entry?.name ?? snap.name, entry?.hidden ?? false);
        }
        const xml = strFromU8(out[path]);
        out[path] = strToU8(patchSheetXml(xml, base, sheet?.path ? sheet : sheet ?? undefined, snap, dateStyles));
    });
    if (req.snapshots.length > 0) {
        removeCalcChain(out);
        forceRecalc(out);
    }
    return zip(out);
}

/** A minimal package with a workbook part and no sheets, for CSV files and new workbooks. */
function emptyPackage(): Unzipped {
    const files: Unzipped = {};
    files["[Content_Types].xml"] = strToU8(
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
            '<Default Extension="xml" ContentType="application/xml"/>' +
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
            "</Types>"
    );
    files["_rels/.rels"] = strToU8(
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
            "</Relationships>"
    );
    files["xl/workbook.xml"] = strToU8(
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
            "<bookViews><workbookView/></bookViews><sheets></sheets></workbook>"
    );
    files["xl/_rels/workbook.xml.rels"] = strToU8(
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
    );
    return files;
}

/** Writes a parsed (CSV or new) workbook as a fresh .xlsx using snapshots for edited sheets. */
export function writeNewXlsx(base: ParsedWorkbook, req: SaveRequest): Promise<Uint8Array> {
    const files = emptyPackage();
    ensureStyles(files);
    const names = new Set<string>();
    const sheets = base.sheets.map(sheet => ({ ...sheet, path: "" }));
    const fresh: ParsedWorkbook = { ...base, sheets };
    const order = req.sheetOrder.length
        ? req.sheetOrder
        : base.sheets.map((s, index) => ({ index, name: s.name, hidden: s.hidden }));
    order.forEach(entry => {
        const name = safeSheetName(entry.name, names);
        const path = addSheetPart(files, name, entry.hidden);
        if (sheets[entry.index]) {
            sheets[entry.index].path = path;
            sheets[entry.index].name = name;
        }
    });
    const snapshots = order.map(
        entry =>
            req.snapshots.find(s => s.sheetIndex === entry.index) ??
            identitySnapshot(base.sheets[entry.index], entry.index)
    );
    return writePatchedXlsx(files, fresh, { ...req, snapshots, sheetOrder: [] });
}

/* ------------------------------------------------------------------ */
/* Create a workbook from scratch                                      */
/* ------------------------------------------------------------------ */

export interface NewSheetSpec {
    name: string;
    rowCount: number;
    colCount: number;
    getCell: (row: number, col: number) => CellValue;
    colWidths?: number[];
    /** First row is a styled, frozen header with auto-filter. */
    header?: boolean;
    /** Drop-down lists per column index (data validation), from row 2 on. */
    lists?: Array<string[] | undefined>;
}

const STYLE_HEADER = 1;
const STYLE_DATE = 2;
const STYLE_DATETIME = 3;

const STYLES_XML =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<numFmts count="2"><numFmt numFmtId="164" formatCode="yyyy-mm-dd"/><numFmt numFmtId="165" formatCode="yyyy-mm-dd hh:mm"/></numFmts>' +
    '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font></fonts>' +
    '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>' +
    '<fill><patternFill patternType="solid"><fgColor rgb="FF264AE5"/><bgColor indexed="64"/></patternFill></fill></fills>' +
    '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    '<cellXfs count="4"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
    '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>' +
    '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' +
    '<xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>' +
    '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
    "</styleSheet>";

function newSheetXml(spec: NewSheetSpec): string {
    const dateStyles = new Set([STYLE_DATE, STYLE_DATETIME]);
    const rows: string[] = [];
    let lastRow = 0;
    let lastCol = 0;
    const refs = Array.from({ length: spec.colCount }, (_, j) => colName(j));
    for (let r = 0; r < spec.rowCount; r++) {
        let cells = "";
        for (let c = 0; c < spec.colCount; c++) {
            const cell = spec.getCell(r, c);
            let style = 0;
            if (spec.header && r === 0) {
                style = STYLE_HEADER;
            } else if (cell.k === K_DATE) {
                style = Math.abs((cell.n ?? 0) % 1) > 1e-9 ? STYLE_DATETIME : STYLE_DATE;
            }
            const xml = cellXml(refs[c] + (r + 1), cell, style, undefined, STYLE_DATE, dateStyles);
            if (xml) {
                cells += xml;
                lastCol = Math.max(lastCol, c + 1);
            }
        }
        if (cells) {
            rows.push(`<row r="${r + 1}">${cells}</row>`);
            lastRow = r + 1;
        }
    }
    const views = spec.header
        ? '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>'
        : '<sheetViews><sheetView workbookViewId="0"/></sheetViews>';
    const widths = spec.colWidths ?? [];
    const cols = widths.length ? colsXml(widths, identity(spec.colCount)) : "";
    const filter =
        spec.header && lastRow > 0 && lastCol > 0 ? `<autoFilter ref="A1:${colName(lastCol - 1)}${lastRow}"/>` : "";
    let validations = "";
    if (spec.lists) {
        const items: string[] = [];
        spec.lists.forEach((list, c) => {
            if (!list || list.length === 0) {
                return;
            }
            const formula = `"${list.map(v => v.replace(/"/g, "'").replace(/,/g, " ")).join(",")}"`;
            if (formula.length > 255) {
                return;
            }
            const last = Math.max(lastRow, 2) + 500;
            items.push(
                `<dataValidation type="list" allowBlank="1" showErrorMessage="1" sqref="${colName(c)}2:${colName(
                    c
                )}${last}">` + `<formula1>${escapeXml(formula)}</formula1></dataValidation>`
            );
        });
        if (items.length) {
            validations = `<dataValidations count="${items.length}">${items.join("")}</dataValidations>`;
        }
    }
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
        `<dimension ref="${dimensionRef(lastRow, lastCol)}"/>${views}<sheetFormatPr defaultRowHeight="15"/>${cols}` +
        `<sheetData>${rows.join("")}</sheetData>${filter}${validations}` +
        "</worksheet>"
    );
}

function safeSheetName(name: string, used: Set<string>): string {
    let base =
        name
            .replace(/[\\/?*[\]:]/g, " ")
            .trim()
            .slice(0, 31) || "Sheet";
    let candidate = base;
    let i = 2;
    while (used.has(candidate.toLowerCase())) {
        const suffix = ` (${i++})`;
        candidate = base.slice(0, 31 - suffix.length) + suffix;
    }
    used.add(candidate.toLowerCase());
    base = candidate;
    return base;
}

export function createXlsx(sheets: NewSheetSpec[]): Promise<Uint8Array> {
    const used = new Set<string>();
    const names = sheets.map(s => safeSheetName(s.name, used));
    const files: Unzipped = {};
    files["[Content_Types].xml"] = strToU8(
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
            '<Default Extension="xml" ContentType="application/xml"/>' +
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
            '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
            sheets
                .map(
                    (_, i) =>
                        `<Override PartName="/xl/worksheets/sheet${
                            i + 1
                        }.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`
                )
                .join("") +
            "</Types>"
    );
    files["_rels/.rels"] = strToU8(
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
            "</Relationships>"
    );
    files["xl/workbook.xml"] = strToU8(
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
            "<bookViews><workbookView/></bookViews><sheets>" +
            names.map((n, i) => `<sheet name="${escapeXml(n)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join("") +
            "</sheets></workbook>"
    );
    files["xl/_rels/workbook.xml.rels"] = strToU8(
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
            sheets
                .map(
                    (_, i) =>
                        `<Relationship Id="rId${
                            i + 1
                        }" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${
                            i + 1
                        }.xml"/>`
                )
                .join("") +
            `<Relationship Id="rId${
                sheets.length + 1
            }" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>` +
            "</Relationships>"
    );
    files["xl/styles.xml"] = strToU8(STYLES_XML);
    sheets.forEach((spec, i) => {
        files[`xl/worksheets/sheet${i + 1}.xml`] = strToU8(newSheetXml(spec));
    });
    return zip(files);
}

/* ------------------------------------------------------------------ */
/* CSV                                                                 */
/* ------------------------------------------------------------------ */

export function cellToText(cell: CellValue, date1904 = false): string {
    switch (cell.k) {
        case K_NUM:
            return numberText(cell.n ?? 0) ?? "";
        case K_DATE:
            return formatSerial(cell.n ?? 0, date1904);
        case K_BOOL:
            return cell.n ? "TRUE" : "FALSE";
        case K_STR:
        case K_ERR:
            return cell.s ?? "";
        default:
            return "";
    }
}

export function writeCsv(base: ParsedWorkbook, snapshot: SheetSnapshot): string {
    const sheet = base.sheets[snapshot.sheetIndex];
    const get = snapshotGetter(base, sheet, snapshot);
    const data: string[][] = [];
    for (const r of snapshot.order) {
        const row: string[] = [];
        for (const c of snapshot.colOrder) {
            row.push(cellToText(get(r, c), base.date1904));
        }
        data.push(row);
    }
    return "\ufeff" + Papa.unparse(data);
}
