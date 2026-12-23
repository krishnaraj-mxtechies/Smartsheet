import { strFromU8, strToU8, Unzipped } from "fflate";
import { zip } from "./zip";
import Papa from "papaparse";
import { formatSerial } from "./dates";
import {
    CellKind,
    CellValue,
    K_BOOL,
    K_DATE,
    K_EMPTY,
    K_ERR,
    K_NUM,
    K_STR,
    ParsedSheet,
    ParsedWorkbook,
    SheetSnapshot
} from "./types";
import { colName, escapeXml } from "./xml";

/* ------------------------------------------------------------------ */
/* Cell access for a snapshot                                          */
/* ------------------------------------------------------------------ */

type CellGetter = (physRow: number, physCol: number) => CellValue & { style: number; edited: boolean };

function snapshotGetter(base: ParsedWorkbook, sheet: ParsedSheet | undefined, snap: SheetSnapshot): CellGetter {
    const edits = new Map<number, Map<number, CellValue>>();
    snap.edits.forEach(([r, c, k, n, s]) => {
        let row = edits.get(r);
        if (!row) {
            row = new Map();
            edits.set(r, row);
        }
        row.set(c, { k, n, s: s ?? undefined });
    });
    return (r, c) => {
        const inBase = !!sheet && r < sheet.rowCount && c < sheet.colCount;
        const style = inBase ? sheet!.columns[c].styles[r] : 0;
        const edited = edits.get(r)?.get(c);
        if (edited) {
            return { ...edited, style, edited: true };
        }
        if (!inBase) {
            return { k: K_EMPTY, style: 0, edited: false };
        }
        const col = sheet!.columns[c];
        const k = col.kinds[r] as CellKind;
        if (k === K_STR || k === K_ERR) {
            return { k, s: base.strings[col.strs[r]], style, edited: false };
        }
        return { k, n: col.nums[r], style, edited: false };
    };
}

function identity(n: number): Int32Array {
    const a = new Int32Array(n);
    for (let i = 0; i < n; i++) {
        a[i] = i;
    }
    return a;
}

export function identitySnapshot(sheet: ParsedSheet, sheetIndex: number): SheetSnapshot {
    return {
        sheetIndex,
        name: sheet.name,
        order: identity(sheet.rowCount),
        colOrder: identity(sheet.colCount),
        edits: [],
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

function cellXml(
    ref: string,
    cell: CellValue,
    style: number,
    formula: string | undefined,
    dateFallbackStyle: number | undefined,
    dateStyles: Set<number>
): string {
    let s = style ? ` s="${style}"` : "";
    switch (cell.k) {
        case K_NUM: {
            const v = numberText(cell.n ?? 0);
            return v === undefined ? "" : `<c r="${ref}"${s}>${formula ?? ""}<v>${v}</v></c>`;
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
            return `<c r="${ref}"${s}>${formula ?? ""}<v>${v}</v></c>`;
        }
        case K_BOOL:
            return `<c r="${ref}"${s} t="b">${formula ?? ""}<v>${cell.n ? 1 : 0}</v></c>`;
        case K_ERR:
            return `<c r="${ref}"${s} t="e">${formula ?? ""}<v>${escapeXml(cell.s ?? "#N/A")}</v></c>`;
        case K_STR: {
            const text = escapeXml(cell.s ?? "");
            if (formula) {
                return `<c r="${ref}"${s} t="str">${formula}<v>${text}</v></c>`;
            }
            return `<c r="${ref}"${s} t="inlineStr"><is><t xml:space="preserve">${text}</t></is></c>`;
        }
        default:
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
    options: { keepFormulas: boolean; dateFallbackStyle?: number; dateStyles: Set<number> }
): SheetDataResult {
    const get = snapshotGetter(base, sheet, snap);
    const rowAttrs = new Map<number, string>(sheet?.rowAttrs ?? []);
    const formulas = new Map<number, string>();
    if (options.keepFormulas && sheet) {
        sheet.formulas.forEach(([r, c, f]) => formulas.set(r * 16384 + c, f));
    }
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
            const formula = !cell.edited ? formulas.get(phys * 16384 + physCol) : undefined;
            const xml = cellXml(
                colRefs[j] + rowNumber,
                cell,
                cell.style,
                formula,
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
        const attrs = rowAttrs.get(phys);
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

function isIdentity(order: Int32Array, length: number): boolean {
    if (order.length !== length) {
        return false;
    }
    for (let i = 0; i < order.length; i++) {
        if (order[i] !== i) {
            return false;
        }
    }
    return true;
}

/* ------------------------------------------------------------------ */
/* Patch an existing workbook                                          */
/* ------------------------------------------------------------------ */

function patchSheetXml(
    xml: string,
    base: ParsedWorkbook,
    sheet: ParsedSheet,
    snap: SheetSnapshot,
    dateStyles: Set<number>
): string {
    const columnsChanged = !isIdentity(snap.colOrder, sheet.colCount);
    const keepFormulas = !snap.structureChanged;
    const data = buildSheetData(base, sheet, snap, {
        keepFormulas,
        dateFallbackStyle: base.dateStyles[0],
        dateStyles
    });

    const start = xml.indexOf("<sheetData");
    let out: string;
    if (start < 0) {
        // no sheetData: insert before </worksheet>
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

    if (snap.structureChanged) {
        // merged ranges and conditional formats point at old cell positions
        out = out.replace(/<mergeCells[\s\S]*?<\/mergeCells>/, "");
        out = out.replace(/<conditionalFormatting[\s\S]*?<\/conditionalFormatting>/g, "");
    }
    if (columnsChanged) {
        out = out.replace(/<cols>[\s\S]*?<\/cols>|<cols\/>/, "");
        const cols = colsXml(sheet.colWidths, snap.colOrder);
        if (cols) {
            out = out.replace("<sheetData>", cols + "<sheetData>");
        }
    }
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

/**
 * Writes an edited workbook. Only sheets with a snapshot are rewritten; every other part of the
 * original package (styles, other sheets, charts, images, defined names) is kept byte for byte.
 */
export function writePatchedXlsx(
    files: Unzipped,
    base: ParsedWorkbook,
    snapshots: SheetSnapshot[]
): Promise<Uint8Array> {
    const out: Unzipped = { ...files };
    const dateStyles = new Set(base.dateStyles);
    snapshots.forEach(snap => {
        const sheet = base.sheets[snap.sheetIndex];
        if (!sheet?.path || !out[sheet.path]) {
            return;
        }
        const xml = strFromU8(out[sheet.path]);
        out[sheet.path] = strToU8(patchSheetXml(xml, base, sheet, snap, dateStyles));
    });
    if (snapshots.length > 0) {
        removeCalcChain(out);
        forceRecalc(out);
    }
    return zip(out);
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

/** Writes a parsed (CSV or new) workbook as a fresh .xlsx using snapshots for edited sheets. */
export function writeNewXlsx(base: ParsedWorkbook, snapshots: SheetSnapshot[]): Promise<Uint8Array> {
    const specs: NewSheetSpec[] = base.sheets.map((sheet, index) => {
        const snap = snapshots.find(s => s.sheetIndex === index) ?? identitySnapshot(sheet, index);
        const get = snapshotGetter(base, sheet, snap);
        return {
            name: snap.name || sheet.name,
            rowCount: snap.order.length,
            colCount: snap.colOrder.length,
            getCell: (r, c) => get(snap.order[r], snap.colOrder[c]),
            colWidths: Array.from(snap.colOrder, phys => sheet.colWidths[phys])
        };
    });
    return createXlsx(specs);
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
