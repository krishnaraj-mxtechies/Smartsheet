import { strFromU8, Unzipped } from "fflate";
import { unzip } from "./zip";
import Papa from "papaparse";
import { isDateFormat, parseIsoToSerial } from "./dates";
import { translateFormula } from "../formula/parse";
import { parseStyles, parseTheme } from "./styles";
import {
    CellFormat,
    CellRange,
    ColumnData,
    K_BOOL,
    K_DATE,
    K_EMPTY,
    K_ERR,
    K_NUM,
    K_STR,
    ParsedSheet,
    ParsedWorkbook
} from "./types";
import { colIndexFromRef, findTags, getAttr, rowIndexFromRef, textOf, unescapeXml } from "./xml";

/* ------------------------------------------------------------------ */
/* Growable column storage                                             */
/* ------------------------------------------------------------------ */

export class ColumnBuilder {
    kinds: Uint8Array;
    nums: Float64Array;
    strs: Int32Array;
    styles: Uint16Array;

    constructor(capacity: number) {
        this.kinds = new Uint8Array(capacity);
        this.nums = new Float64Array(capacity);
        this.strs = new Int32Array(capacity).fill(-1);
        this.styles = new Uint16Array(capacity);
    }

    ensure(row: number): void {
        if (row < this.kinds.length) {
            return;
        }
        let size = this.kinds.length || 16;
        while (size <= row) {
            size *= 2;
        }
        const kinds = new Uint8Array(size);
        kinds.set(this.kinds);
        const nums = new Float64Array(size);
        nums.set(this.nums);
        const strs = new Int32Array(size).fill(-1);
        strs.set(this.strs);
        const styles = new Uint16Array(size);
        styles.set(this.styles);
        this.kinds = kinds;
        this.nums = nums;
        this.strs = strs;
        this.styles = styles;
    }

    finish(rowCount: number): ColumnData {
        this.ensure(Math.max(0, rowCount - 1));
        return {
            kinds: this.kinds.slice(0, rowCount),
            nums: this.nums.slice(0, rowCount),
            strs: this.strs.slice(0, rowCount),
            styles: this.styles.slice(0, rowCount)
        };
    }
}

export class StringTable {
    readonly strings: string[] = [];
    private readonly index = new Map<string, number>();

    constructor(initial?: string[]) {
        initial?.forEach(s => this.add(s));
    }

    add(value: string): number {
        let i = this.index.get(value);
        if (i === undefined) {
            i = this.strings.length;
            this.strings.push(value);
            this.index.set(value, i);
        }
        return i;
    }
}

/* ------------------------------------------------------------------ */
/* XLSX                                                                */
/* ------------------------------------------------------------------ */

function readText(files: Unzipped, path: string): string | undefined {
    const entry = files[path] ?? files[path.replace(/^\//, "")];
    return entry ? strFromU8(entry) : undefined;
}

function resolveTarget(target: string, base = "xl/"): string {
    if (target.startsWith("/")) {
        return target.slice(1);
    }
    const parts = (base + target).split("/");
    const out: string[] = [];
    parts.forEach(p => {
        if (p === "..") {
            out.pop();
        } else if (p && p !== ".") {
            out.push(p);
        }
    });
    return out.join("/");
}

function parseSharedStrings(xml: string | undefined): string[] {
    if (!xml) {
        return [];
    }
    const result: string[] = [];
    let p = 0;
    for (;;) {
        const i = xml.indexOf("<si", p);
        if (i < 0) {
            break;
        }
        const tagEnd = xml.indexOf(">", i);
        if (xml.charCodeAt(tagEnd - 1) === 47) {
            result.push(""); // <si/>
            p = tagEnd + 1;
            continue;
        }
        const close = xml.indexOf("</si>", tagEnd);
        if (close < 0) {
            break;
        }
        result.push(textOf(xml.slice(tagEnd + 1, close)));
        p = close + 5;
    }
    return result;
}

function dateStylesOf(formats: CellFormat[]): number[] {
    const dates: number[] = [];
    formats.forEach((f, index) => {
        if (isDateFormat(f.numFmtId, f.numFmt)) {
            dates.push(index);
        }
    });
    return dates;
}

interface SheetLayout {
    colWidths: number[];
    hiddenCols: number[];
    freezeRows: number;
    freezeCols: number;
    defaultRowHeight: number;
    defaultColWidth: number;
    showGrid: boolean;
    merges: CellRange[];
}

function parseRange(ref: string): CellRange | undefined {
    const [a, b = a] = ref.split(":");
    const r0 = rowIndexFromRef(a);
    const c0 = colIndexFromRef(a);
    const r1 = rowIndexFromRef(b);
    const c1 = colIndexFromRef(b);
    if ([r0, c0, r1, c1].some(v => !Number.isFinite(v) || v < 0)) {
        return undefined;
    }
    return { r0: Math.min(r0, r1), c0: Math.min(c0, c1), r1: Math.max(r0, r1), c1: Math.max(c0, c1) };
}

function parseLayout(xml: string, dataStart: number, dataEnd: number): SheetLayout {
    const head = dataStart < 0 ? xml.length : dataStart;
    const widths: number[] = [];
    const hiddenCols: number[] = [];
    findTags(xml, "col", 0, head).forEach(tag => {
        const min = Number(getAttr(tag, "min"));
        const max = Math.min(Number(getAttr(tag, "max")), min + 500);
        const width = Number(getAttr(tag, "width"));
        const hidden = getAttr(tag, "hidden");
        if (!Number.isFinite(min) || !Number.isFinite(max)) {
            return;
        }
        for (let c = min; c <= max; c++) {
            if (Number.isFinite(width)) {
                widths[c - 1] = width;
            }
            if (hidden === "1" || hidden === "true") {
                hiddenCols.push(c - 1);
            }
        }
    });
    const format = findTags(xml, "sheetFormatPr", 0, head)[0] ?? "";
    const view = findTags(xml, "sheetView", 0, head)[0] ?? "";
    const pane = findTags(xml, "pane", 0, head)[0];
    let freezeRows = 0;
    let freezeCols = 0;
    if (pane && /frozen/.test(getAttr(pane, "state") ?? "")) {
        freezeRows = Math.floor(Number(getAttr(pane, "ySplit") ?? 0)) || 0;
        freezeCols = Math.floor(Number(getAttr(pane, "xSplit") ?? 0)) || 0;
    }
    const merges: CellRange[] = [];
    if (dataEnd >= 0) {
        findTags(xml, "mergeCell", dataEnd).forEach(tag => {
            const range = parseRange(getAttr(tag, "ref") ?? "");
            if (range) {
                merges.push(range);
            }
        });
    }
    const baseWidth = Number(getAttr(format, "baseColWidth") ?? 8);
    return {
        colWidths: widths,
        hiddenCols,
        freezeRows,
        freezeCols,
        defaultRowHeight: Number(getAttr(format, "defaultRowHeight") ?? 15) || 15,
        defaultColWidth: Number(getAttr(format, "defaultColWidth") ?? baseWidth + 0.43) || 8.43,
        showGrid: getAttr(view, "showGridLines") !== "0",
        merges
    };
}

/** Index of the next tag at or after p. */
function nextTag(xml: string, p: number): number {
    return xml.indexOf("<", p);
}

/** Start index of an attribute value inside a short tag string, or -1. `needle` is e.g. ' r="'. */
function attrPos(tag: string, needle: string): number {
    const i = tag.indexOf(needle);
    return i < 0 ? -1 : i + needle.length;
}

export interface SheetParseContext {
    sst: string[];
    table: StringTable;
    dateStyles: Set<number>;
    date1904: boolean;
}

/**
 * Parses one worksheet XML into columnar storage. Single pass, string scanning only.
 */
export function parseSheetXml(
    xml: string,
    meta: { name: string; path: string; hidden: boolean },
    ctx: SheetParseContext
): ParsedSheet {
    const columns: ColumnBuilder[] = [];
    const formulas: Array<[number, number, string]> = [];
    const shared = new Map<string, { text: string; row: number; col: number }>();
    const rowAttrs: Array<[number, string]> = [];
    const rowHeights: Array<[number, number]> = [];
    const hiddenRows: number[] = [];
    const sstIndex: Int32Array = new Int32Array(ctx.sst.length).fill(-1);

    const getColumn = (c: number): ColumnBuilder => {
        let col = columns[c];
        if (!col) {
            for (let i = columns.length; i <= c; i++) {
                if (!columns[i]) {
                    columns[i] = new ColumnBuilder(256);
                }
            }
            col = columns[c];
        }
        return col;
    };

    let rowCount = 0;
    let colCount = 0;
    let row = -1;
    let col = -1;

    const dataStart = xml.indexOf("<sheetData");
    const dataEnd = dataStart < 0 ? -1 : xml.indexOf("</sheetData>", dataStart);
    let p = dataStart < 0 ? xml.length : xml.indexOf(">", dataStart) + 1;
    const end = dataEnd < 0 ? p : dataEnd;

    while (p < end) {
        const lt = nextTag(xml, p);
        if (lt < 0 || lt >= end) {
            break;
        }
        const c1 = xml.charCodeAt(lt + 1);
        const c2 = xml.charCodeAt(lt + 2);

        // <row ...>
        if (c1 === 114 && c2 === 111 && xml.charCodeAt(lt + 3) === 119) {
            const tagEnd = xml.indexOf(">", lt);
            const tag = xml.slice(lt, tagEnd + 1);
            const r = getAttr(tag, "r");
            row = r ? parseInt(r, 10) - 1 : row + 1;
            col = -1;
            if (row + 1 > rowCount) {
                rowCount = row + 1;
            }
            if (tag.length > 12) {
                const ht = getAttr(tag, "ht");
                const custom = getAttr(tag, "customHeight");
                if (ht !== undefined && (custom === "1" || custom === "true")) {
                    rowHeights.push([row, Number(ht)]);
                }
                const hidden = getAttr(tag, "hidden");
                if (hidden === "1" || hidden === "true") {
                    hiddenRows.push(row);
                }
                const extra = tag
                    .replace(/^<row/, "")
                    .replace(/\/?>$/, "")
                    .replace(/\s(r|spans|ht|customHeight|hidden|dyDescent|x14ac:dyDescent)="[^"]*"/g, "")
                    .trim();
                if (extra) {
                    rowAttrs.push([row, extra]);
                }
            }
            p = tagEnd + 1;
            continue;
        }

        // <c ...> cell — attributes and children are read in place (no per-cell substrings)
        if (c1 === 99 && (c2 === 32 || c2 === 62 || c2 === 47)) {
            const tagEnd = xml.indexOf(">", lt);
            const selfClosing = xml.charCodeAt(tagEnd - 1) === 47;
            const tag = xml.slice(lt, tagEnd);
            const refAt = attrPos(tag, ' r="');
            if (refAt >= 0) {
                let n = 0;
                let i = refAt;
                for (let ch = tag.charCodeAt(i); ch >= 65 && ch <= 90; ch = tag.charCodeAt(++i)) {
                    n = n * 26 + (ch - 64);
                }
                col = n - 1;
                if (row < 0) {
                    // cell outside a <row>: take the row from the reference
                    row = parseInt(tag.slice(i, tag.indexOf('"', i)), 10) - 1;
                }
            } else {
                col++;
            }
            if (row < 0) {
                row = 0;
            }
            if (row + 1 > rowCount) {
                rowCount = row + 1;
            }
            if (col + 1 > colCount) {
                colCount = col + 1;
            }
            const sAt = attrPos(tag, ' s="');
            const style = sAt >= 0 ? parseInt(tag.slice(sAt, tag.indexOf('"', sAt)), 10) || 0 : 0;
            const tAt = attrPos(tag, ' t="');
            const type = tAt >= 0 ? tag.slice(tAt, tag.indexOf('"', tAt)) : undefined;
            const column = getColumn(col);
            column.ensure(row);
            if (style) {
                column.styles[row] = style;
            }

            if (selfClosing) {
                p = tagEnd + 1;
                continue;
            }
            let close = xml.indexOf("</c>", tagEnd);
            if (close < 0 || close > end) {
                close = end;
            }
            p = close + 4;

            // children: <f>, <v>, <is> (walk them in order; never search past </c>)
            let raw: string | undefined;
            let inlineText: string | undefined;
            let q = tagEnd + 1;
            while (q < close) {
                const lt2 = xml.indexOf("<", q);
                if (lt2 < 0 || lt2 >= close) {
                    break;
                }
                const ch = xml.charCodeAt(lt2 + 1);
                const ch2 = xml.charCodeAt(lt2 + 2);
                const childEnd = xml.indexOf(">", lt2);
                const childSelfClosing = xml.charCodeAt(childEnd - 1) === 47;
                if (ch === 102 && (ch2 === 62 || ch2 === 32 || ch2 === 47)) {
                    // <f>
                    const fEnd = childSelfClosing ? childEnd + 1 : xml.indexOf("</f>", childEnd) + 4;
                    const fTag = xml.slice(lt2, childEnd + 1);
                    let text = childSelfClosing ? "" : unescapeXml(xml.slice(childEnd + 1, fEnd - 4));
                    if (getAttr(fTag, "t") === "shared") {
                        const si = getAttr(fTag, "si") ?? "";
                        const master = shared.get(si);
                        if (text) {
                            shared.set(si, { text, row, col });
                        } else if (master) {
                            text = translateFormula(master.text, row - master.row, col - master.col);
                        }
                    }
                    if (text) {
                        formulas.push([row, col, text]);
                    }
                    q = fEnd;
                } else if (ch === 118 && (ch2 === 62 || ch2 === 32 || ch2 === 47)) {
                    // <v>
                    if (childSelfClosing) {
                        q = childEnd + 1;
                    } else {
                        const vClose = xml.indexOf("</v>", childEnd);
                        raw = xml.slice(childEnd + 1, vClose);
                        q = vClose + 4;
                    }
                } else if (ch === 105 && ch2 === 115) {
                    // <is>
                    inlineText = childSelfClosing ? "" : textOf(xml.slice(lt2, close));
                    q = close;
                } else {
                    q = childEnd + 1;
                }
            }

            if (type === undefined || type === "n") {
                if (raw !== undefined && raw !== "") {
                    const n = +raw;
                    if (n === n) {
                        column.kinds[row] = ctx.dateStyles.has(style) ? K_DATE : K_NUM;
                        column.nums[row] = n;
                    } else {
                        column.kinds[row] = K_STR;
                        column.strs[row] = ctx.table.add(unescapeXml(raw));
                    }
                }
            } else if (type === "s") {
                const idx = raw === undefined ? -1 : parseInt(raw, 10);
                if (idx >= 0 && idx < ctx.sst.length) {
                    let mapped = sstIndex[idx];
                    if (mapped < 0) {
                        mapped = ctx.table.add(ctx.sst[idx]);
                        sstIndex[idx] = mapped;
                    }
                    column.kinds[row] = K_STR;
                    column.strs[row] = mapped;
                }
            } else if (type === "inlineStr") {
                column.kinds[row] = K_STR;
                column.strs[row] = ctx.table.add(inlineText ?? "");
            } else if (type === "str") {
                column.kinds[row] = K_STR;
                column.strs[row] = ctx.table.add(unescapeXml(raw ?? ""));
            } else if (type === "b") {
                column.kinds[row] = K_BOOL;
                column.nums[row] = raw === "1" || raw === "true" ? 1 : 0;
            } else if (type === "e") {
                column.kinds[row] = K_ERR;
                column.strs[row] = ctx.table.add(unescapeXml(raw ?? "#ERROR"));
            } else if (type === "d") {
                const serial = raw ? parseIsoToSerial(raw.replace(/Z$/, "").slice(0, 19), ctx.date1904) : undefined;
                if (serial !== undefined) {
                    column.kinds[row] = K_DATE;
                    column.nums[row] = serial;
                } else if (raw) {
                    column.kinds[row] = K_STR;
                    column.strs[row] = ctx.table.add(raw);
                }
            }
            continue;
        }

        // anything else: skip to the end of this tag
        const gt = xml.indexOf(">", lt);
        p = gt < 0 ? end : gt + 1;
    }

    const finished: ColumnData[] = [];
    for (let c = 0; c < colCount; c++) {
        finished.push((columns[c] ?? new ColumnBuilder(0)).finish(rowCount));
    }

    const layout = parseLayout(xml, dataStart, dataEnd);
    return {
        name: meta.name,
        path: meta.path,
        hidden: meta.hidden,
        rowCount,
        colCount,
        columns: finished,
        formulas,
        rowAttrs,
        rowHeights,
        hiddenRows,
        ...layout
    };
}

export interface XlsxReadResult {
    workbook: ParsedWorkbook;
    files: Unzipped;
}

export async function readXlsx(bytes: Uint8Array, fileName: string): Promise<XlsxReadResult> {
    let files: Unzipped;
    try {
        files = await unzip(bytes);
    } catch (e) {
        throw new Error(
            "This file is not a valid .xlsx workbook. Old .xls files must be saved as .xlsx in Excel first."
        );
    }
    const workbookXml = readText(files, "xl/workbook.xml");
    if (!workbookXml) {
        throw new Error("The workbook is missing xl/workbook.xml.");
    }
    const relsXml = readText(files, "xl/_rels/workbook.xml.rels") ?? "";
    const rels = new Map<string, string>();
    findTags(relsXml, "Relationship").forEach(tag => {
        const id = getAttr(tag, "Id");
        const target = getAttr(tag, "Target");
        if (id && target) {
            rels.set(id, resolveTarget(target));
        }
    });

    const prTag = findTags(workbookXml, "workbookPr")[0] ?? "";
    const date1904Attr = getAttr(prTag, "date1904");
    const date1904 = date1904Attr === "1" || date1904Attr === "true";

    const sst = parseSharedStrings(readText(files, "xl/sharedStrings.xml"));
    const themePath = Array.from(rels.values()).find(t => /theme\d*\.xml$/.test(t)) ?? "xl/theme/theme1.xml";
    const { formats } = parseStyles(readText(files, "xl/styles.xml"), parseTheme(readText(files, themePath)));
    const dateStyles = dateStylesOf(formats);
    const table = new StringTable();
    const ctx: SheetParseContext = { sst, table, dateStyles: new Set(dateStyles), date1904 };

    const sheets: ParsedSheet[] = [];
    findTags(workbookXml, "sheet").forEach(tag => {
        const name = getAttr(tag, "name") ?? `Sheet${sheets.length + 1}`;
        const rid = getAttr(tag, "r:id") ?? getAttr(tag, "id");
        const path = rid ? rels.get(rid) : undefined;
        const state = getAttr(tag, "state");
        if (!path || !files[path]) {
            return; // chart sheets / dialog sheets are not supported, they stay untouched
        }
        if (!/worksheets\//.test(path)) {
            return;
        }
        const xml = strFromU8(files[path]);
        sheets.push(parseSheetXml(xml, { name, path, hidden: state === "hidden" || state === "veryHidden" }, ctx));
    });

    if (sheets.length === 0) {
        throw new Error("The workbook contains no worksheets.");
    }

    return {
        workbook: { format: "xlsx", fileName, sheets, strings: table.strings, date1904, dateStyles, formats },
        files
    };
}

/* ------------------------------------------------------------------ */
/* CSV                                                                 */
/* ------------------------------------------------------------------ */

const NUMBER_RE = /^-?(\d+|\d{1,3}(,\d{3})+)(\.\d+)?([eE][-+]?\d+)?$/;

export function readCsv(text: string, fileName: string): ParsedWorkbook {
    const result = Papa.parse<string[]>(text.replace(/^\ufeff/, ""), { skipEmptyLines: false });
    const rows = result.data;
    // drop trailing empty lines
    while (rows.length > 0 && rows[rows.length - 1].every(v => v === "")) {
        rows.pop();
    }
    const table = new StringTable();
    const colCount = rows.reduce((m, r) => Math.max(m, r.length), 0);
    const builders = Array.from({ length: colCount }, () => new ColumnBuilder(rows.length));
    rows.forEach((r, row) => {
        r.forEach((value, c) => {
            if (value === "") {
                return;
            }
            const b = builders[c];
            const trimmed = value.trim();
            if (NUMBER_RE.test(trimmed) && !/^0\d/.test(trimmed)) {
                b.kinds[row] = K_NUM;
                b.nums[row] = Number(trimmed.replace(/,/g, ""));
                return;
            }
            const serial = parseIsoToSerial(trimmed);
            if (serial !== undefined) {
                b.kinds[row] = K_DATE;
                b.nums[row] = serial;
                return;
            }
            b.kinds[row] = K_STR;
            b.strs[row] = table.add(value);
        });
    });
    return {
        format: "csv",
        fileName,
        sheets: [
            {
                name: fileName.replace(/\.[^.]+$/, "") || "Sheet1",
                path: "",
                hidden: false,
                rowCount: rows.length,
                colCount,
                columns: builders.map(b => b.finish(rows.length)),
                colWidths: [],
                formulas: [],
                rowAttrs: [],
                rowHeights: [],
                hiddenRows: [],
                hiddenCols: [],
                merges: [],
                freezeRows: 0,
                freezeCols: 0,
                defaultRowHeight: 15,
                defaultColWidth: 8.43,
                showGrid: true
            }
        ],
        strings: table.strings,
        date1904: false,
        dateStyles: [],
        formats: [DEFAULT_FORMAT]
    };
}

export function isCsvName(name: string): boolean {
    return /\.(csv|txt|tsv)$/i.test(name);
}

/** Creates an empty workbook to start from scratch. */
export function emptyWorkbook(fileName: string, rows = 50, cols = 10): ParsedWorkbook {
    return {
        format: "xlsx",
        fileName,
        sheets: [
            {
                name: "Sheet1",
                path: "",
                hidden: false,
                rowCount: rows,
                colCount: cols,
                columns: Array.from({ length: cols }, () => new ColumnBuilder(rows).finish(rows)),
                colWidths: [],
                formulas: [],
                rowAttrs: [],
                rowHeights: [],
                hiddenRows: [],
                hiddenCols: [],
                merges: [],
                freezeRows: 0,
                freezeCols: 0,
                defaultRowHeight: 15,
                defaultColWidth: 8.43,
                showGrid: true
            }
        ],
        strings: [],
        date1904: false,
        dateStyles: [],
        formats: [DEFAULT_FORMAT]
    };
}

export const DEFAULT_FORMAT: CellFormat = { numFmtId: 0, fontName: "Calibri", fontSize: 11 };

export { K_EMPTY };
