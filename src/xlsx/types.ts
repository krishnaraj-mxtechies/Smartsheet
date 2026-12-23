/**
 * Compact, columnar in-memory representation of a workbook.
 *
 * Every column stores its cells in typed arrays (one entry per row), so a sheet with
 * 100k rows x 20 columns needs ~30 MB instead of millions of JS objects. Strings are
 * interned in one table per workbook and referenced by index.
 */

export const K_EMPTY = 0;
export const K_NUM = 1;
export const K_STR = 2;
export const K_BOOL = 3;
export const K_DATE = 4;
export const K_ERR = 5;

export type CellKind = 0 | 1 | 2 | 3 | 4 | 5;

export interface ColumnData {
    kinds: Uint8Array;
    /** numbers, booleans (0/1) and dates (Excel serial) */
    nums: Float64Array;
    /** index into ParsedWorkbook.strings, -1 when not a string */
    strs: Int32Array;
    /** cell style index (xf) from styles.xml */
    styles: Uint16Array;
}

export interface ParsedSheet {
    name: string;
    /** zip path, e.g. xl/worksheets/sheet1.xml (empty for CSV / new sheets) */
    path: string;
    hidden: boolean;
    rowCount: number;
    colCount: number;
    columns: ColumnData[];
    /** Column widths in Excel character units, by column index. */
    colWidths: number[];
    /** Raw formula elements of formula cells: [row, col, "<f ...>...</f>"] */
    formulas: Array<[number, number, string]>;
    /** Raw row attributes (ht, customHeight, hidden, s, ...) by row index. */
    rowAttrs: Array<[number, string]>;
}

export interface ParsedWorkbook {
    format: "xlsx" | "csv";
    fileName: string;
    sheets: ParsedSheet[];
    strings: string[];
    date1904: boolean;
    /** style indices whose number format is a date/time format */
    dateStyles: number[];
}

/** A cell value as plain data (used for edits and messages). */
export interface CellValue {
    k: CellKind;
    n?: number;
    s?: string;
}

export const EMPTY_CELL: CellValue = { k: K_EMPTY };

/** What the main thread sends to the writer for one sheet. */
export interface SheetSnapshot {
    sheetIndex: number;
    name: string;
    /** physical row indices in save order; values >= base rowCount are appended rows */
    order: Int32Array;
    /** physical column indices in save order; values >= base colCount are appended columns */
    colOrder: Int32Array;
    /** edited cells: [physRow, physCol, kind, number, string] */
    edits: Array<[number, number, CellKind, number, string | null]>;
    /** rows were deleted/reordered or columns deleted/reordered */
    structureChanged: boolean;
}
