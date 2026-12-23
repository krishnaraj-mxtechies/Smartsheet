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
    /** cell format index (cellXfs) from styles.xml */
    styles: Uint16Array;
}

export interface BorderSide {
    /** thin, medium, thick, dashed, dotted, double, hair, mediumDashed, ... */
    style: string;
    /** #RRGGBB */
    color?: string;
}

/** A resolved cell format (one cellXfs entry). Colors are #RRGGBB. */
export interface CellFormat {
    numFmtId: number;
    numFmt?: string;
    fontName?: string;
    fontSize?: number;
    bold?: boolean;
    italic?: boolean;
    underline?: boolean;
    strike?: boolean;
    color?: string;
    fill?: string;
    left?: BorderSide;
    right?: BorderSide;
    top?: BorderSide;
    bottom?: BorderSide;
    /** general, left, center, right, fill, justify, centerContinuous, distributed */
    hAlign?: string;
    /** top, center, bottom, justify, distributed */
    vAlign?: string;
    wrap?: boolean;
    indent?: number;
}

/** A rectangle of cells, 0-based, inclusive. */
export interface CellRange {
    r0: number;
    c0: number;
    r1: number;
    c1: number;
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
    /** Formula cells: [row, col, formula text without "="]. Shared formulas are expanded. */
    formulas: Array<[number, number, string]>;
    /** Raw row attributes we do not interpret (e.g. outline levels), by row index. */
    rowAttrs: Array<[number, string]>;
    /** Custom row heights in points: [row, height]. */
    rowHeights: Array<[number, number]>;
    hiddenRows: number[];
    hiddenCols: number[];
    merges: CellRange[];
    freezeRows: number;
    freezeCols: number;
    /** points */
    defaultRowHeight: number;
    /** characters */
    defaultColWidth: number;
    /** sheet shows grid lines */
    showGrid: boolean;
}

export interface ParsedWorkbook {
    format: "xlsx" | "csv";
    fileName: string;
    sheets: ParsedSheet[];
    strings: string[];
    date1904: boolean;
    /** style indices whose number format is a date/time format */
    dateStyles: number[];
    /** resolved cell formats, by cellXfs index */
    formats: CellFormat[];
}

/** A cell value as plain data (used for edits and messages). */
export interface CellValue {
    k: CellKind;
    n?: number;
    s?: string;
}

export const EMPTY_CELL: CellValue = { k: K_EMPTY };

/**
 * What the main thread sends to the writer for one sheet. Physical indexes address cells of the
 * original file (or allocated for new rows/columns); positions are 0-based places in the saved sheet.
 */
export interface SheetSnapshot {
    sheetIndex: number;
    name: string;
    /** physical row indices in save order; values >= base rowCount are new rows */
    order: Int32Array;
    /** physical column indices in save order; values >= base colCount are new columns */
    colOrder: Int32Array;
    /** changed cell values (including computed formula results): [physRow, physCol, kind, number, string] */
    edits: Array<[number, number, CellKind, number, string | null]>;
    /** changed cell formats: [physRow, physCol, formatIndex] */
    styles: Array<[number, number, number]>;
    /** every formula cell of the sheet: [physRow, physCol, text] */
    formulas: Array<[number, number, string]>;
    /** [position, points] */
    rowHeights: Array<[number, number]>;
    /** [position, characters] for every column that has a width */
    colWidths: Array<[number, number]>;
    hiddenRows: number[];
    hiddenCols: number[];
    merges: CellRange[];
    freezeRows: number;
    freezeCols: number;
    /** rows were deleted/reordered or columns deleted/reordered */
    structureChanged: boolean;
}

export interface SaveRequest {
    snapshots: SheetSnapshot[];
    /** formats added in the editor, starting at index base.formats.length */
    newFormats: CellFormat[];
    /** final sheet order and names; entries without a base sheet are new sheets */
    sheetOrder: Array<{ index: number; name: string; hidden: boolean }>;
    /** indexes of original sheets that were deleted */
    deletedSheets?: number[];
}
