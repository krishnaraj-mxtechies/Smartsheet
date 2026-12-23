import {
    DepthError,
    EvalContext,
    evaluateFormula,
    isError,
    isSupportedFormula,
    Scalar,
    XlError
} from "../formula/evaluate";
import { AxisMap, deleteMap, insertMap, remapFormula, renameSheetInFormula, translateFormula } from "../formula/parse";
import { formatSerial, isDateFormat, parseIsoToSerial } from "../xlsx/dates";
import { formatNumberWith, formatTextWith, generalNumber } from "../xlsx/numfmt";
import {
    CellFormat,
    CellKind,
    CellRange,
    CellValue,
    EMPTY_CELL,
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
} from "../xlsx/types";

/**
 * Editable view over a parsed workbook. Base cells stay in the typed arrays received from the
 * worker; changes live in sparse overlays keyed by physical cell (row * 16384 + col). Rows and
 * columns are ordered by `rowOrder` / `colOrder` (positions), so inserting, deleting, moving and
 * sorting never copy cell data. Formulas are stored as text with references to positions and are
 * rewritten when rows or columns are inserted, deleted, moved or sorted, like Excel does.
 */

export const KEY = 16384;
const MAX_UNDO = 100;

export type ColumnKind = "text" | "number" | "date" | "boolean";

function identity(n: number): Int32Array {
    const a = new Int32Array(n);
    for (let i = 0; i < n; i++) {
        a[i] = i;
    }
    return a;
}

export function formatNumber(n: number): string {
    return generalNumber(n);
}

/* ------------------------------------------------------------------ */
/* Input parsing                                                       */
/* ------------------------------------------------------------------ */

const NUMBER_INPUT = /^[-+]?(\d+|\d{1,3}(,\d{3})+)(\.\d+)?([eE][-+]?\d+)?$/;
const COMMA_DECIMAL = /^[-+]?\d+,\d+$/;

export interface ParsedInput {
    value: CellValue;
    formula?: string;
    /** number format to apply when the cell has none (e.g. typed percent or date) */
    numFmt?: string;
}

/** Interprets typed or pasted text the way a spreadsheet would. */
export function parseInput(text: string, columnKind: ColumnKind, date1904: boolean): CellValue {
    return parseEntry(text, columnKind, date1904).value;
}

export function parseEntry(text: string, columnKind: ColumnKind, date1904: boolean): ParsedInput {
    if (text.startsWith("=") && text.length > 1) {
        return { value: EMPTY_CELL, formula: text.slice(1) };
    }
    if (text.startsWith("'")) {
        return { value: text.length > 1 ? { k: K_STR, s: text.slice(1) } : EMPTY_CELL };
    }
    const t = text.trim();
    if (t === "") {
        return { value: EMPTY_CELL };
    }
    if (/^(true|false)$/i.test(t)) {
        return { value: { k: K_BOOL, n: t.toLowerCase() === "true" ? 1 : 0 } };
    }
    if (columnKind === "boolean" && /^(yes|no|y|n|1|0|x)$/i.test(t)) {
        return { value: { k: K_BOOL, n: /^(yes|y|1|x)$/i.test(t) ? 1 : 0 } };
    }
    const leadingZeroCode = /^0\d/.test(t) && !t.includes(".");
    if (!leadingZeroCode) {
        if (NUMBER_INPUT.test(t)) {
            return { value: { k: K_NUM, n: Number(t.replace(/,/g, "")) } };
        }
        if (columnKind === "number" && COMMA_DECIMAL.test(t)) {
            return { value: { k: K_NUM, n: Number(t.replace(",", ".")) } };
        }
        if (/^[-+]?\d+(\.\d+)?%$/.test(t)) {
            const decimals = (t.split(".")[1] ?? "").replace("%", "").length;
            return {
                value: { k: K_NUM, n: Number(t.slice(0, -1)) / 100 },
                numFmt: decimals ? "0." + "0".repeat(decimals) + "%" : "0%"
            };
        }
        const currency = /^([$€£₹¥])\s?(-?\d{1,3}(,\d{3})*(\.\d+)?|-?\d+(\.\d+)?)$/.exec(t);
        if (currency) {
            return {
                value: { k: K_NUM, n: Number(currency[2].replace(/,/g, "")) },
                numFmt: `"${currency[1]}"#,##0.00`
            };
        }
    }
    const iso = parseIsoToSerial(t, date1904);
    if (iso !== undefined) {
        return { value: { k: K_DATE, n: iso }, numFmt: /[ T]\d/.test(t) ? "yyyy-mm-dd hh:mm" : "yyyy-mm-dd" };
    }
    const dmy = /^(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})$/.exec(t);
    if (dmy && (columnKind === "date" || Number(dmy[1]) > 12)) {
        const serial = parseIsoToSerial(`${dmy[3]}-${dmy[2]}-${dmy[1]}`, date1904);
        if (serial !== undefined) {
            return { value: { k: K_DATE, n: serial }, numFmt: "yyyy-mm-dd" };
        }
    }
    if (columnKind === "date") {
        const parsed = Date.parse(t);
        if (!Number.isNaN(parsed)) {
            const d = new Date(parsed);
            const serial = parseIsoToSerial(
                `${d.getFullYear()}-${
                    d.getMonth() + 1
                }-${d.getDate()} ${d.getHours()}:${d.getMinutes()}:${d.getSeconds()}`,
                date1904
            );
            if (serial !== undefined) {
                return { value: { k: K_DATE, n: serial }, numFmt: "yyyy-mm-dd" };
            }
        }
    }
    return { value: { k: K_STR, s: text } };
}

/* ------------------------------------------------------------------ */
/* Sheet                                                               */
/* ------------------------------------------------------------------ */

export class SheetModel {
    readonly base: ParsedSheet;
    name: string;
    hidden: boolean;
    rowOrder: Int32Array;
    colOrder: Int32Array;
    nextRow: number;
    nextCol: number;
    /** value overlay (physical key) */
    readonly values = new Map<number, CellValue>();
    /** format overlay (physical key) */
    readonly styles = new Map<number, number>();
    /** every formula cell (physical key) -> text without "=" */
    formulas = new Map<number, string>();
    readonly rowHeights = new Map<number, number>();
    readonly colWidths = new Map<number, number>();
    readonly hiddenRows = new Set<number>();
    readonly hiddenCols = new Set<number>();
    merges: CellRange[];
    freezeRows: number;
    freezeCols: number;
    structureChanged = false;
    /** deleted in the editor (kept for undo) */
    deleted = false;
    private rowPosCache?: Int32Array;
    private colPosCache?: Int32Array;
    private kinds = new Map<number, ColumnKind>();

    constructor(public readonly workbook: ParsedWorkbook, public readonly index: number, sheet?: ParsedSheet) {
        this.base = sheet ?? workbook.sheets[index];
        this.name = this.base.name;
        this.hidden = this.base.hidden;
        const rows = Math.max(this.base.rowCount, 1);
        const cols = Math.max(this.base.colCount, 1);
        this.rowOrder = identity(rows);
        this.colOrder = identity(cols);
        this.nextRow = rows;
        this.nextCol = cols;
        this.base.formulas.forEach(([r, c, f]) => this.formulas.set(r * KEY + c, f));
        this.base.rowHeights.forEach(([r, h]) => this.rowHeights.set(r, h));
        this.base.colWidths.forEach((w, c) => {
            if (w !== undefined) {
                this.colWidths.set(c, w);
            }
        });
        this.base.hiddenRows.forEach(r => this.hiddenRows.add(r));
        this.base.hiddenCols.forEach(c => this.hiddenCols.add(c));
        this.merges = this.base.merges.map(m => ({ ...m }));
        this.freezeRows = this.base.freezeRows;
        this.freezeCols = this.base.freezeCols;
        // grow the grid to include merged areas and formulas outside the data
        const maxRow = Math.max(this.rowOrder.length, ...this.merges.map(m => m.r1 + 1));
        const maxCol = Math.max(this.colOrder.length, ...this.merges.map(m => m.c1 + 1));
        if (maxRow > this.rowOrder.length) {
            this.rowOrder = identity(maxRow);
            this.nextRow = maxRow;
        }
        if (maxCol > this.colOrder.length) {
            this.colOrder = identity(maxCol);
            this.nextCol = maxCol;
        }
    }

    /* ---------- positions ---------- */

    invalidateOrder(): void {
        this.rowPosCache = undefined;
        this.colPosCache = undefined;
        this.kinds.clear();
    }

    rowPos(phys: number): number {
        if (!this.rowPosCache || this.rowPosCache.length < this.nextRow) {
            const cache = new Int32Array(this.nextRow).fill(-1);
            this.rowOrder.forEach((p, i) => (cache[p] = i));
            this.rowPosCache = cache;
        }
        return this.rowPosCache[phys] ?? -1;
    }

    colPos(phys: number): number {
        if (!this.colPosCache || this.colPosCache.length < this.nextCol) {
            const cache = new Int32Array(this.nextCol).fill(-1);
            this.colOrder.forEach((p, i) => (cache[p] = i));
            this.colPosCache = cache;
        }
        return this.colPosCache[phys] ?? -1;
    }

    /* ---------- raw values ---------- */

    baseCell(r: number, c: number): CellValue {
        if (r >= this.base.rowCount || c >= this.base.colCount) {
            return EMPTY_CELL;
        }
        const col = this.base.columns[c];
        const k = col.kinds[r] as CellKind;
        if (k === K_EMPTY) {
            return EMPTY_CELL;
        }
        if (k === K_STR || k === K_ERR) {
            return { k, s: this.workbook.strings[col.strs[r]] };
        }
        return { k, n: col.nums[r] };
    }

    /** Stored value (formula cells: the last calculated value from the file or the editor). */
    rawCell(r: number, c: number): CellValue {
        return this.values.get(r * KEY + c) ?? this.baseCell(r, c);
    }

    rawKind(r: number, c: number): CellKind {
        const v = this.values.get(r * KEY + c);
        if (v) {
            return v.k;
        }
        if (r >= this.base.rowCount || c >= this.base.colCount) {
            return K_EMPTY;
        }
        return this.base.columns[c].kinds[r] as CellKind;
    }

    formula(r: number, c: number): string | undefined {
        return this.formulas.size ? this.formulas.get(r * KEY + c) : undefined;
    }

    styleId(r: number, c: number): number {
        const s = this.styles.get(r * KEY + c);
        if (s !== undefined) {
            return s;
        }
        if (r >= this.base.rowCount || c >= this.base.colCount) {
            return 0;
        }
        return this.base.columns[c].styles[r];
    }

    isEdited(r: number, c: number): boolean {
        return this.values.has(r * KEY + c);
    }

    equalsBase(r: number, c: number, value: CellValue): boolean {
        const b = this.baseCell(r, c);
        if (b.k !== value.k) {
            return false;
        }
        if (b.k === K_EMPTY) {
            return true;
        }
        return b.k === K_STR || b.k === K_ERR ? b.s === value.s : b.n === value.n;
    }

    /** Dominant type of a column, from a sample of its cells (cached). */
    columnKind(c: number, skipRows = 0): ColumnKind {
        const cached = this.kinds.get(c);
        if (cached) {
            return cached;
        }
        const counts = [0, 0, 0, 0, 0, 0];
        const sample = Math.min(this.rowOrder.length, 500 + skipRows);
        for (let i = skipRows; i < sample; i++) {
            counts[this.rawKind(this.rowOrder[i], c)]++;
        }
        let kind: ColumnKind = "text";
        const filled = counts[K_NUM] + counts[K_STR] + counts[K_DATE] + counts[K_BOOL];
        if (filled > 0) {
            if (counts[K_NUM] / filled > 0.6) {
                kind = "number";
            } else if (counts[K_DATE] / filled > 0.6) {
                kind = "date";
            } else if (counts[K_BOOL] / filled > 0.6) {
                kind = "boolean";
            }
        }
        this.kinds.set(c, kind);
        return kind;
    }

    invalidateKinds(): void {
        this.kinds.clear();
    }

    /* ---------- sizes (points / characters) ---------- */

    rowHeightPt(phys: number): number {
        return this.rowHeights.get(phys) ?? this.base.defaultRowHeight;
    }

    colWidthChars(phys: number): number {
        return this.colWidths.get(phys) ?? this.base.defaultColWidth;
    }

    mergeAt(r: number, c: number): CellRange | undefined {
        if (!this.merges.length) {
            return undefined;
        }
        return this.merges.find(m => r >= m.r0 && r <= m.r1 && c >= m.c0 && c <= m.c1);
    }
}

/* ------------------------------------------------------------------ */
/* Workbook                                                            */
/* ------------------------------------------------------------------ */

interface Operation {
    sheet: number;
    undo: () => void;
    redo: () => void;
}

interface StructureState {
    sheet: number;
    rowOrder: Int32Array;
    colOrder: Int32Array;
    nextRow: number;
    nextCol: number;
    merges: CellRange[];
    freezeRows: number;
    freezeCols: number;
    structureChanged: boolean;
    formulas: Array<Map<number, string>>;
}

export interface CellChange {
    r: number;
    c: number;
    /** constant value; ignored when formula is set */
    value?: CellValue;
    /** formula text without "="; null removes the formula */
    formula?: string | null;
}

export interface DisplayCell {
    text: string;
    kind: CellKind;
    color?: string;
    /** number shown (for alignment) */
    numeric: boolean;
    error: boolean;
}

export class WorkbookModel {
    readonly sheets: SheetModel[];
    readonly formats: CellFormat[];
    private readonly baseFormatCount: number;
    private readonly formatIndex = new Map<string, number>();
    private undoStack: Operation[] = [];
    private redoStack: Operation[] = [];
    private dirtySheets = new Set<number>();
    private renamed = false;
    version = 0;
    /** circular references found in the last calculation */
    circular = false;

    private memo = new Map<number, Scalar>();
    private memoVersion = -1;
    private inProgress = new Set<number>();
    private depth = 0;
    private supported = new Map<string, boolean>();
    private collecting?: Operation[];

    constructor(public readonly workbook: ParsedWorkbook) {
        this.sheets = workbook.sheets.map((_, i) => new SheetModel(workbook, i));
        this.formats = workbook.formats.length
            ? [...workbook.formats]
            : [{ numFmtId: 0, fontName: "Calibri", fontSize: 11 }];
        this.baseFormatCount = this.formats.length;
        this.formats.forEach((f, i) => {
            const key = this.formatKey(f);
            if (!this.formatIndex.has(key)) {
                this.formatIndex.set(key, i);
            }
        });
    }

    get dirty(): boolean {
        return this.dirtySheets.size > 0 || this.renamed;
    }

    get canUndo(): boolean {
        return this.undoStack.length > 0;
    }

    get canRedo(): boolean {
        return this.redoStack.length > 0;
    }

    get changeCount(): number {
        return this.sheets.reduce((n, s) => n + s.values.size, 0);
    }

    markAllDirty(): void {
        this.sheets.forEach(s => this.dirtySheets.add(s.index));
        this.version++;
    }

    /* ---------- formats ---------- */

    private formatKey(f: CellFormat): string {
        const clean: Record<string, unknown> = {};
        (Object.keys(f) as Array<keyof CellFormat>).sort().forEach(k => {
            if (f[k] !== undefined && f[k] !== false && f[k] !== "") {
                clean[k] = f[k];
            }
        });
        clean.numFmtId = f.numFmtId ?? 0;
        return JSON.stringify(clean);
    }

    format(id: number): CellFormat {
        return this.formats[id] ?? this.formats[0];
    }

    formatId(f: CellFormat): number {
        const clean: Record<string, unknown> = {};
        (Object.keys(f) as Array<keyof CellFormat>).sort().forEach(k => {
            if (f[k] !== undefined && f[k] !== false && f[k] !== "") {
                clean[k] = f[k];
            }
        });
        clean.numFmtId = f.numFmtId ?? 0;
        const key = JSON.stringify(clean);
        let id = this.formatIndex.get(key);
        if (id === undefined) {
            id = this.formats.length;
            this.formats.push(clean as unknown as CellFormat);
            this.formatIndex.set(key, id);
        }
        return id;
    }

    isDateStyle(id: number): boolean {
        const f = this.format(id);
        return isDateFormat(f.numFmtId, f.numFmt);
    }

    /* ---------- recording ---------- */

    /** Runs several changes as one undo step. */
    group(fn: () => void): void {
        if (this.collecting) {
            fn();
            return;
        }
        this.collecting = [];
        try {
            fn();
        } finally {
            const ops = this.collecting;
            this.collecting = undefined;
            if (ops.length === 1) {
                this.record(ops[0]);
            } else if (ops.length > 1) {
                this.record({
                    sheet: ops[0].sheet,
                    undo: () => [...ops].reverse().forEach(o => o.undo()),
                    redo: () => ops.forEach(o => o.redo())
                });
            }
        }
    }

    private record(op: Operation): void {
        if (this.collecting) {
            this.collecting.push(op);
            this.touch(op.sheet);
            return;
        }
        this.undoStack.push(op);
        if (this.undoStack.length > MAX_UNDO) {
            this.undoStack.shift();
        }
        this.redoStack = [];
        this.touch(op.sheet);
    }

    private touch(sheet: number): void {
        this.dirtySheets.add(sheet);
        this.sheets[sheet]?.invalidateKinds();
        this.version++;
    }

    undo(): number | undefined {
        const op = this.undoStack.pop();
        if (!op) {
            return undefined;
        }
        op.undo();
        this.redoStack.push(op);
        this.touch(op.sheet);
        return op.sheet;
    }

    redo(): number | undefined {
        const op = this.redoStack.pop();
        if (!op) {
            return undefined;
        }
        op.redo();
        this.undoStack.push(op);
        this.touch(op.sheet);
        return op.sheet;
    }

    private captureStructure(sheet: number, withFormulas: boolean): StructureState {
        const s = this.sheets[sheet];
        return {
            sheet,
            rowOrder: s.rowOrder,
            colOrder: s.colOrder,
            nextRow: s.nextRow,
            nextCol: s.nextCol,
            merges: s.merges.map(m => ({ ...m })),
            freezeRows: s.freezeRows,
            freezeCols: s.freezeCols,
            structureChanged: s.structureChanged,
            formulas: withFormulas ? this.sheets.map(x => new Map(x.formulas)) : []
        };
    }

    private restoreStructure(state: StructureState): void {
        const s = this.sheets[state.sheet];
        s.rowOrder = state.rowOrder;
        s.colOrder = state.colOrder;
        s.nextRow = Math.max(s.nextRow, state.nextRow);
        s.nextCol = Math.max(s.nextCol, state.nextCol);
        s.merges = state.merges.map(m => ({ ...m }));
        s.freezeRows = state.freezeRows;
        s.freezeCols = state.freezeCols;
        s.structureChanged = state.structureChanged;
        if (state.formulas.length) {
            state.formulas.forEach((f, i) => {
                if (this.sheets[i]) {
                    this.sheets[i].formulas = new Map(f);
                }
            });
        }
        s.invalidateOrder();
    }

    /** Runs a structural change and records it as one undo step. */
    private structural(sheet: number, withFormulas: boolean, change: () => void): void {
        const before = this.captureStructure(sheet, withFormulas);
        change();
        this.sheets[sheet].invalidateOrder();
        const after = this.captureStructure(sheet, withFormulas);
        this.record({ sheet, undo: () => this.restoreStructure(before), redo: () => this.restoreStructure(after) });
    }

    /* ---------- cell values ---------- */

    /** Sets values and formulas at physical cells, as one undo step. */
    setCells(sheetIndex: number, changes: CellChange[]): void {
        const sheet = this.sheets[sheetIndex];
        const before: Array<{ key: number; value?: CellValue; formula?: string }> = [];
        const after: Array<{ key: number; value?: CellValue; formula?: string }> = [];
        changes.forEach(ch => {
            const key = ch.r * KEY + ch.c;
            const oldValue = sheet.values.get(key);
            const oldFormula = sheet.formulas.get(key);
            let newValue: CellValue | undefined;
            let newFormula: string | undefined;
            if (ch.formula) {
                newFormula = ch.formula;
                newValue = { k: K_EMPTY };
            } else {
                const v = ch.value ?? EMPTY_CELL;
                newValue = oldFormula === undefined && sheet.equalsBase(ch.r, ch.c, v) ? undefined : v;
            }
            if (
                oldFormula === newFormula &&
                (oldValue === newValue ||
                    (oldValue &&
                        newValue &&
                        oldValue.k === newValue.k &&
                        oldValue.n === newValue.n &&
                        oldValue.s === newValue.s))
            ) {
                return;
            }
            before.push({ key, value: oldValue, formula: oldFormula });
            after.push({ key, value: newValue, formula: newFormula });
        });
        if (!after.length) {
            return;
        }
        const apply = (list: typeof before): void => {
            list.forEach(({ key, value, formula }) => {
                if (value) {
                    sheet.values.set(key, value);
                } else {
                    sheet.values.delete(key);
                }
                if (formula !== undefined) {
                    sheet.formulas.set(key, formula);
                } else {
                    sheet.formulas.delete(key);
                }
            });
        };
        apply(after);
        this.record({ sheet: sheetIndex, undo: () => apply([...before].reverse()), redo: () => apply(after) });
    }

    /** Sets cell formats (physical cells) with a function of the current format, as one undo step. */
    setFormats(
        sheetIndex: number,
        cells: Array<{ r: number; c: number }>,
        change: (f: CellFormat, r: number, c: number) => CellFormat
    ): void {
        const sheet = this.sheets[sheetIndex];
        const before: Array<[number, number | undefined]> = [];
        const after: Array<[number, number]> = [];
        const cache = new Map<number, number>();
        cells.forEach(({ r, c }) => {
            const key = r * KEY + c;
            const current = sheet.styleId(r, c);
            let next = cache.get(current);
            const perCell = change.length > 1;
            if (next === undefined || perCell) {
                next = this.formatId(change({ ...this.format(current) }, r, c));
                if (!perCell) {
                    cache.set(current, next);
                }
            }
            if (next === current) {
                return;
            }
            before.push([key, sheet.styles.get(key)]);
            after.push([key, next]);
        });
        if (!after.length) {
            return;
        }
        const apply = (list: Array<[number, number | undefined]>): void =>
            list.forEach(([key, id]) => (id === undefined ? sheet.styles.delete(key) : sheet.styles.set(key, id)));
        apply(after);
        this.record({ sheet: sheetIndex, undo: () => apply(before), redo: () => apply(after) });
    }

    /* ---------- rows and columns ---------- */

    private remapAll(sheetIndex: number, axis: "row" | "col", m: AxisMap): void {
        const target = this.sheets[sheetIndex].name;
        const lower = target.toLowerCase();
        this.sheets.forEach(host => {
            if (!host.formulas.size) {
                return;
            }
            const same = host.index === sheetIndex;
            const next = new Map<number, string>();
            host.formulas.forEach((text, key) => {
                if (!same && !text.toLowerCase().includes(lower)) {
                    next.set(key, text);
                    return;
                }
                next.set(key, remapFormula(text, host.name, target, axis, m));
            });
            host.formulas = next;
        });
    }

    private remapMerges(sheet: SheetModel, axis: "row" | "col", m: AxisMap): void {
        const out: CellRange[] = [];
        sheet.merges.forEach(range => {
            const lo = axis === "row" ? range.r0 : range.c0;
            const hi = axis === "row" ? range.r1 : range.c1;
            const a = m.after(lo);
            const b = m.before(hi);
            if (a < 0 || b < 0 || a > b) {
                return;
            }
            out.push(axis === "row" ? { ...range, r0: a, r1: b } : { ...range, c0: a, c1: b });
        });
        sheet.merges = out.filter(r => r.r1 > r.r0 || r.c1 > r.c0);
    }

    /** Inserts empty rows at a position. Returns the new physical rows. */
    insertRows(sheetIndex: number, position: number, count = 1): number[] {
        const sheet = this.sheets[sheetIndex];
        const created: number[] = [];
        this.structural(sheetIndex, true, () => {
            for (let i = 0; i < count; i++) {
                created.push(sheet.nextRow++);
            }
            const pos = Math.max(0, Math.min(position, sheet.rowOrder.length));
            const next = new Int32Array(sheet.rowOrder.length + count);
            next.set(sheet.rowOrder.subarray(0, pos), 0);
            next.set(created, pos);
            next.set(sheet.rowOrder.subarray(pos), pos + count);
            sheet.rowOrder = next;
            if (pos < sheet.rowOrder.length - count) {
                const m = insertMap(pos, count);
                this.remapAll(sheetIndex, "row", m);
                this.remapMerges(sheet, "row", m);
                sheet.structureChanged = true;
            }
        });
        return created;
    }

    /** Deletes rows at positions. */
    deleteRowsAt(sheetIndex: number, positions: number[]): number {
        const sheet = this.sheets[sheetIndex];
        const sorted = Array.from(new Set(positions))
            .filter(p => p >= 0 && p < sheet.rowOrder.length)
            .sort((a, b) => a - b);
        if (!sorted.length || sorted.length >= sheet.rowOrder.length) {
            return 0;
        }
        this.structural(sheetIndex, true, () => {
            const remove = new Set(sorted);
            sheet.rowOrder = sheet.rowOrder.filter((_, i) => !remove.has(i));
            const m = deleteMap(sorted);
            this.remapAll(sheetIndex, "row", m);
            this.remapMerges(sheet, "row", m);
            sheet.structureChanged = true;
        });
        return sorted.length;
    }

    /** Deletes rows by physical index. */
    deleteRows(sheetIndex: number, physRows: Iterable<number>): number {
        const sheet = this.sheets[sheetIndex];
        return this.deleteRowsAt(
            sheetIndex,
            Array.from(physRows, r => sheet.rowPos(r)).filter(p => p >= 0)
        );
    }

    insertColumns(sheetIndex: number, position: number, count = 1): number[] {
        const sheet = this.sheets[sheetIndex];
        const created: number[] = [];
        this.structural(sheetIndex, true, () => {
            for (let i = 0; i < count; i++) {
                created.push(sheet.nextCol++);
            }
            const pos = Math.max(0, Math.min(position, sheet.colOrder.length));
            const next = new Int32Array(sheet.colOrder.length + count);
            next.set(sheet.colOrder.subarray(0, pos), 0);
            next.set(created, pos);
            next.set(sheet.colOrder.subarray(pos), pos + count);
            sheet.colOrder = next;
            if (pos < sheet.colOrder.length - count) {
                const m = insertMap(pos, count);
                this.remapAll(sheetIndex, "col", m);
                this.remapMerges(sheet, "col", m);
                sheet.structureChanged = true;
            }
        });
        return created;
    }

    /** Backwards compatible single column insert; returns the physical column. */
    insertColumn(sheetIndex: number, position: number): number {
        return this.insertColumns(sheetIndex, position, 1)[0];
    }

    deleteColumnsAt(sheetIndex: number, positions: number[]): number {
        const sheet = this.sheets[sheetIndex];
        const sorted = Array.from(new Set(positions))
            .filter(p => p >= 0 && p < sheet.colOrder.length)
            .sort((a, b) => a - b);
        if (!sorted.length || sorted.length >= sheet.colOrder.length) {
            return 0;
        }
        this.structural(sheetIndex, true, () => {
            const remove = new Set(sorted);
            sheet.colOrder = sheet.colOrder.filter((_, i) => !remove.has(i));
            const m = deleteMap(sorted);
            this.remapAll(sheetIndex, "col", m);
            this.remapMerges(sheet, "col", m);
            sheet.structureChanged = true;
        });
        return sorted.length;
    }

    deleteColumns(sheetIndex: number, physCols: Iterable<number>): number {
        const sheet = this.sheets[sheetIndex];
        return this.deleteColumnsAt(
            sheetIndex,
            Array.from(physCols, c => sheet.colPos(c)).filter(p => p >= 0)
        );
    }

    /** Applies a new row order; formulas in moved rows keep their relative offsets (like Excel sort). */
    private reorderRows(sheet: SheetModel, next: Int32Array): void {
        const oldPos = new Map<number, number>();
        sheet.rowOrder.forEach((p, i) => oldPos.set(p, i));
        sheet.rowOrder = next;
        if (sheet.formulas.size) {
            const newPos = new Map<number, number>();
            next.forEach((p, i) => newPos.set(p, i));
            const updated = new Map<number, string>();
            sheet.formulas.forEach((text, key) => {
                const r = Math.floor(key / KEY);
                const d = (newPos.get(r) ?? 0) - (oldPos.get(r) ?? 0);
                updated.set(key, d ? translateFormula(text, d, 0) : text);
            });
            sheet.formulas = updated;
        }
        sheet.structureChanged = true;
    }

    private reorderCols(sheet: SheetModel, next: Int32Array): void {
        const oldPos = new Map<number, number>();
        sheet.colOrder.forEach((p, i) => oldPos.set(p, i));
        sheet.colOrder = next;
        if (sheet.formulas.size) {
            const newPos = new Map<number, number>();
            next.forEach((p, i) => newPos.set(p, i));
            const updated = new Map<number, string>();
            sheet.formulas.forEach((text, key) => {
                const c = key % KEY;
                const d = (newPos.get(c) ?? 0) - (oldPos.get(c) ?? 0);
                updated.set(key, d ? translateFormula(text, 0, d) : text);
            });
            sheet.formulas = updated;
        }
        sheet.structureChanged = true;
    }

    moveRow(sheetIndex: number, from: number, to: number): void {
        const sheet = this.sheets[sheetIndex];
        this.structural(sheetIndex, true, () => {
            const order = Array.from(sheet.rowOrder);
            const [item] = order.splice(from, 1);
            order.splice(to, 0, item);
            this.reorderRows(sheet, Int32Array.from(order));
        });
    }

    moveColumn(sheetIndex: number, from: number, to: number): void {
        const sheet = this.sheets[sheetIndex];
        this.structural(sheetIndex, true, () => {
            const order = Array.from(sheet.colOrder);
            const [item] = order.splice(from, 1);
            order.splice(to, 0, item);
            this.reorderCols(sheet, Int32Array.from(order));
        });
    }

    /**
     * Sorts the rows from position `start` (to `end`, inclusive) by one or more physical columns.
     * Returns an error message when merged cells are in the way.
     */
    sortRows(
        sheetIndex: number,
        list: Array<{ col: number; desc: boolean }>,
        start: number,
        endArg?: number
    ): string | undefined {
        const sheet = this.sheets[sheetIndex];
        const end = Math.min(endArg ?? sheet.rowOrder.length - 1, sheet.rowOrder.length - 1);
        if (sheet.merges.some(m => m.r1 >= start && m.r0 <= end && m.r1 > m.r0)) {
            return "Sorting needs all merged cells in the data to be the same size. Unmerge them first.";
        }
        const collator = new Intl.Collator(undefined, { numeric: true, sensitivity: "base" });
        const body = Array.from(sheet.rowOrder.subarray(start, end + 1));
        type Key = [number, number, string];
        const keyOf = (r: number, physCol: number): Key => {
            const v = this.valueAt(sheetIndex, r, physCol, sheet.rowPos(r), sheet.colPos(physCol));
            if (v === null || v === "") {
                return [3, 0, ""];
            }
            if (typeof v === "string") {
                return [1, 0, v];
            }
            if (typeof v === "boolean") {
                return [2, v ? 1 : 0, ""];
            }
            if (isError(v)) {
                return [2.5, 0, v.code];
            }
            return [0, v, ""];
        };
        const table = new Map<number, Key[]>();
        body.forEach(r =>
            table.set(
                r,
                list.map(k => keyOf(r, k.col))
            )
        );
        body.sort((a, b) => {
            const ka = table.get(a)!;
            const kb = table.get(b)!;
            for (let i = 0; i < list.length; i++) {
                const x = ka[i];
                const y = kb[i];
                const dir = list[i].desc ? -1 : 1;
                let cmp: number;
                if (x[0] !== y[0]) {
                    cmp = x[0] === 3 ? 1 : y[0] === 3 ? -1 : (x[0] - y[0]) * dir;
                } else if (x[0] === 3) {
                    cmp = 0;
                } else if (x[0] === 1) {
                    cmp = collator.compare(x[2], y[2]) * dir;
                } else {
                    cmp = (x[1] - y[1]) * dir;
                }
                if (cmp !== 0) {
                    return cmp;
                }
            }
            return 0;
        });
        const next = sheet.rowOrder.slice();
        next.set(body, start);
        this.structural(sheetIndex, true, () => this.reorderRows(sheet, next));
        return undefined;
    }

    /** Sets row heights (points) for physical rows; undefined resets to the default. */
    setRowHeights(
        sheetIndex: number,
        physRows: number[],
        height: number | undefined | ((r: number) => number | undefined)
    ): void {
        this.setSizes(sheetIndex, this.sheets[sheetIndex].rowHeights, physRows, height);
    }

    setColWidths(
        sheetIndex: number,
        physCols: number[],
        width: number | undefined | ((c: number) => number | undefined)
    ): void {
        this.setSizes(sheetIndex, this.sheets[sheetIndex].colWidths, physCols, width);
    }

    private setSizes(
        sheetIndex: number,
        map: Map<number, number>,
        keys: number[],
        size: number | undefined | ((k: number) => number | undefined)
    ): void {
        const before = keys.map(k => [k, map.get(k)] as [number, number | undefined]);
        const after = keys.map(k => [k, typeof size === "function" ? size(k) : size] as [number, number | undefined]);
        const apply = (list: Array<[number, number | undefined]>): void =>
            list.forEach(([k, v]) => (v === undefined ? map.delete(k) : map.set(k, v)));
        apply(after);
        this.record({ sheet: sheetIndex, undo: () => apply(before), redo: () => apply(after) });
    }

    setRowsHidden(sheetIndex: number, physRows: number[], hidden: boolean): void {
        this.setFlags(sheetIndex, this.sheets[sheetIndex].hiddenRows, physRows, hidden);
    }

    setColsHidden(sheetIndex: number, physCols: number[], hidden: boolean): void {
        this.setFlags(sheetIndex, this.sheets[sheetIndex].hiddenCols, physCols, hidden);
    }

    private setFlags(sheetIndex: number, set: Set<number>, keys: number[], on: boolean): void {
        const changed = keys.filter(k => set.has(k) !== on);
        if (!changed.length) {
            return;
        }
        const apply = (value: boolean): void => changed.forEach(k => (value ? set.add(k) : set.delete(k)));
        apply(on);
        this.record({ sheet: sheetIndex, undo: () => apply(!on), redo: () => apply(on) });
    }

    /** Merges a positional range; keeps the top-left value and clears the others. */
    merge(sheetIndex: number, range: CellRange, center: boolean): void {
        const sheet = this.sheets[sheetIndex];
        if (range.r1 === range.r0 && range.c1 === range.c0) {
            return;
        }
        const overlapping = sheet.merges.filter(
            m => !(m.r1 < range.r0 || m.r0 > range.r1 || m.c1 < range.c0 || m.c0 > range.c1)
        );
        const keep = sheet.merges.filter(m => !overlapping.includes(m));
        const clear: CellChange[] = [];
        for (let r = range.r0; r <= range.r1; r++) {
            for (let c = range.c0; c <= range.c1; c++) {
                if (r === range.r0 && c === range.c0) {
                    continue;
                }
                const pr = sheet.rowOrder[r];
                const pc = sheet.colOrder[c];
                if (
                    pr !== undefined &&
                    pc !== undefined &&
                    (sheet.rawKind(pr, pc) !== K_EMPTY || sheet.formula(pr, pc))
                ) {
                    clear.push({ r: pr, c: pc, value: EMPTY_CELL, formula: null });
                }
            }
        }
        if (clear.length) {
            this.setCells(sheetIndex, clear);
        }
        const before = sheet.merges;
        const after = [...keep, { ...range }];
        sheet.merges = after;
        this.record({ sheet: sheetIndex, undo: () => (sheet.merges = before), redo: () => (sheet.merges = after) });
        if (center) {
            const pr = sheet.rowOrder[range.r0];
            const pc = sheet.colOrder[range.c0];
            this.setFormats(sheetIndex, [{ r: pr, c: pc }], f => ({
                ...f,
                hAlign: "center",
                vAlign: f.vAlign ?? "center"
            }));
        }
    }

    unmerge(sheetIndex: number, range: CellRange): void {
        const sheet = this.sheets[sheetIndex];
        const before = sheet.merges;
        const after = before.filter(m => m.r1 < range.r0 || m.r0 > range.r1 || m.c1 < range.c0 || m.c0 > range.c1);
        if (after.length === before.length) {
            return;
        }
        sheet.merges = after;
        this.record({ sheet: sheetIndex, undo: () => (sheet.merges = before), redo: () => (sheet.merges = after) });
    }

    setFreeze(sheetIndex: number, rows: number, cols: number): void {
        const sheet = this.sheets[sheetIndex];
        const before = [sheet.freezeRows, sheet.freezeCols];
        const apply = (r: number, c: number): void => {
            sheet.freezeRows = r;
            sheet.freezeCols = c;
        };
        apply(rows, cols);
        this.record({ sheet: sheetIndex, undo: () => apply(before[0], before[1]), redo: () => apply(rows, cols) });
    }

    renameSheet(sheetIndex: number, name: string): string | undefined {
        const trimmed = name
            .replace(/[\\/?*[\]:]/g, " ")
            .trim()
            .slice(0, 31);
        if (!trimmed) {
            return "A sheet name cannot be empty.";
        }
        if (this.sheets.some(s => s.index !== sheetIndex && s.name.toLowerCase() === trimmed.toLowerCase())) {
            return "Another sheet has this name.";
        }
        const sheet = this.sheets[sheetIndex];
        const from = sheet.name;
        const before = this.sheets.map(s => new Map(s.formulas));
        const apply = (n: string, formulas?: Array<Map<number, string>>): void => {
            sheet.name = n;
            if (formulas) {
                formulas.forEach((f, i) => (this.sheets[i].formulas = new Map(f)));
            }
        };
        sheet.name = trimmed;
        this.sheets.forEach(s => {
            const next = new Map<number, string>();
            s.formulas.forEach((t, k) => next.set(k, renameSheetInFormula(t, from, trimmed)));
            s.formulas = next;
        });
        const after = this.sheets.map(s => new Map(s.formulas));
        this.renamed = true;
        this.record({ sheet: sheetIndex, undo: () => apply(from, before), redo: () => apply(trimmed, after) });
        return undefined;
    }

    private visibleSheetCount(): number {
        return this.sheets.filter(s => !s.hidden && !s.deleted).length;
    }

    deleteSheet(index: number): string | undefined {
        const sheet = this.sheets[index];
        if (!sheet.hidden && this.visibleSheetCount() <= 1) {
            return "A workbook must contain at least one visible sheet.";
        }
        sheet.deleted = true;
        this.renamed = true;
        this.record({ sheet: index, undo: () => (sheet.deleted = false), redo: () => (sheet.deleted = true) });
        return undefined;
    }

    setSheetHidden(index: number, hidden: boolean): string | undefined {
        const sheet = this.sheets[index];
        if (hidden && !sheet.hidden && this.visibleSheetCount() <= 1) {
            return "A workbook must contain at least one visible sheet.";
        }
        if (sheet.hidden === hidden) {
            return undefined;
        }
        sheet.hidden = hidden;
        this.renamed = true;
        this.record({ sheet: index, undo: () => (sheet.hidden = !hidden), redo: () => (sheet.hidden = hidden) });
        return undefined;
    }

    /** Adds a sheet with the given cells (e.g. a pivot table). Returns its index. */
    addSheet(
        name: string,
        rows: Array<Array<{ value: CellValue; format?: CellFormat } | undefined>>,
        colWidths?: number[]
    ): number {
        const used = new Set(this.sheets.map(s => s.name.toLowerCase()));
        let finalName = name.slice(0, 31);
        let n = 2;
        while (used.has(finalName.toLowerCase())) {
            finalName = `${name.slice(0, 27)} (${n++})`;
        }
        const rowCount = Math.max(rows.length, 1);
        const colCount = Math.max(1, ...rows.map(r => r.length));
        const parsed: ParsedSheet = {
            name: finalName,
            path: "",
            hidden: false,
            rowCount: 0,
            colCount: 0,
            columns: [],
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
        };
        const index = this.sheets.length;
        const sheet = new SheetModel(this.workbook, index, parsed);
        sheet.rowOrder = identity(rowCount);
        sheet.colOrder = identity(colCount);
        sheet.nextRow = rowCount;
        sheet.nextCol = colCount;
        rows.forEach((row, r) =>
            row.forEach((cell, c) => {
                if (!cell) {
                    return;
                }
                if (cell.value.k !== K_EMPTY) {
                    sheet.values.set(r * KEY + c, cell.value);
                }
                if (cell.format) {
                    sheet.styles.set(r * KEY + c, this.formatId(cell.format));
                }
            })
        );
        colWidths?.forEach((w, c) => sheet.colWidths.set(c, w));
        this.sheets.push(sheet);
        this.record({
            sheet: index,
            undo: () => {
                sheet.deleted = true;
            },
            redo: () => {
                sheet.deleted = false;
            }
        });
        return index;
    }

    /* ---------- calculation ---------- */

    private isSupported(text: string): boolean {
        let ok = this.supported.get(text);
        if (ok === undefined) {
            ok = isSupportedFormula(text);
            if (this.supported.size > 300000) {
                this.supported.clear();
            }
            this.supported.set(text, ok);
        }
        return ok;
    }

    private scalarOf(v: CellValue): Scalar {
        switch (v.k) {
            case K_NUM:
            case K_DATE:
                return v.n ?? 0;
            case K_BOOL:
                return v.n === 1;
            case K_STR:
                return v.s ?? "";
            case K_ERR:
                return new XlError(v.s ?? "#N/A");
            default:
                return null;
        }
    }

    private context(sheetIndex: number, row: number, col: number): EvalContext {
        return {
            sheetIndex: name => {
                if (name === undefined) {
                    return sheetIndex;
                }
                const lower = name.toLowerCase();
                return this.sheets.findIndex(s => s.name.toLowerCase() === lower);
            },
            cell: (s, r, c) => {
                const sheet = this.sheets[s];
                const pr = sheet?.rowOrder[r];
                const pc = sheet?.colOrder[c];
                if (pr === undefined || pc === undefined) {
                    return null;
                }
                return this.valueAt(s, pr, pc, r, c);
            },
            rowCount: s => this.sheets[s]?.rowOrder.length ?? 0,
            colCount: s => this.sheets[s]?.colOrder.length ?? 0,
            date1904: this.workbook.date1904,
            row,
            col
        };
    }

    /** Value of a physical cell for calculations (formulas evaluated). */
    valueAt(sheetIndex: number, r: number, c: number, rowPos?: number, colPos?: number): Scalar {
        const sheet = this.sheets[sheetIndex];
        const text = sheet.formula(r, c);
        if (text === undefined || !this.isSupported(text)) {
            return this.scalarOf(sheet.rawCell(r, c));
        }
        if (this.memoVersion !== this.version) {
            this.memo.clear();
            this.memoVersion = this.version;
            this.circular = false;
        }
        const id = sheetIndex * 1e11 + r * KEY + c;
        const cached = this.memo.get(id);
        if (cached !== undefined) {
            return cached;
        }
        if (this.inProgress.has(id)) {
            this.circular = true;
            return 0;
        }
        this.depth++;
        if (this.depth > 250) {
            this.depth--;
            throw new DepthError();
        }
        this.inProgress.add(id);
        try {
            const rp = rowPos ?? sheet.rowPos(r);
            const cp = colPos ?? sheet.colPos(c);
            const v = evaluateFormula(text, this.context(sheetIndex, rp, cp));
            this.memo.set(id, v);
            return v;
        } finally {
            this.inProgress.delete(id);
            this.depth--;
        }
    }

    /** Evaluates every formula of a sheet in row order, so long chains do not recurse deeply. */
    private warmUp(sheetIndex: number): void {
        const sheet = this.sheets[sheetIndex];
        const keys = Array.from(sheet.formulas.keys()).sort(
            (a, b) => sheet.rowPos(Math.floor(a / KEY)) - sheet.rowPos(Math.floor(b / KEY)) || (a % KEY) - (b % KEY)
        );
        for (const key of keys) {
            this.safeValue(sheetIndex, Math.floor(key / KEY), key % KEY, 1);
        }
    }

    private safeValue(sheetIndex: number, r: number, c: number, attempt = 0): Scalar {
        try {
            return this.valueAt(sheetIndex, r, c);
        } catch (e) {
            this.depth = 0;
            this.inProgress.clear();
            const tooDeep = e instanceof DepthError || e instanceof RangeError;
            if (tooDeep && attempt === 0) {
                this.warmUp(sheetIndex);
                return this.safeValue(sheetIndex, r, c, 2);
            }
            if (tooDeep) {
                return new XlError("#NUM!");
            }
            throw e;
        }
    }

    /** Displayed value of a physical cell: formulas calculated, otherwise the stored value. */
    computed(sheetIndex: number, r: number, c: number): CellValue {
        const sheet = this.sheets[sheetIndex];
        const text = sheet.formula(r, c);
        if (text === undefined || !this.isSupported(text)) {
            const raw = sheet.rawCell(r, c);
            // a formula with an unknown function and no value cached by Excel
            return text !== undefined && raw.k === K_EMPTY ? { k: K_ERR, s: "#NAME?" } : raw;
        }
        const v = this.safeValue(sheetIndex, r, c);
        if (v === null) {
            return { k: K_NUM, n: 0 };
        }
        if (typeof v === "number") {
            return { k: this.isDateStyle(sheet.styleId(r, c)) ? K_DATE : K_NUM, n: v };
        }
        if (typeof v === "boolean") {
            return { k: K_BOOL, n: v ? 1 : 0 };
        }
        if (typeof v === "string") {
            return { k: K_STR, s: v };
        }
        return { k: K_ERR, s: (v as XlError).code };
    }

    /** Text and color as shown in the cell, using its number format. */
    display(sheetIndex: number, r: number, c: number): DisplayCell {
        const sheet = this.sheets[sheetIndex];
        const v = this.computed(sheetIndex, r, c);
        const f = this.format(sheet.styleId(r, c));
        switch (v.k) {
            case K_NUM: {
                const out = formatNumberWith(v.n ?? 0, f.numFmt, this.workbook.date1904);
                return { text: out.text, color: out.color, kind: K_NUM, numeric: true, error: false };
            }
            case K_DATE: {
                const code = isDateFormat(f.numFmtId, f.numFmt) ? f.numFmt : undefined;
                const text = code
                    ? formatNumberWith(v.n ?? 0, code, this.workbook.date1904).text
                    : formatSerial(v.n ?? 0, this.workbook.date1904);
                return { text, kind: K_DATE, numeric: true, error: false };
            }
            case K_BOOL:
                return { text: v.n ? "TRUE" : "FALSE", kind: K_BOOL, numeric: false, error: false };
            case K_STR:
                return { text: formatTextWith(v.s ?? "", f.numFmt), kind: K_STR, numeric: false, error: false };
            case K_ERR:
                return { text: v.s ?? "#N/A", kind: K_ERR, numeric: false, error: true };
            default:
                return { text: "", kind: K_EMPTY, numeric: false, error: false };
        }
    }

    /** Text used for editing a cell: "=formula" or the value in an editable form. */
    editText(sheetIndex: number, r: number, c: number): string {
        const sheet = this.sheets[sheetIndex];
        const f = sheet.formula(r, c);
        if (f !== undefined) {
            return "=" + f;
        }
        const v = sheet.rawCell(r, c);
        switch (v.k) {
            case K_NUM:
                return generalNumber(v.n ?? 0);
            case K_DATE:
                return formatSerial(v.n ?? 0, this.workbook.date1904);
            case K_BOOL:
                return v.n ? "TRUE" : "FALSE";
            case K_STR:
                return /^[=']/.test(v.s ?? "") || (/^[-+]?[\d.,]+%?$/.test(v.s ?? "") && v.s !== "")
                    ? "'" + (v.s ?? "")
                    : v.s ?? "";
            case K_ERR:
                return v.s ?? "";
            default:
                return "";
        }
    }

    /* ---------- saving ---------- */

    snapshot(sheetIndex: number): SheetSnapshot {
        const sheet = this.sheets[sheetIndex];
        const edits: SheetSnapshot["edits"] = [];
        sheet.values.forEach((v, key) => {
            if (!sheet.formulas.has(key)) {
                edits.push([Math.floor(key / KEY), key % KEY, v.k, v.n ?? 0, v.s ?? null]);
            }
        });
        const formulas: SheetSnapshot["formulas"] = [];
        sheet.formulas.forEach((text, key) => {
            const r = Math.floor(key / KEY);
            const c = key % KEY;
            if (sheet.rowPos(r) < 0 || sheet.colPos(c) < 0) {
                return;
            }
            formulas.push([r, c, text]);
            if (this.isSupported(text)) {
                const v = this.computed(sheetIndex, r, c);
                edits.push([r, c, v.k, v.n ?? 0, v.s ?? null]);
            } else {
                const v = sheet.rawCell(r, c);
                edits.push([r, c, v.k, v.n ?? 0, v.s ?? null]);
            }
        });
        const styles: SheetSnapshot["styles"] = [];
        sheet.styles.forEach((id, key) => styles.push([Math.floor(key / KEY), key % KEY, id]));
        const rowHeights: Array<[number, number]> = [];
        const hiddenRows: number[] = [];
        sheet.rowOrder.forEach((phys, pos) => {
            const h = sheet.rowHeights.get(phys);
            if (h !== undefined) {
                rowHeights.push([pos, h]);
            }
            if (sheet.hiddenRows.has(phys)) {
                hiddenRows.push(pos);
            }
        });
        const colWidths: Array<[number, number]> = [];
        const hiddenCols: number[] = [];
        sheet.colOrder.forEach((phys, pos) => {
            const w = sheet.colWidths.get(phys);
            if (w !== undefined) {
                colWidths.push([pos, w]);
            }
            if (sheet.hiddenCols.has(phys)) {
                hiddenCols.push(pos);
            }
        });
        return {
            sheetIndex,
            name: sheet.name,
            order: sheet.rowOrder.slice(),
            colOrder: sheet.colOrder.slice(),
            edits,
            styles,
            formulas,
            rowHeights,
            colWidths,
            hiddenRows,
            hiddenCols,
            merges: sheet.merges.map(m => ({ ...m })),
            freezeRows: sheet.freezeRows,
            freezeCols: sheet.freezeCols,
            structureChanged: sheet.structureChanged
        };
    }

    saveRequest(all = false, onlySheet?: number): SaveRequest {
        const base = this.workbook.sheets.length;
        const live = this.sheets.filter(s => !s.deleted);
        const indexes =
            onlySheet !== undefined
                ? [onlySheet]
                : live.filter(s => all || this.dirtySheets.has(s.index) || s.index >= base).map(s => s.index);
        return {
            snapshots: indexes.map(i => this.snapshot(i)),
            newFormats: this.formats.slice(this.baseFormatCount),
            sheetOrder: live.map(s => ({ index: s.index, name: s.name, hidden: s.hidden })),
            deletedSheets: this.sheets.filter(s => s.deleted && s.index < base).map(s => s.index)
        };
    }

    /** Backwards compatible: snapshots of dirty sheets. */
    snapshots(all = false): SheetSnapshot[] {
        return this.saveRequest(all).snapshots;
    }
}

/* ------------------------------------------------------------------ */
/* Helpers used by the UI                                              */
/* ------------------------------------------------------------------ */

/** Rows of a sheet (physical) whose shown text contains `query` (case-insensitive). */
export function filterRows(sheet: SheetModel, rows: Int32Array, query: string, model?: WorkbookModel): Int32Array {
    const needle = query.trim().toLowerCase();
    if (!needle) {
        return rows;
    }
    const cols = sheet.colOrder;
    const out: number[] = [];
    for (const r of rows) {
        for (const c of cols) {
            if (sheet.rawKind(r, c) === K_EMPTY && !sheet.formula(r, c)) {
                continue;
            }
            const text = model ? model.display(sheet.index, r, c).text : cellText(sheet, r, c);
            if (text.toLowerCase().includes(needle)) {
                out.push(r);
                break;
            }
        }
    }
    return Int32Array.from(out);
}

/** Plain text of a stored value (no formats). */
export function cellText(sheet: SheetModel, r: number, c: number): string {
    const v = sheet.rawCell(r, c);
    switch (v.k) {
        case K_NUM:
            return generalNumber(v.n ?? 0);
        case K_DATE:
            return formatSerial(v.n ?? 0, sheet.workbook.date1904);
        case K_BOOL:
            return v.n ? "TRUE" : "FALSE";
        case K_STR:
        case K_ERR:
            return v.s ?? "";
        default:
            return "";
    }
}

/** Value used in payloads sent to the app. */
export function cellJson(
    model: WorkbookModel,
    sheet: SheetModel,
    r: number,
    c: number
): string | number | boolean | null {
    const cell = model.computed(sheet.index, r, c);
    switch (cell.k) {
        case K_NUM:
            return cell.n ?? 0;
        case K_BOOL:
            return !!cell.n;
        case K_DATE:
            return formatSerial(cell.n ?? 0, sheet.workbook.date1904).replace(" ", "T");
        case K_STR:
        case K_ERR:
            return cell.s ?? "";
        default:
            return null;
    }
}
