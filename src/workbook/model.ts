import { formatSerial, parseIsoToSerial } from "../xlsx/dates";
import {
    CellKind,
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
    SheetSnapshot
} from "../xlsx/types";
import { colName } from "../xlsx/xml";

/**
 * Editable view over a parsed workbook. Base cells stay in the typed arrays received from the
 * worker; changes live in a sparse overlay. Rows and columns are addressed by "physical" index
 * (position in the original file, or allocated for new rows/columns) and ordered by
 * `rowOrder` / `colOrder`, so inserting, deleting, moving and sorting never copy cell data.
 */

interface CellChange {
    sheet: number;
    r: number;
    c: number;
    before: CellValue | undefined;
    after: CellValue | undefined;
}

interface OrderChange {
    sheet: number;
    rowsBefore?: Int32Array;
    rowsAfter?: Int32Array;
    colsBefore?: Int32Array;
    colsAfter?: Int32Array;
}

interface Operation {
    cells: CellChange[];
    order?: OrderChange;
}

const MAX_UNDO = 100;

function identity(n: number): Int32Array {
    const a = new Int32Array(n);
    for (let i = 0; i < n; i++) {
        a[i] = i;
    }
    return a;
}

export function formatNumber(n: number): string {
    if (Number.isInteger(n)) {
        return String(n);
    }
    return String(Number(n.toPrecision(15)));
}

const NUMBER_INPUT = /^[-+]?(\d+|\d{1,3}(,\d{3})+)(\.\d+)?([eE][-+]?\d+)?$/;
const COMMA_DECIMAL = /^[-+]?\d+,\d+$/;

export type ColumnKind = "text" | "number" | "date" | "boolean";

/** Interprets typed or pasted text the way a spreadsheet would. */
export function parseInput(text: string, columnKind: ColumnKind, date1904: boolean): CellValue {
    const t = text.trim();
    if (t === "") {
        return EMPTY_CELL;
    }
    if (/^(true|false)$/i.test(t)) {
        return { k: K_BOOL, n: t.toLowerCase() === "true" ? 1 : 0 };
    }
    if (columnKind === "boolean" && /^(yes|no|y|n|1|0|x)$/i.test(t)) {
        return { k: K_BOOL, n: /^(yes|y|1|x)$/i.test(t) ? 1 : 0 };
    }
    const leadingZeroCode = /^0\d/.test(t) && !t.includes(".");
    if (!leadingZeroCode) {
        if (NUMBER_INPUT.test(t)) {
            return { k: K_NUM, n: Number(t.replace(/,/g, "")) };
        }
        if (columnKind === "number" && COMMA_DECIMAL.test(t)) {
            return { k: K_NUM, n: Number(t.replace(",", ".")) };
        }
        if (/^[-+]?\d+(\.\d+)?%$/.test(t)) {
            return { k: K_NUM, n: Number(t.slice(0, -1)) / 100 };
        }
    }
    const iso = parseIsoToSerial(t, date1904);
    if (iso !== undefined) {
        return { k: K_DATE, n: iso };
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
                return { k: K_DATE, n: serial };
            }
        }
    }
    return { k: K_STR, s: text };
}

export class SheetModel {
    readonly base: ParsedSheet;
    rowOrder: Int32Array;
    colOrder: Int32Array;
    nextRow: number;
    nextCol: number;
    readonly edits = new Map<number, Map<number, CellValue>>();
    private kinds = new Map<number, ColumnKind>();

    constructor(public readonly workbook: ParsedWorkbook, public readonly index: number) {
        this.base = workbook.sheets[index];
        // always show at least a small grid
        const rows = Math.max(this.base.rowCount, 1);
        const cols = Math.max(this.base.colCount, 1);
        this.rowOrder = identity(rows);
        this.colOrder = identity(cols);
        this.nextRow = rows;
        this.nextCol = cols;
    }

    get name(): string {
        return this.base.name;
    }

    /** The cell at a physical position (overlay first, then the original file). */
    cell(r: number, c: number): CellValue {
        const edited = this.edits.get(r)?.get(c);
        if (edited) {
            return edited;
        }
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

    /** Fast kind lookup without allocating. */
    kindAt(r: number, c: number): CellKind {
        const edited = this.edits.get(r)?.get(c);
        if (edited) {
            return edited.k;
        }
        if (r >= this.base.rowCount || c >= this.base.colCount) {
            return K_EMPTY;
        }
        return this.base.columns[c].kinds[r] as CellKind;
    }

    isEdited(r: number, c: number): boolean {
        return !!this.edits.get(r)?.has(c);
    }

    text(r: number, c: number): string {
        const cell = this.cell(r, c);
        switch (cell.k) {
            case K_NUM:
                return formatNumber(cell.n ?? 0);
            case K_DATE:
                return formatSerial(cell.n ?? 0, this.workbook.date1904);
            case K_BOOL:
                return cell.n ? "TRUE" : "FALSE";
            case K_STR:
            case K_ERR:
                return cell.s ?? "";
            default:
                return "";
        }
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
            counts[this.kindAt(this.rowOrder[i], c)]++;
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

    /** Excel-style column width in pixels. */
    width(c: number): number {
        const w = this.base.colWidths[c];
        return w ? Math.max(40, Math.min(600, Math.round(w * 7 + 10))) : 120;
    }

    defaultTitle(position: number): string {
        return colName(position);
    }

    setCell(r: number, c: number, value: CellValue | undefined): void {
        let row = this.edits.get(r);
        if (!value) {
            row?.delete(c);
            if (row && row.size === 0) {
                this.edits.delete(r);
            }
            return;
        }
        if (!row) {
            row = new Map();
            this.edits.set(r, row);
        }
        row.set(c, value);
    }

    /** True when the base value at this position equals `value` (so no overlay entry is needed). */
    equalsBase(r: number, c: number, value: CellValue): boolean {
        if (r >= this.base.rowCount || c >= this.base.colCount) {
            return value.k === K_EMPTY;
        }
        const col = this.base.columns[c];
        const k = col.kinds[r];
        if (k !== value.k) {
            return false;
        }
        if (k === K_EMPTY) {
            return true;
        }
        if (k === K_STR || k === K_ERR) {
            return this.workbook.strings[col.strs[r]] === value.s;
        }
        return col.nums[r] === value.n;
    }

    get structureChanged(): boolean {
        const rows = this.base.rowCount;
        for (let i = 0; i < Math.min(rows, this.rowOrder.length); i++) {
            if (this.rowOrder[i] !== i) {
                return true;
            }
        }
        if (this.rowOrder.length < rows) {
            return true;
        }
        for (let i = 0; i < Math.min(this.base.colCount, this.colOrder.length); i++) {
            if (this.colOrder[i] !== i) {
                return true;
            }
        }
        return this.colOrder.length < this.base.colCount;
    }

    snapshot(): SheetSnapshot {
        const edits: SheetSnapshot["edits"] = [];
        this.edits.forEach((row, r) => row.forEach((v, c) => edits.push([r, c, v.k, v.n ?? 0, v.s ?? null])));
        return {
            sheetIndex: this.index,
            name: this.name,
            order: this.rowOrder.slice(),
            colOrder: this.colOrder.slice(),
            edits,
            structureChanged: this.structureChanged
        };
    }
}

export class WorkbookModel {
    readonly sheets: SheetModel[];
    private undoStack: Operation[] = [];
    private redoStack: Operation[] = [];
    private dirtySheets = new Set<number>();
    version = 0;

    constructor(public readonly workbook: ParsedWorkbook) {
        this.sheets = workbook.sheets.map((_, i) => new SheetModel(workbook, i));
    }

    get dirty(): boolean {
        return this.dirtySheets.size > 0;
    }

    get canUndo(): boolean {
        return this.undoStack.length > 0;
    }

    get canRedo(): boolean {
        return this.redoStack.length > 0;
    }

    get changeCount(): number {
        return this.sheets.reduce((n, s) => {
            let count = 0;
            s.edits.forEach(row => (count += row.size));
            return n + count;
        }, 0);
    }

    snapshots(all = false): SheetSnapshot[] {
        return this.sheets.filter(s => all || this.dirtySheets.has(s.index)).map(s => s.snapshot());
    }

    markAllDirty(): void {
        this.sheets.forEach(s => this.dirtySheets.add(s.index));
        this.version++;
    }

    private record(op: Operation): void {
        this.undoStack.push(op);
        if (this.undoStack.length > MAX_UNDO) {
            this.undoStack.shift();
        }
        this.redoStack = [];
        this.touch(op);
    }

    private touch(op: Operation): void {
        op.cells.forEach(c => this.dirtySheets.add(c.sheet));
        if (op.order) {
            this.dirtySheets.add(op.order.sheet);
            this.sheets[op.order.sheet].invalidateKinds();
        }
        this.version++;
    }

    /** Sets cells (physical addresses). Values equal to the original file drop out of the overlay. */
    setCells(sheetIndex: number, changes: Array<{ r: number; c: number; value: CellValue }>): void {
        const sheet = this.sheets[sheetIndex];
        const cells: CellChange[] = [];
        changes.forEach(({ r, c, value }) => {
            const before = sheet.edits.get(r)?.get(c);
            const after = sheet.equalsBase(r, c, value) ? undefined : value;
            if (before === after) {
                return;
            }
            sheet.setCell(r, c, after);
            cells.push({ sheet: sheetIndex, r, c, before, after });
        });
        if (cells.length) {
            sheet.invalidateKinds();
            this.record({ cells });
        }
    }

    private changeOrder(sheetIndex: number, rows?: Int32Array, cols?: Int32Array): void {
        const sheet = this.sheets[sheetIndex];
        const order: OrderChange = { sheet: sheetIndex };
        if (rows) {
            order.rowsBefore = sheet.rowOrder;
            order.rowsAfter = rows;
            sheet.rowOrder = rows;
        }
        if (cols) {
            order.colsBefore = sheet.colOrder;
            order.colsAfter = cols;
            sheet.colOrder = cols;
        }
        this.record({ cells: [], order });
    }

    /** Inserts `count` empty rows at a position in rowOrder. Returns the new physical rows. */
    insertRows(sheetIndex: number, position: number, count = 1): number[] {
        const sheet = this.sheets[sheetIndex];
        const created: number[] = [];
        for (let i = 0; i < count; i++) {
            created.push(sheet.nextRow++);
        }
        const pos = Math.max(0, Math.min(position, sheet.rowOrder.length));
        const next = new Int32Array(sheet.rowOrder.length + count);
        next.set(sheet.rowOrder.subarray(0, pos), 0);
        next.set(created, pos);
        next.set(sheet.rowOrder.subarray(pos), pos + count);
        this.changeOrder(sheetIndex, next);
        return created;
    }

    deleteRows(sheetIndex: number, physRows: Iterable<number>): void {
        const sheet = this.sheets[sheetIndex];
        const remove = new Set(physRows);
        if (remove.size === 0) {
            return;
        }
        const next = sheet.rowOrder.filter(r => !remove.has(r));
        this.changeOrder(sheetIndex, next);
    }

    moveRow(sheetIndex: number, from: number, to: number): void {
        const order = Array.from(this.sheets[sheetIndex].rowOrder);
        const [item] = order.splice(from, 1);
        order.splice(to, 0, item);
        this.changeOrder(sheetIndex, Int32Array.from(order));
    }

    insertColumn(sheetIndex: number, position: number): number {
        const sheet = this.sheets[sheetIndex];
        const phys = sheet.nextCol++;
        const order = Array.from(sheet.colOrder);
        order.splice(Math.max(0, Math.min(position, order.length)), 0, phys);
        this.changeOrder(sheetIndex, undefined, Int32Array.from(order));
        return phys;
    }

    deleteColumns(sheetIndex: number, physCols: Iterable<number>): void {
        const remove = new Set(physCols);
        const next = this.sheets[sheetIndex].colOrder.filter(c => !remove.has(c));
        if (next.length === 0) {
            return;
        }
        this.changeOrder(sheetIndex, undefined, next);
    }

    moveColumn(sheetIndex: number, from: number, to: number): void {
        const order = Array.from(this.sheets[sheetIndex].colOrder);
        const [item] = order.splice(from, 1);
        order.splice(to, 0, item);
        this.changeOrder(sheetIndex, undefined, Int32Array.from(order));
    }

    /** Sorts the data rows (everything after `headerRows`) by a physical column. */
    sortRows(sheetIndex: number, physCol: number, descending: boolean, headerRows: number): void {
        const sheet = this.sheets[sheetIndex];
        const head = sheet.rowOrder.subarray(0, headerRows);
        const body = Array.from(sheet.rowOrder.subarray(headerRows));
        const collator = new Intl.Collator(undefined, { numeric: true, sensitivity: "base" });
        // precompute keys once: [rank, number, text]
        const keys = new Map<number, [number, number, string]>();
        body.forEach(r => {
            const cell = sheet.cell(r, physCol);
            if (cell.k === K_EMPTY) {
                keys.set(r, [3, 0, ""]);
            } else if (cell.k === K_STR || cell.k === K_ERR) {
                keys.set(r, [1, 0, cell.s ?? ""]);
            } else if (cell.k === K_BOOL) {
                keys.set(r, [2, cell.n ?? 0, ""]);
            } else {
                keys.set(r, [0, cell.n ?? 0, ""]);
            }
        });
        const dir = descending ? -1 : 1;
        body.sort((a, b) => {
            const ka = keys.get(a)!;
            const kb = keys.get(b)!;
            if (ka[0] !== kb[0]) {
                return ka[0] === 3 ? 1 : kb[0] === 3 ? -1 : (ka[0] - kb[0]) * dir; // empties always last
            }
            if (ka[0] === 1) {
                return collator.compare(ka[2], kb[2]) * dir;
            }
            return (ka[1] - kb[1]) * dir;
        });
        const next = new Int32Array(sheet.rowOrder.length);
        next.set(head, 0);
        next.set(body, head.length);
        this.changeOrder(sheetIndex, next);
    }

    undo(): number | undefined {
        const op = this.undoStack.pop();
        if (!op) {
            return undefined;
        }
        [...op.cells].reverse().forEach(c => this.sheets[c.sheet].setCell(c.r, c.c, c.before));
        if (op.order) {
            const s = this.sheets[op.order.sheet];
            if (op.order.rowsBefore) {
                s.rowOrder = op.order.rowsBefore;
            }
            if (op.order.colsBefore) {
                s.colOrder = op.order.colsBefore;
            }
        }
        this.redoStack.push(op);
        this.touch(op);
        return op.order?.sheet ?? op.cells[0]?.sheet;
    }

    redo(): number | undefined {
        const op = this.redoStack.pop();
        if (!op) {
            return undefined;
        }
        op.cells.forEach(c => this.sheets[c.sheet].setCell(c.r, c.c, c.after));
        if (op.order) {
            const s = this.sheets[op.order.sheet];
            if (op.order.rowsAfter) {
                s.rowOrder = op.order.rowsAfter;
            }
            if (op.order.colsAfter) {
                s.colOrder = op.order.colsAfter;
            }
        }
        this.undoStack.push(op);
        this.touch(op);
        return op.order?.sheet ?? op.cells[0]?.sheet;
    }
}

/** Rows of a sheet whose visible text contains `query` (case-insensitive). */
export function filterRows(sheet: SheetModel, rows: Int32Array, query: string): Int32Array {
    const needle = query.trim().toLowerCase();
    if (!needle) {
        return rows;
    }
    const cols = sheet.colOrder;
    const out: number[] = [];
    for (const r of rows) {
        for (const c of cols) {
            const k = sheet.kindAt(r, c);
            if (k !== K_EMPTY && sheet.text(r, c).toLowerCase().includes(needle)) {
                out.push(r);
                break;
            }
        }
    }
    return Int32Array.from(out);
}

/** Text representation used for payloads sent to the app. */
export function cellJson(sheet: SheetModel, r: number, c: number): string | number | boolean | null {
    const cell = sheet.cell(r, c);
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
