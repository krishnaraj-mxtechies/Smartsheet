import { CellFormat, CellRange, CellValue, K_BOOL, K_DATE, K_EMPTY, K_ERR, K_NUM, K_STR } from "../xlsx/types";
import { colName } from "../xlsx/xml";
import { generalNumber } from "../xlsx/numfmt";
import { SheetModel, WorkbookModel } from "./model";

/* ------------------------------------------------------------------ */
/* Filters                                                             */
/* ------------------------------------------------------------------ */

export type ConditionOp =
    | "eq"
    | "ne"
    | "contains"
    | "notContains"
    | "begins"
    | "ends"
    | "gt"
    | "ge"
    | "lt"
    | "le"
    | "blank"
    | "notBlank";

export interface ColumnFilter {
    /** shown texts that pass; undefined = all values */
    values?: Set<string>;
    condition?: { op: ConditionOp; value: string };
}

export const CONDITION_LABELS: Record<ConditionOp, string> = {
    eq: "Equals",
    ne: "Does not equal",
    contains: "Contains",
    notContains: "Does not contain",
    begins: "Begins with",
    ends: "Ends with",
    gt: "Greater than",
    ge: "Greater than or equal to",
    lt: "Less than",
    le: "Less than or equal to",
    blank: "Is empty",
    notBlank: "Is not empty"
};

function conditionTest(op: ConditionOp, operand: string): (text: string, value: CellValue) => boolean {
    const lower = operand.toLowerCase();
    const n = Number(operand);
    const numeric = operand.trim() !== "" && Number.isFinite(n);
    const asNumber = (v: CellValue): number | undefined => (v.k === K_NUM || v.k === K_DATE ? v.n : undefined);
    switch (op) {
        case "eq":
            return (t, v) => (numeric && asNumber(v) !== undefined ? asNumber(v) === n : t.toLowerCase() === lower);
        case "ne":
            return (t, v) => !(numeric && asNumber(v) !== undefined ? asNumber(v) === n : t.toLowerCase() === lower);
        case "contains":
            return t => t.toLowerCase().includes(lower);
        case "notContains":
            return t => !t.toLowerCase().includes(lower);
        case "begins":
            return t => t.toLowerCase().startsWith(lower);
        case "ends":
            return t => t.toLowerCase().endsWith(lower);
        case "blank":
            return t => t === "";
        case "notBlank":
            return t => t !== "";
        default: {
            return (t, v) => {
                const x = asNumber(v);
                if (numeric && x !== undefined) {
                    return op === "gt" ? x > n : op === "ge" ? x >= n : op === "lt" ? x < n : x <= n;
                }
                const c = t.localeCompare(operand, undefined, { sensitivity: "base", numeric: true });
                return op === "gt" ? c > 0 : op === "ge" ? c >= 0 : op === "lt" ? c < 0 : c <= 0;
            };
        }
    }
}

/**
 * Visible row positions for a sheet: hidden rows and rows filtered out are skipped; rows above
 * `dataStart` (headers) are never filtered. Filters are keyed by physical column.
 */
export function visibleRows(
    model: WorkbookModel,
    sheet: SheetModel,
    filters: Map<number, ColumnFilter> | undefined,
    dataStart: number
): Int32Array {
    const out = new Int32Array(sheet.rowOrder.length);
    let n = 0;
    const active = filters
        ? Array.from(filters.entries())
              .filter(([phys, f]) => sheet.colPos(phys) >= 0 && (f.values || f.condition))
              .map(([phys, f]) => ({
                  phys,
                  values: f.values,
                  test: f.condition ? conditionTest(f.condition.op, f.condition.value) : undefined
              }))
        : [];
    const hidden = sheet.hiddenRows;
    for (let i = 0; i < sheet.rowOrder.length; i++) {
        const phys = sheet.rowOrder[i];
        if (hidden.size && hidden.has(phys)) {
            continue;
        }
        if (i >= dataStart && active.length) {
            let pass = true;
            for (const f of active) {
                const text = model.display(sheet.index, phys, f.phys).text;
                if (f.values && !f.values.has(text)) {
                    pass = false;
                    break;
                }
                if (f.test && !f.test(text, model.computed(sheet.index, phys, f.phys))) {
                    pass = false;
                    break;
                }
            }
            if (!pass) {
                continue;
            }
        }
        out[n++] = i;
    }
    return out.slice(0, n);
}

/** Distinct shown values of a column (data rows only), with counts, sorted. */
export function distinctValues(
    model: WorkbookModel,
    sheet: SheetModel,
    colPos: number,
    dataStart: number,
    limit = 5000
): { values: Array<{ text: string; count: number }>; truncated: boolean } {
    const phys = sheet.colOrder[colPos];
    const counts = new Map<string, number>();
    let truncated = false;
    for (let i = dataStart; i < sheet.rowOrder.length; i++) {
        const text = model.display(sheet.index, sheet.rowOrder[i], phys).text;
        const c = counts.get(text);
        if (c === undefined) {
            if (counts.size >= limit) {
                truncated = true;
                continue;
            }
            counts.set(text, 1);
        } else {
            counts.set(text, c + 1);
        }
    }
    const collator = new Intl.Collator(undefined, { numeric: true, sensitivity: "base" });
    const values = Array.from(counts, ([text, count]) => ({ text, count })).sort((a, b) =>
        a.text === "" ? 1 : b.text === "" ? -1 : collator.compare(a.text, b.text)
    );
    return { values, truncated };
}

/* ------------------------------------------------------------------ */
/* Find and replace                                                    */
/* ------------------------------------------------------------------ */

export interface FindOptions {
    text: string;
    matchCase: boolean;
    wholeCell: boolean;
    /** look in formulas (edit text) instead of shown values */
    inFormulas: boolean;
    allSheets: boolean;
}

export interface FoundCell {
    sheet: number;
    row: number;
    col: number;
}

function matcher(opts: FindOptions): (s: string) => boolean {
    const needle = opts.matchCase ? opts.text : opts.text.toLowerCase();
    return s => {
        const hay = opts.matchCase ? s : s.toLowerCase();
        return opts.wholeCell ? hay === needle : hay.includes(needle);
    };
}

function cellSearchText(model: WorkbookModel, sheet: SheetModel, r: number, c: number, inFormulas: boolean): string {
    if (sheet.rawKind(r, c) === K_EMPTY && sheet.formula(r, c) === undefined) {
        return "";
    }
    return inFormulas ? model.editText(sheet.index, r, c) : model.display(sheet.index, r, c).text;
}

/** All matching cells (positions), in row-major order, sheet by sheet starting at `fromSheet`. */
export function findAll(model: WorkbookModel, fromSheet: number, opts: FindOptions, limit = 100000): FoundCell[] {
    if (!opts.text) {
        return [];
    }
    const test = matcher(opts);
    const sheets = opts.allSheets
        ? [...model.sheets.slice(fromSheet), ...model.sheets.slice(0, fromSheet)].filter(s => !s.hidden)
        : [model.sheets[fromSheet]];
    const out: FoundCell[] = [];
    for (const sheet of sheets) {
        for (let i = 0; i < sheet.rowOrder.length; i++) {
            const r = sheet.rowOrder[i];
            for (let j = 0; j < sheet.colOrder.length; j++) {
                const c = sheet.colOrder[j];
                const text = cellSearchText(model, sheet, r, c, opts.inFormulas);
                if (text && test(text)) {
                    out.push({ sheet: sheet.index, row: i, col: j });
                    if (out.length >= limit) {
                        return out;
                    }
                }
            }
        }
    }
    return out;
}

function replaceIn(text: string, opts: FindOptions, replacement: string): string {
    if (opts.wholeCell) {
        return replacement;
    }
    const escaped = opts.text.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    return text.replace(new RegExp(escaped, opts.matchCase ? "g" : "gi"), () => replacement);
}

/** Replacement edit text for one cell, or undefined when it does not match. */
export function replacedText(
    model: WorkbookModel,
    cell: FoundCell,
    opts: FindOptions,
    replacement: string
): string | undefined {
    const sheet = model.sheets[cell.sheet];
    const r = sheet.rowOrder[cell.row];
    const c = sheet.colOrder[cell.col];
    const edit = model.editText(cell.sheet, r, c);
    const test = matcher(opts);
    // replacing always works on what is stored (formula or value)
    if (!test(edit) && !(opts.wholeCell && test(cellSearchText(model, sheet, r, c, false)))) {
        return undefined;
    }
    return replaceIn(edit, opts, replacement);
}

/* ------------------------------------------------------------------ */
/* Remove duplicates                                                   */
/* ------------------------------------------------------------------ */

/** Row positions (from dataStart) whose values in the given columns repeat an earlier row. */
export function duplicateRows(
    model: WorkbookModel,
    sheet: SheetModel,
    colPositions: number[],
    dataStart: number,
    range?: CellRange
): number[] {
    const seen = new Set<string>();
    const out: number[] = [];
    const first = Math.max(dataStart, range?.r0 ?? 0);
    const last = Math.min(sheet.rowOrder.length - 1, range?.r1 ?? sheet.rowOrder.length - 1);
    const cols = colPositions.map(p => sheet.colOrder[p]);
    for (let i = first; i <= last; i++) {
        const r = sheet.rowOrder[i];
        const key = cols
            .map(c => {
                const v = model.computed(sheet.index, r, c);
                return v.k === K_STR ? "s" + (v.s ?? "").toLowerCase() : v.k === K_EMPTY ? "" : `${v.k}:${v.n ?? v.s}`;
            })
            .join("\u0001");
        if (seen.has(key)) {
            out.push(i);
        } else {
            seen.add(key);
        }
    }
    return out;
}

/* ------------------------------------------------------------------ */
/* Pivot table                                                         */
/* ------------------------------------------------------------------ */

export type Aggregation = "sum" | "count" | "average" | "min" | "max" | "countDistinct";

export const AGGREGATION_LABELS: Record<Aggregation, string> = {
    sum: "Sum",
    count: "Count",
    average: "Average",
    min: "Min",
    max: "Max",
    countDistinct: "Distinct count"
};

export interface PivotSpec {
    rowField: number;
    columnField?: number;
    valueField: number;
    aggregation: Aggregation;
    dataStart: number;
}

interface Acc {
    sum: number;
    count: number;
    nums: number;
    min: number;
    max: number;
    distinct?: Set<string>;
}

function newAcc(): Acc {
    return { sum: 0, count: 0, nums: 0, min: Infinity, max: -Infinity };
}

function addAcc(a: Acc, v: CellValue, text: string, distinct: boolean): void {
    if (v.k === K_EMPTY) {
        return;
    }
    a.count++;
    if (distinct) {
        (a.distinct ??= new Set()).add(text);
    }
    if (v.k === K_NUM || v.k === K_DATE) {
        const n = v.n ?? 0;
        a.sum += n;
        a.nums++;
        a.min = Math.min(a.min, n);
        a.max = Math.max(a.max, n);
    }
}

function accValue(a: Acc | undefined, agg: Aggregation): number | undefined {
    if (!a) {
        return undefined;
    }
    switch (agg) {
        case "sum":
            return a.sum;
        case "count":
            return a.count;
        case "average":
            return a.nums ? a.sum / a.nums : undefined;
        case "min":
            return a.nums ? a.min : undefined;
        case "max":
            return a.nums ? a.max : undefined;
        default:
            return a.distinct?.size ?? 0;
    }
}

export type PivotCell = { value: CellValue; format?: CellFormat } | undefined;

/** Builds the cells of a pivot table (rows of cells) from a sheet. */
export function buildPivot(model: WorkbookModel, sheet: SheetModel, spec: PivotSpec): PivotCell[][] {
    const rf = sheet.colOrder[spec.rowField];
    const cf = spec.columnField !== undefined ? sheet.colOrder[spec.columnField] : undefined;
    const vf = sheet.colOrder[spec.valueField];
    const distinct = spec.aggregation === "countDistinct";
    const groups = new Map<string, { key: CellValue; cols: Map<string, Acc>; total: Acc }>();
    const colKeys = new Map<string, CellValue>();
    const colTotals = new Map<string, Acc>();
    const grand = newAcc();
    for (let i = spec.dataStart; i < sheet.rowOrder.length; i++) {
        const r = sheet.rowOrder[i];
        const rowText = model.display(sheet.index, r, rf).text;
        const colText = cf !== undefined ? model.display(sheet.index, r, cf).text : "";
        const v = model.computed(sheet.index, r, vf);
        const vText = distinct ? model.display(sheet.index, r, vf).text : "";
        let g = groups.get(rowText);
        if (!g) {
            g = { key: model.computed(sheet.index, r, rf), cols: new Map(), total: newAcc() };
            groups.set(rowText, g);
        }
        if (cf !== undefined) {
            if (!colKeys.has(colText)) {
                colKeys.set(colText, model.computed(sheet.index, r, cf));
            }
            let a = g.cols.get(colText);
            if (!a) {
                a = newAcc();
                g.cols.set(colText, a);
            }
            addAcc(a, v, vText, distinct);
            let t = colTotals.get(colText);
            if (!t) {
                t = newAcc();
                colTotals.set(colText, t);
            }
            addAcc(t, v, vText, distinct);
        }
        addAcc(g.total, v, vText, distinct);
        addAcc(grand, v, vText, distinct);
    }
    const collator = new Intl.Collator(undefined, { numeric: true, sensitivity: "base" });
    const sortKey = (a: [string, CellValue], b: [string, CellValue]): number => {
        const x = a[1];
        const y = b[1];
        if ((x.k === K_NUM || x.k === K_DATE) && (y.k === K_NUM || y.k === K_DATE)) {
            return (x.n ?? 0) - (y.n ?? 0);
        }
        if (a[0] === "") {
            return 1;
        }
        if (b[0] === "") {
            return -1;
        }
        return collator.compare(a[0], b[0]);
    };
    const rowKeys = Array.from(groups.entries(), ([k, g]) => [k, g.key] as [string, CellValue]).sort(sortKey);
    const cols = Array.from(colKeys.entries()).sort(sortKey);

    const head = (v: CellValue): PivotCell => ({
        value: v,
        format: { numFmtId: 0, bold: true, fill: "#DDEBF7", bottom: { style: "thin", color: "#8EA9DB" } }
    });
    const label = (text: string): CellValue => (text === "" ? { k: K_STR, s: "(blank)" } : { k: K_STR, s: text });
    const keyValue = (text: string, v: CellValue): CellValue =>
        text === "" ? label("") : v.k === K_ERR || v.k === K_BOOL ? label(text) : v;
    const num = (n: number | undefined): PivotCell => (n === undefined ? undefined : { value: { k: K_NUM, n } });
    const total = (n: number | undefined): PivotCell =>
        n === undefined
            ? { value: { k: K_EMPTY }, format: { numFmtId: 0, bold: true, top: { style: "thin" } } }
            : { value: { k: K_NUM, n }, format: { numFmtId: 0, bold: true, top: { style: "thin" } } };

    const valueName = model.display(sheet.index, sheet.rowOrder[0], vf).text || colName(spec.valueField);
    const rowName =
        spec.dataStart > 0
            ? model.display(sheet.index, sheet.rowOrder[0], rf).text || colName(spec.rowField)
            : colName(spec.rowField);
    const title = `${AGGREGATION_LABELS[spec.aggregation]} of ${
        spec.dataStart > 0 ? valueName : colName(spec.valueField)
    }`;

    const out: PivotCell[][] = [];
    if (cf === undefined) {
        out.push([head({ k: K_STR, s: rowName }), head({ k: K_STR, s: title })]);
        rowKeys.forEach(([text, v]) =>
            out.push([{ value: keyValue(text, v) }, num(accValue(groups.get(text)!.total, spec.aggregation))])
        );
        out.push([
            { value: { k: K_STR, s: "Grand Total" }, format: { numFmtId: 0, bold: true, top: { style: "thin" } } },
            total(accValue(grand, spec.aggregation))
        ]);
        return out;
    }
    out.push([head({ k: K_STR, s: title }), ...cols.map(() => head({ k: K_EMPTY })), head({ k: K_EMPTY })]);
    out.push([
        head({ k: K_STR, s: rowName }),
        ...cols.map(([text, v]) => head(keyValue(text, v))),
        head({ k: K_STR, s: "Grand Total" })
    ]);
    rowKeys.forEach(([text, v]) => {
        const g = groups.get(text)!;
        out.push([
            { value: keyValue(text, v) },
            ...cols.map(([ct]) => num(accValue(g.cols.get(ct), spec.aggregation))),
            num(accValue(g.total, spec.aggregation))
        ]);
    });
    out.push([
        { value: { k: K_STR, s: "Grand Total" }, format: { numFmtId: 0, bold: true, top: { style: "thin" } } },
        ...cols.map(([ct]) => total(accValue(colTotals.get(ct), spec.aggregation))),
        total(accValue(grand, spec.aggregation))
    ]);
    return out;
}

/* ------------------------------------------------------------------ */
/* Flash Fill                                                          */
/* ------------------------------------------------------------------ */

type Case = "same" | "upper" | "lower" | "proper";

type Part =
    | { t: "const"; s: string }
    | { t: "whole"; col: number; case: Case }
    | { t: "token"; col: number; index: number; case: Case; first?: boolean };

export type FlashProgram = Part[];

function tokens(s: string): string[] {
    return s.match(/[\p{L}\p{N}]+/gu) ?? [];
}

function applyCase(s: string, c: Case): string {
    switch (c) {
        case "upper":
            return s.toUpperCase();
        case "lower":
            return s.toLowerCase();
        case "proper":
            return s.charAt(0).toUpperCase() + s.slice(1).toLowerCase();
        default:
            return s;
    }
}

function evalPart(p: Part, sources: string[]): string | undefined {
    if (p.t === "const") {
        return p.s;
    }
    const src = sources[p.col] ?? "";
    if (p.t === "whole") {
        return src === "" ? undefined : applyCase(src, p.case);
    }
    const toks = tokens(src);
    const tok = p.index >= 0 ? toks[p.index] : toks[toks.length + p.index];
    if (tok === undefined) {
        return undefined;
    }
    return applyCase(p.first ? tok.charAt(0) : tok, p.case);
}

export function runFlash(program: FlashProgram, sources: string[]): string | undefined {
    let out = "";
    for (const p of program) {
        const s = evalPart(p, sources);
        if (s === undefined) {
            return undefined;
        }
        out += s;
    }
    return out;
}

const CASES: Case[] = ["same", "proper", "upper", "lower"];

function atomsFor(sources: string[]): Array<{ part: Part; text: string }> {
    const atoms: Array<{ part: Part; text: string }> = [];
    sources.forEach((src, col) => {
        if (!src) {
            return;
        }
        const toks = tokens(src);
        CASES.forEach(c => {
            atoms.push({ part: { t: "whole", col, case: c }, text: applyCase(src, c) });
            toks.forEach((tok, i) => {
                const indexes = i === toks.length - 1 && i > 0 ? [i, -1] : [i];
                if (toks.length > 1 && i < toks.length - 1) {
                    indexes.push(i - toks.length);
                }
                indexes.forEach(index => {
                    atoms.push({ part: { t: "token", col, index, case: c }, text: applyCase(tok, c) });
                    atoms.push({
                        part: { t: "token", col, index, case: c, first: true },
                        text: applyCase(tok.charAt(0), c)
                    });
                });
            });
        });
    });
    // longest first, so whole tokens are tried before initials
    return atoms.filter(a => a.text !== "").sort((a, b) => b.text.length - a.text.length);
}

/** Candidate programs that produce `output` from `sources` (bounded search). */
function candidates(sources: string[], output: string, limit = 400): FlashProgram[] {
    const atoms = atomsFor(sources);
    const out: FlashProgram[] = [];
    const walk = (pos: number, acc: Part[], consts: number): void => {
        if (out.length >= limit) {
            return;
        }
        if (pos === output.length) {
            out.push(acc.slice());
            return;
        }
        if (acc.length > 8) {
            return;
        }
        let matched = false;
        for (const a of atoms) {
            if (output.startsWith(a.text, pos)) {
                matched = true;
                acc.push(a.part);
                walk(pos + a.text.length, acc, consts);
                acc.pop();
                if (out.length >= limit) {
                    return;
                }
            }
        }
        // constant: run of characters until the next position where an atom matches (or a separator)
        if (consts < 4) {
            let end = pos + 1;
            const isSep = (ch: string): boolean => !/[\p{L}\p{N}]/u.test(ch);
            if (isSep(output[pos])) {
                while (end < output.length && isSep(output[end])) {
                    end++;
                }
            } else if (matched) {
                return;
            } else {
                const startsAtom = (at: number): boolean => atoms.some(a => output.startsWith(a.text, at));
                while (end < output.length && !startsAtom(end)) {
                    end++;
                }
            }
            const last = acc[acc.length - 1];
            if (last && last.t === "const") {
                return;
            }
            acc.push({ t: "const", s: output.slice(pos, end) });
            walk(end, acc, consts + 1);
            acc.pop();
        }
    };
    walk(0, [], 0);
    return out;
}

function programCost(p: FlashProgram): number {
    return p.reduce(
        (n, part) =>
            n +
            (part.t === "const" ? 3 + part.s.length : part.t === "token" && part.first ? 1.5 : 1) +
            (part.t !== "const" && part.case !== "same" ? 0.2 : 0),
        0
    );
}

/** Finds the simplest program consistent with all examples. */
export function learnFlash(examples: Array<{ sources: string[]; output: string }>): FlashProgram | undefined {
    if (!examples.length) {
        return undefined;
    }
    const [first, ...rest] = examples;
    const progs = candidates(first.sources, first.output)
        .filter(p => p.some(part => part.t !== "const"))
        .filter(p => rest.every(ex => runFlash(p, ex.sources) === ex.output))
        .sort((a, b) => programCost(a) - programCost(b));
    return progs[0];
}

export interface FlashFillResult {
    changes: Array<{ row: number; text: string }>;
    error?: string;
}

/**
 * Flash Fill for one column: rows (positions from dataStart) that already have a value in the
 * target column are examples; the other columns of the same row are the sources.
 */
export function flashFill(
    model: WorkbookModel,
    sheet: SheetModel,
    targetCol: number,
    dataStart: number,
    rows: Int32Array
): FlashFillResult {
    const sourceCols = Array.from(sheet.colOrder.keys()).filter(j => j !== targetCol);
    const sourcesOf = (pos: number): string[] => {
        const r = sheet.rowOrder[pos];
        const out: string[] = [];
        sourceCols.forEach(j => (out[j] = model.display(sheet.index, r, sheet.colOrder[j]).text));
        return out;
    };
    const examples: Array<{ sources: string[]; output: string }> = [];
    const blanks: number[] = [];
    const targetPhys = sheet.colOrder[targetCol];
    for (const pos of rows) {
        if (pos < dataStart) {
            continue;
        }
        const r = sheet.rowOrder[pos];
        const text = model.display(sheet.index, r, targetPhys).text;
        if (text) {
            if (examples.length < 6) {
                examples.push({ sources: sourcesOf(pos), output: text });
            }
        } else if (sourceCols.some(j => model.display(sheet.index, r, sheet.colOrder[j]).text !== "")) {
            blanks.push(pos);
        }
    }
    if (!examples.length) {
        return {
            changes: [],
            error: "Type one or two examples of the result in the column first, then run Flash Fill."
        };
    }
    const program = learnFlash(examples);
    if (!program) {
        return { changes: [], error: "Flash Fill did not find a pattern. Type another example and try again." };
    }
    const changes: Array<{ row: number; text: string }> = [];
    blanks.forEach(pos => {
        const text = runFlash(program, sourcesOf(pos));
        if (text !== undefined && text !== "") {
            changes.push({ row: pos, text });
        }
    });
    return { changes };
}

/* ------------------------------------------------------------------ */
/* Selection statistics and AutoSum                                    */
/* ------------------------------------------------------------------ */

export interface SelectionStats {
    count: number;
    numbers: number;
    sum: number;
    min: number;
    max: number;
}

export function selectionStats(
    model: WorkbookModel,
    sheet: SheetModel,
    range: CellRange,
    rows: Int32Array,
    cols: Int32Array,
    cap = 200000
): SelectionStats | undefined {
    const stats: SelectionStats = { count: 0, numbers: 0, sum: 0, min: Infinity, max: -Infinity };
    let seen = 0;
    for (let i = range.r0; i <= range.r1; i++) {
        const pos = rows[i];
        if (pos === undefined) {
            continue;
        }
        const r = sheet.rowOrder[pos];
        for (let j = range.c0; j <= range.c1; j++) {
            const cp = cols[j];
            if (cp === undefined) {
                continue;
            }
            if (++seen > cap) {
                return undefined;
            }
            const c = sheet.colOrder[cp];
            if (sheet.rawKind(r, c) === K_EMPTY && sheet.formula(r, c) === undefined) {
                continue;
            }
            const v = model.computed(sheet.index, r, c);
            if (v.k === K_EMPTY) {
                continue;
            }
            stats.count++;
            if (v.k === K_NUM) {
                const n = v.n ?? 0;
                stats.numbers++;
                stats.sum += n;
                stats.min = Math.min(stats.min, n);
                stats.max = Math.max(stats.max, n);
            }
        }
    }
    return stats;
}

export function formatStat(n: number): string {
    return generalNumber(Math.round(n * 1e10) / 1e10);
}

/** Suggests the range AutoSum uses for a cell: numbers directly above, else to the left. */
export function autoSumRange(
    model: WorkbookModel,
    sheet: SheetModel,
    rowPos: number,
    colPos: number
): string | undefined {
    const isNum = (i: number, j: number): boolean => {
        const r = sheet.rowOrder[i];
        const c = sheet.colOrder[j];
        if (r === undefined || c === undefined) {
            return false;
        }
        const v = model.computed(sheet.index, r, c);
        return v.k === K_NUM;
    };
    let top = rowPos - 1;
    while (top >= 0 && isNum(top, colPos)) {
        top--;
    }
    if (top < rowPos - 1) {
        return `${colName(colPos)}${top + 2}:${colName(colPos)}${rowPos}`;
    }
    let left = colPos - 1;
    while (left >= 0 && isNum(rowPos, left)) {
        left--;
    }
    if (left < colPos - 1) {
        return `${colName(left + 1)}${rowPos + 1}:${colName(colPos - 1)}${rowPos + 1}`;
    }
    return undefined;
}

/* ------------------------------------------------------------------ */
/* Spell check                                                         */
/* ------------------------------------------------------------------ */

export interface SpellCell {
    row: number;
    col: number;
    words: string[];
}

/** Words of text cells (no formulas) in row order, with their positions. */
export function spellWords(sheet: SheetModel, limitCells = 200000): { cells: SpellCell[]; unique: string[] } {
    const cells: SpellCell[] = [];
    const unique = new Set<string>();
    let scanned = 0;
    for (let i = 0; i < sheet.rowOrder.length && scanned < limitCells; i++) {
        const r = sheet.rowOrder[i];
        for (let j = 0; j < sheet.colOrder.length; j++) {
            const c = sheet.colOrder[j];
            if (sheet.rawKind(r, c) !== K_STR || sheet.formula(r, c) !== undefined) {
                continue;
            }
            scanned++;
            const text = sheet.rawCell(r, c).s ?? "";
            const found: string[] = text.match(/[\p{L}][\p{L}'’]*/gu) ?? [];
            const words = found.filter(w => w.length > 1 && !/^[\p{Lu}]+$/u.test(w));
            if (words.length) {
                cells.push({ row: i, col: j, words });
                words.forEach(w => unique.add(w));
            }
        }
    }
    return { cells, unique: Array.from(unique) };
}

export function replaceWord(text: string, word: string, replacement: string): string {
    const escaped = word.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    return text.replace(
        new RegExp(`(^|[^\\p{L}'’])${escaped}(?=$|[^\\p{L}'’])`, "gu"),
        (_m, pre: string) => pre + replacement
    );
}
