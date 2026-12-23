import { dateToSerial, serialToDate } from "../xlsx/dates";
import { formatNumberWith, formatTextWith, generalNumber } from "../xlsx/numfmt";
import { Node, parseFormula } from "./parse";

/* ------------------------------------------------------------------ */
/* Values                                                              */
/* ------------------------------------------------------------------ */

export class XlError {
    constructor(public readonly code: string) {}
}

export type Scalar = number | string | boolean | XlError | null;

export interface RangeRef {
    range: true;
    sheet: number;
    r0: number;
    c0: number;
    r1: number;
    c1: number;
}

export type Value = Scalar | RangeRef | Scalar[][];

export const ERR = {
    div0: new XlError("#DIV/0!"),
    value: new XlError("#VALUE!"),
    ref: new XlError("#REF!"),
    name: new XlError("#NAME?"),
    num: new XlError("#NUM!"),
    na: new XlError("#N/A")
};

export interface EvalContext {
    /** sheet index for a sheet name; undefined name = the formula's own sheet; -1 when unknown */
    sheetIndex(name: string | undefined): number;
    /** value of a cell (formula cells evaluated) at a position */
    cell(sheet: number, row: number, col: number): Scalar;
    rowCount(sheet: number): number;
    colCount(sheet: number): number;
    date1904: boolean;
    /** position of the formula cell */
    row: number;
    col: number;
}

const isErr = (v: unknown): v is XlError => v instanceof XlError;
const isRange = (v: unknown): v is RangeRef => typeof v === "object" && v !== null && (v as RangeRef).range === true;
const MISSING = "\u0000missing";

/** Thrown to abort a too-deep recursive evaluation, so the caller can evaluate cells in order. */
export class DepthError extends Error {}

/* ------------------------------------------------------------------ */
/* Coercion                                                            */
/* ------------------------------------------------------------------ */

function cellsOf(v: Value, ctx: EvalContext): Scalar[] {
    if (isRange(v)) {
        const out: Scalar[] = [];
        const r1 = Math.min(v.r1, ctx.rowCount(v.sheet) - 1);
        const c1 = Math.min(v.c1, ctx.colCount(v.sheet) - 1);
        for (let r = v.r0; r <= r1; r++) {
            for (let c = v.c0; c <= c1; c++) {
                out.push(ctx.cell(v.sheet, r, c));
            }
        }
        return out;
    }
    if (Array.isArray(v)) {
        return v.flat();
    }
    return [v];
}

/** First cell of a range (implicit intersection is approximated by the top-left cell). */
function scalar(v: Value, ctx: EvalContext): Scalar {
    if (isRange(v)) {
        if (v.r0 === v.r1 && v.c0 === v.c1) {
            return ctx.cell(v.sheet, v.r0, v.c0);
        }
        // implicit intersection with the formula's row or column
        if (v.c0 === v.c1 && ctx.row >= v.r0 && ctx.row <= v.r1) {
            return ctx.cell(v.sheet, ctx.row, v.c0);
        }
        if (v.r0 === v.r1 && ctx.col >= v.c0 && ctx.col <= v.c1) {
            return ctx.cell(v.sheet, v.r0, ctx.col);
        }
        return ERR.value;
    }
    if (Array.isArray(v)) {
        return v[0]?.[0] ?? null;
    }
    return v;
}

export function toNumber(v: Scalar): number | XlError {
    if (v === null) {
        return 0;
    }
    if (typeof v === "number") {
        return v;
    }
    if (typeof v === "boolean") {
        return v ? 1 : 0;
    }
    if (isErr(v)) {
        return v;
    }
    const t = v.trim();
    if (t === "") {
        return 0;
    }
    const pct = /^([-+]?[\d.,]+)%$/.exec(t);
    if (pct) {
        const n = Number(pct[1].replace(/,/g, ""));
        return Number.isFinite(n) ? n / 100 : ERR.value;
    }
    const n = Number(t.replace(/,/g, ""));
    if (Number.isFinite(n) && /\d/.test(t)) {
        return n;
    }
    const iso = /^(\d{4})-(\d{1,2})-(\d{1,2})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?$/.exec(t);
    if (iso) {
        return dateToSerial(
            new Date(Date.UTC(+iso[1], +iso[2] - 1, +iso[3], +(iso[4] ?? 0), +(iso[5] ?? 0), +(iso[6] ?? 0)))
        );
    }
    return ERR.value;
}

export function toText(v: Scalar): string | XlError {
    if (v === null) {
        return "";
    }
    if (typeof v === "string") {
        return v;
    }
    if (typeof v === "boolean") {
        return v ? "TRUE" : "FALSE";
    }
    if (isErr(v)) {
        return v;
    }
    return generalNumber(v);
}

function toBool(v: Scalar): boolean | XlError {
    if (v === null) {
        return false;
    }
    if (typeof v === "boolean") {
        return v;
    }
    if (typeof v === "number") {
        return v !== 0;
    }
    if (isErr(v)) {
        return v;
    }
    const u = v.toUpperCase();
    if (u === "TRUE") {
        return true;
    }
    if (u === "FALSE") {
        return false;
    }
    return ERR.value;
}

/** Excel ordering: numbers < text < booleans; text is case-insensitive. */
export function compareValues(a: Scalar, b: Scalar): number {
    const rank = (v: Scalar): number => (v === null ? 0 : typeof v === "number" ? 1 : typeof v === "string" ? 2 : 3);
    const aa = a === null ? (typeof b === "string" ? "" : typeof b === "boolean" ? false : 0) : a;
    const bb = b === null ? (typeof a === "string" ? "" : typeof a === "boolean" ? false : 0) : b;
    const ra = rank(aa as Scalar);
    const rb = rank(bb as Scalar);
    if (ra !== rb) {
        return ra - rb;
    }
    if (typeof aa === "number" && typeof bb === "number") {
        return aa - bb;
    }
    if (typeof aa === "string" && typeof bb === "string") {
        const x = aa.toLowerCase();
        const y = bb.toLowerCase();
        return x < y ? -1 : x > y ? 1 : 0;
    }
    return Number(aa) - Number(bb);
}

/* ------------------------------------------------------------------ */
/* Criteria (COUNTIF etc.)                                             */
/* ------------------------------------------------------------------ */

function wildcard(pattern: string): RegExp {
    let re = "";
    for (let i = 0; i < pattern.length; i++) {
        const ch = pattern[i];
        if (ch === "~" && i + 1 < pattern.length) {
            re += pattern[++i].replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
        } else if (ch === "*") {
            re += ".*";
        } else if (ch === "?") {
            re += ".";
        } else {
            re += ch.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
        }
    }
    return new RegExp(`^${re}$`, "i");
}

export function criterion(c: Scalar): (v: Scalar) => boolean {
    if (typeof c === "number" || typeof c === "boolean") {
        return v => v === c || (typeof v === "string" && toNumber(v) === c);
    }
    if (c === null || isErr(c)) {
        return v => v === null || v === "";
    }
    const m = /^(<=|>=|<>|<|>|=)?([\s\S]*)$/.exec(c)!;
    const op = m[1] ?? "=";
    const operand = m[2];
    const num = operand.trim() === "" ? NaN : Number(operand);
    if (Number.isFinite(num) && operand.trim() !== "") {
        return v => {
            const n = typeof v === "number" ? v : typeof v === "string" && v.trim() !== "" ? Number(v) : NaN;
            if (!Number.isFinite(n)) {
                return op === "<>";
            }
            switch (op) {
                case "<":
                    return n < num;
                case "<=":
                    return n <= num;
                case ">":
                    return n > num;
                case ">=":
                    return n >= num;
                case "<>":
                    return n !== num;
                default:
                    return n === num;
            }
        };
    }
    if (operand === "") {
        return op === "<>" ? v => v !== null && v !== "" : v => v === null || v === "";
    }
    if (op === "=" || op === "<>") {
        const re = /[*?~]/.test(operand) ? wildcard(operand) : undefined;
        const lower = operand.toLowerCase();
        const eq = (v: Scalar): boolean => {
            const t =
                v === null
                    ? ""
                    : typeof v === "string"
                    ? v
                    : typeof v === "boolean"
                    ? v
                        ? "TRUE"
                        : "FALSE"
                    : generalNumber(v as number);
            return re ? re.test(t) : t.toLowerCase() === lower;
        };
        return op === "=" ? eq : v => !eq(v);
    }
    return v => {
        if (typeof v !== "string") {
            return false;
        }
        const cmp = compareValues(v, operand);
        return op === "<" ? cmp < 0 : op === "<=" ? cmp <= 0 : op === ">" ? cmp > 0 : cmp >= 0;
    };
}

/* ------------------------------------------------------------------ */
/* Evaluation                                                          */
/* ------------------------------------------------------------------ */

const astCache = new Map<string, Node | XlError>();

export function compile(text: string): Node | XlError {
    let node = astCache.get(text);
    if (!node) {
        try {
            node = parseFormula(text);
        } catch {
            node = ERR.name;
        }
        if (astCache.size > 200000) {
            astCache.clear();
        }
        astCache.set(text, node);
    }
    return node;
}

function arith(op: string, a: Scalar, b: Scalar): Scalar {
    if (op === "&") {
        const x = toText(a);
        const y = toText(b);
        if (isErr(x)) {
            return x;
        }
        if (isErr(y)) {
            return y;
        }
        return x + y;
    }
    if (["=", "<>", "<", ">", "<=", ">="].includes(op)) {
        if (isErr(a)) {
            return a;
        }
        if (isErr(b)) {
            return b;
        }
        const c = compareValues(a, b);
        switch (op) {
            case "=":
                return c === 0;
            case "<>":
                return c !== 0;
            case "<":
                return c < 0;
            case ">":
                return c > 0;
            case "<=":
                return c <= 0;
            default:
                return c >= 0;
        }
    }
    const x = toNumber(a);
    const y = toNumber(b);
    if (isErr(x)) {
        return x;
    }
    if (isErr(y)) {
        return y;
    }
    switch (op) {
        case "+":
            return x + y;
        case "-":
            return x - y;
        case "*":
            return x * y;
        case "/":
            return y === 0 ? ERR.div0 : x / y;
        case "^": {
            const r = Math.pow(x, y);
            return Number.isFinite(r) ? r : ERR.num;
        }
        default:
            return ERR.value;
    }
}

let depth = 0;
const MAX_DEPTH = 200;

export function evaluateNode(node: Node, ctx: EvalContext): Value {
    switch (node.t) {
        case "num":
            return node.v;
        case "str":
            return node.v;
        case "bool":
            return node.v;
        case "err":
            return new XlError(node.v);
        case "name":
            return ERR.name;
        case "arr":
            return node.rows.map(row => row.map(cell => scalar(evaluateNode(cell, ctx), ctx)));
        case "ref": {
            const sheet = ctx.sheetIndex(node.sheet);
            if (sheet < 0) {
                return ERR.ref;
            }
            return ctx.cell(sheet, node.r, node.c);
        }
        case "range": {
            const sheet = ctx.sheetIndex(node.sheet);
            if (sheet < 0) {
                return ERR.ref;
            }
            return {
                range: true,
                sheet,
                r0: node.r0 ?? 0,
                c0: node.c0 ?? 0,
                r1: node.r1 ?? ctx.rowCount(sheet) - 1,
                c1: node.c1 ?? ctx.colCount(sheet) - 1
            };
        }
        case "un": {
            const v = toNumber(scalar(evaluateNode(node.a, ctx), ctx));
            return isErr(v) ? v : -v;
        }
        case "pct": {
            const v = toNumber(scalar(evaluateNode(node.a, ctx), ctx));
            return isErr(v) ? v : v / 100;
        }
        case "bin":
            return arith(node.op, scalar(evaluateNode(node.a, ctx), ctx), scalar(evaluateNode(node.b, ctx), ctx));
        case "fn": {
            const fn = FUNCTIONS[node.name];
            if (!fn) {
                return ERR.name;
            }
            depth++;
            if (depth > MAX_DEPTH) {
                throw new DepthError();
            }
            try {
                return fn(node.args, ctx);
            } finally {
                depth--;
            }
        }
        default:
            return ERR.value;
    }
}

/** Evaluates formula text to a single value. */
export function evaluateFormula(text: string, ctx: EvalContext): Scalar {
    const node = compile(text);
    if (isErr(node)) {
        return node;
    }
    const v = evaluateNode(node, ctx);
    return scalar(v, ctx);
}

export function isSupportedFormula(text: string): boolean {
    const node = compile(text);
    if (isErr(node)) {
        return false;
    }
    let ok = true;
    const walk = (n: Node): void => {
        if (!ok) {
            return;
        }
        if (n.t === "fn") {
            if (!FUNCTIONS[n.name]) {
                ok = false;
                return;
            }
            n.args.forEach(walk);
        } else if (n.t === "name") {
            ok = false;
        } else if (n.t === "un" || n.t === "pct") {
            walk(n.a);
        } else if (n.t === "bin") {
            walk(n.a);
            walk(n.b);
        } else if (n.t === "arr") {
            n.rows.forEach(r => r.forEach(walk));
        }
    };
    walk(node);
    return ok;
}

/* ------------------------------------------------------------------ */
/* Functions                                                           */
/* ------------------------------------------------------------------ */

type Fn = (args: Node[], ctx: EvalContext) => Value;

const ev = (n: Node, ctx: EvalContext): Value => evaluateNode(n, ctx);
const sv = (n: Node | undefined, ctx: EvalContext): Scalar => {
    if (!n || (n.t === "str" && n.v === MISSING)) {
        return null;
    }
    return scalar(ev(n, ctx), ctx);
};
const missing = (n: Node | undefined): boolean => !n || (n.t === "str" && n.v === MISSING);

function num(n: Node | undefined, ctx: EvalContext, fallback?: number): number | XlError {
    if (missing(n)) {
        return fallback ?? 0;
    }
    return toNumber(sv(n, ctx));
}

function text(n: Node | undefined, ctx: EvalContext): string | XlError {
    return toText(sv(n, ctx));
}

/** Numbers from arguments: direct values are coerced; values inside ranges count only if numeric. */
function numbers(args: Node[], ctx: EvalContext): number[] | XlError {
    const out: number[] = [];
    for (const a of args) {
        if (missing(a)) {
            continue;
        }
        const v = ev(a, ctx);
        if (isRange(v) || Array.isArray(v)) {
            for (const c of cellsOf(v, ctx)) {
                if (isErr(c)) {
                    return c;
                }
                if (typeof c === "number") {
                    out.push(c);
                }
            }
        } else {
            const n = toNumber(v as Scalar);
            if (isErr(n)) {
                return n;
            }
            out.push(n);
        }
    }
    return out;
}

function aggregate(f: (xs: number[]) => number | XlError): Fn {
    return (args, ctx) => {
        const xs = numbers(args, ctx);
        return isErr(xs) ? xs : f(xs);
    };
}

function rangeArg(n: Node, ctx: EvalContext): RangeRef | XlError {
    const v = ev(n, ctx);
    if (isRange(v)) {
        return v;
    }
    return ERR.value;
}

function rangeCells(
    r: RangeRef,
    ctx: EvalContext
): { rows: number; cols: number; get: (i: number, j: number) => Scalar } {
    const r1 = Math.min(r.r1, Math.max(r.r0, ctx.rowCount(r.sheet) - 1));
    const c1 = Math.min(r.c1, Math.max(r.c0, ctx.colCount(r.sheet) - 1));
    return { rows: r1 - r.r0 + 1, cols: c1 - r.c0 + 1, get: (i, j) => ctx.cell(r.sheet, r.r0 + i, r.c0 + j) };
}

function ifs(kind: "sum" | "count" | "avg" | "min" | "max"): Fn {
    return (args, ctx) => {
        let valueRange: RangeRef | undefined;
        let pairs: Node[];
        if (kind === "count") {
            pairs = args;
        } else {
            const vr = rangeArg(args[0], ctx);
            if (isErr(vr)) {
                return vr;
            }
            valueRange = vr;
            pairs = args.slice(1);
        }
        const conds: Array<{ cells: ReturnType<typeof rangeCells>; test: (v: Scalar) => boolean }> = [];
        for (let i = 0; i + 1 < pairs.length; i += 2) {
            const r = rangeArg(pairs[i], ctx);
            if (isErr(r)) {
                return r;
            }
            conds.push({ cells: rangeCells(r, ctx), test: criterion(sv(pairs[i + 1], ctx)) });
        }
        if (!conds.length) {
            return ERR.value;
        }
        const values = valueRange ? rangeCells(valueRange, ctx) : undefined;
        const { rows, cols } = conds[0].cells;
        let total = 0;
        let count = 0;
        let best: number | undefined;
        for (let i = 0; i < rows; i++) {
            for (let j = 0; j < cols; j++) {
                if (!conds.every(c => c.test(c.cells.get(i, j)))) {
                    continue;
                }
                if (kind === "count") {
                    count++;
                    continue;
                }
                const v = values!.get(i, j);
                if (typeof v === "number") {
                    total += v;
                    count++;
                    best = best === undefined ? v : kind === "min" ? Math.min(best, v) : Math.max(best, v);
                }
            }
        }
        switch (kind) {
            case "count":
                return count;
            case "sum":
                return total;
            case "avg":
                return count ? total / count : ERR.div0;
            default:
                return best ?? 0;
        }
    };
}

function ifLegacy(kind: "sum" | "count" | "avg"): Fn {
    // SUMIF(range, criteria, [sum_range]) / COUNTIF(range, criteria) / AVERAGEIF(range, criteria, [avg_range])
    return (args, ctx) => {
        if (kind === "count") {
            return ifs("count")(args, ctx);
        }
        const valueNode = missing(args[2]) ? args[0] : args[2];
        return ifs(kind)([valueNode, args[0], args[1]], ctx);
    };
}

function round(f: (x: number) => number): Fn {
    return (args, ctx) => {
        const x = num(args[0], ctx);
        const d = num(args[1], ctx, 0);
        if (isErr(x)) {
            return x;
        }
        if (isErr(d)) {
            return d;
        }
        const p = Math.pow(10, Math.trunc(d));
        return f(Number((x * p).toPrecision(15))) / p;
    };
}

function lookupIndex(needle: Scalar, list: Scalar[], mode: number): number {
    if (mode === 0) {
        const test =
            typeof needle === "string" && /[*?~]/.test(needle)
                ? criterion("=" + needle)
                : (v: Scalar) => compareValues(v, needle) === 0 && v !== null;
        return list.findIndex(v => test(v));
    }
    // approximate: largest value <= needle (sorted ascending), binary-ish linear scan
    let found = -1;
    for (let i = 0; i < list.length; i++) {
        const v = list[i];
        if (v === null) {
            continue;
        }
        if (typeof v !== typeof needle && !(typeof v === "number" && typeof needle === "number")) {
            continue;
        }
        const c = compareValues(v, needle);
        if (mode > 0) {
            if (c <= 0) {
                found = i;
            } else {
                break;
            }
        } else if (c >= 0) {
            found = i;
        } else {
            break;
        }
    }
    return found;
}

function dateParts(n: Node, ctx: EvalContext): Date | XlError {
    const v = num(n, ctx);
    if (isErr(v)) {
        return v;
    }
    return serialToDate(v, ctx.date1904);
}

function serial(d: Date, ctx: EvalContext): number {
    return dateToSerial(d, ctx.date1904);
}

function strFn(f: (s: string, args: Node[], ctx: EvalContext) => Value): Fn {
    return (args, ctx) => {
        const s = text(args[0], ctx);
        return isErr(s) ? s : f(s, args, ctx);
    };
}

const FUNCTIONS: Record<string, Fn> = {
    /* math */
    SUM: aggregate(xs => xs.reduce((a, b) => a + b, 0)),
    PRODUCT: aggregate(xs => xs.reduce((a, b) => a * b, 1)),
    AVERAGE: aggregate(xs => (xs.length ? xs.reduce((a, b) => a + b, 0) / xs.length : ERR.div0)),
    MIN: aggregate(xs => (xs.length ? Math.min(...xs) : 0)),
    MAX: aggregate(xs => (xs.length ? Math.max(...xs) : 0)),
    MEDIAN: aggregate(xs => {
        if (!xs.length) {
            return ERR.num;
        }
        const s = [...xs].sort((a, b) => a - b);
        const m = s.length >> 1; // eslint-disable-line no-bitwise
        return s.length % 2 ? s[m] : (s[m - 1] + s[m]) / 2;
    }),
    COUNT: (args, ctx) => {
        let n = 0;
        args.forEach(a => {
            if (missing(a)) {
                return;
            }
            const v = ev(a, ctx);
            cellsOf(v, ctx).forEach(c => {
                if (
                    typeof c === "number" ||
                    (!isRange(v) && !Array.isArray(v) && typeof c !== "boolean" && !isErr(toNumber(c)) && c !== null)
                ) {
                    n++;
                }
            });
        });
        return n;
    },
    COUNTA: (args, ctx) => {
        let n = 0;
        args.forEach(a => {
            if (!missing(a)) {
                cellsOf(ev(a, ctx), ctx).forEach(c => {
                    if (c !== null && c !== "") {
                        n++;
                    }
                });
            }
        });
        return n;
    },
    COUNTBLANK: (args, ctx) => cellsOf(ev(args[0], ctx), ctx).filter(c => c === null || c === "").length,
    SUMIF: ifLegacy("sum"),
    COUNTIF: ifLegacy("count"),
    AVERAGEIF: ifLegacy("avg"),
    SUMIFS: ifs("sum"),
    COUNTIFS: ifs("count"),
    AVERAGEIFS: ifs("avg"),
    MINIFS: ifs("min"),
    MAXIFS: ifs("max"),
    SUMPRODUCT: (args, ctx) => {
        const lists = args.map(a => cellsOf(ev(a, ctx), ctx));
        if (!lists.length) {
            return ERR.value;
        }
        const len = lists[0].length;
        if (lists.some(l => l.length !== len)) {
            return ERR.value;
        }
        let total = 0;
        for (let i = 0; i < len; i++) {
            let p = 1;
            for (const l of lists) {
                const v = l[i];
                if (isErr(v)) {
                    return v;
                }
                p *= typeof v === "number" ? v : 0;
            }
            total += p;
        }
        return total;
    },
    ROUND: round(Math.round),
    ROUNDUP: round(x => (x < 0 ? -Math.ceil(-x) : Math.ceil(x))),
    ROUNDDOWN: round(Math.trunc),
    TRUNC: round(Math.trunc),
    INT: (args, ctx) => {
        const x = num(args[0], ctx);
        return isErr(x) ? x : Math.floor(x);
    },
    ABS: (args, ctx) => {
        const x = num(args[0], ctx);
        return isErr(x) ? x : Math.abs(x);
    },
    SIGN: (args, ctx) => {
        const x = num(args[0], ctx);
        return isErr(x) ? x : Math.sign(x);
    },
    SQRT: (args, ctx) => {
        const x = num(args[0], ctx);
        return isErr(x) ? x : x < 0 ? ERR.num : Math.sqrt(x);
    },
    POWER: (args, ctx) => arith("^", sv(args[0], ctx), sv(args[1], ctx)),
    MOD: (args, ctx) => {
        const x = num(args[0], ctx);
        const y = num(args[1], ctx);
        if (isErr(x)) {
            return x;
        }
        if (isErr(y)) {
            return y;
        }
        return y === 0 ? ERR.div0 : x - y * Math.floor(x / y);
    },
    EXP: (args, ctx) => {
        const x = num(args[0], ctx);
        return isErr(x) ? x : Math.exp(x);
    },
    LN: (args, ctx) => {
        const x = num(args[0], ctx);
        return isErr(x) ? x : x <= 0 ? ERR.num : Math.log(x);
    },
    LOG10: (args, ctx) => {
        const x = num(args[0], ctx);
        return isErr(x) ? x : x <= 0 ? ERR.num : Math.log10(x);
    },
    LOG: (args, ctx) => {
        const x = num(args[0], ctx);
        const b = num(args[1], ctx, 10);
        if (isErr(x)) {
            return x;
        }
        if (isErr(b)) {
            return b;
        }
        return x <= 0 || b <= 0 || b === 1 ? ERR.num : Math.log(x) / Math.log(b);
    },
    PI: () => Math.PI,
    RAND: () => Math.random(),
    RANDBETWEEN: (args, ctx) => {
        const a = num(args[0], ctx);
        const b = num(args[1], ctx);
        if (isErr(a)) {
            return a;
        }
        if (isErr(b)) {
            return b;
        }
        return Math.floor(Math.random() * (Math.floor(b) - Math.ceil(a) + 1)) + Math.ceil(a);
    },
    CEILING: (args, ctx) => {
        const x = num(args[0], ctx);
        const s = num(args[1], ctx, 1);
        if (isErr(x)) {
            return x;
        }
        if (isErr(s)) {
            return s;
        }
        return s === 0 ? 0 : Math.ceil(x / s) * s;
    },
    FLOOR: (args, ctx) => {
        const x = num(args[0], ctx);
        const s = num(args[1], ctx, 1);
        if (isErr(x)) {
            return x;
        }
        if (isErr(s)) {
            return s;
        }
        return s === 0 ? ERR.div0 : Math.floor(x / s) * s;
    },
    LARGE: (args, ctx) => {
        const xs = numbers([args[0]], ctx);
        const k = num(args[1], ctx);
        if (isErr(xs)) {
            return xs;
        }
        if (isErr(k)) {
            return k;
        }
        const s = [...xs].sort((a, b) => b - a);
        return s[Math.ceil(k) - 1] ?? ERR.num;
    },
    SMALL: (args, ctx) => {
        const xs = numbers([args[0]], ctx);
        const k = num(args[1], ctx);
        if (isErr(xs)) {
            return xs;
        }
        if (isErr(k)) {
            return k;
        }
        const s = [...xs].sort((a, b) => a - b);
        return s[Math.ceil(k) - 1] ?? ERR.num;
    },
    RANK: (args, ctx) => {
        const x = num(args[0], ctx);
        const xs = numbers([args[1]], ctx);
        const order = num(args[2], ctx, 0);
        if (isErr(x)) {
            return x;
        }
        if (isErr(xs)) {
            return xs;
        }
        if (isErr(order)) {
            return order;
        }
        if (!xs.includes(x)) {
            return ERR.na;
        }
        return xs.filter(v => (order ? v < x : v > x)).length + 1;
    },

    /* logic */
    IF: (args, ctx) => {
        const c = toBool(sv(args[0], ctx));
        if (isErr(c)) {
            return c;
        }
        if (c) {
            return missing(args[1]) ? 0 : ev(args[1], ctx);
        }
        return args.length < 3 ? false : missing(args[2]) ? 0 : ev(args[2], ctx);
    },
    IFS: (args, ctx) => {
        for (let i = 0; i + 1 < args.length; i += 2) {
            const c = toBool(sv(args[i], ctx));
            if (isErr(c)) {
                return c;
            }
            if (c) {
                return ev(args[i + 1], ctx);
            }
        }
        return ERR.na;
    },
    IFERROR: (args, ctx) => {
        const v = sv(args[0], ctx);
        return isErr(v) ? ev(args[1], ctx) : v;
    },
    IFNA: (args, ctx) => {
        const v = sv(args[0], ctx);
        return isErr(v) && v.code === "#N/A" ? ev(args[1], ctx) : v;
    },
    AND: (args, ctx) => {
        let result = true;
        for (const a of args) {
            for (const c of cellsOf(ev(a, ctx), ctx)) {
                if (c === null || typeof c === "string") {
                    continue;
                }
                const b = toBool(c);
                if (isErr(b)) {
                    return b;
                }
                result = result && b;
            }
        }
        return result;
    },
    OR: (args, ctx) => {
        let result = false;
        for (const a of args) {
            for (const c of cellsOf(ev(a, ctx), ctx)) {
                if (c === null || typeof c === "string") {
                    continue;
                }
                const b = toBool(c);
                if (isErr(b)) {
                    return b;
                }
                result = result || b;
            }
        }
        return result;
    },
    XOR: (args, ctx) => {
        let count = 0;
        for (const a of args) {
            for (const c of cellsOf(ev(a, ctx), ctx)) {
                const b = toBool(c);
                if (b === true) {
                    count++;
                }
            }
        }
        return count % 2 === 1;
    },
    NOT: (args, ctx) => {
        const b = toBool(sv(args[0], ctx));
        return isErr(b) ? b : !b;
    },
    TRUE: () => true,
    FALSE: () => false,
    SWITCH: (args, ctx) => {
        const v = sv(args[0], ctx);
        if (isErr(v)) {
            return v;
        }
        let i = 1;
        for (; i + 1 < args.length; i += 2) {
            if (compareValues(v, sv(args[i], ctx)) === 0) {
                return ev(args[i + 1], ctx);
            }
        }
        return i < args.length ? ev(args[i], ctx) : ERR.na;
    },
    CHOOSE: (args, ctx) => {
        const i = num(args[0], ctx);
        if (isErr(i)) {
            return i;
        }
        const n = Math.trunc(i);
        return n >= 1 && n < args.length ? ev(args[n], ctx) : ERR.value;
    },

    /* text */
    CONCATENATE: (args, ctx) => {
        let out = "";
        for (const a of args) {
            const t = text(a, ctx);
            if (isErr(t)) {
                return t;
            }
            out += t;
        }
        return out;
    },
    CONCAT: (args, ctx) => {
        let out = "";
        for (const a of args) {
            for (const c of cellsOf(ev(a, ctx), ctx)) {
                const t = toText(c);
                if (isErr(t)) {
                    return t;
                }
                out += t;
            }
        }
        return out;
    },
    TEXTJOIN: (args, ctx) => {
        const sep = text(args[0], ctx);
        const ignore = toBool(sv(args[1], ctx));
        if (isErr(sep)) {
            return sep;
        }
        const parts: string[] = [];
        for (const a of args.slice(2)) {
            for (const c of cellsOf(ev(a, ctx), ctx)) {
                const t = toText(c);
                if (isErr(t)) {
                    return t;
                }
                if (!(ignore === true && t === "")) {
                    parts.push(t);
                }
            }
        }
        return parts.join(sep);
    },
    LEFT: strFn((s, args, ctx) => {
        const n = num(args[1], ctx, 1);
        return isErr(n) ? n : n < 0 ? ERR.value : s.slice(0, n);
    }),
    RIGHT: strFn((s, args, ctx) => {
        const n = num(args[1], ctx, 1);
        return isErr(n) ? n : n < 0 ? ERR.value : n === 0 ? "" : s.slice(-n);
    }),
    MID: strFn((s, args, ctx) => {
        const start = num(args[1], ctx);
        const n = num(args[2], ctx);
        if (isErr(start)) {
            return start;
        }
        if (isErr(n)) {
            return n;
        }
        return start < 1 || n < 0 ? ERR.value : s.substr(start - 1, n);
    }),
    LEN: strFn(s => s.length),
    UPPER: strFn(s => s.toUpperCase()),
    LOWER: strFn(s => s.toLowerCase()),
    PROPER: strFn(s =>
        s
            .toLowerCase()
            .replace(
                /(^|[^A-Za-z\u00C0-\uFFFF])([a-z\u00E0-\uFFFF])/g,
                (_m, a: string, b: string) => a + b.toUpperCase()
            )
    ),
    TRIM: strFn(s => s.replace(/ +/g, " ").trim()),
    CLEAN: strFn(s => s.replace(/[\x00-\x1F]/g, "")), // eslint-disable-line no-control-regex
    REPT: strFn((s, args, ctx) => {
        const n = num(args[1], ctx);
        return isErr(n) ? n : n < 0 ? ERR.value : s.repeat(Math.trunc(n));
    }),
    SUBSTITUTE: strFn((s, args, ctx) => {
        const from = text(args[1], ctx);
        const to = text(args[2], ctx);
        if (isErr(from)) {
            return from;
        }
        if (isErr(to)) {
            return to;
        }
        if (from === "") {
            return s;
        }
        if (missing(args[3])) {
            return s.split(from).join(to);
        }
        const nth = num(args[3], ctx);
        if (isErr(nth)) {
            return nth;
        }
        let idx = -1;
        for (let i = 0; i < nth; i++) {
            idx = s.indexOf(from, idx + 1);
            if (idx < 0) {
                return s;
            }
        }
        return s.slice(0, idx) + to + s.slice(idx + from.length);
    }),
    REPLACE: strFn((s, args, ctx) => {
        const start = num(args[1], ctx);
        const n = num(args[2], ctx);
        const to = text(args[3], ctx);
        if (isErr(start)) {
            return start;
        }
        if (isErr(n)) {
            return n;
        }
        if (isErr(to)) {
            return to;
        }
        return s.slice(0, start - 1) + to + s.slice(start - 1 + n);
    }),
    FIND: (args, ctx) => {
        const needle = text(args[0], ctx);
        const hay = text(args[1], ctx);
        const start = num(args[2], ctx, 1);
        if (isErr(needle)) {
            return needle;
        }
        if (isErr(hay)) {
            return hay;
        }
        if (isErr(start)) {
            return start;
        }
        const i = hay.indexOf(needle, start - 1);
        return i < 0 ? ERR.value : i + 1;
    },
    SEARCH: (args, ctx) => {
        const needle = text(args[0], ctx);
        const hay = text(args[1], ctx);
        const start = num(args[2], ctx, 1);
        if (isErr(needle)) {
            return needle;
        }
        if (isErr(hay)) {
            return hay;
        }
        if (isErr(start)) {
            return start;
        }
        const re = new RegExp(wildcard(needle).source.slice(1, -1), "i");
        const m = re.exec(hay.slice(start - 1));
        return m ? m.index + start : ERR.value;
    },
    EXACT: (args, ctx) => {
        const a = text(args[0], ctx);
        const b = text(args[1], ctx);
        return isErr(a) ? a : isErr(b) ? b : a === b;
    },
    TEXT: (args, ctx) => {
        const v = sv(args[0], ctx);
        const code = text(args[1], ctx);
        if (isErr(code)) {
            return code;
        }
        if (typeof v === "string") {
            const n = toNumber(v);
            return isErr(n) ? formatTextWith(v, code) : formatNumberWith(n, code, ctx.date1904).text;
        }
        const n = toNumber(v);
        return isErr(n) ? n : formatNumberWith(n, code, ctx.date1904).text;
    },
    VALUE: (args, ctx) => toNumber(sv(args[0], ctx)),
    NUMBERVALUE: (args, ctx) => toNumber(sv(args[0], ctx)),
    CHAR: (args, ctx) => {
        const n = num(args[0], ctx);
        return isErr(n) ? n : String.fromCharCode(n);
    },
    CODE: strFn(s => (s.length ? s.charCodeAt(0) : ERR.value)),
    T: (args, ctx) => {
        const v = sv(args[0], ctx);
        return typeof v === "string" ? v : "";
    },
    N: (args, ctx) => {
        const v = sv(args[0], ctx);
        return typeof v === "number" ? v : typeof v === "boolean" ? (v ? 1 : 0) : 0;
    },

    /* dates */
    TODAY: () => {
        const d = new Date();
        return dateToSerial(new Date(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate())));
    },
    NOW: () => {
        const d = new Date();
        return dateToSerial(
            new Date(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate(), d.getHours(), d.getMinutes(), d.getSeconds()))
        );
    },
    DATE: (args, ctx) => {
        const y = num(args[0], ctx);
        const m = num(args[1], ctx);
        const d = num(args[2], ctx);
        if (isErr(y)) {
            return y;
        }
        if (isErr(m)) {
            return m;
        }
        if (isErr(d)) {
            return d;
        }
        const year = y < 1900 ? y + 1900 : y;
        return serial(new Date(Date.UTC(year, m - 1, d)), ctx);
    },
    TIME: (args, ctx) => {
        const h = num(args[0], ctx);
        const m = num(args[1], ctx);
        const s = num(args[2], ctx);
        if (isErr(h)) {
            return h;
        }
        if (isErr(m)) {
            return m;
        }
        if (isErr(s)) {
            return s;
        }
        return ((h * 3600 + m * 60 + s) / 86400) % 1;
    },
    DATEVALUE: (args, ctx) => {
        const v = toNumber(sv(args[0], ctx));
        return isErr(v) ? v : Math.floor(v);
    },
    YEAR: (args, ctx) => {
        const d = dateParts(args[0], ctx);
        return isErr(d) ? d : d.getUTCFullYear();
    },
    MONTH: (args, ctx) => {
        const d = dateParts(args[0], ctx);
        return isErr(d) ? d : d.getUTCMonth() + 1;
    },
    DAY: (args, ctx) => {
        const d = dateParts(args[0], ctx);
        return isErr(d) ? d : d.getUTCDate();
    },
    HOUR: (args, ctx) => {
        const d = dateParts(args[0], ctx);
        return isErr(d) ? d : d.getUTCHours();
    },
    MINUTE: (args, ctx) => {
        const d = dateParts(args[0], ctx);
        return isErr(d) ? d : d.getUTCMinutes();
    },
    SECOND: (args, ctx) => {
        const d = dateParts(args[0], ctx);
        return isErr(d) ? d : d.getUTCSeconds();
    },
    WEEKDAY: (args, ctx) => {
        const d = dateParts(args[0], ctx);
        const type = num(args[1], ctx, 1);
        if (isErr(d)) {
            return d;
        }
        if (isErr(type)) {
            return type;
        }
        const w = d.getUTCDay();
        return type === 2 ? ((w + 6) % 7) + 1 : type === 3 ? (w + 6) % 7 : w + 1;
    },
    EDATE: (args, ctx) => {
        const d = dateParts(args[0], ctx);
        const m = num(args[1], ctx);
        if (isErr(d)) {
            return d;
        }
        if (isErr(m)) {
            return m;
        }
        return serial(new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + Math.trunc(m), d.getUTCDate())), ctx);
    },
    EOMONTH: (args, ctx) => {
        const d = dateParts(args[0], ctx);
        const m = num(args[1], ctx);
        if (isErr(d)) {
            return d;
        }
        if (isErr(m)) {
            return m;
        }
        return serial(new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + Math.trunc(m) + 1, 0)), ctx);
    },
    DAYS: (args, ctx) => {
        const a = num(args[0], ctx);
        const b = num(args[1], ctx);
        return isErr(a) ? a : isErr(b) ? b : Math.floor(a) - Math.floor(b);
    },
    DATEDIF: (args, ctx) => {
        const a = dateParts(args[0], ctx);
        const b = dateParts(args[1], ctx);
        const unit = text(args[2], ctx);
        if (isErr(a)) {
            return a;
        }
        if (isErr(b)) {
            return b;
        }
        if (isErr(unit)) {
            return unit;
        }
        if (b < a) {
            return ERR.num;
        }
        let months = (b.getUTCFullYear() - a.getUTCFullYear()) * 12 + b.getUTCMonth() - a.getUTCMonth();
        if (b.getUTCDate() < a.getUTCDate()) {
            months--;
        }
        switch (unit.toUpperCase()) {
            case "Y":
                return Math.floor(months / 12);
            case "M":
                return months;
            case "D":
                return Math.round((b.getTime() - a.getTime()) / 86400000);
            default:
                return ERR.num;
        }
    },

    /* lookup & info */
    VLOOKUP: (args, ctx) => {
        const needle = sv(args[0], ctx);
        const table = rangeArg(args[1], ctx);
        const col = num(args[2], ctx);
        const approx = missing(args[3]) ? true : toBool(sv(args[3], ctx));
        if (isErr(needle)) {
            return needle;
        }
        if (isErr(table)) {
            return table;
        }
        if (isErr(col)) {
            return col;
        }
        const t = rangeCells(table, ctx);
        if (col < 1 || col > t.cols) {
            return ERR.ref;
        }
        const keys = Array.from({ length: t.rows }, (_, i) => t.get(i, 0));
        const i = lookupIndex(needle, keys, approx === true ? 1 : 0);
        return i < 0 ? ERR.na : t.get(i, Math.trunc(col) - 1);
    },
    HLOOKUP: (args, ctx) => {
        const needle = sv(args[0], ctx);
        const table = rangeArg(args[1], ctx);
        const row = num(args[2], ctx);
        const approx = missing(args[3]) ? true : toBool(sv(args[3], ctx));
        if (isErr(needle)) {
            return needle;
        }
        if (isErr(table)) {
            return table;
        }
        if (isErr(row)) {
            return row;
        }
        const t = rangeCells(table, ctx);
        if (row < 1 || row > t.rows) {
            return ERR.ref;
        }
        const keys = Array.from({ length: t.cols }, (_, j) => t.get(0, j));
        const j = lookupIndex(needle, keys, approx === true ? 1 : 0);
        return j < 0 ? ERR.na : t.get(Math.trunc(row) - 1, j);
    },
    MATCH: (args, ctx) => {
        const needle = sv(args[0], ctx);
        const r = rangeArg(args[1], ctx);
        const mode = num(args[2], ctx, 1);
        if (isErr(needle)) {
            return needle;
        }
        if (isErr(r)) {
            return r;
        }
        if (isErr(mode)) {
            return mode;
        }
        const list = cellsOf(r, ctx);
        const i = lookupIndex(needle, list, Math.sign(mode));
        return i < 0 ? ERR.na : i + 1;
    },
    INDEX: (args, ctx) => {
        const r = rangeArg(args[0], ctx);
        if (isErr(r)) {
            return r;
        }
        const t = rangeCells(r, ctx);
        let row = num(args[1], ctx, 0);
        let col = num(args[2], ctx, 0);
        if (isErr(row)) {
            return row;
        }
        if (isErr(col)) {
            return col;
        }
        if (t.rows === 1 && missing(args[2])) {
            col = row;
            row = 1;
        }
        if (t.cols === 1 && col === 0) {
            col = 1;
        }
        if (row === 0) {
            row = 1;
        }
        if (row < 1 || row > t.rows || col < 1 || col > t.cols) {
            return ERR.ref;
        }
        return t.get(row - 1, col - 1);
    },
    XLOOKUP: (args, ctx) => {
        const needle = sv(args[0], ctx);
        const lookIn = rangeArg(args[1], ctx);
        const ret = rangeArg(args[2], ctx);
        if (isErr(needle)) {
            return needle;
        }
        if (isErr(lookIn)) {
            return lookIn;
        }
        if (isErr(ret)) {
            return ret;
        }
        const list = cellsOf(lookIn, ctx);
        const i = lookupIndex(needle, list, 0);
        if (i < 0) {
            return missing(args[3]) ? ERR.na : ev(args[3], ctx);
        }
        const t = rangeCells(ret, ctx);
        return t.cols === 1 || lookIn.c0 === lookIn.c1 ? t.get(i, 0) : t.get(0, i);
    },
    ROW: (args, ctx) => {
        if (missing(args[0])) {
            return ctx.row + 1;
        }
        const n = args[0];
        return n.t === "ref" ? n.r + 1 : n.t === "range" ? (n.r0 ?? 0) + 1 : ERR.value;
    },
    COLUMN: (args, ctx) => {
        if (missing(args[0])) {
            return ctx.col + 1;
        }
        const n = args[0];
        return n.t === "ref" ? n.c + 1 : n.t === "range" ? (n.c0 ?? 0) + 1 : ERR.value;
    },
    ROWS: (args, ctx) => {
        const r = rangeArg(args[0], ctx);
        return isErr(r) ? 1 : r.r1 - r.r0 + 1;
    },
    COLUMNS: (args, ctx) => {
        const r = rangeArg(args[0], ctx);
        return isErr(r) ? 1 : r.c1 - r.c0 + 1;
    },
    ISBLANK: (args, ctx) => sv(args[0], ctx) === null,
    ISNUMBER: (args, ctx) => typeof sv(args[0], ctx) === "number",
    ISTEXT: (args, ctx) => typeof sv(args[0], ctx) === "string",
    ISLOGICAL: (args, ctx) => typeof sv(args[0], ctx) === "boolean",
    ISERROR: (args, ctx) => isErr(sv(args[0], ctx)),
    ISERR: (args, ctx) => {
        const v = sv(args[0], ctx);
        return isErr(v) && v.code !== "#N/A";
    },
    ISNA: (args, ctx) => {
        const v = sv(args[0], ctx);
        return isErr(v) && v.code === "#N/A";
    },
    ISEVEN: (args, ctx) => {
        const n = num(args[0], ctx);
        return isErr(n) ? n : Math.trunc(n) % 2 === 0;
    },
    ISODD: (args, ctx) => {
        const n = num(args[0], ctx);
        return isErr(n) ? n : Math.abs(Math.trunc(n) % 2) === 1;
    },
    NA: () => ERR.na
};

/** Function names offered in the Insert Function list, grouped. */
export const FUNCTION_GROUPS: Array<{ group: string; names: string[] }> = [
    {
        group: "Common",
        names: [
            "SUM",
            "AVERAGE",
            "COUNT",
            "COUNTA",
            "MIN",
            "MAX",
            "IF",
            "IFERROR",
            "ROUND",
            "VLOOKUP",
            "XLOOKUP",
            "CONCAT",
            "TODAY"
        ]
    },
    {
        group: "Math",
        names: [
            "SUM",
            "SUMIF",
            "SUMIFS",
            "SUMPRODUCT",
            "PRODUCT",
            "ROUND",
            "ROUNDUP",
            "ROUNDDOWN",
            "INT",
            "MOD",
            "ABS",
            "POWER",
            "SQRT",
            "CEILING",
            "FLOOR",
            "RAND",
            "RANDBETWEEN"
        ]
    },
    {
        group: "Statistics",
        names: [
            "AVERAGE",
            "AVERAGEIF",
            "AVERAGEIFS",
            "COUNT",
            "COUNTA",
            "COUNTBLANK",
            "COUNTIF",
            "COUNTIFS",
            "MIN",
            "MAX",
            "MINIFS",
            "MAXIFS",
            "MEDIAN",
            "LARGE",
            "SMALL",
            "RANK"
        ]
    },
    { group: "Logical", names: ["IF", "IFS", "IFERROR", "IFNA", "AND", "OR", "NOT", "XOR", "SWITCH", "CHOOSE"] },
    {
        group: "Text",
        names: [
            "CONCAT",
            "CONCATENATE",
            "TEXTJOIN",
            "LEFT",
            "RIGHT",
            "MID",
            "LEN",
            "UPPER",
            "LOWER",
            "PROPER",
            "TRIM",
            "SUBSTITUTE",
            "REPLACE",
            "FIND",
            "SEARCH",
            "TEXT",
            "VALUE",
            "REPT",
            "EXACT"
        ]
    },
    {
        group: "Date & time",
        names: [
            "TODAY",
            "NOW",
            "DATE",
            "TIME",
            "YEAR",
            "MONTH",
            "DAY",
            "HOUR",
            "MINUTE",
            "WEEKDAY",
            "EDATE",
            "EOMONTH",
            "DAYS",
            "DATEDIF"
        ]
    },
    { group: "Lookup", names: ["VLOOKUP", "HLOOKUP", "XLOOKUP", "INDEX", "MATCH", "ROW", "COLUMN", "ROWS", "COLUMNS"] },
    { group: "Information", names: ["ISBLANK", "ISNUMBER", "ISTEXT", "ISERROR", "ISNA", "ISLOGICAL", "NA"] }
];

/** Functions whose result is a date, so the cell gets a date format when it has none. */
export const DATE_FUNCTIONS = new Set(["TODAY", "NOW", "DATE", "EDATE", "EOMONTH", "DATEVALUE"]);

export function isError(v: unknown): v is XlError {
    return isErr(v);
}
