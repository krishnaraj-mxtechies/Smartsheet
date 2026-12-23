/**
 * Excel formula tokenizer, reference rewriting (fill/copy/insert/delete) and parser.
 * Formulas are stored as text without the leading "=", with A1 references relative to the
 * current cell positions of the sheet.
 */

export type TokenType = "num" | "str" | "bool" | "err" | "ref" | "col" | "rowr" | "fn" | "name" | "op" | "ws" | "other";

export interface RefPart {
    /** sheet prefix as written, including "!" (e.g. "'My sheet'!"), or "" */
    prefix: string;
    sheet?: string;
    col?: number;
    row?: number;
    colAbs: boolean;
    rowAbs: boolean;
}

export interface Token {
    type: TokenType;
    text: string;
    start: number;
    end: number;
    /** for ref: A1; col: A:B (whole columns); rowr: 1:3 (whole rows) */
    ref?: RefPart;
    ref2?: RefPart;
}

export const ERRORS = [
    "#NULL!",
    "#DIV/0!",
    "#VALUE!",
    "#REF!",
    "#NAME?",
    "#NUM!",
    "#N/A",
    "#SPILL!",
    "#CALC!",
    "#GETTING_DATA"
];

export function colIndex(letters: string): number {
    let n = 0;
    for (let i = 0; i < letters.length; i++) {
        n = n * 26 + (letters.toUpperCase().charCodeAt(i) - 64);
    }
    return n - 1;
}

export function colLetters(index: number): string {
    let n = index + 1;
    let s = "";
    while (n > 0) {
        const m = (n - 1) % 26;
        s = String.fromCharCode(65 + m) + s;
        n = Math.floor((n - 1) / 26);
    }
    return s;
}

const CELL = /^(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?![A-Za-z0-9_(.])/;
const COLS = /^(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})(?![A-Za-z0-9_(])/;
const ROWS = /^(\$?)(\d{1,7}):(\$?)(\d{1,7})(?![A-Za-z0-9_(.])/;
const NUMBER = /^(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?/;
const IDENT = /^[A-Za-z_\\][A-Za-z0-9_.]*/;

function unquoteSheet(prefix: string): string {
    const name = prefix.slice(0, -1);
    return name.startsWith("'") ? name.slice(1, -1).replace(/''/g, "'") : name;
}

export function tokenize(text: string): Token[] {
    const tokens: Token[] = [];
    let i = 0;
    while (i < text.length) {
        const rest = text.slice(i);
        const ch = text[i];
        if (/\s/.test(ch)) {
            let j = i;
            while (j < text.length && /\s/.test(text[j])) {
                j++;
            }
            tokens.push({ type: "ws", text: text.slice(i, j), start: i, end: j });
            i = j;
            continue;
        }
        if (ch === '"') {
            let j = i + 1;
            let value = "";
            while (j < text.length) {
                if (text[j] === '"') {
                    if (text[j + 1] === '"') {
                        value += '"';
                        j += 2;
                        continue;
                    }
                    break;
                }
                value += text[j++];
            }
            tokens.push({ type: "str", text: value, start: i, end: Math.min(j + 1, text.length) });
            i = j + 1;
            continue;
        }
        if (ch === "#") {
            const err = ERRORS.find(e => rest.toUpperCase().startsWith(e));
            if (err) {
                tokens.push({ type: "err", text: err, start: i, end: i + err.length });
                i += err.length;
                continue;
            }
        }
        // sheet prefix
        let prefix = "";
        if (ch === "'") {
            let j = i + 1;
            while (j < text.length) {
                if (text[j] === "'") {
                    if (text[j + 1] === "'") {
                        j += 2;
                        continue;
                    }
                    break;
                }
                j++;
            }
            if (text[j + 1] === "!") {
                prefix = text.slice(i, j + 2);
            }
        } else {
            const m = /^[A-Za-z0-9_.\u00C0-\uFFFF]+!/.exec(rest);
            if (m && !/^\d+!/.test(m[0])) {
                prefix = m[0];
            }
        }
        const body = rest.slice(prefix.length);
        const sheet = prefix ? unquoteSheet(prefix) : undefined;
        let m = COLS.exec(body);
        if (m) {
            const len = prefix.length + m[0].length;
            tokens.push({
                type: "col",
                text: text.slice(i, i + len),
                start: i,
                end: i + len,
                ref: { prefix, sheet, col: colIndex(m[2]), colAbs: !!m[1], rowAbs: false },
                ref2: { prefix: "", sheet, col: colIndex(m[4]), colAbs: !!m[3], rowAbs: false }
            });
            i += len;
            continue;
        }
        m = ROWS.exec(body);
        if (m && (prefix || !/[\d.]/.test(text[i - 1] ?? ""))) {
            const len = prefix.length + m[0].length;
            tokens.push({
                type: "rowr",
                text: text.slice(i, i + len),
                start: i,
                end: i + len,
                ref: { prefix, sheet, row: Number(m[2]) - 1, colAbs: false, rowAbs: !!m[1] },
                ref2: { prefix: "", sheet, row: Number(m[4]) - 1, colAbs: false, rowAbs: !!m[3] }
            });
            i += len;
            continue;
        }
        m = CELL.exec(body);
        if (m && colIndex(m[2]) < 16384) {
            const len = prefix.length + m[0].length;
            tokens.push({
                type: "ref",
                text: text.slice(i, i + len),
                start: i,
                end: i + len,
                ref: { prefix, sheet, col: colIndex(m[2]), row: Number(m[4]) - 1, colAbs: !!m[1], rowAbs: !!m[3] }
            });
            i += len;
            continue;
        }
        if (prefix) {
            // prefix followed by a name or #REF!
            const len = prefix.length;
            tokens.push({ type: "other", text: text.slice(i, i + len), start: i, end: i + len });
            i += len;
            continue;
        }
        m = NUMBER.exec(rest);
        if (m) {
            tokens.push({ type: "num", text: m[0], start: i, end: i + m[0].length });
            i += m[0].length;
            continue;
        }
        m = IDENT.exec(rest);
        if (m) {
            const word = m[0];
            let j = i + word.length;
            while (text[j] === " ") {
                j++;
            }
            if (text[j] === "(") {
                tokens.push({ type: "fn", text: word, start: i, end: i + word.length });
            } else if (/^(TRUE|FALSE)$/i.test(word)) {
                tokens.push({ type: "bool", text: word.toUpperCase(), start: i, end: i + word.length });
            } else {
                tokens.push({ type: "name", text: word, start: i, end: i + word.length });
            }
            i += word.length;
            continue;
        }
        const two = rest.slice(0, 2);
        if (two === "<>" || two === "<=" || two === ">=") {
            tokens.push({ type: "op", text: two, start: i, end: i + 2 });
            i += 2;
            continue;
        }
        if ("+-*/^&=<>%:,;(){}".includes(ch)) {
            tokens.push({ type: "op", text: ch, start: i, end: i + 1 });
            i++;
            continue;
        }
        tokens.push({ type: "other", text: ch, start: i, end: i + 1 });
        i++;
    }
    return tokens;
}

/* ------------------------------------------------------------------ */
/* Reference rewriting                                                 */
/* ------------------------------------------------------------------ */

function refText(p: RefPart, withPrefix: boolean): string {
    let s = withPrefix ? p.prefix : "";
    if (p.col !== undefined) {
        s += (p.colAbs ? "$" : "") + colLetters(p.col);
    }
    if (p.row !== undefined) {
        s += (p.rowAbs ? "$" : "") + String(p.row + 1);
    }
    return s;
}

/** Rewrites every reference token; `map` returns the new text for a token, or undefined to keep it. */
function rewrite(
    text: string,
    map: (tokens: Token[], i: number) => { text: string; consumed: number } | undefined
): string {
    const tokens = tokenize(text);
    let out = "";
    let last = 0;
    for (let i = 0; i < tokens.length; i++) {
        const t = tokens[i];
        if (t.type !== "ref" && t.type !== "col" && t.type !== "rowr") {
            continue;
        }
        const r = map(tokens, i);
        if (!r) {
            continue;
        }
        const endToken = tokens[i + r.consumed - 1];
        out += text.slice(last, t.start) + r.text;
        last = endToken.end;
        i += r.consumed - 1;
    }
    return out + text.slice(last);
}

/** A1:B2 written as ref ":" ref (possibly with spaces). Returns the index of the second ref. */
function rangePartner(tokens: Token[], i: number): number {
    if (tokens[i].type !== "ref") {
        return -1;
    }
    const j = i + 1;
    if (
        tokens[j]?.type === "op" &&
        tokens[j].text === ":" &&
        tokens[j + 1]?.type === "ref" &&
        !tokens[j + 1].ref!.prefix
    ) {
        return j + 1;
    }
    return -1;
}

/** Shifts relative references by (dRow, dCol), as when a formula is copied or filled. */
export function translateFormula(text: string, dRow: number, dCol: number): string {
    if (!dRow && !dCol) {
        return text;
    }
    return rewrite(text, (tokens, i) => {
        const t = tokens[i];
        const move = (p: RefPart): RefPart | undefined => {
            const next = { ...p };
            if (p.row !== undefined && !p.rowAbs) {
                next.row = p.row + dRow;
                if (next.row < 0 || next.row > 1048575) {
                    return undefined;
                }
            }
            if (p.col !== undefined && !p.colAbs) {
                next.col = p.col + dCol;
                if (next.col < 0 || next.col > 16383) {
                    return undefined;
                }
            }
            return next;
        };
        const a = move(t.ref!);
        if (t.type === "col" || t.type === "rowr") {
            const b = move(t.ref2!);
            if (!a || !b) {
                return { text: t.ref!.prefix + "#REF!", consumed: 1 };
            }
            return { text: refText(a, true) + ":" + refText(b, false), consumed: 1 };
        }
        if (!a) {
            return { text: t.ref!.prefix + "#REF!", consumed: 1 };
        }
        return { text: refText(a, true), consumed: 1 };
    });
}

/**
 * Position mapping for inserted/deleted rows or columns: returns the new position, or -1 when
 * the position was deleted.
 */
export interface AxisMap {
    map: (pos: number) => number;
    /** first surviving new position at or after pos (for range starts) */
    after: (pos: number) => number;
    /** last surviving new position at or before pos (for range ends) */
    before: (pos: number) => number;
}

export function insertMap(at: number, count: number): AxisMap {
    const map = (p: number): number => (p >= at ? p + count : p);
    return { map, after: map, before: map };
}

export function deleteMap(deletedSorted: number[]): AxisMap {
    const deleted = new Set(deletedSorted);
    const below = (p: number): number => {
        // number of deleted positions < p
        let lo = 0;
        let hi = deletedSorted.length;
        while (lo < hi) {
            const mid = (lo + hi) >> 1; // eslint-disable-line no-bitwise
            if (deletedSorted[mid] < p) {
                lo = mid + 1;
            } else {
                hi = mid;
            }
        }
        return lo;
    };
    const map = (p: number): number => (deleted.has(p) ? -1 : p - below(p));
    return {
        map,
        after: p => {
            let q = p;
            while (deleted.has(q)) {
                q++;
            }
            return q - below(q);
        },
        before: p => {
            let q = p;
            while (q >= 0 && deleted.has(q)) {
                q--;
            }
            return q < 0 ? -1 : q - below(q);
        }
    };
}

/**
 * Adjusts references to `targetSheet` after rows (axis "row") or columns were inserted or deleted.
 * `hostSheet` is the sheet that holds the formula (unprefixed references point to it).
 */
export function remapFormula(
    text: string,
    hostSheet: string,
    targetSheet: string,
    axis: "row" | "col",
    m: AxisMap
): string {
    const target = targetSheet.toLowerCase();
    const applies = (p: RefPart): boolean =>
        p.sheet === undefined ? hostSheet.toLowerCase() === target : p.sheet.toLowerCase() === target;
    return rewrite(text, (tokens, i) => {
        const t = tokens[i];
        const p = t.ref!;
        if (!applies(p)) {
            return undefined;
        }
        const key = axis === "row" ? "row" : "col";
        if (t.type === "col" || t.type === "rowr") {
            if ((t.type === "col") !== (axis === "col")) {
                return undefined;
            }
            const a = m.after(p[key]!);
            const b = m.before(t.ref2![key]!);
            if (a < 0 || b < 0 || a > b) {
                return { text: p.prefix + "#REF!", consumed: 1 };
            }
            return {
                text: refText({ ...p, [key]: a }, true) + ":" + refText({ ...t.ref2!, [key]: b }, false),
                consumed: 1
            };
        }
        const partner = rangePartner(tokens, i);
        if (partner > 0) {
            const q = tokens[partner].ref!;
            const lo = Math.min(p[key]!, q[key]!);
            const hi = Math.max(p[key]!, q[key]!);
            const a = m.after(lo);
            const b = m.before(hi);
            if (a < 0 || b < 0 || a > b) {
                return { text: p.prefix + "#REF!", consumed: partner - i + 1 };
            }
            const first = p[key]! <= q[key]! ? { ...p, [key]: a } : { ...p, [key]: b };
            const second = p[key]! <= q[key]! ? { ...q, [key]: b } : { ...q, [key]: a };
            const between = tokens
                .slice(i + 1, partner)
                .map(x => x.text)
                .join("");
            return { text: refText(first, true) + between + refText(second, false), consumed: partner - i + 1 };
        }
        const v = m.map(p[key]!);
        if (v < 0) {
            return { text: p.prefix + "#REF!", consumed: 1 };
        }
        return { text: refText({ ...p, [key]: v }, true), consumed: 1 };
    });
}

/** Renames sheet prefixes after a sheet was renamed. */
export function renameSheetInFormula(text: string, from: string, to: string): string {
    const lower = from.toLowerCase();
    const quoted = /^[A-Za-z_][A-Za-z0-9_.]*$/.test(to) ? to + "!" : `'${to.replace(/'/g, "''")}'!`;
    return rewrite(text, (tokens, i) => {
        const p = tokens[i].ref!;
        if (p.sheet?.toLowerCase() !== lower) {
            return undefined;
        }
        return { text: quoted + tokens[i].text.slice(p.prefix.length), consumed: 1 };
    });
}

/** Function names used in a formula (upper case, without _xlfn. prefixes). */
export function functionNames(text: string): string[] {
    return tokenize(text)
        .filter(t => t.type === "fn")
        .map(t => t.text.toUpperCase().replace(/^_XLFN\.(_XLWS\.)?/, ""));
}

/* ------------------------------------------------------------------ */
/* Parser                                                              */
/* ------------------------------------------------------------------ */

export type Node =
    | { t: "num"; v: number }
    | { t: "str"; v: string }
    | { t: "bool"; v: boolean }
    | { t: "err"; v: string }
    | { t: "ref"; sheet?: string; r: number; c: number }
    | { t: "range"; sheet?: string; r0?: number; c0?: number; r1?: number; c1?: number }
    | { t: "un"; op: string; a: Node }
    | { t: "pct"; a: Node }
    | { t: "bin"; op: string; a: Node; b: Node }
    | { t: "fn"; name: string; args: Node[] }
    | { t: "arr"; rows: Node[][] }
    | { t: "name"; v: string };

export class FormulaError extends Error {}

export function parseFormula(text: string): Node {
    const tokens = tokenize(text).filter(t => t.type !== "ws");
    let i = 0;
    const peek = (): Token | undefined => tokens[i];
    const isOp = (s: string): boolean => peek()?.type === "op" && peek()!.text === s;
    const expectToken = (s: string): void => {
        if (!isOp(s)) {
            throw new FormulaError(`Expected ${s}`);
        }
        i++;
    };

    const primary = (): Node => {
        const t = peek();
        if (!t) {
            throw new FormulaError("Unexpected end of formula");
        }
        i++;
        switch (t.type) {
            case "num":
                return { t: "num", v: Number(t.text) };
            case "str":
                return { t: "str", v: t.text };
            case "bool":
                return { t: "bool", v: t.text === "TRUE" };
            case "err":
                return { t: "err", v: t.text };
            case "ref": {
                const p = t.ref!;
                if (isOp(":") && tokens[i + 1]?.type === "ref") {
                    i++;
                    const q = tokens[i++].ref!;
                    return {
                        t: "range",
                        sheet: p.sheet,
                        r0: Math.min(p.row!, q.row!),
                        c0: Math.min(p.col!, q.col!),
                        r1: Math.max(p.row!, q.row!),
                        c1: Math.max(p.col!, q.col!)
                    };
                }
                return { t: "ref", sheet: p.sheet, r: p.row!, c: p.col! };
            }
            case "col":
                return {
                    t: "range",
                    sheet: t.ref!.sheet,
                    c0: Math.min(t.ref!.col!, t.ref2!.col!),
                    c1: Math.max(t.ref!.col!, t.ref2!.col!)
                };
            case "rowr":
                return {
                    t: "range",
                    sheet: t.ref!.sheet,
                    r0: Math.min(t.ref!.row!, t.ref2!.row!),
                    r1: Math.max(t.ref!.row!, t.ref2!.row!)
                };
            case "fn": {
                const name = t.text.toUpperCase().replace(/^_XLFN\.(_XLWS\.)?/, "");
                expectToken("(");
                const args: Node[] = [];
                if (isOp(")")) {
                    i++;
                    return { t: "fn", name, args };
                }
                for (;;) {
                    if (isOp(",") || isOp(";")) {
                        args.push({ t: "str", v: "\u0000missing" });
                    } else if (isOp(")")) {
                        args.push({ t: "str", v: "\u0000missing" });
                        i++;
                        break;
                    } else {
                        args.push(expression());
                    }
                    if (isOp(",") || isOp(";")) {
                        i++;
                        if (isOp(")")) {
                            args.push({ t: "str", v: "\u0000missing" });
                            i++;
                            break;
                        }
                        continue;
                    }
                    expectToken(")");
                    break;
                }
                return { t: "fn", name, args };
            }
            case "name":
                return { t: "name", v: t.text };
            case "op":
                if (t.text === "(") {
                    const e = expression();
                    expectToken(")");
                    return e;
                }
                if (t.text === "{") {
                    const rows: Node[][] = [[]];
                    while (!isOp("}")) {
                        if (isOp(",")) {
                            i++;
                            continue;
                        }
                        if (isOp(";")) {
                            i++;
                            rows.push([]);
                            continue;
                        }
                        rows[rows.length - 1].push(unary());
                    }
                    i++;
                    return { t: "arr", rows };
                }
                break;
            default:
                break;
        }
        if (t.type === "other" && /!$/.test(t.text) && peek()?.type === "err") {
            i++;
            return { t: "err", v: "#REF!" };
        }
        throw new FormulaError(`Unexpected "${t.text}"`);
    };

    const postfix = (): Node => {
        let node = primary();
        while (isOp("%")) {
            i++;
            node = { t: "pct", a: node };
        }
        return node;
    };
    const unary = (): Node => {
        if (isOp("-") || isOp("+")) {
            const op = peek()!.text;
            i++;
            const a = unary();
            return op === "-" ? { t: "un", op, a } : a;
        }
        return postfix();
    };
    const power = (): Node => {
        let node = unary();
        while (isOp("^")) {
            i++;
            node = { t: "bin", op: "^", a: node, b: unary() };
        }
        return node;
    };
    const mul = (): Node => {
        let node = power();
        while (isOp("*") || isOp("/")) {
            const op = tokens[i++].text;
            node = { t: "bin", op, a: node, b: power() };
        }
        return node;
    };
    const add = (): Node => {
        let node = mul();
        while (isOp("+") || isOp("-")) {
            const op = tokens[i++].text;
            node = { t: "bin", op, a: node, b: mul() };
        }
        return node;
    };
    const concat = (): Node => {
        let node = add();
        while (isOp("&")) {
            i++;
            node = { t: "bin", op: "&", a: node, b: add() };
        }
        return node;
    };
    const compare = (): Node => {
        let node = concat();
        while (["=", "<>", "<", ">", "<=", ">="].some(isOp)) {
            const op = tokens[i++].text;
            node = { t: "bin", op, a: node, b: concat() };
        }
        return node;
    };
    const expression = (): Node => compare();

    const root = expression();
    if (i < tokens.length) {
        throw new FormulaError(`Unexpected "${tokens[i].text}"`);
    }
    return root;
}
