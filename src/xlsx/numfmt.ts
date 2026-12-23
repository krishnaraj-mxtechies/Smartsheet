import { serialToDate } from "./dates";

/**
 * Renders numbers with Excel number format codes: sections (pos;neg;zero;text), literals,
 * thousands separators and scaling, decimals, percent, scientific, currency tags, colors and
 * date/time codes. Exotic features (fractions, padding) are approximated.
 */

export interface Formatted {
    text: string;
    color?: string;
}

const COLORS: Record<string, string> = {
    red: "#FF0000",
    blue: "#0000FF",
    green: "#00A000",
    yellow: "#C0A000",
    magenta: "#FF00FF",
    cyan: "#00A0A0",
    white: "#FFFFFF",
    black: "#000000"
};

const MONTHS = [
    "January",
    "February",
    "March",
    "April",
    "May",
    "June",
    "July",
    "August",
    "September",
    "October",
    "November",
    "December"
];
const DAYS = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];

export function generalNumber(n: number): string {
    if (!Number.isFinite(n)) {
        return "#NUM!";
    }
    if (Number.isInteger(n) && Math.abs(n) < 1e15) {
        return String(n);
    }
    const abs = Math.abs(n);
    if (abs !== 0 && (abs >= 1e11 || abs < 1e-9)) {
        return n
            .toExponential(5)
            .replace(/\.?0+e/, "E")
            .replace("E+", "E+")
            .replace(/e/, "E");
    }
    // like the General format in an 11-character column: 20/3 -> 6.666666667
    const intDigits = Math.max(1, Math.floor(Math.log10(abs)) + 1);
    const decimals = Math.max(0, Math.min(20, 10 - intDigits));
    return String(Number(n.toFixed(decimals)));
}

function splitSections(code: string): string[] {
    const out: string[] = [];
    let cur = "";
    let quoted = false;
    let bracket = false;
    for (let i = 0; i < code.length; i++) {
        const ch = code[i];
        if (ch === "\\" && !quoted) {
            cur += ch + (code[i + 1] ?? "");
            i++;
            continue;
        }
        if (ch === '"') {
            quoted = !quoted;
        } else if (!quoted && ch === "[") {
            bracket = true;
        } else if (!quoted && ch === "]") {
            bracket = false;
        }
        if (ch === ";" && !quoted && !bracket) {
            out.push(cur);
            cur = "";
        } else {
            cur += ch;
        }
    }
    out.push(cur);
    return out;
}

interface Prepared {
    body: string;
    color?: string;
    condition?: (n: number) => boolean;
    elapsed: boolean;
}

/** Removes [..] tags (colors, currency, conditions), keeping currency symbols as literals. */
function prepare(section: string): Prepared {
    let color: string | undefined;
    let condition: ((n: number) => boolean) | undefined;
    let elapsed = false;
    const body = section.replace(/\[([^\]]*)\]/g, (_m, inner: string) => {
        const lower = inner.toLowerCase();
        if (COLORS[lower]) {
            color = COLORS[lower];
            return "";
        }
        if (/^color\s*\d+$/.test(lower)) {
            return "";
        }
        if (inner.startsWith("$")) {
            const symbol = inner.slice(1).split("-")[0];
            return symbol ? `"${symbol}"` : "";
        }
        const cond = /^(<=|>=|<>|<|>|=)\s*(-?[\d.]+)$/.exec(inner);
        if (cond) {
            const v = Number(cond[2]);
            const op = cond[1];
            condition = n =>
                op === "<"
                    ? n < v
                    : op === "<="
                    ? n <= v
                    : op === ">"
                    ? n > v
                    : op === ">="
                    ? n >= v
                    : op === "="
                    ? n === v
                    : n !== v;
            return "";
        }
        if (/^(h+|m+|s+)$/i.test(inner)) {
            elapsed = true;
            return `\u0001${inner}\u0001`;
        }
        return "";
    });
    return { body, color, condition, elapsed };
}

/** Tokens outside quotes: literals become "L:" entries. */
function tokenize(body: string): Array<{ t: string; lit: boolean }> {
    const tokens: Array<{ t: string; lit: boolean }> = [];
    for (let i = 0; i < body.length; i++) {
        const ch = body[i];
        if (ch === '"') {
            const end = body.indexOf('"', i + 1);
            tokens.push({ t: body.slice(i + 1, end < 0 ? body.length : end), lit: true });
            i = end < 0 ? body.length : end;
        } else if (ch === "\\") {
            tokens.push({ t: body[i + 1] ?? "", lit: true });
            i++;
        } else if (ch === "_") {
            tokens.push({ t: " ", lit: true });
            i++;
        } else if (ch === "*") {
            i++;
        } else if (ch === "\u0001") {
            const end = body.indexOf("\u0001", i + 1);
            tokens.push({ t: "[" + body.slice(i + 1, end) + "]", lit: false });
            i = end;
        } else {
            tokens.push({ t: ch, lit: false });
        }
    }
    return tokens;
}

function isDateCode(tokens: Array<{ t: string; lit: boolean }>): boolean {
    return (
        tokens.some(x => !x.lit && /^[yYdDhHsS]$|^\[/.test(x.t)) ||
        (tokens.some(x => !x.lit && /^[mM]$/.test(x.t)) && !tokens.some(x => !x.lit && /^[0#?]$/.test(x.t)))
    );
}

function pad(n: number, len: number): string {
    return String(n).padStart(len, "0");
}

function formatDate(serial: number, tokens: Array<{ t: string; lit: boolean }>, date1904: boolean): string {
    const d = serialToDate(serial, date1904);
    if (Number.isNaN(d.getTime())) {
        return "#######";
    }
    // group runs of the same letter
    const runs: Array<{ t: string; lit: boolean }> = [];
    tokens.forEach(tok => {
        const last = runs[runs.length - 1];
        if (
            !tok.lit &&
            last &&
            !last.lit &&
            last.t[0].toLowerCase() === tok.t.toLowerCase() &&
            /^[ymdhs]$/i.test(tok.t)
        ) {
            last.t += tok.t;
        } else {
            runs.push({ ...tok });
        }
    });
    // AM/PM
    let ampm = false;
    for (let i = 0; i < runs.length; i++) {
        if (!runs[i].lit && runs[i].t.toUpperCase() === "A") {
            const rest = runs
                .slice(i, i + 5)
                .map(r => r.t)
                .join("")
                .toUpperCase();
            if (rest.startsWith("AM/PM")) {
                runs.splice(i, 5, { t: "\u0002AMPM", lit: false });
                ampm = true;
            } else if (rest.startsWith("A/P")) {
                runs.splice(i, 3, { t: "\u0002AP", lit: false });
                ampm = true;
            }
        }
    }
    const hours = d.getUTCHours();
    const totalSeconds = Math.round(serial * 86400);
    let out = "";
    runs.forEach((run, i) => {
        if (run.lit) {
            out += run.t;
            return;
        }
        const t = run.t.toLowerCase();
        const prevTime = runs
            .slice(0, i)
            .reverse()
            .find(r => !r.lit && /^[ymdhs]/i.test(r.t));
        const nextTime = runs.slice(i + 1).find(r => !r.lit && /^[ymdhs]/i.test(r.t));
        if (t.startsWith("[")) {
            const inner = t.slice(1, -1);
            const v =
                inner[0] === "h"
                    ? Math.floor(totalSeconds / 3600)
                    : inner[0] === "m"
                    ? Math.floor(totalSeconds / 60)
                    : totalSeconds;
            out += pad(v, inner.length);
        } else if (t === "\u0002ampm") {
            out += hours < 12 ? "AM" : "PM";
        } else if (t === "\u0002ap") {
            out += hours < 12 ? "A" : "P";
        } else if (t[0] === "y") {
            out += t.length <= 2 ? pad(d.getUTCFullYear() % 100, 2) : String(d.getUTCFullYear());
        } else if (t[0] === "m") {
            const minutes =
                (prevTime && prevTime.t[0].toLowerCase() === "h") || (nextTime && nextTime.t[0].toLowerCase() === "s");
            if (minutes && t.length <= 2) {
                out += t.length === 2 ? pad(d.getUTCMinutes(), 2) : String(d.getUTCMinutes());
            } else if (t.length === 1) {
                out += String(d.getUTCMonth() + 1);
            } else if (t.length === 2) {
                out += pad(d.getUTCMonth() + 1, 2);
            } else if (t.length === 3) {
                out += MONTHS[d.getUTCMonth()].slice(0, 3);
            } else if (t.length === 5) {
                out += MONTHS[d.getUTCMonth()][0];
            } else {
                out += MONTHS[d.getUTCMonth()];
            }
        } else if (t[0] === "d") {
            if (t.length === 1) {
                out += String(d.getUTCDate());
            } else if (t.length === 2) {
                out += pad(d.getUTCDate(), 2);
            } else if (t.length === 3) {
                out += DAYS[d.getUTCDay()].slice(0, 3);
            } else {
                out += DAYS[d.getUTCDay()];
            }
        } else if (t[0] === "h") {
            const h = ampm ? hours % 12 || 12 : hours;
            out += t.length >= 2 ? pad(h, 2) : String(h);
        } else if (t[0] === "s") {
            out += t.length >= 2 ? pad(d.getUTCSeconds(), 2) : String(d.getUTCSeconds());
        } else if (t === "." && runs[i + 1] && runs[i + 1].t[0] === "0") {
            out += ".";
        } else if (t[0] === "0") {
            out += pad(Math.floor(d.getUTCMilliseconds() / Math.pow(10, 3 - t.length)), t.length);
        } else if (t === "e") {
            out += String(d.getUTCFullYear());
        } else if (t === "g" || t === "b") {
            // era / buddhist codes: ignore
        } else {
            out += run.t;
        }
    });
    return out;
}

function groupThousands(digits: string): string {
    return digits.replace(/\B(?=(\d{3})+(?!\d))/g, ",");
}

function formatNumberSection(value: number, tokens: Array<{ t: string; lit: boolean }>): string {
    const placeholders = (t: { t: string; lit: boolean }): boolean => !t.lit && /^[0#?]$/.test(t.t);
    const first = tokens.findIndex(placeholders);
    if (first < 0) {
        // no digits: literal-only section (e.g. "-" for zero)
        let text = "";
        tokens.forEach(t => {
            text += t.lit || t.t !== "@" ? t.t : "";
        });
        return text;
    }
    let last = first;
    tokens.forEach((t, i) => {
        if (placeholders(t) || (!t.lit && (t.t === "." || t.t === ",") && i > first)) {
            if (placeholders(t) || tokens.slice(i + 1).some(placeholders)) {
                last = i;
            }
        }
    });
    // trailing commas after the last placeholder scale by 1000
    let scale = 1;
    let k = last + 1;
    while (k < tokens.length && !tokens[k].lit && tokens[k].t === ",") {
        scale *= 1000;
        k++;
    }
    const core = tokens.slice(first, last + 1).filter(t => !t.lit);
    const prefixTokens = tokens.slice(0, first);
    const suffixTokens = tokens.slice(k);
    const percent = tokens.filter(t => !t.lit && t.t === "%").length;
    const sci = tokens.findIndex(t => !t.lit && (t.t === "E" || t.t === "e"));

    let v = (value * Math.pow(100, percent)) / scale;
    const pointAt = core.findIndex(t => t.t === ".");
    const intPart = pointAt < 0 ? core : core.slice(0, pointAt);
    const decPart = pointAt < 0 ? [] : core.slice(pointAt + 1).filter(t => /^[0#?]$/.test(t.t));
    const thousands = intPart.some(t => t.t === ",");
    const minInt = intPart.filter(t => t.t === "0").length;
    const minDec = decPart.filter(t => t.t === "0" || t.t === "?").length;
    const maxDec = decPart.length;

    let body: string;
    if (sci >= 0) {
        const expDigits = tokens.slice(sci + 2).filter(t => !t.lit && t.t === "0").length || 2;
        const exp = v === 0 ? 0 : Math.floor(Math.log10(Math.abs(v)));
        const mant = v / Math.pow(10, exp);
        const mantTokens = tokens.slice(first, sci).filter(t => !t.lit);
        const dot = mantTokens.findIndex(t => t.t === ".");
        const sciDec = dot < 0 ? 0 : mantTokens.slice(dot + 1).filter(t => /^[0#?]$/.test(t.t)).length;
        body = mant.toFixed(sciDec) + "E" + (exp < 0 ? "-" : "+") + pad(Math.abs(exp), expDigits);
        let text = "";
        prefixTokens.forEach(t => (text += t.lit || !/[%,]/.test(t.t) ? t.t : t.t === "%" ? "%" : ""));
        return text + body;
    }
    v = Math.abs(v);
    let fixed = v.toFixed(maxDec);
    if (maxDec > minDec) {
        // drop optional trailing zeros
        const [ip, dp = ""] = fixed.split(".");
        let trimmed = dp;
        while (trimmed.length > minDec && trimmed.endsWith("0")) {
            trimmed = trimmed.slice(0, -1);
        }
        fixed = trimmed.length ? `${ip}.${trimmed}` : ip;
    }
    const parts = fixed.split(".");
    let ip = parts[0];
    const dp = parts[1];
    if (ip === "0" && minInt === 0) {
        ip = "";
    }
    ip = ip.padStart(minInt, "0");
    if (thousands) {
        ip = groupThousands(ip);
    }
    body = dp !== undefined ? `${ip}.${dp}` : pointAt >= 0 && minDec === 0 && maxDec === 0 ? `${ip}.` : ip;

    const lit = (list: Array<{ t: string; lit: boolean }>): string =>
        list.map(t => (t.lit ? t.t : t.t === "%" ? "%" : /^[0#?,.]$/.test(t.t) ? "" : t.t === "@" ? "" : t.t)).join("");
    return lit(prefixTokens) + body + lit(suffixTokens);
}

const cache = new Map<string, Array<Prepared & { tokens: Array<{ t: string; lit: boolean }>; date: boolean }>>();

function compile(code: string): Array<Prepared & { tokens: Array<{ t: string; lit: boolean }>; date: boolean }> {
    let compiled = cache.get(code);
    if (!compiled) {
        compiled = splitSections(code).map(section => {
            const prepared = prepare(section);
            const tokens = tokenize(prepared.body);
            return { ...prepared, tokens, date: isDateCode(tokens) };
        });
        cache.set(code, compiled);
    }
    return compiled;
}

export function isDateFormatCode(code: string | undefined): boolean {
    if (!code || code === "General") {
        return false;
    }
    return compile(code).some(s => s.date);
}

/** Formats a number (or date serial) with a format code. */
export function formatNumberWith(value: number, code: string | undefined, date1904 = false): Formatted {
    if (!code || code === "General" || code === "@") {
        return { text: generalNumber(value) };
    }
    const sections = compile(code);
    let section = sections[0];
    let negativeSection = false;
    if (sections.some(s => s.condition)) {
        section = sections.find(s => s.condition?.(value)) ?? sections[sections.length - 1];
        negativeSection = !!section.condition && value < 0;
    } else if (value < 0 && sections.length > 1 && sections[1].body !== "") {
        section = sections[1];
        negativeSection = true;
    } else if (value === 0 && sections.length > 2) {
        section = sections[2];
    }
    if (section.date) {
        return { text: formatDate(value, section.tokens, date1904), color: section.color };
    }
    let text = formatNumberSection(value, section.tokens);
    if (value < 0 && !negativeSection && /\d/.test(text)) {
        text = "-" + text;
    }
    return { text, color: section.color };
}

/** Formats text with the 4th section of a code, if it has one. */
export function formatTextWith(value: string, code: string | undefined): string {
    if (!code) {
        return value;
    }
    const sections = compile(code);
    const textSection =
        sections.length >= 4 ? sections[3] : sections.find(s => s.tokens.some(t => !t.lit && t.t === "@"));
    if (!textSection) {
        return value;
    }
    return textSection.tokens.map(t => (t.lit ? t.t : t.t === "@" ? value : t.t)).join("");
}
