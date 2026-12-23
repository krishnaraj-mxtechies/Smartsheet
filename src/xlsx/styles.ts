import { BorderSide, CellFormat } from "./types";
import { escapeXml, findTags, getAttr } from "./xml";

/* ------------------------------------------------------------------ */
/* Number formats                                                      */
/* ------------------------------------------------------------------ */

export const BUILTIN_FORMATS: Record<number, string> = {
    0: "General",
    1: "0",
    2: "0.00",
    3: "#,##0",
    4: "#,##0.00",
    9: "0%",
    10: "0.00%",
    11: "0.00E+00",
    12: "# ?/?",
    13: "# ??/??",
    14: "yyyy-mm-dd",
    15: "d-mmm-yy",
    16: "d-mmm",
    17: "mmm-yy",
    18: "h:mm AM/PM",
    19: "h:mm:ss AM/PM",
    20: "h:mm",
    21: "h:mm:ss",
    22: "yyyy-mm-dd h:mm",
    37: "#,##0 ;(#,##0)",
    38: "#,##0 ;[Red](#,##0)",
    39: "#,##0.00;(#,##0.00)",
    40: "#,##0.00;[Red](#,##0.00)",
    45: "mm:ss",
    46: "[h]:mm:ss",
    47: "mmss.0",
    48: "##0.0E+0",
    49: "@"
};

/* ------------------------------------------------------------------ */
/* Colors                                                              */
/* ------------------------------------------------------------------ */

const INDEXED = [
    "000000",
    "FFFFFF",
    "FF0000",
    "00FF00",
    "0000FF",
    "FFFF00",
    "FF00FF",
    "00FFFF",
    "000000",
    "FFFFFF",
    "FF0000",
    "00FF00",
    "0000FF",
    "FFFF00",
    "FF00FF",
    "00FFFF",
    "800000",
    "008000",
    "000080",
    "808000",
    "800080",
    "008080",
    "C0C0C0",
    "808080",
    "9999FF",
    "993366",
    "FFFFCC",
    "CCFFFF",
    "660066",
    "FF8080",
    "0066CC",
    "CCCCFF",
    "000080",
    "FF00FF",
    "FFFF00",
    "00FFFF",
    "800080",
    "800000",
    "008080",
    "0000FF",
    "00CCFF",
    "CCFFFF",
    "CCFFCC",
    "FFFF99",
    "99CCFF",
    "FF99CC",
    "CC99FF",
    "FFCC99",
    "3366FF",
    "33CCCC",
    "99CC00",
    "FFCC00",
    "FF9900",
    "FF6600",
    "666699",
    "969696",
    "003366",
    "339966",
    "003300",
    "333300",
    "993300",
    "993366",
    "333399",
    "333333"
];

/** Office default theme: lt1, dk1, lt2, dk2, accent1-6, hlink, folHlink */
const DEFAULT_THEME = [
    "FFFFFF",
    "000000",
    "E7E6E6",
    "44546A",
    "4472C4",
    "ED7D31",
    "A5A5A5",
    "FFC000",
    "5B9BD5",
    "70AD47",
    "0563C1",
    "954F72"
];

export function parseTheme(xml: string | undefined): string[] {
    if (!xml) {
        return DEFAULT_THEME;
    }
    const scheme = xml.indexOf("clrScheme");
    if (scheme < 0) {
        return DEFAULT_THEME;
    }
    const read = (name: string): string | undefined => {
        const at = xml.indexOf(`<a:${name}>`, scheme);
        if (at < 0) {
            return undefined;
        }
        const end = xml.indexOf(`</a:${name}>`, at);
        const part = xml.slice(at, end);
        const m = /lastClr="([0-9A-Fa-f]{6})"/.exec(part) ?? /srgbClr val="([0-9A-Fa-f]{6})"/.exec(part);
        return m?.[1]?.toUpperCase();
    };
    const order = [
        "lt1",
        "dk1",
        "lt2",
        "dk2",
        "accent1",
        "accent2",
        "accent3",
        "accent4",
        "accent5",
        "accent6",
        "hlink",
        "folHlink"
    ];
    return order.map((name, i) => read(name) ?? DEFAULT_THEME[i]);
}

function applyTint(hex: string, tint: number): string {
    if (!tint) {
        return hex;
    }
    const r = parseInt(hex.slice(0, 2), 16) / 255;
    const g = parseInt(hex.slice(2, 4), 16) / 255;
    const b = parseInt(hex.slice(4, 6), 16) / 255;
    const max = Math.max(r, g, b);
    const min = Math.min(r, g, b);
    let h = 0;
    let s = 0;
    let l = (max + min) / 2;
    if (max !== min) {
        const d = max - min;
        s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
        h = max === r ? (g - b) / d + (g < b ? 6 : 0) : max === g ? (b - r) / d + 2 : (r - g) / d + 4;
        h /= 6;
    }
    l = tint < 0 ? l * (1 + tint) : l * (1 - tint) + tint;
    const hue = (p: number, q: number, t: number): number => {
        const x = t < 0 ? t + 1 : t > 1 ? t - 1 : t;
        if (x < 1 / 6) {
            return p + (q - p) * 6 * x;
        }
        if (x < 1 / 2) {
            return q;
        }
        if (x < 2 / 3) {
            return p + (q - p) * (2 / 3 - x) * 6;
        }
        return p;
    };
    let rr = l;
    let gg = l;
    let bb = l;
    if (s !== 0) {
        const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
        const p = 2 * l - q;
        rr = hue(p, q, h + 1 / 3);
        gg = hue(p, q, h);
        bb = hue(p, q, h - 1 / 3);
    }
    const toHex = (v: number): string =>
        Math.round(Math.max(0, Math.min(1, v)) * 255)
            .toString(16)
            .padStart(2, "0");
    return (toHex(rr) + toHex(gg) + toHex(bb)).toUpperCase();
}

/** Resolves a <color .../> (or fgColor/bgColor) tag to #RRGGBB. */
export function resolveColor(tag: string | undefined, theme: string[]): string | undefined {
    if (!tag) {
        return undefined;
    }
    const rgb = getAttr(tag, "rgb");
    let hex: string | undefined;
    if (rgb && /^[0-9A-Fa-f]{6,8}$/.test(rgb)) {
        hex = rgb.slice(-6).toUpperCase();
    } else {
        const t = getAttr(tag, "theme");
        const idx = getAttr(tag, "indexed");
        if (t !== undefined) {
            hex = theme[Number(t)] ?? undefined;
        } else if (idx !== undefined) {
            const i = Number(idx);
            hex = i === 64 ? "000000" : i === 65 ? "FFFFFF" : INDEXED[i];
        }
    }
    if (!hex) {
        return undefined;
    }
    const tint = Number(getAttr(tag, "tint") ?? 0);
    return "#" + applyTint(hex, Number.isFinite(tint) ? tint : 0);
}

/* ------------------------------------------------------------------ */
/* Parse styles.xml                                                    */
/* ------------------------------------------------------------------ */

function section(xml: string, name: string): string {
    const start = xml.indexOf(`<${name}`);
    if (start < 0) {
        return "";
    }
    const head = xml.indexOf(">", start);
    if (xml.charCodeAt(head - 1) === 47) {
        return "";
    }
    const end = xml.indexOf(`</${name}>`, head);
    return end < 0 ? "" : xml.slice(head + 1, end);
}

/** Splits a section into its direct child elements named `tag` (full element text). */
function elements(body: string, tag: string): string[] {
    const out: string[] = [];
    let p = 0;
    for (;;) {
        const at = body.indexOf(`<${tag}`, p);
        if (at < 0) {
            break;
        }
        const ch = body.charCodeAt(at + tag.length + 1);
        if (ch !== 32 && ch !== 62 && ch !== 47) {
            p = at + 1;
            continue;
        }
        const head = body.indexOf(">", at);
        if (body.charCodeAt(head - 1) === 47) {
            out.push(body.slice(at, head + 1));
            p = head + 1;
            continue;
        }
        const close = body.indexOf(`</${tag}>`, head);
        const end = close < 0 ? head + 1 : close + tag.length + 3;
        out.push(body.slice(at, end));
        p = end;
    }
    return out;
}

function firstTag(fragment: string, name: string): string | undefined {
    return findTags(fragment, name)[0];
}

function flag(fragment: string, name: string): boolean {
    const tag = firstTag(fragment, name);
    if (!tag) {
        return false;
    }
    const val = getAttr(tag, "val");
    return val === undefined || (val !== "0" && val !== "false" && val !== "none");
}

interface FontInfo {
    fontName?: string;
    fontSize?: number;
    bold?: boolean;
    italic?: boolean;
    underline?: boolean;
    strike?: boolean;
    color?: string;
}

function parseBorderSide(fragment: string, side: string, theme: string[]): BorderSide | undefined {
    const el = elements(fragment, side)[0];
    if (!el) {
        return undefined;
    }
    const style = getAttr(el, "style");
    if (!style || style === "none") {
        return undefined;
    }
    return { style, color: resolveColor(firstTag(el, "color"), theme) };
}

export interface ParsedStyles {
    formats: CellFormat[];
    numFmts: Map<number, string>;
}

export function parseStyles(xml: string | undefined, theme: string[]): ParsedStyles {
    const numFmts = new Map<number, string>();
    if (!xml) {
        return { formats: [{ numFmtId: 0, fontName: "Calibri", fontSize: 11 }], numFmts };
    }
    findTags(section(xml, "numFmts"), "numFmt").forEach(tag => {
        const id = Number(getAttr(tag, "numFmtId"));
        const code = getAttr(tag, "formatCode");
        if (Number.isFinite(id) && code !== undefined) {
            numFmts.set(id, code);
        }
    });
    const fonts: FontInfo[] = elements(section(xml, "fonts"), "font").map(f => ({
        fontName: getAttr(firstTag(f, "name") ?? "", "val"),
        fontSize: Number(getAttr(firstTag(f, "sz") ?? "", "val")) || undefined,
        bold: flag(f, "b"),
        italic: flag(f, "i"),
        underline: flag(f, "u"),
        strike: flag(f, "strike"),
        color: resolveColor(firstTag(f, "color"), theme)
    }));
    const fills: Array<string | undefined> = elements(section(xml, "fills"), "fill").map(f => {
        const pattern = firstTag(f, "patternFill");
        if (pattern) {
            const type = getAttr(pattern, "patternType");
            if (!type || type === "none" || type === "gray125") {
                return undefined;
            }
            return (
                resolveColor(firstTag(f, "fgColor"), theme) ?? resolveColor(firstTag(f, "bgColor"), theme) ?? undefined
            );
        }
        const stop = firstTag(f, "color");
        return stop ? resolveColor(stop, theme) : undefined;
    });
    const borders = elements(section(xml, "borders"), "border").map(b => ({
        left: parseBorderSide(b, "left", theme) ?? parseBorderSide(b, "start", theme),
        right: parseBorderSide(b, "right", theme) ?? parseBorderSide(b, "end", theme),
        top: parseBorderSide(b, "top", theme),
        bottom: parseBorderSide(b, "bottom", theme)
    }));
    const formats: CellFormat[] = elements(section(xml, "cellXfs"), "xf").map(xf => {
        const head = xf.slice(0, xf.indexOf(">") + 1);
        const numFmtId = Number(getAttr(head, "numFmtId") ?? 0) || 0;
        const font = fonts[Number(getAttr(head, "fontId") ?? 0)] ?? {};
        const fill = fills[Number(getAttr(head, "fillId") ?? 0)];
        const border = borders[Number(getAttr(head, "borderId") ?? 0)] ?? {};
        const align = firstTag(xf, "alignment");
        const format: CellFormat = {
            numFmtId,
            numFmt: numFmts.get(numFmtId) ?? BUILTIN_FORMATS[numFmtId],
            ...font,
            fill,
            ...border
        };
        if (align) {
            format.hAlign = getAttr(align, "horizontal");
            format.vAlign = getAttr(align, "vertical");
            const wrap = getAttr(align, "wrapText");
            format.wrap = wrap === "1" || wrap === "true";
            const indent = Number(getAttr(align, "indent") ?? 0);
            if (indent) {
                format.indent = indent;
            }
        }
        return format;
    });
    if (formats.length === 0) {
        formats.push({ numFmtId: 0, fontName: "Calibri", fontSize: 11 });
    }
    return { formats, numFmts };
}

/* ------------------------------------------------------------------ */
/* Append new formats to styles.xml                                    */
/* ------------------------------------------------------------------ */

function rgb(color: string | undefined): string {
    return `FF${(color ?? "#000000").replace("#", "").toUpperCase()}`;
}

function fontXml(f: CellFormat): string {
    return (
        "<font>" +
        (f.bold ? "<b/>" : "") +
        (f.italic ? "<i/>" : "") +
        (f.strike ? "<strike/>" : "") +
        (f.underline ? "<u/>" : "") +
        `<sz val="${f.fontSize ?? 11}"/>` +
        (f.color ? `<color rgb="${rgb(f.color)}"/>` : '<color theme="1"/>') +
        `<name val="${escapeXml(f.fontName ?? "Calibri")}"/>` +
        "</font>"
    );
}

function fillXml(f: CellFormat): string {
    return f.fill
        ? `<fill><patternFill patternType="solid"><fgColor rgb="${rgb(
              f.fill
          )}"/><bgColor indexed="64"/></patternFill></fill>`
        : '<fill><patternFill patternType="none"/></fill>';
}

function sideXml(name: string, side: BorderSide | undefined): string {
    if (!side) {
        return `<${name}/>`;
    }
    return `<${name} style="${side.style}">${
        side.color ? `<color rgb="${rgb(side.color)}"/>` : '<color indexed="64"/>'
    }</${name}>`;
}

function borderXml(f: CellFormat): string {
    return (
        "<border>" +
        sideXml("left", f.left) +
        sideXml("right", f.right) +
        sideXml("top", f.top) +
        sideXml("bottom", f.bottom) +
        "<diagonal/></border>"
    );
}

/** Inserts items at the end of a section and updates its count; creates the section if missing. */
function appendToSection(xml: string, name: string, child: string, items: string[], createBefore: string[]): string {
    if (items.length === 0) {
        return xml;
    }
    const open = new RegExp(`<${name}(\\s[^>]*)?(/?)>`);
    const m = open.exec(xml);
    if (!m) {
        const body = `<${name} count="${items.length}">${items.join("")}</${name}>`;
        for (const before of createBefore) {
            const at = xml.indexOf(`<${before}`);
            if (at >= 0) {
                return xml.slice(0, at) + body + xml.slice(at);
            }
        }
        return xml.replace("</styleSheet>", body + "</styleSheet>");
    }
    const attrs = m[1] ?? "";
    const count = Number(/count="(\d+)"/.exec(attrs)?.[1] ?? NaN);
    if (m[2] === "/") {
        const body = `<${name} count="${items.length}">${items.join("")}</${name}>`;
        return xml.slice(0, m.index) + body + xml.slice(m.index + m[0].length);
    }
    const close = xml.indexOf(`</${name}>`, m.index);
    const existing = Number.isFinite(count)
        ? count
        : elements(xml.slice(xml.indexOf(">", m.index) + 1, close), child).length;
    const newOpen = `<${name}${attrs.replace(/\s*count="\d+"/, "")} count="${existing + items.length}">`;
    return (
        xml.slice(0, m.index) + newOpen + xml.slice(m.index + m[0].length, close) + items.join("") + xml.slice(close)
    );
}

function countOf(xml: string, name: string, child: string): number {
    return elements(section(xml, name), child).length;
}

export const DEFAULT_STYLES_XML =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<fonts count="1"><font><sz val="11"/><color theme="1"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font></fonts>' +
    '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
    '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>' +
    '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
    "</styleSheet>";

/**
 * Appends formats to styles.xml. The first new format becomes cellXfs index `existingFormats`,
 * so cells written with indexes >= existingFormats refer to the new entries.
 */
export function appendFormats(xml: string, formats: CellFormat[]): string {
    if (formats.length === 0) {
        return xml;
    }
    const customFmts = new Map<string, number>();
    let maxId = 163;
    findTags(section(xml, "numFmts"), "numFmt").forEach(tag => {
        const id = Number(getAttr(tag, "numFmtId"));
        const code = getAttr(tag, "formatCode");
        if (code !== undefined) {
            customFmts.set(code, id);
        }
        maxId = Math.max(maxId, id);
    });
    const builtinByCode = new Map<string, number>();
    Object.entries(BUILTIN_FORMATS).forEach(([id, code]) => builtinByCode.set(code, Number(id)));

    const newNumFmts: string[] = [];
    const fonts: string[] = [];
    const fills: string[] = [];
    const borders: string[] = [];
    const fontIndex = new Map<string, number>();
    const fillIndex = new Map<string, number>();
    const borderIndex = new Map<string, number>();
    const fontBase = countOf(xml, "fonts", "font");
    const fillBase = countOf(xml, "fills", "fill");
    const borderBase = countOf(xml, "borders", "border");
    const xfs: string[] = [];

    formats.forEach(f => {
        let numFmtId = f.numFmtId ?? 0;
        if (f.numFmt && f.numFmt !== (BUILTIN_FORMATS[numFmtId] ?? "")) {
            const builtin = builtinByCode.get(f.numFmt);
            if (builtin !== undefined && builtin !== 14 && builtin !== 22) {
                numFmtId = builtin;
            } else if (customFmts.has(f.numFmt)) {
                numFmtId = customFmts.get(f.numFmt)!;
            } else {
                numFmtId = ++maxId;
                customFmts.set(f.numFmt, numFmtId);
                newNumFmts.push(`<numFmt numFmtId="${numFmtId}" formatCode="${escapeXml(f.numFmt)}"/>`);
            }
        }
        const fx = fontXml(f);
        let fontId = fontIndex.get(fx);
        if (fontId === undefined) {
            fontId = fontBase + fonts.length;
            fonts.push(fx);
            fontIndex.set(fx, fontId);
        }
        const fl = fillXml(f);
        let fillId = fillIndex.get(fl);
        if (fillId === undefined) {
            fillId = f.fill ? fillBase + fills.length : 0;
            if (f.fill) {
                fills.push(fl);
            }
            fillIndex.set(fl, fillId);
        }
        const bx = borderXml(f);
        let borderId = borderIndex.get(bx);
        if (borderId === undefined) {
            borderId = borderBase + borders.length;
            borders.push(bx);
            borderIndex.set(bx, borderId);
        }
        const align: string[] = [];
        if (f.hAlign && f.hAlign !== "general") {
            align.push(`horizontal="${f.hAlign}"`);
        }
        if (f.vAlign && f.vAlign !== "bottom") {
            align.push(`vertical="${f.vAlign}"`);
        }
        if (f.wrap) {
            align.push('wrapText="1"');
        }
        if (f.indent) {
            align.push(`indent="${f.indent}"`);
        }
        xfs.push(
            `<xf numFmtId="${numFmtId}" fontId="${fontId}" fillId="${fillId}" borderId="${borderId}" xfId="0"` +
                ` applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">` +
                (align.length ? `<alignment ${align.join(" ")}/>` : "") +
                "</xf>"
        );
    });

    let out = appendToSection(xml, "numFmts", "numFmt", newNumFmts, [
        "fonts",
        "fills",
        "borders",
        "cellStyleXfs",
        "cellXfs"
    ]);
    out = appendToSection(out, "fonts", "font", fonts, ["fills", "borders", "cellStyleXfs", "cellXfs"]);
    out = appendToSection(out, "fills", "fill", fills, ["borders", "cellStyleXfs", "cellXfs"]);
    out = appendToSection(out, "borders", "border", borders, ["cellStyleXfs", "cellXfs"]);
    out = appendToSection(out, "cellXfs", "xf", xfs, ["cellStyles", "dxfs"]);
    return out;
}
