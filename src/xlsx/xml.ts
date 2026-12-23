/** Minimal, allocation-light XML helpers. Workers have no DOMParser, and string scanning is much faster anyway. */

const ENTITY: Record<string, string> = { amp: "&", lt: "<", gt: ">", quot: '"', apos: "'" };

export function unescapeXml(text: string): string {
    if (text.indexOf("&") < 0) {
        return text;
    }
    return text.replace(/&(#x[0-9a-fA-F]+|#[0-9]+|amp|lt|gt|quot|apos);/g, (_, code: string) => {
        if (code[0] === "#") {
            const n = code[1] === "x" ? parseInt(code.slice(2), 16) : parseInt(code.slice(1), 10);
            return Number.isFinite(n) ? String.fromCodePoint(n) : "";
        }
        return ENTITY[code];
    });
}

// eslint-disable-next-line no-control-regex
const INVALID_XML_CHARS = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g;

// eslint-disable-next-line no-control-regex
const NEEDS_ESCAPE = /[&<>"\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/;

export function escapeXml(text: string): string {
    if (!NEEDS_ESCAPE.test(text)) {
        return text;
    }
    return text
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;")
        .replace(INVALID_XML_CHARS, "");
}

/** Reads an attribute value from a single start tag string, e.g. getAttr('<c r="A1" t="s">', "t"). */
export function getAttr(tag: string, name: string): string | undefined {
    let from = 0;
    for (;;) {
        const i = tag.indexOf(name, from);
        if (i < 0) {
            return undefined;
        }
        const before = tag.charCodeAt(i - 1);
        const eq = i + name.length;
        // must be preceded by whitespace and followed by ="
        if ((before === 32 || before === 9 || before === 10 || before === 13) && tag.charCodeAt(eq) === 61) {
            const quote = tag[eq + 1];
            if (quote === '"' || quote === "'") {
                const end = tag.indexOf(quote, eq + 2);
                return end < 0 ? undefined : unescapeXml(tag.slice(eq + 2, end));
            }
        }
        from = i + name.length;
    }
}

/** Collects every <tag ...> start tag (or self-closing tag) with the given name. */
export function findTags(xml: string, name: string, from = 0, to = xml.length): string[] {
    const tags: string[] = [];
    const open = `<${name}`;
    let p = from;
    for (;;) {
        const i = xml.indexOf(open, p);
        if (i < 0 || i >= to) {
            break;
        }
        const next = xml.charCodeAt(i + open.length);
        const end = xml.indexOf(">", i);
        if (end < 0) {
            break;
        }
        if (next === 32 || next === 62 || next === 47 || next === 9 || next === 10 || next === 13) {
            tags.push(xml.slice(i, end + 1));
        }
        p = end + 1;
    }
    return tags;
}

/** Concatenated text of all <t> elements in a fragment (shared/inline strings), skipping phonetic runs. */
export function textOf(fragment: string): string {
    let xml = fragment;
    if (xml.indexOf("<rPh") >= 0) {
        xml = xml.replace(/<rPh[\s\S]*?<\/rPh>/g, "");
    }
    let out = "";
    let p = 0;
    for (;;) {
        const i = xml.indexOf("<t", p);
        if (i < 0) {
            break;
        }
        const c = xml.charCodeAt(i + 2);
        const tagEnd = xml.indexOf(">", i);
        if (tagEnd < 0) {
            break;
        }
        if (c !== 62 && c !== 32 && c !== 47) {
            p = tagEnd + 1; // <tableParts etc.
            continue;
        }
        if (xml.charCodeAt(tagEnd - 1) === 47) {
            p = tagEnd + 1; // <t/>
            continue;
        }
        const close = xml.indexOf("</t>", tagEnd);
        if (close < 0) {
            break;
        }
        out += xml.slice(tagEnd + 1, close);
        p = close + 4;
    }
    return unescapeXml(out);
}

/** "A" -> 0, "Z" -> 25, "AA" -> 26 */
export function colIndexFromRef(ref: string): number {
    let n = 0;
    for (let i = 0; i < ref.length; i++) {
        const c = ref.charCodeAt(i);
        if (c >= 65 && c <= 90) {
            n = n * 26 + (c - 64);
        } else if (c >= 97 && c <= 122) {
            n = n * 26 + (c - 96);
        } else {
            break;
        }
    }
    return n - 1;
}

export function rowIndexFromRef(ref: string): number {
    let i = 0;
    while (i < ref.length && ref.charCodeAt(i) > 57) {
        i++;
    }
    return parseInt(ref.slice(i), 10) - 1;
}

const LETTERS: string[] = [];

/** 0 -> "A", 26 -> "AA" */
export function colName(index: number): string {
    if (index < LETTERS.length && LETTERS[index]) {
        return LETTERS[index];
    }
    let n = index + 1;
    let s = "";
    while (n > 0) {
        const m = (n - 1) % 26;
        s = String.fromCharCode(65 + m) + s;
        n = Math.floor((n - 1) / 26);
    }
    if (index < 16384) {
        LETTERS[index] = s;
    }
    return s;
}
