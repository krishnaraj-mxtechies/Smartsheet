import { Big } from "big.js";
import equal from "fast-deep-equal";
import type { ListAttributeValue } from "mendix";
import type { ColumnKind, MxValue, ParseOutcome, SheetColumn } from "./types";

type AnyFormatter = {
    format: (value?: unknown) => string;
    parse: (value: string) => { valid: boolean; value?: unknown };
};

const TRUE_WORDS = new Set(["true", "yes", "y", "1", "x", "✓", "on", "ja", "oui", "si", "sí"]);
const FALSE_WORDS = new Set(["false", "no", "n", "0", "", "off", "nee", "non", "nein"]);

export function kindOf(attribute: ListAttributeValue): ColumnKind {
    switch (attribute.type) {
        case "Integer":
        case "Long":
        case "Decimal":
        case "AutoNumber":
            return "number";
        case "Boolean":
            return "boolean";
        case "DateTime":
            return "date";
        case "Enum":
            return "enum";
        default:
            return "text";
    }
}

/** Attribute types the sheet can never write to, whatever the configuration says. */
export function isWritableType(attribute: ListAttributeValue): boolean {
    return attribute.type !== "AutoNumber";
}

function formatter(attribute: ListAttributeValue): AnyFormatter {
    return attribute.formatter as unknown as AnyFormatter;
}

/** Display text for a value, using the Mendix formatter (locale aware). */
export function formatValue(column: SheetColumn, value: MxValue): string {
    if (value === undefined || value === null) {
        return "";
    }
    switch (column.kind) {
        case "boolean":
            return value ? "true" : "false";
        case "enum": {
            const option = column.options.find(o => o.value === value);
            return option ? option.caption : String(value);
        }
        case "text":
            return String(value);
        default:
            try {
                return formatter(column.attribute).format(value);
            } catch {
                return String(value);
            }
    }
}

function parseNumber(column: SheetColumn, text: string): ParseOutcome {
    const result = formatter(column.attribute).parse(text);
    let value: Big | undefined;
    if (result.valid && result.value !== undefined) {
        value = result.value as Big;
    } else {
        // Fall back to culture-neutral notation (e.g. CSV written by another system): 1234.56 or 1,234.56
        const plain = text.replace(/[\s\u00a0]/g, "").replace(/,(?=\d{3}(\D|$))/g, "");
        try {
            value = new Big(plain);
        } catch {
            return { ok: false, error: `"${text}" is not a valid number` };
        }
    }
    if ((column.attribute.type === "Integer" || column.attribute.type === "Long") && !value.round(0).eq(value)) {
        return { ok: false, error: `"${text}" must be a whole number` };
    }
    if (column.attribute.type === "Integer" && (value.gt(2147483647) || value.lt(-2147483648))) {
        return { ok: false, error: `"${text}" is out of range for an Integer` };
    }
    return { ok: true, value };
}

function parseDate(column: SheetColumn, text: string): ParseOutcome {
    const result = formatter(column.attribute).parse(text);
    if (result.valid && result.value instanceof Date) {
        return { ok: true, value: result.value };
    }
    // ISO 8601 and other formats the browser understands
    const iso = Date.parse(text);
    if (!Number.isNaN(iso)) {
        return { ok: true, value: new Date(iso) };
    }
    return { ok: false, error: `"${text}" is not a valid date` };
}

function parseEnum(column: SheetColumn, text: string): ParseOutcome {
    const needle = text.trim().toLowerCase();
    const option =
        column.options.find(o => o.value.toLowerCase() === needle) ??
        column.options.find(o => o.caption.toLowerCase() === needle);
    if (!option) {
        const allowed = column.options.map(o => o.caption).join(", ");
        return { ok: false, error: `"${text}" is not one of: ${allowed}` };
    }
    return { ok: true, value: option.value };
}

/** Parses user-entered or pasted text into a Mendix value for the column. */
export function parseText(column: SheetColumn, input: string): ParseOutcome {
    const text = input.trim();
    if (column.kind === "boolean") {
        const lower = text.toLowerCase();
        if (TRUE_WORDS.has(lower)) {
            return { ok: true, value: true };
        }
        if (FALSE_WORDS.has(lower)) {
            return { ok: true, value: false };
        }
        return { ok: false, error: `"${text}" is not a valid yes/no value` };
    }
    if (text === "") {
        return { ok: true, value: undefined };
    }
    switch (column.kind) {
        case "number":
            return parseNumber(column, text);
        case "date":
            return parseDate(column, text);
        case "enum":
            return parseEnum(column, text);
        default:
            // Keep inner whitespace and line breaks, as typed
            return { ok: true, value: input };
    }
}

/** Converts a raw spreadsheet cell (ExcelJS value, or text from CSV) into a Mendix value. */
export function parseCell(column: SheetColumn, raw: unknown): ParseOutcome {
    if (raw === null || raw === undefined) {
        return column.kind === "boolean" ? { ok: true, value: false } : { ok: true, value: undefined };
    }
    if (typeof raw === "number") {
        if (column.kind === "number") {
            return parseNumber(column, String(raw));
        }
        if (column.kind === "boolean") {
            return { ok: true, value: raw !== 0 };
        }
        return parseText(column, String(raw));
    }
    if (typeof raw === "boolean") {
        return column.kind === "boolean" ? { ok: true, value: raw } : parseText(column, String(raw));
    }
    if (raw instanceof Date) {
        if (column.kind === "date") {
            return { ok: true, value: raw };
        }
        return parseText(column, raw.toISOString());
    }
    if (typeof raw === "object") {
        // ExcelJS rich text, hyperlinks and formulas
        const obj = raw as { richText?: Array<{ text: string }>; text?: string; result?: unknown };
        if (Array.isArray(obj.richText)) {
            return parseText(column, obj.richText.map(r => r.text).join(""));
        }
        if (obj.result !== undefined) {
            return parseCell(column, obj.result);
        }
        if (typeof obj.text === "string") {
            return parseText(column, obj.text);
        }
    }
    return parseText(column, String(raw));
}

/** Comparable representation of a value. */
export function normalize(value: MxValue): string | number | boolean | null {
    if (value === undefined || value === null) {
        return null;
    }
    if (value instanceof Date) {
        return value.getTime();
    }
    if (value instanceof Big) {
        return `N:${value.toString()}`;
    }
    if (typeof value === "object" && "toFixed" in (value as object)) {
        // Big instance from another big.js copy
        return `N:${String(value)}`;
    }
    return value as string | boolean;
}

export function valuesEqual(a: MxValue, b: MxValue): boolean {
    return equal(normalize(a), normalize(b));
}

/** JSON-friendly representation (keeps decimal precision as string, dates as ISO). */
export function toJson(value: MxValue): string | number | boolean | null {
    if (value === undefined || value === null) {
        return null;
    }
    if (value instanceof Date) {
        return value.toISOString();
    }
    if (typeof value === "object") {
        return String(value);
    }
    return value;
}

/** Value for an Excel cell (numbers stay numbers, dates stay dates). */
export function toExcel(column: SheetColumn, value: MxValue): string | number | boolean | Date | null {
    if (value === undefined || value === null) {
        return null;
    }
    switch (column.kind) {
        case "number":
            return Number(String(value));
        case "boolean":
            return Boolean(value);
        case "date":
            return value as Date;
        case "enum":
            return formatValue(column, value);
        default:
            return String(value);
    }
}
