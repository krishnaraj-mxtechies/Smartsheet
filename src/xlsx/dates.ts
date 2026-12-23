/** Excel date serials <-> JS dates (UTC based, so no time-zone drift). */

const MS_PER_DAY = 86400000;
// 1899-12-30: serial 0 in the 1900 system once Excel's fake 1900-02-29 is accounted for
const EPOCH_1900 = Date.UTC(1899, 11, 30);
const EPOCH_1904 = Date.UTC(1904, 0, 1);

export function serialToDate(serial: number, date1904 = false): Date {
    if (date1904) {
        return new Date(EPOCH_1904 + Math.round(serial * MS_PER_DAY));
    }
    // serials 1..59 are before the fake leap day
    const adjusted = serial < 60 ? serial + 1 : serial;
    return new Date(EPOCH_1900 + Math.round(adjusted * MS_PER_DAY));
}

export function dateToSerial(date: Date, date1904 = false): number {
    if (date1904) {
        return (date.getTime() - EPOCH_1904) / MS_PER_DAY;
    }
    const serial = (date.getTime() - EPOCH_1900) / MS_PER_DAY;
    return serial < 61 ? serial - 1 : serial;
}

function pad(n: number): string {
    return n < 10 ? `0${n}` : String(n);
}

export function formatSerial(serial: number, date1904 = false): string {
    const d = serialToDate(serial, date1904);
    if (Number.isNaN(d.getTime())) {
        return String(serial);
    }
    const date = `${d.getUTCFullYear()}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())}`;
    const hasTime = Math.abs(serial - Math.floor(serial)) > 1e-9;
    if (!hasTime) {
        return date;
    }
    const time = `${pad(d.getUTCHours())}:${pad(d.getUTCMinutes())}`;
    return d.getUTCSeconds() ? `${date} ${time}:${pad(d.getUTCSeconds())}` : `${date} ${time}`;
}

const ISO_DATE = /^(\d{4})-(\d{1,2})-(\d{1,2})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?$/;

/** Parses yyyy-mm-dd[ hh:mm[:ss]] into an Excel serial, or undefined. */
export function parseIsoToSerial(text: string, date1904 = false): number | undefined {
    const m = ISO_DATE.exec(text.trim());
    if (!m) {
        return undefined;
    }
    const [, y, mo, d, h = "0", mi = "0", s = "0"] = m;
    const ms = Date.UTC(+y, +mo - 1, +d, +h, +mi, +s);
    const check = new Date(ms);
    if (check.getUTCMonth() !== +mo - 1 || check.getUTCDate() !== +d) {
        return undefined;
    }
    return dateToSerial(check, date1904);
}

const BUILTIN_DATE_FORMATS = new Set([14, 15, 16, 17, 18, 19, 20, 21, 22, 27, 30, 36, 45, 46, 47, 50, 57]);

/** Whether a number format shows dates or times. */
export function isDateFormat(numFmtId: number, formatCode?: string): boolean {
    if (BUILTIN_DATE_FORMATS.has(numFmtId)) {
        return true;
    }
    if (!formatCode) {
        return false;
    }
    // drop quoted text, escaped chars and [color]/[$-locale] sections, keep elapsed-time [h]
    const code = formatCode
        .replace(/"[^"]*"/g, "")
        .replace(/\\./g, "")
        .replace(/\[(?![hms]+\])[^\]]*\]/gi, "")
        .split(";")[0];
    return /[dmyhs]/i.test(code) && !/^[#0.,%\s]*$/.test(code);
}
