import ExcelJS from "exceljs";
import Papa from "papaparse";
import type { ObjectItem } from "mendix";
import type { MxValue, SheetColumn } from "./types";
import { formatValue, parseCell, toExcel, toJson, valuesEqual } from "./valueCodec";

/* ------------------------------------------------------------------ */
/* Export                                                              */
/* ------------------------------------------------------------------ */

export interface ExportSource {
    columns: SheetColumn[];
    /** Optional key column, written first when it is not one of the columns. */
    keyColumn?: SheetColumn;
    items: ObjectItem[];
    valueOf: (item: ObjectItem, column: SheetColumn) => MxValue;
    sheetName: string;
}

function exportColumns(source: ExportSource): SheetColumn[] {
    const { columns, keyColumn } = source;
    if (keyColumn && !columns.some(c => c.attribute.id === keyColumn.attribute.id)) {
        return [keyColumn, ...columns];
    }
    return columns;
}

function safeFileName(name: string): string {
    return (name || "SmartSheet").replace(/[\\/:*?"<>|]+/g, "_").trim() || "SmartSheet";
}

export function downloadBlob(blob: Blob, fileName: string): void {
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = fileName;
    link.style.display = "none";
    document.body.appendChild(link);
    link.click();
    window.setTimeout(() => {
        document.body.removeChild(link);
        URL.revokeObjectURL(url);
    }, 0);
}

export function exportCsv(source: ExportSource, fileName: string): void {
    const cols = exportColumns(source);
    const data = source.items.map(item => cols.map(col => formatValue(col, source.valueOf(item, col))));
    const csv = Papa.unparse({ fields: cols.map(c => c.title), data });
    // BOM so Excel opens UTF-8 correctly
    downloadBlob(new Blob(["\ufeff" + csv], { type: "text/csv;charset=utf-8" }), `${safeFileName(fileName)}.csv`);
}

function excelNumberFormat(column: SheetColumn): string | undefined {
    if (column.kind === "date") {
        return "yyyy-mm-dd hh:mm";
    }
    if (column.kind === "number") {
        return column.attribute.type === "Decimal" ? "#,##0.00########" : "0";
    }
    return undefined;
}

export async function exportExcel(source: ExportSource, fileName: string): Promise<void> {
    const cols = exportColumns(source);
    const workbook = new ExcelJS.Workbook();
    workbook.creator = "MX SmartSheet";
    workbook.created = new Date();
    const sheet = workbook.addWorksheet(safeFileName(source.sheetName).slice(0, 31), {
        views: [{ state: "frozen", ySplit: 1 }]
    });

    sheet.columns = cols.map(col => ({
        header: col.title,
        key: col.id,
        width: Math.max(10, Math.round(col.width / 7)),
        style: excelNumberFormat(col) ? { numFmt: excelNumberFormat(col) } : {}
    }));

    source.items.forEach(item => {
        sheet.addRow(cols.map(col => toExcel(col, source.valueOf(item, col))));
    });

    const header = sheet.getRow(1);
    header.font = { bold: true, color: { argb: "FFFFFFFF" } };
    header.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF264AE5" } };
    header.alignment = { vertical: "middle" };
    sheet.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: cols.length } };

    // Drop-down lists for enumeration and boolean columns, so the file can be edited and re-imported safely
    const lastRow = source.items.length + 1 + 200;
    cols.forEach((col, i) => {
        let list: string[] | undefined;
        if (col.kind === "enum") {
            list = col.options.map(o => o.caption.replace(/"/g, "'"));
        } else if (col.kind === "boolean") {
            list = ["TRUE", "FALSE"];
        }
        const formula = list ? `"${list.join(",")}"` : undefined;
        if (!formula || formula.length > 255) {
            return;
        }
        for (let r = 2; r <= lastRow; r++) {
            sheet.getCell(r, i + 1).dataValidation = {
                type: "list",
                allowBlank: true,
                formulae: [formula],
                showErrorMessage: true,
                errorTitle: col.title,
                error: `Choose one of: ${list!.join(", ")}`
            };
        }
    });

    const buffer = await workbook.xlsx.writeBuffer();
    downloadBlob(
        new Blob([buffer], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }),
        `${safeFileName(fileName)}.xlsx`
    );
}

/* ------------------------------------------------------------------ */
/* Import: reading files                                               */
/* ------------------------------------------------------------------ */

export interface ParsedFile {
    fileName: string;
    headers: string[];
    rows: unknown[][];
}

function isEmptyRow(row: unknown[]): boolean {
    return row.every(v => v === null || v === undefined || (typeof v === "string" && v.trim() === ""));
}

async function readCsv(file: File): Promise<ParsedFile> {
    const text = (await file.text()).replace(/^\ufeff/, "");
    const result = Papa.parse<string[]>(text, { skipEmptyLines: "greedy" });
    if (result.errors.length > 0 && result.data.length === 0) {
        throw new Error(result.errors[0].message);
    }
    const [headers = [], ...rows] = result.data;
    return { fileName: file.name, headers: headers.map(h => String(h).trim()), rows };
}

async function readExcel(file: File): Promise<ParsedFile> {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(await file.arrayBuffer());
    const sheet = workbook.worksheets.find(ws => ws.actualRowCount > 0);
    if (!sheet) {
        return { fileName: file.name, headers: [], rows: [] };
    }
    const all: unknown[][] = [];
    sheet.eachRow({ includeEmpty: false }, row => {
        const values: unknown[] = [];
        for (let c = 1; c <= sheet.columnCount; c++) {
            values.push(row.getCell(c).value);
        }
        all.push(values);
    });
    const [headerRow = [], ...rows] = all.filter(r => !isEmptyRow(r));
    const headers = headerRow.map(h => {
        if (h && typeof h === "object" && "richText" in (h as object)) {
            return (h as { richText: Array<{ text: string }> }).richText
                .map(r => r.text)
                .join("")
                .trim();
        }
        return h === null || h === undefined ? "" : String(h).trim();
    });
    return { fileName: file.name, headers, rows };
}

export async function readSpreadsheetFile(file: File): Promise<ParsedFile> {
    const name = file.name.toLowerCase();
    if (name.endsWith(".csv") || name.endsWith(".txt") || file.type === "text/csv") {
        return readCsv(file);
    }
    if (name.endsWith(".xlsx")) {
        return readExcel(file);
    }
    throw new Error("Unsupported file type. Use an .xlsx or .csv file.");
}

/* ------------------------------------------------------------------ */
/* Import: reconciliation                                              */
/* ------------------------------------------------------------------ */

export interface ImportChange {
    item: ObjectItem;
    rowLabel: string;
    column: SheetColumn;
    before: MxValue;
    after: MxValue;
}

export interface ImportIssue {
    fileRow: number;
    column: string;
    message: string;
}

export interface ImportPlan {
    fileName: string;
    matchMode: "key" | "order";
    mappedColumns: SheetColumn[];
    readOnlyColumns: SheetColumn[];
    ignoredHeaders: string[];
    changes: ImportChange[];
    issues: ImportIssue[];
    matchedRows: number;
    unchangedRows: number;
    duplicateKeys: string[];
    /** Rows that match no existing object, keyed by column header. */
    unmatched: Array<Record<string, string | number | boolean | null>>;
    totalRows: number;
}

export interface ReconcileInput {
    file: ParsedFile;
    columns: SheetColumn[];
    keyColumn?: SheetColumn;
    items: ObjectItem[];
    valueOf: (item: ObjectItem, column: SheetColumn) => MxValue;
}

function headerKey(text: string): string {
    return text.trim().toLowerCase().replace(/\s+/g, " ");
}

function keyString(value: MxValue): string {
    const json = toJson(value);
    return json === null ? "" : String(json).trim();
}

/**
 * Compares a parsed file with the objects in the sheet and produces a plan of changes,
 * without modifying anything. Columns are matched by header, rows by key (or by order).
 */
export function reconcile({ file, columns, keyColumn, items, valueOf }: ReconcileInput): ImportPlan {
    const byHeader = new Map<string, SheetColumn>();
    columns.forEach(col => byHeader.set(headerKey(col.title), col));
    if (keyColumn && !byHeader.has(headerKey(keyColumn.title))) {
        byHeader.set(headerKey(keyColumn.title), keyColumn);
    }

    const mapping: Array<{ fileIndex: number; column: SheetColumn }> = [];
    const ignoredHeaders: string[] = [];
    file.headers.forEach((header, fileIndex) => {
        const column = byHeader.get(headerKey(header));
        if (column && !mapping.some(m => m.column === column)) {
            mapping.push({ fileIndex, column });
        } else if (header) {
            ignoredHeaders.push(header);
        }
    });

    const keyMapping = keyColumn ? mapping.find(m => m.column.attribute.id === keyColumn.attribute.id) : undefined;
    const matchMode: ImportPlan["matchMode"] = keyMapping ? "key" : "order";
    const valueColumns = mapping.filter(m => m !== keyMapping);
    const writable = valueColumns.filter(m => m.column.editable);
    const readOnlyColumns = valueColumns.filter(m => !m.column.editable).map(m => m.column);

    const itemsByKey = new Map<string, ObjectItem>();
    if (keyMapping && keyColumn) {
        items.forEach(item => {
            const k = keyString(valueOf(item, keyColumn));
            if (k) {
                itemsByKey.set(k, item);
            }
        });
    }

    const plan: ImportPlan = {
        fileName: file.fileName,
        matchMode,
        mappedColumns: mapping.map(m => m.column),
        readOnlyColumns,
        ignoredHeaders,
        changes: [],
        issues: [],
        matchedRows: 0,
        unchangedRows: 0,
        duplicateKeys: [],
        unmatched: [],
        totalRows: 0
    };

    const seenKeys = new Set<string>();

    file.rows.forEach((row, rowIndex) => {
        if (isEmptyRow(row)) {
            return;
        }
        plan.totalRows++;
        const fileRow = rowIndex + 2; // 1-based, after header

        let item: ObjectItem | undefined;
        let rowLabel = `Row ${rowIndex + 1}`;
        if (keyMapping && keyColumn) {
            const parsedKey = parseCell(keyColumn, row[keyMapping.fileIndex]);
            const k = parsedKey.ok ? keyString(parsedKey.value) : String(row[keyMapping.fileIndex] ?? "").trim();
            rowLabel = k || rowLabel;
            if (k && seenKeys.has(k)) {
                plan.duplicateKeys.push(k);
                plan.issues.push({ fileRow, column: keyColumn.title, message: `Duplicate key "${k}" – row skipped` });
                return;
            }
            seenKeys.add(k);
            item = k ? itemsByKey.get(k) : undefined;
        } else {
            item = items[rowIndex];
        }

        if (!item) {
            const record: Record<string, string | number | boolean | null> = {};
            mapping.forEach(m => {
                const parsed = parseCell(m.column, row[m.fileIndex]);
                record[m.column.title] = parsed.ok ? toJson(parsed.value) : String(row[m.fileIndex] ?? "");
            });
            plan.unmatched.push(record);
            return;
        }

        plan.matchedRows++;
        let changed = false;
        writable.forEach(m => {
            const parsed = parseCell(m.column, row[m.fileIndex]);
            if (!parsed.ok) {
                plan.issues.push({ fileRow, column: m.column.title, message: parsed.error });
                return;
            }
            const validation = m.column.validate(parsed.value);
            if (validation) {
                plan.issues.push({ fileRow, column: m.column.title, message: validation });
                return;
            }
            const before = valueOf(item!, m.column);
            if (!valuesEqual(before, parsed.value)) {
                changed = true;
                plan.changes.push({ item: item!, rowLabel, column: m.column, before, after: parsed.value });
            }
        });
        if (!changed) {
            plan.unchangedRows++;
        }
    });

    return plan;
}
