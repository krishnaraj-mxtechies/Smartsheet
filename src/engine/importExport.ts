import Papa from "papaparse";
import type { ObjectItem } from "mendix";
import type { MxValue, SheetColumn } from "./types";
import type { SheetEngineClient } from "../worker/client";
import { dateToSerial } from "../xlsx/dates";
import { CellValue, K_BOOL, K_DATE, K_EMPTY, K_NUM, K_STR } from "../xlsx/types";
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

function toCell(value: string | number | boolean | Date | null): CellValue {
    if (value === null || value === undefined || value === "") {
        return { k: K_EMPTY };
    }
    if (value instanceof Date) {
        // Excel has no time zones: store the local wall-clock time
        const wall = new Date(
            Date.UTC(
                value.getFullYear(),
                value.getMonth(),
                value.getDate(),
                value.getHours(),
                value.getMinutes(),
                value.getSeconds()
            )
        );
        return { k: K_DATE, n: dateToSerial(wall) };
    }
    if (typeof value === "number") {
        return Number.isFinite(value) ? { k: K_NUM, n: value } : { k: K_EMPTY };
    }
    if (typeof value === "boolean") {
        return { k: K_BOOL, n: value ? 1 : 0 };
    }
    return { k: K_STR, s: value };
}

/** Writes the rows as .xlsx in the sheet engine (Web Worker), with header, widths and drop-down lists. */
export async function exportExcel(source: ExportSource, fileName: string, client: SheetEngineClient): Promise<void> {
    const cols = exportColumns(source);
    const rows: CellValue[][] = [cols.map(col => ({ k: K_STR, s: col.title } as CellValue))];
    source.items.forEach(item => rows.push(cols.map(col => toCell(toExcel(col, source.valueOf(item, col))))));
    const lists = cols.map(col => {
        if (col.kind === "enum") {
            return col.options.map(o => o.caption.replace(/"/g, "'"));
        }
        return col.kind === "boolean" ? ["TRUE", "FALSE"] : undefined;
    });
    const { bytes } = await client.call({
        type: "create",
        sheets: [
            {
                name: safeFileName(source.sheetName).slice(0, 31),
                header: true,
                colWidths: cols.map(col => Math.max(10, Math.round(col.width / 7))),
                lists,
                rows
            }
        ]
    });
    downloadBlob(
        new Blob([bytes as BlobPart], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }),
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

/** Reads the first visible sheet of an .xlsx or .csv file in the sheet engine (Web Worker). */
export async function readSpreadsheetFile(file: File, client: SheetEngineClient): Promise<ParsedFile> {
    const name = file.name.toLowerCase();
    if (!/\.(xlsx|xlsm|csv|txt)$/.test(name) && file.type !== "text/csv") {
        throw new Error("Unsupported file type. Use an .xlsx or .csv file.");
    }
    const { table } = await client.call({ type: "table", bytes: await file.arrayBuffer(), fileName: file.name });
    const rows = (table?.rows ?? []).filter(r => !isEmptyRow(r));
    return { fileName: file.name, headers: table?.headers ?? [], rows };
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
