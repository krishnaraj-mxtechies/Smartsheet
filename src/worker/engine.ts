import type { Unzipped } from "fflate";
import { serialToDate } from "../xlsx/dates";
import { emptyWorkbook, isCsvName, readCsv, readXlsx } from "../xlsx/reader";
import { CellValue, K_BOOL, K_DATE, K_EMPTY, K_ERR, K_NUM, K_STR, ParsedWorkbook, SaveRequest } from "../xlsx/types";
import { SpellChecker } from "./spell";
import { createXlsx, writeCsv, writeNewXlsx, writePatchedXlsx } from "../xlsx/writer";

/** Plain table, used by data source mode imports. */
export interface PlainTable {
    sheetName: string;
    headers: string[];
    rows: Array<Array<string | number | boolean | Date | null>>;
}

export interface PlainSheet {
    name: string;
    header: boolean;
    colWidths?: number[];
    lists?: Array<string[] | undefined>;
    rows: CellValue[][];
}

export type EngineRequest =
    | { type: "ping" }
    | { type: "open"; bytes: ArrayBuffer; fileName: string }
    | { type: "new"; fileName: string }
    | { type: "save"; save: SaveRequest; format: "xlsx" | "csv" }
    | { type: "spellInit"; affUrl: string; dicUrl: string }
    | { type: "spellCheck"; words: string[] }
    | { type: "spellSuggest"; word: string }
    | { type: "adopt" }
    | { type: "create"; sheets: PlainSheet[] }
    | { type: "table"; bytes: ArrayBuffer; fileName: string };

export interface EngineResult {
    workbook?: ParsedWorkbook;
    bytes?: Uint8Array;
    table?: PlainTable;
    words?: string[];
}

function transferList(result: EngineResult): Transferable[] {
    return result.bytes ? [result.bytes.buffer as ArrayBuffer] : [];
}

/**
 * Keeps the parsed workbook and the original package. It runs inside a Web Worker, so parsing
 * and writing large files never block the page; it can also run on the main thread as a fallback.
 */
export class SheetEngine {
    private workbook?: ParsedWorkbook;
    private files?: Unzipped;
    private lastSaved?: { bytes: Uint8Array; format: "xlsx" | "csv" };
    private readonly spell = new SpellChecker();

    async handle(req: EngineRequest): Promise<{ result: EngineResult; transfer: Transferable[] }> {
        const result = await this.run(req);
        return { result, transfer: transferList(result) };
    }

    private async open(bytes: Uint8Array, fileName: string): Promise<ParsedWorkbook> {
        if (isCsvName(fileName)) {
            this.files = undefined;
            this.workbook = readCsv(new TextDecoder().decode(bytes), fileName);
        } else {
            const read = await readXlsx(bytes, fileName);
            this.files = read.files;
            this.workbook = read.workbook;
        }
        return this.workbook;
    }

    private async run(req: EngineRequest): Promise<EngineResult> {
        switch (req.type) {
            case "ping":
                return {};
            case "open":
                return { workbook: await this.open(new Uint8Array(req.bytes), req.fileName) };
            case "new":
                this.files = undefined;
                this.workbook = emptyWorkbook(req.fileName);
                return { workbook: this.workbook };
            case "save": {
                const wb = this.workbook;
                if (!wb) {
                    throw new Error("No workbook is open.");
                }
                let bytes: Uint8Array;
                if (req.format === "csv") {
                    const snap = req.save.snapshots[0];
                    bytes = new TextEncoder().encode(writeCsv(wb, snap));
                } else if (this.files && wb.format === "xlsx") {
                    bytes = await writePatchedXlsx(this.files, wb, req.save);
                } else {
                    bytes = await writeNewXlsx(wb, req.save);
                }
                this.lastSaved = { bytes, format: req.format };
                // hand out a copy; the original stays here for "adopt"
                return { bytes: bytes.slice() };
            }
            case "adopt": {
                if (!this.lastSaved || !this.workbook) {
                    throw new Error("Nothing was saved.");
                }
                const name =
                    this.workbook.fileName.replace(/\.[^.]+$/, "") +
                    (this.lastSaved.format === "csv" ? ".csv" : ".xlsx");
                const workbook = await this.open(this.lastSaved.bytes, name);
                this.lastSaved = undefined;
                return { workbook };
            }
            case "create":
                return {
                    bytes: await createXlsx(
                        req.sheets.map(sheet => ({
                            name: sheet.name,
                            header: sheet.header,
                            colWidths: sheet.colWidths,
                            lists: sheet.lists,
                            rowCount: sheet.rows.length,
                            colCount: sheet.rows.reduce((m, r) => Math.max(m, r.length), 0),
                            getCell: (r, c) => sheet.rows[r][c] ?? { k: K_EMPTY }
                        }))
                    )
                };
            case "spellInit":
                await this.spell.init(req.affUrl, req.dicUrl);
                return {};
            case "spellCheck":
                return { words: this.spell.misspelled(req.words) };
            case "spellSuggest":
                return { words: this.spell.suggest(req.word) };
            case "table":
                return { table: await this.table(new Uint8Array(req.bytes), req.fileName) };
            default:
                throw new Error("Unknown request");
        }
    }

    /** First visible sheet as header + rows of plain values (does not replace the open workbook). */
    private async table(bytes: Uint8Array, fileName: string): Promise<PlainTable> {
        const wb = isCsvName(fileName)
            ? readCsv(new TextDecoder().decode(bytes), fileName)
            : (await readXlsx(bytes, fileName)).workbook;
        const sheet = wb.sheets.find(s => !s.hidden) ?? wb.sheets[0];
        const value = (r: number, c: number): string | number | boolean | Date | null => {
            const col = sheet.columns[c];
            if (!col) {
                return null;
            }
            switch (col.kinds[r]) {
                case K_NUM:
                    return col.nums[r];
                case K_DATE:
                    return serialToDate(col.nums[r], wb.date1904);
                case K_BOOL:
                    return col.nums[r] === 1;
                case K_STR:
                case K_ERR:
                    return wb.strings[col.strs[r]];
                default:
                    return null;
            }
        };
        const headers: string[] = [];
        for (let c = 0; c < sheet.colCount; c++) {
            const v = value(0, c);
            headers.push(v === null ? "" : String(v).trim());
        }
        const rows: PlainTable["rows"] = [];
        for (let r = 1; r < sheet.rowCount; r++) {
            const row: PlainTable["rows"][number] = [];
            for (let c = 0; c < sheet.colCount; c++) {
                row.push(value(r, c));
            }
            rows.push(row);
        }
        return { sheetName: sheet.name, headers, rows };
    }
}
