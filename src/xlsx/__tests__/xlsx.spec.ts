import ExcelJS from "exceljs";
import { unzipSync, strFromU8 } from "fflate";
import { readCsv, readXlsx } from "../reader";
import { createXlsx, identitySnapshot, writeCsv, writePatchedXlsx } from "../writer";
import { formatSerial, parseIsoToSerial, serialToDate } from "../dates";
import { K_BOOL, K_DATE, K_EMPTY, K_NUM, K_STR, ParsedSheet, ParsedWorkbook, SheetSnapshot } from "../types";

function cell(wb: ParsedWorkbook, sheet: ParsedSheet, r: number, c: number): unknown {
    const col = sheet.columns[c];
    if (!col) {
        return undefined;
    }
    switch (col.kinds[r]) {
        case K_EMPTY:
            return undefined;
        case K_STR:
            return wb.strings[col.strs[r]];
        case K_BOOL:
            return col.nums[r] === 1;
        case K_DATE:
            return formatSerial(col.nums[r], wb.date1904);
        default:
            return col.nums[r];
    }
}

async function excelJsFixture(): Promise<Uint8Array> {
    const workbook = new ExcelJS.Workbook();
    const ws = workbook.addWorksheet("Products");
    ws.columns = [
        { header: "Code", key: "code", width: 12 },
        { header: "Name", key: "name", width: 30 },
        { header: "Price", key: "price", width: 10 },
        { header: "Active", key: "active" },
        { header: "Since", key: "since", style: { numFmt: "yyyy-mm-dd" } },
        { header: "Total", key: "total" }
    ];
    ws.addRow({
        code: "P-1",
        name: "Apple & <Pear>",
        price: 1.25,
        active: true,
        since: new Date(Date.UTC(2024, 0, 15))
    });
    ws.addRow({
        code: "P-2",
        name: "Ünïcödé “quotes”",
        price: 3,
        active: false,
        since: new Date(Date.UTC(2025, 11, 31))
    });
    ws.getCell("F2").value = { formula: "C2*2", result: 2.5 };
    ws.getCell("F3").value = { formula: "C3*2", result: 6 };
    ws.getCell("B4").value = { richText: [{ text: "Rich " }, { font: { bold: true }, text: "text" }] };
    ws.mergeCells("A6:B6");
    ws.getCell("A6").value = "merged";
    const second = workbook.addWorksheet("Notes");
    second.getCell("A1").value = "keep me";
    return new Uint8Array(await workbook.xlsx.writeBuffer());
}

describe("dates", () => {
    it("converts Excel serials both ways", () => {
        expect(formatSerial(45306)).toBe("2024-01-15");
        expect(formatSerial(45306.5)).toBe("2024-01-15 12:00");
        expect(parseIsoToSerial("2024-01-15")).toBe(45306);
        expect(serialToDate(1).toISOString().slice(0, 10)).toBe("1900-01-01");
        expect(parseIsoToSerial("2024-02-30")).toBeUndefined();
    });
});

describe("readXlsx", () => {
    it("reads a workbook written by ExcelJS: shared strings, rich text, dates, booleans, formulas", async () => {
        const { workbook } = await readXlsx(await excelJsFixture(), "products.xlsx");
        expect(workbook.sheets.map(s => s.name)).toEqual(["Products", "Notes"]);
        const s = workbook.sheets[0];
        expect(s.rowCount).toBe(6);
        expect(s.colCount).toBe(6);
        expect([0, 1, 2, 3, 4, 5].map(c => cell(workbook, s, 0, c))).toEqual([
            "Code",
            "Name",
            "Price",
            "Active",
            "Since",
            "Total"
        ]);
        expect(cell(workbook, s, 1, 1)).toBe("Apple & <Pear>");
        expect(cell(workbook, s, 2, 1)).toBe("Ünïcödé “quotes”");
        expect(cell(workbook, s, 1, 2)).toBe(1.25);
        expect(cell(workbook, s, 1, 3)).toBe(true);
        expect(cell(workbook, s, 2, 3)).toBe(false);
        expect(cell(workbook, s, 1, 4)).toBe("2024-01-15");
        expect(cell(workbook, s, 1, 5)).toBe(2.5);
        expect(cell(workbook, s, 3, 1)).toBe("Rich text");
        expect(s.formulas.map(f => f[2])).toEqual(["<f>C2*2</f>", "<f>C3*2</f>"]);
        expect(s.colWidths[1]).toBe(30);
    });

    it("rejects files that are not xlsx", async () => {
        await expect(readXlsx(new Uint8Array([1, 2, 3]), "old.xls")).rejects.toThrow(/not a valid .xlsx/);
    });
});

describe("writePatchedXlsx", () => {
    it("edits cells while keeping formulas, merges, other sheets and styles; Excel tooling can read it back", async () => {
        const { workbook, files } = await readXlsx(await excelJsFixture(), "products.xlsx");
        const snap: SheetSnapshot = {
            ...identitySnapshot(workbook.sheets[0], 0),
            edits: [
                [1, 1, K_STR, 0, "Green apple"],
                [2, 2, K_NUM, 4.5, null],
                [6, 0, K_STR, 0, "P-3"] // appended row
            ]
        };
        snap.order = Int32Array.from([0, 1, 2, 3, 4, 5, 6]);
        const bytes = await writePatchedXlsx(files, workbook, [snap]);

        // our reader
        const again = (await readXlsx(bytes, "x.xlsx")).workbook;
        const s = again.sheets[0];
        expect(cell(again, s, 1, 1)).toBe("Green apple");
        expect(cell(again, s, 2, 2)).toBe(4.5);
        expect(cell(again, s, 6, 0)).toBe("P-3");
        expect(cell(again, s, 1, 4)).toBe("2024-01-15"); // date style kept
        expect(s.formulas).toHaveLength(2);
        expect(cell(again, again.sheets[1], 0, 0)).toBe("keep me");

        const sheetXml = strFromU8(unzipSync(bytes)["xl/worksheets/sheet1.xml"]);
        expect(sheetXml).toContain("<mergeCell ");
        expect(sheetXml).toContain('<dimension ref="A1:F7"/>');

        // an independent reader (ExcelJS) opens the result
        const check = new ExcelJS.Workbook();
        await check.xlsx.load(Buffer.from(bytes) as unknown as ArrayBuffer);
        const ws = check.getWorksheet("Products")!;
        expect(ws.getCell("B2").value).toBe("Green apple");
        expect(ws.getCell("C3").value).toBe(4.5);
        expect((ws.getCell("F2").value as { formula: string }).formula).toBe("C2*2");
        expect(check.getWorksheet("Notes")!.getCell("A1").value).toBe("keep me");
    });

    it("drops formulas and merges when rows are deleted or reordered", async () => {
        const { workbook, files } = await readXlsx(await excelJsFixture(), "products.xlsx");
        const snap: SheetSnapshot = {
            ...identitySnapshot(workbook.sheets[0], 0),
            order: Int32Array.from([0, 2, 1, 3, 4]),
            structureChanged: true
        };
        const bytes = await writePatchedXlsx(files, workbook, [snap]);
        const again = (await readXlsx(bytes, "x.xlsx")).workbook;
        const s = again.sheets[0];
        expect(cell(again, s, 1, 0)).toBe("P-2");
        expect(cell(again, s, 2, 0)).toBe("P-1");
        expect(s.formulas).toHaveLength(0);
        expect(cell(again, s, 1, 5)).toBe(6); // cached formula value kept as value
        expect(strFromU8(unzipSync(bytes)["xl/worksheets/sheet1.xml"])).not.toContain("<mergeCell");
    });
});

describe("createXlsx and CSV", () => {
    it("creates a workbook that ExcelJS can read, with header, dates and lists", async () => {
        const rows = [
            ["Name", "Due", "Status"],
            ["A", parseIsoToSerial("2026-12-22")!, "Open"]
        ];
        const bytes = await createXlsx([
            {
                name: "Data",
                rowCount: 2,
                colCount: 3,
                header: true,
                lists: [undefined, undefined, ["Open", "Closed"]],
                getCell: (r, c) => {
                    const v = rows[r][c];
                    return typeof v === "number" ? { k: K_DATE, n: v } : { k: K_STR, s: v };
                }
            }
        ]);
        const check = new ExcelJS.Workbook();
        await check.xlsx.load(Buffer.from(bytes) as unknown as ArrayBuffer);
        const ws = check.getWorksheet("Data")!;
        expect(ws.getCell("A1").value).toBe("Name");
        expect((ws.getCell("B2").value as Date).toISOString().slice(0, 10)).toBe("2026-12-22");
        expect(ws.getCell("C2").dataValidation?.type).toBe("list");
    });

    it("reads CSV with type detection and writes it back", () => {
        const wb = readCsv('Code;Qty;Date;Note\nP-1;1,200.5;2026-01-02;007\nP-2;3;;"a;b"\n', "items.csv");
        const s = wb.sheets[0];
        expect(s.rowCount).toBe(3);
        expect(cell(wb, s, 1, 1)).toBe(1200.5);
        expect(cell(wb, s, 1, 2)).toBe("2026-01-02");
        expect(cell(wb, s, 1, 3)).toBe("007");
        expect(cell(wb, s, 2, 3)).toBe("a;b");
        const csv = writeCsv(wb, identitySnapshot(s, 0));
        expect(csv).toContain("P-1,1200.5,2026-01-02,007");
    });
});

describe("scale", () => {
    it("writes and reads a 68,000-row x 12-column workbook quickly", async () => {
        const ROWS = 68000;
        const COLS = 12;
        const words = ["alpha", "beta", "gamma", "delta", "epsilon"];
        let t = Date.now();
        const bytes = await createXlsx([
            {
                name: "Big",
                rowCount: ROWS + 1,
                colCount: COLS,
                header: true,
                getCell: (r, c) => {
                    if (r === 0) {
                        return { k: K_STR, s: `Column ${c + 1}` };
                    }
                    if (c % 3 === 0) {
                        return { k: K_STR, s: `${words[(r + c) % 5]}-${r}` };
                    }
                    if (c % 3 === 1) {
                        return { k: K_NUM, n: r * 1.5 + c };
                    }
                    return { k: K_DATE, n: 45000 + (r % 1000) };
                }
            }
        ]);
        const writeMs = Date.now() - t;
        t = Date.now();
        const { workbook } = await readXlsx(bytes, "big.xlsx");
        const readMs = Date.now() - t;
        const s = workbook.sheets[0];
        // eslint-disable-next-line no-console
        console.log(`68k rows: file ${(bytes.length / 1048576).toFixed(1)} MB, write ${writeMs} ms, read ${readMs} ms`);
        expect(s.rowCount).toBe(ROWS + 1);
        expect(cell(workbook, s, ROWS, 1)).toBe(ROWS * 1.5 + 1);
        expect(cell(workbook, s, 12345, 0)).toBe(`${words[12345 % 5]}-12345`);
        expect(readMs).toBeLessThan(15000);
    });
});
