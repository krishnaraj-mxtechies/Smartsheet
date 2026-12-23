import ExcelJS from "exceljs";
import { unzipSync, strFromU8 } from "fflate";
import { readCsv, readXlsx } from "../reader";
import { createXlsx, identitySnapshot, writeCsv, writePatchedXlsx } from "../writer";
import { formatSerial, parseIsoToSerial, serialToDate } from "../dates";
import { K_BOOL, K_DATE, K_EMPTY, K_NUM, K_STR, ParsedSheet, ParsedWorkbook, SheetSnapshot } from "../types";
import { WorkbookModel } from "../../workbook/model";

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
        expect(s.formulas).toEqual([
            [1, 5, "C2*2"],
            [2, 5, "C3*2"]
        ]);
        expect(s.merges).toEqual([{ r0: 5, c0: 0, r1: 5, c1: 1 }]);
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
        const bytes = await writePatchedXlsx(files, workbook, { snapshots: [snap], newFormats: [], sheetOrder: [] });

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

    it("moves formulas with their rows, recalculates them and keeps merges when rows are reordered", async () => {
        const { workbook, files } = await readXlsx(await excelJsFixture(), "products.xlsx");
        const m = new WorkbookModel(workbook);
        m.moveRow(0, 2, 1);
        m.setCells(0, [{ r: 2, c: 2, value: { k: K_NUM, n: 10 } }]);
        const bytes = await writePatchedXlsx(files, workbook, m.saveRequest());
        const again = (await readXlsx(bytes, "x.xlsx")).workbook;
        const s = again.sheets[0];
        expect(cell(again, s, 1, 0)).toBe("P-2");
        expect(cell(again, s, 2, 0)).toBe("P-1");
        expect(s.formulas).toEqual([
            [1, 5, "C2*2"],
            [2, 5, "C3*2"]
        ]);
        expect(cell(again, s, 1, 5)).toBe(20); // recalculated in the editor
        expect(s.merges).toEqual([{ r0: 5, c0: 0, r1: 5, c1: 1 }]);
        const check = new ExcelJS.Workbook();
        await check.xlsx.load(Buffer.from(bytes) as unknown as ArrayBuffer);
        const ws = check.getWorksheet("Products")!;
        expect((ws.getCell("F2").value as { formula: string; result: number }).result).toBe(20);
    });

    it("writes formats, sizes, hidden rows, merges, frozen panes and new sheets", async () => {
        const { workbook, files } = await readXlsx(await excelJsFixture(), "products.xlsx");
        const m = new WorkbookModel(workbook);
        m.setFormats(0, [{ r: 1, c: 1 }], f => ({
            ...f,
            bold: true,
            italic: true,
            fontName: "Arial",
            fontSize: 14,
            color: "#C00000",
            fill: "#FFFF00",
            hAlign: "center",
            vAlign: "top",
            wrap: true,
            bottom: { style: "double", color: "#0000FF" }
        }));
        m.setFormats(0, [{ r: 1, c: 2 }], f => ({ ...f, numFmtId: 164, numFmt: "0.000%" }));
        m.setRowHeights(0, [2], 33);
        m.setColWidths(0, [1], 40);
        m.setRowsHidden(0, [3], true);
        m.setColsHidden(0, [3], true);
        m.merge(0, { r0: 7, c0: 0, r1: 8, c1: 2 }, true);
        m.setFreeze(0, 1, 1);
        const [g] = m.insertColumns(0, 6, 1);
        m.setCells(0, [{ r: 1, c: g, formula: "SUM(C2:C3)" }]);
        m.addSheet("Pivot", [[{ value: { k: K_STR, s: "Total" }, format: { numFmtId: 0, bold: true } }]]);
        m.renameSheet(1, "Remarks");
        const bytes = await writePatchedXlsx(files, workbook, m.saveRequest());

        const again = (await readXlsx(bytes, "x.xlsx")).workbook;
        expect(again.sheets.map(s => s.name)).toEqual(["Products", "Remarks", "Pivot"]);
        const s = again.sheets[0];
        const f = again.formats[s.columns[1].styles[1]];
        expect(f).toMatchObject({
            bold: true,
            italic: true,
            fontName: "Arial",
            fontSize: 14,
            color: "#C00000",
            fill: "#FFFF00",
            hAlign: "center",
            vAlign: "top",
            wrap: true
        });
        expect(f.bottom).toEqual({ style: "double", color: "#0000FF" });
        expect(again.formats[s.columns[2].styles[1]].numFmt).toBe("0.000%");
        expect(s.rowHeights).toContainEqual([2, 33]);
        expect(s.colWidths[1]).toBe(40);
        expect(s.hiddenRows).toEqual([3]);
        expect(s.hiddenCols).toEqual([3]);
        expect(s.merges).toContainEqual({ r0: 7, c0: 0, r1: 8, c1: 2 });
        expect([s.freezeRows, s.freezeCols]).toEqual([1, 1]);
        expect(s.formulas).toContainEqual([1, 6, "SUM(C2:C3)"]);
        expect(cell(again, s, 1, 6)).toBe(4.25);
        expect(cell(again, again.sheets[2], 0, 0)).toBe("Total");

        const check = new ExcelJS.Workbook();
        await check.xlsx.load(Buffer.from(bytes) as unknown as ArrayBuffer);
        const ws = check.getWorksheet("Products")!;
        expect(ws.getCell("B2").font).toMatchObject({ bold: true, italic: true, name: "Arial", size: 14 });
        expect(ws.getCell("B2").fill).toMatchObject({ type: "pattern", pattern: "solid" });
        expect(ws.getCell("B2").alignment).toMatchObject({ horizontal: "center", vertical: "top", wrapText: true });
        expect(ws.getCell("C2").numFmt).toBe("0.000%");
        expect(ws.getRow(3).height).toBe(33);
        expect(ws.getColumn(2).width).toBe(40);
        expect(ws.getRow(4).hidden).toBe(true);
        expect(ws.views[0]).toMatchObject({ state: "frozen", xSplit: 1, ySplit: 1 });
        expect(check.getWorksheet("Pivot")!.getCell("A1").font?.bold).toBe(true);
        expect(check.getWorksheet("Remarks")!.getCell("A1").value).toBe("keep me");
    });

    it("deletes sheets from the package", async () => {
        const { workbook, files } = await readXlsx(await excelJsFixture(), "products.xlsx");
        const m = new WorkbookModel(workbook);
        expect(m.deleteSheet(1)).toBeUndefined();
        const bytes = await writePatchedXlsx(files, workbook, m.saveRequest());
        const again = (await readXlsx(bytes, "x.xlsx")).workbook;
        expect(again.sheets.map(s => s.name)).toEqual(["Products"]);
        const check = new ExcelJS.Workbook();
        await check.xlsx.load(Buffer.from(bytes) as unknown as ArrayBuffer);
        expect(check.worksheets.map(w => w.name)).toEqual(["Products"]);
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
