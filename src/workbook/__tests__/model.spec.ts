import { readCsv } from "../../xlsx/reader";
import { K_BOOL, K_DATE, K_NUM, K_STR } from "../../xlsx/types";
import { writeCsv } from "../../xlsx/writer";
import { filterRows, parseInput, WorkbookModel } from "../model";

const csv = "Name,Qty,City\nAlpha,3,Chennai\nBravo,1,Boston\nCharlie,2,Berlin\n";

function model(): WorkbookModel {
    return new WorkbookModel(readCsv(csv, "test.csv"));
}

describe("workbook model", () => {
    it("parses typed text like a spreadsheet", () => {
        expect(parseInput("42", "text", false)).toEqual({ k: K_NUM, n: 42 });
        expect(parseInput("1,234.5", "text", false)).toEqual({ k: K_NUM, n: 1234.5 });
        expect(parseInput("007", "text", false)).toEqual({ k: K_STR, s: "007" });
        expect(parseInput("true", "text", false)).toEqual({ k: K_BOOL, n: 1 });
        expect(parseInput("2024-03-01", "text", false).k).toBe(K_DATE);
        expect(parseInput("12,5", "number", false)).toEqual({ k: K_NUM, n: 12.5 });
        expect(parseInput("hello", "number", false)).toEqual({ k: K_STR, s: "hello" });
    });

    it("keeps edits in an overlay and drops values equal to the file", () => {
        const m = model();
        const s = m.sheets[0];
        m.setCells(0, [{ r: 1, c: 1, value: { k: K_NUM, n: 30 } }]);
        expect(s.text(1, 1)).toBe("30");
        expect(m.dirty).toBe(true);
        expect(m.changeCount).toBe(1);
        m.setCells(0, [{ r: 1, c: 1, value: { k: K_NUM, n: 3 } }]);
        expect(m.changeCount).toBe(0);
    });

    it("sorts, inserts and deletes rows without touching the header, with undo and redo", () => {
        const m = model();
        const s = m.sheets[0];
        m.sortRows(0, 1, false, 1);
        expect(Array.from(s.rowOrder)).toEqual([0, 2, 3, 1]);
        m.deleteRows(0, [3]);
        expect(Array.from(s.rowOrder)).toEqual([0, 2, 1]);
        const [added] = m.insertRows(0, 1);
        expect(Array.from(s.rowOrder)).toEqual([0, added, 2, 1]);
        m.undo();
        m.undo();
        expect(Array.from(s.rowOrder)).toEqual([0, 2, 3, 1]);
        m.redo();
        expect(Array.from(s.rowOrder)).toEqual([0, 2, 1]);
        expect(s.structureChanged).toBe(true);
    });

    it("moves and adds columns and writes the new layout", () => {
        const m = model();
        const s = m.sheets[0];
        m.moveColumn(0, 2, 0);
        const added = m.insertColumn(0, 3);
        m.setCells(0, [
            { r: 0, c: added, value: { k: K_STR, s: "Note" } },
            { r: 2, c: added, value: { k: K_STR, s: "late" } }
        ]);
        const out = writeCsv(m.workbook, s.snapshot()).replace(/^\ufeff/, "");
        expect(out.split(/\r?\n/)[0]).toBe("City,Name,Qty,Note");
        expect(out.split(/\r?\n/)[2]).toBe("Boston,Bravo,1,late");
    });

    it("filters rows by any visible text", () => {
        const m = model();
        const s = m.sheets[0];
        const rows = filterRows(s, s.rowOrder.subarray(1), "bo");
        expect(Array.from(rows)).toEqual([2]);
    });
});
