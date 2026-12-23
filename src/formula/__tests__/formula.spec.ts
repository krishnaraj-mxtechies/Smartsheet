import { readCsv } from "../../xlsx/reader";
import { formatNumberWith } from "../../xlsx/numfmt";
import { K_NUM, K_STR } from "../../xlsx/types";
import { WorkbookModel } from "../../workbook/model";
import { buildPivot, duplicateRows, flashFill, learnFlash, runFlash, visibleRows } from "../../workbook/tools";
import { deleteMap, insertMap, remapFormula, translateFormula } from "../parse";

function book(csv: string): WorkbookModel {
    return new WorkbookModel(readCsv(csv, "t.csv"));
}

/** Sets a formula at A1 notation and returns the shown text. */
function calc(m: WorkbookModel, formula: string, at = "H1"): string {
    const col = at.charCodeAt(0) - 65;
    const row = Number(at.slice(1)) - 1;
    const s = m.sheets[0];
    while (s.colOrder.length <= col) {
        m.insertColumns(0, s.colOrder.length, 1);
    }
    m.setCells(0, [{ r: s.rowOrder[row], c: s.colOrder[col], formula }]);
    return m.display(0, s.rowOrder[row], s.colOrder[col]).text;
}

const DATA = "Name,Qty,Price,City\nApple,3,1.5,Chennai\nBanana,10,0.25,Boston\nCherry,,4,Chennai\nDate,7,2,Berlin\n";

describe("formula engine", () => {
    it("calculates arithmetic, precedence and the common functions", () => {
        const m = book(DATA);
        expect(calc(m, "1+2*3^2")).toBe("19");
        expect(calc(m, "-2^2")).toBe("4");
        expect(calc(m, "SUM(B2:B5)")).toBe("20");
        expect(calc(m, "AVERAGE(B2:B5)")).toBe("6.666666667");
        expect(calc(m, "COUNT(B2:B5)")).toBe("3");
        expect(calc(m, "COUNTA(A2:A5)")).toBe("4");
        expect(calc(m, "COUNTBLANK(B2:B5)")).toBe("1");
        expect(calc(m, 'IF(B2>5,"big","small")')).toBe("small");
        expect(calc(m, 'IF(AND(B3>5,C3<1),"yes","no")')).toBe("yes");
        expect(calc(m, "SUMPRODUCT(B2:B5,C2:C5)")).toBe("21");
        expect(calc(m, 'SUMIF(D2:D5,"Chennai",B2:B5)')).toBe("3");
        expect(calc(m, 'COUNTIFS(D2:D5,"Chennai",C2:C5,">1")')).toBe("2");
        expect(calc(m, 'AVERAGEIF(B2:B5,">=5")')).toBe("8.5");
        expect(calc(m, "ROUND(2.345,2)")).toBe("2.35");
        expect(calc(m, "MAX(B:B)")).toBe("10");
        expect(calc(m, "1/0")).toBe("#DIV/0!");
        expect(calc(m, 'IFERROR(1/0,"none")')).toBe("none");
        expect(calc(m, "FOO(1)")).toBe("#NAME?");
    });

    it("handles text, lookups and dates", () => {
        const m = book(DATA);
        expect(calc(m, 'CONCAT(A2," in ",D2)')).toBe("Apple in Chennai");
        expect(calc(m, 'TEXTJOIN(", ",TRUE,A2:A4)')).toBe("Apple, Banana, Cherry");
        expect(calc(m, "UPPER(LEFT(A3,3))")).toBe("BAN");
        expect(calc(m, 'SUBSTITUTE("a-b-c","-","+")')).toBe("a+b+c");
        expect(calc(m, 'VLOOKUP("Cherry",A2:D5,4,FALSE)')).toBe("Chennai");
        expect(calc(m, 'INDEX(C2:C5,MATCH("Date",A2:A5,0))')).toBe("2");
        expect(calc(m, 'XLOOKUP("Fig",A2:A5,B2:B5,"missing")')).toBe("missing");
        expect(calc(m, 'TEXT(DATE(2026,12,23),"yyyy-mm-dd")')).toBe("2026-12-23");
        expect(calc(m, "YEAR(DATE(2024,2,29)+1)")).toBe("2024");
        expect(calc(m, "MONTH(EOMONTH(DATE(2024,1,15),1))")).toBe("2");
        expect(calc(m, 'DATEDIF(DATE(2020,5,1),DATE(2026,4,30),"Y")')).toBe("5");
    });

    it("updates dependents and reports circular references", () => {
        const m = book(DATA);
        calc(m, "B2*2", "H2");
        expect(calc(m, "H2+1", "I2")).toBe("7");
        m.setCells(0, [{ r: 1, c: 1, value: { k: K_NUM, n: 5 } }]);
        expect(m.display(0, 1, m.sheets[0].colOrder[8]).text).toBe("11");
        calc(m, "J3+1", "J3");
        expect(m.circular).toBe(true);
    });

    it("evaluates a long chain of formulas without overflowing the stack", () => {
        const rows = ["A", "1", ...Array.from({ length: 4000 }, () => "")].join("\n");
        const m = book(rows);
        const s = m.sheets[0];
        m.insertRows(0, s.rowOrder.length, 3000);
        const changes = [];
        for (let i = 2; i < 3000; i++) {
            changes.push({ r: s.rowOrder[i], c: 0, formula: `A${i}+1` });
        }
        m.setCells(0, changes);
        expect(m.display(0, s.rowOrder[2999], 0).text).toBe("2999");
    });

    it("shifts references when rows and columns are inserted or deleted, like Excel", () => {
        expect(remapFormula("SUM(A1:A10)+B5", "S", "S", "row", insertMap(2, 3))).toBe("SUM(A1:A13)+B8");
        expect(remapFormula("$C$4*2", "S", "S", "row", insertMap(0, 1))).toBe("$C$5*2");
        expect(remapFormula("A5", "S", "S", "row", deleteMap([4]))).toBe("#REF!");
        expect(remapFormula("SUM(A1:A10)", "S", "S", "row", deleteMap([0, 1]))).toBe("SUM(A1:A8)");
        expect(remapFormula("Other!B2+B2", "Data", "Other", "col", insertMap(0, 1))).toBe("Other!C2+B2");
        expect(translateFormula("A1+$B$1+B$2+$C3", 2, 1)).toBe("B3+$B$1+C$2+$C5");

        const m = book(DATA);
        const s = m.sheets[0];
        calc(m, "SUM(B2:B5)", "F2");
        m.insertRows(0, 2, 2);
        expect(s.formula(1, s.colOrder[5])).toBe("SUM(B2:B7)");
        m.deleteColumnsAt(0, [0]);
        expect(s.formula(1, s.colOrder[4])).toBe("SUM(A2:A7)");
        expect(m.display(0, 1, s.colOrder[4]).text).toBe("20");
    });

    it("keeps formulas with their rows when sorting", () => {
        const m = book("N,V,D\nb,2,\na,1,\n");
        const s = m.sheets[0];
        m.setCells(0, [
            { r: 1, c: 2, formula: "B2*10" },
            { r: 2, c: 2, formula: "B3*10" }
        ]);
        m.sortRows(0, [{ col: 0, desc: false }], 1);
        expect(m.display(0, 2, 2).text).toBe("10");
        expect(s.formula(2, 2)).toBe("B2*10");
    });
});

describe("number formats", () => {
    it("formats numbers like a spreadsheet", () => {
        expect(formatNumberWith(1234.5, "#,##0.00").text).toBe("1,234.50");
        expect(formatNumberWith(0.256, "0.0%").text).toBe("25.6%");
        expect(formatNumberWith(-5, "0;[Red](0)").text).toBe("(5)");
        expect(formatNumberWith(-5, "0;[Red](0)").color).toBeDefined();
        expect(formatNumberWith(45306, "dd/mm/yyyy").text).toBe("15/01/2024");
        expect(formatNumberWith(45306.75, "h:mm AM/PM").text).toBe("6:00 PM");
        expect(formatNumberWith(12345, "0.00E+00").text).toBe("1.23E+04");
        expect(formatNumberWith(3.5, '"$"#,##0.00').text).toBe("$3.50");
    });
});

describe("tools", () => {
    it("filters rows by values and conditions", () => {
        const m = book(DATA);
        const s = m.sheets[0];
        const rows = visibleRows(m, s, new Map([[3, { values: new Set(["Chennai"]) }]]), 1);
        expect(Array.from(rows)).toEqual([0, 1, 3]);
        const big = visibleRows(m, s, new Map([[1, { condition: { op: "gt", value: "5" } }]]), 1);
        expect(Array.from(big)).toEqual([0, 2, 4]);
        m.setRowsHidden(0, [2], true);
        expect(Array.from(visibleRows(m, s, undefined, 1))).toEqual([0, 1, 3, 4]);
    });

    it("finds duplicates in the chosen columns", () => {
        const m = book("A,B\nx,1\ny,2\nX,1\nx,3\n");
        expect(duplicateRows(m, m.sheets[0], [0, 1], 1)).toEqual([3]);
        expect(duplicateRows(m, m.sheets[0], [0], 1)).toEqual([3, 4]);
    });

    it("builds pivot tables with totals", () => {
        const m = book(DATA);
        const out = buildPivot(m, m.sheets[0], { rowField: 3, valueField: 1, aggregation: "sum", dataStart: 1 });
        const rows = out.map(r => r.map(c => (c?.value.k === K_STR ? c.value.s : c?.value.n)));
        expect(rows).toEqual([
            ["City", "Sum of Qty"],
            ["Berlin", 7],
            ["Boston", 10],
            ["Chennai", 3],
            ["Grand Total", 20]
        ]);
    });

    it("learns Flash Fill patterns from examples", () => {
        const p = learnFlash([{ sources: ["john smith"], output: "John" }]);
        expect(runFlash(p!, ["mary jones"])).toBe("Mary");
        const q = learnFlash([
            { sources: ["Ada", "Lovelace"], output: "A. Lovelace" },
            { sources: ["Alan", "Turing"], output: "A. Turing" }
        ]);
        expect(runFlash(q!, ["Grace", "Hopper"])).toBe("G. Hopper");
        const email = learnFlash([{ sources: ["pat.lee@example.com"], output: "pat" }]);
        expect(runFlash(email!, ["kim.ray@example.com"])).toBe("kim");

        const m = book("Full name,First\nAda Lovelace,Ada\nAlan Turing,\nGrace Hopper,\n");
        const s = m.sheets[0];
        const result = flashFill(m, s, 1, 1, s.rowOrder);
        expect(result.changes).toEqual([
            { row: 2, text: "Alan" },
            { row: 3, text: "Grace" }
        ]);
    });
});
