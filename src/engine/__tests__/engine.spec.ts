import { Big } from "big.js";
import type { ListAttributeValue, ObjectItem } from "mendix";
import { reconcile } from "../importExport";
import { createValidator } from "../validation";
import { parseCell, parseText, valuesEqual } from "../valueCodec";
import type { MxValue, SheetColumn } from "../types";

type Store = Record<string, Record<string, MxValue>>;

function attr(id: string, type: string, store: Store, universe?: string[]): ListAttributeValue {
    return {
        id,
        type,
        sortable: true,
        filterable: true,
        isList: false,
        universe,
        formatter: { format: (v: unknown) => (v === undefined ? "" : String(v)), parse: () => ({ valid: false }) },
        get: (item: ObjectItem) => ({ value: store[item.id][id], readOnly: false, status: "available" })
    } as unknown as ListAttributeValue;
}

function column(
    index: number,
    title: string,
    attribute: ListAttributeValue,
    kind: SheetColumn["kind"],
    extra: Partial<SheetColumn> = {}
): SheetColumn {
    return {
        index,
        id: `col-${index}`,
        title,
        width: 100,
        kind,
        attribute,
        editable: true,
        sortable: true,
        filterable: true,
        options: [],
        validate: () => undefined,
        ...extra
    };
}

describe("valueCodec", () => {
    const store: Store = {};
    const num = column(0, "Amount", attr("amount", "Decimal", store), "number");
    const int = column(1, "Qty", attr("qty", "Integer", store), "number");
    const bool = column(2, "Active", attr("active", "Boolean", store), "boolean");
    const status = column(3, "Status", attr("status", "Enum", store, ["open", "closed"]), "enum", {
        options: [
            { value: "open", caption: "Open" },
            { value: "closed", caption: "Closed" }
        ]
    });
    const date = column(4, "Due", attr("due", "DateTime", store), "date");

    it("parses culture-neutral numbers with thousands separators", () => {
        const r = parseText(num, "1,234.50");
        expect(r.ok && (r.value as Big).eq(new Big("1234.5"))).toBe(true);
    });

    it("rejects fractions for integer attributes", () => {
        expect(parseText(int, "2.5").ok).toBe(false);
        expect(parseText(int, "3").ok).toBe(true);
    });

    it("understands yes/no words for booleans", () => {
        expect(parseText(bool, "Yes")).toEqual({ ok: true, value: true });
        expect(parseText(bool, "0")).toEqual({ ok: true, value: false });
        expect(parseText(bool, "maybe").ok).toBe(false);
    });

    it("matches enum keys and captions case-insensitively", () => {
        expect(parseText(status, "CLOSED")).toEqual({ ok: true, value: "closed" });
        expect(parseText(status, "Open")).toEqual({ ok: true, value: "open" });
        expect(parseText(status, "pending").ok).toBe(false);
    });

    it("parses ISO dates and Excel Date cells", () => {
        const r = parseText(date, "2026-12-22T10:00:00Z");
        expect(r.ok && (r.value as Date).toISOString()).toBe("2026-12-22T10:00:00.000Z");
        const d = new Date();
        expect(parseCell(date, d)).toEqual({ ok: true, value: d });
    });

    it("treats empty text as an empty value", () => {
        expect(parseText(num, "  ")).toEqual({ ok: true, value: undefined });
    });

    it("compares Big and Date values by content", () => {
        expect(valuesEqual(new Big("1.50"), new Big("1.5"))).toBe(true);
        expect(valuesEqual(new Date(5), new Date(5))).toBe(true);
        expect(valuesEqual("a", "b")).toBe(false);
    });
});

describe("validation (zod)", () => {
    it("enforces required, length and pattern for text", () => {
        const validate = createValidator({
            title: "Code",
            kind: "text",
            required: true,
            max: "8",
            pattern: "^[A-Z]{3}-\\d+$"
        });
        expect(validate(undefined)).toBe("Code is required");
        expect(validate("ABC-1")).toBeUndefined();
        expect(validate("abc-1")).toBe("Code has an invalid format");
        expect(validate("ABC-123456")).toBe("Code must have at most 8 characters");
    });

    it("enforces numeric ranges", () => {
        const validate = createValidator({ title: "Price", kind: "number", required: false, min: "0", max: "100" });
        expect(validate(new Big(5))).toBeUndefined();
        expect(validate(new Big(-1))).toBe("Price must be at least 0");
        expect(validate(new Big(101))).toBe("Price must be at most 100");
    });

    it("uses the custom message when configured", () => {
        const validate = createValidator({
            title: "Price",
            kind: "number",
            required: true,
            min: "0",
            message: "Enter a positive price"
        });
        expect(validate(new Big(-3))).toBe("Enter a positive price");
    });
});

describe("reconcile", () => {
    const store: Store = {
        a: { code: "P-1", name: "Apple", price: new Big("1.20") },
        b: { code: "P-2", name: "Banana", price: new Big("0.50") }
    };
    const items = [{ id: "a" }, { id: "b" }] as unknown as ObjectItem[];
    const codeAttr = attr("code", "String", store);
    const key = column(-1, "Key", codeAttr, "text", { editable: false });
    const columns = [
        column(0, "Code", codeAttr, "text"),
        column(1, "Name", attr("name", "String", store), "text"),
        column(2, "Price", attr("price", "Decimal", store), "number", {
            validate: createValidator({ title: "Price", kind: "number", required: false, min: "0" })
        })
    ];
    const valueOf = (item: ObjectItem, col: SheetColumn): MxValue => col.attribute.get(item).value as MxValue;

    it("matches rows by key and reports changes, unmatched rows, duplicates and issues", () => {
        const plan = reconcile({
            file: {
                fileName: "products.xlsx",
                headers: ["Code", "Name", "Price", "Colour"],
                rows: [
                    ["P-2", "Banana", 0.5, "yellow"], // unchanged
                    ["P-1", "Green apple", 1.2, "green"], // name changed
                    ["P-3", "Cherry", 3, "red"], // unmatched
                    ["P-1", "Dup", 9, ""], // duplicate key
                    ["", "", null, ""] // empty row ignored
                ]
            },
            columns,
            keyColumn: key,
            items,
            valueOf
        });
        expect(plan.matchMode).toBe("key");
        expect(plan.totalRows).toBe(4);
        expect(plan.matchedRows).toBe(2);
        expect(plan.unchangedRows).toBe(1);
        expect(plan.changes).toHaveLength(1);
        expect(plan.changes[0].column.title).toBe("Name");
        expect(plan.changes[0].after).toBe("Green apple");
        expect(plan.unmatched).toEqual([{ Code: "P-3", Name: "Cherry", Price: "3" }]);
        expect(plan.duplicateKeys).toEqual(["P-1"]);
        expect(plan.ignoredHeaders).toEqual(["Colour"]);
    });

    it("skips invalid values and reports them as issues", () => {
        const plan = reconcile({
            file: {
                fileName: "x.csv",
                headers: ["code", "PRICE"],
                rows: [
                    ["P-1", "-4"],
                    ["P-2", "abc"]
                ]
            },
            columns,
            keyColumn: key,
            items,
            valueOf
        });
        expect(plan.changes).toHaveLength(0);
        expect(plan.issues.map(i => i.message)).toEqual(["Price must be at least 0", '"abc" is not a valid number']);
    });

    it("falls back to row order without a key column", () => {
        const plan = reconcile({
            file: { fileName: "x.csv", headers: ["Name"], rows: [["Apple"], ["Blueberry"]] },
            columns,
            keyColumn: undefined,
            items,
            valueOf
        });
        expect(plan.matchMode).toBe("order");
        expect(plan.changes).toHaveLength(1);
        expect(plan.changes[0].item.id).toBe("b");
    });
});
