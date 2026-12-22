import type { Big } from "big.js";
import type { ListAttributeValue, ObjectItem } from "mendix";

/** A value as Mendix stores it in an attribute. */
export type MxValue = string | boolean | Date | Big | undefined;

export type ColumnKind = "text" | "number" | "boolean" | "date" | "enum";

export interface EnumOption {
    value: string;
    caption: string;
}

/** Runtime model of one configured column. */
export interface SheetColumn {
    index: number;
    id: string;
    title: string;
    width: number;
    kind: ColumnKind;
    attribute: ListAttributeValue;
    /** Configured editable and the attribute type allows editing. Per-object read-only is checked per cell. */
    editable: boolean;
    sortable: boolean;
    filterable: boolean;
    options: EnumOption[];
    /** Returns an error message, or undefined when the value is valid. */
    validate: (value: MxValue) => string | undefined;
}

/** A change made in the sheet that has not been written to the object yet (batch mode). */
export interface PendingCell {
    value: MxValue;
    /** The text the user entered; shown when the value could not be parsed. */
    raw: string;
    error?: string;
}

/** One cell edit, the unit of undo/redo. */
export interface CellEdit {
    rowId: string;
    col: number;
    /** Previous pending state; undefined means "no pending change" (original value). */
    before: PendingCell | undefined;
    after: PendingCell | undefined;
}

export type ParseOutcome = { ok: true; value: MxValue } | { ok: false; error: string };

export interface RowRef {
    item: ObjectItem;
    index: number;
}
