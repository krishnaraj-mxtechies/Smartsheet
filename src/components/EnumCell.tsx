import { createElement, ReactElement, useEffect, useRef } from "react";
import {
    CustomCell,
    CustomRenderer,
    getMiddleCenterBias,
    GridCellKind,
    ProvideEditorComponent
} from "@glideapps/glide-data-grid";
import type { EnumOption } from "../engine/types";

export const ENUM_CELL_KIND = "mx-enum-cell";

export interface EnumCellData {
    readonly kind: typeof ENUM_CELL_KIND;
    readonly value: string;
    readonly caption: string;
    readonly options: readonly EnumOption[];
    readonly required: boolean;
}

export type EnumCell = CustomCell<EnumCellData>;

export function makeEnumCell(
    value: string,
    caption: string,
    options: readonly EnumOption[],
    required: boolean,
    readonly: boolean
): EnumCell {
    return {
        kind: GridCellKind.Custom,
        allowOverlay: !readonly,
        readonly,
        copyData: caption,
        data: { kind: ENUM_CELL_KIND, value, caption, options, required }
    };
}

const EnumEditor: ProvideEditorComponent<EnumCell> = props => {
    const { value: cell, onFinishedEditing } = props;
    const ref = useRef<HTMLSelectElement>(null);
    useEffect(() => {
        ref.current?.focus();
    }, []);

    const choose = (next: string): void => {
        const option = cell.data.options.find(o => o.value === next);
        onFinishedEditing({
            ...cell,
            copyData: option?.caption ?? "",
            data: { ...cell.data, value: next, caption: option?.caption ?? "" }
        });
    };

    return (
        <select
            ref={ref}
            className="mx-smartsheet-enum-editor"
            value={cell.data.value}
            size={Math.min(8, cell.data.options.length + (cell.data.required ? 0 : 1))}
            onChange={e => choose(e.target.value)}
            onKeyDown={e => {
                if (e.key === "Enter") {
                    choose((e.target as HTMLSelectElement).value);
                }
            }}
        >
            {!cell.data.required && <option value="">(empty)</option>}
            {cell.data.options.map(o => (
                <option key={o.value} value={o.value}>
                    {o.caption}
                </option>
            ))}
        </select>
    ) as ReactElement;
};

export const enumCellRenderer: CustomRenderer<EnumCell> = {
    kind: GridCellKind.Custom,
    isMatch: (cell: CustomCell): cell is EnumCell => (cell.data as EnumCellData)?.kind === ENUM_CELL_KIND,
    draw: (args, cell) => {
        const { ctx, theme, rect } = args;
        const padding = theme.cellHorizontalPadding;
        const midY = rect.y + rect.height / 2 + getMiddleCenterBias(ctx, theme);
        ctx.save();
        ctx.fillStyle = theme.textDark;
        ctx.fillText(cell.data.caption, rect.x + padding, midY, Math.max(0, rect.width - padding * 2 - 12));
        if (!cell.readonly) {
            // small chevron to signal a drop-down
            const cx = rect.x + rect.width - padding - 4;
            const cy = rect.y + rect.height / 2;
            ctx.strokeStyle = theme.textLight;
            ctx.lineWidth = 1.5;
            ctx.beginPath();
            ctx.moveTo(cx - 4, cy - 2);
            ctx.lineTo(cx, cy + 2);
            ctx.lineTo(cx + 4, cy - 2);
            ctx.stroke();
        }
        ctx.restore();
    },
    provideEditor: () => ({ editor: EnumEditor, disablePadding: true }),
    onPaste: (val, data) => {
        const needle = val.trim().toLowerCase();
        if (needle === "" && !data.required) {
            return { ...data, value: "", caption: "" };
        }
        const option =
            data.options.find(o => o.value.toLowerCase() === needle) ??
            data.options.find(o => o.caption.toLowerCase() === needle);
        // Unknown text: keep it as caption with an empty value so validation can flag it
        return option
            ? { ...data, value: option.value, caption: option.caption }
            : { ...data, value: `\u0000${val}`, caption: val };
    },
    onDelete: cell => ({ ...cell, copyData: "", data: { ...cell.data, value: "", caption: "" } })
};
