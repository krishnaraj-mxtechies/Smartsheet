import { createElement, Fragment, ReactElement, ReactNode, useState } from "react";
import { CellFormat } from "../../xlsx/types";
import { FUNCTION_GROUPS } from "../../formula/evaluate";
import { CELL_STYLES, FONT_NAMES, FONT_SIZES, NUMBER_FORMATS } from "../presets";
import { ColorPicker, Dropdown, Icon, MenuHeading, MenuItem, MenuSeparator, ToolButton } from "./controls";

export type BorderKind =
    | "bottom"
    | "top"
    | "left"
    | "right"
    | "none"
    | "all"
    | "outside"
    | "thickOutside"
    | "bottomDouble"
    | "thickBottom"
    | "topBottom";

export type Command =
    | { type: "undo" | "redo" | "cut" | "copy" | "paste" }
    | { type: "font"; name: string }
    | { type: "fontSize"; size: number }
    | { type: "fontStep"; delta: number }
    | { type: "toggle"; prop: "bold" | "italic" | "underline" | "strike" | "wrap" }
    | { type: "fontColor" | "fill"; color: string | undefined }
    | { type: "border"; kind: BorderKind; color?: string }
    | { type: "hAlign"; value: "left" | "center" | "right" }
    | { type: "vAlign"; value: "top" | "center" | "bottom" }
    | { type: "indent"; delta: number }
    | { type: "merge"; mode: "center" | "across" | "merge" | "unmerge" }
    | { type: "numFmt"; index: number }
    | { type: "percent" | "comma" | "decInc" | "decDec" }
    | { type: "cellStyle"; name: string }
    | { type: "clear"; what: "all" | "formats" | "contents" }
    | { type: "insertRows" | "insertRowsBelow" | "deleteRows" | "insertCols" | "insertColsRight" | "deleteCols" }
    | { type: "insertSheet" | "deleteSheet" | "renameSheet" | "hideSheet" | "unhideSheet" }
    | { type: "rowHeight" | "colWidth" | "autofitRows" | "autofitCols" }
    | { type: "hideRows" | "unhideRows" | "hideCols" | "unhideCols" }
    | { type: "moveRows"; delta: number }
    | { type: "moveCols"; delta: number }
    | { type: "autosum"; fn: string }
    | { type: "insertFunction"; name?: string }
    | { type: "sort"; desc: boolean }
    | { type: "customSort" | "filter" | "clearFilters" | "find" | "replace" }
    | { type: "pivot" | "removeDuplicates" | "flashFill" | "spelling" }
    | { type: "freeze"; mode: "panes" | "topRow" | "firstCol" | "none" }
    | { type: "zoom"; value: number | "in" | "out" | "selection" }
    | { type: "gridlines" | "showFormulas" | "header" }
    | { type: "open" | "new" | "download" | "save" | "sendRows" };

export interface RibbonState {
    format: CellFormat;
    editable: boolean;
    structural: boolean;
    canUndo: boolean;
    canRedo: boolean;
    working: boolean;
    dirty: boolean;
    canSave: boolean;
    showSave: boolean;
    allowOpen: boolean;
    canSendRows: boolean;
    filterOn: boolean;
    filtersActive: boolean;
    gridlines: boolean;
    showFormulas: boolean;
    header: boolean;
    zoom: number;
    frozen: boolean;
    hasHiddenSheets: boolean;
    sortLabels: [string, string];
    numberFormatIndex: number;
}

type Tab = "Home" | "Insert" | "Formulas" | "Data" | "Review" | "View";
const TABS: Tab[] = ["Home", "Insert", "Formulas", "Data", "Review", "View"];

function Group(props: { label: string; children: ReactNode }): ReactElement {
    return (
        <div className="mx-ss-group" role="group" aria-label={props.label}>
            <div className="mx-ss-group-body">{props.children}</div>
            <div className="mx-ss-group-label">{props.label}</div>
        </div>
    );
}

function Stack(props: { children: ReactNode }): ReactElement {
    return <div className="mx-ss-stack">{props.children}</div>;
}

function Row(props: { children: ReactNode }): ReactElement {
    return <div className="mx-ss-row">{props.children}</div>;
}

const BORDER_ITEMS: Array<[BorderKind, string]> = [
    ["bottom", "Bottom border"],
    ["top", "Top border"],
    ["left", "Left border"],
    ["right", "Right border"],
    ["none", "No border"],
    ["all", "All borders"],
    ["outside", "Outside borders"],
    ["thickOutside", "Thick outside borders"],
    ["bottomDouble", "Bottom double border"],
    ["thickBottom", "Thick bottom border"],
    ["topBottom", "Top and bottom border"]
];

export function Ribbon(props: { state: RibbonState; run: (c: Command) => void }): ReactElement {
    const [tab, setTab] = useState<Tab>("Home");
    const { state: s, run } = props;
    const f = s.format;
    const edit = !s.editable || s.working;
    const struct = !s.structural || s.working;
    const [borderColor, setBorderColor] = useState<string>();
    const pick = (close: () => void, c: Command) => () => {
        run(c);
        close();
    };

    const fileGroup = (
        <div className="mx-ss-quick">
            {s.allowOpen && (
                <ToolButton
                    icon="open"
                    title="Open a file"
                    onClick={() => run({ type: "open" })}
                    disabled={s.working}
                />
            )}
            {s.editable && (
                <ToolButton
                    icon="newDoc"
                    title="New workbook"
                    onClick={() => run({ type: "new" })}
                    disabled={s.working}
                />
            )}
            {s.showSave && (
                <ToolButton
                    icon="save"
                    title={
                        s.canSave
                            ? "Save into the app (Ctrl+S)"
                            : "Saving needs the Mendix upload API or the file chunk fallback"
                    }
                    onClick={() => run({ type: "save" })}
                    disabled={!s.dirty || !s.canSave || s.working}
                    className="mx-ss-save"
                />
            )}
            <ToolButton
                icon="download"
                title="Download as a file"
                onClick={() => run({ type: "download" })}
                disabled={s.working}
            />
            {s.editable && (
                <Fragment>
                    <span className="mx-ss-quick-sep" />
                    <ToolButton
                        icon="undo"
                        title="Undo (Ctrl+Z)"
                        onClick={() => run({ type: "undo" })}
                        disabled={!s.canUndo || s.working}
                    />
                    <ToolButton
                        icon="redo"
                        title="Redo (Ctrl+Y)"
                        onClick={() => run({ type: "redo" })}
                        disabled={!s.canRedo || s.working}
                    />
                </Fragment>
            )}
        </div>
    );

    let body: ReactNode = null;
    if (tab === "Home") {
        body = (
            <Fragment>
                <Group label="Clipboard">
                    <ToolButton
                        large
                        icon="paste"
                        label="Paste"
                        title="Paste (Ctrl+V)"
                        onClick={() => run({ type: "paste" })}
                        disabled={edit}
                    />
                    <Stack>
                        <ToolButton
                            icon="cut"
                            label="Cut"
                            title="Cut (Ctrl+X)"
                            onClick={() => run({ type: "cut" })}
                            disabled={edit}
                        />
                        <ToolButton
                            icon="copy"
                            label="Copy"
                            title="Copy (Ctrl+C)"
                            onClick={() => run({ type: "copy" })}
                        />
                    </Stack>
                </Group>
                <Group label="Font">
                    <Stack>
                        <Row>
                            <select
                                className="mx-ss-select mx-ss-font"
                                aria-label="Font"
                                value={f.fontName ?? "Calibri"}
                                disabled={edit}
                                onChange={e => run({ type: "font", name: e.target.value })}
                            >
                                {(FONT_NAMES.includes(f.fontName ?? "Calibri")
                                    ? FONT_NAMES
                                    : [f.fontName!, ...FONT_NAMES]
                                ).map(n => (
                                    <option key={n} value={n} style={{ fontFamily: n }}>
                                        {n}
                                    </option>
                                ))}
                            </select>
                            <select
                                className="mx-ss-select mx-ss-size"
                                aria-label="Font size"
                                value={f.fontSize ?? 11}
                                disabled={edit}
                                onChange={e => run({ type: "fontSize", size: Number(e.target.value) })}
                            >
                                {(FONT_SIZES.includes(f.fontSize ?? 11)
                                    ? FONT_SIZES
                                    : [...FONT_SIZES, f.fontSize!].sort((a, b) => a - b)
                                ).map(n => (
                                    <option key={n} value={n}>
                                        {n}
                                    </option>
                                ))}
                            </select>
                            <ToolButton
                                label="A▲"
                                title="Increase font size"
                                onClick={() => run({ type: "fontStep", delta: 1 })}
                                disabled={edit}
                            />
                            <ToolButton
                                label="A▼"
                                title="Decrease font size"
                                onClick={() => run({ type: "fontStep", delta: -1 })}
                                disabled={edit}
                            />
                        </Row>
                        <Row>
                            <ToolButton
                                label={<b>B</b>}
                                title="Bold (Ctrl+B)"
                                active={!!f.bold}
                                onClick={() => run({ type: "toggle", prop: "bold" })}
                                disabled={edit}
                            />
                            <ToolButton
                                label={<i>I</i>}
                                title="Italic (Ctrl+I)"
                                active={!!f.italic}
                                onClick={() => run({ type: "toggle", prop: "italic" })}
                                disabled={edit}
                            />
                            <ToolButton
                                label={<u>U</u>}
                                title="Underline (Ctrl+U)"
                                active={!!f.underline}
                                onClick={() => run({ type: "toggle", prop: "underline" })}
                                disabled={edit}
                            />
                            <ToolButton
                                label={<s>S</s>}
                                title="Strikethrough"
                                active={!!f.strike}
                                onClick={() => run({ type: "toggle", prop: "strike" })}
                                disabled={edit}
                            />
                            <Dropdown
                                icon="border"
                                title="Borders"
                                disabled={edit}
                                onClick={() => run({ type: "border", kind: "bottom", color: borderColor })}
                            >
                                {close => (
                                    <Fragment>
                                        {BORDER_ITEMS.map(([kind, label]) => (
                                            <MenuItem
                                                key={kind}
                                                onClick={() => {
                                                    run({ type: "border", kind, color: borderColor });
                                                    close();
                                                }}
                                            >
                                                {label}
                                            </MenuItem>
                                        ))}
                                        <MenuSeparator />
                                        <MenuHeading>Line color</MenuHeading>
                                        <ColorPicker
                                            noneLabel="Automatic"
                                            onPick={c => {
                                                setBorderColor(c);
                                            }}
                                        />
                                    </Fragment>
                                )}
                            </Dropdown>
                            <Dropdown
                                icon="fill"
                                title="Fill color"
                                disabled={edit}
                                className="mx-ss-color-dd"
                                onClick={() => run({ type: "fill", color: "#FFFF00" })}
                            >
                                {close => (
                                    <ColorPicker
                                        noneLabel="No fill"
                                        onPick={c => {
                                            run({ type: "fill", color: c });
                                            close();
                                        }}
                                    />
                                )}
                            </Dropdown>
                            <Dropdown
                                label={<span className="mx-ss-fontcolor">A</span>}
                                title="Font color"
                                disabled={edit}
                                onClick={() => run({ type: "fontColor", color: "#C00000" })}
                            >
                                {close => (
                                    <ColorPicker
                                        noneLabel="Automatic"
                                        onPick={c => {
                                            run({ type: "fontColor", color: c });
                                            close();
                                        }}
                                    />
                                )}
                            </Dropdown>
                        </Row>
                    </Stack>
                </Group>
                <Group label="Alignment">
                    <Stack>
                        <Row>
                            <ToolButton
                                icon="alignTop"
                                title="Top align"
                                active={f.vAlign === "top"}
                                onClick={() => run({ type: "vAlign", value: "top" })}
                                disabled={edit}
                            />
                            <ToolButton
                                icon="alignMiddle"
                                title="Middle align"
                                active={f.vAlign === "center"}
                                onClick={() => run({ type: "vAlign", value: "center" })}
                                disabled={edit}
                            />
                            <ToolButton
                                icon="alignBottom"
                                title="Bottom align"
                                active={!f.vAlign || f.vAlign === "bottom"}
                                onClick={() => run({ type: "vAlign", value: "bottom" })}
                                disabled={edit}
                            />
                            <ToolButton
                                icon="wrap"
                                label="Wrap Text"
                                title="Wrap text"
                                active={!!f.wrap}
                                onClick={() => run({ type: "toggle", prop: "wrap" })}
                                disabled={edit}
                            />
                        </Row>
                        <Row>
                            <ToolButton
                                icon="alignLeft"
                                title="Align left"
                                active={f.hAlign === "left"}
                                onClick={() => run({ type: "hAlign", value: "left" })}
                                disabled={edit}
                            />
                            <ToolButton
                                icon="alignCenter"
                                title="Center"
                                active={f.hAlign === "center"}
                                onClick={() => run({ type: "hAlign", value: "center" })}
                                disabled={edit}
                            />
                            <ToolButton
                                icon="alignRight"
                                title="Align right"
                                active={f.hAlign === "right"}
                                onClick={() => run({ type: "hAlign", value: "right" })}
                                disabled={edit}
                            />
                            <ToolButton
                                icon="indentLess"
                                title="Decrease indent"
                                onClick={() => run({ type: "indent", delta: -1 })}
                                disabled={edit}
                            />
                            <ToolButton
                                icon="indentMore"
                                title="Increase indent"
                                onClick={() => run({ type: "indent", delta: 1 })}
                                disabled={edit}
                            />
                            <Dropdown
                                icon="merge"
                                label="Merge & Center"
                                title="Merge and center"
                                disabled={edit}
                                onClick={() => run({ type: "merge", mode: "center" })}
                            >
                                {close => (
                                    <Fragment>
                                        {(
                                            [
                                                ["center", "Merge & Center"],
                                                ["across", "Merge Across"],
                                                ["merge", "Merge Cells"],
                                                ["unmerge", "Unmerge Cells"]
                                            ] as const
                                        ).map(([mode, label]) => (
                                            <MenuItem
                                                key={mode}
                                                onClick={() => {
                                                    run({ type: "merge", mode });
                                                    close();
                                                }}
                                            >
                                                {label}
                                            </MenuItem>
                                        ))}
                                    </Fragment>
                                )}
                            </Dropdown>
                        </Row>
                    </Stack>
                </Group>
                <Group label="Number">
                    <Stack>
                        <select
                            className="mx-ss-select mx-ss-numfmt"
                            aria-label="Number format"
                            value={s.numberFormatIndex}
                            disabled={edit}
                            onChange={e => run({ type: "numFmt", index: Number(e.target.value) })}
                        >
                            {s.numberFormatIndex < 0 && <option value={-1}>Custom</option>}
                            {NUMBER_FORMATS.map((n, i) => (
                                <option key={n.label} value={i}>
                                    {n.label}
                                </option>
                            ))}
                        </select>
                        <Row>
                            <ToolButton
                                label="%"
                                title="Percent style"
                                onClick={() => run({ type: "percent" })}
                                disabled={edit}
                            />
                            <ToolButton
                                label=","
                                title="Comma style"
                                onClick={() => run({ type: "comma" })}
                                disabled={edit}
                            />
                            <ToolButton
                                label=".0→"
                                title="Increase decimal"
                                onClick={() => run({ type: "decInc" })}
                                disabled={edit}
                            />
                            <ToolButton
                                label="←.0"
                                title="Decrease decimal"
                                onClick={() => run({ type: "decDec" })}
                                disabled={edit}
                            />
                        </Row>
                    </Stack>
                </Group>
                <Group label="Styles">
                    <Dropdown
                        large
                        icon="styles"
                        label="Cell Styles"
                        title="Cell styles"
                        disabled={edit}
                        className="mx-ss-styles-dd"
                    >
                        {close => (
                            <div className="mx-ss-style-gallery">
                                {Array.from(new Set(CELL_STYLES.map(p => p.group))).map(group => (
                                    <Fragment key={group}>
                                        <MenuHeading>{group}</MenuHeading>
                                        <div className="mx-ss-style-grid">
                                            {CELL_STYLES.filter(p => p.group === group).map(p => (
                                                <button
                                                    key={p.name}
                                                    type="button"
                                                    className="mx-ss-style-chip"
                                                    onMouseDown={e => e.preventDefault()}
                                                    style={{
                                                        background: p.format.fill,
                                                        color: p.format.color,
                                                        fontWeight: p.format.bold ? 700 : undefined,
                                                        fontStyle: p.format.italic ? "italic" : undefined,
                                                        fontSize: p.format.fontSize
                                                            ? Math.min(16, p.format.fontSize)
                                                            : undefined,
                                                        borderBottom: p.format.bottom
                                                            ? `2px ${
                                                                  p.format.bottom.style === "double"
                                                                      ? "double"
                                                                      : "solid"
                                                              } ${p.format.bottom.color ?? "#000"}`
                                                            : undefined
                                                    }}
                                                    onClick={() => {
                                                        run({ type: "cellStyle", name: p.name });
                                                        close();
                                                    }}
                                                >
                                                    {p.name}
                                                </button>
                                            ))}
                                        </div>
                                    </Fragment>
                                ))}
                            </div>
                        )}
                    </Dropdown>
                </Group>
                <Group label="Cells">
                    <Stack>
                        <Dropdown icon="insert" label="Insert" title="Insert cells, rows or columns" disabled={struct}>
                            {close => (
                                <Fragment>
                                    <MenuItem onClick={pick(close, { type: "insertRows" })}>
                                        Insert sheet rows above
                                    </MenuItem>
                                    <MenuItem onClick={pick(close, { type: "insertRowsBelow" })}>
                                        Insert sheet rows below
                                    </MenuItem>
                                    <MenuItem onClick={pick(close, { type: "insertCols" })}>
                                        Insert sheet columns left
                                    </MenuItem>
                                    <MenuItem onClick={pick(close, { type: "insertColsRight" })}>
                                        Insert sheet columns right
                                    </MenuItem>
                                    <MenuSeparator />
                                    <MenuItem onClick={pick(close, { type: "insertSheet" })}>Insert sheet</MenuItem>
                                </Fragment>
                            )}
                        </Dropdown>
                        <Dropdown icon="remove" label="Delete" title="Delete cells, rows or columns" disabled={struct}>
                            {close => (
                                <Fragment>
                                    <MenuItem onClick={pick(close, { type: "deleteRows" })}>Delete sheet rows</MenuItem>
                                    <MenuItem onClick={pick(close, { type: "deleteCols" })}>
                                        Delete sheet columns
                                    </MenuItem>
                                    <MenuSeparator />
                                    <MenuItem onClick={pick(close, { type: "deleteSheet" })}>Delete sheet</MenuItem>
                                </Fragment>
                            )}
                        </Dropdown>
                        <Dropdown
                            icon="format"
                            label="Format"
                            title="Row height, column width, visibility"
                            disabled={edit}
                        >
                            {close => (
                                <Fragment>
                                    <MenuHeading>Cell size</MenuHeading>
                                    <MenuItem onClick={pick(close, { type: "rowHeight" })}>Row height…</MenuItem>
                                    <MenuItem onClick={pick(close, { type: "autofitRows" })}>
                                        AutoFit row height
                                    </MenuItem>
                                    <MenuItem onClick={pick(close, { type: "colWidth" })}>Column width…</MenuItem>
                                    <MenuItem onClick={pick(close, { type: "autofitCols" })}>
                                        AutoFit column width
                                    </MenuItem>
                                    <MenuHeading>Visibility</MenuHeading>
                                    <MenuItem onClick={pick(close, { type: "hideRows" })}>Hide rows</MenuItem>
                                    <MenuItem onClick={pick(close, { type: "hideCols" })}>Hide columns</MenuItem>
                                    <MenuItem onClick={pick(close, { type: "unhideRows" })}>Unhide rows</MenuItem>
                                    <MenuItem onClick={pick(close, { type: "unhideCols" })}>Unhide columns</MenuItem>
                                    <MenuHeading>Organize</MenuHeading>
                                    <MenuItem disabled={struct} onClick={pick(close, { type: "moveRows", delta: -1 })}>
                                        Move rows up
                                    </MenuItem>
                                    <MenuItem disabled={struct} onClick={pick(close, { type: "moveRows", delta: 1 })}>
                                        Move rows down
                                    </MenuItem>
                                    <MenuItem disabled={struct} onClick={pick(close, { type: "moveCols", delta: -1 })}>
                                        Move columns left
                                    </MenuItem>
                                    <MenuItem disabled={struct} onClick={pick(close, { type: "moveCols", delta: 1 })}>
                                        Move columns right
                                    </MenuItem>
                                    <MenuSeparator />
                                    <MenuItem onClick={pick(close, { type: "renameSheet" })}>Rename sheet</MenuItem>
                                    <MenuItem onClick={pick(close, { type: "hideSheet" })}>Hide sheet</MenuItem>
                                    <MenuItem
                                        disabled={!s.hasHiddenSheets}
                                        onClick={pick(close, { type: "unhideSheet" })}
                                    >
                                        Unhide sheet…
                                    </MenuItem>
                                </Fragment>
                            )}
                        </Dropdown>
                    </Stack>
                </Group>
                <Group label="Editing">
                    <Stack>
                        <Dropdown
                            icon="sigma"
                            label="AutoSum"
                            title="AutoSum"
                            disabled={edit}
                            onClick={() => run({ type: "autosum", fn: "SUM" })}
                        >
                            {close => (
                                <Fragment>
                                    {["SUM", "AVERAGE", "COUNT", "MAX", "MIN"].map(fn => (
                                        <MenuItem key={fn} onClick={pick(close, { type: "autosum", fn })}>
                                            {fn === "COUNT"
                                                ? "Count Numbers"
                                                : fn.charAt(0) + fn.slice(1).toLowerCase()}
                                        </MenuItem>
                                    ))}
                                    <MenuSeparator />
                                    <MenuItem onClick={pick(close, { type: "insertFunction" })}>
                                        More functions…
                                    </MenuItem>
                                </Fragment>
                            )}
                        </Dropdown>
                        <Dropdown icon="eraser" label="Clear" title="Clear" disabled={edit}>
                            {close => (
                                <Fragment>
                                    <MenuItem onClick={pick(close, { type: "clear", what: "all" })}>Clear all</MenuItem>
                                    <MenuItem onClick={pick(close, { type: "clear", what: "formats" })}>
                                        Clear formats
                                    </MenuItem>
                                    <MenuItem onClick={pick(close, { type: "clear", what: "contents" })}>
                                        Clear contents
                                    </MenuItem>
                                </Fragment>
                            )}
                        </Dropdown>
                    </Stack>
                    <Stack>
                        <Dropdown icon="sortAsc" label="Sort & Filter" title="Sort and filter" disabled={s.working}>
                            {close => (
                                <Fragment>
                                    <MenuItem
                                        icon="sortAsc"
                                        disabled={struct}
                                        onClick={pick(close, { type: "sort", desc: false })}
                                    >
                                        {s.sortLabels[0]}
                                    </MenuItem>
                                    <MenuItem
                                        icon="sortDesc"
                                        disabled={struct}
                                        onClick={pick(close, { type: "sort", desc: true })}
                                    >
                                        {s.sortLabels[1]}
                                    </MenuItem>
                                    <MenuItem disabled={struct} onClick={pick(close, { type: "customSort" })}>
                                        Custom sort…
                                    </MenuItem>
                                    <MenuSeparator />
                                    <MenuItem
                                        icon="filter"
                                        checked={s.filterOn}
                                        onClick={pick(close, { type: "filter" })}
                                    >
                                        Filter
                                    </MenuItem>
                                    <MenuItem
                                        icon="clearFilter"
                                        disabled={!s.filtersActive}
                                        onClick={pick(close, { type: "clearFilters" })}
                                    >
                                        Clear filters
                                    </MenuItem>
                                </Fragment>
                            )}
                        </Dropdown>
                        <Dropdown icon="search" label="Find & Select" title="Find and replace">
                            {close => (
                                <Fragment>
                                    <MenuItem shortcut="Ctrl+F" onClick={pick(close, { type: "find" })}>
                                        Find…
                                    </MenuItem>
                                    <MenuItem
                                        shortcut="Ctrl+H"
                                        disabled={!s.editable}
                                        onClick={pick(close, { type: "replace" })}
                                    >
                                        Replace…
                                    </MenuItem>
                                </Fragment>
                            )}
                        </Dropdown>
                    </Stack>
                </Group>
            </Fragment>
        );
    } else if (tab === "Insert") {
        body = (
            <Fragment>
                <Group label="Tables">
                    <ToolButton
                        large
                        icon="pivot"
                        label="PivotTable"
                        title="Summarize data in a pivot table on a new sheet"
                        onClick={() => run({ type: "pivot" })}
                        disabled={edit}
                    />
                </Group>
                <Group label="Cells">
                    <Stack>
                        <ToolButton
                            icon="rows"
                            label="Rows"
                            title="Insert rows above the selection"
                            onClick={() => run({ type: "insertRows" })}
                            disabled={struct}
                        />
                        <ToolButton
                            icon="cols"
                            label="Columns"
                            title="Insert columns left of the selection"
                            onClick={() => run({ type: "insertCols" })}
                            disabled={struct}
                        />
                    </Stack>
                    <ToolButton
                        large
                        icon="sheet"
                        label="Sheet"
                        title="Insert a new sheet"
                        onClick={() => run({ type: "insertSheet" })}
                        disabled={struct}
                    />
                </Group>
                <Group label="Formula">
                    <ToolButton
                        large
                        icon="fx"
                        label="Function"
                        title="Insert a function"
                        onClick={() => run({ type: "insertFunction" })}
                        disabled={edit}
                    />
                </Group>
            </Fragment>
        );
    } else if (tab === "Formulas") {
        body = (
            <Fragment>
                <Group label="Function Library">
                    <ToolButton
                        large
                        icon="fx"
                        label="Insert Function"
                        title="Insert a function"
                        onClick={() => run({ type: "insertFunction" })}
                        disabled={edit}
                    />
                    <Dropdown large icon="sigma" label="AutoSum" title="AutoSum" disabled={edit}>
                        {close => (
                            <Fragment>
                                {["SUM", "AVERAGE", "COUNT", "MAX", "MIN"].map(fn => (
                                    <MenuItem key={fn} onClick={pick(close, { type: "autosum", fn })}>
                                        {fn}
                                    </MenuItem>
                                ))}
                            </Fragment>
                        )}
                    </Dropdown>
                    {FUNCTION_GROUPS.slice(1).map(g => (
                        <Dropdown
                            key={g.group}
                            label={g.group}
                            title={`${g.group} functions`}
                            disabled={edit}
                            className="mx-ss-fn-dd"
                        >
                            {close => (
                                <div className="mx-ss-fn-list">
                                    {g.names.map(name => (
                                        <MenuItem key={name} onClick={pick(close, { type: "insertFunction", name })}>
                                            {name}
                                        </MenuItem>
                                    ))}
                                </div>
                            )}
                        </Dropdown>
                    ))}
                </Group>
                <Group label="Formula Auditing">
                    <ToolButton
                        large
                        icon="eye"
                        label="Show Formulas"
                        title="Show formulas instead of results"
                        active={s.showFormulas}
                        onClick={() => run({ type: "showFormulas" })}
                    />
                </Group>
            </Fragment>
        );
    } else if (tab === "Data") {
        body = (
            <Fragment>
                <Group label="Sort & Filter">
                    <Stack>
                        <ToolButton
                            icon="sortAsc"
                            label={s.sortLabels[0]}
                            title={`Sort ${s.sortLabels[0]}`}
                            onClick={() => run({ type: "sort", desc: false })}
                            disabled={struct}
                        />
                        <ToolButton
                            icon="sortDesc"
                            label={s.sortLabels[1]}
                            title={`Sort ${s.sortLabels[1]}`}
                            onClick={() => run({ type: "sort", desc: true })}
                            disabled={struct}
                        />
                    </Stack>
                    <ToolButton
                        large
                        icon="sortAsc"
                        label="Sort"
                        title="Sort by several columns"
                        onClick={() => run({ type: "customSort" })}
                        disabled={struct}
                    />
                    <ToolButton
                        large
                        icon="filter"
                        label="Filter"
                        title="Turn column filters on or off"
                        active={s.filterOn}
                        onClick={() => run({ type: "filter" })}
                        disabled={s.working}
                    />
                    <ToolButton
                        icon="clearFilter"
                        label="Clear"
                        title="Clear all filters"
                        onClick={() => run({ type: "clearFilters" })}
                        disabled={!s.filtersActive}
                    />
                </Group>
                <Group label="Data Tools">
                    <ToolButton
                        large
                        icon="flash"
                        label="Flash Fill"
                        title="Fill the column from a pattern in your examples (Ctrl+E)"
                        onClick={() => run({ type: "flashFill" })}
                        disabled={edit}
                    />
                    <ToolButton
                        large
                        icon="duplicates"
                        label="Remove Duplicates"
                        title="Delete rows with duplicate values"
                        onClick={() => run({ type: "removeDuplicates" })}
                        disabled={struct}
                    />
                </Group>
                <Group label="Headers">
                    <label className="mx-ss-check">
                        <input type="checkbox" checked={s.header} onChange={() => run({ type: "header" })} /> My data
                        has headers
                    </label>
                </Group>
                {s.canSendRows && (
                    <Group label="App">
                        <ToolButton
                            large
                            icon="send"
                            label="Send rows"
                            title="Send the rows of this sheet to the app in batches"
                            onClick={() => run({ type: "sendRows" })}
                            disabled={s.working}
                        />
                    </Group>
                )}
            </Fragment>
        );
    } else if (tab === "Review") {
        body = (
            <Group label="Proofing">
                <ToolButton
                    large
                    icon="spell"
                    label="Spelling"
                    title="Check spelling (F7)"
                    onClick={() => run({ type: "spelling" })}
                    disabled={edit}
                />
            </Group>
        );
    } else {
        body = (
            <Fragment>
                <Group label="Show">
                    <Stack>
                        <label className="mx-ss-check">
                            <input type="checkbox" checked={s.gridlines} onChange={() => run({ type: "gridlines" })} />{" "}
                            Gridlines
                        </label>
                        <label className="mx-ss-check">
                            <input
                                type="checkbox"
                                checked={s.showFormulas}
                                onChange={() => run({ type: "showFormulas" })}
                            />{" "}
                            Formulas
                        </label>
                    </Stack>
                </Group>
                <Group label="Zoom">
                    <ToolButton
                        large
                        icon="zoomIn"
                        label="Zoom In"
                        title="Zoom in"
                        onClick={() => run({ type: "zoom", value: "in" })}
                    />
                    <ToolButton
                        large
                        icon="zoomOut"
                        label="Zoom Out"
                        title="Zoom out"
                        onClick={() => run({ type: "zoom", value: "out" })}
                    />
                    <Stack>
                        <ToolButton
                            label="100%"
                            title="Zoom to 100%"
                            onClick={() => run({ type: "zoom", value: 1 })}
                            active={s.zoom === 1}
                        />
                        <ToolButton
                            label="Selection"
                            title="Zoom to the selected columns"
                            onClick={() => run({ type: "zoom", value: "selection" })}
                        />
                    </Stack>
                </Group>
                <Group label="Window">
                    <Dropdown large icon="freeze" label="Freeze Panes" title="Freeze panes">
                        {close => (
                            <Fragment>
                                <MenuItem onClick={pick(close, { type: "freeze", mode: "panes" })}>
                                    Freeze panes (above and left of the selection)
                                </MenuItem>
                                <MenuItem onClick={pick(close, { type: "freeze", mode: "topRow" })}>
                                    Freeze top row
                                </MenuItem>
                                <MenuItem onClick={pick(close, { type: "freeze", mode: "firstCol" })}>
                                    Freeze first column
                                </MenuItem>
                                <MenuItem disabled={!s.frozen} onClick={pick(close, { type: "freeze", mode: "none" })}>
                                    Unfreeze panes
                                </MenuItem>
                            </Fragment>
                        )}
                    </Dropdown>
                </Group>
            </Fragment>
        );
    }

    return (
        <div className="mx-ss-ribbon">
            <div className="mx-ss-tabs-row">
                {fileGroup}
                <div className="mx-ss-ribbon-tabs" role="tablist">
                    {TABS.map(t => (
                        <button
                            key={t}
                            type="button"
                            role="tab"
                            aria-selected={t === tab}
                            className={`mx-ss-ribbon-tab${t === tab ? " active" : ""}`}
                            onClick={() => setTab(t)}
                        >
                            {t}
                        </button>
                    ))}
                </div>
            </div>
            <div className="mx-ss-ribbon-body" role="toolbar" aria-label={`${tab} tools`}>
                {body}
            </div>
        </div>
    );
}

export { Icon };
