import { createElement, KeyboardEvent, ReactElement, useCallback, useEffect, useMemo, useRef, useState } from "react";
import {
    CompactSelection,
    DataEditor,
    EditableGridCell,
    EditListItem,
    GridCell,
    GridCellKind,
    GridColumn,
    GridSelection,
    Item,
    Rectangle,
    Theme
} from "@glideapps/glide-data-grid";
import type { ListAttributeValue, ObjectItem } from "mendix";
import { attribute, contains, literal, or } from "mendix/filters/builders";

import { SmartSheetContainerProps } from "../../typings/SmartSheetProps";
import { buildColumns, buildKeyColumn } from "../engine/columns";
import { useChangeTracker } from "../engine/changeTracker";
import {
    exportCsv,
    exportExcel,
    ExportSource,
    ImportPlan,
    ParsedFile,
    readSpreadsheetFile,
    reconcile
} from "../engine/importExport";
import type { MxValue, PendingCell, SheetColumn } from "../engine/types";
import { formatValue, parseText, toJson, valuesEqual } from "../engine/valueCodec";
import { EnumCellData, enumCellRenderer, makeEnumCell } from "../components/EnumCell";
import { ImportDialog } from "../components/ImportDialog";
import { Toolbar } from "../components/Toolbar";
import { SheetEngineClient } from "../worker/client";
import { useActionPump } from "../shared/useActionPump";
import { ensurePortal, gridTheme } from "../shared/theme";

const LOAD_AHEAD_ROWS = 20;

type ExportKind = "xlsx" | "csv";

const customRenderers = [enumCellRenderer];

export function DataSourceSheet(props: SmartSheetContainerProps): ReactElement {
    const datasource = props.datasource!;
    const [client] = useState(() => new SheetEngineClient());
    useEffect(() => () => client.terminate(), [client]);
    const pump = useActionPump(props.rowsPayloadAttribute, props.onRowsBatch);
    const batchSize = Math.max(10, props.batchSize || 1000);
    const batch = props.editMode === "batch";
    const pageSize = Math.max(10, props.pageSize || 100);

    const columns = useMemo(() => buildColumns(props.columns), [props.columns]);
    const keyColumn = useMemo(
        () => buildKeyColumn(props.keyAttribute as ListAttributeValue | undefined, props.keyCaption),
        [props.keyAttribute, props.keyCaption]
    );
    const tracker = useChangeTracker();

    const wrapperRef = useRef<HTMLDivElement>(null);
    const fileInputRef = useRef<HTMLInputElement>(null);
    const [widths, setWidths] = useState<Record<string, number>>({});
    const [fontFamily, setFontFamily] = useState<string | undefined>();
    const [search, setSearch] = useState("");
    const [busy, setBusy] = useState<string | undefined>();
    const [message, setMessage] = useState<{ tone: "info" | "error"; text: string } | undefined>();
    const [importFile, setImportFile] = useState<ParsedFile | undefined>();
    const [loadAllRequested, setLoadAllRequested] = useState(false);
    const [exportRequest, setExportRequest] = useState<ExportKind | undefined>();
    const [selection, setSelection] = useState<GridSelection>({
        columns: CompactSelection.empty(),
        rows: CompactSelection.empty()
    });

    const items: ObjectItem[] = useMemo(() => datasource.items ?? [], [datasource.items]);
    const itemsById = useMemo(() => new Map(items.map(item => [item.id as string, item])), [items]);
    const available = datasource.status === "available";

    /* ---------------- setup ---------------- */

    useEffect(() => {
        ensurePortal();
        if (wrapperRef.current) {
            setFontFamily(getComputedStyle(wrapperRef.current).fontFamily || undefined);
        }
    }, []);

    useEffect(() => {
        if (datasource.limit === undefined || datasource.limit < pageSize) {
            datasource.setLimit(pageSize);
        }
        // eslint-disable-next-line react-hooks/exhaustive-deps
    }, [pageSize]);

    /* ---------------- values ---------------- */

    const valueOf = useCallback(
        (item: ObjectItem, column: SheetColumn): MxValue => {
            if (column.index >= 0) {
                const pending = tracker.get(item.id, column.index);
                if (pending) {
                    return pending.value;
                }
            }
            return column.attribute.get(item).value as MxValue;
        },
        [tracker]
    );

    /* ---------------- search ---------------- */

    const searchable = useMemo(() => {
        const list = columns.filter(
            c => c.filterable && (c.attribute.type === "String" || c.attribute.type === "HashString")
        );
        if (
            keyColumn?.filterable &&
            keyColumn.attribute.type === "String" &&
            !list.some(c => c.attribute.id === keyColumn.attribute.id)
        ) {
            list.push(keyColumn);
        }
        return list;
    }, [columns, keyColumn]);

    useEffect(() => {
        if (!props.enableSearch || searchable.length === 0) {
            return;
        }
        const handle = window.setTimeout(() => {
            const text = search.trim();
            if (!text) {
                datasource.setFilter(undefined);
                return;
            }
            const conditions = searchable.map(c => contains(attribute(c.attribute.id), literal(text)));
            datasource.setFilter(conditions.length === 1 ? conditions[0] : or(...conditions));
        }, 350);
        return () => window.clearTimeout(handle);
        // eslint-disable-next-line react-hooks/exhaustive-deps
    }, [search, searchable, props.enableSearch]);

    /* ---------------- sorting ---------------- */

    const sortInstruction = datasource.sortOrder?.[0];

    const onHeaderClicked = useCallback(
        (colIndex: number) => {
            const column = columns[colIndex];
            if (!column?.sortable) {
                return;
            }
            const [currentId, currentDir] = sortInstruction ?? [];
            if (currentId !== column.attribute.id) {
                datasource.setSortOrder([[column.attribute.id, "asc"]]);
            } else if (currentDir === "asc") {
                datasource.setSortOrder([[column.attribute.id, "desc"]]);
            } else {
                datasource.setSortOrder(undefined);
            }
        },
        [columns, datasource, sortInstruction]
    );

    /* ---------------- grid columns ---------------- */

    const gridColumns: GridColumn[] = useMemo(
        () =>
            columns.map(column => {
                let suffix = "";
                if (sortInstruction && sortInstruction[0] === column.attribute.id) {
                    suffix = sortInstruction[1] === "asc" ? "  ▲" : "  ▼";
                }
                return {
                    id: column.id,
                    title: column.title + suffix,
                    width: widths[column.id] ?? column.width,
                    themeOverride: column.editable ? undefined : { bgHeader: "#F3F4F7" }
                };
            }),
        [columns, widths, sortInstruction]
    );

    /* ---------------- cells ---------------- */

    const getCellContent = useCallback(
        ([col, row]: Item): GridCell => {
            const item = items[row];
            const column = columns[col];
            if (!item || !column) {
                return { kind: GridCellKind.Loading, allowOverlay: false };
            }
            const editableValue = column.attribute.get(item);
            if (editableValue.status === "loading") {
                return { kind: GridCellKind.Loading, allowOverlay: false };
            }
            const pending = tracker.get(item.id, col);
            const value = pending ? pending.value : (editableValue.value as MxValue);
            const readonly = !column.editable || editableValue.readOnly || editableValue.status !== "available";
            const error = pending?.error ?? editableValue.validation;
            const themeOverride: Partial<Theme> | undefined = error
                ? { bgCell: "#FDECEC", textDark: "#B3261E" }
                : pending
                ? { bgCell: "#FFF4CC" }
                : readonly
                ? { textDark: "#6C717E" }
                : undefined;

            if (column.kind === "boolean") {
                return {
                    kind: GridCellKind.Boolean,
                    data: value === true,
                    allowOverlay: false,
                    readonly,
                    themeOverride
                };
            }
            const display = pending?.error ? pending.raw : formatValue(column, value);
            if (column.kind === "enum") {
                return {
                    ...makeEnumCell(
                        typeof value === "string" ? value : "",
                        display,
                        column.options,
                        props.columns[col].required,
                        readonly
                    ),
                    themeOverride
                };
            }
            return {
                kind: GridCellKind.Text,
                data: display,
                displayData: display,
                allowOverlay: true,
                readonly,
                contentAlign: column.kind === "number" ? "right" : undefined,
                themeOverride
            };
        },
        [items, columns, tracker, props.columns]
    );

    /* ---------------- editing ---------------- */

    const toPending = useCallback((column: SheetColumn, newCell: EditableGridCell): PendingCell => {
        let raw: string;
        if (newCell.kind === GridCellKind.Boolean) {
            const value = newCell.data === true;
            return { value, raw: String(value), error: column.validate(value) };
        } else if (newCell.kind === GridCellKind.Custom) {
            const data = newCell.data as EnumCellData;
            raw = data.value.startsWith("\u0000") ? data.value.slice(1) : data.value;
        } else if (newCell.kind === GridCellKind.Text) {
            raw = newCell.data;
        } else {
            raw = String((newCell as { data?: unknown }).data ?? "");
        }
        const parsed = parseText(column, raw);
        if (!parsed.ok) {
            return { value: undefined, raw, error: parsed.error };
        }
        return { value: parsed.value, raw, error: column.validate(parsed.value) };
    }, []);

    const runRowAction = useCallback(
        (item: ObjectItem) => {
            const action = props.onRowChange?.get(item);
            if (action?.canExecute && !action.isExecuting) {
                action.execute();
            }
        },
        [props.onRowChange]
    );

    /** Writes values straight to the objects (immediate mode, or import in immediate mode). */
    const writeImmediately = useCallback(
        (writes: Array<{ item: ObjectItem; column: SheetColumn; cell: PendingCell }>) => {
            const rows = new Map<string, ObjectItem>();
            const edits: Array<{ rowId: string; col: number; after: PendingCell | undefined }> = [];
            writes.forEach(({ item, column, cell }) => {
                if (cell.error) {
                    edits.push({ rowId: item.id, col: column.index, after: cell });
                    return;
                }
                const editable = column.attribute.get(item);
                if (editable.readOnly) {
                    return;
                }
                editable.setValue(cell.value as never);
                if (tracker.get(item.id, column.index)) {
                    edits.push({ rowId: item.id, col: column.index, after: undefined });
                }
                rows.set(item.id, item);
            });
            tracker.apply(edits);
            rows.forEach(runRowAction);
        },
        [tracker, runRowAction]
    );

    const handleEdits = useCallback(
        (list: ReadonlyArray<{ location: Item; value: EditableGridCell }>) => {
            const writes: Array<{ item: ObjectItem; column: SheetColumn; cell: PendingCell }> = [];
            list.forEach(({ location: [col, row], value }) => {
                const item = items[row];
                const column = columns[col];
                if (!item || !column || !column.editable || column.attribute.get(item).readOnly) {
                    return;
                }
                writes.push({ item, column, cell: toPending(column, value) });
            });
            if (writes.length === 0) {
                return;
            }
            if (!batch) {
                writeImmediately(writes);
                return;
            }
            tracker.apply(
                writes.map(({ item, column, cell }) => {
                    const original = column.attribute.get(item).value as MxValue;
                    const backToOriginal = !cell.error && valuesEqual(cell.value, original);
                    return { rowId: item.id, col: column.index, after: backToOriginal ? undefined : cell };
                })
            );
        },
        [items, columns, toPending, batch, tracker, writeImmediately]
    );

    const onCellEdited = useCallback(
        (location: Item, value: EditableGridCell) => handleEdits([{ location, value }]),
        [handleEdits]
    );

    const onCellsEdited = useCallback(
        (list: readonly EditListItem[]) => {
            handleEdits(list);
            return true;
        },
        [handleEdits]
    );

    /* ---------------- save / discard ---------------- */

    const save = useCallback(() => {
        if (!batch || tracker.errorCount > 0 || tracker.changedCellCount === 0) {
            return;
        }
        const log: Array<Record<string, unknown>> = [];
        const savedRows: string[] = [];
        const savedItems: ObjectItem[] = [];
        let notLoaded = 0;
        tracker.pending.forEach((cells, rowId) => {
            const item = itemsById.get(rowId);
            if (!item) {
                notLoaded++;
                return;
            }
            cells.forEach((cell, colIndex) => {
                const column = columns[colIndex];
                if (!column) {
                    return;
                }
                const editable = column.attribute.get(item);
                if (editable.readOnly) {
                    return;
                }
                log.push({
                    key: keyColumn ? toJson(keyColumn.attribute.get(item).value as MxValue) : null,
                    objectId: item.id,
                    column: column.title,
                    oldValue: toJson(editable.value as MxValue),
                    newValue: toJson(cell.value)
                });
                editable.setValue(cell.value as never);
            });
            savedRows.push(rowId);
            savedItems.push(item);
        });

        savedItems.forEach(runRowAction);
        if (props.changeLogAttribute && !props.changeLogAttribute.readOnly) {
            props.changeLogAttribute.setValue(JSON.stringify(log));
        }
        if (props.onSaveComplete?.canExecute) {
            props.onSaveComplete.execute();
        }
        tracker.discardRows(savedRows);
        setMessage(
            notLoaded > 0
                ? {
                      tone: "error",
                      text: `Saved ${savedRows.length} rows. ${notLoaded} changed rows are hidden by the current search – clear the search and save again.`
                  }
                : { tone: "info", text: `Saved ${log.length} changes in ${savedRows.length} rows.` }
        );
    }, [batch, tracker, itemsById, columns, keyColumn, runRowAction, props.changeLogAttribute, props.onSaveComplete]);

    const discard = useCallback(() => {
        tracker.clear();
        setMessage(undefined);
    }, [tracker]);

    /* ---------------- incremental loading ---------------- */

    const onVisibleRegionChanged = useCallback(
        (range: Rectangle) => {
            if (available && datasource.hasMoreItems && range.y + range.height >= items.length - LOAD_AHEAD_ROWS) {
                datasource.setLimit((datasource.limit ?? items.length) + pageSize);
            }
        },
        [available, datasource, items.length, pageSize]
    );

    const requestAllRows = useCallback(() => {
        if (datasource.hasMoreItems) {
            datasource.setLimit(undefined);
        }
    }, [datasource]);

    const allLoaded = available && !datasource.hasMoreItems;

    /* ---------------- export ---------------- */

    const exportSource = useCallback(
        (): ExportSource => ({
            columns,
            keyColumn,
            items,
            valueOf,
            sheetName: props.sheetTitle?.value || props.exportFileName || "SmartSheet"
        }),
        [columns, keyColumn, items, valueOf, props.sheetTitle, props.exportFileName]
    );

    useEffect(() => {
        if (!exportRequest || !allLoaded) {
            return;
        }
        const kind = exportRequest;
        setExportRequest(undefined);
        const fileName = props.exportFileName || "SmartSheet";
        setBusy(`Exporting ${items.length} rows…`);
        const run =
            kind === "xlsx"
                ? exportExcel(exportSource(), fileName, client)
                : Promise.resolve(exportCsv(exportSource(), fileName));
        run.then(
            () => setBusy(undefined),
            error => {
                setBusy(undefined);
                setMessage({ tone: "error", text: `Export failed: ${error?.message ?? error}` });
            }
        );
    }, [exportRequest, allLoaded, exportSource, items.length, props.exportFileName, client]);

    const startExport = useCallback(
        (kind: ExportKind) => {
            setMessage(undefined);
            if (datasource.hasMoreItems) {
                setBusy("Loading all rows for export…");
                requestAllRows();
            }
            setExportRequest(kind);
        },
        [datasource.hasMoreItems, requestAllRows]
    );

    /* ---------------- import ---------------- */

    const sendRowsToApp = useCallback(
        (purpose: "import" | "unmatched", headers: string[], rows: Array<{ rowNumber: number; values: unknown[] }>) => {
            const count = Math.ceil(rows.length / batchSize);
            return pump.start({
                label: purpose === "import" ? "Sending imported rows" : "Sending unmatched rows",
                count,
                complete: props.onRowsComplete,
                payload: i =>
                    JSON.stringify({
                        purpose,
                        batch: i + 1,
                        batches: count,
                        headers,
                        rows: rows.slice(i * batchSize, (i + 1) * batchSize).map(row => ({
                            rowNumber: row.rowNumber,
                            cells: row.values
                                .map((value, c) => ({ columnIndex: c + 1, column: headers[c] ?? "", value }))
                                .filter(cell => cell.value !== null && cell.value !== undefined && cell.value !== "")
                                .map(cell => ({
                                    ...cell,
                                    value: cell.value instanceof Date ? cell.value.toISOString() : String(cell.value)
                                }))
                        }))
                    }),
                onDone: sent =>
                    setMessage({
                        tone: "info",
                        text: `Sent ${rows.length.toLocaleString()} rows in ${sent} batches to the app.`
                    })
            });
        },
        [pump, batchSize, props.onRowsComplete]
    );

    const onFileChosen = useCallback(
        async (file: File | undefined) => {
            if (!file) {
                return;
            }
            setMessage(undefined);
            setBusy(`Reading ${file.name}…`);
            try {
                const parsed = await readSpreadsheetFile(file, client);
                if (parsed.headers.length === 0) {
                    throw new Error("The file is empty.");
                }
                const threshold = Math.max(1, props.serverImportThreshold || 2000);
                if (parsed.rows.length > threshold && pump.available) {
                    // too many rows to compare in the browser: let a microflow import them in batches
                    sendRowsToApp(
                        "import",
                        parsed.headers,
                        parsed.rows.map((values, i) => ({ rowNumber: i + 2, values }))
                    );
                } else {
                    if (parsed.rows.length > threshold) {
                        setMessage({
                            tone: "error",
                            text: `${parsed.rows.length.toLocaleString()} rows: configure Batch transfer (rows attribute and action) to import large files on the server.`
                        });
                    }
                    setImportFile(parsed);
                }
            } catch (error) {
                setMessage({ tone: "error", text: `Import failed: ${(error as Error)?.message ?? error}` });
            } finally {
                setBusy(undefined);
                if (fileInputRef.current) {
                    fileInputRef.current.value = "";
                }
            }
        },
        [client, props.serverImportThreshold, pump.available, sendRowsToApp]
    );

    const importPlan: ImportPlan | undefined = useMemo(
        () => (importFile ? reconcile({ file: importFile, columns, keyColumn, items, valueOf }) : undefined),
        [importFile, columns, keyColumn, items, valueOf]
    );

    useEffect(() => {
        if (loadAllRequested && allLoaded) {
            setLoadAllRequested(false);
        }
    }, [loadAllRequested, allLoaded]);

    const applyImport = useCallback(
        (sendUnmatched: boolean) => {
            if (!importPlan) {
                return;
            }
            const writes = importPlan.changes
                .filter(change => !change.column.attribute.get(change.item).readOnly)
                .map(change => ({
                    item: change.item,
                    column: change.column,
                    cell: { value: change.after, raw: formatValue(change.column, change.after) } as PendingCell
                }));
            if (batch) {
                tracker.apply(
                    writes.map(({ item, column, cell }) => {
                        const original = column.attribute.get(item).value as MxValue;
                        return {
                            rowId: item.id,
                            col: column.index,
                            after: valuesEqual(cell.value, original) ? undefined : cell
                        };
                    })
                );
            } else {
                writeImmediately(writes);
            }

            let unmatchedNote = "";
            if (sendUnmatched && importPlan.unmatched.length > 0 && pump.available && importFile) {
                const headers = importFile.headers;
                sendRowsToApp(
                    "unmatched",
                    headers,
                    importPlan.unmatched.map((record, i) => ({
                        rowNumber: i + 1,
                        values: headers.map(h => record[h] ?? null)
                    }))
                );
                unmatchedNote = ` ${importPlan.unmatched.length} unmatched rows are being sent to the app.`;
            }
            setImportFile(undefined);
            setMessage({
                tone: "info",
                text: `Imported ${writes.length} changed cells${
                    batch ? " – review and Save to apply" : ""
                }.${unmatchedNote}`
            });
        },
        [importPlan, importFile, batch, tracker, writeImmediately, pump.available, sendRowsToApp]
    );

    /* ---------------- keyboard ---------------- */

    const onKeyDown = useCallback(
        (e: KeyboardEvent<HTMLDivElement>) => {
            const target = e.target as HTMLElement;
            if (!batch || /^(INPUT|TEXTAREA|SELECT)$/.test(target.tagName)) {
                return;
            }
            const mod = e.ctrlKey || e.metaKey;
            if (!mod) {
                return;
            }
            const key = e.key.toLowerCase();
            if (key === "z" && !e.shiftKey) {
                e.preventDefault();
                tracker.undo();
            } else if (key === "y" || (key === "z" && e.shiftKey)) {
                e.preventDefault();
                tracker.redo();
            } else if (key === "s") {
                e.preventDefault();
                save();
            }
        },
        [batch, tracker, save]
    );

    /* ---------------- render ---------------- */

    const theme: Partial<Theme> = useMemo(
        () => gridTheme(props.accentColor, fontFamily),
        [props.accentColor, fontFamily]
    );

    const statusText = useMemo(() => {
        const count = datasource.hasMoreItems ? `${items.length}+ rows` : `${items.length} rows`;
        if (!batch) {
            return count;
        }
        const parts = [count];
        if (tracker.changedCellCount > 0) {
            parts.push(`${tracker.changedCellCount} unsaved changes in ${tracker.changedRowIds.length} rows`);
        }
        if (tracker.errorCount > 0) {
            parts.push(`${tracker.errorCount} errors`);
        }
        return parts.join(" · ");
    }, [
        items.length,
        datasource.hasMoreItems,
        batch,
        tracker.changedCellCount,
        tracker.changedRowIds.length,
        tracker.errorCount
    ]);

    const firstError = useMemo(() => {
        for (const [rowId, cells] of tracker.pending) {
            for (const [col, cell] of cells) {
                if (cell.error) {
                    const row = items.findIndex(i => i.id === rowId);
                    return `Row ${row >= 0 ? row + 1 : "?"}, ${columns[col]?.title}: ${cell.error}`;
                }
            }
        }
        return undefined;
    }, [tracker.pending, items, columns]);

    return (
        <div
            ref={wrapperRef}
            className={`mx-smartsheet ${props.class ?? ""}`.trim()}
            style={props.style}
            onKeyDown={onKeyDown}
        >
            <Toolbar
                title={props.sheetTitle?.value}
                batch={batch}
                busy={busy}
                search={
                    props.enableSearch && searchable.length > 0
                        ? { value: search, onChange: setSearch, placeholder: "Search…" }
                        : undefined
                }
                changedCells={tracker.changedCellCount}
                changedRows={tracker.changedRowIds.length}
                errors={tracker.errorCount}
                canUndo={tracker.canUndo}
                canRedo={tracker.canRedo}
                onUndo={tracker.undo}
                onRedo={tracker.redo}
                onSave={save}
                onDiscard={discard}
                onImport={props.enableImport ? () => fileInputRef.current?.click() : undefined}
                onExportExcel={props.enableExportExcel ? () => startExport("xlsx") : undefined}
                onExportCsv={props.enableExportCsv ? () => startExport("csv") : undefined}
                disabled={!!busy}
            />
            {props.enableImport && (
                <input
                    ref={fileInputRef}
                    type="file"
                    accept=".xlsx,.csv,text/csv,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                    className="mx-smartsheet-file"
                    tabIndex={-1}
                    onChange={e => onFileChosen(e.target.files?.[0])}
                />
            )}
            <div className="mx-smartsheet-grid" style={{ height: Math.max(120, props.height || 520) }}>
                <DataEditor
                    columns={gridColumns}
                    rows={items.length}
                    getCellContent={getCellContent}
                    onCellEdited={onCellEdited}
                    onCellsEdited={onCellsEdited}
                    customRenderers={customRenderers}
                    getCellsForSelection
                    onPaste={props.allowPaste}
                    fillHandle={props.allowFillHandle}
                    rowMarkers={props.showRowNumbers ? "number" : "none"}
                    freezeColumns={Math.min(Math.max(0, props.freezeColumns || 0), columns.length)}
                    rowHeight={Math.max(24, props.rowHeight || 34)}
                    headerHeight={36}
                    smoothScrollX
                    smoothScrollY
                    width="100%"
                    height="100%"
                    theme={theme}
                    gridSelection={selection}
                    onGridSelectionChange={setSelection}
                    onHeaderClicked={onHeaderClicked}
                    onVisibleRegionChanged={onVisibleRegionChanged}
                    onColumnResize={(column, newSize) => setWidths(w => ({ ...w, [column.id as string]: newSize }))}
                    keybindings={{ search: false, selectAll: true, copy: true, paste: props.allowPaste }}
                />
            </div>
            <div className="mx-smartsheet-statusbar" aria-live="polite">
                <span>{statusText}</span>
                {firstError && <span className="mx-smartsheet-status-error">{firstError}</span>}
                {!firstError && message && (
                    <span
                        className={
                            message.tone === "error" ? "mx-smartsheet-status-error" : "mx-smartsheet-status-info"
                        }
                    >
                        {message.text}
                    </span>
                )}
                {datasource.status === "loading" && <span className="mx-smartsheet-status-info">Loading…</span>}
                {pump.state && (
                    <span className="mx-smartsheet-status-info">
                        {pump.state.label}: batch {pump.state.index + 1} of {pump.state.count}{" "}
                        <button type="button" className="btn btn-link mx-smartsheet-link" onClick={pump.cancel}>
                            Stop
                        </button>
                    </span>
                )}
            </div>
            {importPlan && (
                <ImportDialog
                    plan={importPlan}
                    partial={!!datasource.hasMoreItems}
                    loadingAll={loadAllRequested}
                    onLoadAll={() => {
                        setLoadAllRequested(true);
                        requestAllRows();
                    }}
                    canSendUnmatched={pump.available}
                    batch={batch}
                    onApply={applyImport}
                    onCancel={() => setImportFile(undefined)}
                />
            )}
        </div>
    );
}
