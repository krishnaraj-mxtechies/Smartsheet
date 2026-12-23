import {
    createElement,
    Fragment,
    KeyboardEvent,
    ReactElement,
    useCallback,
    useEffect,
    useMemo,
    useRef,
    useState
} from "react";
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
import { SmartSheetContainerProps } from "../../typings/SmartSheetProps";
import { SheetEngineClient } from "../worker/client";
import { ParsedWorkbook, CellValue, K_BOOL, K_DATE, K_EMPTY, K_ERR, K_NUM } from "../xlsx/types";
import { colName } from "../xlsx/xml";
import { canUploadDirectly, downloadBytes, fetchFile, fileChunks, uploadToFileDocument } from "../shared/mxFile";
import { PumpJob, useActionPump } from "../shared/useActionPump";
import { ensurePortal, gridTheme } from "../shared/theme";
import { cellJson, filterRows, parseInput, SheetModel, WorkbookModel } from "./model";

type Busy = { text: string } | undefined;
type Message = { tone: "info" | "error"; text: string } | undefined;

interface HeaderMenu {
    col: number;
    x: number;
    y: number;
    renaming?: string;
}

function useDebounced<T>(value: T, ms: number): T {
    const [v, setV] = useState(value);
    useEffect(() => {
        const t = window.setTimeout(() => setV(value), ms);
        return () => window.clearTimeout(t);
    }, [value, ms]);
    return v;
}

const EMPTY_SELECTION: GridSelection = { columns: CompactSelection.empty(), rows: CompactSelection.empty() };

function rowsJob(
    model: WorkbookModel,
    sheetIndexes: number[],
    headerRows: number,
    batchSize: number,
    complete: PumpJob["complete"]
): PumpJob {
    const parts = sheetIndexes.map(index => {
        const sheet = model.sheets[index];
        const rows = sheet.rowOrder.subarray(headerRows);
        const headers = Array.from(sheet.colOrder, (phys, j) =>
            headerRows ? sheet.text(sheet.rowOrder[0], phys) || colName(j) : colName(j)
        );
        return { sheet, rows, headers, batches: Math.ceil(rows.length / batchSize) };
    });
    const count = parts.reduce((n, p) => n + p.batches, 0);
    return {
        label: "Sending rows",
        count,
        complete,
        payload: i => {
            let k = i;
            const part = parts.find(p => (k < p.batches ? true : ((k -= p.batches), false)))!;
            const { sheet, rows, headers } = part;
            const from = k * batchSize;
            const to = Math.min(rows.length, from + batchSize);
            const out: unknown[] = [];
            for (let i2 = from; i2 < to; i2++) {
                const r = rows[i2];
                const cells: unknown[] = [];
                sheet.colOrder.forEach((phys, j) => {
                    const value = cellJson(sheet, r, phys);
                    if (value !== null) {
                        cells.push({ columnIndex: j + 1, column: headers[j], value: String(value) });
                    }
                });
                out.push({ rowNumber: i2 + 1 + headerRows, cells });
            }
            return JSON.stringify({
                sheet: sheet.name,
                sheetIndex: sheet.index + 1,
                batch: i + 1,
                batches: count,
                headers,
                rows: out
            });
        }
    };
}

export function WorkbookSheet(props: SmartSheetContainerProps): ReactElement {
    const [client] = useState(() => new SheetEngineClient());
    useEffect(() => () => client.terminate(), [client]);

    const wrapperRef = useRef<HTMLDivElement>(null);
    const fileInputRef = useRef<HTMLInputElement>(null);
    const [model, setModel] = useState<WorkbookModel>();
    const [, setVersion] = useState(0);
    const bump = useCallback(() => setVersion(v => v + 1), []);
    const [active, setActive] = useState(0);
    const [header, setHeader] = useState(props.firstRowIsHeader);
    const [busy, setBusy] = useState<Busy>();
    const [message, setMessage] = useState<Message>();
    const [fileName, setFileName] = useState<string>();
    const [localUnsaved, setLocalUnsaved] = useState(false);
    const [externalChange, setExternalChange] = useState(false);
    const [search, setSearch] = useState("");
    const query = useDebounced(search, 300);
    const [selection, setSelection] = useState<GridSelection>(EMPTY_SELECTION);
    const [widths, setWidths] = useState<Record<string, number>>({});
    const [menu, setMenu] = useState<HeaderMenu>();
    const [fontFamily, setFontFamily] = useState<string>();
    const expectOwnUpload = useRef(false);
    const loadedUri = useRef<string>();

    const editable = props.allowEditing;
    const structural = props.allowEditing && props.allowStructureChanges;
    const maxBytes = Math.max(1, props.maxFileSizeMb || 50) * 1048576;
    const batchSize = Math.max(10, props.batchSize || 1000);

    const file = props.workbookFile?.status === "available" ? props.workbookFile.value : undefined;
    const fileUri = file?.uri;
    const docName = file?.name;

    const rowsPump = useActionPump(props.rowsPayloadAttribute, props.onRowsBatch);
    const filePump = useActionPump(props.fileChunkAttribute, props.onFileChunk);

    useEffect(() => {
        ensurePortal();
        if (wrapperRef.current) {
            setFontFamily(getComputedStyle(wrapperRef.current).fontFamily || undefined);
        }
    }, []);

    /* ---------------- loading ---------------- */

    const adoptWorkbook = useCallback((workbook: ParsedWorkbook, keepSheet = false) => {
        const next = new WorkbookModel(workbook);
        setModel(next);
        setActive(a =>
            keepSheet
                ? Math.min(a, next.sheets.length - 1)
                : Math.max(
                      0,
                      next.sheets.findIndex(s => !s.base.hidden)
                  )
        );
        setSelection(EMPTY_SELECTION);
        setMenu(undefined);
    }, []);

    const openBytes = useCallback(
        async (bytes: ArrayBuffer, name: string, local: boolean) => {
            if (bytes.byteLength > maxBytes) {
                setMessage({ tone: "error", text: `The file is larger than ${props.maxFileSizeMb} MB.` });
                return;
            }
            setMessage(undefined);
            setBusy({ text: `Reading ${name} (${(bytes.byteLength / 1048576).toFixed(1)} MB)…` });
            const started = performance.now();
            try {
                const { workbook } = await client.call({ type: "open", bytes, fileName: name });
                adoptWorkbook(workbook!);
                setFileName(name);
                setLocalUnsaved(local);
                setExternalChange(false);
                const rows = workbook!.sheets.reduce((n, s) => n + s.rowCount, 0);
                setMessage({
                    tone: "info",
                    text: `Opened ${rows.toLocaleString()} rows in ${((performance.now() - started) / 1000).toFixed(
                        1
                    )} s${local ? " – Save to store it in the app" : ""}.`
                });
            } catch (e) {
                setMessage({ tone: "error", text: (e as Error).message });
            } finally {
                setBusy(undefined);
            }
        },
        [client, adoptWorkbook, maxBytes, props.maxFileSizeMb]
    );

    const loadFromApp = useCallback(
        async (uri: string) => {
            loadedUri.current = uri;
            setBusy({ text: "Downloading file…" });
            try {
                const bytes = await fetchFile(uri, maxBytes);
                if (!bytes) {
                    setBusy(undefined);
                    setModel(undefined);
                    setFileName(docName);
                    return;
                }
                await openBytes(bytes, docName || "Workbook.xlsx", false);
            } catch (e) {
                setBusy(undefined);
                setMessage({ tone: "error", text: (e as Error).message });
            }
        },
        [maxBytes, openBytes, docName]
    );

    useEffect(() => {
        if (!fileUri || fileUri === loadedUri.current) {
            return;
        }
        if (expectOwnUpload.current) {
            // the URL changed because we just saved; the editor already shows that content
            expectOwnUpload.current = false;
            loadedUri.current = fileUri;
            return;
        }
        if (model && (model.dirty || localUnsaved)) {
            setExternalChange(true);
            return;
        }
        loadFromApp(fileUri);
        // eslint-disable-next-line react-hooks/exhaustive-deps
    }, [fileUri]);

    const newWorkbook = useCallback(async () => {
        const { workbook } = await client.call({ type: "new", fileName: docName || "Workbook.xlsx" });
        adoptWorkbook(workbook!);
        setFileName(/\.xlsx$/i.test(docName || "") ? docName : "Workbook.xlsx");
        setLocalUnsaved(true);
        setHeader(true);
    }, [client, adoptWorkbook, docName]);

    /* ---------------- view ---------------- */

    const sheet: SheetModel | undefined = model?.sheets[active];
    const headerRows = header && sheet && sheet.rowOrder.length > 0 ? 1 : 0;
    const version = model?.version ?? 0;

    const view = useMemo(() => {
        if (!sheet) {
            return new Int32Array(0);
        }
        const data = sheet.rowOrder.subarray(headerRows);
        return query ? filterRows(sheet, data, query) : data;
        // eslint-disable-next-line react-hooks/exhaustive-deps
    }, [sheet, headerRows, query, version]);

    const columns: GridColumn[] = useMemo(() => {
        if (!sheet) {
            return [];
        }
        return Array.from(sheet.colOrder, (phys, j) => {
            const title = headerRows ? sheet.text(sheet.rowOrder[0], phys) || colName(j) : colName(j);
            return {
                id: `${sheet.index}:${phys}`,
                title,
                width: widths[`${sheet.index}:${phys}`] ?? sheet.width(phys),
                hasMenu: true
            };
        });
        // eslint-disable-next-line react-hooks/exhaustive-deps
    }, [sheet, headerRows, widths, version]);

    const getCellContent = useCallback(
        ([col, row]: Item): GridCell => {
            if (!sheet) {
                return { kind: GridCellKind.Loading, allowOverlay: false };
            }
            const r = view[row];
            const c = sheet.colOrder[col];
            if (r === undefined || c === undefined) {
                return { kind: GridCellKind.Loading, allowOverlay: false };
            }
            const kind = sheet.kindAt(r, c);
            const edited = sheet.isEdited(r, c);
            const themeOverride: Partial<Theme> | undefined = edited
                ? { bgCell: "#FFF4CC" }
                : kind === K_ERR
                ? { textDark: "#B3261E" }
                : undefined;
            if (kind === K_BOOL) {
                return {
                    kind: GridCellKind.Boolean,
                    data: sheet.cell(r, c).n === 1,
                    allowOverlay: false,
                    readonly: !editable,
                    themeOverride
                };
            }
            const text = kind === K_EMPTY ? "" : sheet.text(r, c);
            return {
                kind: GridCellKind.Text,
                data: text,
                displayData: text,
                allowOverlay: true,
                readonly: !editable,
                contentAlign: kind === K_NUM || kind === K_DATE ? "right" : undefined,
                themeOverride
            };
            // eslint-disable-next-line react-hooks/exhaustive-deps
        },
        [sheet, view, editable, version]
    );

    /* ---------------- editing ---------------- */

    const applyEdits = useCallback(
        (list: ReadonlyArray<{ location: Item; value: EditableGridCell }>) => {
            if (!model || !sheet || !editable) {
                return;
            }
            const changes: Array<{ r: number; c: number; value: CellValue }> = [];
            list.forEach(({ location: [col, row], value }) => {
                const r = view[row];
                const c = sheet.colOrder[col];
                if (r === undefined || c === undefined) {
                    return;
                }
                let cell: CellValue;
                if (value.kind === GridCellKind.Boolean) {
                    cell = { k: K_BOOL, n: value.data ? 1 : 0 };
                } else {
                    const text =
                        value.kind === GridCellKind.Text
                            ? value.data
                            : String((value as { data?: unknown }).data ?? "");
                    cell = parseInput(text, sheet.columnKind(c, headerRows), sheet.workbook.date1904);
                }
                changes.push({ r, c, value: cell });
            });
            model.setCells(sheet.index, changes);
            bump();
        },
        [model, sheet, editable, view, headerRows, bump]
    );

    const onCellEdited = useCallback(
        (location: Item, value: EditableGridCell) => applyEdits([{ location, value }]),
        [applyEdits]
    );
    const onCellsEdited = useCallback(
        (list: readonly EditListItem[]) => {
            applyEdits(list);
            return true;
        },
        [applyEdits]
    );

    const selectedViewRows = useCallback((): number[] => {
        const rows = selection.rows.toArray();
        if (rows.length) {
            return rows;
        }
        const range = selection.current?.range;
        if (!range) {
            return [];
        }
        return Array.from({ length: range.height }, (_, i) => range.y + i);
    }, [selection]);

    const insertRow = useCallback(() => {
        if (!model || !sheet) {
            return;
        }
        const rows = selectedViewRows();
        const after = rows.length ? view[rows[rows.length - 1]] : undefined;
        const position = after === undefined ? sheet.rowOrder.length : sheet.rowOrder.indexOf(after) + 1;
        model.insertRows(sheet.index, position, 1);
        bump();
    }, [model, sheet, selectedViewRows, view, bump]);

    const deleteRows = useCallback(() => {
        if (!model || !sheet) {
            return;
        }
        const phys = selectedViewRows()
            .map(i => view[i])
            .filter(r => r !== undefined);
        if (!phys.length) {
            setMessage({ tone: "info", text: "Select rows (click the row numbers) or cells to delete their rows." });
            return;
        }
        model.deleteRows(sheet.index, phys);
        setSelection(EMPTY_SELECTION);
        setMessage({ tone: "info", text: `Deleted ${phys.length.toLocaleString()} rows. Undo with Ctrl+Z.` });
        bump();
    }, [model, sheet, selectedViewRows, view, bump]);

    const addColumn = useCallback(
        (position?: number) => {
            if (!model || !sheet) {
                return;
            }
            const pos = position ?? sheet.colOrder.length;
            const phys = model.insertColumn(sheet.index, pos);
            if (headerRows) {
                model.setCells(sheet.index, [
                    { r: sheet.rowOrder[0], c: phys, value: { k: 2, s: `Column ${pos + 1}` } }
                ]);
            }
            bump();
        },
        [model, sheet, headerRows, bump]
    );

    const undo = useCallback(() => {
        const s = model?.undo();
        if (s !== undefined) {
            setActive(s);
        }
        bump();
    }, [model, bump]);

    const redo = useCallback(() => {
        const s = model?.redo();
        if (s !== undefined) {
            setActive(s);
        }
        bump();
    }, [model, bump]);

    /* ---------------- header menu ---------------- */

    const menuAction = useCallback(
        (action: "asc" | "desc" | "left" | "right" | "delete" | "rename", text?: string) => {
            if (!model || !sheet || !menu) {
                return;
            }
            const phys = sheet.colOrder[menu.col];
            switch (action) {
                case "asc":
                case "desc":
                    model.sortRows(sheet.index, phys, action === "desc", headerRows);
                    break;
                case "left":
                    addColumn(menu.col);
                    break;
                case "right":
                    addColumn(menu.col + 1);
                    break;
                case "delete":
                    model.deleteColumns(sheet.index, [phys]);
                    break;
                case "rename":
                    model.setCells(sheet.index, [{ r: sheet.rowOrder[0], c: phys, value: { k: 2, s: text ?? "" } }]);
                    break;
            }
            setMenu(undefined);
            bump();
        },
        [model, sheet, menu, headerRows, addColumn, bump]
    );

    /* ---------------- save / send ---------------- */

    const saveFormat = (fileName ?? "").toLowerCase().endsWith(".csv") ? "csv" : "xlsx";
    const targetName = fileName || docName || "Workbook.xlsx";
    const directUpload = canUploadDirectly(fileUri);
    const canSaveToApp = !!fileUri && (directUpload || filePump.available);

    const buildFile = useCallback(async (): Promise<Uint8Array | undefined> => {
        if (!model) {
            return undefined;
        }
        const snapshots = saveFormat === "csv" ? [model.sheets[active].snapshot()] : model.snapshots(localUnsaved);
        const { bytes } = await client.call({ type: "save", snapshots, format: saveFormat });
        return bytes;
    }, [model, client, saveFormat, active, localUnsaved]);

    const sendRows = useCallback(
        (sheets: number[]) => {
            if (!model) {
                return;
            }
            const job = rowsJob(model, sheets, headerRows, batchSize, props.onRowsComplete);
            job.onDone = sent => setMessage({ tone: "info", text: `Sent ${sent} batches of rows to the app.` });
            if (!rowsPump.start(job)) {
                setMessage({
                    tone: "error",
                    text: "Rows could not be sent: the rows attribute or action is not configured."
                });
            }
        },
        [model, headerRows, batchSize, props.onRowsComplete, rowsPump]
    );

    const afterSaved = useCallback(async () => {
        const { workbook } = await client.call({ type: "adopt" });
        adoptWorkbook(workbook!, true);
        setLocalUnsaved(false);
        if (props.onWorkbookSaved?.canExecute) {
            props.onWorkbookSaved.execute();
        }
        if (props.sendRowsOnSave && rowsPump.available) {
            const next = new WorkbookModel(workbook!);
            sendRows(next.sheets.map(s => s.index));
        }
    }, [client, adoptWorkbook, props.onWorkbookSaved, props.sendRowsOnSave, rowsPump.available, sendRows]);

    const save = useCallback(async () => {
        if (!model || !fileUri || busy) {
            return;
        }
        setMessage(undefined);
        setBusy({ text: "Writing workbook…" });
        const started = performance.now();
        try {
            const bytes = await buildFile();
            if (!bytes) {
                return;
            }
            const name = saveFormat === "csv" ? targetName : targetName.replace(/\.(csv|txt|tsv)$/i, ".xlsx");
            if (directUpload) {
                setBusy({ text: `Uploading ${(bytes.length / 1048576).toFixed(1)} MB…` });
                expectOwnUpload.current = true;
                await uploadToFileDocument(fileUri, name, bytes);
                await afterSaved();
                setMessage({ tone: "info", text: `Saved in ${((performance.now() - started) / 1000).toFixed(1)} s.` });
            } else {
                const chunks = fileChunks(bytes, name);
                expectOwnUpload.current = true;
                filePump.start({
                    label: "Uploading file",
                    count: chunks.count,
                    payload: chunks.payload,
                    onDone: () => {
                        afterSaved().catch(e => setMessage({ tone: "error", text: (e as Error).message }));
                        setMessage({ tone: "info", text: "Saved." });
                    }
                });
            }
        } catch (e) {
            expectOwnUpload.current = false;
            setMessage({ tone: "error", text: `Save failed: ${(e as Error).message}` });
        } finally {
            setBusy(undefined);
        }
    }, [model, fileUri, busy, buildFile, saveFormat, targetName, directUpload, afterSaved, filePump]);

    const download = useCallback(async () => {
        setBusy({ text: "Writing workbook…" });
        try {
            const bytes = await buildFile();
            if (bytes) {
                const name = saveFormat === "csv" ? targetName : targetName.replace(/\.(csv|txt|tsv)$/i, ".xlsx");
                downloadBytes(bytes, name);
            }
        } catch (e) {
            setMessage({ tone: "error", text: (e as Error).message });
        } finally {
            setBusy(undefined);
        }
    }, [buildFile, saveFormat, targetName]);

    /* ---------------- keyboard ---------------- */

    const onKeyDown = useCallback(
        (e: KeyboardEvent<HTMLDivElement>) => {
            const target = e.target as HTMLElement;
            if (/^(INPUT|TEXTAREA|SELECT)$/.test(target.tagName) || !(e.ctrlKey || e.metaKey)) {
                return;
            }
            const key = e.key.toLowerCase();
            if (key === "z" && !e.shiftKey) {
                e.preventDefault();
                undo();
            } else if (key === "y" || (key === "z" && e.shiftKey)) {
                e.preventDefault();
                redo();
            } else if (key === "s") {
                e.preventDefault();
                save();
            }
        },
        [undo, redo, save]
    );

    /* ---------------- render ---------------- */

    const theme = useMemo(() => gridTheme(props.accentColor, fontFamily), [props.accentColor, fontFamily]);
    const dirty = !!model && (model.dirty || localUnsaved);
    const pumpState = rowsPump.state ?? filePump.state;
    const working = !!busy || !!pumpState;

    const status = useMemo(() => {
        if (!sheet) {
            return "";
        }
        const total = sheet.rowOrder.length - headerRows;
        const parts = [`${total.toLocaleString()} rows × ${sheet.colOrder.length} columns`];
        if (query) {
            parts.push(`${view.length.toLocaleString()} matching`);
        }
        const changes = model?.changeCount ?? 0;
        if (changes) {
            parts.push(`${changes.toLocaleString()} changed cells`);
        }
        return parts.join(" · ");
        // eslint-disable-next-line react-hooks/exhaustive-deps
    }, [sheet, headerRows, query, view, model, version]);

    return (
        <div
            ref={wrapperRef}
            className={`mx-smartsheet mx-smartsheet-workbook ${props.class ?? ""}`.trim()}
            style={props.style}
            onKeyDown={onKeyDown}
        >
            <div className="mx-smartsheet-toolbar" role="toolbar">
                <div className="mx-smartsheet-toolbar-left">
                    {props.sheetTitle?.value && <h4 className="mx-smartsheet-title">{props.sheetTitle.value}</h4>}
                    {fileName && (
                        <span className="mx-smartsheet-filename" title={fileName}>
                            {fileName}
                            {dirty && (
                                <span className="mx-smartsheet-dirty" title="Unsaved changes">
                                    {" "}
                                    ●
                                </span>
                            )}
                        </span>
                    )}
                    {model && (
                        <input
                            type="search"
                            className="form-control mx-smartsheet-search"
                            placeholder="Search…"
                            aria-label="Search"
                            value={search}
                            onChange={e => setSearch(e.target.value)}
                        />
                    )}
                </div>
                <div className="mx-smartsheet-toolbar-right">
                    {props.allowOpenLocal && (
                        <button
                            type="button"
                            className="btn btn-default mx-smartsheet-btn"
                            disabled={working}
                            onClick={() => fileInputRef.current?.click()}
                        >
                            Open file
                        </button>
                    )}
                    {model && structural && (
                        <div className="mx-smartsheet-edit-actions">
                            <button
                                type="button"
                                className="btn btn-default mx-smartsheet-btn"
                                disabled={working}
                                onClick={insertRow}
                                title="Insert a row below the selection"
                            >
                                + Row
                            </button>
                            <button
                                type="button"
                                className="btn btn-default mx-smartsheet-btn"
                                disabled={working}
                                onClick={deleteRows}
                                title="Delete the selected rows"
                            >
                                − Rows
                            </button>
                            <button
                                type="button"
                                className="btn btn-default mx-smartsheet-btn"
                                disabled={working}
                                onClick={() => addColumn()}
                                title="Add a column at the end"
                            >
                                + Column
                            </button>
                        </div>
                    )}
                    {model && editable && (
                        <div className="mx-smartsheet-edit-actions">
                            <button
                                type="button"
                                className="btn btn-default mx-smartsheet-btn"
                                disabled={!model.canUndo || working}
                                onClick={undo}
                                title="Undo (Ctrl+Z)"
                            >
                                Undo
                            </button>
                            <button
                                type="button"
                                className="btn btn-default mx-smartsheet-btn"
                                disabled={!model.canRedo || working}
                                onClick={redo}
                                title="Redo (Ctrl+Y)"
                            >
                                Redo
                            </button>
                        </div>
                    )}
                    {model && (
                        <div className="mx-smartsheet-edit-actions">
                            {rowsPump.available && (
                                <button
                                    type="button"
                                    className="btn btn-default mx-smartsheet-btn"
                                    disabled={working}
                                    onClick={() => sendRows([active])}
                                    title="Send the rows of this sheet to the app in batches"
                                >
                                    Send rows
                                </button>
                            )}
                            <button
                                type="button"
                                className="btn btn-default mx-smartsheet-btn"
                                disabled={working}
                                onClick={download}
                                title="Download as a file"
                            >
                                Download
                            </button>
                            {editable && fileUri && (
                                <button
                                    type="button"
                                    className="btn btn-primary mx-smartsheet-btn"
                                    disabled={!dirty || working || !canSaveToApp}
                                    onClick={save}
                                    title={
                                        canSaveToApp
                                            ? "Save into the app (Ctrl+S)"
                                            : "Saving needs the Mendix upload API or the file chunk fallback"
                                    }
                                >
                                    Save
                                </button>
                            )}
                        </div>
                    )}
                </div>
            </div>

            {props.allowOpenLocal && (
                <input
                    ref={fileInputRef}
                    type="file"
                    className="mx-smartsheet-file"
                    tabIndex={-1}
                    accept=".xlsx,.xlsm,.csv,.txt,text/csv,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                    onChange={async e => {
                        const f = e.target.files?.[0];
                        e.target.value = "";
                        if (f) {
                            if (dirty && !window.confirm("Discard the unsaved changes and open another file?")) {
                                return;
                            }
                            await openBytes(await f.arrayBuffer(), f.name, true);
                        }
                    }}
                />
            )}

            {externalChange && (
                <div className="alert alert-warning mx-smartsheet-alert mx-smartsheet-banner">
                    The file was changed in the app.{" "}
                    <button type="button" className="btn btn-link" onClick={() => fileUri && loadFromApp(fileUri)}>
                        Reload it (your unsaved changes are lost)
                    </button>
                </div>
            )}

            <div className="mx-smartsheet-grid" style={{ height: Math.max(160, props.height || 520) }}>
                {sheet ? (
                    <DataEditor
                        key={`${sheet.index}`}
                        columns={columns}
                        rows={view.length}
                        getCellContent={getCellContent}
                        onCellEdited={onCellEdited}
                        onCellsEdited={onCellsEdited}
                        getCellsForSelection
                        onPaste={editable}
                        fillHandle={editable}
                        rowMarkers={props.showRowNumbers ? "clickable-number" : "none"}
                        rowMarkerStartIndex={1 + headerRows}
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
                        onColumnResize={(column, size) => setWidths(w => ({ ...w, [column.id as string]: size }))}
                        onColumnMoved={
                            structural
                                ? (from, to) => {
                                      model!.moveColumn(sheet.index, from, to);
                                      bump();
                                  }
                                : undefined
                        }
                        onRowMoved={
                            structural && !query
                                ? (from, to) => {
                                      model!.moveRow(sheet.index, from + headerRows, to + headerRows);
                                      bump();
                                  }
                                : undefined
                        }
                        onHeaderMenuClick={(col: number, bounds: Rectangle) =>
                            setMenu({ col, x: bounds.x, y: bounds.y + bounds.height })
                        }
                        trailingRowOptions={
                            structural && !query ? { hint: "New row", sticky: false, tint: true } : undefined
                        }
                        onRowAppended={
                            structural && !query
                                ? () => {
                                      model!.insertRows(sheet.index, sheet.rowOrder.length);
                                      bump();
                                  }
                                : undefined
                        }
                        keybindings={{ search: false, selectAll: true, copy: true, paste: editable, delete: editable }}
                    />
                ) : (
                    !busy && (
                        <div className="mx-smartsheet-empty">
                            <p>{fileUri ? "This file is empty." : "No file is open."}</p>
                            <div className="mx-smartsheet-empty-actions">
                                {props.allowOpenLocal && (
                                    <button
                                        type="button"
                                        className="btn btn-primary"
                                        onClick={() => fileInputRef.current?.click()}
                                    >
                                        Open an Excel or CSV file
                                    </button>
                                )}
                                {editable && (
                                    <button type="button" className="btn btn-default" onClick={newWorkbook}>
                                        New workbook
                                    </button>
                                )}
                            </div>
                        </div>
                    )
                )}
                {(busy || pumpState) && (
                    <div className="mx-smartsheet-overlay" aria-live="polite">
                        <div className="mx-smartsheet-spinner" />
                        <span>
                            {busy?.text ?? `${pumpState!.label}: batch ${pumpState!.index + 1} of ${pumpState!.count}`}
                        </span>
                        {pumpState && (
                            <div className="mx-smartsheet-progress">
                                <div
                                    style={{ width: `${Math.round(((pumpState.index + 1) / pumpState.count) * 100)}%` }}
                                />
                            </div>
                        )}
                    </div>
                )}
            </div>

            <div className="mx-smartsheet-statusbar" aria-live="polite">
                {model && model.sheets.length > 1 && (
                    <div className="mx-smartsheet-tabs" role="tablist">
                        {model.sheets
                            .filter(s => !s.base.hidden)
                            .map(s => (
                                <button
                                    key={s.index}
                                    type="button"
                                    role="tab"
                                    aria-selected={s.index === active}
                                    className={`mx-smartsheet-tab${s.index === active ? " active" : ""}`}
                                    onClick={() => {
                                        setActive(s.index);
                                        setSelection(EMPTY_SELECTION);
                                    }}
                                >
                                    {s.name}
                                </button>
                            ))}
                    </div>
                )}
                <span>{status}</span>
                {model && (
                    <label className="mx-smartsheet-toggle">
                        <input type="checkbox" checked={header} onChange={e => setHeader(e.target.checked)} /> First row
                        is header
                    </label>
                )}
                {message && (
                    <span
                        className={
                            message.tone === "error" ? "mx-smartsheet-status-error" : "mx-smartsheet-status-info"
                        }
                    >
                        {message.text}
                    </span>
                )}
                {!client.usesWorker && model && <span className="mx-smartsheet-status-info">(main-thread mode)</span>}
            </div>

            {menu && sheet && (
                <div className="mx-smartsheet-menu-backdrop" onMouseDown={() => setMenu(undefined)}>
                    <div
                        className="mx-smartsheet-menu"
                        role="menu"
                        style={{ left: Math.min(menu.x, window.innerWidth - 220), top: menu.y }}
                        onMouseDown={e => e.stopPropagation()}
                    >
                        {menu.renaming !== undefined ? (
                            <form
                                onSubmit={e => {
                                    e.preventDefault();
                                    menuAction("rename", menu.renaming);
                                }}
                            >
                                <input
                                    className="form-control"
                                    autoFocus
                                    value={menu.renaming}
                                    onChange={e => setMenu({ ...menu, renaming: e.target.value })}
                                />
                            </form>
                        ) : (
                            <Fragment>
                                {structural && (
                                    <Fragment>
                                        <button type="button" role="menuitem" onClick={() => menuAction("asc")}>
                                            Sort A → Z
                                        </button>
                                        <button type="button" role="menuitem" onClick={() => menuAction("desc")}>
                                            Sort Z → A
                                        </button>
                                        <hr />
                                        <button type="button" role="menuitem" onClick={() => menuAction("left")}>
                                            Insert column left
                                        </button>
                                        <button type="button" role="menuitem" onClick={() => menuAction("right")}>
                                            Insert column right
                                        </button>
                                        <button type="button" role="menuitem" onClick={() => menuAction("delete")}>
                                            Delete column
                                        </button>
                                    </Fragment>
                                )}
                                {editable && headerRows > 0 && (
                                    <button
                                        type="button"
                                        role="menuitem"
                                        onClick={() =>
                                            setMenu({
                                                ...menu,
                                                renaming: sheet.text(sheet.rowOrder[0], sheet.colOrder[menu.col])
                                            })
                                        }
                                    >
                                        Rename column
                                    </button>
                                )}
                                {!structural && !(editable && headerRows > 0) && (
                                    <span className="mx-smartsheet-menu-note">No actions</span>
                                )}
                            </Fragment>
                        )}
                    </div>
                </div>
            )}
        </div>
    );
}
