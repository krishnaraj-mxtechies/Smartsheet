import {
    ClipboardEvent,
    createElement,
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
    DataEditorRef,
    DrawCellCallback,
    DrawHeaderCallback,
    EditableGridCell,
    EditListItem,
    FillPatternEventArgs,
    GridCell,
    GridCellKind,
    GridColumn,
    GridSelection,
    Item,
    Rectangle,
    TextCell,
    Theme
} from "@glideapps/glide-data-grid";
import { SmartSheetContainerProps } from "../../typings/SmartSheetProps";
import { SheetEngineClient } from "../worker/client";
import {
    CellFormat,
    CellRange,
    CellValue,
    EMPTY_CELL,
    K_BOOL,
    K_DATE,
    K_EMPTY,
    K_ERR,
    K_NUM,
    K_STR,
    ParsedWorkbook
} from "../xlsx/types";
import { colName } from "../xlsx/xml";
import { canUploadDirectly, downloadBytes, fetchFile, fileChunks, uploadToFileDocument } from "../shared/mxFile";
import { PumpJob, useActionPump } from "../shared/useActionPump";
import { ensurePortal, gridTheme, hexToRgba } from "../shared/theme";
import { compile, DATE_FUNCTIONS, isSupportedFormula } from "../formula/evaluate";
import { colIndex, translateFormula } from "../formula/parse";
import { CellChange, cellJson, ColumnKind, parseEntry, ParsedInput, SheetModel, WorkbookModel } from "./model";
import { charsToPx, measureText, measureWrappedHeight, paintCell, PaintCell, PX_PER_PT, pxToChars } from "./paint";
import { applyPreset, CELL_STYLES, FONT_SIZES, NUMBER_FORMATS } from "./presets";
import {
    autoSumRange,
    buildPivot,
    ColumnFilter,
    distinctValues,
    duplicateRows,
    findAll,
    FindOptions,
    flashFill,
    formatStat,
    replacedText,
    replaceWord,
    selectionStats,
    spellWords,
    visibleRows
} from "./tools";
import { BorderKind, Command, Ribbon, RibbonState } from "./ui/Ribbon";
import {
    ColumnChoice,
    DuplicatesDialog,
    FilterMenu,
    FindDialog,
    FunctionDialog,
    orderLabels,
    PivotDialog,
    PromptDialog,
    SortDialog,
    SpellDialog,
    SpellIssue,
    UnhideSheetDialog
} from "./ui/Dialogs";
import { Icon, MenuItem, MenuSeparator } from "./ui/controls";

type Busy = { text: string } | undefined;
type Message = { tone: "info" | "error"; text: string } | undefined;

type DialogState =
    | { kind: "find"; replace: boolean }
    | { kind: "sort" }
    | { kind: "pivot" }
    | { kind: "duplicates" }
    | { kind: "function"; name?: string }
    | {
          kind: "prompt";
          title: string;
          label: string;
          initial: string;
          type?: "text" | "number";
          onOk: (v: string) => string | void;
      }
    | { kind: "unhideSheet" }
    | { kind: "spell" }
    | undefined;

interface MenuState {
    x: number;
    y: number;
    kind: "cell" | "column" | "row" | "tab";
    sheet?: number;
}

interface FilterMenuState {
    x: number;
    y: number;
    colPos: number;
}

interface FrozenSel {
    pos: number;
    col: number;
    bounds?: Rectangle;
}

interface ClipCell {
    value: CellValue;
    formula?: string;
    style: number;
}

interface Clipboard {
    sheet: number;
    rows: number[];
    cols: number[];
    cells: ClipCell[][];
    texts: string[][];
    cut: boolean;
}

interface SpellState {
    loading: boolean;
    error?: string;
    misspelled?: Set<string>;
    ignored: Set<string>;
    cursor: number;
    issue?: SpellIssue & { row: number; col: number };
    done: boolean;
}

const EMPTY_SELECTION: GridSelection = { columns: CompactSelection.empty(), rows: CompactSelection.empty() };
const ZOOMS = [0.25, 0.5, 0.75, 0.9, 1, 1.1, 1.25, 1.5, 1.75, 2, 3, 4];

function selectRect(x: number, y: number, width = 1, height = 1, cell?: Item): GridSelection {
    return {
        columns: CompactSelection.empty(),
        rows: CompactSelection.empty(),
        current: { cell: cell ?? [x, y], range: { x, y, width, height }, rangeStack: [] }
    };
}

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
            headerRows ? model.display(index, sheet.rowOrder[0], phys).text || colName(j) : colName(j)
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
            const part = parts.find(p => {
                if (k < p.batches) {
                    return true;
                }
                k -= p.batches;
                return false;
            })!;
            const { sheet, rows, headers } = part;
            const from = k * batchSize;
            const to = Math.min(rows.length, from + batchSize);
            const out: unknown[] = [];
            for (let i2 = from; i2 < to; i2++) {
                const r = rows[i2];
                const cells: unknown[] = [];
                sheet.colOrder.forEach((phys, j) => {
                    const value = cellJson(model, sheet, r, phys);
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

/** Changes the number of decimals of a number format code. */
function adjustDecimals(code: string | undefined, delta: number): string {
    const base = !code || code === "General" ? "0" : code;
    return base
        .split(";")
        .map(section => {
            const m = /([#0,]*0)(\.0*)?/.exec(section);
            if (!m) {
                return section;
            }
            const decimals = Math.max(0, (m[2] ? m[2].length - 1 : 0) + delta);
            return (
                section.slice(0, m.index) +
                m[1] +
                (decimals ? "." + "0".repeat(decimals) : "") +
                section.slice(m.index + m[0].length)
            );
        })
        .join(";");
}

function assetUrl(file: string): string {
    const remote = (window as unknown as { mx?: { remoteUrl?: string } }).mx?.remoteUrl ?? "/";
    return new URL(`widgets/mxtechies/smartsheet/assets/${file}`, new URL(remote, window.location.href)).href;
}

function parseRef(text: string): { row: number; col: number; row2?: number; col2?: number } | undefined {
    const m = /^\s*\$?([A-Za-z]{1,3})\$?(\d+)(?::\$?([A-Za-z]{1,3})\$?(\d+))?\s*$/.exec(text);
    if (!m) {
        return undefined;
    }
    return {
        col: colIndex(m[1].toUpperCase()),
        row: Number(m[2]) - 1,
        col2: m[3] ? colIndex(m[3].toUpperCase()) : undefined,
        row2: m[4] ? Number(m[4]) - 1 : undefined
    };
}

export function WorkbookSheet(props: SmartSheetContainerProps): ReactElement {
    const [client] = useState(() => new SheetEngineClient());
    useEffect(() => () => client.terminate(), [client]);

    const wrapperRef = useRef<HTMLDivElement>(null);
    const gridBoxRef = useRef<HTMLDivElement>(null);
    const editorRef = useRef<DataEditorRef>(null);
    const fileInputRef = useRef<HTMLInputElement>(null);
    const formulaRef = useRef<HTMLInputElement>(null);
    const measureCtx = useMemo(() => document.createElement("canvas").getContext("2d")!, []);

    const [model, setModel] = useState<WorkbookModel>();
    const [, setTick] = useState(0);
    const bump = useCallback(() => setTick(v => v + 1), []);
    const [active, setActive] = useState(0);
    const [header, setHeader] = useState(props.firstRowIsHeader);
    const [busy, setBusy] = useState<Busy>();
    const [message, setMessage] = useState<Message>();
    const [fileName, setFileName] = useState<string>();
    const [localUnsaved, setLocalUnsaved] = useState(false);
    const [externalChange, setExternalChange] = useState(false);
    const [selection, setSelection] = useState<GridSelection>(EMPTY_SELECTION);
    const [frozenSel, setFrozenSel] = useState<FrozenSel>();
    const [frozenEdit, setFrozenEdit] = useState<string>();
    const [resizing, setResizing] = useState<{ key: string; px: number }>();
    const [fontFamily, setFontFamily] = useState<string>();
    const [zoom, setZoom] = useState(1);
    const [gridlines, setGridlines] = useState(true);
    const [showFormulas, setShowFormulas] = useState(false);
    const [filterOn, setFilterOn] = useState<Set<number>>(() => new Set());
    const [filters, setFilters] = useState<Map<number, Map<number, ColumnFilter>>>(() => new Map());
    const [filterMenu, setFilterMenu] = useState<FilterMenuState>();
    const [menu, setMenu] = useState<MenuState>();
    const [dialog, setDialog] = useState<DialogState>();
    const [formulaText, setFormulaText] = useState("");
    const [formulaEditing, setFormulaEditing] = useState(false);
    const [nameBox, setNameBox] = useState<string>();
    const [spell, setSpell] = useState<SpellState>();
    const clipboard = useRef<Clipboard>();
    const findState = useRef<{ key: string; matches: Array<{ sheet: number; row: number; col: number }> }>();
    const pendingFocus = useRef<{ row: number; col: number }>();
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

    /* ================================================================ */
    /* Loading                                                          */
    /* ================================================================ */

    const adoptWorkbook = useCallback((workbook: ParsedWorkbook, keepSheet = false) => {
        const next = new WorkbookModel(workbook);
        setModel(next);
        setActive(a =>
            keepSheet
                ? Math.min(a, next.sheets.length - 1)
                : Math.max(
                      0,
                      next.sheets.findIndex(s => !s.hidden)
                  )
        );
        setSelection(EMPTY_SELECTION);
        setFrozenSel(undefined);
        setMenu(undefined);
        setFilters(new Map());
        setFilterMenu(undefined);
        setSpell(undefined);
        clipboard.current = undefined;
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
                setFilterOn(new Set());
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

    /* ================================================================ */
    /* View geometry                                                    */
    /* ================================================================ */

    const sheet: SheetModel | undefined = model?.sheets[active];
    const version = model?.version ?? 0;
    const dataStart = header && sheet && sheet.rowOrder.length > 1 ? 1 : 0;
    const sheetFilters = filters.get(active);
    const isFilterOn = filterOn.has(active);
    const filtersActive = !!sheetFilters && sheetFilters.size > 0;

    const visible = useMemo(() => {
        if (!model || !sheet) {
            return new Int32Array(0);
        }
        return visibleRows(model, sheet, isFilterOn ? sheetFilters : undefined, dataStart);
        // eslint-disable-next-line react-hooks/exhaustive-deps
    }, [model, sheet, isFilterOn, sheetFilters, dataStart, version]);

    const freezeRows = sheet?.freezeRows ?? 0;
    const frozen = useMemo(() => visible.filter(p => p < freezeRows), [visible, freezeRows]);
    const body = useMemo(() => (frozen.length ? visible.subarray(frozen.length) : visible), [visible, frozen]);
    const bodyIndex = useMemo(() => {
        const map = new Int32Array(sheet?.rowOrder.length ?? 0).fill(-1);
        body.forEach((p, i) => (map[p] = i));
        return map;
    }, [body, sheet]);

    const cols = useMemo(() => {
        if (!sheet) {
            return new Int32Array(0);
        }
        const out: number[] = [];
        sheet.colOrder.forEach((phys, pos) => {
            if (!sheet.hiddenCols.has(phys)) {
                out.push(pos);
            }
        });
        return Int32Array.from(out);
        // eslint-disable-next-line react-hooks/exhaustive-deps
    }, [sheet, version]);
    const colIndexOf = useMemo(() => {
        const map = new Int32Array(sheet?.colOrder.length ?? 0).fill(-1);
        cols.forEach((p, i) => (map[p] = i + 1));
        return map;
    }, [cols, sheet]);

    const band = Math.max(18, Math.round(22 * zoom));
    const rowPx = useCallback(
        (pos: number): number =>
            sheet ? Math.max(4, Math.round(sheet.rowHeightPt(sheet.rowOrder[pos]) * PX_PER_PT * zoom)) : 20,
        // eslint-disable-next-line react-hooks/exhaustive-deps
        [sheet, zoom, version]
    );
    const colPx = useCallback(
        (pos: number): number => {
            if (!sheet) {
                return 64;
            }
            const phys = sheet.colOrder[pos];
            if (resizing && resizing.key === `c${phys}`) {
                return resizing.px;
            }
            return Math.max(8, Math.round(charsToPx(sheet.colWidthChars(phys)) * zoom));
        },
        // eslint-disable-next-line react-hooks/exhaustive-deps
        [sheet, zoom, resizing, version]
    );
    const frozenHeight = useMemo(() => Array.from(frozen).reduce((n, p) => n + rowPx(p), 0), [frozen, rowPx]);
    const headerHeight = band + frozenHeight;
    const rowNumWidth = Math.round(Math.max(36, String(sheet?.rowOrder.length ?? 1).length * 8 + 16) * zoom);
    const showRowNumbers = props.showRowNumbers !== false;

    const columns: GridColumn[] = useMemo(() => {
        if (!sheet) {
            return [];
        }
        const list: GridColumn[] = [{ id: "rn", title: "", width: showRowNumbers ? rowNumWidth : 1 }];
        cols.forEach(pos => list.push({ id: `c${sheet.colOrder[pos]}`, title: colName(pos), width: colPx(pos) }));
        return list;
    }, [sheet, cols, colPx, rowNumWidth, showRowNumbers]);

    const freezeCols = useMemo(
        () => 1 + Array.from(cols).filter(p => p < (sheet?.freezeCols ?? 0)).length,
        [cols, sheet?.freezeCols]
    );

    /* ---------------- selection in positions ---------------- */

    const rect = useMemo((): { x0: number; x1: number; y0: number; y1: number } | undefined => {
        const colSel = selection.columns.toArray().filter(c => c > 0);
        if (colSel.length) {
            return { x0: Math.min(...colSel), x1: Math.max(...colSel), y0: 0, y1: body.length - 1 };
        }
        const range = selection.current?.range;
        if (!range) {
            return undefined;
        }
        return {
            x0: Math.max(1, range.x),
            x1: Math.max(1, range.x + range.width - 1),
            y0: range.y,
            y1: range.y + range.height - 1
        };
    }, [selection, body]);

    /** Active cell in positions. */
    const activeCell = useMemo((): { pos: number; col: number } | undefined => {
        if (!sheet) {
            return undefined;
        }
        if (frozenSel) {
            return { pos: frozenSel.pos, col: frozenSel.col };
        }
        const cell = selection.current?.cell;
        if (cell) {
            const pos = body[cell[1]];
            const col = cols[Math.max(1, cell[0]) - 1];
            if (pos !== undefined && col !== undefined) {
                return { pos, col };
            }
        }
        const colSel = selection.columns.first();
        if (colSel !== undefined && colSel > 0 && body.length) {
            return { pos: body[0], col: cols[colSel - 1] };
        }
        return undefined;
    }, [sheet, frozenSel, selection, body, cols]);

    /** Selected rows / columns (positions, visible only). */
    const selectedRows = useCallback((): number[] => {
        if (frozenSel) {
            return [frozenSel.pos];
        }
        if (!rect) {
            return activeCell ? [activeCell.pos] : [];
        }
        const out: number[] = [];
        for (let y = rect.y0; y <= rect.y1; y++) {
            if (body[y] !== undefined) {
                out.push(body[y]);
            }
        }
        return out;
    }, [frozenSel, rect, body, activeCell]);

    const selectedCols = useCallback((): number[] => {
        if (frozenSel) {
            return [frozenSel.col];
        }
        if (!rect) {
            return activeCell ? [activeCell.col] : [];
        }
        const out: number[] = [];
        for (let x = rect.x0; x <= rect.x1; x++) {
            if (cols[x - 1] !== undefined) {
                out.push(cols[x - 1]);
            }
        }
        return out;
    }, [frozenSel, rect, cols, activeCell]);

    const selectionRange = useCallback((): CellRange | undefined => {
        const rows = selectedRows();
        const cs = selectedCols();
        if (!rows.length || !cs.length) {
            return undefined;
        }
        return { r0: rows[0], r1: rows[rows.length - 1], c0: cs[0], c1: cs[cs.length - 1] };
    }, [selectedRows, selectedCols]);

    const wholeColumnsSelected = selection.columns.length > 0;

    /** Physical cells of the selection. */
    const selectedCells = useCallback((): Array<{ r: number; c: number }> => {
        if (!sheet) {
            return [];
        }
        const rows = selectedRows();
        const cs = selectedCols();
        const out: Array<{ r: number; c: number }> = [];
        const allRows = wholeColumnsSelected ? Array.from(frozen).concat(rows) : rows;
        for (const pos of allRows) {
            const r = sheet.rowOrder[pos];
            for (const cp of cs) {
                out.push({ r, c: sheet.colOrder[cp] });
            }
        }
        return out;
    }, [sheet, selectedRows, selectedCols, wholeColumnsSelected, frozen]);

    const focusCell = useCallback(
        (pos: number, col: number) => {
            const g = colIndexOf[col];
            const row = bodyIndex[pos];
            if (g === undefined || g < 1) {
                return false;
            }
            if (row === undefined || row < 0) {
                if (frozen.includes(pos)) {
                    setSelection(EMPTY_SELECTION);
                    setFrozenSel({ pos, col });
                    return true;
                }
                return false;
            }
            setFrozenSel(undefined);
            setSelection(selectRect(g, row));
            editorRef.current?.scrollTo(g, row, "both", 0, 0);
            return true;
        },
        [colIndexOf, bodyIndex, frozen]
    );

    useEffect(() => {
        // a cell to select after switching sheets (find, pivot)
        const p = pendingFocus.current;
        if (p && sheet) {
            pendingFocus.current = undefined;
            focusCell(p.row, p.col);
        }
    });

    /* ---------------- formula bar follows the active cell ---------------- */

    const activeKey = activeCell ? `${active}:${activeCell.pos}:${activeCell.col}` : "";
    useEffect(() => {
        if (!model || !sheet || !activeCell) {
            setFormulaText("");
            return;
        }
        if (!formulaEditing) {
            const m = sheet.mergeAt(activeCell.pos, activeCell.col);
            const pos = m ? m.r0 : activeCell.pos;
            const col = m ? m.c0 : activeCell.col;
            setFormulaText(model.editText(active, sheet.rowOrder[pos], sheet.colOrder[col]));
        }
        // eslint-disable-next-line react-hooks/exhaustive-deps
    }, [activeKey, version]);

    /* ================================================================ */
    /* Editing                                                          */
    /* ================================================================ */

    const commit = useCallback(
        (changes: Array<{ pos: number; col: number; text: string }>): boolean => {
            if (!model || !sheet || !editable) {
                return false;
            }
            const cells: CellChange[] = [];
            const formats: Array<{ r: number; c: number; numFmt: string }> = [];
            for (const ch of changes) {
                const m = sheet.mergeAt(ch.pos, ch.col);
                const pos = m ? m.r0 : ch.pos;
                const col = m ? m.c0 : ch.col;
                const r = sheet.rowOrder[pos];
                const c = sheet.colOrder[col];
                if (r === undefined || c === undefined) {
                    continue;
                }
                const current = model.format(sheet.styleId(r, c));
                const kind: ColumnKind = current.numFmt === "@" ? "text" : sheet.columnKind(c, dataStart);
                const entry: ParsedInput =
                    current.numFmt === "@" && !ch.text.startsWith("=")
                        ? { value: ch.text ? { k: K_STR, s: ch.text } : EMPTY_CELL }
                        : parseEntry(ch.text, kind, sheet.workbook.date1904);
                if (entry.formula) {
                    const node = compile(entry.formula);
                    if ("code" in node) {
                        if (changes.length === 1) {
                            setMessage({
                                tone: "error",
                                text: "There's a problem with this formula. Check the parentheses, quotes and references."
                            });
                            return false;
                        }
                        cells.push({ r, c, value: { k: K_STR, s: ch.text }, formula: null });
                        continue;
                    }
                    const supported = isSupportedFormula(entry.formula);
                    cells.push({
                        r,
                        c,
                        formula: entry.formula,
                        value: supported ? undefined : { k: K_ERR, s: "#NAME?" }
                    });
                    const fnMatch = /^\s*([A-Z.]+)\(/i.exec(entry.formula);
                    if (fnMatch && DATE_FUNCTIONS.has(fnMatch[1].toUpperCase()) && !current.numFmt) {
                        formats.push({
                            r,
                            c,
                            numFmt: fnMatch[1].toUpperCase() === "NOW" ? "yyyy-mm-dd h:mm" : "yyyy-mm-dd"
                        });
                    }
                } else {
                    cells.push({ r, c, value: entry.value, formula: null });
                    if (entry.numFmt && (!current.numFmt || current.numFmt === "General")) {
                        formats.push({ r, c, numFmt: entry.numFmt });
                    }
                }
            }
            model.group(() => {
                model.setCells(sheet.index, cells);
                formats.forEach(f =>
                    model.setFormats(sheet.index, [{ r: f.r, c: f.c }], fm => ({
                        ...fm,
                        numFmtId: 164,
                        numFmt: f.numFmt
                    }))
                );
            });
            bump();
            return true;
        },
        [model, sheet, editable, dataStart, bump]
    );

    const applyGridEdits = useCallback(
        (list: ReadonlyArray<{ location: Item; value: EditableGridCell }>) => {
            const changes: Array<{ pos: number; col: number; text: string }> = [];
            list.forEach(({ location: [g, row], value }) => {
                const pos = body[row];
                const col = cols[g - 1];
                if (pos === undefined || col === undefined || g === 0) {
                    return;
                }
                const text =
                    value.kind === GridCellKind.Text ? value.data : String((value as { data?: unknown }).data ?? "");
                changes.push({ pos, col, text });
            });
            commit(changes);
        },
        [body, cols, commit]
    );

    const clearContents = useCallback(() => {
        if (!model || !sheet || !editable) {
            return;
        }
        const cells = selectedCells()
            .filter(({ r, c }) => sheet.rawKind(r, c) !== K_EMPTY || sheet.formula(r, c) !== undefined)
            .map(({ r, c }) => ({ r, c, value: EMPTY_CELL, formula: null }));
        model.setCells(sheet.index, cells);
        bump();
    }, [model, sheet, editable, selectedCells, bump]);

    /* ---------------- formats ---------------- */

    const activeFormat: CellFormat = useMemo(() => {
        if (!model || !sheet || !activeCell) {
            return { numFmtId: 0 };
        }
        const m = sheet.mergeAt(activeCell.pos, activeCell.col);
        const pos = m ? m.r0 : activeCell.pos;
        const col = m ? m.c0 : activeCell.col;
        return model.format(sheet.styleId(sheet.rowOrder[pos], sheet.colOrder[col]));
        // eslint-disable-next-line react-hooks/exhaustive-deps
    }, [model, sheet, activeCell, version]);

    const formatSelection = useCallback(
        (change: (f: CellFormat, r: number, c: number) => CellFormat) => {
            if (!model || !sheet || !editable) {
                return;
            }
            const cells = selectedCells();
            if (cells.length > 2000000) {
                setMessage({ tone: "error", text: "The selection is too large to format." });
                return;
            }
            model.setFormats(sheet.index, cells, change);
            bump();
        },
        [model, sheet, editable, selectedCells, bump]
    );

    const setBorders = useCallback(
        (kind: BorderKind, color?: string) => {
            const range = selectionRange();
            if (!range || !sheet) {
                return;
            }
            const thin = { style: "thin", color };
            const thick = { style: "thick", color };
            formatSelection((f, r, c) => {
                const pos = sheet.rowPos(r);
                const cp = sheet.colPos(c);
                const top = pos === range.r0;
                const bottom = pos === range.r1;
                const left = cp === range.c0;
                const right = cp === range.c1;
                const next = { ...f };
                switch (kind) {
                    case "none":
                        delete next.top;
                        delete next.bottom;
                        delete next.left;
                        delete next.right;
                        break;
                    case "all":
                        next.top = next.bottom = next.left = next.right = thin;
                        break;
                    case "outside":
                    case "thickOutside": {
                        const side = kind === "outside" ? thin : thick;
                        if (top) {
                            next.top = side;
                        }
                        if (bottom) {
                            next.bottom = side;
                        }
                        if (left) {
                            next.left = side;
                        }
                        if (right) {
                            next.right = side;
                        }
                        break;
                    }
                    case "bottom":
                        if (bottom) {
                            next.bottom = thin;
                        }
                        break;
                    case "top":
                        if (top) {
                            next.top = thin;
                        }
                        break;
                    case "left":
                        if (left) {
                            next.left = thin;
                        }
                        break;
                    case "right":
                        if (right) {
                            next.right = thin;
                        }
                        break;
                    case "bottomDouble":
                        if (bottom) {
                            next.bottom = { style: "double", color };
                        }
                        break;
                    case "thickBottom":
                        if (bottom) {
                            next.bottom = thick;
                        }
                        break;
                    case "topBottom":
                        if (top) {
                            next.top = thin;
                        }
                        if (bottom) {
                            next.bottom = thin;
                        }
                        break;
                }
                return next;
            });
        },
        [selectionRange, sheet, formatSelection]
    );

    /* ---------------- clipboard ---------------- */

    const makeClipboard = useCallback(
        (cut: boolean): Clipboard | undefined => {
            if (!model || !sheet) {
                return undefined;
            }
            const rows = selectedRows();
            const cs = selectedCols();
            if (!rows.length || !cs.length || rows.length * cs.length > 2000000) {
                return undefined;
            }
            const cells: ClipCell[][] = [];
            const texts: string[][] = [];
            rows.forEach(pos => {
                const r = sheet.rowOrder[pos];
                const line: ClipCell[] = [];
                const textLine: string[] = [];
                cs.forEach(cp => {
                    const c = sheet.colOrder[cp];
                    line.push({ value: sheet.rawCell(r, c), formula: sheet.formula(r, c), style: sheet.styleId(r, c) });
                    textLine.push(model.display(sheet.index, r, c).text);
                });
                cells.push(line);
                texts.push(textLine);
            });
            return { sheet: sheet.index, rows, cols: cs, cells, texts, cut };
        },
        [model, sheet, selectedRows, selectedCols]
    );

    const toTsv = (texts: string[][]): string =>
        texts.map(line => line.map(t => (/[\t\n"]/.test(t) ? `"${t.replace(/"/g, '""')}"` : t)).join("\t")).join("\n");

    /** Grows the sheet so that `count` visible positions exist from a start (rows or columns). */
    const targetPositions = useCallback(
        (list: Int32Array, startIndex: number, count: number, axis: "row" | "col"): number[] => {
            if (!model || !sheet) {
                return [];
            }
            const out: number[] = [];
            for (let i = 0; i < count; i++) {
                const p = list[startIndex + i];
                if (p === undefined) {
                    break;
                }
                out.push(p);
            }
            const missing = count - out.length;
            if (missing > 0 && structural) {
                const at = axis === "row" ? sheet.rowOrder.length : sheet.colOrder.length;
                if (axis === "row") {
                    model.insertRows(sheet.index, at, missing);
                } else {
                    model.insertColumns(sheet.index, at, missing);
                }
                for (let i = 0; i < missing; i++) {
                    out.push(at + i);
                }
            }
            return out;
        },
        [model, sheet, structural]
    );

    const pasteAt = useCallback(
        (startRow: number, startCol: number, values: ReadonlyArray<readonly string[]>): void => {
            if (!model || !sheet || !editable || !values.length) {
                return;
            }
            const clip = clipboard.current;
            const same =
                clip &&
                clip.texts.length === values.length &&
                clip.texts.every(
                    (line, i) => line.length === values[i].length && line.every((t, j) => t === values[i][j])
                );
            model.group(() => {
                const height = values.length;
                const width = Math.max(...values.map(v => v.length));
                const rowTargets = frozenSel ? [frozenSel.pos] : targetPositions(body, startRow, height, "row");
                const colTargets = targetPositions(cols, startCol - 1, width, "col");
                if (same && clip) {
                    const src = model.sheets[clip.sheet];
                    if (clip.cut) {
                        const clear: CellChange[] = [];
                        clip.rows.forEach(pos =>
                            clip.cols.forEach(cp =>
                                clear.push({
                                    r: src.rowOrder[pos],
                                    c: src.colOrder[cp],
                                    value: EMPTY_CELL,
                                    formula: null
                                })
                            )
                        );
                        model.setCells(src.index, clear);
                        model.setFormats(
                            src.index,
                            clear.map(x => ({ r: x.r, c: x.c })),
                            () => ({ ...model.format(0) })
                        );
                    }
                    const changes: CellChange[] = [];
                    const styled: Array<{ r: number; c: number; style: number }> = [];
                    clip.cells.forEach((line, i) =>
                        line.forEach((cell, j) => {
                            const pos = rowTargets[i];
                            const cp = colTargets[j];
                            if (pos === undefined || cp === undefined) {
                                return;
                            }
                            const r = sheet.rowOrder[pos];
                            const c = sheet.colOrder[cp];
                            if (cell.formula !== undefined) {
                                const f = clip.cut
                                    ? cell.formula
                                    : translateFormula(cell.formula, pos - clip.rows[i], cp - clip.cols[j]);
                                changes.push({
                                    r,
                                    c,
                                    formula: f,
                                    value: isSupportedFormula(f) ? undefined : cell.value
                                });
                            } else {
                                changes.push({ r, c, value: cell.value, formula: null });
                            }
                            styled.push({ r, c, style: cell.style });
                        })
                    );
                    model.setCells(sheet.index, changes);
                    const pastedStyles = new Map(styled.map(s => [s.r * 16384 + s.c, s.style]));
                    const pastedFormat = (r: number, c: number): CellFormat => ({
                        ...model.format(pastedStyles.get(r * 16384 + c) ?? 0)
                    });
                    model.setFormats(sheet.index, styled, (_f, r, c) => pastedFormat(r, c));
                    if (clip.cut) {
                        clipboard.current = undefined;
                    }
                } else {
                    const changes: Array<{ pos: number; col: number; text: string }> = [];
                    values.forEach((line, i) =>
                        line.forEach((text, j) => {
                            if (rowTargets[i] !== undefined && colTargets[j] !== undefined) {
                                changes.push({ pos: rowTargets[i], col: colTargets[j], text });
                            }
                        })
                    );
                    commit(changes);
                }
            });
            bump();
        },
        [model, sheet, editable, frozenSel, body, cols, targetPositions, commit, bump]
    );

    const onPaste = useCallback(
        (target: Item, values: ReadonlyArray<readonly string[]>): boolean => {
            pasteAt(target[1], Math.max(1, target[0]), values);
            return false;
        },
        [pasteAt]
    );

    /** Pastes from the paste event itself, so the browser does not ask for clipboard permission. */
    const onPasteEvent = useCallback(
        (e: ClipboardEvent<HTMLDivElement>) => {
            const target = e.target as HTMLElement;
            if (/^(INPUT|TEXTAREA|SELECT)$/.test(target.tagName) || target.isContentEditable || !editable || !sheet) {
                return;
            }
            const text = e.clipboardData.getData("text/plain");
            const cell = selection.current?.range;
            if (!text || (!cell && !frozenSel)) {
                return;
            }
            e.preventDefault();
            e.stopPropagation();
            const values = text
                .replace(/\r\n?/g, "\n")
                .replace(/\n$/, "")
                .split("\n")
                .map(line => line.split("\t"));
            pasteAt(cell ? cell.y : 0, cell ? Math.max(1, cell.x) : colIndexOf[frozenSel!.col], values);
        },
        [editable, sheet, selection, frozenSel, pasteAt, colIndexOf]
    );

    const copySelection = useCallback(
        async (cut: boolean, writeSystem: boolean) => {
            const clip = makeClipboard(cut);
            if (!clip) {
                return;
            }
            clipboard.current = clip;
            if (writeSystem) {
                try {
                    await navigator.clipboard.writeText(toTsv(clip.texts));
                } catch {
                    setMessage({
                        tone: "error",
                        text: "The browser did not allow access to the clipboard; use Ctrl+C."
                    });
                }
            }
            if (cut) {
                setMessage({
                    tone: "info",
                    text: "Select the destination and press Enter or Ctrl+V to move the cells."
                });
            }
        },
        [makeClipboard]
    );

    const pasteFromSystem = useCallback(async () => {
        if (!activeCell) {
            return;
        }
        let text = "";
        try {
            text = await navigator.clipboard.readText();
        } catch {
            setMessage({ tone: "error", text: "The browser did not allow reading the clipboard; use Ctrl+V." });
            return;
        }
        const values = text
            .replace(/\r\n/g, "\n")
            .replace(/\n$/, "")
            .split("\n")
            .map(line => line.split("\t"));
        const row = bodyIndex[activeCell.pos];
        pasteAt(row >= 0 ? row : 0, colIndexOf[activeCell.col], values);
    }, [activeCell, bodyIndex, colIndexOf, pasteAt]);

    /* ---------------- fill handle ---------------- */

    const onFillPattern = useCallback(
        (e: FillPatternEventArgs) => {
            e.preventDefault();
            if (!model || !sheet || !editable) {
                return;
            }
            const src = e.patternSource;
            const dst = e.fillDestination;
            const vertical = dst.x === src.x && dst.width === src.width;
            const changes: CellChange[] = [];
            const styles: Array<{ r: number; c: number; style: number }> = [];
            const lanes = vertical ? src.width : src.height;
            for (let lane = 0; lane < lanes; lane++) {
                const srcCells: Array<{ pos: number; col: number }> = [];
                const n = vertical ? src.height : src.width;
                for (let i = 0; i < n; i++) {
                    const g = vertical ? src.x + lane : src.x + i;
                    const row = vertical ? src.y + i : src.y + lane;
                    srcCells.push({ pos: body[row], col: cols[g - 1] });
                }
                const values = srcCells.map(({ pos, col }) =>
                    model.computed(sheet.index, sheet.rowOrder[pos], sheet.colOrder[col])
                );
                const nums = values.every(v => v.k === K_NUM || v.k === K_DATE);
                const step =
                    nums && values.length >= 2
                        ? ((values[values.length - 1].n ?? 0) - (values[0].n ?? 0)) / (values.length - 1)
                        : nums && values[0].k === K_DATE
                        ? 1
                        : 0;
                const textSeries =
                    values.length === 1 && values[0].k === K_STR ? /^(.*?)(\d+)$/.exec(values[0].s ?? "") : null;
                const total = vertical ? dst.height : dst.width;
                const start = vertical ? dst.y : dst.x;
                const srcStart = vertical ? src.y : src.x;
                for (let i = 0; i < total; i++) {
                    const idx = start + i;
                    if (idx >= srcStart && idx < srcStart + n) {
                        continue;
                    }
                    const offset = idx - (srcStart + n - 1);
                    const k = (((idx - srcStart) % n) + n) % n;
                    const g = vertical ? dst.x + lane : idx;
                    const row = vertical ? idx : dst.y + lane;
                    const pos = body[row];
                    const col = cols[g - 1];
                    if (pos === undefined || col === undefined) {
                        continue;
                    }
                    const r = sheet.rowOrder[pos];
                    const c = sheet.colOrder[col];
                    const source = srcCells[k];
                    const sr = sheet.rowOrder[source.pos];
                    const sc = sheet.colOrder[source.col];
                    const formula = sheet.formula(sr, sc);
                    if (formula !== undefined) {
                        changes.push({ r, c, formula: translateFormula(formula, pos - source.pos, col - source.col) });
                    } else if (nums && step !== 0) {
                        const last = values[values.length - 1];
                        const before = idx < srcStart;
                        const value = before
                            ? (values[0].n ?? 0) + step * (idx - srcStart)
                            : (last.n ?? 0) + step * offset;
                        changes.push({ r, c, value: { k: last.k, n: value }, formula: null });
                    } else if (textSeries) {
                        const delta = idx < srcStart ? idx - srcStart : offset;
                        const next = Number(textSeries[2]) + delta;
                        const value: CellValue = {
                            k: K_STR,
                            s: `${textSeries[1]}${String(Math.max(0, next)).padStart(textSeries[2].length, "0")}`
                        };
                        changes.push({ r, c, value, formula: null });
                    } else {
                        changes.push({ r, c, value: sheet.rawCell(sr, sc), formula: null });
                    }
                    styles.push({ r, c, style: sheet.styleId(sr, sc) });
                }
            }
            model.group(() => {
                model.setCells(sheet.index, changes);
                const byKey = new Map(styles.map(s => [s.r * 16384 + s.c, s.style]));
                model.setFormats(sheet.index, styles, (_f, r, c) => ({
                    ...model.format(byKey.get(r * 16384 + c) ?? 0)
                }));
            });
            setSelection(selectRect(dst.x, dst.y, dst.width, dst.height));
            bump();
        },
        [model, sheet, editable, body, cols, bump]
    );

    /* ================================================================ */
    /* Commands                                                         */
    /* ================================================================ */

    const sortLabelsFor = useCallback(
        (col: number | undefined): [string, string] => {
            if (!sheet || col === undefined) {
                return ["A to Z", "Z to A"];
            }
            return orderLabels(sheet.columnKind(sheet.colOrder[col], dataStart));
        },
        [sheet, dataStart]
    );

    const columnChoices = useCallback((): ColumnChoice[] => {
        if (!model || !sheet) {
            return [];
        }
        return Array.from(cols, pos => {
            const phys = sheet.colOrder[pos];
            const title = dataStart ? model.display(sheet.index, sheet.rowOrder[0], phys).text : "";
            return {
                pos,
                label: title ? `${title} (${colName(pos)})` : `Column ${colName(pos)}`,
                kind: sheet.columnKind(phys, dataStart)
            };
        });
    }, [model, sheet, cols, dataStart]);

    const save = useCallback(async () => {
        if (!model || !fileUri || busy) {
            return;
        }
        setMessage(undefined);
        setBusy({ text: "Writing workbook…" });
        const started = performance.now();
        const format = (fileName ?? "").toLowerCase().endsWith(".csv") ? "csv" : "xlsx";
        const targetName = fileName || docName || "Workbook.xlsx";
        try {
            const request = format === "csv" ? model.saveRequest(false, active) : model.saveRequest(localUnsaved);
            const { bytes } = await client.call({ type: "save", save: request, format });
            if (!bytes) {
                return;
            }
            const name = format === "csv" ? targetName : targetName.replace(/\.(csv|txt|tsv)$/i, ".xlsx");
            const afterSaved = async (): Promise<void> => {
                const { workbook } = await client.call({ type: "adopt" });
                adoptWorkbook(workbook!, true);
                setLocalUnsaved(false);
                if (props.onWorkbookSaved?.canExecute) {
                    props.onWorkbookSaved.execute();
                }
                if (props.sendRowsOnSave && rowsPump.available) {
                    const next = new WorkbookModel(workbook!);
                    const job = rowsJob(
                        next,
                        next.sheets.map(s => s.index),
                        dataStart,
                        batchSize,
                        props.onRowsComplete
                    );
                    rowsPump.start(job);
                }
            };
            if (canUploadDirectly(fileUri)) {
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
    }, [
        model,
        fileUri,
        busy,
        fileName,
        docName,
        active,
        localUnsaved,
        client,
        adoptWorkbook,
        props.onWorkbookSaved,
        props.sendRowsOnSave,
        props.onRowsComplete,
        rowsPump,
        dataStart,
        batchSize,
        filePump
    ]);

    const download = useCallback(async () => {
        if (!model) {
            return;
        }
        setBusy({ text: "Writing workbook…" });
        try {
            const format = (fileName ?? "").toLowerCase().endsWith(".csv") ? "csv" : "xlsx";
            const request = format === "csv" ? model.saveRequest(false, active) : model.saveRequest(localUnsaved);
            const { bytes } = await client.call({ type: "save", save: request, format });
            const targetName = fileName || docName || "Workbook.xlsx";
            if (bytes) {
                downloadBytes(bytes, format === "csv" ? targetName : targetName.replace(/\.(csv|txt|tsv)$/i, ".xlsx"));
            }
        } catch (e) {
            setMessage({ tone: "error", text: (e as Error).message });
        } finally {
            setBusy(undefined);
        }
    }, [model, fileName, docName, active, localUnsaved, client]);

    const sendRows = useCallback(() => {
        if (!model) {
            return;
        }
        const job = rowsJob(model, [active], dataStart, batchSize, props.onRowsComplete);
        job.onDone = sent => setMessage({ tone: "info", text: `Sent ${sent} batches of rows to the app.` });
        if (!rowsPump.start(job)) {
            setMessage({
                tone: "error",
                text: "Rows could not be sent: the rows attribute or action is not configured."
            });
        }
    }, [model, active, dataStart, batchSize, props.onRowsComplete, rowsPump]);

    const switchSheet = useCallback((index: number) => {
        setActive(index);
        setSelection(EMPTY_SELECTION);
        setFrozenSel(undefined);
        setFilterMenu(undefined);
    }, []);

    const sortBy = useCallback(
        (keys: Array<{ pos: number; desc: boolean }>, withHeader = header): string | undefined => {
            if (!model || !sheet) {
                return undefined;
            }
            const start = withHeader && sheet.rowOrder.length > 1 ? 1 : 0;
            const range = selectionRange();
            // sort only the selected rows when a block of several rows is selected
            const multi = range && range.r1 > range.r0 && !wholeColumnsSelected;
            const err = model.sortRows(
                sheet.index,
                keys.map(k => ({ col: sheet.colOrder[k.pos], desc: k.desc })),
                multi ? Math.max(range!.r0, start) : start,
                multi ? range!.r1 : undefined
            );
            if (err) {
                setMessage({ tone: "error", text: err });
            }
            bump();
            return err;
        },
        [model, sheet, header, selectionRange, wholeColumnsSelected, bump]
    );

    const runSpell = useCallback(
        async (state: SpellState) => {
            if (!model || !sheet) {
                return;
            }
            let s = state;
            try {
                if (!s.misspelled) {
                    await client.call({ type: "spellInit", affUrl: assetUrl("en.aff"), dicUrl: assetUrl("en.dic") });
                    const { unique } = spellWords(sheet);
                    const { words } = await client.call({ type: "spellCheck", words: unique });
                    s = { ...s, misspelled: new Set(words ?? []), loading: false };
                }
                const { cells } = spellWords(sheet);
                for (let i = s.cursor; i < cells.length; i++) {
                    const cell = cells[i];
                    const word = cell.words.find(w => s.misspelled!.has(w) && !s.ignored.has(w.toLowerCase()));
                    if (word) {
                        const { words: suggestions } = await client.call({ type: "spellSuggest", word });
                        const r = sheet.rowOrder[cell.row];
                        const c = sheet.colOrder[cell.col];
                        setSpell({
                            ...s,
                            loading: false,
                            cursor: i,
                            done: false,
                            issue: {
                                word,
                                row: cell.row,
                                col: cell.col,
                                cellRef: `${colName(cell.col)}${cell.row + 1}`,
                                context: sheet.rawCell(r, c).s ?? "",
                                suggestions: suggestions ?? []
                            }
                        });
                        focusCell(cell.row, cell.col);
                        return;
                    }
                }
                setSpell({ ...s, loading: false, done: true, issue: undefined });
            } catch (e) {
                setSpell({
                    ...s,
                    loading: false,
                    error: `The dictionary could not be loaded: ${(e as Error).message}`
                });
            }
        },
        [model, sheet, client, focusCell]
    );

    const findNext = useCallback(
        (opts: FindOptions, backwards: boolean): boolean => {
            if (!model) {
                return false;
            }
            const key = JSON.stringify({ ...opts, v: model.version, a: active });
            if (findState.current?.key !== key) {
                findState.current = { key, matches: findAll(model, active, opts) };
            }
            const matches = findState.current.matches.filter(
                m => m.sheet !== active || bodyIndex[m.row] >= 0 || frozen.includes(m.row)
            );
            if (!matches.length) {
                return false;
            }
            const order = (m: { sheet: number; row: number; col: number }): number =>
                ((m.sheet - active + model.sheets.length) % model.sheets.length) * 1e12 + m.row * 20000 + m.col;
            const cur = activeCell ? order({ sheet: active, row: activeCell.pos, col: activeCell.col }) : -1;
            const sorted = [...matches].sort((a, b) => order(a) - order(b));
            const next = backwards
                ? [...sorted].reverse().find(m => order(m) < cur) ?? sorted[sorted.length - 1]
                : sorted.find(m => order(m) > cur) ?? sorted[0];
            if (next.sheet !== active) {
                switchSheet(next.sheet);
                pendingFocus.current = { row: next.row, col: next.col };
            } else {
                focusCell(next.row, next.col);
            }
            return true;
        },
        [model, active, activeCell, bodyIndex, frozen, focusCell, switchSheet]
    );

    const run = useCallback(
        (cmd: Command): void => {
            if (!model || !sheet) {
                if (cmd.type === "open") {
                    fileInputRef.current?.click();
                } else if (cmd.type === "new") {
                    newWorkbook();
                }
                return;
            }
            const idx = sheet.index;
            const rows = selectedRows();
            const cs = selectedCols();
            const range = selectionRange();
            const toggle = (prop: "bold" | "italic" | "underline" | "strike" | "wrap"): void => {
                const on = !activeFormat[prop];
                formatSelection(f => ({ ...f, [prop]: on }));
            };
            switch (cmd.type) {
                case "undo":
                case "redo": {
                    const s = cmd.type === "undo" ? model.undo() : model.redo();
                    if (s !== undefined && s !== active && !model.sheets[s].deleted) {
                        switchSheet(s);
                    } else if (s !== undefined && model.sheets[active].deleted) {
                        switchSheet(
                            Math.max(
                                0,
                                model.sheets.findIndex(x => !x.deleted && !x.hidden)
                            )
                        );
                    }
                    break;
                }
                case "cut":
                    copySelection(true, true);
                    break;
                case "copy":
                    copySelection(false, true);
                    break;
                case "paste":
                    pasteFromSystem();
                    break;
                case "font":
                    formatSelection(f => ({ ...f, fontName: cmd.name }));
                    break;
                case "fontSize":
                    formatSelection(f => ({ ...f, fontSize: cmd.size }));
                    break;
                case "fontStep": {
                    const size = activeFormat.fontSize ?? 11;
                    const i = FONT_SIZES.findIndex(x => x >= size);
                    const next =
                        cmd.delta > 0
                            ? FONT_SIZES.find(x => x > size) ?? size + 4
                            : [...FONT_SIZES].reverse().find(x => x < size) ?? Math.max(1, size - 1);
                    formatSelection(f => ({ ...f, fontSize: i < 0 && cmd.delta > 0 ? size + 4 : next }));
                    break;
                }
                case "toggle":
                    toggle(cmd.prop);
                    break;
                case "fontColor":
                    formatSelection(f => ({ ...f, color: cmd.color }));
                    break;
                case "fill":
                    formatSelection(f => ({ ...f, fill: cmd.color }));
                    break;
                case "border":
                    setBorders(cmd.kind, cmd.color);
                    break;
                case "hAlign":
                    formatSelection(f => ({ ...f, hAlign: activeFormat.hAlign === cmd.value ? undefined : cmd.value }));
                    break;
                case "vAlign":
                    formatSelection(f => ({ ...f, vAlign: cmd.value === "bottom" ? undefined : cmd.value }));
                    break;
                case "indent":
                    formatSelection(f => ({
                        ...f,
                        indent: Math.max(0, (f.indent ?? 0) + cmd.delta) || undefined,
                        hAlign: f.hAlign && f.hAlign !== "general" ? f.hAlign : "left"
                    }));
                    break;
                case "merge": {
                    if (!range) {
                        break;
                    }
                    if (cmd.mode === "unmerge") {
                        model.unmerge(idx, range);
                    } else {
                        const rowsToMerge =
                            cmd.mode === "across" ? rows.map(p => ({ ...range, r0: p, r1: p })) : [range];
                        const lost = rowsToMerge.some(m => {
                            for (let r = m.r0; r <= m.r1; r++) {
                                for (let c = m.c0; c <= m.c1; c++) {
                                    if (
                                        (r !== m.r0 || c !== m.c0) &&
                                        sheet.rawKind(sheet.rowOrder[r], sheet.colOrder[c]) !== K_EMPTY
                                    ) {
                                        return true;
                                    }
                                }
                            }
                            return false;
                        });
                        if (
                            lost &&
                            !window.confirm(
                                "Merging cells only keeps the upper-left value and discards other values. Continue?"
                            )
                        ) {
                            break;
                        }
                        model.group(() => rowsToMerge.forEach(m => model.merge(idx, m, cmd.mode === "center")));
                    }
                    break;
                }
                case "numFmt": {
                    const nf = NUMBER_FORMATS[cmd.index];
                    formatSelection(f => ({ ...f, numFmtId: nf.numFmtId, numFmt: nf.numFmt }));
                    break;
                }
                case "percent":
                    formatSelection(f => ({ ...f, numFmtId: 9, numFmt: "0%" }));
                    break;
                case "comma":
                    formatSelection(f => ({ ...f, numFmtId: 4, numFmt: "#,##0.00" }));
                    break;
                case "decInc":
                case "decDec": {
                    const code = adjustDecimals(activeFormat.numFmt, cmd.type === "decInc" ? 1 : -1);
                    formatSelection(f => ({ ...f, numFmtId: 164, numFmt: code }));
                    break;
                }
                case "cellStyle": {
                    const preset = CELL_STYLES.find(p => p.name === cmd.name);
                    if (preset) {
                        formatSelection(f =>
                            preset.name === "Normal"
                                ? { ...model.format(0), numFmtId: f.numFmtId, numFmt: f.numFmt }
                                : applyPreset(f, preset)
                        );
                    }
                    break;
                }
                case "clear":
                    model.group(() => {
                        if (cmd.what !== "formats") {
                            clearContents();
                        }
                        if (cmd.what !== "contents") {
                            formatSelection(() => ({ ...model.format(0) }));
                            if (range) {
                                model.unmerge(idx, range);
                            }
                        }
                    });
                    break;
                case "insertRows":
                case "insertRowsBelow": {
                    if (!structural) {
                        break;
                    }
                    const at = rows.length
                        ? cmd.type === "insertRows"
                            ? rows[0]
                            : rows[rows.length - 1] + 1
                        : sheet.rowOrder.length;
                    model.insertRows(idx, at, Math.max(1, rows.length));
                    break;
                }
                case "deleteRows":
                    if (structural && rows.length) {
                        if (rows.length >= sheet.rowOrder.length) {
                            setMessage({ tone: "error", text: "A sheet must keep at least one row." });
                            break;
                        }
                        model.deleteRowsAt(idx, rows);
                        setSelection(EMPTY_SELECTION);
                        setFrozenSel(undefined);
                        setMessage({
                            tone: "info",
                            text: `Deleted ${rows.length.toLocaleString()} rows. Undo with Ctrl+Z.`
                        });
                    }
                    break;
                case "insertCols":
                case "insertColsRight": {
                    if (!structural) {
                        break;
                    }
                    const at = cs.length
                        ? cmd.type === "insertCols"
                            ? cs[0]
                            : cs[cs.length - 1] + 1
                        : sheet.colOrder.length;
                    model.insertColumns(idx, at, Math.max(1, cs.length));
                    break;
                }
                case "deleteCols":
                    if (structural && cs.length) {
                        if (cs.length >= sheet.colOrder.length) {
                            setMessage({ tone: "error", text: "A sheet must keep at least one column." });
                            break;
                        }
                        model.deleteColumnsAt(idx, cs);
                        setSelection(EMPTY_SELECTION);
                        setFrozenSel(undefined);
                    }
                    break;
                case "moveRows": {
                    if (!structural || !rows.length) {
                        break;
                    }
                    const first = rows[0];
                    const last = rows[rows.length - 1];
                    if (cmd.delta < 0 && first > 0) {
                        model.moveRow(idx, first - 1, last);
                    } else if (cmd.delta > 0 && last < sheet.rowOrder.length - 1) {
                        model.moveRow(idx, last + 1, first);
                    } else {
                        break;
                    }
                    const r = rect;
                    if (r) {
                        setSelection(selectRect(r.x0, Math.max(0, r.y0 + cmd.delta), r.x1 - r.x0 + 1, r.y1 - r.y0 + 1));
                    }
                    break;
                }
                case "moveCols": {
                    if (!structural || !cs.length) {
                        break;
                    }
                    const first = cs[0];
                    const last = cs[cs.length - 1];
                    if (cmd.delta < 0 && first > 0) {
                        model.moveColumn(idx, first - 1, last);
                    } else if (cmd.delta > 0 && last < sheet.colOrder.length - 1) {
                        model.moveColumn(idx, last + 1, first);
                    } else {
                        break;
                    }
                    const r = rect;
                    if (r) {
                        setSelection(selectRect(Math.max(1, r.x0 + cmd.delta), r.y0, r.x1 - r.x0 + 1, r.y1 - r.y0 + 1));
                    }
                    break;
                }
                case "insertSheet": {
                    const index = model.addSheet(`Sheet${model.sheets.length + 1}`, [[undefined]]);
                    switchSheet(index);
                    break;
                }
                case "deleteSheet": {
                    if (!window.confirm(`Delete the sheet “${sheet.name}”? You can undo this with Ctrl+Z.`)) {
                        break;
                    }
                    const err = model.deleteSheet(idx);
                    if (err) {
                        setMessage({ tone: "error", text: err });
                    } else {
                        switchSheet(
                            Math.max(
                                0,
                                model.sheets.findIndex(s => !s.deleted && !s.hidden)
                            )
                        );
                    }
                    break;
                }
                case "renameSheet":
                    setDialog({
                        kind: "prompt",
                        title: "Rename sheet",
                        label: "Sheet name",
                        initial: sheet.name,
                        onOk: v => {
                            const err = model.renameSheet(idx, v);
                            bump();
                            return err;
                        }
                    });
                    break;
                case "hideSheet": {
                    const err = model.setSheetHidden(idx, true);
                    if (err) {
                        setMessage({ tone: "error", text: err });
                    } else {
                        switchSheet(
                            Math.max(
                                0,
                                model.sheets.findIndex(s => !s.deleted && !s.hidden)
                            )
                        );
                    }
                    break;
                }
                case "unhideSheet":
                    setDialog({ kind: "unhideSheet" });
                    break;
                case "rowHeight": {
                    const phys = rows.map(p => sheet.rowOrder[p]);
                    const current = phys.length ? sheet.rowHeightPt(phys[0]) : sheet.base.defaultRowHeight;
                    setDialog({
                        kind: "prompt",
                        title: "Row height",
                        label: "Row height (points)",
                        type: "number",
                        initial: String(current),
                        onOk: v => {
                            const n = Number(v);
                            if (!Number.isFinite(n) || n < 0 || n > 409) {
                                return "Enter a number between 0 and 409.";
                            }
                            if (n === 0) {
                                model.setRowsHidden(idx, phys, true);
                            } else {
                                model.setRowHeights(idx, phys, n);
                            }
                            bump();
                        }
                    });
                    break;
                }
                case "colWidth": {
                    const phys = cs.map(p => sheet.colOrder[p]);
                    const current = phys.length ? sheet.colWidthChars(phys[0]) : sheet.base.defaultColWidth;
                    setDialog({
                        kind: "prompt",
                        title: "Column width",
                        label: "Column width (characters)",
                        type: "number",
                        initial: String(Math.round(current * 100) / 100),
                        onOk: v => {
                            const n = Number(v);
                            if (!Number.isFinite(n) || n < 0 || n > 255) {
                                return "Enter a number between 0 and 255.";
                            }
                            if (n === 0) {
                                model.setColsHidden(idx, phys, true);
                            } else {
                                model.setColWidths(idx, phys, n);
                            }
                            bump();
                        }
                    });
                    break;
                }
                case "autofitCols": {
                    const sample = Array.from(visible).slice(0, 5000);
                    const font = fontFamily ?? "Calibri, sans-serif";
                    const phys = cs.map(p => sheet.colOrder[p]);
                    model.setColWidths(idx, phys, c => {
                        let max = 0;
                        for (const pos of sample) {
                            const r = sheet.rowOrder[pos];
                            if (sheet.rawKind(r, c) === K_EMPTY && sheet.formula(r, c) === undefined) {
                                continue;
                            }
                            if (sheet.mergeAt(pos, sheet.colPos(c))) {
                                continue;
                            }
                            const text = model.display(idx, r, c).text;
                            max = Math.max(max, measureText(measureCtx, text, model.format(sheet.styleId(r, c)), font));
                        }
                        return max ? Math.min(255, pxToChars(max + 12)) : undefined;
                    });
                    break;
                }
                case "autofitRows": {
                    const font = fontFamily ?? "Calibri, sans-serif";
                    const phys = rows.map(p => sheet.rowOrder[p]);
                    model.setRowHeights(idx, phys, r => {
                        let max = 0;
                        sheet.colOrder.forEach(c => {
                            if (sheet.rawKind(r, c) === K_EMPTY && sheet.formula(r, c) === undefined) {
                                return;
                            }
                            const f = model.format(sheet.styleId(r, c));
                            const text = model.display(idx, r, c).text;
                            max = Math.max(
                                max,
                                measureWrappedHeight(measureCtx, text, f, charsToPx(sheet.colWidthChars(c)), font)
                            );
                        });
                        return max && Math.abs(max - sheet.base.defaultRowHeight) > 0.5
                            ? Math.max(max, sheet.base.defaultRowHeight)
                            : undefined;
                    });
                    break;
                }
                case "hideRows":
                    if (rows.length >= sheet.rowOrder.length) {
                        break;
                    }
                    model.setRowsHidden(
                        idx,
                        rows.map(p => sheet.rowOrder[p]),
                        true
                    );
                    setSelection(EMPTY_SELECTION);
                    break;
                case "hideCols":
                    if (cs.length >= cols.length) {
                        break;
                    }
                    model.setColsHidden(
                        idx,
                        cs.map(p => sheet.colOrder[p]),
                        true
                    );
                    setSelection(EMPTY_SELECTION);
                    break;
                case "unhideRows": {
                    const lo = rows.length ? rows[0] : 0;
                    const hi = rows.length > 1 ? rows[rows.length - 1] : sheet.rowOrder.length - 1;
                    const list: number[] = [];
                    for (let p = rows.length === 1 ? 0 : lo; p <= hi; p++) {
                        if (sheet.hiddenRows.has(sheet.rowOrder[p])) {
                            list.push(sheet.rowOrder[p]);
                        }
                    }
                    model.setRowsHidden(idx, list, false);
                    break;
                }
                case "unhideCols": {
                    const lo = cs.length ? cs[0] : 0;
                    const hi = cs.length > 1 ? cs[cs.length - 1] : sheet.colOrder.length - 1;
                    const list: number[] = [];
                    for (let p = cs.length === 1 ? 0 : lo; p <= hi; p++) {
                        if (sheet.hiddenCols.has(sheet.colOrder[p])) {
                            list.push(sheet.colOrder[p]);
                        }
                    }
                    model.setColsHidden(idx, list, false);
                    break;
                }
                case "autosum": {
                    if (!activeCell || !editable) {
                        break;
                    }
                    if (range && range.r1 > range.r0) {
                        // totals below each selected column
                        model.group(() => {
                            let below = range.r1 + 1;
                            if (below >= sheet.rowOrder.length && structural) {
                                model.insertRows(idx, sheet.rowOrder.length, 1);
                            }
                            below = Math.min(below, sheet.rowOrder.length - 1);
                            const changes = cs.map(cp => ({
                                pos: below,
                                col: cp,
                                text: `=${cmd.fn}(${colName(cp)}${range.r0 + 1}:${colName(cp)}${range.r1 + 1})`
                            }));
                            commit(changes);
                        });
                        break;
                    }
                    const guess = autoSumRange(model, sheet, activeCell.pos, activeCell.col);
                    setFormulaText(`=${cmd.fn}(${guess ?? ""})`);
                    setFormulaEditing(true);
                    window.setTimeout(() => {
                        const input = formulaRef.current;
                        if (input) {
                            input.focus();
                            const at = input.value.length - 1;
                            input.setSelectionRange(guess ? 1 + cmd.fn.length + 1 : at, at);
                        }
                    }, 0);
                    break;
                }
                case "insertFunction":
                    if (cmd.name) {
                        insertFunction(cmd.name);
                    } else {
                        setDialog({ kind: "function" });
                    }
                    break;
                case "sort":
                    if (structural && activeCell) {
                        sortBy([{ pos: activeCell.col, desc: cmd.desc }]);
                    }
                    break;
                case "customSort":
                    setDialog({ kind: "sort" });
                    break;
                case "filter": {
                    const next = new Set(filterOn);
                    if (next.has(active)) {
                        next.delete(active);
                        const f = new Map(filters);
                        f.delete(active);
                        setFilters(f);
                    } else {
                        next.add(active);
                        if (!header) {
                            setHeader(true);
                        }
                    }
                    setFilterOn(next);
                    break;
                }
                case "clearFilters": {
                    const f = new Map(filters);
                    f.delete(active);
                    setFilters(f);
                    break;
                }
                case "find":
                case "replace":
                    setDialog({ kind: "find", replace: cmd.type === "replace" && editable });
                    break;
                case "pivot":
                    setDialog({ kind: "pivot" });
                    break;
                case "removeDuplicates":
                    setDialog({ kind: "duplicates" });
                    break;
                case "flashFill": {
                    if (!activeCell) {
                        break;
                    }
                    const result = flashFill(model, sheet, activeCell.col, dataStart, body);
                    if (result.error) {
                        setMessage({ tone: "error", text: result.error });
                        break;
                    }
                    commit(
                        result.changes.map(ch => ({
                            pos: ch.row,
                            col: activeCell.col,
                            text: ch.text.startsWith("=") ? "'" + ch.text : ch.text
                        }))
                    );
                    setMessage({
                        tone: "info",
                        text: `Flash Fill changed ${result.changes.length.toLocaleString()} cells.`
                    });
                    break;
                }
                case "spelling": {
                    const initial: SpellState = { loading: true, ignored: new Set(), cursor: 0, done: false };
                    setSpell(initial);
                    setDialog({ kind: "spell" });
                    runSpell(initial);
                    break;
                }
                case "freeze": {
                    if (cmd.mode === "none") {
                        model.setFreeze(idx, 0, 0);
                    } else if (cmd.mode === "topRow") {
                        model.setFreeze(idx, 1, 0);
                    } else if (cmd.mode === "firstCol") {
                        model.setFreeze(idx, 0, 1);
                    } else if (activeCell) {
                        const rowsAbove = activeCell.pos;
                        const height = Array.from(visible)
                            .filter(p => p < rowsAbove)
                            .reduce((n, p) => n + rowPx(p), 0);
                        if (height > (gridBoxRef.current?.clientHeight ?? 500) - 80) {
                            setMessage({
                                tone: "error",
                                text: "Too many rows above the selection to freeze them. Select a cell higher up."
                            });
                            break;
                        }
                        model.setFreeze(idx, rowsAbove, activeCell.col);
                    }
                    setSelection(EMPTY_SELECTION);
                    setFrozenSel(undefined);
                    break;
                }
                case "zoom": {
                    let z = zoom;
                    if (cmd.value === "in") {
                        z = ZOOMS.find(x => x > zoom + 0.001) ?? zoom;
                    } else if (cmd.value === "out") {
                        z = [...ZOOMS].reverse().find(x => x < zoom - 0.001) ?? zoom;
                    } else if (cmd.value === "selection") {
                        const width =
                            cs.reduce((n, p) => n + charsToPx(sheet.colWidthChars(sheet.colOrder[p])), 0) +
                            rowNumWidth / zoom;
                        const box = gridBoxRef.current?.clientWidth ?? 800;
                        z = Math.max(0.1, Math.min(4, Math.floor((box / Math.max(40, width)) * 20) / 20));
                    } else {
                        z = cmd.value;
                    }
                    setZoom(Math.max(0.1, Math.min(4, z)));
                    break;
                }
                case "gridlines":
                    setGridlines(g => !g);
                    break;
                case "showFormulas":
                    setShowFormulas(v => !v);
                    break;
                case "header":
                    setHeader(h => !h);
                    break;
                case "open":
                    fileInputRef.current?.click();
                    break;
                case "new":
                    if (
                        !(model.dirty || localUnsaved) ||
                        window.confirm("Discard the unsaved changes and start a new workbook?")
                    ) {
                        newWorkbook();
                    }
                    break;
                case "download":
                    download();
                    break;
                case "save":
                    save();
                    break;
                case "sendRows":
                    sendRows();
                    break;
            }
            bump();
        },
        // eslint-disable-next-line react-hooks/exhaustive-deps
        [
            model,
            sheet,
            selectedRows,
            selectedCols,
            selectionRange,
            activeFormat,
            activeCell,
            formatSelection,
            setBorders,
            clearContents,
            structural,
            editable,
            rect,
            zoom,
            cols,
            visible,
            rowPx,
            filterOn,
            filters,
            header,
            active,
            body,
            dataStart,
            commit,
            sortBy,
            runSpell,
            newWorkbook,
            download,
            save,
            sendRows,
            copySelection,
            pasteFromSystem,
            switchSheet,
            measureCtx,
            fontFamily,
            rowNumWidth,
            localUnsaved,
            bump
        ]
    );

    const insertFunction = useCallback(
        (name: string) => {
            setFormulaText(prev => (prev.startsWith("=") && formulaEditing ? `${prev}${name}(` : `=${name}(`));
            setFormulaEditing(true);
            window.setTimeout(() => {
                const input = formulaRef.current;
                if (input) {
                    input.focus();
                    input.setSelectionRange(input.value.length, input.value.length);
                }
            }, 0);
        },
        [formulaEditing]
    );

    /* ================================================================ */
    /* Grid callbacks                                                   */
    /* ================================================================ */

    const fallbackFont = fontFamily ?? "Calibri, Carlito, Arial, sans-serif";

    const paintFor = useCallback(
        (pos: number, col: number): PaintCell & { edited: boolean; merge?: CellRange } => {
            const s = sheet!;
            const m = model!;
            const merge = s.mergeAt(pos, col);
            const sp = merge ? merge.r0 : pos;
            const sc = merge ? merge.c0 : col;
            const r = s.rowOrder[sp];
            const c = s.colOrder[sc];
            const own = s.styleId(s.rowOrder[pos], s.colOrder[col]);
            const topLeft = merge ? m.format(s.styleId(r, c)) : m.format(own);
            const format: CellFormat = merge
                ? {
                      ...topLeft,
                      top: m.format(own).top,
                      bottom: m.format(own).bottom,
                      left: m.format(own).left,
                      right: m.format(own).right
                  }
                : topLeft;
            const formula = showFormulas ? s.formula(r, c) : undefined;
            // sheets added in this session are all new: no per-cell change marks
            const marks = s.base.path !== "" || s.base.rowCount > 0;
            if (formula !== undefined) {
                return {
                    text: "=" + formula,
                    format: { ...format, hAlign: "left" },
                    numeric: false,
                    error: false,
                    bool: false,
                    edited: marks && s.isEdited(r, c),
                    merge
                };
            }
            const d = m.display(s.index, r, c);
            return {
                text: d.text,
                format,
                numeric: d.numeric,
                error: d.error,
                bool: d.kind === K_BOOL,
                color: d.color,
                edited: marks && s.isEdited(r, c) && !s.formula(r, c),
                merge
            };
        },
        [model, sheet, showFormulas]
    );

    const getCellContent = useCallback(
        ([g, row]: Item): GridCell => {
            const pos = body[row];
            if (!sheet || !model || pos === undefined) {
                return { kind: GridCellKind.Loading, allowOverlay: false };
            }
            if (g === 0) {
                return {
                    kind: GridCellKind.Text,
                    data: "",
                    displayData: String(pos + 1),
                    allowOverlay: false,
                    readonly: true
                };
            }
            const col = cols[g - 1];
            const p = paintFor(pos, col);
            let span: [number, number] | undefined;
            if (p.merge && p.merge.c1 > p.merge.c0) {
                let g0 = -1;
                let g1 = -1;
                for (let c = p.merge.c0; c <= p.merge.c1; c++) {
                    const gi = colIndexOf[c];
                    if (gi > 0) {
                        if (g0 < 0) {
                            g0 = gi;
                        }
                        g1 = gi;
                    }
                }
                if (g1 > g0) {
                    span = [g0, g1];
                }
            }
            const edit = editable
                ? model.editText(
                      sheet.index,
                      sheet.rowOrder[p.merge ? p.merge.r0 : pos],
                      sheet.colOrder[p.merge ? p.merge.c0 : col]
                  )
                : p.text;
            const cell: TextCell & { paint?: typeof p } = {
                kind: GridCellKind.Text,
                data: edit,
                displayData: p.text,
                copyData: p.text,
                allowOverlay: editable,
                readonly: !editable,
                span
            };
            cell.paint = p;
            return cell;
        },
        [sheet, model, body, cols, colIndexOf, paintFor, editable]
    );

    const selectionTint = hexToRgba(props.accentColor || "#264AE5", 0.16);
    const textColor = "#1F1F1F";

    /** Rectangle of a merged area relative to a cell rect (rows/cols among the visible ones). */
    const mergeLayout = useCallback(
        (
            merge: CellRange,
            pos: number,
            col: number,
            r: { x: number; y: number; width: number; height: number },
            rowIndexOf: (p: number) => number
        ) => {
            let x = r.x;
            let width = 0;
            for (let c = merge.c0; c <= merge.c1; c++) {
                if (colIndexOf[c] > 0) {
                    const w = colPx(c);
                    if (c < col) {
                        x -= w;
                    }
                    width += w;
                }
            }
            let y = r.y;
            let height = 0;
            for (let p = merge.r0; p <= merge.r1; p++) {
                if (rowIndexOf(p) >= 0) {
                    const h = rowPx(p);
                    if (p < pos) {
                        y -= h;
                    }
                    height += h;
                }
            }
            return { x, y, width: Math.max(width, r.width), height: Math.max(height, r.height) };
        },
        [colIndexOf, colPx, rowPx]
    );

    const drawCell: DrawCellCallback = useCallback(
        (args, drawContent) => {
            const { ctx, rect: r, col: g, row, theme } = args;
            const cell = args.cell as TextCell & { paint?: PaintCell & { edited: boolean; merge?: CellRange } };
            if (g === 0) {
                const inSel = rect && row >= rect.y0 && row <= rect.y1;
                ctx.fillStyle = inSel ? theme.bgHeaderHasFocus : theme.bgHeader;
                ctx.fillRect(r.x, r.y, r.width, r.height);
                if (showRowNumbers) {
                    ctx.fillStyle = inSel ? theme.accentColor : theme.textHeader;
                    ctx.font = `${Math.max(8, Math.round(11 * zoom))}px ${fallbackFont}`;
                    ctx.textAlign = "center";
                    ctx.textBaseline = "middle";
                    ctx.fillText(cell.displayData, r.x + r.width / 2, r.y + r.height / 2);
                    if (isFilterOn && filtersActive) {
                        ctx.fillStyle = theme.accentColor;
                        ctx.fillText(cell.displayData, r.x + r.width / 2, r.y + r.height / 2);
                    }
                }
                return;
            }
            const p = cell.paint;
            if (!p) {
                drawContent();
                return;
            }
            const layout = p.merge
                ? mergeLayout(p.merge, body[row], cols[g - 1], r, x => bodyIndex[x] ?? -1)
                : undefined;
            paintCell(
                ctx,
                r,
                { ...p, layout },
                {
                    zoom,
                    defaultFont: fallbackFont,
                    textColor,
                    selected: args.highlighted,
                    edited: p.edited,
                    overlay: args.highlighted ? selectionTint : undefined
                }
            );
        },
        // eslint-disable-next-line react-hooks/exhaustive-deps
        [
            rect,
            zoom,
            fallbackFont,
            mergeLayout,
            body,
            cols,
            bodyIndex,
            selectionTint,
            isFilterOn,
            filtersActive,
            showRowNumbers,
            version
        ]
    );

    const drawHeader: DrawHeaderCallback = useCallback(
        (args, _drawContent) => {
            const { ctx, columnIndex: g, rect: r, theme, isSelected, hasSelectedCell } = args;
            if (!sheet || !model) {
                return;
            }
            // column letter band
            ctx.fillStyle = isSelected ? theme.accentColor : hasSelectedCell ? theme.bgHeaderHasFocus : theme.bgHeader;
            ctx.fillRect(r.x, r.y, r.width, band);
            ctx.strokeStyle = theme.borderColor;
            ctx.lineWidth = 1;
            ctx.beginPath();
            ctx.moveTo(r.x + r.width - 0.5, r.y);
            ctx.lineTo(r.x + r.width - 0.5, r.y + band);
            ctx.moveTo(r.x, r.y + band - 0.5);
            ctx.lineTo(r.x + r.width, r.y + band - 0.5);
            ctx.stroke();
            const colPos = g > 0 ? cols[g - 1] : -1;
            if (g > 0) {
                ctx.fillStyle = isSelected ? theme.accentFg : hasSelectedCell ? theme.accentColor : theme.textHeader;
                ctx.font = `${hasSelectedCell || isSelected ? "600 " : ""}${Math.max(
                    8,
                    Math.round(12 * zoom)
                )}px ${fallbackFont}`;
                ctx.textAlign = "center";
                ctx.textBaseline = "middle";
                ctx.fillText(colName(colPos), r.x + r.width / 2, r.y + band / 2);
                if (isFilterOn) {
                    const phys = sheet.colOrder[colPos];
                    const activeFilter = !!sheetFilters?.get(phys);
                    const s = Math.round(14 * zoom);
                    const bx = r.x + r.width - s - 3;
                    const by = r.y + (band - s) / 2;
                    ctx.fillStyle = activeFilter ? theme.accentColor : "#FFFFFF";
                    ctx.strokeStyle = activeFilter ? theme.accentColor : "#A0A0A0";
                    ctx.fillRect(bx, by, s, s);
                    ctx.strokeRect(bx + 0.5, by + 0.5, s - 1, s - 1);
                    ctx.fillStyle = activeFilter ? "#FFFFFF" : "#505050";
                    ctx.beginPath();
                    if (activeFilter) {
                        // funnel
                        ctx.moveTo(bx + s * 0.2, by + s * 0.25);
                        ctx.lineTo(bx + s * 0.8, by + s * 0.25);
                        ctx.lineTo(bx + s * 0.56, by + s * 0.55);
                        ctx.lineTo(bx + s * 0.56, by + s * 0.8);
                        ctx.lineTo(bx + s * 0.44, by + s * 0.72);
                        ctx.lineTo(bx + s * 0.44, by + s * 0.55);
                    } else {
                        ctx.moveTo(bx + s * 0.28, by + s * 0.38);
                        ctx.lineTo(bx + s * 0.72, by + s * 0.38);
                        ctx.lineTo(bx + s * 0.5, by + s * 0.66);
                    }
                    ctx.closePath();
                    ctx.fill();
                }
            }
            // frozen rows under the band
            let y = r.y + band;
            const frozenIndex = (p: number): number => (frozen.includes(p) ? 0 : -1);
            for (const pos of frozen) {
                const h = rowPx(pos);
                const cr = { x: r.x, y, width: r.width, height: h };
                if (g === 0) {
                    const sel = frozenSel?.pos === pos;
                    ctx.fillStyle = sel ? theme.bgHeaderHasFocus : theme.bgHeader;
                    ctx.fillRect(cr.x, cr.y, cr.width, cr.height);
                    if (showRowNumbers) {
                        ctx.fillStyle = sel ? theme.accentColor : theme.textHeader;
                        ctx.font = `${Math.max(8, Math.round(11 * zoom))}px ${fallbackFont}`;
                        ctx.textAlign = "center";
                        ctx.textBaseline = "middle";
                        ctx.fillText(String(pos + 1), cr.x + cr.width / 2, cr.y + h / 2);
                    }
                } else {
                    ctx.fillStyle = theme.bgCell;
                    ctx.fillRect(cr.x, cr.y, cr.width, cr.height);
                    const p = paintFor(pos, colPos);
                    const layout = p.merge ? mergeLayout(p.merge, pos, colPos, cr, frozenIndex) : undefined;
                    const inMergeRight = p.merge && colPos < p.merge.c1;
                    const inMergeBelow = p.merge && pos < p.merge.r1;
                    if (gridlines) {
                        ctx.strokeStyle = theme.horizontalBorderColor ?? theme.borderColor;
                        ctx.beginPath();
                        if (!inMergeBelow) {
                            ctx.moveTo(cr.x, cr.y + h - 0.5);
                            ctx.lineTo(cr.x + cr.width, cr.y + h - 0.5);
                        }
                        if (!inMergeRight) {
                            ctx.moveTo(cr.x + cr.width - 0.5, cr.y);
                            ctx.lineTo(cr.x + cr.width - 0.5, cr.y + h);
                        }
                        ctx.stroke();
                    }
                    paintCell(
                        ctx,
                        cr,
                        { ...p, layout },
                        { zoom, defaultFont: fallbackFont, textColor, selected: false, edited: p.edited }
                    );
                    if (frozenSel && frozenSel.pos === pos && frozenSel.col === colPos) {
                        ctx.strokeStyle = theme.accentColor;
                        ctx.lineWidth = 2;
                        ctx.strokeRect(cr.x + 1, cr.y + 1, cr.width - 2, h - 2);
                        ctx.lineWidth = 1;
                    }
                }
                y += h;
            }
            if (frozen.length) {
                ctx.fillStyle = "#B8B8B8";
                ctx.fillRect(r.x, r.y + r.height - 2, r.width, 2);
            }
        },
        // eslint-disable-next-line react-hooks/exhaustive-deps
        [
            sheet,
            model,
            band,
            cols,
            zoom,
            fallbackFont,
            isFilterOn,
            sheetFilters,
            frozen,
            rowPx,
            frozenSel,
            paintFor,
            mergeLayout,
            gridlines,
            showRowNumbers,
            version
        ]
    );

    const onHeaderClicked = useCallback(
        (
            g: number,
            e: {
                localEventX: number;
                localEventY: number;
                bounds: Rectangle;
                preventDefault: () => void;
                isDoubleClick?: boolean;
            }
        ) => {
            if (!sheet || !model) {
                return;
            }
            if (e.localEventY > band) {
                e.preventDefault();
                let y = band;
                for (const pos of frozen) {
                    const h = rowPx(pos);
                    if (e.localEventY < y + h) {
                        if (g === 0) {
                            setFrozenSel(undefined);
                            // select the frozen row: choose its first cell
                            setFrozenSel({ pos, col: cols[0], bounds: { ...e.bounds, y: e.bounds.y + y, height: h } });
                            setSelection(EMPTY_SELECTION);
                        } else {
                            const col = cols[g - 1];
                            setSelection(EMPTY_SELECTION);
                            setFrozenSel({
                                pos,
                                col,
                                bounds: { x: e.bounds.x, y: e.bounds.y + y, width: e.bounds.width, height: h }
                            });
                            if (e.isDoubleClick && editable) {
                                setFrozenEdit(model.editText(active, sheet.rowOrder[pos], sheet.colOrder[col]));
                            }
                        }
                        return;
                    }
                    y += h;
                }
                return;
            }
            setFrozenSel(undefined);
            if (g === 0) {
                e.preventDefault();
                setSelection(selectRect(1, 0, cols.length, Math.max(1, body.length)));
                return;
            }
            if (isFilterOn && e.localEventX > e.bounds.width - 20 * zoom) {
                e.preventDefault();
                setFilterMenu({ x: e.bounds.x + e.bounds.width - 260, y: e.bounds.y + band, colPos: cols[g - 1] });
            }
        },
        [sheet, model, band, frozen, rowPx, cols, body, isFilterOn, zoom, editable, active]
    );

    const onGridSelectionChange = useCallback(
        (next: GridSelection) => {
            setFrozenSel(undefined);
            setFrozenEdit(undefined);
            setFormulaEditing(false);
            const cur = next.current;
            if (cur && cur.range.x === 0) {
                // row numbers: select whole rows
                const width = cols.length;
                setSelection({
                    ...next,
                    current: {
                        ...cur,
                        cell: [1, cur.cell[1]],
                        range: { x: 1, y: cur.range.y, width, height: cur.range.height }
                    }
                });
                return;
            }
            if (next.columns.hasIndex(0)) {
                setSelection({ ...next, columns: next.columns.remove(0) });
                return;
            }
            setSelection(next);
        },
        [cols]
    );

    /* ================================================================ */
    /* Keyboard                                                         */
    /* ================================================================ */

    const onKeyDown = useCallback(
        (e: KeyboardEvent<HTMLDivElement>) => {
            const target = e.target as HTMLElement;
            const inInput = /^(INPUT|TEXTAREA|SELECT)$/.test(target.tagName) || target.isContentEditable;
            const ctrl = e.ctrlKey || e.metaKey;
            const key = e.key.toLowerCase();
            if (key === "f7") {
                e.preventDefault();
                run({ type: "spelling" });
                return;
            }
            if (inInput) {
                if (ctrl && key === "s") {
                    e.preventDefault();
                    save();
                }
                return;
            }
            // frozen cell selected: typing starts editing it
            if (frozenSel && !ctrl && editable && model && sheet) {
                if (e.key.length === 1) {
                    e.preventDefault();
                    setFrozenEdit(e.key);
                    return;
                }
                if (e.key === "Enter" || e.key === "F2") {
                    e.preventDefault();
                    setFrozenEdit(model.editText(active, sheet.rowOrder[frozenSel.pos], sheet.colOrder[frozenSel.col]));
                    return;
                }
                if (e.key === "Delete" || e.key === "Backspace") {
                    e.preventDefault();
                    commit([{ pos: frozenSel.pos, col: frozenSel.col, text: "" }]);
                    return;
                }
                if (e.key === "ArrowDown" && frozen.indexOf(frozenSel.pos) === frozen.length - 1 && body.length) {
                    e.preventDefault();
                    focusCell(body[0], frozenSel.col);
                    return;
                }
            }
            if (e.altKey && e.key === "=") {
                e.preventDefault();
                run({ type: "autosum", fn: "SUM" });
                return;
            }
            if (!ctrl) {
                return;
            }
            if (key === "z" && !e.shiftKey) {
                e.preventDefault();
                run({ type: "undo" });
            } else if (key === "y" || (key === "z" && e.shiftKey)) {
                e.preventDefault();
                run({ type: "redo" });
            } else if (key === "s") {
                e.preventDefault();
                save();
            } else if (key === "b" || key === "i" || key === "u") {
                e.preventDefault();
                run({ type: "toggle", prop: key === "b" ? "bold" : key === "i" ? "italic" : "underline" });
            } else if (key === "f") {
                e.preventDefault();
                run({ type: "find" });
            } else if (key === "h") {
                e.preventDefault();
                run({ type: "replace" });
            } else if (key === "e") {
                e.preventDefault();
                run({ type: "flashFill" });
            } else if (key === "l" && e.shiftKey) {
                e.preventDefault();
                run({ type: "filter" });
            } else if (key === "c") {
                copySelection(false, !!frozenSel);
            } else if (key === "x") {
                e.preventDefault();
                copySelection(true, true);
            } else if (key === "=" || key === "+") {
                e.preventDefault();
                run({ type: "zoom", value: "in" });
            } else if (key === "-") {
                e.preventDefault();
                run({ type: "zoom", value: "out" });
            }
        },
        [run, save, frozenSel, editable, model, sheet, active, commit, frozen, body, focusCell, copySelection]
    );

    useEffect(() => {
        // Ctrl + mouse wheel zooms
        const box = gridBoxRef.current;
        if (!box) {
            return;
        }
        const onWheel = (e: WheelEvent): void => {
            if (e.ctrlKey) {
                e.preventDefault();
                setZoom(z => {
                    const next =
                        e.deltaY < 0
                            ? ZOOMS.find(x => x > z + 0.001) ?? z
                            : [...ZOOMS].reverse().find(x => x < z - 0.001) ?? z;
                    return next;
                });
            }
        };
        box.addEventListener("wheel", onWheel, { passive: false });
        return () => box.removeEventListener("wheel", onWheel);
    }, [model]);

    /* ================================================================ */
    /* Render                                                           */
    /* ================================================================ */

    const theme = useMemo((): Partial<Theme> => {
        const base = gridTheme(props.accentColor, fontFamily);
        return {
            ...base,
            bgHeader: "#F3F3F3",
            textHeader: "#444444",
            baseFontStyle: `${Math.round(13 * zoom)}px`,
            headerFontStyle: `600 ${Math.round(12 * zoom)}px`,
            editorFontSize: `${Math.round(13 * zoom)}px`,
            cellHorizontalPadding: Math.max(2, Math.round(4 * zoom)),
            borderColor: gridlines ? "#E1E1E1" : "rgba(0,0,0,0)",
            horizontalBorderColor: gridlines ? "#E1E1E1" : "rgba(0,0,0,0)",
            headerBottomBorderColor: "#C8C8C8",
            textDark: textColor
        };
    }, [props.accentColor, fontFamily, zoom, gridlines]);

    const dirty = !!model && (model.dirty || localUnsaved);
    const pumpState = rowsPump.state ?? filePump.state;
    const working = !!busy || !!pumpState;
    const fileUriPresent = !!fileUri;
    const canSave = fileUriPresent && (canUploadDirectly(fileUri) || filePump.available);

    const numberFormatIndex = NUMBER_FORMATS.findIndex(
        n =>
            (n.numFmt ?? "General") === (activeFormat.numFmt ?? "General") || (!activeFormat.numFmt && n.numFmtId === 0)
    );
    const ribbonState: RibbonState = {
        format: activeFormat,
        editable: !!model && editable,
        structural: !!model && structural,
        canUndo: !!model?.canUndo,
        canRedo: !!model?.canRedo,
        working,
        dirty,
        canSave,
        showSave: editable && fileUriPresent,
        allowOpen: props.allowOpenLocal,
        canSendRows: rowsPump.available,
        filterOn: isFilterOn,
        filtersActive,
        gridlines,
        showFormulas,
        header,
        zoom,
        frozen: !!sheet && (sheet.freezeRows > 0 || sheet.freezeCols > 0),
        hasHiddenSheets: !!model?.sheets.some(s => s.hidden && !s.deleted),
        sortLabels: sortLabelsFor(activeCell?.col),
        numberFormatIndex
    };

    const stats = useMemo(() => {
        if (!model || !sheet || !rect || (rect.x0 === rect.x1 && rect.y0 === rect.y1)) {
            return undefined;
        }
        return selectionStats(model, sheet, { r0: rect.y0, r1: rect.y1, c0: rect.x0 - 1, c1: rect.x1 - 1 }, body, cols);
        // eslint-disable-next-line react-hooks/exhaustive-deps
    }, [model, sheet, rect, body, cols, version]);

    const nameBoxText = activeCell
        ? (() => {
              const range = selectionRange();
              if (range && (range.r0 !== range.r1 || range.c0 !== range.c1)) {
                  return `${colName(range.c0)}${range.r0 + 1}:${colName(range.c1)}${range.r1 + 1}`;
              }
              return `${colName(activeCell.col)}${activeCell.pos + 1}`;
          })()
        : "";

    const commitFormula = (): void => {
        if (!activeCell) {
            return;
        }
        if (commit([{ pos: activeCell.pos, col: activeCell.col, text: formulaText }])) {
            setFormulaEditing(false);
            if (frozenSel) {
                return;
            }
            const row = bodyIndex[activeCell.pos];
            if (row >= 0 && body[row + 1] !== undefined) {
                focusCell(body[row + 1], activeCell.col);
            }
            editorRef.current?.focus();
        }
    };

    const goToName = (text: string): void => {
        const ref = parseRef(text);
        if (!ref || !sheet) {
            setMessage({ tone: "error", text: "Type a cell reference such as A1 or B2:D10." });
            return;
        }
        if (ref.row >= sheet.rowOrder.length || ref.col >= sheet.colOrder.length) {
            setMessage({ tone: "error", text: "That cell is outside the sheet." });
            return;
        }
        if (!focusCell(ref.row, ref.col)) {
            setMessage({ tone: "error", text: "That cell is hidden or filtered out." });
            return;
        }
        if (ref.row2 !== undefined && ref.col2 !== undefined) {
            const y0 = bodyIndex[ref.row];
            const y1 = bodyIndex[Math.min(ref.row2, sheet.rowOrder.length - 1)];
            const x0 = colIndexOf[ref.col];
            const x1 = colIndexOf[Math.min(ref.col2, sheet.colOrder.length - 1)];
            if (y0 >= 0 && y1 >= 0 && x0 > 0 && x1 > 0) {
                setSelection(
                    selectRect(Math.min(x0, x1), Math.min(y0, y1), Math.abs(x1 - x0) + 1, Math.abs(y1 - y0) + 1, [
                        x0,
                        y0
                    ])
                );
            }
        }
        editorRef.current?.focus();
    };

    const menuItems = (kind: MenuState["kind"]): ReactElement => {
        const act = (c: Command) => () => {
            setMenu(undefined);
            run(c);
        };
        if (kind === "tab") {
            return (
                <div>
                    <MenuItem onClick={act({ type: "insertSheet" })} disabled={!structural}>
                        Insert sheet
                    </MenuItem>
                    <MenuItem onClick={act({ type: "renameSheet" })} disabled={!editable}>
                        Rename
                    </MenuItem>
                    <MenuItem onClick={act({ type: "deleteSheet" })} disabled={!structural}>
                        Delete
                    </MenuItem>
                    <MenuItem onClick={act({ type: "hideSheet" })} disabled={!editable}>
                        Hide
                    </MenuItem>
                    <MenuItem onClick={act({ type: "unhideSheet" })} disabled={!ribbonState.hasHiddenSheets}>
                        Unhide…
                    </MenuItem>
                </div>
            );
        }
        return (
            <div>
                <MenuItem icon="cut" shortcut="Ctrl+X" onClick={act({ type: "cut" })} disabled={!editable}>
                    Cut
                </MenuItem>
                <MenuItem icon="copy" shortcut="Ctrl+C" onClick={act({ type: "copy" })}>
                    Copy
                </MenuItem>
                <MenuItem icon="paste" shortcut="Ctrl+V" onClick={act({ type: "paste" })} disabled={!editable}>
                    Paste
                </MenuItem>
                <MenuSeparator />
                {kind !== "column" && (
                    <MenuItem onClick={act({ type: "insertRows" })} disabled={!structural}>
                        Insert rows above
                    </MenuItem>
                )}
                {kind !== "column" && (
                    <MenuItem onClick={act({ type: "insertRowsBelow" })} disabled={!structural}>
                        Insert rows below
                    </MenuItem>
                )}
                {kind !== "row" && (
                    <MenuItem onClick={act({ type: "insertCols" })} disabled={!structural}>
                        Insert columns left
                    </MenuItem>
                )}
                {kind !== "row" && (
                    <MenuItem onClick={act({ type: "insertColsRight" })} disabled={!structural}>
                        Insert columns right
                    </MenuItem>
                )}
                {kind !== "column" && (
                    <MenuItem onClick={act({ type: "deleteRows" })} disabled={!structural}>
                        Delete rows
                    </MenuItem>
                )}
                {kind !== "row" && (
                    <MenuItem onClick={act({ type: "deleteCols" })} disabled={!structural}>
                        Delete columns
                    </MenuItem>
                )}
                <MenuItem onClick={act({ type: "clear", what: "contents" })} disabled={!editable}>
                    Clear contents
                </MenuItem>
                <MenuSeparator />
                {kind !== "row" && (
                    <MenuItem icon="sortAsc" onClick={act({ type: "sort", desc: false })} disabled={!structural}>
                        Sort {ribbonState.sortLabels[0]}
                    </MenuItem>
                )}
                {kind !== "row" && (
                    <MenuItem icon="sortDesc" onClick={act({ type: "sort", desc: true })} disabled={!structural}>
                        Sort {ribbonState.sortLabels[1]}
                    </MenuItem>
                )}
                <MenuItem icon="filter" checked={isFilterOn} onClick={act({ type: "filter" })}>
                    Filter
                </MenuItem>
                <MenuSeparator />
                {kind !== "column" && (
                    <MenuItem onClick={act({ type: "rowHeight" })} disabled={!editable}>
                        Row height…
                    </MenuItem>
                )}
                {kind !== "row" && (
                    <MenuItem onClick={act({ type: "colWidth" })} disabled={!editable}>
                        Column width…
                    </MenuItem>
                )}
                {kind !== "column" && (
                    <MenuItem onClick={act({ type: "hideRows" })} disabled={!editable}>
                        Hide rows
                    </MenuItem>
                )}
                {kind !== "column" && (
                    <MenuItem onClick={act({ type: "unhideRows" })} disabled={!editable}>
                        Unhide rows
                    </MenuItem>
                )}
                {kind !== "row" && (
                    <MenuItem onClick={act({ type: "hideCols" })} disabled={!editable}>
                        Hide columns
                    </MenuItem>
                )}
                {kind !== "row" && (
                    <MenuItem onClick={act({ type: "unhideCols" })} disabled={!editable}>
                        Unhide columns
                    </MenuItem>
                )}
                {kind === "cell" && (
                    <MenuItem onClick={act({ type: "merge", mode: "center" })} disabled={!editable}>
                        Merge & Center
                    </MenuItem>
                )}
            </div>
        );
    };

    const spellAdvance = (s: SpellState): void => {
        const next = { ...s, cursor: s.cursor + 1, issue: undefined };
        setSpell({ ...next, loading: false });
        runSpell(next);
    };

    const visibleSheets = model?.sheets.filter(s => !s.hidden && !s.deleted) ?? [];

    return (
        <div
            ref={wrapperRef}
            className={`mx-smartsheet mx-smartsheet-workbook ${props.class ?? ""}`.trim()}
            style={props.style}
            onKeyDown={onKeyDown}
            onPasteCapture={onPasteEvent}
        >
            {props.sheetTitle?.value && <h4 className="mx-smartsheet-title mx-ss-title">{props.sheetTitle.value}</h4>}
            <Ribbon state={ribbonState} run={run} />

            {model && (
                <div className="mx-ss-formula-bar">
                    <input
                        className="mx-ss-namebox"
                        aria-label="Name box"
                        value={nameBox ?? nameBoxText}
                        onFocus={e => {
                            setNameBox(nameBoxText);
                            e.target.select();
                        }}
                        onChange={e => setNameBox(e.target.value)}
                        onBlur={() => setNameBox(undefined)}
                        onKeyDown={e => {
                            if (e.key === "Enter") {
                                e.preventDefault();
                                goToName(nameBox ?? "");
                                setNameBox(undefined);
                            } else if (e.key === "Escape") {
                                setNameBox(undefined);
                                editorRef.current?.focus();
                            }
                        }}
                    />
                    <button
                        type="button"
                        className="mx-ss-fx"
                        title="Insert function"
                        disabled={!editable}
                        onClick={() => setDialog({ kind: "function" })}
                    >
                        <Icon name="fx" />
                    </button>
                    <input
                        ref={formulaRef}
                        className="mx-ss-formula"
                        aria-label="Formula bar"
                        value={formulaText}
                        readOnly={!editable || !activeCell}
                        placeholder={activeCell ? "" : "Select a cell"}
                        onChange={e => {
                            setFormulaText(e.target.value);
                            setFormulaEditing(true);
                        }}
                        onKeyDown={e => {
                            if (e.key === "Enter") {
                                e.preventDefault();
                                commitFormula();
                            } else if (e.key === "Escape") {
                                e.preventDefault();
                                setFormulaEditing(false);
                                if (activeCell && sheet) {
                                    setFormulaText(
                                        model.editText(
                                            active,
                                            sheet.rowOrder[activeCell.pos],
                                            sheet.colOrder[activeCell.col]
                                        )
                                    );
                                }
                                editorRef.current?.focus();
                            }
                        }}
                    />
                </div>
            )}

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

            <div ref={gridBoxRef} className="mx-smartsheet-grid" style={{ height: Math.max(160, props.height || 520) }}>
                {sheet ? (
                    <DataEditor
                        ref={editorRef}
                        key={`${sheet.index}`}
                        columns={columns}
                        rows={body.length}
                        getCellContent={getCellContent}
                        drawCell={drawCell}
                        drawHeader={drawHeader}
                        onCellEdited={(location, value) => applyGridEdits([{ location, value }])}
                        onCellsEdited={(list: readonly EditListItem[]) => {
                            applyGridEdits(list);
                            return true;
                        }}
                        onDelete={() => {
                            clearContents();
                            return false;
                        }}
                        getCellsForSelection
                        onPaste={editable ? onPaste : false}
                        fillHandle={editable}
                        onFillPattern={onFillPattern}
                        rowMarkers="none"
                        freezeColumns={Math.min(freezeCols, columns.length)}
                        rowHeight={row => (body[row] === undefined ? 20 : rowPx(body[row]))}
                        headerHeight={headerHeight}
                        smoothScrollX
                        smoothScrollY
                        width="100%"
                        height="100%"
                        theme={theme}
                        gridSelection={selection}
                        onGridSelectionChange={onGridSelectionChange}
                        rangeSelect="rect"
                        columnSelect="multi"
                        rowSelect="none"
                        onColumnResize={(column, size) => setResizing({ key: column.id as string, px: size })}
                        onColumnResizeEnd={(column, size) => {
                            setResizing(undefined);
                            const id = String(column.id ?? "");
                            if (!id.startsWith("c")) {
                                return;
                            }
                            const phys = Number(id.slice(1));
                            const sel = selection.columns
                                .toArray()
                                .filter(c => c > 0)
                                .map(c => sheet.colOrder[cols[c - 1]]);
                            const targets = sel.includes(phys) ? sel : [phys];
                            model!.setColWidths(sheet.index, targets, pxToChars(size / zoom));
                            bump();
                        }}
                        onColumnMoved={
                            structural
                                ? (from, to) => {
                                      if (from === 0 || to === 0) {
                                          return;
                                      }
                                      model!.moveColumn(sheet.index, cols[from - 1], cols[to - 1]);
                                      bump();
                                  }
                                : undefined
                        }
                        onHeaderClicked={onHeaderClicked}
                        onHeaderContextMenu={(g, e) => {
                            e.preventDefault();
                            if (g > 0 && !selection.columns.hasIndex(g)) {
                                setSelection({
                                    columns: CompactSelection.fromSingleSelection(g),
                                    rows: CompactSelection.empty()
                                });
                            }
                            setMenu({ kind: "column", x: e.bounds.x + e.localEventX, y: e.bounds.y + e.localEventY });
                        }}
                        onCellContextMenu={([g, row], e) => {
                            e.preventDefault();
                            const inside = rect && g >= rect.x0 && g <= rect.x1 && row >= rect.y0 && row <= rect.y1;
                            if (g === 0) {
                                if (
                                    !(rect && row >= rect.y0 && row <= rect.y1 && rect.x1 - rect.x0 + 1 === cols.length)
                                ) {
                                    setSelection(selectRect(1, row, cols.length, 1));
                                }
                            } else if (!inside) {
                                setSelection(selectRect(g, row));
                            }
                            setFrozenSel(undefined);
                            setMenu({
                                kind: g === 0 ? "row" : "cell",
                                x: e.bounds.x + e.localEventX,
                                y: e.bounds.y + e.localEventY
                            });
                        }}
                        trailingRowOptions={
                            structural && !filtersActive ? { hint: "", sticky: false, tint: false } : undefined
                        }
                        onRowAppended={
                            structural && !filtersActive
                                ? () => {
                                      model!.insertRows(sheet.index, sheet.rowOrder.length);
                                      bump();
                                  }
                                : undefined
                        }
                        keybindings={{
                            search: false,
                            selectAll: true,
                            copy: true,
                            cut: false,
                            paste: editable,
                            delete: editable
                        }}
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
                {frozenSel && frozenEdit !== undefined && frozenSel.bounds && gridBoxRef.current && (
                    <input
                        className="mx-ss-frozen-editor"
                        autoFocus
                        value={frozenEdit}
                        style={{
                            left: frozenSel.bounds.x - gridBoxRef.current.getBoundingClientRect().left,
                            top: frozenSel.bounds.y - gridBoxRef.current.getBoundingClientRect().top,
                            width: Math.max(80, frozenSel.bounds.width),
                            height: frozenSel.bounds.height,
                            fontSize: Math.round(13 * zoom)
                        }}
                        onChange={e => setFrozenEdit(e.target.value)}
                        onBlur={() => {
                            commit([{ pos: frozenSel.pos, col: frozenSel.col, text: frozenEdit }]);
                            setFrozenEdit(undefined);
                        }}
                        onKeyDown={e => {
                            if (e.key === "Enter" || e.key === "Tab") {
                                e.preventDefault();
                                commit([{ pos: frozenSel.pos, col: frozenSel.col, text: frozenEdit }]);
                                setFrozenEdit(undefined);
                                wrapperRef.current?.focus();
                            } else if (e.key === "Escape") {
                                e.preventDefault();
                                setFrozenEdit(undefined);
                            }
                            e.stopPropagation();
                        }}
                    />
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

            <div className="mx-ss-statusbar" aria-live="polite">
                {model && (
                    <div className="mx-ss-sheet-tabs" role="tablist">
                        {visibleSheets.map(s => (
                            <button
                                key={s.index}
                                type="button"
                                role="tab"
                                aria-selected={s.index === active}
                                className={`mx-ss-sheet-tab${s.index === active ? " active" : ""}`}
                                onClick={() => switchSheet(s.index)}
                                onDoubleClick={() => editable && run({ type: "renameSheet" })}
                                onContextMenu={e => {
                                    e.preventDefault();
                                    switchSheet(s.index);
                                    setMenu({ kind: "tab", x: e.clientX, y: e.clientY - 150 });
                                }}
                            >
                                {s.name}
                            </button>
                        ))}
                        {structural && (
                            <button
                                type="button"
                                className="mx-ss-sheet-add"
                                title="New sheet"
                                aria-label="New sheet"
                                onClick={() => run({ type: "insertSheet" })}
                            >
                                +
                            </button>
                        )}
                    </div>
                )}
                <div className="mx-ss-status-text">
                    {message && (
                        <span
                            className={
                                message.tone === "error" ? "mx-smartsheet-status-error" : "mx-smartsheet-status-info"
                            }
                        >
                            {message.text}
                        </span>
                    )}
                    {model && sheet && !message && (
                        <span>
                            {(sheet.rowOrder.length - dataStart).toLocaleString()} rows × {sheet.colOrder.length}{" "}
                            columns
                            {isFilterOn && filtersActive
                                ? ` · ${(body.length + frozen.length - dataStart).toLocaleString()} shown`
                                : ""}
                            {model.circular ? " · Circular reference" : ""}
                            {!client.usesWorker ? " · main-thread mode" : ""}
                        </span>
                    )}
                </div>
                {stats && stats.count > 0 && (
                    <div className="mx-ss-stats">
                        {stats.numbers > 0 && <span>Average: {formatStat(stats.sum / stats.numbers)}</span>}
                        <span>Count: {stats.count.toLocaleString()}</span>
                        {stats.numbers > 0 && <span>Sum: {formatStat(stats.sum)}</span>}
                    </div>
                )}
                {model && (
                    <div className="mx-ss-zoom">
                        <button type="button" aria-label="Zoom out" onClick={() => run({ type: "zoom", value: "out" })}>
                            −
                        </button>
                        <input
                            type="range"
                            min={10}
                            max={400}
                            step={5}
                            value={Math.round(zoom * 100)}
                            aria-label="Zoom"
                            onChange={e => setZoom(Number(e.target.value) / 100)}
                        />
                        <button type="button" aria-label="Zoom in" onClick={() => run({ type: "zoom", value: "in" })}>
                            +
                        </button>
                        <button
                            type="button"
                            className="mx-ss-zoom-value"
                            title="Reset to 100%"
                            onClick={() => setZoom(1)}
                        >
                            {Math.round(zoom * 100)}%
                        </button>
                    </div>
                )}
            </div>

            {menu && (
                <div
                    className="mx-ss-context-backdrop"
                    onMouseDown={() => setMenu(undefined)}
                    onContextMenu={e => {
                        e.preventDefault();
                        setMenu(undefined);
                    }}
                >
                    <div
                        className="mx-ss-popover mx-ss-context"
                        role="menu"
                        style={{
                            left: Math.min(menu.x, window.innerWidth - 240),
                            top: Math.max(4, Math.min(menu.y, window.innerHeight - 520))
                        }}
                        onMouseDown={e => e.stopPropagation()}
                    >
                        {menuItems(menu.kind)}
                    </div>
                </div>
            )}

            {filterMenu && sheet && model && (
                <FilterMenu
                    x={filterMenu.x}
                    y={filterMenu.y}
                    title={
                        (dataStart
                            ? model.display(active, sheet.rowOrder[0], sheet.colOrder[filterMenu.colPos]).text
                            : "") || `Column ${colName(filterMenu.colPos)}`
                    }
                    sortLabels={sortLabelsFor(filterMenu.colPos)}
                    canSort={structural}
                    {...distinctValues(model, sheet, filterMenu.colPos, dataStart)}
                    current={sheetFilters?.get(sheet.colOrder[filterMenu.colPos])}
                    onSort={desc => sortBy([{ pos: filterMenu.colPos, desc }])}
                    onApply={f => {
                        const next = new Map(filters);
                        const map = new Map(next.get(active) ?? []);
                        const phys = sheet.colOrder[filterMenu.colPos];
                        if (f) {
                            map.set(phys, f);
                        } else {
                            map.delete(phys);
                        }
                        next.set(active, map);
                        setFilters(next);
                        setSelection(EMPTY_SELECTION);
                    }}
                    onClose={() => setFilterMenu(undefined)}
                />
            )}

            {dialog?.kind === "prompt" && (
                <PromptDialog
                    title={dialog.title}
                    label={dialog.label}
                    initial={dialog.initial}
                    type={dialog.type}
                    onOk={dialog.onOk}
                    onClose={() => setDialog(undefined)}
                />
            )}
            {dialog?.kind === "find" && model && (
                <FindDialog
                    replace={dialog.replace}
                    canReplace={editable}
                    initial=""
                    onClose={() => setDialog(undefined)}
                    onFindNext={findNext}
                    onFindAll={opts => {
                        const all = findAll(model, active, opts);
                        if (all.length) {
                            findNext(opts, false);
                        }
                        return all.length;
                    }}
                    onReplace={(opts, replacement) => {
                        if (activeCell && sheet) {
                            const text = replacedText(
                                model,
                                { sheet: active, row: activeCell.pos, col: activeCell.col },
                                opts,
                                replacement
                            );
                            if (text !== undefined) {
                                commit([{ pos: activeCell.pos, col: activeCell.col, text }]);
                            }
                        }
                        return findNext(opts, false);
                    }}
                    onReplaceAll={(opts, replacement) => {
                        const matches = findAll(model, active, opts);
                        let count = 0;
                        model.group(() => {
                            const bySheet = new Map<number, CellChange[]>();
                            matches.forEach(m => {
                                const text = replacedText(model, m, opts, replacement);
                                if (text === undefined) {
                                    return;
                                }
                                const s = model.sheets[m.sheet];
                                const entry = parseEntry(
                                    text,
                                    s.columnKind(s.colOrder[m.col], dataStart),
                                    s.workbook.date1904
                                );
                                const list = bySheet.get(m.sheet) ?? [];
                                list.push(
                                    entry.formula
                                        ? {
                                              r: s.rowOrder[m.row],
                                              c: s.colOrder[m.col],
                                              formula: entry.formula,
                                              value: isSupportedFormula(entry.formula)
                                                  ? undefined
                                                  : { k: K_ERR, s: "#NAME?" }
                                          }
                                        : {
                                              r: s.rowOrder[m.row],
                                              c: s.colOrder[m.col],
                                              value: entry.value,
                                              formula: null
                                          }
                                );
                                bySheet.set(m.sheet, list);
                                count++;
                            });
                            bySheet.forEach((list, index) => model.setCells(index, list));
                        });
                        bump();
                        return count;
                    }}
                />
            )}
            {dialog?.kind === "sort" && (
                <SortDialog
                    columns={columnChoices()}
                    initialCol={activeCell?.col ?? cols[0] ?? 0}
                    header={header}
                    onSort={(keys, h) => {
                        setHeader(h);
                        return sortBy(keys, h);
                    }}
                    onClose={() => setDialog(undefined)}
                />
            )}
            {dialog?.kind === "pivot" && model && sheet && (
                <PivotDialog
                    columns={columnChoices()}
                    initialCol={activeCell?.col ?? cols[0] ?? 0}
                    onClose={() => setDialog(undefined)}
                    onCreate={spec => {
                        const cells = buildPivot(model, sheet, { ...spec, dataStart });
                        const index = model.addSheet(`Pivot ${sheet.name}`.slice(0, 31), cells, [
                            24,
                            ...Array(Math.max(1, (cells[0]?.length ?? 1) - 1)).fill(14)
                        ]);
                        model.sheets[index].freezeRows = spec.columnField !== undefined ? 2 : 1;
                        switchSheet(index);
                        setMessage({
                            tone: "info",
                            text: `Created a pivot table with ${(cells.length - 2).toLocaleString()} groups.`
                        });
                        bump();
                    }}
                />
            )}
            {dialog?.kind === "duplicates" && model && sheet && (
                <DuplicatesDialog
                    columns={columnChoices()}
                    header={header}
                    onClose={() => setDialog(undefined)}
                    onRun={(colList, h) => {
                        setHeader(h);
                        const range = selectionRange();
                        const useRange = range && range.r1 > range.r0 && !wholeColumnsSelected ? range : undefined;
                        const dups = duplicateRows(
                            model,
                            sheet,
                            colList,
                            h && sheet.rowOrder.length > 1 ? 1 : 0,
                            useRange
                        );
                        if (dups.length) {
                            model.deleteRowsAt(sheet.index, dups);
                        }
                        const total = useRange
                            ? useRange.r1 - Math.max(useRange.r0, h ? 1 : 0) + 1
                            : sheet.rowOrder.length + dups.length - (h ? 1 : 0);
                        setMessage({
                            tone: "info",
                            text: dups.length
                                ? `${dups.length.toLocaleString()} duplicate rows found and removed; ${(
                                      total - dups.length
                                  ).toLocaleString()} unique rows remain.`
                                : "No duplicate values found."
                        });
                        setSelection(EMPTY_SELECTION);
                        bump();
                    }}
                />
            )}
            {dialog?.kind === "function" && (
                <FunctionDialog initial={dialog.name} onInsert={insertFunction} onClose={() => setDialog(undefined)} />
            )}
            {dialog?.kind === "unhideSheet" && model && (
                <UnhideSheetDialog
                    sheets={model.sheets
                        .filter(s => s.hidden && !s.deleted)
                        .map(s => ({ index: s.index, name: s.name }))}
                    onUnhide={i => {
                        model.setSheetHidden(i, false);
                        switchSheet(i);
                        bump();
                    }}
                    onClose={() => setDialog(undefined)}
                />
            )}
            {dialog?.kind === "spell" && spell && (
                <SpellDialog
                    loading={spell.loading}
                    error={spell.error}
                    issue={spell.issue}
                    done={spell.done}
                    onClose={() => {
                        setDialog(undefined);
                        setSpell(undefined);
                    }}
                    onIgnore={all => {
                        if (all && spell.issue) {
                            spell.ignored.add(spell.issue.word.toLowerCase());
                            setSpell({ ...spell });
                            runSpell({ ...spell, issue: undefined });
                        } else {
                            spellAdvance(spell);
                        }
                    }}
                    onChange={(to, all) => {
                        if (!spell.issue || !model || !sheet) {
                            return;
                        }
                        const word = spell.issue.word;
                        if (all) {
                            const { cells } = spellWords(sheet);
                            const changes = cells
                                .filter(c => c.words.includes(word))
                                .map(c => ({
                                    pos: c.row,
                                    col: c.col,
                                    text:
                                        "'" +
                                        replaceWord(
                                            sheet.rawCell(sheet.rowOrder[c.row], sheet.colOrder[c.col]).s ?? "",
                                            word,
                                            to
                                        )
                                }));
                            commit(changes);
                            spell.ignored.add(word.toLowerCase());
                            runSpell({ ...spell, issue: undefined });
                        } else {
                            const { row, col } = spell.issue;
                            const text = sheet.rawCell(sheet.rowOrder[row], sheet.colOrder[col]).s ?? "";
                            commit([{ pos: row, col, text: "'" + replaceWord(text, word, to) }]);
                            runSpell({ ...spell, issue: undefined });
                        }
                    }}
                />
            )}
        </div>
    );
}
