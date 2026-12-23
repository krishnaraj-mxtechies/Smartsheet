import { createElement, Fragment, ReactElement, useEffect, useMemo, useRef, useState } from "react";
import { FUNCTION_GROUPS } from "../../formula/evaluate";
import { AGGREGATION_LABELS, Aggregation, ColumnFilter, CONDITION_LABELS, ConditionOp, FindOptions } from "../tools";
import { Dialog, Field } from "./controls";

/* ------------------------------------------------------------------ */
/* Prompt                                                              */
/* ------------------------------------------------------------------ */

export function PromptDialog(props: {
    title: string;
    label: string;
    initial: string;
    type?: "text" | "number";
    onOk: (value: string) => string | void;
    onClose: () => void;
}): ReactElement {
    const [value, setValue] = useState(props.initial);
    const [error, setError] = useState<string>();
    const submit = (): void => {
        const err = props.onOk(value);
        if (err) {
            setError(err);
        } else {
            props.onClose();
        }
    };
    return (
        <Dialog
            title={props.title}
            onClose={props.onClose}
            width={320}
            footer={
                <Fragment>
                    <button type="button" className="btn btn-primary" onClick={submit}>
                        OK
                    </button>
                    <button type="button" className="btn btn-default" onClick={props.onClose}>
                        Cancel
                    </button>
                </Fragment>
            }
        >
            <form
                onSubmit={e => {
                    e.preventDefault();
                    submit();
                }}
            >
                <Field label={props.label}>
                    <input
                        className="form-control"
                        autoFocus
                        type={props.type ?? "text"}
                        step="any"
                        value={value}
                        onChange={e => setValue(e.target.value)}
                        onFocus={e => e.target.select()}
                    />
                </Field>
                {error && <div className="mx-ss-error">{error}</div>}
            </form>
        </Dialog>
    );
}

/* ------------------------------------------------------------------ */
/* Find and replace                                                    */
/* ------------------------------------------------------------------ */

export function FindDialog(props: {
    replace: boolean;
    canReplace: boolean;
    initial: string;
    onFindAll: (opts: FindOptions) => number;
    onFindNext: (opts: FindOptions, backwards: boolean) => boolean;
    onReplace: (opts: FindOptions, replacement: string) => boolean;
    onReplaceAll: (opts: FindOptions, replacement: string) => number;
    onClose: () => void;
}): ReactElement {
    const [mode, setMode] = useState<"find" | "replace">(props.replace ? "replace" : "find");
    const [text, setText] = useState(props.initial);
    const [replacement, setReplacement] = useState("");
    const [matchCase, setMatchCase] = useState(false);
    const [wholeCell, setWholeCell] = useState(false);
    const [inFormulas, setInFormulas] = useState(false);
    const [allSheets, setAllSheets] = useState(false);
    const [note, setNote] = useState<string>();
    const opts: FindOptions = { text, matchCase, wholeCell, inFormulas: inFormulas || mode === "replace", allSheets };
    const next = (backwards = false): void => {
        if (!text) {
            return;
        }
        setNote(props.onFindNext(opts, backwards) ? undefined : "No matches found.");
    };
    return (
        <Dialog
            title="Find and Replace"
            onClose={props.onClose}
            width={560}
            footer={
                <Fragment>
                    {mode === "replace" && (
                        <Fragment>
                            <button
                                type="button"
                                className="btn btn-default"
                                disabled={!text}
                                onClick={() => {
                                    const n = props.onReplaceAll(opts, replacement);
                                    setNote(n ? `Made ${n.toLocaleString()} replacements.` : "No matches found.");
                                }}
                            >
                                Replace All
                            </button>
                            <button
                                type="button"
                                className="btn btn-default"
                                disabled={!text}
                                onClick={() =>
                                    setNote(props.onReplace(opts, replacement) ? undefined : "No matches found.")
                                }
                            >
                                Replace
                            </button>
                        </Fragment>
                    )}
                    <button
                        type="button"
                        className="btn btn-default"
                        disabled={!text}
                        onClick={() => {
                            const n = props.onFindAll(opts);
                            setNote(n ? `${n.toLocaleString()} cells found.` : "No matches found.");
                        }}
                    >
                        Find All
                    </button>
                    <button type="button" className="btn btn-default" disabled={!text} onClick={() => next(true)}>
                        Find Previous
                    </button>
                    <button type="button" className="btn btn-primary" disabled={!text} onClick={() => next()}>
                        Find Next
                    </button>
                </Fragment>
            }
        >
            <div className="mx-ss-dialog-tabs" role="tablist">
                <button
                    type="button"
                    role="tab"
                    aria-selected={mode === "find"}
                    className={mode === "find" ? "active" : ""}
                    onClick={() => setMode("find")}
                >
                    Find
                </button>
                {props.canReplace && (
                    <button
                        type="button"
                        role="tab"
                        aria-selected={mode === "replace"}
                        className={mode === "replace" ? "active" : ""}
                        onClick={() => setMode("replace")}
                    >
                        Replace
                    </button>
                )}
            </div>
            <form
                onSubmit={e => {
                    e.preventDefault();
                    next();
                }}
            >
                <Field label="Find what">
                    <input className="form-control" autoFocus value={text} onChange={e => setText(e.target.value)} />
                </Field>
                {mode === "replace" && (
                    <Field label="Replace with">
                        <input
                            className="form-control"
                            value={replacement}
                            onChange={e => setReplacement(e.target.value)}
                        />
                    </Field>
                )}
                <button type="submit" hidden />
            </form>
            <div className="mx-ss-options">
                <label className="mx-ss-check">
                    <input type="checkbox" checked={matchCase} onChange={e => setMatchCase(e.target.checked)} /> Match
                    case
                </label>
                <label className="mx-ss-check">
                    <input type="checkbox" checked={wholeCell} onChange={e => setWholeCell(e.target.checked)} /> Match
                    entire cell contents
                </label>
                <label className="mx-ss-check">
                    <input type="checkbox" checked={allSheets} onChange={e => setAllSheets(e.target.checked)} /> Search
                    all sheets
                </label>
                {mode === "find" && (
                    <label className="mx-ss-check">
                        <input type="checkbox" checked={inFormulas} onChange={e => setInFormulas(e.target.checked)} />{" "}
                        Look in formulas
                    </label>
                )}
            </div>
            {note && <div className="mx-ss-note">{note}</div>}
        </Dialog>
    );
}

/* ------------------------------------------------------------------ */
/* Sort                                                                */
/* ------------------------------------------------------------------ */

export interface ColumnChoice {
    pos: number;
    label: string;
    kind: "text" | "number" | "date" | "boolean";
}

export function orderLabels(kind: ColumnChoice["kind"]): [string, string] {
    return kind === "number"
        ? ["Smallest to Largest", "Largest to Smallest"]
        : kind === "date"
        ? ["Oldest to Newest", "Newest to Oldest"]
        : ["A to Z", "Z to A"];
}

export function SortDialog(props: {
    columns: ColumnChoice[];
    initialCol: number;
    header: boolean;
    onSort: (keys: Array<{ pos: number; desc: boolean }>, header: boolean) => string | void;
    onClose: () => void;
}): ReactElement {
    const [levels, setLevels] = useState<Array<{ pos: number; desc: boolean }>>([
        { pos: props.initialCol, desc: false }
    ]);
    const [header, setHeader] = useState(props.header);
    const [error, setError] = useState<string>();
    const kindOf = (pos: number): ColumnChoice["kind"] => props.columns.find(c => c.pos === pos)?.kind ?? "text";
    return (
        <Dialog
            title="Sort"
            onClose={props.onClose}
            width={520}
            footer={
                <Fragment>
                    <button
                        type="button"
                        className="btn btn-primary"
                        onClick={() => {
                            const err = props.onSort(levels, header);
                            if (err) {
                                setError(err);
                            } else {
                                props.onClose();
                            }
                        }}
                    >
                        OK
                    </button>
                    <button type="button" className="btn btn-default" onClick={props.onClose}>
                        Cancel
                    </button>
                </Fragment>
            }
        >
            <div className="mx-ss-row mx-ss-gap">
                <button
                    type="button"
                    className="btn btn-default btn-sm"
                    disabled={levels.length >= 6}
                    onClick={() =>
                        setLevels([
                            ...levels,
                            { pos: props.columns.find(c => !levels.some(l => l.pos === c.pos))?.pos ?? 0, desc: false }
                        ])
                    }
                >
                    + Add level
                </button>
                <button
                    type="button"
                    className="btn btn-default btn-sm"
                    disabled={levels.length <= 1}
                    onClick={() => setLevels(levels.slice(0, -1))}
                >
                    − Delete level
                </button>
                <label className="mx-ss-check mx-ss-push">
                    <input type="checkbox" checked={header} onChange={e => setHeader(e.target.checked)} /> My data has
                    headers
                </label>
            </div>
            <table className="mx-ss-table">
                <thead>
                    <tr>
                        <th />
                        <th>Column</th>
                        <th>Order</th>
                    </tr>
                </thead>
                <tbody>
                    {levels.map((level, i) => (
                        <tr key={i}>
                            <td>{i === 0 ? "Sort by" : "Then by"}</td>
                            <td>
                                <select
                                    className="form-control"
                                    value={level.pos}
                                    onChange={e =>
                                        setLevels(
                                            levels.map((l, j) => (j === i ? { ...l, pos: Number(e.target.value) } : l))
                                        )
                                    }
                                >
                                    {props.columns.map(c => (
                                        <option key={c.pos} value={c.pos}>
                                            {c.label}
                                        </option>
                                    ))}
                                </select>
                            </td>
                            <td>
                                <select
                                    className="form-control"
                                    value={level.desc ? "desc" : "asc"}
                                    onChange={e =>
                                        setLevels(
                                            levels.map((l, j) =>
                                                j === i ? { ...l, desc: e.target.value === "desc" } : l
                                            )
                                        )
                                    }
                                >
                                    <option value="asc">{orderLabels(kindOf(level.pos))[0]}</option>
                                    <option value="desc">{orderLabels(kindOf(level.pos))[1]}</option>
                                </select>
                            </td>
                        </tr>
                    ))}
                </tbody>
            </table>
            {error && <div className="mx-ss-error">{error}</div>}
        </Dialog>
    );
}

/* ------------------------------------------------------------------ */
/* Pivot table                                                         */
/* ------------------------------------------------------------------ */

export function PivotDialog(props: {
    columns: ColumnChoice[];
    initialCol: number;
    onCreate: (spec: { rowField: number; columnField?: number; valueField: number; aggregation: Aggregation }) => void;
    onClose: () => void;
}): ReactElement {
    const numeric = props.columns.find(c => c.kind === "number");
    const [rowField, setRowField] = useState(props.initialCol);
    const [columnField, setColumnField] = useState<number>(-1);
    const [valueField, setValueField] = useState(numeric?.pos ?? props.initialCol);
    const [aggregation, setAggregation] = useState<Aggregation>(numeric ? "sum" : "count");
    return (
        <Dialog
            title="Create PivotTable"
            onClose={props.onClose}
            width={420}
            footer={
                <Fragment>
                    <button
                        type="button"
                        className="btn btn-primary"
                        onClick={() => {
                            props.onCreate({
                                rowField,
                                columnField: columnField >= 0 ? columnField : undefined,
                                valueField,
                                aggregation
                            });
                            props.onClose();
                        }}
                    >
                        Create
                    </button>
                    <button type="button" className="btn btn-default" onClick={props.onClose}>
                        Cancel
                    </button>
                </Fragment>
            }
        >
            <p className="mx-ss-help">
                The pivot table is placed on a new sheet. It summarizes the data rows of this sheet.
            </p>
            <Field label="Rows">
                <select className="form-control" value={rowField} onChange={e => setRowField(Number(e.target.value))}>
                    {props.columns.map(c => (
                        <option key={c.pos} value={c.pos}>
                            {c.label}
                        </option>
                    ))}
                </select>
            </Field>
            <Field label="Columns (optional)">
                <select
                    className="form-control"
                    value={columnField}
                    onChange={e => setColumnField(Number(e.target.value))}
                >
                    <option value={-1}>(none)</option>
                    {props.columns.map(c => (
                        <option key={c.pos} value={c.pos}>
                            {c.label}
                        </option>
                    ))}
                </select>
            </Field>
            <Field label="Values">
                <select
                    className="form-control"
                    value={valueField}
                    onChange={e => setValueField(Number(e.target.value))}
                >
                    {props.columns.map(c => (
                        <option key={c.pos} value={c.pos}>
                            {c.label}
                        </option>
                    ))}
                </select>
            </Field>
            <Field label="Summarize values by">
                <select
                    className="form-control"
                    value={aggregation}
                    onChange={e => setAggregation(e.target.value as Aggregation)}
                >
                    {(Object.keys(AGGREGATION_LABELS) as Aggregation[]).map(a => (
                        <option key={a} value={a}>
                            {AGGREGATION_LABELS[a]}
                        </option>
                    ))}
                </select>
            </Field>
        </Dialog>
    );
}

/* ------------------------------------------------------------------ */
/* Remove duplicates                                                   */
/* ------------------------------------------------------------------ */

export function DuplicatesDialog(props: {
    columns: ColumnChoice[];
    header: boolean;
    onRun: (cols: number[], header: boolean) => void;
    onClose: () => void;
}): ReactElement {
    const [selected, setSelected] = useState<Set<number>>(() => new Set(props.columns.map(c => c.pos)));
    const [header, setHeader] = useState(props.header);
    return (
        <Dialog
            title="Remove Duplicates"
            onClose={props.onClose}
            width={380}
            footer={
                <Fragment>
                    <button
                        type="button"
                        className="btn btn-primary"
                        disabled={!selected.size}
                        onClick={() => {
                            props.onRun(
                                props.columns.filter(c => selected.has(c.pos)).map(c => c.pos),
                                header
                            );
                            props.onClose();
                        }}
                    >
                        OK
                    </button>
                    <button type="button" className="btn btn-default" onClick={props.onClose}>
                        Cancel
                    </button>
                </Fragment>
            }
        >
            <p className="mx-ss-help">
                Rows whose values match in all selected columns are deleted; the first one is kept.
            </p>
            <div className="mx-ss-row mx-ss-gap">
                <button
                    type="button"
                    className="btn btn-default btn-sm"
                    onClick={() => setSelected(new Set(props.columns.map(c => c.pos)))}
                >
                    Select All
                </button>
                <button type="button" className="btn btn-default btn-sm" onClick={() => setSelected(new Set())}>
                    Unselect All
                </button>
                <label className="mx-ss-check mx-ss-push">
                    <input type="checkbox" checked={header} onChange={e => setHeader(e.target.checked)} /> My data has
                    headers
                </label>
            </div>
            <div className="mx-ss-checklist">
                {props.columns.map(c => (
                    <label key={c.pos} className="mx-ss-check">
                        <input
                            type="checkbox"
                            checked={selected.has(c.pos)}
                            onChange={e => {
                                const next = new Set(selected);
                                if (e.target.checked) {
                                    next.add(c.pos);
                                } else {
                                    next.delete(c.pos);
                                }
                                setSelected(next);
                            }}
                        />{" "}
                        {c.label}
                    </label>
                ))}
            </div>
        </Dialog>
    );
}

/* ------------------------------------------------------------------ */
/* Insert function                                                     */
/* ------------------------------------------------------------------ */

const FUNCTION_HELP: Record<string, string> = {
    SUM: "SUM(number1, [number2], …) – adds numbers and ranges",
    AVERAGE: "AVERAGE(number1, [number2], …) – arithmetic mean",
    COUNT: "COUNT(value1, [value2], …) – counts cells with numbers",
    COUNTA: "COUNTA(value1, …) – counts cells that are not empty",
    MIN: "MIN(number1, …) – smallest value",
    MAX: "MAX(number1, …) – largest value",
    IF: "IF(logical_test, value_if_true, [value_if_false])",
    IFERROR: "IFERROR(value, value_if_error)",
    ROUND: "ROUND(number, num_digits)",
    VLOOKUP: "VLOOKUP(lookup_value, table_array, col_index_num, [range_lookup])",
    XLOOKUP: "XLOOKUP(lookup_value, lookup_array, return_array, [if_not_found])",
    SUMIF: "SUMIF(range, criteria, [sum_range])",
    COUNTIF: "COUNTIF(range, criteria)",
    SUMIFS: "SUMIFS(sum_range, criteria_range1, criteria1, …)",
    CONCAT: "CONCAT(text1, [text2], …)",
    TEXT: 'TEXT(value, format_text) – e.g. TEXT(A1, "0.00")',
    TODAY: "TODAY() – current date",
    INDEX: "INDEX(array, row_num, [column_num])",
    MATCH: "MATCH(lookup_value, lookup_array, [match_type])",
    LEFT: "LEFT(text, [num_chars])",
    DATE: "DATE(year, month, day)"
};

export function FunctionDialog(props: {
    initial?: string;
    onInsert: (name: string) => void;
    onClose: () => void;
}): ReactElement {
    const [group, setGroup] = useState(FUNCTION_GROUPS[0].group);
    const [query, setQuery] = useState("");
    const all = useMemo(() => Array.from(new Set(FUNCTION_GROUPS.flatMap(g => g.names))).sort(), []);
    const names = query
        ? all.filter(n => n.includes(query.toUpperCase()))
        : FUNCTION_GROUPS.find(g => g.group === group)!.names;
    const [selected, setSelected] = useState(props.initial ?? names[0]);
    return (
        <Dialog
            title="Insert Function"
            onClose={props.onClose}
            width={440}
            footer={
                <Fragment>
                    <button
                        type="button"
                        className="btn btn-primary"
                        disabled={!selected}
                        onClick={() => {
                            props.onInsert(selected);
                            props.onClose();
                        }}
                    >
                        Insert
                    </button>
                    <button type="button" className="btn btn-default" onClick={props.onClose}>
                        Cancel
                    </button>
                </Fragment>
            }
        >
            <div className="mx-ss-row mx-ss-gap">
                <input
                    className="form-control"
                    placeholder="Search for a function"
                    autoFocus
                    value={query}
                    onChange={e => setQuery(e.target.value)}
                />
                <select
                    className="form-control"
                    value={group}
                    disabled={!!query}
                    onChange={e => setGroup(e.target.value)}
                >
                    {FUNCTION_GROUPS.map(g => (
                        <option key={g.group}>{g.group}</option>
                    ))}
                </select>
            </div>
            <div className="mx-ss-listbox" role="listbox">
                {names.map(n => (
                    <div
                        key={n}
                        role="option"
                        aria-selected={n === selected}
                        className={n === selected ? "selected" : ""}
                        onClick={() => setSelected(n)}
                        onDoubleClick={() => {
                            props.onInsert(n);
                            props.onClose();
                        }}
                    >
                        {n}
                    </div>
                ))}
            </div>
            <div className="mx-ss-help">{FUNCTION_HELP[selected] ?? `${selected}(…)`}</div>
        </Dialog>
    );
}

/* ------------------------------------------------------------------ */
/* Spelling                                                            */
/* ------------------------------------------------------------------ */

export interface SpellIssue {
    word: string;
    cellRef: string;
    context: string;
    suggestions: string[];
}

export function SpellDialog(props: {
    loading: boolean;
    error?: string;
    issue?: SpellIssue;
    done: boolean;
    onIgnore: (all: boolean) => void;
    onChange: (to: string, all: boolean) => void;
    onClose: () => void;
}): ReactElement {
    const [choice, setChoice] = useState("");
    useEffect(() => setChoice(props.issue?.suggestions[0] ?? props.issue?.word ?? ""), [props.issue]);
    const issue = props.issue;
    return (
        <Dialog title="Spelling: English" onClose={props.onClose} width={440}>
            {props.loading ? (
                <p>Loading the dictionary…</p>
            ) : props.error ? (
                <div className="mx-ss-error">{props.error}</div>
            ) : props.done || !issue ? (
                <p>The spelling check is complete for this sheet.</p>
            ) : (
                <div className="mx-ss-spell">
                    <div>
                        <Field label={`Not in dictionary (${issue.cellRef})`}>
                            <div className="mx-ss-spell-context">
                                {issue.context
                                    .split(new RegExp(`(${issue.word.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")})`))
                                    .map((part, i) =>
                                        part === issue.word ? <mark key={i}>{part}</mark> : <span key={i}>{part}</span>
                                    )}
                            </div>
                        </Field>
                        <Field label="Change to">
                            <input className="form-control" value={choice} onChange={e => setChoice(e.target.value)} />
                        </Field>
                        <div className="mx-ss-listbox mx-ss-suggestions" role="listbox" aria-label="Suggestions">
                            {issue.suggestions.length ? (
                                issue.suggestions.map(s => (
                                    <div
                                        key={s}
                                        role="option"
                                        aria-selected={s === choice}
                                        className={s === choice ? "selected" : ""}
                                        onClick={() => setChoice(s)}
                                        onDoubleClick={() => props.onChange(s, false)}
                                    >
                                        {s}
                                    </div>
                                ))
                            ) : (
                                <div className="mx-ss-help">(No suggestions)</div>
                            )}
                        </div>
                    </div>
                    <div className="mx-ss-spell-actions">
                        <button type="button" className="btn btn-default" onClick={() => props.onIgnore(false)}>
                            Ignore Once
                        </button>
                        <button type="button" className="btn btn-default" onClick={() => props.onIgnore(true)}>
                            Ignore All
                        </button>
                        <button
                            type="button"
                            className="btn btn-primary"
                            disabled={!choice}
                            onClick={() => props.onChange(choice, false)}
                        >
                            Change
                        </button>
                        <button
                            type="button"
                            className="btn btn-default"
                            disabled={!choice}
                            onClick={() => props.onChange(choice, true)}
                        >
                            Change All
                        </button>
                    </div>
                </div>
            )}
        </Dialog>
    );
}

/* ------------------------------------------------------------------ */
/* Filter menu (popover under a column header)                         */
/* ------------------------------------------------------------------ */

export function FilterMenu(props: {
    x: number;
    y: number;
    title: string;
    sortLabels: [string, string];
    canSort: boolean;
    values: Array<{ text: string; count: number }>;
    truncated: boolean;
    current?: ColumnFilter;
    onSort: (desc: boolean) => void;
    onApply: (filter: ColumnFilter | undefined) => void;
    onClose: () => void;
}): ReactElement {
    const [search, setSearch] = useState("");
    const [checked, setChecked] = useState<Set<string>>(
        () => new Set(props.current?.values ? Array.from(props.current.values) : props.values.map(v => v.text))
    );
    const [op, setOp] = useState<ConditionOp | "">(props.current?.condition?.op ?? "");
    const [operand, setOperand] = useState(props.current?.condition?.value ?? "");
    const ref = useRef<HTMLDivElement>(null);
    useEffect(() => {
        const onDown = (e: MouseEvent): void => {
            if (ref.current && !ref.current.contains(e.target as Node)) {
                props.onClose();
            }
        };
        document.addEventListener("mousedown", onDown);
        return () => document.removeEventListener("mousedown", onDown);
    });
    const shown = search ? props.values.filter(v => v.text.toLowerCase().includes(search.toLowerCase())) : props.values;
    const allChecked = shown.every(v => checked.has(v.text));
    const apply = (): void => {
        const everything = props.values.every(v => checked.has(v.text)) && !props.truncated;
        const filter: ColumnFilter = {};
        if (!everything) {
            filter.values = new Set(checked);
        }
        if (op) {
            filter.condition = { op, value: operand };
        }
        props.onApply(filter.values || filter.condition ? filter : undefined);
        props.onClose();
    };
    return (
        <div
            ref={ref}
            className="mx-ss-filter-menu"
            role="dialog"
            aria-label={`Filter ${props.title}`}
            style={{
                left: Math.max(4, Math.min(props.x, window.innerWidth - 290)),
                top: Math.min(props.y, window.innerHeight - 440)
            }}
            onKeyDown={e => e.key === "Escape" && props.onClose()}
        >
            {props.canSort && (
                <Fragment>
                    <button
                        type="button"
                        className="mx-ss-menuitem"
                        onClick={() => {
                            props.onSort(false);
                            props.onClose();
                        }}
                    >
                        Sort {props.sortLabels[0]}
                    </button>
                    <button
                        type="button"
                        className="mx-ss-menuitem"
                        onClick={() => {
                            props.onSort(true);
                            props.onClose();
                        }}
                    >
                        Sort {props.sortLabels[1]}
                    </button>
                    <div className="mx-ss-menu-sep" />
                </Fragment>
            )}
            <button
                type="button"
                className="mx-ss-menuitem"
                disabled={!props.current}
                onClick={() => {
                    props.onApply(undefined);
                    props.onClose();
                }}
            >
                Clear filter from “{props.title}”
            </button>
            <div className="mx-ss-filter-condition">
                <select
                    className="form-control"
                    value={op}
                    onChange={e => setOp(e.target.value as ConditionOp | "")}
                    aria-label="Condition"
                >
                    <option value="">Condition: none</option>
                    {(Object.keys(CONDITION_LABELS) as ConditionOp[]).map(k => (
                        <option key={k} value={k}>
                            {CONDITION_LABELS[k]}
                        </option>
                    ))}
                </select>
                {op && op !== "blank" && op !== "notBlank" && (
                    <input
                        className="form-control"
                        value={operand}
                        onChange={e => setOperand(e.target.value)}
                        aria-label="Value"
                    />
                )}
            </div>
            <input
                className="form-control"
                placeholder="Search"
                value={search}
                onChange={e => setSearch(e.target.value)}
                autoFocus
            />
            <div className="mx-ss-filter-values">
                <label className="mx-ss-check">
                    <input
                        type="checkbox"
                        checked={allChecked}
                        onChange={e => {
                            const next = new Set(checked);
                            shown.forEach(v => (e.target.checked ? next.add(v.text) : next.delete(v.text)));
                            setChecked(next);
                        }}
                    />{" "}
                    (Select All{search ? " search results" : ""})
                </label>
                {shown.slice(0, 1000).map(v => (
                    <label key={v.text} className="mx-ss-check">
                        <input
                            type="checkbox"
                            checked={checked.has(v.text)}
                            onChange={e => {
                                const next = new Set(checked);
                                if (e.target.checked) {
                                    next.add(v.text);
                                } else {
                                    next.delete(v.text);
                                }
                                setChecked(next);
                            }}
                        />{" "}
                        {v.text === "" ? "(Blanks)" : v.text}{" "}
                        <span className="mx-ss-count">{v.count.toLocaleString()}</span>
                    </label>
                ))}
                {(shown.length > 1000 || props.truncated) && (
                    <div className="mx-ss-help">Not all values are listed; use Search or a condition.</div>
                )}
            </div>
            <div className="mx-ss-filter-foot">
                <button type="button" className="btn btn-primary btn-sm" onClick={apply}>
                    OK
                </button>
                <button type="button" className="btn btn-default btn-sm" onClick={props.onClose}>
                    Cancel
                </button>
            </div>
        </div>
    );
}

/* ------------------------------------------------------------------ */
/* Unhide sheet                                                        */
/* ------------------------------------------------------------------ */

export function UnhideSheetDialog(props: {
    sheets: Array<{ index: number; name: string }>;
    onUnhide: (index: number) => void;
    onClose: () => void;
}): ReactElement {
    const [selected, setSelected] = useState(props.sheets[0]?.index ?? -1);
    return (
        <Dialog
            title="Unhide"
            onClose={props.onClose}
            width={320}
            footer={
                <Fragment>
                    <button
                        type="button"
                        className="btn btn-primary"
                        disabled={selected < 0}
                        onClick={() => {
                            props.onUnhide(selected);
                            props.onClose();
                        }}
                    >
                        OK
                    </button>
                    <button type="button" className="btn btn-default" onClick={props.onClose}>
                        Cancel
                    </button>
                </Fragment>
            }
        >
            <div className="mx-ss-listbox" role="listbox">
                {props.sheets.map(s => (
                    <div
                        key={s.index}
                        role="option"
                        aria-selected={s.index === selected}
                        className={s.index === selected ? "selected" : ""}
                        onClick={() => setSelected(s.index)}
                    >
                        {s.name}
                    </div>
                ))}
            </div>
        </Dialog>
    );
}
