import { createElement, ReactElement, useEffect, useRef, useState } from "react";
import type { ImportPlan } from "../engine/importExport";
import { formatValue } from "../engine/valueCodec";

export interface ImportDialogProps {
    plan: ImportPlan;
    /** More rows exist in the data source than are loaded; matching may be incomplete. */
    partial: boolean;
    loadingAll: boolean;
    onLoadAll: () => void;
    canSendUnmatched: boolean;
    batch: boolean;
    onApply: (sendUnmatched: boolean) => void;
    onCancel: () => void;
}

const PREVIEW_LIMIT = 200;

export function ImportDialog(props: ImportDialogProps): ReactElement {
    const { plan } = props;
    const [sendUnmatched, setSendUnmatched] = useState(props.canSendUnmatched);
    const dialogRef = useRef<HTMLDivElement>(null);

    useEffect(() => {
        dialogRef.current?.focus();
    }, []);

    const nothingToDo = plan.changes.length === 0 && !(sendUnmatched && plan.unmatched.length > 0);
    const changedRows = new Set(plan.changes.map(c => c.item.id)).size;

    return (
        <div
            className="mx-smartsheet-modal-backdrop"
            onMouseDown={e => e.target === e.currentTarget && props.onCancel()}
        >
            <div
                className="mx-smartsheet-modal"
                role="dialog"
                aria-modal="true"
                aria-labelledby="mx-smartsheet-import-title"
                tabIndex={-1}
                ref={dialogRef}
                onKeyDown={e => e.key === "Escape" && props.onCancel()}
            >
                <div className="mx-smartsheet-modal-header">
                    <h4 id="mx-smartsheet-import-title">Import preview – {plan.fileName}</h4>
                </div>
                <div className="mx-smartsheet-modal-body">
                    <div className="mx-smartsheet-stats">
                        <Stat label="Rows in file" value={plan.totalRows} />
                        <Stat label="Matched" value={plan.matchedRows} />
                        <Stat label="Rows to update" value={changedRows} tone="info" />
                        <Stat label="Cells to change" value={plan.changes.length} tone="info" />
                        <Stat label="Unchanged" value={plan.unchangedRows} />
                        <Stat
                            label="Unmatched"
                            value={plan.unmatched.length}
                            tone={plan.unmatched.length ? "warn" : undefined}
                        />
                        <Stat
                            label="Issues"
                            value={plan.issues.length}
                            tone={plan.issues.length ? "error" : undefined}
                        />
                    </div>

                    <p className="mx-smartsheet-note">
                        {plan.matchMode === "key"
                            ? "Rows are matched on the key column."
                            : "No key column found in the file – rows are matched by their position."}{" "}
                        Columns mapped: {plan.mappedColumns.map(c => c.title).join(", ") || "none"}.
                        {plan.ignoredHeaders.length > 0 && <span> Ignored: {plan.ignoredHeaders.join(", ")}.</span>}
                        {plan.readOnlyColumns.length > 0 && (
                            <span> Read-only, skipped: {plan.readOnlyColumns.map(c => c.title).join(", ")}.</span>
                        )}
                    </p>

                    {props.partial && (
                        <div className="alert alert-warning mx-smartsheet-alert">
                            Only the loaded rows were compared. Rows not loaded yet show as unmatched.{" "}
                            <button
                                type="button"
                                className="btn btn-link"
                                onClick={props.onLoadAll}
                                disabled={props.loadingAll}
                            >
                                {props.loadingAll ? "Loading all rows…" : "Load all rows and compare again"}
                            </button>
                        </div>
                    )}

                    {plan.changes.length > 0 && (
                        <div className="mx-smartsheet-preview">
                            <table className="table table-condensed">
                                <thead>
                                    <tr>
                                        <th>Row</th>
                                        <th>Column</th>
                                        <th>Current</th>
                                        <th>New</th>
                                    </tr>
                                </thead>
                                <tbody>
                                    {plan.changes.slice(0, PREVIEW_LIMIT).map((c, i) => (
                                        <tr key={i}>
                                            <td>{c.rowLabel}</td>
                                            <td>{c.column.title}</td>
                                            <td className="mx-smartsheet-old">{formatValue(c.column, c.before)}</td>
                                            <td className="mx-smartsheet-new">{formatValue(c.column, c.after)}</td>
                                        </tr>
                                    ))}
                                </tbody>
                            </table>
                            {plan.changes.length > PREVIEW_LIMIT && (
                                <p className="mx-smartsheet-note">
                                    …and {plan.changes.length - PREVIEW_LIMIT} more changes.
                                </p>
                            )}
                        </div>
                    )}

                    {plan.issues.length > 0 && (
                        <details className="mx-smartsheet-issues" open={plan.changes.length === 0}>
                            <summary>{plan.issues.length} values were skipped</summary>
                            <ul>
                                {plan.issues.slice(0, PREVIEW_LIMIT).map((issue, i) => (
                                    <li key={i}>
                                        File row {issue.fileRow}, {issue.column}: {issue.message}
                                    </li>
                                ))}
                            </ul>
                        </details>
                    )}

                    {plan.unmatched.length > 0 && props.canSendUnmatched && (
                        <label className="mx-smartsheet-checkbox">
                            <input
                                type="checkbox"
                                checked={sendUnmatched}
                                onChange={e => setSendUnmatched(e.target.checked)}
                            />{" "}
                            Send {plan.unmatched.length} unmatched rows to the app so they can be created
                        </label>
                    )}
                </div>
                <div className="mx-smartsheet-modal-footer">
                    <button type="button" className="btn btn-default" onClick={props.onCancel}>
                        Cancel
                    </button>
                    <button
                        type="button"
                        className="btn btn-primary"
                        disabled={nothingToDo}
                        onClick={() => props.onApply(sendUnmatched)}
                    >
                        {props.batch ? "Apply to sheet" : "Apply changes"}
                    </button>
                </div>
            </div>
        </div>
    );
}

function Stat(props: { label: string; value: number; tone?: "info" | "warn" | "error" }): ReactElement {
    return (
        <div className={`mx-smartsheet-stat${props.tone ? ` mx-smartsheet-stat-${props.tone}` : ""}`}>
            <span className="mx-smartsheet-stat-value">{props.value}</span>
            <span className="mx-smartsheet-stat-label">{props.label}</span>
        </div>
    );
}
