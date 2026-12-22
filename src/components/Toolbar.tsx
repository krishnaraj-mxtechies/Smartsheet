import { createElement, ReactElement, ReactNode } from "react";

export interface ToolbarProps {
    title?: string;
    batch: boolean;
    busy?: string;
    search?: { value: string; onChange: (value: string) => void; placeholder: string };
    changedCells: number;
    changedRows: number;
    errors: number;
    canUndo: boolean;
    canRedo: boolean;
    onUndo: () => void;
    onRedo: () => void;
    onSave: () => void;
    onDiscard: () => void;
    onImport?: () => void;
    onExportExcel?: () => void;
    onExportCsv?: () => void;
    disabled: boolean;
}

function Button(props: {
    label: string;
    title?: string;
    onClick?: () => void;
    disabled?: boolean;
    variant?: "primary" | "danger" | "default";
    children?: ReactNode;
}): ReactElement {
    return (
        <button
            type="button"
            className={`btn mx-smartsheet-btn ${
                props.variant === "primary" ? "btn-primary" : props.variant === "danger" ? "btn-danger" : "btn-default"
            }`}
            title={props.title ?? props.label}
            aria-label={props.title ?? props.label}
            disabled={props.disabled}
            onClick={props.onClick}
        >
            {props.children}
            <span>{props.label}</span>
        </button>
    );
}

export function Toolbar(props: ToolbarProps): ReactElement {
    const hasChanges = props.changedCells > 0;
    return (
        <div className="mx-smartsheet-toolbar" role="toolbar">
            <div className="mx-smartsheet-toolbar-left">
                {props.title && <h4 className="mx-smartsheet-title">{props.title}</h4>}
                {props.search && (
                    <input
                        type="search"
                        className="form-control mx-smartsheet-search"
                        value={props.search.value}
                        placeholder={props.search.placeholder}
                        aria-label="Search"
                        onChange={e => props.search!.onChange(e.target.value)}
                    />
                )}
                {props.busy && <span className="mx-smartsheet-busy">{props.busy}</span>}
            </div>
            <div className="mx-smartsheet-toolbar-right">
                {props.onImport && (
                    <Button
                        label="Import"
                        title="Import from Excel or CSV"
                        onClick={props.onImport}
                        disabled={props.disabled}
                    />
                )}
                {props.onExportExcel && (
                    <Button
                        label="Excel"
                        title="Export to Excel (.xlsx)"
                        onClick={props.onExportExcel}
                        disabled={props.disabled}
                    />
                )}
                {props.onExportCsv && (
                    <Button label="CSV" title="Export to CSV" onClick={props.onExportCsv} disabled={props.disabled} />
                )}
                {props.batch && (
                    <div className="mx-smartsheet-edit-actions">
                        <Button label="Undo" title="Undo (Ctrl+Z)" onClick={props.onUndo} disabled={!props.canUndo} />
                        <Button label="Redo" title="Redo (Ctrl+Y)" onClick={props.onRedo} disabled={!props.canRedo} />
                        <Button
                            label="Discard"
                            title="Discard all unsaved changes"
                            onClick={props.onDiscard}
                            disabled={!hasChanges || props.disabled}
                        />
                        <Button
                            label={hasChanges ? `Save (${props.changedRows})` : "Save"}
                            title={
                                props.errors > 0 ? "Fix the highlighted errors before saving" : "Save changes (Ctrl+S)"
                            }
                            variant="primary"
                            onClick={props.onSave}
                            disabled={!hasChanges || props.errors > 0 || props.disabled}
                        />
                    </div>
                )}
            </div>
        </div>
    );
}
