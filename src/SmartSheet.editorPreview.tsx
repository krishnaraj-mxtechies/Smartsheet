import { createElement, ReactElement } from "react";
import { SmartSheetPreviewProps } from "../typings/SmartSheetProps";

function workbookPreview(props: SmartSheetPreviewProps): ReactElement {
    const letters = ["A", "B", "C", "D", "E", "F"];
    return (
        <div className="mx-smartsheet">
            <div className="mx-smartsheet-toolbar">
                <div className="mx-smartsheet-toolbar-left">
                    <h4 className="mx-smartsheet-title">{props.sheetTitle || "MX SmartSheet"}</h4>
                    <span className="mx-smartsheet-filename">
                        {props.workbookFile ? `[${props.workbookFile}]` : "Workbook"}
                    </span>
                </div>
                <div className="mx-smartsheet-toolbar-right">
                    {props.allowOpenLocal && <span className="btn btn-default mx-smartsheet-btn">Open file</span>}
                    <span className="btn btn-default mx-smartsheet-btn">Download</span>
                    {props.allowEditing && <span className="btn btn-primary mx-smartsheet-btn">Save</span>}
                </div>
            </div>
            <table className="mx-smartsheet-preview-table">
                <thead>
                    <tr>
                        {props.showRowNumbers && <th>#</th>}
                        {letters.map(l => (
                            <th key={l}>{l}</th>
                        ))}
                    </tr>
                </thead>
                <tbody>
                    {[1, 2, 3, 4].map(row => (
                        <tr key={row}>
                            {props.showRowNumbers && <td>{row}</td>}
                            {letters.map(l => (
                                <td key={l} />
                            ))}
                        </tr>
                    ))}
                </tbody>
            </table>
        </div>
    );
}

export function preview(props: SmartSheetPreviewProps): ReactElement {
    if (props.mode === "workbook") {
        return workbookPreview(props);
    }
    const columns = props.columns.length > 0 ? props.columns : [];
    const headers = columns.map((c, i) => c.header || c.attribute || `Column ${i + 1}`);
    return (
        <div className="mx-smartsheet">
            <div className="mx-smartsheet-toolbar">
                <div className="mx-smartsheet-toolbar-left">
                    <h4 className="mx-smartsheet-title">{props.sheetTitle || "MX SmartSheet"}</h4>
                </div>
                <div className="mx-smartsheet-toolbar-right">
                    {props.enableImport && <span className="btn btn-default mx-smartsheet-btn">Import</span>}
                    {props.enableExportExcel && <span className="btn btn-default mx-smartsheet-btn">Excel</span>}
                    {props.enableExportCsv && <span className="btn btn-default mx-smartsheet-btn">CSV</span>}
                    {props.editMode === "batch" && <span className="btn btn-primary mx-smartsheet-btn">Save</span>}
                </div>
            </div>
            <table className="mx-smartsheet-preview-table">
                <thead>
                    <tr>
                        {props.showRowNumbers && <th>#</th>}
                        {headers.length > 0 ? headers.map((h, i) => <th key={i}>{h}</th>) : <th>Add columns</th>}
                    </tr>
                </thead>
                <tbody>
                    {[1, 2, 3].map(row => (
                        <tr key={row}>
                            {props.showRowNumbers && <td>{row}</td>}
                            {(headers.length > 0 ? headers : [""]).map((_, i) => (
                                <td key={i}>…</td>
                            ))}
                        </tr>
                    ))}
                </tbody>
            </table>
        </div>
    );
}

export function getPreviewCss(): string {
    return require("./ui/SmartSheet.css");
}
