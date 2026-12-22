import { createElement, ReactElement } from "react";
import { SmartSheetPreviewProps } from "../typings/SmartSheetProps";

export function preview(props: SmartSheetPreviewProps): ReactElement {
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
