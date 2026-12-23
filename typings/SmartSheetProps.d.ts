/**
 * This file was generated from SmartSheet.xml
 * WARNING: All changes made to this file will be overwritten
 * @author Mendix Widgets Framework Team
 */
import { CSSProperties } from "react";
import { ActionValue, DynamicValue, EditableValue, FileValue, ListValue, ListActionValue, ListAttributeValue } from "mendix";
import { Big } from "big.js";

export type ModeEnum = "workbook" | "datasource";

export interface ColumnsType {
    attribute?: ListAttributeValue<string | Big | boolean | Date>;
    header?: DynamicValue<string>;
    width: number;
    editable: boolean;
    required: boolean;
    minValue: string;
    maxValue: string;
    pattern: string;
    validationMessage?: DynamicValue<string>;
}

export type EditModeEnum = "batch" | "immediate";

export interface ColumnsPreviewType {
    attribute: string;
    header: string;
    width: number | null;
    editable: boolean;
    required: boolean;
    minValue: string;
    maxValue: string;
    pattern: string;
    validationMessage: string;
}

export interface SmartSheetContainerProps {
    name: string;
    class: string;
    style?: CSSProperties;
    tabIndex?: number;
    mode: ModeEnum;
    sheetTitle?: DynamicValue<string>;
    workbookFile?: DynamicValue<FileValue>;
    allowOpenLocal: boolean;
    allowEditing: boolean;
    allowStructureChanges: boolean;
    firstRowIsHeader: boolean;
    maxFileSizeMb: number;
    onWorkbookSaved?: ActionValue;
    fileChunkAttribute?: EditableValue<string>;
    onFileChunk?: ActionValue;
    datasource?: ListValue;
    keyAttribute?: ListAttributeValue<string | Big>;
    keyCaption: string;
    columns: ColumnsType[];
    editMode: EditModeEnum;
    onRowChange?: ListActionValue;
    onSaveComplete?: ActionValue;
    changeLogAttribute?: EditableValue<string>;
    allowFillHandle: boolean;
    allowPaste: boolean;
    enableSearch: boolean;
    enableExportExcel: boolean;
    enableExportCsv: boolean;
    exportFileName: string;
    enableImport: boolean;
    rowsPayloadAttribute?: EditableValue<string>;
    onRowsBatch?: ActionValue;
    onRowsComplete?: ActionValue;
    batchSize: number;
    sendRowsOnSave: boolean;
    serverImportThreshold: number;
    height: number;
    rowHeight: number;
    freezeColumns: number;
    showRowNumbers: boolean;
    pageSize: number;
    accentColor: string;
}

export interface SmartSheetPreviewProps {
    /**
     * @deprecated Deprecated since version 9.18.0. Please use class property instead.
     */
    className: string;
    class: string;
    style: string;
    styleObject?: CSSProperties;
    readOnly: boolean;
    renderMode: "design" | "xray" | "structure";
    translate: (text: string) => string;
    mode: ModeEnum;
    sheetTitle: string;
    workbookFile: string;
    allowOpenLocal: boolean;
    allowEditing: boolean;
    allowStructureChanges: boolean;
    firstRowIsHeader: boolean;
    maxFileSizeMb: number | null;
    onWorkbookSaved: {} | null;
    fileChunkAttribute: string;
    onFileChunk: {} | null;
    datasource: {} | { caption: string } | { type: string } | null;
    keyAttribute: string;
    keyCaption: string;
    columns: ColumnsPreviewType[];
    editMode: EditModeEnum;
    onRowChange: {} | null;
    onSaveComplete: {} | null;
    changeLogAttribute: string;
    allowFillHandle: boolean;
    allowPaste: boolean;
    enableSearch: boolean;
    enableExportExcel: boolean;
    enableExportCsv: boolean;
    exportFileName: string;
    enableImport: boolean;
    rowsPayloadAttribute: string;
    onRowsBatch: {} | null;
    onRowsComplete: {} | null;
    batchSize: number | null;
    sendRowsOnSave: boolean;
    serverImportThreshold: number | null;
    height: number | null;
    rowHeight: number | null;
    freezeColumns: number | null;
    showRowNumbers: boolean;
    pageSize: number | null;
    accentColor: string;
}
