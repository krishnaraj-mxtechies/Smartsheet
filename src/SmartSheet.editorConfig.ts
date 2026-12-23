import { SmartSheetPreviewProps } from "../typings/SmartSheetProps";

type Property = {
    key: string;
    caption: string;
    description?: string;
    objectHeaders?: string[];
    objects?: ObjectProperties[];
    properties?: Properties[];
};
type ObjectProperties = { properties: PropertyGroup[]; captions?: string[] };
type PropertyGroup = { caption: string; propertyGroups?: PropertyGroup[]; properties?: Property[] };
type Properties = PropertyGroup[];

type Problem = {
    property?: string;
    severity?: "error" | "warning" | "deprecation";
    message: string;
    studioMessage?: string;
    url?: string;
    studioUrl?: string;
};

function hideProperties(groups: PropertyGroup[], keys: string[]): void {
    groups.forEach(group => {
        if (group.properties) {
            group.properties = group.properties.filter(p => !keys.includes(p.key));
        }
        if (group.propertyGroups) {
            hideProperties(group.propertyGroups, keys);
        }
    });
}

export function getProperties(values: SmartSheetPreviewProps, defaultProperties: Properties): Properties {
    const hidden: string[] = [];
    const workbookKeys = [
        "workbookFile",
        "allowOpenLocal",
        "allowEditing",
        "allowStructureChanges",
        "firstRowIsHeader",
        "maxFileSizeMb",
        "onWorkbookSaved",
        "fileChunkAttribute",
        "onFileChunk",
        "sendRowsOnSave"
    ];
    const datasourceKeys = [
        "datasource",
        "keyAttribute",
        "keyCaption",
        "columns",
        "editMode",
        "onRowChange",
        "onSaveComplete",
        "changeLogAttribute",
        "allowFillHandle",
        "allowPaste",
        "enableSearch",
        "enableExportExcel",
        "enableExportCsv",
        "exportFileName",
        "enableImport",
        "pageSize",
        "serverImportThreshold"
    ];
    if (values.mode === "workbook") {
        hidden.push(...datasourceKeys);
    } else {
        hidden.push(...workbookKeys);
    }
    if (!values.rowsPayloadAttribute) {
        hidden.push("onRowsBatch", "onRowsComplete", "batchSize", "sendRowsOnSave", "serverImportThreshold");
    }
    if (values.editMode !== "batch") {
        hidden.push("onSaveComplete", "changeLogAttribute");
    }
    if (!values.enableExportCsv && !values.enableExportExcel) {
        hidden.push("exportFileName");
    }
    if (!values.keyAttribute) {
        hidden.push("keyCaption");
    }
    hideProperties(defaultProperties, hidden);
    return defaultProperties;
}

function isNumber(text: string | null | undefined): boolean {
    return !text || text.trim() === "" || Number.isFinite(Number(text.trim()));
}

export function check(values: SmartSheetPreviewProps): Problem[] {
    const errors: Problem[] = [];
    if ((values.height ?? 520) < 120) {
        errors.push({ property: "height", message: "Height must be at least 120 pixels." });
    }
    if (values.rowsPayloadAttribute && !values.onRowsBatch) {
        errors.push({ property: "onRowsBatch", message: "Select the action that receives each batch of rows." });
    }
    if ((values.batchSize ?? 1000) < 10) {
        errors.push({ property: "batchSize", message: "Rows per batch must be at least 10." });
    }
    if (values.mode === "workbook") {
        if (!values.workbookFile && !values.allowOpenLocal) {
            errors.push({
                property: "workbookFile",
                message: "Select the Excel file (a FileDocument attribute) or allow opening files from the computer."
            });
        }
        if (values.fileChunkAttribute && !values.onFileChunk) {
            errors.push({ property: "onFileChunk", message: "Select the action that receives each file chunk." });
        }
        if ((values.maxFileSizeMb ?? 50) < 1) {
            errors.push({ property: "maxFileSizeMb", message: "Maximum file size must be at least 1 MB." });
        }
        return errors;
    }
    if (!values.datasource) {
        errors.push({ property: "datasource", message: "Select a data source." });
    }
    if (values.columns.length === 0) {
        errors.push({ property: "columns", message: "Add at least one column." });
    }
    const headers = new Set<string>();
    values.columns.forEach((column, index) => {
        const label = column.header || `column ${index + 1}`;
        if (!isNumber(column.minValue)) {
            errors.push({
                property: `columns/${index + 1}/minValue`,
                message: `Minimum of ${label} must be a number.`
            });
        }
        if (!isNumber(column.maxValue)) {
            errors.push({
                property: `columns/${index + 1}/maxValue`,
                message: `Maximum of ${label} must be a number.`
            });
        }
        if (column.pattern) {
            try {
                new RegExp(column.pattern);
            } catch {
                errors.push({
                    property: `columns/${index + 1}/pattern`,
                    message: `Pattern of ${label} is not a valid regular expression.`
                });
            }
        }
        const header = (column.header || "").trim().toLowerCase();
        if (header) {
            if (headers.has(header) && values.enableImport) {
                errors.push({
                    property: `columns/${index + 1}/header`,
                    severity: "warning",
                    message: `Header "${column.header}" is used twice; import maps columns by header.`
                });
            }
            headers.add(header);
        }
    });
    if ((values.freezeColumns ?? 0) < 0) {
        errors.push({ property: "freezeColumns", message: "Frozen columns cannot be negative." });
    }
    if ((values.pageSize ?? 100) < 10) {
        errors.push({ property: "pageSize", message: "Rows per load must be at least 10." });
    }

    if (values.enableImport && !values.keyAttribute) {
        errors.push({
            property: "keyAttribute",
            severity: "warning",
            message:
                "Without a key attribute, imported rows are matched by position. Select a key attribute for safe reconciliation."
        });
    }
    return errors;
}

export function getCustomCaption(values: SmartSheetPreviewProps): string {
    return values.sheetTitle ? `MX SmartSheet: ${values.sheetTitle}` : "MX SmartSheet";
}
