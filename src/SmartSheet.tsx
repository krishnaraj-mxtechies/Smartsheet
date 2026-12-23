import { createElement, ReactElement } from "react";
import { SmartSheetContainerProps } from "../typings/SmartSheetProps";
import { DataSourceSheet } from "./datasource/DataSourceSheet";
import { WorkbookSheet } from "./workbook/WorkbookSheet";

import "@glideapps/glide-data-grid/dist/index.css";
import "./ui/SmartSheet.css";

export function SmartSheet(props: SmartSheetContainerProps): ReactElement {
    if (props.mode === "datasource") {
        if (!props.datasource) {
            return <div className="alert alert-danger">MX SmartSheet: select a data source.</div>;
        }
        return <DataSourceSheet {...props} />;
    }
    return <WorkbookSheet {...props} />;
}
