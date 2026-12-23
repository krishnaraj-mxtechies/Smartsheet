# MX SmartSheet

**Smart Excel for Mendix: open, edit and save any Excel file, even with 100,000+ rows.**

MX SmartSheet is a Mendix pluggable web widget with two modes:

-   **Workbook mode (default)**: open **any** `.xlsx` or `.csv` file, with no columns to configure. Users see every
    sheet, edit cells like in Excel, add or delete rows and columns, sort and search, and save the workbook back into a
    Mendix FileDocument. Formatting, other sheets and formulas are kept. Rows can also be sent to a microflow in
    batches, to store the data in entities.
-   **Data source mode**: an Excel-like grid on Mendix objects with configured columns, validation, batch save, and
    Excel/CSV import with reconciliation and export.

It uses only permissively licensed open-source libraries (MIT). There are no commercial dependencies, no paid feature
gates, and no calls to external services.

## Built for large files

A 5 MB workbook with 68,000 rows × 12 columns opens in about 2–3 seconds, and the page stays responsive:

| Technique                  | Why it scales                                                                                                                                                                  |
| -------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| **Web Worker**             | Unzipping, parsing and writing run off the main thread, so the page never freezes. If the app's Content Security Policy blocks workers, the same code runs on the main thread. |
| **Streaming XML reader**   | A single-pass reader built for SpreadsheetML. It skips building a DOM.                                                                                                         |
| **Native compression**     | The browser's built-in `CompressionStream` unzips and zips the package (fflate as fallback).                                                                                   |
| **Columnar typed arrays**  | Cells are stored per column in `Float64Array` / `Int32Array` / `Uint8Array` with shared strings. 68K × 12 cells take a few MB instead of a million JS objects.                 |
| **Edit overlay**           | Edits, inserts, deletes, moves and sorts change a sparse overlay and an index array. The data itself is never copied.                                                          |
| **Canvas grid**            | Glide Data Grid draws only the visible cells.                                                                                                                                  |
| **Patch save**             | On save, only the edited sheets' cell data is rewritten. Styles, other sheets, images, defined names and formulas are copied as they are.                                      |
| **One upload, no objects** | The saved file goes to the FileDocument in one request. No Mendix objects are created per row.                                                                                 |
| **Batched row transfer**   | Rows sent to the app go in batches (default 1,000 rows) through one String attribute. Each batch waits for the action to finish.                                               |

## Requirements

-   Mendix Studio Pro **10.6** or later (also works on Mendix 11).
-   Web / responsive profile.
-   The widget needs a context object. Place it inside a data view.

## Workbook mode

### Setup

1. Create an entity `ExcelDocument` that is a specialization of `System.FileDocument`. Optional: add `RowsPayload`
   (String, unlimited) for batched row transfer.
2. On a page, add a data view on an `ExcelDocument` and put **MX SmartSheet** inside it.
3. Set **Mode** to _Workbook_ and **Excel file** to the data view's file (`$currentObject` contents).
4. Users can now view and edit the file and click **Save**. The edited workbook is uploaded into the same FileDocument,
   and _On saved_ runs.

Users can also click **Open file** to open an `.xlsx`/`.csv` from their computer. **Save** then stores it in the
FileDocument. Without a file in the FileDocument, users can start a **New workbook**.

### Properties

| Property                             | Description                                                                               |
| ------------------------------------ | ----------------------------------------------------------------------------------------- |
| Excel file                           | The FileDocument that holds the workbook. Saving writes into it.                          |
| Open from computer                   | Show the _Open file_ button.                                                              |
| Allow editing                        | Turn off for a read-only viewer.                                                          |
| Allow row/column changes             | Insert/delete rows and columns, move rows/columns by dragging, sort from the column menu. |
| First row is header                  | Show row 1 as column titles (users can switch it in the status bar).                      |
| Maximum file size (MB)               | Larger files are refused (default 50).                                                    |
| On saved                             | Runs after the workbook was saved.                                                        |
| File chunk attribute / On file chunk | Fallback when the Mendix client cannot upload directly (see below).                       |

### What users can do

-   Switch sheets with the tabs at the bottom. Hidden sheets stay hidden.
-   Type to edit, Enter/Tab to move, copy and paste ranges from Excel (Ctrl+C / Ctrl+V), drag the fill handle, Delete to
    clear. Typed values are recognized like in Excel: numbers, `1,234.5`, percentages, `TRUE`/`FALSE`, ISO dates
    (`2024-03-01`, `2024-03-01 14:30`). Codes with leading zeros stay text.
-   Changed cells are highlighted. Undo/redo with Ctrl+Z / Ctrl+Y, save with Ctrl+S.
-   Column menu (▾ in the header): sort A→Z / Z→A, insert column left/right, delete column, rename column.
-   `+ Row`, `− Rows` (select rows by their row number, Shift-click for a range), `+ Column`, or the _New row_ line at
    the end.
-   Search filters rows by any visible text.
-   Download saves the edited workbook to the user's computer.

### What is kept when saving

-   Sheets that were not edited are copied byte for byte.
-   On edited sheets: cell styles and number formats, column widths, row heights, frozen panes, merged cells,
    conditional formatting, data validation, and formulas. Excel recalculates on open.
-   After rows are **sorted, deleted or moved**, or columns are deleted or moved on a sheet, cell references in that
    sheet's formulas would point to the wrong cells. That sheet's formulas are then saved as their last calculated
    value, and its merged cells and conditional formatting are dropped. Other sheets are not affected.
-   `.csv` files are saved as `.csv` (UTF-8 with BOM). `.xls` (Excel 97–2003) is not supported: save it as `.xlsx`
    first.

### Saving on Mendix 10

The widget uploads the file directly to the FileDocument with the Mendix client's document API, in one request. If an
app's client does not offer that API, configure the fallback instead:

1. Add `FileChunk` (String, unlimited) to the context entity and select it as **File chunk attribute**.
2. Set **On file chunk** to a microflow that receives JSON
   `{ "fileName", "chunkIndex", "chunkCount", "last", "base64" }`. It appends `base64` to a temporary string and, when
   `last` is true, decodes the result into the FileDocument (for example with Community Commons `Base64DecodeToFile`)
   and commits it.

### Sending rows to the app (both modes)

To store sheet data in entities, select **Rows attribute** (String, unlimited, on the context object) and **On batch**
(a microflow). _Send rows_ in the toolbar sends the current sheet. With _Send rows on save_ on, every sheet is also sent
after each save. Each batch looks like this:

```json
{
    "sheet": "Orders",
    "sheetIndex": 1,
    "batch": 3,
    "batches": 68,
    "headers": ["OrderId", "Customer", "Qty"],
    "rows": [{ "rowNumber": 2002, "cells": [{ "columnIndex": 1, "column": "OrderId", "value": "ORD-002001" }] }]
}
```

Use a JSON structure plus import mapping in the _On batch_ microflow to create objects. _On complete_ runs after the
last batch. Values are strings: numbers as typed in the file, dates as ISO `yyyy-mm-ddThh:mm:ss`, booleans as
`true`/`false`. Empty cells are left out.

## Data source mode

Set **Mode** to _Data source_. **Upgrading from 1.x:** existing widgets get the new default mode, _Workbook_. Set their
Mode to _Data source_.

### General

| Property          | Description                                                                                                                |
| ----------------- | -------------------------------------------------------------------------------------------------------------------------- |
| Title             | Text shown in the toolbar.                                                                                                 |
| Data source       | The objects shown as rows (database, microflow, nanoflow, association…).                                                   |
| Key attribute     | Unique business key used to reconcile imports. It is exported as the first column. Without it, imports match by row order. |
| Key column header | Header of the key column in files (default `Key`).                                                                         |
| Columns           | Attribute, header, width, editable, plus validation: required, minimum, maximum, pattern, message.                         |

### Editing

| Property                         | Description                                                                          |
| -------------------------------- | ------------------------------------------------------------------------------------ |
| Edit mode                        | **Batch** (Save / Discard, default) or **Immediate**.                                |
| On row change                    | Action run for each changed row. Typically it commits the object.                    |
| On save complete                 | Action run once after a batch save.                                                  |
| Change log attribute             | Unlimited String attribute on the context object that receives the JSON audit trail. |
| Fill handle / Paste / Search box | Turn individual interactions on or off.                                              |

### Import / Export

| Property                  | Description                                                                                                                                                                    |
| ------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| Export to Excel / CSV     | Show the export buttons.                                                                                                                                                       |
| File name                 | Name of exported files.                                                                                                                                                        |
| Import from Excel / CSV   | Show the import button. Files are read in the Web Worker.                                                                                                                      |
| Server import from (rows) | Files with more rows than this (default 2,000) are not compared in the browser. All rows go to the app in batches (see _Sending rows to the app_, with `"purpose": "import"`). |

Unmatched rows of a smaller import can also be sent to the app in batches (`"purpose": "unmatched"`).

### Appearance

Height, row height, frozen columns, row numbers, rows per load, and accent color.

### Typical setup

1. Create a non-persistent entity `SheetContext` with `ChangeLog` and `RowsPayload` (both String, unlimited).
2. On a page, add a data view on `SheetContext` (created by a nanoflow), and put **MX SmartSheet** inside it.
3. Set the data source, for example `Product` from the database, and the key attribute, for example `Product.Code`.
4. Add the columns.
5. Set _On row change_ to a nanoflow that commits `$currentObject`.
6. Optional: set _Rows attribute_ to `RowsPayload` and _On batch_ to a microflow that creates new products from
   unmatched or large imports with a JSON import mapping.

## Development

```bash
npm install
npm run build      # development build → dist/<version>/mxtechies.SmartSheet.mpk
npm run release    # minified marketplace build
npm run lint       # eslint + prettier
npm test           # unit tests for the value, validation and reconciliation engine
npm start          # watch mode; set config.projectPath in package.json to your Mendix app
```

Node 20 or later is required.

### Project layout

```
src/
├── SmartSheet.xml               widget definition (properties)
├── SmartSheet.tsx               mode switch
├── SmartSheet.editorConfig.ts   Studio Pro property visibility and consistency checks
├── SmartSheet.editorPreview.tsx Studio Pro design-mode preview
├── workbook/                    workbook mode: WorkbookSheet (UI, save) and model (overlay, undo, sort)
├── datasource/                  data source mode: DataSourceSheet
├── xlsx/                        streaming .xlsx/.csv reader, patching writer, zip, dates, XML helpers
├── worker/                      sheet engine, Web Worker entry and client (with main-thread fallback)
├── shared/                      FileDocument upload, batched action pump, grid theme
├── components/                  Toolbar, ImportDialog, EnumCell (data source mode)
├── engine/                      columns, valueCodec, validation (zod), changeTracker, import/export
└── ui/SmartSheet.css            scoped styles
```

`rollup.config.mjs` extends the default Mendix build. It bundles `src/worker/sheet.worker.ts` with esbuild into a string
(`virtual:sheet-worker`) so the worker ships inside the widget file. It also ignores one harmless warning from
third-party packages and inlines Glide's dynamic import, so the widget stays a single file.

## Libraries

All runtime dependencies are MIT licensed. See [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md). A full list of
transitive licences is generated into `dependencies.txt` inside every `.mpk`.

## License

[MIT](LICENSE) © MxTechies
