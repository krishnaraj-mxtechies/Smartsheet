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

The workbook has an Excel-style ribbon (Home, Insert, Formulas, Data, Review, View), a formula bar with a name box,
sheet tabs, and a status bar with Sum / Average / Count of the selection and a zoom slider.

| Area             | Features                                                                                                                                                              |
| ---------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Rows and columns | Insert above/below/left/right, delete, move (ribbon or drag a column header), hide and unhide                                                                         |
| Sizes            | Drag column borders, set row height / column width exactly, AutoFit                                                                                                   |
| Editing          | Type in a cell or in the formula bar, F2 / double click, Delete to clear, fill handle (series, dates)                                                                 |
| Copy and paste   | Within and between sheets with formulas and formats; text and tables from Excel and other apps                                                                        |
| Font             | Font (Calibri, Arial, Times New Roman, …), size, bold, italic, underline, strikethrough, font colour                                                                  |
| Cell             | Fill colour, borders (all, outside, thick, double bottom, …), number formats, increase/decrease decimals                                                              |
| Alignment        | Left/center/right, top/middle/bottom, indent, wrap text, merge & center, merge across, unmerge                                                                        |
| Cell styles      | Good/Bad/Neutral, Input/Output/Calculation, Title, Headings, Total, Accents, Currency, Percent, …                                                                     |
| Formulas         | `=` formulas with about 120 functions (SUM, AVERAGE, COUNT, IF, SUMIFS, VLOOKUP, XLOOKUP, TEXT, …), AutoSum, Insert Function; references shift when rows/columns move |
| Data             | Column filters (values and conditions), sort A–Z / Z–A / smallest–largest / oldest–newest, multi-level sort, remove duplicates, Flash Fill (Ctrl+E)                   |
| Analysis         | PivotTable on a new sheet (rows, optional columns, Sum/Count/Average/Min/Max)                                                                                         |
| Review           | Find and replace (match case, whole cell, formulas, all sheets), spell check (English, F7)                                                                            |
| View             | Zoom 10–400 % (also Ctrl + mouse wheel), freeze panes / top row / first column, gridlines, show formulas                                                              |
| Sheets           | Add, rename (double click a tab), delete, hide, unhide                                                                                                                |

Shortcuts: Ctrl+Z / Ctrl+Y undo and redo, Ctrl+S save, Ctrl+B / I / U, Ctrl+F find, Ctrl+H replace, Ctrl+E Flash Fill,
Ctrl+Shift+L filter, Alt+= AutoSum, F7 spelling. Changed cells get a small corner mark until the workbook is saved.

Limits: images and charts in a file are kept when saving but not shown; cells cannot hold pasted images. Formulas with
functions the widget does not know show Excel's last calculated value and are recalculated by Excel. Merges are drawn
across visible rows; rows of a merged range should not be filtered out.

### What is kept when saving

-   Sheets that were not changed are copied byte for byte.
-   On changed sheets: values, formulas (written with their calculated result), fonts, fills, borders, alignment, number
    formats, column widths, row heights, hidden rows and columns, merged cells and frozen panes.
-   When rows or columns are sorted, moved, inserted or deleted, formula references are rewritten like Excel does,
    including references from other sheets. Conditional formatting and data validation on such a sheet are dropped,
    because their ranges would no longer match.
-   New, renamed, hidden and deleted sheets are written to the workbook. Excel recalculates all formulas on open.
-   `.csv` files are saved as `.csv` (UTF-8 with BOM), without formatting. `.xls` (Excel 97–2003) is not supported: save
    it as `.xlsx` first.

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
├── workbook/                    workbook mode: WorkbookSheet (grid, commands, save), model (overlay, formats,
│                                formulas, undo), tools (filter, find, pivot, Flash Fill, duplicates), paint
│                                (cell drawing), presets, ui/ (ribbon, dialogs, controls)
├── formula/                     formula parser, reference shifting and evaluator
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
third-party packages and inlines Glide's dynamic import, so the widget stays a single file. The English dictionary for
spell check is copied from `dictionary-en` into the widget's `assets/` folder and loaded by the worker on first use.

## Libraries

All runtime dependencies are MIT licensed; the bundled English dictionary is MIT and BSD licensed. See
[THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md). A full list of transitive licences is generated into
`dependencies.txt` inside every `.mpk`.

## License

[MIT](LICENSE) © MxTechies
