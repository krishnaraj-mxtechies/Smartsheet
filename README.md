# MX SmartSheet

**Intelligent, Excel-like bulk data management for Mendix.**

MX SmartSheet is a Mendix pluggable web widget that gives your users the feel of a spreadsheet inside a Mendix app. They
can edit many objects at once, paste ranges from Excel, drag-fill values, catch errors before saving, and round-trip
data with Excel or CSV files. Imported rows are reconciled against existing objects, and every change is previewed
before it is applied.

It uses only permissively licensed open-source libraries (MIT). There are no commercial dependencies, no paid feature
gates, and no calls to external services.

## Features

| Area                      | What users get                                                                                                                                                                                                                                                                |
| ------------------------- | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| **Grid**                  | Fast canvas-rendered grid (Glide Data Grid) with virtual scrolling. Rows load automatically while scrolling. Resizable and frozen columns, row numbers, keyboard navigation.                                                                                                  |
| **Excel-like editing**    | Type to edit, Enter/Tab navigation, copy (Ctrl+C) and paste (Ctrl+V) of ranges from Excel or Google Sheets, a fill handle, Delete to clear, and drop-down editors for enumerations.                                                                                           |
| **Batch mode**            | Changes are tracked and highlighted (yellow), with undo/redo (Ctrl+Z / Ctrl+Y), Discard, and Save (Ctrl+S). Save writes all changes, runs _On row change_ for each changed row, then runs _On save complete_.                                                                 |
| **Immediate mode**        | Each edit is written to the object at once and _On row change_ runs.                                                                                                                                                                                                          |
| **Validation**            | Zod-based rules per column: required, min/max (value or length), regular expression, and a custom message. Mendix attribute validation is respected too. Invalid cells are shown in red, and Save stays disabled until they are fixed.                                        |
| **Import (.xlsx / .csv)** | Columns are matched by header and rows by the **key attribute**. A preview shows rows to update, cells to change (old → new), unchanged rows, unmatched rows, duplicate keys, and every value that failed parsing or validation. Nothing changes until the user clicks Apply. |
| **Unmatched rows**        | Rows with no matching object can be sent to the app as JSON (in a context attribute), so a microflow can create them, for example with an import mapping.                                                                                                                     |
| **Export**                | Excel (.xlsx) with typed numbers and dates, a styled frozen header, auto-filter, and drop-down validation for enumeration and boolean columns, so exported files can be edited and imported again safely. CSV with UTF-8 BOM. Export loads all rows first.                    |
| **Search & sort**         | A search box filters the data source on the server across all searchable String columns. Click a column header to sort (ascending → descending → off).                                                                                                                        |
| **Audit**                 | An optional change log attribute receives a JSON list of every saved change: key, column, old value, new value.                                                                                                                                                               |

## Requirements

-   Mendix Studio Pro **10.6** or later (also works on Mendix 11).
-   Web / responsive profile.
-   The widget needs a context object. Place it inside a data view, for example on a non-persistent helper object, which
    is also where the optional change log and unmatched rows attributes live.

## Configuration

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

| Property                 | Description                                                                                                               |
| ------------------------ | ------------------------------------------------------------------------------------------------------------------------- |
| Export to Excel / CSV    | Show the export buttons.                                                                                                  |
| File name                | Name of exported files.                                                                                                   |
| Import from Excel / CSV  | Show the import button.                                                                                                   |
| Unmatched rows attribute | Unlimited String attribute on the context object that receives unmatched rows as a JSON array of `{ "<header>": value }`. |
| On unmatched rows        | Action run after the unmatched rows have been written.                                                                    |

### Appearance

Height, row height, frozen columns, row numbers, rows per load, and accent color.

## Typical setup

1. Create a non-persistent entity `SheetContext` with `ChangeLog` and `UnmatchedRows` (both String, unlimited).
2. On a page, add a data view on `SheetContext` (created by a nanoflow), and put **MX SmartSheet** inside it.
3. Set the data source, for example `Product` from the database, and the key attribute, for example `Product.Code`.
4. Add the columns.
5. Set _On row change_ to a nanoflow that commits `$currentObject`.
6. Optional: set _On unmatched rows_ to a microflow that imports `SheetContext/UnmatchedRows` with a JSON import mapping
   to create new products.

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
├── SmartSheet.tsx               container: data source, editing, save, import/export orchestration
├── SmartSheet.editorConfig.ts   Studio Pro property visibility and consistency checks
├── SmartSheet.editorPreview.tsx Studio Pro design-mode preview
├── components/                  Toolbar, ImportDialog, EnumCell (custom Glide cell + drop-down editor)
├── engine/                      columns, valueCodec, validation (zod), changeTracker (undo/redo),
│                                importExport (ExcelJS, PapaParse, reconciliation)
└── ui/SmartSheet.css            scoped styles
```

`rollup.config.mjs` extends the default Mendix build. It ignores one harmless warning coming from third-party packages,
and inlines Glide's dynamic import so the widget stays a single file.

## Libraries

All runtime dependencies are MIT licensed. See [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md). A full list of
transitive licences is generated into `dependencies.txt` inside every `.mpk`.

## License

[MIT](LICENSE) © MxTechies
