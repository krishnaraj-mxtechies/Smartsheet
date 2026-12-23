# Changelog

All notable changes to this widget are documented in this file. The format is based on
[Keep a Changelog](https://keepachangelog.com/en/1.0.0/).

## [2.1.0] - 2026-12-23

### Added

-   Excel-style ribbon (Home, Insert, Formulas, Data, Review, View), formula bar with name box, status bar with Sum /
    Average / Count and zoom.
-   Cell formatting: fonts, sizes, bold/italic/underline/strikethrough, font and fill colours, borders, horizontal and
    vertical alignment, indent, wrap text, number formats, predefined cell styles. Read from and written to `.xlsx`.
-   Merge & center, merge across, unmerge; freeze panes, top row and first column; hide and unhide rows and columns; row
    heights and column widths (drag, exact value, AutoFit); zoom 10–400 %.
-   Formulas: own evaluator with about 120 Excel functions, AutoSum, Insert Function, references that shift when rows
    and columns are inserted, deleted, moved or sorted; formulas are saved with their calculated results.
-   Column filters by value and condition, multi-level sort with type-aware labels, remove duplicates, Flash Fill,
    PivotTable on a new sheet, find and replace across sheets, English spell check.
-   Copy and paste within and between sheets keeps formulas and formats; fill handle continues number, date and text
    series.
-   Sheets: add, rename, delete, hide and unhide.

### Changed

-   Sorting, moving and deleting rows no longer turns formulas into values or drops merged cells.

## [2.0.0] - 2026-12-23

### Added

-   **Workbook mode** (new default): open, view, edit and save any `.xlsx` or `.csv` file without configuring columns.
    Sheet tabs, header-row toggle, typed-value parsing, insert/delete/move rows and columns, sort, search, undo/redo,
    download.
-   Save into a Mendix FileDocument in one upload, with a base64-chunk fallback for clients without the upload API.
    Untouched sheets, styles, number formats, merges and formulas are kept.
-   Scalable engine: a Web Worker with a streaming SpreadsheetML reader, native zip compression, columnar typed-array
    storage and an edit overlay. A 68,000-row workbook opens in a few seconds without freezing the page.
-   Batched row transfer to microflows (both modes), including server-side import of large files in data source mode.

### Changed

-   Data source mode reads and writes Excel in the Web Worker. ExcelJS is no longer bundled; the widget file is smaller.
-   Unmatched imported rows are sent through the batched row transfer.

### Removed

-   _Unmatched rows attribute_ and _On unmatched rows_. Use _Rows attribute_ and _On batch_ instead.

### Upgrade notes

-   Existing widgets switch to the new default mode, _Workbook_. Set _Mode_ to _Data source_ to keep the old behaviour.

## [1.0.0] - 2026-12-22

### Added

-   Excel-like grid on a Mendix list data source, built on Glide Data Grid.
-   Inline editing for String, numeric, Boolean, DateTime and Enumeration attributes, with locale-aware parsing.
-   Copy/paste of ranges, fill handle, delete to clear, and a drop-down editor for enumerations.
-   Batch mode with change highlighting, undo/redo, discard and save; immediate mode.
-   Zod-based column validation (required, min/max, pattern, custom message).
-   Excel (.xlsx) and CSV import with header mapping, key-based reconciliation and a change preview.
-   Unmatched imported rows handed to the app as JSON for creation.
-   Excel export with typed values and drop-down validation; CSV export.
-   Server-side search and column sorting; incremental loading while scrolling.
-   JSON change log for auditing saved changes.
