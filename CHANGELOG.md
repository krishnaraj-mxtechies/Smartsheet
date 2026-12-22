# Changelog

All notable changes to this widget are documented in this file. The format is based on
[Keep a Changelog](https://keepachangelog.com/en/1.0.0/).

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
