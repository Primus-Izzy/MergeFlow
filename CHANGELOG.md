# Changelog

## 1.1.0 - 2026-12-08

This version is built on the owner's August 2026 version of MergeFlow (manifest, join types and conflict rules, real previews, confirmation and undo) and adds the fixes and features of the independent review of the January 1.0.0 code.

### Fixed

- **Append put values under the wrong columns** when the sheets had their columns in a different order (rows were copied by position); without column names the first row of every sheet was dropped; adding to a result sheet that already had data repeated the header row. Columns are now matched by name (or rows are copied as they are when row 1 has no column names).
- **Consolidate**: text such as "12abc" was counted as 12 and group values containing "|" could merge different groups; a column chosen for both grouping and summing lost its group values. Only numbers and plain number text are counted, the rest is reported in the preview, and a column cannot be both.
- Text that looks like a number, date or formula ("00123", "2024-01-05", "=A1") was converted by Sheets when written to the result: leading zeros were lost and a formula in a source or an imported sheet could run in the result sheet. Text now stays text.
- Results with more rows or columns than the result sheet had failed with "The coordinates of the range are outside the dimensions of the sheet"; the sheet now grows as needed.
- The result sheet could be one of the source sheets (with "Clear target sheet" on, the source was erased before it was read). This is refused.
- With "Clear target sheet" off, Join, Consolidate and Import wrote over the top of the previous result and left its extra rows below. Join and Consolidate now always replace their result sheet; Append and Import replace it or add below its last row.
- An import that failed (empty sheet, missing sheet) still created an empty result sheet. Everything is checked and built before any sheet is created.
- **Import**: "Test Connection" ran a full import into a new sheet named "test_import_temp"; the import needed the raw spreadsheet ID and a typed sheet name, and reported one row too few. You can now paste the link (or the ID) and pick the sheet from a list; the other spreadsheet is only read.
- **Undo** (new in the owner's version) put back an old sheet as plain values (formulas flattened, "00123" turned into 123), left the rows an "add below" append had written, and could not find result sheets named like numbers, dates or formulas ("007", "=A1"). Undo now restores the whole sheet exactly and removes added rows.
- **The settings had no effect** and were saved without checking (an empty number was saved as nothing). They now set the preview size, the number of history entries and the defaults of Append and Import, and are validated.
- **History** stored the full configuration of every merge in one document property, which runs out of space (9 KB) after a few dozen merges; from then on nothing was recorded. Times were shown in the browser's time zone, previews showed dates in UTC (the day before east of Greenwich) and the undo list showed UTC times. Each entry now has its own small property, and all times use the spreadsheet's time zone.
- **Settings**, **Append Data**, **Join Data** and **Consolidate Data** all opened the sidebar on the Append tab, and Help was a plain alert. Each item opens its own tab; Settings and Help are dialogs.
- Error messages disappeared after 5 seconds and the merge result after 10; the progress bar of Append advanced on a timer unrelated to the work; Consolidate and Import could be started twice while running. Errors stay until dismissed, the simulated progress bar is gone, buttons are disabled while their call runs and a document lock stops two merges from writing at once.
- Columns with a blank or repeated name overwrote each other in the output; they now get unique names ("Column C", "Name (2)").
- The sidebar requested fonts and icons from Google Fonts, which was not declared; it now uses system fonts and requests nothing.
- The manifest time zone is `Etc/UTC` (it was `Africa/Lagos`); every date shown is formatted in the spreadsheet's time zone.

### Added

- (from the owner's version, kept) Join types left, right, inner and full; conflict rules (keep left, keep right, whichever is filled in, join with a separator, two columns); real previews of Append, Join and Consolidate; confirmation before replacing a sheet that has data; undo points in a hidden `__MergeFlow_Undo` sheet and an undo list; `0` and `FALSE` kept in results; columns past Z named correctly.
- Preview for Import, and warnings in every preview (result sheet will be replaced, columns only some sheets have, repeated keys, values that are not numbers).
- Join: choose the columns to bring from the right sheet, "first match only (like VLOOKUP)" or a row for every match, exact key matching, unmatched right rows keep their key in the left key column, and a refusal (instead of a truncated result) above 50,000 result rows.
- Consolidate: count, minimum and maximum next to sum and average, a "Rows" column, several or no group columns, sorted groups.
- Append: skip empty rows, a "Source Sheet" column on every row, add rows below an existing result sheet with its header extended.
- Import: **Load sheets**, link or ID, add below or replace, menu item **Import from Another Spreadsheet**.
- Menu item **Undo Last Merge**, an **Undo this merge** button after every merge, a History tab with the undo list, **Clear undo points** and **Clear history**.
- **Settings** dialog (preview rows, history size, defaults, enable Import) and **Help** dialog with step-by-step instructions.
- Every merge records who ran it, the result sheet and a summary or the error.

### Changed

- Sheet and column pickers are buttons (keyboard and screen reader friendly); the sidebar is 300 px wide (no width is set) and every value is shown as text.
- Results are written as values; the header row is bold and frozen, and the result sheet opens when the merge is done.
- Settings and history are stored under new keys; settings and history saved by 1.0 are converted automatically.
- The undo sheet is excluded from the lists of sheets.

### Removed

- The progress bar of Append (it advanced on a timer), "Test Connection", the sidebar's Settings tab (now a dialog) and the unused server functions `previewSheetData`, `getSheetDataAsObjects` and `getCurrentSheetInfo`.

## 1.0.0

- Original release.
