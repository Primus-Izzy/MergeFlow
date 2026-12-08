# MergeFlow test report

Version 1.1.0, tested 2026-12-08. This version is built on the owner's latest MergeFlow (the August 2026 remediation: manifest, join types, conflict rules, real previews, confirmation and undo) with the fixes and features of the independent January review added to it.

## How it was tested

| Layer | Command | What it covers | Result |
|---|---|---|---|
| Static checks | `npm run check` (also part of `npm test`) | Syntax, sidebar/dialog to server wiring, menu handlers, Apps Script API usage typechecked against `@types/google-apps-script`, manifest scopes, inline handlers, unescaped `innerHTML` | 0 errors, 0 warnings |
| Runtime smoke tests | `npm test` | The add-on loads, `onOpen` builds the menu in `AuthMode.NONE` and `FULL` with `createAddonMenu()`, `onInstall` works, every menu item runs on a sample spreadsheet, alone and one after another | pass |
| Unit tests | `npm test` (`test/mergeflow.test.mjs`) | 19 tests, listed below | 19/19 pass |
| Browser tests | `npm run test:ui` | `ui.test.mjs` renders the sidebar (every tab), Settings and Help in headless Chromium with `google.script.run` wired to the real server code and clicks every visible button; `mergeflow-flows.test.mjs` runs 6 realistic flows at the real 300 px sidebar width | pass |
| The owner's checkers | `tools/*.js` of the owner's folder, on the final `src/` | See "The owner's checkers" below | no findings that apply |

Totals: `npm test` 35 tests, 35 pass, 0 fail; `npm run test:ui` 10 tests, 10 pass, 0 fail.

Test helpers: the mock runtime gives spreadsheets made with `SpreadsheetApp.create` short IDs (`mock-spreadsheet-1`), while real IDs have 44 characters and MergeFlow's link parser expects at least 20. The import tests therefore wrap `SpreadsheetApp.openById` so that a realistic 44-character ID (pasted as a full `.../spreadsheets/d/<id>/edit#gid=0` link, as `.../u/1/d/<id>`, as `drive.google.com/open?id=<id>` and as a bare ID) opens the mock spreadsheet, and check which ID MergeFlow asked for. The mock's `LockService` always grants the lock, so the "busy" case replaces it with a fake document lock whose `tryLock` returns false.

### Unit tests (`test/mergeflow.test.mjs`)

1. **Menu and dialogs**: in `AuthMode.NONE` the add-on menu has Open Merge Center, Append Data, Join Data, Consolidate Data, Import from Another Spreadsheet, Undo Last Merge, Settings and Help, and nothing is stored; each Append/Join/Consolidate/Import item opens the sidebar on its own tab with no width set (300 px); Settings and Help open their dialogs (Help shows the version number).
2. **Append by column name**: two sheets with columns in a different order and different case, an extra column and an empty row; the preview warns about columns only some sheets have and writes nothing; the result has the merged header, a "Source Sheet" column, blank cells for missing columns, the zero kept, and the text values `00123` and `=1+1` kept as text (no number, no formula); the header row is frozen; a new sheet is written without a confirmation; the history records the merge.
3. **Add below and grid growth**: appending 1,200 rows below an existing "Master" sheet keeps its header and its row, adds the new "Note" column on the right, maps the columns by name, grows the sheet past its 1,000 rows and asks for confirmation naming the sheet and its rows.
4. **Append without column names and invalid input**: rows are copied as they are, padded, with the source sheet name at the end; no sheets, a result sheet that is a source sheet (` a ` for `A`), a blank name, the reserved undo sheet name, an empty sheet and a deleted sheet give friendly messages and create nothing; while another merge holds the document lock, "MergeFlow is busy with another merge" is shown and nothing is written.
5. **Previews**: the first 10 rows as text, with dates in the spreadsheet's time zone (`2026-03-01`, `2026-03-02 14:30`) and booleans as TRUE/FALSE, the total row count, the existing-rows count of the result sheet, nothing written; after changing the setting to 5 rows the preview shows 5; dates stay real dates in the written result.
6. **Left join and conflict rules**: every left row is kept, duplicate right keys give a row each, keys match regardless of case and spaces, rows without a key or a match are kept with blanks, zeros and FALSE are kept, the summary counts matched and unmatched rows; the rules "keep right", "join with a separator" and "two columns" give the documented values and headers; "first match only" warns about the repeated key; exact matching with different case matches nothing.
7. **Right, inner and full joins**: inner keeps only matches; right keeps every row of the right sheet, including duplicates and the unmatched "C-003" row with its key in the left key column; full keeps every row of both; the written full join has 8 rows plus the header.
8. **Join validation**: missing right sheet, missing key column, an empty right sheet, columns that do not exist, a result sheet that is a source sheet and a run-away join (more than 50,000 rows: preview warns, run refuses, "first match only" fixes it) are refused with friendly messages and no sheet is created.
9. **Consolidate**: two sheets with columns in a different order, grouped by Region (spaces trimmed): sums, averages, counts, minimums and maximums (`15.6`, `5.2`, no floating-point noise), a number stored as text ("5.5") counted, "n/a" and "12abc" not counted and reported in a warning, blank cells ignored, `a|b` and `a` stay two groups, groups sorted with the blank group last; without group columns one total row; a version 1.0 configuration (`includeAverages`) still works; the common columns of the sheets are offered.
10. **Consolidate validation**: a column one sheet lacks, no calculation, a column used for grouping and summing, and nothing chosen are refused; nothing is written.
11. **Import**: Load sheets lists the other spreadsheet's name and sheets (with sizes) from its link, also from `.../u/1/d/<id>`, `drive.google.com/open?id=<id>` and a bare ID; Import copies the values (formulas become their results, `00042` and a text that looks like a formula stay text); a second import "add below" matches columns instead of repeating the header; a text that is not a link, an ID that cannot be opened, a missing sheet and an empty sheet give friendly messages and create no sheet; with "Enable cross-spreadsheet merge" off, Load sheets and Import refuse.
12. **Undo of a merge that replaced a sheet**: values, formulas, text that looks like a number and dates are put back exactly, no leftover rows remain, the snapshot is marked restored; a sheet the merge created is removed again; rows an "add below" append wrote are removed again and the header goes back to its old width.
13. **Declined confirmation and menu undo**: answering NO writes nothing and records nothing; Undo Last Merge says when there is nothing to undo, asks first (naming the merge, sheet and local time) and removes the created sheet on YES.
14. **History**: one small property per merge (all far below the 9 KB limit), failures are recorded with their error, version 1.0 history is converted (times in the spreadsheet's time zone) and its old property removed, the history is pruned to the setting, Clear history deletes every entry.
15. **Settings**: defaults; values saved by version 1.0 (`null`, 500) fall back or are clamped; `4` and `"ten"` preview rows and 500 history entries are refused; valid settings are saved in the document properties; the sheet lists hide the undo sheet; blank headers get the names the merges use.
16. **Column names**: repeated names get " (2)", blank names get "Column AB", columns past Z get the right letters (`AA`, `AB`, `AD`), and the append keeps both columns.
17. **Join and consolidate replace the whole result sheet**, even when "add below" was ticked and an old result of 12 rows was there; "whichever is filled in" takes the right value only where the left is blank.
18. **The hidden undo sheet stores names as text**: result sheets named `007`, `=1+1`, `TRUE` and `'quoted` can be created and undone, and the undo sheet never contains a formula.
19. **Undo points and scope helpers**: the undo list is newest first, Undo Last Merge restores the newest, Clear undo points asks first (NO keeps them, YES clears them), `getScopeOptions` and `describeScope` (the owner's scope helpers) return sheets, the selection and cell counts.

### Browser flow tests (`test-ui/mergeflow-flows.test.mjs`, 300 px wide)

1. **Append**: a sheet named `<img src=x onerror=...>` is shown as text and runs nothing; no horizontal scrolling at 300 px; Preview without sheets explains what is missing; picking North then South shows the order; the preview shows the merged header, the row text `Acme <b>Corp</b>` as text and writes nothing; changing an option hides the old preview; Execute writes the sheet; running again asks, naming "All orders — 5 rows"; **Undo this merge** needs a second click and undoes only the newest merge.
2. **Failure and busy states**: an error ("None of the selected source sheets hold any data") is still there after 6 seconds and goes away with its close button; a failed merge creates no sheet; the Execute button is disabled and says "Working..." while the server call runs; there is no progress bar.
3. **Join**: both sheets and keys needed; the right sheet's key is not offered as a column to bring; deselecting every column is refused; the duplicates option is disabled for right and full joins; the separator field appears only for the "join with a separator" rule; the preview shows `Matched pairs 2` and the values as text; the written inner join has the right rows.
4. **Consolidate**: only the columns every chosen sheet has are offered; the preview warns about the "n/a" value; the result has the Rows, Sum and Average columns.
5. **Import**: a text that is not a link is explained and Load sheets can be clicked again; a realistic link loads the sheet list and fills in the result name; the preview says formulas become their results; the import writes the values.
6. **History, Settings and Help**: the History tab lists 2 undo points and 2 merges with the user's email; Undo from the list needs two clicks and removes the newest created sheet; Clear history needs two clicks; the Settings dialog rejects 3 preview rows and saves 25 rows and "add below" as the default; Help shows the version.

## The owner's version: what it had already fixed

The owner's MergeFlow (`/home/user/gsheet/MergeFlow/`) already had these differences from the January original (found by diffing both against it):

- `appsscript.json` with V8, Stackdriver logging and three scopes (time zone `Africa/Lagos`, changed to `Etc/UTC` here).
- `createAddonMenu()` instead of `createMenu()` and `columnToLetter_` for columns past Z.
- `valueOr_`: 0, FALSE and empty values are no longer replaced by blanks in joins and consolidation.
- A real join in `Join.gs` (inner, left, right, full; conflict rules left, right, whichever is filled in, concatenate with a separator, two columns; every match gets a row), real previews for Append, Join and Consolidate built by the same code that writes, a confirmation before replacing a sheet that has data (`DataOps.gs`), snapshot undo with a hidden `__MergeFlow_Undo` sheet, and the Undo list in the sidebar.
- `escapeHtml` on most `innerHTML` sites.

## Our January bugs checked against the owner's version

25 bugs were recorded in the January review (original file:line in the old `TESTING.md`). Against the owner's version: **8 were already fixed, 17 were still present** (all 17 fixed here).

| # | Our bug | In the owner's version | Decision / fix | Test |
|---|---|---|---|---|
| 1 | `createMenu()` instead of `createAddonMenu()` | fixed (`Code.gs:20`) | kept | unit 1 |
| 2 | Append/Join/Consolidate/Settings all opened the sidebar on the Append tab | present (`Code.gs:32-53`: every handler calls `showSidebar()`; Settings opened the sidebar, Help was an alert) | each item opens its tab; Settings and Help are dialogs | unit 1, flow 6 |
| 3 | Simulated previews | fixed for Append, Join and Consolidate (`Join.gs` builders); Import had no preview | kept; added `previewImport` | unit 11, flow 5 |
| 4 | Append copied rows by position; first row lost without headers | present (`Join.gs:332` `mergeFlowBuildAppend_`: positions, `startRow = 2` when headers were off) | columns matched by name; rows kept without headers; add below extends the header | unit 2, 3, 4 |
| 5 | "Source sheet" header/value | fixed (`Join.gs`: `'Source Sheet'` only on the header row) | kept | unit 2 |
| 6 | Join used the last match for duplicate keys | different design: a true join giving every match a row (kept, it is not wrong) | kept; ported the "first match only (like VLOOKUP)" option with a warning | unit 6, 7, 8 |
| 7 | Right join returned every left row | fixed (real join types) | kept; unmatched right rows keep their key in the left key column | unit 7 |
| 8 | Repeated or blank column names collapsed or overwrote | partly: rows are arrays, but repeated names stayed repeated (`Join.gs` `mergeFlowReadTable_`) | blank names "Column C", repeats "Name (2)", conflicting right columns renamed | unit 16 |
| 9 | `value \|\| ''` blanked 0 and FALSE | fixed (`valueOr_`) | kept | unit 2, 6, 9 |
| 10 | Consolidate counted blanks and "12abc" as numbers | present for text (`Join.gs:408` `mergeFlowBuildConsolidation_`, `parseFloat`: "12abc" counted as 12) | only numbers and plain number text are counted; the rest is reported | unit 9 |
| 11 | Group keys joined with "\|"; a column used for grouping and summing lost its group values | present (`Join.gs:391` `keyParts.join('\|')`) | JSON group keys; the column cannot be both | unit 9, 10 |
| 12 | Text converted by Sheets on write ("00123", dates, "=A1"), formula injection from sources | present (`Code.gs` `setValues` of raw values) | text that Sheets would convert is written with a leading apostrophe (`mergeFlowProtectText_`) | unit 2, 11, 18 |
| 13 | Results over 1,000 rows or 26 columns failed on a new sheet | present | the sheet grows first | unit 3 |
| 14 | The result sheet could be a source sheet | present | refused (`mergeFlowCheckTarget_`) | unit 4, 8 |
| 15 | With "clear target" off, Join, Consolidate and Import wrote over the old result and left its extra rows | present (`Code.gs:338, 410, 466`) | Join and Consolidate always replace; Append and Import replace or add below | unit 17 |
| 16 | Result sheet created before the input was checked | present for Import (`Code.gs:453`); Append, Join and Consolidate built first | everything is built before any sheet is created | unit 4, 8, 11 |
| 17 | "Test Connection" imported into `test_import_temp` | present (`Sidebar.html:842-868`) | "Load sheets" only reads (`inspectExternalSpreadsheet`) | unit 11, flow 5 |
| 18 | Import needed a raw ID and a typed sheet name; reported one row too few | present (`Code.gs:443-480`) | link or ID, sheet from a list, correct counts | unit 11 |
| 19 | Settings unvalidated and unused | present (`Code.gs:626-660`: an empty number saved as `null`; previews fixed at 15 rows) | validated settings that control previews, history size and defaults | unit 15, flow 6 |
| 20 | History kept every configuration in one property (9 KB limit), browser time zone | present (`Code.gs:535-620`; `Sidebar.html` `toLocaleString()`) | one small property per entry, spreadsheet time zone, 1.0 history converted | unit 14 |
| 21 | Unescaped `innerHTML` | fixed (`escapeHtml` on the sites; owner's `xss` checker clean) | kept; sheet and column pickers are real buttons now | flow 1 |
| 22 | Messages disappeared after 5 s | present (`Sidebar.html:1036`; the result box vanished after 10 s) | errors stay until dismissed | flow 2 |
| 23 | Simulated progress bar | present (`Sidebar.html:685-717`) | removed; the button says "Working..." | flow 2 |
| 24 | Buttons not disabled while running | present for Consolidate and Import | all merge buttons are disabled while their call runs; document lock | flow 2, unit 4 |
| 25 | No manifest | fixed | kept (time zone and scopes below) | `npm test` static |

## New bugs found in the owner's version

| # | Where (owner's file:line) | Symptom | Fix |
|---|---|---|---|
| N1 | `Join.gs` `mergeFlowGuardTarget_` (snapshot `grid` of the existing rows via `getValues`) | Undo of an append "add below" left the appended rows; formulas became their values, "00123" came back as the number 123; an existing empty target got no undo point | whole-sheet snapshot (`kind: 'sheet'`, formulas as formulas, text protected); undo empties the sheet first |
| N2 | `DataOps.gs` `dataOpsSaveSnapshot_` | The sheet name and label went to the hidden undo sheet through `setValues`: a result sheet named `007` or `2024-01-05` came back as a number or date and undo could not find it; a name starting with `=` became a formula in that sheet | `dataOpsPlainText_` writes them as text |
| N3 | `Join.gs:465, 504, 578` previews (`toISOString().substring(0, 10)`), `DataOps.gs` `created` | Preview dates were UTC dates (the day before east of Greenwich); the undo list showed UTC ISO times | spreadsheet time zone (`mergeFlowPreviewCell_`, `createdText`) |
| N4 | `Code.gs` menu | No way to undo from the menu; no Import menu item; the owner's undo list existed only in the Join tab of the sidebar | menu item Undo Last Merge, Import item, History tab with the undo list |
| N5 | `Sidebar.html` head | A Google Fonts stylesheet and a Material Icons stylesheet were requested from the sidebar, neither declared as an external service | removed (system fonts) |
| N6 | `Sidebar.html` sheet and column pickers | `div` elements with click handlers: not reachable with the keyboard, no state for screen readers | `button` elements with `aria-pressed` |
| N7 | `appsscript.json` | `"timeZone": "Africa/Lagos"` hard-coded | `Etc/UTC` (all dates are formatted in the spreadsheet's time zone) |

## Features ported from our January version

- Append: columns matched by name, "Source Sheet" column, skip empty rows, add below an existing sheet with the header extended, grid growth.
- Join: choose the columns to bring from the right sheet, first match or every match, exact matching option, unmatched right rows keep their key, the 50,000-row guard (refuses instead of writing a truncated join).
- Consolidate: count, minimum and maximum next to sum and average, a "Rows" column, several or no group columns, sorted groups, number-like text counted and other text reported; the version 1.0 `includeAverages` setting still works.
- Import: Load sheets (replaces Test Connection), link or ID, add below or replace, a preview, a menu item.
- Settings dialog (the settings now do something), Help dialog, History tab with Clear history, history migration from 1.0.
- Text protection, result sheet checks, document lock.

Features the owner added that were kept, wired together with the above: join types and conflict rules, previews, confirmation before replacing, snapshot undo (extended as described in N1), `getScopeOptions` and `describeScope`, and `clearUndoHistory` (Clear undo points).

## Owner features removed

None. Only server functions that nothing called were dropped: `previewSheetData`, `getSheetDataAsObjects` and `getCurrentSheetInfo`. The Settings tab of the sidebar (before the owner's work it was the only settings UI and its values were never used) is now the Settings dialog opened from the menu and from the sidebar footer.

## The owner's checkers

Run on the final `src/` copied to a scratch layout (`tools/*.js` of the owner's folder): `wiring`, `smoke`, `ux`, `xss`, `honesty`, `callgraph`, `scopes`, `apisig`, `run`, `idtest`, `crud`, `formula`, `injection`, `undo`, `finance`, `logic`, `tz`, `locale`, `silent`, `stub`, `dead`, `blast`, `preview`, `addon`.

- All report no findings for MergeFlow, except: `dead` lists `getScopeOptions`, `describeScope`, `dataOpsReadTargets_` and `dataOpsCellAddress_`, which are part of the owner's shared DataOps library that MergeFlow's sidebar does not call (`getScopeOptions` and `describeScope` are covered by unit test 19); `smoke` notes `Help.html` makes no bridge call on load, which is correct for a static page.
- `undo`, `crud`, `idtest`, `blast`, `preview`, `finance`, `logic` and `locale` found nothing they could exercise (no add/create function, no ID generator, no setup); the undo is covered by unit tests 12, 13, 18 and 19 and the previews by unit tests 2, 5 and 6.
- Where the checkers and ours differ: none. Scopes: both agree that `spreadsheets` is needed for `SpreadsheetApp.openById` (Import).

## Known limitations

- Results are a copy made at that moment: they do not update when the sources change (use `IMPORTRANGE`, `QUERY` or `VLOOKUP` for live formulas). Values are copied; formatting, formulas, notes and data validation of the sources are not.
- An undo point restores the values and formulas of the result sheet; formatting, notes and validation rules are not part of it. Only the last 10 merges can be undone; a merge whose sheet is larger than 1.2 million characters of JSON gets no undo point and says so.
- Merges run in Apps Script, which stops a script after 6 minutes; a spreadsheet holds at most 10 million cells. A join is limited to 50,000 result rows.
- Join keys: dates match the same date and time, numbers match the same number written as text ("1001"), but "1001.0" and 1001 do not match.
- The `spreadsheets` scope is broader than `spreadsheets.currentonly`; it is needed because Import opens another spreadsheet by its link. MergeFlow only reads that spreadsheet. It is a sensitive (not restricted) scope.
- Text that looks like a number, date or formula is written with a leading apostrophe. Sheets hides it in the cell and keeps the cell as text; the apostrophe shows in the formula bar when you click into the cell to edit it.
- History entries contain the email address of the person who ran the merge; they are visible to everyone who uses MergeFlow in that spreadsheet.
- Mock gaps worked around (nothing was edited in the mock): spreadsheets made with `SpreadsheetApp.create` get short IDs (the tests wrap `openById`); `LockService` always grants the lock (the busy case replaces it); the mock does not hide sheets in its sheet tab strip, so the hidden `__MergeFlow_Undo` sheet is visible in the generated Marketplace screenshot, while in Google Sheets it is hidden.

## Manual checklist (real Google Sheets)

1. Install MergeFlow (copy-and-paste install or test deployment), open a spreadsheet and authorize (three scopes). The menu is under **Extensions > MergeFlow**.
2. Create two order sheets with the same column names in a different order (one with an extra column) and a customers sheet; include an ID such as `00123` typed as text (`'00123`), a zero, FALSE, and a cell with a formula.
3. **Append** both sheets with "Source Sheet": the preview and the result match by column name; `00123` keeps its zeros and shows no apostrophe; the zero is not blank; the header is bold and frozen; the result sheet opens. (Real-Sheets check of the leading-apostrophe text protection.)
4. Append again with "Replace" ticked: a Yes/No dialog names the sheet and its rows; **No** changes nothing. With "Replace" off: rows are added below.
5. **Undo this merge** (button), then **History > Undo this**, then **Extensions > MergeFlow > Undo Last Merge**: the result sheet gets its earlier contents back, formulas included; a sheet the merge created is deleted. `__MergeFlow_Undo` is a hidden sheet.
6. **Join** the result with the customers sheet: left, right, inner and full; compare the left join with a `VLOOKUP` column; try a key that appears twice with "first match" and with "every match"; both sheets with a "Name" column and each conflict rule. **Join two sheets that contain `0` and `FALSE` values: they must survive** (WAVES.md check).
7. **Consolidate** by product with sum and average and compare with a pivot table; put "n/a" in a value cell and check the warning.
8. **Import** from another spreadsheet you can open (paste its link, also a `.../u/1/d/...` link), then from one you cannot: "Could not open that spreadsheet". Values only are copied (LIVE_TEST_FINDINGS: the import writes values into a fresh output range, which is correct).
9. **History** lists the merges with your email and times in the spreadsheet's time zone (File > Settings); **Clear history** needs two clicks. **Settings**: set 5 preview rows and check the next preview; untick "Enable cross-spreadsheet merge" and check that Import refuses.
10. Use a sheet named `007` or `=A1` as the result sheet, then undo it. Use a sheet named `<b>x</b>` and check it is shown as text everywhere.
11. Open the sidebar on a narrow screen: nothing scrolls sideways.
12. Append a sheet with 5,000+ rows to check the speed and that the undo point is stored or the reason is shown.
