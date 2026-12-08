# MergeFlow

Append, join, consolidate and import data from several sheets or another spreadsheet into one result sheet, with a preview before anything is written.

**Author:** [Isreal Oyarinde](https://github.com/Primus-Izzy) · **Repository:** https://github.com/Primus-Izzy/MergeFlow · **Website:** https://primus-izzy.github.io/MergeFlow/

## Features

- **Append** (stack) any number of sheets into a result sheet, in the order you pick them. With column names in row 1, columns are matched by name (not case-sensitive), so sheets may have their columns in a different order or some extra columns; columns that only some sheets have are filled for those and left blank for the others. Without column names, rows are copied column by column. Options: add a "Source Sheet" column, skip empty rows, and replace the result sheet's contents or add the rows below the ones already there (new columns are added to its header).
- **Join** two sheets on a key column, like VLOOKUP or a database join: **left** (every row of the left sheet), **right** (every row of the right sheet), **inner** (only rows whose key is in both) or **full** (every row of both). Choose the columns to bring from the right sheet. When both sheets have a column with the same name and a different value, a **conflict rule** decides: keep the left value, the right value, whichever is filled in, both joined by a separator, or both in two columns. When a key appears more than once on the right, every match gets its own row, or (left and inner joins) only the first match like VLOOKUP. Keys match without regard to case and extra spaces unless you ask for exact matching; numbers match the same number stored as text.
- **Consolidate**: group the rows of one or more sheets by any columns and calculate the **sum, average, count, minimum and maximum** of value columns, plus a "Rows" count per group. Text, dates and TRUE/FALSE in value columns are not counted (the preview says how many); numbers stored as text are. Groups are sorted.
- **Import** a sheet from another spreadsheet: paste its link or ID, pick one of its sheets from the list, and copy its values into a result sheet (replace or add below). The other spreadsheet is only read.
- **Preview** for every operation: the first rows of the result (10 by default), the number of rows, and warnings such as "the result sheet already exists and will be replaced", repeated keys or values that are not numbers.
- **Safe results**: results are written as values to the sheet you name, which cannot be one of the source sheets. Replacing a sheet that has data asks you to confirm, naming the sheet and its rows. Text that looks like a number, date or formula (for example "00123" or "=A1") stays text, zeros and FALSE are kept, the header row is bold and frozen, and the sheet grows as needed.
- **Undo**: before a merge changes a sheet, its contents (values and formulas) are stored in a hidden sheet, `__MergeFlow_Undo` (the last 10 merges). **Undo this merge**, the History tab or **Extensions > MergeFlow > Undo Last Merge** give the sheet its earlier contents back and delete a sheet the merge created. Formatting, notes and validation rules are not part of an undo point.
- **History** of the merges done in the spreadsheet (when, who, result or error), and **Settings** for the preview size, the number of history entries kept, the defaults of the Append and Import options and whether Import may open other spreadsheets.
- **Help** with step-by-step instructions for every operation.

## Install

**Google Workspace Marketplace:** coming soon.

### Try it from source

**(a) Without any tools**

1. Create a new Google Sheets spreadsheet.
2. Open **Extensions > Apps Script**.
3. For each file in [`src/`](src/), create a file with the same name in the Apps Script editor and paste its contents: the script files `Code.gs`, `Join.gs` and `DataOps.gs`, and the HTML files `Sidebar.html`, `Settings.html` and `Help.html` (enter the names without `.html`).
4. Open **Project Settings**, tick **Show "appsscript.json" manifest file in editor**, then replace the contents of `appsscript.json` with [`src/appsscript.json`](src/appsscript.json).
5. Save, then reload the spreadsheet. The MergeFlow menu appears under **Extensions**.

**(b) With clasp**

```bash
npm install
npm run deploy -- login     # sign in to Google once
npm run deploy -- setup     # creates the Apps Script project and .clasp.json
npm run deploy -- push      # uploads src/
```

Then, in the Apps Script editor (`npm run deploy -- open`), choose **Deploy > Test deployments > Install** and open a spreadsheet to try it.

## Usage

1. **Extensions > MergeFlow > Open Merge Center** opens the sidebar. The menu items **Append Data**, **Join Data**, **Consolidate Data** and **Import from Another Spreadsheet** open it on that tab.
2. **Append**: click the sheets to stack, in order; enter the result sheet's name; set the options; click **Preview Merge**, then **Execute Append**.
3. **Join**: choose the left sheet and its key column, the right sheet and its key column, the join type, the columns to bring, the conflict rule and how to treat repeated keys; enter the result sheet's name; click **Preview Join**, then **Execute Join**.
4. **Consolidate**: click the sheets to combine; click the columns to group by and the columns to summarize; tick the calculations; enter the result sheet's name; click **Preview Consolidation**, then **Execute Consolidation**.
5. **Import**: paste the link of the other spreadsheet and click **Load sheets**; choose the sheet; enter the result sheet's name; click **Preview Import**, then **Import Data**.
6. When the result sheet already has data and will be replaced, a dialog asks you to confirm (Yes/No). The result sheet opens when the merge is done.
7. **Undo this merge** (in the result box), the **History** tab or **Extensions > MergeFlow > Undo Last Merge** give the result sheet its earlier contents back. The History tab also lists the merges done in this spreadsheet; **Clear history** deletes that list and **Clear undo points** deletes the stored undo points.
8. **Extensions > MergeFlow > Settings** and **Help** (also linked at the bottom of the sidebar).

Results are a copy made at that moment: run the merge again after the source data changes.

## Permissions

| Scope | Why |
|---|---|
| `https://www.googleapis.com/auth/spreadsheets` | Read the sheets you merge and write the result sheet (and the hidden undo sheet) in this spreadsheet, and read the other spreadsheet you import from (by the link you paste). MergeFlow only opens another spreadsheet when you use Import, and never changes it. A narrower scope cannot open a spreadsheet by its link. |
| `https://www.googleapis.com/auth/userinfo.email` | Record who ran each merge in the spreadsheet's merge history. |
| `https://www.googleapis.com/auth/script.container.ui` | Show the MergeFlow menu, sidebar and dialogs inside Google Sheets. |

## Privacy

MergeFlow has no server of its own and sends no data outside Google. It reads the sheets you choose, and the other spreadsheet you import from, with your own Google account and writes the results only into your spreadsheet. Its settings and the merge history (date, operation, result sheet, summary or error, and the email address of the person who ran it) are stored in the spreadsheet's document properties, visible to the people who use MergeFlow in that spreadsheet; **Clear history** deletes the history. The previous contents of a sheet a merge replaced are kept in the hidden sheet `__MergeFlow_Undo` of the same spreadsheet (last 10 merges), visible to everyone who can edit the spreadsheet; **Clear undo points** empties it. MergeFlow requests nothing from other websites.

## Development

```bash
npm install
npm test          # static checks, runtime smoke tests and unit tests (node:test)
npm run test:ui   # renders the sidebar and dialogs in headless Chromium and runs realistic flows (needs: npx playwright install chromium)
npm run check     # readable static-check report
```

Layout:

- `src/` - the add-on: `Code.gs` (menu, dialogs, the merge runner with confirmation and history, settings), `Join.gs` (the builders for append, join, consolidate and import, previews, writing results), `DataOps.gs` (the shared confirmation and undo layer), the HTML pages `Sidebar`, `Settings` and `Help`, `appsscript.json`
- `test/` - unit tests (`mergeflow.test.mjs`) plus the generic static and smoke tests
- `test-ui/` - browser tests: the generic one and `mergeflow-flows.test.mjs`
- `tools/` - static checker, Apps Script mock runtime, UI harness and clasp deploy helper
- `specs/` - none for this add-on

See [TESTING.md](TESTING.md) for the test report and [CHANGELOG.md](CHANGELOG.md) for changes.

## Contributing

Issues and pull requests are welcome on GitHub: https://github.com/Primus-Izzy/MergeFlow. Please run `npm test` and `npm run test:ui` before opening a pull request.

## License

MIT. See [LICENSE](LICENSE).
