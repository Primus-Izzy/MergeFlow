// Unit tests for MergeFlow: append, join (types, conflict rules, duplicates), consolidate, import,
// confirmation and undo, history and settings, run against the in-memory Apps Script mock.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { fileURLToPath } from 'node:url';
import { createAddonRuntime } from '../tools/gas-mock/index.mjs';

const SRC = fileURLToPath(new URL('../src/', import.meta.url));
const USER = 'analyst@example.com';
const UNDO_SHEET = '__MergeFlow_Undo';

function runtime(sheets, options = {}) {
  return createAddonRuntime(SRC, { timeZone: 'Asia/Tokyo', user: { email: USER }, spreadsheet: { name: 'Merge test', sheets }, ...options });
}

/** Calls a server function the way google.script.run does and asserts it reports success. */
function ok(rt, fn, ...args) {
  const result = rt.callFromClient(fn, ...args);
  assert.equal(result.success, true, `${fn}: ${result.error}`);
  return result;
}

/** Calls a server function and returns the error it reports ({ success: false, error }). */
function failure(rt, fn, ...args) {
  const result = rt.callFromClient(fn, ...args);
  assert.equal(result.success, false, `${fn} should have failed`);
  return result.error;
}

const userSheets = rt => rt.sheetNames().filter(name => name !== UNDO_SHEET);
const history = rt => ok(rt, 'getMergeHistory').history;

/**
 * Creates another spreadsheet and lets the add-on open it by a realistic 44-character ID (the mock's
 * own IDs are short, real ones are not), so links are parsed exactly as users paste them.
 */
function addOtherSpreadsheet(rt, name, sheets) {
  const mockId = rt.eval(`(() => {
    const ss = SpreadsheetApp.create(${JSON.stringify(name)});
    const sheets = ${JSON.stringify(sheets)};
    Object.keys(sheets).forEach((sheetName, i) => {
      const sheet = i === 0 ? ss.getSheets()[0].setName(sheetName) : ss.insertSheet(sheetName);
      const rows = sheets[sheetName];
      if (rows.length) sheet.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
    });
    return ss.getId();
  })()`);
  const realisticId = ('1MergeFlowTest' + name.replace(/[^A-Za-z0-9]/g, '')).padEnd(44, 'x');
  const realApp = rt.context.SpreadsheetApp;
  const opened = [];
  rt.context.SpreadsheetApp = new Proxy(realApp, {
    get(target, key) {
      if (key !== 'openById') return target[key];
      return id => {
        opened.push(id);
        return target.openById(id === realisticId ? mockId : id);
      };
    },
  });
  return { url: `https://docs.google.com/spreadsheets/d/${realisticId}/edit#gid=0`, id: realisticId, opened };
}

const ORDERS = [
  ['Order', 'Customer ID', 'Name', 'Total'],
  ['O-1', 'c-001', 'Order one', 0],
  ['O-2', ' C-001 ', 'Order two', 50],
  ['O-3', 'C-404', 'Order three', 20],
  ['O-4', '', 'No customer', 5],
  ['O-5', 'c-002', 'Order five', 7],
];
const CUSTOMERS = [
  ['ID', 'Name', 'Active', 'Discount'],
  ['C-001', 'Acme', true, 0],
  ['C-001', 'Acme duplicate', false, 0.5],
  ['C-002', 'Globex', false, 0.1],
  ['C-003', 'Initech', true, 0.2],
];
const JOIN = { leftSheet: 'Orders', leftKeyColumn: 'Customer ID', rightSheet: 'Customers', rightKeyColumn: 'ID', joinType: 'left', conflictRule: 'left', targetSheetName: 'Orders + customers' };

test('the menu is built in AuthMode.NONE and each item opens its tab or dialog', () => {
  const rt = runtime({ Sheet1: [['Name']] });
  const items = rt.open('NONE');
  assert.equal(rt.state.menus.at(-1).isAddon, true);
  assert.deepEqual(items.map(item => item.functionName), [
    'showSidebar', 'showAppendDialog', 'showJoinDialog', 'showConsolidateDialog', 'showImportDialog', 'undoLastMergeFromMenu', 'showSettings', 'showHelp',
  ]);
  assert.equal(rt.state.properties.document.size, 0);
  for (const [fn, tab] of [['showSidebar', 'append'], ['showAppendDialog', 'append'], ['showJoinDialog', 'join'], ['showConsolidateDialog', 'consolidate'], ['showImportDialog', 'import']]) {
    rt.call(fn);
    assert.equal(rt.lastUi().type, 'sidebar');
    assert.ok(rt.lastUi().html.includes(`data-initial-tab="${tab}"`), fn);
    assert.equal(rt.lastUi().width, null, 'sidebars are 300 px; no width is set');
  }
  rt.call('showSettings');
  assert.equal(rt.lastUi().file, 'Settings');
  assert.match(rt.lastUi().html, /id="max-preview-rows"/);
  rt.call('showHelp');
  assert.equal(rt.lastUi().file, 'Help');
  assert.match(rt.lastUi().html, /MergeFlow 1\.1\.0/);
});

test('append matches columns by name, adds a Source Sheet column and keeps zeros and text that looks like a number', () => {
  const rt = runtime({
    North: [['Order ID', 'Customer', 'Amount'], ["'00123", 'Acme', 120], ['', '', ''], ['A-7', "'=1+1", 80]],
    South: [['amount', 'Order ID', 'Region'], [55, 'B-1', 'South'], [0, 'B-2', 'South']],
  });
  const config = { sourceSheets: ['North', 'South'], targetSheetName: 'All orders', includeHeaders: true, addSourceColumn: true, skipEmptyRows: true, clearTarget: true };
  const preview = ok(rt, 'previewAppend', config);
  assert.deepEqual(preview.headers, ['Order ID', 'Customer', 'Amount', 'Region', 'Source Sheet']);
  assert.deepEqual([preview.rowCount, preview.columnCount], [4, 5]);
  assert.ok(preview.warnings.some(warning => warning.includes('Customer, Region')), preview.warnings.join(' | '));
  assert.deepEqual(userSheets(rt), ['North', 'South'], 'the preview writes nothing');

  const result = ok(rt, 'appendData', config);
  assert.deepEqual(rt.values('All orders'), [
    ['Order ID', 'Customer', 'Amount', 'Region', 'Source Sheet'],
    ['00123', 'Acme', 120, '', 'North'],
    ['A-7', '=1+1', 80, '', 'North'],
    ['B-1', '', 55, 'South', 'South'],
    ['B-2', '', 0, 'South', 'South'],
  ]);
  assert.deepEqual(rt.formulas('All orders'), [], 'text that looks like a formula stays text');
  assert.equal(result.totalRowsAppended, 4);
  assert.deepEqual(result.sourceSheets.map(entry => [entry.name, entry.rowsAppended]), [['North', 2], ['South', 2]]);
  assert.match(result.message, /^Appended 4 row\(s\) and 5 column\(s\) from 2 sheet\(s\) \(North: 2, South: 2\) into "All orders"\.$/);
  assert.equal(result.undoAvailable, true);
  assert.equal(rt.eval("SpreadsheetApp.getActive().getSheetByName('All orders').getFrozenRows()"), 1);
  assert.equal(rt.state.alerts.length, 0, 'a new sheet needs no confirmation');
  const [entry] = history(rt);
  assert.deepEqual([entry.operation, entry.target, entry.user, entry.success], ['APPEND', 'All orders', USER, true]);
});

test('append adds rows below an existing sheet after confirming, keeps its columns and grows the grid', () => {
  const big = [['Amount', 'Order ID', 'Note']].concat(Array.from({ length: 1200 }, (_, i) => [i + 1, `B-${i + 1}`, i % 2 ? 'odd' : '']));
  const rt = runtime({ Master: [['Order ID', 'Amount'], ['X-1', 10]], Big: big });
  const result = ok(rt, 'appendData', { sourceSheets: ['Big'], targetSheetName: 'Master', includeHeaders: true, clearTarget: false });
  const values = rt.values('Master');
  assert.equal(values.length, 1202);
  assert.deepEqual(values[0], ['Order ID', 'Amount', 'Note']);
  assert.deepEqual(values[1], ['X-1', 10, '']);
  assert.deepEqual(values[2], ['B-1', 1, '']);
  assert.deepEqual(values[1201], ['B-1200', 1200, 'odd']);
  assert.equal(result.addedBelow, true);
  assert.match(result.message, /1200 row\(s\) .* below the rows already there\.$/);
  assert.equal(rt.state.alerts.length, 1);
  assert.match(rt.state.alerts[0].prompt, /below the rows already there:\n\n• Master — 2 rows\n\nContinue\?/);
});

test('append without column names copies rows as they are; invalid choices and a busy spreadsheet are explained', () => {
  const rt = runtime({ A: [['x', 1], ['y', 2]], B: [['z', 3, true]], Empty: [] });
  ok(rt, 'appendData', { sourceSheets: ['A', 'B'], targetSheetName: 'Stacked', includeHeaders: false, addSourceColumn: true });
  assert.deepEqual(rt.values('Stacked'), [['x', 1, '', 'A'], ['y', 2, '', 'A'], ['z', 3, true, 'B']]);

  assert.equal(failure(rt, 'previewAppend', { sourceSheets: [], targetSheetName: 'X' }), 'At least one source sheet must be selected.');
  assert.match(failure(rt, 'appendData', { sourceSheets: ['A'], targetSheetName: ' a ' }), /cannot be written to "a" because it is one of the sheets being merged/);
  assert.equal(failure(rt, 'appendData', { sourceSheets: ['A'], targetSheetName: '  ' }), 'Target sheet name is required.');
  assert.match(failure(rt, 'appendData', { sourceSheets: ['A'], targetSheetName: '__MergeFlow_Undo' }), /reserved for MergeFlow/);
  assert.match(failure(rt, 'appendData', { sourceSheets: ['Empty'], targetSheetName: 'X' }), /^None of the selected source sheets hold any data\. Sheet "Empty" has no data\./);
  assert.match(failure(rt, 'appendData', { sourceSheets: ['Gone'], targetSheetName: 'X' }), /Sheet "Gone" was not found/);
  const realLockService = rt.context.LockService;
  rt.context.LockService = { getDocumentLock: () => ({ tryLock: () => false, releaseLock: () => {} }) };
  assert.match(failure(rt, 'appendData', { sourceSheets: ['A'], targetSheetName: 'Busy' }), /^MergeFlow is busy with another merge in this spreadsheet/);
  rt.context.LockService = realLockService;
  assert.deepEqual(userSheets(rt), ['A', 'B', 'Empty', 'Stacked']);
});

test('previews show the first rows as text in the spreadsheet time zone, honour the setting and never write', () => {
  const rows = Array.from({ length: 25 }, (_, i) => [`Item ${i + 1}`, new Date(`2026-03-${String(i + 1).padStart(2, '0')}T00:00:00+09:00`), i % 2 === 0]);
  rows[1][1] = new Date('2026-03-02T14:30:00+09:00');
  const rt = runtime({ Items: [['Name', 'Due', 'Done']].concat(rows), Result: [['old']] });
  const preview = ok(rt, 'previewAppend', { sourceSheets: ['Items'], targetSheetName: 'Result', includeHeaders: true });
  assert.equal(preview.sample.length, 10);
  assert.equal(preview.rowCount, 25);
  assert.deepEqual(preview.sample[0], ['Item 1', '2026-03-01', 'TRUE'], 'midnight in Tokyo is still 1 March');
  assert.deepEqual(preview.sample[1], ['Item 2', '2026-03-02 14:30', 'FALSE']);
  assert.equal(preview.targetExistingRows, 1);
  assert.deepEqual(rt.values('Result'), [['old']]);

  ok(rt, 'saveMergeFlowSettings', { maxPreviewRows: 5, maxMergeHistory: 50, defaultIncludeHeaders: true, defaultClearTarget: true, enableCrossSpreadsheetMerge: true });
  assert.equal(ok(rt, 'previewAppend', { sourceSheets: ['Items'], targetSheetName: 'New' }).sample.length, 5);
  ok(rt, 'appendData', { sourceSheets: ['Items'], targetSheetName: 'Copy' });
  const copiedDate = rt.values('Copy')[2][1];
  assert.equal(Object.prototype.toString.call(copiedDate), '[object Date]', 'dates stay dates in the result');
  assert.equal(copiedDate.toISOString(), '2026-03-02T05:30:00.000Z');
});

test('a left join keeps every left row, settles shared columns by the conflict rule and keeps zeros and FALSE', () => {
  const rt = runtime({ Orders: ORDERS, Customers: CUSTOMERS });
  const result = ok(rt, 'joinData', JOIN);
  assert.deepEqual(rt.values('Orders + customers'), [
    ['Order', 'Customer ID', 'Name', 'Total', 'Active', 'Discount'],
    ['O-1', 'c-001', 'Order one', 0, true, 0],
    ['O-1', 'c-001', 'Order one', 0, false, 0.5],
    ['O-2', ' C-001 ', 'Order two', 50, true, 0],
    ['O-2', ' C-001 ', 'Order two', 50, false, 0.5],
    ['O-3', 'C-404', 'Order three', 20, '', ''],
    ['O-4', '', 'No customer', 5, '', ''],
    ['O-5', 'c-002', 'Order five', 7, false, 0.1],
  ]);
  assert.deepEqual([result.outputRows, result.matchedRows, result.leftUnmatched, result.rightUnmatched, result.conflictsResolved], [7, 5, 2, 1, 5]);
  assert.match(result.message, /^Left join wrote 7 row\(s\) to "Orders \+ customers": 3 of 5 left row\(s\) matched, 1 right row\(s\) matched nothing; 5 value conflict\(s\) settled by the "left" rule\.$/);

  const names = rule => ok(rt, 'previewJoin', Object.assign({}, JOIN, { conflictRule: rule, duplicates: 'first', rightColumns: ['Name'] }));
  assert.deepEqual(names('right').sample.map(row => row[2]), ['Acme', 'Acme', 'Order three', 'No customer', 'Globex']);
  assert.deepEqual(names('concat').sample.map(row => row[2]).slice(0, 2), ['Order one | Acme', 'Order two | Acme']);
  const both = names('bothColumns');
  assert.deepEqual(both.headers, ['Order', 'Customer ID', 'Name (left)', 'Name (right)', 'Total']);
  assert.deepEqual(both.sample[4], ['O-5', 'c-002', 'Order five', 'Globex', '7']);
  assert.ok(both.warnings.includes('1 row(s) of "Customers" repeat a key that appears earlier in it; only the first match was used.'));

  const exact = ok(rt, 'previewJoin', Object.assign({}, JOIN, { exactMatch: true }));
  assert.equal(exact.stats.matchedPairs, 0, 'exact keys: case and spaces must match');
});

test('right, inner and full joins keep the rows their type promises and unmatched right rows keep their key', () => {
  const rt = runtime({ Orders: ORDERS, Customers: CUSTOMERS });
  const keys = config => ok(rt, 'previewJoin', Object.assign({}, JOIN, { conflictRule: 'right', rightColumns: ['Name'] }, config)).sample.map(row => `${row[0]}|${row[1].trim()}|${row[2]}`);
  assert.deepEqual(keys({ joinType: 'inner', duplicates: 'first' }), ['O-1|c-001|Acme', 'O-2|C-001|Acme', 'O-5|c-002|Globex']);
  assert.deepEqual(keys({ joinType: 'inner' }), ['O-1|c-001|Acme', 'O-1|c-001|Acme duplicate', 'O-2|C-001|Acme', 'O-2|C-001|Acme duplicate', 'O-5|c-002|Globex']);
  assert.deepEqual(keys({ joinType: 'right', duplicates: 'first' }), ['O-1|c-001|Acme', 'O-1|c-001|Acme duplicate', 'O-2|C-001|Acme', 'O-2|C-001|Acme duplicate', 'O-5|c-002|Globex', '|C-003|Initech']);
  assert.deepEqual(keys({ joinType: 'full' }), [
    'O-1|c-001|Acme', 'O-1|c-001|Acme duplicate', 'O-2|C-001|Acme', 'O-2|C-001|Acme duplicate',
    'O-3|C-404|Order three', 'O-4||No customer', 'O-5|c-002|Globex', '|C-003|Initech',
  ]);
  const full = ok(rt, 'joinData', Object.assign({}, JOIN, { joinType: 'full', targetSheetName: 'Full' }));
  assert.equal(rt.values('Full').length, 9);
  assert.equal(full.outputRows, 8);
  assert.deepEqual(rt.values('Full')[8], ['', 'C-003', 'Order', '', true, 0.2].map((v, i) => (i === 2 ? 'Initech' : v)));
});

test('join explains missing choices, refuses a run-away join and never creates a sheet for them', () => {
  const rt = runtime({ Orders: ORDERS, Customers: CUSTOMERS, Empty: [], Many: [['K', 'L']].concat(Array.from({ length: 300 }, (_, i) => ['k', i])), More: [['K', 'R']].concat(Array.from({ length: 200 }, (_, i) => ['k', i])) });
  assert.equal(failure(rt, 'joinData', Object.assign({}, JOIN, { rightSheet: '' })), 'Both left and right sheets must be selected.');
  assert.equal(failure(rt, 'joinData', Object.assign({}, JOIN, { leftKeyColumn: 'Phone' })), 'Column "Phone" is not in Orders.');
  assert.equal(failure(rt, 'joinData', Object.assign({}, JOIN, { rightSheet: 'Empty' })), 'Sheet "Empty" has no header row.');
  assert.equal(failure(rt, 'joinData', Object.assign({}, JOIN, { rightColumns: ['Phone'] })), 'Choose at least one column to bring from "Customers".');
  assert.match(failure(rt, 'joinData', Object.assign({}, JOIN, { targetSheetName: 'customers' })), /one of the sheets being merged/);
  const runaway = { leftSheet: 'Many', leftKeyColumn: 'K', rightSheet: 'More', rightKeyColumn: 'K', joinType: 'inner', targetSheetName: 'Pairs' };
  const preview = ok(rt, 'previewJoin', runaway);
  assert.equal(preview.stats.truncated, true);
  assert.ok(preview.warnings.some(warning => /more than 50,000 rows, so it cannot be written/.test(warning)));
  assert.match(failure(rt, 'joinData', runaway), /^The join would produce more than 50,000 rows.*Nothing was written/);
  assert.equal(ok(rt, 'previewJoin', Object.assign({}, runaway, { duplicates: 'first' })).rowCount, 300, 'first match only stays one row per left row');
  assert.deepEqual(userSheets(rt), ['Orders', 'Customers', 'Empty', 'Many', 'More']);
});

test('consolidate sums, averages, counts, minimums and maximums per group across sheets', () => {
  const rt = runtime({
    Q1: [['Region', 'Product', 'Sales'], ['South', 'Tea', ''], ['', 'Tea', 0.2], ['North', 'Tea', 10], [' North ', 'Coffee', "'5.5"], ['a|b', 'c', '12abc']],
    Q2: [['Product', 'region', 'Sales'], ['Tea', 'North', 0.1], ['Coffee', 'South', 0.2], ['Coffee', 'a', 'n/a']],
  });
  assert.deepEqual(ok(rt, 'getCommonHeaders', ['Q1', 'Q2']).common, ['Region', 'Product', 'Sales']);
  const config = { sourceSheets: ['Q1', 'Q2'], groupColumns: ['Region'], numericColumns: ['Sales'], calculations: ['sum', 'average', 'count', 'min', 'max'], targetSheetName: 'Summary' };
  const preview = ok(rt, 'previewConsolidate', config);
  assert.ok(preview.warnings.includes('2 value(s) in the numeric columns are not numbers (text, dates or TRUE/FALSE) and were not counted.'), preview.warnings.join(' | '));
  ok(rt, 'consolidateData', config);
  assert.deepEqual(rt.values('Summary'), [
    ['Region', 'Rows', 'Sum of Sales', 'Average of Sales', 'Count of Sales', 'Minimum of Sales', 'Maximum of Sales'],
    ['a', 1, '', '', 0, '', ''],
    ['a|b', 1, '', '', 0, '', ''],
    ['North', 3, 15.6, 5.2, 3, 0.1, 10],
    ['South', 2, 0.2, 0.2, 1, 0.2, 0.2],
    ['', 1, 0.2, 0.2, 1, 0.2, 0.2],
  ]);

  ok(rt, 'consolidateData', { sourceSheets: ['Q1', 'Q2'], numericColumns: ['Sales'], includeAverages: true, targetSheetName: 'Total' });
  assert.deepEqual(rt.values('Total'), [['Rows', 'Sum of Sales', 'Average of Sales'], [8, 16, 3.2]], 'version 1.0 configs (sum + includeAverages) still work');
});

test('consolidate explains invalid choices', () => {
  const rt = runtime({ Q1: [['Region', 'Sales'], ['North', 1]], Q2: [['Region', 'Revenue'], ['South', 2]] });
  const base = { sourceSheets: ['Q1', 'Q2'], groupColumns: ['Region'], numericColumns: ['Sales'], calculations: ['sum'], targetSheetName: 'Summary' };
  assert.equal(failure(rt, 'consolidateData', base), 'Sheet "Q2" has no column "Sales". Every source sheet needs the chosen columns.');
  assert.equal(failure(rt, 'consolidateData', Object.assign({}, base, { sourceSheets: ['Q1'], calculations: [] })), 'Choose at least one calculation (sum, average, count, minimum or maximum).');
  assert.equal(failure(rt, 'consolidateData', Object.assign({}, base, { sourceSheets: ['Q1'], groupColumns: ['sales'] })), '"sales" cannot be both a group column and a numeric column.');
  assert.match(failure(rt, 'consolidateData', Object.assign({}, base, { groupColumns: [], numericColumns: [] })), /^Choose the columns to group by/);
  assert.deepEqual(userSheets(rt), ['Q1', 'Q2']);
});

test('import lists the sheets of a linked spreadsheet, copies values only and refuses when turned off', () => {
  const rt = runtime({ Sheet1: [['Notes']] });
  const other = addOtherSpreadsheet(rt, 'Supplier prices', { Prices: [['SKU', 'Price', 'Double'], ["'00042", 1.5, '=B2*2'], ["'=HYPERLINK(\"https://example.com\")", 4, '=B3*2']], Archive: [] });
  const info = ok(rt, 'inspectExternalSpreadsheet', other.url);
  assert.equal(info.name, 'Supplier prices');
  assert.deepEqual(info.sheets, [{ name: 'Prices', rows: 3, columns: 3 }, { name: 'Archive', rows: 0, columns: 0 }]);
  assert.deepEqual(other.opened, [other.id]);
  for (const link of [`https://docs.google.com/spreadsheets/u/1/d/${other.id}/edit?usp=sharing`, `https://drive.google.com/open?id=${other.id}`, other.id]) {
    assert.equal(ok(rt, 'inspectExternalSpreadsheet', link).name, 'Supplier prices', link);
  }

  const config = { externalSpreadsheetId: other.url, externalSheetName: 'Prices', targetSheetName: 'Supplier', includeHeaders: true, clearTarget: true };
  assert.equal(ok(rt, 'previewImport', config).rowCount, 2);
  const result = ok(rt, 'importFromExternalSpreadsheet', config);
  const expected = [['SKU', 'Price', 'Double'], ['00042', 1.5, 3], ['=HYPERLINK("https://example.com")', 4, 8]];
  assert.deepEqual(rt.values('Supplier'), expected);
  assert.deepEqual(rt.formulas('Supplier'), [], 'formulas become their results; text that looks like a formula stays text');
  assert.deepEqual([result.rowsImported, result.columnsImported, result.externalSpreadsheet], [2, 3, 'Supplier prices']);
  const again = ok(rt, 'importFromExternalSpreadsheet', Object.assign({}, config, { externalSpreadsheetId: other.id, clearTarget: false }));
  assert.deepEqual(rt.values('Supplier'), expected.concat(expected.slice(1)), 'adding below matches columns instead of repeating the header');
  assert.match(again.message, /from "Supplier prices" › "Prices" into "Supplier", below the rows already there\.$/);

  assert.match(failure(rt, 'inspectExternalSpreadsheet', 'my spreadsheet'), /^Paste the link of the spreadsheet/);
  assert.match(failure(rt, 'inspectExternalSpreadsheet', 'https://docs.google.com/spreadsheets/d/' + 'z'.repeat(44) + '/edit'), /^Could not open that spreadsheet\. Check the link/);
  assert.match(failure(rt, 'importFromExternalSpreadsheet', Object.assign({}, config, { externalSheetName: 'Missing', targetSheetName: 'New one' })), /has no sheet named "Missing"/);
  assert.equal(failure(rt, 'importFromExternalSpreadsheet', Object.assign({}, config, { externalSheetName: 'Archive', targetSheetName: 'New one' })), 'Sheet "Archive" of "Supplier prices" is empty.');
  assert.deepEqual(userSheets(rt), ['Sheet1', 'Supplier'], 'a failed import creates no sheet');

  ok(rt, 'saveMergeFlowSettings', { maxPreviewRows: 10, maxMergeHistory: 50, defaultIncludeHeaders: true, defaultClearTarget: true, enableCrossSpreadsheetMerge: false });
  assert.match(failure(rt, 'inspectExternalSpreadsheet', other.url), /turned off in Settings/);
  assert.match(failure(rt, 'importFromExternalSpreadsheet', config), /turned off in Settings/);
});

test('undo puts back exactly what a merge replaced: values, formulas, text, and no leftover rows', () => {
  const rt = runtime({
    Orders: ORDERS,
    Customers: CUSTOMERS,
    Report: [['Code', 'Total', 'When'], ["'00123", '=1+1', new Date('2026-01-15T00:00:00+09:00')], ['x', 5, '']],
  });
  const join = ok(rt, 'joinData', Object.assign({}, JOIN, { targetSheetName: 'Report' }));
  assert.match(rt.state.alerts[0].prompt, /The join writes 7 row\(s\) and 6 column\(s\) over this sheet:\n\n• Report — 3 rows/);
  assert.equal(rt.values('Report').length, 8);

  const list = ok(rt, 'getUndoHistory').snapshots;
  assert.equal(list[0].id, join.undoId);
  assert.match(list[0].createdText, /^\d{4}-\d\d-\d\d \d\d:\d\d$/);
  const undone = ok(rt, 'undoSnapshot', join.undoId);
  assert.match(undone.message, /^Restored 9 cell value\(s\) across 1 sheet\(s\)/);
  const report = rt.values('Report');
  assert.deepEqual(report.map(row => row.slice(0, 2)), [['Code', 'Total'], ['00123', 2], ['x', 5]]);
  assert.equal(report[1][2].toISOString(), '2026-01-14T15:00:00.000Z');
  assert.deepEqual(rt.formulas('Report'), [{ row: 2, col: 2, formula: '=1+1' }]);
  assert.equal(ok(rt, 'getUndoHistory').snapshots[0].restored, true);

  // A sheet the merge created is removed again; rows added below are removed again.
  const created = ok(rt, 'appendData', { sourceSheets: ['Orders'], targetSheetName: 'Fresh' });
  assert.match(ok(rt, 'undoSnapshot', created.undoId).message, /^Removed the sheet\(s\) the operation had created: Fresh\./);
  assert.equal(userSheets(rt).includes('Fresh'), false);
  const below = ok(rt, 'appendData', { sourceSheets: ['Customers'], targetSheetName: 'Report', clearTarget: false });
  assert.equal(rt.values('Report')[0].length, 7, 'the four columns of Customers were added to the header');
  ok(rt, 'undoSnapshot', below.undoId);
  assert.deepEqual(rt.values('Report').map(row => row.slice(0, 2)), [['Code', 'Total'], ['00123', 2], ['x', 5]]);
  assert.equal(rt.values('Report')[0].length, 3);
});

test('a declined confirmation writes nothing, and the menu undo asks first', () => {
  const rt = runtime({ Orders: ORDERS, Customers: CUSTOMERS, Report: [['keep me']] }, { uiResponses: { alert: text => (/Continue\?|Undo "/.test(text) ? 'NO' : 'OK') } });
  const cancelled = rt.callFromClient('joinData', Object.assign({}, JOIN, { targetSheetName: 'Report' }));
  assert.deepEqual([cancelled.success, cancelled.cancelled, cancelled.error], [false, true, 'Cancelled. No data was changed.']);
  assert.deepEqual(rt.values('Report'), [['keep me']]);
  assert.equal(history(rt).length, 0);

  rt.call('undoLastMergeFromMenu');
  assert.equal(rt.state.alerts.at(-1).prompt, 'There is no merge left to undo.');
  ok(rt, 'appendData', { sourceSheets: ['Orders'], targetSheetName: 'Copy' });
  rt.call('undoLastMergeFromMenu');
  assert.match(rt.state.alerts.at(-1).prompt, /^Undo "Append into sheet" on Copy \(\d{4}-\d\d-\d\d \d\d:\d\d\)\?/);
  assert.equal(userSheets(rt).includes('Copy'), true, 'declined: the merge stays');
  rt.env.uiResponses.alert = undefined;
  rt.call('undoLastMergeFromMenu');
  assert.match(rt.state.alerts.at(-1).prompt, /^Removed the sheet\(s\) the operation had created: Copy\./);
  assert.equal(userSheets(rt).includes('Copy'), false);
});

test('history keeps one small entry per merge, records failures, migrates version 1.0 and is pruned', () => {
  const rt = runtime({ Data: [['Name'], ['Ann']] });
  rt.state.properties.document.set('MF_mergeHistory', JSON.stringify([
    { timestamp: '2025-05-01T10:00:00.000Z', operation: 'APPEND', user: 'old@example.com', config: {}, results: { success: true, targetSheet: 'Merged', totalRowsAppended: 4, sourceSheets: [{}, {}] }, success: true },
    { timestamp: '2025-05-02T10:00:00.000Z', operation: 'JOIN', user: 'old@example.com', config: {}, results: { success: false, error: 'Source sheets not found' }, success: false },
  ]));
  assert.deepEqual(history(rt).map(entry => [entry.at, entry.operation, entry.success, entry.summary]), [
    ['2025-05-02 19:00', 'JOIN', false, 'Source sheets not found'],
    ['2025-05-01 19:00', 'APPEND', true, 'Appended 4 row(s) from 2 sheet(s).'],
  ]);
  assert.equal(rt.state.properties.document.has('MF_mergeHistory'), false);

  rt.eval("mergeFlowWriteResult_ = function () { throw new Error('Service Spreadsheets timed out'); };");
  assert.equal(failure(rt, 'appendData', { sourceSheets: ['Data'], targetSheetName: 'Broken' }), 'Service Spreadsheets timed out');
  assert.deepEqual([history(rt)[0].operation, history(rt)[0].success, history(rt)[0].summary], ['APPEND', false, 'Service Spreadsheets timed out']);
  rt.eval('delete globalThis.mergeFlowWriteResult_;');

  ok(rt, 'saveMergeFlowSettings', { maxPreviewRows: 10, maxMergeHistory: 10, defaultIncludeHeaders: true, defaultClearTarget: true, enableCrossSpreadsheetMerge: true });
  const fresh = runtime({ Data: [['Name'], ['Ann']] });
  ok(fresh, 'saveMergeFlowSettings', { maxPreviewRows: 10, maxMergeHistory: 10, defaultIncludeHeaders: true, defaultClearTarget: true, enableCrossSpreadsheetMerge: true });
  for (let i = 1; i <= 12; i++) ok(fresh, 'appendData', { sourceSheets: ['Data'], targetSheetName: `Copy ${i}` });
  const entries = history(fresh);
  assert.equal(entries.length, 10);
  assert.deepEqual([entries[0].target, entries[9].target], ['Copy 12', 'Copy 3']);
  assert.ok([...fresh.state.properties.document.values()].every(value => value.length < 1000), 'every property stays far below the 9 KB limit');
  assert.deepEqual(ok(fresh, 'clearMergeHistory').history, []);
  assert.deepEqual(history(fresh), []);
});

test('settings are validated, used by the sidebar and tolerate values saved by version 1.0', () => {
  const rt = runtime({ Sheet1: [['Name', ''], ['a', 1]] });
  assert.deepEqual(rt.callFromClient('getMergeFlowSettings'), { maxPreviewRows: 10, defaultIncludeHeaders: true, defaultClearTarget: true, enableCrossSpreadsheetMerge: true, maxMergeHistory: 50 });
  rt.state.properties.document.set('MF_settings', JSON.stringify({ maxPreviewRows: null, defaultIncludeHeaders: false, defaultClearTarget: true, enableCrossSpreadsheetMerge: true, maxMergeHistory: 500 }));
  assert.deepEqual(rt.callFromClient('getMergeFlowSettings'), { maxPreviewRows: 10, defaultIncludeHeaders: false, defaultClearTarget: true, enableCrossSpreadsheetMerge: true, maxMergeHistory: 100 });

  const valid = { maxPreviewRows: 20, maxMergeHistory: 30, defaultIncludeHeaders: false, defaultClearTarget: false, enableCrossSpreadsheetMerge: true };
  assert.equal(failure(rt, 'saveMergeFlowSettings', Object.assign({}, valid, { maxPreviewRows: 4 })), 'Max preview rows must be a whole number from 5 to 100.');
  assert.equal(failure(rt, 'saveMergeFlowSettings', Object.assign({}, valid, { maxPreviewRows: 'ten' })), 'Max preview rows must be a whole number from 5 to 100.');
  assert.equal(failure(rt, 'saveMergeFlowSettings', Object.assign({}, valid, { maxMergeHistory: 500 })), 'Max merge history must be a whole number from 10 to 100.');
  assert.deepEqual(ok(rt, 'saveMergeFlowSettings', valid).settings, valid);
  assert.deepEqual(JSON.parse(rt.state.properties.document.get('MF_settings')), valid);

  // The sheet lists hide MergeFlow's own undo sheet; blank headers get the names the merges use.
  ok(rt, 'appendData', { sourceSheets: ['Sheet1'], targetSheetName: 'Copy' });
  assert.deepEqual(ok(rt, 'getAvailableSheets').sheets.map(sheet => sheet.name), ['Sheet1', 'Copy']);
  assert.deepEqual(ok(rt, 'getSheetHeaders', 'Sheet1').headers.map(header => header.name), ['Name', 'Column B']);
  assert.equal(ok(rt, 'getJoinOptions').conflictRules.length, 5);
});

test('column names: blank and repeated names are made unique and columns past Z get their letters', () => {
  const header = Array.from({ length: 30 }, (_, i) => (i < 2 ? 'Name' : i === 27 ? '' : `C${i}`));
  const rt = runtime({ Wide: [header, header.map((_, i) => i)] });
  const names = ok(rt, 'getSheetHeaders', 'Wide').headers;
  assert.deepEqual(names.slice(0, 2).map(h => h.name), ['Name', 'Name (2)']);
  assert.deepEqual([names[26].column, names[27].column, names[27].name, names[29].column], ['AA', 'AB', 'Column AB', 'AD']);
  ok(rt, 'appendData', { sourceSheets: ['Wide'], targetSheetName: 'Copy' });
  assert.deepEqual(rt.values('Copy')[0].slice(0, 2).concat(rt.values('Copy')[0][27]), ['Name', 'Name (2)', 'Column AB']);
  assert.equal(rt.values('Copy')[1][29], 29);
});

test('join and consolidate replace the whole result sheet even when "add below" was meant for append; "whichever is filled in" fills blanks', () => {
  const rows = Array.from({ length: 12 }, (_, i) => [`old ${i}`, i, 'x', 'y']);
  const orders = ORDERS.concat([['O-6', 'c-002', '', 9]]);
  const rt = runtime({ Orders: orders, Customers: CUSTOMERS, Report: [['A', 'B', 'C', 'D']].concat(rows), Sales: [['Region', 'Amount'], ['N', 1], ['N', 2]] });
  ok(rt, 'joinData', Object.assign({}, JOIN, { targetSheetName: 'Report', clearTarget: false, duplicates: 'first' }));
  const report = rt.values('Report');
  assert.equal(report.length, 7, 'header + 6 joined rows; none of the 13 old rows is left below');
  assert.equal(report.some(row => String(row[0]).startsWith('old')), false);
  ok(rt, 'consolidateData', { sourceSheets: ['Sales'], groupColumns: ['Region'], numericColumns: ['Amount'], calculations: ['sum'], targetSheetName: 'Report', clearTarget: false });
  assert.deepEqual(rt.values('Report'), [['Region', 'Rows', 'Sum of Amount'], ['N', 2, 3]]);

  const preview = ok(rt, 'previewJoin', Object.assign({}, JOIN, { conflictRule: 'nonEmpty', duplicates: 'first', rightColumns: ['Name'], joinType: 'inner' }));
  const byOrder = Object.fromEntries(preview.sample.map(row => [row[0], row[2]]));
  assert.deepEqual([byOrder['O-1'], byOrder['O-5'], byOrder['O-6']], ['Order one', 'Order five', 'Globex'], 'both filled: left wins; left blank: the right value fills it');
});

test('the hidden undo sheet stores sheet names as text, so numeric or formula-like names can be undone', () => {
  const rt = runtime({ Data: [['x'], [1]] });
  for (const name of ['007', '=1+1', 'TRUE', "'quoted"]) {
    const result = ok(rt, 'appendData', { sourceSheets: ['Data'], targetSheetName: name });
    assert.equal(userSheets(rt).includes(name), true, name);
    assert.deepEqual(rt.formulas(UNDO_SHEET), [], `no formula in the undo sheet for ${name}`);
    assert.equal(ok(rt, 'getUndoHistory').snapshots[0].sheets[0], name);
    assert.match(ok(rt, 'undoSnapshot', result.undoId).message, /^Removed the sheet\(s\) the operation had created/);
    assert.equal(userSheets(rt).includes(name), false, `${name} is removed again`);
  }
});

test('undo list, undo of the last merge, clearing the undo points (asks first) and the scope helpers', () => {
  const rt = runtime({ Data: [['x'], [1]], Empty: [] }, { uiResponses: { alert: 'NO' } });
  assert.deepEqual(ok(rt, 'getUndoHistory').snapshots, []);
  assert.equal(failure(rt, 'undoLastOperation'), 'There is nothing left to undo.');
  rt.env.uiResponses.alert = 'YES';
  ok(rt, 'appendData', { sourceSheets: ['Data'], targetSheetName: 'One' });
  ok(rt, 'appendData', { sourceSheets: ['Data'], targetSheetName: 'Two' });
  assert.deepEqual(ok(rt, 'getUndoHistory').snapshots.map(s => s.sheets[0]), ['Two', 'One']);
  assert.match(ok(rt, 'undoLastOperation').message, /Two/);
  assert.equal(userSheets(rt).includes('Two'), false);
  assert.equal(ok(rt, 'getUndoHistory').snapshots[0].restored, true);

  rt.env.uiResponses.alert = 'NO';
  assert.equal(failure(rt, 'clearUndoHistory'), 'Cancelled. No data was changed.');
  assert.equal(ok(rt, 'getUndoHistory').snapshots.length, 2);
  rt.env.uiResponses.alert = 'YES';
  assert.equal(ok(rt, 'clearUndoHistory').message, 'Undo history cleared.');
  assert.deepEqual(ok(rt, 'getUndoHistory').snapshots, []);
  assert.equal(failure(rt, 'undoLastOperation'), 'There is nothing left to undo.');

  rt.select('Data!A1:A2');
  const scope = ok(rt, 'getScopeOptions');
  assert.deepEqual(scope.sheets.map(s => [s.name, s.rows, s.columns]), [['Data', 2, 1], ['Empty', 0, 0], ['One', 2, 1]]);
  assert.equal(scope.selection.a1, 'A1:A2');
  assert.deepEqual(ok(rt, 'describeScope', { mode: 'sheet', sheetName: 'Data' }).cellCount, 2);
  assert.equal(ok(rt, 'describeScope', { mode: 'allSheets' }).sheetCount, 2);
  assert.equal(failure(rt, 'describeScope', { mode: 'sheet', sheetName: 'Empty' }), 'Sheet "Empty" is empty.');
});
