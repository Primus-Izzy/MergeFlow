// Browser flows for MergeFlow in headless Chromium with google.script.run wired to the real server
// code: pick sheets, preview, run, undo, join types and conflict rules, consolidate, import, history,
// Settings and Help. The generic ui.test.mjs only clicks through sample data.
//
// Requires Playwright with Chromium: npx playwright install chromium
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { fileURLToPath } from 'node:url';
import { createAddonRuntime } from '../tools/gas-mock/index.mjs';
import { loadPlaywright } from '../tools/ui-harness.mjs';

const SRC = fileURLToPath(new URL('../src/', import.meta.url));
const pw = loadPlaywright();
const UNDO_SHEET = '__MergeFlow_Undo';
const EVIL = '<img src=x onerror="window.__pwned=1">';

const NORTH = [['Order ID', 'Customer', 'Amount'], ["'00123", 'Acme <b>Corp</b>', 120], ['A-7', 'Globex', 0]];
const SOUTH = [['amount', 'Order ID', 'Region'], [55, 'B-1', 'South'], [0, 'B-2', 'South']];
const CUSTOMERS = [['ID', 'Name', 'Active'], ['Acme <b>Corp</b>', 'Acme Inc', true], ['Globex', 'Globex Ltd', false]];

function runtime(sheets, options = {}) {
  return createAddonRuntime(SRC, { timeZone: 'Asia/Tokyo', user: { email: 'analyst@example.com' }, uiResponses: { alert: 'YES' }, spreadsheet: { name: 'Flows', sheets }, ...options });
}

async function openUi(browser, rt, ui, { viewport = { width: 300, height: 1600 }, beforeCall = null } = {}) {
  const page = await browser.newPage({ viewport });
  const errors = [];
  const host = [];
  page.on('pageerror', e => errors.push(`page error: ${e.message}`));
  page.on('console', m => m.type() === 'error' && errors.push(`console.error: ${m.text()}`));
  page.on('dialog', d => {
    errors.push(`unexpected browser dialog: ${d.message()}`);
    d.dismiss();
  });
  let inflight = 0;
  await page.exposeBinding('__gasCall', async (_source, name, argsJson) => {
    inflight++;
    try {
      if (beforeCall) await beforeCall(name);
      const value = rt.callFromClient(name, ...JSON.parse(argsJson));
      for (const p of rt.state.clientProblems.splice(0)) errors.push(`unsendable: ${p.problems.join('; ')}`);
      return JSON.stringify({ ok: true, value: value === undefined ? null : value });
    } catch (e) {
      if (/TypeError|ReferenceError|is not a function|is not defined/.test(`${e.name} ${e.message}`)) errors.push(`server bug: ${name}: ${e.message}`);
      return JSON.stringify({ ok: false, error: e.message });
    } finally {
      inflight--;
    }
  });
  await page.exposeBinding('__gasHost', async (_source, action) => {
    host.push(action);
  });
  const names = JSON.stringify(rt.functionNames().filter(n => !n.endsWith('_')));
  const bridge = `<script>(function () {
    function runner(onOk, onFail) {
      var r = { withSuccessHandler: function (f) { return runner(f, onFail); }, withFailureHandler: function (f) { return runner(onOk, f); } };
      ${names}.forEach(function (n) {
        r[n] = function () {
          window.__gasCall(n, JSON.stringify([].slice.call(arguments))).then(function (raw) {
            var res = JSON.parse(raw);
            setTimeout(function () { if (res.ok) { if (onOk) onOk(res.value); } else if (onFail) { onFail(new Error(res.error)); } }, 0);
          });
        };
      });
      return r;
    }
    window.google = { script: { run: runner(null, null), host: { close: function () { window.__gasHost('close'); } } } };
  })();</script>`;
  await page.setContent(ui.html.replace(/<head[^>]*>/i, m => m + bridge), { waitUntil: 'load' });
  const settle = async () => {
    await page.waitForTimeout(150);
    for (let i = 0; i < 200 && inflight > 0; i++) await page.waitForTimeout(50);
    await page.waitForTimeout(250);
  };
  await settle();
  return { page, errors, host, settle };
}

const userSheets = rt => rt.sheetNames().filter(name => name !== UNDO_SHEET);

test('Append: sheets are escaped and ordered, the preview writes nothing, running replaces after asking and can be undone', { skip: !pw && 'playwright is not installed', timeout: 180000 }, async () => {
  const rt = runtime({ North: NORTH, South: SOUTH, [EVIL]: [['x'], ['y']] });
  rt.call('showAppendDialog');
  const browser = await pw.chromium.launch();
  try {
    const { page, errors, settle } = await openUi(browser, rt, rt.lastUi());
    assert.equal(await page.evaluate(() => window.__pwned), undefined, 'a sheet named like an <img onerror> tag ran no script');
    assert.equal(await page.locator('#append-source-sheets .sheet-name', { hasText: EVIL }).count(), 1, 'the sheet name is shown as text');
    assert.equal(await page.evaluate(() => document.documentElement.scrollWidth <= 300), true, 'no horizontal scrolling at 300 px');

    // Nothing chosen yet
    await page.click('#append-preview-btn');
    assert.match(await page.textContent('#status-message'), /Choose the source sheets first/);

    await page.locator('#append-source-sheets .sheet-item', { hasText: 'North' }).click();
    await page.locator('#append-source-sheets .sheet-item', { hasText: 'South' }).click();
    assert.match(await page.textContent('#append-source-sheets'), /1\. North[\s\S]*2\. South/, 'the order of picking is shown');
    await page.check('#append-add-source-column');
    await page.fill('#append-target-sheet', 'All orders');

    await page.click('#append-preview-btn');
    await settle();
    const preview = await page.textContent('#append-preview-content');
    assert.match(preview, /Order ID {2}\| {2}Customer {2}\| {2}Amount {2}\| {2}Region {2}\| {2}Source Sheet/);
    assert.match(preview, /Acme <b>Corp<\/b>/, 'cell text is shown as text');
    assert.match(preview, /Preview only\. Nothing has been written\./);
    assert.equal(await page.locator('#append-preview-content b').count(), 0);
    assert.equal(userSheets(rt).includes('All orders'), false);

    // Changing an option hides a stale preview
    await page.uncheck('#append-skip-empty');
    assert.equal(await page.isVisible('#append-preview'), false);
    await page.check('#append-skip-empty');

    await page.click('#append-execute-btn');
    await settle();
    assert.match(await page.textContent('#merge-summary-content'), /Rows Added: 4/);
    assert.equal(rt.values('All orders').length, 5);
    assert.equal(rt.values('All orders')[1][0], '00123', 'text that looks like a number keeps its zeros');
    assert.equal(rt.state.alerts.length, 0, 'a new sheet is written without asking');

    // Running again replaces a sheet that holds data, after asking
    await page.click('#append-execute-btn');
    await settle();
    assert.equal(rt.state.alerts.length, 1);
    assert.match(rt.state.alerts[0].prompt, /All orders — 5 rows/);
    assert.equal(rt.values('All orders').length, 5);

    // Undo: the first click only arms the button
    await page.click('#merge-summary-content [data-snapshot]');
    assert.equal(userSheets(rt).includes('All orders'), true);
    await page.click('#merge-summary-content [data-snapshot]');
    await settle();
    assert.equal(rt.values('All orders').length, 5, 'the second merge is undone, the first one remains');
    assert.deepEqual(errors, []);
  } finally {
    await browser.close();
  }
});

test('Append: an error stays until dismissed, a second click while working does nothing, and the button explains the wait', { skip: !pw && 'playwright is not installed', timeout: 180000 }, async () => {
  const rt = runtime({ North: NORTH, Empty: [] });
  rt.call('showAppendDialog');
  const browser = await pw.chromium.launch();
  try {
    let hold = false;
    const { page, errors, settle } = await openUi(browser, rt, rt.lastUi(), { beforeCall: async name => { if (hold && name === 'appendData') await new Promise(resolve => setTimeout(resolve, 800)); } });
    await page.locator('#append-source-sheets .sheet-item', { hasText: 'Empty' }).click();
    await page.fill('#append-target-sheet', 'Out');
    await page.click('#append-execute-btn');
    await settle();
    assert.match(await page.textContent('#status-message'), /Append failed: None of the selected source sheets hold any data/);
    await page.waitForTimeout(6000);
    assert.match(await page.textContent('#status-message'), /Append failed/, 'errors do not fade away');
    await page.click('#status-message .message-close');
    assert.equal((await page.textContent('#status-message')).trim(), '');
    assert.equal(userSheets(rt).includes('Out'), false, 'a failed merge creates no sheet');

    await page.locator('#append-source-sheets .sheet-item', { hasText: 'Empty' }).click();
    await page.locator('#append-source-sheets .sheet-item', { hasText: 'North' }).click();
    hold = true;
    await page.click('#append-execute-btn');
    assert.equal(await page.isDisabled('#append-execute-btn'), true, 'the button is disabled while the merge runs');
    assert.equal(await page.textContent('#append-execute-btn'), 'Working...');
    await settle();
    assert.equal(await page.textContent('#append-execute-btn'), 'Execute Append');
    assert.equal(rt.values('Out').length, 3);
    assert.equal(await page.locator('.progress-bar').count(), 0, 'no simulated progress bar');
    assert.deepEqual(errors, []);
  } finally {
    await browser.close();
  }
});

test('Join: choose sheets and keys, columns to bring, join type and conflict rule, preview as text, then run', { skip: !pw && 'playwright is not installed', timeout: 180000 }, async () => {
  const rt = runtime({ Orders: NORTH, Customers: CUSTOMERS });
  rt.call('showJoinDialog');
  const browser = await pw.chromium.launch();
  try {
    const { page, errors, settle } = await openUi(browser, rt, rt.lastUi());
    assert.equal(await page.evaluate(() => document.documentElement.scrollWidth <= 300), true, 'no horizontal scrolling at 300 px');
    await page.click('#join-preview-btn');
    assert.match(await page.textContent('#status-message'), /Choose both sheets and both key columns first/);

    await page.selectOption('#join-left-sheet', 'Orders');
    await settle();
    await page.selectOption('#join-left-key', 'Customer');
    await page.selectOption('#join-right-sheet', 'Customers');
    await settle();
    await page.selectOption('#join-right-key', 'ID');
    const chips = await page.$$eval('#join-right-columns .column-item', els => els.map(el => el.textContent));
    assert.deepEqual(chips, ['Name', 'Active'], 'the key column is not offered');
    await page.fill('#join-target-sheet', 'Orders + customers');

    // No column chosen
    await page.click('#join-right-columns .column-item:has-text("Name")');
    await page.click('#join-right-columns .column-item:has-text("Active")');
    await page.click('#join-execute-btn');
    assert.match(await page.textContent('#status-message'), /Choose at least one column to bring from the right sheet/);
    await page.click('#join-right-columns .column-item:has-text("Name")');

    assert.equal(await page.isDisabled('#join-duplicates'), false);
    await page.click('.join-type-option[data-join="full"]');
    assert.equal(await page.isDisabled('#join-duplicates'), true, 'right and full joins always keep every right row');
    await page.click('.join-type-option[data-join="inner"]');
    assert.equal(await page.isDisabled('#join-duplicates'), false);
    assert.equal(await page.isVisible('#mf-separator-field'), false);
    await page.selectOption('#mf-conflict-rule', 'concat');
    assert.equal(await page.isVisible('#mf-separator-field'), true);
    await page.fill('#mf-conflict-separator', ' / ');

    await page.click('#join-preview-btn');
    await settle();
    const preview = await page.textContent('#join-preview-content');
    assert.match(preview, /Join type\s*inner/);
    assert.match(preview, /Matched pairs\s*2/);
    assert.match(preview, /Order ID {2}\| {2}Customer {2}\| {2}Amount {2}\| {2}Name/);
    assert.equal(await page.locator('#join-preview-content b').count(), 0, 'values stay text');
    assert.equal(userSheets(rt).includes('Orders + customers'), false);

    await page.click('#join-execute-btn');
    await settle();
    assert.match(await page.textContent('#merge-summary-content'), /Join Type: INNER/);
    assert.deepEqual(rt.values('Orders + customers').map(row => row.slice(0, 4)), [
      ['Order ID', 'Customer', 'Amount', 'Name'],
      ['00123', 'Acme <b>Corp</b>', 120, 'Acme Inc'],
      ['A-7', 'Globex', 0, 'Globex Ltd'],
    ], 'matched on the key, zero kept');
    assert.deepEqual(errors, []);
  } finally {
    await browser.close();
  }
});

test('Consolidate: only the columns every sheet has are offered; sums and averages are written with a Rows column', { skip: !pw && 'playwright is not installed', timeout: 180000 }, async () => {
  const rt = runtime({
    Q1: [['Region', 'Sales'], ['North', 10], ['South', 5], ['North', 'n/a']],
    Q2: [['Region', 'Sales', 'Extra'], ['North', 2.5, 'x'], ['South', 0, 'y']],
  });
  rt.call('showConsolidateDialog');
  const browser = await pw.chromium.launch();
  try {
    const { page, errors, settle } = await openUi(browser, rt, rt.lastUi());
    await page.click('#consolidate-preview-btn');
    assert.match(await page.textContent('#status-message'), /Choose the source sheets first/);
    await page.locator('#consolidate-source-sheets .sheet-item', { hasText: 'Q1' }).click();
    await page.locator('#consolidate-source-sheets .sheet-item', { hasText: 'Q2' }).click();
    await settle();
    assert.deepEqual(await page.$$eval('#consolidate-group-columns .column-item', els => els.map(el => el.textContent)), ['Region', 'Sales'], '"Extra" is only on one sheet');
    await page.click('#consolidate-group-columns .column-item:has-text("Region")');
    await page.click('#consolidate-numeric-columns .column-item:has-text("Sales")');
    await page.check('input[name="calc"][value="average"]');
    await page.fill('#consolidate-target-sheet', 'Totals');
    await page.click('#consolidate-preview-btn');
    await settle();
    const preview = await page.textContent('#consolidate-preview-content');
    assert.match(preview, /1 value\(s\) in the numeric columns are not numbers/);
    assert.match(preview, /Region {2}\| {2}Rows {2}\| {2}Sum of Sales {2}\| {2}Average of Sales/);
    await page.click('#consolidate-execute-btn');
    await settle();
    assert.deepEqual(rt.values('Totals'), [['Region', 'Rows', 'Sum of Sales', 'Average of Sales'], ['North', 3, 12.5, 6.25], ['South', 2, 5, 2.5]]);
    assert.deepEqual(errors, []);
  } finally {
    await browser.close();
  }
});

test('Import: a bad link is explained, sheets load from a link, values are previewed and imported', { skip: !pw && 'playwright is not installed', timeout: 180000 }, async () => {
  const rt = runtime({ Sheet1: [['Notes']] });
  const mockId = rt.eval(`(() => {
    const ss = SpreadsheetApp.create('Supplier prices');
    const sheet = ss.getSheets()[0].setName('Prices');
    sheet.getRange(1, 1, 3, 2).setValues([['SKU', 'Price'], ["'00042", 1.5], ['=B2*2', 4]]);
    return ss.getId();
  })()`);
  const realisticId = '1MergeFlowFlowTest'.padEnd(44, 'x');
  const realApp = rt.context.SpreadsheetApp;
  rt.context.SpreadsheetApp = new Proxy(realApp, { get: (target, key) => (key === 'openById' ? id => target.openById(id === realisticId ? mockId : id) : target[key]) });
  rt.call('showImportDialog');
  const browser = await pw.chromium.launch();
  try {
    const { page, errors, settle } = await openUi(browser, rt, rt.lastUi());
    await page.click('#import-load-btn');
    assert.match(await page.textContent('#status-message'), /Paste the link or ID of the other spreadsheet first/);
    await page.fill('#external-spreadsheet-id', 'not a link');
    await page.click('#import-load-btn');
    await settle();
    assert.match(await page.textContent('#status-message'), /Paste the link of the spreadsheet/);
    assert.equal(await page.isDisabled('#import-load-btn'), false, 'Load sheets can be clicked again');

    await page.fill('#external-spreadsheet-id', `https://docs.google.com/spreadsheets/d/${realisticId}/edit#gid=0`);
    await page.click('#import-load-btn');
    await settle();
    assert.match(await page.textContent('#status-message'), /Found 1 sheet\(s\) in "Supplier prices"/);
    assert.equal(await page.inputValue('#import-target-sheet'), 'Supplier prices');
    await page.selectOption('#external-sheet-name', 'Prices');
    await page.fill('#import-target-sheet', 'Supplier');
    await page.click('#import-preview-btn');
    await settle();
    assert.match(await page.textContent('#import-preview-content'), /formulas become their results/);
    assert.equal(userSheets(rt).includes('Supplier'), false);
    await page.click('#import-execute-btn');
    await settle();
    assert.deepEqual(rt.values('Supplier'), [['SKU', 'Price'], ['00042', 1.5], [3, 4]], 'values only: the formula became its result');
    assert.match(await page.textContent('#merge-summary-content'), /Rows Imported: 2/);
    assert.deepEqual(errors, []);
  } finally {
    await browser.close();
  }
});

test('History tab lists undo points and merges; clearing needs a second click; Settings and Help work', { skip: !pw && 'playwright is not installed', timeout: 180000 }, async () => {
  const rt = runtime({ North: NORTH, South: SOUTH });
  for (const name of ['One', 'Two']) rt.callFromClient('appendData', { sourceSheets: ['North'], targetSheetName: name });
  rt.call('showSidebar');
  const browser = await pw.chromium.launch();
  try {
    const { page, errors, settle } = await openUi(browser, rt, rt.lastUi());
    await page.click('.tab[data-tab="history"]');
    await settle();
    assert.equal(await page.locator('#mf-undo-list .mf-row').count(), 2);
    assert.equal(await page.locator('#merge-history .history-item').count(), 2);
    assert.match(await page.textContent('#merge-history'), /APPEND[\s\S]*analyst@example\.com/);
    // Undo from the list: newest first
    await page.click('#mf-undo-list [data-snapshot]');
    await page.click('#mf-undo-list [data-snapshot]');
    await settle();
    assert.equal(userSheets(rt).includes('Two'), false, 'the newest merge was undone');
    assert.equal(userSheets(rt).includes('One'), true);
    assert.match(await page.textContent('#mf-undo-status'), /Removed the sheet\(s\) the operation had created: Two/);
    await page.click('#clear-history-btn');
    assert.equal(await page.locator('#merge-history .history-item').count(), 2, 'the first click only arms the button');
    await page.click('#clear-history-btn');
    await settle();
    assert.match(await page.textContent('#merge-history'), /No merge operations yet/);
    assert.deepEqual(errors, []);

    // Settings dialog
    rt.call('showSettings');
    const settingsUi = await openUi(browser, rt, rt.lastUi(), { viewport: { width: 460, height: 600 } });
    const s = settingsUi.page;
    assert.equal(await s.inputValue('#max-preview-rows'), '10');
    await s.fill('#max-preview-rows', '3');
    await s.click('#save-btn');
    await settingsUi.settle();
    assert.match(await s.textContent('#status-message'), /Max preview rows must be a whole number from 5 to 100/);
    await s.fill('#max-preview-rows', '25');
    await s.uncheck('#default-clear-target');
    await s.click('#save-btn');
    await settingsUi.settle();
    assert.match(await s.textContent('#status-message'), /Settings saved successfully/);
    assert.equal(rt.callFromClient('getMergeFlowSettings').maxPreviewRows, 25);
    assert.equal(rt.callFromClient('getMergeFlowSettings').defaultClearTarget, false);
    assert.deepEqual(settingsUi.errors, []);

    // Help dialog
    rt.call('showHelp');
    const helpUi = await openUi(browser, rt, rt.lastUi(), { viewport: { width: 640, height: 560 } });
    assert.match(await helpUi.page.textContent('body'), /MergeFlow 1\.1\.0/);
    assert.deepEqual(helpUi.errors, []);
  } finally {
    await browser.close();
  }
});
