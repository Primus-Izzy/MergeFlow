/**
 * DataOps — the shared scope / preview / undo layer for the data and cleaning
 * add-ons (CleanSheet, DataCleanse, DataWrangler, FuzzyMerge, MergeFlow,
 * RegexFlow).
 *
 * Three things every one of them needed and none of them had:
 *
 *  1. A target that can be the current selection, one sheet, or every sheet,
 *     resolved in one place so each feature does not reinvent it.
 *  2. Preview: a feature computes what it WOULD write and hands it back before
 *     anything is committed.
 *  3. Undo: the values a destructive step is about to overwrite are copied into
 *     a hidden snapshot sheet first, and can be written back on request.
 *
 * The snapshot sheet holds JSON, split across as many cells as it takes (a cell
 * caps at 50,000 characters, so chunks are 40,000). Reads and writes are whole
 * blocks — never a cell at a time.
 *
 * What undo does NOT restore is stated plainly rather than implied: formatting,
 * notes, data validation and conditional formatting are untouched by a snapshot,
 * so an undo restores VALUES. Operations that only add columns or sheets are
 * undone by removing exactly what they added, which is exact.
 */

// Hidden sheet the snapshots live in.
var DATAOPS_UNDO_SHEET = '__MergeFlow_Undo';
var DATAOPS_UNDO_HEADERS = [
  'Snapshot ID', 'Label', 'Created', 'Kind', 'Sheet', 'Row', 'Column',
  'Rows', 'Columns', 'Chunk', 'Chunks', 'Payload', 'Restored'
];
var DATAOPS_COL_ID = 1;
var DATAOPS_COL_LABEL = 2;
var DATAOPS_COL_CREATED = 3;
var DATAOPS_COL_KIND = 4;
var DATAOPS_COL_SHEET = 5;
var DATAOPS_COL_ROW = 6;
var DATAOPS_COL_COLUMN = 7;
var DATAOPS_COL_ROWS = 8;
var DATAOPS_COL_COLUMNS = 9;
var DATAOPS_COL_CHUNK = 10;
var DATAOPS_COL_CHUNKS = 11;
var DATAOPS_COL_PAYLOAD = 12;
var DATAOPS_COL_RESTORED = 13;

// How many snapshots to keep before the oldest are dropped.
var DATAOPS_MAX_SNAPSHOTS = 10;
// Characters per payload cell. Google Sheets caps a cell at 50,000.
var DATAOPS_CHUNK_CHARS = 40000;
// A snapshot larger than this is refused rather than half-written.
var DATAOPS_MAX_SNAPSHOT_CHARS = 1200000;
// Sheets the add-on owns; never a target for cleaning, never counted as data.
var DATAOPS_INTERNAL_SHEETS = [];

/* ------------------------------------------------------------------ scope */

/**
 * True for a sheet this add-on manages itself.
 */
function dataOpsIsInternalSheet_(name) {
  var sheetName = String(name || '');
  if (sheetName.indexOf('__') === 0) return true;
  for (var i = 0; i < DATAOPS_INTERNAL_SHEETS.length; i++) {
    if (DATAOPS_INTERNAL_SHEETS[i] === sheetName) return true;
  }
  return false;
}

/**
 * Resolves a scope description into the ranges an operation should touch.
 *
 * scope.mode is one of:
 *   'selection'  the range the user has highlighted
 *   'range'      an explicit A1 range on scope.sheetName (or the active sheet)
 *   'sheet'      the whole used area of scope.sheetName (or the active sheet)
 *   'allSheets'  the used area of every visible, non-internal sheet
 *
 * Returns [{ sheet, range, sheetName, a1, rows, columns }].
 */
function dataOpsTargets_(scope) {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var mode = (scope && scope.mode) || 'sheet';
  var targets = [];
  var i;

  if (mode === 'selection') {
    var activeSheet = SpreadsheetApp.getActiveSheet();
    var selected = activeSheet.getActiveRange();
    if (!selected) {
      throw new Error('Select the cells you want to work on first.');
    }
    targets.push(dataOpsDescribeTarget_(activeSheet, selected));

  } else if (mode === 'range') {
    var namedSheet = scope && scope.sheetName
      ? spreadsheet.getSheetByName(scope.sheetName)
      : SpreadsheetApp.getActiveSheet();
    if (!namedSheet) {
      throw new Error('Sheet not found: ' + scope.sheetName);
    }
    if (!scope || !scope.a1) {
      throw new Error('An A1 range is required for this scope.');
    }
    targets.push(dataOpsDescribeTarget_(namedSheet, namedSheet.getRange(scope.a1)));

  } else if (mode === 'allSheets') {
    var sheets = spreadsheet.getSheets();
    for (i = 0; i < sheets.length; i++) {
      var candidate = sheets[i];
      if (dataOpsIsInternalSheet_(candidate.getName())) continue;
      if (scope && scope.skipHidden && candidate.isSheetHidden()) continue;
      if (candidate.getLastRow() === 0 || candidate.getLastColumn() === 0) continue;
      targets.push(dataOpsDescribeTarget_(candidate, candidate.getDataRange()));
    }
    if (targets.length === 0) {
      throw new Error('No sheet in this spreadsheet holds any data.');
    }

  } else {
    var sheet = scope && scope.sheetName
      ? spreadsheet.getSheetByName(scope.sheetName)
      : SpreadsheetApp.getActiveSheet();
    if (!sheet) {
      throw new Error('Sheet not found: ' + scope.sheetName);
    }
    if (sheet.getLastRow() === 0 || sheet.getLastColumn() === 0) {
      throw new Error('Sheet "' + sheet.getName() + '" is empty.');
    }
    targets.push(dataOpsDescribeTarget_(sheet, sheet.getDataRange()));
  }

  return targets;
}

function dataOpsDescribeTarget_(sheet, range) {
  return {
    sheet: sheet,
    range: range,
    sheetName: sheet.getName(),
    a1: range.getA1Notation(),
    rows: range.getNumRows(),
    columns: range.getNumColumns()
  };
}

/**
 * Sheets the sidebar can offer as a scope, plus what is selected right now.
 * Zero-argument and never throws, so it is safe to call on sidebar load.
 */
function getScopeOptions() {
  try {
    var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    var sheets = spreadsheet.getSheets();
    var list = [];
    for (var i = 0; i < sheets.length; i++) {
      var sheet = sheets[i];
      if (dataOpsIsInternalSheet_(sheet.getName())) continue;
      list.push({
        name: sheet.getName(),
        rows: Math.max(0, sheet.getLastRow()),
        columns: Math.max(0, sheet.getLastColumn()),
        hidden: sheet.isSheetHidden()
      });
    }

    var selection = null;
    try {
      var activeSheet = SpreadsheetApp.getActiveSheet();
      var activeRange = activeSheet.getActiveRange();
      if (activeRange) {
        selection = {
          sheetName: activeSheet.getName(),
          a1: activeRange.getA1Notation(),
          rows: activeRange.getNumRows(),
          columns: activeRange.getNumColumns()
        };
      }
    } catch (selectionError) {
      selection = null;
    }

    return { success: true, sheets: list, selection: selection, activeSheet: selection ? selection.sheetName : '' };
  } catch (error) {
    return { success: false, error: error.toString(), sheets: [], selection: null, activeSheet: '' };
  }
}

/**
 * A one-line description of what a scope currently covers, for the sidebar to
 * show before the user commits to anything.
 */
function describeScope(scope) {
  try {
    var targets = dataOpsTargets_(scope);
    var parts = [];
    var cells = 0;
    for (var i = 0; i < targets.length; i++) {
      parts.push({
        sheetName: targets[i].sheetName,
        a1: targets[i].a1,
        rows: targets[i].rows,
        columns: targets[i].columns
      });
      cells += targets[i].rows * targets[i].columns;
    }
    return { success: true, targets: parts, sheetCount: parts.length, cellCount: cells };
  } catch (error) {
    return { success: false, error: error.message || error.toString(), targets: [] };
  }
}

/* --------------------------------------------------------------- snapshots */

function dataOpsUndoSheet_(createIfMissing) {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = spreadsheet.getSheetByName(DATAOPS_UNDO_SHEET);

  if (!sheet && createIfMissing) {
    sheet = spreadsheet.insertSheet(DATAOPS_UNDO_SHEET);
    sheet.getRange(1, 1, 1, DATAOPS_UNDO_HEADERS.length).setValues([DATAOPS_UNDO_HEADERS]);
    sheet.setFrozenRows(1);
    sheet.hideSheet();
  }

  return sheet || null;
}

/**
 * Snapshot IDs come from a document-scoped counter, so an ID is never reissued
 * even after old snapshots are pruned.
 */
function dataOpsNextSnapshotId_() {
  var properties = PropertiesService.getDocumentProperties();
  var next = parseInt(properties.getProperty('DATAOPS_SNAPSHOT_SEQ') || '0', 10) + 1;
  properties.setProperty('DATAOPS_SNAPSHOT_SEQ', String(next));
  return 'UNDO-' + next;
}

/**
 * True for a Date value. Uses the internal class rather than instanceof, which
 * is false for a Date that crossed a realm boundary — the case the mock runner
 * reproduces, and the one that would silently turn a restored date into text.
 */
function dataOpsIsDate_(value) {
  return Object.prototype.toString.call(value) === "[object Date]";
}

/**
 * Wraps Date objects so they survive JSON. A JSON.stringify replacer cannot do
 * this: by the time a replacer runs, Date.prototype.toJSON has already turned
 * the value into a string, and an undone date column would come back as text.
 */
function dataOpsWrapDates_(value) {
  if (dataOpsIsDate_(value)) {
    return { dataOpsDate: value.getTime() };
  }
  if (Array.isArray(value)) {
    var out = [];
    for (var i = 0; i < value.length; i++) out.push(dataOpsWrapDates_(value[i]));
    return out;
  }
  return value;
}

/**
 * JSON that survives a round trip through a cell.
 */
function dataOpsEncode_(value) {
  return JSON.stringify(dataOpsWrapDates_(value));
}

function dataOpsDecode_(text) {
  return JSON.parse(text, function (key, value) {
    if (value && typeof value === 'object' && typeof value.dataOpsDate === 'number') {
      return new Date(value.dataOpsDate);
    }
    return value;
  });
}

/**
 * Records what an operation is about to change.
 *
 * blocks is a list of:
 *   { kind: 'values', sheetName, row, column, values }   overwrite in place
 *   { kind: 'grid',   sheetName, row, column, values }   rows may have been deleted
 *   { kind: 'insertedColumns', sheetName, at, count }    undo deletes them again
 *   { kind: 'insertedRows',    sheetName, at, count }
 *   { kind: 'createdSheet',    sheetName }               undo deletes the sheet
 *   { kind: 'sheet',           sheetName, values }       undo clears the sheet, then
 *                                                       writes values back from A1
 *
 * Returns { saved: true, id } or { saved: false, reason } — the caller reports
 * the reason to the user rather than claiming an undo point exists.
 */
function dataOpsSaveSnapshot_(label, blocks) {
  try {
    if (!blocks || blocks.length === 0) {
      return { saved: false, reason: 'Nothing to snapshot.' };
    }

    var created = new Date();
    var id = dataOpsNextSnapshotId_();
    var rows = [];
    var totalChars = 0;
    var cellCount = 0;
    var i;

    for (i = 0; i < blocks.length; i++) {
      var block = blocks[i];
      var kind = block.kind || 'values';
      var payload;
      var blockRows = 0;
      var blockColumns = 0;

      if (kind === 'values' || kind === 'grid') {
        if (!block.values || block.values.length === 0) continue;
        payload = dataOpsEncode_(block.values);
        blockRows = block.values.length;
        blockColumns = block.values[0].length;
        cellCount += blockRows * blockColumns;
      } else if (kind === 'sheet') {
        // A whole sheet's contents, possibly none: undo empties the sheet before writing them,
        // so rows an operation added below are removed again.
        payload = dataOpsEncode_(block.values || []);
        blockRows = (block.values || []).length;
        blockColumns = blockRows ? block.values[0].length : 0;
        cellCount += blockRows * blockColumns;
      } else {
        payload = dataOpsEncode_({ at: block.at || 0, count: block.count || 0 });
      }

      totalChars += payload.length;
      if (totalChars > DATAOPS_MAX_SNAPSHOT_CHARS) {
        return {
          saved: false,
          reason: 'The selected data is larger than the ' + DATAOPS_MAX_SNAPSHOT_CHARS +
            ' character undo limit, so no undo point could be stored. Work on a ' +
            'smaller range, or make a copy of the sheet first.'
        };
      }

      var chunkCount = Math.max(1, Math.ceil(payload.length / DATAOPS_CHUNK_CHARS));
      for (var c = 0; c < chunkCount; c++) {
        rows.push([
          id,
          dataOpsPlainText_(label || 'Operation'),
          created,
          kind,
          dataOpsPlainText_(block.sheetName || ''),
          block.row || 0,
          block.column || 0,
          blockRows,
          blockColumns,
          c + 1,
          chunkCount,
          payload.substring(c * DATAOPS_CHUNK_CHARS, (c + 1) * DATAOPS_CHUNK_CHARS),
          false
        ]);
      }
    }

    if (rows.length === 0) {
      return { saved: false, reason: 'Nothing to snapshot.' };
    }

    var sheet = dataOpsUndoSheet_(true);
    var startRow = Math.max(sheet.getLastRow(), 1) + 1;
    sheet.getRange(startRow, 1, rows.length, DATAOPS_UNDO_HEADERS.length).setValues(rows);
    dataOpsPruneSnapshots_(sheet);

    return { saved: true, id: id, cells: cellCount, blocks: blocks.length };

  } catch (error) {
    return { saved: false, reason: 'Could not store an undo point: ' + error.message };
  }
}

/**
 * Text for the undo sheet that Sheets must not interpret: a sheet name such as "=IMPORTXML(...)"
 * would become a formula in the hidden undo sheet, and "007" or "2024-01-05" would come back as a
 * number or a date and no longer match the sheet. A leading apostrophe keeps it text.
 */
function dataOpsPlainText_(text) {
  var value = String(text === null || text === undefined ? '' : text);
  return /^\s*[=+\-@']/.test(value) || /\d/.test(value) || /^\s*(true|false)\s*$/i.test(value) ? "'" + value : value;
}

/**
 * Deletes 1-based rows bottom-up, collapsing runs into single deleteRows calls.
 */
function dataOpsDeleteRowsBottomUp_(sheet, rowNumbers) {
  if (!rowNumbers || rowNumbers.length === 0) return 0;

  var sorted = rowNumbers.slice().sort(function (a, b) { return b - a; });
  var deleted = 0;
  var blockEnd = sorted[0];
  var blockStart = sorted[0];

  for (var i = 1; i <= sorted.length; i++) {
    var current = sorted[i];
    if (current === blockStart - 1) {
      blockStart = current;
      continue;
    }
    sheet.deleteRows(blockStart, blockEnd - blockStart + 1);
    deleted += blockEnd - blockStart + 1;
    if (current === undefined) break;
    blockStart = current;
    blockEnd = current;
  }

  return deleted;
}

function dataOpsPruneSnapshots_(sheet) {
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  var ids = sheet.getRange(2, DATAOPS_COL_ID, lastRow - 1, 1).getValues();
  var order = [];
  var seen = {};
  var i;

  for (i = 0; i < ids.length; i++) {
    var id = String(ids[i][0] || '');
    if (!id || seen[id]) continue;
    seen[id] = true;
    order.push(id);
  }

  if (order.length <= DATAOPS_MAX_SNAPSHOTS) return;

  var doomed = {};
  for (i = 0; i < order.length - DATAOPS_MAX_SNAPSHOTS; i++) doomed[order[i]] = true;

  var rowNumbers = [];
  for (i = 0; i < ids.length; i++) {
    if (doomed[String(ids[i][0] || '')]) rowNumbers.push(i + 2);
  }

  dataOpsDeleteRowsBottomUp_(sheet, rowNumbers);
}

/**
 * Makes sure a sheet is at least this big before values are written back into
 * it — undoing a row deletion needs the rows to exist again.
 */
function dataOpsEnsureSize_(sheet, lastRow, lastColumn) {
  var maxRows = sheet.getMaxRows();
  if (lastRow > maxRows) {
    sheet.insertRowsAfter(maxRows, lastRow - maxRows);
  }
  var maxColumns = sheet.getMaxColumns();
  if (lastColumn > maxColumns) {
    sheet.insertColumnsAfter(maxColumns, lastColumn - maxColumns);
  }
}

/* -------------------------------------------------------------- undo (API) */

/**
 * The snapshots available to undo, most recent first.
 * Zero-argument and never throws, so the sidebar can call it on load.
 */
function getUndoHistory() {
  try {
    var sheet = dataOpsUndoSheet_(false);
    if (!sheet || sheet.getLastRow() < 2) {
      return { success: true, snapshots: [] };
    }

    var data = sheet.getRange(2, 1, sheet.getLastRow() - 1, DATAOPS_UNDO_HEADERS.length).getValues();
    var byId = {};
    var order = [];

    for (var i = 0; i < data.length; i++) {
      var id = String(data[i][DATAOPS_COL_ID - 1] || '');
      if (!id) continue;
      if (!byId[id]) {
        byId[id] = {
          id: id,
          label: String(data[i][DATAOPS_COL_LABEL - 1] || 'Operation'),
          created: dataOpsIsoString_(data[i][DATAOPS_COL_CREATED - 1]),
          createdText: dataOpsLocalTime_(data[i][DATAOPS_COL_CREATED - 1]),
          sheets: [],
          cells: 0,
          restored: true
        };
        order.push(id);
      }
      var entry = byId[id];
      var sheetName = String(data[i][DATAOPS_COL_SHEET - 1] || '');
      if (sheetName && entry.sheets.indexOf(sheetName) === -1) entry.sheets.push(sheetName);
      if (Number(data[i][DATAOPS_COL_CHUNK - 1]) === 1) {
        entry.cells += Number(data[i][DATAOPS_COL_ROWS - 1] || 0) * Number(data[i][DATAOPS_COL_COLUMNS - 1] || 0);
      }
      var restoredFlag = data[i][DATAOPS_COL_RESTORED - 1];
      if (!(restoredFlag === true || restoredFlag === 'TRUE' || restoredFlag === 'true')) {
        entry.restored = false;
      }
    }

    var snapshots = [];
    for (var j = order.length - 1; j >= 0; j--) snapshots.push(byId[order[j]]);

    return { success: true, snapshots: snapshots };

  } catch (error) {
    return { success: false, error: error.toString(), snapshots: [] };
  }
}

/**
 * A snapshot time as the user reads it: in the spreadsheet's time zone, not UTC.
 */
function dataOpsLocalTime_(value) {
  try {
    var date = dataOpsIsDate_(value) ? value : new Date(value);
    if (isNaN(date.getTime())) return '';
    return Utilities.formatDate(date, SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone(), 'yyyy-MM-dd HH:mm');
  } catch (error) {
    return '';
  }
}

function dataOpsIsoString_(value) {
  try {
    if (dataOpsIsDate_(value)) return value.toISOString();
    if (!value) return '';
    var parsed = new Date(value);
    return isNaN(parsed.getTime()) ? String(value) : parsed.toISOString();
  } catch (error) {
    return '';
  }
}

/**
 * Writes a snapshot's recorded values back into the spreadsheet.
 */
function undoSnapshot(snapshotId) {
  try {
    var sheet = dataOpsUndoSheet_(false);
    if (!sheet || sheet.getLastRow() < 2) {
      return { success: false, error: 'No undo points have been recorded yet.' };
    }

    var lastRow = sheet.getLastRow();
    var data = sheet.getRange(2, 1, lastRow - 1, DATAOPS_UNDO_HEADERS.length).getValues();
    var wanted = String(snapshotId || '');
    var blocks = {};
    var blockOrder = [];
    var matchedRows = [];
    var i;

    for (i = 0; i < data.length; i++) {
      if (String(data[i][DATAOPS_COL_ID - 1] || '') !== wanted) continue;
      matchedRows.push(i);
      var key = [
        data[i][DATAOPS_COL_KIND - 1],
        data[i][DATAOPS_COL_SHEET - 1],
        data[i][DATAOPS_COL_ROW - 1],
        data[i][DATAOPS_COL_COLUMN - 1]
      ].join('');

      if (!blocks[key]) {
        blocks[key] = {
          kind: String(data[i][DATAOPS_COL_KIND - 1] || 'values'),
          sheetName: String(data[i][DATAOPS_COL_SHEET - 1] || ''),
          row: Number(data[i][DATAOPS_COL_ROW - 1] || 0),
          column: Number(data[i][DATAOPS_COL_COLUMN - 1] || 0),
          chunks: []
        };
        blockOrder.push(key);
      }
      blocks[key].chunks.push({
        index: Number(data[i][DATAOPS_COL_CHUNK - 1] || 1),
        text: String(data[i][DATAOPS_COL_PAYLOAD - 1] || '')
      });
    }

    if (matchedRows.length === 0) {
      return { success: false, error: 'That undo point is no longer stored.' };
    }

    var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    var restoredCells = 0;
    var touchedSheets = [];
    var removedSheets = [];
    var problems = [];

    // Newest block first, so an operation that inserted columns and then wrote
    // into them is unwound in the reverse of the order it was applied.
    for (i = blockOrder.length - 1; i >= 0; i--) {
      var block = blocks[blockOrder[i]];
      block.chunks.sort(function (a, b) { return a.index - b.index; });

      var text = '';
      for (var c = 0; c < block.chunks.length; c++) text += block.chunks[c].text;

      var payload;
      try {
        payload = dataOpsDecode_(text);
      } catch (parseError) {
        problems.push('Snapshot data for "' + block.sheetName + '" could not be read.');
        continue;
      }

      if (block.kind === 'createdSheet') {
        var made = spreadsheet.getSheetByName(block.sheetName);
        if (made) {
          spreadsheet.deleteSheet(made);
          removedSheets.push(block.sheetName);
        }
        continue;
      }

      var target = spreadsheet.getSheetByName(block.sheetName);
      if (!target) {
        problems.push('Sheet "' + block.sheetName + '" no longer exists.');
        continue;
      }

      if (block.kind === 'insertedColumns') {
        if (payload.count > 0) target.deleteColumns(payload.at, payload.count);
        touchedSheets.push(block.sheetName);
        continue;
      }

      if (block.kind === 'insertedRows') {
        if (payload.count > 0) target.deleteRows(payload.at, payload.count);
        touchedSheets.push(block.sheetName);
        continue;
      }

      if (block.kind === 'sheet') {
        target.clearContents();
        if (payload && payload.length && payload[0].length) {
          dataOpsEnsureSize_(target, payload.length, payload[0].length);
          target.getRange(1, 1, payload.length, payload[0].length).setValues(payload);
          restoredCells += payload.length * payload[0].length;
        }
        if (touchedSheets.indexOf(block.sheetName) === -1) touchedSheets.push(block.sheetName);
        continue;
      }

      if (!payload || !payload.length) continue;

      var numRows = payload.length;
      var numColumns = payload[0].length;

      if (block.kind === 'grid') {
        dataOpsEnsureSize_(target, block.row + numRows - 1, block.column + numColumns - 1);
      }

      target.getRange(block.row, block.column, numRows, numColumns).setValues(payload);
      restoredCells += numRows * numColumns;
      if (touchedSheets.indexOf(block.sheetName) === -1) touchedSheets.push(block.sheetName);
    }

    // Mark every row of this snapshot restored, in one write.
    var flags = [];
    for (i = 0; i < data.length; i++) {
      var isMatch = String(data[i][DATAOPS_COL_ID - 1] || '') === wanted;
      flags.push([isMatch ? true : data[i][DATAOPS_COL_RESTORED - 1]]);
    }
    sheet.getRange(2, DATAOPS_COL_RESTORED, flags.length, 1).setValues(flags);

    var parts = [];
    if (removedSheets.length) {
      parts.push('Removed the sheet(s) the operation had created: ' + removedSheets.join(', ') + '.');
    }
    if (touchedSheets.length || !removedSheets.length) {
      parts.push('Restored ' + restoredCells + ' cell value(s) across ' +
        touchedSheets.length + ' sheet(s). Cell formatting, notes and validation ' +
        'rules are not part of a snapshot and were left as they are.');
    }
    if (problems.length) parts.push(problems.join(' '));

    return {
      success: true,
      restoredCells: restoredCells,
      sheets: touchedSheets.concat(removedSheets),
      removedSheets: removedSheets,
      problems: problems,
      message: parts.join(' ')
    };

  } catch (error) {
    return { success: false, error: 'Undo failed: ' + error.message };
  }
}

/**
 * Undoes the most recent snapshot that has not already been restored.
 */
function undoLastOperation() {
  var history = getUndoHistory();
  if (!history.success) {
    return { success: false, error: history.error };
  }
  for (var i = 0; i < history.snapshots.length; i++) {
    if (!history.snapshots[i].restored) {
      return undoSnapshot(history.snapshots[i].id);
    }
  }
  return { success: false, error: 'There is nothing left to undo.' };
}

/**
 * Forgets every stored snapshot. Guarded, because it throws away the only copy
 * of the pre-change values.
 */
function clearUndoHistory() {
  try {
    var sheet = dataOpsUndoSheet_(false);
    if (!sheet || sheet.getLastRow() < 2) {
      return { success: true, message: 'There was no undo history to clear.' };
    }

    var history = getUndoHistory();
    var pending = 0;
    for (var i = 0; i < history.snapshots.length; i++) {
      if (!history.snapshots[i].restored) pending++;
    }

    var confirmation = dataOpsConfirmDestructive_(
      'Clear undo history',
      'This throws away every stored undo point, including ' + pending +
        ' that have not been used. The values they hold cannot be recovered afterwards.',
      [{ name: DATAOPS_UNDO_SHEET, rows: sheet.getLastRow() - 1 }]
    );
    if (!confirmation.proceed) {
      return { success: false, error: confirmation.message };
    }

    sheet.getRange(2, 1, sheet.getLastRow() - 1, DATAOPS_UNDO_HEADERS.length).clearContent();
    return { success: true, message: 'Undo history cleared.' };

  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

/* ------------------------------------------------------------ confirmation */

function dataOpsGetUiSafe_() {
  try {
    return SpreadsheetApp.getUi();
  } catch (error) {
    return null;
  }
}

/**
 * YES/NO guard in front of anything that overwrites or deletes existing data.
 * Names each sheet and how many rows of it are at stake, so the user is
 * confirming something specific. Modelled on ReviewFlow's confirmDestructiveSetup_.
 *
 * targets: [{ name, rows }]
 */
function dataOpsConfirmDestructive_(title, whatWillHappen, targets) {
  var populated = [];

  for (var i = 0; i < (targets || []).length; i++) {
    var rows = Number(targets[i].rows || 0);
    if (rows > 0) {
      populated.push('• ' + targets[i].name + ' — ' + rows + ' row' + (rows === 1 ? '' : 's'));
    }
  }

  if (populated.length === 0) {
    return { proceed: true, message: '' };
  }

  var ui = dataOpsGetUiSafe_();
  if (!ui) {
    return {
      proceed: false,
      message: 'Cancelled: existing data was found and there is no dialog ' +
        'available here to confirm changing it. Run this from the add-on sidebar or menu.'
    };
  }

  var response = ui.alert(
    title,
    whatWillHappen + '\n\n' + populated.join('\n') + '\n\nContinue?',
    ui.ButtonSet.YES_NO
  );

  if (response !== ui.Button.YES) {
    return { proceed: false, message: 'Cancelled. No data was changed.' };
  }

  return { proceed: true, message: '' };
}

/* ----------------------------------------------------------------- helpers */

/**
 * Reads every target's values and formulas, one call each per target.
 */
function dataOpsReadTargets_(targets) {
  var reads = [];
  for (var i = 0; i < targets.length; i++) {
    reads.push({
      target: targets[i],
      values: targets[i].range.getValues(),
      // Read alongside the values so callers can leave formula cells alone.
      // getValues returns a formula's RESULT, so writing that result back
      // would silently replace the formula with a frozen number.
      formulas: targets[i].range.getFormulas()
    });
  }
  return reads;
}

/**
 * Turns a 1-based column number into its letter form (handles past Z).
 */
function dataOpsColumnLetter_(column) {
  var letters = '';
  var remaining = column;
  while (remaining > 0) {
    var index = (remaining - 1) % 26;
    letters = String.fromCharCode(65 + index) + letters;
    remaining = Math.floor((remaining - 1) / 26);
  }
  return letters;
}

function dataOpsCellAddress_(row, column) {
  return dataOpsColumnLetter_(column) + row;
}
