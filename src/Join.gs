/**
 * MergeFlow — join type selection and conflict resolution.
 *
 * The previous join always walked the left sheet and bolted the right sheet's
 * columns on top, which meant two things were wrong: "full" only half worked,
 * and when both sides carried a column of the same name the right side silently
 * won. Both of those are decisions the user has to make, not the add-on.
 *
 * Join types
 *   inner  keep only keys present on both sides
 *   left   keep every left row; right columns blank where there is no match
 *   right  keep every right row; left columns blank where there is no match
 *   full   keep everything from both sides
 *
 * When a column name appears on both sides and both hold a value, the conflict
 * rule decides:
 *   left        keep the left value
 *   right       keep the right value
 *   nonEmpty    keep whichever side is not blank; left wins if both are filled
 *   concat      keep both, joined by the separator
 *   bothColumns emit two columns, "Name (left)" and "Name (right)"
 *
 * Duplicate keys are handled honestly: a key that appears more than once on the
 * right produces one output row per pairing (a real join), and the count is
 * reported rather than quietly collapsed to the first match.
 */

var MERGEFLOW_MAX_JOIN_ROWS = 50000;
var MERGEFLOW_PREVIEW_ROWS = 15;

/**
 * Join types and conflict rules for the sidebar. Zero-argument, never throws.
 */
function getJoinOptions() {
  return {
    success: true,
    joinTypes: [
      { id: 'inner', name: 'Inner — only keys on both sides' },
      { id: 'left', name: 'Left — every row of the left sheet' },
      { id: 'right', name: 'Right — every row of the right sheet' },
      { id: 'full', name: 'Full outer — everything from both sheets' }
    ],
    conflictRules: [
      { id: 'left', name: 'Keep the left value' },
      { id: 'right', name: 'Keep the right value' },
      { id: 'nonEmpty', name: 'Keep whichever side is filled in' },
      { id: 'concat', name: 'Keep both, joined by a separator' },
      { id: 'bothColumns', name: 'Keep both, in two separate columns' }
    ],
    defaultJoinType: 'left',
    defaultConflictRule: 'left'
  };
}

function mergeFlowKeyText_(value) {
  if (value === null || value === undefined) return '';
  if (dataOpsIsDate_(value)) return String(value.getTime());
  return String(value).trim().toLowerCase();
}

function mergeFlowIsBlank_(value) {
  return value === null || value === undefined || String(value).trim() === '';
}

/**
 * Reads a sheet as { headers, rows } in a single getValues call.
 */
function mergeFlowReadTable_(sheet) {
  var lastRow = sheet.getLastRow();
  var lastColumn = sheet.getLastColumn();

  if (lastRow < 1 || lastColumn < 1) {
    return { headers: [], rows: [] };
  }

  var values = sheet.getRange(1, 1, lastRow, lastColumn).getValues();
  var headers = [];
  for (var c = 0; c < lastColumn; c++) {
    var header = values[0][c];
    headers.push(mergeFlowIsBlank_(header) ? 'Column ' + columnToLetter_(c + 1) : String(header));
  }

  return { headers: headers, rows: values.slice(1) };
}

function mergeFlowIndexOfHeader_(headers, wanted) {
  var target = String(wanted === undefined || wanted === null ? '' : wanted).trim().toLowerCase();
  for (var i = 0; i < headers.length; i++) {
    if (String(headers[i]).trim().toLowerCase() === target) return i;
  }
  return -1;
}

/**
 * Applies the conflict rule to one pair of values.
 */
function mergeFlowResolve_(leftValue, rightValue, rule, separator) {
  var leftBlank = mergeFlowIsBlank_(leftValue);
  var rightBlank = mergeFlowIsBlank_(rightValue);

  if (leftBlank && rightBlank) return { value: '', conflict: false };
  if (leftBlank) return { value: rightValue, conflict: false };
  if (rightBlank) return { value: leftValue, conflict: false };
  if (mergeFlowKeyText_(leftValue) === mergeFlowKeyText_(rightValue)) {
    return { value: leftValue, conflict: false };
  }

  if (rule === 'right') return { value: rightValue, conflict: true };
  if (rule === 'concat') {
    return { value: String(leftValue) + (separator || ' | ') + String(rightValue), conflict: true };
  }
  if (rule === 'nonEmpty') return { value: leftValue, conflict: true };
  return { value: leftValue, conflict: true };
}

/**
 * Builds the joined table without writing anything.
 * Returns { headers, rows, stats } or throws with a message for the user.
 */
function mergeFlowBuildJoin_(config) {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var leftSheet = spreadsheet.getSheetByName(config.leftSheet);
  var rightSheet = spreadsheet.getSheetByName(config.rightSheet);

  if (!leftSheet) throw new Error('Left sheet not found: ' + config.leftSheet);
  if (!rightSheet) throw new Error('Right sheet not found: ' + config.rightSheet);

  var left = mergeFlowReadTable_(leftSheet);
  var right = mergeFlowReadTable_(rightSheet);

  if (!left.headers.length) throw new Error('Sheet "' + config.leftSheet + '" has no header row.');
  if (!right.headers.length) throw new Error('Sheet "' + config.rightSheet + '" has no header row.');

  var leftKey = mergeFlowIndexOfHeader_(left.headers, config.leftKeyColumn);
  var rightKey = mergeFlowIndexOfHeader_(right.headers, config.rightKeyColumn);

  if (leftKey === -1) throw new Error('Column "' + config.leftKeyColumn + '" is not in ' + config.leftSheet + '.');
  if (rightKey === -1) throw new Error('Column "' + config.rightKeyColumn + '" is not in ' + config.rightSheet + '.');

  var joinType = config.joinType || 'left';
  var rule = config.conflictRule || 'left';
  var separator = config.conflictSeparator === undefined ? ' | ' : String(config.conflictSeparator);

  var i;
  var j;

  // Which right-hand columns share a name with a left-hand column.
  var sharedByRightIndex = {};
  var rightOnly = [];
  for (j = 0; j < right.headers.length; j++) {
    if (j === rightKey) continue;
    var leftMatch = mergeFlowIndexOfHeader_(left.headers, right.headers[j]);
    if (leftMatch !== -1) {
      sharedByRightIndex[j] = leftMatch;
    } else {
      rightOnly.push(j);
    }
  }

  // Output header layout.
  var headers = [];
  var layout = [];

  for (i = 0; i < left.headers.length; i++) {
    var sharedRight = -1;
    for (j in sharedByRightIndex) {
      if (Object.prototype.hasOwnProperty.call(sharedByRightIndex, j) && sharedByRightIndex[j] === i) {
        sharedRight = Number(j);
      }
    }

    if (sharedRight !== -1 && rule === 'bothColumns') {
      headers.push(left.headers[i] + ' (left)');
      layout.push({ from: 'left', index: i });
      headers.push(left.headers[i] + ' (right)');
      layout.push({ from: 'right', index: sharedRight });
    } else if (sharedRight !== -1) {
      headers.push(left.headers[i]);
      layout.push({ from: 'both', index: i, rightIndex: sharedRight });
    } else {
      headers.push(left.headers[i]);
      layout.push({ from: 'left', index: i });
    }
  }

  for (i = 0; i < rightOnly.length; i++) {
    headers.push(right.headers[rightOnly[i]]);
    layout.push({ from: 'right', index: rightOnly[i] });
  }

  // Index the right side by key. A key may map to several rows.
  var rightIndex = {};
  var rightKeysUsed = {};
  var rightDuplicateKeys = 0;

  for (i = 0; i < right.rows.length; i++) {
    var key = mergeFlowKeyText_(right.rows[i][rightKey]);
    if (!key) continue;
    if (!rightIndex[key]) rightIndex[key] = [];
    else rightDuplicateKeys++;
    rightIndex[key].push(i);
  }

  var rows = [];
  var stats = {
    leftRows: left.rows.length,
    rightRows: right.rows.length,
    matchedPairs: 0,
    leftUnmatched: 0,
    rightUnmatched: 0,
    conflicts: 0,
    rightDuplicateKeys: rightDuplicateKeys,
    blankLeftKeys: 0,
    blankRightKeys: 0,
    truncated: false
  };

  function emit(leftRow, rightRow) {
    if (rows.length >= MERGEFLOW_MAX_JOIN_ROWS) {
      stats.truncated = true;
      return;
    }
    var out = [];
    for (var k = 0; k < layout.length; k++) {
      var slot = layout[k];
      if (slot.from === 'left') {
        out.push(leftRow ? valueOr_(leftRow[slot.index], '') : '');
      } else if (slot.from === 'right') {
        out.push(rightRow ? valueOr_(rightRow[slot.index], '') : '');
      } else {
        var resolved = mergeFlowResolve_(
          leftRow ? leftRow[slot.index] : '',
          rightRow ? rightRow[slot.rightIndex] : '',
          rule,
          separator
        );
        if (resolved.conflict) stats.conflicts++;
        out.push(valueOr_(resolved.value, ''));
      }
    }
    rows.push(out);
  }

  for (i = 0; i < left.rows.length; i++) {
    var leftRow = left.rows[i];
    var leftKeyText = mergeFlowKeyText_(leftRow[leftKey]);

    if (!leftKeyText) {
      stats.blankLeftKeys++;
      if (joinType === 'left' || joinType === 'full') emit(leftRow, null);
      continue;
    }

    var matches = rightIndex[leftKeyText];
    if (matches && matches.length) {
      rightKeysUsed[leftKeyText] = true;
      for (j = 0; j < matches.length; j++) {
        emit(leftRow, right.rows[matches[j]]);
        stats.matchedPairs++;
      }
    } else {
      stats.leftUnmatched++;
      if (joinType === 'left' || joinType === 'full') emit(leftRow, null);
    }
  }

  if (joinType === 'right' || joinType === 'full') {
    for (i = 0; i < right.rows.length; i++) {
      var rightRowKey = mergeFlowKeyText_(right.rows[i][rightKey]);
      if (!rightRowKey) {
        stats.blankRightKeys++;
        emit(null, right.rows[i]);
        continue;
      }
      if (rightKeysUsed[rightRowKey]) continue;
      stats.rightUnmatched++;
      emit(null, right.rows[i]);
    }
  } else {
    for (i = 0; i < right.rows.length; i++) {
      var unmatchedKey = mergeFlowKeyText_(right.rows[i][rightKey]);
      if (unmatchedKey && !rightKeysUsed[unmatchedKey]) stats.rightUnmatched++;
    }
  }

  return {
    headers: headers,
    rows: rows,
    stats: stats,
    joinType: joinType,
    conflictRule: rule,
    sharedColumns: Object.keys(sharedByRightIndex).length
  };
}

/**
 * Builds the appended table without writing it.
 * Returns { width, rows, perSheet, errors, headerFrom }.
 */
function mergeFlowBuildAppend_(config) {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sourceSheets = (config && config.sourceSheets) || [];
  if (!sourceSheets.length) throw new Error('Choose at least one source sheet.');

  var i;
  var dataWidth = 0;
  for (i = 0; i < sourceSheets.length; i++) {
    var sized = spreadsheet.getSheetByName(sourceSheets[i]);
    if (sized) dataWidth = Math.max(dataWidth, sized.getLastColumn());
  }
  if (dataWidth === 0) throw new Error('None of the selected source sheets hold any data.');

  var addSource = !!(config && config.addSourceColumn);
  var includeHeaders = !!(config && config.includeHeaders);
  var rowWidth = dataWidth + (addSource ? 1 : 0);

  var rows = [];
  var perSheet = [];
  var errors = [];
  var headerRowAdded = false;
  var headerFrom = '';

  for (i = 0; i < sourceSheets.length; i++) {
    var name = sourceSheets[i];
    var sheet = spreadsheet.getSheetByName(name);
    if (!sheet) { errors.push('Sheet "' + name + '" was not found.'); continue; }

    var lastRow = sheet.getLastRow();
    var lastColumn = sheet.getLastColumn();
    if (lastRow === 0 || lastColumn === 0) { errors.push('Sheet "' + name + '" has no data.'); continue; }

    var startRow = 2;
    var rowsToTake = lastRow - 1;
    var writesHeader = false;

    if (includeHeaders && !headerRowAdded) {
      startRow = 1;
      rowsToTake = lastRow;
      headerRowAdded = true;
      writesHeader = true;
      headerFrom = name;
    }
    if (rowsToTake <= 0) { perSheet.push({ name: name, rows: 0 }); continue; }

    var values = sheet.getRange(startRow, 1, rowsToTake, lastColumn).getValues();
    for (var r = 0; r < values.length; r++) {
      var row = values[r];
      while (row.length < dataWidth) row.push('');
      if (row.length > dataWidth) row = row.slice(0, dataWidth);
      if (addSource) row.push(writesHeader && r === 0 ? 'Source Sheet' : name);
      rows.push(row);
    }
    perSheet.push({ name: name, rows: values.length });
  }

  return { width: rowWidth, rows: rows, perSheet: perSheet, errors: errors, headerFrom: headerFrom };
}

/**
 * Builds the consolidated table without writing it.
 * Returns { columns, rows, groups }.
 */
function mergeFlowBuildConsolidation_(config) {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sourceSheets = (config && config.sourceSheets) || [];
  if (!sourceSheets.length) throw new Error('Choose at least one source sheet.');

  var numericColumns = (config && config.numericColumns) || [];
  var groupColumns = (config && config.groupColumns) || [];
  var grouped = {};
  var order = [];
  var allColumns = {};
  var i;
  var n;

  for (i = 0; i < sourceSheets.length; i++) {
    var sheet = spreadsheet.getSheetByName(sourceSheets[i]);
    if (!sheet) continue;

    var records = getSheetDataAsObjects(sheet);
    for (var d = 0; d < records.length; d++) {
      var record = records[d];
      var column;

      for (column in record) {
        if (Object.prototype.hasOwnProperty.call(record, column)) allColumns[column] = true;
      }

      var keyParts = [];
      for (n = 0; n < groupColumns.length; n++) keyParts.push(valueOr_(record[groupColumns[n]], ''));
      var groupKey = groupColumns.length ? keyParts.join('|') : 'ALL';

      if (!grouped[groupKey]) {
        grouped[groupKey] = {};
        order.push(groupKey);
        for (n = 0; n < groupColumns.length; n++) {
          grouped[groupKey][groupColumns[n]] = valueOr_(record[groupColumns[n]], '');
        }
        for (n = 0; n < numericColumns.length; n++) {
          grouped[groupKey][numericColumns[n]] = 0;
          grouped[groupKey][numericColumns[n] + '_count'] = 0;
        }
      }

      for (n = 0; n < numericColumns.length; n++) {
        var raw = record[numericColumns[n]];
        if (raw === undefined || raw === null || raw === '') continue;
        var value = typeof raw === 'number' ? raw : parseFloat(raw);
        if (isNaN(value)) continue;
        grouped[groupKey][numericColumns[n]] += value;
        grouped[groupKey][numericColumns[n] + '_count']++;
      }

      for (column in allColumns) {
        if (!Object.prototype.hasOwnProperty.call(allColumns, column)) continue;
        if (numericColumns.indexOf(column) !== -1) continue;
        if (groupColumns.indexOf(column) !== -1) continue;
        var current = grouped[groupKey][column];
        if (current === undefined || current === null || current === '') {
          grouped[groupKey][column] = valueOr_(record[column], '');
        }
      }
    }
  }

  var columns = groupColumns.slice().concat(numericColumns.slice());
  if (config && config.includeAverages) {
    for (n = 0; n < numericColumns.length; n++) columns.push(numericColumns[n] + '_avg');
  }

  var rows = [];
  for (i = 0; i < order.length; i++) {
    var group = grouped[order[i]];
    var outputRow = [];
    for (n = 0; n < columns.length; n++) {
      var name = columns[n];
      if (name.length > 4 && name.substring(name.length - 4) === '_avg') {
        var base = name.substring(0, name.length - 4);
        var count = group[base + '_count'] || 0;
        outputRow.push(count > 0 ? group[base] / count : '');
      } else {
        outputRow.push(valueOr_(group[name], ''));
      }
    }
    rows.push(outputRow);
  }

  return { columns: columns, rows: rows, groups: order.length };
}

/**
 * Shows what an append would produce. Writes nothing.
 */
function previewAppend(config) {
  try {
    var validation = validateMergeConfig(config, 'append');
    if (!validation.isValid) {
      return { success: false, error: validation.errors.join('. ') };
    }

    var built = mergeFlowBuildAppend_(config);
    var sample = [];
    for (var i = 0; i < built.rows.length && i < MERGEFLOW_PREVIEW_ROWS; i++) {
      sample.push(built.rows[i].map(function (cell) {
        return dataOpsIsDate_(cell) ? cell.toISOString().substring(0, 10) : String(cell);
      }));
    }

    var target = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(config.targetSheetName);

    return {
      success: true,
      rowCount: built.rows.length,
      columnCount: built.width,
      perSheet: built.perSheet,
      errors: built.errors,
      headerFrom: built.headerFrom,
      shown: sample.length,
      truncated: built.rows.length > sample.length,
      sample: sample,
      targetSheetName: config.targetSheetName,
      targetExistingRows: target ? Math.max(0, target.getLastRow()) : 0
    };

  } catch (error) {
    return { success: false, error: error.message || error.toString() };
  }
}

/**
 * Shows what a consolidation would produce. Writes nothing.
 */
function previewConsolidate(config) {
  try {
    var validation = validateMergeConfig(config, 'consolidate');
    if (!validation.isValid) {
      return { success: false, error: validation.errors.join('. ') };
    }

    var built = mergeFlowBuildConsolidation_(config);
    var sample = [];
    for (var i = 0; i < built.rows.length && i < MERGEFLOW_PREVIEW_ROWS; i++) {
      sample.push(built.rows[i].map(function (cell) {
        return dataOpsIsDate_(cell) ? cell.toISOString().substring(0, 10) : String(cell);
      }));
    }

    var target = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(config.targetSheetName);

    return {
      success: true,
      columns: built.columns,
      rowCount: built.rows.length,
      groups: built.groups,
      shown: sample.length,
      truncated: built.rows.length > sample.length,
      sample: sample,
      targetSheetName: config.targetSheetName,
      targetExistingRows: target ? Math.max(0, target.getLastRow()) : 0
    };

  } catch (error) {
    return { success: false, error: error.message || error.toString() };
  }
}

/**
 * Confirms overwriting a target sheet and stores an undo point for it.
 * Returns { proceed, snapshot } — snapshot.saved says whether undo is available.
 */
function mergeFlowGuardTarget_(targetSheetName, label, whatWillHappen) {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var existing = spreadsheet.getSheetByName(targetSheetName);

  if (!existing) {
    return {
      proceed: true,
      snapshot: dataOpsSaveSnapshot_(label, [{ kind: 'createdSheet', sheetName: targetSheetName }])
    };
  }

  var rows = Math.max(0, existing.getLastRow());
  if (rows === 0) {
    return { proceed: true, snapshot: { saved: false, reason: 'The target sheet was empty, so there was nothing to record.' } };
  }

  var confirmation = dataOpsConfirmDestructive_(label, whatWillHappen, [{ name: targetSheetName, rows: rows }]);
  if (!confirmation.proceed) {
    return { proceed: false, message: confirmation.message };
  }

  return {
    proceed: true,
    snapshot: dataOpsSaveSnapshot_(label, [{
      kind: 'grid',
      sheetName: targetSheetName,
      row: 1,
      column: 1,
      values: existing.getRange(1, 1, rows, Math.max(1, existing.getLastColumn())).getValues()
    }])
  };
}

/**
 * Shows what the join would produce. Writes nothing.
 */
function previewJoin(config) {
  try {
    var validation = validateMergeConfig(config, 'join');
    if (!validation.isValid) {
      return { success: false, error: validation.errors.join('. ') };
    }

    var built = mergeFlowBuildJoin_(config);
    var sample = [];
    for (var i = 0; i < built.rows.length && i < MERGEFLOW_PREVIEW_ROWS; i++) {
      sample.push(built.rows[i].map(function (cell) {
        return dataOpsIsDate_(cell) ? cell.toISOString().substring(0, 10) : String(cell);
      }));
    }

    var target = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(config.targetSheetName);

    return {
      success: true,
      joinType: built.joinType,
      conflictRule: built.conflictRule,
      headers: built.headers,
      columnCount: built.headers.length,
      rowCount: built.rows.length,
      sharedColumns: built.sharedColumns,
      stats: built.stats,
      shown: sample.length,
      truncated: built.rows.length > sample.length,
      sample: sample,
      targetSheetName: config.targetSheetName,
      targetExistingRows: target ? Math.max(0, target.getLastRow()) : 0
    };

  } catch (error) {
    return { success: false, error: error.message || error.toString() };
  }
}
