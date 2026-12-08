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
 * reported rather than quietly collapsed to the first match. For left and inner
 * joins the user can ask for the first match only, which is what VLOOKUP does.
 *
 * This file also builds the appended, imported and consolidated tables. Every
 * builder only reads and computes; the preview shows its result and the run
 * writes exactly that result.
 */

var MERGEFLOW_MAX_JOIN_ROWS = 50000;
var MERGEFLOW_SOURCE_COLUMN = 'Source Sheet';
var MERGEFLOW_MAX_TARGET_NAME = 100;
var MERGEFLOW_CALCULATIONS = { sum: 'Sum', average: 'Average', count: 'Count', min: 'Minimum', max: 'Maximum' };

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

/**
 * Key text for matching. Dates match the same moment; text ignores case and
 * extra spaces unless exact matching was asked for.
 */
function mergeFlowKeyText_(value, exact) {
  if (value === null || value === undefined) return '';
  if (dataOpsIsDate_(value)) return String(value.getTime());
  if (exact) return String(value);
  return String(value).trim().replace(/\s+/g, ' ').toLowerCase();
}

function mergeFlowIsBlank_(value) {
  return value === null || value === undefined || String(value).trim() === '';
}

function mergeFlowIsBlankRow_(row) {
  for (var i = 0; i < row.length; i++) {
    if (!mergeFlowIsBlank_(row[i])) return false;
  }
  return true;
}

/**
 * Reads a sheet as { headers, rows } in a single getValues call.
 */
function mergeFlowReadTable_(sheet) {
  var values = mergeFlowReadValues_(sheet);
  if (!values.length) {
    return { headers: [], rows: [] };
  }
  return { headers: mergeFlowHeaderNames_(values[0]), rows: values.slice(1) };
}

function mergeFlowReadValues_(sheet) {
  var lastRow = sheet.getLastRow();
  var lastColumn = sheet.getLastColumn();
  if (lastRow < 1 || lastColumn < 1) return [];
  return sheet.getRange(1, 1, lastRow, lastColumn).getValues();
}

function mergeFlowReadHeader_(sheet) {
  var lastColumn = sheet.getLastColumn();
  if (sheet.getLastRow() < 1 || lastColumn < 1) return [];
  return mergeFlowHeaderNames_(sheet.getRange(1, 1, 1, lastColumn).getValues()[0]);
}

/**
 * Column names from row 1: a blank name becomes "Column C", a repeated one gets " (2)".
 */
function mergeFlowHeaderNames_(row) {
  var names = [];
  for (var c = 0; c < row.length; c++) {
    var header = row[c];
    if (dataOpsIsDate_(header)) {
      names.push(Utilities.formatDate(header, mergeFlowTimeZone_(), 'yyyy-MM-dd'));
    } else {
      names.push(mergeFlowIsBlank_(header) ? 'Column ' + columnToLetter_(c + 1) : String(header).trim());
    }
  }
  return mergeFlowUniqueNames_(names);
}

function mergeFlowUniqueNames_(names) {
  var seen = {};
  var out = [];
  for (var i = 0; i < names.length; i++) {
    var unique = names[i];
    var n = 2;
    while (seen[unique.toLowerCase()]) unique = names[i] + ' (' + (n++) + ')';
    seen[unique.toLowerCase()] = true;
    out.push(unique);
  }
  return out;
}

function mergeFlowIndexOfHeader_(headers, wanted) {
  var target = String(wanted === undefined || wanted === null ? '' : wanted).trim().toLowerCase();
  if (!target) return -1;
  for (var i = 0; i < headers.length; i++) {
    if (String(headers[i]).trim().toLowerCase() === target) return i;
  }
  return -1;
}

/**
 * Trimmed, de-duplicated list of non-empty names.
 */
function mergeFlowUniqueList_(list) {
  var out = [];
  var items = Array.isArray(list) ? list : (list === undefined || list === null ? [] : [list]);
  for (var i = 0; i < items.length; i++) {
    var value = String(items[i] === null || items[i] === undefined ? '' : items[i]).trim();
    if (value && out.indexOf(value) === -1) out.push(value);
  }
  return out;
}

/**
 * A sheet of this spreadsheet by name; the hidden undo sheet does not count.
 */
function mergeFlowFindSheet_(name) {
  var sheetName = String(name === null || name === undefined ? '' : name);
  if (!sheetName || dataOpsIsInternalSheet_(sheetName)) return null;
  return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
}

function mergeFlowRequireSheet_(name) {
  var sheet = mergeFlowFindSheet_(name);
  if (!sheet) {
    throw new Error('Sheet "' + name + '" was not found. It may have been renamed or deleted; reload the list of sheets.');
  }
  return sheet;
}

/**
 * The result sheet's name, checked: it cannot be one of the sheets being read (an append into its
 * own source repeated the source's rows, a replace erased it) or the hidden undo sheet.
 */
function mergeFlowCheckTarget_(name, sourceNames) {
  var target = String(name === null || name === undefined ? '' : name).trim();
  if (!target) throw new Error('Enter the name of the sheet to write the result to.');
  if (target.length > MERGEFLOW_MAX_TARGET_NAME) {
    throw new Error('Use a sheet name of at most ' + MERGEFLOW_MAX_TARGET_NAME + ' characters.');
  }
  if (dataOpsIsInternalSheet_(target)) {
    throw new Error('Sheet names starting with "__" are reserved for MergeFlow. Choose another name.');
  }
  for (var i = 0; i < sourceNames.length; i++) {
    if (String(sourceNames[i]).trim().toLowerCase() === target.toLowerCase()) {
      throw new Error('The result cannot be written to "' + target + '" because it is one of the sheets being merged. Enter a new sheet name.');
    }
  }
  return target;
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
    return { value: mergeFlowPreviewCell_(leftValue) + (separator || ' | ') + mergeFlowPreviewCell_(rightValue), conflict: true };
  }
  if (rule === 'nonEmpty') return { value: leftValue, conflict: true };
  return { value: leftValue, conflict: true };
}

/**
 * Builds the joined table without writing anything.
 * Returns { target, headers, rows, stats, ... } or throws with a message for the user.
 */
function mergeFlowBuildJoin_(config) {
  var leftSheet = mergeFlowFindSheet_(config.leftSheet);
  var rightSheet = mergeFlowFindSheet_(config.rightSheet);

  if (!leftSheet) throw new Error('Left sheet not found: ' + config.leftSheet);
  if (!rightSheet) throw new Error('Right sheet not found: ' + config.rightSheet);

  var target = mergeFlowCheckTarget_(config.targetSheetName, [config.leftSheet, config.rightSheet]);
  var left = mergeFlowReadTable_(leftSheet);
  var right = mergeFlowReadTable_(rightSheet);

  if (!left.headers.length) throw new Error('Sheet "' + config.leftSheet + '" has no header row.');
  if (!right.headers.length) throw new Error('Sheet "' + config.rightSheet + '" has no header row.');

  var leftKey = mergeFlowIndexOfHeader_(left.headers, config.leftKeyColumn);
  var rightKey = mergeFlowIndexOfHeader_(right.headers, config.rightKeyColumn);

  if (leftKey === -1) throw new Error('Column "' + config.leftKeyColumn + '" is not in ' + config.leftSheet + '.');
  if (rightKey === -1) throw new Error('Column "' + config.rightKeyColumn + '" is not in ' + config.rightSheet + '.');

  var joinType = ['inner', 'left', 'right', 'full'].indexOf(config.joinType) !== -1 ? config.joinType : 'left';
  var rule = ['left', 'right', 'nonEmpty', 'concat', 'bothColumns'].indexOf(config.conflictRule) !== -1 ? config.conflictRule : 'left';
  var separator = config.conflictSeparator === undefined || config.conflictSeparator === null ? ' | ' : String(config.conflictSeparator);
  var exact = config.exactMatch === true;
  // VLOOKUP's behaviour, on request: left and inner joins use the first match only. Right and
  // full joins always keep every right row.
  var firstOnly = config.duplicates === 'first' && (joinType === 'left' || joinType === 'inner');
  var wanted = null;
  if (Array.isArray(config.rightColumns) && config.rightColumns.length) {
    wanted = mergeFlowUniqueList_(config.rightColumns).map(function (name) { return name.toLowerCase(); });
  }

  var i;
  var j;

  // Which right-hand columns share a name with a left-hand column.
  var sharedByRightIndex = {};
  var rightOnly = [];
  var rightTaken = 0;
  for (j = 0; j < right.headers.length; j++) {
    if (j === rightKey) continue;
    if (wanted && wanted.indexOf(right.headers[j].toLowerCase()) === -1) continue;
    rightTaken++;
    var leftMatch = mergeFlowIndexOfHeader_(left.headers, right.headers[j]);
    if (leftMatch !== -1) {
      sharedByRightIndex[j] = leftMatch;
    } else {
      rightOnly.push(j);
    }
  }
  if (wanted && rightTaken === 0) {
    throw new Error('Choose at least one column to bring from "' + config.rightSheet + '".');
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
  headers = mergeFlowUniqueNames_(headers);

  // Rows of the right sheet that match nothing keep their key, in the left key column.
  var leftKeySlot = -1;
  for (i = 0; i < layout.length && leftKeySlot === -1; i++) {
    if (layout[i].from !== 'right' && layout[i].index === leftKey) leftKeySlot = i;
  }

  var leftRows = left.rows.filter(function (row) { return !mergeFlowIsBlankRow_(row); });
  var rightRows = right.rows.filter(function (row) { return !mergeFlowIsBlankRow_(row); });

  // Index the right side by key. A key may map to several rows.
  var rightIndex = {};
  var rightKeysUsed = {};
  var rightDuplicateKeys = 0;

  for (i = 0; i < rightRows.length; i++) {
    var key = mergeFlowKeyText_(rightRows[i][rightKey], exact);
    if (!key) continue;
    if (!rightIndex[key]) rightIndex[key] = [];
    else rightDuplicateKeys++;
    rightIndex[key].push(i);
  }

  var rows = [];
  var stats = {
    leftRows: leftRows.length,
    rightRows: rightRows.length,
    matchedPairs: 0,
    leftMatched: 0,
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
    if (!leftRow && rightRow && leftKeySlot !== -1) {
      out[leftKeySlot] = valueOr_(rightRow[rightKey], '');
    }
    rows.push(out);
  }

  for (i = 0; i < leftRows.length; i++) {
    var leftRow = leftRows[i];
    var leftKeyText = mergeFlowKeyText_(leftRow[leftKey], exact);

    if (!leftKeyText) {
      stats.blankLeftKeys++;
      stats.leftUnmatched++;
      if (joinType === 'left' || joinType === 'full') emit(leftRow, null);
      continue;
    }

    var matches = rightIndex[leftKeyText];
    if (matches && matches.length) {
      rightKeysUsed[leftKeyText] = true;
      stats.leftMatched++;
      var used = firstOnly ? matches.slice(0, 1) : matches;
      for (j = 0; j < used.length; j++) {
        emit(leftRow, rightRows[used[j]]);
        stats.matchedPairs++;
      }
    } else {
      stats.leftUnmatched++;
      if (joinType === 'left' || joinType === 'full') emit(leftRow, null);
    }
  }

  for (i = 0; i < rightRows.length; i++) {
    var rightRowKey = mergeFlowKeyText_(rightRows[i][rightKey], exact);
    if (rightRowKey && rightKeysUsed[rightRowKey]) continue;
    if (!rightRowKey) stats.blankRightKeys++;
    stats.rightUnmatched++;
    if (joinType === 'right' || joinType === 'full') emit(null, rightRows[i]);
  }

  var warnings = [];
  if (rightDuplicateKeys) {
    warnings.push(rightDuplicateKeys + ' row(s) of "' + config.rightSheet + '" repeat a key that appears earlier in it; ' +
      (firstOnly ? 'only the first match was used.' : 'every match got its own row.'));
  }
  if (stats.truncated) {
    warnings.push('The join would produce more than ' + MERGEFLOW_MAX_JOIN_ROWS.toLocaleString('en-US') +
      ' rows, so it cannot be written. Narrow the data, or use the first match only.');
  }

  var label = joinType.charAt(0).toUpperCase() + joinType.slice(1);
  return {
    target: target,
    header: headers,
    headers: headers,
    rows: rows,
    width: headers.length,
    addBelow: false,
    stats: stats,
    joinType: joinType,
    conflictRule: rule,
    sharedColumns: Object.keys(sharedByRightIndex).length,
    warnings: warnings,
    summary: label + ' join wrote ' + rows.length + ' row(s) to "' + target + '": ' + stats.leftMatched + ' of ' +
      stats.leftRows + ' left row(s) matched, ' + stats.rightUnmatched + ' right row(s) matched nothing; ' +
      stats.conflicts + ' value conflict(s) settled by the "' + rule + '" rule.'
  };
}

/**
 * Builds the appended table without writing it.
 * With column names in row 1 the columns are matched by name, so sheets may order them
 * differently; without, rows are copied as they are.
 */
function mergeFlowBuildAppend_(config) {
  var sourceSheets = mergeFlowUniqueList_(config && config.sourceSheets);
  if (!sourceSheets.length) throw new Error('Choose at least one source sheet.');
  var target = mergeFlowCheckTarget_(config.targetSheetName, sourceSheets);

  var errors = [];
  var tables = [];
  for (var i = 0; i < sourceSheets.length; i++) {
    var name = sourceSheets[i];
    var sheet = mergeFlowFindSheet_(name);
    if (!sheet) { errors.push('Sheet "' + name + '" was not found.'); continue; }
    var values = mergeFlowReadValues_(sheet);
    if (!values.length) { errors.push('Sheet "' + name + '" has no data.'); continue; }
    tables.push({ name: name, values: values });
  }
  if (!tables.length) throw new Error('None of the selected source sheets hold any data. ' + errors.join(' '));

  var built = mergeFlowStack_(tables, target, config, errors);
  built.summary = 'Appended ' + built.rows.length + ' row(s) and ' + built.width + ' column(s) from ' + built.perSheet.length +
    ' sheet(s) (' + built.perSheet.map(function (entry) { return entry.name + ': ' + entry.rows; }).join(', ') + ') into "' +
    target + '"' + (built.addBelow ? ', below the rows already there.' : '.');
  return built;
}

/**
 * Builds the rows of an import from another spreadsheet without writing them.
 */
function mergeFlowBuildImport_(config) {
  mergeFlowRequireCrossSpreadsheet_();
  var external = mergeFlowOpenExternal_(config.externalSpreadsheetId);
  var sheetName = String(config.externalSheetName || '');
  var sheet = external.getSheetByName(sheetName);
  if (!sheet) {
    throw new Error('The spreadsheet "' + external.getName() + '" has no sheet named "' + sheetName + '". Click "Load sheets" and choose one.');
  }

  var sameFile = external.getId() === SpreadsheetApp.getActiveSpreadsheet().getId();
  var target = mergeFlowCheckTarget_(config.targetSheetName, sameFile ? [sheetName] : []);
  var values = mergeFlowReadValues_(sheet);
  if (!values.length) throw new Error('Sheet "' + sheetName + '" of "' + external.getName() + '" is empty.');

  var built = mergeFlowStack_([{ name: sheetName, values: values }], target, {
    includeHeaders: config.includeHeaders,
    clearTarget: config.clearTarget,
    skipEmptyRows: config.skipEmptyRows,
    addSourceColumn: false
  }, []);
  built.externalName = external.getName();
  built.externalSheet = sheetName;
  built.summary = 'Imported ' + built.rows.length + ' row(s) and ' + built.width + ' column(s) (values only) from "' +
    external.getName() + '" › "' + sheetName + '" into "' + target + '"' + (built.addBelow ? ', below the rows already there.' : '.');
  return built;
}

/**
 * Stacks tables ({ name, values }) for the append and the import.
 * Returns { target, header, rows, width, perSheet, errors, warnings, addBelow, newHeaderColumns, existingWidth }.
 */
function mergeFlowStack_(tables, target, config, errors) {
  var includeHeaders = config.includeHeaders !== false;
  var addSource = config.addSourceColumn === true;
  var skipEmpty = config.skipEmptyRows !== false;
  var replace = config.clearTarget !== false;
  var targetSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(target);
  var addBelow = !replace && !!targetSheet && targetSheet.getLastRow() > 0;
  var warnings = errors.slice();
  var rows = [];
  var perSheet = [];
  var header = null;
  var newHeaderColumns = [];
  var existingWidth = 0;
  var width = 0;
  var t;
  var r;

  if (includeHeaders) {
    // Rows added below an existing sheet keep its columns; new columns are added on the right.
    var existing = addBelow ? mergeFlowReadHeader_(targetSheet) : [];
    existingWidth = existing.length;
    header = existing.slice();
    for (t = 0; t < tables.length; t++) {
      tables[t].header = mergeFlowHeaderNames_(tables[t].values[0]);
      for (var h = 0; h < tables[t].header.length; h++) {
        if (mergeFlowIndexOfHeader_(header, tables[t].header[h]) === -1) header.push(tables[t].header[h]);
      }
    }
    if (addSource && mergeFlowIndexOfHeader_(header, MERGEFLOW_SOURCE_COLUMN) === -1) header.push(MERGEFLOW_SOURCE_COLUMN);
    newHeaderColumns = header.slice(existingWidth);

    if (tables.length > 1) {
      var partial = header.filter(function (name) {
        if (name === MERGEFLOW_SOURCE_COLUMN) return false;
        var holders = tables.filter(function (table) { return mergeFlowIndexOfHeader_(table.header, name) !== -1; }).length;
        return holders > 0 && holders < tables.length;
      });
      if (partial.length) {
        warnings.push('Columns that only some sheets have are left blank for the others: ' +
          partial.slice(0, 8).join(', ') + (partial.length > 8 ? '…' : '') + '.');
      }
    }

    var sourceIndex = addSource ? mergeFlowIndexOfHeader_(header, MERGEFLOW_SOURCE_COLUMN) : -1;
    for (t = 0; t < tables.length; t++) {
      var positions = tables[t].header.map(function (name) { return mergeFlowIndexOfHeader_(header, name); });
      var taken = 0;
      for (r = 1; r < tables[t].values.length; r++) {
        var row = tables[t].values[r];
        if (skipEmpty && mergeFlowIsBlankRow_(row)) continue;
        var out = header.map(function () { return ''; });
        for (var c = 0; c < positions.length; c++) out[positions[c]] = valueOr_(row[c], '');
        if (sourceIndex !== -1) out[sourceIndex] = tables[t].name;
        rows.push(out);
        taken++;
      }
      perSheet.push({ name: tables[t].name, rows: taken });
    }
    width = header.length;
  } else {
    var dataWidth = 0;
    for (t = 0; t < tables.length; t++) {
      for (r = 0; r < tables[t].values.length; r++) dataWidth = Math.max(dataWidth, tables[t].values[r].length);
    }
    for (t = 0; t < tables.length; t++) {
      var count = 0;
      for (r = 0; r < tables[t].values.length; r++) {
        var plain = tables[t].values[r];
        if (skipEmpty && mergeFlowIsBlankRow_(plain)) continue;
        var copy = plain.slice();
        while (copy.length < dataWidth) copy.push('');
        if (addSource) copy.push(tables[t].name);
        rows.push(copy);
        count++;
      }
      perSheet.push({ name: tables[t].name, rows: count });
    }
    width = dataWidth + (addSource ? 1 : 0);
  }

  return {
    target: target,
    header: header,
    rows: rows,
    width: width,
    perSheet: perSheet,
    errors: errors,
    warnings: warnings,
    addBelow: addBelow,
    newHeaderColumns: newHeaderColumns,
    existingWidth: existingWidth,
    headerFrom: includeHeaders ? 'row 1 of each sheet, matched by name' : ''
  };
}

/**
 * Builds the consolidated table without writing it: one row per group with a row count and the
 * chosen calculations of each value column.
 */
function mergeFlowBuildConsolidation_(config) {
  var sources = mergeFlowUniqueList_(config && config.sourceSheets);
  if (!sources.length) throw new Error('Choose at least one source sheet.');
  var target = mergeFlowCheckTarget_(config.targetSheetName, sources);

  var groupColumns = mergeFlowUniqueList_(config.groupColumns);
  var numericColumns = mergeFlowUniqueList_(config.numericColumns);
  // Version 1.0 sent includeAverages instead of a list of calculations.
  var calculations = Array.isArray(config.calculations)
    ? mergeFlowUniqueList_(config.calculations).filter(function (name) { return MERGEFLOW_CALCULATIONS[name]; })
    : ['sum'].concat(config.includeAverages ? ['average'] : []);

  if (!groupColumns.length && !numericColumns.length) {
    throw new Error('Choose the columns to group by, the numeric columns to aggregate, or both.');
  }
  if (numericColumns.length && !calculations.length) {
    throw new Error('Choose at least one calculation (sum, average, count, minimum or maximum).');
  }
  for (var g = 0; g < groupColumns.length; g++) {
    if (mergeFlowIndexOfHeader_(numericColumns, groupColumns[g]) !== -1) {
      throw new Error('"' + groupColumns[g] + '" cannot be both a group column and a numeric column.');
    }
  }

  var tables = sources.map(function (name) {
    var table = mergeFlowReadTable_(mergeFlowRequireSheet_(name));
    var find = function (column) {
      var index = mergeFlowIndexOfHeader_(table.headers, column);
      if (index === -1) throw new Error('Sheet "' + name + '" has no column "' + column + '". Every source sheet needs the chosen columns.');
      return index;
    };
    return { rows: table.rows, groupIndexes: groupColumns.map(find), valueIndexes: numericColumns.map(find) };
  });

  var groups = {};
  var order = [];
  var rowsRead = 0;
  var ignored = 0;

  tables.forEach(function (table) {
    table.rows.forEach(function (row) {
      if (mergeFlowIsBlankRow_(row)) return;
      rowsRead++;
      var groupValues = table.groupIndexes.map(function (index) {
        return typeof row[index] === 'string' ? row[index].trim() : valueOr_(row[index], '');
      });
      // JSON keys, so "a|b" + "c" and "a" + "b|c" stay two groups.
      var key = JSON.stringify(groupValues.map(function (value) {
        return dataOpsIsDate_(value) ? 'date:' + value.getTime() : typeof value + ':' + String(value);
      }));
      if (!groups[key]) {
        groups[key] = { values: groupValues, rows: 0, stats: numericColumns.map(function () { return { sum: 0, count: 0, min: null, max: null }; }) };
        order.push(key);
      }
      var group = groups[key];
      group.rows++;
      table.valueIndexes.forEach(function (index, n) {
        var number = mergeFlowToNumber_(row[index]);
        if (number === null) {
          if (!mergeFlowIsBlank_(row[index])) ignored++;
          return;
        }
        var stat = group.stats[n];
        stat.sum += number;
        stat.count++;
        stat.min = stat.min === null ? number : Math.min(stat.min, number);
        stat.max = stat.max === null ? number : Math.max(stat.max, number);
      });
    });
  });

  var columns = groupColumns.slice();
  columns.push('Rows');
  numericColumns.forEach(function (column) {
    calculations.forEach(function (calc) { columns.push(MERGEFLOW_CALCULATIONS[calc] + ' of ' + column); });
  });
  columns = mergeFlowUniqueNames_(columns);

  var rows = order.map(function (key) { return groups[key]; })
    .sort(function (a, b) { return mergeFlowCompareGroups_(a.values, b.values); })
    .map(function (group) {
      var out = group.values.slice();
      out.push(group.rows);
      group.stats.forEach(function (stat) {
        calculations.forEach(function (calc) {
          if (calc === 'count') out.push(stat.count);
          else if (!stat.count) out.push('');
          else if (calc === 'sum') out.push(mergeFlowCleanNumber_(stat.sum));
          else if (calc === 'average') out.push(mergeFlowCleanNumber_(stat.sum / stat.count));
          else out.push(calc === 'min' ? stat.min : stat.max);
        });
      });
      return out;
    });

  var warnings = [];
  if (ignored) {
    warnings.push(ignored + ' value(s) in the numeric columns are not numbers (text, dates or TRUE/FALSE) and were not counted.');
  }

  return {
    target: target,
    header: columns,
    columns: columns,
    rows: rows,
    width: columns.length,
    addBelow: false,
    groups: rows.length,
    sources: sources,
    groupColumns: groupColumns,
    numericColumns: numericColumns,
    calculations: calculations,
    warnings: warnings,
    summary: 'Consolidated ' + rows.length + ' group(s) from ' + rowsRead + ' row(s) of ' + sources.length +
      ' sheet(s) into "' + target + '".'
  };
}

/**
 * Numbers, and text that is a plain number ("12.5"); anything else ("12abc", dates, TRUE) is not counted.
 */
function mergeFlowToNumber_(value) {
  if (typeof value === 'number') return isFinite(value) ? value : null;
  if (typeof value !== 'string') return null;
  var text = value.trim();
  return /^[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?$/.test(text) ? Number(text) : null;
}

/**
 * Removes floating-point noise (0.1 + 0.2 = 0.3) while keeping 15 significant digits, as Sheets shows.
 */
function mergeFlowCleanNumber_(value) {
  return isFinite(value) ? Number(value.toPrecision(15)) : value;
}

/**
 * Orders groups: numbers and dates ascending, then TRUE/FALSE, then text A to Z, blanks last.
 */
function mergeFlowCompareGroups_(a, b) {
  var rank = function (value) {
    if (value === '' || value === null || value === undefined) return 3;
    if (typeof value === 'number' || dataOpsIsDate_(value)) return 0;
    return typeof value === 'boolean' ? 1 : 2;
  };
  for (var i = 0; i < a.length; i++) {
    var x = a[i];
    var y = b[i];
    if (rank(x) !== rank(y)) return rank(x) - rank(y);
    if (rank(x) === 0) {
      var dx = dataOpsIsDate_(x) ? x.getTime() : x;
      var dy = dataOpsIsDate_(y) ? y.getTime() : y;
      if (dx !== dy) return dx - dy;
    } else if (rank(x) !== 3) {
      var order = String(x).localeCompare(String(y));
      if (order) return order;
    }
  }
  return 0;
}

/* --------------------------------------------------------------- previews */

/**
 * A cell as preview text: dates in the spreadsheet's time zone (not UTC, which put a date on the
 * previous day east of Greenwich), TRUE/FALSE, everything else as it reads.
 */
function mergeFlowPreviewCell_(cell) {
  if (dataOpsIsDate_(cell)) {
    var timeZone = mergeFlowTimeZone_();
    var time = Utilities.formatDate(cell, timeZone, 'HH:mm');
    return Utilities.formatDate(cell, timeZone, time === '00:00' ? 'yyyy-MM-dd' : 'yyyy-MM-dd HH:mm');
  }
  if (typeof cell === 'boolean') return cell ? 'TRUE' : 'FALSE';
  return cell === null || cell === undefined ? '' : String(cell);
}

/**
 * The first rows of a built table (as many as the "Max preview rows" setting), as text.
 */
function mergeFlowPreviewResult_(built, extra) {
  var limit = getMergeFlowSettings().maxPreviewRows;
  var sample = [];
  for (var i = 0; i < built.rows.length && i < limit; i++) {
    sample.push(built.rows[i].map(mergeFlowPreviewCell_));
  }

  var target = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(built.target);
  var result = {
    success: true,
    headers: built.header ? built.header.map(String) : null,
    rowCount: built.rows.length,
    columnCount: built.width,
    shown: sample.length,
    truncated: built.rows.length > sample.length,
    sample: sample,
    warnings: built.warnings || [],
    addBelow: built.addBelow === true,
    targetSheetName: built.target,
    targetExistingRows: target ? Math.max(0, target.getLastRow()) : 0
  };
  Object.keys(extra || {}).forEach(function (key) { result[key] = extra[key]; });
  return result;
}

/**
 * Shows what an append would produce. Writes nothing.
 */
function previewAppend(config) {
  try {
    var validation = validateMergeConfig(config || {}, 'append');
    if (!validation.isValid) {
      return { success: false, error: validation.errors.join('. ') + '.' };
    }

    var built = mergeFlowBuildAppend_(config);
    return mergeFlowPreviewResult_(built, {
      perSheet: built.perSheet,
      errors: built.errors,
      headerFrom: built.headerFrom
    });

  } catch (error) {
    return { success: false, error: mergeFlowErrorText_(error) };
  }
}

/**
 * Shows what an import would produce. Opens the other spreadsheet read-only and writes nothing.
 */
function previewImport(config) {
  try {
    var validation = validateMergeConfig(config || {}, 'import');
    if (!validation.isValid) {
      return { success: false, error: validation.errors.join('. ') + '.' };
    }

    var built = mergeFlowBuildImport_(config);
    return mergeFlowPreviewResult_(built, {
      externalSpreadsheet: built.externalName,
      externalSheet: built.externalSheet
    });

  } catch (error) {
    return { success: false, error: mergeFlowErrorText_(error) };
  }
}

/**
 * Shows what a consolidation would produce. Writes nothing.
 */
function previewConsolidate(config) {
  try {
    var validation = validateMergeConfig(config || {}, 'consolidate');
    if (!validation.isValid) {
      return { success: false, error: validation.errors.join('. ') + '.' };
    }

    var built = mergeFlowBuildConsolidation_(config);
    return mergeFlowPreviewResult_(built, {
      columns: built.columns,
      groups: built.groups
    });

  } catch (error) {
    return { success: false, error: mergeFlowErrorText_(error) };
  }
}

/**
 * Shows what the join would produce. Writes nothing.
 */
function previewJoin(config) {
  try {
    var validation = validateMergeConfig(config || {}, 'join');
    if (!validation.isValid) {
      return { success: false, error: validation.errors.join('. ') + '.' };
    }

    var built = mergeFlowBuildJoin_(config);
    return mergeFlowPreviewResult_(built, {
      joinType: built.joinType,
      conflictRule: built.conflictRule,
      sharedColumns: built.sharedColumns,
      stats: built.stats
    });

  } catch (error) {
    return { success: false, error: mergeFlowErrorText_(error) };
  }
}

/* --------------------------------------------------------- writing results */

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
  if (rows > 0) {
    var confirmation = dataOpsConfirmDestructive_(label, whatWillHappen, [{ name: targetSheetName, rows: rows }]);
    if (!confirmation.proceed) {
      return { proceed: false, message: confirmation.message };
    }
  }

  // The whole sheet as it is now, formulas as formulas and text as text, so undo puts back
  // exactly this and removes every row the merge added (an empty sheet is emptied again).
  return {
    proceed: true,
    snapshot: dataOpsSaveSnapshot_(label, [{
      kind: 'sheet',
      sheetName: targetSheetName,
      values: mergeFlowSheetContents_(existing)
    }])
  };
}

/**
 * The contents of a sheet in a form that writes back exactly: formula text where a cell holds a
 * formula, protected text, numbers, booleans and dates as they are.
 */
function mergeFlowSheetContents_(sheet) {
  var lastRow = sheet.getLastRow();
  var lastColumn = sheet.getLastColumn();
  if (lastRow < 1 || lastColumn < 1) return [];
  var range = sheet.getRange(1, 1, lastRow, lastColumn);
  var values = range.getValues();
  var formulas = range.getFormulas();
  return values.map(function (row, r) {
    return row.map(function (value, c) {
      return formulas[r][c] ? formulas[r][c] : mergeFlowProtectText_(value);
    });
  });
}

/**
 * Text cells stay text when written: Sheets would turn "00123", "2024-01-05", "TRUE" or "=A1"
 * written as a value into a number, date, boolean or formula (a formula from an imported sheet
 * would run in this one). A leading apostrophe, which Sheets hides, keeps them as they were.
 */
function mergeFlowProtectText_(value) {
  if (typeof value !== 'string') return valueOr_(value, '');
  return /^\s*[=+\-@'#]/.test(value) || /\d/.test(value) || /^\s*(true|false)\s*$/i.test(value) ? "'" + value : value;
}

/**
 * Writes a built table: replacing the target's contents, or below its existing rows.
 */
function mergeFlowWriteResult_(built) {
  var sheet = getOrCreateSheet(built.target);

  if (!built.addBelow) {
    sheet.clearContents();
    mergeFlowWriteRows_(sheet, 1, 1, built.header ? [built.header].concat(built.rows) : built.rows);
  } else {
    if (built.header && built.newHeaderColumns.length) {
      mergeFlowWriteRows_(sheet, 1, built.existingWidth + 1, [built.newHeaderColumns]);
    }
    mergeFlowWriteRows_(sheet, sheet.getLastRow() + 1, 1, built.rows);
  }

  if (built.header && built.header.length) {
    sheet.getRange(1, 1, 1, built.header.length).setFontWeight('bold');
    if (sheet.getFrozenRows() === 0) sheet.setFrozenRows(1);
  }
  return sheet;
}

/**
 * One setValues call; the sheet grows first when the block does not fit (Sheets rejects ranges
 * outside the grid, which made results over 1,000 rows or 26 columns fail on a new sheet).
 */
function mergeFlowWriteRows_(sheet, startRow, startColumn, rows) {
  if (!rows.length) return;
  var width = 1;
  rows.forEach(function (row) { width = Math.max(width, row.length); });
  var values = rows.map(function (row) {
    var out = row.map(mergeFlowProtectText_);
    while (out.length < width) out.push('');
    return out;
  });
  dataOpsEnsureSize_(sheet, startRow + values.length - 1, startColumn + width - 1);
  sheet.getRange(startRow, startColumn, values.length, width).setValues(values);
}

/* ------------------------------------------------------- other spreadsheets */

/**
 * The ID in a spreadsheet link (".../spreadsheets/d/<id>/edit", ".../u/1/d/<id>", "...?id=<id>")
 * or a bare ID.
 */
function mergeFlowParseSpreadsheetId_(text) {
  var value = String(text === null || text === undefined ? '' : text).trim();
  var fromUrl = /\/d\/([a-zA-Z0-9_-]{20,})/.exec(value) || /[?&]id=([a-zA-Z0-9_-]{20,})/.exec(value);
  if (fromUrl) return fromUrl[1];
  return /^[a-zA-Z0-9_-]{20,}$/.test(value) ? value : null;
}

function mergeFlowOpenExternal_(urlOrId) {
  var id = mergeFlowParseSpreadsheetId_(urlOrId);
  if (!id) {
    throw new Error('Paste the link of the spreadsheet (https://docs.google.com/spreadsheets/d/...) or its ID.');
  }
  try {
    return SpreadsheetApp.openById(id);
  } catch (error) {
    throw new Error('Could not open that spreadsheet. Check the link and that your Google account can open it. Details: ' +
      mergeFlowErrorText_(error));
  }
}

function mergeFlowRequireCrossSpreadsheet_() {
  if (!getMergeFlowSettings().enableCrossSpreadsheetMerge) {
    throw new Error('Importing from other spreadsheets is turned off in Settings for this spreadsheet.');
  }
}
