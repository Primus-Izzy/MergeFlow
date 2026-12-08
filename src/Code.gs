/**
 * MergeFlow - Google Sheets Data Merging and Consolidation Add-on
 * Author: Isreal Oyarinde
 * 
 * A comprehensive data merging solution that allows users to:
 * - Append data from multiple sheets into a master sheet
 * - Perform VLOOKUP/INDEX-MATCH style joins between sheets
 * - Consolidate data with aggregation functions
 * - Merge data across different spreadsheets
 * - Preview merge results before applying changes
 * - Handle data type conflicts and missing values
 */

var MERGEFLOW_VERSION = '1.1.0';
var MERGEFLOW_SETTINGS_KEY = 'MF_settings';
// Version 1.0 kept the whole history, with every merge's configuration, in this one property,
// which overflowed the 9 KB property limit after a few dozen merges. It is converted on first read.
var MERGEFLOW_LEGACY_HISTORY_KEY = 'MF_mergeHistory';
var MERGEFLOW_HISTORY_PREFIX = 'MF_history_';
var MERGEFLOW_TABS = ['append', 'join', 'consolidate', 'import', 'history'];
var MERGEFLOW_DEFAULT_SETTINGS = {
  maxPreviewRows: 10,
  defaultIncludeHeaders: true,
  defaultClearTarget: true,
  enableCrossSpreadsheetMerge: true,
  maxMergeHistory: 50
};
// Orders history entries written in the same millisecond by one run.
var mergeFlowHistorySequence_ = 0;

function onInstall(e) {
  onOpen(e);
}

function onOpen(e) {
  const ui = SpreadsheetApp.getUi();
  ui.createAddonMenu()
    .addItem('🔧 Open Merge Center', 'showSidebar')
    .addSeparator()
    .addItem('📋 Append Data', 'showAppendDialog')
    .addItem('🔗 Join Data', 'showJoinDialog')
    .addItem('📊 Consolidate Data', 'showConsolidateDialog')
    .addItem('📥 Import from Another Spreadsheet', 'showImportDialog')
    .addSeparator()
    .addItem('↩️ Undo Last Merge', 'undoLastMergeFromMenu')
    .addItem('⚙️ Settings', 'showSettings')
    .addItem('❓ Help', 'showHelp')
    .addToUi();
}

function showSidebar() {
  openMergeCenter_('append');
}

function showAppendDialog() {
  openMergeCenter_('append');
}

function showJoinDialog() {
  openMergeCenter_('join');
}

function showConsolidateDialog() {
  openMergeCenter_('consolidate');
}

function showImportDialog() {
  openMergeCenter_('import');
}

/**
 * Opens the Merge Center on one of its tabs. Sidebars are always 300 px wide, so no width is set.
 */
function openMergeCenter_(tab) {
  const template = HtmlService.createTemplateFromFile('Sidebar');
  template.initialTab = MERGEFLOW_TABS.indexOf(tab) !== -1 ? tab : 'append';
  SpreadsheetApp.getUi().showSidebar(template.evaluate().setTitle('MergeFlow - Data Merge Center'));
}

function showSettings() {
  const html = HtmlService.createHtmlOutputFromFile('Settings').setWidth(460).setHeight(520);
  SpreadsheetApp.getUi().showModalDialog(html, 'MergeFlow Settings');
}

function showHelp() {
  const template = HtmlService.createTemplateFromFile('Help');
  template.version = MERGEFLOW_VERSION;
  SpreadsheetApp.getUi().showModalDialog(template.evaluate().setWidth(640).setHeight(560), 'MergeFlow Help');
}

/**
 * Menu entry: undoes the most recent merge that has not been undone yet, after confirming.
 */
function undoLastMergeFromMenu() {
  const ui = SpreadsheetApp.getUi();
  const history = getUndoHistory();
  const pending = (history.snapshots || []).filter(function (snapshot) { return !snapshot.restored; });

  if (!history.success || pending.length === 0) {
    ui.alert('Undo Last Merge', history.success ? 'There is no merge left to undo.' : history.error, ui.ButtonSet.OK);
    return;
  }

  const last = pending[0];
  const answer = ui.alert(
    'Undo Last Merge',
    'Undo "' + last.label + '" on ' + last.sheets.join(', ') + ' (' + last.createdText + ')?\n\n' +
      'The sheet gets back the contents it had before that merge. Changes made to it since then are replaced.',
    ui.ButtonSet.YES_NO
  );
  if (answer !== ui.Button.YES) return;

  const result = undoLastOperation();
  ui.alert('Undo Last Merge', result.success ? result.message : result.error, ui.ButtonSet.OK);
}

/**
 * Get available sheets in the current spreadsheet
 */
function getAvailableSheets() {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const sheetInfo = mergeFlowUserSheets_().map(sheet => ({
      name: sheet.getName(),
      id: sheet.getSheetId(),
      rowCount: sheet.getLastRow(),
      columnCount: sheet.getLastColumn(),
      hasData: sheet.getLastRow() > 0
    }));

    return {
      success: true,
      sheets: sheetInfo,
      spreadsheetId: spreadsheet.getId(),
      spreadsheetName: spreadsheet.getName()
    };

  } catch (error) {
    console.error('Error getting available sheets:', error);
    return { success: false, error: mergeFlowErrorText_(error) };
  }
}

/**
 * The user's sheets, without the hidden sheet MergeFlow keeps its undo points in.
 */
function mergeFlowUserSheets_() {
  return SpreadsheetApp.getActiveSpreadsheet().getSheets().filter(function (sheet) {
    return !dataOpsIsInternalSheet_(sheet.getName());
  });
}

/**
 * Get column headers from a specific sheet
 */
function getSheetHeaders(sheetName) {
  try {
    const sheet = mergeFlowRequireSheet_(sheetName);
    const lastColumn = sheet.getLastColumn();
    if (lastColumn === 0 || sheet.getLastRow() === 0) {
      return { success: true, headers: [], totalColumns: 0, totalRows: 0 };
    }

    // The same names the merges use: a blank header is "Column C", a repeated one gets " (2)".
    const names = mergeFlowHeaderNames_(sheet.getRange(1, 1, 1, lastColumn).getValues()[0]);
    const headerInfo = names.map((name, index) => ({
      name: name,
      index: index,
      column: columnToLetter_(index + 1)
    }));

    return {
      success: true,
      headers: headerInfo,
      totalColumns: lastColumn,
      totalRows: sheet.getLastRow()
    };

  } catch (error) {
    console.error('Error getting sheet headers:', error);
    return { success: false, error: mergeFlowErrorText_(error) };
  }
}

/**
 * The column names every one of the given sheets has (row 1), for the Consolidate tab.
 */
function getCommonHeaders(sheetNames) {
  try {
    const names = mergeFlowUniqueList_(sheetNames);
    const lists = names.map(function (name) {
      const sheet = mergeFlowRequireSheet_(name);
      const lastColumn = sheet.getLastColumn();
      return lastColumn && sheet.getLastRow() ? mergeFlowHeaderNames_(sheet.getRange(1, 1, 1, lastColumn).getValues()[0]) : [];
    });
    const common = lists.length ? lists[0].filter(function (header) {
      return lists.every(function (list) { return mergeFlowIndexOfHeader_(list, header) !== -1; });
    }) : [];
    return { success: true, common: common };
  } catch (error) {
    return { success: false, error: mergeFlowErrorText_(error), common: [] };
  }
}

/**
 * Converts a 1-based column number to its A1 column letters.
 * Handles columns past Z (27 -> AA), which String.fromCharCode(65 + n) did not.
 * @param {number} column - 1-based column number
 * @return {string} Column letters
 */
function columnToLetter_(column) {
  let letters = '';
  let remaining = column;

  while (remaining > 0) {
    const modulo = (remaining - 1) % 26;
    letters = String.fromCharCode(65 + modulo) + letters;
    remaining = Math.floor((remaining - modulo - 1) / 26);
  }

  return letters;
}

/**
 * Returns a value unless it is genuinely absent.
 * Unlike `value || fallback` this preserves legitimate 0, false and ''
 * values, which the previous code silently replaced with blanks.
 * @param {*} value - Value to test
 * @param {*} fallback - Value to use when absent
 * @return {*} value or fallback
 */
function valueOr_(value, fallback) {
  return (value === undefined || value === null) ? fallback : value;
}

/**
 * Append data from multiple sheets to a target sheet
 */
function appendData(config) {
  return mergeFlowExecute_('APPEND', config, 'append', mergeFlowBuildAppend_, function (built) {
    return {
      label: 'Append into sheet',
      whatWillHappen: 'Appending writes ' + built.rows.length + ' row(s) here' +
        (built.addBelow ? ', below the rows already there' : ', after clearing what is already there') + ':',
      extra: {
        sourceSheets: built.perSheet.map(function (entry) {
          return { name: entry.name, rowsAppended: entry.rows, success: true };
        }),
        totalRowsAppended: built.rows.length,
        columns: built.width,
        addedBelow: built.addBelow,
        errors: built.errors
      }
    };
  });
}

/**
 * Joins two sheets on a key column, using the join type and conflict rule the
 * user chose. The join itself is built in Join.gs; this writes the result,
 * after confirming and storing an undo point.
 */
function joinData(config) {
  return mergeFlowExecute_('JOIN', config, 'join', function (joinConfig) {
    const built = mergeFlowBuildJoin_(joinConfig);
    if (built.stats.truncated) {
      throw new Error('The join would produce more than ' + MERGEFLOW_MAX_JOIN_ROWS.toLocaleString('en-US') +
        ' rows, usually because a key appears many times on both sides. Nothing was written. ' +
        'Narrow the data, or use "first match only".');
    }
    if (built.rows.length === 0) {
      throw new Error('The join produced no rows. With join type "' + built.joinType +
        '", ' + built.stats.leftUnmatched + ' left row(s) and ' +
        built.stats.rightUnmatched + ' right row(s) had no counterpart.');
    }
    return built;
  }, function (built) {
    return {
      label: 'Join result',
      whatWillHappen: 'The join writes ' + built.rows.length + ' row(s) and ' +
        built.headers.length + ' column(s) over this sheet:',
      extra: {
        leftSheet: joinSafe_(config, 'leftSheet'),
        rightSheet: joinSafe_(config, 'rightSheet'),
        joinType: built.joinType,
        conflictRule: built.conflictRule,
        matchedRows: built.stats.matchedPairs,
        outputRows: built.rows.length,
        outputColumns: built.headers.length,
        conflictsResolved: built.stats.conflicts,
        leftUnmatched: built.stats.leftUnmatched,
        rightUnmatched: built.stats.rightUnmatched,
        rightDuplicateKeys: built.stats.rightDuplicateKeys,
        totalLeftRows: built.stats.leftRows,
        totalRightRows: built.stats.rightRows
      }
    };
  });
}

function joinSafe_(config, key) {
  return config && config[key] !== undefined ? String(config[key]) : '';
}

/**
 * Consolidate data from multiple sheets with aggregation
 */
function consolidateData(config) {
  return mergeFlowExecute_('CONSOLIDATE', config, 'consolidate', function (consolidateConfig) {
    const built = mergeFlowBuildConsolidation_(consolidateConfig);
    if (built.rows.length === 0) {
      throw new Error('The selected sheets produced no groups to consolidate: they have no data rows.');
    }
    return built;
  }, function (built) {
    return {
      label: 'Write consolidated data',
      whatWillHappen: 'This writes ' + built.rows.length + ' consolidated row(s) over this sheet:',
      extra: {
        sourceSheets: built.sources,
        consolidatedRows: built.rows.length,
        groupColumns: built.groupColumns,
        numericColumns: built.numericColumns,
        calculations: built.calculations
      }
    };
  });
}

/**
 * Lists the sheets of another spreadsheet without writing anything (replaces "Test Connection",
 * which imported the whole sheet into a new "test_import_temp" sheet).
 */
function inspectExternalSpreadsheet(urlOrId) {
  try {
    mergeFlowRequireCrossSpreadsheet_();
    const external = mergeFlowOpenExternal_(urlOrId);
    return {
      success: true,
      id: external.getId(),
      name: external.getName(),
      sheets: external.getSheets().map(function (sheet) {
        return { name: sheet.getName(), rows: sheet.getLastRow(), columns: sheet.getLastColumn() };
      })
    };
  } catch (error) {
    return { success: false, error: mergeFlowErrorText_(error) };
  }
}

/**
 * Import data from external spreadsheet: the values of one of its sheets, appended to or replacing
 * a sheet here. Confirmed and undoable like the other merges.
 */
function importFromExternalSpreadsheet(config) {
  return mergeFlowExecute_('IMPORT', config, 'import', mergeFlowBuildImport_, function (built) {
    return {
      label: 'Import into sheet',
      whatWillHappen: 'Importing writes ' + built.rows.length + ' row(s) here' +
        (built.addBelow ? ', below the rows already there' : ', after clearing what is already there') + ':',
      extra: {
        externalSpreadsheet: built.externalName,
        externalSheet: built.externalSheet,
        rowsImported: built.rows.length,
        columnsImported: built.width,
        addedBelow: built.addBelow,
        errors: built.errors
      }
    };
  });
}

/**
 * Runs one merge: checks the input, builds the result without writing, confirms before changing a
 * sheet that has data, stores an undo point, writes, and records the merge in the history. Holds
 * the document lock so two merges cannot write the same sheet at once.
 *
 * Returns { success: true, message, targetSheet, undo..., ...extra } or { success: false, error }.
 */
function mergeFlowExecute_(operation, config, validationType, build, describe) {
  let built = null;
  try {
    const validation = validateMergeConfig(config || {}, validationType);
    if (!validation.isValid) {
      return { success: false, error: validation.errors.join('. ') + '.' };
    }

    return mergeFlowWithLock_(function () {
      built = build(config);
      if (built.rows.length === 0) {
        throw new Error('Nothing to ' + operation.toLowerCase() + '. ' +
          ((built.errors || []).join(' ') || 'The selected sheets hold no data rows.'));
      }

      const description = describe(built);
      const guard = mergeFlowGuardTarget_(built.target, description.label, description.whatWillHappen);
      if (!guard.proceed) {
        return { success: false, cancelled: true, error: guard.message };
      }

      const sheet = mergeFlowWriteResult_(built);
      sheet.activate();

      const results = {
        success: true,
        targetSheet: built.target,
        undoId: guard.snapshot.saved ? guard.snapshot.id : '',
        undoAvailable: guard.snapshot.saved === true,
        undoUnavailableReason: guard.snapshot.saved ? '' : guard.snapshot.reason,
        warnings: built.warnings || [],
        message: built.summary + (guard.snapshot.saved ? '' : ' Undo is not available for this merge: ' + guard.snapshot.reason)
      };
      Object.keys(description.extra).forEach(function (key) {
        results[key] = description.extra[key];
      });

      logMergeOperation(operation, config, results);
      return results;
    });

  } catch (error) {
    console.error('Error in ' + operation + ' operation:', error);
    const message = mergeFlowErrorText_(error);
    if (built) {
      // The merge was valid but failed while writing: record it so the history shows the failure.
      logMergeOperation(operation, config, { success: false, error: message, targetSheet: built.target });
    }
    return { success: false, error: message };
  }
}

/**
 * Validate merge configuration
 */
function validateMergeConfig(config, operationType) {
  const errors = [];

  if (operationType === 'append') {
    if (!config.sourceSheets || config.sourceSheets.length === 0) {
      errors.push('At least one source sheet must be selected');
    }
    if (!String(config.targetSheetName || '').trim()) {
      errors.push('Target sheet name is required');
    }
  } else if (operationType === 'join') {
    if (!config.leftSheet || !config.rightSheet) {
      errors.push('Both left and right sheets must be selected');
    }
    if (!config.leftKeyColumn || !config.rightKeyColumn) {
      errors.push('Key columns must be specified for both sheets');
    }
    if (!String(config.targetSheetName || '').trim()) {
      errors.push('Target sheet name is required');
    }
  } else if (operationType === 'consolidate') {
    if (!config.sourceSheets || config.sourceSheets.length === 0) {
      errors.push('At least one source sheet must be selected');
    }
    if (!String(config.targetSheetName || '').trim()) {
      errors.push('Target sheet name is required');
    }
  } else if (operationType === 'import') {
    if (!String(config.externalSpreadsheetId || '').trim()) {
      errors.push('Paste the link or ID of the other spreadsheet');
    }
    if (!String(config.externalSheetName || '').trim()) {
      errors.push('Choose the sheet to import');
    }
    if (!String(config.targetSheetName || '').trim()) {
      errors.push('Target sheet name is required');
    }
  }

  return {
    isValid: errors.length === 0,
    errors: errors
  };
}

/**
 * Get merge history: the newest entries first, times in the spreadsheet's time zone.
 */
function getMergeHistory() {
  try {
    const props = PropertiesService.getDocumentProperties();
    mergeFlowMigrateHistory_(props);
    const all = props.getProperties();
    const timeZone = mergeFlowTimeZone_();
    const history = mergeFlowHistoryKeys_(Object.keys(all)).reverse()
      .map(function (key) { return mergeFlowParseJson_(all[key]); })
      .filter(Boolean)
      .map(function (record) {
        return {
          at: mergeFlowFormatIso_(record.at, timeZone),
          operation: String(record.operation || ''),
          user: String(record.user || ''),
          target: String(record.target || ''),
          success: record.success === true,
          summary: String(record.summary || '')
        };
      });

    return { success: true, history: history, timeZone: timeZone };

  } catch (error) {
    console.error('Error getting merge history:', error);
    return { success: false, error: mergeFlowErrorText_(error) };
  }
}

/**
 * Deletes the merge history of this spreadsheet.
 */
function clearMergeHistory() {
  try {
    return mergeFlowWithLock_(function () {
      const props = PropertiesService.getDocumentProperties();
      props.deleteProperty(MERGEFLOW_LEGACY_HISTORY_KEY);
      mergeFlowHistoryKeys_(props.getKeys()).forEach(function (key) { props.deleteProperty(key); });
      return { success: true, history: [], message: 'Merge history cleared.' };
    });
  } catch (error) {
    return { success: false, error: mergeFlowErrorText_(error) };
  }
}

/**
 * Get or create a sheet
 */
function getOrCreateSheet(sheetName) {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = spreadsheet.getSheetByName(sheetName);

  if (!sheet) {
    sheet = spreadsheet.insertSheet(sheetName);
  }

  return sheet;
}

/**
 * Log merge operation: one small document property per entry (date, operation, who, target sheet
 * and the summary or the error), pruned to the "Max merge history" setting.
 * Never throws: a failed history write must not hide the merge result.
 */
function logMergeOperation(operationType, config, results) {
  try {
    const props = PropertiesService.getDocumentProperties();
    mergeFlowMigrateHistory_(props);

    const record = {
      at: new Date().toISOString(),
      operation: operationType,
      user: mergeFlowUserEmail_(),
      target: mergeFlowTruncate_(results.targetSheet || (config && config.targetSheetName) || '', 120),
      success: results.success === true,
      summary: mergeFlowTruncate_(results.success ? results.message : results.error, 400)
    };

    mergeFlowHistorySequence_ += 1;
    props.setProperty(
      MERGEFLOW_HISTORY_PREFIX + record.at + '_' + ('000' + mergeFlowHistorySequence_).slice(-4) + '_' + Utilities.getUuid().slice(0, 6),
      JSON.stringify(record)
    );
    mergeFlowPruneHistory_(props, getMergeFlowSettings().maxMergeHistory);

  } catch (error) {
    console.error('Error logging merge operation:', error);
  }
}

function mergeFlowHistoryKeys_(keys) {
  return keys.filter(function (key) { return key.indexOf(MERGEFLOW_HISTORY_PREFIX) === 0; }).sort();
}

function mergeFlowPruneHistory_(props, max) {
  const keys = mergeFlowHistoryKeys_(props.getKeys());
  keys.slice(0, Math.max(0, keys.length - max)).forEach(function (key) { props.deleteProperty(key); });
}

/**
 * Converts the history MergeFlow 1.0 kept in one property into one entry per merge.
 */
function mergeFlowMigrateHistory_(props) {
  const legacy = props.getProperty(MERGEFLOW_LEGACY_HISTORY_KEY);
  if (legacy === null) return;

  const entries = mergeFlowParseJson_(legacy);
  (Array.isArray(entries) ? entries : []).slice(-MERGEFLOW_DEFAULT_SETTINGS.maxMergeHistory).forEach(function (old, index) {
    if (!old || !old.timestamp) return;
    const results = old.results || {};
    const record = {
      at: String(old.timestamp),
      operation: String(old.operation || ''),
      user: String(old.user || ''),
      target: String(results.targetSheet || ''),
      success: old.success === true,
      summary: old.success === true
        ? mergeFlowLegacySummary_(String(old.operation || ''), results)
        : mergeFlowTruncate_(String(results.error || 'Failed.'), 400)
    };
    props.setProperty(MERGEFLOW_HISTORY_PREFIX + record.at + '_' + ('000' + index).slice(-4) + '_legacy', JSON.stringify(record));
  });
  props.deleteProperty(MERGEFLOW_LEGACY_HISTORY_KEY);
}

function mergeFlowLegacySummary_(operation, results) {
  switch (operation) {
    case 'APPEND':
      return 'Appended ' + (results.totalRowsAppended || 0) + ' row(s) from ' + ((results.sourceSheets || []).length) + ' sheet(s).';
    case 'JOIN':
      return String(results.joinType || '') + ' join wrote ' + (results.outputRows || results.matchedRows || 0) + ' row(s).';
    case 'CONSOLIDATE':
      return 'Consolidated ' + (results.consolidatedRows || 0) + ' group(s) from ' + ((results.sourceSheets || []).length) + ' sheet(s).';
    case 'IMPORT':
      return 'Imported ' + (results.rowsImported || 0) + ' row(s) from ' + String(results.externalSpreadsheet || 'another spreadsheet') + '.';
    default:
      return 'Recorded by MergeFlow 1.0.';
  }
}

function mergeFlowUserEmail_() {
  try {
    return Session.getActiveUser().getEmail() || '';
  } catch (error) {
    return '';
  }
}

/**
 * Get MergeFlow settings. Values saved by version 1.0 (never validated) fall back to the defaults.
 */
function getMergeFlowSettings() {
  try {
    const saved = mergeFlowParseJson_(PropertiesService.getDocumentProperties().getProperty(MERGEFLOW_SETTINGS_KEY)) || {};
    const wholeNumber = function (value, min, max, fallback) {
      const number = Number(value);
      return value !== null && value !== '' && Number.isInteger(number) ? Math.min(max, Math.max(min, number)) : fallback;
    };
    return {
      maxPreviewRows: wholeNumber(saved.maxPreviewRows, 5, 100, MERGEFLOW_DEFAULT_SETTINGS.maxPreviewRows),
      defaultIncludeHeaders: saved.defaultIncludeHeaders !== false,
      defaultClearTarget: saved.defaultClearTarget !== false,
      enableCrossSpreadsheetMerge: saved.enableCrossSpreadsheetMerge !== false,
      maxMergeHistory: wholeNumber(saved.maxMergeHistory, 10, 100, MERGEFLOW_DEFAULT_SETTINGS.maxMergeHistory)
    };
  } catch (error) {
    console.error('Error getting MergeFlow settings:', error);
    return Object.assign({}, MERGEFLOW_DEFAULT_SETTINGS);
  }
}

/**
 * Save MergeFlow settings (validated). They set the number of preview rows, how many history
 * entries are kept, the defaults of the Append and Import options, and whether Import may open
 * other spreadsheets.
 */
function saveMergeFlowSettings(settings) {
  try {
    const input = settings || {};
    const maxPreviewRows = Number(input.maxPreviewRows);
    if (!Number.isInteger(maxPreviewRows) || maxPreviewRows < 5 || maxPreviewRows > 100) {
      return { success: false, error: 'Max preview rows must be a whole number from 5 to 100.' };
    }
    const maxMergeHistory = Number(input.maxMergeHistory);
    if (!Number.isInteger(maxMergeHistory) || maxMergeHistory < 10 || maxMergeHistory > 100) {
      return { success: false, error: 'Max merge history must be a whole number from 10 to 100.' };
    }

    const clean = {
      maxPreviewRows: maxPreviewRows,
      defaultIncludeHeaders: input.defaultIncludeHeaders !== false,
      defaultClearTarget: input.defaultClearTarget !== false,
      enableCrossSpreadsheetMerge: input.enableCrossSpreadsheetMerge !== false,
      maxMergeHistory: maxMergeHistory
    };
    const props = PropertiesService.getDocumentProperties();
    props.setProperty(MERGEFLOW_SETTINGS_KEY, JSON.stringify(clean));
    mergeFlowMigrateHistory_(props);
    mergeFlowPruneHistory_(props, maxMergeHistory);
    return { success: true, message: 'Settings saved successfully', settings: getMergeFlowSettings() };
  } catch (error) {
    console.error('Error saving MergeFlow settings:', error);
    return { success: false, error: mergeFlowErrorText_(error) };
  }
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/* ----------------------------------------------------------------- helpers */

/**
 * Runs fn while holding the document lock, so two merges cannot write the same sheet at once.
 */
function mergeFlowWithLock_(fn) {
  const lock = LockService.getDocumentLock();
  if (!lock) return fn();
  if (!lock.tryLock(15000)) {
    throw new Error('MergeFlow is busy with another merge in this spreadsheet. Try again in a moment.');
  }
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

function mergeFlowTimeZone_() {
  return SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
}

function mergeFlowFormatIso_(iso, timeZone) {
  if (!iso) return '';
  const date = new Date(iso);
  if (isNaN(date.getTime())) return '';
  return Utilities.formatDate(date, timeZone || mergeFlowTimeZone_(), 'yyyy-MM-dd HH:mm');
}

function mergeFlowParseJson_(text) {
  if (text === null || text === undefined || text === '') return null;
  try {
    return JSON.parse(text);
  } catch (error) {
    return null;
  }
}

function mergeFlowTruncate_(text, max) {
  const value = String(text === null || text === undefined ? '' : text);
  return value.length > max ? value.slice(0, max - 1) + '…' : value;
}

function mergeFlowErrorText_(error) {
  return mergeFlowTruncate_(String(error && error.message ? error.message : error).replace(/^(Exception|Error):\s*/, ''), 500);
}
