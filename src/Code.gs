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
    .addSeparator()
    .addItem('⚙️ Settings', 'showSettings')
    .addItem('❓ Help', 'showHelp')
    .addToUi();
}

function showSidebar() {
  const html = HtmlService.createHtmlOutputFromFile('Sidebar')
    .setTitle('MergeFlow - Data Merge Center')
    .setWidth(420);
  SpreadsheetApp.getUi().showSidebar(html);
}

function showAppendDialog() {
  showSidebar();
}

function showJoinDialog() {
  showSidebar();
}

function showConsolidateDialog() {
  showSidebar();
}

function showSettings() {
  showSidebar();
}

function showHelp() {
  const ui = SpreadsheetApp.getUi();
  ui.alert(
    'MergeFlow Help',
    'MergeFlow helps you combine data from multiple sheets and spreadsheets.\n\n' +
    '• Use "Append Data" to combine rows from multiple sheets\n' +
    '• Use "Join Data" to merge sheets based on common keys\n' +
    '• Use "Consolidate Data" to summarize data with aggregations\n' +
    '• Preview results before applying changes\n\n' +
    'Click "Open Merge Center" to get started!',
    ui.ButtonSet.OK
  );
}

/**
 * Get available sheets in the current spreadsheet
 */
function getAvailableSheets() {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const sheets = spreadsheet.getSheets();
    
    const sheetInfo = sheets.map(sheet => ({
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
    return { success: false, error: error.toString() };
  }
}

/**
 * Get column headers from a specific sheet
 */
function getSheetHeaders(sheetName) {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = spreadsheet.getSheetByName(sheetName);
    
    if (!sheet) {
      return { success: false, error: 'Sheet not found' };
    }
    
    const lastColumn = sheet.getLastColumn();
    if (lastColumn === 0) {
      return { success: true, headers: [] };
    }
    
    const headerRange = sheet.getRange(1, 1, 1, lastColumn);
    const headers = headerRange.getValues()[0];
    
    const headerInfo = headers.map((header, index) => ({
      name: header.toString(),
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
    return { success: false, error: error.toString() };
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
 * Preview data from a sheet
 */
function previewSheetData(sheetName, maxRows = 5) {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = spreadsheet.getSheetByName(sheetName);
    
    if (!sheet) {
      return { success: false, error: 'Sheet not found' };
    }
    
    const lastRow = sheet.getLastRow();
    const lastColumn = sheet.getLastColumn();
    
    if (lastRow === 0 || lastColumn === 0) {
      return { success: true, data: [], headers: [] };
    }
    
    const previewRows = Math.min(maxRows + 1, lastRow);
    const range = sheet.getRange(1, 1, previewRows, lastColumn);
    const values = range.getValues();
    
    const headers = values[0];
    const data = values.slice(1);
    
    return {
      success: true,
      headers: headers,
      data: data,
      totalRows: lastRow - 1,
      totalColumns: lastColumn,
      hasMore: lastRow > maxRows + 1
    };
    
  } catch (error) {
    console.error('Error previewing sheet data:', error);
    return { success: false, error: error.toString() };
  }
}

/**
 * Append data from multiple sheets to a target sheet
 */
function appendData(config) {
  try {
    const validation = validateMergeConfig(config, 'append');
    if (!validation.isValid) {
      return { success: false, error: validation.errors.join('. ') };
    }

    // The same builder the preview uses, so what was previewed is what gets
    // written. Source sheets can differ in width, so every row is padded out to
    // the widest source before anything is written.
    const built = mergeFlowBuildAppend_(config);

    if (built.rows.length === 0) {
      return {
        success: false,
        error: 'Nothing to append. ' + (built.errors.join(' ') || 'The selected sheets held no data rows.'),
        errors: built.errors
      };
    }

    const guard = mergeFlowGuardTarget_(
      config.targetSheetName,
      'Append into sheet',
      'Appending writes ' + built.rows.length + ' row(s) here' +
        (config.clearTarget ? ', after clearing what is already there' : '') + ':'
    );
    if (!guard.proceed) {
      return { success: false, cancelled: true, error: guard.message };
    }

    const targetSheet = getOrCreateSheet(config.targetSheetName);
    if (config.clearTarget) {
      targetSheet.clear();
    }

    const startRow = targetSheet.getLastRow() + 1;
    targetSheet.getRange(startRow, 1, built.rows.length, built.width).setValues(built.rows);

    const results = {
      success: true,
      targetSheet: config.targetSheetName,
      sourceSheets: built.perSheet.map(function (entry) {
        return { name: entry.name, rowsAppended: entry.rows, success: true };
      }),
      totalRowsAppended: built.rows.length,
      columns: built.width,
      errors: built.errors,
      undoId: guard.snapshot.saved ? guard.snapshot.id : '',
      undoAvailable: guard.snapshot.saved === true,
      undoUnavailableReason: guard.snapshot.saved ? '' : guard.snapshot.reason,
      message: 'Appended ' + built.rows.length + ' row(s) from ' + built.perSheet.length +
        ' sheet(s) into "' + config.targetSheetName + '".'
    };

    logMergeOperation('APPEND', config, results);

    return results;

  } catch (error) {
    console.error('Error in append data operation:', error);
    return { success: false, error: error.message || error.toString() };
  }
}

/**
 * Joins two sheets on a key column, using the join type and conflict rule the
 * user chose. The join itself is built in Join.gs; this writes the result,
 * after confirming and storing an undo point.
 */
function joinData(config) {
  try {
    const validation = validateMergeConfig(config, 'join');
    if (!validation.isValid) {
      return { success: false, error: validation.errors.join('. ') };
    }

    const built = mergeFlowBuildJoin_(config);

    if (built.rows.length === 0) {
      return {
        success: false,
        error: 'The join produced no rows. With join type "' + built.joinType +
          '", ' + built.stats.leftUnmatched + ' left row(s) and ' +
          built.stats.rightUnmatched + ' right row(s) had no counterpart.'
      };
    }

    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const existingTarget = spreadsheet.getSheetByName(config.targetSheetName);
    const existingRows = existingTarget ? Math.max(0, existingTarget.getLastRow()) : 0;

    // Writing over a sheet that already holds data is confirmed by name and
    // row count, and snapshotted so it can be put back.
    let snapshot = { saved: false, reason: '' };

    if (existingTarget && existingRows > 0) {
      const confirmation = dataOpsConfirmDestructive_(
        'Write join result',
        'The join writes ' + built.rows.length + ' row(s) and ' +
          built.headers.length + ' column(s) over this sheet:',
        [{ name: config.targetSheetName, rows: existingRows }]
      );
      if (!confirmation.proceed) {
        return { success: false, cancelled: true, error: confirmation.message };
      }

      snapshot = dataOpsSaveSnapshot_('Join result', [{
        kind: 'grid',
        sheetName: config.targetSheetName,
        row: 1,
        column: 1,
        values: existingTarget.getRange(1, 1, existingRows, Math.max(1, existingTarget.getLastColumn())).getValues()
      }]);
    }

    const targetSheet = getOrCreateSheet(config.targetSheetName);

    if (!existingTarget) {
      // The sheet did not exist before this run, so undo removes it outright.
      snapshot = dataOpsSaveSnapshot_('Join result', [{
        kind: 'createdSheet',
        sheetName: config.targetSheetName
      }]);
    }

    if (config.clearTarget !== false) {
      targetSheet.clear();
    }

    const outputData = [built.headers].concat(built.rows);
    targetSheet.getRange(1, 1, outputData.length, built.headers.length).setValues(outputData);
    targetSheet.getRange(1, 1, 1, built.headers.length).setFontWeight('bold');
    targetSheet.setFrozenRows(1);

    const results = {
      success: true,
      targetSheet: config.targetSheetName,
      leftSheet: config.leftSheet,
      rightSheet: config.rightSheet,
      joinType: built.joinType,
      conflictRule: built.conflictRule,
      matchedRows: built.stats.matchedPairs,
      outputRows: built.rows.length,
      outputColumns: built.headers.length,
      conflictsResolved: built.stats.conflicts,
      leftUnmatched: built.stats.leftUnmatched,
      rightUnmatched: built.stats.rightUnmatched,
      rightDuplicateKeys: built.stats.rightDuplicateKeys,
      truncated: built.stats.truncated,
      totalLeftRows: built.stats.leftRows,
      totalRightRows: built.stats.rightRows,
      undoId: snapshot.saved ? snapshot.id : '',
      undoAvailable: snapshot.saved === true,
      undoUnavailableReason: snapshot.saved ? '' : snapshot.reason,
      message: built.joinType + ' join wrote ' + built.rows.length + ' row(s) to "' +
        config.targetSheetName + '"; ' + built.stats.conflicts +
        ' value conflict(s) settled by the "' + built.conflictRule + '" rule.'
    };

    logMergeOperation('JOIN', config, results);

    return results;

  } catch (error) {
    console.error('Error in join data operation:', error);
    return { success: false, error: error.message || error.toString() };
  }
}

/**
 * Consolidate data from multiple sheets with aggregation
 */
function consolidateData(config) {
  try {
    const validation = validateMergeConfig(config, 'consolidate');
    if (!validation.isValid) {
      return { success: false, error: validation.errors.join('. ') };
    }

    // Built by the same code the preview uses, so the numbers shown before the
    // run are the numbers written by it.
    const built = mergeFlowBuildConsolidation_(config);

    if (built.rows.length === 0) {
      return { success: false, error: 'The selected sheets produced no groups to consolidate.' };
    }

    const guard = mergeFlowGuardTarget_(
      config.targetSheetName,
      'Write consolidated data',
      'This writes ' + built.rows.length + ' consolidated row(s) over this sheet:'
    );
    if (!guard.proceed) {
      return { success: false, cancelled: true, error: guard.message };
    }

    const targetSheet = getOrCreateSheet(config.targetSheetName);
    if (config.clearTarget !== false) {
      targetSheet.clear();
    }

    const outputData = [built.columns].concat(built.rows);
    targetSheet.getRange(1, 1, outputData.length, built.columns.length).setValues(outputData);
    targetSheet.getRange(1, 1, 1, built.columns.length).setFontWeight('bold');

    const results = {
      success: true,
      targetSheet: config.targetSheetName,
      sourceSheets: config.sourceSheets,
      consolidatedRows: built.rows.length,
      groupColumns: config.groupColumns || [],
      numericColumns: config.numericColumns || [],
      undoId: guard.snapshot.saved ? guard.snapshot.id : '',
      undoAvailable: guard.snapshot.saved === true,
      undoUnavailableReason: guard.snapshot.saved ? '' : guard.snapshot.reason,
      message: 'Consolidated ' + built.rows.length + ' group(s) into "' + config.targetSheetName + '".'
    };

    logMergeOperation('CONSOLIDATE', config, results);

    return results;

  } catch (error) {
    console.error('Error in consolidate data operation:', error);
    return { success: false, error: error.message || error.toString() };
  }
}

/**
 * Import data from external spreadsheet
 */
function importFromExternalSpreadsheet(config) {
  try {
    const externalSpreadsheet = SpreadsheetApp.openById(config.externalSpreadsheetId);
    const externalSheet = externalSpreadsheet.getSheetByName(config.externalSheetName);
    
    if (!externalSheet) {
      return { success: false, error: 'External sheet not found' };
    }
    
    const currentSpreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const targetSheet = getOrCreateSheet(config.targetSheetName);
    
    const lastRow = externalSheet.getLastRow();
    const lastColumn = externalSheet.getLastColumn();
    
    if (lastRow === 0 || lastColumn === 0) {
      return { success: false, error: 'External sheet has no data' };
    }
    
    const sourceRange = externalSheet.getRange(1, 1, lastRow, lastColumn);
    const sourceData = sourceRange.getValues();
    
    if (config.clearTarget) {
      targetSheet.clear();
    }
    
    const targetRange = targetSheet.getRange(1, 1, sourceData.length, sourceData[0].length);
    targetRange.setValues(sourceData);
    
    const headerRange = targetSheet.getRange(1, 1, 1, lastColumn);
    headerRange.setFontWeight('bold');
    
    const results = {
      success: true,
      targetSheet: config.targetSheetName,
      externalSpreadsheet: externalSpreadsheet.getName(),
      externalSheet: config.externalSheetName,
      rowsImported: lastRow - 1,
      columnsImported: lastColumn
    };
    
    logMergeOperation('IMPORT', config, results);
    
    return results;
    
  } catch (error) {
    console.error('Error importing from external spreadsheet:', error);
    return { success: false, error: error.toString() };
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
    if (!config.targetSheetName) {
      errors.push('Target sheet name is required');
    }
  } else if (operationType === 'join') {
    if (!config.leftSheet || !config.rightSheet) {
      errors.push('Both left and right sheets must be selected');
    }
    if (!config.leftKeyColumn || !config.rightKeyColumn) {
      errors.push('Key columns must be specified for both sheets');
    }
    if (!config.targetSheetName) {
      errors.push('Target sheet name is required');
    }
  } else if (operationType === 'consolidate') {
    if (!config.sourceSheets || config.sourceSheets.length === 0) {
      errors.push('At least one source sheet must be selected');
    }
    if (!config.targetSheetName) {
      errors.push('Target sheet name is required');
    }
  }
  
  return {
    isValid: errors.length === 0,
    errors: errors
  };
}

/**
 * Get merge history
 */
function getMergeHistory() {
  try {
    const historyData = PropertiesService.getDocumentProperties().getProperty('MF_mergeHistory');
    const history = historyData ? JSON.parse(historyData) : [];
    
    return {
      success: true,
      history: history.slice(-20).reverse()
    };
    
  } catch (error) {
    console.error('Error getting merge history:', error);
    return { success: false, error: error.toString() };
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
 * Convert sheet data to array of objects
 */
function getSheetDataAsObjects(sheet) {
  const lastRow = sheet.getLastRow();
  const lastColumn = sheet.getLastColumn();
  
  if (lastRow <= 1 || lastColumn === 0) {
    return [];
  }
  
  const range = sheet.getRange(1, 1, lastRow, lastColumn);
  const values = range.getValues();
  
  const headers = values[0];
  const data = [];
  
  for (let i = 1; i < values.length; i++) {
    const row = {};
    for (let j = 0; j < headers.length; j++) {
      row[headers[j]] = values[i][j];
    }
    data.push(row);
  }
  
  return data;
}

/**
 * Log merge operation
 */
function logMergeOperation(operationType, config, results) {
  try {
    const historyData = PropertiesService.getDocumentProperties().getProperty('MF_mergeHistory');
    const history = historyData ? JSON.parse(historyData) : [];
    
    const logEntry = {
      timestamp: new Date().toISOString(),
      operation: operationType,
      user: Session.getActiveUser().getEmail(),
      config: config,
      results: results,
      success: results.success
    };
    
    history.push(logEntry);
    
    if (history.length > 50) {
      history.splice(0, history.length - 50);
    }
    
    PropertiesService.getDocumentProperties().setProperty('MF_mergeHistory', JSON.stringify(history));
    
  } catch (error) {
    console.error('Error logging merge operation:', error);
  }
}

/**
 * Get MergeFlow settings
 */
function getMergeFlowSettings() {
  try {
    const defaultSettings = {
      maxPreviewRows: 10,
      defaultIncludeHeaders: true,
      defaultClearTarget: true,
      enableCrossSpreadsheetMerge: true,
      maxMergeHistory: 50
    };
    
    const settingsData = PropertiesService.getDocumentProperties().getProperty('MF_settings');
    const userSettings = settingsData ? JSON.parse(settingsData) : {};
    
    return { ...defaultSettings, ...userSettings };
  } catch (error) {
    console.error('Error getting MergeFlow settings:', error);
    return {
      maxPreviewRows: 10,
      defaultIncludeHeaders: true,
      defaultClearTarget: true,
      enableCrossSpreadsheetMerge: true,
      maxMergeHistory: 50
    };
  }
}

/**
 * Save MergeFlow settings
 */
function saveMergeFlowSettings(settings) {
  try {
    PropertiesService.getDocumentProperties().setProperty('MF_settings', JSON.stringify(settings));
    return { success: true, message: 'Settings saved successfully' };
  } catch (error) {
    console.error('Error saving MergeFlow settings:', error);
    return { success: false, error: error.toString() };
  }
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function getCurrentSheetInfo() {
  const sheet = SpreadsheetApp.getActiveSheet();
  return {
    name: sheet.getName(),
    maxRows: sheet.getMaxRows(),
    maxColumns: sheet.getMaxColumns(),
    dataRange: sheet.getDataRange().getA1Notation()
  };
}