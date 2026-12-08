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
  ui.createMenu('🔀 MergeFlow')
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
      column: String.fromCharCode(65 + index)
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
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const targetSheet = getOrCreateSheet(config.targetSheetName);
    
    let totalRowsAppended = 0;
    let headerRowAdded = false;
    
    const results = {
      success: true,
      targetSheet: config.targetSheetName,
      sourceSheets: [],
      totalRowsAppended: 0,
      errors: []
    };
    
    if (config.clearTarget) {
      targetSheet.clear();
    }
    
    for (const sourceSheetName of config.sourceSheets) {
      try {
        const sourceSheet = spreadsheet.getSheetByName(sourceSheetName);
        if (!sourceSheet) {
          results.errors.push(`Sheet "${sourceSheetName}" not found`);
          continue;
        }
        
        const lastRow = sourceSheet.getLastRow();
        const lastColumn = sourceSheet.getLastColumn();
        
        if (lastRow === 0 || lastColumn === 0) {
          results.errors.push(`Sheet "${sourceSheetName}" has no data`);
          continue;
        }
        
        let startRow = 1;
        let rowsToAppend = lastRow;
        
        if (config.includeHeaders && !headerRowAdded) {
          startRow = 1;
          headerRowAdded = true;
        } else if (config.includeHeaders && headerRowAdded) {
          startRow = 2;
          rowsToAppend = lastRow - 1;
        } else {
          startRow = 2;
          rowsToAppend = lastRow - 1;
        }
        
        if (rowsToAppend <= 0) {
          continue;
        }
        
        const sourceRange = sourceSheet.getRange(startRow, 1, rowsToAppend, lastColumn);
        const sourceData = sourceRange.getValues();
        
        const targetStartRow = targetSheet.getLastRow() + 1;
        
        if (config.addSourceColumn) {
          for (let i = 0; i < sourceData.length; i++) {
            sourceData[i].push(sourceSheetName);
          }
        }
        
        const targetRange = targetSheet.getRange(targetStartRow, 1, sourceData.length, sourceData[0].length);
        targetRange.setValues(sourceData);
        
        totalRowsAppended += sourceData.length;
        
        results.sourceSheets.push({
          name: sourceSheetName,
          rowsAppended: sourceData.length,
          success: true
        });
        
      } catch (error) {
        console.error(`Error appending from ${sourceSheetName}:`, error);
        results.errors.push(`Error with sheet "${sourceSheetName}": ${error.toString()}`);
      }
    }
    
    if (config.addSourceColumn && !headerRowAdded && targetSheet.getLastRow() > 0) {
      const headerRow = targetSheet.getRange(1, 1, 1, targetSheet.getLastColumn());
      const headers = headerRow.getValues()[0];
      headers[headers.length - 1] = 'Source Sheet';
      headerRow.setValues([headers]);
    }
    
    results.totalRowsAppended = totalRowsAppended;
    
    if (results.errors.length > 0 && totalRowsAppended === 0) {
      results.success = false;
    }
    
    logMergeOperation('APPEND', config, results);
    
    return results;
    
  } catch (error) {
    console.error('Error in append data operation:', error);
    return { success: false, error: error.toString() };
  }
}

/**
 * Join data from two sheets based on a common key
 */
function joinData(config) {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const leftSheet = spreadsheet.getSheetByName(config.leftSheet);
    const rightSheet = spreadsheet.getSheetByName(config.rightSheet);
    const targetSheet = getOrCreateSheet(config.targetSheetName);
    
    if (!leftSheet || !rightSheet) {
      return { success: false, error: 'Source sheets not found' };
    }
    
    const leftData = getSheetDataAsObjects(leftSheet);
    const rightData = getSheetDataAsObjects(rightSheet);
    
    if (leftData.length === 0 || rightData.length === 0) {
      return { success: false, error: 'One or both sheets have no data' };
    }
    
    const rightLookup = {};
    rightData.forEach(row => {
      const key = row[config.rightKeyColumn];
      if (key !== undefined && key !== null && key !== '') {
        rightLookup[key.toString()] = row;
      }
    });
    
    const joinedData = [];
    const allHeaders = new Set();
    
    leftData.forEach(leftRow => {
      allHeaders.add(config.leftKeyColumn);
      Object.keys(leftRow).forEach(header => allHeaders.add(header));
    });
    
    rightData.forEach(rightRow => {
      Object.keys(rightRow).forEach(header => {
        if (header !== config.rightKeyColumn || config.joinType !== 'left') {
          allHeaders.add(header);
        }
      });
    });
    
    const headersArray = Array.from(allHeaders);
    
    leftData.forEach(leftRow => {
      const leftKey = leftRow[config.leftKeyColumn];
      const joinedRow = { ...leftRow };
      
      if (leftKey !== undefined && leftKey !== null && leftKey !== '') {
        const rightRow = rightLookup[leftKey.toString()];
        if (rightRow) {
          Object.keys(rightRow).forEach(key => {
            if (key !== config.rightKeyColumn || config.joinType !== 'left') {
              joinedRow[key] = rightRow[key];
            }
          });
        } else if (config.joinType === 'inner') {
          return;
        }
      } else if (config.joinType === 'inner') {
        return;
      }
      
      joinedData.push(joinedRow);
    });
    
    if (config.joinType === 'right' || config.joinType === 'full') {
      rightData.forEach(rightRow => {
        const rightKey = rightRow[config.rightKeyColumn];
        if (rightKey && !leftData.some(leftRow => leftRow[config.leftKeyColumn]?.toString() === rightKey.toString())) {
          const joinedRow = {};
          headersArray.forEach(header => {
            joinedRow[header] = rightRow[header] || '';
          });
          joinedData.push(joinedRow);
        }
      });
    }
    
    if (config.clearTarget) {
      targetSheet.clear();
    }
    
    if (joinedData.length > 0) {
      const outputData = [headersArray];
      joinedData.forEach(row => {
        const rowData = headersArray.map(header => row[header] || '');
        outputData.push(rowData);
      });
      
      const targetRange = targetSheet.getRange(1, 1, outputData.length, outputData[0].length);
      targetRange.setValues(outputData);
      
      const headerRange = targetSheet.getRange(1, 1, 1, headersArray.length);
      headerRange.setFontWeight('bold');
    }
    
    const results = {
      success: true,
      targetSheet: config.targetSheetName,
      leftSheet: config.leftSheet,
      rightSheet: config.rightSheet,
      joinType: config.joinType,
      matchedRows: joinedData.length,
      totalLeftRows: leftData.length,
      totalRightRows: rightData.length
    };
    
    logMergeOperation('JOIN', config, results);
    
    return results;
    
  } catch (error) {
    console.error('Error in join data operation:', error);
    return { success: false, error: error.toString() };
  }
}

/**
 * Consolidate data from multiple sheets with aggregation
 */
function consolidateData(config) {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const targetSheet = getOrCreateSheet(config.targetSheetName);
    
    const consolidatedData = {};
    const numericColumns = new Set(config.numericColumns || []);
    const groupColumns = config.groupColumns || [];
    
    let allColumns = new Set();
    
    for (const sourceSheetName of config.sourceSheets) {
      const sourceSheet = spreadsheet.getSheetByName(sourceSheetName);
      if (!sourceSheet) continue;
      
      const sourceData = getSheetDataAsObjects(sourceSheet);
      
      sourceData.forEach(row => {
        Object.keys(row).forEach(col => allColumns.add(col));
        
        const groupKey = groupColumns.length > 0 
          ? groupColumns.map(col => row[col] || '').join('|')
          : 'ALL';
        
        if (!consolidatedData[groupKey]) {
          consolidatedData[groupKey] = {};
          groupColumns.forEach(col => {
            consolidatedData[groupKey][col] = row[col] || '';
          });
          
          numericColumns.forEach(col => {
            consolidatedData[groupKey][col] = 0;
            consolidatedData[groupKey][col + '_count'] = 0;
          });
        }
        
        numericColumns.forEach(col => {
          const value = parseFloat(row[col]) || 0;
          if (!isNaN(value)) {
            consolidatedData[groupKey][col] += value;
            consolidatedData[groupKey][col + '_count']++;
          }
        });
        
        allColumns.forEach(col => {
          if (!numericColumns.has(col) && !groupColumns.includes(col)) {
            if (!consolidatedData[groupKey][col]) {
              consolidatedData[groupKey][col] = row[col] || '';
            }
          }
        });
      });
    }
    
    const outputColumns = [...groupColumns, ...Array.from(numericColumns)];
    if (config.includeAverages) {
      numericColumns.forEach(col => {
        outputColumns.push(col + '_avg');
      });
    }
    
    const outputData = [outputColumns];
    
    Object.values(consolidatedData).forEach(row => {
      const rowData = outputColumns.map(col => {
        if (col.endsWith('_avg')) {
          const baseCol = col.replace('_avg', '');
          const count = row[baseCol + '_count'] || 0;
          return count > 0 ? (row[baseCol] / count) : 0;
        }
        return row[col] || '';
      });
      outputData.push(rowData);
    });
    
    if (config.clearTarget) {
      targetSheet.clear();
    }
    
    const targetRange = targetSheet.getRange(1, 1, outputData.length, outputData[0].length);
    targetRange.setValues(outputData);
    
    const headerRange = targetSheet.getRange(1, 1, 1, outputColumns.length);
    headerRange.setFontWeight('bold');
    
    const results = {
      success: true,
      targetSheet: config.targetSheetName,
      sourceSheets: config.sourceSheets,
      consolidatedRows: Object.keys(consolidatedData).length,
      groupColumns: groupColumns,
      numericColumns: Array.from(numericColumns)
    };
    
    logMergeOperation('CONSOLIDATE', config, results);
    
    return results;
    
  } catch (error) {
    console.error('Error in consolidate data operation:', error);
    return { success: false, error: error.toString() };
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