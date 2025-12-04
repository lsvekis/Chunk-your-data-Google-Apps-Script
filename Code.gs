// Code.gs — Main Chunk Processing System

const SPREADSHEET_ID = 'YOUR_SPREADSHEET_ID';
const SHEET_NAME = 'Data';

function getSpreadsheet_() {
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

function getDataSheet_() {
  const ss = getSpreadsheet_();
  const sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) throw new Error('Sheet "' + SHEET_NAME + '" not found.');
  return sheet;
}

function startProcessing() {
  const scriptProps = PropertiesService.getScriptProperties();
  scriptProps.deleteProperty('LAST_PROCESSED_ROW');
  processChunk_();
}

function processChunk_() {
  const startTime = Date.now();
  const MAX_RUNTIME_MS = 5 * 60 * 1000;
  const CHUNK_SIZE = 500;

  const sheet = getDataSheet_();
  const scriptProps = PropertiesService.getScriptProperties();
  let lastProcessedRow = Number(scriptProps.getProperty('LAST_PROCESSED_ROW')) || 1;

  const headerRow = 1;
  let startRow = Math.max(lastProcessedRow + 1, headerRow + 1);

  const lastRow = sheet.getLastRow();
  if (startRow > lastRow) {
    Logger.log('All rows processed.');
    cleanupTriggers_();
    scriptProps.deleteProperty('LAST_PROCESSED_ROW');
    return;
  }

  const endRow = Math.min(startRow + CHUNK_SIZE - 1, lastRow);
  const numRows = endRow - startRow + 1;

  const dataRange = sheet.getRange(startRow, 1, numRows, sheet.getLastColumn());
  const data = dataRange.getValues();

  const STATUS_COL = 5;
  const output = [];

  for (let i = 0; i < data.length; i++) {
    const row = data[i];
    const name = row[0];
    const value = row[1];

    const status = buildStatus_(name, value);

    const rowOutput = row.slice();
    rowOutput[STATUS_COL - 1] = status;

    output.push(rowOutput);

    if (i % 50 === 0 && Date.now() - startTime > MAX_RUNTIME_MS) {
      const processedRow = startRow + i;
      scriptProps.setProperty('LAST_PROCESSED_ROW', String(processedRow));
      Logger.log('Time limit reached. Pausing at row ' + processedRow);

      const partialRange = sheet.getRange(startRow, 1, i + 1, sheet.getLastColumn());
      partialRange.setValues(output.slice(0, i + 1));

      createContinuationTrigger_();
      return;
    }
  }

  dataRange.setValues(output);
  scriptProps.setProperty('LAST_PROCESSED_ROW', String(endRow));

  if (endRow < lastRow) {
    createContinuationTrigger_();
  } else {
    Logger.log('Processing complete!');
    scriptProps.deleteProperty('LAST_PROCESSED_ROW');
    cleanupTriggers_();
  }
}

function buildStatus_(name, value) {
  if (!name && !value) return 'Empty row';
  if (value > 3000) return 'Very high value for ' + name;
  if (value > 1000) return 'High value for ' + name;
  if (value > 0) return 'OK for ' + name;
  return 'No value for ' + name;
}

function createContinuationTrigger_() {
  const existing = ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'processChunk_');

  if (existing.length === 0) {
    ScriptApp.newTrigger('processChunk_')
      .timeBased()
      .after(1 * 60 * 1000)
      .create();
  }
}

function cleanupTriggers_() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'processChunk_') {
      ScriptApp.deleteTrigger(t);
    }
  });
}
