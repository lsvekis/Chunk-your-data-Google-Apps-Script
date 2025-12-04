// Setup.gs — Test Data Generator

function setupTestData() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName(SHEET_NAME);

  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
  sheet.clear();

  const headers = ['Name', 'Value', 'Category', 'Notes', 'Status'];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);

  const NUM_ROWS = 5000;
  const names = ['Alice', 'Bob', 'Charlie', 'Dana', 'Eve'];
  const cats = ['A', 'B', 'C', 'D'];
  const data = [];

  for (let i = 0; i < NUM_ROWS; i++) {
    data.push([
      names[Math.floor(Math.random() * names.length)],
      Math.floor(Math.random() * 5000),
      cats[Math.floor(Math.random() * cats.length)],
      'Sample Row ' + (i + 2),
      ''
    ]);
  }

  sheet.getRange(2, 1, data.length, data[0].length).setValues(data);
  Logger.log('Test data created: ' + NUM_ROWS + ' rows.');
}
