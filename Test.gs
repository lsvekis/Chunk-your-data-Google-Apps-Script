// Test.gs — Full Testing Script

function runFullTest() {
  cleanupTriggers_();
  PropertiesService.getScriptProperties().deleteProperty('LAST_PROCESSED_ROW');

  setupTestData();

  Logger.log('Test data created. Starting chunked processing...');
  startProcessing();
}
