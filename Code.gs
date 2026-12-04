const historyTab = 'Utilizări NFC';

function configureHistory() {
  const file = SpreadsheetApp.getActiveSpreadsheet();
  if (!file) throw new Error('Deschide Apps Script din fișierul Google Sheets.');
  const sheet = file.getSheetByName(historyTab) || file.insertSheet(historyTab);
  if (!sheet.getLastRow()) {
    sheet.appendRow(['Data și ora (UTC)', 'Număr tag', 'ID întrebare']);
    sheet.setFrozenRows(1);
    sheet.getRange('A:C').setNumberFormat('@');
  }
  PropertiesService.getScriptProperties().setProperty('HISTORY_SPREADSHEET_ID', file.getId());
}

function doPost(event) {
  const params = event?.parameter || {};
  const tag = params.tag || '';
  const question = params.question || '';
  if (!/^[0-9]{1,6}$/.test(tag) || !/^[1-9][0-9]{0,5}$/.test(question)) {
    return ContentService.createTextOutput('invalid');
  }

  const fileId = PropertiesService.getScriptProperties().getProperty('HISTORY_SPREADSHEET_ID');
  if (!fileId) return ContentService.createTextOutput('unconfigured');

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = SpreadsheetApp.openById(fileId).getSheetByName(historyTab);
    sheet.appendRow([new Date().toISOString(), tag, question]);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return ContentService.createTextOutput('ok');
}
