const SHEET_NAME = "Sayfa1";
const GOOGLE_SCRIPT_URL = "https://script.google.com/macros/s/AKfycby-f7pGOroC9UodVoBqiqfjuKnBvk_ZjDD-6DUo2RVzS-KYhcsgIPdPwfGZFkErn4MM/exec";
const doGet = (e) => {
  return doPost(e);
};

const doPost = (e) => {
  const lock = LockService.getScriptLock();
  lock.tryLock(10000);

  try {
    const doc = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = doc.getSheetByName(SHEET_NAME);

    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const nextRow = sheet.getLastRow() + 1;

    const eParameter = e.parameter;
    const rowData = [];

    // Map form fields to columns
    rowData[headers.indexOf('name')] = eParameter.name || '';
    rowData[headers.indexOf('email')] = eParameter.email || '';
    rowData[headers.indexOf('attendance')] = eParameter.attendance || '';
    rowData[headers.indexOf('guests')] = eParameter.guests || 1;
    
    // Handle allergies (checkbox group)
    const allergies = [];
    if (eParameter.allergy) {
      const allergyValues = Array.isArray(eParameter.allergy) 
        ? eParameter.allergy 
        : [eParameter.allergy];
      allergies.push(...allergyValues);
    }
    rowData[headers.indexOf('allergies')] = allergies.join(', ');
    
    rowData[headers.indexOf('otherAllergy')] = eParameter.otherAllergy || '';
    rowData[headers.indexOf('message')] = eParameter.message || '';
    rowData[headers.indexOf('timestamp')] = new Date().toLocaleString('tr-TR');

    sheet.getRange(nextRow, 1, 1, rowData.length).setValues([rowData]);

    return ContentService
      .createTextOutput(JSON.stringify({ 'result': 'success', 'row': nextRow }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  catch(e) {
    return ContentService
      .createTextOutput(JSON.stringify({ 'result': 'error', 'error': e }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  finally {
    lock.releaseLock();
  }
};
