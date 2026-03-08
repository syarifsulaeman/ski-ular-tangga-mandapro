// Google Apps Script Code
// Copy and paste this into script.google.com

function doGet(e) {
  // Handle CORS
  const headers = {
    'Access-Control-Allow-Origin': '*',
    'Access-Control-Allow-Methods': 'GET, POST, OPTIONS',
    'Access-Control-Allow-Headers': 'Content-Type'
  };

  try {
    const sheetId = e.parameter.spreadsheetId;
    const action = e.parameter.action;

    if (!sheetId) {
      return ContentService.createTextOutput(JSON.stringify({ error: 'Spreadsheet ID required' }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    const ss = SpreadsheetApp.openById(sheetId);
    
    if (action === 'getQuestions') {
      const sheet = ss.getSheetByName('Questions');
      if (!sheet) return ContentService.createTextOutput(JSON.stringify([])).setMimeType(ContentService.MimeType.JSON);
      
      const data = sheet.getDataRange().getValues();
      if (data.length <= 1) return ContentService.createTextOutput(JSON.stringify([])).setMimeType(ContentService.MimeType.JSON);

      const rows = data.slice(1);
      
      const questions = rows.map(row => ({
        id: row[0],
        question: row[1],
        answer: row[2],
        explanation: row[3],
        difficulty: row[4]
      }));
      
      return ContentService.createTextOutput(JSON.stringify(questions))
        .setMimeType(ContentService.MimeType.JSON);
    }
    
    return ContentService.createTextOutput(JSON.stringify({ error: 'Invalid action' }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (error) {
    return ContentService.createTextOutput(JSON.stringify({ error: error.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doPost(e) {
  // Handle CORS
  const headers = {
    'Access-Control-Allow-Origin': '*',
    'Access-Control-Allow-Methods': 'GET, POST, OPTIONS',
    'Access-Control-Allow-Headers': 'Content-Type'
  };

  try {
    // Parse the POST body
    const contents = JSON.parse(e.postData.contents);
    const sheetId = contents.spreadsheetId;
    const action = contents.action;
    const data = contents.data;

    if (!sheetId) {
      return ContentService.createTextOutput(JSON.stringify({ error: 'Spreadsheet ID required' }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    const ss = SpreadsheetApp.openById(sheetId);

    if (action === 'addQuestion') {
      let sheet = ss.getSheetByName('Questions');
      if (!sheet) {
        sheet = ss.insertSheet('Questions');
      }
      
      // Cek apakah sheet kosong (belum ada header)
      if (sheet.getLastRow() === 0) {
        sheet.appendRow(['ID', 'Question', 'Answer', 'Explanation', 'Difficulty']);
      }
      
      sheet.appendRow([data.id, data.question, data.answer, data.explanation, data.difficulty]);
      
      return ContentService.createTextOutput(JSON.stringify({ success: true }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    if (action === 'submitScore') {
      let sheet = ss.getSheetByName('Scores');
      if (!sheet) {
        sheet = ss.insertSheet('Scores');
      }
      
      // Cek apakah sheet kosong (belum ada header)
      if (sheet.getLastRow() === 0) {
        sheet.appendRow(['Timestamp', 'Class', 'Winner', 'Players']);
      }
      
      // Players is array of objects {name, score}
      const playersStr = data.players.map(p => `${p.name} (${p.score})`).join(', ');
      
      sheet.appendRow([data.timestamp, data.className, data.winner, playersStr]);
      
      return ContentService.createTextOutput(JSON.stringify({ success: true }))
        .setMimeType(ContentService.MimeType.JSON);
    }
    
    if (action === 'deleteQuestion') {
      const sheet = ss.getSheetByName('Questions');
      if (!sheet) return ContentService.createTextOutput(JSON.stringify({ success: false, error: 'Sheet not found' })).setMimeType(ContentService.MimeType.JSON);
      
      const idToDelete = data.id;
      const range = sheet.getDataRange();
      const values = range.getValues();
      
      // Find row index (0-based in array, 1-based in sheet)
      // values[i][0] is ID
      for (let i = 1; i < values.length; i++) {
        if (values[i][0] == idToDelete) {
          sheet.deleteRow(i + 1);
          return ContentService.createTextOutput(JSON.stringify({ success: true }))
            .setMimeType(ContentService.MimeType.JSON);
        }
      }
      
      return ContentService.createTextOutput(JSON.stringify({ success: false, error: 'ID not found' }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    return ContentService.createTextOutput(JSON.stringify({ error: 'Invalid action' }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (error) {
    return ContentService.createTextOutput(JSON.stringify({ error: error.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
