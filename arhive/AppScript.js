const SHEET_NAME = null;
const COL_NAME = 1;
const COL_VOTES = 2;
const COL_INTEREST = 3;

const LOG_SHEET_NAME = "VoteLog";
const SUGGESTIONS_SHEET_NAME = "Suggestions";
const AUTHOR_PASSWORD = "your_secure_password_here"; // Измените на свой пароль

function getTargetSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return SHEET_NAME ? ss.getSheetByName(SHEET_NAME) : ss.getSheets()[0];
}

function ensureSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  let logSheet = ss.getSheetByName(LOG_SHEET_NAME);
  if (!logSheet) {
    logSheet = ss.insertSheet(LOG_SHEET_NAME);
    logSheet.appendRow(["voterToken", "rowIndex", "timestamp"]);
    logSheet.hideSheet();
  }
  
  let sugSheet = ss.getSheetByName(SUGGESTIONS_SHEET_NAME);
  if (!sugSheet) {
    sugSheet = ss.insertSheet(SUGGESTIONS_SHEET_NAME);
    sugSheet.appendRow(["name", "voterToken", "timestamp"]);
    sugSheet.hideSheet();
  }
  
  return { logSheet, sugSheet };
}

function doGet(e) {
  const action = e.parameter.action;
  
  if (action === 'suggestions') {
    return getSuggestions();
  }
  
  const sheet = getTargetSheet();
  if (!sheet) {
    return ContentService.createTextOutput(JSON.stringify({ status: 'error', message: 'Лист не найден' }))
      .setMimeType(ContentService.MimeType.JSON);
  }
  
  const data = sheet.getDataRange().getValues();
  if (data.length < 2) {
    return ContentService.createTextOutput(JSON.stringify({ status: 'success', data: [] }))
      .setMimeType(ContentService.MimeType.JSON);
  }
  
  const rows = [];
  for (let i = 1; i < data.length; i++) {
    rows.push({
      rowIndex: i + 1,
      name: String(data[i][COL_NAME - 1] || ''),
      votes: Number(data[i][COL_VOTES - 1]) || 0,
      interest: Number(data[i][COL_INTEREST - 1]) || 0
    });
  }
  
  return ContentService.createTextOutput(JSON.stringify({ status: 'success', data: rows }))
    .setMimeType(ContentService.MimeType.JSON);
}

function getSuggestions() {
  ensureSheets();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sugSheet = ss.getSheetByName(SUGGESTIONS_SHEET_NAME);
  
  const data = sugSheet.getDataRange().getValues();
  if (data.length < 2) {
    return ContentService.createTextOutput(JSON.stringify({ status: 'success', data: [] }))
      .setMimeType(ContentService.MimeType.JSON);
  }
  
  const suggestions = [];
  for (let i = 1; i < data.length; i++) {
    const timestamp = data[i][2];
    let timestampStr = '';
    
    // Правильная обработка даты
    if (timestamp instanceof Date) {
      timestampStr = timestamp.toISOString();
    } else if (typeof timestamp === 'string' && timestamp) {
      timestampStr = timestamp;
    } else {
      timestampStr = new Date().toISOString();
    }
    
    suggestions.push({
      id: i,
      name: String(data[i][0] || ''),
      voterToken: String(data[i][1] || ''),
      timestamp: timestampStr
    });
  }
  
  return ContentService.createTextOutput(JSON.stringify({ status: 'success', data: suggestions }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  try {
    const params = JSON.parse(e.postData.contents);
    const action = params.action;
    const password = String(params.password || '');
    
    // Проверка пароля для действий автора
    const authorActions = ['add', 'approveSuggestion', 'rejectSuggestion'];
    if (authorActions.includes(action)) {
      if (password !== AUTHOR_PASSWORD) {
        return ContentService.createTextOutput(JSON.stringify({ 
          status: 'error', 
          message: 'Неверный пароль автора' 
        })).setMimeType(ContentService.MimeType.JSON);
      }
    }
    
    const sheet = getTargetSheet();
    const sheets = ensureSheets();
    const logSheet = sheets.logSheet;
    const sugSheet = sheets.sugSheet;
    
    if (action === 'vote') {
      const rowIndex = Number(params.rowIndex);
      const voterToken = String(params.voterToken);
      
      const logData = logSheet.getDataRange().getValues();
      const alreadyVoted = logData.some(row => String(row[0]) === voterToken && Number(row[1]) === rowIndex);
      
      if (alreadyVoted) {
        return ContentService.createTextOutput(JSON.stringify({ 
          status: 'error', 
          message: 'Вы уже голосовали за эту игру!' 
        })).setMimeType(ContentService.MimeType.JSON);
      }
      
      const currentVotes = Number(sheet.getRange(rowIndex, COL_VOTES).getValue()) || 0;
      sheet.getRange(rowIndex, COL_VOTES).setValue(currentVotes + 1);
      logSheet.appendRow([voterToken, rowIndex, new Date().toISOString()]);
      
      return ContentService.createTextOutput(JSON.stringify({ 
        status: 'success', 
        message: 'Голос учтен!' 
      })).setMimeType(ContentService.MimeType.JSON);
    }
    
    if (action === 'add') {
      const newName = String(params.name).trim();
      const newInterest = Number(params.interest) || 0;
      
      if (!newName) {
        return ContentService.createTextOutput(JSON.stringify({ 
          status: 'error', 
          message: 'Название не может быть пустым' 
        })).setMimeType(ContentService.MimeType.JSON);
      }
      
      sheet.appendRow([newName, 0, newInterest]);
      
      return ContentService.createTextOutput(JSON.stringify({ 
        status: 'success', 
        message: 'Игра добавлена!' 
      })).setMimeType(ContentService.MimeType.JSON);
    }
    
    if (action === 'suggest') {
      const newName = String(params.name).trim();
      const voterToken = String(params.voterToken);
      
      if (!newName) {
        return ContentService.createTextOutput(JSON.stringify({ 
          status: 'error', 
          message: 'Название не может быть пустым' 
        })).setMimeType(ContentService.MimeType.JSON);
      }
      
      sugSheet.appendRow([newName, voterToken, new Date().toISOString()]);
      
      return ContentService.createTextOutput(JSON.stringify({ 
        status: 'success', 
        message: 'Предложение отправлено!' 
      })).setMimeType(ContentService.MimeType.JSON);
    }
    
    if (action === 'approveSuggestion') {
      const suggestionId = Number(params.suggestionId);
      const name = String(params.name).trim();
      const interest = Number(params.interest) || 5;
      
      if (!name) {
        return ContentService.createTextOutput(JSON.stringify({ 
          status: 'error', 
          message: 'Название не может быть пустым' 
        })).setMimeType(ContentService.MimeType.JSON);
      }
      
      sheet.appendRow([name, 0, interest]);
      sugSheet.deleteRow(suggestionId + 1);
      
      return ContentService.createTextOutput(JSON.stringify({ 
        status: 'success', 
        message: 'Предложение одобрено!' 
      })).setMimeType(ContentService.MimeType.JSON);
    }
    
    if (action === 'rejectSuggestion') {
      const suggestionId = Number(params.suggestionId);
      sugSheet.deleteRow(suggestionId + 1);
      
      return ContentService.createTextOutput(JSON.stringify({ 
        status: 'success', 
        message: 'Предложение отклонено!' 
      })).setMimeType(ContentService.MimeType.JSON);
    }
    
    return ContentService.createTextOutput(JSON.stringify({ 
      status: 'error', 
      message: 'Неизвестное действие: ' + action 
    })).setMimeType(ContentService.MimeType.JSON);
    
  } catch (error) {
    return ContentService.createTextOutput(JSON.stringify({ 
      status: 'error', 
      message: 'Ошибка сервера: ' + error.toString() 
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

// Функция для очистки логов (можно вызвать вручную из редактора скриптов)
function clearVoteLog() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const logSheet = ss.getSheetByName(LOG_SHEET_NAME);
  if (logSheet) {
    const lastRow = logSheet.getLastRow();
    if (lastRow > 1) {
      logSheet.deleteRows(2, lastRow - 1);
    }
  }
}

// Функция для очистки предложений
function clearSuggestions() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sugSheet = ss.getSheetByName(SUGGESTIONS_SHEET_NAME);
  if (sugSheet) {
    const lastRow = sugSheet.getLastRow();
    if (lastRow > 1) {
      sugSheet.deleteRows(2, lastRow - 1);
    }
  }
}
