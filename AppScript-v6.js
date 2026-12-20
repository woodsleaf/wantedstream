const SHEET_NAME = null;
const COL_NAME = 1;
const COL_VOTES = 2;
const COL_INTEREST = 3;

const LOG_SHEET_NAME = "VoteLog";
const SUGGESTIONS_SHEET_NAME = "Suggestions";
const SECURITY_SHEET_NAME = "Security";
const AUTHOR_PASSWORD = "your_secure_password_here"; // Измените на свой пароль

// Настройки безопасности
const MAX_ATTEMPTS = 5;           // Максимум попыток до блокировки
const LOCKOUT_MINUTES = 15;       // Длительность блокировки в минутах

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
  
  let secSheet = ss.getSheetByName(SECURITY_SHEET_NAME);
  if (!secSheet) {
    secSheet = ss.insertSheet(SECURITY_SHEET_NAME);
    secSheet.appendRow(["voterToken", "attempts", "lastAttempt", "blockedUntil"]);
    secSheet.hideSheet();
  }
  
  return { logSheet, sugSheet, secSheet };
}

// ============================================
// ПРОВЕРКА БЕЗОПАСНОСТИ
// ============================================
function checkSecurity(secSheet, voterToken) {
  const data = secSheet.getDataRange().getValues();
  const now = new Date();
  let rowIdx = -1;
  let attempts = 0;
  let blockedUntil = null;
  
  // Ищем запись для этого токена
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === voterToken) {
      rowIdx = i + 1;
      attempts = Number(data[i][1]) || 0;
      const blockedStr = String(data[i][3] || '');
      if (blockedStr) {
        blockedUntil = new Date(blockedStr);
      }
      break;
    }
  }
  
  // Если заблокирован и срок не истёк
  if (blockedUntil && blockedUntil > now) {
    const minutesLeft = Math.ceil((blockedUntil - now) / 60000);
    return { 
      allowed: false, 
      blocked: true, 
      minutesLeft: minutesLeft,
      attemptsLeft: 0
    };
  }
  
  // Если срок блокировки истёк — сбрасываем счётчик
  if (blockedUntil && blockedUntil <= now && rowIdx > 0) {
    secSheet.getRange(rowIdx, 2, 1, 4).clearContent();
    secSheet.getRange(rowIdx, 1).setValue(voterToken);
    return { allowed: true, blocked: false, attemptsLeft: MAX_ATTEMPTS };
  }
  
  const attemptsLeft = MAX_ATTEMPTS - attempts;
  return { allowed: true, blocked: false, attemptsLeft: attemptsLeft };
}

function recordFailedAttempt(secSheet, voterToken) {
  const data = secSheet.getDataRange().getValues();
  const now = new Date();
  let rowIdx = -1;
  let attempts = 0;
  
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === voterToken) {
      rowIdx = i + 1;
      attempts = Number(data[i][1]) || 0;
      break;
    }
  }
  
  attempts++;
  
  if (rowIdx < 0) {
    // Новая запись
    secSheet.appendRow([voterToken, attempts, now.toISOString(), '']);
  } else {
    secSheet.getRange(rowIdx, 2).setValue(attempts);
    secSheet.getRange(rowIdx, 3).setValue(now.toISOString());
    
    // Если достигли лимита — блокируем
    if (attempts >= MAX_ATTEMPTS) {
      const blockedUntil = new Date(now.getTime() + LOCKOUT_MINUTES * 60000);
      secSheet.getRange(rowIdx, 4).setValue(blockedUntil.toISOString());
    }
  }
  
  return attempts;
}

function resetAttempts(secSheet, voterToken) {
  const data = secSheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === voterToken) {
      secSheet.getRange(i + 1, 2, 1, 3).clearContent();
      secSheet.getRange(i + 1, 1).setValue(voterToken);
      break;
    }
  }
}

// ============================================
// ОБРАБОТКА ЗАПРОСОВ
// ============================================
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
    const voterToken = String(params.voterToken || '');
    
    const sheets = ensureSheets();
    const secSheet = sheets.secSheet;
    
    // ============================================
    // ДЕЙСТВИЕ: ПРОВЕРКА ПАРОЛЯ
    // ============================================
    if (action === 'checkPassword') {
      if (!voterToken) {
        return ContentService.createTextOutput(JSON.stringify({ 
          status: 'error', message: 'Отсутствует идентификатор' 
        })).setMimeType(ContentService.MimeType.JSON);
      }
      
      // Проверяем блокировку
      const sec = checkSecurity(secSheet, voterToken);
      if (!sec.allowed) {
        return ContentService.createTextOutput(JSON.stringify({ 
          status: 'error', 
          message: `Слишком много попыток. Повторите через ${sec.minutesLeft} мин.`,
          blocked: true,
          minutesLeft: sec.minutesLeft
        })).setMimeType(ContentService.MimeType.JSON);
      }
      
      // Проверяем пароль
      if (password !== AUTHOR_PASSWORD) {
        const attempts = recordFailedAttempt(secSheet, voterToken);
        const attemptsLeft = MAX_ATTEMPTS - attempts;
        
        return ContentService.createTextOutput(JSON.stringify({ 
          status: 'error', 
          message: attempts > 0 && attemptsLeft <= 3 
            ? `Неверный пароль. Осталось попыток: ${attemptsLeft}` 
            : 'Неверный пароль',
          attemptsLeft: attemptsLeft
        })).setMimeType(ContentService.MimeType.JSON);
      }
      
      // Успех — сбрасываем счётчик
      resetAttempts(secSheet, voterToken);
      return ContentService.createTextOutput(JSON.stringify({ 
        status: 'success', message: 'Пароль верный!' 
      })).setMimeType(ContentService.MimeType.JSON);
    }
    
    // Проверка пароля для действий автора
    const authorActions = ['add', 'approveSuggestion', 'rejectSuggestion'];
    if (authorActions.includes(action)) {
      if (password !== AUTHOR_PASSWORD) {
        return ContentService.createTextOutput(JSON.stringify({ 
          status: 'error', message: 'Неверный пароль автора' 
        })).setMimeType(ContentService.MimeType.JSON);
      }
    }
    
    const sheet = getTargetSheet();
    const logSheet = sheets.logSheet;
    const sugSheet = sheets.sugSheet;
    
    if (action === 'vote') {
      const rowIndex = Number(params.rowIndex);
      const vt = String(params.voterToken);
      
      const logData = logSheet.getDataRange().getValues();
      const alreadyVoted = logData.some(row => String(row[0]) === vt && Number(row[1]) === rowIndex);
      
      if (alreadyVoted) {
        return ContentService.createTextOutput(JSON.stringify({ 
          status: 'error', message: 'Вы уже голосовали за эту игру!' 
        })).setMimeType(ContentService.MimeType.JSON);
      }
      
      const currentVotes = Number(sheet.getRange(rowIndex, COL_VOTES).getValue()) || 0;
      sheet.getRange(rowIndex, COL_VOTES).setValue(currentVotes + 1);
      logSheet.appendRow([vt, rowIndex, new Date().toISOString()]);
      
      return ContentService.createTextOutput(JSON.stringify({ 
        status: 'success', message: 'Голос учтен!' 
      })).setMimeType(ContentService.MimeType.JSON);
    }
    
    if (action === 'add') {
      const newName = String(params.name).trim();
      const newInterest = Number(params.interest) || 0;
      
      if (!newName) {
        return ContentService.createTextOutput(JSON.stringify({ 
          status: 'error', message: 'Название не может быть пустым' 
        })).setMimeType(ContentService.MimeType.JSON);
      }
      
      sheet.appendRow([newName, 0, newInterest]);
      
      return ContentService.createTextOutput(JSON.stringify({ 
        status: 'success', message: 'Игра добавлена!' 
      })).setMimeType(ContentService.MimeType.JSON);
    }
    
    if (action === 'suggest') {
      const newName = String(params.name).trim();
      const vt = String(params.voterToken);
      
      if (!newName) {
        return ContentService.createTextOutput(JSON.stringify({ 
          status: 'error', message: 'Название не может быть пустым' 
        })).setMimeType(ContentService.MimeType.JSON);
      }
      
      sugSheet.appendRow([newName, vt, new Date().toISOString()]);
      
      return ContentService.createTextOutput(JSON.stringify({ 
        status: 'success', message: 'Предложение отправлено!' 
      })).setMimeType(ContentService.MimeType.JSON);
    }
    
    if (action === 'approveSuggestion') {
      const suggestionId = Number(params.suggestionId);
      const name = String(params.name).trim();
      const interest = Number(params.interest) || 5;
      
      if (!name) {
        return ContentService.createTextOutput(JSON.stringify({ 
          status: 'error', message: 'Название не может быть пустым' 
        })).setMimeType(ContentService.MimeType.JSON);
      }
      
      sheet.appendRow([name, 0, interest]);
      sugSheet.deleteRow(suggestionId + 1);
      
      return ContentService.createTextOutput(JSON.stringify({ 
        status: 'success', message: 'Предложение одобрено!' 
      })).setMimeType(ContentService.MimeType.JSON);
    }
    
    if (action === 'rejectSuggestion') {
      const suggestionId = Number(params.suggestionId);
      sugSheet.deleteRow(suggestionId + 1);
      
      return ContentService.createTextOutput(JSON.stringify({ 
        status: 'success', message: 'Предложение отклонено!' 
      })).setMimeType(ContentService.MimeType.JSON);
    }
    
    return ContentService.createTextOutput(JSON.stringify({ 
      status: 'error', message: 'Неизвестное действие: ' + action 
    })).setMimeType(ContentService.MimeType.JSON);
    
  } catch (error) {
    return ContentService.createTextOutput(JSON.stringify({ 
      status: 'error', message: 'Ошибка сервера: ' + error.toString() 
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

function clearVoteLog() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const logSheet = ss.getSheetByName(LOG_SHEET_NAME);
  if (logSheet) {
    const lastRow = logSheet.getLastRow();
    if (lastRow > 1) logSheet.deleteRows(2, lastRow - 1);
  }
}

function clearSuggestions() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sugSheet = ss.getSheetByName(SUGGESTIONS_SHEET_NAME);
  if (sugSheet) {
    const lastRow = sugSheet.getLastRow();
    if (lastRow > 1) sugSheet.deleteRows(2, lastRow - 1);
  }
}

function clearSecurity() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const secSheet = ss.getSheetByName(SECURITY_SHEET_NAME);
  if (secSheet) {
    const lastRow = secSheet.getLastRow();
    if (lastRow > 1) secSheet.deleteRows(2, lastRow - 1);
  }
}
