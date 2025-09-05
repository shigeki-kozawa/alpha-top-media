function formatDate(date, format = 'yyyy-MM-dd HH:mm:ss') {
  if (!date) date = new Date();
  return Utilities.formatDate(date, Session.getScriptTimeZone(), format);
}

function getCurrentTimestamp() {
  return formatDate(new Date());
}

function sleep(milliseconds) {
  Utilities.sleep(milliseconds);
}

function retryFunction(func, maxRetries = 3, delay = 1000) {
  let lastError;
  
  for (let i = 0; i < maxRetries; i++) {
    try {
      return func();
    } catch (error) {
      lastError = error;
      Logger.log(`リトライ ${i + 1}/${maxRetries}: ${error.toString()}`);
      
      if (i < maxRetries - 1) {
        sleep(delay * (i + 1));
      }
    }
  }
  
  throw new Error(`${maxRetries}回のリトライ後も失敗しました: ${lastError.toString()}`);
}

function validateEmail(email) {
  const emailRegex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
  return emailRegex.test(email);
}

function validateUrl(url) {
  try {
    new URL(url);
    return true;
  } catch (error) {
    return false;
  }
}

function sanitizeString(str) {
  if (typeof str !== 'string') return str;
  return str.replace(/[<>\"'&]/g, function(match) {
    const escapeMap = {
      '<': '&lt;',
      '>': '&gt;',
      '"': '&quot;',
      "'": '&#x27;',
      '&': '&amp;'
    };
    return escapeMap[match];
  });
}

function generateUUID() {
  return Utilities.getUuid();
}

function arrayToObject(array, keyField) {
  const result = {};
  array.forEach(item => {
    if (item[keyField]) {
      result[item[keyField]] = item;
    }
  });
  return result;
}

function chunkArray(array, chunkSize) {
  const chunks = [];
  for (let i = 0; i < array.length; i += chunkSize) {
    chunks.push(array.slice(i, i + chunkSize));
  }
  return chunks;
}

function logError(functionName, error, additionalInfo = {}) {
  const errorInfo = {
    function: functionName,
    error: error.toString(),
    timestamp: getCurrentTimestamp(),
    ...additionalInfo
  };
  
  Logger.log('ERROR: ' + JSON.stringify(errorInfo));
  console.error(errorInfo);
}

function logInfo(message, additionalInfo = {}) {
  const logInfo = {
    message: message,
    timestamp: getCurrentTimestamp(),
    ...additionalInfo
  };
  
  Logger.log('INFO: ' + JSON.stringify(logInfo));
}

function isEmptyValue(value) {
  return value === null || value === undefined || value === '' || 
         (Array.isArray(value) && value.length === 0) ||
         (typeof value === 'object' && Object.keys(value).length === 0);
}

function formatHeaderRow(sheet, rowNumber = 1) {
  const lastColumn = sheet.getLastColumn();
  if (lastColumn === 0) return;
  
  const headerRange = sheet.getRange(rowNumber, 1, 1, lastColumn);
  
  headerRange
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setFontWeight('bold')
    .setFontColor('#ffffff')
    .setBackground('#4285f4');
  
  logInfo(`ヘッダー行${rowNumber}のフォーマットを適用しました`, { 
    sheet: sheet.getName(), 
    columns: lastColumn 
  });
}

function createHeaderRow(sheet, headers, rowNumber = 1) {
  if (!headers || headers.length === 0) return;
  
  const headerRange = sheet.getRange(rowNumber, 1, 1, headers.length);
  headerRange.setValues([headers]);
  
  formatHeaderRow(sheet, rowNumber);
  
  logInfo(`ヘッダー行を作成しました`, { 
    sheet: sheet.getName(), 
    headers: headers,
    row: rowNumber
  });
} 