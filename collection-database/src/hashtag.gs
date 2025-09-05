function processHashtagIds() {
  try {
    logInfo('ハッシュタグID取得処理を開始します');
    
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('ハッシュタグ一覧') || ss.getSheets()[0];
    
    if (!sheet) {
      throw new Error('ハッシュタグ一覧シートが見つかりません');
    }
    
    setupHashtagSheet(sheet);
    
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) {
      logInfo('処理対象のハッシュタグがありません');
      return { success: true, message: '処理対象のハッシュタグがありません' };
    }
    
    const range = sheet.getRange(2, 1, lastRow - 1, 2);
    const values = range.getValues();
    
    let processedCount = 0;
    let skippedCount = 0;
    let errorCount = 0;
    
    for (let i = 0; i < values.length; i++) {
      const rowIndex = i + 2;
      const hashtag = values[i][0];
      const existingId = values[i][1];
      
      if (!hashtag || hashtag.toString().trim() === '') {
        continue;
      }
      
      if (existingId && existingId.toString().trim() !== '') {
        logInfo(`行${rowIndex}: ハッシュタグ「${hashtag}」は既にIDが設定されているためスキップします`);
        skippedCount++;
        continue;
      }
      
      try {
        const hashtagId = getHashtagId(hashtag.toString().trim());
        
        if (hashtagId) {
          sheet.getRange(rowIndex, 2).setValue(hashtagId);
          logInfo(`行${rowIndex}: ハッシュタグ「${hashtag}」のID「${hashtagId}」を取得しました`);
          processedCount++;
        } else {
          logError('processHashtagIds', new Error('ハッシュタグIDが取得できませんでした'), { hashtag: hashtag, row: rowIndex });
          errorCount++;
        }
        
        sleep(1000);
        
      } catch (error) {
        logError('processHashtagIds', error, { hashtag: hashtag, row: rowIndex });
        errorCount++;
      }
    }
    
    const message = `処理完了 - 処理済み: ${processedCount}件, スキップ: ${skippedCount}件, エラー: ${errorCount}件`;
    logInfo(message);
    
    return { 
      success: true, 
      message: message,
      processed: processedCount,
      skipped: skippedCount,
      errors: errorCount
    };
    
  } catch (error) {
    logError('processHashtagIds', error);
    return { success: false, message: 'ハッシュタグID取得処理でエラーが発生しました: ' + error.toString() };
  }
}

function setupHashtagSheet(sheet) {
  const headers = ['ハッシュタグ名', 'ハッシュタグID'];
  
  if (sheet.getLastRow() === 0) {
    createHeaderRow(sheet, headers);
  } else {
    const firstRowValues = sheet.getRange(1, 1, 1, 2).getValues()[0];
    if (firstRowValues[0] !== headers[0] || firstRowValues[1] !== headers[1]) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    }
    formatHeaderRow(sheet);
  }
}

function getHashtagId(hashtag) {
  const config = getInstagramConfig();
  
  const url = `https://graph.facebook.com/${config.apiVersion}/ig_hashtag_search`;
  const params = {
    user_id: config.userId,
    q: hashtag,
    access_token: config.accessToken
  };
  
  const queryString = Object.keys(params)
    .map(key => `${encodeURIComponent(key)}=${encodeURIComponent(params[key])}`)
    .join('&');
  
  const fullUrl = `${url}?${queryString}`;
  
  logInfo(`生成されたURL: ${url}?user_id=${config.userId}&q=${hashtag}&access_token=${config.accessToken.substring(0, 20)}...`);
  
  return retryFunction(() => {
    logInfo(`APIリクエスト実行: ${hashtag}`);
    
    const response = UrlFetchApp.fetch(fullUrl, {
      method: 'GET',
      headers: {
        'Content-Type': 'application/json'
      }
    });
    
    const responseCode = response.getResponseCode();
    const responseText = response.getContentText();
    
    if (responseCode !== 200) {
      throw new Error(`API呼び出しエラー: ${responseCode} - ${responseText}`);
    }
    
    const data = JSON.parse(responseText);
    
    if (!data.data || !Array.isArray(data.data) || data.data.length === 0) {
      logInfo(`ハッシュタグ「${hashtag}」が見つかりませんでした`);
      return null;
    }
    
    return data.data[0].id;
    
  }, 3, 2000);
} 