function processTopMedia() {
  const ui = SpreadsheetApp.getUi();
  
  const response = ui.prompt(
    'トップメディア取得',
    'ハッシュタグ一覧シートの行番号を入力してください（2行目以降）:',
    ui.ButtonSet.OK_CANCEL
  );
  
  if (response.getSelectedButton() !== ui.Button.OK) {
    return;
  }
  
  const rowNumber = parseInt(response.getResponseText().trim());
  
  if (isNaN(rowNumber) || rowNumber < 2) {
    ui.alert('エラー', '有効な行番号を入力してください（2以上の数値）', ui.ButtonSet.OK);
    return;
  }
  
  try {
    const result = getTopMediaByRow(rowNumber);
    if (result.success) {
      ui.alert('実行完了', result.message, ui.ButtonSet.OK);
    } else {
      ui.alert('実行エラー', result.message, ui.ButtonSet.OK);
    }
  } catch (error) {
    ui.alert('エラー', 'トップメディア取得処理の実行中にエラーが発生しました: ' + error.toString(), ui.ButtonSet.OK);
  }
}

function getTopMediaByRow(rowNumber) {
  try {
    logInfo(`トップメディア取得処理を開始します（行: ${rowNumber}）`);
    
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const hashtagSheet = ss.getSheetByName('ハッシュタグ一覧') || ss.getSheets()[0];
    
    if (!hashtagSheet) {
      throw new Error('ハッシュタグ一覧シートが見つかりません');
    }
    
    const hashtagName = hashtagSheet.getRange(rowNumber, 1).getValue();
    const hashtagId = hashtagSheet.getRange(rowNumber, 2).getValue();
    
    if (!hashtagName || hashtagName.toString().trim() === '') {
      throw new Error(`行${rowNumber}にハッシュタグ名が設定されていません`);
    }
    
    if (!hashtagId || hashtagId.toString().trim() === '') {
      throw new Error(`行${rowNumber}にハッシュタグIDが設定されていません`);
    }
    
    const mediaData = fetchAllTopMedia(hashtagId.toString().trim(), 2000);
    
    if (mediaData.length === 0) {
      return { success: true, message: 'トップメディアが見つかりませんでした' };
    }
    
    const sheetName = createTopMediaSheetName(hashtagName.toString().trim());
    const mediaSheet = createTopMediaSheet(ss, sheetName);
    
    writeTopMediaData(mediaSheet, mediaData);
    
    const message = `トップメディア取得完了\nシート名: ${sheetName}\n取得件数: ${mediaData.length}件`;
    logInfo(message);
    
    return { success: true, message: message };
    
  } catch (error) {
    logError('getTopMediaByRow', error, { row: rowNumber });
    return { success: false, message: 'トップメディア取得処理でエラーが発生しました: ' + error.toString() };
  }
}

function fetchAllTopMedia(hashtagId, maxItems = 2000) {
  const config = getInstagramConfig();
  const allMedia = [];
  let nextUrl = null;
  let requestCount = 0;
  
  const baseUrl = `https://graph.facebook.com/${config.apiVersion}/${hashtagId}/top_media`;
  const baseParams = {
    user_id: config.userId,
    fields: 'id,media_type,comments_count,like_count,caption,permalink,media_url',
    access_token: config.accessToken,
    limit: 50
  };
  
  do {
    requestCount++;
    logInfo(`トップメディア取得リクエスト ${requestCount}回目`);
    
    let url;
    if (nextUrl) {
      url = nextUrl;
    } else {
      const queryString = Object.keys(baseParams)
        .map(key => `${encodeURIComponent(key)}=${encodeURIComponent(baseParams[key])}`)
        .join('&');
      url = `${baseUrl}?${queryString}`;
    }
    
    const result = retryFunction(() => {
      const response = UrlFetchApp.fetch(url, {
        method: 'GET',
        headers: {
          'Content-Type': 'application/json'
        },
        muteHttpExceptions: true
      });
      
      const responseCode = response.getResponseCode();
      const responseText = response.getContentText();
      
      if (responseCode === 500) {
        logInfo('サーバーエラー（500）が発生しました。リトライします...');
        throw new Error(`サーバーエラー: ${responseText}`);
      }
      
      if (responseCode === 429) {
        logInfo('レート制限エラー（429）が発生しました。リトライします...');
        throw new Error(`レート制限エラー: ${responseText}`);
      }
      
      if (responseCode !== 200) {
        logError('fetchAllTopMedia', new Error(`API呼び出しエラー: ${responseCode} - ${responseText}`), { 
          requestCount: requestCount, 
          hashtagId: hashtagId,
          responseCode: responseCode
        });
        return null; // リトライしないエラー
      }
      
      return JSON.parse(responseText);
      
    }, 3, 2000);
    
    if (!result) {
      logInfo('リトライ不可能なエラーのため処理を終了します');
      break;
    }
    
    if (result.data && Array.isArray(result.data)) {
      allMedia.push(...result.data);
      logInfo(`${result.data.length}件のメディアを取得しました（累計: ${allMedia.length}件）`);
    }
    
    nextUrl = result.paging && result.paging.next ? result.paging.next : null;
    
    if (allMedia.length >= maxItems) {
      logInfo(`上限件数（${maxItems}件）に達したため処理を終了します`);
      break;
    }
    
    if (nextUrl) {
      sleep(1000);
    }
    
  } while (nextUrl && allMedia.length < maxItems);
  
  return allMedia.slice(0, maxItems);
}

function createTopMediaSheetName(hashtagName) {
  const today = new Date();
  const dateString = Utilities.formatDate(today, Session.getScriptTimeZone(), 'yyMMdd');
  return `${hashtagName}_${dateString}`;
}

function createTopMediaSheet(spreadsheet, sheetName) {
  let sheet = spreadsheet.getSheetByName(sheetName);
  
  if (sheet) {
    spreadsheet.deleteSheet(sheet);
    logInfo(`既存のシート「${sheetName}」を削除しました`);
  }
  
  sheet = spreadsheet.insertSheet(sheetName);
  
  const headers = [
    'ID',
    'メディアタイプ',
    'コメント数',
    'いいね数',
    '投稿内容',
    'パーマリンク',
    'メディアURL'
  ];
  
  createHeaderRow(sheet, headers);
  adjustColumnWidths(sheet, headers);
  
  logInfo(`新しいシート「${sheetName}」を作成しました`);
  return sheet;
}

function adjustColumnWidths(sheet, headers) {
  try {
    for (let i = 0; i < headers.length; i++) {
      const columnIndex = i + 1;
      const headerText = headers[i];
      
      if (columnIndex >= 5 && columnIndex <= 7) {
        // E列、F列、G列（投稿内容、パーマリンク、メディアURL）は最低300px
        sheet.setColumnWidth(columnIndex, 300);
        logInfo(`列${columnIndex}（${headerText}）の幅を300pxに設定しました`);
      } else {
        // その他の列は文字数+40px
        const textLength = headerText.length;
        const width = Math.max(textLength * 10 + 40, 80); // 最低80px
        sheet.setColumnWidth(columnIndex, width);
        logInfo(`列${columnIndex}（${headerText}）の幅を${width}pxに設定しました`);
      }
    }
  } catch (error) {
    logError('adjustColumnWidths', error);
  }
}

function writeTopMediaData(sheet, mediaData) {
  if (!mediaData || mediaData.length === 0) return;
  
  const rows = mediaData.map(media => [
    media.id || '',
    media.media_type || '',
    media.comments_count || 0,
    media.like_count || 0,
    media.caption || '',
    media.permalink || '',
    media.media_url || ''
  ]);
  
  const range = sheet.getRange(2, 1, rows.length, 7);
  range.setValues(rows);
  
  logInfo(`${rows.length}件のメディアデータをシートに書き込みました`);
} 