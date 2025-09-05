function createMenu() {
  const ui = SpreadsheetApp.getUi();
  
  ui.createMenu('データ収集')
    .addItem('ハッシュタグID取得', 'executeHashtagIds')
    .addItem('トップメディア取得', 'processTopMedia')
    .addToUi();
}

function executeHashtagIds() {
  const ui = SpreadsheetApp.getUi();
  
  const response = ui.alert(
    'ハッシュタグID取得',
    'ハッシュタグ一覧シートからハッシュタグIDを取得します。\n既にIDが設定されている行はスキップされます。\n\n実行しますか？',
    ui.ButtonSet.YES_NO
  );
  
  if (response !== ui.Button.YES) {
    return;
  }
  
  try {
    const result = processHashtagIds();
    if (result.success) {
      ui.alert('実行完了', result.message, ui.ButtonSet.OK);
    } else {
      ui.alert('実行エラー', result.message, ui.ButtonSet.OK);
    }
  } catch (error) {
    ui.alert('エラー', 'ハッシュタグID取得処理の実行中にエラーが発生しました: ' + error.toString(), ui.ButtonSet.OK);
  }
} 