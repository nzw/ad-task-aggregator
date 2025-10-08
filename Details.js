/**
 * @OnlyCurrentDoc
 * チケットの詳細情報（本文・コメント）の取得に関する機能を担当します。
 */

/**
 * 足りない列を正しい位置に挿入するヘルパー関数
 */
function ensureColumn(sheet, currentHeaders, columnName, afterColumnName) {
  let columnIndex = currentHeaders.indexOf(columnName);
  if (columnIndex === -1) {
    const afterIndex = currentHeaders.indexOf(afterColumnName);
    const insertPosition = (afterIndex > -1) ? afterIndex + 2 : sheet.getLastColumn() + 1;
    sheet.insertColumnAfter(insertPosition - 1);
    sheet.getRange(1, insertPosition).setValue(columnName);
    columnIndex = insertPosition - 1;
    SpreadsheetApp.flush();
  }
  return columnIndex;
}


/**
 * 現在アクティブなシートのチケット本文を取得し、追記します。
 */
function fetchBodiesForActiveSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getActiveSheet();
  const ui = SpreadsheetApp.getUi();
  const clientName = sheet.getName();

  if (!clientName.startsWith('AD_')) {
    ui.alert('このシートは本文取得の対象外です。\n`AD_`で始まるクライアントシートを選択してください。');
    return;
  }
  
  ss.toast('準備中...', '開始', 5);
  let headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const ticketIdColIndex = headers.indexOf('チケットID');
  
  if (ticketIdColIndex === -1) {
    ui.alert('「チケットID」列が見つかりません。');
    return;
  }

  const bodyColIndex = ensureColumn(sheet, headers, '本文', '件名');
  sheet.setColumnWidth(bodyColIndex + 1, 300);
  headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0]; // ヘッダー再取得
  
  const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, headers.length).getValues();
  
  const response = ui.alert('選択中のシートの全チケットの「本文」を取得します。実行しますか？', ui.ButtonSet.YES_NO);
  if (response !== ui.Button.YES) return;

  ss.toast('本文の取得を開始します...', '開始', 5);
  try {
    for (let i = 0; i < values.length; i++) {
      const row = i + 2;
      const ticketId = values[i][ticketIdColIndex];
      const ticketKey = values[i][headers.indexOf('チケットキー')];

      ss.toast(`本文取得中 (${i + 1}/${values.length}): ${ticketKey}`, '処理中', 5);
      
      const body = fetchBody(ticketId);
      if (body) {
        sheet.getRange(row, bodyColIndex + 1).setValue(body).setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
        sheet.setRowHeight(row, 50);
      }
    }
    updateDashboardTimestamp(clientName); // Dashboardの更新日時を更新
    ss.toast('本文の取得が完了しました。', '完了', 5);
  } catch (e) {
    ui.alert(`エラーが発生しました: ${e.message}`);
  }
}

/**
 * 現在アクティブなシートのチケットコメントを取得し、追記します。
 */
function fetchCommentsForActiveSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getActiveSheet();
  const ui = SpreadsheetApp.getUi();
  const clientName = sheet.getName();

  if (!clientName.startsWith('AD_')) {
    ui.alert('このシートはコメント取得の対象外です。\n`AD_`で始まるクライアントシートを選択してください。');
    return;
  }
  
  ss.toast('準備中...', '開始', 5);
  let headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const ticketIdColIndex = headers.indexOf('チケットID');

  if (ticketIdColIndex === -1) {
    ui.alert('「チケットID」列が見つかりません。');
    return;
  }
  
  // 「本文」列がなければ先に追加
  ensureColumn(sheet, headers, '本文', '件名');
  headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0]; // ヘッダー再取得

  const commentColIndex = ensureColumn(sheet, headers, '全コメント', '本文');
  sheet.setColumnWidth(commentColIndex + 1, 400);
  headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0]; // ヘッダー再取得

  const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, headers.length).getValues();

  const response = ui.alert('選択中のシートの全チケットの「コメント」を取得します。(時間がかかります) 実行しますか？', ui.ButtonSet.YES_NO);
  if (response !== ui.Button.YES) return;

  ss.toast('コメント取得を開始します...', '開始', 5);
  try {
    for (let i = 0; i < values.length; i++) {
      const row = i + 2;
      const ticketId = values[i][ticketIdColIndex];
      const ticketKey = values[i][headers.indexOf('チケットキー')];
      
      ss.toast(`コメント取得中 (${i + 1}/${values.length}): ${ticketKey}`, '処理中', 5);
      const formattedComments = fetchAndFormatComments(ticketId);
      
      if(formattedComments) {
        sheet.getRange(row, commentColIndex + 1).setValue(formattedComments).setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
        sheet.setRowHeight(row, 100);
      }
    }
    updateDashboardTimestamp(clientName); // Dashboardの更新日時を更新
    ss.toast('コメントの取得が完了しました。', '完了', 5);
  } catch (e) {
    ui.alert(`エラーが発生しました: ${e.message}`);
  }
}