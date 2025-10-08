/**
 * @OnlyCurrentDoc
 * このファイルは、メイン機能である「チケットデータ取得」の関連ロジックを担当します。
 */

/**
 * チケットデータ取得用のHTMLダイアログを表示します。
 */
function showDataRetrievalDialog() {
  if (!BACKLOG_API_KEY || !BACKLOG_SPACE_ID) { SpreadsheetApp.getUi().alert('スクリプトプロパティが設定されていません。'); return; }
  const html = HtmlService.createHtmlOutputFromFile('Dialog').setWidth(500).setHeight(550);
  SpreadsheetApp.getUi().showModalDialog(html, 'チケットデータ取得');
}

/**
 * Dashboardシートからクライアント名の一覧を取得し、HTMLダイアログ側に返します。
 */
function getClientList() {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(DASHBOARD_SHEET_NAME);
    if (!sheet) return [];
    const values = sheet.getRange(`A2:A${sheet.getLastRow()}`).getValues();
    return values.map(row => row[0]).filter(name => name && name.startsWith('AD_'));
  } catch (e) { return []; }
}

/**
 * 【最終確定版・差分更新】
 * 指定された作成期間のチケットを全て取得し、シート上の既存データと比較して差分を反映します。
 * @param {object} formObject - HTMLフォームから渡されるオブジェクト。
 */
function fetchAndWriteBacklogTickets(formObject) {
  SCRIPT_PROPERTIES.deleteProperty(LOG_PROPERTY_KEY);
  const { clients, startDate, endDate } = formObject;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!clients || clients.length === 0) { appendLog("エラー: クライアントが選択されていません。"); return; }
  
  const dashboardSheet = ss.getSheetByName(DASHBOARD_SHEET_NAME);
  if (!dashboardSheet) { appendLog(`エラー: シート「${DASHBOARD_SHEET_NAME}」が見つかりません。`); return; }
  
  const dashboardData = dashboardSheet.getRange(2, 1, dashboardSheet.getLastRow() - 1, 2).getValues();
  const clientInfoMap = new Map(dashboardData.map(row => [row[0], { projectId: row[1] }]));

  let totalUpdates = 0;
  let totalAdds = 0;
  let latestUpdateDate = null;
  const EXPECTED_HEADERS = [
    'チケットID', 'チケットキー', 'チケットURL', '件名', '本文', '全コメント', 'ステータス', 
    '担当者', '作成者', '作成日', '更新日', '期限日', '種別', '優先度'
  ];

  for (const clientName of clients) {
    try {
      appendLog(`- ${clientName}: 処理中...`);
      const clientInfo = clientInfoMap.get(clientName);
      if (!clientInfo || !clientInfo.projectId || typeof clientInfo.projectId !== 'number') {
        throw new Error(`プロジェクトIDが未設定または数値ではありません。`);
      }
      
      appendLog(`- ${clientName}: 作成期間 ${startDate} ～ ${endDate} のチケットを取得します。`);
      const apiTickets = fetchAllTicketsBasic(clientInfo.projectId, startDate, endDate);
      appendLog(`- ${clientName}: APIから ${apiTickets.length} 件のチケット情報を取得しました。`);
      if (apiTickets.length === 0) {
        appendLog(`- ${clientName}: 指定期間に作成されたチケットはありませんでした。`);
        continue;
      }
      
      let sheet = ss.getSheetByName(clientName);
      if (!sheet) {
        sheet = ss.insertSheet(clientName);
        appendLog(`- ${clientName}: 新規シートを作成しました。`);
      }

      // シートのヘッダーを「正解」のヘッダーに強制的に合わせる
      sheet.getRange(1, 1, 1, EXPECTED_HEADERS.length).setValues([EXPECTED_HEADERS]).setFontWeight('bold');
      const headers = EXPECTED_HEADERS; // 以降の処理は、このヘッダーを基準に行う
      
      const existingTickets = new Map();
      if (sheet.getLastRow() > 1) {
        const keyIndex = headers.indexOf('チケットキー');
        const updatedIndex = headers.indexOf('更新日');
        const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, headers.length).getValues();
        data.forEach((row, index) => {
          if (row[keyIndex]) existingTickets.set(row[keyIndex], { rowIndex: index + 2, updated: row[updatedIndex] });
        });
      }

      const toUpdate = [];
      const toAdd = [];
      for (const ticket of apiTickets) {
        // APIから取得したデータを、EXPECTED_HEADERSの順序に合わせて並べ替える
        // 本文やコメントはAPIデータにないので、''（空文字）が入る
        const rowData = headers.map(header => ticket[header] || '');
        const ticketKey = ticket['チケットキー'];
        
        const ticketUpdateDate = new Date(ticket['更新日']);
        if (!latestUpdateDate || ticketUpdateDate > latestUpdateDate) {
          latestUpdateDate = ticketUpdateDate;
        }

        if (existingTickets.has(ticketKey)) {
          if (ticket['更新日'] > existingTickets.get(ticketKey).updated) {
            toUpdate.push({ rowIndex: existingTickets.get(ticketKey).rowIndex, data: rowData });
          }
        } else {
          toAdd.push(rowData);
        }
      }

      if (toUpdate.length > 0) {
        appendLog(`- ${clientName}: ${toUpdate.length} 件のチケットを更新します...`);
        toUpdate.forEach(item => sheet.getRange(item.rowIndex, 1, 1, item.data.length).setValues([item.data]));
        totalUpdates += toUpdate.length;
      }
      if (toAdd.length > 0) {
        appendLog(`- ${clientName}: ${toAdd.length} 件のチケットを新規追加します...`);
        sheet.getRange(sheet.getLastRow() + 1, 1, toAdd.length, toAdd[0].length).setValues(toAdd);
        totalAdds += toAdd.length;
      }
      if (toUpdate.length === 0 && toAdd.length === 0) {
        appendLog(`- ${clientName}: 更新・追加対象のチケットはありませんでした。`);
      }
      
      appendLog(`- ${clientName}: 完了`);
    } catch (e) {
      appendLog(`- ${clientName}: エラー - ${e.message}`);
    }
  }

  if(latestUpdateDate) {
    clients.forEach(clientName => updateDashboardTimestamp(clientName, latestUpdateDate));
    appendLog(`\nDashboardの最終更新日時を ${latestUpdateDate.toLocaleString()} に更新しました。`);
  }
  appendLog(`\nすべての処理が完了しました。\n更新: ${totalUpdates}件, 新規追加: ${totalAdds}件`);
}