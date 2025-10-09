/**
 * @OnlyCurrentDoc
 * このファイルは、Dashboardシートの集計と更新に関する機能を担当します。
 */

/**
 * 各クライアントシートのデータを集計し、Dashboardシートを更新します。
 */
function updateDashboard() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  const dashboardSheet = ss.getSheetByName(DASHBOARD_SHEET_NAME);
  if (!dashboardSheet) { ui.alert(`シート「${DASHBOARD_SHEET_NAME}」が見つかりません。`); return; }
  
  ss.toast('ダッシュボード更新を開始します...', '開始', 5);

  try {
    const clientSheets = ss.getSheets().filter(sheet => sheet.getName().startsWith('AD_'));
    if (clientSheets.length === 0) { ui.alert('集計対象のクライアントシートが見つかりません。'); return; }
    ss.toast(`集計対象: ${clientSheets.length}シート`, '準備完了', 5);

    const clientAggregation = {};
    const completedMonths = new Set();
    
    for (let i = 0; i < clientSheets.length; i++) {
      const sheet = clientSheets[i];
      const clientName = sheet.getName();
      ss.toast(`集計中 (${i + 1}/${clientSheets.length}): ${clientName}`, '処理中', 5);
      clientAggregation[clientName] = { 'Open': 0, 'InProgress': 0, 'Closed': {}, };
      const data = sheet.getDataRange().getValues();
      if (data.length < 2) continue;
      const headers = data[0];
      const createdDateIndex = headers.indexOf('作成日');
      const updatedDateIndex = headers.indexOf('更新日');
      const statusIndex = headers.indexOf('ステータス');
      
      if (createdDateIndex === -1 || statusIndex === -1 || updatedDateIndex === -1) { continue; }
      
      for (let j = 1; j < data.length; j++) {
        const row = data[j];
        const status = row[statusIndex];
        
        if (status === 'Closed' || status === 'Resolved') {
          const targetDate = new Date(row[updatedDateIndex]);
          if (targetDate >= new Date('2025-01-01T00:00:00Z')) {
            const yearMonth = `${targetDate.getFullYear()}/${('0' + (targetDate.getMonth() + 1)).slice(-2)}`;
            completedMonths.add(yearMonth);
            if (!clientAggregation[clientName]['Closed'][yearMonth]) { clientAggregation[clientName]['Closed'][yearMonth] = 0; }
            clientAggregation[clientName]['Closed'][yearMonth]++;
          }
        } else if (status === 'Open' || status === 'InProgress') {
          const targetDate = new Date(row[createdDateIndex]);
          if (targetDate >= new Date('2025-01-01T00:00:00Z')) {
            clientAggregation[clientName][status]++;
          }
        }
      }
    }
    ss.toast('全シートの集計完了。書き込み中...', '書き込み中', 7);
    writeToDashboard_revised(dashboardSheet, clientAggregation, Array.from(completedMonths).sort());
    ss.toast('ダッシュボードが更新されました。', '完了', 5);
  } catch (e) {
    Logger.log(e);
    ui.alert(`エラーが発生しました: ${e.message}\n詳細は「実行数」ログを確認してください。`);
  }
}

/**
 * 集計データをDashboardシートに書き込み、条件付き書式を設定します。
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - 書き込み対象のDashboardシートオブジェクト。
 * @param {object} clientAggregation - クライアントごとの集計済みデータ。
 * @param {string[]} sortedMonths - ソート済みの完了月（YYYY/MM）の配列。
 */
function writeToDashboard_revised(sheet, clientAggregation, sortedMonths) {
  const WRITE_START_COL = 8; // H列（
  const WRITE_END_COL = 22; // V列
  const NUM_COLUMNS = WRITE_END_COL - WRITE_START_COL + 1;

  const allClientNames = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues();
  const targetRows = [];
  const clientList = [];
  allClientNames.forEach((name, index) => {
    if (name[0] && name[0].startsWith('AD_')) {
      targetRows.push(index + 2);
      clientList.push(name[0]);
    }
  });

  if (targetRows.length === 0) {
    SpreadsheetApp.getUi().alert('DashboardシートにA列が`AD_`で始まる行が見つかりませんでした。');
    return;
  }
  
  // F列に素材URLのヘッダーを設定
  sheet.getRange(1, 6).setValue('素材URL');
  sheet.getRange(1, 6).setFontWeight('bold');
  
  // G列にAI活用有無のヘッダーを設定
  sheet.getRange(1, 7).setValue('AI活用有無');
  sheet.getRange(1, 7).setFontWeight('bold');
  
  // F列にGoogleDriveのURLを設定
  setGoogleDriveUrls(sheet, clientList, targetRows);
  
  // G列にAI活用有無のデータを設定
  setAiUsageData(sheet, clientList, targetRows);
  
  targetRows.forEach(rowIndex => {
    sheet.getRange(rowIndex, WRITE_START_COL, 1, NUM_COLUMNS).clearContent();
  });
  sheet.getRange(1, WRITE_START_COL, 1, NUM_COLUMNS).clearContent();
  
  const fixedHeaders = ['未対応', '処理中'];
  const monthHeaders = sortedMonths.map(month => `完了(${month})`);
  let allHeaders = [...fixedHeaders, ...monthHeaders];
  if (allHeaders.length > NUM_COLUMNS) {
    allHeaders = allHeaders.slice(0, NUM_COLUMNS);
    SpreadsheetApp.getActiveSpreadsheet().toast('注意: 表示月が多すぎるため一部省略されました。', '警告', 10);
  }
  if (allHeaders.length > 0) {
    sheet.getRange(1, WRITE_START_COL, 1, allHeaders.length).setValues([allHeaders]);
  }

  clientList.forEach((clientName, index) => {
    const aggregationData = clientAggregation[clientName];
    let rowData = [];
    if (aggregationData) {
      rowData.push(aggregationData['Open'] || 0);
      rowData.push(aggregationData['InProgress'] || 0);
      for (const month of sortedMonths) {
        rowData.push(aggregationData['Closed'][month] || 0);
      }
    }
    const outputRow = rowData.slice(0, NUM_COLUMNS);
    if(outputRow.length > 0) {
      const targetRowIndex = targetRows[index];
      sheet.getRange(targetRowIndex, WRITE_START_COL, 1, outputRow.length).setValues([outputRow]);
    }
  });
  
  sheet.clearConditionalFormatRules();
  const colors = ['#fff8e1', '#ffecb3', '#ffd54f', '#ffb300', '#ff8f00'];
  const targetRanges = targetRows.map(rowIndex => `H${rowIndex}:V${rowIndex}`); // H:V に変更（F列に素材URL、G列にAI活用有無を追加）
  const rules = [
    SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThanOrEqualTo(31).setBackground(colors[4]).setRanges(targetRanges.map(r => sheet.getRange(r))).build(),
    SpreadsheetApp.newConditionalFormatRule().whenNumberBetween(21, 30).setBackground(colors[3]).setRanges(targetRanges.map(r => sheet.getRange(r))).build(),
    SpreadsheetApp.newConditionalFormatRule().whenNumberBetween(11, 20).setBackground(colors[2]).setRanges(targetRanges.map(r => sheet.getRange(r))).build(),
    SpreadsheetApp.newConditionalFormatRule().whenNumberBetween(6, 10).setBackground(colors[1]).setRanges(targetRanges.map(r => sheet.getRange(r))).build(),
    SpreadsheetApp.newConditionalFormatRule().whenNumberBetween(1, 5).setBackground(colors[0]).setRanges(targetRanges.map(r => sheet.getRange(r))).build()
  ];
  sheet.setConditionalFormatRules(rules);
}

/**
 * クライアントごとのGoogleDriveのURLマッピングを取得します。
 * @return {object} クライアント名とURLのマッピング
 */
function getGoogleDriveUrlMapping() {
  return {
    'AD_SUNSTAR': 'https://drive.google.com/drive/folders/1mBWwA20vihctWbjh4kXCTWZsMl_Q3Df_',
    'AD_コインムスメ': 'https://drive.google.com/drive/folders/1example_folder_id_coinmusume',
    'AD_サジーワン': 'https://drive.google.com/drive/folders/1example_folder_id_sajione',
    'AD_ウェルビーナス': 'https://drive.google.com/drive/folders/1example_folder_id_wellvenus',
    'AD_鈴木ハーブ研究所': 'https://drive.google.com/drive/folders/1example_folder_id_suzukiherb',
    'AD_TeN': 'https://drive.google.com/drive/folders/1example_folder_id_ten',
    'AD_ミツカン（ZENB）': 'https://drive.google.com/drive/folders/1example_folder_id_zenb',
    'AD_ニチレイフーズ': 'https://drive.google.com/drive/folders/1example_folder_id_nichireifoods',
    'AD_Brooks': 'https://drive.google.com/drive/folders/1example_folder_id_brooks',
    'AD_ユーコープ': 'https://drive.google.com/drive/folders/1example_folder_id_ucoop',
    'AD_タマホーム': 'https://drive.google.com/drive/folders/1example_folder_id_tamahome',
    'AD_Oisix': 'https://drive.google.com/drive/folders/1example_folder_id_oisix'
  };
}

/**
 * F列にGoogleDriveのURLを設定します。
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - 対象シート
 * @param {Array} clientList - クライアント名の配列
 * @param {Array} targetRows - 対象行の配列
 */
function setGoogleDriveUrls(sheet, clientList, targetRows) {
  const googleDriveUrls = getGoogleDriveUrlMapping();
  
  clientList.forEach((clientName, index) => {
    const targetRowIndex = targetRows[index];
    const url = googleDriveUrls[clientName] || '';
    
    if (url) {
      // GoogleDriveのURLを設定（F列 = 6列目）
      sheet.getRange(targetRowIndex, 6).setValue(url);
      sheet.getRange(targetRowIndex, 6).setFontColor('#1a73e8');
      sheet.getRange(targetRowIndex, 6).setFontStyle('underline');
    } else {
      // URLが設定されていない場合は空文字を設定
      sheet.getRange(targetRowIndex, 6).setValue('');
    }
  });
}

/**
 * G列にAI活用有無のデータを設定します。
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - 対象シート
 * @param {Array} clientList - クライアント名の配列
 * @param {Array} targetRows - 対象行の配列
 */
function setAiUsageData(sheet, clientList, targetRows) {
  // クライアントごとのAI活用有無のマッピング
  const aiUsageMapping = {
    'AD_SUNSTAR': 'AI活用配信可',
    'AD_コインムスメ': '',
    'AD_サジーワン': '',
    'AD_ウェルビーナス': '',
    'AD_鈴木ハーブ研究所': '',
    'AD_TeN': '',
    'AD_ミツカン（ZENB）': 'AI活用配信可',
    'AD_ニチレイフーズ': '',
    'AD_Brooks': '',
    'AD_ユーコープ': '',
    'AD_タマホーム': '',
    'AD_Oisix': ''
  };
  
  clientList.forEach((clientName, index) => {
    const targetRowIndex = targetRows[index];
    const aiUsage = aiUsageMapping[clientName] || '';
    
    // G列（7列目）にAI活用有無を設定
    sheet.getRange(targetRowIndex, 7).setValue(aiUsage);
  });
}

/**
 * 指定されたクライアントのGoogleDriveのURLを更新します。
 * @param {string} clientName - クライアント名
 * @param {string} newUrl - 新しいGoogleDriveのURL
 */
function updateGoogleDriveUrl(clientName, newUrl) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const dashboardSheet = ss.getSheetByName(DASHBOARD_SHEET_NAME);
  if (!dashboardSheet) return;
  
  const data = dashboardSheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === clientName) {
      // F列（6列目）にURLを設定
      dashboardSheet.getRange(i + 1, 6).setValue(newUrl);
      dashboardSheet.getRange(i + 1, 6).setFontColor('#1a73e8');
      dashboardSheet.getRange(i + 1, 6).setFontStyle('underline');
      break;
    }
  }
}

/**
 * GoogleDriveのURL管理ダイアログを表示します。
 */
function showGoogleDriveUrlManager() {
  const html = HtmlService.createHtmlOutputFromFile('GoogleDriveUrlManager')
    .setWidth(600)
    .setHeight(500)
    .setTitle('素材URL管理');
  SpreadsheetApp.getUi().showModalDialog(html, 'GoogleDriveのURL管理');
}