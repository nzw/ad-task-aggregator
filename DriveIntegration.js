/**
 * @OnlyCurrentDoc
 * Google Drive連携機能
 * ディレクトリ構造の取得とファイル数ダッシュボードの更新を行う
 */

const CONFIG_SHEET_NAME = 'Config';
const DRIVE_DASHBOARD_SHEET_NAME = 'Dashboard_drive';

/**
 * ディレクトリ構造取得ダイアログを表示します。
 */
function showDriveStructureDialog() {
  // 権限確認
  const permissionCheck = checkDrivePermissions();
  if (!permissionCheck.hasPermission) {
    SpreadsheetApp.getUi().alert(
      '権限エラー',
      `Google Driveへのアクセス権限が不足しています。\n\n${permissionCheck.message}\n\nGASエディタで「実行」→「権限を確認」から権限を許可してください。`,
      SpreadsheetApp.getUi().ButtonSet.OK
    );
    return;
  }
  
  const html = HtmlService.createHtmlOutputFromFile('DriveStructureDialog')
    .setWidth(600)
    .setHeight(850)
    .setTitle('ディレクトリ構造取得');
  SpreadsheetApp.getUi().showModalDialog(html, 'Google Drive ディレクトリ構造取得');
}

/**
 * 特定階層取得のダイアログを表示します。
 */
function showSpecificFolderDialog() {
  try {
    // Drive権限をチェック
    const permissionCheck = checkDrivePermissions();
    if (!permissionCheck.hasPermission) {
      SpreadsheetApp.getUi().alert(
        '権限エラー',
        `Google Driveへのアクセス権限が不足しています。\n\n${permissionCheck.message}\n\nGASエディタで「実行」→「権限を確認」から権限を許可してください。`,
        SpreadsheetApp.getUi().ButtonSet.OK
      );
      return;
    }
    
    // クライアント一覧を取得
    const clients = getDriveClients();
    if (clients.length === 0) {
      SpreadsheetApp.getUi().alert('DriveURLが設定されているクライアントが見つかりません。');
      return;
    }
    
    // クライアント選択ダイアログ
    const clientNames = clients.map(client => client.name);
    const selectedClient = SpreadsheetApp.getUi().prompt(
      '特定階層取得',
      `対象クライアントを選択してください:\n${clientNames.join('\n')}`,
      SpreadsheetApp.getUi().ButtonSet.OK_CANCEL
    );
    
    if (selectedClient.getSelectedButton() === SpreadsheetApp.getUi().Button.OK) {
      const clientName = selectedClient.getResponseText().trim();
      
      if (!clientNames.includes(clientName)) {
        SpreadsheetApp.getUi().alert('無効なクライアント名です。');
        return;
      }
      
      // 対象パス入力ダイアログ
      const pathInput = SpreadsheetApp.getUi().prompt(
        '特定階層取得',
        `${clientName} の対象パスを入力してください（例: /フォルダA/フォルダB）:`,
        SpreadsheetApp.getUi().ButtonSet.OK_CANCEL
      );
      
      if (pathInput.getSelectedButton() === SpreadsheetApp.getUi().Button.OK) {
        const targetPath = pathInput.getResponseText().trim();
        
        if (targetPath) {
          // 特定階層取得を実行
          const result = getSpecificFolderStructure(clientName, targetPath);
          
          if (result.success) {
            SpreadsheetApp.getUi().alert(`✅ ${result.message}`);
          } else {
            SpreadsheetApp.getUi().alert(`❌ ${result.message}`);
          }
        } else {
          SpreadsheetApp.getUi().alert('対象パスが入力されていません。');
        }
      }
    }
  } catch (e) {
    Logger.log('Error showing specific folder dialog: ' + e.toString());
    SpreadsheetApp.getUi().alert('ダイアログの表示中にエラーが発生しました: ' + e.toString());
  }
}

/**
 * Google Driveへのアクセス権限を確認します。
 * @return {Object} 権限確認結果
 */
function checkDrivePermissions() {
  try {
    // 簡単なDrive操作を試行して権限を確認
    const rootFolder = DriveApp.getRootFolder();
    const folders = rootFolder.getFolders();
    const hasNext = folders.hasNext();
    
    return {
      hasPermission: true,
      message: 'Google Driveへのアクセス権限が確認できました。'
    };
  } catch (e) {
    return {
      hasPermission: false,
      message: `権限エラー: ${e.message}`
    };
  }
}

/**
 * ダッシュボード更新用のクライアント一覧を取得します。
 */
function getDriveClients() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const dashboardSheet = ss.getSheetByName(DRIVE_DASHBOARD_SHEET_NAME);
    if (!dashboardSheet) return [];
    
    const data = dashboardSheet.getDataRange().getValues();
    const clients = [];
    
    for (let i = 1; i < data.length; i++) {
      const clientName = data[i][0]; // A列
      const driveUrl = data[i][4];   // E列（素材URL）※E列（URL）削除により移動
      
      if (clientName && clientName.startsWith('AD_') && driveUrl) {
        // 対応するDriveシートのステータス情報を確認
        const driveSheetName = `${clientName}_Drive`;
        const driveSheet = ss.getSheetByName(driveSheetName);
        let statusInfo = {
          status: '未取得',
          lastUpdate: '',
          progress: '',
          error: ''
        };
        
        if (driveSheet) {
          try {
            const statusCell = driveSheet.getRange(1, 1);
            const statusText = statusCell.getValue();
            
            if (statusText && typeof statusText === 'string') {
              // ステータス情報を解析
              const statusMatch = statusText.match(/ステータス: ([^,]+)/);
              const dateMatch = statusText.match(/(\d{4}\/\d{2}\/\d{2} \d{2}:\d{2})/);
              const progressMatch = statusText.match(/進捗: ([^,]+)/);
              const errorMatch = statusText.match(/エラー: ([^,]+)/);
              
              if (statusMatch) statusInfo.status = statusMatch[1];
              if (dateMatch) statusInfo.lastUpdate = dateMatch[1];
              if (progressMatch) statusInfo.progress = progressMatch[1];
              if (errorMatch) statusInfo.error = errorMatch[1];
            }
          } catch (e) {
            Logger.log(`Error getting status for ${clientName}: ${e.toString()}`);
          }
        }
        
        clients.push({
          name: clientName,
          url: driveUrl,
          status: statusInfo.status,
          lastUpdate: statusInfo.lastUpdate,
          progress: statusInfo.progress,
          error: statusInfo.error
        });
      }
    }
    
    return clients;
  } catch (e) {
    Logger.log('Error in getDriveClients: ' + e.toString());
    return [];
  }
}

/**
 * ディレクトリ構造を取得します（再開機能付き）。
 * @param {Array} selectedClients - 選択されたクライアントの配列
 * @param {number} maxDepth - 最大階層深度
 */
function getDriveStructureWithResume(selectedClients, maxDepth) {
  try {
    appendLog(`ディレクトリ構造取得を開始します。対象クライアント数: ${selectedClients.length}, 最大階層: ${maxDepth}階層`);
    
    for (let i = 0; i < selectedClients.length; i++) {
      const client = selectedClients[i];
      
      // 途中停止状態のクライアントは再開処理
      if (client.status === '途中停止') {
        appendLog(`\n🔄 [${i + 1}/${selectedClients.length}] ${client.name} の処理を再開します...`);
        
        const result = resumeClientProcessing(client.name);
        if (result.success) {
          appendLog(`✅ ${result.message}`);
        } else {
          appendLog(`❌ ${result.message}`);
        }
      } else {
        // 通常の処理
        appendLog(`\n📁 [${i + 1}/${selectedClients.length}] ${client.name} の処理を開始...`);
        
        // 既存の処理ロジックを実行
        processClientDriveStructure(client, maxDepth, i, selectedClients.length);
      }
    }
    
    appendLog(`\n✅ ディレクトリ構造の取得が完了しました！`);
    
  } catch (e) {
    Logger.log('Error in getDriveStructureWithResume: ' + e.toString());
    appendLog(`❌ エラーが発生しました: ${e.toString()}`);
  }
}

/**
 * クライアントのDrive構造を処理します。
 * @param {Object} client - クライアント情報
 * @param {number} maxDepth - 最大階層深度
 * @param {number} index - クライアントのインデックス
 * @param {number} total - 総クライアント数
 */
function processClientDriveStructure(client, maxDepth, index, total) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const driveSheetName = `${client.name}_Drive`;
    let sheet = ss.getSheetByName(driveSheetName);
    
    if (!sheet) {
      // シートが存在しない場合は新規作成
      sheet = ss.insertSheet(driveSheetName);
      appendLog(`  → 新規シート "${driveSheetName}" を作成しました`);
    } else {
      // 既存シートの場合は内容をクリア
      sheet.clear();
      appendLog(`  → 既存シート "${driveSheetName}" をクリアしました`);
    }
    
    // ヘッダーを設定
    setupDriveSheetHeaders(sheet);
    appendLog(`  → ヘッダーを設定しました`);
    
    // ディレクトリ構造を取得
    const folderId = extractFolderIdFromUrl(client.url);
    if (folderId) {
      appendLog(`  → フォルダID: ${folderId} から構造を取得中...`);
      
      // 進捗管理オブジェクトを初期化
      const progressInfo = {
        processedItems: 0,
        startTime: new Date()
      };
      
      // 処理開始ステータスを更新
      updateSheetStatus(sheet, '処理中', '開始中...');
      appendLog(`  → バッチ処理開始: 最大${maxDepth}階層まで取得`);
      
      try {
        // バッチ処理で直接シートに書き込み
        const startRow = 3; // ヘッダーの下から開始
        const endRow = getFolderStructureBatch(folderId, maxDepth, 0, '', sheet, startRow, progressInfo);
        const itemCount = endRow - startRow;
        
        appendLog(`  → ${itemCount} 件のアイテムを取得・書き込みしました`);
        
        // ヘッダーを個数付きで更新
        if (itemCount > 0) {
          updateDriveSheetHeadersWithCountsFromSheet(sheet, startRow, endRow);
          appendLog(`  → ヘッダーを個数付きで更新しました`);
        }
        
        // 処理時間を計算
        const endTime = new Date();
        const processingTime = Math.round((endTime - progressInfo.startTime) / 1000);
        
        // 完了ステータスを更新
        updateSheetStatus(sheet, '完了', `${itemCount}件完了`);
        appendLog(`  → 処理が完了しました (処理時間: ${processingTime}秒)`);
        
      } catch (error) {
        // エラーステータスを更新
        updateSheetStatus(sheet, 'エラー', '', error.toString());
        appendLog(`  → エラーが発生しました: ${error.toString()}`);
        
        // 実行時間制限の場合は途中停止として扱う
        if (error.toString().includes('timeout') || error.toString().includes('time limit')) {
          updateSheetStatus(sheet, '途中停止', '実行時間制限により停止', error.toString());
          appendLog(`  → 実行時間制限により途中停止しました`);
        } else {
          throw error; // その他のエラーは再スロー
        }
      }
    } else {
      appendLog(`  → エラー: フォルダIDを抽出できませんでした (URL: ${client.url})`);
      updateSheetStatus(sheet, 'エラー', '', 'フォルダIDを抽出できませんでした');
    }
    
    appendLog(`[${index + 1}/${total}] ${client.name} の処理が完了しました`);
    
  } catch (e) {
    Logger.log(`Error processing client ${client.name}: ${e.toString()}`);
    appendLog(`❌ ${client.name} の処理中にエラーが発生しました: ${e.toString()}`);
  }
}

/**
 * 指定されたクライアントのディレクトリ構造を取得します。
 * @param {Array} selectedClients - 選択されたクライアントの配列
 * @param {number} maxDepth - 探索する階層の深さ
 */
function getDriveStructure(selectedClients, maxDepth) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  
  try {
    appendLog(`ディレクトリ構造取得を開始します。対象クライアント数: ${selectedClients.length}, 最大階層: 15階層`);
    
    for (let i = 0; i < selectedClients.length; i++) {
      const client = selectedClients[i];
      appendLog(`\n[${i + 1}/${selectedClients.length}] ${client.name} の処理を開始...`);
      
      // シート名を生成
      const sheetName = `${client.name}_Drive`;
      
      // 既存シートを取得または作成
      let sheet = ss.getSheetByName(sheetName);
      if (!sheet) {
        sheet = ss.insertSheet(sheetName);
        appendLog(`  → 新規シート "${sheetName}" を作成しました`);
      } else {
        sheet.clear();
        appendLog(`  → 既存シート "${sheetName}" をクリアしました`);
      }
      
      // ヘッダーを設定
      setupDriveSheetHeaders(sheet);
      appendLog(`  → ヘッダーを設定しました`);
      
      // ディレクトリ構造を取得
      const folderId = extractFolderIdFromUrl(client.url);
      if (folderId) {
        appendLog(`  → フォルダID: ${folderId} から構造を取得中...`);
        
        // 進捗管理オブジェクトを初期化
        const progressInfo = {
          processedItems: 0,
          startTime: new Date()
        };
        
        // 処理開始ステータスを更新
        updateSheetStatus(sheet, '処理中', '開始中...');
        appendLog(`  → バッチ処理開始: 最大15階層まで取得`);
        
        try {
          // バッチ処理で直接シートに書き込み
          const startRow = 3; // ヘッダーの下から開始
          const endRow = getFolderStructureBatch(folderId, 15, 0, '', sheet, startRow, progressInfo);
          const itemCount = endRow - startRow;
          
          appendLog(`  → ${itemCount} 件のアイテムを取得・書き込みしました`);
          
          // ヘッダーを個数付きで更新
          if (itemCount > 0) {
            updateDriveSheetHeadersWithCountsFromSheet(sheet, startRow, endRow);
            appendLog(`  → ヘッダーを個数付きで更新しました`);
          }
          
          // 処理時間を計算
          const endTime = new Date();
          const processingTime = Math.round((endTime - progressInfo.startTime) / 1000);
          
          // 完了ステータスを更新
          updateSheetStatus(sheet, '完了', `${itemCount}件完了`);
          appendLog(`  → 処理が完了しました (処理時間: ${processingTime}秒)`);
          
        } catch (error) {
          // エラーステータスを更新
          updateSheetStatus(sheet, 'エラー', '', error.toString());
          appendLog(`  → エラーが発生しました: ${error.toString()}`);
          
          // 実行時間制限の場合は途中停止として扱う
          if (error.toString().includes('timeout') || error.toString().includes('time limit')) {
            updateSheetStatus(sheet, '途中停止', '実行時間制限により停止', error.toString());
            appendLog(`  → 実行時間制限により途中停止しました`);
          } else {
            throw error; // その他のエラーは再スロー
          }
        }
      } else {
        appendLog(`  → エラー: フォルダIDを抽出できませんでした (URL: ${client.url})`);
        updateSheetStatus(sheet, 'エラー', '', 'フォルダIDを抽出できませんでした');
      }
      
      appendLog(`[${i + 1}/${selectedClients.length}] ${client.name} の処理が完了しました`);
    }
    
    appendLog(`\n✅ ディレクトリ構造の取得が完了しました！`);
    
  } catch (e) {
    Logger.log('Error in getDriveStructure: ' + e.toString());
    appendLog(`\n❌ エラーが発生しました: ${e.message}`);
    throw e;
  }
}

/**
 * Driveシートのヘッダーを設定します。
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - 対象シート
 */
function setupDriveSheetHeaders(sheet) {
  const headers = [
    '階層1', '階層2', '階層3', '階層4', '階層5', '階層6', '階層7', '階層8', '階層9', '階層10',
    '階層11', '階層12', '階層13', '階層14', '階層15', '種別', '作成日', '最終更新日', 'オーナー', 'サイズ', 'MIME Type',
    'ID', 'URL', '親フォルダID', '説明', '共有設定', '閲覧権限', '編集権限', 'コメント権限', 'ダウンロード権限',
    'バージョン', '変更履歴', 'ラベル', 'カスタムプロパティ', 'フルパス'
  ];
  
  sheet.getRange(2, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(2, 1, 1, headers.length).setFontWeight('bold');
  sheet.getRange(2, 1, 1, headers.length).setBackground('#e8f0fe');
  
  // フルパス列（最後の列）を隠し列にする
  sheet.hideColumns(headers.length);
}

/**
 * 階層ヘッダーを更新（個数表示と背景色変更）
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - 対象シート
 * @param {Array} structure - フォルダ構造の配列
 */
function updateDriveSheetHeadersWithCounts(sheet, structure) {
  try {
    // 各階層の個数をカウント
    const levelCounts = new Array(15).fill(0);
    
    structure.forEach(item => {
      if (item.depth < 15) {
        levelCounts[item.depth]++;
      }
    });
    
    // ヘッダーを更新
    for (let i = 0; i < 15; i++) {
      const headerCell = sheet.getRange(2, i + 1);
      const count = levelCounts[i];
      
      if (count > 0) {
        // 個数がある場合：背景色を変更して個数を表示
        headerCell.setValue(`階層${i + 1} (${count})`);
        headerCell.setBackground('#d4edda'); // 薄い緑色
        headerCell.setFontColor('#155724'); // 濃い緑色
      } else {
        // 個数がない場合：通常の表示
        headerCell.setValue(`階層${i + 1}`);
        headerCell.setBackground('#e8f0fe'); // 通常の青色
        headerCell.setFontColor('#000000'); // 黒色
      }
    }
    
  } catch (e) {
    Logger.log('Error updating headers with counts: ' + e.toString());
  }
}

/**
 * シートから階層ヘッダーを更新（個数表示と背景色変更）
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - 対象シート
 * @param {number} startRow - 開始行
 * @param {number} endRow - 終了行
 */
function updateDriveSheetHeadersWithCountsFromSheet(sheet, startRow, endRow) {
  try {
    // 各階層の個数をカウント
    const levelCounts = new Array(15).fill(0);
    
    // シートのデータから個数をカウント
    for (let row = startRow; row < endRow; row++) {
      for (let col = 1; col <= 15; col++) {
        const cellValue = sheet.getRange(row, col).getValue();
        if (cellValue && cellValue.toString().trim() !== '') {
          levelCounts[col - 1]++;
        }
      }
    }
    
    // ヘッダーを更新
    for (let i = 0; i < 15; i++) {
      const headerCell = sheet.getRange(2, i + 1);
      const count = levelCounts[i];
      
      if (count > 0) {
        // 個数がある場合：背景色を変更して個数を表示
        headerCell.setValue(`階層${i + 1} (${count})`);
        headerCell.setBackground('#d4edda'); // 薄い緑色
        headerCell.setFontColor('#155724'); // 濃い緑色
      } else {
        // 個数がない場合：通常の表示
        headerCell.setValue(`階層${i + 1}`);
        headerCell.setBackground('#e8f0fe'); // 通常の青色
        headerCell.setFontColor('#000000'); // 黒色
      }
    }
    
  } catch (e) {
    Logger.log('Error updating headers with counts from sheet: ' + e.toString());
  }
}

/**
 * URLからフォルダIDを抽出します。
 * @param {string} url - Google DriveのURL
 * @return {string} フォルダID
 */
function extractFolderIdFromUrl(url) {
  try {
    // https://drive.google.com/drive/folders/1mBWwA20vihctWbjh4kXCTWZsMl_Q3Df_ 形式
    const match = url.match(/\/folders\/([a-zA-Z0-9_-]+)/);
    return match ? match[1] : null;
  } catch (e) {
    Logger.log('Error extracting folder ID: ' + e.toString());
    return null;
  }
}

/**
 * シートのステータス情報を更新します
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - 対象シート
 * @param {string} status - ステータス（処理中、完了、エラー、途中停止）
 * @param {string} progress - 進捗情報
 * @param {string} error - エラーメッセージ（エラー時のみ）
 */
function updateSheetStatus(sheet, status, progress = '', error = '') {
  try {
    const now = new Date();
    const timestamp = `${now.getFullYear()}/${('0' + (now.getMonth() + 1)).slice(-2)}/${('0' + now.getDate()).slice(-2)} ${('0' + now.getHours()).slice(-2)}:${('0' + now.getMinutes()).slice(-2)}`;
    
    let statusText = `ステータス: ${status}, 最終更新: ${timestamp}`;
    if (progress) {
      statusText += `, 進捗: ${progress}`;
    }
    if (error) {
      statusText += `, エラー: ${error}`;
    }
    
    sheet.getRange(1, 1).setValue(statusText);
  } catch (e) {
    Logger.log('Error updating sheet status: ' + e.toString());
  }
}

/**
 * 特定の階層配下のみを取得します
 * @param {string} clientName - クライアント名
 * @param {string} targetPath - 対象パス（例: "/フォルダA/フォルダB"）
 * @return {Object} 処理結果
 */
function getSpecificFolderStructure(clientName, targetPath) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const driveSheetName = `${clientName}_Drive`;
    const sheet = ss.getSheetByName(driveSheetName);
    
    if (!sheet) {
      return {
        success: false,
        message: `シート "${driveSheetName}" が見つかりません`
      };
    }
    
    // クライアント情報を取得
    const dashboardSheet = ss.getSheetByName(DRIVE_DASHBOARD_SHEET_NAME);
    if (!dashboardSheet) {
      return {
        success: false,
        message: 'ダッシュボードシートが見つかりません'
      };
    }
    
    const data = dashboardSheet.getDataRange().getValues();
    let clientUrl = '';
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === clientName) {
        clientUrl = data[i][4]; // E列（素材URL）※E列（URL）削除により移動
        break;
      }
    }
    
    if (!clientUrl) {
      return {
        success: false,
        message: 'クライアントのURLが見つかりません'
      };
    }
    
    // フォルダIDを取得
    const folderId = extractFolderIdFromUrl(clientUrl);
    if (!folderId) {
      return {
        success: false,
        message: 'フォルダIDを抽出できませんでした'
      };
    }
    
    // 対象パスからフォルダIDを特定
    const targetFolderId = findFolderIdByPath(folderId, targetPath);
    if (!targetFolderId) {
      return {
        success: false,
        message: `対象パス "${targetPath}" が見つかりません`
      };
    }
    
    // 進捗管理オブジェクトを初期化
    const progressInfo = {
      processedItems: 0,
      startTime: new Date(),
      targetPath: targetPath
    };
    
    // 処理開始ステータスを更新
    updateSheetStatus(sheet, '処理中', `特定階層取得中: ${targetPath}`);
    
    // 対象フォルダ配下のみを取得
    const startRow = sheet.getLastRow() + 1;
    const endRow = getFolderStructureBatchSpecific(targetFolderId, 15, 0, targetPath, sheet, startRow, progressInfo);
    const newItemCount = endRow - startRow;
    
    // ヘッダーを個数付きで更新
    if (newItemCount > 0) {
      updateDriveSheetHeadersWithCountsFromSheet(sheet, 3, endRow);
    }
    
    // 完了ステータスを更新
    updateSheetStatus(sheet, '完了', `${newItemCount}件取得完了 (${targetPath})`);
    
    return {
      success: true,
      message: `${clientName} の "${targetPath}" 配下から ${newItemCount}件のアイテムを取得しました`
    };
    
  } catch (e) {
    Logger.log(`Error getting specific folder structure for ${clientName}: ${e.toString()}`);
    return {
      success: false,
      message: `特定階層取得中にエラーが発生しました: ${e.toString()}`
    };
  }
}

/**
 * パスからフォルダIDを特定します
 * @param {string} rootFolderId - ルートフォルダID
 * @param {string} targetPath - 対象パス
 * @return {string} フォルダID
 */
function findFolderIdByPath(rootFolderId, targetPath) {
  try {
    if (!targetPath || targetPath === '/' || targetPath === '') {
      return rootFolderId;
    }
    
    const pathParts = targetPath.split('/').filter(part => part.trim() !== '');
    let currentFolderId = rootFolderId;
    
    for (const folderName of pathParts) {
      const folder = DriveApp.getFolderById(currentFolderId);
      const subFolders = folder.getFolders();
      let found = false;
      
      while (subFolders.hasNext()) {
        const subFolder = subFolders.next();
        if (subFolder.getName() === folderName) {
          currentFolderId = subFolder.getId();
          found = true;
          break;
        }
      }
      
      if (!found) {
        Logger.log(`Folder not found: ${folderName} in path ${targetPath}`);
        return null;
      }
    }
    
    return currentFolderId;
  } catch (e) {
    Logger.log(`Error finding folder by path: ${e.toString()}`);
    return null;
  }
}

/**
 * 途中停止したクライアントの処理を再開します（インテリジェント再開）
 * @param {string} clientName - クライアント名
 * @return {Object} 処理結果
 */
function resumeClientProcessing(clientName) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const driveSheetName = `${clientName}_Drive`;
    const sheet = ss.getSheetByName(driveSheetName);
    
    if (!sheet) {
      return {
        success: false,
        message: `シート "${driveSheetName}" が見つかりません`
      };
    }
    
    // 現在のステータスを確認
    const statusCell = sheet.getRange(1, 1);
    const statusText = statusCell.getValue();
    
    if (!statusText || !statusText.includes('途中停止')) {
      return {
        success: false,
        message: 'このクライアントは途中停止状態ではありません'
      };
    }
    
    // クライアント情報を取得
    const dashboardSheet = ss.getSheetByName(DRIVE_DASHBOARD_SHEET_NAME);
    if (!dashboardSheet) {
      return {
        success: false,
        message: 'ダッシュボードシートが見つかりません'
      };
    }
    
    const data = dashboardSheet.getDataRange().getValues();
    let clientUrl = '';
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === clientName) {
        clientUrl = data[i][4]; // E列（素材URL）※E列（URL）削除により移動
        break;
      }
    }
    
    if (!clientUrl) {
      return {
        success: false,
        message: 'クライアントのURLが見つかりません'
      };
    }
    
    // 再開処理を実行
    const folderId = extractFolderIdFromUrl(clientUrl);
    if (!folderId) {
      return {
        success: false,
        message: 'フォルダIDを抽出できませんでした'
      };
    }
    
    // インテリジェント再開：既存データを分析して最適な再開ポイントを決定
    const resumeInfo = analyzeResumePoint(sheet);
    
    // 進捗管理オブジェクトを初期化
    const progressInfo = {
      processedItems: resumeInfo.existingItems,
      startTime: new Date(),
      resumeFrom: resumeInfo.resumePoint
    };
    
    // 処理開始ステータスを更新
    updateSheetStatus(sheet, '処理中', `再開中... (${resumeInfo.existingItems}件既存)`);
    
    // バッチ処理で直接シートに書き込み（再開ポイントから）
    const startRow = resumeInfo.startRow;
    const endRow = getFolderStructureBatchResume(folderId, 15, 0, '', sheet, startRow, progressInfo, resumeInfo);
    const newItemCount = endRow - startRow;
    const totalItemCount = resumeInfo.existingItems + newItemCount;
    
    // ヘッダーを個数付きで更新
    if (totalItemCount > 0) {
      updateDriveSheetHeadersWithCountsFromSheet(sheet, 3, endRow);
    }
    
    // 完了ステータスを更新
    updateSheetStatus(sheet, '完了', `${totalItemCount}件完了 (${newItemCount}件新規)`);
    
    return {
      success: true,
      message: `${clientName} の処理を再開し、${newItemCount}件の新規アイテムを取得しました (合計: ${totalItemCount}件)`
    };
    
  } catch (e) {
    Logger.log(`Error resuming client processing for ${clientName}: ${e.toString()}`);
    return {
      success: false,
      message: `再開処理中にエラーが発生しました: ${e.toString()}`
    };
  }
}

/**
 * 再開ポイントを分析します
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - 対象シート
 * @return {Object} 再開情報
 */
function analyzeResumePoint(sheet) {
  try {
    const lastRow = sheet.getLastRow();
    const existingItems = Math.max(0, lastRow - 2); // ヘッダー行を除く
    
    if (existingItems === 0) {
      // データがない場合は最初から開始
      return {
        existingItems: 0,
        startRow: 3,
        resumePoint: 'root',
        lastProcessedPath: '',
        lastProcessedDepth: 0
      };
    }
    
    // 最後の行のデータを分析
    const lastRowData = sheet.getRange(lastRow, 1, 1, 36).getValues()[0];
    const fullPath = lastRowData[34] || ''; // Z列（フルパス）
    const depth = getDepthFromRowData(lastRowData);
    
    // 最後に処理されたパスから再開ポイントを決定
    let resumePoint = 'root';
    let lastProcessedPath = '';
    let lastProcessedDepth = 0;
    
    if (fullPath) {
      // パスを解析して親フォルダから再開
      const pathParts = fullPath.split('/').filter(part => part.trim() !== '');
      if (pathParts.length > 0) {
        // 最後の要素（ファイル/フォルダ）を除いた親パスから再開
        lastProcessedPath = pathParts.slice(0, -1).join('/');
        lastProcessedDepth = Math.max(0, depth - 1);
        resumePoint = 'parent';
      }
    }
    
    return {
      existingItems: existingItems,
      startRow: lastRow + 1, // 既存データの次の行から開始
      resumePoint: resumePoint,
      lastProcessedPath: lastProcessedPath,
      lastProcessedDepth: lastProcessedDepth
    };
    
  } catch (e) {
    Logger.log('Error analyzing resume point: ' + e.toString());
    // エラーの場合は最初から開始
    return {
      existingItems: 0,
      startRow: 3,
      resumePoint: 'root',
      lastProcessedPath: '',
      lastProcessedDepth: 0
    };
  }
}

/**
 * 行データから深度を取得します
 * @param {Array} rowData - 行データ
 * @return {number} 深度
 */
function getDepthFromRowData(rowData) {
  for (let i = 0; i < 15; i++) {
    if (rowData[i] && rowData[i].toString().trim() !== '') {
      return i;
    }
  }
  return 0;
}

/**
 * エラー行を作成します
 * @param {string} folderId - フォルダID
 * @param {string} currentPath - 現在のパス
 * @param {number} currentDepth - 現在の階層深度
 * @param {string} errorMessage - エラーメッセージ
 * @return {Array} エラー行のデータ
 */
function createErrorRow(folderId, currentPath, currentDepth, errorMessage) {
  const row = new Array(36).fill('');
  
  // 階層に応じて名前を配置
  if (currentDepth < 15) {
    row[currentDepth] = `[アクセス権限なし] ${folderId}`;
  }
  
  // その他の情報を設定
  row[15] = 'エラー';
  row[16] = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yy/MM/dd');
  row[17] = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yy/MM/dd');
  row[18] = '不明';
  row[19] = '';
  row[20] = 'application/vnd.google-apps.folder';
  row[21] = folderId;
  row[22] = `https://drive.google.com/drive/folders/${folderId}`;
  row[23] = '';
  row[24] = 'このフォルダにアクセスする権限がありません';
  row[34] = currentPath + '/[アクセス権限なし]';
  
  return row;
}

/**
 * フォルダ行を作成します
 * @param {string} folderName - フォルダ名
 * @param {string} folderId - フォルダID
 * @param {string} url - URL
 * @param {Date} createdDate - 作成日
 * @param {Date} lastUpdated - 最終更新日
 * @param {string} ownerEmail - オーナーメール
 * @param {string} parentId - 親フォルダID
 * @param {string} description - 説明
 * @param {string} fullPath - フルパス
 * @param {number} currentDepth - 現在の階層深度
 * @return {Array} フォルダ行のデータ
 */
function createFolderRow(folderName, folderId, url, createdDate, lastUpdated, ownerEmail, parentId, description, fullPath, currentDepth) {
  const row = new Array(26).fill('');  // Z列まで（26列）
  
  // 階層に応じて名前を配置
  if (currentDepth < 15) {
    row[currentDepth] = `=HYPERLINK("${url}", "${folderName}")`;
  }
  
  // その他の情報を設定
  row[15] = 'フォルダ';
  row[16] = Utilities.formatDate(createdDate, Session.getScriptTimeZone(), 'yy/MM/dd');
  row[17] = Utilities.formatDate(lastUpdated, Session.getScriptTimeZone(), 'yy/MM/dd');
  row[18] = ownerEmail;
  row[19] = '';
  row[20] = 'application/vnd.google-apps.folder';
  row[21] = folderId;
  row[22] = url;
  row[23] = parentId;
  row[24] = description;
  row[25] = fullPath;  // Z列（26列目、0ベースで25）
  
  return row;
}

/**
 * ファイル行を作成します
 * @param {string} fileName - ファイル名
 * @param {string} fileId - ファイルID
 * @param {string} url - URL
 * @param {Date} createdDate - 作成日
 * @param {Date} lastUpdated - 最終更新日
 * @param {string} ownerEmail - オーナーメール
 * @param {string} size - サイズ
 * @param {string} mimeType - MIME Type
 * @param {string} parentId - 親フォルダID
 * @param {string} description - 説明
 * @param {string} fullPath - フルパス
 * @param {number} currentDepth - 現在の階層深度
 * @return {Array} ファイル行のデータ
 */
function createFileRow(fileName, fileId, url, createdDate, lastUpdated, ownerEmail, size, mimeType, parentId, description, fullPath, currentDepth) {
  const row = new Array(26).fill('');  // Z列まで（26列）
  
  // 階層に応じて名前を配置
  if (currentDepth < 15) {
    row[currentDepth] = `=HYPERLINK("${url}", "${fileName}")`;
  }
  
  // その他の情報を設定
  row[15] = 'ファイル';
  row[16] = Utilities.formatDate(createdDate, Session.getScriptTimeZone(), 'yy/MM/dd');
  row[17] = Utilities.formatDate(lastUpdated, Session.getScriptTimeZone(), 'yy/MM/dd');
  row[18] = ownerEmail;
  row[19] = size;
  row[20] = mimeType;
  row[21] = fileId;
  row[22] = url;
  row[23] = parentId;
  row[24] = description;
  row[25] = fullPath;  // Z列（26列目、0ベースで25）
  
  return row;
}

/**
 * フォルダ構造を再帰的に取得します（バッチ処理版・進捗管理付き）
 * @param {string} folderId - フォルダID
 * @param {number} maxDepth - 最大階層深度
 * @param {number} currentDepth - 現在の階層深度
 * @param {string} currentPath - 現在のパス
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - 書き込み先シート
 * @param {number} startRow - 書き込み開始行
 * @param {Object} progressInfo - 進捗情報オブジェクト
 * @return {number} 書き込んだ行数
 */
function getFolderStructureBatch(folderId, maxDepth = 15, currentDepth = 0, currentPath = '', sheet, startRow, progressInfo = null) {
  let currentRow = startRow;
  
  try {
    // フォルダIDの検証
    if (!folderId || typeof folderId !== 'string') {
      Logger.log(`Invalid folder ID: ${folderId}`);
      return currentRow;
    }
    
    // DriveAppの権限確認
    let folder;
    try {
      folder = DriveApp.getFolderById(folderId);
    } catch (driveError) {
      Logger.log(`Drive access error for folder ${folderId}: ${driveError.toString()}`);
      // 権限エラーの場合はエラー行を書き込み
      const errorRow = createErrorRow(folderId, currentPath, currentDepth, driveError.toString());
      sheet.getRange(currentRow, 1, 1, 36).setValues([errorRow]);
      return currentRow + 1;
    }
    
    const folderName = folder.getName();
    const fullPath = currentPath + '/' + folderName;
    
    // フォルダ情報を取得
    let ownerEmail = '不明';
    try {
      const owner = folder.getOwner();
      if (owner) {
        ownerEmail = owner.getEmail();
      }
    } catch (ownerError) {
      Logger.log(`Error getting folder owner: ${ownerError.toString()}`);
    }
    
    let parentId = '';
    try {
      const parents = folder.getParents();
      if (parents.hasNext()) {
        parentId = parents.next().getId();
      }
    } catch (parentError) {
      Logger.log(`Error getting folder parent: ${parentError.toString()}`);
    }
    
    let folderDescription = '';
    try {
      folderDescription = folder.getDescription();
    } catch (descError) {
      Logger.log(`Error getting folder description: ${descError.toString()}`);
    }
    
    // フォルダ情報をシートに書き込み
    const folderRow = createFolderRow(folderName, folderId, folder.getUrl(), 
      folder.getDateCreated(), folder.getLastUpdated(), ownerEmail, 
      parentId, folderDescription, fullPath, currentDepth);
    sheet.getRange(currentRow, 1, 1, 36).setValues([folderRow]);
    currentRow++;
    
    // 進捗情報を更新
    if (progressInfo) {
      progressInfo.processedItems++;
      if (progressInfo.processedItems % 5 === 0) {
        updateSheetStatus(sheet, '処理中', `${progressInfo.processedItems}件処理済み`);
        appendLog(`  → ${progressInfo.processedItems}件処理済み (フォルダ: ${folderName})`);
      }
    }
    
    // 最大深度に達した場合は子要素を取得しない
    if (currentDepth >= maxDepth) {
      return currentRow;
    }
    
    // 子フォルダを取得
    try {
      const subFolders = folder.getFolders();
      while (subFolders.hasNext()) {
        try {
          const subFolder = subFolders.next();
          currentRow = getFolderStructureBatch(subFolder.getId(), maxDepth, currentDepth + 1, fullPath, sheet, currentRow, progressInfo);
        } catch (subFolderError) {
          Logger.log(`Error accessing subfolder: ${subFolderError.toString()}`);
          // 個別のフォルダエラーは無視して続行
        }
      }
    } catch (folderAccessError) {
      Logger.log(`Error accessing subfolders: ${folderAccessError.toString()}`);
    }
    
    // ファイルを取得
    try {
      const files = folder.getFiles();
      while (files.hasNext()) {
        try {
          const file = files.next();
          const fileName = file.getName();
          
          // ドットファイルを除外
          if (!fileName.startsWith('.')) {
            let fileOwnerEmail = '不明';
            try {
              const fileOwner = file.getOwner();
              if (fileOwner) {
                fileOwnerEmail = fileOwner.getEmail();
              }
            } catch (fileOwnerError) {
              Logger.log(`Error getting file owner: ${fileOwnerError.toString()}`);
            }
            
            let fileMimeType = '不明';
            try {
              const blob = file.getBlob();
              if (blob) {
                fileMimeType = blob.getContentType();
              }
            } catch (mimeError) {
              Logger.log(`Error getting file MIME type: ${mimeError.toString()}`);
            }
            
            let fileDescription = '';
            try {
              fileDescription = file.getDescription();
            } catch (fileDescError) {
              Logger.log(`Error getting file description: ${fileDescError.toString()}`);
            }
            
            // ファイル情報をシートに書き込み
            const fileRow = createFileRow(fileName, file.getId(), file.getUrl(),
              file.getDateCreated(), file.getLastUpdated(), fileOwnerEmail,
              file.getSize(), fileMimeType, folderId, fileDescription,
              fullPath + '/' + fileName, currentDepth + 1);
            sheet.getRange(currentRow, 1, 1, 36).setValues([fileRow]);
            currentRow++;
            
            // 進捗情報を更新
            if (progressInfo) {
              progressInfo.processedItems++;
              if (progressInfo.processedItems % 5 === 0) {
                updateSheetStatus(sheet, '処理中', `${progressInfo.processedItems}件処理済み`);
                appendLog(`  → ${progressInfo.processedItems}件処理済み (ファイル: ${fileName})`);
              }
            }
          }
        } catch (fileError) {
          Logger.log(`Error accessing file: ${fileError.toString()}`);
          // 個別のファイルエラーは無視して続行
        }
      }
    } catch (fileAccessError) {
      Logger.log(`Error accessing files: ${fileAccessError.toString()}`);
    }
    
  } catch (e) {
    Logger.log(`Error getting folder structure for ${folderId}: ${e.toString()}`);
  }
  
  return currentRow;
}

/**
 * フォルダ構造を再帰的に取得します（再開専用バッチ処理版）
 * @param {string} folderId - フォルダID
 * @param {number} maxDepth - 最大階層深度
 * @param {number} currentDepth - 現在の階層深度
 * @param {string} currentPath - 現在のパス
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - 書き込み先シート
 * @param {number} startRow - 書き込み開始行
 * @param {Object} progressInfo - 進捗情報オブジェクト
 * @param {Object} resumeInfo - 再開情報オブジェクト
 * @return {number} 書き込んだ行数
 */
function getFolderStructureBatchResume(folderId, maxDepth = 15, currentDepth = 0, currentPath = '', sheet, startRow, progressInfo = null, resumeInfo = null) {
  let currentRow = startRow;
  
  try {
    // フォルダIDの検証
    if (!folderId || typeof folderId !== 'string') {
      Logger.log(`Invalid folder ID: ${folderId}`);
      return currentRow;
    }
    
    // 再開ポイントのチェック
    if (resumeInfo && resumeInfo.resumePoint === 'parent') {
      // 親フォルダから再開する場合、現在のパスが再開ポイントより深い場合はスキップ
      if (currentPath && resumeInfo.lastProcessedPath && 
          currentPath.length > resumeInfo.lastProcessedPath.length) {
        return currentRow;
      }
    }
    
    // DriveAppの権限確認
    let folder;
    try {
      folder = DriveApp.getFolderById(folderId);
    } catch (driveError) {
      Logger.log(`Drive access error for folder ${folderId}: ${driveError.toString()}`);
      // 権限エラーの場合はエラー行を書き込み
      const errorRow = createErrorRow(folderId, currentPath, currentDepth, driveError.toString());
      sheet.getRange(currentRow, 1, 1, 36).setValues([errorRow]);
      return currentRow + 1;
    }
    
    const folderName = folder.getName();
    const fullPath = currentPath + '/' + folderName;
    
    // 再開ポイントのチェック：既に処理済みのフォルダはスキップ
    if (resumeInfo && resumeInfo.lastProcessedPath && 
        fullPath === resumeInfo.lastProcessedPath) {
      // このフォルダは既に処理済みなので、子要素のみ処理
      Logger.log(`Skipping already processed folder: ${fullPath}`);
    } else {
      // フォルダ情報を取得
      let ownerEmail = '不明';
      try {
        const owner = folder.getOwner();
        if (owner) {
          ownerEmail = owner.getEmail();
        }
      } catch (ownerError) {
        Logger.log(`Error getting folder owner: ${ownerError.toString()}`);
      }
      
      let parentId = '';
      try {
        const parents = folder.getParents();
        if (parents.hasNext()) {
          parentId = parents.next().getId();
        }
      } catch (parentError) {
        Logger.log(`Error getting folder parent: ${parentError.toString()}`);
      }
      
      let folderDescription = '';
      try {
        folderDescription = folder.getDescription();
      } catch (descError) {
        Logger.log(`Error getting folder description: ${descError.toString()}`);
      }
      
      // フォルダ情報をシートに書き込み
      const folderRow = createFolderRow(folderName, folderId, folder.getUrl(), 
        folder.getDateCreated(), folder.getLastUpdated(), ownerEmail, 
        parentId, folderDescription, fullPath, currentDepth);
      sheet.getRange(currentRow, 1, 1, 36).setValues([folderRow]);
      currentRow++;
      
      // 進捗情報を更新
      if (progressInfo) {
        progressInfo.processedItems++;
        if (progressInfo.processedItems % 5 === 0) {
          updateSheetStatus(sheet, '処理中', `${progressInfo.processedItems}件処理済み (再開中)`);
          appendLog(`  → ${progressInfo.processedItems}件処理済み (再開中: フォルダ: ${folderName})`);
        }
      }
    }
    
    // 最大深度に達した場合は子要素を取得しない
    if (currentDepth >= maxDepth) {
      return currentRow;
    }
    
    // 子フォルダを取得
    try {
      const subFolders = folder.getFolders();
      while (subFolders.hasNext()) {
        try {
          const subFolder = subFolders.next();
          currentRow = getFolderStructureBatchResume(subFolder.getId(), maxDepth, currentDepth + 1, fullPath, sheet, currentRow, progressInfo, resumeInfo);
        } catch (subFolderError) {
          Logger.log(`Error accessing subfolder: ${subFolderError.toString()}`);
          // 個別のフォルダエラーは無視して続行
        }
      }
    } catch (folderAccessError) {
      Logger.log(`Error accessing subfolders: ${folderAccessError.toString()}`);
    }
    
    // ファイルを取得
    try {
      const files = folder.getFiles();
      while (files.hasNext()) {
        try {
          const file = files.next();
          const fileName = file.getName();
          
          // ドットファイルを除外
          if (!fileName.startsWith('.')) {
            let fileOwnerEmail = '不明';
            try {
              const fileOwner = file.getOwner();
              if (fileOwner) {
                fileOwnerEmail = fileOwner.getEmail();
              }
            } catch (fileOwnerError) {
              Logger.log(`Error getting file owner: ${fileOwnerError.toString()}`);
            }
            
            let fileMimeType = '不明';
            try {
              const blob = file.getBlob();
              if (blob) {
                fileMimeType = blob.getContentType();
              }
            } catch (mimeError) {
              Logger.log(`Error getting file MIME type: ${mimeError.toString()}`);
            }
            
            let fileDescription = '';
            try {
              fileDescription = file.getDescription();
            } catch (fileDescError) {
              Logger.log(`Error getting file description: ${fileDescError.toString()}`);
            }
            
            // ファイル情報をシートに書き込み
            const fileRow = createFileRow(fileName, file.getId(), file.getUrl(),
              file.getDateCreated(), file.getLastUpdated(), fileOwnerEmail,
              file.getSize(), fileMimeType, folderId, fileDescription,
              fullPath + '/' + fileName, currentDepth + 1);
            sheet.getRange(currentRow, 1, 1, 36).setValues([fileRow]);
            currentRow++;
            
            // 進捗情報を更新
            if (progressInfo) {
              progressInfo.processedItems++;
              if (progressInfo.processedItems % 5 === 0) {
                updateSheetStatus(sheet, '処理中', `${progressInfo.processedItems}件処理済み (再開中)`);
                appendLog(`  → ${progressInfo.processedItems}件処理済み (再開中: ファイル: ${fileName})`);
              }
            }
          }
        } catch (fileError) {
          Logger.log(`Error accessing file: ${fileError.toString()}`);
          // 個別のファイルエラーは無視して続行
        }
      }
    } catch (fileAccessError) {
      Logger.log(`Error accessing files: ${fileAccessError.toString()}`);
    }
    
  } catch (e) {
    Logger.log(`Error getting folder structure for ${folderId}: ${e.toString()}`);
  }
  
  return currentRow;
}

/**
 * フォルダ構造を再帰的に取得します（特定階層専用バッチ処理版）
 * @param {string} folderId - フォルダID
 * @param {number} maxDepth - 最大階層深度
 * @param {number} currentDepth - 現在の階層深度
 * @param {string} currentPath - 現在のパス
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - 書き込み先シート
 * @param {number} startRow - 書き込み開始行
 * @param {Object} progressInfo - 進捗情報オブジェクト
 * @return {number} 書き込んだ行数
 */
function getFolderStructureBatchSpecific(folderId, maxDepth = 15, currentDepth = 0, currentPath = '', sheet, startRow, progressInfo = null) {
  let currentRow = startRow;
  
  try {
    // フォルダIDの検証
    if (!folderId || typeof folderId !== 'string') {
      Logger.log(`Invalid folder ID: ${folderId}`);
      return currentRow;
    }
    
    // DriveAppの権限確認
    let folder;
    try {
      folder = DriveApp.getFolderById(folderId);
    } catch (driveError) {
      Logger.log(`Drive access error for folder ${folderId}: ${driveError.toString()}`);
      // 権限エラーの場合はエラー行を書き込み
      const errorRow = createErrorRow(folderId, currentPath, currentDepth, driveError.toString());
      sheet.getRange(currentRow, 1, 1, 36).setValues([errorRow]);
      return currentRow + 1;
    }
    
    const folderName = folder.getName();
    const fullPath = currentPath + '/' + folderName;
    
    // フォルダ情報を取得
    let ownerEmail = '不明';
    try {
      const owner = folder.getOwner();
      if (owner) {
        ownerEmail = owner.getEmail();
      }
    } catch (ownerError) {
      Logger.log(`Error getting folder owner: ${ownerError.toString()}`);
    }
    
    let parentId = '';
    try {
      const parents = folder.getParents();
      if (parents.hasNext()) {
        parentId = parents.next().getId();
      }
    } catch (parentError) {
      Logger.log(`Error getting folder parent: ${parentError.toString()}`);
    }
    
    let folderDescription = '';
    try {
      folderDescription = folder.getDescription();
    } catch (descError) {
      Logger.log(`Error getting folder description: ${descError.toString()}`);
    }
    
    // フォルダ情報をシートに書き込み
    const folderRow = createFolderRow(folderName, folderId, folder.getUrl(), 
      folder.getDateCreated(), folder.getLastUpdated(), ownerEmail, 
      parentId, folderDescription, fullPath, currentDepth);
    sheet.getRange(currentRow, 1, 1, 36).setValues([folderRow]);
    currentRow++;
    
    // 進捗情報を更新
    if (progressInfo) {
      progressInfo.processedItems++;
      if (progressInfo.processedItems % 5 === 0) {
        updateSheetStatus(sheet, '処理中', `${progressInfo.processedItems}件処理済み (${progressInfo.targetPath})`);
        appendLog(`  → ${progressInfo.processedItems}件処理済み (特定階層: フォルダ: ${folderName})`);
      }
    }
    
    // 最大深度に達した場合は子要素を取得しない
    if (currentDepth >= maxDepth) {
      return currentRow;
    }
    
    // 子フォルダを取得
    try {
      const subFolders = folder.getFolders();
      while (subFolders.hasNext()) {
        try {
          const subFolder = subFolders.next();
          currentRow = getFolderStructureBatchSpecific(subFolder.getId(), maxDepth, currentDepth + 1, fullPath, sheet, currentRow, progressInfo);
        } catch (subFolderError) {
          Logger.log(`Error accessing subfolder: ${subFolderError.toString()}`);
          // 個別のフォルダエラーは無視して続行
        }
      }
    } catch (folderAccessError) {
      Logger.log(`Error accessing subfolders: ${folderAccessError.toString()}`);
    }
    
    // ファイルを取得
    try {
      const files = folder.getFiles();
      while (files.hasNext()) {
        try {
          const file = files.next();
          const fileName = file.getName();
          
          // ドットファイルを除外
          if (!fileName.startsWith('.')) {
            let fileOwnerEmail = '不明';
            try {
              const fileOwner = file.getOwner();
              if (fileOwner) {
                fileOwnerEmail = fileOwner.getEmail();
              }
            } catch (fileOwnerError) {
              Logger.log(`Error getting file owner: ${fileOwnerError.toString()}`);
            }
            
            let fileMimeType = '不明';
            try {
              const blob = file.getBlob();
              if (blob) {
                fileMimeType = blob.getContentType();
              }
            } catch (mimeError) {
              Logger.log(`Error getting file MIME type: ${mimeError.toString()}`);
            }
            
            let fileDescription = '';
            try {
              fileDescription = file.getDescription();
            } catch (fileDescError) {
              Logger.log(`Error getting file description: ${fileDescError.toString()}`);
            }
            
            // ファイル情報をシートに書き込み
            const fileRow = createFileRow(fileName, file.getId(), file.getUrl(),
              file.getDateCreated(), file.getLastUpdated(), fileOwnerEmail,
              file.getSize(), fileMimeType, folderId, fileDescription,
              fullPath + '/' + fileName, currentDepth + 1);
            sheet.getRange(currentRow, 1, 1, 36).setValues([fileRow]);
            currentRow++;
            
            // 進捗情報を更新
            if (progressInfo) {
              progressInfo.processedItems++;
              if (progressInfo.processedItems % 5 === 0) {
                updateSheetStatus(sheet, '処理中', `${progressInfo.processedItems}件処理済み (${progressInfo.targetPath})`);
                appendLog(`  → ${progressInfo.processedItems}件処理済み (特定階層: ファイル: ${fileName})`);
              }
            }
          }
        } catch (fileError) {
          Logger.log(`Error accessing file: ${fileError.toString()}`);
          // 個別のファイルエラーは無視して続行
        }
      }
    } catch (fileAccessError) {
      Logger.log(`Error accessing files: ${fileAccessError.toString()}`);
    }
    
  } catch (e) {
    Logger.log(`Error getting folder structure for ${folderId}: ${e.toString()}`);
  }
  
  return currentRow;
}

/**
 * フォルダ構造をシートに書き込みます。
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - 対象シート
 * @param {Array} structure - フォルダ構造の配列
 */
function writeDriveStructureToSheet(sheet, structure) {
  try {
    const data = [];
    
    structure.forEach(item => {
      const row = new Array(36).fill(''); // 36列分の空配列（15階層 + 21その他列）
      
      // 階層に応じて名前を配置（depthは0ベース、表示は1ベース）
      const displayDepth = item.depth;
      if (displayDepth < 15) {
        // ハイパーリンクを作成
        row[displayDepth] = `=HYPERLINK("${item.url}", "${item.name}")`;
      }
      
      // その他の情報を設定（15階層の後から開始）
      row[15] = item.type;
      row[16] = Utilities.formatDate(item.createdDate, Session.getScriptTimeZone(), 'yy/MM/dd');
      row[17] = Utilities.formatDate(item.lastUpdated, Session.getScriptTimeZone(), 'yy/MM/dd');
      row[18] = item.owner;
      row[19] = item.size;
      row[20] = item.mimeType;
      row[21] = item.id;
      row[22] = item.url;
      row[23] = item.parentId;
      row[24] = item.description;
      row[25] = ''; // 共有設定
      row[26] = ''; // 閲覧権限
      row[27] = ''; // 編集権限
      row[28] = ''; // コメント権限
      row[29] = ''; // ダウンロード権限
      row[30] = ''; // バージョン
      row[31] = ''; // 変更履歴
      row[32] = ''; // ラベル
      row[33] = ''; // カスタムプロパティ
      row[34] = item.fullPath; // フルパス（最後の列）
      
      data.push(row);
    });
    
    if (data.length > 0) {
      sheet.getRange(3, 1, data.length, 36).setValues(data);
      
      // ヘッダーを個数付きで更新
      updateDriveSheetHeadersWithCounts(sheet, structure);
    }
    
  } catch (e) {
    Logger.log('Error writing drive structure to sheet: ' + e.toString());
  }
}

/**
 * トリガー設定用の関数（初回実行時に呼び出し）
 */
function setupDriveTriggers() {
  const ui = SpreadsheetApp.getUi();
  
  try {
    // 既存のトリガーを削除
    const triggers = ScriptApp.getProjectTriggers();
    triggers.forEach(trigger => {
      if (trigger.getHandlerFunction() === 'autoUpdateDriveDashboard') {
        ScriptApp.deleteTrigger(trigger);
      }
    });
    
    // 複数のトリガーを作成
    // 1. 毎日午前9時に実行
    ScriptApp.newTrigger('autoUpdateDriveDashboard')
      .timeBased()
      .everyDays(1)
      .atHour(9)
      .create();
    
    // 2. 毎時実行（軽量チェック）
    ScriptApp.newTrigger('lightDriveCheck')
      .timeBased()
      .everyHours(1)
      .create();
    
    ui.alert('自動更新設定完了', 
      '以下の自動更新が設定されました：\n' +
      '• 毎日午前9時: 完全なダッシュボード更新\n' +
      '• 毎時: 軽量チェック（必要時のみ更新）', 
      ui.ButtonSet.OK);
    
  } catch (e) {
    Logger.log('Error setting up triggers: ' + e.toString());
    ui.alert('エラー', `トリガー設定中にエラーが発生しました: ${e.message}`, ui.ButtonSet.OK);
  }
}

/**
 * 軽量チェック関数（毎時実行）
 */
function lightDriveCheck() {
  try {
    // 最後の更新時刻をチェック
    const lastUpdate = SCRIPT_PROPERTIES.getProperty('DRIVE_LAST_UPDATE');
    const now = new Date();
    
    if (!lastUpdate) {
      // 初回実行時は完全更新
      autoUpdateDriveDashboard();
      return;
    }
    
    const lastUpdateTime = new Date(lastUpdate);
    const hoursSinceUpdate = (now - lastUpdateTime) / (1000 * 60 * 60);
    
    // 6時間以上経過している場合のみ更新
    if (hoursSinceUpdate >= 6) {
      appendLog(`[軽量チェック] 6時間経過のため差分更新を実行します (${hoursSinceUpdate.toFixed(1)}時間前)`);
      updateDriveDashboardIncremental(lastUpdateTime);
    } else {
      Logger.log(`[軽量チェック] 更新不要 (${hoursSinceUpdate.toFixed(1)}時間前)`);
    }
    
  } catch (e) {
    Logger.log('Error in lightDriveCheck: ' + e.toString());
  }
}

/**
 * 差分更新用のダッシュボード更新関数
 * @param {Date} lastUpdateTime - 最後の更新時刻
 */
function updateDriveDashboardIncremental(lastUpdateTime) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  
  try {
    appendLog(`[差分更新] 最終更新時刻以降の変更をチェック中... (${lastUpdateTime.toLocaleString()})`);
    
    // Configシートから設定を取得
    const config = getConfigSettings();
    if (!config || config.length === 0) {
      appendLog(`[差分更新] Configシートに設定がありません`);
      return;
    }
    
    // 変更されたクライアントを特定
    const changedClients = findChangedClients(lastUpdateTime);
    
    if (changedClients.length === 0) {
      appendLog(`[差分更新] 変更されたクライアントはありません`);
      SCRIPT_PROPERTIES.setProperty('DRIVE_LAST_UPDATE', new Date().toISOString());
      return;
    }
    
    appendLog(`[差分更新] 変更されたクライアント: ${changedClients.join(', ')}`);
    
    // 変更されたクライアントのみ処理
    for (const clientName of changedClients) {
      appendLog(`[差分更新] ${clientName} の構造を再取得中...`);
      
      // クライアント情報を取得
      const clients = getDriveClients();
      const client = clients.find(c => c.name === clientName);
      
      if (client) {
        // シート名を生成
        const sheetName = `${clientName}_Drive`;
        let sheet = ss.getSheetByName(sheetName);
        
        if (sheet) {
          sheet.clear();
          setupDriveSheetHeaders(sheet);
          
          // ディレクトリ構造を取得
          const folderId = extractFolderIdFromUrl(client.url);
          if (folderId) {
            const structure = getFolderStructure(folderId, 15);
            writeDriveStructureToSheet(sheet, structure);
            
            // 最終取得日時を記録
            const now = new Date();
            sheet.getRange(1, 1).setValue(`最終取得日時: ${now.getFullYear()}/${('0' + (now.getMonth() + 1)).slice(-2)}/${('0' + now.getDate()).slice(-2)} ${('0' + now.getHours()).slice(-2)}:${('0' + now.getMinutes()).slice(-2)}`);
            
            appendLog(`[差分更新] ${clientName} の更新完了 (${structure.length}件)`);
          }
        }
      }
    }
    
    // ダッシュボードを更新
    config.forEach((rule, index) => {
      appendLog(`[差分更新] ルール ${index + 1}: ${rule.headerName} を処理中...`);
      const fileCounts = aggregateFileCounts(rule);
      const dashboardSheet = ss.getSheetByName(DRIVE_DASHBOARD_SHEET_NAME);
      if (dashboardSheet) {
        writeFileCountsToDashboard(dashboardSheet, fileCounts, rule);
      }
    });
    
    // 更新時刻を記録
    SCRIPT_PROPERTIES.setProperty('DRIVE_LAST_UPDATE', new Date().toISOString());
    appendLog(`[差分更新] 差分更新が完了しました`);
    
  } catch (e) {
    Logger.log('Error in updateDriveDashboardIncremental: ' + e.toString());
    appendLog(`[差分更新] エラーが発生しました: ${e.message}`);
  }
}

/**
 * 変更されたクライアントを特定する
 * @param {Date} lastUpdateTime - 最後の更新時刻
 * @return {Array} 変更されたクライアント名の配列
 */
function findChangedClients(lastUpdateTime) {
  const changedClients = [];
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = ss.getSheets();
  
  sheets.forEach(sheet => {
    if (sheet.getName().endsWith('_Drive')) {
      const clientName = sheet.getName().replace('_Drive', '');
      
      try {
        // シートの最終取得日時をチェック
        const lastUpdateCell = sheet.getRange(1, 1);
        const lastUpdateText = lastUpdateCell.getValue();
        
        if (lastUpdateText && lastUpdateText.includes('最終取得日時:')) {
          const dateMatch = lastUpdateText.match(/(\d{4}\/\d{2}\/\d{2} \d{2}:\d{2})/);
          if (dateMatch) {
            const sheetLastUpdate = new Date(dateMatch[1].replace(/\//g, '-'));
            
            // シートの最終更新が指定時刻より古い場合は変更ありと判定
            if (sheetLastUpdate < lastUpdateTime) {
              changedClients.push(clientName);
            }
          }
        } else {
          // 最終取得日時が記録されていない場合は変更ありと判定
          changedClients.push(clientName);
        }
      } catch (e) {
        Logger.log(`Error checking sheet ${sheet.getName()}: ${e.toString()}`);
        // エラーの場合は安全のため変更ありと判定
        changedClients.push(clientName);
      }
    }
  });
  
  return changedClients;
}

/**
 * より詳細な差分チェック（Drive APIの最終更新日時をチェック）
 * @param {Date} lastUpdateTime - 最後の更新時刻
 * @return {Array} 変更されたクライアント名の配列
 */
function findChangedClientsDetailed(lastUpdateTime) {
  const changedClients = [];
  const clients = getDriveClients();
  
  for (const client of clients) {
    try {
      const folderId = extractFolderIdFromUrl(client.url);
      if (!folderId) continue;
      
      // Drive APIでフォルダの最終更新日時をチェック
      const folder = DriveApp.getFolderById(folderId);
      const folderLastModified = folder.getLastUpdated();
      
      if (folderLastModified > lastUpdateTime) {
        changedClients.push(client.name);
        Logger.log(`Client ${client.name} changed: ${folderLastModified} > ${lastUpdateTime}`);
      }
      
    } catch (e) {
      Logger.log(`Error checking client ${client.name}: ${e.toString()}`);
      // エラーの場合は安全のため変更ありと判定
      changedClients.push(client.name);
    }
  }
  
  return changedClients;
}

/**
 * 手動で差分チェックを実行する関数
 */
function runIncrementalUpdate() {
  const ui = SpreadsheetApp.getUi();
  
  try {
    const lastUpdate = SCRIPT_PROPERTIES.getProperty('DRIVE_LAST_UPDATE');
    const lastUpdateTime = lastUpdate ? new Date(lastUpdate) : new Date(Date.now() - 24 * 60 * 60 * 1000); // 24時間前
    
    appendLog(`[手動差分チェック] 開始 (基準時刻: ${lastUpdateTime.toLocaleString()})`);
    updateDriveDashboardIncremental(lastUpdateTime);
    
    ui.alert('差分チェック完了', '差分チェックが完了しました。ログを確認してください。', ui.ButtonSet.OK);
    
  } catch (e) {
    Logger.log('Error in runIncrementalUpdate: ' + e.toString());
    ui.alert('エラー', `差分チェック中にエラーが発生しました: ${e.message}`, ui.ButtonSet.OK);
  }
}

/**
 * 自動実行用のダッシュボード更新関数
 */
function autoUpdateDriveDashboard() {
  try {
    appendLog(`[自動実行] Drive連携ダッシュボードの更新を開始します (${new Date().toLocaleString()})`);
    updateDriveDashboard();
    
    // 更新時刻を記録
    SCRIPT_PROPERTIES.setProperty('DRIVE_LAST_UPDATE', new Date().toISOString());
    
    appendLog(`[自動実行] Drive連携ダッシュボードの更新が完了しました`);
  } catch (e) {
    Logger.log('Error in autoUpdateDriveDashboard: ' + e.toString());
    appendLog(`[自動実行] エラーが発生しました: ${e.message}`);
  }
}

/**
 * トリガー設定を削除する関数
 */
function removeDriveTriggers() {
  const ui = SpreadsheetApp.getUi();
  
  try {
    const triggers = ScriptApp.getProjectTriggers();
    let removedCount = 0;
    
    triggers.forEach(trigger => {
      if (trigger.getHandlerFunction() === 'autoUpdateDriveDashboard') {
        ScriptApp.deleteTrigger(trigger);
        removedCount++;
      }
    });
    
    ui.alert('自動更新設定削除完了', `${removedCount}個の自動更新トリガーを削除しました。`, ui.ButtonSet.OK);
    
  } catch (e) {
    Logger.log('Error removing triggers: ' + e.toString());
    ui.alert('エラー', `トリガー削除中にエラーが発生しました: ${e.message}`, ui.ButtonSet.OK);
  }
}

/**
 * ファイル数ダッシュボードを更新します。
 */
function updateDriveDashboard() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  
  try {
    // 既存のConfigシートを削除して再作成
    const existingConfigSheet = ss.getSheetByName(CONFIG_SHEET_NAME);
    if (existingConfigSheet) {
      ss.deleteSheet(existingConfigSheet);
    }
    
    // 新しいConfigシートを作成
    const configSheet = ss.insertSheet(CONFIG_SHEET_NAME);
    setupConfigSheet(configSheet);
    
    // Configシートから設定を取得
    const config = getConfigSettings();
    if (!config || config.length === 0) {
      ui.alert('Configシートに設定がありません。先にConfigシートを設定してください。');
      return;
    }
    
    // 古いデータの警告チェック
    const oldDataClients = checkOldData();
    if (oldDataClients.length > 0) {
      const message = `データが古いクライアントが存在します。先にディレクトリ構造を更新してください。\n\n古いクライアント: ${oldDataClients.join(', ')}`;
      const response = ui.alert('警告', message, ui.ButtonSet.YES_NO);
      if (response === ui.Button.NO) {
        return;
      }
    }
    
    // ダッシュボードシートを取得
    const dashboardSheet = ss.getSheetByName(DRIVE_DASHBOARD_SHEET_NAME);
    if (!dashboardSheet) {
      Logger.log(`Dashboard sheet "${DRIVE_DASHBOARD_SHEET_NAME}" not found`);
      ui.alert('Dashboard_driveシートが見つかりません。');
      return;
    }
    
    Logger.log(`Dashboard sheet found: ${dashboardSheet.getName()}, rows: ${dashboardSheet.getLastRow()}, cols: ${dashboardSheet.getLastColumn()}`);
    
    // 各設定ルールについて処理
    config.forEach((rule, index) => {
      Logger.log(`処理中 (${index + 1}/${config.length}): ${rule.headerName}`);
      ss.toast(`処理中 (${index + 1}/${config.length}): ${rule.headerName}`, '進行状況', 3);
      
      // ファイル数を集計
      const fileCounts = aggregateFileCounts(rule);
      Logger.log(`集計結果: ${JSON.stringify(fileCounts)}`);
      
      // ダッシュボードに書き込み
      writeFileCountsToDashboard(dashboardSheet, fileCounts, rule);
      Logger.log(`ダッシュボード書き込み完了: ${rule.headerName}`);
    });
    
    Logger.log('ファイル数ダッシュボードの更新が完了しました');
    ss.toast('ファイル数ダッシュボードの更新が完了しました', '完了', 5);
    
  } catch (e) {
    Logger.log('Error in updateDriveDashboard: ' + e.toString());
    ui.alert(`エラーが発生しました: ${e.message}`);
  }
}

/**
 * Configシートから設定を取得します。
 * @return {Array} 設定ルールの配列
 */
function getConfigSettings() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let configSheet = ss.getSheetByName(CONFIG_SHEET_NAME);
    
    if (!configSheet) {
      // Configシートが存在しない場合は作成
      configSheet = ss.insertSheet(CONFIG_SHEET_NAME);
      setupConfigSheet(configSheet);
      return [];
    }
    
    const data = configSheet.getDataRange().getValues();
    const rules = [];
    
    for (let i = 1; i < data.length; i += 4) {
      if (data[i] && data[i][0] && data[i][1]) {
        rules.push({
          directoryPath: data[i][1],
          headerName: data[i + 1][1],
          dateCriteria: data[i + 2][1]
        });
      }
    }
    
    return rules;
  } catch (e) {
    Logger.log('Error getting config settings: ' + e.toString());
    return [];
  }
}

/**
 * Configシートを初期設定します。
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - Configシート
 */
function setupConfigSheet(sheet) {
  const headers = ['設定項目', '設定値'];
  sheet.getRange(1, 1, 1, 2).setValues([headers]);
  sheet.getRange(1, 1, 1, 2).setFontWeight('bold');
  
  // サンプル設定を追加
  const sampleData = [
    ['集計対象ディレクトリパス', '/03.素材/'],
    ['ダッシュボードのヘッダー名', '素材ファイル数'],
    ['集計基準日', '最終更新日'],
    ['', ''],
    ['集計対象ディレクトリパス', '/04.制作データ/'],
    ['ダッシュボードのヘッダー名', '制作データファイル数'],
    ['集計基準日', '最終更新日']
  ];
  
  sheet.getRange(2, 1, sampleData.length, 2).setValues(sampleData);
  
  // 集計基準日のドロップダウンを設定
  const dateCriteriaRange = sheet.getRange('B4');
  const rule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['作成日', '最終更新日'])
    .build();
  dateCriteriaRange.setDataValidation(rule);
  
  const dateCriteriaRange2 = sheet.getRange('B8');
  dateCriteriaRange2.setDataValidation(rule);
}

/**
 * 古いデータのクライアントをチェックします。
 * @return {Array} 古いデータのクライアント名の配列
 */
function checkOldData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = ss.getSheets();
  const oldClients = [];
  const sevenDaysAgo = new Date();
  sevenDaysAgo.setDate(sevenDaysAgo.getDate() - 7);
  
  sheets.forEach(sheet => {
    if (sheet.getName().endsWith('_Drive')) {
      const lastUpdateCell = sheet.getRange(1, 1);
      const lastUpdateText = lastUpdateCell.getValue();
      
      if (lastUpdateText && lastUpdateText.includes('最終取得日時:')) {
        const dateMatch = lastUpdateText.match(/(\d{4}\/\d{2}\/\d{2})/);
        if (dateMatch) {
          const lastUpdateDate = new Date(dateMatch[1]);
          if (lastUpdateDate < sevenDaysAgo) {
            const clientName = sheet.getName().replace('_Drive', '');
            oldClients.push(clientName);
          }
        }
      }
    }
  });
  
  return oldClients;
}

/**
 * ファイル数を集計します。
 * @param {Object} rule - 集計ルール
 * @return {Object} クライアント別・月別のファイル数
 */
function aggregateFileCounts(rule) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = ss.getSheets();
  const fileCounts = {};
  
  Logger.log(`Total sheets found: ${sheets.length}`);
  sheets.forEach(sheet => {
    Logger.log(`Checking sheet: ${sheet.getName()}`);
    if (sheet.getName().endsWith('_Drive')) {
      const clientName = sheet.getName().replace('_Drive', '');
      Logger.log(`Processing Drive sheet: ${sheet.getName()}, clientName: ${clientName}`);
      fileCounts[clientName] = {};
      
      try {
        const data = sheet.getDataRange().getValues();
        const fullPathIndex = 25; // Z列（26列目、0ベースで25）
        const createdDateIndex = 16; // Q列（17列目、0ベースで16）
        const lastUpdatedIndex = 17; // R列（18列目、0ベースで17）
        
        let processedCount = 0;
        let matchedCount = 0;
        
        for (let i = 2; i < data.length; i++) {
          const row = data[i];
          const fullPath = row[fullPathIndex];
          const createdDate = row[createdDateIndex];
          const lastUpdated = row[lastUpdatedIndex];
          
          processedCount++;
          
          if (fullPath && fullPath.includes(rule.directoryPath)) {
            matchedCount++;
            const targetDate = rule.dateCriteria === '作成日' ? createdDate : lastUpdated;
            
            if (targetDate) {
              const date = new Date(targetDate);
              
              // 2025年1月以降のデータのみ集計
              const cutoffDate = new Date('2025-01-01');
              if (date >= cutoffDate) {
                const yearMonth = `${date.getFullYear()}/${('0' + (date.getMonth() + 1)).slice(-2)}`;
                
                if (!fileCounts[clientName][yearMonth]) {
                  fileCounts[clientName][yearMonth] = 0;
                }
                fileCounts[clientName][yearMonth]++;
                
                Logger.log(`${clientName}: ${fullPath} - ${yearMonth} (${targetDate})`);
              }
            }
          }
        }
        
        Logger.log(`${clientName}: 処理件数 ${processedCount}, マッチ件数 ${matchedCount}`);
      } catch (e) {
        Logger.log(`Error processing sheet ${sheet.getName()}: ${e.toString()}`);
      }
    }
  });
  
  return fileCounts;
}

/**
 * ファイル数をダッシュボードに書き込みます。
 * @param {GoogleAppsScript.Spreadsheet.Sheet} dashboardSheet - ダッシュボードシート
 * @param {Object} fileCounts - ファイル数データ
 * @param {Object} rule - 集計ルール
 */
function writeFileCountsToDashboard(dashboardSheet, fileCounts, rule) {
  try {
    // 全ての月を収集
    const allMonths = new Set();
    Object.values(fileCounts).forEach(clientData => {
      Object.keys(clientData).forEach(month => allMonths.add(month));
    });
    const sortedMonths = Array.from(allMonths).sort();
    
    Logger.log(`All months found: ${JSON.stringify(sortedMonths)}`);
    Logger.log(`File counts data: ${JSON.stringify(fileCounts)}`);
    
    if (sortedMonths.length === 0) {
      Logger.log('No months found, returning early');
      return;
    }
    
    // ヘッダーを作成（完了(YYYY/MM)形式）
    const headers = sortedMonths.map(month => `完了(${month})`);
    
    // G列（7列目）から開始 ※E列（URL）削除により移動
    const startCol = 7;
    
    // ヘッダーを設定
    dashboardSheet.getRange(1, startCol, 1, headers.length).setValues([headers]);
    dashboardSheet.getRange(1, startCol, 1, headers.length).setFontWeight('bold');
    dashboardSheet.getRange(1, startCol, 1, headers.length).setBackground('#e8f0fe');
    
    // クライアントデータを取得
    const clientData = dashboardSheet.getRange(2, 1, dashboardSheet.getLastRow() - 1, 1).getValues();
    Logger.log(`Dashboard client data: ${JSON.stringify(clientData)}`);
    
    // 現在の日時を取得
    const now = new Date();
    const currentDateTime = `${now.getFullYear()}/${('0' + (now.getMonth() + 1)).slice(-2)}/${('0' + now.getDate()).slice(-2)} ${('0' + now.getHours()).slice(-2)}:${('0' + now.getMinutes()).slice(-2)}`;
    
    // G列以降の既存データをクリア
    const lastCol = dashboardSheet.getLastColumn();
    if (lastCol >= startCol) {
      dashboardSheet.getRange(1, startCol, dashboardSheet.getLastRow(), lastCol - startCol + 1).clear();
    }
    
    // 各クライアントのデータを書き込み
    clientData.forEach((clientRow, index) => {
      const clientName = clientRow[0];
      if (clientName && clientName.startsWith('AD_')) {
        // D列（更新日時）を更新
        dashboardSheet.getRange(index + 2, 4).setValue(currentDateTime);
        
        // クライアント名のマッチング（完全一致または部分一致）
        Logger.log(`Looking for client: ${clientName}`);
        Logger.log(`Available keys in fileCounts: ${JSON.stringify(Object.keys(fileCounts))}`);
        
        let matchedClientData = fileCounts[clientName];
        if (!matchedClientData || Object.keys(matchedClientData).length === 0) {
          // 部分一致で検索（より柔軟なマッチング）
          const matchingKey = Object.keys(fileCounts).find(key => {
            // アンダースコアを除去して比較
            const cleanKey = key.replace(/^_+/, '').replace(/_+$/, '');
            const cleanClientName = clientName.replace(/^_+/, '').replace(/_+$/, '');
            return cleanKey === cleanClientName || key.includes(clientName) || clientName.includes(key);
          });
          
          if (matchingKey && Object.keys(fileCounts[matchingKey]).length > 0) {
            matchedClientData = fileCounts[matchingKey];
            Logger.log(`Matched ${clientName} with ${matchingKey}`);
            Logger.log(`Matched data: ${JSON.stringify(matchedClientData)}`);
          } else {
            Logger.log(`No match found for ${clientName}`);
          }
        } else {
          Logger.log(`Direct match found for ${clientName}: ${JSON.stringify(matchedClientData)}`);
        }
        
        // G列以降（ファイル数）を書き込み
        const rowData = sortedMonths.map(month => matchedClientData ? (matchedClientData[month] || 0) : 0);
        
        Logger.log(`Writing to row ${index + 2}, column ${startCol}, data: ${JSON.stringify(rowData)}`);
        dashboardSheet.getRange(index + 2, startCol, 1, rowData.length).setValues([rowData]);
        
        Logger.log(`${clientName}: ${JSON.stringify(rowData)}`);
      }
    });
    
  } catch (e) {
    Logger.log('Error writing file counts to dashboard: ' + e.toString());
  }
}
