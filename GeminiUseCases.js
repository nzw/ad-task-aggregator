/**
 * Gemini API 実用例（ライブラリ版）
 * プロジェクトで使用する具体的なユースケース
 * 
 * 注意: このファイルは外部ライブラリ「GeminiApiLibrary」を使用します
 * ライブラリの追加方法はGEMINI_README.mdを参照してください
 */

/**
 * ファイル名からカテゴリを分類します
 * @param {string} fileName - ファイル名
 * @return {string} カテゴリ名
 */
function classifyFileByName(fileName) {
  try {
    const prompt = `以下のファイル名を分析して、適切なカテゴリに分類してください。
カテゴリは以下から選んでください：
- 画像素材
- 動画素材
- ドキュメント
- デザインファイル
- その他

ファイル名: ${fileName}

回答は「カテゴリ: [カテゴリ名]」の形式で、カテゴリ名のみを含めてください。`;

    const response = GeminiApiLibrary.generateText(prompt, {
      temperature: 0.3,
      maxOutputTokens: 50
    });
    
    // カテゴリを抽出
    const match = response.match(/カテゴリ[:：]\s*(.+)/);
    return match ? match[1].trim() : 'その他';
    
  } catch (e) {
    Logger.log(`Error classifying file ${fileName}: ${e.message}`);
    return 'その他';
  }
}

/**
 * 複数のファイル名を一括で分類します
 * @param {Array<string>} fileNames - ファイル名の配列
 * @return {Array<string>} カテゴリ名の配列
 */
function classifyFilesBatch(fileNames) {
  try {
    const fileList = fileNames.map((name, i) => `${i + 1}. ${name}`).join('\n');
    
    const prompt = `以下のファイル名を分析して、それぞれ適切なカテゴリに分類してください。
カテゴリは以下から選んでください：
- 画像素材
- 動画素材
- ドキュメント
- デザインファイル
- その他

ファイル一覧:
${fileList}

各ファイルについて「番号: カテゴリ名」の形式で回答してください。`;

    const response = GeminiApiLibrary.generateText(prompt, {
      temperature: 0.3,
      maxOutputTokens: 500
    });
    
    // レスポンスからカテゴリを抽出
    const categories = [];
    const lines = response.split('\n');
    
    for (const line of lines) {
      const match = line.match(/^\d+[:：]\s*(.+)$/);
      if (match) {
        categories.push(match[1].trim());
      }
    }
    
    // 結果が足りない場合は「その他」で埋める
    while (categories.length < fileNames.length) {
      categories.push('その他');
    }
    
    return categories.slice(0, fileNames.length);
    
  } catch (e) {
    Logger.log(`Error classifying files batch: ${e.message}`);
    return fileNames.map(() => 'その他');
  }
}

/**
 * チケットの内容からタスクの概要を生成します
 * @param {string} ticketTitle - チケットタイトル
 * @param {string} ticketBody - チケット本文
 * @return {string} タスク概要
 */
function generateTaskSummary(ticketTitle, ticketBody) {
  try {
    const prompt = `以下のBacklogチケットの内容から、タスクの概要を1-2文で簡潔にまとめてください。

タイトル: ${ticketTitle}

本文:
${ticketBody.substring(0, 1000)}${ticketBody.length > 1000 ? '...' : ''}

概要を50文字以内でまとめてください。`;

    const summary = GeminiApiLibrary.generateText(prompt, {
      temperature: 0.5,
      maxOutputTokens: 200
    });
    
    return summary.trim();
    
  } catch (e) {
    Logger.log(`Error generating task summary: ${e.message}`);
    return ticketTitle;
  }
}

/**
 * フォルダ構造を分析してレポートを生成します
 * @param {Array<Array>} folderData - フォルダ構造データ（シートから取得）
 * @return {string} 分析レポート
 */
function analyzeFolderStructure(folderData) {
  try {
    // データをテキスト形式に変換（最大100件）
    const dataText = folderData.slice(0, 100).map(row => {
      const path = row[25] || ''; // フルパス列
      const type = row[15] || ''; // 種別列
      const lastUpdated = row[17] || ''; // 最終更新日列
      return `${type}: ${path} (更新: ${lastUpdated})`;
    }).filter(line => line.includes('/')).join('\n');
    
    const prompt = `以下のGoogle Driveフォルダ構造を分析して、以下の点をレポートしてください：

1. ファイル/フォルダの整理状況
2. 命名規則の一貫性
3. 改善提案（あれば）

データ（最新100件）:
${dataText}

レポートは簡潔に、箇条書きで3-5項目にまとめてください。`;

    const report = GeminiApiLibrary.generateText(prompt, {
      temperature: 0.7,
      maxOutputTokens: 1000
    });
    
    return report;
    
  } catch (e) {
    Logger.log(`Error analyzing folder structure: ${e.message}`);
    return 'フォルダ構造の分析中にエラーが発生しました: ' + e.message;
  }
}

/**
 * 選択中のシートのフォルダ構造を分析します
 */
function analyzeFolderStructureForActiveSheet() {
  const ui = SpreadsheetApp.getUi();
  
  try {
    const sheet = SpreadsheetApp.getActiveSheet();
    
    if (!sheet.getName().endsWith('_Drive')) {
      ui.alert('エラー', 'Driveシート（○○_Drive）を選択してください。', ui.ButtonSet.OK);
      return;
    }
    
    // ライブラリの状態確認
    try {
      const status = GeminiApiLibrary.getStatus();
      if (!status.ready) {
        ui.alert('エラー', 'Gemini APIが利用できません。\n\n管理者に連絡してください。', ui.ButtonSet.OK);
        return;
      }
    } catch (e) {
      ui.alert('エラー', 'Gemini APIライブラリが正しく設定されていません。\n\nGEMINI_README.mdを参照してライブラリを追加してください。', ui.ButtonSet.OK);
      return;
    }
    
    ui.alert('分析開始', 'Gemini APIでフォルダ構造を分析しています...\n少々お待ちください（30秒程度）。', ui.ButtonSet.OK);
    
    const data = sheet.getDataRange().getValues();
    
    // ヘッダーを除外してデータを取得
    const folderData = data.slice(2);
    
    if (folderData.length === 0) {
      ui.alert('エラー', 'フォルダデータが見つかりません。', ui.ButtonSet.OK);
      return;
    }
    
    const report = analyzeFolderStructure(folderData);
    
    // レポートを新しいシートに出力
    const reportSheetName = `${sheet.getName()}_分析`;
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let reportSheet = ss.getSheetByName(reportSheetName);
    
    if (reportSheet) {
      reportSheet.clear();
    } else {
      reportSheet = ss.insertSheet(reportSheetName);
    }
    
    // タイトル行
    const timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy/MM/dd HH:mm');
    reportSheet.getRange(1, 1).setValue(`📊 フォルダ構造分析レポート`);
    reportSheet.getRange(1, 1).setFontWeight('bold').setFontSize(16);
    
    reportSheet.getRange(2, 1).setValue(`対象: ${sheet.getName()}`);
    reportSheet.getRange(3, 1).setValue(`分析日時: ${timestamp}`);
    reportSheet.getRange(4, 1).setValue(`データ件数: ${folderData.length}件`);
    
    // レポート内容
    reportSheet.getRange(6, 1).setValue('【分析結果】');
    reportSheet.getRange(6, 1).setFontWeight('bold').setFontSize(12);
    
    reportSheet.getRange(7, 1).setValue(report);
    reportSheet.getRange(7, 1).setWrap(true);
    
    // 列幅と行高を調整
    reportSheet.setColumnWidth(1, 800);
    reportSheet.setRowHeight(7, 400);
    
    // 罫線とスタイル
    reportSheet.getRange(1, 1, 7, 1).setBorder(true, true, true, true, false, false);
    
    // シートをアクティブにする
    ss.setActiveSheet(reportSheet);
    
    ui.alert(
      '✅ 分析完了',
      `フォルダ構造の分析が完了しました。\n\n「${reportSheetName}」シートに結果を出力しました。`,
      ui.ButtonSet.OK
    );
    
  } catch (e) {
    Logger.log('Error in analyzeFolderStructureForActiveSheet: ' + e.message);
    ui.alert('エラー', `分析中にエラーが発生しました:\n\n${e.message}`, ui.ButtonSet.OK);
  }
}

/**
 * Gemini活用メニューを追加します
 */
function addGeminiUseCasesMenu() {
  const ui = SpreadsheetApp.getUi();
  
  ui.createMenu('🤖 Gemini活用')
    .addItem('📊 選択シートのフォルダ構造分析', 'analyzeFolderStructureForActiveSheet')
    .addToUi();
}
