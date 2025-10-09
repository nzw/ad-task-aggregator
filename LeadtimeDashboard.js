/**
 * @OnlyCurrentDoc
 * このファイルは、リードタイム分析用の新しいDashboard機能を担当します。
 */

const LEADTIME_DASHBOARD_SHEET_NAME = 'LeadtimeDashboard';

/**
 * リードタイム分析用の新しいDashboardシートを作成・更新します。
 */
function createAndUpdateLeadtimeDashboard() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  
  ss.toast('リードタイム分析Dashboardを作成中...', '開始', 5);

  try {
    // 既存のLeadtimeDashboardシートを取得または作成
    let leadtimeSheet = ss.getSheetByName(LEADTIME_DASHBOARD_SHEET_NAME);
    if (!leadtimeSheet) {
      leadtimeSheet = ss.insertSheet(LEADTIME_DASHBOARD_SHEET_NAME);
      ss.toast('新しいリードタイム分析シートを作成しました', '作成完了', 5);
    }

    // ヘッダーを設定
    setupLeadtimeDashboardHeaders(leadtimeSheet);

    // 各クライアントシートからリードタイムデータを集計
    const clientSheets = ss.getSheets().filter(sheet => sheet.getName().startsWith('AD_'));
    if (clientSheets.length === 0) {
      ui.alert('集計対象のクライアントシートが見つかりません。');
      return;
    }

    ss.toast(`集計対象: ${clientSheets.length}シート`, '準備完了', 5);

    const leadtimeData = [];
    
    for (let i = 0; i < clientSheets.length; i++) {
      const sheet = clientSheets[i];
      const clientName = sheet.getName();
      ss.toast(`分析中 (${i + 1}/${clientSheets.length}): ${clientName}`, '処理中', 5);
      
      const clientLeadtimeData = analyzeClientLeadtime(sheet, clientName);
      if (clientLeadtimeData) {
        leadtimeData.push(clientLeadtimeData);
      }
    }

    // Dashboardシートにデータを書き込み
    writeLeadtimeDataToDashboard(leadtimeSheet, leadtimeData);
    
    // 条件付き書式を設定
    setupLeadtimeConditionalFormatting(leadtimeSheet);
    
    ss.toast('リードタイム分析Dashboardが更新されました', '完了', 5);
    
  } catch (e) {
    Logger.log('LeadtimeDashboard Error: ' + e.toString());
    ui.alert(`エラーが発生しました: ${e.message}\n詳細は「実行数」ログを確認してください。`);
  }
}

/**
 * リードタイム分析Dashboardのヘッダーを設定します。
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - 対象シート
 */
function setupLeadtimeDashboardHeaders(sheet) {
  const headers = [
    'クライアント名',
    'PJ-ID', 
    '担当者',
    '更新日時',
    'URL',
    '平均リードタイム(日)',
    '中央値リードタイム(日)',
    '最頻値リードタイム(日)',
    '最短リードタイム(日)',
    '最長リードタイム(日)',
    '標準偏差(日)',
    '完了件数',
    '未完了件数',
    '完了率(%)',
    '1-3日',
    '4-7日', 
    '8-14日',
    '15-30日',
    '31日以上',
    '効率性スコア',
    '安定性スコア'
  ];
  
  // ヘッダー行を設定
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  
  // 列幅を調整
  sheet.setColumnWidth(1, 120); // クライアント名
  sheet.setColumnWidth(2, 80);  // PJ-ID
  sheet.setColumnWidth(3, 100); // 担当者
  sheet.setColumnWidth(4, 120); // 更新日時
  sheet.setColumnWidth(5, 200); // URL
  sheet.setColumnWidth(6, 120); // 平均リードタイム
  sheet.setColumnWidth(7, 120); // 中央値リードタイム
  sheet.setColumnWidth(8, 120); // 最頻値リードタイム
  sheet.setColumnWidth(9, 120); // 最短リードタイム
  sheet.setColumnWidth(10, 120); // 最長リードタイム
  sheet.setColumnWidth(11, 100); // 標準偏差
  sheet.setColumnWidth(12, 80);  // 完了件数
  sheet.setColumnWidth(13, 80); // 未完了件数
  sheet.setColumnWidth(14, 80); // 完了率
  sheet.setColumnWidth(15, 60); // 1-3日
  sheet.setColumnWidth(16, 60); // 4-7日
  sheet.setColumnWidth(17, 60); // 8-14日
  sheet.setColumnWidth(18, 60); // 15-30日
  sheet.setColumnWidth(19, 60); // 31日以上
  sheet.setColumnWidth(20, 100); // 効率性スコア
  sheet.setColumnWidth(21, 100); // 安定性スコア
}

/**
 * 指定されたクライアントシートのリードタイムを分析します。
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - クライアントシート
 * @param {string} clientName - クライアント名
 * @return {object|null} リードタイム分析結果
 */
function analyzeClientLeadtime(sheet, clientName) {
  try {
    const data = sheet.getDataRange().getValues();
    if (data.length < 2) return null;
    
    const headers = data[0];
    const createdDateIndex = headers.indexOf('作成日');
    const updatedDateIndex = headers.indexOf('更新日');
    const dueDateIndex = headers.indexOf('期限日');
    const statusIndex = headers.indexOf('ステータス');
    const assigneeIndex = headers.indexOf('担当者');
    
    if (createdDateIndex === -1 || updatedDateIndex === -1 || statusIndex === -1) {
      Logger.log(`Missing required columns in ${clientName}`);
      return null;
    }

    const leadtimes = [];
    let completedCount = 0;
    let incompleteCount = 0;
    let assignee = '';
    let latestUpdateDate = null;

    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const status = row[statusIndex];
      const createdDate = new Date(row[createdDateIndex]);
      const updatedDate = new Date(row[updatedDateIndex]);
      
      if (!assignee && row[assigneeIndex]) {
        assignee = row[assigneeIndex];
      }
      
      if (updatedDate > latestUpdateDate || !latestUpdateDate) {
        latestUpdateDate = updatedDate;
      }

      if (status === 'Closed' || status === 'Resolved') {
        completedCount++;
        // 更新日を完了日として使用（最も確実で一貫性がある）
        const leadtime = Math.ceil((updatedDate - createdDate) / (1000 * 60 * 60 * 24));
        if (leadtime >= 0) { // 負の値は除外
          leadtimes.push(leadtime);
        }
      } else {
        incompleteCount++;
      }
    }

    if (leadtimes.length === 0) {
      return {
        clientName: clientName,
        projectId: getProjectIdFromDashboard(clientName),
        assignee: assignee,
        latestUpdateDate: latestUpdateDate,
        averageLeadtime: 0,
        medianLeadtime: 0,
        modeLeadtime: 0,
        minLeadtime: 0,
        maxLeadtime: 0,
        standardDeviation: 0,
        completedCount: completedCount,
        incompleteCount: incompleteCount,
        completionRate: 0,
        distribution: { '1-3': 0, '4-7': 0, '8-14': 0, '15-30': 0, '31+': 0 },
        efficiencyScore: 0,
        stabilityScore: 0
      };
    }

    // 統計計算
    const averageLeadtime = Math.round(leadtimes.reduce((a, b) => a + b, 0) / leadtimes.length * 10) / 10;
    const minLeadtime = Math.min(...leadtimes);
    const maxLeadtime = Math.max(...leadtimes);
    
    // 中央値計算
    const sortedLeadtimes = [...leadtimes].sort((a, b) => a - b);
    const medianLeadtime = sortedLeadtimes.length % 2 === 0 
      ? (sortedLeadtimes[sortedLeadtimes.length / 2 - 1] + sortedLeadtimes[sortedLeadtimes.length / 2]) / 2
      : sortedLeadtimes[Math.floor(sortedLeadtimes.length / 2)];
    
    // 最頻値計算
    const frequencyMap = {};
    leadtimes.forEach(lt => {
      frequencyMap[lt] = (frequencyMap[lt] || 0) + 1;
    });
    const modeLeadtime = Object.keys(frequencyMap).reduce((a, b) => 
      frequencyMap[a] > frequencyMap[b] ? a : b
    );
    
    // 標準偏差計算
    const variance = leadtimes.reduce((acc, lt) => acc + Math.pow(lt - averageLeadtime, 2), 0) / leadtimes.length;
    const standardDeviation = Math.round(Math.sqrt(variance) * 10) / 10;
    
    // 完了率計算
    const totalTickets = completedCount + incompleteCount;
    const completionRate = totalTickets > 0 ? Math.round((completedCount / totalTickets) * 100 * 10) / 10 : 0;

    // 分布計算
    const distribution = {
      '1-3': leadtimes.filter(lt => lt >= 1 && lt <= 3).length,
      '4-7': leadtimes.filter(lt => lt >= 4 && lt <= 7).length,
      '8-14': leadtimes.filter(lt => lt >= 8 && lt <= 14).length,
      '15-30': leadtimes.filter(lt => lt >= 15 && lt <= 30).length,
      '31+': leadtimes.filter(lt => lt >= 31).length
    };
    
    // 効率性スコア計算（1-7日の割合が高いほど高スコア）
    const efficientCount = distribution['1-3'] + distribution['4-7'];
    const efficiencyScore = leadtimes.length > 0 ? Math.round((efficientCount / leadtimes.length) * 100) : 0;
    
    // 安定性スコア計算（標準偏差が小さいほど高スコア、最大100点）
    const stabilityScore = standardDeviation === 0 ? 100 : Math.max(0, Math.round(100 - (standardDeviation * 2)));

    return {
      clientName: clientName,
      projectId: getProjectIdFromDashboard(clientName),
      assignee: assignee,
      latestUpdateDate: latestUpdateDate,
      averageLeadtime: averageLeadtime,
      medianLeadtime: Math.round(medianLeadtime * 10) / 10,
      modeLeadtime: parseInt(modeLeadtime),
      minLeadtime: minLeadtime,
      maxLeadtime: maxLeadtime,
      standardDeviation: standardDeviation,
      completedCount: completedCount,
      incompleteCount: incompleteCount,
      completionRate: completionRate,
      distribution: distribution,
      efficiencyScore: efficiencyScore,
      stabilityScore: stabilityScore
    };

  } catch (e) {
    Logger.log(`Error analyzing ${clientName}: ${e.toString()}`);
    return null;
  }
}

/**
 * DashboardシートからクライアントのプロジェクトIDを取得します。
 * @param {string} clientName - クライアント名
 * @return {string} プロジェクトID
 */
function getProjectIdFromDashboard(clientName) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const dashboardSheet = ss.getSheetByName(DASHBOARD_SHEET_NAME);
    if (!dashboardSheet) return '';
    
    const data = dashboardSheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === clientName) {
        return data[i][1] || '';
      }
    }
    return '';
  } catch (e) {
    Logger.log(`Error getting project ID for ${clientName}: ${e.toString()}`);
    return '';
  }
}

/**
 * リードタイムデータをDashboardシートに書き込みます。
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - 対象シート
 * @param {Array} leadtimeData - リードタイム分析結果の配列
 */
function writeLeadtimeDataToDashboard(sheet, leadtimeData) {
  // 既存のデータをクリア（ヘッダー行を除く）
  if (sheet.getLastRow() > 1) {
    sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).clearContent();
  }

  // データを書き込み
  const rows = leadtimeData.map(data => [
    data.clientName,
    data.projectId,
    data.assignee,
    data.latestUpdateDate,
    `https://aainc01.backlog.jp/board/${data.clientName}`,
    data.averageLeadtime,
    data.medianLeadtime,
    data.modeLeadtime,
    data.minLeadtime,
    data.maxLeadtime,
    data.standardDeviation,
    data.completedCount,
    data.incompleteCount,
    data.completionRate,
    data.distribution['1-3'],
    data.distribution['4-7'],
    data.distribution['8-14'],
    data.distribution['15-30'],
    data.distribution['31+'],
    data.efficiencyScore,
    data.stabilityScore
  ]);

  if (rows.length > 0) {
    sheet.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
  }
}

/**
 * リードタイム分析Dashboardに条件付き書式を設定します。
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - 対象シート
 */
function setupLeadtimeConditionalFormatting(sheet) {
  sheet.clearConditionalFormatRules();
  
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  // 平均リードタイム列（F列）の条件付き書式
  const averageLeadtimeRange = `F2:F${lastRow}`;
  const averageRules = [
    // 31日以上: 赤
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberGreaterThanOrEqualTo(31)
      .setBackground('#ffcdd2')
      .setRanges([sheet.getRange(averageLeadtimeRange)])
      .build(),
    // 15-30日: オレンジ
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberBetween(15, 30)
      .setBackground('#ffe0b2')
      .setRanges([sheet.getRange(averageLeadtimeRange)])
      .build(),
    // 8-14日: 黄色
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberBetween(8, 14)
      .setBackground('#fff9c4')
      .setRanges([sheet.getRange(averageLeadtimeRange)])
      .build(),
    // 1-7日: 緑
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberBetween(1, 7)
      .setBackground('#c8e6c9')
      .setRanges([sheet.getRange(averageLeadtimeRange)])
      .build()
  ];

  // 中央値リードタイム列（G列）の条件付き書式
  const medianLeadtimeRange = `G2:G${lastRow}`;
  const medianRules = [
    // 31日以上: 赤
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberGreaterThanOrEqualTo(31)
      .setBackground('#ffcdd2')
      .setRanges([sheet.getRange(medianLeadtimeRange)])
      .build(),
    // 15-30日: オレンジ
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberBetween(15, 30)
      .setBackground('#ffe0b2')
      .setRanges([sheet.getRange(medianLeadtimeRange)])
      .build(),
    // 8-14日: 黄色
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberBetween(8, 14)
      .setBackground('#fff9c4')
      .setRanges([sheet.getRange(medianLeadtimeRange)])
      .build(),
    // 1-7日: 緑
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberBetween(1, 7)
      .setBackground('#c8e6c9')
      .setRanges([sheet.getRange(medianLeadtimeRange)])
      .build()
  ];

  // 完了率列（N列）の条件付き書式
  const completionRateRange = `N2:N${lastRow}`;
  const completionRateRules = [
    // 90%以上: 緑
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberGreaterThanOrEqualTo(90)
      .setBackground('#c8e6c9')
      .setRanges([sheet.getRange(completionRateRange)])
      .build(),
    // 70-89%: 黄色
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberBetween(70, 89)
      .setBackground('#fff9c4')
      .setRanges([sheet.getRange(completionRateRange)])
      .build(),
    // 50-69%: オレンジ
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberBetween(50, 69)
      .setBackground('#ffe0b2')
      .setRanges([sheet.getRange(completionRateRange)])
      .build(),
    // 50%未満: 赤
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberLessThan(50)
      .setBackground('#ffcdd2')
      .setRanges([sheet.getRange(completionRateRange)])
      .build()
  ];

  // 効率性スコア列（T列）の条件付き書式
  const efficiencyScoreRange = `T2:T${lastRow}`;
  const efficiencyRules = [
    // 80点以上: 緑
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberGreaterThanOrEqualTo(80)
      .setBackground('#c8e6c9')
      .setRanges([sheet.getRange(efficiencyScoreRange)])
      .build(),
    // 60-79点: 黄色
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberBetween(60, 79)
      .setBackground('#fff9c4')
      .setRanges([sheet.getRange(efficiencyScoreRange)])
      .build(),
    // 40-59点: オレンジ
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberBetween(40, 59)
      .setBackground('#ffe0b2')
      .setRanges([sheet.getRange(efficiencyScoreRange)])
      .build(),
    // 40点未満: 赤
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberLessThan(40)
      .setBackground('#ffcdd2')
      .setRanges([sheet.getRange(efficiencyScoreRange)])
      .build()
  ];

  // 安定性スコア列（U列）の条件付き書式
  const stabilityScoreRange = `U2:U${lastRow}`;
  const stabilityRules = [
    // 80点以上: 緑
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberGreaterThanOrEqualTo(80)
      .setBackground('#c8e6c9')
      .setRanges([sheet.getRange(stabilityScoreRange)])
      .build(),
    // 60-79点: 黄色
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberBetween(60, 79)
      .setBackground('#fff9c4')
      .setRanges([sheet.getRange(stabilityScoreRange)])
      .build(),
    // 40-59点: オレンジ
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberBetween(40, 59)
      .setBackground('#ffe0b2')
      .setRanges([sheet.getRange(stabilityScoreRange)])
      .build(),
    // 40点未満: 赤
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberLessThan(40)
      .setBackground('#ffcdd2')
      .setRanges([sheet.getRange(stabilityScoreRange)])
      .build()
  ];

  // 全てのルールを適用
  const allRules = [...averageRules, ...medianRules, ...completionRateRules, ...efficiencyRules, ...stabilityRules];
  sheet.setConditionalFormatRules(allRules);
}

/**
 * リードタイム分析の詳細レポートを生成します。
 */
