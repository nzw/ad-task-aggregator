/**
 * @OnlyCurrentDoc
 * このファイルは、クライアントごとの週毎リードタイム分析機能を担当します。
 */

const CLIENT_WEEKLY_SHEET_NAME = 'ClientWeeklyAnalysis';

/**
 * クライアントごとの週毎リードタイム分析を作成・更新します。
 */
function createAndUpdateClientWeeklyAnalysis() {
  // 6ヶ月前の日付を計算
  const sixMonthsAgo = new Date();
  sixMonthsAgo.setMonth(sixMonthsAgo.getMonth() - 6);
  const startDate = sixMonthsAgo.toISOString().split('T')[0];
  
  createAndUpdateClientWeeklyAnalysisWithPeriod(startDate);
}

/**
 * 指定期間でのクライアントごとの週毎リードタイム分析を作成・更新します。
 * @param {string} startDate - 開始日 (YYYY-MM-DD形式)
 */
function createAndUpdateClientWeeklyAnalysisWithPeriod(startDate) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  
  ss.toast('クライアント別週毎分析を作成中...', '開始', 5);

  try {
    // 既存のClientWeeklyAnalysisシートを取得または作成
    let clientWeeklySheet = ss.getSheetByName(CLIENT_WEEKLY_SHEET_NAME);
    if (!clientWeeklySheet) {
      clientWeeklySheet = ss.insertSheet(CLIENT_WEEKLY_SHEET_NAME);
      ss.toast('新しいクライアント別週毎分析シートを作成しました', '作成完了', 5);
    } else {
      // 既存シートの内容をリセット
      clientWeeklySheet.clear();
      ss.toast('既存のクライアント別週毎分析シートをリセットしました', 'リセット完了', 5);
    }

    // 各クライアントシートからデータを収集
    const clientSheets = ss.getSheets().filter(sheet => sheet.getName().startsWith('AD_'));
    if (clientSheets.length === 0) {
      ui.alert('集計対象のクライアントシートが見つかりません。');
      return;
    }

    ss.toast(`分析対象: ${clientSheets.length}シート`, '準備完了', 5);

    // 全クライアントの週毎データを収集
    const allClientWeeklyData = {};
    
    for (let i = 0; i < clientSheets.length; i++) {
      const sheet = clientSheets[i];
      const clientName = sheet.getName();
      ss.toast(`データ収集中 (${i + 1}/${clientSheets.length}): ${clientName}`, '処理中', 5);
      
      const clientData = collectClientWeeklyData(sheet, clientName, startDate);
      if (clientData && Object.keys(clientData).length > 0) {
        allClientWeeklyData[clientName] = clientData;
      }
    }

    if (Object.keys(allClientWeeklyData).length === 0) {
      ui.alert('グラフ作成用のデータが見つかりません。');
      return;
    }

    // 週毎データを統合してシートに書き込み
    writeClientWeeklyDataToSheet(clientWeeklySheet, allClientWeeklyData);

    // クライアント別週毎グラフを作成（統合版）
    createCombinedClientWeeklyChart(clientWeeklySheet, allClientWeeklyData);
    
    // パフォーマンスサマリー分析を作成
    createClientPerformanceSummary(clientWeeklySheet, allClientWeeklyData);
    
    // クライアント名と色の対応表を作成
    createClientColorMapping(clientWeeklySheet, Object.keys(allClientWeeklyData));
    
    // 各エリアごとの期間別表を作成
    createAreaSpecificTables(clientWeeklySheet, allClientWeeklyData);
    
    ss.toast('クライアント別週毎分析が完了しました', '完了', 5);
    
  } catch (e) {
    Logger.log('Client Weekly Analysis Error: ' + e.toString());
    ui.alert(`エラーが発生しました: ${e.message}\n詳細は「実行数」ログを確認してください。`);
  }
}

/**
 * 指定されたクライアントシートから週毎データを収集します。
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - クライアントシート
 * @param {string} clientName - クライアント名
 * @param {string} startDate - 開始日 (YYYY-MM-DD形式)
 * @return {object} 週毎データのオブジェクト
 */
function collectClientWeeklyData(sheet, clientName, startDate = '2024-07-01') {
  try {
    const data = sheet.getDataRange().getValues();
    if (data.length < 2) return {};

    const headers = data[0];
    const createdDateIndex = headers.indexOf('作成日');
    const updatedDateIndex = headers.indexOf('更新日');
    const dueDateIndex = headers.indexOf('期限日');
    const statusIndex = headers.indexOf('ステータス');

    if (createdDateIndex === -1 || updatedDateIndex === -1 || statusIndex === -1) {
      Logger.log(`Missing required columns in ${clientName}`);
      return {};
    }

    const weeklyData = {};

    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const status = row[statusIndex];
      const createdDate = new Date(row[createdDateIndex]);
      const updatedDate = new Date(row[updatedDateIndex]);

      // 指定期間以降の完了済みチケットのみを対象
      if ((status === 'Closed' || status === 'Resolved') && 
          updatedDate >= new Date(startDate + 'T00:00:00Z')) {
        // 更新日を完了日として使用（最も確実で一貫性がある）
        const leadtime = Math.ceil((updatedDate - createdDate) / (1000 * 60 * 60 * 24));
        if (leadtime >= 0) {
          const weekKey = getWeekDisplayString(updatedDate);

          if (!weeklyData[weekKey]) {
            weeklyData[weekKey] = [];
          }
          weeklyData[weekKey].push(leadtime);
        }
      }
    }

    // 週毎統計を計算
    const weeklyStats = {};
    Object.keys(weeklyData).forEach(weekKey => {
      const leadtimes = weeklyData[weekKey];
      const averageLeadtime = Math.round(leadtimes.reduce((a, b) => a + b, 0) / leadtimes.length);
      const medianLeadtime = Math.round(calculateMedian(leadtimes));
      const modeLeadtime = Math.round(calculateMode(leadtimes));
      const minLeadtime = Math.round(Math.min(...leadtimes));
      const count = leadtimes.length;

      weeklyStats[weekKey] = {
        averageLeadtime: averageLeadtime,
        medianLeadtime: medianLeadtime,
        modeLeadtime: modeLeadtime,
        minLeadtime: minLeadtime,
        count: count
      };
    });

    return weeklyStats;

  } catch (e) {
    Logger.log(`Error collecting weekly data for ${clientName}: ${e.toString()}`);
    return {};
  }
}

/**
 * 中央値を計算します。
 * @param {Array} values - 数値の配列
 * @return {number} 中央値
 */
function calculateMedian(values) {
  const sorted = [...values].sort((a, b) => a - b);
  const mid = Math.floor(sorted.length / 2);
  return sorted.length % 2 === 0 
    ? (sorted[mid - 1] + sorted[mid]) / 2 
    : sorted[mid];
}

/**
 * 最頻値を計算します。
 * @param {Array} values - 数値の配列
 * @return {number} 最頻値
 */
function calculateMode(values) {
  if (values.length === 0) return 0;
  
  const frequencyMap = {};
  values.forEach(value => {
    frequencyMap[value] = (frequencyMap[value] || 0) + 1;
  });
  
  let maxFrequency = 0;
  let mode = values[0];
  
  Object.keys(frequencyMap).forEach(value => {
    if (frequencyMap[value] > maxFrequency) {
      maxFrequency = frequencyMap[value];
      mode = parseInt(value);
    }
  });
  
  return mode;
}

/**
 * 週の表示用文字列を取得します。
 * @param {Date} date - 日付
 * @return {string} 週の表示文字列（例：25/09:1W）
 */
function getWeekDisplayString(date) {
  const year = date.getFullYear().toString().slice(-2); // 年の下2桁
  const month = date.getMonth() + 1; // 月（1-12）
  const day = date.getDate(); // 日
  
  // 月の第何週かを計算
  const firstDayOfMonth = new Date(date.getFullYear(), date.getMonth(), 1);
  const weekOfMonth = Math.ceil((day + firstDayOfMonth.getDay()) / 7);
  
  return `${year}/${month.toString().padStart(2, '0')}:${weekOfMonth}W`;
}

/**
 * クライアント別週毎データをシートに書き込みます。
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - 対象シート
 * @param {object} allClientWeeklyData - 全クライアントの週毎データ
 */
function writeClientWeeklyDataToSheet(sheet, allClientWeeklyData) {
  try {
    // 全ての週を収集してソート
    const allWeeks = new Set();
    Object.values(allClientWeeklyData).forEach(clientData => {
      Object.keys(clientData).forEach(week => allWeeks.add(week));
    });
    const sortedWeeks = Array.from(allWeeks).sort();

    // 選択された期間の週のみを対象
    const recentWeeks = sortedWeeks;

    if (recentWeeks.length === 0) {
      Logger.log('No weekly data found');
      return;
    }

    // ヘッダーを作成
    const headers = ['クライアント名', '担当者'];
    recentWeeks.forEach(week => {
      headers.push(`${week}平均`, `${week}中央値`, `${week}件数`);
    });

    // シートをクリア
    sheet.clear();

    // ヘッダー行を設定
    if (headers.length > 0) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    }

    // 列幅を調整
    sheet.setColumnWidth(1, 120); // クライアント名
    sheet.setColumnWidth(2, 100); // 担当者
    for (let i = 3; i <= headers.length; i++) {
      sheet.setColumnWidth(i, 80); // 週毎データ列
    }

    // データ行を作成
    const rows = [];
    Object.keys(allClientWeeklyData).forEach(clientName => {
      const clientData = allClientWeeklyData[clientName];
      const row = [clientName, getAssigneeFromDashboard(clientName)];
      
      recentWeeks.forEach(week => {
        if (clientData[week]) {
          row.push(clientData[week].averageLeadtime);
          row.push(clientData[week].medianLeadtime);
          row.push(clientData[week].count);
        } else {
          row.push(0, 0, 0);
        }
      });
      
      rows.push(row);
    });

    // データを書き込み
    if (rows.length > 0 && rows[0].length > 0) {
      sheet.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
    }

    // 条件付き書式を設定
    setupClientWeeklyConditionalFormatting(sheet, recentWeeks.length);

  } catch (e) {
    Logger.log('Error in writeClientWeeklyDataToSheet: ' + e.toString());
    throw e;
  }
}

/**
 * Dashboardシートからクライアントの担当者を取得します。
 * @param {string} clientName - クライアント名
 * @return {string} 担当者名
 */
function getAssigneeFromDashboard(clientName) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const dashboardSheet = ss.getSheetByName(DASHBOARD_SHEET_NAME);
    if (!dashboardSheet) return '';
    
    const data = dashboardSheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === clientName) {
        return data[i][2] || ''; // 担当者列
      }
    }
    return '';
  } catch (e) {
    Logger.log(`Error getting assignee for ${clientName}: ${e.toString()}`);
    return '';
  }
}

/**
 * クライアント別週毎の条件付き書式を設定します。
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - 対象シート
 * @param {number} weekCount - 週数
 */
function setupClientWeeklyConditionalFormatting(sheet, weekCount) {
  try {
    sheet.clearConditionalFormatRules();
    
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return;

    const allRules = [];

    // 平均リードタイム列の条件付き書式（3列目から3列おき）
    for (let week = 0; week < weekCount; week++) {
      const colIndex = 3 + (week * 3); // 平均列の位置
      const colLetter = String.fromCharCode(64 + colIndex);
      const range = `${colLetter}2:${colLetter}${lastRow}`;
      
      try {
        const cellRange = sheet.getRange(range);
        const rules = [
          // 31日以上: 赤
          SpreadsheetApp.newConditionalFormatRule()
            .whenNumberGreaterThanOrEqualTo(31)
            .setBackground('#ffcdd2')
            .setRanges([cellRange])
            .build(),
          // 15-30日: オレンジ
          SpreadsheetApp.newConditionalFormatRule()
            .whenNumberBetween(15, 30)
            .setBackground('#ffe0b2')
            .setRanges([cellRange])
            .build(),
          // 8-14日: 黄色
          SpreadsheetApp.newConditionalFormatRule()
            .whenNumberBetween(8, 14)
            .setBackground('#fff9c4')
            .setRanges([cellRange])
            .build(),
          // 1-7日: 緑
          SpreadsheetApp.newConditionalFormatRule()
            .whenNumberBetween(1, 7)
            .setBackground('#c8e6c9')
            .setRanges([cellRange])
            .build()
        ];
        
        allRules.push(...rules);
      } catch (e) {
        Logger.log(`Error setting conditional formatting for column ${colIndex}: ${e.toString()}`);
      }
    }

    // 完了件数列の条件付き書式（5列目から3列おき）
    for (let week = 0; week < weekCount; week++) {
      const colIndex = 5 + (week * 3); // 件数列の位置
      const colLetter = String.fromCharCode(64 + colIndex);
      const range = `${colLetter}2:${colLetter}${lastRow}`;
      
      try {
        const cellRange = sheet.getRange(range);
        const rules = [
          // 10件以上: 青
          SpreadsheetApp.newConditionalFormatRule()
            .whenNumberGreaterThanOrEqualTo(10)
            .setBackground('#e3f2fd')
            .setRanges([cellRange])
            .build(),
          // 5-9件: 薄青
          SpreadsheetApp.newConditionalFormatRule()
            .whenNumberBetween(5, 9)
            .setBackground('#f3e5f5')
            .setRanges([cellRange])
            .build()
        ];
        
        allRules.push(...rules);
      } catch (e) {
        Logger.log(`Error setting conditional formatting for column ${colIndex}: ${e.toString()}`);
      }
    }

    // 全てのルールを適用
    if (allRules.length > 0) {
      sheet.setConditionalFormatRules(allRules);
    }

  } catch (e) {
    Logger.log('Error in setupClientWeeklyConditionalFormatting: ' + e.toString());
  }
}

/**
 * 統合されたクライアント別週毎グラフを作成します。
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - 対象シート
 * @param {object} allClientWeeklyData - 全クライアントの週毎データ
 */
function createCombinedClientWeeklyChart(sheet, allClientWeeklyData) {
  try {
    const clientNames = Object.keys(allClientWeeklyData);
    if (clientNames.length === 0) return;

    // 全クライアントの週を統合してソート
    const allWeeks = new Set();
    clientNames.forEach(clientName => {
      Object.keys(allClientWeeklyData[clientName]).forEach(week => allWeeks.add(week));
    });
    const recentWeeks = Array.from(allWeeks).sort().slice(-12); // 直近12週間

    // 3つの別々のグラフを作成
    createMinLeadtimeChart(sheet, allClientWeeklyData, recentWeeks, clientNames);
    createMedianLeadtimeChart(sheet, allClientWeeklyData, recentWeeks, clientNames);
    createModeLeadtimeChart(sheet, allClientWeeklyData, recentWeeks, clientNames);
    
  } catch (e) {
    Logger.log('Error in createCombinedClientWeeklyChart: ' + e.toString());
  }
}

/**
 * 最小値リードタイムのグラフを作成します
 */
function createMinLeadtimeChart(sheet, allClientWeeklyData, recentWeeks, clientNames) {
  const minData = [];
  minData.push(['週', ...clientNames]);
  
  recentWeeks.forEach(week => {
    const row = [week];
    clientNames.forEach(clientName => {
      const weekData = allClientWeeklyData[clientName][week];
      // データを確実に整数化（浮動小数点精度問題を回避）
      const value = weekData ? parseInt(Math.round(weekData.minLeadtime).toString()) : null;
      row.push(value);
    });
    minData.push(row);
  });

  const startCol = sheet.getLastColumn() + 2;
  const dataRange = sheet.getRange(1, startCol, minData.length, minData[0].length);
  dataRange.setValues(minData);

  const chart = sheet.newChart()
    .setChartType(Charts.ChartType.LINE)
    .addRange(dataRange)
    .setPosition(1, 1, 0, 0)
    .setOption('title', 'クライアント別週毎リードタイム推移 (最小値)')
    .setOption('hAxis.title', '週')
    .setOption('vAxis.title', 'リードタイム(日)')
    .setOption('width', 1200)
    .setOption('height', 600)
    .setOption('legend.position', 'right')
    .setOption('interpolateNulls', true)
    .setOption('lineWidth', 4)
    .setOption('pointSize', 8)
    .setOption('pointShape', 'circle')
    .setOption('colors', ['#1f77b4', '#ff7f0e', '#2ca02c', '#d62728', '#9467bd', '#8c564b', '#e377c2', '#7f7f7f', '#bcbd22', '#17becf'])
    .setOption('curveType', 'function')
    .setOption('hAxis.gridlines.count', 12)
    .setOption('vAxis.gridlines.count', 8)
    .setOption('vAxis.minValue', 0)
    .setOption('vAxis.maxValue', 20)
    .setOption('vAxis.format', '#')
    .setOption('vAxis.ticks', [0, 2, 4, 6, 8, 10, 12, 14, 16, 18, 20])
    .setOption('vAxis.textStyle', { fontSize: 12 })
    .setOption('vAxis.logScale', false)
    .setOption('vAxis.scaleType', 'linear')
    .setOption('vAxis.viewWindow', { min: 0, max: 20 })
    .setOption('vAxis.allowContainerBoundaryTextCufoff', false)
    .setOption('vAxis.textPosition', 'out')
    .setOption('vAxis.baseline', 0)
    .setOption('vAxis.baselineColor', '#666')
    .build();

  sheet.insertChart(chart);
}

/**
 * 中央値リードタイムのグラフを作成します
 */
function createMedianLeadtimeChart(sheet, allClientWeeklyData, recentWeeks, clientNames) {
  const medianData = [];
  medianData.push(['週', ...clientNames]);
  
  recentWeeks.forEach(week => {
    const row = [week];
    clientNames.forEach(clientName => {
      const weekData = allClientWeeklyData[clientName][week];
      // データを確実に整数化（浮動小数点精度問題を回避）
      const value = weekData ? parseInt(Math.round(weekData.medianLeadtime).toString()) : null;
      row.push(value);
    });
    medianData.push(row);
  });

  const startCol = sheet.getLastColumn() + 2;
  const dataRange = sheet.getRange(1, startCol, medianData.length, medianData[0].length);
  dataRange.setValues(medianData);

  const chart = sheet.newChart()
    .setChartType(Charts.ChartType.LINE)
    .addRange(dataRange)
    .setPosition(1, 1, 0, 0)
    .setOption('title', 'クライアント別週毎リードタイム推移 (中央値)')
    .setOption('hAxis.title', '週')
    .setOption('vAxis.title', 'リードタイム(日)')
    .setOption('width', 1200)
    .setOption('height', 600)
    .setOption('legend.position', 'right')
    .setOption('interpolateNulls', true)
    .setOption('lineWidth', 4)
    .setOption('pointSize', 8)
    .setOption('pointShape', 'circle')
    .setOption('colors', ['#1f77b4', '#ff7f0e', '#2ca02c', '#d62728', '#9467bd', '#8c564b', '#e377c2', '#7f7f7f', '#bcbd22', '#17becf'])
    .setOption('curveType', 'function')
    .setOption('hAxis.gridlines.count', 12)
    .setOption('vAxis.gridlines.count', 8)
    .setOption('vAxis.minValue', 0)
    .setOption('vAxis.maxValue', 20)
    .setOption('vAxis.format', '#')
    .setOption('vAxis.ticks', [0, 2, 4, 6, 8, 10, 12, 14, 16, 18, 20])
    .setOption('vAxis.textStyle', { fontSize: 12 })
    .setOption('vAxis.logScale', false)
    .setOption('vAxis.scaleType', 'linear')
    .setOption('vAxis.viewWindow', { min: 0, max: 20 })
    .setOption('vAxis.allowContainerBoundaryTextCufoff', false)
    .setOption('vAxis.textPosition', 'out')
    .setOption('vAxis.baseline', 0)
    .setOption('vAxis.baselineColor', '#666')
    .build();

  sheet.insertChart(chart);
}

/**
 * 最頻値リードタイムのグラフを作成します
 */
function createModeLeadtimeChart(sheet, allClientWeeklyData, recentWeeks, clientNames) {
  const modeData = [];
  modeData.push(['週', ...clientNames]);
  
  recentWeeks.forEach(week => {
    const row = [week];
    clientNames.forEach(clientName => {
      const weekData = allClientWeeklyData[clientName][week];
      // データを確実に整数化（浮動小数点精度問題を回避）
      const value = weekData ? parseInt(Math.round(weekData.modeLeadtime).toString()) : null;
      row.push(value);
    });
    modeData.push(row);
  });

  const startCol = sheet.getLastColumn() + 2;
  const dataRange = sheet.getRange(1, startCol, modeData.length, modeData[0].length);
  dataRange.setValues(modeData);

  const chart = sheet.newChart()
    .setChartType(Charts.ChartType.LINE)
    .addRange(dataRange)
    .setPosition(1, 1, 0, 0)
    .setOption('title', 'クライアント別週毎リードタイム推移 (最頻値)')
    .setOption('hAxis.title', '週')
    .setOption('vAxis.title', 'リードタイム(日)')
    .setOption('width', 1200)
    .setOption('height', 600)
    .setOption('legend.position', 'right')
    .setOption('interpolateNulls', true)
    .setOption('lineWidth', 4)
    .setOption('pointSize', 8)
    .setOption('pointShape', 'circle')
    .setOption('colors', ['#1f77b4', '#ff7f0e', '#2ca02c', '#d62728', '#9467bd', '#8c564b', '#e377c2', '#7f7f7f', '#bcbd22', '#17becf'])
    .setOption('curveType', 'function')
    .setOption('hAxis.gridlines.count', 12)
    .setOption('vAxis.gridlines.count', 8)
    .setOption('vAxis.minValue', 0)
    .setOption('vAxis.maxValue', 20)
    .setOption('vAxis.format', '#')
    .setOption('vAxis.ticks', [0, 2, 4, 6, 8, 10, 12, 14, 16, 18, 20])
    .setOption('vAxis.textStyle', { fontSize: 12 })
    .setOption('vAxis.logScale', false)
    .setOption('vAxis.scaleType', 'linear')
    .setOption('vAxis.viewWindow', { min: 0, max: 20 })
    .setOption('vAxis.allowContainerBoundaryTextCufoff', false)
    .setOption('vAxis.textPosition', 'out')
    .setOption('vAxis.baseline', 0)
    .setOption('vAxis.baselineColor', '#666')
    .build();

  sheet.insertChart(chart);
}

/**
 * クライアント別パフォーマンスサマリー分析を作成します
 */
function createClientPerformanceSummary(sheet, allClientWeeklyData) {
  try {
    const clientNames = Object.keys(allClientWeeklyData);
    if (clientNames.length === 0) return;

    // サマリーデータを準備
    const summaryData = [];
    summaryData.push([
      'クライアント名', '担当者', '総件数', '平均リードタイム', '中央値リードタイム', 
      '最頻値リードタイム', '最小リードタイム', '最大リードタイム', '標準偏差', 
      '完了率(%)', '効率性スコア', '安定性スコア', '改善傾向', '課題レベル'
    ]);

    let validClientCount = 0;
    
    clientNames.forEach(clientName => {
      const clientData = allClientWeeklyData[clientName];
      const weeks = Object.keys(clientData);
      
      if (weeks.length === 0) return;

      // 全週のデータを統合
      const allLeadtimes = [];
      let totalTasks = 0;
      let completedTasks = 0;
      
      weeks.forEach(week => {
        const weekData = clientData[week];
        if (weekData && weekData.leadtimes && weekData.leadtimes.length > 0) {
          allLeadtimes.push(...weekData.leadtimes);
          totalTasks += weekData.totalTasks || 0;
          completedTasks += weekData.completedTasks || 0;
        }
      });

      if (allLeadtimes.length === 0) return;
      
      validClientCount++;

      // 統計計算
      const avgLeadtime = Math.round(allLeadtimes.reduce((a, b) => a + b, 0) / allLeadtimes.length);
      const medianLeadtime = Math.round(calculateMedian(allLeadtimes));
      const modeLeadtime = Math.round(calculateMode(allLeadtimes));
      const minLeadtime = Math.round(Math.min(...allLeadtimes));
      const maxLeadtime = Math.round(Math.max(...allLeadtimes));
      const stdDev = Math.round(calculateStandardDeviation(allLeadtimes));
      const completionRate = totalTasks > 0 ? Math.round((completedTasks / totalTasks) * 100) : 0;
      
      // 効率性スコア（平均リードタイムが短いほど高い）
      const efficiencyScore = Math.round(Math.max(0, 100 - (avgLeadtime * 5)));
      
      // 安定性スコア（標準偏差が小さいほど高い）
      const stabilityScore = Math.round(Math.max(0, 100 - (stdDev * 10)));
      
      // 改善傾向分析（最新3週と最初3週の比較）
      const recentWeeks = weeks.slice(-3);
      const earlyWeeks = weeks.slice(0, 3);
      
      let trend = '安定';
      if (recentWeeks.length >= 2 && earlyWeeks.length >= 2) {
        const recentAvg = recentWeeks.reduce((sum, week) => {
          const weekData = clientData[week];
          return sum + (weekData ? weekData.averageLeadtime : 0);
        }, 0) / recentWeeks.length;
        
        const earlyAvg = earlyWeeks.reduce((sum, week) => {
          const weekData = clientData[week];
          return sum + (weekData ? weekData.averageLeadtime : 0);
        }, 0) / earlyWeeks.length;
        
        if (recentAvg < earlyAvg * 0.9) trend = '改善';
        else if (recentAvg > earlyAvg * 1.1) trend = '悪化';
      }
      
      // 課題レベル判定
      let issueLevel = '良好';
      if (avgLeadtime > 20 || completionRate < 80) issueLevel = '要改善';
      else if (avgLeadtime > 15 || completionRate < 90) issueLevel = '注意';
      
      // 担当者情報を取得（最初の週のデータから）
      const firstWeekData = clientData[weeks[0]];
      const assignee = firstWeekData ? firstWeekData.assignee : '不明';

      summaryData.push([
        clientName,
        assignee,
        totalTasks,
        avgLeadtime,
        medianLeadtime,
        modeLeadtime,
        minLeadtime,
        maxLeadtime,
        stdDev,
        completionRate,
        efficiencyScore,
        stabilityScore,
        trend,
        issueLevel
      ]);
    });

    // 有効なクライアントデータがない場合は処理を終了
    if (validClientCount === 0) {
      Logger.log('No valid client data found for summary analysis');
      return;
    }

    // サマリーデータをシートに書き込み
    const summarySheet = sheet.getParent().getSheetByName('ClientPerformanceSummary') || 
                        sheet.getParent().insertSheet('ClientPerformanceSummary');
    
    summarySheet.clear();
    const summaryRange = summarySheet.getRange(1, 1, summaryData.length, summaryData[0].length);
    summaryRange.setValues(summaryData);
    
    // ヘッダーの書式設定
    const headerRange = summarySheet.getRange(1, 1, 1, summaryData[0].length);
    headerRange.setBackground('#4285f4');
    headerRange.setFontColor('white');
    headerRange.setFontWeight('bold');
    
    // 条件付き書式設定（データが存在する場合のみ）
    if (summaryData.length > 1) {
      setupSummaryConditionalFormatting(summarySheet, summaryData.length);
    }
    
    // サマリーグラフを作成（データが存在する場合のみ）
    if (summaryData.length > 1) {
      createSummaryCharts(summarySheet, summaryData);
    }
    
  } catch (e) {
    Logger.log('Error in createClientPerformanceSummary: ' + e.toString());
  }
}

/**
 * サマリーの条件付き書式設定
 */
function setupSummaryConditionalFormatting(sheet, dataRows) {
  try {
    // データ行数が1以下の場合は条件付き書式を設定しない
    if (dataRows <= 1) {
      Logger.log('No data rows for conditional formatting, skipping...');
      return;
    }
    
    const actualDataRows = dataRows - 1; // ヘッダー行を除く
    
    // 効率性スコアの条件付き書式
    const efficiencyRange = sheet.getRange(2, 11, actualDataRows, 1);
    const efficiencyRule = SpreadsheetApp.newConditionalFormatRule()
      .setRanges([efficiencyRange])
      .whenNumberGreaterThan(80)
      .setBackground('#d9ead3')
      .whenNumberBetween(60, 80)
      .setBackground('#fff2cc')
      .whenNumberLessThan(60)
      .setBackground('#f4cccc')
      .build();
    
    // 安定性スコアの条件付き書式
    const stabilityRange = sheet.getRange(2, 12, actualDataRows, 1);
    const stabilityRule = SpreadsheetApp.newConditionalFormatRule()
      .setRanges([stabilityRange])
      .whenNumberGreaterThan(80)
      .setBackground('#d9ead3')
      .whenNumberBetween(60, 80)
      .setBackground('#fff2cc')
      .whenNumberLessThan(60)
      .setBackground('#f4cccc')
      .build();
    
    // 改善傾向の条件付き書式
    const trendRange = sheet.getRange(2, 13, actualDataRows, 1);
    const trendRule = SpreadsheetApp.newConditionalFormatRule()
      .setRanges([trendRange])
      .whenTextEqualTo('改善')
      .setBackground('#d9ead3')
      .whenTextEqualTo('悪化')
      .setBackground('#f4cccc')
      .whenTextEqualTo('安定')
      .setBackground('#fff2cc')
      .build();
    
    // 課題レベルの条件付き書式
    const issueRange = sheet.getRange(2, 14, actualDataRows, 1);
    const issueRule = SpreadsheetApp.newConditionalFormatRule()
      .setRanges([issueRange])
      .whenTextEqualTo('良好')
      .setBackground('#d9ead3')
      .whenTextEqualTo('注意')
      .setBackground('#fff2cc')
      .whenTextEqualTo('要改善')
      .setBackground('#f4cccc')
      .build();
    
    const rules = [efficiencyRule, stabilityRule, trendRule, issueRule];
    sheet.setConditionalFormatRules(rules);
    
  } catch (e) {
    Logger.log('Error in setupSummaryConditionalFormatting: ' + e.toString());
  }
}

/**
 * サマリーグラフを作成
 */
function createSummaryCharts(sheet, summaryData) {
  try {
    // データがヘッダーのみの場合はグラフを作成しない
    if (summaryData.length <= 1) {
      Logger.log('No data for summary charts, skipping...');
      return;
    }
    
    // 効率性スコアの棒グラフ
    const efficiencyData = [['クライアント名', '効率性スコア']];
    for (let i = 1; i < summaryData.length; i++) {
      efficiencyData.push([summaryData[i][0], summaryData[i][10]]);
    }
    
    const efficiencyRange = sheet.getRange(1, 16, efficiencyData.length, 2);
    efficiencyRange.setValues(efficiencyData);
    
    const efficiencyChart = sheet.newChart()
      .setChartType(Charts.ChartType.COLUMN)
      .addRange(efficiencyRange)
      .setPosition(1, 1, 0, 0)
      .setOption('title', 'クライアント別効率性スコア')
      .setOption('hAxis.title', 'クライアント')
      .setOption('vAxis.title', 'スコア')
      .setOption('width', 800)
      .setOption('height', 400)
      .setOption('vAxis.minValue', 0)
      .setOption('vAxis.maxValue', 100)
      .setOption('vAxis.format', '0')
      .setOption('vAxis.ticks', [0, 20, 40, 60, 80, 100])
      .setOption('vAxis.textStyle', { fontSize: 12 })
      .setOption('vAxis.logScale', false)
      .setOption('vAxis.scaleType', 'linear')
      .build();
    
    sheet.insertChart(efficiencyChart);
    
  } catch (e) {
    Logger.log('Error in createSummaryCharts: ' + e.toString());
  }
}

/**
 * シリーズオプションを作成します（線のスタイルを分けるため）
 * @param {Array} clientNames - クライアント名の配列
 * @return {Array} シリーズオプションの配列
 */
function createSeriesOptions(clientNames) {
  const seriesOptions = [];
  let seriesIndex = 0;
  
  clientNames.forEach((clientName, clientIndex) => {
    // 最小値（実線）
    seriesOptions.push({
      lineWidth: 3,
      pointSize: 6,
      color: getClientColor(clientIndex)
    });
    
    // 中央値（破線）
    seriesOptions.push({
      lineWidth: 3,
      pointSize: 6,
      color: getClientColor(clientIndex),
      lineDashStyle: [5, 5]
    });
    
    // 最頻値（点線）
    seriesOptions.push({
      lineWidth: 3,
      pointSize: 6,
      color: getClientColor(clientIndex),
      lineDashStyle: [2, 3]
    });
  });
  
  return seriesOptions;
}

/**
 * クライアントの色を取得します。
 * @param {number} clientIndex - クライアントのインデックス
 * @return {string} 色のHEXコード
 */
function getClientColor(clientIndex) {
  const colors = ['#1f77b4', '#ff7f0e', '#2ca02c', '#d62728', '#9467bd', '#8c564b', '#e377c2', '#7f7f7f', '#bcbd22', '#17becf'];
  return colors[clientIndex % colors.length];
}

/**
 * クライアント別週毎グラフを作成します（旧版 - 互換性のため残す）。
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - 対象シート
 * @param {object} allClientWeeklyData - 全クライアントの週毎データ
 */
function createClientWeeklyCharts(sheet, allClientWeeklyData) {
  try {
    // 全ての週を収集してソート
    const allWeeks = new Set();
    Object.values(allClientWeeklyData).forEach(clientData => {
      Object.keys(clientData).forEach(week => allWeeks.add(week));
    });
    const sortedWeeks = Array.from(allWeeks).sort();
    const recentWeeks = sortedWeeks.slice(-12);

    const clientNames = Object.keys(allClientWeeklyData);
    if (clientNames.length === 0 || recentWeeks.length === 0) {
      Logger.log('No data available for chart creation');
      return;
    }

    // クライアント別最小値リードタイムの折れ線グラフ
    try {
      // データ範囲を準備
      const minChartData = [];
      minChartData.push(['週', ...clientNames]);
      
      recentWeeks.forEach(week => {
        const row = [week];
        clientNames.forEach(clientName => {
          const weekData = allClientWeeklyData[clientName][week];
          // データがない場合は0を表示（グラフで補間される）
          row.push(weekData ? parseInt(Math.round(weekData.minLeadtime).toString()) : 0);
        });
        minChartData.push(row);
      });

      // データをシートに書き込み（グラフ用）
      const startCol = sheet.getLastColumn() + 2;
      const minChartDataRange = sheet.getRange(1, startCol, minChartData.length, minChartData[0].length);
      minChartDataRange.setValues(minChartData);

      // 折れ線グラフを作成
      const minChart = sheet.newChart()
        .setChartType(Charts.ChartType.LINE)
        .addRange(minChartDataRange)
        .setPosition(1, 1, 0, 0)
        .setOption('title', 'クライアント別週毎最小値リードタイム推移 (直近12週間)')
        .setOption('hAxis.title', '週')
        .setOption('vAxis.title', '最小値リードタイム(日)')
        .setOption('width', 1200)
        .setOption('height', 700)
        .setOption('legend.position', 'right')
        .setOption('legend.maxLines', 10)
        .setOption('interpolateNulls', true)
        .setOption('lineWidth', 4)
        .setOption('pointSize', 8)
        .setOption('pointShape', 'circle')
        .setOption('colors', ['#1f77b4', '#ff7f0e', '#2ca02c', '#d62728', '#9467bd', '#8c564b', '#e377c2', '#7f7f7f', '#bcbd22', '#17becf'])
        .setOption('curveType', 'function')
        .setOption('hAxis.gridlines.count', 12)
        .setOption('vAxis.gridlines.count', 8)
        .setOption('vAxis.minValue', 0)
        .setOption('vAxis.maxValue', 20)
        .setOption('vAxis.format', '0')
        .setOption('vAxis.ticks', [0, 2, 4, 6, 8, 10, 12, 14, 16, 18, 20])
        .setOption('vAxis.textStyle', { fontSize: 12 })
        .build();

      sheet.insertChart(minChart);
    } catch (e) {
      Logger.log('Error creating minimum leadtime chart: ' + e.toString());
    }

    // クライアント別最頻値リードタイムの折れ線グラフ
    try {
      // データ範囲を準備
      const modeChartData = [];
      modeChartData.push(['週', ...clientNames]);
      
      recentWeeks.forEach(week => {
        const row = [week];
        clientNames.forEach(clientName => {
          const weekData = allClientWeeklyData[clientName][week];
          // データがない場合は0を表示（グラフで補間される）
          row.push(weekData ? parseInt(Math.round(weekData.modeLeadtime).toString()) : 0);
        });
        modeChartData.push(row);
      });

      // データをシートに書き込み（グラフ用）
      const startCol = sheet.getLastColumn() + 2;
      const modeChartDataRange = sheet.getRange(1, startCol, modeChartData.length, modeChartData[0].length);
      modeChartDataRange.setValues(modeChartData);

      // 折れ線グラフを作成
      const modeChart = sheet.newChart()
        .setChartType(Charts.ChartType.LINE)
        .addRange(modeChartDataRange)
        .setPosition(1, 1, 0, 0)
        .setOption('title', 'クライアント別週毎最頻値リードタイム推移 (直近12週間)')
        .setOption('hAxis.title', '週')
        .setOption('vAxis.title', '最頻値リードタイム(日)')
        .setOption('width', 1200)
        .setOption('height', 700)
        .setOption('legend.position', 'right')
        .setOption('legend.maxLines', 10)
        .setOption('interpolateNulls', true)
        .setOption('lineWidth', 4)
        .setOption('pointSize', 8)
        .setOption('pointShape', 'circle')
        .setOption('colors', ['#1f77b4', '#ff7f0e', '#2ca02c', '#d62728', '#9467bd', '#8c564b', '#e377c2', '#7f7f7f', '#bcbd22', '#17becf'])
        .setOption('curveType', 'function')
        .setOption('hAxis.gridlines.count', 12)
        .setOption('vAxis.gridlines.count', 8)
        .setOption('vAxis.minValue', 0)
        .setOption('vAxis.maxValue', 20)
        .setOption('vAxis.format', '0')
        .setOption('vAxis.ticks', [0, 2, 4, 6, 8, 10, 12, 14, 16, 18, 20])
        .setOption('vAxis.textStyle', { fontSize: 12 })
        .build();

      sheet.insertChart(modeChart);
    } catch (e) {
      Logger.log('Error creating mode leadtime chart: ' + e.toString());
    }

  } catch (e) {
    Logger.log('Error in createClientWeeklyCharts: ' + e.toString());
  }
}

/**
 * クライアント名と色の対応表を作成します。
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - 対象シート
 * @param {Array} clientNames - クライアント名の配列
 */
function createClientColorMapping(sheet, clientNames) {
  try {
    // 色の定義（グラフと同じ順序）
    const colors = [
      { name: '青', hex: '#1f77b4', rgb: 'rgb(31, 119, 180)' },
      { name: 'オレンジ', hex: '#ff7f0e', rgb: 'rgb(255, 127, 14)' },
      { name: '緑', hex: '#2ca02c', rgb: 'rgb(44, 160, 44)' },
      { name: '赤', hex: '#d62728', rgb: 'rgb(214, 39, 40)' },
      { name: '紫', hex: '#9467bd', rgb: 'rgb(148, 103, 189)' },
      { name: '茶', hex: '#8c564b', rgb: 'rgb(140, 86, 75)' },
      { name: 'ピンク', hex: '#e377c2', rgb: 'rgb(227, 119, 194)' },
      { name: 'グレー', hex: '#7f7f7f', rgb: 'rgb(127, 127, 127)' },
      { name: 'オリーブ', hex: '#bcbd22', rgb: 'rgb(188, 189, 34)' },
      { name: 'シアン', hex: '#17becf', rgb: 'rgb(23, 190, 207)' }
    ];

    // 対応表のデータを作成
    const mappingData = [
      ['クライアント名', 'グラフ色', '色名', 'HEXコード', 'RGBコード']
    ];

    clientNames.forEach((clientName, index) => {
      const color = colors[index % colors.length];
      mappingData.push([
        clientName,
        color.hex,
        color.name,
        color.hex,
        color.rgb
      ]);
    });

    // 対応表をシートの右側に配置
    const startRow = 1;
    const startCol = sheet.getLastColumn() + 3;
    const mappingRange = sheet.getRange(startRow, startCol, mappingData.length, mappingData[0].length);
    mappingRange.setValues(mappingData);

    // ヘッダーの書式設定
    const headerRange = sheet.getRange(startRow, startCol, 1, mappingData[0].length);
    headerRange.setFontWeight('bold');
    headerRange.setBackground('#f0f0f0');

    // 色の列に背景色を設定
    for (let i = 1; i < mappingData.length; i++) {
      const colorCell = sheet.getRange(startRow + i, startCol + 1);
      colorCell.setBackground(mappingData[i][1]); // HEXコードを背景色に設定
    }

    // 列幅を調整
    sheet.setColumnWidth(startCol, 120);     // クライアント名
    sheet.setColumnWidth(startCol + 1, 80);  // グラフ色
    sheet.setColumnWidth(startCol + 2, 80);  // 色名
    sheet.setColumnWidth(startCol + 3, 100); // HEXコード
    sheet.setColumnWidth(startCol + 4, 120); // RGBコード

    // タイトルを追加
    const titleRange = sheet.getRange(startRow, startCol, 1, 1);
    titleRange.setValue('📊 グラフ色対応表');
    titleRange.setFontWeight('bold');
    titleRange.setFontSize(12);

  } catch (e) {
    Logger.log('Error in createClientColorMapping: ' + e.toString());
  }
}

/**
 * 期間選択ダイアログを表示してクライアント別週毎分析を実行します。
 */
function createAndUpdateClientWeeklyAnalysisWithDialog() {
  const ui = SpreadsheetApp.getUi();
  
  // 現在の週を取得
  const now = new Date();
  const currentWeek = getWeekDisplayString(now);
  
  // 6ヶ月前の週を取得
  const sixMonthsAgo = new Date();
  sixMonthsAgo.setMonth(sixMonthsAgo.getMonth() - 6);
  const firstWeek = getWeekDisplayString(sixMonthsAgo);
  
  // 利用可能な週のリストを生成
  const availableWeeks = generateWeekList(firstWeek, currentWeek);
  
  // 開始週と終了週を選択（HTMLダイアログ）
  showHtmlWeekSelectionDialog(availableWeeks, firstWeek, currentWeek);
}

/**
 * HTMLダイアログで週選択を表示します。
 * @param {Array} availableWeeks - 利用可能な週のリスト
 * @param {string} defaultStartWeek - デフォルト開始週
 * @param {string} defaultEndWeek - デフォルト終了週
 */
function showHtmlWeekSelectionDialog(availableWeeks, defaultStartWeek, defaultEndWeek) {
  const ui = SpreadsheetApp.getUi();
  
  try {
    // HTMLダイアログを表示
    const htmlOutput = HtmlService.createHtmlOutputFromFile('WeekSelectionDialog')
      .setWidth(700)
      .setHeight(500);
    
    ui.showModalDialog(htmlOutput, '集計期間選択');
    
  } catch (e) {
    Logger.log('Error showing HTML dialog: ' + e.toString());
    // フォールバック: 従来のダイアログを使用
    showSelectBoxStyleDialog(availableWeeks, defaultStartWeek, defaultEndWeek);
  }
}

/**
 * 週選択データを取得します（HTMLダイアログ用）。
 * @return {object} 週選択データ
 */
function getWeekSelectionData() {
  const now = new Date();
  const currentWeek = getWeekDisplayString(now);
  const endWeek = getCurrentWeekMinusOne(); // 現在週の1週前
  
  const sixMonthsAgo = new Date();
  sixMonthsAgo.setMonth(sixMonthsAgo.getMonth() - 6);
  const firstWeek = getWeekDisplayString(sixMonthsAgo);
  
  const availableWeeks = generateWeekList(firstWeek, endWeek);
  
  return {
    weeks: availableWeeks,
    defaultStart: firstWeek,
    defaultEnd: endWeek
  };
}

/**
 * 週選択結果を処理します（HTMLダイアログ用）。
 * @param {string} startWeek - 開始週
 * @param {string} endWeek - 終了週
 */
function processWeekSelection(startWeek, endWeek) {
  Logger.log(`processWeekSelection called with: startWeek=${startWeek}, endWeek=${endWeek}`);
  
  try {
    createAndUpdateClientWeeklyAnalysisWithWeekRange(startWeek, endWeek);
    Logger.log('processWeekSelection completed successfully');
  } catch (error) {
    Logger.log('Error in processWeekSelection: ' + error.toString());
    throw error;
  }
}

/**
 * セレクトボックス風の開始・終了週選択ダイアログを表示します（旧版 - 互換性のため残す）。
 * @param {Array} availableWeeks - 利用可能な週のリスト
 * @param {string} defaultStartWeek - デフォルト開始週
 * @param {string} defaultEndWeek - デフォルト終了週
 */
function showSelectBoxStyleDialog(availableWeeks, defaultStartWeek, defaultEndWeek) {
  const ui = SpreadsheetApp.getUi();
  
  // デフォルト値のインデックスを取得
  const defaultStartIndex = availableWeeks.indexOf(defaultStartWeek) + 1;
  const defaultEndIndex = availableWeeks.indexOf(defaultEndWeek) + 1;
  
  // 週のリストを表示用にフォーマット
  let weekListText = '';
  availableWeeks.forEach((week, index) => {
    const isDefaultStart = week === defaultStartWeek;
    const isDefaultEnd = week === defaultEndWeek;
    const marker = isDefaultStart ? ' ← 開始週デフォルト' : (isDefaultEnd ? ' ← 終了週デフォルト' : '');
    weekListText += `${index + 1}. ${week}${marker}\n`;
  });
  
  const response = ui.prompt(
    '集計期間選択',
    `集計期間を選択してください:\n\n` +
    `集計期間：[ ${defaultStartWeek} ] 〜 [ ${defaultEndWeek} ]\n\n` +
    `利用可能な週:\n${weekListText}\n` +
    `開始週の番号を入力してください (デフォルト: ${defaultStartIndex}):`,
    ui.ButtonSet.OK_CANCEL
  );
  
  if (response.getSelectedButton() !== ui.Button.OK) {
    return;
  }
  
  const startInput = response.getResponseText().trim();
  const startWeekIndex = startInput === '' ? defaultStartIndex - 1 : parseInt(startInput) - 1;
  
  if (startWeekIndex < 0 || startWeekIndex >= availableWeeks.length) {
    ui.alert('エラー', `1-${availableWeeks.length}の番号を入力してください。`, ui.ButtonSet.OK);
    return;
  }
  
  const selectedStartWeek = availableWeeks[startWeekIndex];
  
  // 終了週の選択（開始週以降の週のみ）
  const endWeeks = availableWeeks.slice(startWeekIndex);
  const defaultEndIndexInSlice = endWeeks.indexOf(defaultEndWeek) + 1;
  
  let endWeekListText = '';
  endWeeks.forEach((week, index) => {
    const isDefaultEnd = week === defaultEndWeek;
    const marker = isDefaultEnd ? ' ← デフォルト' : '';
    endWeekListText += `${index + 1}. ${week}${marker}\n`;
  });
  
  const endResponse = ui.prompt(
    '終了週選択',
    `終了週を選択してください:\n\n` +
    `集計期間：[ ${selectedStartWeek} ] 〜 [ ${defaultEndWeek} ]\n\n` +
    `利用可能な週:\n${endWeekListText}\n` +
    `終了週の番号を入力してください (デフォルト: ${defaultEndIndexInSlice}):`,
    ui.ButtonSet.OK_CANCEL
  );
  
  if (endResponse.getSelectedButton() !== ui.Button.OK) {
    return;
  }
  
  const endInput = endResponse.getResponseText().trim();
  const endWeekIndex = endInput === '' ? defaultEndIndexInSlice - 1 : parseInt(endInput) - 1;
  
  if (endWeekIndex < 0 || endWeekIndex >= endWeeks.length) {
    ui.alert('エラー', `1-${endWeeks.length}の番号を入力してください。`, ui.ButtonSet.OK);
    return;
  }
  
  const selectedEndWeek = endWeeks[endWeekIndex];
  
  // 最終確認
  const confirmResponse = ui.alert(
    '期間確認',
    `選択された期間で分析を実行しますか？\n\n` +
    `集計期間：[ ${selectedStartWeek} ] 〜 [ ${selectedEndWeek} ]`,
    ui.ButtonSet.YES_NO
  );
  
  if (confirmResponse === ui.Button.YES) {
    createAndUpdateClientWeeklyAnalysisWithWeekRange(selectedStartWeek, selectedEndWeek);
  }
}

/**
 * 開始週と終了週の選択ダイアログを表示します（旧版 - 互換性のため残す）。
 * @param {Array} availableWeeks - 利用可能な週のリスト
 * @param {string} defaultStartWeek - デフォルト開始週
 * @param {string} defaultEndWeek - デフォルト終了週
 */
function showStartEndWeekSelectionDialog(availableWeeks, defaultStartWeek, defaultEndWeek) {
  const ui = SpreadsheetApp.getUi();
  
  // 週のリストを表示用にフォーマット
  let weekListText = '';
  availableWeeks.forEach((week, index) => {
    weekListText += `${index + 1}. ${week}\n`;
  });
  
  // 開始週の選択
  const startWeekResponse = ui.prompt(
    '開始週選択',
    `開始週を選択してください:\n\n` +
    `デフォルト: ${defaultStartWeek} (6ヶ月前)\n\n` +
    `${weekListText}\n` +
    `番号を入力してください (1-${availableWeeks.length}):`,
    ui.ButtonSet.OK_CANCEL
  );
  
  if (startWeekResponse.getSelectedButton() !== ui.Button.OK) {
    return;
  }
  
  const startInput = startWeekResponse.getResponseText().trim();
  const startWeekIndex = parseInt(startInput) - 1;
  
  if (startWeekIndex < 0 || startWeekIndex >= availableWeeks.length) {
    ui.alert('エラー', `1-${availableWeeks.length}の番号を入力してください。`, ui.ButtonSet.OK);
    return;
  }
  
  const selectedStartWeek = availableWeeks[startWeekIndex];
  
  // 終了週の選択（開始週以降の週のみ）
  const endWeeks = availableWeeks.slice(startWeekIndex);
  let endWeekListText = '';
  endWeeks.forEach((week, index) => {
    endWeekListText += `${index + 1}. ${week}\n`;
  });
  
  const endWeekResponse = ui.prompt(
    '終了週選択',
    `終了週を選択してください:\n\n` +
    `開始週: ${selectedStartWeek}\n` +
    `デフォルト: ${defaultEndWeek} (現在週)\n\n` +
    `${endWeekListText}\n` +
    `番号を入力してください (1-${endWeeks.length}):`,
    ui.ButtonSet.OK_CANCEL
  );
  
  if (endWeekResponse.getSelectedButton() !== ui.Button.OK) {
    return;
  }
  
  const endInput = endWeekResponse.getResponseText().trim();
  const endWeekIndex = parseInt(endInput) - 1;
  
  if (endWeekIndex < 0 || endWeekIndex >= endWeeks.length) {
    ui.alert('エラー', `1-${endWeeks.length}の番号を入力してください。`, ui.ButtonSet.OK);
    return;
  }
  
  const selectedEndWeek = endWeeks[endWeekIndex];
  
  // 選択された期間で分析を実行
  createAndUpdateClientWeeklyAnalysisWithWeekRange(selectedStartWeek, selectedEndWeek);
}

/**
 * 週選択ダイアログを表示します（旧版 - 互換性のため残す）。
 * @param {Array} availableWeeks - 利用可能な週のリスト
 * @param {string} currentWeek - 現在の週
 */
function showWeekSelectionDialog(availableWeeks, currentWeek) {
  const ui = SpreadsheetApp.getUi();
  
  // 週のリストを表示用にフォーマット
  let weekListText = '';
  availableWeeks.forEach((week, index) => {
    weekListText += `${index + 1}. ${week}\n`;
  });
  
  const response = ui.prompt(
    '開始週選択',
    `開始週を選択してください:\n\n` +
    `範囲: 6ヶ月前 〜 ${currentWeek}\n` +
    `利用可能な週数: ${availableWeeks.length}週\n\n` +
    `${weekListText}\n` +
    `番号を入力してください (1-${availableWeeks.length}):`,
    ui.ButtonSet.OK_CANCEL
  );
  
  if (response.getSelectedButton() === ui.Button.OK) {
    const input = response.getResponseText().trim();
    const weekIndex = parseInt(input) - 1;
    
    if (weekIndex >= 0 && weekIndex < availableWeeks.length) {
      const selectedWeek = availableWeeks[weekIndex];
      createAndUpdateClientWeeklyAnalysisWithWeekRange(selectedWeek, currentWeek);
    } else {
      ui.alert('エラー', `1-${availableWeeks.length}の番号を入力してください。`, ui.ButtonSet.OK);
    }
  }
}

/**
 * 指定範囲の週リストを生成します。
 * @param {string} startWeek - 開始週
 * @param {string} endWeek - 終了週
 * @return {Array} 週のリスト
 */
function generateWeekList(startWeek, endWeek) {
  const weeks = [];
  const startValue = parseWeekToValue(startWeek);
  const endValue = parseWeekToValue(endWeek);
  
  let currentValue = startValue;
  
  while (currentValue <= endValue) {
    const weekString = parseValueToWeek(currentValue);
    
    // 不正な週（26/00:1Wなど）をスキップ
    if (isValidWeekFormat(weekString)) {
      weeks.push(weekString);
    }
    
    currentValue = getNextWeekValue(currentValue);
    
    // 無限ループを防ぐ
    if (currentValue === startValue) {
      break;
    }
  }
  
  return weeks;
}

/**
 * 週の数値を週文字列に変換します。
 * @param {number} value - 週の数値
 * @return {string} 週文字列
 */
function parseValueToWeek(value) {
  const year = Math.floor(value / 1000);
  const month = Math.floor((value % 1000) / 100);
  const week = value % 100;
  
  // 月が0の場合は前年の12月として処理
  let actualYear = year;
  let actualMonth = month;
  
  if (month === 0) {
    actualYear = year - 1;
    actualMonth = 12;
  }
  
  const yearStr = (actualYear % 100).toString().padStart(2, '0');
  const monthStr = actualMonth.toString().padStart(2, '0');
  
  return `${yearStr}/${monthStr}:${week}W`;
}

/**
 * 次の週の数値を取得します。
 * @param {number} currentValue - 現在の週の数値
 * @return {number} 次の週の数値
 */
function getNextWeekValue(currentValue) {
  const year = Math.floor(currentValue / 1000);
  const month = Math.floor((currentValue % 1000) / 100);
  const week = currentValue % 100;
  
  let nextYear = year;
  let nextMonth = month;
  let nextWeek = week + 1;
  
  // 月の週数をチェック
  const daysInMonth = new Date(year, month, 0).getDate();
  const firstDayOfMonth = new Date(year, month - 1, 1);
  const maxWeeksInMonth = Math.ceil((daysInMonth + firstDayOfMonth.getDay()) / 7);
  
  if (nextWeek > maxWeeksInMonth) {
    nextWeek = 1;
    nextMonth++;
    
    if (nextMonth > 12) {
      nextMonth = 1;
      nextYear++;
    }
  }
  
  // 年が26年を超えないように制限
  if (nextYear > 2026) {
    return currentValue; // 現在の値を返す（これ以上進まない）
  }
  
  return nextYear * 1000 + nextMonth * 100 + nextWeek;
}

/**
 * 週形式が有効かどうかをチェックします。
 * @param {string} weekString - 週文字列 (例: 25/01:1W)
 * @return {boolean} 有効な週形式かどうか
 */
function isValidWeekFormat(weekString) {
  const regex = /^\d{2}\/\d{2}:\d+W$/;
  if (!regex.test(weekString)) return false;
  
  const parts = weekString.split('/');
  const year = parseInt('20' + parts[0]);
  const monthWeek = parts[1].split(':');
  const month = parseInt(monthWeek[0]);
  const week = parseInt(monthWeek[1].replace('W', ''));
  
  return year >= 2025 && year <= 2026 && month >= 1 && month <= 12 && week >= 1 && week <= 5;
}

/**
 * 現在週の1週前を取得します。
 * @return {string} 現在週の1週前の週文字列
 */
function getCurrentWeekMinusOne() {
  const now = new Date();
  const currentWeek = getWeekDisplayString(now);
  const currentValue = parseWeekToValue(currentWeek);
  
  // 1週前を計算
  let oneWeekAgoValue = currentValue - 1;
  
  // 週が0になった場合の処理
  if (oneWeekAgoValue % 100 === 0) {
    const year = Math.floor(oneWeekAgoValue / 1000);
    const month = Math.floor((oneWeekAgoValue % 1000) / 100);
    
    if (month === 0) {
      // 前年の12月の最後の週
      const prevYear = year - 1;
      const prevMonth = 12;
      const daysInPrevMonth = new Date(prevYear, prevMonth, 0).getDate();
      const firstDayOfPrevMonth = new Date(prevYear, prevMonth - 1, 1);
      const maxWeeksInPrevMonth = Math.ceil((daysInPrevMonth + firstDayOfPrevMonth.getDay()) / 7);
      
      oneWeekAgoValue = prevYear * 1000 + prevMonth * 100 + maxWeeksInPrevMonth;
    } else {
      // 前月の最後の週
      const prevMonth = month - 1;
      const daysInPrevMonth = new Date(year, prevMonth, 0).getDate();
      const firstDayOfPrevMonth = new Date(year, prevMonth - 1, 1);
      const maxWeeksInPrevMonth = Math.ceil((daysInPrevMonth + firstDayOfPrevMonth.getDay()) / 7);
      
      oneWeekAgoValue = year * 1000 + prevMonth * 100 + maxWeeksInPrevMonth;
    }
  }
  
  return parseValueToWeek(oneWeekAgoValue);
}

/**
 * 指定された週範囲でクライアント別週毎分析を実行します。
 * @param {string} startWeek - 開始週 (例: 25/01:1W)
 * @param {string} endWeek - 終了週 (例: 25/10:2W)
 */
function createAndUpdateClientWeeklyAnalysisWithWeekRange(startWeek, endWeek) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  
  Logger.log(`createAndUpdateClientWeeklyAnalysisWithWeekRange called with: startWeek=${startWeek}, endWeek=${endWeek}`);
  ss.toast(`週範囲分析: ${startWeek} 〜 ${endWeek}`, '開始', 5);

  try {
    // 既存のClientWeeklyAnalysisシートを取得または作成
    let clientWeeklySheet = ss.getSheetByName(CLIENT_WEEKLY_SHEET_NAME);
    if (!clientWeeklySheet) {
      clientWeeklySheet = ss.insertSheet(CLIENT_WEEKLY_SHEET_NAME);
      ss.toast('新しいクライアント別週毎分析シートを作成しました', '作成完了', 5);
    } else {
      // 既存シートの内容をリセット
      clientWeeklySheet.clear();
      ss.toast('既存のクライアント別週毎分析シートをリセットしました', 'リセット完了', 5);
    }

    // 各クライアントシートからデータを収集
    const clientSheets = ss.getSheets().filter(sheet => sheet.getName().startsWith('AD_'));
    if (clientSheets.length === 0) {
      ui.alert('集計対象のクライアントシートが見つかりません。');
      return;
    }

    ss.toast(`分析対象: ${clientSheets.length}シート`, '準備完了', 5);

    // 全クライアントの週毎データを収集
    const allClientWeeklyData = {};
    
    for (let i = 0; i < clientSheets.length; i++) {
      const sheet = clientSheets[i];
      const clientName = sheet.getName();
      ss.toast(`データ収集中 (${i + 1}/${clientSheets.length}): ${clientName}`, '処理中', 5);
      
      const clientData = collectClientWeeklyDataWithWeekRange(sheet, clientName, startWeek, endWeek);
      if (clientData && Object.keys(clientData).length > 0) {
        allClientWeeklyData[clientName] = clientData;
      }
    }

    if (Object.keys(allClientWeeklyData).length === 0) {
      ui.alert('グラフ作成用のデータが見つかりません。');
      return;
    }

    // 週毎データを統合してシートに書き込み
    writeClientWeeklyDataToSheet(clientWeeklySheet, allClientWeeklyData);

    // クライアント別週毎グラフを作成（統合版）
    createCombinedClientWeeklyChart(clientWeeklySheet, allClientWeeklyData);
    
    // パフォーマンスサマリー分析を作成
    createClientPerformanceSummary(clientWeeklySheet, allClientWeeklyData);
    
    // クライアント名と色の対応表を作成
    createClientColorMapping(clientWeeklySheet, Object.keys(allClientWeeklyData));
    
    // 各エリアごとの期間別表を作成
    createAreaSpecificTables(clientWeeklySheet, allClientWeeklyData);
    
    ss.toast('クライアント別週毎分析が完了しました', '完了', 5);
    
  } catch (e) {
    Logger.log('Client Weekly Analysis Error: ' + e.toString());
    ui.alert(`エラーが発生しました: ${e.message}\n詳細は「実行数」ログを確認してください。`);
  }
}

/**
 * 指定された週数でクライアント別週毎分析を実行します。
 * @param {number} weekCount - 週数
 */
function createAndUpdateClientWeeklyAnalysisWithWeekCount(weekCount) {
  const now = new Date();
  const currentWeek = getWeekDisplayString(now);
  
  // 指定週数前の週を計算
  const startDate = new Date(now.getTime() - (weekCount * 7 * 24 * 60 * 60 * 1000));
  const startWeek = getWeekDisplayString(startDate);
  
  createAndUpdateClientWeeklyAnalysisWithWeekRange(startWeek, currentWeek);
}

/**
 * 指定されたクライアントシートから週範囲データを収集します。
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - クライアントシート
 * @param {string} clientName - クライアント名
 * @param {string} startWeek - 開始週
 * @param {string} endWeek - 終了週
 * @return {object} 週毎データのオブジェクト
 */
function collectClientWeeklyDataWithWeekRange(sheet, clientName, startWeek, endWeek) {
  try {
    const data = sheet.getDataRange().getValues();
    if (data.length < 2) return {};

    const headers = data[0];
    const createdDateIndex = headers.indexOf('作成日');
    const updatedDateIndex = headers.indexOf('更新日');
    const statusIndex = headers.indexOf('ステータス');

    if (createdDateIndex === -1 || updatedDateIndex === -1 || statusIndex === -1) {
      Logger.log(`Missing required columns in ${clientName}`);
      return {};
    }

    const weeklyData = {};

    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const status = row[statusIndex];
      const createdDate = new Date(row[createdDateIndex]);
      const updatedDate = new Date(row[updatedDateIndex]);

      if (status === 'Closed' || status === 'Resolved') {
        const weekKey = getWeekDisplayString(updatedDate);
        
        // 週範囲内かチェック
        if (isWeekInRange(weekKey, startWeek, endWeek)) {
          const leadtime = Math.ceil((updatedDate - createdDate) / (1000 * 60 * 60 * 24));
          if (leadtime >= 0) {
            if (!weeklyData[weekKey]) {
              weeklyData[weekKey] = [];
            }
            weeklyData[weekKey].push(leadtime);
          }
        }
      }
    }

    // 週毎統計を計算
    const weeklyStats = {};
    Object.keys(weeklyData).forEach(weekKey => {
      const leadtimes = weeklyData[weekKey];
      const averageLeadtime = Math.round(leadtimes.reduce((a, b) => a + b, 0) / leadtimes.length);
      const medianLeadtime = Math.round(calculateMedian(leadtimes));
      const modeLeadtime = Math.round(calculateMode(leadtimes));
      const minLeadtime = Math.round(Math.min(...leadtimes));
      const count = leadtimes.length;

      weeklyStats[weekKey] = {
        averageLeadtime: averageLeadtime,
        medianLeadtime: medianLeadtime,
        modeLeadtime: modeLeadtime,
        minLeadtime: minLeadtime,
        count: count
      };
    });

    return weeklyStats;

  } catch (e) {
    Logger.log(`Error collecting weekly data for ${clientName}: ${e.toString()}`);
    return {};
  }
}

/**
 * 週が指定範囲内かどうかをチェックします。
 * @param {string} week - チェックする週 (例: 25/01:1W)
 * @param {string} startWeek - 開始週
 * @param {string} endWeek - 終了週
 * @return {boolean} 範囲内かどうか
 */
function isWeekInRange(week, startWeek, endWeek) {
  // 週を数値に変換して比較
  const weekValue = parseWeekToValue(week);
  const startValue = parseWeekToValue(startWeek);
  const endValue = parseWeekToValue(endWeek);
  
  return weekValue >= startValue && weekValue <= endValue;
}

/**
 * 週文字列を数値に変換します。
 * @param {string} week - 週文字列 (例: 25/01:1W)
 * @return {number} 数値
 */
function parseWeekToValue(week) {
  const parts = week.split('/');
  const year = parseInt('20' + parts[0]);
  const monthWeek = parts[1].split(':');
  const month = parseInt(monthWeek[0]);
  const weekNum = parseInt(monthWeek[1].replace('W', ''));
  
  return year * 1000 + month * 100 + weekNum;
}

/**
 * 日付文字列が有効かどうかをチェックします。
 * @param {string} dateString - 日付文字列 (YYYY-MM-DD形式)
 * @return {boolean} 有効な日付かどうか
 */
function isValidDate(dateString) {
  const regex = /^\d{4}-\d{2}-\d{2}$/;
  if (!regex.test(dateString)) return false;
  
  const date = new Date(dateString + 'T00:00:00Z');
  return date instanceof Date && !isNaN(date) && date.toISOString().startsWith(dateString);
}

/**
 * 各エリアごとの期間別表を作成します。
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - 対象シート
 * @param {object} allClientWeeklyData - 全クライアントの週毎データ
 */
function createAreaSpecificTables(sheet, allClientWeeklyData) {
  try {
    const clientNames = Object.keys(allClientWeeklyData);
    if (clientNames.length === 0) return;

    // 全ての週を収集してソート
    const allWeeks = new Set();
    Object.values(allClientWeeklyData).forEach(clientData => {
      Object.keys(clientData).forEach(week => allWeeks.add(week));
    });
    const sortedWeeks = Array.from(allWeeks).sort();

    if (sortedWeeks.length === 0) return;

    // 各エリアの表を作成
    createAverageLeadtimeTable(sheet, allClientWeeklyData, sortedWeeks, clientNames);
    createMedianLeadtimeTable(sheet, allClientWeeklyData, sortedWeeks, clientNames);
    createModeLeadtimeTable(sheet, allClientWeeklyData, sortedWeeks, clientNames);
    createMinLeadtimeTable(sheet, allClientWeeklyData, sortedWeeks, clientNames);

  } catch (e) {
    Logger.log('Error in createAreaSpecificTables: ' + e.toString());
  }
}

/**
 * 平均リードタイムの期間別表を作成します。
 */
function createAverageLeadtimeTable(sheet, allClientWeeklyData, sortedWeeks, clientNames) {
  try {
    const startRow = sheet.getLastRow() + 3;
    
    // ヘッダーを作成
    const headers = ['クライアント名', '担当者', ...sortedWeeks];
    sheet.getRange(startRow, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(startRow, 1, 1, headers.length).setFontWeight('bold');
    sheet.getRange(startRow, 1, 1, headers.length).setBackground('#e8f0fe');
    
    // データ行を作成
    clientNames.forEach((clientName, index) => {
      const row = [clientName];
      
      // 担当者を取得
      const firstWeek = sortedWeeks[0];
      const firstWeekData = allClientWeeklyData[clientName][firstWeek];
      const assignee = firstWeekData ? firstWeekData.assignee : '不明';
      row.push(assignee);
      
      // 各週の平均リードタイムを追加
      sortedWeeks.forEach(week => {
        const weekData = allClientWeeklyData[clientName][week];
        const value = weekData ? weekData.averageLeadtime : 0;
        row.push(value);
      });
      
      sheet.getRange(startRow + 1 + index, 1, 1, row.length).setValues([row]);
    });
    
    // 表のタイトルを追加
    sheet.getRange(startRow - 1, 1).setValue('📊 平均リードタイム期間別表');
    sheet.getRange(startRow - 1, 1).setFontWeight('bold');
    sheet.getRange(startRow - 1, 1).setFontSize(14);
    
  } catch (e) {
    Logger.log('Error in createAverageLeadtimeTable: ' + e.toString());
  }
}

/**
 * 中央値リードタイムの期間別表を作成します。
 */
function createMedianLeadtimeTable(sheet, allClientWeeklyData, sortedWeeks, clientNames) {
  try {
    const startRow = sheet.getLastRow() + 3;
    
    // ヘッダーを作成
    const headers = ['クライアント名', '担当者', ...sortedWeeks];
    sheet.getRange(startRow, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(startRow, 1, 1, headers.length).setFontWeight('bold');
    sheet.getRange(startRow, 1, 1, headers.length).setBackground('#e8f5e8');
    
    // データ行を作成
    clientNames.forEach((clientName, index) => {
      const row = [clientName];
      
      // 担当者を取得
      const firstWeek = sortedWeeks[0];
      const firstWeekData = allClientWeeklyData[clientName][firstWeek];
      const assignee = firstWeekData ? firstWeekData.assignee : '不明';
      row.push(assignee);
      
      // 各週の中央値リードタイムを追加
      sortedWeeks.forEach(week => {
        const weekData = allClientWeeklyData[clientName][week];
        const value = weekData ? weekData.medianLeadtime : 0;
        row.push(value);
      });
      
      sheet.getRange(startRow + 1 + index, 1, 1, row.length).setValues([row]);
    });
    
    // 表のタイトルを追加
    sheet.getRange(startRow - 1, 1).setValue('📊 中央値リードタイム期間別表');
    sheet.getRange(startRow - 1, 1).setFontWeight('bold');
    sheet.getRange(startRow - 1, 1).setFontSize(14);
    
  } catch (e) {
    Logger.log('Error in createMedianLeadtimeTable: ' + e.toString());
  }
}

/**
 * 最頻値リードタイムの期間別表を作成します。
 */
function createModeLeadtimeTable(sheet, allClientWeeklyData, sortedWeeks, clientNames) {
  try {
    const startRow = sheet.getLastRow() + 3;
    
    // ヘッダーを作成
    const headers = ['クライアント名', '担当者', ...sortedWeeks];
    sheet.getRange(startRow, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(startRow, 1, 1, headers.length).setFontWeight('bold');
    sheet.getRange(startRow, 1, 1, headers.length).setBackground('#fff3e0');
    
    // データ行を作成
    clientNames.forEach((clientName, index) => {
      const row = [clientName];
      
      // 担当者を取得
      const firstWeek = sortedWeeks[0];
      const firstWeekData = allClientWeeklyData[clientName][firstWeek];
      const assignee = firstWeekData ? firstWeekData.assignee : '不明';
      row.push(assignee);
      
      // 各週の最頻値リードタイムを追加
      sortedWeeks.forEach(week => {
        const weekData = allClientWeeklyData[clientName][week];
        const value = weekData ? weekData.modeLeadtime : 0;
        row.push(value);
      });
      
      sheet.getRange(startRow + 1 + index, 1, 1, row.length).setValues([row]);
    });
    
    // 表のタイトルを追加
    sheet.getRange(startRow - 1, 1).setValue('📊 最頻値リードタイム期間別表');
    sheet.getRange(startRow - 1, 1).setFontWeight('bold');
    sheet.getRange(startRow - 1, 1).setFontSize(14);
    
  } catch (e) {
    Logger.log('Error in createModeLeadtimeTable: ' + e.toString());
  }
}

/**
 * 最小値リードタイムの期間別表を作成します。
 */
function createMinLeadtimeTable(sheet, allClientWeeklyData, sortedWeeks, clientNames) {
  try {
    const startRow = sheet.getLastRow() + 3;
    
    // ヘッダーを作成
    const headers = ['クライアント名', '担当者', ...sortedWeeks];
    sheet.getRange(startRow, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(startRow, 1, 1, headers.length).setFontWeight('bold');
    sheet.getRange(startRow, 1, 1, headers.length).setBackground('#fce4ec');
    
    // データ行を作成
    clientNames.forEach((clientName, index) => {
      const row = [clientName];
      
      // 担当者を取得
      const firstWeek = sortedWeeks[0];
      const firstWeekData = allClientWeeklyData[clientName][firstWeek];
      const assignee = firstWeekData ? firstWeekData.assignee : '不明';
      row.push(assignee);
      
      // 各週の最小値リードタイムを追加
      sortedWeeks.forEach(week => {
        const weekData = allClientWeeklyData[clientName][week];
        const value = weekData ? weekData.minLeadtime : 0;
        row.push(value);
      });
      
      sheet.getRange(startRow + 1 + index, 1, 1, row.length).setValues([row]);
    });
    
    // 表のタイトルを追加
    sheet.getRange(startRow - 1, 1).setValue('📊 最小値リードタイム期間別表');
    sheet.getRange(startRow - 1, 1).setFontWeight('bold');
    sheet.getRange(startRow - 1, 1).setFontSize(14);
    
  } catch (e) {
    Logger.log('Error in createMinLeadtimeTable: ' + e.toString());
  }
}

/**
 * クライアント別週毎分析レポートを生成します。
 */
