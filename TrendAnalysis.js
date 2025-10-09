/**
 * @OnlyCurrentDoc
 * このファイルは、クライアント単位での月毎・週毎のリードタイム推移分析機能を担当します。
 */

const TREND_ANALYSIS_SHEET_NAME = 'TrendAnalysis';

/**
 * リードタイム推移分析用の新しいシートを作成・更新します。
 */
function createAndUpdateTrendAnalysis() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  
  ss.toast('リードタイム推移分析を作成中...', '開始', 5);

  try {
    // 既存のTrendAnalysisシートを取得または作成
    let trendSheet = ss.getSheetByName(TREND_ANALYSIS_SHEET_NAME);
    if (!trendSheet) {
      trendSheet = ss.insertSheet(TREND_ANALYSIS_SHEET_NAME);
      ss.toast('新しいリードタイム推移分析シートを作成しました', '作成完了', 5);
    }

    // 各クライアントシートから推移データを分析
    const clientSheets = ss.getSheets().filter(sheet => sheet.getName().startsWith('AD_'));
    if (clientSheets.length === 0) {
      ui.alert('集計対象のクライアントシートが見つかりません。');
      return;
    }

    ss.toast(`分析対象: ${clientSheets.length}シート`, '準備完了', 5);

    // 各クライアントの推移データを収集
    const allTrendData = [];
    
    for (let i = 0; i < clientSheets.length; i++) {
      const sheet = clientSheets[i];
      const clientName = sheet.getName();
      ss.toast(`分析中 (${i + 1}/${clientSheets.length}): ${clientName}`, '処理中', 5);
      
      const clientTrendData = analyzeClientTrend(sheet, clientName);
      if (clientTrendData && clientTrendData.length > 0) {
        allTrendData.push(...clientTrendData);
      }
    }

    // 推移分析シートにデータを書き込み
    writeTrendDataToSheet(trendSheet, allTrendData);
    
    // 条件付き書式を設定
    setupTrendConditionalFormatting(trendSheet);
    
    ss.toast('リードタイム推移分析が更新されました', '完了', 5);
    
  } catch (e) {
    Logger.log('TrendAnalysis Error: ' + e.toString());
    ui.alert(`エラーが発生しました: ${e.message}\n詳細は「実行数」ログを確認してください。`);
  }
}

/**
 * 指定されたクライアントシートのリードタイム推移を分析します。
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - クライアントシート
 * @param {string} clientName - クライアント名
 * @return {Array} 推移分析結果の配列
 */
function analyzeClientTrend(sheet, clientName) {
  try {
    const data = sheet.getDataRange().getValues();
    if (data.length < 2) return [];

    const headers = data[0];
    const createdDateIndex = headers.indexOf('作成日');
    const updatedDateIndex = headers.indexOf('更新日');
    const dueDateIndex = headers.indexOf('期限日');
    const statusIndex = headers.indexOf('ステータス');
    const assigneeIndex = headers.indexOf('担当者');

    if (createdDateIndex === -1 || updatedDateIndex === -1 || statusIndex === -1) {
      Logger.log(`Missing required columns in ${clientName}`);
      return [];
    }

    // 完了済みチケットのリードタイムデータを収集
    const completedTickets = [];
    let assignee = '';

    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const status = row[statusIndex];
      const createdDate = new Date(row[createdDateIndex]);
      const updatedDate = new Date(row[updatedDateIndex]);

      if (!assignee && row[assigneeIndex]) {
        assignee = row[assigneeIndex];
      }

      if (status === 'Closed' || status === 'Resolved') {
        // 更新日を完了日として使用（最も確実で一貫性がある）
        const leadtime = Math.ceil((updatedDate - createdDate) / (1000 * 60 * 60 * 24));
        if (leadtime >= 0) {
          completedTickets.push({
            leadtime: leadtime,
            completedDate: updatedDate,
            createdDate: createdDate
          });
        }
      }
    }

    if (completedTickets.length === 0) return [];

    // 月毎と週毎のデータを集計
    const monthlyData = aggregateByPeriod(completedTickets, 'month');
    const weeklyData = aggregateByPeriod(completedTickets, 'week');

    // 推移分析結果を作成
    const trendResults = [];

    // 月毎データの分析
    if (monthlyData.length >= 2) {
      const monthlyTrend = calculateTrend(monthlyData);
      trendResults.push({
        clientName: clientName,
        assignee: assignee,
        period: '月毎',
        periodValue: monthlyData[monthlyData.length - 1].period,
        averageLeadtime: monthlyData[monthlyData.length - 1].averageLeadtime,
        medianLeadtime: monthlyData[monthlyData.length - 1].medianLeadtime,
        count: monthlyData[monthlyData.length - 1].count,
        trend: monthlyTrend.trend,
        trendPercentage: monthlyTrend.percentage,
        trendDirection: monthlyTrend.direction,
        trendStrength: monthlyTrend.strength,
        efficiencyScore: monthlyData[monthlyData.length - 1].efficiencyScore,
        stabilityScore: monthlyData[monthlyData.length - 1].stabilityScore
      });
    }

    // 週毎データの分析（直近8週間）
    if (weeklyData.length >= 2) {
      const recentWeeks = weeklyData.slice(-8); // 直近8週間
      if (recentWeeks.length >= 2) {
        const weeklyTrend = calculateTrend(recentWeeks);
        trendResults.push({
          clientName: clientName,
          assignee: assignee,
          period: '週毎',
          periodValue: recentWeeks[recentWeeks.length - 1].period,
          averageLeadtime: recentWeeks[recentWeeks.length - 1].averageLeadtime,
          medianLeadtime: recentWeeks[recentWeeks.length - 1].medianLeadtime,
          count: recentWeeks[recentWeeks.length - 1].count,
          trend: weeklyTrend.trend,
          trendPercentage: weeklyTrend.percentage,
          trendDirection: weeklyTrend.direction,
          trendStrength: weeklyTrend.strength,
          efficiencyScore: recentWeeks[recentWeeks.length - 1].efficiencyScore,
          stabilityScore: recentWeeks[recentWeeks.length - 1].stabilityScore
        });
      }
    }

    return trendResults;

  } catch (e) {
    Logger.log(`Error analyzing trend for ${clientName}: ${e.toString()}`);
    return [];
  }
}

/**
 * 指定された期間（月毎または週毎）でデータを集計します。
 * @param {Array} tickets - チケットデータの配列
 * @param {string} periodType - 'month' または 'week'
 * @return {Array} 期間別集計結果
 */
function aggregateByPeriod(tickets, periodType) {
  const periodMap = {};

  tickets.forEach(ticket => {
    let periodKey;
    if (periodType === 'month') {
      periodKey = `${ticket.completedDate.getFullYear()}/${('0' + (ticket.completedDate.getMonth() + 1)).slice(-2)}`;
    } else { // week
      periodKey = getWeekDisplayString(ticket.completedDate);
    }

    if (!periodMap[periodKey]) {
      periodMap[periodKey] = [];
    }
    periodMap[periodKey].push(ticket.leadtime);
  });

  // 期間別統計を計算
  const results = Object.keys(periodMap).sort().map(period => {
    const leadtimes = periodMap[period];
    const averageLeadtime = Math.round(leadtimes.reduce((a, b) => a + b, 0) / leadtimes.length * 10) / 10;
    
    // 中央値計算
    const sortedLeadtimes = [...leadtimes].sort((a, b) => a - b);
    const medianLeadtime = sortedLeadtimes.length % 2 === 0 
      ? (sortedLeadtimes[sortedLeadtimes.length / 2 - 1] + sortedLeadtimes[sortedLeadtimes.length / 2]) / 2
      : sortedLeadtimes[Math.floor(sortedLeadtimes.length / 2)];

    // 効率性スコア（1-7日で完了した割合）
    const efficientCount = leadtimes.filter(lt => lt >= 1 && lt <= 7).length;
    const efficiencyScore = Math.round((efficientCount / leadtimes.length) * 100);

    // 安定性スコア（標準偏差ベース）
    const variance = leadtimes.reduce((acc, lt) => acc + Math.pow(lt - averageLeadtime, 2), 0) / leadtimes.length;
    const standardDeviation = Math.sqrt(variance);
    const stabilityScore = standardDeviation === 0 ? 100 : Math.max(0, Math.round(100 - (standardDeviation * 2)));

    return {
      period: period,
      averageLeadtime: averageLeadtime,
      medianLeadtime: Math.round(medianLeadtime * 10) / 10,
      count: leadtimes.length,
      efficiencyScore: efficiencyScore,
      stabilityScore: stabilityScore
    };
  });

  return results;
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
 * 推移の傾向を計算します。
 * @param {Array} data - 期間別データ
 * @return {object} 推移分析結果
 */
function calculateTrend(data) {
  if (data.length < 2) {
    return { trend: 0, percentage: 0, direction: '変化なし', strength: '不明' };
  }

  const firstPeriod = data[0];
  const lastPeriod = data[data.length - 1];
  
  const trend = lastPeriod.averageLeadtime - firstPeriod.averageLeadtime;
  const percentage = firstPeriod.averageLeadtime > 0 
    ? Math.round((trend / firstPeriod.averageLeadtime) * 100 * 10) / 10 
    : 0;

  let direction;
  let strength;

  if (Math.abs(percentage) < 5) {
    direction = '変化なし';
    strength = '安定';
  } else if (percentage > 0) {
    direction = '悪化';
    strength = Math.abs(percentage) > 20 ? '大幅悪化' : '軽微悪化';
  } else {
    direction = '改善';
    strength = Math.abs(percentage) > 20 ? '大幅改善' : '軽微改善';
  }

  return {
    trend: Math.round(trend * 10) / 10,
    percentage: percentage,
    direction: direction,
    strength: strength
  };
}

/**
 * 推移データをシートに書き込みます。
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - 対象シート
 * @param {Array} trendData - 推移分析結果の配列
 */
function writeTrendDataToSheet(sheet, trendData) {
  // ヘッダーを設定
  const headers = [
    'クライアント名',
    '担当者',
    '期間',
    '期間値',
    '平均リードタイム(日)',
    '中央値リードタイム(日)',
    '完了件数',
    '推移(日)',
    '推移率(%)',
    '推移方向',
    '推移強度',
    '効率性スコア',
    '安定性スコア'
  ];

  // ヘッダー行を設定
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');

  // 列幅を調整
  sheet.setColumnWidth(1, 120); // クライアント名
  sheet.setColumnWidth(2, 100); // 担当者
  sheet.setColumnWidth(3, 60);  // 期間
  sheet.setColumnWidth(4, 80);  // 期間値
  sheet.setColumnWidth(5, 120); // 平均リードタイム
  sheet.setColumnWidth(6, 120); // 中央値リードタイム
  sheet.setColumnWidth(7, 80);  // 完了件数
  sheet.setColumnWidth(8, 80);  // 推移
  sheet.setColumnWidth(9, 80);  // 推移率
  sheet.setColumnWidth(10, 80); // 推移方向
  sheet.setColumnWidth(11, 80); // 推移強度
  sheet.setColumnWidth(12, 100); // 効率性スコア
  sheet.setColumnWidth(13, 100); // 安定性スコア

  // 既存のデータをクリア（ヘッダー行を除く）
  if (sheet.getLastRow() > 1) {
    sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).clearContent();
  }

  // データを書き込み
  const rows = trendData.map(data => [
    data.clientName,
    data.assignee,
    data.period,
    data.periodValue,
    data.averageLeadtime,
    data.medianLeadtime,
    data.count,
    data.trend,
    data.trendPercentage,
    data.trendDirection,
    data.trendStrength,
    data.efficiencyScore,
    data.stabilityScore
  ]);

  if (rows.length > 0) {
    sheet.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
  }
}

/**
 * 推移分析シートに条件付き書式を設定します。
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - 対象シート
 */
function setupTrendConditionalFormatting(sheet) {
  sheet.clearConditionalFormatRules();
  
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  // 推移率列（I列）の条件付き書式
  const trendPercentageRange = `I2:I${lastRow}`;
  const trendPercentageRules = [
    // 大幅改善（-20%以下）: 濃い緑
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberLessThanOrEqualTo(-20)
      .setBackground('#4caf50')
      .setRanges([sheet.getRange(trendPercentageRange)])
      .build(),
    // 軽微改善（-5%〜-20%）: 薄い緑
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberBetween(-20, -5)
      .setBackground('#c8e6c9')
      .setRanges([sheet.getRange(trendPercentageRange)])
      .build(),
    // 変化なし（-5%〜5%）: 白
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberBetween(-5, 5)
      .setBackground('#ffffff')
      .setRanges([sheet.getRange(trendPercentageRange)])
      .build(),
    // 軽微悪化（5%〜20%）: 薄い赤
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberBetween(5, 20)
      .setBackground('#ffcdd2')
      .setRanges([sheet.getRange(trendPercentageRange)])
      .build(),
    // 大幅悪化（20%以上）: 濃い赤
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberGreaterThanOrEqualTo(20)
      .setBackground('#f44336')
      .setRanges([sheet.getRange(trendPercentageRange)])
      .build()
  ];

  // 効率性スコア列（L列）の条件付き書式
  const efficiencyScoreRange = `L2:L${lastRow}`;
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

  // 安定性スコア列（M列）の条件付き書式
  const stabilityScoreRange = `M2:M${lastRow}`;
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
  const allRules = [...trendPercentageRules, ...efficiencyRules, ...stabilityRules];
  sheet.setConditionalFormatRules(allRules);
}

/**
 * 推移分析の詳細レポートを生成します。
 */
