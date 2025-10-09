/**
 * @OnlyCurrentDoc
 */

/**
 * スプレッドシートを開いたときにカスタムメニューを作成します。
 * @param {object} e - イベントオブジェクト
 */
function onOpen(e) {
  createCustomMenu();
}

/**
 * カスタムメニューを作成します。
 */
function createCustomMenu() {
  SpreadsheetApp.getUi()
    .createMenu('Backlog連携')
    .addItem('チケットデータ取得（差分更新）', 'showDataRetrievalDialog')
    .addSeparator()
    .addItem('選択中シートの本文取得', 'fetchBodiesForActiveSheet')
    .addItem('選択中シートのコメント取得', 'fetchCommentsForActiveSheet')
    .addSeparator()
    .addItem('ダッシュボード更新', 'updateDashboard')
    .addItem('素材URL管理', 'showGoogleDriveUrlManager')
    .addSeparator()
    .addSubMenu(SpreadsheetApp.getUi().createMenu('📊 リードタイム分析')
      .addItem('📈 全体分析Dashboard作成', 'createAndUpdateLeadtimeDashboard')
      .addItem('📊 推移分析作成', 'createAndUpdateTrendAnalysis')
      .addItem('👥 クライアント別週毎分析作成', 'createAndUpdateClientWeeklyAnalysisWithDialog'))
    .addToUi();
}