/**
 * @OnlyCurrentDoc
 */

/**
 * スプレッドシートを開いたときにカスタムメニューを作成します。
 * @param {object} e - イベントオブジェクト
 */
function onOpen(e) {
  createCustomMenu();
  
  // Gemini活用メニューを追加
  if (typeof addGeminiUseCasesMenu === 'function') {
    addGeminiUseCasesMenu();
  }
}

/**
 * カスタムメニューを作成します。
 */
function createCustomMenu() {
  const ui = SpreadsheetApp.getUi();
  
  // Backlog連携メニュー
  ui.createMenu('📋 Backlog連携')
    .addItem('チケットデータ取得（差分更新）', 'showDataRetrievalDialog')
    .addSeparator()
    .addItem('選択中シートの本文取得', 'fetchBodiesForActiveSheet')
    .addItem('選択中シートのコメント取得', 'fetchCommentsForActiveSheet')
    .addSeparator()
    .addItem('ダッシュボード更新', 'updateDashboard')
    .addItem('素材URL管理', 'showGoogleDriveUrlManager')
    .addSeparator()
    .addSubMenu(ui.createMenu('📊 リードタイム分析')
      .addItem('📈 全体分析Dashboard作成', 'createAndUpdateLeadtimeDashboard')
      .addItem('📊 推移分析作成', 'createAndUpdateTrendAnalysis')
      .addItem('👥 クライアント別週毎分析作成', 'createAndUpdateClientWeeklyAnalysisWithDialog'))
    .addToUi();
  
        // Drive連携メニュー
        ui.createMenu('📁 Drive連携')
          .addItem('ディレクトリ構造を取得', 'showDriveStructureDialog')
          .addItem('ファイル数ダッシュボード更新', 'updateDriveDashboard')
          .addSeparator()
          .addItem('🔄 自動更新設定', 'setupDriveTriggers')
          .addItem('⏹️ 自動更新停止', 'removeDriveTriggers')
          .addItem('🔍 差分チェック実行', 'runIncrementalUpdate')
          .addToUi();
}