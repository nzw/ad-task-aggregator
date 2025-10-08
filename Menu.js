/**
 * @OnlyCurrentDoc
 */

/**
 * スプレッドシートを開いたときにカスタムメニューを作成します。
 * @param {object} e - イベントオブジェクト
 */
function onOpen(e) {
  SpreadsheetApp.getUi()
    .createMenu('Backlog連携')
    .addItem('チケットデータ取得（差分更新）', 'showDataRetrievalDialog')
    .addSeparator()
    .addItem('選択中シートの本文取得', 'fetchBodiesForActiveSheet')
    .addItem('選択中シートのコメント取得', 'fetchCommentsForActiveSheet')
    .addSeparator()
    .addItem('ダッシュボード更新', 'updateDashboard')
    .addSeparator()
    .addSubMenu(SpreadsheetApp.getUi().createMenu('📊 リードタイム分析')
      .addItem('リードタイム分析Dashboard作成', 'createAndUpdateLeadtimeDashboard')
      .addItem('リードタイム分析レポート生成', 'generateLeadtimeReport'))
    .addToUi();
}