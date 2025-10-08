/**
 * @OnlyCurrentDoc
 */

const SCRIPT_PROPERTIES = PropertiesService.getScriptProperties();
const BACKLOG_API_KEY = SCRIPT_PROPERTIES.getProperty('BACKLOG_API_KEY');
const BACKLOG_SPACE_ID = SCRIPT_PROPERTIES.getProperty('BACKLOG_SPACE_ID');
const DASHBOARD_SHEET_NAME = 'Dashboard';
const WRITE_START_COLUMN = 6;
const LOG_PROPERTY_KEY = 'execution_log';

function getExecutionLog() {
  return SCRIPT_PROPERTIES.getProperty(LOG_PROPERTY_KEY);
}
function appendLog(message) {
  const currentLog = SCRIPT_PROPERTIES.getProperty(LOG_PROPERTY_KEY) || '';
  SCRIPT_PROPERTIES.setProperty(LOG_PROPERTY_KEY, currentLog + message + '\n');
}

/**
 * Dashboardシートの指定されたクライアントの「更新日時」を指定された日付で更新します。
 * @param {string} clientName - 更新対象のクライアント名。
 * @param {Date} [timestamp=new Date()] - 設定する日時。省略時は現在時刻。
 */
function updateDashboardTimestamp(clientName, timestamp = new Date()) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(DASHBOARD_SHEET_NAME);
  if (!sheet) return;
  
  const clientNames = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues();
  for (let i = 0; i < clientNames.length; i++) {
    if (clientNames[i][0] === clientName) {
      const targetRow = i + 2;
      sheet.getRange(targetRow, 4).setValue(timestamp); // C列(3) -> D列(4) に日時をセット
      return;
    }
  }
}