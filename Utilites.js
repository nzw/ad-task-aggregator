/**
 * @OnlyCurrentDoc
 */

function fetchSubData(url) {
  try {
    const response = UrlFetchApp.fetch(url, { 'muteHttpExceptions': true });
    if (response.getResponseCode() === 200) return JSON.parse(response.getContentText());
    return null;
  } catch (e) { return null; }
}

function formatComments(comments) {
  if (!comments || comments.length === 0) return '';
  return comments.map(comment => `--------------------\n[${new Date(comment.created).toLocaleString('ja-JP')}] ${comment.createdUser ? comment.createdUser.name : '不明'}:\n${comment.content || ''}`).join('\n');
}

function fetchBody(ticketId) {
  const url = `https://${BACKLOG_SPACE_ID}.backlog.jp/api/v2/issues/${ticketId}?apiKey=${BACKLOG_API_KEY}`;
  const detailData = fetchSubData(url);
  return detailData ? detailData.description || '' : '';
}

function fetchAndFormatComments(ticketId) {
  const url = `https://${BACKLOG_SPACE_ID}.backlog.jp/api/v2/issues/${ticketId}/comments?apiKey=${BACKLOG_API_KEY}&count=100`;
  const commentsData = fetchSubData(url);
  return formatComments(commentsData);
}

/**
 * 指定された作成期間のチケット情報を取得する。
 * @param {number|string} numericProjectId - プロジェクトID。
 * @param {string} createdSince - 取得開始日 (YYYY-MM-DD)。
 * @param {string} createdUntil - 取得終了日 (YYYY-MM-DD)。
 * @returns {object[]} - チケット情報の配列。
 */
function fetchAllTicketsBasic(numericProjectId, createdSince, createdUntil) {
  const baseUrl = `https://${BACKLOG_SPACE_ID}.backlog.jp/api/v2`;
  const viewUrlBase = `https://${BACKLOG_SPACE_ID}.backlog.jp/view/`;
  const allTickets = [];
  let offset = 0;
  const baseParams = { apiKey: BACKLOG_API_KEY, 'projectId[]': numericProjectId, createdSince, createdUntil, count: 100, sort: 'updated', order: 'asc' };

  while (true) {
    const params = { ...baseParams, offset };
    const url = `${baseUrl}/issues?${Object.keys(params).map(k=>`${k}=${encodeURIComponent(params[k])}`).join('&')}`;
    const response = UrlFetchApp.fetch(url, { 'muteHttpExceptions': true });
    if (response.getResponseCode() !== 200) throw new Error(`チケット一覧の取得に失敗 (ProjectID: ${numericProjectId})`);
    const tickets = JSON.parse(response.getContentText());
    if (tickets.length === 0) break;
    allTickets.push(...tickets);
    offset += 100;
  }

  return allTickets.map(ticket => ({
    'チケットID': ticket.id,
    'チケットキー': ticket.issueKey,
    'チケットURL': viewUrlBase + ticket.issueKey,
    '件名': ticket.summary,
    'ステータス': ticket.status.name,
    '担当者': ticket.assignee ? ticket.assignee.name : '未割り当て',
    '作成者': ticket.createdUser.name,
    '作成日': ticket.created.split('T')[0],
    '更新日': ticket.updated.split('T')[0],
    '期限日': ticket.dueDate ? ticket.dueDate.split('T')[0] : '',
    '種別': ticket.issueType.name,
    '優先度': ticket.priority.name,
  }));
}