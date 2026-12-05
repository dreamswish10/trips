/** @OnlyCurrentDoc */
// ↑ 讓這個程式只能存取它所在的這一份試算表，不要刪掉。

/**
 * 東京 2026 行程 · 行前準備寫入（第 2 版）
 *
 * 讓 tokyo-2026 網頁可以：
 *   - 勾選完成（舊版功能，網頁舊版也能用）
 *   - 改狀態：未開始 / 處理中 / 已準備 / 已刪除，並記下負責人
 *   - 新增項目
 * 只能動「行前準備」這一張工作表，其他工作表一律不碰。
 *
 * 安裝步驟見 docs/apps-script/README.md。
 * ⚠️ 下面的 PASSCODE 請改成你們自己的通關密碼，不要把改過的版本放回 GitHub。
 */

const PASSCODE = '請改成你們的通關密碼';

const SHEET_NAME = '行前準備';
const COL = {category: '分類', item: '項目', note: '說明', owner: '負責人', done: '完成', status: '狀態'};
const PEOPLE = ['我', '老婆', '一起'];               // 要和「選項」工作表的「人」一致
const STATUSES = ['未開始', '處理中', '已準備', '已刪除'];

function doPost(e) {
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (!PASSCODE || PASSCODE === '請改成你們的通關密碼') return reply_({ok: false, error: 'not_configured'});
    if (req.pass !== PASSCODE) return reply_({ok: false, error: 'wrong_pass'});

    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
      if (!sh) return reply_({ok: false, error: 'no_sheet'});
      const cols = columns_(sh);
      if (cols.item < 0 || cols.done < 0) return reply_({ok: false, error: 'no_column'});

      const action = req.action || 'check';
      if (action === 'add') return reply_(addItem_(sh, cols, req));
      if (action === 'status') return reply_(setStatus_(sh, cols, req));
      if (action === 'check') return reply_(setChecked_(sh, cols, req));
      return reply_({ok: false, error: 'bad_request'});
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return reply_({ok: false, error: 'server_error'});
  }
}

// 舊版:只勾選「完成」
function setChecked_(sh, cols, req) {
  if (typeof req.checked !== 'boolean') return {ok: false, error: 'bad_request'};
  const found = findRow_(sh, cols, req);
  if (!found.ok) return found;
  sh.getRange(found.row, cols.done + 1).setValue(req.checked);
  if (cols.status >= 0) sh.getRange(found.row, cols.status + 1).setValue(req.checked ? '已準備' : '未開始');
  return {ok: true, row: found.row, checked: req.checked};
}

// 改狀態:處理中會把負責人設成按的人;已準備時負責人空白也會補上
function setStatus_(sh, cols, req) {
  if (STATUSES.indexOf(req.status) < 0) return {ok: false, error: 'bad_request'};
  if (PEOPLE.indexOf(req.who) < 0) return {ok: false, error: 'bad_who'};
  const found = findRow_(sh, cols, req);
  if (!found.ok) return found;
  const row = found.row;
  if (cols.status >= 0) sh.getRange(row, cols.status + 1).setValue(req.status);
  sh.getRange(row, cols.done + 1).setValue(req.status === '已準備');
  if (cols.owner >= 0) {
    const ownerCell = sh.getRange(row, cols.owner + 1);
    if (req.status === '處理中' || (req.status === '已準備' && !String(ownerCell.getValue()).trim())) ownerCell.setValue(req.who);
  }
  return {ok: true, row: row, status: req.status, owner: cols.owner >= 0 ? String(sh.getRange(row, cols.owner + 1).getValue()) : ''};
}

// 新增:寫在最後一個項目的下一列
function addItem_(sh, cols, req) {
  const item = clean_(req.item, 100), category = clean_(req.category, 20) || '其他', note = clean_(req.note, 300);
  if (!item) return {ok: false, error: 'bad_request'};
  if (PEOPLE.indexOf(req.who) < 0) return {ok: false, error: 'bad_who'};
  const values = sh.getDataRange().getValues();
  let last = 1;
  values.forEach((r, i) => {
    if (i > 0 && String(r[cols.item]).trim()) last = i + 1;
    if (i > 0 && String(r[cols.item]).trim() === item) last = -1e9;   // 已經有同名項目
  });
  if (last < 0) return {ok: false, error: 'duplicate_item'};
  const row = last + 1;
  if (row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 1);
  if (cols.category >= 0) sh.getRange(row, cols.category + 1).setValue(category);
  sh.getRange(row, cols.item + 1).setValue(item);
  if (cols.note >= 0) sh.getRange(row, cols.note + 1).setValue(note);
  sh.getRange(row, cols.done + 1).setValue(false);
  if (cols.status >= 0) sh.getRange(row, cols.status + 1).setValue('未開始');
  return {ok: true, row: row};
}

function columns_(sh) {
  const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String).map(s => s.trim());
  const out = {};
  Object.keys(COL).forEach(k => { out[k] = head.indexOf(COL[k]); });
  return out;
}

// 先看網頁送來的列號是不是同一個項目;不是的話(有人插入或刪除列),用項目名稱找
function findRow_(sh, cols, req) {
  if (typeof req.item !== 'string' || !req.item.trim()) return {ok: false, error: 'bad_request'};
  const item = req.item.trim();
  const values = sh.getDataRange().getValues();
  const hinted = parseInt(req.row, 10);
  if (hinted >= 2 && hinted <= values.length && String(values[hinted - 1][cols.item]).trim() === item) return {ok: true, row: hinted};
  const hits = [];
  values.forEach((r, i) => { if (i > 0 && String(r[cols.item]).trim() === item) hits.push(i + 1); });
  if (hits.length !== 1) return {ok: false, error: hits.length ? 'ambiguous_item' : 'item_not_found'};
  return {ok: true, row: hits[0]};
}

// 文字清理:去頭尾空白、限制長度;開頭是 = + - @ 的加上 ' 避免被當成公式
function clean_(s, max) {
  let t = String(s == null ? '' : s).replace(/[\r\n]+/g, ' ').trim().slice(0, max);
  if (/^[=+\-@]/.test(t)) t = "'" + t;
  return t;
}

// 用瀏覽器打開部署網址時，會看到這個訊息，代表部署成功
function doGet() {
  return reply_({ok: true, message: '行前準備寫入服務運作中', version: 2});
}

function reply_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
