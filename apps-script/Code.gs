/**
 * 低語森林 Whisperwood ── 預約後端（Google Apps Script）
 *
 * 作用：
 *  1. 把客人送出的預約寫進試算表「預約」分頁
 *  2. 提供目前已被占用的時段給網站，網站才能自動劃掉
 *  3. 送出時再檢查一次有沒有重疊，避免兩個人同時訂到同一段
 *
 * 使用：貼到「擴充功能 → Apps Script」→ 執行一次 setup → 部署為「網頁應用程式」
 * 詳細步驟見 設定說明.md
 */

const SHEET_NAME = '預約';
const OWNER_EMAIL = '';      // 選填：新預約寄信通知到這個信箱，例如 'you@gmail.com'
const DISCORD_WEBHOOK = '';  // 選填：貼上 Discord 頻道的 Webhook 網址，新預約會貼到頻道

const HEADERS = ['送出時間', '狀態', '開始', '結束', '方案', '費用(Gil)', '占卜方式', '角色', '伺服器', 'Discord', '想問的方向'];
const STATUS = { pending: '待確認', ok: '已確認', cancel: '已取消' };
const ACTIVE = [STATUS.pending, STATUS.ok];     // 這兩種狀態會占用時段；改成「已取消」就會釋出

function setup() { getSheet_(); }

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    sh.getRange('C:D').setNumberFormat('@');   // 開始/結束用純文字，避免被轉成日期
    sh.getRange('B2:B').setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(Object.values(STATUS), true).build());
    sh.setColumnWidth(11, 280);
  }
  return sh;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// 網站讀取：只回傳「哪些時段被占用」，不含任何個人資料
function doGet() {
  const rows = getSheet_().getDataRange().getDisplayValues().slice(1);
  const booked = rows
    .filter(r => ACTIVE.indexOf(r[1]) >= 0 && r[2] && r[3])
    .map(r => ({ start: r[2], end: r[3] }));
  return json_({ ok: true, booked: booked });
}

// 網站送出預約
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const d = JSON.parse(e.postData.contents);
    const clean = (v, n) => String(v == null ? '' : v).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, n);
    const safe = v => /^[=+\-@]/.test(v) ? "'" + v : v;       // 避免試算表公式注入

    const start = clean(d.start, 16), end = clean(d.end, 16);
    const re = /^\d{4}-\d{2}-\d{2} \d{2}:\d{2}$/;
    if (!re.test(start) || !re.test(end) || end <= start) return json_({ ok: false, error: 'bad_slot' });

    const character = clean(d.character, 40), discord = clean(d.discord, 60);
    if (!character || !discord) return json_({ ok: false, error: 'missing' });

    const sh = getSheet_();
    const rows = sh.getDataRange().getDisplayValues().slice(1);
    const clash = rows.some(r => ACTIVE.indexOf(r[1]) >= 0 && r[2] < end && start < r[3]);
    if (clash) return json_({ ok: false, error: 'slot_taken' });

    sh.appendRow([
      new Date(), STATUS.pending, start, end,
      clean(d.pkg, 20), Number(d.price) || 0, clean(d.method, 20),
      safe(character), safe(clean(d.world, 20)), safe(discord), safe(clean(d.note, 300)),
    ]);

    notify_(start, end, d, character, discord);
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: 'server' });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

function notify_(start, end, d, character, discord) {
  const text = [
    '新的預約申請（待確認）',
    '時間：' + start + ' – ' + end.slice(11),
    '方案：' + d.pkg + '（' + d.price + ' Gil）',
    '占卜方式：' + d.method,
    '角色：' + character + (d.world ? ' @ ' + d.world : ''),
    'Discord：' + discord,
    d.note ? '想問：' + d.note : '',
  ].filter(Boolean).join('\n');

  try {
    if (OWNER_EMAIL) MailApp.sendEmail(OWNER_EMAIL, '【低語森林】新預約 ' + start, text);
  } catch (_) {}
  try {
    if (DISCORD_WEBHOOK) UrlFetchApp.fetch(DISCORD_WEBHOOK, {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      payload: JSON.stringify({ content: text.slice(0, 1900), allowed_mentions: { parse: [] } }),
    });
  } catch (_) {}
}
