// 加班費計算：使用者註冊、審核與加密備份（Google Apps Script）
// 貼到 Google 試算表的「擴充功能 → Apps Script」，執行一次 setup，再用「部署 → 管理部署作業 → 編輯 → 新版本」更新。
// 「備份」工作表裡只有加密後的亂碼：沒有使用者自己的備份密碼，任何人（包含管理者）都解不開。

const SHEET = '名單';
const HEAD = ['申請時間', '姓名', 'Email', '裝置', '狀態', '最後使用'];
const STATUS = ['待審核', '通過', '拒絕'];
const BSHEET = '備份';
const BHEAD = ['Email', '更新時間', '驗證碼雜湊', '版本', '加密資料'];
const CHUNK = 45000; // 每格最多 50000 字，分段存放
const NOTIFY = true; // 有人註冊時寄信通知管理者（就是部署這個程式的 Google 帳號）
let CB = ''; // 網頁傳來的回呼名稱（JSONP）

function setup() {
  const sh = sheet_(SHEET, HEAD);
  const rule = SpreadsheetApp.newDataValidation().requireValueInList(STATUS, true).build();
  sh.getRange(2, 5, 1000, 1).setDataValidation(rule);
  sh.setColumnWidths(1, HEAD.length, 160);
  const b = sheet_(BSHEET, BHEAD);
  b.setColumnWidths(1, 4, 160);
  if (NOTIFY) MailApp.getRemainingDailyQuota(); // 先要求寄信權限
}

function sheet_(name, head) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  CB = /^[A-Za-z_$][\w$]{0,40}$/.test(p.callback || '') ? p.callback : '';
  const email = clean(p.email).toLowerCase();
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return out({ status: 'error', msg: 'email' });

  if (p.action === 'has' || p.action === 'load' || p.action === 'rev') return backupGet_(p, email);

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = sheet_(SHEET, HEAD);
    const i = findRow_(sh, 3, email);
    if (i > 0) {
      const status = String(sh.getRange(i, 5).getValue() || '待審核');
      if (status === '通過') sh.getRange(i, 6).setValue(new Date());
      return out({ status });
    }
    if (p.action !== 'register') return out({ status: 'none' });

    const name = clean(p.name).slice(0, 40);
    if (!name) return out({ status: 'error', msg: 'name' });
    sh.appendRow([new Date(), name, email, clean(p.device).slice(0, 20), '待審核', '']);
    if (NOTIFY) {
      try {
        MailApp.sendEmail(Session.getEffectiveUser().getEmail(),
          '加班費計算：' + name + ' 申請使用',
          name + '（' + email + '）申請使用加班費計算。\n請到試算表把「狀態」改成「通過」或「拒絕」：\n' + SpreadsheetApp.getActive().getUrl());
      } catch (err) {}
    }
    return out({ status: '待審核' });
  } finally {
    lock.releaseLock();
  }
}

// 網頁用 POST 送來加密後的備份：{action:'save', email, token, rev, blob}
function doPost(e) {
  let p = {};
  try { p = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (err) { return out({ status: 'error' }); }
  const email = clean(p.email).toLowerCase();
  const token = String(p.token || '');
  const blob = String(p.blob || '');
  if (p.action !== 'save' || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email) || !/^[0-9a-f]{64}$/.test(token)) return out({ status: 'error' });
  if (!/^v1:[A-Za-z0-9+/=]+$/.test(blob) || blob.length > CHUNK * 40) return out({ status: 'error' });

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = sheet_(SHEET, HEAD);
    const u = findRow_(sh, 3, email);
    if (u < 0 || String(sh.getRange(u, 5).getValue()) !== '通過') return out({ status: 'denied' });

    const b = sheet_(BSHEET, BHEAD);
    let r = findRow_(b, 1, email);
    const th = sha_(token);
    if (r > 0 && String(b.getRange(r, 3).getValue()) !== th) return out({ status: 'denied' });
    if (r < 0) { b.appendRow([email]); r = b.getLastRow(); }

    const parts = [];
    for (let i = 0; i < blob.length; i += CHUNK) parts.push(blob.slice(i, i + CHUNK));
    const last = b.getLastColumn();
    if (last >= 5) b.getRange(r, 5, 1, last - 4).clearContent();
    b.getRange(r, 2, 1, 3).setValues([[new Date(), th, String(p.rev || '').slice(0, 40)]]);
    b.getRange(r, 5, 1, parts.length).setValues([parts]);
    return out({ status: 'ok' });
  } finally {
    lock.releaseLock();
  }
}

function backupGet_(p, email) {
  const b = sheet_(BSHEET, BHEAD);
  const r = findRow_(b, 1, email);
  if (p.action === 'has') return out({ has: r > 0 });
  if (r < 0) return out({ status: 'none' });
  const row = b.getRange(r, 1, 1, Math.max(5, b.getLastColumn())).getValues()[0];
  if (!/^[0-9a-f]{64}$/.test(String(p.token || '')) || sha_(String(p.token)) !== String(row[2])) return out({ status: 'denied' });
  if (p.action === 'rev') return out({ status: 'ok', rev: String(row[3]) });
  return out({ status: 'ok', rev: String(row[3]), blob: row.slice(4).join('') });
}

function findRow_(sh, col, email) {
  const n = sh.getLastRow() - 1;
  if (n < 1) return -1;
  const vals = sh.getRange(2, col, n, 1).getValues();
  for (let i = 0; i < n; i++) if (String(vals[i][0]).trim().toLowerCase() === email) return i + 2;
  return -1;
}

function sha_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8)
    .map(x => ('0' + (x & 255).toString(16)).slice(-2)).join('');
}

// 去掉會被試算表當成公式的開頭字元
function clean(v) {
  return String(v || '').trim().replace(/^[=+\-@\t\r]+/, '');
}

function out(o) {
  const s = JSON.stringify(o);
  if (CB) return ContentService.createTextOutput(CB + '(' + s + ')').setMimeType(ContentService.MimeType.JAVASCRIPT);
  return ContentService.createTextOutput(s).setMimeType(ContentService.MimeType.JSON);
}
