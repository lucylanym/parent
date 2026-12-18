/**
 * 親師通知室 — Google Apps Script 後端（以 Google 試算表當資料庫）
 * 使用步驟請見 gas/GAS-SETUP.md
 */
const TOKEN = '請改成你自己的密碼'; // ← 部署前務必修改，網站設定時要填同一組

const SHEETS = {
  Students: ['座號', '姓名', '備註'],
  Notices: ['id', '主旨', '更新時間', 'JSON（完整資料）'],
  Items: ['通知id', '主旨', '期限', '項目', '座號或內容', '已複製私訊座號', '更新時間']
};

function getSS_() {
  const p = PropertiesService.getScriptProperties();
  const id = p.getProperty('SPREADSHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  const ss = SpreadsheetApp.create('親師通知室資料庫');
  p.setProperty('SPREADSHEET_ID', ss.getId());
  return ss;
}

function sheet_(name) {
  const ss = getSS_();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(SHEETS[name]);
    sh.setFrozenRows(1);
  }
  return sh;
}

// 第一次請在編輯器手動執行 setup() 並授權
function setup() {
  Object.keys(SHEETS).forEach(sheet_);
  const ss = getSS_();
  const def = ss.getSheetByName('工作表1') || ss.getSheetByName('Sheet1');
  if (def && ss.getSheets().length > 1) ss.deleteSheet(def);
  Logger.log('資料庫試算表：' + ss.getUrl());
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return out_({ ok: true, msg: '親師通知室 GAS 運作中' });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const b = JSON.parse(e.postData.contents);
    if (TOKEN === '請改成你自己的密碼') return out_({ ok: false, error: '請先在 Code.gs 修改 TOKEN 密碼' });
    if (b.token !== TOKEN) return out_({ ok: false, error: '密碼錯誤' });
    switch (b.action) {
      case 'ping':
        return out_({ ok: true });
      case 'load':
        return out_({ ok: true, students: readStudents_(), notices: readNotices_() });
      case 'saveNotice':
        saveNotice_(b.notice);
        return out_({ ok: true });
      case 'deleteNotice':
        deleteNotice_(b.id);
        return out_({ ok: true });
      case 'saveStudents':
        saveStudents_(b.students || []);
        return out_({ ok: true, count: (b.students || []).length });
      default:
        return out_({ ok: false, error: '未知動作：' + b.action });
    }
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function readStudents_() {
  const sh = sheet_('Students');
  const rows = sh.getDataRange().getValues().slice(1);
  return rows.filter(r => String(r[0]).trim() !== '')
    .map(r => ({ seat: String(r[0]).trim(), name: String(r[1] || ''), note: String(r[2] || '') }));
}

function saveStudents_(list) {
  const sh = sheet_('Students');
  sh.clearContents();
  sh.getRange(1, 1, 1, 3).setValues([SHEETS.Students]);
  if (list.length) {
    sh.getRange(2, 1, list.length, 1).setNumberFormat('@');
    sh.getRange(2, 1, list.length, 3).setValues(list.map(s => [String(s.seat), s.name || '', s.note || '']));
  }
}

function readNotices_() {
  const sh = sheet_('Notices');
  return sh.getDataRange().getValues().slice(1)
    .filter(r => r[0])
    .map(r => { try { return JSON.parse(r[3]); } catch (e) { return null; } })
    .filter(Boolean);
}

function saveNotice_(n) {
  if (!n || !n.id) throw new Error('通知缺少 id');
  const now = new Date();
  const sh = sheet_('Notices');
  const ids = sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), 1).getValues().map(r => r[0]);
  const row = [n.id, n.title || '', now, JSON.stringify(n)];
  const idx = ids.indexOf(n.id);
  if (idx > 0) sh.getRange(idx + 1, 1, 1, 4).setValues([row]);
  else sh.appendRow(row);

  const copied = (n.copied || []).join('、');
  const items = (n.items || []).map(it => [n.id, n.title || '', n.deadline || '', it.name || '', it.numbers || '', copied, now]);
  replaceItems_(n.id, items);
}

function deleteNotice_(id) {
  const sh = sheet_('Notices');
  const ids = sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), 1).getValues().map(r => r[0]);
  const idx = ids.indexOf(id);
  if (idx > 0) sh.deleteRow(idx + 1);
  replaceItems_(id, []);
}

function replaceItems_(id, newRows) {
  const sh = sheet_('Items');
  const keep = sh.getDataRange().getValues().slice(1).filter(r => r[0] !== id);
  const all = keep.concat(newRows);
  sh.clearContents();
  sh.getRange(1, 1, 1, SHEETS.Items.length).setValues([SHEETS.Items]);
  if (all.length) {
    sh.getRange(2, 5, all.length, 1).setNumberFormat('@');
    sh.getRange(2, 1, all.length, SHEETS.Items.length).setValues(all);
  }
}
