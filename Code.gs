// 我的記帳同步版 — Google Apps Script 後端
// 使用前：把下面這行改成你自己設定的存取碼（建議 12 字元以上、不要用生日或手機號碼），
// 之後在記帳網頁的設定頁輸入同一組存取碼。
const ACCESS_CODE = '請改成你自己的存取碼';

const SHEETS = {
  records: { name: '紀錄', headers: ['id','類型','金額','類別','項目','付款方式','日期','備註','對應支出類別','照片','建立時間','收據'] },
  settings: { name: '設定', headers: ['鍵','值（JSON）'] },
  cards: { name: '卡費對帳', headers: ['月份','卡別','實際帳單金額','繳款日','已繳日期'] },
  recurring: { name: '固定收支', headers: ['id','類型','每月幾號','類別','項目','付款方式','金額','備註','啟用'] }
};

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    if (!ACCESS_CODE || ACCESS_CODE === '請改成你自己的存取碼') {
      return json_({ ok: false, error: '後端尚未設定存取碼，請先在 Code.gs 修改 ACCESS_CODE 並重新部署' });
    }
    if (body.code !== ACCESS_CODE) return json_({ ok: false, error: '存取碼不正確' });
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      const data = route_(body.action, body.payload || {});
      return json_({ ok: true, data: data });
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

function route_(action, p) {
  switch (action) {
    case 'ping': return { pong: true };
    case 'load': return loadAll_();
    case 'addRecord': upsertRecord_(p, false); return { id: p.id };
    case 'updateRecord': upsertRecord_(p, true); return { id: p.id };
    case 'deleteRecord': deleteById_('records', p.id); return { id: p.id };
    case 'saveSettings': saveSettings_(p); return { saved: true };
    case 'saveCard': saveCard_(p); return { saved: true };
    case 'saveRecurring': upsertRecurring_(p); return { id: p.id };
    case 'deleteRecurring': deleteById_('recurring', p.id); return { id: p.id };
    case 'uploadPhoto': return { url: uploadPhoto_(p.dataUrl) };
    default: throw new Error('未知 action：' + action);
  }
}

function sheet_(key) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const def = SHEETS[key];
  let sh = ss.getSheetByName(def.name);
  if (!sh) sh = ss.insertSheet(def.name);
  if (sh.getLastRow() === 0) sh.appendRow(def.headers);
  return sh;
}

function rows_(key) {
  const sh = sheet_(key);
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, SHEETS[key].headers.length).getValues();
}

function fmtDate_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, 'Asia/Taipei', 'yyyy-MM-dd');
  return v == null ? '' : String(v);
}

function loadAll_() {
  const records = rows_('records').filter(r => r[0]).map(r => ({
    id: String(r[0]), type: r[1], amount: Number(r[2]) || 0, category: r[3], item: r[4],
    payment: r[5], date: fmtDate_(r[6]), note: r[7], offsetCategory: r[8],
    photo: r[9] || '', createdAt: r[10] instanceof Date ? r[10].toISOString() : String(r[10] || ''),
    receiptPhoto: r[11] || ''
  }));
  let settings = {};
  rows_('settings').forEach(r => {
    if (r[0] === 'appSettings' && r[1]) { try { settings = JSON.parse(r[1]); } catch (e) {} }
  });
  const cards = rows_('cards').filter(r => r[0] && r[1]).map(r => ({
    month: fmtDate_(r[0]).slice(0, 7), card: r[1],
    billAmount: r[2] === '' ? '' : Number(r[2]), dueDate: fmtDate_(r[3]), paidDate: fmtDate_(r[4])
  }));
  const recurring = rows_('recurring').filter(r => r[0]).map(r => ({
    id: String(r[0]), type: r[1], day: Number(r[2]) || 1, category: r[3], item: r[4],
    payment: r[5], amount: Number(r[6]) || 0, note: r[7],
    enabled: r[8] === true || String(r[8]).toLowerCase() === 'true'
  }));
  return { records: records, settings: settings, cards: cards, recurring: recurring };
}

function findRow_(key, id) {
  const sh = sheet_(key);
  const last = sh.getLastRow();
  if (last < 2) return -1;
  const ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return -1;
}

function upsertRecord_(r, mustExist) {
  if (!r.id) throw new Error('紀錄缺少 id');
  const row = [r.id, r.type, Number(r.amount) || 0, r.category || '', r.item || '', r.payment || '',
    r.date || '', r.note || '', r.offsetCategory || '', r.photo || '', r.createdAt || new Date().toISOString(),
    r.receiptPhoto || ''];
  const sh = sheet_('records');
  const at = findRow_('records', r.id);
  if (at > 0) sh.getRange(at, 1, 1, row.length).setValues([row]);
  else if (mustExist) throw new Error('找不到要更新的紀錄');
  else sh.appendRow(row);
}

function upsertRecurring_(r) {
  if (!r.id) throw new Error('固定收支缺少 id');
  const row = [r.id, r.type, Number(r.day) || 1, r.category || '', r.item || '', r.payment || '',
    Number(r.amount) || 0, r.note || '', r.enabled !== false];
  const sh = sheet_('recurring');
  const at = findRow_('recurring', r.id);
  if (at > 0) sh.getRange(at, 1, 1, row.length).setValues([row]);
  else sh.appendRow(row);
}

function deleteById_(key, id) {
  const at = findRow_(key, id);
  if (at > 0) sheet_(key).deleteRow(at);
}

function saveSettings_(settings) {
  const sh = sheet_('settings');
  const last = sh.getLastRow();
  const value = JSON.stringify(settings || {});
  if (last >= 2) {
    const keys = sh.getRange(2, 1, last - 1, 1).getValues();
    for (let i = 0; i < keys.length; i++) {
      if (keys[i][0] === 'appSettings') { sh.getRange(i + 2, 2).setValue(value); return; }
    }
  }
  sh.appendRow(['appSettings', value]);
}

function saveCard_(c) {
  const sh = sheet_('cards');
  const row = [c.month, c.card, c.billAmount === '' || c.billAmount == null ? '' : Number(c.billAmount),
    c.dueDate || '', c.paidDate || ''];
  const data = rows_('cards');
  for (let i = 0; i < data.length; i++) {
    if (fmtDate_(data[i][0]).slice(0, 7) === c.month && data[i][1] === c.card) {
      sh.getRange(i + 2, 1, 1, row.length).setValues([row]);
      return;
    }
  }
  sh.appendRow(row);
}

function uploadPhoto_(dataUrl) {
  // 照片欄與收據欄共用：接受圖片；收據欄另外接受 PDF（原檔上傳，不壓縮）。
  const m = /^data:(image\/[a-zA-Z0-9.+-]+|application\/pdf);base64,(.+)$/.exec(dataUrl || '');
  if (!m) throw new Error('檔案格式不正確，只接受圖片或 PDF');
  const isPdf = m[1] === 'application/pdf';
  // base64 長度約為原檔的 4/3；PDF 上限 10MB（前端也會先擋）。
  if (isPdf && m[2].length > 14 * 1024 * 1024) throw new Error('PDF 超過 10MB，請先壓縮或改用圖片');
  const ext = isPdf ? 'pdf' : (m[1] === 'image/webp' ? 'webp' : (m[1] === 'image/png' ? 'png' : 'jpg'));
  const blob = Utilities.newBlob(Utilities.base64Decode(m[2]), m[1],
    'receipt-' + Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyyMMdd-HHmmss') + '.' + ext);
  const folders = DriveApp.getFoldersByName('我的記帳收據照片');
  const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder('我的記帳收據照片');
  const file = folder.createFile(blob);
  // 讓記帳網頁能顯示縮圖／開啟 PDF：知道連結的人可檢視（連結不會公開列出）。
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  // PDF 回傳開啟原檔的連結；圖片回傳縮圖連結。
  return isPdf
    ? 'https://drive.google.com/file/d/' + file.getId() + '/view'
    : 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w1200';
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
