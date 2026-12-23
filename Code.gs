// 提醒與庫存同步版 — Google Apps Script 後端
// 使用前：把下面這行改成你自己設定的存取碼（建議 12 字元以上、不要用生日或手機號碼，
// 也不要跟記帳同步版用同一組），之後在庫存網頁的設定頁輸入同一組存取碼。
const ACCESS_CODE = '請改成你自己的存取碼';

const SHEETS = {
  items: { name: '物品', headers: ['id','名稱','分類','位置','圖示','備品數量','低庫存門檻','使用中數量','提醒類型','週期天數','上次處理日','下次提醒日','有效期限','開封日','開封後天數','延後至','備註','啟用','建立時間','更新時間'] },
  shopping: { name: '購物清單', headers: ['id','物品id','名稱','數量','狀態','備註','建立時間','完成時間','通路'] },
  purchases: { name: '購買紀錄', headers: ['id','物品id','名稱','日期','數量','總價','單價','通路','備註','建立時間'] },
  settings: { name: '設定', headers: ['鍵','值（JSON）'] }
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
    case 'saveItem': upsertItem_(p); return { id: p.id };
    case 'deleteItem': deleteById_('items', p.id); return { id: p.id };
    case 'saveShopping': upsertShopping_(p); return { id: p.id };
    case 'deleteShopping': deleteById_('shopping', p.id); return { id: p.id };
    case 'addPurchase': upsertPurchase_(p); return { id: p.id };
    case 'deletePurchase': deleteById_('purchases', p.id); return { id: p.id };
    case 'buyShopping': return buyShopping_(p);
    case 'saveSettings': saveSettings_(p); return { saved: true };
    default: throw new Error('未知 action：' + action);
  }
}

// 買到購物清單項目：標記完成＋寫購買紀錄＋（有對應物品時）補備品庫存，一次完成。
function buyShopping_(p) {
  if (p.shopping) upsertShopping_(p.shopping);
  if (p.purchase) upsertPurchase_(p.purchase);
  if (p.item) upsertItem_(p.item);
  return { saved: true };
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

function fmtTime_(v) {
  if (v instanceof Date) return v.toISOString();
  return v == null ? '' : String(v);
}

function loadAll_() {
  const items = rows_('items').filter(r => r[0]).map(r => ({
    id: String(r[0]), name: r[1], category: r[2], location: r[3], icon: r[4] || '📦',
    spare: Number(r[5]) || 0, threshold: r[6] === '' ? 1 : Number(r[6]) || 0,
    inUse: Number(r[7]) || 0, remindType: r[8] || 'none',
    cycleDays: Number(r[9]) || 0, lastDone: fmtDate_(r[10]), nextDue: fmtDate_(r[11]),
    expiry: fmtDate_(r[12]), openedDate: fmtDate_(r[13]), paoDays: Number(r[14]) || 0,
    snoozeUntil: fmtDate_(r[15]), note: r[16] || '',
    enabled: !(r[17] === false || String(r[17]).toLowerCase() === 'false'),
    createdAt: fmtTime_(r[18]), updatedAt: fmtTime_(r[19])
  }));
  const shopping = rows_('shopping').filter(r => r[0]).map(r => ({
    id: String(r[0]), itemId: String(r[1] || ''), name: r[2],
    qty: Number(r[3]) || 1, status: r[4] || 'todo', note: r[5] || '',
    createdAt: fmtTime_(r[6]), doneAt: fmtTime_(r[7]), store: r[8] || ''
  }));
  const purchases = rows_('purchases').filter(r => r[0]).map(r => ({
    id: String(r[0]), itemId: String(r[1] || ''), name: r[2], date: fmtDate_(r[3]),
    qty: Number(r[4]) || 1, total: Number(r[5]) || 0, unitPrice: Number(r[6]) || 0,
    store: r[7] || '', note: r[8] || '', createdAt: fmtTime_(r[9])
  }));
  let settings = {};
  rows_('settings').forEach(r => {
    if (r[0] === 'appSettings' && r[1]) { try { settings = JSON.parse(r[1]); } catch (e) {} }
  });
  return { items: items, shopping: shopping, purchases: purchases, settings: settings };
}

function findRow_(key, id) {
  const sh = sheet_(key);
  const last = sh.getLastRow();
  if (last < 2) return -1;
  const ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return -1;
}

function upsert_(key, id, row) {
  if (!id) throw new Error('缺少 id');
  const sh = sheet_(key);
  const at = findRow_(key, id);
  if (at > 0) sh.getRange(at, 1, 1, row.length).setValues([row]);
  else sh.appendRow(row);
}

function upsertItem_(r) {
  upsert_('items', r.id, [
    r.id, r.name || '', r.category || '', r.location || '', r.icon || '📦',
    Number(r.spare) || 0, r.threshold == null ? 1 : Number(r.threshold) || 0,
    Number(r.inUse) || 0, r.remindType || 'none', Number(r.cycleDays) || 0,
    r.lastDone || '', r.nextDue || '', r.expiry || '', r.openedDate || '',
    Number(r.paoDays) || 0, r.snoozeUntil || '', r.note || '',
    r.enabled !== false, r.createdAt || new Date().toISOString(),
    new Date().toISOString()
  ]);
}

function upsertShopping_(r) {
  upsert_('shopping', r.id, [
    r.id, r.itemId || '', r.name || '', Number(r.qty) || 1, r.status || 'todo',
    r.note || '', r.createdAt || new Date().toISOString(), r.doneAt || '', r.store || ''
  ]);
}

function upsertPurchase_(r) {
  const qty = Number(r.qty) || 1;
  const total = Number(r.total) || 0;
  upsert_('purchases', r.id, [
    r.id, r.itemId || '', r.name || '', r.date || '', qty, total,
    r.unitPrice != null ? Number(r.unitPrice) || 0 : (qty ? Math.round(total / qty * 100) / 100 : 0),
    r.store || '', r.note || '', r.createdAt || new Date().toISOString()
  ]);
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

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
