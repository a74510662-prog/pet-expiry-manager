/**
 * 寵物店商品效期管理 — Google 試算表雲端同步程式（Apps Script）
 * ------------------------------------------------------------------
 * 使用方式（只要做一次）：
 *  1. 開一份新的 Google 試算表 → 選單「擴充功能」→「Apps Script」
 *  2. 把這整份程式貼上（取代原本的內容），修改下面的 TOKEN 密碼後存檔
 *  3. 右上「部署」→「新增部署作業」→ 類型選「網頁應用程式」
 *     執行身分：我　／　誰可以存取：所有人 → 部署 → 授權
 *  4. 複製「網頁應用程式網址」，貼到網頁的「設定 → 雲端同步」
 *
 * 試算表會自動產生三個工作表：商品主檔（各店共用）、效期批次、下架紀錄（以「分店」欄區分，存檔時自動依分店排序）
 * 請不要手動改 id 欄，也不要更改第一列標題。
 */

const TOKEN = '請改成你自己的密碼';

const SCHEMA = 3; // 2：下架紀錄加上廠商處理欄位（處理日期、處理結果、單號、處理人）；3：可匯出成新的 Google 試算表

const SHEETS = {
  products: {
    name: '商品主檔',
    cols: ['id', '廠商', '商品名', '品號', '商品條碼', '建立日期'],
    keys: ['id', 'vendor', 'name', 'itemNo', 'barcode', 'createdAt'],
  },
  batches: {
    name: '效期批次',
    cols: ['id', '分店', '商品條碼', '商品名', '數量', '效期', '建立日期'],
    keys: ['id', 'store', 'barcode', 'name', 'qty', 'expiry', 'createdAt'],
  },
  removals: {
    name: '下架紀錄',
    cols: ['id', '分店', '下架日期', '商品條碼', '商品名', '廠商', '品號', '數量', '效期', '下架原因', '特殊原因說明', '備註', '建立日期',
           '處理日期', '處理結果', '其他原因說明', '單號', '處理人'],
    keys: ['id', 'store', 'date', 'barcode', 'name', 'vendor', 'itemNo', 'qty', 'expiry', 'reason', 'reasonDetail', 'note', 'createdAt',
           'handled', 'result', 'resultDetail', 'docNo', 'handler'],
  },
};

function doGet() {
  return ContentService.createTextOutput('寵物店效期管理 API 運作中');
}

function doPost(e) {
  let out;
  const lock = LockService.getScriptLock();
  try {
    const req = JSON.parse(e.postData.contents);
    if (req.token !== TOKEN) throw new Error('雲端密碼錯誤');
    lock.waitLock(25000);
    out = handle(req);
    out.ok = true;
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err) };
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function handle(req) {
  const store = String(req.store || '').trim();
  switch (req.action) {
    case 'ping':
      return { stores: listStores(), productCount: readT('products').length, rev: getRev(), schema: SCHEMA };
    case 'pull': {
      if (!store) throw new Error('請先設定分店名稱');
      const rev = getRev();
      if (req.rev && Number(req.rev) === rev) return { same: true, rev: rev };
      return {
        rev: rev,
        stores: listStores(),
        products: readT('products'),
        batches: readT('batches').filter(function (b) { return b.store === store; }),
        removals: readT('removals').filter(function (r) { return r.store === store; }),
      };
    }
    case 'apply':
      if (!store) throw new Error('請先設定分店名稱');
      return applyOps(store, req.ops || []);
    case 'exportSheet':
      return exportSheet(req);
    case 'deleteProduct':
      if (!store) throw new Error('請先設定分店名稱');
      return deleteProduct(store, String(req.id || ''), String(req.barcode || ''));
    default:
      throw new Error('未知的動作：' + req.action);
  }
}

/* ---------- 工作表讀寫 ---------- */
function sheetOf(t) {
  const ss = SpreadsheetApp.getActive();
  const def = SHEETS[t];
  let sh = ss.getSheetByName(def.name);
  if (!sh) {
    sh = ss.insertSheet(def.name);
    sh.getRange(1, 1, sh.getMaxRows(), def.cols.length).setNumberFormat('@');
    sh.getRange(1, 1, 1, def.cols.length).setValues([def.cols]).setFontWeight('bold');
    sh.setFrozenRows(1);
  } else if (sh.getLastColumn() < def.cols.length) {
    // 舊版工作表欄位較少：補上新欄位標題
    sh.getRange(1, 1, sh.getMaxRows(), def.cols.length).setNumberFormat('@');
    sh.getRange(1, 1, 1, def.cols.length).setValues([def.cols]).setFontWeight('bold');
  }
  return sh;
}
function fmt(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return v === null || v === undefined ? '' : String(v).trim();
}
function readT(t) {
  const sh = sheetOf(t), def = SHEETS[t];
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, def.cols.length).getValues()
    .filter(function (r) { return r[0] !== '' && r[0] !== null; })
    .map(function (r) {
      const o = {};
      def.keys.forEach(function (k, i) { o[k] = fmt(r[i]); });
      return o;
    });
}
/* 寫入前排序，讓試算表依分店整齊排列（商品主檔依廠商、商品名） */
const SORT_BY = {
  products: ['vendor', 'name', 'barcode'],
  batches: ['store', 'expiry', 'barcode'],
  removals: ['store', 'date', 'createdAt', 'barcode'],
};
function sortRows(t, rows) {
  const keys = SORT_BY[t];
  return rows.slice().sort(function (a, b) {
    for (let i = 0; i < keys.length; i++) {
      const x = String(a[keys[i]] || ''), y = String(b[keys[i]] || '');
      if (x !== y) return x < y ? -1 : 1;
    }
    return 0;
  });
}
function writeT(t, rows) {
  rows = sortRows(t, rows);
  const sh = sheetOf(t), def = SHEETS[t];
  const need = rows.length + 1;
  if (sh.getMaxRows() < need) sh.insertRowsAfter(sh.getMaxRows(), need - sh.getMaxRows());
  if (rows.length) {
    const rng = sh.getRange(2, 1, rows.length, def.cols.length);
    rng.setNumberFormat('@');
    rng.setValues(rows.map(function (o) {
      return def.keys.map(function (k) { return o[k] === null || o[k] === undefined ? '' : String(o[k]); });
    }));
  }
  const last = sh.getLastRow();
  if (last > need) sh.getRange(need + 1, 1, last - need, def.cols.length).clearContent();
}
function getRev() {
  return Number(PropertiesService.getScriptProperties().getProperty('rev') || 1);
}
function bumpRev() {
  PropertiesService.getScriptProperties().setProperty('rev', String(getRev() + 1));
}
function listStores() {
  const set = {};
  readT('batches').forEach(function (b) { if (b.store) set[b.store] = 1; });
  readT('removals').forEach(function (r) { if (r.store) set[r.store] = 1; });
  return Object.keys(set).sort();
}

/* ---------- 套用變更 ---------- */
function applyOps(store, ops) {
  const T = { products: readT('products'), batches: readT('batches'), removals: readT('removals') };
  const dirty = {};
  function nameOf(bc) {
    for (let i = 0; i < T.products.length; i++) if (T.products[i].barcode === bc) return T.products[i].name;
    return '';
  }
  ops.forEach(function (op) {
    if (op.t === 'put' && SHEETS[op.table] && op.rec && op.rec.id) {
      const t = op.table;
      const rec = Object.assign({}, op.rec);
      if (t === 'products') {
        const prev = T.products.filter(function (p) { return p.id === rec.id; })[0];
        const oldBc = prev ? prev.barcode : rec.barcode;
        // 條碼已存在（別台裝置建的）→ 更新那一筆，不重複新增
        const same = T.products.filter(function (p) { return p.barcode === rec.barcode && p.id !== rec.id; })[0];
        if (same) {
          ['vendor', 'name', 'itemNo'].forEach(function (k) { same[k] = rec[k]; });
          T.products = T.products.filter(function (p) { return p.id !== rec.id; });
        } else {
          const i = T.products.findIndex(function (x) { return x.id === rec.id; });
          if (i >= 0) T.products[i] = rec; else T.products.push(rec);
        }
        T.batches.forEach(function (b) { if (b.barcode === rec.barcode) b.name = rec.name; });
        // 各分店「待廠商處理」（尚未處理）的同商品紀錄一起更新；已處理的保留原樣
        T.removals.forEach(function (r) {
          if (r.handled || (r.barcode !== oldBc && r.barcode !== rec.barcode)) return;
          ['barcode', 'name', 'vendor', 'itemNo'].forEach(function (k) {
            if (r[k] !== (rec[k] || '')) { r[k] = rec[k] || ''; dirty.removals = 1; }
          });
        });
        dirty.products = dirty.batches = 1;
        return;
      }
      rec.store = store;
      if (t === 'batches') rec.name = nameOf(rec.barcode);
      const i = T[t].findIndex(function (x) { return x.id === rec.id; });
      if (i >= 0) { if (T[t][i].store !== store) return; T[t][i] = rec; } else T[t].push(rec);
      dirty[t] = 1;
    } else if (op.t === 'del' && SHEETS[op.table]) {
      const before = T[op.table].length;
      T[op.table] = T[op.table].filter(function (x) {
        return !(x.id === op.id && (op.table === 'products' || x.store === store));
      });
      if (T[op.table].length !== before) dirty[op.table] = 1;
    } else if (op.t === 'rebarcode' && op.from && op.to) {
      T.batches.forEach(function (b) { if (b.barcode === op.from) { b.barcode = op.to; dirty.batches = 1; } });
    } else if (op.t === 'replaceStore') {
      T.batches = T.batches.filter(function (b) { return b.store !== store; }).concat((op.batches || []).map(function (b) {
        return Object.assign({}, b, { store: store, name: nameOf(b.barcode) });
      }));
      T.removals = T.removals.filter(function (r) { return r.store !== store; }).concat((op.removals || []).map(function (r) {
        return Object.assign({}, r, { store: store });
      }));
      dirty.batches = dirty.removals = 1;
    }
  });
  Object.keys(dirty).forEach(function (t) { writeT(t, T[t]); });
  if (Object.keys(dirty).length) bumpRev();
  return { rev: getRev() };
}

function deleteProduct(store, id, barcode) {
  const batches = readT('batches');
  const others = batches.filter(function (b) { return b.barcode === barcode && b.store !== store; });
  if (others.length) {
    const names = others.map(function (b) { return b.store; }).filter(function (v, i, a) { return a.indexOf(v) === i; });
    throw new Error('其他分店（' + names.join('、') + '）還有這個商品的效期批次，不能刪除');
  }
  writeT('products', readT('products').filter(function (p) { return p.id !== id && p.barcode !== barcode; }));
  writeT('batches', batches.filter(function (b) { return !(b.barcode === barcode && b.store === store); }));
  bumpRev();
  return { rev: getRev() };
}

/* ---------- 匯出成新的 Google 試算表（建在部署者的雲端硬碟） ---------- */
function exportSheet(req) {
  const title = String(req.title || '匯出').slice(0, 100);
  const head = (req.head || []).map(String);
  const rows = (req.rows || []).map(function (r) {
    return head.map(function (_, i) { return r[i] === null || r[i] === undefined ? '' : String(r[i]); });
  });
  if (!head.length) throw new Error('沒有可匯出的欄位');
  const ss = SpreadsheetApp.create(title);
  const sh = ss.getSheets()[0];
  sh.setName(String(req.sheetName || '工作表1').slice(0, 90));
  const all = [head].concat(rows);
  if (sh.getMaxColumns() < head.length) sh.insertColumnsAfter(sh.getMaxColumns(), head.length - sh.getMaxColumns());
  const rng = sh.getRange(1, 1, all.length, head.length);
  rng.setNumberFormat('@');
  rng.setValues(all);
  sh.getRange(1, 1, 1, head.length).setFontWeight('bold').setBackground('#fde7c8');
  sh.setFrozenRows(1);
  head.forEach(function (h, i) {
    sh.setColumnWidth(i + 1, /商品名/.test(h) ? 240 : /條碼|備註|說明/.test(h) ? 150 : 100);
  });
  return { url: ss.getUrl(), id: ss.getId() };
}
