/**
 * 亞東醫院 禮品清單網站 — Apps Script 後端
 *
 * 資料：綁定的 Google 試算表
 *   products     商品（上架／下架、庫存怎麼算、排序…）
 *   usage        領用紀錄（誰、哪個單位、領了幾件）；剩餘數量 = 請購總數 − 領用總數
 *   purchases    請購／進貨紀錄（請購單號、數量、單價）
 *   settings     頁面文字（公告、辦法名稱…）與庫存更新時間
 *   stock_cells  （舊）Excel 總表讀回來的儲存格數字；改用領用紀錄後不再使用
 *   audit_log    操作紀錄
 * 圖片：存在 Google 雲端硬碟資料夾「亞東禮品圖片」（setup() 自動建立）
 * 網址：…/exec 首頁（公開唯讀）、…/exec?page=admin 後台（管理員密碼）、POST + EDIT_TOKEN 排程寫入
 * Script Properties：ADMIN_PASSWORD（自己設）、EDIT_TOKEN（setup() 自動產生）、IMG_FOLDER（自動）
 */

var TZ = 'Asia/Taipei';
var SESSION_HOURS = 8;

var SHEETS = {
  products: ['id', 'sort', 'name', 'spec', 'category', 'price', 'location', 'note', 'image_id',
    'stock_mode', 'stock_cell', 'stock_manual', 'stock_text', 'status', 'updated_at'],
  settings: ['key', 'value'],
  stock_cells: ['cell', 'value', 'synced_at'],
  usage: ['id', 'product_id', 'signoff_no', 'signoff_date', 'unit', 'name', 'ext', 'qty', 'taken_date', 'picked', 'cost', 'note', 'updated_at'],
  purchases: ['id', 'product_id', 'order_no', 'qty', 'unit_price', 'date', 'note', 'updated_at'],
  audit_log: ['time', 'who', 'action', 'detail']
};
// 這些欄位存成純文字；其餘（sort、price、stock_manual、qty、unit_price）存數字
var NUMERIC_COLS = { sort: true, price: true, stock_manual: true, qty: true, unit_price: true };

var DEFAULT_SETTINGS = {
  notice: '【1】因應無紙化，已將禮品清單電子化，單位請領禮品時，使用電子公文系統簽核(23_禮品請領)，並於簽呈內說明使用目的、贈禮對象、申請品項與數量，不需再填寫及列印紙本請領同意單；經院方簽核核定後，以簽呈編號至公關室領取。',
  policy_name: 'P19010-01-003 禮品管理辦法',
  policy_url: '',
  list_updated: '',
  low_stock: '10',
  category_order: '紀念禮品,紙袋包裝,伴手禮,芽芽專區'
};
var STOCK_MODES = ['ledger', 'manual', 'contact', 'excel'];   // ledger＝依領用紀錄計算；excel 是舊做法，只為相容保留

/* ---------- 第一次部署前執行一次 ---------- */
function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(SHEETS).forEach(function (name) { getSheet_(name); });
  var props = PropertiesService.getScriptProperties();
  if (!props.getProperty('EDIT_TOKEN')) {
    props.setProperty('EDIT_TOKEN', Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').slice(0, 8));
  }
  imgFolder_();
  var first = ss.getSheetByName('工作表1') || ss.getSheetByName('Sheet1');
  if (first && first.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(first);
  Logger.log('分頁與圖片資料夾建立完成。');
  Logger.log('EDIT_TOKEN（排程寫入用，存到 D:\\FEMH\\禮品清單\\tools\\edit-token.txt）：' + props.getProperty('EDIT_TOKEN'));
  if (!props.getProperty('ADMIN_PASSWORD')) Logger.log('⚠️ 還沒設定 ADMIN_PASSWORD：專案設定 → 指令碼屬性 → 新增 ADMIN_PASSWORD。');
}

/* ---------- 網頁 ---------- */
function doGet(e) {
  // 給 GitHub Pages 前台讀資料用（公開資料，和前台看到的一樣）
  if (e && e.parameter && e.parameter.action === 'shop') {
    return ContentService.createTextOutput(JSON.stringify(getShopData())).setMimeType(ContentService.MimeType.JSON);
  }
  var admin = !!(e && e.parameter && e.parameter.page === 'admin');
  return HtmlService.createHtmlOutputFromFile(admin ? 'Admin' : 'Index')
    .setTitle(admin ? '禮品清單｜後台' : '亞東醫院 禮品清單')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** 前台讀取（公開，2 分鐘快取；後台一存檔就清快取） */
function getShopData() {
  var cache = CacheService.getScriptCache();
  var hit = cache.get('shop_v1');
  if (hit) return JSON.parse(hit);
  var out = buildShop_();
  try { cache.put('shop_v1', JSON.stringify(out), 120); } catch (err) { /* 太大就不快取 */ }
  return out;
}

function buildShop_() {
  var st = readSettings_();
  var ctx = ctx_();
  var low = toInt_(st.low_stock, 10);
  var list = readProducts_().filter(function (p) { return p.status === 'on'; })
    .map(function (p) { return publicProduct_(p, ctx, low); });
  list = orderProducts_(list, st.category_order);
  var cats = categoryList_(st.category_order, list);
  return {
    products: list, categories: cats,
    settings: { notice: st.notice, policy_name: st.policy_name, policy_url: st.policy_url, list_updated: st.list_updated },
    stockSyncedAt: st.stock_synced_at || '',
    adminUrl: ScriptApp.getService().getUrl() + '?page=admin',
    generatedAt: now_()
  };
}

/* ---------- 純函式（本機預覽也會直接執行這幾個） ---------- */
function imageUrl_(id) { return id ? 'https://drive.google.com/thumbnail?id=' + id + '&sz=w1000' : ''; }

function publicProduct_(p, ctx, low) {
  return {
    id: p.id, name: p.name, spec: p.spec, category: p.category, price: p.price,
    location: p.location, note: p.note, image: p.image_url || imageUrl_(p.image_id),
    stock: computeStock_(p, ctx, low)
  };
}

/** 分類順序字串（逗號、頓號都可）→ 陣列 */
function parseOrder_(s) {
  return String(s || '').split(/[,，、\n]/).map(function (x) { return x.trim(); }).filter(function (x) { return x; });
}

/** 前台排序：缺貨的排最後；其餘依「分類順序」，同分類內依後台排序。沒列在順序裡的分類排在已列出的後面 */
function orderProducts_(list, order) {
  var ord = parseOrder_(order);
  var rank = function (p) { var i = ord.indexOf(p.category); return i < 0 ? ord.length : i; };
  return list.map(function (p, i) { return { p: p, i: i }; }).sort(function (a, b) {
    var oa = a.p.stock && a.p.stock.level === 'out' ? 1 : 0, ob = b.p.stock && b.p.stock.level === 'out' ? 1 : 0;
    if (oa !== ob) return oa - ob;
    var ra = rank(a.p), rb = rank(b.p);
    if (ra !== rb) return ra - rb;
    return a.i - b.i;
  }).map(function (x) { return x.p; });
}

/** 分類按鈕的順序：先照「分類順序」，其餘新分類接在後面；只列出有商品的分類 */
function categoryList_(order, list) {
  var have = {};
  list.forEach(function (p) { if (p.category) have[p.category] = true; });
  var out = [];
  parseOrder_(order).forEach(function (c) { if (have[c] && out.indexOf(c) < 0) out.push(c); });
  list.forEach(function (p) { if (p.category && out.indexOf(p.category) < 0) out.push(p.category); });
  return out;
}

/** 各商品的請購總數、領用總數（沒有請購紀錄的商品不會出現在 bought 裡） */
function sumQty_(rows) {
  var m = {};
  rows.forEach(function (r) { var id = String(r.product_id); m[id] = (m[id] || 0) + (Number(r.qty) || 0); });
  return m;
}

/** 算出前台要顯示的庫存：qty（有數字）、text（文字，例如「請洽轉角咖啡」）、unknown（還算不出來）。
 *  ctx = { bought: {商品id: 請購總數}, used: {商品id: 領用總數}, cells: {舊的 Excel 儲存格} } */
function computeStock_(p, ctx, low) {
  var mode = p.stock_mode || 'ledger';
  ctx = ctx || {};
  if (mode === 'contact') return { kind: 'text', text: p.stock_text || '請洽窗口', level: 'contact' };
  var raw;
  if (mode === 'ledger') {
    var b = (ctx.bought || {})[p.id];
    raw = b === undefined ? '' : b - ((ctx.used || {})[p.id] || 0);
  } else if (mode === 'manual') raw = p.stock_manual;
  else raw = (ctx.cells || {})[String(p.stock_cell || '').toUpperCase()];
  if (raw === undefined || raw === null || String(raw).trim() === '') return { kind: 'unknown', text: '庫存確認中', level: 'contact' };
  var s = String(raw).replace(/,/g, '').trim();
  if (/^-?\d+(\.\d+)?$/.test(s)) {
    var n = Math.max(0, Math.floor(Number(s)));
    return { kind: 'qty', qty: n, level: n <= 0 ? 'out' : (n <= low ? 'low' : 'ok') };
  }
  if (s === '-') return { kind: 'unknown', text: '庫存確認中', level: 'contact' };
  return { kind: 'text', text: s.slice(0, 40), level: 'contact' };
}

/** 驗證並整理後台送來的商品資料，回傳乾淨的物件 */
function normalizeProduct_(rec) {
  rec = rec || {};
  var name = String(rec.name || '').trim();
  if (!name) throw new Error('商品名稱不能空白');
  var mode = rec.stock_mode || 'ledger';
  if (STOCK_MODES.indexOf(mode) < 0) throw new Error('庫存方式不正確');
  var clean = {
    id: String(rec.id || ''), name: name.slice(0, 80), spec: String(rec.spec || '').trim().slice(0, 120),
    category: String(rec.category || '').trim().slice(0, 20), location: String(rec.location || '').trim().slice(0, 40),
    note: String(rec.note || '').trim().slice(0, 1200), stock_mode: mode, stock_cell: '', stock_manual: '', stock_text: '',
    status: rec.status === 'off' ? 'off' : 'on'
  };
  var price = String(rec.price === undefined || rec.price === null ? '' : rec.price).replace(/[,元\s]/g, '');
  if (price === '') clean.price = '';
  else if (/^\d+(\.\d+)?$/.test(price)) clean.price = Number(price);
  else throw new Error('市價請輸入數字，例如 98');
  if (mode === 'ledger') {
    /* 剩餘數量由「領用狀況」的請購與領用紀錄自動計算，這裡不用填 */
  } else if (mode === 'excel') {
    var cell = String(rec.stock_cell || '').trim().toUpperCase();
    if (!/^[A-Z]{1,2}[0-9]{1,4}$/.test(cell)) throw new Error('Excel 儲存格請輸入像 E5 這樣的格式');
    clean.stock_cell = cell;
  } else if (mode === 'manual') {
    var m = String(rec.stock_manual === undefined || rec.stock_manual === null ? '' : rec.stock_manual).replace(/,/g, '').trim();
    if (!/^\d+$/.test(m)) throw new Error('手動庫存請輸入 0 以上的整數');
    clean.stock_manual = Number(m);
  } else {
    clean.stock_text = String(rec.stock_text || '').trim().slice(0, 40);
    if (!clean.stock_text) throw new Error('請填寫要顯示的文字，例如「請洽轉角咖啡」');
  }
  return clean;
}

/** 領用紀錄驗證。lenient＝匯入歷史資料用，缺單位／日期格式不對不擋 */
function normalizeUsage_(rec, lenient) {
  rec = rec || {};
  var str = function (v, n) { return String(v === undefined || v === null ? '' : v).trim().slice(0, n); };
  var date = function (v, label, required) {
    v = str(v, 10);
    if (!v) { if (required && !lenient) throw new Error(label + '請填寫'); return ''; }
    if (!/^\d{4}-\d{2}-\d{2}$/.test(v)) { if (lenient) return ''; throw new Error(label + '格式要是 2026-12-16'); }
    return v;
  };
  var qty = String(rec.qty === undefined || rec.qty === null ? '' : rec.qty).replace(/,/g, '').trim();
  if (!/^\d+$/.test(qty) || Number(qty) < 1) throw new Error('數量請輸入 1 以上的整數');
  var out = {
    id: str(rec.id, 40), product_id: str(rec.product_id, 40), signoff_no: str(rec.signoff_no, 30), signoff_date: date(rec.signoff_date, '簽呈日期', false),
    unit: str(rec.unit, 40), name: str(rec.name, 20), ext: str(rec.ext, 12), qty: Number(qty), taken_date: date(rec.taken_date, '領用日期', false),
    picked: '', cost: str(rec.cost, 60), note: str(rec.note, 200)
  };
  out.picked = out.taken_date ? 'Y' : '';   // 有領用日期就代表已經領走了
  if (!out.product_id) throw new Error('請選擇品項');
  if (!out.unit && !lenient) throw new Error('領用單位請填寫');
  return out;
}

/** 請購／進貨紀錄驗證 */
function normalizePurchase_(rec, lenient) {
  rec = rec || {};
  var str = function (v, n) { return String(v === undefined || v === null ? '' : v).trim().slice(0, n); };
  var qty = String(rec.qty === undefined || rec.qty === null ? '' : rec.qty).replace(/,/g, '').trim();
  if (!/^\d+$/.test(qty) || Number(qty) < 1) throw new Error('數量請輸入 1 以上的整數');
  var price = String(rec.unit_price === undefined || rec.unit_price === null ? '' : rec.unit_price).replace(/[,元\s]/g, '');
  if (price !== '' && !/^\d+(\.\d+)?$/.test(price)) { if (lenient) price = ''; else throw new Error('單價請輸入數字'); }
  var date = str(rec.date, 10);
  if (date && !/^\d{4}-\d{2}-\d{2}$/.test(date)) { if (lenient) date = ''; else throw new Error('日期格式要是 2026-12-16'); }
  var out = { id: str(rec.id, 40), product_id: str(rec.product_id, 40), order_no: str(rec.order_no, 30), qty: Number(qty), unit_price: price === '' ? '' : Number(price), date: date, note: str(rec.note, 100) };
  if (!out.product_id) throw new Error('請選擇品項');
  return out;
}

function normalizeSettings_(s) {
  s = s || {};
  var out = {};
  out.notice = String(s.notice || '').trim().slice(0, 1500);
  out.policy_name = String(s.policy_name || '').trim().slice(0, 60);
  out.policy_url = String(s.policy_url || '').trim();
  if (out.policy_url && !/^https?:\/\//.test(out.policy_url)) throw new Error('辦法連結要是 http:// 或 https:// 開頭，沒有的話請留空');
  out.list_updated = String(s.list_updated || '').trim().slice(0, 30);
  var low = String(s.low_stock === undefined ? '10' : s.low_stock).trim();
  if (!/^\d{1,4}$/.test(low)) throw new Error('「庫存偏低」請輸入 0 以上的整數');
  out.low_stock = low;
  out.category_order = parseOrder_(s.category_order).join(',').slice(0, 200);
  return out;
}

/* ---------- 後台（google.script.run） ---------- */
function adminLogin(password) {
  var props = PropertiesService.getScriptProperties();
  var pw = props.getProperty('ADMIN_PASSWORD'), cpw = props.getProperty('COST_PASSWORD');
  if (!pw) throw new Error('管理員密碼還沒設定（Script Properties 的 ADMIN_PASSWORD）');
  Utilities.sleep(300);
  var input = String(password || '');
  // admin＝完整後台；cost＝資材人員，只能填「資材攤提成本」（密碼放在 COST_PASSWORD，和管理員密碼分開設定）
  var role = input === pw ? 'admin' : ((cpw && input === cpw) ? 'cost' : '');
  if (!role) { log_('admin', '登入失敗', ''); throw new Error('密碼不正確'); }
  var token = signSession_(Date.now() + SESSION_HOURS * 3600 * 1000, role);   // 有簽章的憑證，不存在暫存裡（暫存最長只能撐 6 小時）
  log_(role === 'admin' ? 'admin' : 'cost', '登入', '');
  return { session: token, hours: SESSION_HOURS, role: role };
}

function adminGetData(session) {
  requireSession_(session);
  return buildAdmin_();
}

/* ---- 資材人員（只能填「資材攤提成本」）---- */
function costGetData(session) {
  requireAnyRole_(session);
  var products = readProducts_().map(function (p) { return { id: p.id, name: p.name, category: p.category }; });
  // 和後台「領用狀況」看到的欄位一樣（含姓名、分機）；但沒有庫存、請購資料，也只能改「資材攤提成本」
  var usage = readAll_('usage').map(function (u) {
    return { id: String(u.id), product_id: String(u.product_id), taken_date: u.taken_date, signoff_no: u.signoff_no, signoff_date: u.signoff_date, unit: u.unit, name: u.name, ext: u.ext, qty: Number(u.qty) || 0, cost: u.cost, note: u.note };
  }).sort(function (a, b) {
    var ka = String(a.taken_date || a.signoff_date || ''), kb = String(b.taken_date || b.signoff_date || '');
    return ka < kb ? 1 : (ka > kb ? -1 : (a.id < b.id ? 1 : -1));
  });
  return JSON.stringify({ products: products, usage: usage, category_order: readSettings_().category_order || '', now: now_() });
}

function costSaveCost(session, id, cost) {
  var role = requireAnyRole_(session);
  return withLock_(function () {
    var hit = null;
    readAll_('usage').forEach(function (u) { if (String(u.id) === String(id)) hit = u; });
    if (!hit) throw new Error('找不到這筆領用紀錄，可能已被刪除');
    hit.cost = String(cost === undefined || cost === null ? '' : cost).trim().slice(0, 60);
    hit.updated_at = now_();
    upsertRow_('usage', 'id', hit);   // 只動「資材攤提成本」與更新時間；其他欄位原封不動
    log_(role === 'admin' ? 'admin' : 'cost', '填寫資材攤提', findNameSafe_(hit.product_id) + '｜簽呈 ' + (hit.signoff_no || '—') + '｜' + (hit.cost || '（清空）'));
    return { id: String(id), cost: hit.cost };
  });
}

function buildAdmin_() {
  var st = readSettings_();
  var ctx = ctx_();
  var low = toInt_(st.low_stock, 10);
  var products = readProducts_().map(function (p) {
    p.image_url = imageUrl_(p.image_id);
    p.stock = computeStock_(p, ctx, low);
    p.bought = ctx.bought[p.id] === undefined ? null : ctx.bought[p.id];
    p.used = ctx.used[p.id] || 0;
    p.remaining = p.bought === null ? null : p.bought - p.used;
    return p;
  });
  var usage = readAll_('usage').sort(function (a, b) {
    var ka = String(a.taken_date || a.signoff_date || ''), kb = String(b.taken_date || b.signoff_date || '');
    return ka < kb ? 1 : (ka > kb ? -1 : (String(a.id) < String(b.id) ? 1 : -1));
  });
  usage.forEach(function (u) { u.picked = u.taken_date ? 'Y' : ''; });   // 有領用日期就代表已領取（舊資料也一併校正顯示）
  var purchases = readAll_('purchases');
  return JSON.stringify({
    products: products, settings: st, usage: usage, purchases: purchases, log: readAll_('audit_log').slice(-200).reverse(),
    appUrl: ScriptApp.getService().getUrl(), now: now_()
  });
}

/** 計算庫存要用的資料：請購總數、領用總數（以及舊的 Excel 儲存格） */
function ctx_() {
  return { cells: cellMap_(), bought: sumQty_(readAll_('purchases')), used: sumQty_(readAll_('usage')) };
}

/** 領用或請購有變動時，更新「庫存更新時間」（前台頁首與頁尾會顯示） */
function touchStock_() { upsertRow_('settings', 'key', { key: 'stock_synced_at', value: now_() }); }

function adminSaveProduct(session, rec, image) {
  requireSession_(session);
  return withLock_(function () {
    var clean = normalizeProduct_(rec);
    var all = readProducts_();
    var old = null;
    if (clean.id) all.forEach(function (p) { if (p.id === clean.id) old = p; });
    if (clean.id && !old) throw new Error('找不到這個商品，可能已被刪除');
    if (!old) {
      clean.id = 'g' + new Date().getTime();
      clean.sort = all.length ? Math.max.apply(null, all.map(function (p) { return Number(p.sort) || 0; })) + 1 : 1;
      clean.image_id = '';
    } else {
      clean.sort = old.sort; clean.image_id = old.image_id;
    }
    if (rec.remove_image && clean.image_id) { trashFile_(clean.image_id); clean.image_id = ''; }
    if (image && image.data) {
      var newId = saveImage_(image.data, image.mime, clean.name);
      if (clean.image_id) trashFile_(clean.image_id);
      clean.image_id = newId;
    }
    clean.updated_at = now_();
    upsertRow_('products', 'id', clean);
    log_('admin', old ? '修改商品' : '新增商品', clean.name + '（' + (clean.status === 'on' ? '上架' : '下架') + '）');
    clearCache_();
    return buildAdmin_();
  });
}

function adminSetStatus(session, id, status) {
  requireSession_(session);
  return withLock_(function () {
    var p = findProduct_(id);
    p.status = status === 'on' ? 'on' : 'off';
    p.updated_at = now_();
    upsertRow_('products', 'id', p);
    log_('admin', p.status === 'on' ? '上架' : '下架', p.name);
    clearCache_();
    return buildAdmin_();
  });
}

function adminMove(session, id, dir) {
  requireSession_(session);
  return withLock_(function () {
    var all = readProducts_();
    var i = -1;
    all.forEach(function (p, k) { if (p.id === id) i = k; });
    if (i < 0) throw new Error('找不到這個商品');
    var j = dir === 'up' ? i - 1 : i + 1;
    if (j < 0 || j >= all.length) return buildAdmin_();
    var t = all[i]; all[i] = all[j]; all[j] = t;
    all.forEach(function (p, k) { p.sort = k + 1; upsertRow_('products', 'id', p); });
    clearCache_();
    return buildAdmin_();
  });
}

/** 互換兩個商品的前台順序（後台依分類分區顯示，所以要能指定「和誰交換」） */
function adminSwap(session, idA, idB) {
  requireSession_(session);
  return withLock_(function () {
    var a = findProduct_(idA), b = findProduct_(idB);
    var t = a.sort; a.sort = b.sort; b.sort = t;
    upsertRow_('products', 'id', a); upsertRow_('products', 'id', b);
    clearCache_();
    return buildAdmin_();
  });
}

function adminDeleteProduct(session, id) {
  requireSession_(session);
  return withLock_(function () {
    var p = findProduct_(id);
    var hasRec = readAll_('usage').concat(readAll_('purchases')).some(function (r) { return String(r.product_id) === p.id; });
    if (hasRec) throw new Error('「' + p.name + '」已有領用或請購紀錄，不能刪除（會遺失紀錄）。要讓它從前台消失，請改用「下架」。');
    if (p.image_id) trashFile_(p.image_id);
    deleteRow_('products', 'id', id);
    log_('admin', '刪除商品', p.name);
    clearCache_();
    return buildAdmin_();
  });
}

/* ---- 領用紀錄 ---- */
function adminSaveUsage(session, rec) {
  requireSession_(session);
  return withLock_(function () {
    var clean = normalizeUsage_(rec);
    var p = findProduct_(clean.product_id);
    var ctx = ctx_();
    var old = null;
    if (clean.id) readAll_('usage').forEach(function (u) { if (String(u.id) === clean.id) old = u; });
    if (clean.id && !old) throw new Error('找不到這筆領用紀錄，可能已被刪除');
    var bought = ctx.bought[p.id], used = ctx.used[p.id] || 0;
    if (old && String(old.product_id) === p.id) used -= Number(old.qty) || 0;
    if (p.stock_mode === 'ledger' && bought !== undefined && clean.qty > bought - used) {
      throw new Error('數量超過剩餘：「' + p.name + '」目前只剩 ' + Math.max(0, bought - used) + ' 件。如果是新進貨，請先到「請購紀錄」登記。');
    }
    if (!clean.id) clean.id = 'u' + new Date().getTime() + Math.floor(Math.random() * 1000);
    clean.updated_at = now_();
    upsertRow_('usage', 'id', clean);
    touchStock_();
    log_('admin', old ? '修改領用' : '新增領用', p.name + ' × ' + clean.qty + '（' + clean.unit + (clean.name ? '／' + clean.name : '') + '）');
    clearCache_();
    return buildAdmin_();
  });
}

function adminDeleteUsage(session, id) {
  requireSession_(session);
  return withLock_(function () {
    var hit = null;
    readAll_('usage').forEach(function (u) { if (String(u.id) === String(id)) hit = u; });
    if (!hit) throw new Error('找不到這筆領用紀錄，可能已被刪除');
    deleteRow_('usage', 'id', id);
    touchStock_();
    log_('admin', '刪除領用', findNameSafe_(hit.product_id) + ' × ' + hit.qty + '（' + hit.unit + '）');
    clearCache_();
    return buildAdmin_();
  });
}

/** 在表格上直接勾「已領取」或改領用日期：只動領用日期，其他欄位原封不動（不影響庫存數量） */
function adminSetTaken(session, id, date) {
  requireSession_(session);
  return withLock_(function () {
    var d = String(date === undefined || date === null ? '' : date).trim();
    if (d && !/^\d{4}-\d{2}-\d{2}$/.test(d)) throw new Error('領用日期格式要是 2026-12-17');
    var hit = null;
    readAll_('usage').forEach(function (u) { if (String(u.id) === String(id)) hit = u; });
    if (!hit) throw new Error('找不到這筆領用紀錄，可能已被刪除');
    var was = String(hit.taken_date || '');
    hit.taken_date = d; hit.picked = d ? 'Y' : ''; hit.updated_at = now_();
    upsertRow_('usage', 'id', hit);
    log_('admin', !d ? '改回未領取' : (was ? '修改領用日期' : '標記已領取'), findNameSafe_(hit.product_id) + '｜簽呈 ' + (hit.signoff_no || '—') + '｜' + (hit.unit || '') + (d ? '｜' + d : ''));
    return buildAdmin_();
  });
}

/* ---- 請購／進貨紀錄 ---- */
function adminSavePurchase(session, rec) {
  requireSession_(session);
  return withLock_(function () {
    var clean = normalizePurchase_(rec);
    var p = findProduct_(clean.product_id);
    var ctx = ctx_();
    var old = null;
    if (clean.id) readAll_('purchases').forEach(function (r) { if (String(r.id) === clean.id) old = r; });
    if (clean.id && !old) throw new Error('找不到這筆請購紀錄，可能已被刪除');
    var bought = (ctx.bought[p.id] || 0) - (old && String(old.product_id) === p.id ? Number(old.qty) || 0 : 0) + clean.qty;
    if (bought < (ctx.used[p.id] || 0)) throw new Error('改完請購總數（' + bought + '）會比已領用（' + (ctx.used[p.id] || 0) + '）少，請先檢查領用紀錄。');
    if (!clean.id) clean.id = 'p' + new Date().getTime() + Math.floor(Math.random() * 1000);
    clean.updated_at = now_();
    upsertRow_('purchases', 'id', clean);
    touchStock_();
    log_('admin', old ? '修改請購' : '新增請購', p.name + ' + ' + clean.qty + (clean.order_no ? '（' + clean.order_no + '）' : ''));
    clearCache_();
    return buildAdmin_();
  });
}

function adminDeletePurchase(session, id) {
  requireSession_(session);
  return withLock_(function () {
    var hit = null;
    readAll_('purchases').forEach(function (r) { if (String(r.id) === String(id)) hit = r; });
    if (!hit) throw new Error('找不到這筆請購紀錄，可能已被刪除');
    var ctx = ctx_(), pid = String(hit.product_id);
    var bought = (ctx.bought[pid] || 0) - (Number(hit.qty) || 0);
    if (bought < (ctx.used[pid] || 0)) throw new Error('刪除後請購總數（' + bought + '）會比已領用（' + (ctx.used[pid] || 0) + '）少，不能刪。');
    deleteRow_('purchases', 'id', id);
    touchStock_();
    log_('admin', '刪除請購', findNameSafe_(pid) + ' − ' + hit.qty);
    clearCache_();
    return buildAdmin_();
  });
}

function findNameSafe_(id) { try { return findProduct_(id).name; } catch (e) { return String(id); } }

function adminSaveSettings(session, s) {
  requireSession_(session);
  return withLock_(function () {
    var clean = normalizeSettings_(s);
    Object.keys(clean).forEach(function (k) { upsertRow_('settings', 'key', { key: k, value: clean[k] }); });
    log_('admin', '修改頁面設定', '');
    clearCache_();
    return buildAdmin_();
  });
}

/* ---------- 排程寫入（POST + EDIT_TOKEN） ---------- */
function doPost(e) {
  try {
    var b = JSON.parse(e.postData.contents);
    if (b && b.rpc) return json_(rpc_(b));   // 放在 GitHub Pages 的後台網頁呼叫這裡；每個功能自己會驗證登入憑證
    var tok = PropertiesService.getScriptProperties().getProperty('EDIT_TOKEN');
    if (!tok || b.token !== tok) return json_({ ok: false, error: 'unauthorized' });
    return json_(withLock_(function () { return handlePost_(b); }));
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

/** 給 GitHub Pages 上的後台用：只能呼叫下面列出的功能，不在名單裡的一律拒絕。
 *  登入與否由各功能自己檢查（adminLogin 驗密碼，其餘驗登入憑證），這裡不放行任何未驗證的操作。 */
function rpc_(b) {
  var allowed = {
    adminLogin: adminLogin, adminGetData: adminGetData, costGetData: costGetData, costSaveCost: costSaveCost,
    adminSaveProduct: adminSaveProduct, adminSetStatus: adminSetStatus, adminMove: adminMove, adminSwap: adminSwap,
    adminDeleteProduct: adminDeleteProduct, adminSaveUsage: adminSaveUsage, adminDeleteUsage: adminDeleteUsage,
    adminSetTaken: adminSetTaken, adminSavePurchase: adminSavePurchase, adminDeletePurchase: adminDeletePurchase,
    adminSaveSettings: adminSaveSettings
  };
  var fn = Object.prototype.hasOwnProperty.call(allowed, b.rpc) ? allowed[b.rpc] : null;
  if (!fn) return { ok: false, error: '不認得的功能' };
  try {
    return { ok: true, result: fn.apply(null, Array.isArray(b.args) ? b.args : []) };
  } catch (err) {
    return { ok: false, error: String(err && err.message || err) };
  }
}

function handlePost_(b) {
  if (b.action === 'ping') {
    var st = readSettings_();
    return { ok: true, sheets: Object.keys(SHEETS), products: readAll_('products').length, usage: readAll_('usage').length, purchases: readAll_('purchases').length, stock_synced_at: st.stock_synced_at || '' };
  }
  if (b.action === 'syncStock') {
    var cells = b.cells || {};
    var before = cellMap_();
    var stamp = now_();
    var rows = Object.keys(cells).map(function (k) { return { cell: String(k).toUpperCase(), value: String(cells[k]), synced_at: stamp }; });
    replaceRows_('stock_cells', rows);
    upsertRow_('settings', 'key', { key: 'stock_synced_at', value: stamp });
    upsertRow_('settings', 'key', { key: 'stock_file_time', value: String(b.file_time || '') });
    var changes = [];
    rows.forEach(function (r) { if (before[r.cell] !== undefined && String(before[r.cell]) !== r.value) changes.push(r.cell + ' ' + before[r.cell] + '→' + r.value); });
    if (changes.length) log_('sync', '庫存有變動', changes.slice(0, 8).join('、') + (changes.length > 8 ? '…' : ''));
    clearCache_();
    return { ok: true, result: rows.length + ' 格' + (changes.length ? '，' + changes.length + ' 格有變動' : '，沒有變動') };
  }
  if (b.action === 'seedProducts') {
    var existing = readAll_('products').length;
    if (existing && !b.force) return { ok: true, result: 'skipped（已有 ' + existing + ' 筆商品，要重灌請加 --force）' };
    if (existing) replaceRows_('products', []);
    (b.products || []).forEach(function (p, i) {
      var c = normalizeProduct_(p);
      c.id = String(p.id || ('g' + (new Date().getTime() + i))); c.sort = i + 1; c.image_id = ''; c.updated_at = now_();
      upsertRow_('products', 'id', c);
    });
    Object.keys(b.settings || {}).forEach(function (k) {
      if (DEFAULT_SETTINGS.hasOwnProperty(k)) upsertRow_('settings', 'key', { key: k, value: String(b.settings[k]) });
    });
    log_('seed', '匯入商品', (b.products || []).length + ' 筆');
    clearCache_();
    return { ok: true, result: (b.products || []).length + ' 筆商品' };
  }
  if (b.action === 'uploadImage') {
    var p = findProduct_(b.id);
    var newId = saveImage_(b.data, b.mime, p.name);
    if (p.image_id) trashFile_(p.image_id);
    p.image_id = newId; p.updated_at = now_();
    upsertRow_('products', 'id', p);
    clearCache_();
    return { ok: true, result: p.name };
  }
  if (b.action === 'renameCategory') {
    var n = 0;
    readProducts_().forEach(function (p) {
      if (p.category === b.from) { p.category = String(b.to).slice(0, 20); p.updated_at = now_(); upsertRow_('products', 'id', p); n++; }
    });
    if (n) { log_('admin', '分類改名', b.from + ' → ' + b.to + '（' + n + ' 項）'); clearCache_(); }
    return { ok: true, result: n + ' 項商品' };
  }
  if (b.action === 'upsertProducts') {
    var all = readProducts_(), made = 0, updated = 0;
    (b.products || []).forEach(function (rec) {
      var clean = normalizeProduct_(rec);
      var old = null;
      all.forEach(function (x) { if (x.id === clean.id) old = x; });
      if (old) { clean.sort = old.sort; clean.image_id = old.image_id; updated++; }
      else { clean.sort = all.length ? Math.max.apply(null, all.map(function (x) { return Number(x.sort) || 0; })) + 1 : 1; clean.image_id = ''; all.push(clean); made++; }
      clean.updated_at = now_();
      upsertRow_('products', 'id', clean);
    });
    log_('import', '新增／更新商品', made + ' 項新增、' + updated + ' 項更新');
    clearCache_();
    return { ok: true, result: made + ' 項新增、' + updated + ' 項更新' };
  }
  if (b.action === 'importLedger') {
    /* 一次匯入歷史領用與請購紀錄；replace_ids 內的商品，原有紀錄會先清掉再匯入（可重複執行） */
    var ids = {};
    (b.replace_ids || []).forEach(function (x) { ids[String(x)] = true; });
    var stamp2 = now_(), seq = 0, base = new Date().getTime();
    var keepU = readAll_('usage').filter(function (r) { return !ids[String(r.product_id)]; });
    var keepP = readAll_('purchases').filter(function (r) { return !ids[String(r.product_id)]; });
    var newU = (b.usage || []).map(function (r) { var c2 = normalizeUsage_(r, true); c2.id = 'h' + base + '-' + (seq++); c2.updated_at = stamp2; return c2; });
    var newP = (b.purchases || []).map(function (r) { var c3 = normalizePurchase_(r, true); c3.id = 'h' + base + '-' + (seq++); c3.updated_at = stamp2; return c3; });
    replaceRows_('usage', keepU.concat(newU));
    replaceRows_('purchases', keepP.concat(newP));
    (b.ledger_products || []).forEach(function (id) {
      var pr = findProduct_(id);
      pr.stock_mode = 'ledger'; pr.stock_cell = ''; pr.stock_manual = ''; pr.stock_text = ''; pr.updated_at = stamp2;
      upsertRow_('products', 'id', pr);
    });
    touchStock_();
    log_('import', '匯入領用／請購紀錄', newU.length + ' 筆領用、' + newP.length + ' 筆請購');
    clearCache_();
    return { ok: true, result: newU.length + ' 筆領用、' + newP.length + ' 筆請購' };
  }
  throw new Error('不認得的動作：' + b.action);
}

/* ---------- 圖片（Google 雲端硬碟） ---------- */
function imgFolder_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('IMG_FOLDER');
  if (id) { try { return DriveApp.getFolderById(id); } catch (err) { /* 被刪了就重建 */ } }
  var f = DriveApp.createFolder('亞東禮品圖片');
  props.setProperty('IMG_FOLDER', f.getId());
  return f;
}

function saveImage_(b64, mime, name) {
  mime = String(mime || 'image/jpeg');
  if (['image/jpeg', 'image/png', 'image/webp'].indexOf(mime) < 0) throw new Error('圖片只能是 JPG／PNG／WebP');
  var bytes = Utilities.base64Decode(String(b64 || ''));
  if (!bytes.length) throw new Error('圖片是空的');
  if (bytes.length > 3 * 1024 * 1024) throw new Error('圖片太大（上限 3 MB）');
  var ext = mime === 'image/png' ? '.png' : (mime === 'image/webp' ? '.webp' : '.jpg');
  var blob = Utilities.newBlob(bytes, mime, String(name || 'gift').replace(/[\\\/:*?"<>|]/g, '') + ext);
  var f = imgFolder_().createFile(blob);
  f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return f.getId();
}

function trashFile_(id) { try { DriveApp.getFileById(id).setTrashed(true); } catch (err) { /* 檔案已不在就算了 */ } }

/* ---------- 試算表讀寫 ---------- */
function getSheet_(name) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(name);
  var cols = SHEETS[name];
  if (!sh) {
    try { sh = ss.insertSheet(name); } catch (err) { sh = ss.getSheetByName(name); if (sh) return sh; throw err; }
    sh.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight('bold').setBackground('#E8F7DC');
    sh.setFrozenRows(1);
    cols.forEach(function (c, i) {
      if (!NUMERIC_COLS[c]) sh.getRange(2, i + 1, sh.getMaxRows() - 1, 1).setNumberFormat('@');
    });
  }
  return sh;
}

function header_(sh) { return sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0]; }

function readAll_(name) {
  var sh = getSheet_(name), last = sh.getLastRow();
  if (last < 2) return [];
  var hdr = header_(sh);
  return sh.getRange(2, 1, last - 1, hdr.length).getValues().map(function (r) {
    var o = {};
    hdr.forEach(function (h, i) {
      var v = r[i];
      if (v instanceof Date) v = Utilities.formatDate(v, TZ, 'yyyy-MM-dd HH:mm:ss');
      o[h] = v;
    });
    return o;
  });
}

function readProducts_() {
  return readAll_('products').map(function (p) {
    p.sort = Number(p.sort) || 0;
    p.price = (p.price === '' || p.price === null) ? null : Number(p.price);
    p.stock_manual = (p.stock_manual === '' || p.stock_manual === null) ? '' : Number(p.stock_manual);
    p.id = String(p.id);
    return p;
  }).sort(function (a, b) { return a.sort - b.sort; });
}

function findProduct_(id) {
  var hit = null;
  readProducts_().forEach(function (p) { if (p.id === String(id)) hit = p; });
  if (!hit) throw new Error('找不到這個商品，可能已被刪除');
  return hit;
}

function readSettings_() {
  var out = {};
  Object.keys(DEFAULT_SETTINGS).forEach(function (k) { out[k] = DEFAULT_SETTINGS[k]; });
  readAll_('settings').forEach(function (r) { out[String(r.key)] = String(r.value); });
  return out;
}

function cellMap_() {
  var m = {};
  readAll_('stock_cells').forEach(function (r) { m[String(r.cell).toUpperCase()] = r.value; });
  return m;
}

function rowFor_(name, obj) {
  return SHEETS[name].map(function (c) {
    var v = obj[c];
    if (v === undefined || v === null) return '';
    return v;
  });
}

function upsertRow_(name, key, obj) {
  var sh = getSheet_(name), cols = SHEETS[name], last = sh.getLastRow();
  var ki = cols.indexOf(key);
  var row = rowFor_(name, obj);
  if (last >= 2) {
    var keys = sh.getRange(2, ki + 1, last - 1, 1).getValues();
    for (var i = 0; i < keys.length; i++) {
      if (String(keys[i][0]) === String(obj[key])) { sh.getRange(i + 2, 1, 1, cols.length).setValues([row]); return; }
    }
  }
  sh.getRange(last + 1, 1, 1, cols.length).setValues([row]);
}

function deleteRow_(name, key, value) {
  var sh = getSheet_(name), last = sh.getLastRow(), ki = SHEETS[name].indexOf(key);
  if (last < 2) return;
  var keys = sh.getRange(2, ki + 1, last - 1, 1).getValues();
  for (var i = keys.length - 1; i >= 0; i--) if (String(keys[i][0]) === String(value)) sh.deleteRow(i + 2);
}

function replaceRows_(name, rows) {
  var sh = getSheet_(name), cols = SHEETS[name], last = sh.getLastRow();
  if (last >= 2) sh.getRange(2, 1, last - 1, cols.length).clearContent();
  if (rows.length) {
    if (sh.getMaxRows() < rows.length + 1) sh.insertRowsAfter(sh.getMaxRows(), rows.length + 1 - sh.getMaxRows());
    sh.getRange(2, 1, rows.length, cols.length).setValues(rows.map(function (r) { return rowFor_(name, r); }));
  }
}

/* ---------- 小工具 ---------- */
function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try { return fn(); } finally { lock.releaseLock(); }
}
/** 登入憑證：「到期時間.簽章」。簽章用 SESSION_SECRET 加上目前的管理員密碼算出來，
 *  所以憑證可以撐滿 SESSION_HOURS 小時；改了管理員密碼，舊憑證會立刻失效。 */
function sessionKey_() {
  var props = PropertiesService.getScriptProperties();
  var sec = props.getProperty('SESSION_SECRET');
  if (!sec) { sec = Utilities.getUuid() + Utilities.getUuid(); props.setProperty('SESSION_SECRET', sec); }
  return sec + '|' + (props.getProperty('ADMIN_PASSWORD') || '') + '|' + (props.getProperty('COST_PASSWORD') || '');   // 任一密碼改了，舊登入就失效
}
function signSession_(exp, role) {
  var body = exp + '.' + role;
  return body + '.' + Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(body, sessionKey_()));
}
/** 驗證憑證並回傳角色：admin（完整後台）或 cost（資材人員） */
function parseSession_(s) {
  s = String(s || '');
  var parts = s.split('.'), exp = Number(parts[0]), role = parts[1];
  if (parts.length !== 3 || !exp || Date.now() > exp || (role !== 'admin' && role !== 'cost') || signSession_(exp, role) !== s) throw new Error('登入已過期，請重新登入');
  return role;
}
/** 只有管理員能做（原本所有後台功能都走這個） */
function requireSession_(s) {
  if (parseSession_(s) !== 'admin') throw new Error('這個帳號沒有這項操作的權限');
}
/** 管理員或資材人員都可以 */
function requireAnyRole_(s) { return parseSession_(s); }
function clearCache_() { CacheService.getScriptCache().remove('shop_v1'); }
function log_(who, action, detail) { getSheet_('audit_log').appendRow([now_(), who, action, detail]); }
function now_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function toInt_(v, d) { var n = parseInt(v, 10); return isNaN(n) ? d : n; }
