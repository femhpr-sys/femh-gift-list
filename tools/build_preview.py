r"""本機預覽：把一個「假的 google.script.run」塞進 Index.html / Admin.html，輸出到 tools\preview\。
商品資料、商品照片來自 tools\seed；領用／請購紀錄是自己造的假資料（不含任何真人資料）。
真正的判斷邏輯（庫存計算、欄位檢查、排序）直接執行 Code.gs。
後台預覽密碼：test（只在預覽有效）。預覽的修改存在瀏覽器 localStorage，不會動到正式網站。"""
import json, os, shutil, sys
sys.stdout.reconfigure(encoding='utf-8')
HERE = os.path.dirname(os.path.abspath(__file__)); ROOT = os.path.dirname(HERE)
OUT = os.path.join(HERE, 'preview')
os.makedirs(OUT, exist_ok=True)
shutil.copytree(os.path.join(HERE, 'seed', 'images'), os.path.join(OUT, 'images'), dirs_exist_ok=True)
rd = lambda p: open(p, encoding='utf-8').read()
seed = rd(os.path.join(HERE, 'seed', 'products.json'))
code = rd(os.path.join(ROOT, 'apps-script', 'Code.gs'))

STUB = r"""
<script>
window.__SEED = %SEED%;
window.__CODE = %CODE%;
(function () {
  var G = {};
  (new Function('G', window.__CODE + '; G.computeStock_=computeStock_; G.normalizeProduct_=normalizeProduct_; G.normalizeSettings_=normalizeSettings_; G.normalizeUsage_=normalizeUsage_; G.normalizePurchase_=normalizePurchase_; G.publicProduct_=publicProduct_; G.orderProducts_=orderProducts_; G.categoryList_=categoryList_; G.sumQty_=sumQty_; G.DEFAULT=DEFAULT_SETTINGS;'))(G);
  var KEY = 'gift_preview_db_v4';
  var db = null;
  try { db = JSON.parse(localStorage.getItem(KEY)); } catch (e) {}
  if (!db) {
    db = { products: [], usage: [], purchases: [], settings: JSON.parse(JSON.stringify(G.DEFAULT)), log: [] };
    // 品項 → [請購總數, 已領用]（數字取自真實 Excel，方便預覽時畫面接近正式資料）
    var base = { cup: [400, 400], 'jute-bag': [300, 264], notebook: [300, 280], plaque: [90, 87], 'bag-red': [1000, 848], 'bag-green': [1000, 263] };
    var units = ['公關室', '秘書處', '品質管理中心', '放射部', '社會工作室', '家庭醫學部'], seq = 0;
    window.__SEED.products.forEach(function (p, i) {
      var o = { id: p.id, sort: i + 1, name: p.name, spec: p.spec, category: p.category, price: p.price, location: p.location, note: p.note, image_url: 'images/' + p.id + '.jpg',
        stock_mode: base[p.id] ? 'ledger' : 'contact', stock_cell: '', stock_manual: '', stock_text: p.stock_text || '', status: 'on' };
      db.products.push(o);
      if (!base[p.id]) return;
      db.purchases.push({ id: 'p' + (seq++), product_id: p.id, order_no: 'A26A0001', qty: base[p.id][0], unit_price: p.price, date: '2026-01-05', note: '預覽用假資料' });
      var left = base[p.id][1], k = 0;
      while (left > 0) {
        var q = Math.min(left, 3 + ((k * 7) % 28)); left -= q; k++;
        db.usage.push({ id: 'u' + (seq++), product_id: p.id, signoff_no: 'C2026T' + ('000' + k).slice(-3), signoff_date: '2026-0' + (1 + k % 9) + '-1' + (k % 9), unit: units[k % units.length], name: '測試' + '甲乙丙丁戊己'[k % 6], ext: '10' + (10 + k % 80),
          qty: q, taken_date: '2026-0' + (1 + k % 9) + '-2' + (k % 8), picked: k % 7 === 0 ? '' : 'Y', cost: k % 5 === 0 ? '49090' + (10000 + k) : '', note: '', updated_at: '' });
      }
    });
    db.settings.list_updated = window.__SEED.settings.list_updated;
    db.settings.stock_synced_at = new Date(Date.now() - 12 * 60000).toISOString().slice(0, 16).replace('T', ' ') + ':00';
  }
  function save() { try { localStorage.setItem(KEY, JSON.stringify(db)); } catch (e) {} }
  function lg(a, d) { db.log.push({ time: new Date().toISOString().slice(0, 19).replace('T', ' '), who: 'admin', action: a, detail: d || '' }); save(); }
  function low() { return parseInt(db.settings.low_stock, 10) || 10; }
  function ctx() { return { cells: {}, bought: G.sumQty_(db.purchases), used: G.sumQty_(db.usage) }; }
  function touch() { db.settings.stock_synced_at = new Date().toISOString().slice(0, 19).replace('T', ' '); }
  function shop() {
    var c = ctx();
    var list = db.products.filter(function (p) { return p.status === 'on'; }).map(function (p) { return G.publicProduct_(p, c, low()); });
    var s = db.settings; list = G.orderProducts_(list, s.category_order); var cats = G.categoryList_(s.category_order, list);
    return JSON.parse(JSON.stringify({ products: list, categories: cats, settings: { notice: s.notice, policy_name: s.policy_name, policy_url: s.policy_url, list_updated: s.list_updated }, stockSyncedAt: s.stock_synced_at, adminUrl: 'admin.html', generatedAt: '預覽' }));
  }
  function adm() {
    var c = ctx();
    var ps = db.products.slice().sort(function (a, b) { return a.sort - b.sort; }).map(function (p) {
      var q = JSON.parse(JSON.stringify(p)); q.stock = G.computeStock_(p, c, low());
      q.bought = c.bought[p.id] === undefined ? null : c.bought[p.id]; q.used = c.used[p.id] || 0; q.remaining = q.bought === null ? null : q.bought - q.used; return q;
    });
    var us = db.usage.slice().sort(function (a, b) { var x = a.taken_date || '', y = b.taken_date || ''; return x < y ? 1 : (x > y ? -1 : 0); });
    return JSON.stringify({ products: ps, settings: db.settings, usage: us, purchases: db.purchases, log: db.log.slice(-200).reverse(), appUrl: 'index.html', now: '預覽' });
  }
  function need(ss) { if (ss !== 's1') throw new Error('登入已過期，請重新登入'); }
  function find(id) { var h = null; db.products.forEach(function (p) { if (p.id === id) h = p; }); if (!h) throw new Error('找不到這個商品，可能已被刪除'); return h; }
  var api = {
    getShopData: function () { return shop(); },
    adminLogin: function (pw) {
      if (pw === 'cost') { lg('登入（資材）'); return { session: 's2', hours: 8, role: 'cost' }; }
      if (pw !== 'test') throw new Error('密碼不正確'); lg('登入'); return { session: 's1', hours: 8, role: 'admin' };
    },
    costGetData: function (ss) {
      if (ss !== 's1' && ss !== 's2') throw new Error('登入已過期，請重新登入');
      var us = db.usage.map(function (u, i) { return { id: u.id, product_id: u.product_id, taken_date: u.taken_date, signoff_no: u.signoff_no, signoff_date: u.signoff_date, unit: u.unit, name: u.name, ext: u.ext, qty: u.qty, cost: i % 4 === 0 ? (u.cost || '49090' + (10000 + i)) : '', note: u.note }; });
      if (!window.__costSeed) window.__costSeed = us;
      var cur = {}; (window.__costDone || []).forEach(function (c) { cur[c.id] = c.cost; });
      us.forEach(function (u) { if (cur.hasOwnProperty(u.id)) u.cost = cur[u.id]; });
      us.sort(function (a, b) { return a.taken_date < b.taken_date ? 1 : -1; });
      return JSON.stringify({ products: db.products.map(function (p) { return { id: p.id, name: p.name, category: p.category }; }), usage: us, category_order: '紀念禮品,紙袋包裝,伴手禮,芽芽專區', now: '預覽' });
    },
    costSaveCost: function (ss, id, cost) {
      if (ss !== 's1' && ss !== 's2') throw new Error('登入已過期，請重新登入');
      window.__costDone = (window.__costDone || []).filter(function (c) { return c.id !== id; }); window.__costDone.push({ id: id, cost: String(cost || '').trim().slice(0, 60) });
      return { id: id, cost: String(cost || '').trim().slice(0, 60) };
    },
    adminGetData: function (ss) { need(ss); return adm(); },
    adminSaveProduct: function (ss, rec, image) {
      need(ss); var c = G.normalizeProduct_(rec); var old = c.id ? find(c.id) : null;
      if (!old) { c.id = 'g' + Date.now(); c.sort = db.products.length + 1; c.image_url = ''; db.products.push(c); }
      else { c.sort = old.sort; c.image_url = old.image_url; db.products[db.products.indexOf(old)] = c; }
      if (rec.remove_image) c.image_url = '';
      if (image && image.data) c.image_url = 'data:' + image.mime + ';base64,' + image.data;
      lg(old ? '修改商品' : '新增商品', c.name); return adm();
    },
    adminSetStatus: function (ss, id, st) { need(ss); var p = find(id); p.status = st === 'on' ? 'on' : 'off'; lg(p.status === 'on' ? '上架' : '下架', p.name); return adm(); },
    adminMove: function (ss, id, dir) {
      need(ss); var a = db.products.slice().sort(function (x, y) { return x.sort - y.sort; }), i = a.map(function (p) { return p.id; }).indexOf(id), j = dir === 'up' ? i - 1 : i + 1;
      if (j >= 0 && j < a.length) { var t = a[i]; a[i] = a[j]; a[j] = t; } a.forEach(function (p, k) { p.sort = k + 1; }); save(); return adm();
    },
    adminSwap: function (ss, a, b) { need(ss); var x = find(a), y = find(b), t = x.sort; x.sort = y.sort; y.sort = t; save(); return adm(); },
    adminDeleteProduct: function (ss, id) {
      need(ss); var p = find(id);
      if (db.usage.concat(db.purchases).some(function (r) { return r.product_id === id; })) throw new Error('「' + p.name + '」已有領用或請購紀錄，不能刪除（會遺失紀錄）。要讓它從前台消失，請改用「下架」。');
      db.products.splice(db.products.indexOf(p), 1); lg('刪除商品', p.name); return adm();
    },
    adminSaveSettings: function (ss, s) { need(ss); var c = G.normalizeSettings_(s); Object.keys(c).forEach(function (k) { db.settings[k] = c[k]; }); lg('修改頁面設定'); return adm(); },
    adminSaveUsage: function (ss, rec) {
      need(ss); var clean = G.normalizeUsage_(rec), p = find(clean.product_id), c = ctx(), old = null;
      if (clean.id) db.usage.forEach(function (u) { if (u.id === clean.id) old = u; });
      if (clean.id && !old) throw new Error('找不到這筆領用紀錄，可能已被刪除');
      var bought = c.bought[p.id], used = c.used[p.id] || 0; if (old && old.product_id === p.id) used -= Number(old.qty) || 0;
      if (p.stock_mode === 'ledger' && bought !== undefined && clean.qty > bought - used) throw new Error('數量超過剩餘：「' + p.name + '」目前只剩 ' + Math.max(0, bought - used) + ' 件。如果是新進貨，請先到「請購紀錄」登記。');
      if (!clean.id) { clean.id = 'u' + Date.now() + Math.floor(Math.random() * 1000); db.usage.push(clean); } else db.usage[db.usage.indexOf(old)] = clean;
      touch(); lg(old ? '修改領用' : '新增領用', p.name + ' × ' + clean.qty); return adm();
    },
    adminSetTaken: function (ss, id, date) {
      need(ss); var u = db.usage.filter(function (x) { return x.id === id; })[0]; if (!u) throw new Error('找不到這筆領用紀錄，可能已被刪除');
      date = String(date || '').trim(); if (date && !/^\d{4}-\d{2}-\d{2}$/.test(date)) throw new Error('領用日期格式要是 2026-12-17');
      u.taken_date = date; u.picked = date ? 'Y' : ''; lg(date ? '標記已領取' : '改回未領取', u.qty + ''); return adm();
    },
    adminDeleteUsage: function (ss, id) { need(ss); var u = db.usage.filter(function (x) { return x.id === id; })[0]; if (!u) throw new Error('找不到這筆領用紀錄，可能已被刪除'); db.usage.splice(db.usage.indexOf(u), 1); touch(); lg('刪除領用', u.qty + ''); return adm(); },
    adminSavePurchase: function (ss, rec) {
      need(ss); var clean = G.normalizePurchase_(rec), p = find(clean.product_id), c = ctx(), old = null;
      if (clean.id) db.purchases.forEach(function (r) { if (r.id === clean.id) old = r; });
      var bought = (c.bought[p.id] || 0) - (old && old.product_id === p.id ? Number(old.qty) || 0 : 0) + clean.qty;
      if (bought < (c.used[p.id] || 0)) throw new Error('改完請購總數（' + bought + '）會比已領用（' + (c.used[p.id] || 0) + '）少，請先檢查領用紀錄。');
      if (!clean.id) { clean.id = 'p' + Date.now() + Math.floor(Math.random() * 1000); db.purchases.push(clean); } else db.purchases[db.purchases.indexOf(old)] = clean;
      touch(); lg(old ? '修改請購' : '新增請購', p.name + ' + ' + clean.qty); return adm();
    },
    adminDeletePurchase: function (ss, id) {
      need(ss); var r = db.purchases.filter(function (x) { return x.id === id; })[0]; if (!r) throw new Error('找不到這筆請購紀錄，可能已被刪除');
      var c = ctx(), b = (c.bought[r.product_id] || 0) - (Number(r.qty) || 0);
      if (b < (c.used[r.product_id] || 0)) throw new Error('刪除後請購總數（' + b + '）會比已領用（' + (c.used[r.product_id] || 0) + '）少，不能刪。');
      db.purchases.splice(db.purchases.indexOf(r), 1); touch(); lg('刪除請購', r.qty + ''); return adm();
    }
  };
  function chain(ok, bad) {
    var o = {
      withSuccessHandler: function (f) { return chain(f, bad); },
      withFailureHandler: function (f) { return chain(ok, f); }
    };
    Object.keys(api).forEach(function (k) {
      o[k] = function () {
        var a = arguments;
        setTimeout(function () { try { var r = api[k].apply(null, a); ok && ok(JSON.parse(JSON.stringify(r))); } catch (e) { bad ? bad({ message: e.message }) : console.error(e); } }, 250);
      };
    });
    return o;
  }
  window.google = { script: { run: chain(null, null) } };
})();
</script>
"""
stub = STUB.replace('%SEED%', seed).replace('%CODE%', json.dumps(code, ensure_ascii=False))
for src, dst in (('Index.html', 'index.html'), ('Admin.html', 'admin.html')):
    h = rd(os.path.join(ROOT, 'apps-script', src))
    open(os.path.join(OUT, dst), 'w', encoding='utf-8').write(h.replace('</head>', stub + '</head>', 1))
print('OK ->', OUT)
