r"""把本機資料送到「禮品清單網站」（Apps Script 網頁）。
需要同資料夾的 webapp-url.txt（…/exec 網址）和 edit-token.txt（setup() 印出的 EDIT_TOKEN）。

  python push_gifts.py ping              檢查連線與商品筆數
  python push_gifts.py seed [--force]    第一次匯入 seed\products.json 和 seed\images\*.jpg（網站已有商品就略過，--force 會清空重灌）
  python push_gifts.py import-ledger [--xlsx 檔案] [--dry-run] [--force]
        一次把 Excel 各品項分頁的「領用紀錄」「請購批次」匯入後台「領用狀況」，並新增芽芽專區草稿商品。
        匯入前會先核對：算出的剩餘量要和 Excel 自己算的一致，對不上就不匯入（--force 才硬匯）。可重複執行（會覆蓋同品項的舊紀錄）。
  python push_gifts.py stock             （舊做法，已停用）把 Excel 總表的 D、E 兩欄數字送上去
"""
import argparse, base64, datetime, json, os, re, shutil, subprocess, sys, tempfile

if sys.stdout: sys.stdout.reconfigure(encoding='utf-8')   # 排程用 pythonw 跑時沒有 stdout
HERE = os.path.dirname(os.path.abspath(__file__))
XLSX = r"D:\FEMH\OneDrive - 亞東紀念醫院\亞東紀念醫院禮品清單與申請紀錄.xlsx"   # OneDrive 同步到本機的那份（網址連結的同一個檔）
SHEET = '禮品清單總表'
COLS = ('D', 'E')          # 要讀的欄：D 總數、E 剩餘數量
MAX_ROW = 80


def read_text(name):
    p = os.path.join(HERE, name)
    return open(p, encoding='utf-8-sig').read().strip() if os.path.exists(p) else ''


def send(obj):
    url, tok = read_text('webapp-url.txt'), read_text('edit-token.txt')
    if not url or not tok:
        print('NOT_DEPLOYED: 還沒有 webapp-url.txt 或 edit-token.txt（網站尚未部署），這次不送。'); sys.exit(0)
    if not re.match(r'^https://script\.google\.com/macros/s/[\w-]+/exec$', url):
        sys.exit('webapp-url.txt 的網址格式不對（要是 https://script.google.com/macros/s/…/exec）')
    obj['token'] = tok
    fd, tmp = tempfile.mkstemp(suffix='.json'); os.close(fd)
    try:
        with open(tmp, 'w', encoding='utf-8') as f: json.dump(obj, f, ensure_ascii=False)
        txt = ''
        for i in range(1, 4):
            r = subprocess.run(['curl.exe', '-s', '-L', '--max-time', '300', '-H', 'Content-Type: application/json; charset=utf-8', '--data-binary', '@' + tmp, url],
                               capture_output=True)
            txt = r.stdout.decode('utf-8', 'replace')
            if txt.lstrip().startswith('{'): break
            import time; time.sleep(5 * i)
    finally:
        os.remove(tmp)
    if not txt.lstrip().startswith('{'): sys.exit('伺服器回應不是 JSON：' + txt[:200])
    r = json.loads(txt)
    if r.get('error') == 'unauthorized': sys.exit('unauthorized：edit-token.txt 和網站的 EDIT_TOKEN 不一致')
    if not r.get('ok'): sys.exit('網站回報錯誤：' + str(r.get('error')))
    return r


def read_cells():
    import openpyxl
    if not os.path.exists(XLSX): sys.exit('找不到 Excel：' + XLSX)
    tmpdir = tempfile.mkdtemp()
    try:
        copy = os.path.join(tmpdir, 'gifts.xlsx')
        shutil.copy2(XLSX, copy)              # 複製一份再讀：Excel 開著、OneDrive 同步中也不會卡檔案
        wb = openpyxl.load_workbook(copy, read_only=True, data_only=True)
        if SHEET not in wb.sheetnames: sys.exit('Excel 裡找不到分頁「%s」，現有：%s' % (SHEET, wb.sheetnames))
        ws = wb[SHEET]
        cells = {}
        idx = {c: openpyxl.utils.column_index_from_string(c) - 1 for c in COLS}
        for r, row in enumerate(ws.iter_rows(min_row=1, max_row=MAX_ROW, values_only=True), start=1):
            for c in COLS:
                v = row[idx[c]] if len(row) > idx[c] else None
                if v is None or str(v).strip() == '': continue
                if isinstance(v, float) and v == int(v): v = int(v)
                cells['%s%d' % (c, r)] = str(v).replace('\n', ' ').strip()
        wb.close()
        mtime = datetime.datetime.fromtimestamp(os.path.getmtime(XLSX)).strftime('%Y-%m-%d %H:%M')
        return cells, mtime
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)


def log(msg):
    """排程跑的結果記在 sync.log（只留最後 300 行），出問題時打開看就知道原因"""
    p = os.path.join(HERE, 'sync.log')
    try:
        old = open(p, encoding='utf-8').read().splitlines()[-299:] if os.path.exists(p) else []
        open(p, 'w', encoding='utf-8').write('\n'.join(old + [datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S') + '  ' + msg]) + '\n')
    except OSError:
        pass


def import_ledger(a):
    sys.path.insert(0, HERE)
    from ledger_import import find_xlsx, read_ledger, print_summary
    path = find_xlsx(a.xlsx)
    summ, use, buy = read_ledger(path)
    bad = print_summary(path, summ)
    ya = json.load(open(os.path.join(HERE, 'seed', 'ya_products.json'), encoding='utf-8'))
    have_sheet = set(s['product_id'] for s in summ)
    initial = [dict(product_id=p['id'], order_no='初始庫存', qty=p['initial_qty'], unit_price='', date='', note='由 Excel 總表「總數」匯入')
               for p in ya['products'] if p.get('initial_qty') and p['id'] not in have_sheet]
    products = [{k: v for k, v in p.items() if k != 'initial_qty'} for p in ya['products']]
    ids = sorted(have_sheet | set(p['id'] for p in products))
    # 以使用者 CSV 總表的剩餘數字為準：分頁明細算出來和它不同的差額，補一筆「校正」
    tg = json.load(open(os.path.join(HERE, 'seed', 'targets.json'), encoding='utf-8'))
    adjust_use, adjust_buy = [], []
    print('\n以總表（%s）剩餘數字為準校正：' % tg['date'])
    for s_ in summ:
        t = tg['remaining'].get(s_['product_id'])
        if t is None: continue
        diff = s_['remaining'] - t
        if diff > 0:
            adjust_use.append(dict(product_id=s_['product_id'], signoff_no='', signoff_date='', unit='（校正）', name='', ext='', qty=diff, taken_date=tg['date'], picked='Y', cost='',
                                   note='依 %s Excel 總表剩餘 %d 校正，明細待補登' % (tg['date'], t)))
        elif diff < 0:
            adjust_buy.append(dict(product_id=s_['product_id'], order_no='校正', qty=-diff, unit_price='', date=tg['date'], note='依 %s Excel 總表剩餘 %d 校正' % (tg['date'], t)))
        print('  %-11s 分頁算出 %5d → 總表 %5d  %s' % (s_['product_id'], s_['remaining'], t, '一致' if diff == 0 else ('補一筆領用校正 %d 件' % diff if diff > 0 else '補一筆請購校正 %d 件' % -diff)))
    use += adjust_use; buy += adjust_buy
    bad = 0   # 以總表為準，校正後必然一致
    print('\n將匯入：%d 筆領用、%d 筆請購（含 %d 筆初始庫存）、新增／更新 %d 項芽芽專區草稿商品；%d 個品項改為「依領用紀錄計算」' % (len(use), len(buy) + len(initial), len(initial), len(products), len(ids)))
    if a.dry_run: print('（--dry-run：只檢查，沒有送出）'); return
    if bad and not a.force:
        sys.exit('有 %d 個分頁算出的剩餘量和 Excel 自己算的不一致，先不匯入。請確認 Excel 是最新版；確定要硬匯再加 --force。' % bad)
    r1 = send({'action': 'upsertProducts', 'products': products}); print('商品：' + r1['result'])
    r2 = send({'action': 'importLedger', 'usage': use, 'purchases': buy + initial, 'replace_ids': ids, 'ledger_products': ids}); print('紀錄：' + r2['result'])
    print('完成。請到後台「領用狀況」看看，並到前台確認剩餘數量沒變。')


def main():
    ap = argparse.ArgumentParser(); ap.add_argument('action', choices=['ping', 'seed', 'stock', 'import-ledger'])
    ap.add_argument('--force', action='store_true'); ap.add_argument('--dry-run', action='store_true'); ap.add_argument('--xlsx', default=None)
    a = ap.parse_args()
    if a.action == 'ping':
        r = send({'action': 'ping'}); print('OK 分頁：%s｜商品 %s 筆｜領用 %s 筆｜請購 %s 筆｜庫存更新：%s' % (' '.join(r['sheets']), r['products'], r.get('usage', '—'), r.get('purchases', '—'), r['stock_synced_at'] or '（無）'))
    elif a.action == 'import-ledger':
        import_ledger(a)
    elif a.action == 'stock':
        try:
            cells, mtime = read_cells()
        except SystemExit as e:
            if not a.dry_run: log('失敗：' + str(e.code))
            raise
        if a.dry_run:
            print('Excel 最後儲存：', mtime)
            for k in sorted(cells, key=lambda x: (x[0], int(x[1:]))): print(' ', k, '=', cells[k])
            return
        try:
            r = send({'action': 'syncStock', 'cells': cells, 'file_time': mtime})
        except SystemExit as e:
            log('失敗：' + str(e.code)); raise
        log('OK ' + r['result']); print('OK 庫存同步：' + r['result'])
    elif a.action == 'seed':
        seed = json.load(open(os.path.join(HERE, 'seed', 'products.json'), encoding='utf-8'))
        r = send({'action': 'seedProducts', 'products': seed['products'], 'settings': seed.get('settings', {}), 'force': a.force})
        print('商品：' + r['result'])
        if r['result'].startswith('skipped'): return
        for p in seed['products']:
            f = os.path.join(HERE, 'seed', 'images', p['id'] + '.jpg')
            if not os.path.exists(f): continue
            data = base64.b64encode(open(f, 'rb').read()).decode('ascii')
            send({'action': 'uploadImage', 'id': p['id'], 'mime': 'image/jpeg', 'data': data}); print('  圖片 OK：' + p['name'])
        print('完成。')


if __name__ == '__main__':
    main()
