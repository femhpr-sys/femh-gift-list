r"""把 Excel（各品項分頁）裡的「領用紀錄」和「請購批次」讀出來，整理成後台「領用狀況」要的資料。
由 push_gifts.py 的 import-ledger 呼叫；也可以單獨 python ledger_import.py 看讀取結果（不會送出任何東西，也不會印出姓名）。

各分頁欄位用「第一列的標題文字」找，所以不同分頁欄位順序略有不同也沒關係：
  簽呈編號、簽呈日期、領用單位、姓名、分機、數量、領用(V)、領用日期、資材攤提成本
  請購單號、請購-數量、請購-單價
  「總計-領用量」「總計-剩餘量」旁邊的格子是 Excel 自己算的結果，拿來核對。
"""
import datetime, glob, json, os, shutil, sys, tempfile

if sys.stdout: sys.stdout.reconfigure(encoding='utf-8')
HERE = os.path.dirname(os.path.abspath(__file__))

# 分頁名稱開頭 → 後台商品 id
SHEET_TO_PRODUCT = {
    '手提麻布袋': 'jute-bag',
    '簡約記事本禮盒': 'notebook',
    'PU皮革手提杯套': 'cup',
    '紀念牌': 'plaque',
    '紙袋(大)': 'bag-red',
    '紙袋(小)': 'bag-green',
    '芽芽L夾': 'ya-lfolder',
}
CANDIDATES = [
    r"D:\FEMH\OneDrive - 亞東紀念醫院\亞東紀念醫院禮品清單與申請紀錄.xlsx",
    os.path.join(os.path.expanduser('~'), 'Downloads', '*禮品清單與申請紀錄*.xlsx'),
]


def find_xlsx(explicit=None):
    """沒指定時，從 OneDrive 資料夾與「下載」資料夾挑最新儲存的那一份"""
    if explicit:
        if not os.path.exists(explicit): sys.exit('找不到檔案：' + explicit)
        return explicit
    found = []
    for pat in CANDIDATES:
        found += [f for f in glob.glob(pat) if not os.path.basename(f).startswith('~$')]
    if not found: sys.exit('找不到 Excel（亞東紀念醫院禮品清單與申請紀錄.xlsx）。請用 --xlsx 指定路徑。')
    return max(found, key=os.path.getmtime)


def _date(v):
    if isinstance(v, (datetime.datetime, datetime.date)): return v.strftime('%Y-%m-%d')
    s = str(v or '').strip()
    return s[:10] if len(s) >= 10 and s[4] == '-' and s[7] == '-' else ''


def _num(v):
    if isinstance(v, bool): return None
    if isinstance(v, (int, float)): return v
    try: return float(str(v).replace(',', '').strip())
    except ValueError: return None


def _txt(v):
    if v is None: return ''
    if isinstance(v, float) and v == int(v): v = int(v)
    return str(v).replace('\n', ' ').strip()


def read_ledger(xlsx):
    """回傳 (摘要清單, usage 清單, purchases 清單)"""
    import openpyxl
    tmp = tempfile.mkdtemp()
    try:
        copy = os.path.join(tmp, 'x.xlsx'); shutil.copy2(xlsx, copy)     # 複製再讀，Excel 開著也不會卡
        wb = openpyxl.load_workbook(copy, data_only=True)
        summary, usage, purchases = [], [], []
        for name in wb.sheetnames:
            pid = next((v for k, v in SHEET_TO_PRODUCT.items() if name.startswith(k)), None)
            if not pid: continue
            ws = wb[name]
            hdr = {}
            for c in ws[1]:
                if c.value is not None: hdr.setdefault(str(c.value).strip(), c.column)
            need = ['簽呈編號', '領用單位', '數量']
            if any(k not in hdr for k in need): sys.exit('分頁「%s」找不到欄位標題：%s' % (name, [k for k in need if k not in hdr]))
            col = lambda *labels: next((hdr[l] for l in labels if l in hdr), None)
            c_no, c_sd, c_unit, c_name, c_ext, c_qty = col('簽呈編號'), col('簽呈日期'), col('領用單位'), col('姓名'), col('分機'), col('數量')
            c_pick, c_td, c_cost = col('領用'), col('領用日期'), col('資材攤提成本')
            c_note = col('總計-領用量', '總領取量')          # 這欄第 2 列以下有時會寫備註（例如成本單位）
            c_pno, c_pq, c_pp = col('請購單號'), col('請購-數量'), col('請購-單價')
            c_rem = col('總計-剩餘量')
            g = lambda r, c: ws.cell(r, c).value if c else None
            n_use = used = n_buy = bought = 0
            for r in range(2, ws.max_row + 1):
                q = _num(g(r, c_qty))
                if q and q > 0:
                    td = _date(g(r, c_td))
                    note = _txt(g(r, c_note)) if c_note else ''
                    has_detail = bool(_txt(g(r, c_no)) or _txt(g(r, c_unit)))
                    if not has_detail: note = (note + '；' if note else '') + 'Excel 原紀錄未填明細'
                    usage.append(dict(product_id=pid, signoff_no=_txt(g(r, c_no)), signoff_date=_date(g(r, c_sd)), unit=_txt(g(r, c_unit)), name=_txt(g(r, c_name)),
                                      ext=_txt(g(r, c_ext)), qty=int(q), taken_date=td, picked='Y' if (_txt(g(r, c_pick)).upper() in ('V', 'Y') or (not c_pick and td)) else '',
                                      cost=_txt(g(r, c_cost)), note=note))
                    n_use += 1; used += int(q)
                pq = _num(g(r, c_pq)) if c_pq else None
                if pq and pq > 0:
                    pp = _num(g(r, c_pp)) if c_pp else None
                    purchases.append(dict(product_id=pid, order_no=_txt(g(r, c_pno)), qty=int(pq), unit_price=pp if pp is not None else '', date='', note=''))
                    n_buy += 1; bought += int(pq)
            excel_rem = _num(ws.cell(1, c_rem + 1).value) if c_rem else None
            summary.append(dict(sheet=name, product_id=pid, records=n_use, used=used, batches=n_buy, bought=bought, remaining=bought - used, excel_remaining=excel_rem))
        wb.close()
        return summary, usage, purchases
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def print_summary(xlsx, summary):
    mt = datetime.datetime.fromtimestamp(os.path.getmtime(xlsx))
    print('讀取：%s' % xlsx); print('檔案最後儲存：%s（%.1f 天前）' % (mt.strftime('%Y-%m-%d %H:%M'), (datetime.datetime.now() - mt).total_seconds() / 86400))
    print('%-22s %-10s %6s %8s %6s %8s %8s %10s' % ('分頁', '商品', '領用筆', '已領用', '請購批', '請購總數', '算出剩餘', 'Excel剩餘'))
    bad = 0
    for s in summary:
        ok = s['excel_remaining'] is not None and abs(s['excel_remaining'] - s['remaining']) < 0.01
        if not ok: bad += 1
        print('%-22s %-10s %6d %8d %6d %8d %8d %10s  %s' % (s['sheet'][:20], s['product_id'], s['records'], s['used'], s['batches'], s['bought'], s['remaining'],
              '' if s['excel_remaining'] is None else int(s['excel_remaining']), 'OK' if ok else '← 對不上'))
    return bad


if __name__ == '__main__':
    path = find_xlsx(sys.argv[1] if len(sys.argv) > 1 else None)
    summ, use, buy = read_ledger(path)
    bad = print_summary(path, summ)
    print('共 %d 筆領用、%d 筆請購；%s' % (len(use), len(buy), '全部和 Excel 自己算的剩餘量一致' if not bad else '有 %d 個分頁對不上' % bad))
