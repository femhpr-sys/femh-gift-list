r"""從「亞東紀念醫院禮品清單.xlsx」產生 seed\products.json 和 seed\images\*.jpg（只需要跑一次）。
商品照片是 Excel 裡的浮動圖片，依 drawing 的錨點列號對應到商品。"""
import json, os, re, sys, zipfile, io
import openpyxl
from PIL import Image, ImageOps

sys.stdout.reconfigure(encoding='utf-8')
HERE = os.path.dirname(os.path.abspath(__file__))
SRC = r"D:\FEMH\OneDrive - 亞東紀念醫院\亞東紀念醫院禮品清單.xlsx"
OUT = os.path.join(HERE, 'seed'); IMG = os.path.join(OUT, 'images')
os.makedirs(IMG, exist_ok=True)

# 清單列 → (id, 分類, 庫存儲存格[申請紀錄檔總表的 E 欄], 圖片檔)
PLAN = {
    4:  ('cup',        '紀念禮品', 'E5',  'image6'),
    5:  ('jute-bag',   '紙袋包裝', 'E6',  'image1'),
    6:  ('notebook',   '紀念禮品', 'E7',  'image7'),
    7:  ('plaque',     '紀念禮品', 'E8',  'image8'),
    8:  ('bag-red',    '紙袋包裝', 'E9',  'image3'),
    9:  ('bag-green',  '紙袋包裝', 'E10', 'image2'),
    10: ('coffee10',   '伴手禮',   None,  'image4'),
    11: ('coffee20',   '伴手禮',   None,  'image5'),
    12: ('nutrition',  '伴手禮',   None,  'image9'),
}
wb = openpyxl.load_workbook(SRC, data_only=True); ws = wb.worksheets[0]
z = zipfile.ZipFile(SRC)
media = {os.path.splitext(os.path.basename(n))[0]: n for n in z.namelist() if n.startswith('xl/media/')}

def clean(s): return (s or '').replace('\uf06c', '●').strip()
products = []
for row, (pid, cat, cell, img) in PLAN.items():
    lines = [l.strip() for l in str(ws.cell(row, 2).value).split('\n') if l.strip()]
    name = lines[0]; spec = ' '.join(lines[1:]).strip('()（） ')
    if '轉角咖啡' in name:                       # 第一行是店名、第二行是品名
        spec, name = lines[0], re.sub(r'禮盒(\d+入)', r'禮盒 \1', lines[1])
    note = clean(ws.cell(row, 7).value)
    if row == 11: note = clean(ws.cell(10, 7).value)   # 兩款咖啡共用同一格備註（G10:G11 合併）
    price = float(re.sub(r'[^\d.]', '', str(ws.cell(row, 6).value)))
    contact = ws.cell(row, 4).value
    p = dict(id=pid, name=name, spec=spec, category=cat, price=int(price) if price == int(price) else price,
             location=' '.join(str(ws.cell(row, 5).value).split('\n')), note=note, status='on')
    if cell: p.update(stock_mode='excel', stock_cell=cell)
    else: p.update(stock_mode='contact', stock_text=str(contact))
    products.append(p)
    im = Image.open(io.BytesIO(z.read(media[img]))); im = ImageOps.exif_transpose(im)
    if im.mode in ('RGBA', 'P', 'LA'):
        im = im.convert('RGBA'); bg = Image.new('RGB', im.size, (255, 255, 255)); bg.paste(im, mask=im.split()[3]); im = bg
    else: im = im.convert('RGB')
    im.thumbnail((900, 900)); im.save(os.path.join(IMG, pid + '.jpg'), quality=82, optimize=True)

settings = dict(list_updated='2026-06-24')
json.dump(dict(products=products, settings=settings), open(os.path.join(OUT, 'products.json'), 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
for p in products: print(p['id'], '|', p['name'], '|', p['spec'], '|', p['price'], '|', p['location'], '|', p.get('stock_cell') or p.get('stock_text'))
print(sorted(os.listdir(IMG)), sum(os.path.getsize(os.path.join(IMG, f)) for f in os.listdir(IMG)) // 1024, 'KB')
