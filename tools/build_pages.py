"""把 apps-script 裡的 Index.html、Admin.html 做成 GitHub Pages 用的「上傳包」。

做法：兩個頁面原封不動，只把 `var API = '';` 填入 Apps Script 網址。
填了網址之後，頁面改用網路請求和 Apps Script 溝通（讀資料、登入、儲存），
不再需要 google.script.run，所以可以放在 GitHub Pages 上。

輸出：../上傳包/index.html（前台）、../上傳包/admin.html（後台）
再用 GitHub 網頁的 Add file → Upload files 傳到倉庫根目錄。

用法：
  python build_pages.py                讀 tools/webapp-url.txt
  python build_pages.py --api URL      指定網址（測試用）
  python build_pages.py --out DIR      指定輸出資料夾（測試用）
"""
import argparse
import pathlib
import sys

HERE = pathlib.Path(__file__).resolve().parent
ROOT = HERE.parent

ap = argparse.ArgumentParser()
ap.add_argument('--api')
ap.add_argument('--out')
a = ap.parse_args()

api = (a.api or (HERE / 'webapp-url.txt').read_text(encoding='utf-8')).strip()
if not api.startswith('https://') and not api.startswith('http://localhost'):
    sys.exit('網址格式不對：' + api[:40])
if '"' in api or "'" in api or '<' in api or '\n' in api or '\\' in api:
    sys.exit('網址含有不安全的字元')

marker = "var API = '';"
dest = pathlib.Path(a.out) if a.out else ROOT / '上傳包'
dest.mkdir(parents=True, exist_ok=True)
for name in ('Index.html', 'Admin.html'):
    src = (ROOT / 'apps-script' / name).read_text(encoding='utf-8')
    if src.count(marker) != 1:
        sys.exit(name + ' 找不到唯一的 ' + marker)
    out = src.replace(marker, "var API = '" + api + "';", 1)
    target = dest / name.lower()
    target.write_text(out, encoding='utf-8', newline='\n')
    print('OK ->', target)
