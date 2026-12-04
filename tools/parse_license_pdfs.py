# -*- coding: utf-8 -*-
"""解析公路局「主要國家（地區）對我國國際、國內駕駛執照態度一覽表」PDF（pdfplumber），輸出每個國家一筆。
用法：parse_pdf(path) → (版本字串, [國家 dict])。表格版型依欄數判斷（8／11／12 欄）。"""
import re, pdfplumber

PARSER_VERSION = 2     # 解析邏輯改版時加一，讓每日同步強制重新解析所有 PDF

def jn(s):
    """儲存格文字：去掉 PDF 版面的硬換行。中文之間直接相連；英數網址相連；其餘英文以空白相連。"""
    if not s: return ''
    parts = [p.strip() for p in s.split('\n')]
    out = ''
    for p in parts:
        if not p: continue
        if out and re.search(r'[A-Za-z0-9,.\-/:_%]$', out) and re.match(r'^[A-Za-z0-9]', p):
            if re.search(r'(https?:|www\.|\.html?|/|_)$', out) or re.search(r'[./_\-]', p[:3]) or ('http' in out or 'www' in out):
                out += p
            else:
                out += ' ' + p
        else:
            out += p
    return out.strip()

LAYOUT = {
    # 欄位索引（以 pdfplumber 的 table 欄為準）
    11: dict(iu=(1, 4), ie=(4, 5), in_=(5, 6), du=(6, 9), de=(9, 10), dn=(10, 11)),
    8:  dict(iu=(1, 4), ip=(4, 5), ie=(5, 6), de=(6, 7), dn=(7, 8)),
    12: dict(iu=(1, 4), ie=(4, 5), in_=(5, 6), du=(6, 9), de=(9, 10), dn=(10, 11), rm=(11, 12)),
}

def clean_name(n):
    n = jn(n)
    n = re.sub(r'[\s(（]*\d{2,3}\s*[.\-/年]\s*\d.*$', '', n)      # 結尾黏著的日期，例如 107.6..4.
    return n.strip().rstrip('（( ')

def parse_pdf(path):
    rows = []       # 每筆：{name, cells:{key: [片段...]}}
    ver = ''
    ncols = None
    with pdfplumber.open(path) as pdf:
        first = pdf.pages[0].extract_text() or ''
        m = re.search(r'\(?\d{2,3}\.\d{1,2}\.\d{1,2}\)?|1\d{5,6}\s*[（(]?[^\n]*?(?:修|提供)', first)
        ver = ' '.join(first.split('\n')[:3])
        for pg in pdf.pages:
            for t in pg.extract_tables():
                if not t or len(t[0]) not in LAYOUT: continue
                ncols = len(t[0]); L = LAYOUT[ncols]
                data = t[3:]                         # 前三列是表頭
                for ri, r in enumerate(data):
                    name = jn(r[0] or '')
                    cells = {k: jn('\n'.join((r[i] or '') for i in range(a, b))) if False else [(r[i] or '') for i in range(a, b)] for k, (a, b) in L.items()}
                    cont = False
                    empty = not any(jn(x) for v in cells.values() for x in v)
                    if rows and name and empty: cont = True       # 國名被換行拆開（資料欄全空）
                    if rows:
                        if ri == 0:       # 每頁第一列：可能是上一頁最後一列的續行（國名被分頁切斷，例如「(美)賓夕法」＋「尼亞州」）
                            prev_name = clean_name(''.join(rows[-1]['name_parts']))
                            if name == '' or re.match(r'^(共和國|聯邦|王國|公國|民主共和國|合眾國|自治區|特別行政區|省|州|島|群島|地區|聯合王國)$', name): cont = True
                            elif len(name) <= 4 and prev_name and not re.search(r'(州|省|國|島|邦|區|門|港)$', prev_name): cont = True
                    if cont and rows:
                        prev = rows[-1]
                        if name: prev['name_parts'].append(name)
                        for k, v in cells.items(): prev['cells'][k].append(v)
                    else:
                        rows.append({'name_parts': [name], 'cells': {k: [v] for k, v in cells.items()}})
    out = []
    for r in rows:
        name = clean_name(''.join(r['name_parts']))
        if not name: continue
        item = {'n': name}
        for k, frs in r['cells'].items():
            txt = ''
            for fr in frs:                       # fr 是 (欄片段 list)
                piece = '\n'.join(x for x in fr if x)
                txt += ('\n' if txt and piece else '') + piece
            item[k] = jn(txt)
        out.append(item)
    return ver, out


REGIONS = [('asia', '亞洲'), ('na', '北美洲'), ('latam', '中南美洲'), ('eu', '歐洲'), ('africa', '非洲'), ('oce', '澳洲及大洋洲')]

def version_of(path):
    """從 PDF 首頁抓「資料日期」，例如 1151027 修／112.3.24／1050407。抓不到就回空字串。"""
    with pdfplumber.open(path) as pdf:
        t = ' '.join(x.strip() for x in (pdf.pages[0].extract_text() or '').split('\n')[:5])
    m = re.search(r'(1\d{6})\s*[（(]?\s*修', t) or re.search(r'(?<![\d.])(1\d{6})(?![\d])', t) or re.search(r'(?<![\d])(\d{3}\.\d{1,2}\.\d{1,2})(?![\d])', t)
    return (m.group(1) if m else ''), t

def region_json(key, name, path):
    ver, head = version_of(path)
    _, items = parse_pdf(path)
    return {'key': key, 'region': name, 'ver': ver, 'head': head[:200], 'countries': items}
