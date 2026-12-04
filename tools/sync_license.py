# -*- coding: utf-8 -*-
"""每日檢查公路局「主要國家駕照互惠情形一覽表」下載頁，有新版 PDF 就重新解析成 data/license/*.json。
安全機制：任何一洲下載或解析失敗、或國家數量異常減少，就保留舊資料，並把原因寫進 data/license/status.json。"""
import base64, datetime, hashlib, html, json, os, re, sys, tempfile, time, urllib.parse, urllib.request
sys.path.insert(0, os.path.dirname(__file__))
from parse_license_pdfs import region_json, REGIONS, PARSER_VERSION

SRC = 'https://www.thb.gov.tw/News_Download.aspx?n=561&sms=12823'
OUT = os.path.join(os.path.dirname(__file__), '..', 'data', 'license')
UA = {'User-Agent': 'Mozilla/5.0 calc-license-sync'}
ORDER = [('中南美洲', 'latam'), ('北美洲', 'na'), ('澳洲及大洋洲', 'oce'), ('大洋洲', 'oce'), ('亞洲', 'asia'), ('歐洲', 'eu'), ('非洲', 'africa')]   # 中南美洲要在北美洲前面比對

def get(url, tries=3):
    last = None
    for i in range(tries):
        try:
            return urllib.request.urlopen(urllib.request.Request(urllib.parse.quote(url, safe=":/?&=%#+;,@!$'()*[]~._-"), headers=UA), timeout=120).read()
        except Exception as e:
            last = e; time.sleep(3 * (i + 1))
    raise last

def now(): return datetime.datetime.now(datetime.timezone.utc).strftime('%Y-%m-%dT%H:%M:%SZ')
def write(name, obj): json.dump(obj, open(os.path.join(OUT, name), 'w', encoding='utf-8'), ensure_ascii=False, indent=1 if name != 'status.json' else 1)
def status(ok, msg, **kw): write('status.json', dict(ok=ok, message=msg, syncedAt=now(), **kw))

def region_of(text):
    for kw, key in ORDER:
        if kw in text: return key
    return None

def find_links(page):
    found = {}
    for m in re.finditer(r'<a\b[^>]*?href\s*=\s*["\']([^"\']+)["\'][^>]*>(.*?)</a>', page, re.S | re.I):
        href, label = html.unescape(m.group(1)), re.sub(r'<[^>]+>', '', html.unescape(m.group(2))).strip()
        if not re.search(r'download|\.pdf', href, re.I): continue
        names = [label, urllib.parse.unquote(href)]
        q = urllib.parse.parse_qs(urllib.parse.urlparse(href).query)       # Download.ashx?...&n=<base64 檔名>
        for v in q.get('n', []):
            try: names.append(base64.b64decode(v + '=' * (-len(v) % 4)).decode('utf-8', 'ignore'))
            except Exception: pass
        key = next((region_of(n) for n in names if region_of(n)), None)
        if key and key not in found: found[key] = (urllib.parse.urljoin(SRC, href), ' / '.join(n for n in names if n)[:80])
    return found

try:
    os.makedirs(OUT, exist_ok=True)
    mpath = os.path.join(OUT, 'manifest.json')
    man = json.load(open(mpath, encoding='utf-8')) if os.path.exists(mpath) else {}
    page = get(SRC).decode('utf-8', 'ignore')
    links = find_links(page)
    if not links:
        status(False, '下載頁沒找到各洲 PDF 連結（網頁改版？），保留舊資料', pageLen=len(page)); sys.exit(0)
    changed, problems, report = [], [], {}
    for key, name in REGIONS:
        if key not in links:
            problems.append(name + '：下載頁找不到連結'); continue
        url, label = links[key]
        try:
            data = get(url)
            if not data.startswith(b'%PDF'): raise RuntimeError('下載內容不是 PDF')
            sha = hashlib.sha256(data).hexdigest()
            report[key] = {'file': label, 'sha': sha[:12]}
            if man.get(key) == sha and man.get('_parser') == PARSER_VERSION: continue
            with tempfile.NamedTemporaryFile(suffix='.pdf', delete=False) as tf: tf.write(data); tmp = tf.name
            new = region_json(key, name, tmp); os.unlink(tmp)
            oldp = os.path.join(OUT, key + '.json')
            old_n = len(json.load(open(oldp, encoding='utf-8'))['countries']) if os.path.exists(oldp) else 0
            if len(new['countries']) < max(5, int(old_n * 0.7)):
                problems.append(f'{name}：新版只解析出 {len(new["countries"])} 筆（原 {old_n}），疑似格式改變，保留舊資料'); continue
            new['sha'] = sha
            json.dump(new, open(oldp, 'w', encoding='utf-8'), ensure_ascii=False, separators=(',', ':'))
            man[key] = sha; changed.append(f'{name}（{len(new["countries"])} 筆，版本 {new["ver"] or "?"}）')
        except Exception as e:
            problems.append(f'{name}：{type(e).__name__}: {str(e)[:80]}')
    idx = {'source': SRC, 'regions': []}
    for key, name in REGIONS:
        p = os.path.join(OUT, key + '.json')
        if os.path.exists(p):
            d = json.load(open(p, encoding='utf-8')); idx['regions'].append({'key': key, 'name': name, 'ver': d.get('ver', ''), 'count': len(d['countries'])})
    man['_parser'] = PARSER_VERSION
    json.dump(man, open(mpath, 'w', encoding='utf-8'), indent=1)
    write('index.json', idx)
    msg = ('有更新：' + '、'.join(changed)) if changed else '已檢查，沒有新版'
    if problems: msg += '；注意：' + '；'.join(problems)
    status(not problems, msg, links={k: v[1] for k, v in links.items()}, files=report)
except Exception as e:
    try: status(False, f'同步失敗：{type(e).__name__}: {str(e)[:120]}，保留舊資料')
    except Exception: pass
sys.exit(0)
