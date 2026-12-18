#!/usr/bin/env python3
"""從「臺北市法規查詢系統」（臺北市政府法務局，政府網站資料開放宣告：可自由利用、須註明出處）
產生五部交通法規的：
  1. data/laws/hist/{pcode}.json   每條「某年某月某日修正前條文」（比對歷次版本全文，條文有變才列）
  2. data/laws/rel/{pcode}.json    每條相關解釋令函、相關大法官解釋
  3. data/laws/rel/{pcode}-j.json  每條相關裁判（只存清單與連結；裁判全文頁依 robots.txt 不抓）
遵守 robots.txt、每次請求間隔 1.2 秒。失敗時保留舊檔，狀態寫入 data/laws/hist/status.json。"""
import os, re, sys, json, time, html, hashlib, datetime, unicodedata, urllib.request, urllib.robotparser

ROOT = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..')
HIST = os.path.join(ROOT, 'data', 'laws', 'hist')
REL = os.path.join(ROOT, 'data', 'laws', 'rel')
os.makedirs(HIST, exist_ok=True); os.makedirs(REL, exist_ok=True)
BASE = 'https://laws.gov.taipei'
UA = 'calc-sync (personal study site; https://github.com/integralyoyo-maker/calc)'
LAWS = [  # (pcode, 法規名, 臺北市站代碼；None 表示用候選代碼依名稱確認)
    ('K0040012', '道路交通管理處罰條例', 'FL012454'),
    ('K0040013', '道路交通安全規則', 'FL012455'),
    ('K0040014', '違反道路交通管理事件統一裁罰基準及處理細則', 'FL004456'),
    ('D0080029', '道路交通標誌標線號誌設置規則', 'FL012456'),
    ('D0080090', '道路交通事故處理辦法', None),
]
CANDIDATES = ['FL012461', 'FL012443', 'FL012536'] + ['FL0124%02d' % i for i in range(57, 71)] + ['FL064194', 'FL075011', 'FL012599', 'FL029606']
WEEKLY_REL = True
now = datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=8))).strftime('%Y-%m-%d %H:%M')
log = []
def say(m): print(m); log.append(m)

rp = urllib.robotparser.RobotFileParser()
def load_robots():
    try:
        rb = urllib.request.urlopen(urllib.request.Request(BASE + '/robots.txt', headers={'User-Agent': UA}), timeout=60).read()
        rp.parse(rb.decode('utf-8', 'replace').splitlines())
        return True
    except Exception as e:
        say('robots.txt 讀取失敗：%r（為保險起見不抓取）' % e); return False

_last = [0.0]
def get(path, tries=3):
    url = BASE + path
    if not rp.can_fetch(UA, url): raise RuntimeError('robots.txt 不允許：' + path)
    last = None
    for i in range(tries):
        w = 1.2 - (time.time() - _last[0])
        if w > 0: time.sleep(w)
        try:
            _last[0] = time.time()
            return urllib.request.urlopen(urllib.request.Request(url, headers={'User-Agent': UA}), timeout=90).read().decode('utf-8', 'replace')
        except Exception as e:
            last = e; time.sleep(3 * (i + 1))
    raise last

def un(s): return html.unescape(re.sub(r'<[^>]+>', '', s)).strip()
def keyof(no): return re.sub(r'^第|條$', '', re.sub(r'\s', '', html.unescape(no)))
def norm(s): return re.sub(r'\s', '', unicodedata.normalize('NFKC', s))   # 全形／半形標點不算修正

def reflow(raw):
    """站上條文是固定 32 字折行：把折行接回，還原「項／款」。"""
    lines = [l for l in raw.replace('\r', '').split('\n')]
    lens = [len(l) for l in lines if len(l) >= 20]
    W = max(set(lens), key=lens.count) if lens else 32
    out = []; prev_full = False
    for line in lines:
        if not line.strip(): prev_full = False; continue
        cont = out and (line[0] in ' \u3000' or (prev_full and not out[-1].endswith(('。', '：'))
                        and not re.match(r'^([一二三四五六七八九十]+、|[（(][一二三四五六七八九十]+[）)])', line)))
        if cont: out[-1] += line.strip()
        else: out.append(line.strip())
        prev_full = len(line) >= W
    return out

def parse_articles(h):
    arts = {}
    for m in re.finditer(r'<li><div class="row">\s*<div class="col-no">(.*?)</div>(.*?)</div></li>', h, re.S):
        key = keyof(m.group(1)); body = m.group(2)
        t = re.search(r'<div class="law-articlepre">(.*?)</div>', body, re.S)
        if not t: continue
        links = set(re.findall(r'/LawRelate(Interpretation|Court|Judge)/', body))
        arts[key] = {'t': html.unescape(t.group(1)), 'rel': links}
    return arts

def parse_versions(info_html, lid):
    ds = sorted(set(re.findall(r'LawArticleContent/%s\?date=(\d{8})' % lid, info_html)))
    m = re.search(r'class="revision-content">(.*?)</span>', info_html, re.S)
    latest = None
    if m:
        mm = re.search(r'中華民國\s*(\d+)\s*年\s*(\d+)\s*月\s*(\d+)\s*日', un(m.group(1)))
        if mm: latest = '%04d%02d%02d' % (int(mm.group(1)) + 1911, int(mm.group(2)), int(mm.group(3)))
    return ds, latest

def fmt(d): return '%d年%d月%d日' % (int(d[:4]) - 1911, int(d[4:6]), int(d[6:]))

def parse_list(h):
    items = []
    for m in re.finditer(r'<div class="fx-tb">(.*?)</ul>', h, re.S):
        b = m.group(1)
        a = re.search(r'<a href="([^"]+)"[^>]*>(.*?)</a>', b, re.S)
        if not a: continue
        rest = re.findall(r'<li data-prefix="([^"]*)"[^>]*>(.*?)</li>', b, re.S)
        items.append((html.unescape(a.group(1)), un(a.group(2)), [(p.strip(), un(v) if False else html.unescape(re.sub(r'<[^>]+>', '', v)).strip()) for p, v in rest]))
    return items

def resolve_id(name, cands):
    for c in cands:
        try:
            h = get('/Law/LawSearch/LawInformation/' + c)
            t = re.search(r'<title>(.*?)</title>', h, re.S)
            say('  候選 %s = %s' % (c, t.group(1).split('|')[0].strip() if t else '?'))
            if t and t.group(1).split('|')[0].strip() == name: return c
        except Exception as e: say('候選 %s 失敗 %r' % (c, e))
    return None

def run_law(pcode, name, lid):
    if not lid:
        lid = resolve_id(name, CANDIDATES)
        if not lid: say(name + '：找不到臺北市站代碼，略過'); return
    say('== %s (%s)' % (name, lid))
    info = get('/Law/LawSearch/LawInformation/' + lid)
    ds, latest = parse_versions(info, lid)
    if not latest and not ds: say('  版本清單解析失敗，略過'); return
    versions = ds + ([latest] if latest and latest not in ds else [])
    versions = sorted(set(versions))
    meta_path = os.path.join(HIST, pcode + '.json')
    old = json.load(open(meta_path, encoding='utf-8')) if os.path.exists(meta_path) else {}
    texts, latest_arts = {}, None
    need_hist = old.get('_meta', {}).get('versions') != versions or old.get('_meta', {}).get('parser') != 3
    if need_hist:
        for d in versions:
            path = '/Law/LawSearch/LawArticleContent/%s' % lid + ('' if d == versions[-1] and d == latest else '?date=' + d)
            try: h = get(path)
            except Exception as e: say('  %s 失敗：%r' % (d, e)); raise
            a = parse_articles(h)
            if not a:
                dbg = os.path.join(HIST, '_debug'); os.makedirs(dbg, exist_ok=True)
                i = h.find('law-content'); open(os.path.join(dbg, '%s-%s.html' % (lid, d)), 'w', encoding='utf-8').write(h[max(i - 300, 0):i + 6000])
                say('  版本 %s 解析不到條文，略過（樣本已存 _debug）' % d); continue
            texts[d] = a
        versions = [d for d in versions if d in texts]
        if not versions: raise RuntimeError(name + ' 沒有任何版本可解析')
        latest_arts = texts[versions[-1]]
        hist = {}
        for i in range(1, len(versions)):
            p, c = texts[versions[i - 1]], texts[versions[i]]
            for k, v in c.items():
                if k in p and norm(p[k]['t']) != norm(v['t']) and norm(p[k]['t']):
                    hist.setdefault(k, []).append({'d': fmt(versions[i]), 'lines': reflow(p[k]['t'])})
        for k in hist: hist[k].reverse()
        hist['_meta'] = {'versions': versions, 'parser': 3, 'updated': now, 'source': '臺北市法規查詢系統（臺北市政府法務局）'}
        json.dump(hist, open(meta_path, 'w', encoding='utf-8'), ensure_ascii=False, separators=(',', ':'))
        say('  修正前條文：%d 條有舊版，共 %d 個版本' % (len(hist) - 1, len(versions)))
    else:
        say('  歷次版本沒變，沿用舊的修正前條文')
    # 相關解釋令函／大法官解釋／裁判（每次都重抓，內容會持續增加）
    if latest_arts is None:
        latest_arts = parse_articles(get('/Law/LawSearch/LawArticleContent/' + lid))
    rel, relj, cx = {'i': {}, 'c': {}}, {}, {}
    cx_text = {}
    for k, a in latest_arts.items():
        r = a['rel']
        try:
            if 'Interpretation' in r:
                its = parse_list(get('/Law/LawSearch/LawRelateInterpretation/%s?no=%s' % (lid, k)))
                rel['i'][k] = [[t, h.replace('/Law/Interpretation/Content/', ''), (next((v for p, v in rest if p.startswith('要')), ''))] for h, t, rest in its]
            if 'Court' in r:
                its = parse_list(get('/Law/LawSearch/LawRelateCourt/%s?no=%s' % (lid, k)))
                lst = []
                for h, t, rest in its:
                    cid = h.replace('/Law/Judge/CourtContent/', '')
                    txt = next((v for p, v in rest if p.replace(' ', '').startswith('解釋文')), '')
                    if txt: cx_text[cid] = txt
                    lst.append([t, cid])
                rel['c'][k] = lst
            if 'Judge' in r:
                its = parse_list(get('/Law/LawSearch/LawRelateJudge/%s?no=%s' % (lid, k)))
                relj[k] = [[t, h.replace('/Law/Judge/JudgeContent/', ''), (next((v for p, v in rest if p.startswith('案由')), ''))] for h, t, rest in its]
        except Exception as e:
            say('  第%s條相關資料失敗：%r' % (k, e))
            return
    rel['x'] = cx_text
    rel['jk'] = sorted(relj.keys()); rel['jn'] = {k: len(v) for k, v in relj.items()}
    rel['_meta'] = {'updated': now, 'lid': lid, 'source': '臺北市法規查詢系統（臺北市政府法務局）'}
    json.dump(rel, open(os.path.join(REL, pcode + '.json'), 'w', encoding='utf-8'), ensure_ascii=False, separators=(',', ':'))
    json.dump(relj, open(os.path.join(REL, pcode + '-j.json'), 'w', encoding='utf-8'), ensure_ascii=False, separators=(',', ':'))
    say('  相關：令函 %d 條、大法官 %d 條、裁判 %d 條' % (len(rel['i']), len(rel['c']), len(relj)))

def main():
    if not load_robots():
        open(os.path.join(HIST, 'status.json'), 'w', encoding='utf-8').write(json.dumps({'ok': False, 'time': now, 'message': 'robots.txt 讀取失敗'}, ensure_ascii=False)); return
    ok = True
    only = sys.argv[1:]
    for pcode, name, lid in LAWS:
        if only and pcode not in only: continue
        try: run_law(pcode, name, lid)
        except Exception as e: ok = False; say('%s 失敗：%r' % (name, e))
    open(os.path.join(HIST, 'status.json'), 'w', encoding='utf-8').write(json.dumps({'ok': ok, 'time': now, 'log': log}, ensure_ascii=False, indent=1))
main()
