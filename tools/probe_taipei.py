#!/usr/bin/env python3
"""探測臺北市法規查詢系統頁面結構（只抓少數頁面、遵守 robots.txt），結果存到 data/_probe/ 供開發時查看。"""
import os, time, urllib.request, urllib.robotparser, urllib.parse
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'data', '_probe')
os.makedirs(OUT, exist_ok=True)
BASE = 'https://laws.gov.taipei'
UA = 'calc-sync (personal study site; contact via GitHub integralyoyo-maker/calc)'
log = []
def get(url):
    req = urllib.request.Request(url, headers={'User-Agent': UA})
    return urllib.request.urlopen(req, timeout=60).read()
rp = urllib.robotparser.RobotFileParser()
try:
    rb = get(BASE + '/robots.txt')
    open(os.path.join(OUT, 'robots.txt'), 'wb').write(rb)
    rp.parse(rb.decode('utf-8', 'replace').splitlines())
    log.append('robots.txt OK ' + str(len(rb)))
except Exception as e:
    log.append('robots.txt ERR ' + repr(e)); rp = None
P = 'FL012454'
urls = {
 'info': f'/Law/LawSearch/LawInformation/{P}',
 'all_now': f'/Law/LawSearch/LawArticleContent/{P}',
 'all_20150520': f'/Law/LawSearch/LawArticleContent/{P}?date=20150520',
 'amend_20150520': f'/Law/LawSearch/LawArticleAmend/{P}?date=20150520',
 'interp65': f'/Law/LawSearch/LawRelateInterpretation/{P}?no=65',
 'judge65': f'/Law/LawSearch/LawRelateJudge/{P}?no=65',
 'court92': f'/Law/LawSearch/LawRelateCourt/{P}?no=92',
 'interp_item': '/Law/Interpretation/Content/FE098326',
}
for k, u in urls.items():
    full = BASE + u
    if rp is not None and not rp.can_fetch(UA, full):
        log.append(f'{k} DISALLOWED by robots'); continue
    try:
        b = get(full); open(os.path.join(OUT, k + '.html'), 'wb').write(b[:600000])
        log.append(f'{k} OK {len(b)}')
    except Exception as e:
        log.append(f'{k} ERR {e!r}')
    time.sleep(1.5)
open(os.path.join(OUT, 'log.txt'), 'w', encoding='utf-8').write('\n'.join(log))
print('\n'.join(log))
