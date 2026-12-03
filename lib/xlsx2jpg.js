// Excel → JPG：.xlsx / .xlsm 用 ExcelJS 讀取樣式（底色、框線、字型、合併儲存格…）；.xls / .csv 用 SheetJS（無樣式）。
// 直接用 Canvas 繪製，每個工作表輸出一張（或多張）JPG。全程在瀏覽器本機執行。
(function () {
    const FONT = '"Microsoft JhengHei","PingFang TC","Noto Sans TC","Heiti TC",sans-serif';
    const THEME = ['FFFFFF', '000000', 'E7E6E6', '44546A', '4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47'];
    const IDX = '000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF 000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF 800000 008000 000080 808000 800080 008080 C0C0C0 808080 9999FF 993366 FFFFCC CCFFFF 660066 FF8080 0066CC CCCCFF 000080 FF00FF FFFF00 00FFFF 800080 800000 008080 0000FF 00CCFF CCFFFF CCFFCC FFFF99 99CCFF FF99CC CC99FF FFCC99 3366FF 33CCCC 99CC00 FFCC00 FF9900 FF6600 666699 969696 003366 339966 003300 333300 993300 993366 333399 333333'.split(' ');
    const INDEXED = new Proxy({}, { get: (_, k) => (+k >= 64 ? '000000' : IDX[+k]) });
    const BORDER_W = { thin: 1, hair: 1, dotted: 1, dashed: 1, mediumDashed: 2, medium: 2, thick: 3, double: 3 };

    function tint(hex, t) {
        let r = parseInt(hex.slice(0, 2), 16), g = parseInt(hex.slice(2, 4), 16), b = parseInt(hex.slice(4, 6), 16);
        const f = c => Math.round(t < 0 ? c * (1 + t) : c * (1 - t) + 255 * t);
        return '#' + [f(r), f(g), f(b)].map(v => Math.max(0, Math.min(255, v)).toString(16).padStart(2, '0')).join('');
    }
    function color(c, dflt) {
        if (!c) return dflt || null;
        if (c.argb) return '#' + c.argb.slice(-6);
        if (c.theme != null) return tint(THEME[c.theme] || '000000', c.tint || 0);
        if (c.indexed != null) return '#' + INDEXED[c.indexed];
        return dflt || null;
    }
    const colLetter = n => { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };
    function decodeCol(s) { let n = 0; for (const ch of s) n = n * 26 + ch.charCodeAt(0) - 64; return n; }
    function parseRange(a) {
        const m = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(a); if (!m) return null;
        return { c1: decodeCol(m[1]), r1: +m[2], c2: decodeCol(m[3]), r2: +m[4] };
    }

    function fmt(value, numFmt) {
        try {
            if (value instanceof Date) value = value.getTime() / 86400000 + 25569;
            if (typeof value === 'number') return XLSX.SSF.format(numFmt && numFmt !== 'General' ? numFmt : 'General', value);
        } catch (e) { }
        return String(value);
    }
    function cellText(cell) {
        let v = cell.value;
        if (v == null) return '';
        if (typeof v === 'object' && !(v instanceof Date)) {
            if (v.richText) return v.richText.map(t => t.text).join('');
            if ('result' in v || v.formula || v.sharedFormula) v = v.result == null ? '' : v.result;
            else if (v.error) return v.error;
            else if (v.text != null) return String(v.text);
            else if (v.hyperlink) return String(v.hyperlink);
        }
        if (typeof v === 'object' && !(v instanceof Date)) return v.error || '';
        if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
        return fmt(v, cell.numFmt);
    }


    // ---------- 自行解析圖片（ExcelJS 對圖片支援不完整，這裡直接讀 xlsx 內的 drawing XML）----------
    const XD = (el, n) => Array.from(el.children).filter(k => k.localName === n);
    const X1 = (el, n) => (el ? XD(el, n)[0] : null);
    const deep = (el, n) => Array.from(el.getElementsByTagNameNS('*', n));
    function dirname(p) { return p.slice(0, p.lastIndexOf('/') + 1); }
    function resolve(base, target) {
        if (target.startsWith('/')) return target.slice(1);
        const parts = (dirname(base) + target).split('/'); const out = [];
        parts.forEach(x => { if (x === '..') out.pop(); else if (x !== '.' && x !== '') out.push(x); });
        return out.join('/');
    }
    async function relsOf(zip, path) {
        const rp = dirname(path) + '_rels/' + path.split('/').pop() + '.rels', f = zip.file(rp), map = {};
        if (!f) return map;
        const doc = new DOMParser().parseFromString(await f.async('string'), 'application/xml');
        deep(doc, 'Relationship').forEach(r => { map[r.getAttribute('Id')] = resolve(path, r.getAttribute('Target')); });
        return map;
    }
    async function loadBitmap(zip, path, hintW, hintH) {
        const f = zip.file(path); if (!f) return null;
        const ext = path.split('.').pop().toLowerCase();
        const u8 = await f.async('uint8array');
        try {
            if (['png', 'jpg', 'jpeg', 'gif', 'bmp'].includes(ext)) return await createImageBitmap(new Blob([u8], { type: 'image/' + (ext === 'jpg' ? 'jpeg' : ext) }));
            if ((ext === 'emf' || ext === 'wmf') && window.metaToPng) {
                const png = await window.metaToPng(u8, ext, Math.round((hintW || 0) * 15), Math.round((hintH || 0) * 15), null);
                if (!png) return null;
                const blob = png instanceof Blob ? png : (png.blob || new Blob([png], { type: 'image/png' }));
                return await createImageBitmap(blob);
            }
        } catch (e) { }
        return null;
    }
    async function readDrawings(zip) {
        const bySheet = {};
        const parser = new DOMParser();
        const wbF = zip.file('xl/workbook.xml'); if (!wbF) return bySheet;
        const wbDoc = parser.parseFromString(await wbF.async('string'), 'application/xml');
        const wbRels = await relsOf(zip, 'xl/workbook.xml');
        for (const sh of deep(wbDoc, 'sheet')) {
            const name = sh.getAttribute('name'), rid = sh.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id') || sh.getAttribute('r:id');
            const spath = wbRels[rid]; if (!spath || !zip.file(spath)) continue;
            const sDoc = parser.parseFromString(await zip.file(spath).async('string'), 'application/xml');
            const dEl = deep(sDoc, 'drawing')[0]; if (!dEl) continue;
            const drid = dEl.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id') || dEl.getAttribute('r:id');
            const dpath = (await relsOf(zip, spath))[drid]; if (!dpath || !zip.file(dpath)) continue;
            const dDoc = parser.parseFromString(await zip.file(dpath).async('string'), 'application/xml');
            const drels = await relsOf(zip, dpath);
            const list = [];
            const num = (el, n) => { const e = X1(el, n); return e ? +e.textContent : 0; };
            const marker = el => el ? { c: num(el, 'col'), r: num(el, 'row'), xo: num(el, 'colOff') / 9525, yo: num(el, 'rowOff') / 9525 } : null;
            for (const anc of Array.from(dDoc.documentElement.children)) {
                const kind = anc.localName; if (!/Anchor$/.test(kind)) continue;
                const A = { t: null, b: null, w: 0, h: 0, abs: null };
                if (kind === 'twoCellAnchor') { A.t = marker(X1(anc, 'from')); A.b = marker(X1(anc, 'to')); }
                else if (kind === 'oneCellAnchor') { A.t = marker(X1(anc, 'from')); const e = X1(anc, 'ext'); A.w = e ? +e.getAttribute('cx') / 9525 : 0; A.h = e ? +e.getAttribute('cy') / 9525 : 0; }
                else if (kind === 'absoluteAnchor') { const p = X1(anc, 'pos'), e = X1(anc, 'ext'); A.abs = { x: +p.getAttribute('x') / 9525, y: +p.getAttribute('y') / 9525 }; A.w = +e.getAttribute('cx') / 9525; A.h = +e.getAttribute('cy') / 9525; }
                // 找出這個錨點內的所有圖片（含群組內的）
                const pics = deep(anc, 'pic');
                const grp = X1(anc, 'grpSp');
                let gx = null;
                if (grp) {
                    const xf = X1(X1(grp, 'grpSpPr'), 'xfrm');
                    if (xf) { const o = X1(xf, 'off'), e = X1(xf, 'ext'), co = X1(xf, 'chOff'), ce = X1(xf, 'chExt'); if (co && ce && +ce.getAttribute('cx') > 0) gx = { cx: +co.getAttribute('x'), cy: +co.getAttribute('y'), cw: +ce.getAttribute('cx'), ch: +ce.getAttribute('cy') }; }
                }
                for (const pic of pics) {
                    const blip = deep(pic, 'blip')[0]; if (!blip) continue;
                    const rid2 = blip.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'embed') || blip.getAttribute('r:embed');
                    const mpath = drels[rid2]; if (!mpath) continue;
                    let frac = { x: 0, y: 0, w: 1, h: 1 };
                    if (gx && pic.parentNode !== anc) {
                        const xf = X1(X1(pic, 'spPr'), 'xfrm');
                        if (xf) { const o = X1(xf, 'off'), e = X1(xf, 'ext'); frac = { x: (+o.getAttribute('x') - gx.cx) / gx.cw, y: (+o.getAttribute('y') - gx.cy) / gx.ch, w: +e.getAttribute('cx') / gx.cw, h: +e.getAttribute('cy') / gx.ch }; }
                    }
                    const sr = deep(pic, 'srcRect')[0];
                    const crop = sr ? { l: +(sr.getAttribute('l') || 0) / 1e5, t: +(sr.getAttribute('t') || 0) / 1e5, r: +(sr.getAttribute('r') || 0) / 1e5, b: +(sr.getAttribute('b') || 0) / 1e5 } : null;
                    const bmp = await loadBitmap(zip, mpath, A.w * frac.w, A.h * frac.h);
                    if (bmp) list.push({ bmp, t: A.t, b: A.b, w: A.w, h: A.h, abs: A.abs, frac, crop });
                }
            }
            if (list.length) bySheet[name] = list;
        }
        return bySheet;
    }
    // ExcelJS 對特殊的 drawing 結構會讀取失敗，所以先把 <drawing> 標籤拿掉再交給它（圖片由上面自行處理）
    async function stripDrawings(zip) {
        for (const f of Object.keys(zip.files)) {
            if (/^xl\/worksheets\/sheet[^/]*\.xml$/.test(f)) {
                const x = await zip.file(f).async('string');
                const y = x.replace(/<(\w+:)?drawing\b[^>]*\/>/g, '').replace(/<(\w+:)?legacyDrawing\b[^>]*\/>/g, '');
                if (x !== y) zip.file(f, y);
            }
        }
        Object.keys(zip.files).forEach(f => { if (/^xl\/drawings\//.test(f) && !zip.files[f].dir) zip.remove(f); });
        return zip.generateAsync({ type: 'arraybuffer' });
    }

    // ---------- 讀取成共同的資料模型 ----------
    async function modelsFromXlsx(buf) {
        let pics = {}, clean = buf;
        try { const zip = await JSZip.loadAsync(buf); pics = await readDrawings(zip); clean = await stripDrawings(zip); } catch (e) { console.warn("drawing:", e && e.message); pics = {}; clean = buf; }
        const wb = new ExcelJS.Workbook();
        await wb.xlsx.load(clean);
        const out = [];
        const sheets = [];
        wb.eachSheet(ws => { sheets.push(ws); });
        for (const ws of sheets) {
            if (ws.state && ws.state !== 'visible') continue;
            const nr = ws.rowCount, nc = ws.columnCount;
            if (!nr || !nc) continue;
            const dcw = (ws.properties && ws.properties.defaultColWidth) || 8.43;
            const drh = (ws.properties && ws.properties.defaultRowHeight) || 15;
            const colW = [], hidC = [], rowH = [], hidR = [];
            for (let c = 1; c <= nc; c++) { const col = ws.getColumn(c); colW[c] = Math.round(((col.width || dcw) * 7 + 5)); hidC[c] = !!col.hidden; }
            const merges = ((ws.model && ws.model.merges) || []).map(parseRange).filter(Boolean);
            const cells = [];
            for (let r = 1; r <= nr; r++) {
                const row = ws.getRow(r); hidR[r] = !!row.hidden; rowH[r] = row.height ? row.height * 96 / 72 : null; cells[r] = [];
                for (let c = 1; c <= nc; c++) {
                    const cell = row.getCell(c);
                    const text = cellText(cell);
                    const st = { font: cell.font || {}, fill: cell.fill, border: cell.border || {}, al: cell.alignment || {} };
                    const isNum = typeof cell.value === 'number' || (cell.value && typeof cell.value === 'object' && typeof cell.value.result === 'number') || cell.value instanceof Date;
                    cells[r][c] = { text, st, isNum, d: (st.fill && st.fill.type === 'pattern') || Object.keys(st.border).length > 0 };
                }
            }
            const view = (ws.views && ws.views[0]) || {};
            const images = pics[ws.name] || [];
            const ps = ws.pageSetup || {};
            let area = null; const am = /([A-Z]+\d+:[A-Z]+\d+)/.exec(String(ps.printArea || '')); if (am) area = parseRange(am[1]);
            out.push({ name: ws.name, nr, nc, colW, hidC, rowH, hidR, drh: drh * 96 / 72, merges, cells, grid: false, images, page: { orient: ps.orientation, paper: ps.paperSize, fit: !!ps.fitToPage, fw: ps.fitToWidth == null ? 1 : ps.fitToWidth, fh: ps.fitToHeight == null ? 1 : ps.fitToHeight, scale: ps.scale || 100, mg: ps.margins, hc: !!ps.horizontalCentered, vc: !!ps.verticalCentered, area } });
        }
        return out;
    }

    function modelsFromSheetJS(wb) {
        const out = [];
        wb.SheetNames.forEach((name, idx) => {
            const ws = wb.Sheets[name]; if (!ws || !ws['!ref']) return;
            const meta = (wb.Workbook && wb.Workbook.Sheets && wb.Workbook.Sheets[idx]) || {};
            if (meta.Hidden) return;
            const rg = XLSX.utils.decode_range(ws['!ref']);
            const nr = rg.e.r + 1, nc = rg.e.c + 1;
            const colW = [], hidC = [], rowH = [], hidR = [], cells = [];
            for (let c = 1; c <= nc; c++) { const ci = (ws['!cols'] || [])[c - 1] || {}; colW[c] = Math.round(ci.wpx || (ci.wch ? ci.wch * 7 + 5 : 64)); hidC[c] = !!ci.hidden; }
            for (let r = 1; r <= nr; r++) {
                const ri = (ws['!rows'] || [])[r - 1] || {}; rowH[r] = ri.hpx || null; hidR[r] = !!ri.hidden; cells[r] = [];
                for (let c = 1; c <= nc; c++) {
                    const x = ws[XLSX.utils.encode_cell({ r: r - 1, c: c - 1 })];
                    cells[r][c] = { text: x ? (x.w != null ? x.w : (x.v == null ? '' : String(x.v))) : '', st: { font: {}, border: {}, al: {} }, isNum: !!x && x.t === 'n', d: false };
                }
            }
            const merges = (ws['!merges'] || []).map(m => ({ c1: m.s.c + 1, r1: m.s.r + 1, c2: m.e.c + 1, r2: m.e.r + 1 }));
            out.push({ name, nr, nc, colW, hidC, rowH, hidR, drh: 20, merges, cells, grid: true, page: { orient: 'portrait', paper: 9, fit: true, fw: 1, fh: 0, scale: 100, mg: null, area: null } });
        });
        return out;
    }

    // ---------- 繪製 ----------
    const mctx = document.createElement('canvas').getContext('2d');
    function fontStr(f, s) {
        const size = (f.size || 11) * 96 / 72 * s;
        return `${f.italic ? 'italic ' : ''}${f.bold ? 'bold ' : ''}${size}px ${f.name ? '"' + f.name + '",' : ''}${FONT}`;
    }
    function wrapLines(ctx, text, maxW) {
        const lines = [];
        text.split(/\r?\n/).forEach(par => {
            let cur = '';
            for (const ch of par) {
                if (cur && ctx.measureText(cur + ch).width > maxW) { lines.push(cur); cur = ch; } else cur += ch;
            }
            lines.push(cur);
        });
        return lines;
    }

    function layout(m) {
        // 自動列高：沒有指定列高、且有「自動換行」的列，依內容計算
        const mergedSlave = new Set();
        const mergeAt = {};
        m.merges.forEach(g => { mergeAt[g.r1 + ',' + g.c1] = g; for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) if (r !== g.r1 || c !== g.c1) mergedSlave.add(r + ',' + c); });
        const H = [];
        for (let r = 1; r <= m.nr; r++) {
            if (m.hidR[r]) { H[r] = 0; continue; }
            let h = m.rowH[r];
            if (h == null) {
                h = m.drh;
                for (let c = 1; c <= m.nc; c++) {
                    const cell = m.cells[r][c];
                    if (!cell.text || m.hidC[c] || mergedSlave.has(r + ',' + c) || mergeAt[r + ',' + c]) continue;
                    const f = cell.st.font || {}; const size = (f.size || 11) * 96 / 72;
                    if (cell.st.al && cell.st.al.wrapText) {
                        mctx.font = fontStr(f, 1);
                        const n = wrapLines(mctx, cell.text, m.colW[c] - 6).length;
                        h = Math.max(h, n * size * 1.25 + 4);
                    } else h = Math.max(h, size * 1.25 + 4);
                }
            }
            H[r] = h;
        }
        const W = []; for (let c = 1; c <= m.nc; c++) W[c] = m.hidC[c] ? 0 : m.colW[c];
        const Xa = [0], Ya = [0];
        for (let c = 1; c <= m.nc; c++) Xa[c] = Xa[c - 1] + W[c];
        for (let r = 1; r <= m.nr; r++) Ya[r] = Ya[r - 1] + H[r];
        return { H, W, mergeAt, mergedSlave, Xa, Ya };
    }

    function renderRows(m, L, r1, r2, c1, c2, s) {
        const X = []; X[c1 - 1] = 0;
        for (let c = c1; c <= c2; c++) X[c] = X[c - 1] + L.W[c];
        let y = 0; const rowY = {}; for (let r = r1; r <= r2; r++) { rowY[r] = y; y += L.H[r]; }
        const totalW = X[c2], totalH = y;
        const cv = document.createElement('canvas');
        cv.width = Math.max(1, Math.ceil(totalW * s)); cv.height = Math.max(1, Math.ceil(totalH * s));
        const ctx = cv.getContext('2d');
        ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, cv.width, cv.height);
        const rectOf = (r, c, g) => {
            const rr2 = g ? g.r2 : r, cc2 = g ? Math.min(g.c2, c2) : c;
            const top = rowY[r]; let hgt = 0; for (let k = r; k <= Math.min(rr2, r2); k++) hgt += L.H[k];
            return { x: X[c - 1], y: top, w: X[cc2] - X[c - 1], h: hgt };
        };
        // 1) 底色
        for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) {
            if (!L.H[r] || !L.W[c] || L.mergedSlave.has(r + ',' + c)) continue;
            const cell = m.cells[r][c], f = cell.st.fill;
            if (f && f.type === 'pattern' && f.pattern && f.pattern !== 'none') {
                const col = color(f.fgColor, f.pattern === 'solid' ? null : '#000000');
                if (col) {
                    const q = rectOf(r, c, L.mergeAt[r + ',' + c]);
                    ctx.globalAlpha = f.pattern === 'solid' ? 1 : (/dark/i.test(f.pattern) ? 0.6 : /gray0625|gray125/.test(f.pattern) ? 0.12 : 0.3);
                    ctx.fillStyle = col; ctx.fillRect(q.x * s, q.y * s, q.w * s, q.h * s); ctx.globalAlpha = 1;
                }
            }
        }
        // 2) 格線
        if (m.grid) {
            ctx.strokeStyle = '#d4d4d4'; ctx.lineWidth = 1; ctx.beginPath();
            for (let c = c1 - 1; c <= c2; c++) { const xx = Math.round(X[c] * s) + .5; ctx.moveTo(xx, 0); ctx.lineTo(xx, cv.height); }
            for (let r = r1; r <= r2 + 1; r++) { const yy = Math.round((r <= r2 ? rowY[r] : totalH) * s) + .5; ctx.moveTo(0, yy); ctx.lineTo(cv.width, yy); }
            ctx.stroke();
            // 被底色覆蓋的格線，補回（與 Excel 相同：有底色的格子不顯示格線）
            for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) {
                const f = m.cells[r][c].st.fill;
                if (L.H[r] && L.W[c] && f && f.type === 'pattern' && f.pattern === 'solid' && !L.mergedSlave.has(r + ',' + c)) {
                    const col = color(f.fgColor, null); if (!col) continue; const q = rectOf(r, c, L.mergeAt[r + ',' + c]);
                    ctx.strokeStyle = col; ctx.lineWidth = 1; ctx.strokeRect(q.x * s + .5, q.y * s + .5, q.w * s - 1, q.h * s - 1);
                }
            }
        }
        // 3) 文字
        for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) {
            if (!L.H[r] || !L.W[c] || L.mergedSlave.has(r + ',' + c)) continue;
            const cell = m.cells[r][c]; if (!cell.text) continue;
            const g = L.mergeAt[r + ',' + c], q = rectOf(r, c, g), al = cell.st.al || {}, f = cell.st.font || {};
            const pad = 3, size = (f.size || 11) * 96 / 72;
            ctx.font = fontStr(f, s); ctx.fillStyle = color(f.color, '#000'); ctx.textBaseline = 'alphabetic';
            let h = al.horizontal; if (!h || h === 'general') h = cell.isNum ? 'right' : 'left';
            // 文字沒有換行時，可蓋到右邊的空白格（與 Excel 相同）
            let availW = q.w;
            if (!al.wrapText && !g && h === 'left') {
                for (let k = c + 1; k <= c2; k++) { if (!L.W[k]) continue; if (m.cells[r][k].text || L.mergeAt[r + ',' + k] || L.mergedSlave.has(r + ',' + k)) break; availW += L.W[k]; }
            }
            const rot = al.textRotation;
            if (rot === 'vertical' || (typeof rot === 'number' && rot > 0 && rot !== 0)) {
                ctx.save(); ctx.beginPath(); ctx.rect(q.x * s, q.y * s, q.w * s, q.h * s); ctx.clip();
                ctx.textAlign = 'center';
                if (rot === 'vertical') {
                    const chars = [...cell.text.replace(/\s+/g, '')], lh2 = size * 1.1 * s, tot = chars.length * lh2;
                    const vv = al.vertical || 'center'; let y0 = vv === 'top' ? q.y * s + 2 : vv === 'bottom' ? (q.y + q.h) * s - tot - 2 : q.y * s + (q.h * s - tot) / 2;
                    chars.forEach((ch, i) => ctx.fillText(ch, (q.x + q.w / 2) * s, y0 + i * lh2 + size * s * 0.95));
                } else {
                    const ang = rot <= 90 ? -rot : rot - 90; ctx.translate((q.x + q.w / 2) * s, (q.y + q.h / 2) * s); ctx.rotate(ang * Math.PI / 180);
                    ctx.textBaseline = 'middle'; ctx.fillText(cell.text.replace(/\s+/g, ' '), 0, 0);
                }
                ctx.restore(); continue;
            }
            const lines = al.wrapText ? wrapLines(ctx, cell.text, (q.w - pad * 2) * s) : cell.text.split(/\r?\n/).slice(0, 1);
            const lh = size * 1.25 * s, total = lines.length * lh;
            const v = al.vertical || 'bottom';
            let ty = v === 'top' ? q.y * s + 2 : v === 'center' || v === 'middle' ? q.y * s + (q.h * s - total) / 2 : (q.y + q.h) * s - total - 2;
            ctx.save(); ctx.beginPath(); ctx.rect(q.x * s, q.y * s, availW * s, q.h * s); ctx.clip();
            lines.forEach((ln, i) => {
                const tw = ctx.measureText(ln).width; let tx;
                if (h === 'right') tx = (q.x + q.w - pad) * s - tw; else if (h === 'center' || h === 'centerContinuous') tx = q.x * s + (q.w * s - tw) / 2; else tx = (q.x + pad) * s;
                const by = ty + i * lh + size * s * 1.02;
                ctx.fillText(ln, tx, by);
                if (f.underline) { ctx.fillRect(tx, by + 1.5 * s, tw, Math.max(1, s)); }
                if (f.strike) { ctx.fillRect(tx, by - size * s * .3, tw, Math.max(1, s)); }
            });
            ctx.restore();
        }
        // 4) 框線
        const line = (b, x1, y1, x2, y2) => {
            if (!b || !b.style) return;
            ctx.strokeStyle = color(b.color, '#000'); ctx.lineWidth = (BORDER_W[b.style] || 1) * s;
            ctx.setLineDash(b.style.includes('dash') || b.style === 'dotted' ? [3 * s, 2 * s] : []);
            ctx.beginPath(); ctx.moveTo(x1, y1); ctx.lineTo(x2, y2); ctx.stroke();
        };
        for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) {
            if (!L.H[r] || !L.W[c] || L.mergedSlave.has(r + ',' + c)) continue;
            const g = L.mergeAt[r + ',' + c], q = rectOf(r, c, g);
            const bd = m.cells[r][c].st.border || {};
            const br = g ? (m.cells[r][g.c2].st.border || {}) : bd, bb = g ? ((m.cells[g.r2] && m.cells[g.r2][c].st.border) || {}) : bd;
            const x1 = q.x * s, y1 = q.y * s, x2 = (q.x + q.w) * s, y2 = (q.y + q.h) * s;
            line(bd.top, x1, y1, x2, y1); line(bd.left, x1, y1, x1, y2); line(br.right, x2, y1, x2, y2); line(bb.bottom, x1, y2, x2, y2);
        }
        ctx.setLineDash([]);
        const x0 = L.Xa[c1 - 1], y0 = L.Ya[r1 - 1], y1 = L.Ya[r2];
        const px = (p) => (p.c <= m.nc ? L.Xa[p.c] : L.Xa[m.nc] + (p.c - m.nc) * 64) + p.xo, py = (p) => (p.r <= m.nr ? L.Ya[p.r] : L.Ya[m.nr] + (p.r - m.nr) * 20) + p.yo;
        (m.images || []).forEach(im => {
            let ax, ay, aw, ah;
            if (im.abs) { ax = im.abs.x; ay = im.abs.y; aw = im.w; ah = im.h; }
            else { ax = px(im.t); ay = py(im.t); aw = im.b ? px(im.b) - ax : im.w; ah = im.b ? py(im.b) - ay : im.h; }
            const f = im.frac || { x: 0, y: 0, w: 1, h: 1 };
            const rx = ax + f.x * aw - x0, ry = ay + f.y * ah - y0, rw = f.w * aw, rh = f.h * ah;
            if (!(rw > 0 && rh > 0)) return;
            if (ry + y0 + rh <= y0 || ry >= y1 - y0 || rx + rw <= 0 || rx >= totalW) return;
            ctx.save(); ctx.beginPath(); ctx.rect(0, 0, totalW * s, totalH * s); ctx.clip();
            try {
                if (im.crop) { const bw = im.bmp.width, bh = im.bmp.height, c = im.crop; ctx.drawImage(im.bmp, c.l * bw, c.t * bh, bw * (1 - c.l - c.r), bh * (1 - c.t - c.b), rx * s, ry * s, rw * s, rh * s); }
                else ctx.drawImage(im.bmp, rx * s, ry * s, rw * s, rh * s);
            } catch (e) { }
            ctx.restore();
        });
        return cv;
    }

    async function toBlob(cv) { return new Promise((res, rej) => cv.toBlob(b => b ? res(b) : rej(new Error('無法輸出 JPG')), 'image/jpeg', 0.92)); }

    function decodeCsv(buf) {
        const u8 = new Uint8Array(buf);
        try { return new TextDecoder('utf-8', { fatal: true }).decode(u8); } catch (e) { return new TextDecoder('big5').decode(u8); }
    }

    async function convert(file, base, scale, ui, safeName) {
        const ext = file.name.split('.').pop().toLowerCase();
        const buf = await file.arrayBuffer();
        let models;
        if (ext === 'xlsx' || ext === 'xlsm') {
            try { models = await modelsFromXlsx(buf); }
            catch (e) { throw new Error('讀取 Excel 失敗（檔案可能損毀或有密碼保護）：' + (e.message || e)); }
        } else {
            let wb;
            try { wb = ext === 'csv' ? XLSX.read(decodeCsv(buf), { type: 'string' }) : XLSX.read(buf, { type: 'array', cellStyles: true }); }
            catch (e) { throw new Error('讀取 Excel 失敗（檔案可能損毀或有密碼保護）：' + (e.message || e)); }
            models = modelsFromSheetJS(wb);
        }
        if (!models.length) throw new Error('這個 Excel 沒有可轉換的內容（沒有資料，或工作表全被隱藏）');
        const out = [];
        const PAPER = { 1: [8.5, 11], 5: [8.5, 14], 7: [7.25, 10.5], 8: [11.69, 16.54], 9: [8.27, 11.69], 11: [5.83, 8.27], 13: [7.17, 10.12] };
        for (const m of models) {
            ui.set(`⏳ 轉換中… 工作表「${m.name}」`);
            const L = layout(m), pg = m.page || {};
            // 列印範圍：有設定就用設定；否則用「有內容或有格式」的範圍
            let r1 = 1, r2 = 0, c1 = 1, c2 = 0;
            if (pg.area) { r1 = pg.area.r1; r2 = Math.min(pg.area.r2, m.nr); c1 = pg.area.c1; c2 = Math.min(pg.area.c2, m.nc); }
            else {
                r1 = m.nr + 1; c1 = m.nc + 1;
                for (let r = 1; r <= m.nr; r++) for (let c = 1; c <= m.nc; c++) { const k = m.cells[r][c]; if (k.text || k.d) { r2 = Math.max(r2, r); c2 = Math.max(c2, c); r1 = Math.min(r1, r); c1 = Math.min(c1, c); } }
                m.merges.forEach(g => { if (g.r2 <= m.nr && g.c2 <= m.nc && g.r2 > r2 && g.r1 <= r2) { /* 合併範圍已含於內容 */ } });
            }
            if (r2 < r1 || c2 < c1) continue;
            let cW = 0; for (let c = c1; c <= c2; c++) cW += L.W[c];
            let cH = 0; for (let r = r1; r <= r2; r++) cH += L.H[r];
            if (!cW || !cH) continue;
            // 紙張（預設 A4）、方向、邊界（英吋 → 96dpi 像素）
            let [pw, ph] = PAPER[pg.paper] || PAPER[9];
            if (pg.orient === 'landscape') [pw, ph] = [ph, pw];
            const mg = Object.assign({ left: .7, right: .7, top: .75, bottom: .75 }, pg.mg || {});
            const PW = pw * 96, PH = ph * 96, mL = mg.left * 96, mT = mg.top * 96;
            const aW = PW - (mg.left + mg.right) * 96, aH = PH - (mg.top + mg.bottom) * 96;
            let fit;
            if (pg.fit) { fit = 1; if (pg.fw !== 0) fit = Math.min(fit, aW / cW); if (pg.fh !== 0) fit = Math.min(fit, aH / cH); }
            else fit = (pg.scale || 100) / 100;
            if (cW * fit > aW) fit = aW / cW;        // 太寬時縮小到一頁寬（避免左右被切掉）
            fit = Math.max(fit, 0.05);
            // 依頁面高度分頁（以列為單位）
            const parts = []; let st = null, acc = 0, lastR = r1;
            for (let r = r1; r <= r2; r++) {
                if (!L.H[r]) continue;
                if (st == null) { st = r; acc = 0; }
                if (acc + L.H[r] * fit > aH && r > st) { parts.push([st, r - 1]); st = r; acc = 0; }
                acc += L.H[r] * fit; lastR = r;
            }
            if (st != null) parts.push([st, lastR]);
            let s = scale;
            if (PW * s * PH * s > 16e6) s = Math.sqrt(16e6 / (PW * PH));
            for (let i = 0; i < parts.length; i++) {
                const content = renderRows(m, L, parts[i][0], parts[i][1], c1, c2, s * fit);
                const cv = document.createElement('canvas'); cv.width = Math.ceil(PW * s); cv.height = Math.ceil(PH * s);
                const ctx = cv.getContext('2d'); ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, cv.width, cv.height);
                const ox = pg.hc ? (PW - cW * fit) / 2 : mL;
                let oy = mT;
                if (pg.vc && parts.length === 1) oy = (PH - cH * fit) / 2;
                ctx.drawImage(content, Math.round(ox * s), Math.round(oy * s));
                const tag = (models.length > 1 ? '_' + safeName(m.name) : '') + (parts.length > 1 ? '_' + (i + 1) : '');
                out.push({ name: base + tag + '.jpg', blob: await toBlob(cv) });
                cv.width = cv.height = content.width = content.height = 0;
            }
        }
        if (!out.length) throw new Error('這個 Excel 沒有可轉換的內容');
        return out;
    }
    window.XlsxToJpg = { convert };
})();
