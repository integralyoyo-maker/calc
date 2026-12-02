// Excel → JPG：.xlsx / .xlsm 用 ExcelJS 讀取樣式（底色、框線、字型、合併儲存格…）；.xls / .csv 用 SheetJS（無樣式）。
// 直接用 Canvas 繪製，每個工作表輸出一張（或多張）JPG。全程在瀏覽器本機執行。
(function () {
    const FONT = '"Microsoft JhengHei","PingFang TC","Noto Sans TC","Heiti TC",sans-serif';
    const THEME = ['FFFFFF', '000000', 'E7E6E6', '44546A', '4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47'];
    const INDEXED = { 8: '000000', 9: 'FFFFFF', 10: 'FF0000', 11: '00FF00', 12: '0000FF', 13: 'FFFF00', 14: 'FF00FF', 15: '00FFFF', 64: '000000' };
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
        if (c.indexed != null) return '#' + (INDEXED[c.indexed] || '000000');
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

    // ---------- 讀取成共同的資料模型 ----------
    async function modelsFromXlsx(buf) {
        const wb = new ExcelJS.Workbook();
        await wb.xlsx.load(buf);
        const out = [];
        wb.eachSheet(ws => {
            if (ws.state && ws.state !== 'visible') return;
            const nr = ws.rowCount, nc = ws.columnCount;
            if (!nr || !nc) return;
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
            out.push({ name: ws.name, nr, nc, colW, hidC, rowH, hidR, drh: drh * 96 / 72, merges, cells, grid: view.showGridLines !== false });
        });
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
            out.push({ name, nr, nc, colW, hidC, rowH, hidR, drh: 20, merges, cells, grid: true });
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
        return { H, W, mergeAt, mergedSlave };
    }

    function renderRows(m, L, r1, r2, s) {
        const X = [0], Y = [0];
        for (let c = 1; c <= m.nc; c++) X[c] = X[c - 1] + L.W[c];
        let y = 0; const rowY = {}; for (let r = r1; r <= r2; r++) { rowY[r] = y; y += L.H[r]; }
        const totalW = X[m.nc], totalH = y;
        const cv = document.createElement('canvas');
        cv.width = Math.max(1, Math.ceil(totalW * s)); cv.height = Math.max(1, Math.ceil(totalH * s));
        const ctx = cv.getContext('2d');
        ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, cv.width, cv.height);
        const rectOf = (r, c, g) => {
            const rr2 = g ? g.r2 : r, cc2 = g ? g.c2 : c;
            const top = rowY[r]; let hgt = 0; for (let k = r; k <= Math.min(rr2, r2); k++) hgt += L.H[k];
            return { x: X[c - 1], y: top, w: X[cc2] - X[c - 1], h: hgt };
        };
        // 1) 底色
        for (let r = r1; r <= r2; r++) for (let c = 1; c <= m.nc; c++) {
            if (!L.H[r] || !L.W[c] || L.mergedSlave.has(r + ',' + c)) continue;
            const cell = m.cells[r][c], f = cell.st.fill;
            if (f && f.type === 'pattern' && f.pattern === 'solid') {
                const col = color(f.fgColor, null);
                if (col) { const q = rectOf(r, c, L.mergeAt[r + ',' + c]); ctx.fillStyle = col; ctx.fillRect(q.x * s, q.y * s, q.w * s, q.h * s); }
            }
        }
        // 2) 格線
        if (m.grid) {
            ctx.strokeStyle = '#d4d4d4'; ctx.lineWidth = 1; ctx.beginPath();
            for (let c = 0; c <= m.nc; c++) { const xx = Math.round(X[c] * s) + .5; ctx.moveTo(xx, 0); ctx.lineTo(xx, cv.height); }
            for (let r = r1; r <= r2 + 1; r++) { const yy = Math.round((r <= r2 ? rowY[r] : totalH) * s) + .5; ctx.moveTo(0, yy); ctx.lineTo(cv.width, yy); }
            ctx.stroke();
            // 被底色覆蓋的格線，補回（與 Excel 相同：有底色的格子不顯示格線）
            for (let r = r1; r <= r2; r++) for (let c = 1; c <= m.nc; c++) {
                const f = m.cells[r][c].st.fill;
                if (L.H[r] && L.W[c] && f && f.type === 'pattern' && f.pattern === 'solid' && !L.mergedSlave.has(r + ',' + c)) {
                    const col = color(f.fgColor, null); if (!col) continue; const q = rectOf(r, c, L.mergeAt[r + ',' + c]);
                    ctx.strokeStyle = col; ctx.lineWidth = 1; ctx.strokeRect(q.x * s + .5, q.y * s + .5, q.w * s - 1, q.h * s - 1);
                }
            }
        }
        // 3) 文字
        for (let r = r1; r <= r2; r++) for (let c = 1; c <= m.nc; c++) {
            if (!L.H[r] || !L.W[c] || L.mergedSlave.has(r + ',' + c)) continue;
            const cell = m.cells[r][c]; if (!cell.text) continue;
            const g = L.mergeAt[r + ',' + c], q = rectOf(r, c, g), al = cell.st.al || {}, f = cell.st.font || {};
            const pad = 3, size = (f.size || 11) * 96 / 72;
            ctx.font = fontStr(f, s); ctx.fillStyle = color(f.color, '#000'); ctx.textBaseline = 'alphabetic';
            let h = al.horizontal; if (!h || h === 'general') h = cell.isNum ? 'right' : 'left';
            // 文字沒有換行時，可蓋到右邊的空白格（與 Excel 相同）
            let availW = q.w;
            if (!al.wrapText && !g && h === 'left') {
                for (let k = c + 1; k <= m.nc; k++) { if (!L.W[k]) continue; if (m.cells[r][k].text || L.mergeAt[r + ',' + k] || L.mergedSlave.has(r + ',' + k)) break; availW += L.W[k]; }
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
        for (let r = r1; r <= r2; r++) for (let c = 1; c <= m.nc; c++) {
            if (!L.H[r] || !L.W[c] || L.mergedSlave.has(r + ',' + c)) continue;
            const g = L.mergeAt[r + ',' + c], q = rectOf(r, c, g);
            const bd = m.cells[r][c].st.border || {};
            const br = g ? (m.cells[r][g.c2].st.border || {}) : bd, bb = g ? ((m.cells[g.r2] && m.cells[g.r2][c].st.border) || {}) : bd;
            const x1 = q.x * s, y1 = q.y * s, x2 = (q.x + q.w) * s, y2 = (q.y + q.h) * s;
            line(bd.top, x1, y1, x2, y1); line(bd.left, x1, y1, x1, y2); line(br.right, x2, y1, x2, y2); line(bb.bottom, x1, y2, x2, y2);
        }
        ctx.setLineDash([]);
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
        for (const m of models) {
            ui.set(`⏳ 轉換中… 工作表「${m.name}」`);
            const L = layout(m);
            let totalW = 0; for (let c = 1; c <= m.nc; c++) totalW += L.W[c];
            let s = scale;
            const MAXPX = 16e6, MAXSIDE = 12000;
            if (totalW * s > MAXSIDE) s = Math.max(1, MAXSIDE / totalW);
            // 依高度分段（列為單位），每段不超過畫布上限
            const maxH = Math.min(MAXSIDE, MAXPX / Math.max(1, totalW * s)) / s;
            const parts = []; let start = null, acc = 0;
            for (let r = 1; r <= m.nr; r++) {
                if (!L.H[r]) continue;
                if (start == null) { start = r; acc = 0; }
                if (acc + L.H[r] > maxH && r > start) { parts.push([start, r - 1]); start = r; acc = 0; }
                acc += L.H[r]; m._last = r;
            }
            if (start != null) parts.push([start, m._last]);
            if (!parts.length) continue;
            // 去掉尾端完全空白的列（有底色/框線的不算空白）
            const lastReal = (() => { for (let r = m.nr; r >= 1; r--) for (let c = 1; c <= m.nc; c++) { const k = m.cells[r][c]; if (k.text || k.d) return r; } return 0; })();
            if (!lastReal) continue;
            const last = parts[parts.length - 1]; if (last[1] > lastReal) last[1] = Math.max(last[0], lastReal);
            while (parts.length > 1 && parts[parts.length - 1][0] > lastReal) parts.pop();
            for (let i = 0; i < parts.length; i++) {
                const cv = renderRows(m, L, parts[i][0], parts[i][1], s);
                const tag = (models.length > 1 ? '_' + safeName(m.name) : '') + (parts.length > 1 ? '_' + (i + 1) : '');
                out.push({ name: base + tag + '.jpg', blob: await toBlob(cv) });
                cv.width = cv.height = 0;
            }
        }
        if (!out.length) throw new Error('這個 Excel 沒有可轉換的內容');
        return out;
    }
    window.XlsxToJpg = { convert };
})();
