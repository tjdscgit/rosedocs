/* ROSEdocs Sheets: spreadsheet on HyperFormula (formulas) + SheetJS (file formats) */
(() => {
  const { esc, icon, tb, toast, dialog, confirmBox, saveFile } = Q;
  const ROWH = 24, HDRW = 46, DEFW = 96;
  const colName = c => { let s = ''; c++; while (c) { const m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = (c - m - 1) / 26; } return s; };
  const addr = (r, c) => colName(c) + (r + 1);
  const parseAddr = a => { const m = /^\$?([A-Z]+)\$?(\d+)$/i.exec(a.trim()); if (!m) return null; let c = 0; for (const ch of m[1].toUpperCase()) c = c * 26 + ch.charCodeAt(0) - 64; return { r: +m[2] - 1, c: c - 1 }; };
  const NF = [['', 'General'], ['#,##0.00', 'Number'], ['"$"#,##0.00', 'Currency'], ['0.00%', 'Percent'], ['dd/mm/yyyy', 'Date'], ['d mmmm yyyy', 'Long date'], ['h:mm AM/PM', 'Time'], ['0.00E+00', 'Scientific'], ['# ?/?', 'Fraction']];
  const NB = '(?<![A-Za-z0-9_.])';
  const outsideQuotes = (f, fn) => f.split(/("(?:[^"]|"")*")/).map((p, i) => i % 2 ? p : fn(p)).join('');
  // HyperFormula treats TRUE/FALSE as functions; Excel files use bare words
  const toHF = v => typeof v === 'string' && v.startsWith('=') ? outsideQuotes(v, p => p.replace(new RegExp(NB + '(TRUE|FALSE)(?![A-Za-z0-9_.(])', 'gi'), '$1()')) : v;
  const fromHF = v => typeof v === 'string' && v.startsWith('=') ? outsideQuotes(v, p => p.replace(new RegExp(NB + '(TRUE|FALSE)\\(\\)', 'gi'), '$1')) : v;
  // move relative references in a formula by dr rows and dc columns (used by fill and sort)
  const shiftFormula = (f, dr, dc) => typeof f !== 'string' || !f.startsWith('=') ? f : outsideQuotes(f, p => p.replace(new RegExp(NB + '(\\$?)([A-Za-z]{1,3})(\\$?)(\\d+)(?![\\dA-Za-z_(!])', 'g'), (m, d1, col, d2, row) => {
    let c = 0; for (const ch of col.toUpperCase()) c = c * 26 + ch.charCodeAt(0) - 64; c--;
    const nc = d1 ? c : c + dc, nr = d2 ? +row - 1 : +row - 1 + dr;
    return nc < 0 || nr < 0 ? '#REF!' : d1 + colName(nc) + d2 + (nr + 1);
  }));
  const isErr = v => v && typeof v === 'object' && 'type' in v && 'value' in v;
  let FN = null;
  const fnNames = () => FN || (FN = (HyperFormula.getRegisteredFunctionNames ? HyperFormula.getRegisteredFunctionNames('enGB') : []).slice().sort());
  const cfg = { licenseKey: 'gpl-v3', dateFormats: ['DD/MM/YYYY', 'DD/MM/YY', 'YYYY-MM-DD', 'DD-MM-YYYY'], timeFormats: ['hh:mm', 'hh:mm:ss.sss'], currencySymbol: ['$', 'AUD', '€', '£'], useArrayArithmetic: true, maxRows: 1048576, maxColumns: 16384, precisionRounding: 10, smartRounding: true };

  function create(doc, payload) {
    const el = doc.el;
    el.innerHTML = `
      <div class="ribbon">
        <div class="grp">${tb('save', 'Save as…', 'save')}${tb('undo', 'Undo (Ctrl+Z)', 'undo')}${tb('redo', 'Redo (Ctrl+Y)', 'redo')}</div>
        <div class="grp">${tb('b', 'Bold (Ctrl+B)', 'bold')}${tb('i', 'Italic (Ctrl+I)', 'italic')}${tb('u', 'Underline (Ctrl+U)', 'underline')}
          <label class="tb clr" title="Text colour">${icon('color')}<span class="bar" style="background:#e4002b"></span><input type="color" data-k="fc" value="#e4002b" aria-label="Text colour"></label>
          <label class="tb clr" title="Fill colour">${icon('fill')}<span class="bar" style="background:#fff2a8"></span><input type="color" data-k="bg" value="#fff2a8" aria-label="Fill colour"></label>
          <select data-k="sz" title="Font size" aria-label="Font size" style="width:58px">${[8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36].map(z => `<option ${z === 11 ? 'selected' : ''}>${z}</option>`).join('')}</select>
          ${tb('borders', 'Borders around cells', 'table')}${tb('clearfmt', 'Clear formatting', 'clear')}</div>
        <div class="grp">${tb('al-left', 'Align left', 'left')}${tb('al-center', 'Centre', 'center')}${tb('al-right', 'Align right', 'right')}${tb('merge', 'Merge and centre (click again to unmerge)', 'merge')}</div>
        <div class="grp"><select data-k="nf" title="Number format" aria-label="Number format" style="width:112px">${NF.map(([v, l]) => `<option value='${v}'>${l}</option>`).join('')}</select>${tb('dec-', 'Fewer decimals', '<b style="font-size:12px">.0←</b>')}${tb('dec+', 'More decimals', '<b style="font-size:12px">.00→</b>')}</div>
        <div class="grp">${tb('rowAdd', 'Insert row above', 'rowAdd')}${tb('colAdd', 'Insert column left', 'colAdd')}${tb('rowDel', 'Delete rows', 'rowDel')}${tb('colDel', 'Delete columns', 'colDel')}${tb('freeze', 'Freeze top row', 'freeze')}</div>
        <div class="grp">${tb('sum', 'AutoSum', 'sum')}${tb('fx', 'Insert function', 'fx')}${tb('sortA', 'Sort A to Z', 'sortA')}${tb('sortZ', 'Sort Z to A', 'sortZ')}${tb('chart', 'Chart from selection', 'chart')}${tb('find', 'Find (Ctrl+F)', 'find')}</div>
      </div>
      <div class="s-bar"><input class="s-addr" aria-label="Cell address" value="A1"><button class="s-fx" data-cmd="fx" title="Insert function">fx</button><input class="s-formula" aria-label="Formula bar" spellcheck="false"></div>
      <div class="s-wrap" tabindex="0"><div class="s-scroll"><div class="s-grid"><table></table><div class="s-merges"></div><div class="s-charts"></div><div class="s-selbox"></div><div class="s-actbox"></div><div class="s-fillh" title="Drag to fill"></div><input class="s-editor" spellcheck="false" aria-label="Cell editor"><div class="s-ac"></div></div></div></div>
      <div class="s-tabs"></div>
      <div class="status"><span class="sinfo"></span><span class="sp"></span><span class="sagg"></span></div>`;
    const $ = s => el.querySelector(s);
    const wrap = $('.s-wrap'), scr = $('.s-scroll'), grid = $('.s-grid'), tbl = grid.querySelector('table'), ed = $('.s-editor'), fbar = $('.s-formula'), ac = $('.s-ac');
    let hf, meta = {}, sid = 0;
    let sel = { r0: 0, c0: 0, r1: 0, c1: 0 }, act = { r: 0, c: 0 };
    let editing = null; // {r,c,orig,fromBar}
    let nRows = 1000, nCols = 26, colX = [], vr = [0, 0];

    /* ---------- load ---------- */
    function build(sheets) {
      const obj = {}; sheets.forEach(s => obj[s.name] = s.data.length ? s.data : [[]]);
      hf = HyperFormula.buildFromSheets(obj, cfg);
      meta = {};
      sheets.forEach(s => { const id = hf.getSheetId(s.name); meta[id] = { fmt: new Map(s.fmt || []), widths: s.widths || [], frozen: !!s.frozen, merges: s.merges || [], charts: s.charts || [] }; });
      sid = hf.getSheetId(sheets[0].name);
      hf.on('valuesUpdated', () => { render(); doc.changed(); });
      hf.clearUndoStack && hf.clearUndoStack();
    }
    const M = () => meta[sid] || (meta[sid] = { fmt: new Map(), widths: [], frozen: false, merges: [], charts: [] });
    function fromWorkbook(wb) {
      return wb.SheetNames.map(name => {
        const ws = wb.Sheets[name]; const data = [], fmt = [];
        if (ws['!ref']) {
          const rg = XLSX.utils.decode_range(ws['!ref']);
          for (let r = 0; r <= rg.e.r; r++) {
            const row = [];
            for (let c = 0; c <= rg.e.c; c++) {
              const cell = ws[XLSX.utils.encode_cell({ r, c })];
              if (!cell) { row.push(null); continue; }
              let v;
              if (cell.f) v = toHF('=' + cell.f.replace(/_xlfn\.|_xlws\./g, ''));
              else if (cell.t === 'n') v = cell.v;
              else if (cell.t === 'b') v = cell.v;
              else if (cell.t === 'e') v = cell.w || '#N/A';
              else if (cell.t === 'd') v = (cell.v - new Date(Date.UTC(1899, 11, 30))) / 864e5;
              else v = cell.v == null ? null : String(cell.v);
              if (typeof v === 'string' && v && !cell.f && /^[=+-]/.test(v) && cell.t === 's') v = "'" + v;
              row.push(v);
              const f = {};
              if (cell.z && cell.z !== 'General' && cell.t === 'n') f.nf = String(cell.z);
              if (cell.t === 'd') f.nf = 'dd/mm/yyyy';
              const st = cell.s; if (st) { if (st.fgColor?.rgb && st.patternType === 'solid' && st.fgColor.rgb !== 'FFFFFF') f.bg = '#' + st.fgColor.rgb.slice(-6); }
              if (Object.keys(f).length) fmt.push([r + ',' + c, f]);
            }
            data.push(row);
          }
        }
        const widths = (ws['!cols'] || []).map(c => c ? Math.round(c.wpx || (c.wch ? c.wch * 7 + 5 : DEFW)) : undefined);
        const merges = (ws['!merges'] || []).map(m => ({ r0: m.s.r, c0: m.s.c, r1: m.e.r, c1: m.e.c }));
        return { name: name.slice(0, 31), data, fmt, widths, merges };
      });
    }
    build([{ name: 'Sheet1', data: [] }]);
    let loading = null;
    if (payload?.restore) { hf.destroy(); build(payload.restore.sheets); }
    else if (payload?.file) {
      const { ext, buf } = payload.file;
      const done = sh => { hf.destroy(); build(sh.length ? sh : [{ name: 'Sheet1', data: [] }]); sel = { r0: 0, c0: 0, r1: 0, c1: 0 }; act = { r: 0, c: 0 }; render(); doc.saved(); };
      if (ext === 'xlsx' || ext === 'xlsm' || ext === 'xltx') {
        loading = XlsxIO.read(buf.slice(0), shiftFormula).then(sh => done(sh.map(x => ({ ...x, data: x.data.map(r => r.map(toHF)) }))))
          .catch(e => { console.warn('ExcelJS could not read this file, falling back', e); done(fromWorkbook(XLSX.read(new Uint8Array(buf), { type: 'array', cellFormula: true, cellNF: true, cellStyles: true }))); });
      } else {
        let wb;
        if (ext === 'csv' || ext === 'tsv' || ext === 'prn') {
          let text = new TextDecoder().decode(buf).replace(/^\uFEFF/, '');
          wb = XLSX.read(text, { type: 'string', raw: true, FS: ext === 'tsv' ? '\t' : undefined });
          const ws = wb.Sheets[wb.SheetNames[0]];
          wb.SheetNames = [doc.name.replace(/\.[^.]+$/, '').slice(0, 31) || 'Sheet1']; wb.Sheets = { [wb.SheetNames[0]]: ws };
        } else if (ext === 'json') {
          const j = JSON.parse(new TextDecoder().decode(buf)); const arr = Array.isArray(j) ? j : [j];
          wb = { SheetNames: ['Sheet1'], Sheets: { Sheet1: Array.isArray(arr[0]) ? XLSX.utils.aoa_to_sheet(arr) : XLSX.utils.json_to_sheet(arr) } };
        } else wb = XLSX.read(new Uint8Array(buf), { type: 'array', cellFormula: true, cellNF: true, cellStyles: true, cellDates: false });
        hf.destroy(); build(fromWorkbook(wb));
      }
    }

    /* ---------- display helpers ---------- */
    const fmtOf = (r, c) => M().fmt.get(r + ',' + c);
    function display(r, c) {
      const v = hf.getCellValue({ sheet: sid, row: r, col: c });
      if (v === null || v === undefined || v === '') return { t: '' };
      if (isErr(v)) return { t: v.value, err: true };
      if (typeof v === 'boolean') return { t: v ? 'TRUE' : 'FALSE', num: true };
      if (typeof v === 'number') {
        let nf = fmtOf(r, c)?.nf;
        if (!nf) {
          const dt = hf.getCellValueDetailedType({ sheet: sid, row: r, col: c });
          if (dt === 'NUMBER_DATE') nf = 'dd/mm/yyyy'; else if (dt === 'NUMBER_DATETIME') nf = 'dd/mm/yyyy h:mm'; else if (dt === 'NUMBER_TIME') nf = 'h:mm';
          else if (dt === 'NUMBER_PERCENT') nf = Number.isInteger(v * 100) ? '0%' : '0.00%'; else if (dt === 'NUMBER_CURRENCY') nf = '"$"#,##0.00';
        }
        try { return { t: nf ? XLSX.SSF.format(nf, v) : XLSX.SSF.format('General', v), num: true }; } catch (e) { return { t: String(v), num: true }; }
      }
      return { t: String(v) };
    }
    const raw = (r, c) => { const s = hf.getCellSerialized({ sheet: sid, row: r, col: c }); return s === null || s === undefined ? '' : String(fromHF(s)); };
    const W = c => M().widths[c] || DEFW;
    function dims() { const d = hf.getSheetDimensions(sid); nRows = Math.max(1000, d.height + 200); nCols = Math.max(26, d.width + 6); colX = [HDRW]; for (let c = 0; c < nCols; c++) colX.push(colX[c] + W(c)); }

    const mergeAt = (r, c) => M().merges.find(m => r >= m.r0 && r <= m.r1 && c >= m.c0 && c <= m.c1);
    const cellStyle = f => { let st = ''; if (!f) return st;
      if (f.b) st += 'font-weight:700;'; if (f.i) st += 'font-style:italic;'; if (f.u || f.s) st += `text-decoration:${f.u ? 'underline ' : ''}${f.s ? 'line-through' : ''};`; if (f.fc) st += `color:${f.fc};`; if (f.bg) st += `background:${f.bg};`; if (f.al) st += `text-align:${f.al};`; if (f.sz) st += `font-size:${f.sz}pt;`;
      if (f.bd) { const sh = []; if (f.bd[0] === '1') sh.push('inset 0 1px 0 #222'); if (f.bd[1] === '1') sh.push('inset -1px 0 0 #222'); if (f.bd[2] === '1') sh.push('inset 0 -1px 0 #222'); if (f.bd[3] === '1') sh.push('inset 1px 0 0 #222'); if (sh.length) st += `box-shadow:${sh.join(',')};`; }
      return st; };
    /* ---------- render (rows are virtualised) ---------- */
    function render(force) {
      dims();
      const h = scr.clientHeight || 600;
      const start = Math.max(0, Math.floor(scr.scrollTop / ROWH) - 8), end = Math.min(nRows, start + Math.ceil(h / ROWH) + 16);
      vr = [start, end];
      const m = M(); const frz = m.frozen;
      const covered = new Set(); let mh = '';
      m.merges.forEach(g => {
        if (g.r1 < start - 1 || g.r0 > end) return;
        for (let r = g.r0; r <= g.r1; r++) for (let c = g.c0; c <= g.c1; c++) covered.add(r + ',' + c);
        const d = display(g.r0, g.c0), f = fmtOf(g.r0, g.c0) || {}; const rc = rect(g.r0, g.c0, g.r1, g.c1);
        const al = f.al || (d.num ? 'right' : 'left');
        mh += `<div style="left:${rc.left}px;top:${rc.top}px;width:${rc.width}px;height:${rc.height}px;${cellStyle(f)};justify-content:${al === 'center' ? 'center' : al === 'right' ? 'flex-end' : 'flex-start'}" class="${d.err ? 'err' : ''}">${esc(d.t)}</div>`;
      });
      let html = `<colgroup><col style="width:${HDRW}px">${Array.from({ length: nCols }, (_, c) => `<col style="width:${W(c)}px">`).join('')}</colgroup>`;
      html += `<thead><tr><th class="corner" style="height:${ROWH}px"></th>${Array.from({ length: nCols }, (_, c) => `<th data-ch="${c}">${colName(c)}<span class="rz" data-rz="${c}"></span></th>`).join('')}</tr></thead><tbody>`;
      const rowHtml = r => {
        let s = `<tr${frz && r === 0 ? ' class="frz"' : ''}><th data-rh="${r}">${r + 1}</th>`;
        for (let c = 0; c < nCols; c++) {
          if (covered.has(r + ',' + c)) { s += `<td data-r="${r}" data-c="${c}" class="mc"></td>`; continue; }
          const d = display(r, c), f = fmtOf(r, c);
          const st = cellStyle(f);
          s += `<td data-r="${r}" data-c="${c}" class="${d.num ? 'num' : ''}${d.err ? ' err' : ''}"${st ? ` style="${st}"` : ''}>${esc(d.t)}</td>`;
        }
        return s + '</tr>';
      };
      if (frz && start > 0) html += rowHtml(0);
      const top = frz && start > 0 ? (start - 1) * ROWH : start * ROWH;
      if (top > 0) html += `<tr style="height:${top}px"><td colspan="${nCols + 1}" style="padding:0;border:0;height:${top}px"></td></tr>`;
      for (let r = (frz && start > 0 ? Math.max(1, start) : start); r < end; r++) html += rowHtml(r);
      const bot = (nRows - end) * ROWH; if (bot > 0) html += `<tr style="height:${bot}px"><td colspan="${nCols + 1}" style="padding:0;border:0;height:${bot}px"></td></tr>`;
      tbl.innerHTML = html + '</tbody>';
      $('.s-merges').innerHTML = mh;
      grid.style.width = colX[nCols] + 'px'; tbl.style.width = colX[nCols] + 'px';
      drawSel(); renderTabs(); renderCharts();
    }
    scr.addEventListener('scroll', () => { const s = Math.max(0, Math.floor(scr.scrollTop / ROWH) - 8); if (Math.abs(s - vr[0]) > 4 || scr.scrollTop / ROWH + scr.clientHeight / ROWH > vr[1] - 2) render(); });
    const ro = new ResizeObserver(() => el.classList.contains('on') && render()); ro.observe(scr);

    const norm = () => ({ r0: Math.min(sel.r0, sel.r1), r1: Math.max(sel.r0, sel.r1), c0: Math.min(sel.c0, sel.c1), c1: Math.max(sel.c0, sel.c1) });
    const rect = (r0, c0, r1, c1) => ({ left: colX[c0], top: ROWH + r0 * ROWH, width: colX[c1 + 1] - colX[c0], height: (r1 - r0 + 1) * ROWH });
    function place(node, r) { Object.assign(node.style, { left: r.left + 'px', top: r.top + 'px', width: r.width + 'px', height: r.height + 'px' }); }
    function drawSel() {
      const n = norm();
      if (colX.length <= n.c1 + 1) return;
      const multi = n.r0 !== n.r1 || n.c0 !== n.c1;
      const sb = $('.s-selbox'); sb.style.display = multi ? 'block' : 'none'; place(sb, rect(n.r0, n.c0, n.r1, n.c1));
      const am = mergeAt(act.r, act.c); place($('.s-actbox'), am ? rect(am.r0, am.c0, am.r1, am.c1) : rect(act.r, act.c, act.r, act.c));
      const rr = rect(n.r0, n.c0, n.r1, n.c1); const fh = $('.s-fillh'); fh.style.left = (rr.left + rr.width - 5) + 'px'; fh.style.top = (rr.top + rr.height - 5) + 'px';
      tbl.querySelectorAll('th.hl').forEach(t => t.classList.remove('hl'));
      for (let c = n.c0; c <= Math.min(n.c1, nCols - 1); c++) tbl.querySelector(`th[data-ch="${c}"]`)?.classList.add('hl');
      tbl.querySelectorAll('th[data-rh]').forEach(t => { const r = +t.dataset.rh; if (r >= n.r0 && r <= n.r1) t.classList.add('hl'); });
      $('.s-addr').value = multi ? addr(n.r0, n.c0) + ':' + addr(n.r1, n.c1) : addr(act.r, act.c);
      if (!editing) fbar.value = raw(act.r, act.c);
      syncRibbon(); aggregate();
    }
    function syncRibbon() {
      const f = fmtOf(act.r, act.c) || {};
      ['b', 'i', 'u'].forEach(k => el.querySelector(`[data-cmd="${k}"]`).classList.toggle('on', !!f[k]));
      ['left', 'center', 'right'].forEach(a => el.querySelector(`[data-cmd="al-${a}"]`).classList.toggle('on', f.al === a));
      $('[data-k=sz]').value = String(f.sz || 11);
      const nf = $('[data-k=nf]'); nf.value = NF.some(x => x[0] === (f.nf || '')) ? (f.nf || '') : ''; el.querySelector('[data-cmd=freeze]').classList.toggle('on', M().frozen);
    }
    function aggregate() {
      const n = norm(); let sum = 0, cnt = 0, nums = 0;
      if ((n.r1 - n.r0 + 1) * (n.c1 - n.c0 + 1) > 1 && (n.r1 - n.r0 + 1) * (n.c1 - n.c0 + 1) < 200000) {
        const d = hf.getSheetDimensions(sid);
        for (let r = n.r0; r <= Math.min(n.r1, d.height - 1); r++) for (let c = n.c0; c <= Math.min(n.c1, d.width - 1); c++) { const v = hf.getCellValue({ sheet: sid, row: r, col: c }); if (v !== null && v !== '') { cnt++; if (typeof v === 'number') { sum += v; nums++; } } }
        $('.sagg').textContent = nums ? `Sum ${fmtNum(sum)}   Average ${fmtNum(sum / nums)}   Count ${cnt}` : (cnt ? `Count ${cnt}` : '');
      } else $('.sagg').textContent = '';
      const dd = hf.getSheetDimensions(sid); $('.sinfo').textContent = `${dd.height.toLocaleString()} rows × ${dd.width} columns used`;
    }
    const fmtNum = v => (Math.round(v * 1e6) / 1e6).toLocaleString(undefined, { maximumFractionDigits: 6 });
    function scrollTo(r, c) {
      const top = ROWH + r * ROWH, left = colX[c];
      const fz = M().frozen ? ROWH : 0;
      if (top - ROWH - fz < scr.scrollTop) scr.scrollTop = top - ROWH - fz; else if (top + ROWH > scr.scrollTop + scr.clientHeight) scr.scrollTop = top + ROWH - scr.clientHeight;
      if (left - HDRW < scr.scrollLeft) scr.scrollLeft = left - HDRW; else if (colX[c + 1] > scr.scrollLeft + scr.clientWidth) scr.scrollLeft = colX[c + 1] - scr.clientWidth;
    }
    function go(r, c, extend) {
      r = Math.max(0, Math.min(nRows - 1, r)); c = Math.max(0, Math.min(nCols - 1, c));
      if (extend) { sel.r1 = r; sel.c1 = c; } else { const g = mergeAt(r, c); if (g) { act = { r: g.r0, c: g.c0 }; sel = { r0: g.r0, c0: g.c0, r1: g.r1, c1: g.c1 }; } else { act = { r, c }; sel = { r0: r, c0: c, r1: r, c1: c }; } }
      if (r >= nRows - 50 || c >= nCols - 2) { nRows = Math.max(nRows, r + 200); }
      scrollTo(r, c); drawSel();
    }

    /* ---------- editing ---------- */
    function startEdit(initial, fromBar) {
      if (editing) return;
      editing = { r: act.r, c: act.c, orig: raw(act.r, act.c), fromBar };
      if (fromBar) return;
      const em = mergeAt(act.r, act.c); const rc = em ? rect(em.r0, em.c0, em.r1, em.c1) : rect(act.r, act.c, act.r, act.c);
      place(ed, rc); ed.style.display = 'block'; ed.style.minWidth = rc.width + 'px';
      ed.value = initial !== undefined ? initial : editing.orig; fbar.value = ed.value; sizeEd();
      ed.focus(); ed.setSelectionRange(ed.value.length, ed.value.length);
    }
    const sizeEd = () => { ed.style.width = Math.max(W(editing?.c ?? 0), ed.value.length * 8 + 16) + 'px'; };
    function commit(move) {
      if (!editing) return;
      const val = editing.fromBar ? fbar.value : ed.value; const { r, c, orig } = editing;
      editing = null; ed.style.display = 'none'; hideAc();
      if (val !== orig) setCell(r, c, val);
      wrap.focus({ preventScroll: true });
      if (move === 'down') go(r + 1, c); else if (move === 'up') go(r - 1, c); else if (move === 'right') go(r, c + 1); else if (move === 'left') go(r, c - 1); else drawSel();
    }
    function cancel() { if (!editing) return; editing = null; ed.style.display = 'none'; hideAc(); fbar.value = raw(act.r, act.c); wrap.focus({ preventScroll: true }); }
    function setCell(r, c, val) {
      let v = val;
      if (typeof v === 'string') { if (v === '') v = null; else if (v.startsWith('=')) v = toHF(v.replace(/^=\s*/, '=')); }
      try { hf.setCellContents({ sheet: sid, row: r, col: c }, [[v]]); } catch (e) { toast(e.message, 4000); }
    }
    ed.addEventListener('input', () => { fbar.value = ed.value; sizeEd(); suggest(ed); });
    fbar.addEventListener('focus', () => { if (!editing) startEdit(undefined, true); });
    fbar.addEventListener('input', () => suggest(fbar));
    fbar.addEventListener('keydown', e => { if (acKey(e, fbar)) return; if (e.key === 'Enter') { e.preventDefault(); commit('down'); } else if (e.key === 'Escape') cancel(); });
    fbar.addEventListener('blur', () => setTimeout(() => { if (editing?.fromBar && document.activeElement !== fbar && !refPick) commit(); }, 150));
    ed.addEventListener('keydown', e => {
      if (acKey(e, ed)) return;
      if (e.key === 'Enter') { e.preventDefault(); commit(e.shiftKey ? 'up' : 'down'); }
      else if (e.key === 'Tab') { e.preventDefault(); commit(e.shiftKey ? 'left' : 'right'); }
      else if (e.key === 'Escape') { e.preventDefault(); cancel(); }
      else if (/^Arrow/.test(e.key) && !ed.value.startsWith('=') && editing && editing.orig === '' && ed.dataset.typed) { e.preventDefault(); commit({ ArrowDown: 'down', ArrowUp: 'up', ArrowLeft: 'left', ArrowRight: 'right' }[e.key]); }
    });

    /* function autocomplete */
    let acItems = [], acI = 0, acTarget = null;
    function suggest(inp) {
      const v = inp.value.slice(0, inp.selectionStart);
      const m = v.startsWith('=') && /([A-Za-z][A-Za-z0-9.]*)$/.exec(v);
      if (!m || /[A-Za-z]+\d+$/.test(m[1]) && !fnNames().some(f => f.startsWith(m[1].toUpperCase()))) return hideAc();
      acItems = fnNames().filter(f => f.startsWith(m[1].toUpperCase())).sort((a, b) => a.length - b.length || (a < b ? -1 : 1)).slice(0, 12);
      if (!acItems.length) return hideAc();
      acI = 0; acTarget = inp;
      ac.innerHTML = acItems.map((f, i) => `<div data-f="${f}" class="${i ? '' : 'on'}">${f}</div>`).join('');
      if (inp === ed) { ac.style.left = ed.style.left; ac.style.top = (parseFloat(ed.style.top) + ROWH + 2) + 'px'; }
      else { const b = fbar.getBoundingClientRect(), g = grid.getBoundingClientRect(); ac.style.left = (b.left - g.left) + 'px'; ac.style.top = (b.bottom - g.top + 2) + 'px'; }
      ac.style.display = 'block';
    }
    function hideAc() { ac.style.display = 'none'; acItems = []; }
    function acKey(e, inp) {
      if (!acItems.length) return false;
      if (e.key === 'ArrowDown' || e.key === 'ArrowUp') { e.preventDefault(); acI = (acI + (e.key === 'ArrowDown' ? 1 : -1) + acItems.length) % acItems.length; [...ac.children].forEach((d, i) => d.classList.toggle('on', i === acI)); return true; }
      if (e.key === 'Tab') { e.preventDefault(); applyAc(acItems[acI], inp); return true; }
      if (e.key === 'Escape') { hideAc(); e.preventDefault(); return true; }
      return false;
    }
    function applyAc(f, inp) {
      const pos = inp.selectionStart; const before = inp.value.slice(0, pos).replace(/([A-Za-z][A-Za-z0-9.]*)$/, f + '('); inp.value = before + inp.value.slice(pos);
      inp.setSelectionRange(before.length, before.length); inp.focus(); hideAc(); if (inp === ed) { fbar.value = ed.value; sizeEd(); }
    }
    ac.addEventListener('mousedown', e => { const d = e.target.closest('[data-f]'); if (d) { e.preventDefault(); applyAc(d.dataset.f, acTarget); } });

    /* clicking cells while typing a formula inserts references */
    let refPick = null;
    const editInput = () => editing ? (editing.fromBar ? fbar : ed) : null;
    const wantsRef = () => { const i = editInput(); if (!i || !i.value.startsWith('=')) return false; const b = i.value.slice(0, i.selectionStart); return /[=(,+\-*/^&<>:;]\s*$/.test(b) || (refPick && b.endsWith(refPick.text)); };

    /* ---------- mouse ---------- */
    let drag = null;
    grid.addEventListener('mousedown', e => {
      const td = e.target.closest('td[data-r]'), rh = e.target.closest('th[data-rh]'), ch = e.target.closest('th[data-ch]'), rz = e.target.closest('[data-rz]');
      if (e.target.closest('.s-editor,.s-ac')) return;
      if (rz) { e.preventDefault(); const c = +rz.dataset.rz, x0 = e.clientX, w0 = W(c); const mv = ev => { M().widths[c] = Math.max(24, w0 + ev.clientX - x0); render(); }; const up = () => { removeEventListener('mousemove', mv); removeEventListener('mouseup', up); doc.changed(); }; addEventListener('mousemove', mv); addEventListener('mouseup', up); return; }
      if (e.target.closest('.s-fillh')) { e.preventDefault(); drag = { fill: true, base: norm() }; return; }
      if (td && wantsRef()) {
        e.preventDefault(); const i = editInput(); const r = +td.dataset.r, c = +td.dataset.c;
        let b = i.value.slice(0, i.selectionStart); const a = i.value.slice(i.selectionStart);
        if (refPick && b.endsWith(refPick.text)) b = b.slice(0, -refPick.text.length);
        const t = addr(r, c); refPick = { text: t, r, c }; i.value = b + t + a; i.setSelectionRange((b + t).length, (b + t).length); i.focus();
        if (i === ed) { fbar.value = ed.value; sizeEd(); }
        drag = { ref: true, r, c, b, a }; return;
      }
      if (editing) commit();
      refPick = null;
      if (td) { const r = +td.dataset.r, c = +td.dataset.c; e.shiftKey ? go(r, c, true) : go(r, c); drag = { cell: true }; }
      else if (rh) { const r = +rh.dataset.rh; act = { r, c: 0 }; sel = { r0: e.shiftKey ? sel.r0 : r, r1: r, c0: 0, c1: nCols - 1 }; drawSel(); drag = { row: true }; }
      else if (ch) { const c = +ch.dataset.ch; act = { r: 0, c }; sel = { r0: 0, r1: nRows - 1, c0: e.shiftKey ? sel.c0 : c, c1: c }; drawSel(); drag = { col: true }; }
      else return;
      e.preventDefault(); wrap.focus({ preventScroll: true });
    });
    grid.addEventListener('mouseover', e => {
      if (!drag) return; const td = e.target.closest('td[data-r]'), rh = e.target.closest('th[data-rh]'), ch = e.target.closest('th[data-ch]');
      if (drag.ref && td) { const i = editInput(); const t = addr(Math.min(drag.r, +td.dataset.r), Math.min(drag.c, +td.dataset.c)) + (td.dataset.r == drag.r && td.dataset.c == drag.c ? '' : ':' + addr(Math.max(drag.r, +td.dataset.r), Math.max(drag.c, +td.dataset.c))); refPick.text = t; i.value = drag.b + t + drag.a; i.setSelectionRange((drag.b + t).length, (drag.b + t).length); if (i === ed) fbar.value = ed.value; return; }
      if (drag.fill && td) { const b = drag.base, r = +td.dataset.r, c = +td.dataset.c; if (r > b.r1 && r - b.r1 >= c - b.c1) sel = { r0: b.r0, c0: b.c0, r1: r, c1: b.c1 }; else if (c > b.c1) sel = { r0: b.r0, c0: b.c0, r1: b.r1, c1: c }; else sel = { ...b }; drawSel(); return; }
      if (drag.cell && td) { sel.r1 = +td.dataset.r; sel.c1 = +td.dataset.c; drawSel(); }
      if (drag.row && rh) { sel.r1 = +rh.dataset.rh; drawSel(); }
      if (drag.col && ch) { sel.c1 = +ch.dataset.ch; drawSel(); }
    });
    addEventListener('mouseup', () => { if (drag?.fill) fillFrom(drag.base, norm()); drag = null; });
    grid.addEventListener('dblclick', e => { const td = e.target.closest('td[data-r]'); if (td && !editing) startEdit(); });

    /* ---------- keyboard ---------- */
    wrap.addEventListener('keydown', e => {
      if (editing || e.target !== wrap) return;
      const k = e.key, mod = e.ctrlKey || e.metaKey, n = norm();
      const mv = { ArrowDown: [1, 0], ArrowUp: [-1, 0], ArrowRight: [0, 1], ArrowLeft: [0, -1] }[k];
      if (mv) {
        e.preventDefault();
        const from = e.shiftKey ? { r: sel.r1, c: sel.c1 } : act;
        let r = from.r + mv[0], c = from.c + mv[1];
        if (mod) { const d = hf.getSheetDimensions(sid); r = mv[0] > 0 ? Math.max(d.height - 1, 0) : mv[0] < 0 ? 0 : from.r; c = mv[1] > 0 ? Math.max(d.width - 1, 0) : mv[1] < 0 ? 0 : from.c; }
        return go(r, c, e.shiftKey);
      }
      if (k === 'Enter') { e.preventDefault(); return go(act.r + (e.shiftKey ? -1 : 1), act.c); }
      if (k === 'Tab') { e.preventDefault(); return go(act.r, act.c + (e.shiftKey ? -1 : 1)); }
      if (k === 'PageDown' || k === 'PageUp') { e.preventDefault(); return go(act.r + (k === 'PageDown' ? 1 : -1) * Math.floor(scr.clientHeight / ROWH), act.c, e.shiftKey); }
      if (k === 'Home') { e.preventDefault(); return go(mod ? 0 : act.r, 0); }
      if (k === 'F2') { e.preventDefault(); return startEdit(); }
      if (k === 'Delete' || k === 'Backspace') { e.preventDefault(); return clearRange(n); }
      if (mod) {
        const lk = k.toLowerCase();
        if (lk === 'z') { e.preventDefault(); return cmd(e.shiftKey ? 'redo' : 'undo'); }
        if (lk === 'y') { e.preventDefault(); return cmd('redo'); }
        if (lk === 'b' || lk === 'i' || lk === 'u') { e.preventDefault(); return cmd(lk); }
        if (lk === 'a') { e.preventDefault(); sel = { r0: 0, c0: 0, r1: nRows - 1, c1: nCols - 1 }; return drawSel(); }
        if (lk === 'd') { e.preventDefault(); return fillFrom({ r0: n.r0, r1: n.r0, c0: n.c0, c1: n.c1 }, n); }
        if (lk === 'f') { e.preventDefault(); return cmd('find'); }
        if (lk === 's') { e.preventDefault(); return cmd('save'); }
        return;
      }
      if (k.length === 1 && !e.altKey) { e.preventDefault(); startEdit(k); ed.dataset.typed = '1'; }
    });
    ed.addEventListener('blur', () => { delete ed.dataset.typed; });

    function clearRange(n) {
      const d = hf.getSheetDimensions(sid); const r1 = Math.min(n.r1, d.height - 1), c1 = Math.min(n.c1, d.width - 1);
      if (r1 < n.r0 || c1 < n.c0) return;
      hf.batch(() => { for (let r = n.r0; r <= r1; r++) for (let c = n.c0; c <= c1; c++) hf.setCellContents({ sheet: sid, row: r, col: c }, [[null]]); });
    }

    /* ---------- clipboard ---------- */
    let lastCopy = null;
    function copyRange(cut) {
      const n = norm(); const d = hf.getSheetDimensions(sid);
      const r1 = Math.min(n.r1, Math.max(d.height - 1, n.r0)), c1 = Math.min(n.c1, Math.max(d.width - 1, n.c0));
      const rows = []; for (let r = n.r0; r <= r1; r++) { const row = []; for (let c = n.c0; c <= c1; c++) row.push(display(r, c).t); rows.push(row.join('\t')); }
      const text = rows.join('\n');
      hf.copy({ start: { sheet: sid, row: n.r0, col: n.c0 }, end: { sheet: sid, row: r1, col: c1 } });
      const fm = []; for (let r = n.r0; r <= r1; r++) for (let c = n.c0; c <= c1; c++) { const f = fmtOf(r, c); if (f) fm.push([r - n.r0, c - n.c0, { ...f }]); }
      lastCopy = { text, fm, cut: cut ? { r0: n.r0, c0: n.c0, r1, c1 } : null, sheet: sid };
      return text;
    }
    wrap.addEventListener('copy', e => { if (editing) return; e.preventDefault(); e.clipboardData.setData('text/plain', copyRange(false)); toast('Copied'); });
    wrap.addEventListener('cut', e => { if (editing) return; e.preventDefault(); e.clipboardData.setData('text/plain', copyRange(true)); });
    wrap.addEventListener('paste', e => {
      if (editing) return; e.preventDefault();
      const text = e.clipboardData.getData('text/plain'); if (!text) return;
      const n = norm();
      if (lastCopy && text === lastCopy.text && hf.isClipboardEmpty && !hf.isClipboardEmpty()) {
        hf.paste({ sheet: sid, row: n.r0, col: n.c0 });
        lastCopy.fm.forEach(([dr, dc, f]) => M().fmt.set((n.r0 + dr) + ',' + (n.c0 + dc), { ...f }));
        if (lastCopy.cut && lastCopy.sheet === sid) { const k = lastCopy.cut; hf.batch(() => { for (let r = k.r0; r <= k.r1; r++) for (let c = k.c0; c <= k.c1; c++) if (r < n.r0 || r > n.r0 + k.r1 - k.r0 || c < n.c0 || c > n.c0 + k.c1 - k.c0) { hf.setCellContents({ sheet: sid, row: r, col: c }, [[null]]); M().fmt.delete(r + ',' + c); } }); lastCopy = null; }
      } else {
        const rows = text.replace(/\r\n?/g, '\n').replace(/\n$/, '').split('\n').map(l => l.split('\t').map(v => v === '' ? null : toHF(v)));
        const w = Math.max(...rows.map(r => r.length)); rows.forEach(r => { while (r.length < w) r.push(null); });
        try { hf.setCellContents({ sheet: sid, row: n.r0, col: n.c0 }, rows); } catch (err) { toast(err.message); }
        sel = { r0: n.r0, c0: n.c0, r1: n.r0 + rows.length - 1, c1: n.c0 + w - 1 };
      }
      render(); doc.changed();
    });

    /* ---------- fill (drag handle / Ctrl+D) ---------- */
    function fillFrom(src, dst) {
      if (dst.r1 === src.r1 && dst.c1 === src.c1) return;
      const down = dst.r1 > src.r1, plan = [], fplan = [];
      const ser = (r, c) => { const v = hf.getCellSerialized({ sheet: sid, row: r, col: c }); return v === undefined ? null : v; };
      // lines along the fill direction: for down, each column; for right, each row
      const lines = down ? [src.c0, src.c1] : [src.r0, src.r1];
      for (let L = lines[0]; L <= lines[1]; L++) {
        const at = k => down ? [src.r0 + k, L] : [L, src.c0 + k];
        const len = down ? src.r1 - src.r0 + 1 : src.c1 - src.c0 + 1;
        const vals = Array.from({ length: len }, (_, k) => ser(...at(k)));
        const series = len > 1 && vals.every(x => typeof x === 'number');
        const step = series ? (vals[len - 1] - vals[0]) / (len - 1) : 0;
        const last = down ? dst.r1 - src.r0 : dst.c1 - src.c0;
        for (let k = len; k <= last; k++) {
          const sk = (k - len) % len; const [r, c] = at(k), [sr, sc] = at(sk);
          const v = series ? vals[len - 1] + step * (k - len + 1) : shiftFormula(vals[sk], r - sr, c - sc);
          plan.push([r, c, v]); const f = fmtOf(sr, sc); if (f) fplan.push([r, c, f]);
        }
      }
      hf.batch(() => plan.forEach(([r, c, v]) => hf.setCellContents({ sheet: sid, row: r, col: c }, [[v]])));
      fplan.forEach(([r, c, f]) => M().fmt.set(r + ',' + c, { ...f }));
      sel = { ...dst }; render(); doc.changed();
    }

    /* ---------- formats ---------- */
    function eachSel(fn) {
      const n = norm(); const d = hf.getSheetDimensions(sid);
      const r1 = Math.min(n.r1, Math.max(d.height + 50, n.r0)), c1 = Math.min(n.c1, Math.max(d.width + 10, n.c0));
      for (let r = n.r0; r <= r1; r++) for (let c = n.c0; c <= c1; c++) { const k = r + ',' + c; const f = { ...(M().fmt.get(k) || {}) }; fn(f, r, c); Object.keys(f).forEach(x => (f[x] === undefined || f[x] === false || f[x] === '') && delete f[x]); Object.keys(f).length ? M().fmt.set(k, f) : M().fmt.delete(k); }
      render(); doc.changed();
    }
    function shiftFmt(axis, at, delta) {
      const m = M(), nm = new Map();
      m.fmt.forEach((f, k) => { let [r, c] = k.split(',').map(Number); const v = axis === 'r' ? r : c; if (delta < 0 && v >= at && v < at - delta) return; if (v >= at) axis === 'r' ? r += delta : c += delta; nm.set(r + ',' + c, f); });
      m.fmt = nm;
      m.merges = m.merges.filter(g => { const a0 = axis === 'r' ? g.r0 : g.c0, a1 = axis === 'r' ? g.r1 : g.c1; return !(delta < 0 && a0 >= at && a1 < at - delta); }).map(g => {
        const k0 = axis === 'r' ? 'r0' : 'c0', k1 = axis === 'r' ? 'r1' : 'c1'; const x = { ...g };
        if (x[k0] >= at) x[k0] = Math.max(at, x[k0] + delta); if (x[k1] >= at) x[k1] = Math.max(x[k0], x[k1] + delta); return x; });
      if (axis === 'c') { if (delta > 0) m.widths.splice(at, 0, ...Array(delta).fill(undefined)); else m.widths.splice(at, -delta); }
    }
    const decimals = nf => { const m = /0\.(0+)/.exec(nf || ''); return m ? m[1].length : 0; };

    /* ---------- commands ---------- */
    async function cmd(c) {
      const n = norm();
      switch (c) {
        case 'undo': if (hf.isThereSomethingToUndo()) hf.undo(); break;
        case 'redo': if (hf.isThereSomethingToRedo()) hf.redo(); break;
        case 'b': case 'i': case 'u': { const on = !(fmtOf(act.r, act.c) || {})[c]; eachSel(f => f[c] = on); break; }
        case 'al-left': case 'al-center': case 'al-right': { const a = c.slice(3); const on = (fmtOf(act.r, act.c) || {}).al !== a; eachSel(f => f.al = on ? a : undefined); break; }
        case 'clearfmt': eachSel(f => Object.keys(f).forEach(k => delete f[k])); break;
        case 'dec+': case 'dec-': {
          eachSel((f, r, cc) => {
            let d = decimals(f.nf); if (!f.nf) { const v = hf.getCellValue({ sheet: sid, row: r, col: cc }); d = typeof v === 'number' ? Math.min(((String(v).split('.')[1]) || '').length, 10) : 0; }
            d = Math.max(0, d + (c === 'dec+' ? 1 : -1)); const z = d ? '.' + '0'.repeat(d) : '';
            f.nf = f.nf && /0(\.0+)?/.test(f.nf) ? f.nf.replace(/0(\.0+)?/, '0' + z) : '#,##0' + z;
          }); break;
        }
        case 'rowAdd': hf.addRows(sid, [n.r0, n.r1 - n.r0 + 1]); shiftFmt('r', n.r0, n.r1 - n.r0 + 1); render(); break;
        case 'colAdd': hf.addColumns(sid, [n.c0, n.c1 - n.c0 + 1]); shiftFmt('c', n.c0, n.c1 - n.c0 + 1); render(); break;
        case 'rowDel': { const d = hf.getSheetDimensions(sid); const cnt = Math.min(n.r1, d.height - 1) - n.r0 + 1; if (cnt > 0) { hf.removeRows(sid, [n.r0, cnt]); shiftFmt('r', n.r0, -cnt); } render(); break; }
        case 'colDel': { const d = hf.getSheetDimensions(sid); const cnt = Math.min(n.c1, d.width - 1) - n.c0 + 1; if (cnt > 0) { hf.removeColumns(sid, [n.c0, cnt]); shiftFmt('c', n.c0, -cnt); } render(); break; }
        case 'merge': {
          const hit = M().merges.filter(g => !(g.r1 < n.r0 || g.r0 > n.r1 || g.c1 < n.c0 || g.c0 > n.c1));
          if (hit.length) { M().merges = M().merges.filter(g => !hit.includes(g)); render(); doc.changed(); break; }
          if (n.r0 === n.r1 && n.c0 === n.c1) { toast('Select two or more cells to merge'); break; }
          if (n.r1 - n.r0 > 500 || n.c1 - n.c0 > 100) { toast('That selection is too large to merge'); break; }
          hf.batch(() => { for (let r = n.r0; r <= n.r1; r++) for (let c = n.c0; c <= n.c1; c++) if (r !== n.r0 || c !== n.c0) hf.setCellContents({ sheet: sid, row: r, col: c }, [[null]]); });
          M().merges.push({ ...n }); const k = n.r0 + ',' + n.c0; M().fmt.set(k, { ...(M().fmt.get(k) || {}), al: 'center' }); act = { r: n.r0, c: n.c0 }; render(); doc.changed(); break;
        }
        case 'borders': { const on = !(fmtOf(act.r, act.c) || {}).bd; eachSel((f, r, c) => { if (!on) { delete f.bd; return; } f.bd = [r === n.r0 || n.r0 === n.r1 ? 1 : 1, 1, 1, 1].join(''); }); break; }
        case 'freeze': M().frozen = !M().frozen; render(); doc.changed(); break;
        case 'sum': autoSum(n); break;
        case 'fx': fxDialog(); break;
        case 'sortA': case 'sortZ': sortRange(n, c === 'sortA'); break;
        case 'chart': chartDialog(n); break;
        case 'find': findDialog(); break;
        case 'save': saveAs(); break;
      }
    }
    el.querySelector('.ribbon').addEventListener('mousedown', e => { if (e.target.closest('.tb') && !e.target.closest('label')) e.preventDefault(); });
    el.addEventListener('click', e => { const b = e.target.closest('[data-cmd]'); if (b && !b.closest('.s-tabs')) { if (editing) commit(); cmd(b.dataset.cmd); } });
    el.querySelector('.ribbon').addEventListener('change', e => {
      const k = e.target.dataset.k, v = e.target.value;
      if (k === 'fc' || k === 'bg') { e.target.previousElementSibling.style.background = v; eachSel(f => f[k] = v); }
      if (k === 'nf') { eachSel(f => f.nf = v || undefined); wrap.focus(); }
      if (k === 'sz') { eachSel(f => f.sz = +v === 11 ? undefined : +v); wrap.focus(); }
    });
    el.querySelectorAll('.clr').forEach(l => l.addEventListener('click', e => { if (e.target.tagName !== 'INPUT') { e.preventDefault(); const i = l.querySelector('input'); eachSel(f => f[i.dataset.k] = i.value); } }));
    $('.s-addr').addEventListener('keydown', e => {
      if (e.key !== 'Enter') return; e.preventDefault();
      const [a, b] = e.target.value.split(':').map(parseAddr); if (!a) return toast('Type a cell like B12 or a range like A1:C5');
      go(a.r, a.c); if (b) { sel.r1 = b.r; sel.c1 = b.c; drawSel(); } wrap.focus();
    });

    function autoSum(n) {
      const single = n.r0 === n.r1 && n.c0 === n.c1;
      const num = (r, c) => typeof hf.getCellValue({ sheet: sid, row: r, col: c }) === 'number';
      if (single) {
        let r = n.r0 - 1; while (r >= 0 && num(r, n.c0)) r--;
        let f;
        if (r < n.r0 - 1) f = `=SUM(${addr(r + 1, n.c0)}:${addr(n.r0 - 1, n.c0)})`;
        else { let c = n.c0 - 1; while (c >= 0 && num(n.r0, c)) c--; f = c < n.c0 - 1 ? `=SUM(${addr(n.r0, c + 1)}:${addr(n.r0, n.c0 - 1)})` : '=SUM()'; }
        startEdit(f); if (f === '=SUM()') ed.setSelectionRange(5, 5);
      } else {
        hf.batch(() => { for (let c = n.c0; c <= n.c1; c++) hf.setCellContents({ sheet: sid, row: n.r1 + 1, col: c }, [[`=SUM(${addr(n.r0, c)}:${addr(n.r1, c)})`]]); });
      }
    }

    function sortRange(n, asc) {
      const d = hf.getSheetDimensions(sid); if (!d.height) return;
      let { r0, r1, c0, c1 } = n; const single = r0 === r1 && c0 === c1; let header = false;
      if (single || r1 >= d.height) { if (single) { r0 = 0; c0 = 0; c1 = d.width - 1; } r1 = d.height - 1; c1 = Math.min(c1, d.width - 1); }
      if (single) { const row0 = []; for (let c = c0; c <= c1; c++) row0.push(hf.getCellValue({ sheet: sid, row: 0, col: c })); const row1 = hf.getCellValue({ sheet: sid, row: 1, col: act.c }); header = row0.every(v => v === null || typeof v === 'string') && typeof row1 !== 'string' || row0.every(v => typeof v === 'string' && v); }
      if (header) r0++;
      if (r1 <= r0) return;
      const key = act.c;
      const rows = []; for (let r = r0; r <= r1; r++) { const ser = [], fm = []; for (let c = c0; c <= c1; c++) { ser.push(hf.getCellSerialized({ sheet: sid, row: r, col: c }) ?? null); fm.push(fmtOf(r, c)); } rows.push({ k: hf.getCellValue({ sheet: sid, row: r, col: key }), ser, fm, r }); }
      const cmp = (a, b) => { const x = a.k, y = b.k; if (x === null || x === '') return 1; if (y === null || y === '') return -1; if (typeof x === 'number' && typeof y === 'number') return asc ? x - y : y - x; if (typeof x === 'number') return asc ? -1 : 1; if (typeof y === 'number') return asc ? 1 : -1; return asc ? String(x).localeCompare(String(y), undefined, { numeric: true }) : String(y).localeCompare(String(x), undefined, { numeric: true }); };
      rows.sort(cmp);
      hf.setCellContents({ sheet: sid, row: r0, col: c0 }, rows.map((row, i) => row.ser.map(v => shiftFormula(v, r0 + i - row.r, 0))));
      rows.forEach((row, i) => row.fm.forEach((f, j) => { const k = (r0 + i) + ',' + (c0 + j); f ? M().fmt.set(k, f) : M().fmt.delete(k); }));
      toast(`Sorted ${rows.length} rows by column ${colName(key)}${header ? ', keeping the header row' : ''}`);
      render();
    }

    async function fxDialog() {
      const names = fnNames();
      const v = await dialog({
        title: 'Insert function', ok: 'Insert',
        body: `<label>Search ${names.length} functions</label><input type="text" name="q" placeholder="e.g. VLOOKUP, SUMIF, IF" autocomplete="off"><div class="fx-list">${names.map(f => `<div data-f="${f}">${f}</div>`).join('')}</div>`,
        onOpen: form => {
          const q = form.querySelector('[name=q]');
          q.oninput = () => form.querySelectorAll('.fx-list div').forEach(d => d.style.display = d.dataset.f.includes(q.value.toUpperCase()) ? '' : 'none');
          form.querySelector('.fx-list').onclick = e => { const d = e.target.closest('[data-f]'); if (d) { q.value = d.dataset.f; form.requestSubmit(); } };
        }
      });
      if (!v || !v.q) return;
      const f = v.q.toUpperCase().trim(); if (!names.includes(f)) return toast('No function called ' + f);
      wrap.focus(); startEdit('=' + f + '(');
    }

    async function findDialog() {
      const v = await dialog({ title: 'Find and replace', ok: 'Find all', body: '<label>Find</label><input type="text" name="q"><label>Replace with (leave empty to only find)</label><input type="text" name="r"><label><input type="checkbox" name="doR"> Replace all matches on this sheet</label>' });
      if (!v || !v.q) return;
      const d = hf.getSheetDimensions(sid), ql = v.q.toLowerCase(), hits = [];
      for (let r = 0; r < d.height; r++) for (let c = 0; c < d.width; c++) { const s = raw(r, c); if (s && s.toLowerCase().includes(ql)) hits.push([r, c, s]); }
      if (!hits.length) return toast('No matches for “' + v.q + '”');
      if (v.doR) { const re = new RegExp(v.q.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'gi'); hf.batch(() => hits.forEach(([r, c, s]) => hf.setCellContents({ sheet: sid, row: r, col: c }, [[s.replace(re, v.r)]]))); toast(`Replaced in ${hits.length} cells`); }
      else { go(hits[0][0], hits[0][1]); toast(`${hits.length} matching cells. First one selected.`); }
    }

    /* ---------- charts ---------- */
    const PAL = ['#2b5fd9', '#e4002b', '#178a4c', '#f0a202', '#7b4fd6', '#0f9bb4'];
    function chartData(g) {
      const d = hf.getSheetDimensions(sid); const r1 = Math.min(g.r1, d.height - 1), c1 = Math.min(g.c1, d.width - 1);
      const val = (r, c) => hf.getCellValue({ sheet: sid, row: r, col: c });
      const hasHead = g.hasHead ?? (typeof val(g.r0, c1) === 'string' || (c1 > g.c0 && typeof val(g.r0, g.c0 + 1) === 'string'));
      const hasLab = g.hasLab ?? (typeof val(g.r0 + (hasHead ? 1 : 0), g.c0) === 'string');
      const rs = g.r0 + (hasHead ? 1 : 0), cs = g.c0 + (hasLab ? 1 : 0);
      const labels = []; for (let r = rs; r <= r1; r++) labels.push(hasLab ? String(val(r, g.c0) ?? '') : String(r - rs + 1));
      const series = []; for (let c = cs; c <= c1; c++) { const vals = []; for (let r = rs; r <= r1; r++) { const x = val(r, c); vals.push(typeof x === 'number' ? x : 0); } series.push({ name: hasHead ? String(val(g.r0, c) ?? colName(c)) : colName(c), vals }); }
      return { labels, series, hasHead, hasLab };
    }
    function drawChart(svg, type, data, title) {
      const { labels, series } = data;
      const bb = svg.getBoundingClientRect(); const Wd = bb.width || 460, Ht = bb.height || 280;
      const L = 48, B = 30, T = title ? 50 : 28, Rr = 12;
      let h = `<rect width="${Wd}" height="${Ht}" fill="#fff"/>` + (title ? `<text x="${Wd / 2}" y="22" text-anchor="middle" font-size="15" font-weight="700" fill="#222">${esc(title)}</text>` : '');
      if (!series.length || !labels.length) return svg.innerHTML = h + `<text x="${Wd / 2}" y="${Ht / 2}" text-anchor="middle" fill="#888" font-size="13">No numbers in this range</text>`;
      if (type === 'pie') {
        const sv = series[0]; const tot = sv.vals.reduce((a, b) => a + Math.max(0, b), 0) || 1; let a0 = -Math.PI / 2; const R = Math.max(20, Math.min((Ht - T) / 2 - 10, Wd / 3.2)); const cx = Math.min(Wd / 2 - 60, R + 20), cy = T + (Ht - T) / 2 - 4;
        sv.vals.forEach((v, i) => { const a1 = a0 + Math.max(0, v) / tot * Math.PI * 2; const big = a1 - a0 > Math.PI ? 1 : 0; h += `<path d="M${cx},${cy}L${cx + R * Math.cos(a0)},${cy + R * Math.sin(a0)}A${R},${R} 0 ${big} 1 ${cx + R * Math.cos(a1)},${cy + R * Math.sin(a1)}Z" fill="${PAL[i % PAL.length]}" stroke="#fff" stroke-width="2"/>`; a0 = a1; });
        labels.slice(0, 12).forEach((l, i) => h += `<rect x="${cx + R + 20}" y="${T + i * 20}" width="11" height="11" fill="${PAL[i % PAL.length]}"/><text x="${cx + R + 36}" y="${T + 10 + i * 20}" font-size="12" fill="#333">${esc(l.slice(0, 22))} (${Math.round(Math.max(0, sv.vals[i]) / tot * 100)}%)</text>`);
        return svg.innerHTML = h;
      }
      const all = series.flatMap(x => x.vals); const mx = Math.max(0, ...all), mn = Math.min(0, ...all); const span = mx - mn || 1;
      const y = v => T + (Ht - T - B) * (1 - (v - mn) / span); const pw = (Wd - L - Rr) / labels.length;
      for (let i = 0; i <= 4; i++) { const v = mn + span * i / 4; h += `<line x1="${L}" x2="${Wd - Rr}" y1="${y(v)}" y2="${y(v)}" stroke="#e6e6e6"/><text x="${L - 6}" y="${y(v) + 4}" text-anchor="end" font-size="11" fill="#666">${esc((Math.round(v * 100) / 100).toLocaleString())}</text>`; }
      const step = Math.ceil(labels.length / Math.max(1, Math.floor((Wd - L) / 60)));
      labels.forEach((l, i) => { if (i % step === 0) h += `<text x="${L + pw * (i + .5)}" y="${Ht - B + 16}" text-anchor="middle" font-size="11" fill="#666">${esc(l.slice(0, 10))}</text>`; });
      series.forEach((sv, si) => {
        if (type === 'bar') { const bw = pw * .8 / series.length; sv.vals.forEach((v, i) => h += `<rect x="${L + pw * i + pw * .1 + bw * si}" y="${Math.min(y(v), y(0))}" width="${Math.max(1, bw - 1)}" height="${Math.abs(y(v) - y(0))}" fill="${PAL[si % PAL.length]}" rx="1.5"/>`); }
        else h += `<polyline fill="none" stroke="${PAL[si % PAL.length]}" stroke-width="2.5" points="${sv.vals.map((v, i) => `${L + pw * (i + .5)},${y(v)}`).join(' ')}"/>`;
      });
      series.forEach((sv, si) => h += `<rect x="${L + si * 120}" y="${T - 20}" width="11" height="11" fill="${PAL[si % PAL.length]}"/><text x="${L + si * 120 + 16}" y="${T - 10}" font-size="12" fill="#333">${esc(sv.name.slice(0, 14))}</text>`);
      svg.innerHTML = h;
    }
    async function chartDialog(n) {
      const d = hf.getSheetDimensions(sid); const g = { r0: n.r0, c0: n.c0, r1: Math.min(n.r1, d.height - 1), c1: Math.min(n.c1, d.width - 1) };
      if (g.r1 - g.r0 < 1 && g.c1 - g.c0 < 1) return toast('Select a block of data first, with labels in the first column or row');
      const data = chartData(g);
      const v = await dialog({
        title: 'Insert chart', ok: 'Insert in sheet',
        body: `<div class="chart-box"><div class="row"><select name="t"><option value="bar">Column chart</option><option value="line">Line chart</option><option value="pie">Pie chart (first series)</option></select><input type="text" name="title" placeholder="Chart title (optional)"></div><svg xmlns="http://www.w3.org/2000/svg"></svg><p>The chart stays linked to ${esc(addr(g.r0, g.c0) + ':' + addr(g.r1, g.c1))} and is saved inside the .xlsx as a real Excel chart.</p></div>`,
        onOpen: form => { const svg = form.querySelector('svg'), t = form.querySelector('[name=t]'), ti = form.querySelector('[name=title]'); const re = () => drawChart(svg, t.value, data, ti.value); requestAnimationFrame(re); t.onchange = re; ti.oninput = re; }
      });
      if (!v) return;
      const at = { r: g.r0, c: g.c1 + 2 }; while (M().charts.some(x => Math.abs(x.at.r - at.r) < 12 && Math.abs(x.at.c - at.c) < 5)) at.r += 13;
      M().charts.push({ id: 'c' + Date.now().toString(36), type: v.t, title: v.title, range: { ...g, hasHead: data.hasHead, hasLab: data.hasLab }, at, w: 480, h: 288 });
      render(); doc.changed();
    }
    function renderCharts() {
      const box = $('.s-charts'); const list = M().charts || [];
      box.innerHTML = list.map((ch, i) => `<div class="s-chart" data-ci="${i}" style="left:${colX[Math.min(ch.at.c, nCols - 1)] ?? HDRW}px;top:${ROWH + ch.at.r * ROWH}px;width:${ch.w}px;height:${ch.h}px"><div class="s-chart-bar"><span>${esc(ch.title || 'Chart')}</span><select data-chtype aria-label="Chart type"><option value="bar">Column</option><option value="line">Line</option><option value="pie">Pie</option></select><button data-chsvg title="Save chart picture" aria-label="Save chart picture">${icon('save')}</button><button data-chdel title="Delete chart" aria-label="Delete chart">✕</button></div><svg class="cs" xmlns="http://www.w3.org/2000/svg"></svg><span class="s-chart-rz"></span></div>`).join('');
      box.querySelectorAll('.s-chart').forEach(cd => { const ch = list[+cd.dataset.ci]; cd.querySelector('select').value = ch.type; drawChart(cd.querySelector('svg.cs'), ch.type, chartData(ch.range), ch.title); });
    }
    $('.s-charts').addEventListener('mousedown', e => {
      const cd = e.target.closest('.s-chart'); if (!cd) return; e.stopPropagation();
      const ch = M().charts[+cd.dataset.ci];
      if (e.target.closest('[data-chdel]')) { M().charts.splice(+cd.dataset.ci, 1); render(); doc.changed(); return; }
      if (e.target.closest('[data-chsvg]')) { const svg = cd.querySelector('svg.cs'); svg.setAttribute('width', svg.getBoundingClientRect().width); svg.setAttribute('height', svg.getBoundingClientRect().height); saveFile((ch.title || 'Chart') + '.svg', new XMLSerializer().serializeToString(svg)); return; }
      if (e.target.closest('select')) return;
      e.preventDefault();
      const rz = e.target.classList.contains('s-chart-rz'); const x0 = e.clientX, y0 = e.clientY, st = { ...ch.at }, w0 = ch.w, h0 = ch.h, l0 = cd.offsetLeft, t0 = cd.offsetTop;
      const mv = ev => {
        const dx = ev.clientX - x0, dy = ev.clientY - y0;
        if (rz) { ch.w = Math.max(220, w0 + dx); ch.h = Math.max(160, h0 + dy); cd.style.width = ch.w + 'px'; cd.style.height = ch.h + 'px'; }
        else { cd.style.left = (l0 + dx) + 'px'; cd.style.top = (t0 + dy) + 'px'; }
      };
      const up = () => {
        removeEventListener('mousemove', mv); removeEventListener('mouseup', up);
        if (!rz) { const x = cd.offsetLeft; let c = 0; while (c < nCols - 1 && colX[c + 1] <= x) c++; ch.at = { r: Math.max(0, Math.round((cd.offsetTop - ROWH) / ROWH)), c }; }
        if (rz || ch.at.r !== st.r || ch.at.c !== st.c || ch.w !== w0) { render(); doc.changed(); }
      };
      addEventListener('mousemove', mv); addEventListener('mouseup', up);
    });
    $('.s-charts').addEventListener('change', e => { const cd = e.target.closest('.s-chart'); if (cd && e.target.matches('[data-chtype]')) { M().charts[+cd.dataset.ci].type = e.target.value; render(); doc.changed(); } });

    /* ---------- sheet tabs ---------- */
    function renderTabs() {
      const names = hf.getSheetNames();
      $('.s-tabs').innerHTML = names.map(nm => { const id = hf.getSheetId(nm); return `<button class="s-tab ${id === sid ? 'on' : ''}" data-sid="${id}" title="Double-click to rename">${esc(nm)}</button>`; }).join('') + `<button class="tb" data-add title="Add sheet" aria-label="Add sheet">${icon('plus')}</button>${names.length > 1 ? `<button class="tb" data-delsheet title="Delete this sheet" aria-label="Delete this sheet">${icon('trash')}</button>` : ''}`;
    }
    $('.s-tabs').addEventListener('click', async e => {
      if (editing) commit();
      const t = e.target.closest('[data-sid]');
      if (t) { sid = +t.dataset.sid; act = { r: 0, c: 0 }; sel = { r0: 0, c0: 0, r1: 0, c1: 0 }; scr.scrollTop = 0; scr.scrollLeft = 0; render(); return; }
      if (e.target.closest('[data-add]')) { let i = hf.getSheetNames().length + 1; while (hf.doesSheetExist('Sheet' + i)) i++; const nm = hf.addSheet('Sheet' + i); sid = hf.getSheetId(nm); meta[sid] = { fmt: new Map(), widths: [], frozen: false, merges: [], charts: [] }; render(); doc.changed(); return; }
      if (e.target.closest('[data-delsheet]')) { const nm = hf.getSheetName(sid); if (await confirmBox('Delete ' + nm + '?', 'Formulas on other sheets that point to it will show #REF!.', 'Delete', true)) { hf.removeSheet(sid); delete meta[sid]; sid = hf.getSheetId(hf.getSheetNames()[0]); render(); doc.changed(); } }
    });
    $('.s-tabs').addEventListener('dblclick', async e => {
      const t = e.target.closest('[data-sid]'); if (!t) return; const id = +t.dataset.sid;
      const v = await dialog({ title: 'Rename sheet', body: `<input type="text" name="n" value="${esc(hf.getSheetName(id))}" maxlength="31">` });
      if (v && v.n.trim()) { try { hf.renameSheet(id, v.n.trim()); render(); doc.changed(); } catch (err) { toast(err.message); } }
    });

    /* ---------- export ---------- */
    function toWorkbook(values) {
      const wb = XLSX.utils.book_new();
      hf.getSheetNames().forEach(nm => {
        const id = hf.getSheetId(nm), d = hf.getSheetDimensions(id), m = meta[id] || { fmt: new Map(), widths: [] };
        const ws = {};
        for (let r = 0; r < d.height; r++) for (let c = 0; c < d.width; c++) {
          const s = hf.getCellSerialized({ sheet: id, row: r, col: c }); if (s === null || s === undefined || s === '') continue;
          const v = hf.getCellValue({ sheet: id, row: r, col: c }); const cell = {};
          const vv = isErr(v) ? null : v;
          if (typeof vv === 'number') { cell.t = 'n'; cell.v = vv; } else if (typeof vv === 'boolean') { cell.t = 'b'; cell.v = vv; } else if (vv === null) { cell.t = isErr(v) ? 'e' : 's'; cell.v = isErr(v) ? 0x2A : ''; } else { cell.t = 's'; cell.v = String(vv); }
          if (!values && typeof s === 'string' && s.startsWith('=')) cell.f = fromHF(s).slice(1);
          const f = m.fmt.get(r + ',' + c); let nf = f?.nf;
          if (!nf && typeof vv === 'number') { const dt = hf.getCellValueDetailedType({ sheet: id, row: r, col: c }); nf = { NUMBER_DATE: 'dd/mm/yyyy', NUMBER_DATETIME: 'dd/mm/yyyy h:mm', NUMBER_TIME: 'h:mm', NUMBER_PERCENT: '0%', NUMBER_CURRENCY: '"$"#,##0.00' }[dt]; }
          if (nf) { cell.z = nf; if (values && typeof vv === 'number') { cell.t = 's'; cell.v = XLSX.SSF.format(nf, vv); } }
          ws[XLSX.utils.encode_cell({ r, c })] = cell;
        }
        ws['!ref'] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: Math.max(0, d.height - 1), c: Math.max(0, d.width - 1) } });
        if (m.widths.length) ws['!cols'] = Array.from({ length: Math.max(d.width, m.widths.length) }, (_, i) => ({ wpx: m.widths[i] || DEFW }));
        XLSX.utils.book_append_sheet(wb, ws, nm.slice(0, 31));
      });
      return wb;
    }
    function sheetsForXlsx() {
      return hf.getSheetNames().map(nm => {
        const id = hf.getSheetId(nm), d = hf.getSheetDimensions(id), m = meta[id] || { fmt: new Map(), widths: [], merges: [], charts: [] };
        const cells = [];
        for (let r = 0; r < d.height; r++) for (let c = 0; c < d.width; c++) {
          const s = hf.getCellSerialized({ sheet: id, row: r, col: c }); const f = m.fmt.get(r + ',' + c);
          if ((s === null || s === undefined || s === '') && !f) continue;
          const v = hf.getCellValue({ sheet: id, row: r, col: c }); const vv = isErr(v) ? { error: v.value } : v;
          let nf = f?.nf;
          if (!nf && typeof v === 'number') nf = { NUMBER_DATE: 'dd/mm/yyyy', NUMBER_DATETIME: 'dd/mm/yyyy h:mm', NUMBER_TIME: 'h:mm', NUMBER_PERCENT: '0%', NUMBER_CURRENCY: '"$"#,##0.00' }[hf.getCellValueDetailedType({ sheet: id, row: r, col: c })];
          const cell = { r, c, fmt: f || nf ? { ...(f || {}), ...(nf ? { nf } : {}) } : null };
          if (typeof s === 'string' && s.startsWith('=')) { cell.f = fromHF(s).slice(1); cell.v = isErr(v) ? undefined : v; }
          else cell.v = typeof s === 'string' && s.startsWith("'") ? s.slice(1) : (s === undefined ? null : (typeof vv === 'object' && vv && !vv.error ? s : (vv?.error ? s : v)));
          cells.push(cell);
        }
        // fill in cells that only carry formatting outside the used range
        m.fmt.forEach((f, k) => { const [r, c] = k.split(',').map(Number); if (r >= d.height || c >= d.width) cells.push({ r, c, v: null, fmt: f }); });
        return { name: nm.slice(0, 31), cells, merges: m.merges || [], widths: m.widths || [], frozen: !!m.frozen, charts: (m.charts || []).map(ch => ({ ...ch, hasHead: ch.range.hasHead, hasLab: ch.range.hasLab })) };
      });
    }
    async function saveAs() {
      if (editing) commit();
      const base = doc.name.replace(/\.[^.]+$/, '');
      const v = await dialog({ title: 'Save spreadsheet', ok: 'Save', body: `<label>File name</label><input type="text" name="n" value="${esc(base)}"><label>Format</label><select name="f"><option value="xlsx">Excel workbook (.xlsx): formulas, formatting, merged cells, charts</option><option value="csv">CSV (.csv): current sheet values only</option></select>` });
      if (!v) return; const name = (v.n || 'Spreadsheet').trim();
      try {
        let data;
        if (v.f === 'xlsx') data = await XlsxIO.write(sheetsForXlsx());
        else { const wb = toWorkbook(true); data = '﻿' + XLSX.utils.sheet_to_csv(wb.Sheets[hf.getSheetName(sid).slice(0, 31)]); }
        if (await saveFile(name + '.' + v.f, data)) { if (v.f === 'xlsx') doc.rename(name + '.xlsx'); doc.saved(); }
      } catch (e) { console.error(e); toast('Could not save: ' + e.message, 5000); }
    }

    render(); setTimeout(() => wrap.focus({ preventScroll: true }), 50);
    return {
      exportMain: async () => { if (editing) commit(); return { name: doc.name.replace(/\.[^.]+$/, '') + '.xlsx', data: await XlsxIO.write(sheetsForXlsx()) }; },
      serialize: () => ({ sheets: hf.getSheetNames().map(nm => { const id = hf.getSheetId(nm), m = meta[id] || {}; return { name: nm, data: hf.getSheetSerialized(id), fmt: [...(m.fmt || new Map())], widths: m.widths || [], frozen: !!m.frozen, merges: m.merges || [], charts: m.charts || [] }; }) }),
      onShow: () => { render(); wrap.focus({ preventScroll: true }); },
      destroy: () => { ro.disconnect(); hf.destroy(); },
      _hf: () => hf
    };
  }
  Q.editors.sheet = { create };
})();
