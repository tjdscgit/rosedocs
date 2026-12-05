/* Importers for formats without a mature browser library: legacy .doc (text), .rtf, .odt */
window.Legacy = (() => {
  const esc = Q.esc;
  const textToHtml = t => t.split(/\r\n|\r|\n/).map(l => `<p>${esc(l) || '<br>'}</p>`).join('');

  /* Word 97-2003 binary .doc: piece table for text, CHPX/PAPX for formatting, Data stream for pictures */
  const ICO = [null, '#000000', '#0000ff', '#00ffff', '#00ff00', '#ff00ff', '#ff0000', '#ffff00', '#ffffff', '#000080', '#008080', '#008000', '#800080', '#800000', '#808000', '#808080', '#c0c0c0'];
  function sprms(bytes, start, end, fn) {
    let p = start;
    while (p + 2 <= end) {
      const op = bytes[p] | bytes[p + 1] << 8; p += 2;
      const spra = op >> 13; let len;
      if (spra === 6) { if (op === 0xD608) { len = (bytes[p] | bytes[p + 1] << 8) + 1; p += 1; } else { len = bytes[p]; p += 1; } }
      else len = [1, 1, 2, 4, 2, 2, 0, 3][spra];
      if (p + len > end) break;
      fn(op, p, len); p += len;
    }
  }
  const u16 = (b, o) => b[o] | b[o + 1] << 8, u32 = (b, o) => (b[o] | b[o + 1] << 8 | b[o + 2] << 16 | b[o + 3] << 24) >>> 0;
  function docToHtml(buf) {
    const u8 = new Uint8Array(buf);
    const s = String.fromCharCode(...u8.slice(0, 6));
    if (s.startsWith('{\\rtf')) return rtfToHtml(new TextDecoder('latin1').decode(u8));
    if (u8[0] === 0x50 && u8[1] === 0x4b) return null; // actually a .docx
    if (/^\s*</.test(s)) return new TextDecoder().decode(u8);
    const cfb = XLSX.CFB.read(u8, { type: 'array' });
    const wdE = XLSX.CFB.find(cfb, 'WordDocument');
    if (!wdE) throw new Error('This .doc file has no Word document stream');
    const wd = new Uint8Array(wdE.content);
    if (u16(wd, 0) !== 0xA5EC) throw new Error('Unrecognised .doc format (Word 6/95 or older)');
    const flags = u16(wd, 0x0A);
    if (flags & 0x0100) throw new Error('This .doc is password-protected');
    const tblE = XLSX.CFB.find(cfb, (flags & 0x0200) ? '1Table' : '0Table');
    if (!tblE) throw new Error('This .doc file is missing its table stream');
    const tb = new Uint8Array(tblE.content);
    const dataE = XLSX.CFB.find(cfb, 'Data'); const data = dataE ? new Uint8Array(dataE.content) : null;
    const ccpText = u32(wd, 0x4C);
    const fib = o => [u32(wd, o), u32(wd, o + 4)];

    // 1. text with the file offset (fc) of every character
    const [fcClx, lcbClx] = fib(0x1A2);
    let p = fcClx; const end = fcClx + lcbClx;
    while (p < end && tb[p] === 1) p += 3 + u16(tb, p + 1);
    if (tb[p] !== 2) throw new Error('Could not read the text of this .doc');
    const lcb = u32(tb, p + 1); p += 5;
    const n = (lcb - 4) / 12;
    const cp1252 = new TextDecoder('windows-1252'), utf16 = new TextDecoder('utf-16le');
    const chars = [], fcs = [];
    for (let i = 0; i < n && chars.length < ccpText; i++) {
      const cpStart = u32(tb, p + i * 4), cpEnd = u32(tb, p + (i + 1) * 4);
      let fc = u32(tb, p + (n + 1) * 4 + i * 8 + 2); const len = cpEnd - cpStart;
      const comp = !!(fc & 0x40000000);
      if (comp) { fc = (fc & ~0x40000000) / 2; const t = cp1252.decode(wd.subarray(fc, fc + len)); for (let k = 0; k < t.length; k++) { chars.push(t[k]); fcs.push(fc + k); } }
      else { const t = utf16.decode(wd.subarray(fc, fc + len * 2)); for (let k = 0; k < t.length; k++) { chars.push(t[k]); fcs.push(fc + k * 2); } }
    }
    chars.length = fcs.length = Math.min(chars.length, ccpText);

    // 2. character runs (CHPX FKPs)
    const runs = [];
    try {
      const [fcB, lcbB] = fib(0xFA); const nb = (lcbB - 4) / 8;
      for (let i = 0; i < nb; i++) {
        const pg = (u32(tb, fcB + (nb + 1) * 4 + i * 4) & 0x3FFFFF) * 512; const page = wd.subarray(pg, pg + 512);
        const crun = page[511];
        for (let k = 0; k < crun; k++) {
          const f0 = u32(page, k * 4), f1 = u32(page, (k + 1) * 4), off = page[4 * (crun + 1) + k] * 2; const pr = {};
          if (off) { const cb = page[off]; sprms(page, off + 1, off + 1 + cb, (op, q, len) => {
            const v = page[q], on = v === 1 || v === 0x81;
            if (op === 0x0835) pr.b = on; else if (op === 0x0836) pr.i = on; else if (op === 0x0837 || op === 0x2A53) pr.s = on || pr.s;
            else if (op === 0x2A3E) pr.u = v !== 0; else if (op === 0x4A43) pr.sz = u16(page, q) / 2;
            else if (op === 0x2A42 && ICO[v]) pr.color = ICO[v]; else if (op === 0x6870 && !page[q + 3]) pr.color = '#' + [page[q], page[q + 1], page[q + 2]].map(x => x.toString(16).padStart(2, '0')).join('');
            else if (op === 0x2A0C && ICO[v]) pr.hl = ICO[v]; else if (op === 0x2A48) pr.va = v === 1 ? 'super' : v === 2 ? 'sub' : null;
            else if (op === 0x6A03) pr.pic = u32(page, q); else if (op === 0x0855) pr.spec = on; else if (op === 0x0806) pr.data = on;
          }); }
          runs.push([f0, f1, pr]);
        }
      }
    } catch (e) { console.warn('doc chpx', e); }
    runs.sort((x, y) => x[0] - y[0]);
    let ri = 0; const chpAt = fc => { if (!runs.length) return {}; if (runs[ri] && (fc < runs[ri][0] || fc >= runs[ri][1])) { let lo = 0, hi = runs.length - 1; ri = 0; while (lo <= hi) { const m = (lo + hi) >> 1; if (runs[m][1] <= fc) lo = m + 1; else if (runs[m][0] > fc) hi = m - 1; else { ri = m; break; } } } const r = runs[ri]; return r && fc >= r[0] && fc < r[1] ? r[2] : {}; };

    // 3. style names -> sti, so we can spot headings and titles
    const sti = [];
    try {
      const [fcS, lcbS] = fib(0xA2);
      if (lcbS) { const cbStshi = u16(tb, fcS); const cstd = u16(tb, fcS + 2); let q = fcS + 2 + cbStshi;
        for (let i = 0; i < cstd; i++) { const cb = u16(tb, q); if (cb) sti[i] = u16(tb, q + 2) & 0x0FFF; q += 2 + cb; } }
    } catch (e) {}

    // 4. paragraph properties (PAPX FKPs)
    const paps = [];
    try {
      const [fcB, lcbB] = fib(0x102); const nb = (lcbB - 4) / 8;
      for (let i = 0; i < nb; i++) {
        const pg = (u32(tb, fcB + (nb + 1) * 4 + i * 4) & 0x3FFFFF) * 512; const page = wd.subarray(pg, pg + 512);
        const crun = page[511];
        for (let k = 0; k < crun; k++) {
          const f0 = u32(page, k * 4), f1 = u32(page, (k + 1) * 4), off = page[4 * (crun + 1) + 13 * k] * 2; const pr = {};
          if (off) { let cb = page[off], st, len; if (cb === 0) { st = off + 2; len = 2 * page[off + 1]; } else { st = off + 1; len = 2 * cb - 1; }
            pr.istd = u16(page, st);
            sprms(page, st + 2, st + len, (op, q) => { if (op === 0x2403 || op === 0x2461) pr.jc = page[q]; else if (op === 0x460B) pr.ilfo = u16(page, q); else if (op === 0x260A) pr.ilvl = page[q]; }); }
          paps.push([f0, f1, pr]);
        }
      }
    } catch (e) { console.warn('doc papx', e); }
    const papAt = fc => { for (const r of paps) if (fc >= r[0] && fc < r[1]) return r[2]; return {}; };

    // 5. pictures from the Data stream
    const picture = loc => {
      if (!data || loc >= data.length) return '';
      const lcbP = u32(data, loc), cbH = u16(data, loc + 4); const stop = Math.min(data.length, loc + lcbP);
      const w = Math.round(u16(data, loc + 0x1C) * (u16(data, loc + 0x20) || 1000) / 1000 / 15), h = Math.round(u16(data, loc + 0x1E) * (u16(data, loc + 0x22) || 1000) / 1000 / 15);
      for (let q = loc + cbH; q < stop - 8; q++) {
        let type = null;
        if (data[q] === 0x89 && data[q + 1] === 0x50 && data[q + 2] === 0x4E && data[q + 3] === 0x47) type = 'png';
        else if (data[q] === 0xFF && data[q + 1] === 0xD8 && data[q + 2] === 0xFF) type = 'jpeg';
        else if (data[q] === 0x47 && data[q + 1] === 0x49 && data[q + 2] === 0x46 && data[q + 3] === 0x38) type = 'gif';
        if (!type) continue;
        let bin = ''; const sub = data.subarray(q, stop); for (let k = 0; k < sub.length; k += 0x8000) bin += String.fromCharCode(...sub.subarray(k, k + 0x8000));
        return `<img src="data:image/${type};base64,${btoa(bin)}" style="${w > 4 && w < 2000 ? `width:${Math.min(w, 602)}px;` : 'max-width:100%;'}height:auto">`;
      }
      return '';
    };

    // 6. build HTML paragraph by paragraph
    const runHtml = (txt, pr) => {
      let h = esc(txt).replace(/\x0b/g, '<br>').replace(/[\x00-\x08\x0c\x0e-\x1f]/g, '');
      if (!h) return '';
      let st = '';
      if (pr.sz && pr.sz !== 11) st += `font-size:${pr.sz}pt;`; if (pr.color && pr.color !== '#000000') st += `color:${pr.color};`; if (pr.hl) st += `background:${pr.hl};`;
      if (st) h = `<span style="${st}">${h}</span>`;
      if (pr.b) h = `<b>${h}</b>`; if (pr.i) h = `<i>${h}</i>`; if (pr.u) h = `<u>${h}</u>`; if (pr.s) h = `<s>${h}</s>`;
      if (pr.va === 'super') h = `<sup>${h}</sup>`; if (pr.va === 'sub') h = `<sub>${h}</sub>`;
      return h;
    };
    let html = '', para = '', cur = '', curPr = null, field = [], cells = [], rowOpen = false, list = false;
    const flushRun = () => { if (cur) para += runHtml(cur, curPr || {}); cur = ''; };
    for (let i = 0; i < chars.length; i++) {
      const ch = chars[i], fc = fcs[i];
      if (ch === '\x13') { flushRun(); field.push('code'); continue; }
      if (ch === '\x14') { if (field.length) field[field.length - 1] = 'res'; continue; }
      if (ch === '\x15') { field.pop(); continue; }
      if (field.includes('code')) continue;
      const pr = chpAt(fc);
      if ((ch === '\x01' || ch === '\x08') && pr.pic !== undefined && (pr.spec || ch === '\x01')) { flushRun(); para += picture(pr.pic); continue; }
      if (ch === '\x07') { // end of cell, or end of row when the cell list is already complete
        flushRun(); if (list) { html += '</ul>'; list = false; }
        cells.push(para); para = ''; rowOpen = true;
        const isRowEnd = cells.length > 1 && cells[cells.length - 1] === '' && i > 0 && chars[i - 1] === '\x07';
        if (isRowEnd) { cells.pop(); if (!html.endsWith('</tr>')) html += '<table>'; else html = html.slice(0, -8 /* </table> */) ; html += '<tr>' + cells.map(c => `<td>${c || '<br>'}</td>`).join('') + '</tr></table>'; cells = []; rowOpen = false; }
        continue;
      }
      if (ch === '\r' || ch === '\x0c') {
        flushRun();
        const pp = papAt(fc); const t = sti[pp.istd];
        const al = { 1: 'center', 2: 'right', 3: 'justify' }[pp.jc]; const sty = al ? ` style="text-align:${al}"` : '';
        if (pp.ilfo) { if (!list) { html += '<ul>'; list = true; } html += `<li${sty}>${para || '<br>'}</li>`; }
        else {
          if (list) { html += '</ul>'; list = false; }
          const tag = t >= 1 && t <= 3 ? 'h' + t : t >= 4 && t <= 9 ? 'h3' : 'p';
          html += `<${tag}${t === 62 ? ' class="title"' : ''}${sty}>${para || '<br>'}</${tag}>`;
        }
        para = ''; if (ch === '\x0c') html += '<hr class="pb">';
        continue;
      }
      if (pr !== curPr && JSON.stringify(pr) !== JSON.stringify(curPr)) { flushRun(); curPr = pr; }
      cur += ch;
    }
    flushRun(); if (para) html += `<p>${para}</p>`; if (list) html += '</ul>';
    return html.replace(/<\/table><table>/g, '');
  }

  /* RTF: text, paragraphs, bold/italic/underline, simple tables */
  function rtfToHtml(src) {
    const skipDest = new Set(['fonttbl', 'colortbl', 'stylesheet', 'info', 'pict', 'header', 'footer', 'headerl', 'headerr', 'footerl', 'footerr', 'object', 'themedata', 'colorschememapping', 'latentstyles', 'datastore', 'xmlnstbl', 'listtable', 'listoverridetable', 'rsidtbl', 'generator', 'fldinst', 'filetbl', 'revtbl', 'pgdsctbl', 'mmathPr', 'wgrffmtfilter', 'shp', 'nonshppict']);
    let i = 0, html = '', para = '', uc = 1;
    const stack = []; let st = { b: 0, i: 0, u: 0, skip: false };
    let rowCells = null, cell = '', inTable = false, tableHtml = '';
    let intbl = false;
    const closeTable = () => { if (rowCells && (rowCells.length || cell)) tableHtml += '<tr>' + [...rowCells, cell].filter((x, k, a) => k < a.length - 1 || x).map(x => `<td>${x}</td>`).join('') + '</tr>'; html += `<table>${tableHtml}</table>`; inTable = false; rowCells = null; cell = ''; tableHtml = ''; };
    const flushRun = txt => { if (!txt || st.skip) return; if (inTable && !intbl) closeTable(); let h = esc(txt); if (st.b) h = `<b>${h}</b>`; if (st.i) h = `<i>${h}</i>`; if (st.u) h = `<u>${h}</u>`; if (inTable) cell += h; else para += h; };
    const endPara = () => { if (inTable && intbl) { cell += '<br>'; return; } if (inTable) closeTable(); html += `<p>${para || '<br>'}</p>`; para = ''; };
    while (i < src.length) {
      const c = src[i];
      if (c === '{') { stack.push({ ...st }); i++; continue; }
      if (c === '}') { st = stack.pop() || st; i++; continue; }
      if (c === '\\') {
        const m = /^\\([a-zA-Z]+)(-?\d+)? ?|^\\'([0-9a-fA-F]{2})|^\\(.)/s.exec(src.slice(i, i + 40));
        if (!m) { i++; continue; }
        i += m[0].length;
        if (m[3]) { flushRun(new TextDecoder('windows-1252').decode(new Uint8Array([parseInt(m[3], 16)]))); continue; }
        if (m[4]) { if (m[4] === '*') st.skip = true; else if ('\\{}'.includes(m[4])) flushRun(m[4]); else if (m[4] === '~') flushRun('\u00a0'); else if (m[4] === '\n' || m[4] === '\r') endPara(); continue; }
        const w = m[1], n = m[2] === undefined ? null : +m[2];
        if (skipDest.has(w)) st.skip = true;
        else if (w === 'par') endPara();
        else if (w === 'line') flushRun('\n');
        else if (w === 'tab') flushRun('\t');
        else if (w === 'b') st.b = n === 0 ? 0 : 1; else if (w === 'i') st.i = n === 0 ? 0 : 1;
        else if (w === 'ul') st.u = n === 0 ? 0 : 1; else if (w === 'ulnone') st.u = 0;
        else if (w === 'plain') { st.b = st.i = st.u = 0; }
        else if (w === 'uc') uc = n;
        else if (w === 'u') {
          let code = n < 0 ? n + 65536 : n; if (code === 0xF0B7 || code === 0xF0A7) code = 0x2022;
          flushRun(String.fromCharCode(code));
          for (let k = 0; k < uc; k++) { if (src[i] === '\\' && src[i + 1] === "'") i += 4; else i += 1; }
        }
        else if (w === 'pard') intbl = false;
        else if (w === 'intbl') { intbl = true; if (!inTable) { inTable = true; tableHtml = ''; rowCells = []; cell = ''; } }
        else if (w === 'cell') { (rowCells = rowCells || []).push(cell.replace(/(<br>)+$/, '')); cell = ''; }
        else if (w === 'row') { tableHtml += '<tr>' + (rowCells || []).map(x => `<td>${x}</td>`).join('') + '</tr>'; rowCells = []; }
        else if (w === 'emdash') flushRun('—'); else if (w === 'endash') flushRun('–'); else if (w === 'bullet') flushRun('•');
        else if (w === 'lquote') flushRun('‘'); else if (w === 'rquote') flushRun('’'); else if (w === 'ldblquote') flushRun('“'); else if (w === 'rdblquote') flushRun('”');
        else if (w === 'page') { endPara(); html += '<hr class="pb">'; }
        continue;
      }
      if (c === '\r' || c === '\n') { i++; continue; }
      let j = i; while (j < src.length && !'\\{}\r\n'.includes(src[j])) j++;
      flushRun(src.slice(i, j)); i = j;
    }
    if (inTable) closeTable();
    if (para) html += `<p>${para}</p>`;
    return html;
  }

  /* OpenDocument Text (.odt): headings, paragraphs, lists, tables, bold/italic via automatic styles */
  function odtToHtml(buf) {
    const z = XLSX.CFB.read(new Uint8Array(buf), { type: 'array' });
    const f = XLSX.CFB.find(z, 'content.xml'); if (!f) throw new Error('Not an OpenDocument text file');
    const xml = new DOMParser().parseFromString(new TextDecoder().decode(f.content), 'application/xml');
    const NS = { text: 'urn:oasis:names:tc:opendocument:xmlns:text:1.0', table: 'urn:oasis:names:tc:opendocument:xmlns:table:1.0', style: 'urn:oasis:names:tc:opendocument:xmlns:style:1.0', fo: 'urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0' };
    const styles = {};
    xml.querySelectorAll('automatic-styles > style').forEach(s => {
      const tp = s.getElementsByTagNameNS(NS.style, 'text-properties')[0]; if (!tp) return;
      styles[s.getAttributeNS(NS.style, 'name')] = { b: tp.getAttributeNS(NS.fo, 'font-weight') === 'bold', i: tp.getAttributeNS(NS.fo, 'font-style') === 'italic', u: !!tp.getAttributeNS(NS.style, 'text-underline-style') && tp.getAttributeNS(NS.style, 'text-underline-style') !== 'none' };
    });
    const inl = node => [...node.childNodes].map(n => {
      if (n.nodeType === 3) return esc(n.nodeValue);
      const l = n.localName;
      if (l === 's') return '&nbsp;'.repeat(+(n.getAttributeNS(NS.text, 'c') || 1));
      if (l === 'tab') return '&emsp;'; if (l === 'line-break') return '<br>';
      if (l === 'a') return `<a href="${esc(n.getAttribute('xlink:href') || '')}">${inl(n)}</a>`;
      if (l === 'span') { const s = styles[n.getAttributeNS(NS.text, 'style-name')] || {}; let h = inl(n); if (s.b) h = `<b>${h}</b>`; if (s.i) h = `<i>${h}</i>`; if (s.u) h = `<u>${h}</u>`; return h; }
      return inl(n);
    }).join('');
    const blk = node => [...node.childNodes].map(n => {
      const l = n.localName;
      if (l === 'h') return `<h${Math.min(3, +(n.getAttributeNS(NS.text, 'outline-level') || 1))}>${inl(n)}</h${Math.min(3, +(n.getAttributeNS(NS.text, 'outline-level') || 1))}>`;
      if (l === 'p') return `<p>${inl(n) || '<br>'}</p>`;
      if (l === 'list') return `<ul>${[...n.childNodes].filter(x => x.localName === 'list-item').map(li => `<li>${blk(li).replace(/^<p>|<\/p>$/g, '')}</li>`).join('')}</ul>`;
      if (l === 'table') return `<table>${[...n.getElementsByTagNameNS(NS.table, 'table-row')].map(r => `<tr>${[...r.getElementsByTagNameNS(NS.table, 'table-cell')].map(c => `<td>${blk(c)}</td>`).join('')}</tr>`).join('')}</table>`;
      if (l === 'section' || l === 'soft-page-break') return blk(n);
      return '';
    }).join('');
    const body = xml.getElementsByTagNameNS(NS.office = 'urn:oasis:names:tc:opendocument:xmlns:office:1.0', 'text')[0];
    return body ? blk(body) : '';
  }

  /* tiny Markdown subset for .md files */
  function mdToHtml(src) {
    const inline = s => esc(s).replace(/\*\*(.+?)\*\*/g, '<b>$1</b>').replace(/\*(.+?)\*/g, '<i>$1</i>').replace(/`(.+?)`/g, '<code>$1</code>').replace(/\[(.+?)\]\((https?:[^)]+)\)/g, '<a href="$2">$1</a>');
    let html = '', list = null;
    const closeList = () => { if (list) { html += `</${list}>`; list = null; } };
    for (const line of src.split(/\r?\n/)) {
      let m;
      if ((m = /^(#{1,3})\s+(.*)/.exec(line))) { closeList(); html += `<h${m[1].length}>${inline(m[2])}</h${m[1].length}>`; }
      else if ((m = /^\s*[-*+]\s+(.*)/.exec(line))) { if (list !== 'ul') { closeList(); html += '<ul>'; list = 'ul'; } html += `<li>${inline(m[1])}</li>`; }
      else if ((m = /^\s*\d+[.)]\s+(.*)/.exec(line))) { if (list !== 'ol') { closeList(); html += '<ol>'; list = 'ol'; } html += `<li>${inline(m[1])}</li>`; }
      else if ((m = /^>\s?(.*)/.exec(line))) { closeList(); html += `<blockquote>${inline(m[1])}</blockquote>`; }
      else if (/^(-{3,}|\*{3,})$/.test(line.trim())) { closeList(); html += '<hr>'; }
      else if (line.trim()) { closeList(); html += `<p>${inline(line)}</p>`; }
      else closeList();
    }
    closeList(); return html;
  }

  return { docToHtml, rtfToHtml, odtToHtml, mdToHtml, textToHtml };
})();
