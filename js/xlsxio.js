/* ROSEdocs .xlsx reader/writer: ExcelJS for cells, styles, merges and widths; JSZip for native Excel charts */
window.XlsxIO = (() => {
  const argb = c => c && typeof c.argb === 'string' && c.argb.length >= 6 ? '#' + c.argb.slice(-6).toLowerCase() : null;
  const toArgb = h => 'FF' + h.replace('#', '').toUpperCase();
  const colName = c => { let s = ''; c++; while (c) { const m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = (c - m - 1) / 26; } return s; };
  const parseA1 = a => { const m = /^\$?([A-Z]+)\$?(\d+)$/i.exec(a); if (!m) return null; let c = 0; for (const ch of m[1].toUpperCase()) c = c * 26 + ch.charCodeAt(0) - 64; return { r: +m[2] - 1, c: c - 1 }; };
  const parseRange = s => { const [a, b] = s.replace(/\$/g, '').split(':'); const x = parseA1(a), y = parseA1(b || a); return x && y ? { r0: Math.min(x.r, y.r), c0: Math.min(x.c, y.c), r1: Math.max(x.r, y.r), c1: Math.max(x.c, y.c) } : null; };
  const EPOCH = Date.UTC(1899, 11, 30);

  /* ---------- read ---------- */
  async function read(buf, shiftFormula) {
    const wb = new ExcelJS.Workbook();
    // ExcelJS trips over chart drawings, so hand it a copy without them; charts are read separately below
    const z = await JSZip.loadAsync(buf);
    for (const f of Object.keys(z.files).filter(n => /^xl\/worksheets\/[^/]+\.xml$/.test(n))) z.file(f, (await z.file(f).async('string')).replace(/<drawing [^>]*\/>/g, ''));
    for (const f of Object.keys(z.files).filter(n => /^xl\/worksheets\/_rels\/.+\.rels$/.test(n))) z.file(f, (await z.file(f).async('string')).replace(/<Relationship [^>]*relationships\/drawing"[^>]*\/>/g, ''));
    Object.keys(z.files).filter(n => /^xl\/(drawings|charts)\//.test(n)).forEach(n => z.remove(n));
    await wb.xlsx.load(await z.generateAsync({ type: 'arraybuffer' }));
    const sheets = [];
    wb.eachSheet(ws => {
      const data = [], fmt = [], masters = {};
      ws.eachRow({ includeEmpty: true }, (row, rn) => {
        const r = rn - 1; data[r] = data[r] || [];
        row.eachCell({ includeEmpty: false }, (cell, cn) => {
          const c = cn - 1; let v = cell.value, out = null; const f = {};
          if (v && typeof v === 'object' && !(v instanceof Date)) {
            if (v.formula !== undefined) { out = '=' + v.formula.replace(/_xlfn\.|_xlws\./g, ''); masters[cell.address] = out; }
            else if (v.sharedFormula) { const m = masters[v.sharedFormula] || (ws.getCell(v.sharedFormula).value?.formula ? '=' + ws.getCell(v.sharedFormula).value.formula : null); const mp = parseA1(v.sharedFormula); out = m && mp ? shiftFormula(m, r - mp.r, c - mp.c) : (v.result ?? null); }
            else if (v.richText) out = v.richText.map(t => t.text).join('');
            else if (v.text !== undefined) out = typeof v.text === 'string' ? v.text : (v.text.richText || []).map(t => t.text).join('');
            else if (v.error) out = v.error;
            else if (v.result !== undefined) out = v.result;
          } else if (v instanceof Date) { out = (v.getTime() - EPOCH) / 864e5; f.nf = 'dd/mm/yyyy'; }
          else out = v;
          if (typeof out === 'string' && !out.startsWith('=') && /^[+-]/.test(out) && isNaN(+out)) out = "'" + out;
          data[r][c] = out;
          if (cell.numFmt && cell.numFmt !== 'General' && typeof (v?.result ?? out) !== 'string') f.nf = cell.numFmt;
          const font = cell.font || {};
          if (font.bold) f.b = true; if (font.italic) f.i = true; if (font.underline) f.u = true; if (font.strike) f.s = true;
          const fc = argb(font.color); if (fc && fc !== '#000000') f.fc = fc;
          if (font.size && font.size !== 11) f.sz = font.size;
          const fill = cell.fill; if (fill && fill.type === 'pattern' && fill.pattern === 'solid') { const bg = argb(fill.fgColor); if (bg && bg !== '#ffffff') f.bg = bg; }
          const al = cell.alignment?.horizontal; if (al === 'center' || al === 'right' || al === 'left') f.al = al; if (cell.alignment?.wrapText) f.wrap = true;
          const bd = cell.border; if (bd && (bd.top || bd.bottom || bd.left || bd.right)) f.bd = ['top', 'right', 'bottom', 'left'].map(k => bd[k] && bd[k].style ? 1 : 0).join('');
          if (Object.keys(f).length) fmt.push([r + ',' + c, f]);
        });
      });
      for (let r = 0; r < data.length; r++) { data[r] = data[r] || []; for (let c = 0; c < data[r].length; c++) if (data[r][c] === undefined) data[r][c] = null; }
      const widths = []; (ws.columns || []).forEach((col, i) => { if (col && col.width) widths[i] = Math.round(col.width * 7 + 5); });
      const merges = (ws.model.merges || []).map(parseRange).filter(Boolean);
      const v0 = (ws.views || [])[0]; const frozen = !!(v0 && v0.state === 'frozen' && v0.ySplit >= 1);
      sheets.push({ name: ws.name.slice(0, 31), data, fmt, widths, merges, frozen, charts: [] });
    });
    try { await readCharts(buf, sheets); } catch (e) { console.warn('chart import', e); }
    return sheets;
  }

  async function readCharts(buf, sheets) {
    const zip = await JSZip.loadAsync(buf);
    const xml = async p => { const f = zip.file(p); return f ? new DOMParser().parseFromString(await f.async('string'), 'application/xml') : null; };
    const rels = async p => { const d = await xml(p.replace(/([^/]+)$/, '_rels/$1.rels')); const m = {}; d && [...d.getElementsByTagName('Relationship')].forEach(r => m[r.getAttribute('Id')] = r.getAttribute('Target')); return m; };
    const resolve = (base, t) => { if (t.startsWith('/')) return t.slice(1); const parts = base.split('/').slice(0, -1); t.split('/').forEach(x => x === '..' ? parts.pop() : parts.push(x)); return parts.join('/'); };
    const wbx = await xml('xl/workbook.xml'); const wbr = await rels('xl/workbook.xml');
    const shs = [...wbx.getElementsByTagName('sheet')];
    for (const sh of shs) {
      const name = sh.getAttribute('name'); const target = sheets.find(s => s.name === name.slice(0, 31)); if (!target) continue;
      const rid = sh.getAttribute('r:id') || sh.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
      const sp = resolve('xl/workbook.xml', wbr[rid]); const sx = await xml(sp); if (!sx) continue;
      const dr = sx.getElementsByTagName('drawing')[0]; if (!dr) continue;
      const srels = await rels(sp); const dp = resolve(sp, srels[dr.getAttribute('r:id')]); const dx = await xml(dp); if (!dx) continue;
      const drels = await rels(dp);
      for (const anc of [...dx.getElementsByTagNameNS('*', 'twoCellAnchor'), ...dx.getElementsByTagNameNS('*', 'oneCellAnchor')]) {
        const ch = anc.getElementsByTagNameNS('*', 'chart')[0]; if (!ch) continue;
        const from = anc.getElementsByTagNameNS('*', 'from')[0], to = anc.getElementsByTagNameNS('*', 'to')[0];
        const num = (n, t) => +(n?.getElementsByTagNameNS('*', t)[0]?.textContent || 0);
        const cp = resolve(dp, drels[ch.getAttribute('r:id')]); const cx = await xml(cp); if (!cx) continue;
        const type = cx.getElementsByTagNameNS('*', 'pieChart').length || cx.getElementsByTagNameNS('*', 'doughnutChart').length ? 'pie' : cx.getElementsByTagNameNS('*', 'lineChart').length ? 'line' : 'bar';
        const refs = [...cx.getElementsByTagNameNS('*', 'f')].map(f => f.textContent);
        const boxes = refs.map(f => { const m = /^(?:'?(.+?)'?!)?(.+)$/.exec(f); return m && (!m[1] || m[1] === name) ? parseRange(m[2]) : null; }).filter(Boolean);
        if (!boxes.length) continue;
        const rg = boxes.reduce((a, b) => ({ r0: Math.min(a.r0, b.r0), c0: Math.min(a.c0, b.c0), r1: Math.max(a.r1, b.r1), c1: Math.max(a.c1, b.c1) }));
        const title = [...(cx.getElementsByTagNameNS('*', 'title')[0]?.getElementsByTagNameNS('*', 't') || [])].map(t => t.textContent).join('');
        const r = num(from, 'row'), c = num(from, 'col');
        target.charts.push({ id: 'c' + Math.random().toString(36).slice(2, 8), type, title, range: rg, at: { r, c }, w: to ? Math.max(240, (num(to, 'col') - c) * 96) : 480, h: to ? Math.max(180, (num(to, 'row') - r) * 24) : 288 });
      }
    }
  }

  /* ---------- write ---------- */
  // sheets: [{name, cells:[{r,c,f,v,fmt}], merges, widths, frozen, charts:[{type,title,range,at,w,h,hasHead,hasLab}]}]
  async function write(sheets) {
    const wb = new ExcelJS.Workbook(); wb.creator = 'ROSEdocs';
    for (const s of sheets) {
      const ws = wb.addWorksheet(s.name, { views: s.frozen ? [{ state: 'frozen', ySplit: 1 }] : [] });
      for (const cell of s.cells) {
        const x = ws.getCell(cell.r + 1, cell.c + 1);
        x.value = cell.f !== undefined ? { formula: cell.f, result: cell.v ?? undefined } : cell.v;
        const f = cell.fmt; if (!f) continue;
        if (f.nf) x.numFmt = f.nf;
        if (f.b || f.i || f.u || f.s || f.fc || f.sz) x.font = { bold: !!f.b, italic: !!f.i, underline: !!f.u, strike: !!f.s, size: f.sz || 11, name: 'Calibri', ...(f.fc ? { color: { argb: toArgb(f.fc) } } : {}) };
        if (f.bg) x.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: toArgb(f.bg) } };
        if (f.al || f.wrap) x.alignment = { ...(f.al ? { horizontal: f.al } : {}), ...(f.wrap ? { wrapText: true } : {}) };
        if (f.bd) { const st = { style: 'thin', color: { argb: 'FF000000' } }; const b = {}; ['top', 'right', 'bottom', 'left'].forEach((k, i) => { if (f.bd[i] === '1') b[k] = st; }); x.border = b; }
      }
      s.merges.forEach(m => { try { ws.mergeCells(m.r0 + 1, m.c0 + 1, m.r1 + 1, m.c1 + 1); } catch (e) {} });
      s.widths.forEach((w, i) => { if (w) ws.getColumn(i + 1).width = Math.max(1, (w - 5) / 7); });
    }
    let out = await wb.xlsx.writeBuffer();
    if (sheets.some(s => s.charts.length)) out = await addCharts(out, sheets);
    return new Uint8Array(out);
  }

  const esc = s => String(s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const qs = n => `'${n.replace(/'/g, "''")}'`;
  const abs = (r0, c0, r1, c1) => `$${colName(c0)}$${r0 + 1}:$${colName(c1)}$${r1 + 1}`;
  function chartXml(ch, sheetName, idBase) {
    const { r0, c0, r1, c1 } = ch.range; const rs = r0 + (ch.hasHead ? 1 : 0), cs = c0 + (ch.hasLab ? 1 : 0);
    const pal = ['2B5FD9', 'E4002B', '178A4C', 'F0A202', '7B4FD6', '0F9BB4'];
    const sers = []; for (let c = cs; c <= c1; c++) sers.push(c);
    const ser = (c, i) => `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>${ch.hasHead ? `<c:tx><c:strRef><c:f>${esc(qs(sheetName))}!$${colName(c)}$${r0 + 1}</c:f></c:strRef></c:tx>` : ''}`
      + (ch.type === 'pie' ? '' : `<c:spPr>${ch.type === 'line' ? `<a:ln w="28575"><a:solidFill><a:srgbClr val="${pal[i % 6]}"/></a:solidFill></a:ln>` : `<a:solidFill><a:srgbClr val="${pal[i % 6]}"/></a:solidFill>`}</c:spPr>`)
      + (ch.type === 'line' ? '<c:marker><c:symbol val="none"/></c:marker>' : '')
      + (ch.hasLab ? `<c:cat><c:strRef><c:f>${esc(qs(sheetName))}!${abs(rs, c0, r1, c0)}</c:f></c:strRef></c:cat>` : '')
      + `<c:val><c:numRef><c:f>${esc(qs(sheetName))}!${abs(rs, c, r1, c)}</c:f></c:numRef></c:val>${ch.type === 'line' ? '<c:smooth val="0"/>' : ''}</c:ser>`;
    const axes = `<c:axId val="${idBase + 1}"/><c:axId val="${idBase + 2}"/>`;
    let plot;
    if (ch.type === 'pie') plot = `<c:pieChart><c:varyColors val="1"/>${ser(sers[0], 0)}<c:firstSliceAng val="0"/></c:pieChart>`;
    else if (ch.type === 'line') plot = `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${sers.map(ser).join('')}<c:marker val="1"/>${axes}</c:lineChart>`;
    else plot = `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>${sers.map(ser).join('')}<c:gapWidth val="80"/>${axes}</c:barChart>`;
    if (ch.type !== 'pie') plot += `<c:catAx><c:axId val="${idBase + 1}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:numFmt formatCode="General" sourceLinked="1"/><c:tickLblPos val="nextTo"/><c:crossAx val="${idBase + 2}"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/></c:catAx><c:valAx><c:axId val="${idBase + 2}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/><c:numFmt formatCode="General" sourceLinked="1"/><c:tickLblPos val="nextTo"/><c:crossAx val="${idBase + 1}"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>`;
    const title = ch.title ? `<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>${esc(ch.title)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>` : '<c:autoTitleDeleted val="1"/>';
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><c:roundedCorners val="0"/><c:chart>${title}<c:plotArea><c:layout/>${plot}</c:plotArea><c:legend><c:legendPos val="${ch.type === 'pie' ? 'r' : 'b'}"/><c:overlay val="0"/></c:legend><c:plotVisOnly val="1"/></c:chart></c:chartSpace>`;
  }
  async function addCharts(buf, sheets) {
    const zip = await JSZip.loadAsync(buf);
    const wbx = await zip.file('xl/workbook.xml').async('string'), wbr = await zip.file('xl/_rels/workbook.xml.rels').async('string');
    let ct = await zip.file('[Content_Types].xml').async('string');
    let chartN = 0, drawN = 0;
    for (const s of sheets) {
      if (!s.charts.length) continue;
      const m = new RegExp(`<sheet [^>]*name="${esc(s.name).replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}"[^>]*r:id="([^"]+)"`).exec(wbx) || new RegExp(`<sheet [^>]*r:id="([^"]+)"[^>]*name="${esc(s.name).replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}"`).exec(wbx);
      if (!m) continue;
      const t = new RegExp(`Id="${m[1]}"[^>]*Target="([^"]+)"`).exec(wbr) || new RegExp(`Target="([^"]+)"[^>]*Id="${m[1]}"`).exec(wbr);
      const sheetPath = 'xl/' + t[1].replace(/^\/?xl\//, '').replace(/^\//, ''); const sheetFile = sheetPath.split('/').pop();
      drawN++;
      let anchors = '', drels = '';
      s.charts.forEach((ch, i) => {
        chartN++;
        zip.file(`xl/charts/chart${chartN}.xml`, chartXml(ch, s.name, chartN * 1000));
        ct = ct.replace('</Types>', `<Override PartName="/xl/charts/chart${chartN}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/></Types>`);
        const c1 = ch.at.c + Math.max(2, Math.round(ch.w / 96)), r1 = ch.at.r + Math.max(4, Math.round(ch.h / 24));
        drels += `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart${chartN}.xml"/>`;
        anchors += `<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>${ch.at.c}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${ch.at.r}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>${c1}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r1}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${i + 2}" name="Chart ${i + 1}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId${i + 1}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`;
      });
      zip.file(`xl/drawings/drawing${drawN}.xml`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">${anchors}</xdr:wsDr>`);
      zip.file(`xl/drawings/_rels/drawing${drawN}.xml.rels`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${drels}</Relationships>`);
      ct = ct.replace('</Types>', `<Override PartName="/xl/drawings/drawing${drawN}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>`);
      const relPath = sheetPath.replace(sheetFile, `_rels/${sheetFile}.rels`);
      let srel = zip.file(relPath) ? await zip.file(relPath).async('string') : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
      srel = srel.replace('</Relationships>', `<Relationship Id="rIdQuireDrawing" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing${drawN}.xml"/></Relationships>`);
      zip.file(relPath, srel);
      let sx = await zip.file(sheetPath).async('string');
      if (!/xmlns:r=/.test(sx.slice(0, 600))) sx = sx.replace('<worksheet ', '<worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ');
      const tag = '<drawing r:id="rIdQuireDrawing"/>';
      const before = ['<legacyDrawing', '<legacyDrawingHF', '<picture', '<oleObjects', '<controls', '<webPublishItems', '<tableParts', '<extLst', '</worksheet>'].map(k => sx.indexOf(k)).filter(i => i >= 0);
      const at = Math.min(...before); sx = sx.slice(0, at) + tag + sx.slice(at);
      zip.file(sheetPath, sx);
    }
    zip.file('[Content_Types].xml', ct);
    return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  }

  return { read, write, parseRange };
})();
