/* ROSEdocs Writer: rich-text word processor */
(() => {
  const { esc, icon, tb, toast, dialog, saveFile } = Q;
  const FONTS = ['Calibri', 'Arial', 'Helvetica', 'Georgia', 'Times New Roman', 'Garamond', 'Verdana', 'Tahoma', 'Trebuchet MS', 'Courier New', 'Consolas', 'Inter', 'Archivo'];
  const SIZES = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 48, 72];
  const PAGE = { w: 794, h: 1123, m: 96 }; // A4 at 96 dpi, 1 inch margins

  function sanitize(html) {
    const d = new DOMParser().parseFromString(html, 'text/html');
    d.querySelectorAll('script,style,iframe,object,embed,link,meta,form,input,button,textarea,select,noscript,base').forEach(n => n.remove());
    d.querySelectorAll('*').forEach(el => [...el.attributes].forEach(a => {
      if (/^on/i.test(a.name) || (/^(href|src|xlink:href|action|formaction)$/i.test(a.name) && /^\s*(javascript|vbscript):/i.test(a.value))) el.removeAttribute(a.name);
    }));
    return d.body.innerHTML;
  }
  const baseName = n => n.replace(/\.[^.]+$/, '');

  function create(doc, payload) {
    const el = doc.el;
    el.innerHTML = `
      <div class="ribbon">
        <div class="grp">${tb('save', 'Save as…', 'save')}${tb('undo', 'Undo (Ctrl+Z)', 'undo')}${tb('redo', 'Redo (Ctrl+Y)', 'redo')}${tb('read', 'Read aloud from the cursor', icon('read') + '<span>Read aloud</span>')}</div>
        <div class="grp">
          <select data-k="block" title="Paragraph style" aria-label="Paragraph style" style="width:118px">
            <option value="p">Normal</option><option value="title">Title</option><option value="h1">Heading 1</option><option value="h2">Heading 2</option><option value="h3">Heading 3</option><option value="blockquote">Quote</option><option value="pre">Code</option>
          </select>
          <select data-k="font" title="Font" aria-label="Font" style="width:128px">${FONTS.map(f => `<option style="font-family:'${f}'">${f}</option>`).join('')}</select>
          <select data-k="size" title="Font size" aria-label="Font size" style="width:64px">${SIZES.map(s => `<option ${s === 11 ? 'selected' : ''}>${s}</option>`).join('')}</select>
        </div>
        <div class="grp">${tb('bold', 'Bold (Ctrl+B)', 'bold')}${tb('italic', 'Italic (Ctrl+I)', 'italic')}${tb('underline', 'Underline (Ctrl+U)', 'underline')}${tb('strikeThrough', 'Strikethrough', 'strike')}${tb('superscript', 'Superscript', 'sup')}${tb('subscript', 'Subscript', 'sub')}
          <label class="tb clr" title="Text colour">${icon('color')}<span class="bar" style="background:#e4002b"></span><input type="color" data-k="fore" value="#e4002b" aria-label="Text colour"></label>
          <label class="tb clr" title="Highlight">${icon('hl')}<span class="bar" style="background:#ffe14d"></span><input type="color" data-k="back" value="#ffe14d" aria-label="Highlight colour"></label>
          ${tb('removeFormat', 'Clear formatting', 'clear')}</div>
        <div class="grp">${tb('justifyLeft', 'Align left', 'left')}${tb('justifyCenter', 'Centre', 'center')}${tb('justifyRight', 'Align right', 'right')}${tb('justifyFull', 'Justify', 'justify')}
          ${tb('insertUnorderedList', 'Bulleted list', 'ul')}${tb('insertOrderedList', 'Numbered list', 'ol')}${tb('outdent', 'Decrease indent', 'outdent')}${tb('indent', 'Increase indent', 'indent')}
          <select data-k="lh" title="Line spacing" aria-label="Line spacing" style="width:62px"><option value="">↕</option><option>1</option><option>1.15</option><option>1.5</option><option>2</option><option>2.5</option><option>3</option></select></div>
        <div class="grp">${tb('link', 'Insert link (Ctrl+K)', 'link')}${tb('image', 'Insert picture', 'image')}${tb('table', 'Insert table', 'table')}${tb('hr', 'Horizontal line', 'hr')}${tb('pagebreak', 'Page break (Ctrl+Enter)', 'pb')}</div>
        <div class="grp tgrp" hidden>${tb('rowAbove', 'Insert row above', 'rowAdd', 'style="transform:scaleY(-1)"')}${tb('rowBelow', 'Insert row below', 'rowAdd')}${tb('colRight', 'Insert column right', 'colAdd')}${tb('rowDel', 'Delete row', 'rowDel')}${tb('colDel', 'Delete column', 'colDel')}${tb('tableDel', 'Delete table', 'trash')}</div>
        <div class="grp">${tb('find', 'Find and replace (Ctrl+F)', 'find')}</div>
      </div>
      <div class="findbar"><input data-k="q" placeholder="Find" aria-label="Find"><input data-k="r" placeholder="Replace with" aria-label="Replace with"><button class="btn" data-cmd="findNext">Next</button><button class="btn" data-cmd="replace1">Replace</button><button class="btn" data-cmd="replaceAll">Replace all</button><span class="fcount" style="color:var(--mute)"></span><button class="btn ghost" data-cmd="find">Close</button></div>
      <div class="w-scroll"><div class="paper" contenteditable="true" spellcheck="true"><p><br></p></div></div>
      <div class="status"><span class="wc">0 words</span><span class="cc"></span><span class="sp"></span><span>A4</span><label>Zoom <input type="range" min="50" max="200" value="100" data-k="zoom" aria-label="Zoom"></label><span class="zv">100%</span></div>
      <input type="file" accept="image/*" hidden data-k="imgfile">`;
    const $ = s => el.querySelector(s);
    const paper = $('.paper'), rib = $('.ribbon');
    paper.style.width = PAGE.w + 'px'; paper.style.minHeight = PAGE.h + 'px';
    let savedRange = null;

    /* load content */
    const setHtml = h => { paper.innerHTML = sanitize(h) || '<p><br></p>'; counts(); };
    if (payload?.restore) setHtml(payload.restore.html);
    else if (payload?.file) {
      const { ext, buf, name } = payload.file;
      paper.innerHTML = '<p style="color:#888">Opening…</p>';
      const viaMammoth = () => mammoth.convertToHtml({ arrayBuffer: buf }, { styleMap: ["p[style-name='Title'] => p.title:fresh", "p[style-name='Subtitle'] => h3:fresh", "p[style-name='Quote'] => blockquote:fresh", "p[style-name='Intense Quote'] => blockquote:fresh"] }).then(r => setHtml(r.value)).catch(e => { setHtml(''); toast('Could not read ' + name + ': ' + e.message, 5000); });
      try {
        if (ext === 'docx' || ext === 'dotx') viaMammoth();
        else if (ext === 'doc' || ext === 'dot') { const h = Legacy.docToHtml(buf); if (h === null) viaMammoth(); else setHtml(h); }
        else if (ext === 'rtf') setHtml(Legacy.rtfToHtml(new TextDecoder('windows-1252').decode(buf)));
        else if (ext === 'odt') setHtml(Legacy.odtToHtml(buf));
        else if (ext === 'md') setHtml(Legacy.mdToHtml(new TextDecoder().decode(buf)));
        else if (ext === 'html' || ext === 'htm') setHtml(new TextDecoder().decode(buf));
        else setHtml(Legacy.textToHtml(new TextDecoder().decode(buf)));
      } catch (e) { setHtml(''); toast('Could not read ' + name + ': ' + e.message, 6000); }
    } else setHtml('');

    try { document.execCommand('styleWithCSS', false, true); document.execCommand('defaultParagraphSeparator', false, 'p'); } catch (e) {}

    /* selection helpers */
    const inPaper = n => n && (n === paper || paper.contains(n));
    document.addEventListener('selectionchange', onSel);
    function onSel() {
      const s = getSelection(); if (!s.rangeCount || !inPaper(s.anchorNode)) return;
      savedRange = s.getRangeAt(0).cloneRange(); syncUI();
    }
    const restore = () => { paper.focus({ preventScroll: true }); if (savedRange) { const s = getSelection(); s.removeAllRanges(); s.addRange(savedRange); } };
    const exec = (c, v = null) => { restore(); document.execCommand(c, false, v); doc.changed(); syncUI(); };
    const curEl = () => { const s = getSelection(); let n = s.rangeCount ? s.anchorNode : null; if (n && n.nodeType === 3) n = n.parentNode; return inPaper(n) ? n : null; };
    function blocksInSel() {
      const s = getSelection(); if (!s.rangeCount) return [];
      const r = s.getRangeAt(0), out = [];
      paper.querySelectorAll('p,h1,h2,h3,h4,h5,h6,li,blockquote,pre,div').forEach(b => { if (r.intersectsNode(b) && !b.querySelector('p,li,h1,h2,h3,div')) out.push(b); });
      if (!out.length) { const b = curEl()?.closest('p,h1,h2,h3,h4,h5,h6,li,blockquote,pre,div'); if (b && b !== paper) out.push(b); }
      return out;
    }

    function syncUI() {
      ['bold', 'italic', 'underline', 'strikeThrough', 'superscript', 'subscript', 'justifyLeft', 'justifyCenter', 'justifyRight', 'justifyFull', 'insertUnorderedList', 'insertOrderedList'].forEach(c => {
        const b = rib.querySelector(`[data-cmd="${c}"]`); try { b.classList.toggle('on', document.queryCommandState(c)); } catch (e) {}
      });
      const n = curEl(); if (!n) return;
      const blk = n.closest('h1,h2,h3,blockquote,pre,p');
      $('[data-k=block]').value = blk ? (blk.classList.contains('title') ? 'title' : blk.tagName.toLowerCase()) : 'p';
      const cs = getComputedStyle(n);
      const fam = cs.fontFamily.split(',')[0].replace(/["']/g, '').trim();
      const fs = $('[data-k=font]'); if ([...fs.options].some(o => o.value === fam)) fs.value = fam;
      const pt = Math.round(parseFloat(cs.fontSize) * 0.75 * 2) / 2; const ss = $('[data-k=size]');
      if (![...ss.options].some(o => +o.value === pt)) ss.add(new Option(pt)); ss.value = String(pt);
      $('.tgrp').hidden = !n.closest('td,th');
    }

    function counts() {
      const t = paper.innerText || '';
      const w = (t.match(/\S+/g) || []).length;
      $('.wc').textContent = w.toLocaleString() + (w === 1 ? ' word' : ' words');
      $('.cc').textContent = t.replace(/\n/g, '').length.toLocaleString() + ' characters';
    }

    paper.addEventListener('input', () => { doc.changed(); counts(); });
    paper.addEventListener('keydown', e => {
      const k = e.key.toLowerCase(), mod = e.ctrlKey || e.metaKey;
      if (mod && k === 'enter') { e.preventDefault(); insertHtml('<hr class="pb"><p><br></p>'); }
      else if (mod && k === 'k') { e.preventDefault(); act('link'); }
      else if (mod && k === 'f') { e.preventDefault(); act('find'); }
      else if (mod && k === 'h') { e.preventDefault(); act('find'); }
      else if (mod && k === 's') { e.preventDefault(); act('save'); }
      else if (e.key === 'Tab' && curEl()?.closest('td,th')) { e.preventDefault(); moveCell(e.shiftKey ? -1 : 1); }
      else if (e.key === 'Tab') { e.preventDefault(); if (curEl()?.closest('li')) exec(e.shiftKey ? 'outdent' : 'indent'); else exec('insertText', '\t'); }
    });
    paper.addEventListener('click', e => {
      paper.querySelectorAll('img.sel').forEach(i => i.classList.remove('sel'));
      if (e.target.tagName === 'IMG') e.target.classList.add('sel');
      if (e.target.closest('a') && (e.ctrlKey || e.metaKey)) { const a = document.createElement('a'); a.href = e.target.closest('a').href; a.target = '_blank'; a.rel = 'noopener'; a.click(); }
    });
    paper.addEventListener('dblclick', async e => {
      if (e.target.tagName !== 'IMG') return;
      const img = e.target;
      const v = await dialog({ title: 'Picture size', body: `<label>Width in pixels (page text area is ${PAGE.w - 2 * PAGE.m}px)</label><input type="number" name="w" value="${Math.round(img.getBoundingClientRect().width)}" min="10" max="2000"><label>Alignment</label><select name="a"><option value="">In line</option><option value="left">Left, text wraps</option><option value="right">Right, text wraps</option><option value="center">Centred</option></select>` });
      if (!v) return;
      img.style.width = (+v.w || 100) + 'px'; img.style.height = 'auto'; img.removeAttribute('width'); img.removeAttribute('height');
      img.style.float = v.a === 'left' || v.a === 'right' ? v.a : ''; img.style.display = v.a === 'center' ? 'block' : ''; img.style.margin = v.a === 'center' ? '8px auto' : v.a ? '4px 12px' : '';
      doc.changed();
    });

    // put a block (table) after the paragraph holding the caret, then move the caret into it
    function insertBlock(h) {
      restore();
      let b = curEl(); while (b && b.parentNode !== paper) b = b.parentNode;
      const t = document.createElement('div'); t.innerHTML = h; const node = t.firstElementChild;
      if (b && b !== paper) { if (!b.textContent.trim() && !b.querySelector('img,table')) b.replaceWith(node); else b.after(node); } else paper.appendChild(node);
      if (!node.nextElementSibling) node.after(Object.assign(document.createElement('p'), { innerHTML: '<br>' }));
      const cell = node.querySelector('td,th') || node.nextElementSibling;
      const r = document.createRange(); r.selectNodeContents(cell); r.collapse(true); const sl = getSelection(); sl.removeAllRanges(); sl.addRange(r);
      doc.changed(); syncUI();
    }
    function insertHtml(h) { restore(); document.execCommand('insertHTML', false, h); doc.changed(); }
    function moveCell(dir) {
      const c = curEl().closest('td,th'); const cells = [...c.closest('table').querySelectorAll('td,th')];
      let i = cells.indexOf(c) + dir;
      if (i >= cells.length) { tableOp('rowBelow'); return moveCell(1); }
      if (i < 0) i = 0;
      const r = document.createRange(); r.selectNodeContents(cells[i]); r.collapse(false); const s = getSelection(); s.removeAllRanges(); s.addRange(r);
    }
    function tableOp(op) {
      const c = curEl()?.closest('td,th'); if (!c) return; const tr = c.parentNode, tbl = c.closest('table'); const ci = [...tr.children].indexOf(c);
      if (op === 'rowAbove' || op === 'rowBelow') { const nr = tr.cloneNode(true); nr.querySelectorAll('td,th').forEach(x => x.innerHTML = '<br>'); tr.parentNode.insertBefore(nr, op === 'rowAbove' ? tr : tr.nextSibling); }
      if (op === 'colRight') tbl.querySelectorAll('tr').forEach(r => { const ref = r.children[ci]; const n = document.createElement(ref?.tagName || 'td'); n.innerHTML = '<br>'; r.insertBefore(n, ref ? ref.nextSibling : null); });
      if (op === 'rowDel') { if (tbl.rows.length > 1) tr.remove(); else tbl.remove(); }
      if (op === 'colDel') { if (tr.children.length > 1) tbl.querySelectorAll('tr').forEach(r => r.children[ci]?.remove()); else tbl.remove(); }
      if (op === 'tableDel') tbl.remove();
      doc.changed(); syncUI();
    }


    /* ribbon actions */
    async function act(c) {
      switch (c) {
        case 'undo': case 'redo': exec(c); counts(); break;
        case 'link': {
          const s = getSelection(); const txt = s.toString();
          const v = await dialog({ title: 'Insert link', body: `<label>Address</label><input type="url" name="u" placeholder="https://" value="https://"><label>Text to show</label><input type="text" name="t" value="${esc(txt)}">` });
          if (!v || !/^(https?:|mailto:)/i.test(v.u)) { if (v) toast('Links need to start with https://, http:// or mailto:'); break; }
          if (txt) exec('createLink', v.u); else insertHtml(`<a href="${esc(v.u)}">${esc(v.t || v.u)}</a>&nbsp;`);
          break;
        }
        case 'image': $('[data-k=imgfile]').click(); break;
        case 'table': {
          const v = await dialog({ title: 'Insert table', body: '<div class="row"><div><label>Rows</label><input type="number" name="r" value="3" min="1" max="200"></div><div><label>Columns</label><input type="number" name="c" value="3" min="1" max="20"></div></div><label><input type="checkbox" name="h" checked> First row is a header</label>' });
          if (!v) break; const r = Math.max(1, Math.min(200, +v.r || 3)), cc = Math.max(1, Math.min(20, +v.c || 3));
          let h = '<table>'; for (let i = 0; i < r; i++) { h += '<tr>'; for (let j = 0; j < cc; j++) h += i === 0 && v.h ? '<th><br></th>' : '<td><br></td>'; h += '</tr>'; } h += '</table>';
          insertBlock(h); break;
        }
        case 'hr': insertHtml('<hr><p><br></p>'); break;
        case 'pagebreak': insertHtml('<hr class="pb"><p><br></p>'); break;
        case 'find': { const f = $('.findbar'); f.classList.toggle('on'); clearHits(); if (f.classList.contains('on')) $('[data-k=q]').focus(); else paper.focus(); break; }
        case 'findNext': findNext(); break;
        case 'read': {
          if (Q.reader.activeFor(doc)) { Q.reader.stop(); break; }
          const list = Q.reader.sentencesIn(paper);
          if (!list.length) { toast('There is no text to read yet'); break; }
          const r = savedRange && paper.contains(savedRange.startContainer) ? savedRange : null;
          Q.reader.start(Q.reader.fromList(list, r ? Q.reader.indexFrom(list, r.startContainer, r.startOffset) : 0, $('.w-scroll'), doc));
          break;
        }
        case 'replace1': replaceOne(); break;
        case 'replaceAll': replaceAll(); break;
        case 'save': saveAs(); break;
        case 'rowAbove': case 'rowBelow': case 'colRight': case 'rowDel': case 'colDel': case 'tableDel': tableOp(c); break;
        default: exec(c);
      }
    }
    rib.addEventListener('mousedown', e => { if (e.target.closest('.tb') && !e.target.closest('label')) e.preventDefault(); });
    el.addEventListener('click', e => { const b = e.target.closest('[data-cmd]'); if (b) act(b.dataset.cmd); });
    rib.addEventListener('change', e => {
      const k = e.target.dataset.k, v = e.target.value;
      if (k === 'block') {
        restore();
        document.execCommand('formatBlock', false, v === 'title' ? 'p' : v);
        blocksInSel().forEach(b => b.classList.toggle('title', v === 'title'));
        doc.changed();
      } else if (k === 'font') exec('fontName', v);
      else if (k === 'size') {
        restore(); document.execCommand('styleWithCSS', false, false); document.execCommand('fontSize', false, '7'); document.execCommand('styleWithCSS', false, true);
        paper.querySelectorAll('font[size="7"]').forEach(f => { const sp = document.createElement('span'); sp.style.fontSize = v + 'pt'; sp.innerHTML = f.innerHTML; f.replaceWith(sp); });
        paper.querySelectorAll('span[style*="xxx-large"]').forEach(sp => sp.style.fontSize = v + 'pt');
        doc.changed();
      } else if (k === 'fore' || k === 'back') { e.target.previousElementSibling.style.background = v; exec(k === 'fore' ? 'foreColor' : 'hiliteColor', v); }
      else if (k === 'lh') { restore(); blocksInSel().forEach(b => b.style.lineHeight = v); e.target.value = ''; doc.changed(); }
      else if (k === 'zoom') { paper.style.zoom = v / 100; $('.zv').textContent = v + '%'; }
      else if (k === 'imgfile') {
        const f = e.target.files[0]; e.target.value = ''; if (!f) return;
        const rd = new FileReader(); rd.onload = () => insertHtml(`<img src="${rd.result}" style="width:${Math.min(400, PAGE.w - 2 * PAGE.m)}px;height:auto">`); rd.readAsDataURL(f);
      }
    });
    // colour swatch click re-applies current colour
    rib.querySelectorAll('.clr').forEach(l => l.addEventListener('click', e => { if (e.target.tagName !== 'INPUT') { e.preventDefault(); const i = l.querySelector('input'); exec(i.dataset.k === 'fore' ? 'foreColor' : 'hiliteColor', i.value); } }));

    /* find & replace (plain text, across text nodes within one node) */
    let hits = [], hitI = -1;
    function clearHits() { paper.querySelectorAll('mark.findhit').forEach(m => m.replaceWith(...m.childNodes)); paper.normalize(); hits = []; hitI = -1; $('.fcount').textContent = ''; }
    function markAll(q) {
      clearHits(); if (!q) return;
      const ql = q.toLowerCase(); const walker = document.createTreeWalker(paper, NodeFilter.SHOW_TEXT); const nodes = [];
      while (walker.nextNode()) nodes.push(walker.currentNode);
      nodes.forEach(n => {
        let t = n.nodeValue, idx;
        while ((idx = t.toLowerCase().indexOf(ql)) >= 0) {
          const after = n.splitText(idx); n = after.splitText(q.length);
          const m = document.createElement('mark'); m.className = 'findhit'; after.replaceWith(m); m.appendChild(after); hits.push(m); t = n.nodeValue;
        }
      });
      $('.fcount').textContent = hits.length ? `${hits.length} found` : 'No matches';
    }
    $('[data-k=q]').addEventListener('input', e => markAll(e.target.value));
    $('[data-k=q]').addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); findNext(); } });
    function findNext() {
      if (!hits.length) markAll($('[data-k=q]').value); if (!hits.length) return;
      hits.forEach(h => h.style.background = ''); hitI = (hitI + 1) % hits.length; const h = hits[hitI];
      h.style.background = '#ff9f43'; h.scrollIntoView({ block: 'center' }); $('.fcount').textContent = `${hitI + 1} of ${hits.length}`;
    }
    function replaceOne() {
      if (hitI < 0) return findNext(); const h = hits[hitI]; if (!h) return;
      h.replaceWith(document.createTextNode($('[data-k=r]').value)); hits.splice(hitI, 1); hitI--; doc.changed(); counts(); findNext();
    }
    function replaceAll() {
      if (!hits.length) markAll($('[data-k=q]').value);
      const n = hits.length; hits.forEach(h => h.replaceWith(document.createTextNode($('[data-k=r]').value))); hits = []; hitI = -1; paper.normalize();
      $('.fcount').textContent = `Replaced ${n}`; if (n) { doc.changed(); counts(); }
    }

    /* saving */
    async function saveAs() {
      clearHits();
      const v = await dialog({ title: 'Save document', body: `<label>File name</label><input type="text" name="n" value="${esc(baseName(doc.name))}"><label>Format</label><select name="f"><option value="docx">Word document (.docx)</option><option value="pdf">PDF (.pdf)</option><option value="html">Web page (.html)</option><option value="txt">Plain text (.txt)</option></select>`, ok: 'Save' });
      if (!v) return;
      const name = (v.n || 'Document').trim();
      try {
        let data;
        if (v.f === 'docx') data = await toDocx(paper);
        else if (v.f === 'pdf') { toast('Building PDF…', 8000); data = await toPdf(paper); }
        else if (v.f === 'html') data = `<!DOCTYPE html><html><head><meta charset="utf-8"><title>${esc(name)}</title><style>body{font:11pt/1.5 Calibri,Arial,sans-serif;max-width:${PAGE.w - 2 * PAGE.m}px;margin:40px auto}table{border-collapse:collapse}td,th{border:1px solid #999;padding:4px 7px}hr.pb{page-break-after:always;border:0}</style></head><body>${paper.innerHTML}</body></html>`;
        else data = paper.innerText;
        if (await saveFile(name + '.' + v.f, data)) { if (v.f === 'docx') doc.rename(name + '.docx'); doc.saved(); }
      } catch (e) { console.error(e); toast('Could not save: ' + e.message, 5000); }
    }

    return {
      exportMain: async () => { clearHits(); return { name: baseName(doc.name) + '.docx', data: await toDocx(paper) }; },
      serialize: () => { clearHits(); return { html: paper.innerHTML }; },
      onShow: () => counts(),
      destroy: () => { document.removeEventListener('selectionchange', onSel); if (Q.reader.activeFor(doc)) Q.reader.stop(); }
    };
  }

  /* ---------- HTML -> DOCX ---------- */
  async function toDocx(root) {
    const D = window.docx;
    const imgs = new Map();
    for (const img of root.querySelectorAll('img')) {
      try {
        await (img.complete ? null : new Promise(r => { img.onload = img.onerror = r; }));
        const c = document.createElement('canvas'); c.width = img.naturalWidth || 1; c.height = img.naturalHeight || 1;
        c.getContext('2d').drawImage(img, 0, 0);
        const b = await new Promise(r => c.toBlob(r, 'image/png'));
        const w = Math.min(img.getBoundingClientRect().width / (parseFloat(root.style.zoom) || 1) || img.naturalWidth, PAGE.w - 2 * PAGE.m);
        imgs.set(img, { data: new Uint8Array(await b.arrayBuffer()), w: Math.round(w), h: Math.round(w * c.height / c.width) });
      } catch (e) { /* skip unreadable images */ }
    }
    const hex = c => { const m = /rgba?\((\d+),\s*(\d+),\s*(\d+)(?:,\s*([\d.]+))?/.exec(c || ''); if (!m || m[4] === '0') return null; return [m[1], m[2], m[3]].map(x => (+x).toString(16).padStart(2, '0')).join('').toUpperCase(); };
    let olInstance = 0;
    const runProps = (node) => {
      const e = node.nodeType === 3 ? node.parentElement : node; const cs = getComputedStyle(e);
      let u = false, s = false, bg = null, va = null;
      for (let a = e; a && a !== root && !/^(P|H[1-6]|LI|TD|TH|DIV|BLOCKQUOTE|PRE)$/.test(a.tagName); a = a.parentElement) {
        const ac = getComputedStyle(a); const dl = ac.textDecorationLine || '';
        if (dl.includes('underline') || a.tagName === 'U') u = true; if (dl.includes('line-through') || /^(S|STRIKE|DEL)$/.test(a.tagName)) s = true;
        if (!bg) bg = hex(ac.backgroundColor); if (!va && (ac.verticalAlign === 'super' || ac.verticalAlign === 'sub')) va = ac.verticalAlign;
        if (a.tagName === 'SUP') va = 'super'; if (a.tagName === 'SUB') va = 'sub'; if (a.tagName === 'MARK') bg = bg || 'FFFF00';
      }
      const p = { bold: +cs.fontWeight >= 600, italics: cs.fontStyle === 'italic', size: Math.round(parseFloat(cs.fontSize) * 1.5), font: cs.fontFamily.split(',')[0].replace(/["']/g, '').trim() };
      const col = hex(cs.color); if (col && col !== '141414') p.color = col;
      if (u) p.underline = {}; if (s) p.strike = true; if (bg) p.shading = { type: D.ShadingType.CLEAR, fill: bg, color: 'auto' };
      if (va === 'super') p.superScript = true; if (va === 'sub') p.subScript = true;
      return p;
    };
    function runs(node, out = []) {
      for (const n of node.childNodes) {
        if (n.nodeType === 3) { const t = n.nodeValue.replace(/\s+/g, ' '); if (t) out.push(new D.TextRun({ text: t, ...runProps(n) })); continue; }
        if (n.nodeType !== 1 || /^(UL|OL|TABLE)$/.test(n.tagName)) continue;
        if (n.tagName === 'BR') { if (n.nextSibling || !/^(P|H[1-6]|LI|TD|TH|DIV|BLOCKQUOTE)$/.test(n.parentNode.tagName)) out.push(new D.TextRun({ text: '', break: 1 })); }
        else if (n.tagName === 'IMG') { const im = imgs.get(n); if (im) out.push(new D.ImageRun({ type: 'png', data: im.data, transformation: { width: im.w, height: im.h } })); }
        else if (n.tagName === 'A' && /^(https?:|mailto:)/i.test(n.getAttribute('href') || '')) out.push(new D.ExternalHyperlink({ link: n.getAttribute('href'), children: runs(n, []).map(r => r) }));
        else if (n.tagName === 'HR') continue;
        else runs(n, out);
      }
      return out;
    }
    const paraProps = el => {
      const cs = getComputedStyle(el); const p = {};
      const al = { center: D.AlignmentType.CENTER, right: D.AlignmentType.RIGHT, end: D.AlignmentType.RIGHT, justify: D.AlignmentType.JUSTIFIED }[cs.textAlign]; if (al) p.alignment = al;
      const lh = parseFloat(cs.lineHeight), fs = parseFloat(cs.fontSize); if (lh && fs) p.spacing = { line: Math.round(lh / fs / 1.2 * 240), after: Math.round(parseFloat(cs.marginBottom) * 15) || 0 };
      const ml = parseFloat(cs.marginLeft) + parseFloat(cs.paddingLeft); if (ml > 2 && el.tagName !== 'LI') p.indent = { left: Math.round(ml * 15) };
      const h = { H1: D.HeadingLevel.HEADING_1, H2: D.HeadingLevel.HEADING_2, H3: D.HeadingLevel.HEADING_3, H4: D.HeadingLevel.HEADING_4, H5: D.HeadingLevel.HEADING_5, H6: D.HeadingLevel.HEADING_6 }[el.tagName];
      if (h) p.heading = h; if (el.classList?.contains('title')) p.heading = D.HeadingLevel.TITLE;
      return p;
    };
    const isBlock = n => n.nodeType === 1 && /^(P|DIV|H[1-6]|UL|OL|TABLE|BLOCKQUOTE|PRE|HR|SECTION|ARTICLE|HEADER|FOOTER|FIGURE)$/.test(n.tagName);
    function blocks(container, out = []) {
      let inline = [];
      const flush = () => { if (inline.length) { const tmp = document.createElement('span'); const r = []; inline.forEach(n => { const rr = n.nodeType === 3 ? (n.nodeValue.trim() ? [new D.TextRun({ text: n.nodeValue, ...runProps(n) })] : []) : (n.tagName === 'BR' ? [] : runs({ childNodes: [n] })); r.push(...rr); }); if (r.length) out.push(new D.Paragraph({ children: r, ...paraProps(container) })); inline = []; } };
      for (const n of container.childNodes) {
        if (!isBlock(n)) { inline.push(n); continue; }
        flush();
        const t = n.tagName;
        if (t === 'HR') out.push(n.classList.contains('pb') ? new D.Paragraph({ children: [new D.PageBreak()] }) : new D.Paragraph({ border: { bottom: { style: D.BorderStyle.SINGLE, size: 6, color: 'AAAAAA', space: 1 } } }));
        else if (t === 'UL' || t === 'OL') list(n, 0, out);
        else if (t === 'TABLE') out.push(table(n));
        else if ([...n.children].some(isBlock)) blocks(n, out);
        else out.push(new D.Paragraph({ children: runs(n), ...paraProps(n) }));
      }
      flush(); return out;
    }
    function list(l, level, out) {
      const ordered = l.tagName === 'OL'; const inst = ordered ? ++olInstance : 0;
      for (const li of l.children) {
        if (li.tagName !== 'LI') continue;
        const p = paraProps(li); delete p.heading;
        out.push(new D.Paragraph({ children: runs(li), ...p, numbering: { reference: ordered ? 'ol' : 'ul', level: Math.min(level, 8), instance: inst } }));
        li.querySelectorAll(':scope > ul, :scope > ol').forEach(sub => list(sub, level + 1, out));
      }
    }
    function table(t) {
      const rows = [...t.rows].map(r => new D.TableRow({ children: [...r.cells].map(c => { const ch = blocks(c, []); return new D.TableCell({ children: ch.length ? ch : [new D.Paragraph('')], columnSpan: c.colSpan > 1 ? c.colSpan : undefined, rowSpan: c.rowSpan > 1 ? c.rowSpan : undefined }); }) }));
      return new D.Table({ rows: rows.length ? rows : [new D.TableRow({ children: [new D.TableCell({ children: [new D.Paragraph('')] })] })], width: { size: 100, type: D.WidthType.PERCENTAGE } });
    }
    const lvl = (fmt, txt) => Array.from({ length: 9 }, (_, i) => ({ level: i, format: fmt, text: txt(i), alignment: D.AlignmentType.LEFT, style: { paragraph: { indent: { left: 720 * (i + 1), hanging: 360 } } } }));
    const children = blocks(root, []);
    const d = new D.Document({
      creator: 'ROSEdocs',
      styles: { default: { document: { run: { font: 'Calibri', size: 22 } } } },
      numbering: { config: [{ reference: 'ul', levels: lvl(D.LevelFormat.BULLET, i => ['•', '◦', '▪'][i % 3]) }, { reference: 'ol', levels: lvl(D.LevelFormat.DECIMAL, i => `%${i + 1}.`) }] },
      sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1440, bottom: 1440, left: 1440, right: 1440 } } }, children: children.length ? children : [new D.Paragraph('')] }]
    });
    return await D.Packer.toBlob(d);
  }

  /* ---------- HTML -> PDF (rendered pages, breaks between blocks) ---------- */
  async function toPdf(paper) {
    const cw = PAGE.w - 2 * PAGE.m, chH = PAGE.h - 2 * PAGE.m;
    const box = document.createElement('div'); box.className = 'paper';
    box.style.cssText = `position:absolute;left:0;top:0;z-index:-1;width:${cw}px;min-height:0;padding:0;margin:0;box-shadow:none;zoom:1`;
    box.innerHTML = paper.innerHTML; box.querySelectorAll('.findhit,.sel').forEach(n => n.classList.remove('findhit', 'sel'));
    document.body.appendChild(box);
    try {
      const H = box.scrollHeight; const top = box.getBoundingClientRect().top;
      const cands = [...box.querySelectorAll(':scope > *, tr, li')].map(n => n.getBoundingClientRect().top - top).filter(y => y > 0);
      const forced = [...box.querySelectorAll('hr.pb')].map(n => n.getBoundingClientRect().top - top);
      box.querySelectorAll('hr.pb').forEach(n => n.style.visibility = 'hidden');
      const cuts = []; let s = 0;
      while (s < H - 1) {
        const lim = s + chH;
        const f = forced.find(y => y > s + 1 && y <= lim);
        let e = f ?? (lim >= H ? H : Math.max(...cands.filter(y => y > s + chH * 0.3 && y <= lim), -1));
        if (e < 0) e = lim;
        cuts.push([s, Math.min(e, H)]); s = f ? f + 2 : e;
      }
      const scale = 2;
      const canvas = await html2canvas(box, { scale, backgroundColor: '#ffffff', useCORS: true, logging: false });
      const pdf = await PDFLib.PDFDocument.create();
      const pt = 0.75;
      for (const [a, b] of cuts) {
        const page = pdf.addPage([PAGE.w * pt, PAGE.h * pt]);
        const h = Math.max(1, Math.round((b - a) * scale));
        const c = document.createElement('canvas'); c.width = canvas.width; c.height = h;
        c.getContext('2d').drawImage(canvas, 0, Math.round(a * scale), canvas.width, h, 0, 0, canvas.width, h);
        const png = await pdf.embedPng(await (await new Promise(r => c.toBlob(r, 'image/png'))).arrayBuffer());
        page.drawImage(png, { x: PAGE.m * pt, y: (PAGE.h - PAGE.m - (b - a)) * pt, width: cw * pt, height: (b - a) * pt });
      }
      return await pdf.save();
    } finally { box.remove(); }
  }

  Q.editors.writer = { create };
})();
