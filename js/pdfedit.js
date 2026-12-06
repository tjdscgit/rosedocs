/* ROSEdocs PDF: view with pdf.js, mark up and reorganise, save with pdf-lib */
(() => {
  const { esc, icon, tb, toast, dialog, saveFile } = Q;
  const A4 = [595.28, 841.89];
  const hexRgb = h => { const n = parseInt(h.slice(1), 16); return PDFLib.rgb((n >> 16 & 255) / 255, (n >> 8 & 255) / 255, (n & 255) / 255); };
  const dataUrlBytes = u => Uint8Array.from(atob(u.split(',')[1]), c => c.charCodeAt(0));
  const FONTS = { Helvetica: ['Helvetica', 'Arial, Helvetica, sans-serif'], Times: ['TimesRoman', '"Times New Roman", Times, serif'], Courier: ['Courier', '"Courier New", Courier, monospace'] };

  function create(doc, payload) {
    if (!pdfjsLib.GlobalWorkerOptions.workerSrc) pdfjsLib.GlobalWorkerOptions.workerSrc = window.QUIRE_PDF_WORKER || 'https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/build/pdf.worker.min.js';
    const el = doc.el;
    el.innerHTML = `
      <div class="ribbon">
        <div class="grp">${tb('save', 'Save PDF', 'save')}${tb('undo', 'Undo (Ctrl+Z)', 'undo')}${tb('redo', 'Redo (Ctrl+Y)', 'redo')}${tb('read', 'Read aloud from this page or the selected text', icon('read') + '<span>Read aloud</span>')}</div>
        <div class="grp tools">${tb('t-select', 'Select text and move marks', 'select')}${tb('t-text', 'Add text', 'text')}${tb('t-pen', 'Draw', 'pen')}${tb('t-hl', 'Highlight', 'hl')}${tb('t-box', 'Rectangle', 'rect')}${tb('t-white', 'White-out (cover content)', 'white')}${tb('t-edit', 'Edit existing text: click a line of PDF text to change it', 'editText')}${tb('t-redact', 'Redact: permanently remove what is under the box', 'redact')}${tb('image', 'Add picture', 'image')}${tb('sign', 'Add signature', 'sign')}</div>
        <div class="grp p-props">
          <select data-k="font" title="Font" aria-label="Font"><option>Helvetica</option><option>Times</option><option>Courier</option></select>
          <input type="number" data-k="size" value="14" min="4" max="144" title="Text size" aria-label="Text size" style="width:58px">
          <label class="tb clr" title="Colour">${icon('color')}<span class="bar" style="background:#1a1a1a"></span><input type="color" data-k="color" value="#1a1a1a" aria-label="Colour"></label>
          <select data-k="width" title="Pen width" aria-label="Pen width"><option value="1">Thin</option><option value="2" selected>Medium</option><option value="4">Thick</option></select>
          ${tb('delAnn', 'Delete selected mark (Delete)', 'trash')}
        </div>
        <div class="grp">${tb('zoomout', 'Zoom out', 'zoomout')}<select data-k="zoom" aria-label="Zoom"><option value="fit">Fit width</option><option value="0.5">50%</option><option value="0.75">75%</option><option value="1">100%</option><option value="1.25">125%</option><option value="1.5">150%</option><option value="2">200%</option><option value="3">300%</option></select>${tb('zoomin', 'Zoom in', 'zoomin')}</div>
        <div class="grp">${tb('addpdf', 'Add pages from another PDF (merge)', 'addpdf')}${tb('blank', 'Insert blank page after current', 'plus')}${tb('find', 'Find text (Ctrl+F)', 'find')}</div>
      </div>
      <div class="findbar"><input data-k="q" placeholder="Find in PDF" aria-label="Find in PDF"><button class="btn" data-cmd="findNext">Next</button><span class="fcount" style="color:var(--mute)"></span><button class="btn ghost" data-cmd="find">Close</button></div>
      <div class="p-body"><div class="p-thumbs"></div><div class="p-scroll p-view" data-tool="select"></div></div>
      <div class="status"><span class="pinfo"></span><span class="sp"></span><span class="hint">Tip: pick a tool above, then click or drag on a page. Double-click your text to edit it.</span></div>
      <input type="file" hidden accept="image/*" data-k="imgfile"><input type="file" hidden accept=".pdf,application/pdf" data-k="pdffile">`;
    const $ = s => el.querySelector(s);
    const view = $('.p-scroll'), thumbs = $('.p-thumbs');
    let sources = [], pages = [], zoom = 'fit', tool = 'select', cur = 0, selAnn = null, pendingImg = null;
    let fields = [], formVals = {};
    const hist = [], redo = [];

    /* ---------- loading ---------- */
    async function addSource(bytes) {
      const pdf = await pdfjsLib.getDocument({ data: bytes.slice(), isEvalSupported: false }).promise;
      sources.push({ bytes, pdf }); return { pdf, i: sources.length - 1 };
    }
    async function init() {
      try {
        if (payload?.restore) {
          for (const b of payload.restore.sources) await addSource(b);
          pages = payload.restore.pages;
        } else {
          const { pdf, i } = await addSource(new Uint8Array(payload.file.buf));
          pages = Array.from({ length: pdf.numPages }, (_, k) => ({ src: i, idx: k, rot: 0, ann: [] }));
        }
        if (payload?.restore?.formVals) formVals = payload.restore.formVals;
        await readForm();
        await layout();
        if (fields.length) toast(`This PDF has ${fields.length} form field${fields.length === 1 ? '' : 's'} you can fill in`, 4000);
      } catch (e) {
        console.error(e);
        view.innerHTML = `<p style="text-align:center;color:var(--mute);padding:40px">${e.name === 'PasswordException' ? 'This PDF is password-protected. Opening protected PDFs is not supported yet.' : 'Could not open this PDF: ' + esc(e.message)}</p>`;
      }
    }

    /* ---------- form fields (read with pdf-lib, drawn as live inputs) ---------- */
    async function readForm() {
      try {
        const d = await PDFLib.PDFDocument.load(sources[0].bytes, { ignoreEncryption: true });
        const form = d.getForm(); const pgs = d.getPages();
        for (const f of form.getFields()) {
          const L = PDFLib; const type = f instanceof L.PDFTextField ? 'text' : f instanceof L.PDFCheckBox ? 'check' : (f instanceof L.PDFDropdown || f instanceof L.PDFOptionList) ? 'select' : f instanceof L.PDFRadioGroup ? 'radio' : null;
          if (!type) continue;
          const name = f.getName(); let value = '', options = [];
          try {
            if (type === 'text') value = f.getText() || '';
            else if (type === 'check') value = f.isChecked();
            else if (type === 'select') { options = f.getOptions(); value = (f.getSelected() || [])[0] || ''; }
            else if (type === 'radio') { options = f.getOptions(); value = f.getSelected() || ''; }
          } catch (e) {}
          const widgets = f.acroField.getWidgets().map((w, k) => {
            const ref = d.context.getObjectRef(w.dict); const pg = ref ? d.findPageForAnnotationRef(ref) : null;
            const r = w.getRectangle(); return { page: pg ? pgs.indexOf(pg) : -1, x: r.x, y: r.y, w: r.width, h: r.height, opt: options[k] };
          }).filter(w => w.page >= 0);
          if (!(name in formVals)) formVals[name] = value;
          fields.push({ name, type, options, widgets, multi: type === 'text' && f.isMultiline?.() });
        }
      } catch (e) { console.warn('form read', e); }
    }
    async function drawFields(i, d, v, s) {
      const p = pages[i]; if (p.src !== 0 || !fields.length) return;
      const ov = d.querySelector('.ov'); ov.querySelectorAll('.fld').forEach(n => n.remove());
      for (const f of fields) for (const w of f.widgets) {
        if (w.page !== p.idx) continue;
        const [x0, y0] = v.convertToViewportPoint(w.x, w.y + w.h), [x1, y1] = v.convertToViewportPoint(w.x + w.w, w.y);
        let n;
        if (f.type === 'text') { n = document.createElement(f.multi ? 'textarea' : 'input'); n.value = formVals[f.name] ?? ''; n.oninput = () => { formVals[f.name] = n.value; ov.querySelectorAll(`.fld[data-f="${CSS.escape(f.name)}"]`).forEach(o => o !== n && (o.value = n.value)); doc.changed(); }; }
        else if (f.type === 'check') { n = document.createElement('input'); n.type = 'checkbox'; n.checked = !!formVals[f.name]; n.onchange = () => { formVals[f.name] = n.checked; doc.changed(); }; }
        else if (f.type === 'radio') { n = document.createElement('input'); n.type = 'radio'; n.name = doc.id + '-' + f.name; n.checked = formVals[f.name] === w.opt; n.onchange = () => { formVals[f.name] = w.opt; doc.changed(); }; }
        else { n = document.createElement('select'); n.innerHTML = '<option value=""></option>' + f.options.map(o => `<option>${esc(o)}</option>`).join(''); n.value = formVals[f.name] || ''; n.onchange = () => { formVals[f.name] = n.value; doc.changed(); }; }
        n.className = 'fld'; n.dataset.f = f.name; n.title = f.name; n.setAttribute('aria-label', f.name);
        Object.assign(n.style, { left: Math.min(x0, x1) + 'px', top: Math.min(y0, y1) + 'px', width: Math.abs(x1 - x0) + 'px', height: Math.abs(y1 - y0) + 'px', fontSize: Math.max(9, Math.min(Math.abs(y1 - y0) * 0.65, 16 * s)) + 'px' });
        ov.appendChild(n);
      }
    }

    /* ---------- page geometry ---------- */
    const pp = {}; // cache of pdf.js page proxies
    async function proxy(p) { if (p.src < 0) return null; const k = p.src + ':' + p.idx; return pp[k] || (pp[k] = await sources[p.src].pdf.getPage(p.idx + 1)); }
    async function vp(p, scale) {
      const pr = await proxy(p);
      if (!pr) return new pdfjsLib.PageViewport({ viewBox: [0, 0, ...(p.size || A4)], scale, rotation: p.rot % 360, offsetX: 0, offsetY: 0 });
      return pr.getViewport({ scale, rotation: (pr.rotate + p.rot) % 360 });
    }
    async function scaleFor(p) {
      if (zoom !== 'fit') return +zoom;
      const v = await vp(p, 1); return Math.max(0.3, Math.min(3, (view.clientWidth - 48) / v.width));
    }

    /* ---------- layout & rendering ---------- */
    let io, gen = 0;
    async function layout(keepScroll) {
      const g = ++gen; const st = view.scrollTop / (view.scrollHeight || 1);
      io && io.disconnect();
      io = new IntersectionObserver(ents => ents.forEach(en => { if (en.isIntersecting) renderPage(+en.target.dataset.i); }), { root: view, rootMargin: '600px 0px' });
      view.innerHTML = ''; thumbs.innerHTML = '';
      for (let i = 0; i < pages.length; i++) {
        if (g !== gen) return;
        const p = pages[i], s = await scaleFor(p), v = await vp(p, s);
        const d = document.createElement('div'); d.className = 'p-page'; d.dataset.i = i;
        d.style.width = v.width + 'px'; d.style.height = v.height + 'px';
        d.innerHTML = `<div class="ov"><svg></svg></div>`;
        view.appendChild(d); io.observe(d);
        const t = document.createElement('div'); t.className = 'p-thumb' + (i === cur ? ' on' : ''); t.dataset.i = i;
        t.innerHTML = `<canvas></canvas><div class="n">${i + 1}</div><div class="acts"><button data-pa="up" title="Move up" aria-label="Move page up">${icon('up')}</button><button data-pa="down" title="Move down" aria-label="Move page down">${icon('down')}</button><button data-pa="rot" title="Rotate" aria-label="Rotate page">${icon('rotate')}</button><button data-pa="del" title="Delete page" aria-label="Delete page">${icon('trash')}</button></div>`;
        t.querySelectorAll('svg').forEach(s => { s.setAttribute('width', 15); s.setAttribute('height', 15); s.style.cssText = 'fill:none;stroke:currentColor;stroke-width:2'; });
        thumbs.appendChild(t); renderThumb(i, t.querySelector('canvas'));
        drawAnns(i);
      }
      if (keepScroll) view.scrollTop = st * view.scrollHeight;
      $('.pinfo').textContent = `${pages.length} page${pages.length === 1 ? '' : 's'}`;
    }
    async function renderPage(i) {
      const d = view.querySelector(`.p-page[data-i="${i}"]`); if (!d || d.dataset.done === String(gen)) return; d.dataset.done = gen;
      const p = pages[i], s = await scaleFor(p), v = await vp(p, s), pr = await proxy(p);
      if (!pr) return;
      const dpr = Math.min(2, devicePixelRatio || 1);
      const c = document.createElement('canvas'); c.className = 'r'; c.width = Math.floor(v.width * dpr); c.height = Math.floor(v.height * dpr);
      await pr.render({ canvasContext: c.getContext('2d'), viewport: v, transform: dpr !== 1 ? [dpr, 0, 0, dpr, 0, 0] : null, annotationMode: fields.length && p.src === 0 ? pdfjsLib.AnnotationMode.ENABLE_FORMS : pdfjsLib.AnnotationMode.ENABLE }).promise.catch(() => {});
      d.querySelector('canvas.r')?.remove(); d.prepend(c);
      const tl = document.createElement('div'); tl.className = 'tl'; tl.style.setProperty('--scale-factor', s);
      d.querySelector('.tl')?.remove(); c.after(tl);
      try { await pdfjsLib.renderTextLayer({ textContentSource: pr.streamTextContent(), container: tl, viewport: v, textDivs: [] }).promise; } catch (e) {}
      d.dataset.tlDone = d.dataset.done;
      if (findQ) markHits(tl);
    }
    async function renderThumb(i, c) {
      const p = pages[i], v = await vp(p, 0.2), pr = await proxy(p);
      c.width = v.width; c.height = v.height; c.style.width = Math.min(120, v.width) + 'px';
      if (pr) await pr.render({ canvasContext: c.getContext('2d'), viewport: v }).promise.catch(() => {});
      else { const x = c.getContext('2d'); x.fillStyle = '#fff'; x.fillRect(0, 0, c.width, c.height); }
    }

    /* ---------- annotations ---------- */
    const pageEl = i => view.querySelector(`.p-page[data-i="${i}"]`);
    async function drawAnns(i) {
      const d = pageEl(i); if (!d) return;
      const p = pages[i], s = await scaleFor(p), v = await vp(p, s);
      const ov = d.querySelector('.ov'), svg = ov.querySelector('svg');
      ov.querySelectorAll('.an').forEach(n => n.remove()); svg.innerHTML = '';
      p.ann.forEach((a, k) => {
        if (a.t === 'ink') {
          const pts = a.pts.map(([x, y]) => v.convertToViewportPoint(x, y));
          const path = document.createElementNS('http://www.w3.org/2000/svg', 'polyline');
          path.setAttribute('points', pts.map(q => q.join(',')).join(' ')); path.setAttribute('fill', 'none'); path.setAttribute('stroke', a.color); path.setAttribute('stroke-width', a.w * s); path.setAttribute('stroke-linecap', 'round'); path.setAttribute('stroke-linejoin', 'round');
          path.classList.add('an'); path.style.pointerEvents = 'stroke'; path.style.cursor = 'move'; path.dataset.k = k; if (selAnn && selAnn.i === i && selAnn.k === k) path.style.filter = 'drop-shadow(0 0 2px #e4002b)';
          svg.appendChild(path); return;
        }
        const n = document.createElement('div'); n.className = 'an'; n.dataset.k = k; n.dataset.i = i;
        if (selAnn && selAnn.i === i && selAnn.k === k) n.classList.add('sel');
        if (a.t === 'text') {
          const [x, y] = v.convertToViewportPoint(a.x, a.y);
          n.classList.add('an-text'); n.textContent = a.text; Object.assign(n.style, { left: x + 'px', top: y + 'px', fontSize: a.size * s + 'px', color: a.color, fontFamily: FONTS[a.font || 'Helvetica'][1] });
        } else {
          const [x0, y0] = v.convertToViewportPoint(a.x0, a.y0), [x1, y1] = v.convertToViewportPoint(a.x1, a.y1);
          Object.assign(n.style, { left: Math.min(x0, x1) + 'px', top: Math.min(y0, y1) + 'px', width: Math.abs(x1 - x0) + 'px', height: Math.abs(y1 - y0) + 'px' });
          if (a.t === 'img') { n.classList.add('an-img'); n.innerHTML = `<img alt="" src="${a.src}">`; }
          else { n.classList.add('an-rect'); if (a.kind === 'hl') { n.style.background = a.color; n.style.opacity = .4; n.style.mixBlendMode = 'multiply'; } else if (a.kind === 'white' || a.kind === 'wipe') { n.style.background = '#fff'; n.style.boxShadow = '0 0 0 1px rgba(0,0,0,.06)'; } else if (a.kind === 'redact') { n.style.background = '#000'; } else n.style.border = `${Math.max(1, a.w * s)}px solid ${a.color}`; }
          n.insertAdjacentHTML('beforeend', '<span class="h"></span>');
        }
        ov.appendChild(n);
      });
      await drawFields(i, d, v, s);
    }
    const snap = () => { hist.push(JSON.stringify(pages)); if (hist.length > 80) hist.shift(); redo.length = 0; };
    function changed(i) { doc.changed(); if (i !== undefined) drawAnns(i); }
    function select(i, k) {
      const prev = selAnn; selAnn = k === null || k === undefined ? null : { i, k };
      if (prev && prev.i !== i) drawAnns(prev.i); if (i !== undefined && i !== null) drawAnns(i);
      const a = selAnn && pages[i].ann[k];
      if (a && a.t === 'text') { $('[data-k=size]').value = a.size; $('[data-k=font]').value = a.font || 'Helvetica'; }
      if (a && a.color) { $('[data-k=color]').value = a.color.length === 7 ? a.color : '#1a1a1a'; $('[data-k=color]').previousElementSibling.style.background = a.color; }
    }

    /* pointer handling on the overlay */
    let drag = null;
    const local = (e, d) => { const r = d.getBoundingClientRect(); return [e.clientX - r.left, e.clientY - r.top]; };
    view.addEventListener('pointerdown', async e => {
      const d = e.target.closest('.p-page'); if (!d) return;
      const i = +d.dataset.i; setCur(i);
      const p = pages[i], s = await scaleFor(p), v = await vp(p, s);
      const [x, y] = local(e, d);
      const color = $('[data-k=color]').value, w = +$('[data-k=width]').value;
      if (pendingImg) {
        e.preventDefault(); snap();
        const ww = pendingImg.w * s, hh = pendingImg.h * s;
        const [ax, ay] = v.convertToPdfPoint(x - ww / 2, y - hh / 2), [bx, by] = v.convertToPdfPoint(x + ww / 2, y + hh / 2);
        p.ann.push({ t: 'img', x0: ax, y0: ay, x1: bx, y1: by, src: pendingImg.src }); pendingImg = null; setTool('select');
        select(i, p.ann.length - 1); changed(i); return;
      }
      const annEl = e.target.closest('.an');
      if (tool === 'select') {
        if (!annEl) { if (selAnn) select(null); return; }
        if (annEl.isContentEditable) return;
        e.preventDefault();
        const k = +annEl.dataset.k; select(i, k); snap();
        const a = p.ann[k], start = JSON.parse(JSON.stringify(a));
        drag = { mode: e.target.classList.contains('h') ? 'resize' : 'move', i, k, a, start, x, y, v, d, moved: false };
        return;
      }
      if (tool === 'text') {
        if (e.target.closest('.an-text')) return;
        e.preventDefault(); snap();
        const [px, py] = v.convertToPdfPoint(x, y - (+$('[data-k=size]').value) * s * 0.6);
        p.ann.push({ t: 'text', x: px, y: py, size: +$('[data-k=size]').value || 14, color, font: $('[data-k=font]').value, text: '' });
        const k = p.ann.length - 1; select(i, k); await drawAnns(i); editText(i, k); return;
      }
      if (tool === 'edit') return;
      e.preventDefault(); snap(); d.setPointerCapture?.(e.pointerId);
      if (tool === 'pen') { const a = { t: 'ink', pts: [v.convertToPdfPoint(x, y)], color, w }; p.ann.push(a); drag = { mode: 'ink', i, a, v, d }; }
      else { const [px, py] = v.convertToPdfPoint(x, y); const a = { t: 'rect', kind: tool, x0: px, y0: py, x1: px, y1: py, color: tool === 'hl' ? '#ffd400' : color, w }; if (tool === 'hl' && color !== '#1a1a1a') a.color = color; p.ann.push(a); drag = { mode: 'rect', i, a, v, d }; }
    });
    view.addEventListener('pointermove', e => {
      if (!drag) return; const [x, y] = local(e, drag.d), v = drag.v;
      if (drag.mode === 'ink') { drag.a.pts.push(v.convertToPdfPoint(x, y)); drawAnns(drag.i); }
      else if (drag.mode === 'rect') { const [px, py] = v.convertToPdfPoint(x, y); drag.a.x1 = px; drag.a.y1 = py; drawAnns(drag.i); }
      else if (drag.mode === 'move' || drag.mode === 'resize') {
        const [ox, oy] = v.convertToPdfPoint(drag.x, drag.y), [nx, ny] = v.convertToPdfPoint(x, y); const dx = nx - ox, dy = ny - oy; const a = drag.a, s0 = drag.start; drag.moved = true;
        if (drag.mode === 'move') {
          if (a.t === 'text') { a.x = s0.x + dx; a.y = s0.y + dy; }
          else if (a.t === 'ink') a.pts = s0.pts.map(([px, py]) => [px + dx, py + dy]);
          else { a.x0 = s0.x0 + dx; a.y0 = s0.y0 + dy; a.x1 = s0.x1 + dx; a.y1 = s0.y1 + dy; }
        } else if (a.t === 'img') {
          // keep aspect ratio for pictures: scale the far corner
          const [sx0, sy0] = v.convertToViewportPoint(s0.x0, s0.y0), [sx1, sy1] = v.convertToViewportPoint(s0.x1, s0.y1);
          const w0 = Math.abs(sx1 - sx0), h0 = Math.abs(sy1 - sy0), left = Math.min(sx0, sx1), top = Math.min(sy0, sy1);
          const f = Math.max(0.05, (x - left) / w0); const [ax, ay] = v.convertToPdfPoint(left, top), [bx, by] = v.convertToPdfPoint(left + w0 * f, top + h0 * f);
          Object.assign(a, { x0: ax, y0: ay, x1: bx, y1: by });
        } else if (a.t === 'rect') {
          const [sx0, sy0] = v.convertToViewportPoint(s0.x0, s0.y0), [sx1, sy1] = v.convertToViewportPoint(s0.x1, s0.y1);
          const [ax, ay] = v.convertToPdfPoint(Math.min(sx0, sx1), Math.min(sy0, sy1)), [bx, by] = v.convertToPdfPoint(Math.max(x, Math.min(sx0, sx1) + 4), Math.max(y, Math.min(sy0, sy1) + 4));
          Object.assign(a, { x0: ax, y0: ay, x1: bx, y1: by });
        }
        drawAnns(drag.i);
      }
    });
    const endDrag = () => {
      if (!drag) return; const g = drag; drag = null;
      if (g.mode === 'rect' && Math.abs(g.a.x1 - g.a.x0) < 2 && Math.abs(g.a.y1 - g.a.y0) < 2) { pages[g.i].ann.pop(); hist.pop(); drawAnns(g.i); return; }
      if ((g.mode === 'move' || g.mode === 'resize') && !g.moved) { hist.pop(); return; }
      changed(g.i);
    };
    view.addEventListener('pointerup', endDrag); view.addEventListener('pointercancel', endDrag);
    view.addEventListener('click', async e => {
      if (tool !== 'edit') return;
      const sp = e.target.closest('.tl span'); const d = e.target.closest('.p-page'); if (!sp || !d || !sp.textContent.trim()) return;
      const i = +d.dataset.i, p = pages[i], s = await scaleFor(p), v = await vp(p, s);
      const pr = d.getBoundingClientRect(), r = sp.getBoundingClientRect();
      const x = r.left - pr.left, y = r.top - pr.top, w = r.width, h = r.height;
      snap();
      const [ax, ay] = v.convertToPdfPoint(x - 1, y - 1), [bx, by] = v.convertToPdfPoint(x + w + 2, y + h + 1);
      p.ann.push({ t: 'rect', kind: 'wipe', x0: ax, y0: ay, x1: bx, y1: by, color: '#ffffff', w: 0 });
      const ff = getComputedStyle(sp).fontFamily; const font = /mono|courier/i.test(ff) ? 'Courier' : /serif/i.test(ff) && !/sans/i.test(ff) ? 'Times' : 'Helvetica';
      const size = Math.max(4, Math.round(h / s * 0.92 * 2) / 2);
      const [tx, ty] = v.convertToPdfPoint(x, y);
      p.ann.push({ t: 'text', x: tx, y: ty, size, color: '#000000', font, text: sp.textContent });
      const k = p.ann.length - 1; select(i, k); await drawAnns(i); editText(i, k);
      $('.hint').textContent = 'Type the new text, then click away. When you save, the old text on this page is removed for good.';
    });
    view.addEventListener('dblclick', e => { const n = e.target.closest('.an-text'); if (n) editText(+n.dataset.i, +n.dataset.k); });

    function editText(i, k) {
      const n = pageEl(i)?.querySelector(`.an-text[data-k="${k}"]`); if (!n) return;
      n.contentEditable = 'true'; n.focus();
      const r = document.createRange(); r.selectNodeContents(n); r.collapse(false); getSelection().removeAllRanges(); getSelection().addRange(r);
      const before = pages[i].ann[k].text;
      n.onkeydown = ev => { if (ev.key === 'Escape') n.blur(); ev.stopPropagation(); };
      n.onblur = () => {
        n.contentEditable = 'false'; const a = pages[i].ann[k]; if (!a) return;
        a.text = n.innerText.replace(/\n$/, '');
        if (!a.text.trim()) { pages[i].ann.splice(k, 1); selAnn = null; }
        if (a.text !== before) changed(i); else drawAnns(i);
      };
    }

    /* ---------- tools & commands ---------- */
    function setTool(t) {
      tool = t; view.dataset.tool = t;
      el.querySelectorAll('.tools [data-cmd]').forEach(b => b.classList.toggle('on', b.dataset.cmd === 't-' + t));
      $('.hint').textContent = { edit: 'Click a line of text in the PDF to replace it. The old text is removed for good when you save.', redact: 'Drag over anything you want gone. When you save, it is removed from the file for good, not just covered.', select: 'Select and copy PDF text, or drag your own marks to move them. Double-click your text to edit it.', text: 'Click where the text should go, then type.', pen: 'Draw freehand on the page.', hl: 'Drag over text to highlight it.', box: 'Drag to draw a rectangle.', white: 'Drag to cover content with white. This hides it visually; the text underneath is still in the file.' }[t] || '';
    }
    setTool('select');
    function setCur(i) { cur = i; thumbs.querySelectorAll('.p-thumb').forEach(t => t.classList.toggle('on', +t.dataset.i === i)); }
    function deleteSel() { if (!selAnn) return; snap(); const { i, k } = selAnn; pages[i].ann.splice(k, 1); selAnn = null; changed(i); }

    async function cmd(c) {
      if (c.startsWith('t-')) { pendingImg = null; return setTool(c.slice(2)); }
      switch (c) {
        case 'undo': if (hist.length) { redo.push(JSON.stringify(pages)); pages = JSON.parse(hist.pop()); selAnn = null; doc.changed(); layout(true); } break;
        case 'redo': if (redo.length) { hist.push(JSON.stringify(pages)); pages = JSON.parse(redo.pop()); selAnn = null; doc.changed(); layout(true); } break;
        case 'delAnn': deleteSel(); break;
        case 'image': $('[data-k=imgfile]').click(); break;
        case 'sign': signDialog(); break;
        case 'addpdf': $('[data-k=pdffile]').click(); break;
        case 'blank': { snap(); pages.splice(cur + 1, 0, { src: -1, idx: 0, rot: 0, ann: [], size: A4 }); doc.changed(); await layout(true); setCur(cur + 1); scrollToPage(cur); break; }
        case 'zoomin': case 'zoomout': { const z = zoom === 'fit' ? await scaleFor(pages[cur]) : +zoom; zoom = String(Math.max(0.25, Math.min(4, Math.round((z + (c === 'zoomin' ? .25 : -.25)) * 4) / 4))); syncZoom(); layout(true); break; }
        case 'find': { const f = $('.findbar'); f.classList.toggle('on'); if (f.classList.contains('on')) $('[data-k=q]').focus(); else { findQ = ''; view.querySelectorAll('.tl .hit').forEach(s => s.classList.remove('hit')); } break; }
        case 'findNext': findNext(); break;
        case 'read': readAloud(); break;
        case 'save': save(); break;
      }
    }
    function syncZoom() { const s = $('[data-k=zoom]'); if (![...s.options].some(o => o.value === zoom)) s.add(new Option(Math.round(zoom * 100) + '%', zoom)); s.value = zoom; }
    const scrollToPage = i => pageEl(i)?.scrollIntoView({ block: 'start' });
    el.querySelector('.ribbon').addEventListener('mousedown', e => { if (e.target.closest('.tb') && !e.target.closest('label')) e.preventDefault(); });
    el.addEventListener('click', e => { const b = e.target.closest('[data-cmd]'); if (b) cmd(b.dataset.cmd); });
    el.addEventListener('change', async e => {
      const k = e.target.dataset.k, val = e.target.value; const a = selAnn && pages[selAnn.i].ann[selAnn.k];
      if (k === 'zoom') { zoom = val; layout(true); }
      else if (k === 'color') { e.target.previousElementSibling.style.background = val; if (a && a.color) { snap(); a.color = val; changed(selAnn.i); } }
      else if (k === 'size' && a && a.t === 'text') { snap(); a.size = Math.max(4, Math.min(144, +val || 14)); changed(selAnn.i); }
      else if (k === 'font' && a && a.t === 'text') { snap(); a.font = val; changed(selAnn.i); }
      else if (k === 'width' && a && (a.t === 'ink' || a.kind === 'box')) { snap(); a.w = +val; changed(selAnn.i); }
      else if (k === 'imgfile') {
        const f = e.target.files[0]; e.target.value = ''; if (!f) return;
        const src = await toPng(URL.createObjectURL(f)); const im = await loadImg(src);
        const w = Math.min(220, im.naturalWidth), h = w * im.naturalHeight / im.naturalWidth;
        pendingImg = { src, w, h }; setTool('place'); $('.hint').textContent = 'Click on a page to place the picture.';
      } else if (k === 'pdffile') {
        const f = e.target.files[0]; e.target.value = ''; if (!f) return;
        try { snap(); const { pdf, i } = await addSource(new Uint8Array(await f.arrayBuffer())); for (let n = 0; n < pdf.numPages; n++) pages.push({ src: i, idx: n, rot: 0, ann: [] }); doc.changed(); await layout(true); toast(`Added ${pdf.numPages} pages from ${f.name}`); }
        catch (err) { toast('Could not add that PDF: ' + err.message, 5000); }
      }
    });
    const loadImg = src => new Promise((res, rej) => { const i = new Image(); i.onload = () => res(i); i.onerror = rej; i.src = src; });
    async function toPng(src) { const i = await loadImg(src); const c = document.createElement('canvas'); c.width = i.naturalWidth; c.height = i.naturalHeight; c.getContext('2d').drawImage(i, 0, 0); return c.toDataURL('image/png'); }

    thumbs.addEventListener('click', async e => {
      const t = e.target.closest('.p-thumb'); if (!t) return; const i = +t.dataset.i; const a = e.target.closest('[data-pa]')?.dataset.pa;
      if (!a) { setCur(i); return scrollToPage(i); }
      snap();
      if (a === 'up' && i > 0) { [pages[i - 1], pages[i]] = [pages[i], pages[i - 1]]; cur = i - 1; }
      else if (a === 'down' && i < pages.length - 1) { [pages[i + 1], pages[i]] = [pages[i], pages[i + 1]]; cur = i + 1; }
      else if (a === 'rot') pages[i].rot = (pages[i].rot + 90) % 360;
      else if (a === 'del') { if (pages.length === 1) { hist.pop(); return toast('A PDF needs at least one page'); } pages.splice(i, 1); cur = Math.min(cur, pages.length - 1); }
      else { hist.pop(); return; }
      selAnn = null; doc.changed(); await layout(true);
    });

    /* keyboard */
    el.addEventListener('keydown', e => {
      if (e.target.isContentEditable || e.target.tagName === 'INPUT' || e.target.tagName === 'SELECT') return;
      const mod = e.ctrlKey || e.metaKey, k = e.key.toLowerCase();
      if ((e.key === 'Delete' || e.key === 'Backspace') && selAnn) { e.preventDefault(); deleteSel(); }
      else if (mod && k === 'z') { e.preventDefault(); cmd(e.shiftKey ? 'redo' : 'undo'); }
      else if (mod && k === 'y') { e.preventDefault(); cmd('redo'); }
      else if (mod && k === 'f') { e.preventDefault(); if (!$('.findbar').classList.contains('on')) cmd('find'); else $('[data-k=q]').focus(); }
      else if (mod && k === 's') { e.preventDefault(); save(); }
      else if (e.key === 'Escape') { setTool('select'); pendingImg = null; select(null); }
    });
    el.tabIndex = -1;

    /* ---------- read aloud ---------- */
    async function pageSentences(i) {
      const d = pageEl(i); if (!d) return [];
      await renderPage(i);
      let tl = null;
      for (let k = 0; k < 60; k++) { tl = d.querySelector('.tl'); if (tl && (tl.childElementCount || d.dataset.tlDone === d.dataset.done)) break; await new Promise(r => setTimeout(r, 100)); }
      return tl ? Q.reader.sentencesIn(tl, { pieces: true }).map(x => Object.assign(x, { page: i, tl })) : [];
    }
    async function readAloud() {
      if (Q.reader.activeFor(doc)) { Q.reader.stop(); return; }
      let startPage = cur, node = null, off = 0;
      const sel = getSelection();
      if (sel.rangeCount && view.contains(sel.anchorNode)) { const pg = (sel.anchorNode.nodeType === 1 ? sel.anchorNode : sel.anchorNode.parentElement).closest('.p-page'); if (pg) { startPage = +pg.dataset.i; const r = sel.getRangeAt(0); node = r.startContainer; off = r.startOffset; } }
      const flat = []; let next = startPage, lastPage = startPage;
      const fill = async upto => { while (flat.length <= upto && next < pages.length) { const l = await pageSentences(next); next++; flat.push(...l); } };
      await fill(0);
      if (!flat.length) {
        toast(next >= pages.length ? 'There is no text to read in this PDF. Scanned pages are pictures of text, so they cannot be read aloud.' : 'No readable text found.', 5000); return;
      }
      const first = flat.filter(x => x.page === flat[0].page);
      const startIdx = node ? Q.reader.indexFrom(first, node, off) : 0;
      Q.reader.start({
        owner: doc, scroller: view, start: startIdx,
        label: () => `Page ${lastPage + 1} of ${pages.length}`,
        at: async i => {
          await fill(i + 1);
          let x = flat[i]; if (!x) return null;
          if (!x.tl.isConnected) { // page was re-drawn (zoom or edit): find the sentences again
            const fresh = await pageSentences(x.page);
            for (let k = 0; k < flat.length; k++) if (flat[k].page === x.page) { const f = fresh.shift(); if (f) flat[k] = f; }
            x = flat[i];
          }
          if (x.page !== lastPage) { lastPage = x.page; setCur(x.page); }
          return x;
        }
      });
    }

    /* ---------- find ---------- */
    let findQ = '', findHits = [], findI = -1;
    function markHits(tl) { const q = findQ.toLowerCase(); tl.querySelectorAll('span').forEach(s => s.classList.toggle('hit', !!q && s.textContent.toLowerCase().includes(q))); }
    async function findNext() {
      const q = $('[data-k=q]').value.trim(); if (!q) return;
      if (q !== findQ) {
        findQ = q; findHits = []; findI = -1;
        for (let i = 0; i < pages.length; i++) { const pr = await proxy(pages[i]); if (!pr) continue; const tc = await pr.getTextContent(); const txt = tc.items.map(it => it.str).join(' ').toLowerCase(); let n = 0, at = 0; while ((at = txt.indexOf(q.toLowerCase(), at)) >= 0) { n++; at += q.length; } if (n) findHits.push([i, n]); }
        view.querySelectorAll('.tl').forEach(markHits);
        const tot = findHits.reduce((a, b) => a + b[1], 0);
        $('.fcount').textContent = tot ? `${tot} match${tot === 1 ? '' : 'es'} on ${findHits.length} page${findHits.length === 1 ? '' : 's'}` : 'No matches';
      }
      if (!findHits.length) return;
      findI = (findI + 1) % findHits.length; const i = findHits[findI][0]; setCur(i); scrollToPage(i);
      setTimeout(() => pageEl(i)?.querySelector('.tl .hit')?.scrollIntoView({ block: 'center' }), 400);
    }
    $('[data-k=q]').addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); findNext(); } });

    /* ---------- signature ---------- */
    async function signDialog() {
      let ctx, drawing = false, any = false;
      const v = await dialog({
        title: 'Add signature', ok: 'Place on page',
        body: `<p>Sign with your mouse, finger or pen.</p><canvas class="sig-pad" width="900" height="300"></canvas><div class="row" style="margin-top:8px"><button type="button" class="btn" data-clear>Clear</button><select name="c"><option value="#1a1a1a">Black ink</option><option value="#1d3fa8">Blue ink</option></select></div>`,
        onOpen: form => {
          const c = form.querySelector('canvas'); ctx = c.getContext('2d'); ctx.lineCap = ctx.lineJoin = 'round'; ctx.lineWidth = 5;
          const pt = e => { const r = c.getBoundingClientRect(); return [(e.clientX - r.left) * c.width / r.width, (e.clientY - r.top) * c.height / r.height]; };
          c.onpointerdown = e => { drawing = true; any = true; c.setPointerCapture(e.pointerId); ctx.strokeStyle = form.querySelector('[name=c]').value; ctx.beginPath(); ctx.moveTo(...pt(e)); };
          c.onpointermove = e => { if (drawing) { ctx.lineTo(...pt(e)); ctx.stroke(); } };
          c.onpointerup = () => drawing = false;
          form.querySelector('[data-clear]').onclick = () => { ctx.clearRect(0, 0, c.width, c.height); any = false; };
        }
      });
      if (!v || !any) return;
      const c = ctx.canvas, d = ctx.getImageData(0, 0, c.width, c.height).data; let x0 = c.width, y0 = c.height, x1 = 0, y1 = 0;
      for (let y = 0; y < c.height; y++) for (let x = 0; x < c.width; x++) if (d[(y * c.width + x) * 4 + 3]) { if (x < x0) x0 = x; if (x > x1) x1 = x; if (y < y0) y0 = y; if (y > y1) y1 = y; }
      const t = document.createElement('canvas'); t.width = x1 - x0 + 12; t.height = y1 - y0 + 12; t.getContext('2d').drawImage(c, x0 - 6, y0 - 6, t.width, t.height, 0, 0, t.width, t.height);
      const w = 160, h = w * t.height / t.width;
      pendingImg = { src: t.toDataURL('image/png'), w, h }; setTool('place'); $('.hint').textContent = 'Click on a page to place your signature. You can then drag it and resize it from the corner.';
    }

    /* ---------- save with pdf-lib ---------- */
    async function save(quick) {
      const base = doc.name.replace(/\.[^.]+$/, '');
      const needsFlat = pages.filter(p => p.ann.some(a => a.kind === 'redact' || a.kind === 'wipe')).length;
      const v = quick ? { n: base } : await dialog({ title: 'Save PDF', ok: 'Save', body: `<label>File name</label><input type="text" name="n" value="${esc(base)}"><p>Your text, drawings, highlights, pictures, signatures, form answers and page changes are written into the PDF.</p>${fields.length ? '<label><input type="checkbox" name="flat"> Lock the form so answers can no longer be changed</label>' : ''}${needsFlat ? `<p>${needsFlat} page${needsFlat === 1 ? ' has' : 's have'} redactions or replaced text. ${needsFlat === 1 ? 'That page is' : 'Those pages are'} saved as a high-resolution image so the removed content is truly gone; text there can no longer be selected.</p>` : ''}` });
      if (!v) return; const name = (v.n || 'Document').trim();
      try {
        toast('Saving…', 6000);
        const { PDFDocument, StandardFonts, degrees, BlendMode, LineCapStyle } = PDFLib;
        const out = await PDFDocument.load(sources[0].bytes, { ignoreEncryption: true });
        if (fields.length) {
          try {
            const form = out.getForm();
            for (const f of fields) { const val = formVals[f.name]; try { const fl = form.getField(f.name);
              if (f.type === 'text') fl.setText(val || ''); else if (f.type === 'check') val ? fl.check() : fl.uncheck();
              else if (f.type === 'select' && val) fl.select(val); else if (f.type === 'radio' && val) fl.select(val); } catch (e) { console.warn('field', f.name, e); } }
            if (v.flat) form.flatten();
          } catch (e) { console.warn('form fill', e); }
        }
        const orig = out.getPages(); const loaded = { 0: out }; const fonts = {};
        const getFont = async f => fonts[f] || (fonts[f] = await out.embedFont(StandardFonts[FONTS[f || 'Helvetica'][0]]));
        const seq = [];
        for (const p of pages) {
          if (p.src < 0) { seq.push(null); continue; }
          if (p.src === 0) { seq.push(orig[p.idx]); continue; }
          const sd = loaded[p.src] || (loaded[p.src] = await PDFDocument.load(sources[p.src].bytes, { ignoreEncryption: true }));
          const [cp] = await out.copyPages(sd, [p.idx]); seq.push(cp);
        }
        for (let i = out.getPageCount() - 1; i >= 0; i--) out.removePage(i);
        for (let i = 0; i < pages.length; i++) {
          const p = pages[i]; let pg = seq[i];
          const flat = p.src >= 0 && p.ann.some(a => a.kind === 'redact' || a.kind === 'wipe');
          if (flat) {
            // re-draw the page as an image with the boxes burned in, so the content underneath is gone from the file
            const pr = await proxy(p); const vb = pr.view; const sc = 3; const rv = pr.getViewport({ scale: sc, rotation: 0 });
            const c = document.createElement('canvas'); c.width = Math.floor(rv.width); c.height = Math.floor(rv.height); const cx = c.getContext('2d');
            await pr.render({ canvasContext: cx, viewport: rv, annotationMode: pdfjsLib.AnnotationMode.DISABLE }).promise;
            p.ann.filter(a => a.kind === 'redact' || a.kind === 'wipe').forEach(a => { const [x0, y0] = rv.convertToViewportPoint(a.x0, a.y0), [x1, y1] = rv.convertToViewportPoint(a.x1, a.y1); cx.fillStyle = a.kind === 'redact' ? '#000' : '#fff'; cx.fillRect(Math.min(x0, x1), Math.min(y0, y1), Math.abs(x1 - x0), Math.abs(y1 - y0)); });
            const jpg = await out.embedJpg(await (await new Promise(r => c.toBlob(r, 'image/jpeg', 0.92))).arrayBuffer());
            const np = out.addPage([vb[2] - vb[0], vb[3] - vb[1]]); np.setMediaBox(vb[0], vb[1], vb[2] - vb[0], vb[3] - vb[1]);
            np.drawImage(jpg, { x: vb[0], y: vb[1], width: vb[2] - vb[0], height: vb[3] - vb[1] });
            np.setRotation(degrees(((pg ? pg.getRotation().angle : 0) || 0)));
            // keep the page's links and form fields working on the new page
            const annots = pg && pg.node.get(PDFLib.PDFName.of('Annots'));
            if (annots) { np.node.set(PDFLib.PDFName.of('Annots'), annots); const arr = out.context.lookup(annots); (arr?.asArray?.() || []).forEach(ref => { const an = out.context.lookup(ref); an?.set?.(PDFLib.PDFName.of('P'), np.ref); }); }
            pg = np;
          } else if (pg) out.addPage(pg); else pg = out.addPage(p.size || A4);
          const baseRot = pg.getRotation().angle || 0; const R = ((p.src < 0 ? 0 : baseRot) + p.rot) % 360;
          pg.setRotation(degrees(R));
          const v1 = await vp(p, 1);
          for (const a of p.ann) {
            if (a.t === 'rect' && (a.kind === 'redact' || a.kind === 'wipe')) continue;
            if (a.t === 'rect') {
              const x = Math.min(a.x0, a.x1), y = Math.min(a.y0, a.y1), w = Math.abs(a.x1 - a.x0), h = Math.abs(a.y1 - a.y0);
              if (a.kind === 'hl') pg.drawRectangle({ x, y, width: w, height: h, color: hexRgb(a.color), opacity: 0.4, blendMode: BlendMode.Multiply });
              else if (a.kind === 'white') pg.drawRectangle({ x, y, width: w, height: h, color: PDFLib.rgb(1, 1, 1) });
              else pg.drawRectangle({ x, y, width: w, height: h, borderColor: hexRgb(a.color), borderWidth: a.w || 2 });
            } else if (a.t === 'ink') {
              for (let k = 1; k < a.pts.length; k++) pg.drawLine({ start: { x: a.pts[k - 1][0], y: a.pts[k - 1][1] }, end: { x: a.pts[k][0], y: a.pts[k][1] }, thickness: a.w, color: hexRgb(a.color), lineCap: LineCapStyle.Round });
              if (a.pts.length === 1) pg.drawCircle({ x: a.pts[0][0], y: a.pts[0][1], size: a.w / 2, color: hexRgb(a.color) });
            } else if (a.t === 'text') {
              const font = await getFont(a.font); const [ax, ay] = v1.convertToViewportPoint(a.x, a.y);
              a.text.split('\n').forEach((line, li) => {
                const [bx, by] = v1.convertToPdfPoint(ax, ay + a.size * (0.8 + li * 1.15));
                const opt = { x: bx, y: by, size: a.size, font, color: hexRgb(a.color), rotate: degrees(R) };
                try { pg.drawText(line, opt); } catch (e) { pg.drawText(line.replace(/[^\x20-\x7e\xa0-\xff]/g, '?'), opt); }
              });
            } else if (a.t === 'img') {
              const img = await out.embedPng(dataUrlBytes(a.src));
              const [sx0, sy0] = v1.convertToViewportPoint(a.x0, a.y0), [sx1, sy1] = v1.convertToViewportPoint(a.x1, a.y1);
              const [bx, by] = v1.convertToPdfPoint(Math.min(sx0, sx1), Math.max(sy0, sy1));
              pg.drawImage(img, { x: bx, y: by, width: Math.abs(sx1 - sx0), height: Math.abs(sy1 - sy0), rotate: degrees(R) });
            }
          }
        }
        const bytes = await out.save();
        if (quick) return { name: name + '.pdf', data: bytes };
        if (await saveFile(name + '.pdf', bytes)) { doc.rename(name + '.pdf'); doc.saved(); }
      } catch (e) { if (quick) throw e; console.error(e); toast('Could not save this PDF: ' + e.message, 6000); }
    }

    let rz; const ro = new ResizeObserver(() => { if (zoom === 'fit' && el.classList.contains('on')) { clearTimeout(rz); rz = setTimeout(() => layout(true), 200); } }); ro.observe(view);
    init();
    return {
      exportMain: () => save(true),
      serialize: () => ({ sources: sources.map(s => s.bytes), pages: JSON.parse(JSON.stringify(pages)), formVals }),
      onShow: () => {},
      destroy: () => { if (Q.reader.activeFor(doc)) Q.reader.stop(); ro.disconnect(); io && io.disconnect(); sources.forEach(s => s.pdf.destroy()); }
    };
  }
  Q.editors.pdf = { create };
})();
