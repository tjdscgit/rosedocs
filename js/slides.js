/* ROSEdocs Slides: presentation editor, .pptx import (JSZip) and export (PptxGenJS) */
(() => {
  const { esc, icon, tb, toast, dialog, saveFile } = Q;
  const THEMES = {
    paper: { name: 'Paper', bg: '#ffffff', ink: '#1a1a1a', accent: '#e4002b', font: 'Calibri' },
    night: { name: 'Night', bg: '#15171d', ink: '#f2f2f2', accent: '#ffb000', font: 'Calibri' },
    field: { name: 'Field', bg: '#f3efe4', ink: '#22301f', accent: '#3f7d3a', font: 'Georgia' },
    ocean: { name: 'Ocean', bg: '#0f3b5f', ink: '#ffffff', accent: '#5ad1e6', font: 'Arial' },
    clay: { name: 'Clay', bg: '#fbe9df', ink: '#3b1d12', accent: '#c2410c', font: 'Trebuchet MS' }
  };
  const FONTS = ['Calibri', 'Arial', 'Georgia', 'Times New Roman', 'Trebuchet MS', 'Verdana', 'Garamond', 'Courier New', 'Inter', 'Archivo'];
  const SHAPES = { rect: 'Rectangle', roundRect: 'Rounded rectangle', ellipse: 'Oval', triangle: 'Triangle', rightArrow: 'Arrow', line: 'Line' };
  const uid = () => Math.random().toString(36).slice(2, 9);
  const PT = 96 / 72;

  function sanitize(html) {
    const d = new DOMParser().parseFromString('<div>' + (html || '') + '</div>', 'text/html');
    d.querySelectorAll('script,style,iframe,object,embed,link,meta,form,input,button,img').forEach(n => n.remove());
    d.querySelectorAll('*').forEach(el => [...el.attributes].forEach(a => { if (/^on/i.test(a.name) || (/^(href|src)$/i.test(a.name) && /^\s*javascript:/i.test(a.value))) el.removeAttribute(a.name); }));
    return d.body.firstChild.innerHTML;
  }

  /* ---------- default slide layouts ---------- */
  function layout(kind, th) {
    const T = (y, h, size, extra = {}) => ({ id: uid(), t: 'text', x: 60, y, w: 840, h, html: '', style: { size, color: th.ink, font: th.font, align: 'left', valign: 'top', ...extra } });
    if (kind === 'title') return [{ ...T(165, 120, 44, { bold: true, align: 'center', valign: 'bottom' }), ph: 'Click to add title', role: 'title' }, { ...T(300, 70, 24, { align: 'center', color: th.ink }), ph: 'Click to add subtitle' }];
    if (kind === 'content') return [{ ...T(30, 80, 36, { bold: true, valign: 'middle' }), ph: 'Click to add title', role: 'title' }, { ...T(125, 380, 22), ph: 'Click to add text', html: '<ul><li><br></li></ul>' }];
    if (kind === 'section') return [{ id: uid(), t: 'shape', kind: 'rect', x: 60, y: 250, w: 120, h: 8, fill: th.accent, line: null, html: '', style: {} }, { ...T(140, 100, 40, { bold: true, valign: 'bottom' }), ph: 'Section title', role: 'title' }, { ...T(275, 60, 22), ph: 'Click to add text' }];
    if (kind === 'two') return [{ ...T(30, 80, 36, { bold: true, valign: 'middle' }), ph: 'Click to add title', role: 'title' }, { ...T(125, 380, 20), x: 60, w: 405, ph: 'Left column', html: '<ul><li><br></li></ul>' }, { ...T(125, 380, 20), x: 495, w: 405, ph: 'Right column', html: '<ul><li><br></li></ul>' }];
    return [];
  }

  function create(doc, payload) {
    const el = doc.el;
    let deck = { w: 960, h: 540, theme: 'paper', slides: [] };
    let cur = 0, sel = null, editing = null, scale = 1;
    const hist = [], redo = [];
    el.innerHTML = `
      <div class="ribbon">
        <div class="grp">${tb('save', 'Save as…', 'save')}${tb('undo', 'Undo (Ctrl+Z)', 'undo')}${tb('redo', 'Redo (Ctrl+Y)', 'redo')}</div>
        <div class="grp"><div class="menu">${tb('newslide', 'New slide', '<span style="font-weight:600">＋ Slide</span>')}<div class="menu-pop"><button data-lay="title">Title slide</button><button data-lay="content">Title and content</button><button data-lay="two">Two columns</button><button data-lay="section">Section header</button><button data-lay="blank">Blank</button></div></div>${tb('dup', 'Duplicate slide', 'plus')}${tb('delslide', 'Delete slide', 'trash')}</div>
        <div class="grp">${tb('textbox', 'Text box', 'text')}${tb('image', 'Picture', 'image')}<select data-k="shape" title="Insert shape" aria-label="Insert shape"><option value="">Shape…</option>${Object.entries(SHAPES).map(([k, v]) => `<option value="${k}">${v}</option>`).join('')}</select>${tb('table', 'Table', 'table')}</div>
        <div class="grp"><select data-k="font" aria-label="Font" title="Font" style="width:120px">${FONTS.map(f => `<option>${f}</option>`).join('')}</select><select data-k="size" aria-label="Font size" title="Font size" style="width:60px">${[10, 12, 14, 16, 18, 20, 24, 28, 32, 36, 40, 44, 54, 60, 72, 96].map(s => `<option>${s}</option>`).join('')}</select>
          ${tb('bold', 'Bold', 'bold')}${tb('italic', 'Italic', 'italic')}${tb('underline', 'Underline', 'underline')}
          <label class="tb clr" title="Text colour">${icon('color')}<span class="bar" style="background:#e4002b"></span><input type="color" data-k="color" value="#e4002b" aria-label="Text colour"></label>
          ${tb('al-left', 'Align left', 'left')}${tb('al-center', 'Centre', 'center')}${tb('al-right', 'Align right', 'right')}${tb('insertUnorderedList', 'Bullets', 'ul')}</div>
        <div class="grp"><label class="tb clr" title="Shape fill">${icon('fill')}<span class="bar" style="background:#2b5fd9"></span><input type="color" data-k="fill" value="#2b5fd9" aria-label="Shape fill"></label><label class="tb clr" title="Outline">${icon('rect')}<span class="bar" style="background:#1a1a1a"></span><input type="color" data-k="line" value="#1a1a1a" aria-label="Outline colour"></label>${tb('nofill', 'No fill or outline', 'del')}${tb('front', 'Bring to front', 'up')}${tb('back', 'Send to back', 'down')}${tb('delitem', 'Delete selected (Delete)', 'trash')}</div>
        <div class="grp"><label class="tb clr" title="Slide background">${icon('image')}<span class="bar" style="background:#ffffff"></span><input type="color" data-k="bg" value="#ffffff" aria-label="Slide background"></label><select data-k="theme" aria-label="Theme" title="Theme">${Object.entries(THEMES).map(([k, t]) => `<option value="${k}">${t.name} theme</option>`).join('')}</select></div>
        <div class="grp"><button class="btn red" data-cmd="present" style="min-height:32px;padding:4px 14px">▶ Present</button></div>
      </div>
      <div class="sl-body"><div class="sl-thumbs"></div><div class="sl-main"><div class="sl-stagewrap"><div class="sl-stage"></div></div><textarea class="sl-notes" placeholder="Speaker notes" aria-label="Speaker notes"></textarea></div></div>
      <div class="status"><span class="sinfo"></span><span class="sp"></span><span class="hint">Double-click text to edit. Drag to move, drag the corner to resize.</span></div>
      <input type="file" hidden accept="image/*" data-k="imgfile">`;
    const $ = s => el.querySelector(s);
    const stage = $('.sl-stage'), wrapEl = $('.sl-stagewrap'), thumbs = $('.sl-thumbs');
    const th = () => THEMES[deck.theme] || THEMES.paper;
    const S = () => deck.slides[cur];
    const snap = () => { hist.push(JSON.stringify(deck)); if (hist.length > 50) hist.shift(); redo.length = 0; };
    const changed = () => { doc.changed(); };

    /* ---------- rendering ---------- */
    function itemHtml(it, edit) {
      const st = it.style || {};
      const box = `left:${it.x}px;top:${it.y}px;width:${it.w}px;height:${it.h}px;`;
      const txt = `font-family:'${st.font || th().font}',sans-serif;font-size:${(st.size || 18) * PT}px;color:${st.color || th().ink};text-align:${st.align || 'left'};${st.bold ? 'font-weight:700;' : ''}${st.italic ? 'font-style:italic;' : ''}justify-content:${{ top: 'flex-start', middle: 'center', bottom: 'flex-end' }[st.valign || 'top']};`;
      const inner = `<div class="sl-txt" ${edit ? 'contenteditable="true"' : ''} data-ph="${esc(it.ph || '')}" style="${txt}">${it.html || ''}</div>`;
      if (it.t === 'text') return `<div class="sl-it sl-text" data-id="${it.id}" style="${box}">${inner}</div>`;
      if (it.t === 'img') return `<div class="sl-it" data-id="${it.id}" style="${box}"><img alt="" src="${it.src}" style="width:100%;height:100%;object-fit:${it.fit || 'fill'};display:block"></div>`;
      if (it.t === 'table') return `<div class="sl-it sl-table" data-id="${it.id}" style="${box}font-size:${(st.size || 14) * PT}px;color:${st.color || th().ink};font-family:'${st.font || th().font}',sans-serif"><table>${it.rows.map((r, i) => `<tr>${r.map(c => `<${i ? 'td' : 'th'} contenteditable="${edit ? 'true' : 'false'}">${esc(c)}</${i ? 'td' : 'th'}>`).join('')}</tr>`).join('')}</table></div>`;
      // shapes drawn as SVG so arrows and triangles look right
      const W = it.w, H = it.h, sw = it.lineW || 2, f = it.fill || 'none', l = it.line || 'none';
      let g;
      if (it.kind === 'ellipse') g = `<ellipse cx="${W / 2}" cy="${H / 2}" rx="${Math.max(0, W / 2 - sw / 2)}" ry="${Math.max(0, H / 2 - sw / 2)}"/>`;
      else if (it.kind === 'roundRect') g = `<rect x="${sw / 2}" y="${sw / 2}" width="${Math.max(0, W - sw)}" height="${Math.max(0, H - sw)}" rx="${Math.min(W, H) * .18}"/>`;
      else if (it.kind === 'triangle') g = `<polygon points="${W / 2},${sw} ${W - sw},${H - sw} ${sw},${H - sw}"/>`;
      else if (it.kind === 'rightArrow') g = `<polygon points="0,${H * .3} ${W * .62},${H * .3} ${W * .62},0 ${W},${H / 2} ${W * .62},${H} ${W * .62},${H * .7} 0,${H * .7}"/>`;
      else if (it.kind === 'line') g = `<line x1="0" y1="${H / 2}" x2="${W}" y2="${H / 2}" stroke="${it.line || th().ink}"/>`;
      else g = `<rect x="${sw / 2}" y="${sw / 2}" width="${Math.max(0, W - sw)}" height="${Math.max(0, H - sw)}"/>`;
      return `<div class="sl-it sl-shape" data-id="${it.id}" style="${box}"><svg width="${W}" height="${H}" viewBox="0 0 ${W} ${H}" fill="${f}" stroke="${l}" stroke-width="${it.line || it.kind === 'line' ? sw : 0}">${g}</svg>${it.html ? inner : ''}</div>`;
    }
    const slideHtml = (s, edit) => `<div class="sl-slide" style="width:${deck.w}px;height:${deck.h}px;${s.bgImg ? `background:url('${s.bgImg}') center/cover;` : `background:${s.bg || th().bg};`}">${s.items.map(it => itemHtml(it, edit && editing === it.id)).join('')}</div>`;
    function fit() {
      const W = wrapEl.clientWidth - 40, H = wrapEl.clientHeight - 30;
      scale = Math.max(0.2, Math.min(W / deck.w, H / deck.h));
      stage.style.width = deck.w * scale + 'px'; stage.style.height = deck.h * scale + 'px';
      const sl = stage.firstElementChild; if (sl) sl.style.transform = `scale(${scale})`;
    }
    function render() {
      if (!S()) return;
      stage.innerHTML = slideHtml(S(), true);
      stage.firstElementChild.style.transformOrigin = '0 0';
      fit();
      if (sel) { const n = stage.querySelector(`[data-id="${sel}"]`); if (n) { n.classList.add('sel'); n.insertAdjacentHTML('beforeend', '<span class="h h-se"></span><span class="h h-e"></span><span class="h h-s"></span>'); } else sel = null; }
      if (editing) { const t = stage.querySelector(`[data-id="${editing}"] .sl-txt, [data-id="${editing}"] td, [data-id="${editing}"] th`); t && t.focus(); }
      $('.sl-notes').value = S().notes || '';
      $('[data-k=bg]').value = (S().bg || th().bg).slice(0, 7); $('[data-k=bg]').previousElementSibling.style.background = S().bg || th().bg;
      $('[data-k=theme]').value = deck.theme;
      syncRibbon(); $('.sinfo').textContent = `Slide ${cur + 1} of ${deck.slides.length}`;
    }
    function renderThumbs() {
      const tw = 150, s = tw / deck.w;
      thumbs.innerHTML = deck.slides.map((sl, i) => `<div class="sl-th ${i === cur ? 'on' : ''}" data-i="${i}" draggable="true"><span class="n">${i + 1}</span><div class="sl-thbox" style="width:${tw}px;height:${deck.h * s}px"><div style="transform:scale(${s});transform-origin:0 0">${slideHtml(sl, false)}</div></div></div>`).join('');
    }
    const full = () => { render(); renderThumbs(); };
    const item = id => S().items.find(x => x.id === id);
    function syncRibbon() {
      const it = sel && item(sel); const st = it?.style || {};
      if (st.font) $('[data-k=font]').value = st.font; if (st.size) { const z = $('[data-k=size]'); if (![...z.options].some(o => +o.value === st.size)) z.add(new Option(st.size)); z.value = String(st.size); }
      ['left', 'center', 'right'].forEach(a => el.querySelector(`[data-cmd="al-${a}"]`).classList.toggle('on', st.align === a));
    }

    /* ---------- editing interactions ---------- */
    let drag = null;
    stage.addEventListener('mousedown', e => {
      const n = e.target.closest('.sl-it');
      if (editing && n && n.dataset.id === editing && !e.target.classList.contains('h')) return; // typing inside the box
      if (editing) stopEdit();
      if (!n) { if (sel) { sel = null; render(); } return; }
      e.preventDefault();
      const it = item(n.dataset.id); if (sel !== it.id) { sel = it.id; render(); }
      const h = e.target.classList.contains('h') ? e.target.className.match(/h-(\w+)/)[1] : null;
      drag = { it, h, x0: e.clientX, y0: e.clientY, st: { x: it.x, y: it.y, w: it.w, h: it.h }, moved: false };
    });
    addEventListener('mousemove', e => {
      if (!drag || !el.classList.contains('on')) return;
      const dx = (e.clientX - drag.x0) / scale, dy = (e.clientY - drag.y0) / scale; const it = drag.it, s0 = drag.st;
      if (!drag.moved) { if (Math.abs(dx) + Math.abs(dy) < 2) return; snap(); drag.moved = true; }
      if (!drag.h) { it.x = Math.round(s0.x + dx); it.y = Math.round(s0.y + dy); }
      else {
        if (drag.h.includes('e')) it.w = Math.max(10, Math.round(s0.w + dx));
        if (drag.h.includes('s')) it.h = Math.max(it.kind === 'line' ? 4 : 10, Math.round(s0.h + dy));
        if (drag.h === 'se' && it.t === 'img' && !e.shiftKey) it.h = Math.round(it.w * s0.h / s0.w);
      }
      const n = stage.querySelector(`[data-id="${it.id}"]`);
      if (n && it.t !== 'shape') Object.assign(n.style, { left: it.x + 'px', top: it.y + 'px', width: it.w + 'px', height: it.h + 'px' }); else render();
    });
    addEventListener('mouseup', () => { if (drag?.moved) { changed(); renderThumbs(); render(); } drag = null; });
    stage.addEventListener('dblclick', e => { const n = e.target.closest('.sl-it'); if (!n) return; const it = item(n.dataset.id); if (it.t === 'img') return; if (it.t === 'shape' && !it.html) it.html = '<p><br></p>'; startEdit(it.id); });
    function startEdit(id) {
      snap(); editing = id; sel = id; render();
      const t = stage.querySelector(`[data-id="${id}"] .sl-txt, [data-id="${id}"] td`);
      if (t) { t.focus(); const r = document.createRange(); r.selectNodeContents(t); r.collapse(false); getSelection().removeAllRanges(); getSelection().addRange(r); }
    }
    function stopEdit() {
      const it = editing && item(editing); if (!it) { editing = null; return; }
      const n = stage.querySelector(`[data-id="${it.id}"]`);
      if (it.t === 'table') it.rows = [...n.querySelectorAll('tr')].map(tr => [...tr.children].map(c => c.innerText.trim()));
      else { const t = n.querySelector('.sl-txt'); if (t) { const h = sanitize(t.innerHTML); it.html = /^(<p><br><\/p>|<br>|)$/.test(h.trim()) ? '' : h; } }
      editing = null; changed(); full();
    }
    wrapEl.addEventListener('mousedown', e => { if (e.target.closest('.sl-stage')) return; if (editing) stopEdit(); if (sel) { sel = null; render(); } }, true);
    $('.sl-notes').addEventListener('input', e => { S().notes = e.target.value; changed(); });

    function execOnItem(fn) {
      const it = sel && item(sel); if (!it || it.t === 'img') return;
      if (!editing) { if (it.t === 'shape' && !it.html) return; startEdit(it.id); const t = stage.querySelector(`[data-id="${it.id}"] .sl-txt`); if (t) { const r = document.createRange(); r.selectNodeContents(t); getSelection().removeAllRanges(); getSelection().addRange(r); } fn(); stopEdit(); }
      else fn();
    }

    /* ---------- commands ---------- */
    const center = (w, h) => ({ x: Math.round((deck.w - w) / 2), y: Math.round((deck.h - h) / 2), w, h });
    async function cmd(c) {
      const it = sel && item(sel);
      switch (c) {
        case 'undo': if (editing) stopEdit(); if (hist.length) { redo.push(JSON.stringify(deck)); deck = JSON.parse(hist.pop()); cur = Math.min(cur, deck.slides.length - 1); sel = null; changed(); full(); } break;
        case 'redo': if (redo.length) { hist.push(JSON.stringify(deck)); deck = JSON.parse(redo.pop()); sel = null; changed(); full(); } break;
        case 'newslide': el.querySelector('.ribbon .menu').classList.toggle('open'); break;
        case 'dup': snap(); { const cp = JSON.parse(JSON.stringify(S())); cp.id = uid(); cp.items.forEach(x => x.id = uid()); deck.slides.splice(cur + 1, 0, cp); cur++; } changed(); full(); break;
        case 'delslide': if (deck.slides.length < 2) return toast('A presentation needs at least one slide'); snap(); deck.slides.splice(cur, 1); cur = Math.min(cur, deck.slides.length - 1); sel = null; changed(); full(); break;
        case 'textbox': snap(); { const n = { id: uid(), t: 'text', ...center(400, 60), html: '', ph: 'Type here', style: { size: 20, color: th().ink, font: th().font, align: 'left', valign: 'top' } }; S().items.push(n); changed(); full(); startEdit(n.id); } break;
        case 'image': $('[data-k=imgfile]').click(); break;
        case 'table': {
          const v = await dialog({ title: 'Insert table', body: '<div class="row"><div><label>Rows</label><input type="number" name="r" value="3" min="1" max="30"></div><div><label>Columns</label><input type="number" name="c" value="3" min="1" max="10"></div></div>' });
          if (!v) break; const r = Math.max(1, Math.min(30, +v.r || 3)), cc = Math.max(1, Math.min(10, +v.c || 3));
          snap(); const n = { id: uid(), t: 'table', ...center(Math.min(840, cc * 160), r * 40), rows: Array.from({ length: r }, (_, i) => Array.from({ length: cc }, (_, j) => i ? '' : 'Heading ' + (j + 1))), style: { size: 16, color: th().ink, font: th().font } };
          S().items.push(n); sel = n.id; changed(); full(); break;
        }
        case 'bold': case 'italic': case 'underline': case 'insertUnorderedList': execOnItem(() => document.execCommand(c)); break;
        case 'al-left': case 'al-center': case 'al-right': if (it) { snap(); it.style = { ...(it.style || {}), align: c.slice(3) }; changed(); full(); } break;
        case 'nofill': if (it && it.t === 'shape') { snap(); it.fill = null; it.line = null; changed(); full(); } break;
        case 'front': case 'back': if (it) { snap(); const a = S().items; a.splice(a.indexOf(it), 1); c === 'front' ? a.push(it) : a.unshift(it); changed(); full(); } break;
        case 'delitem': if (it) { snap(); S().items.splice(S().items.indexOf(it), 1); sel = null; editing = null; changed(); full(); } break;
        case 'present': present(); break;
        case 'save': saveAs(); break;
      }
    }
    el.querySelector('.ribbon').addEventListener('mousedown', e => { if (e.target.closest('.tb') && !e.target.closest('label')) e.preventDefault(); });
    el.addEventListener('click', e => {
      const lay = e.target.closest('[data-lay]');
      if (lay) { el.querySelector('.ribbon .menu').classList.remove('open'); if (editing) stopEdit(); snap(); deck.slides.splice(cur + 1, 0, { id: uid(), bg: null, items: layout(lay.dataset.lay, th()), notes: '' }); cur++; sel = null; changed(); full(); return; }
      const b = e.target.closest('[data-cmd]'); if (b) { if (editing && !['bold', 'italic', 'underline', 'insertUnorderedList', 'undo', 'redo'].includes(b.dataset.cmd)) stopEdit(); cmd(b.dataset.cmd); }
      if (!e.target.closest('.menu')) el.querySelector('.ribbon .menu').classList.remove('open');
    });
    el.querySelector('.ribbon').addEventListener('change', async e => {
      const k = e.target.dataset.k, v = e.target.value;
      if (editing && !['font', 'size', 'color'].includes(k)) stopEdit();
      const it = sel && item(sel);
      if (k === 'shape') { e.target.value = ''; if (!v) return; snap(); const n = { id: uid(), t: 'shape', kind: v, ...center(v === 'line' ? 300 : 220, v === 'line' ? 10 : 140), fill: v === 'line' ? null : th().accent, line: v === 'line' ? th().ink : null, lineW: v === 'line' ? 3 : 2, html: '', style: { size: 20, color: '#ffffff', font: th().font, align: 'center', valign: 'middle' } }; S().items.push(n); sel = n.id; changed(); full(); return; }
      if (k === 'font' || k === 'size') { if (it) { if (editing) { const val = k === 'size' ? null : v; if (k === 'font') document.execCommand('fontName', false, val); else { document.execCommand('fontSize', false, '7'); stage.querySelectorAll('font[size="7"]').forEach(f => { const sp = document.createElement('span'); sp.style.fontSize = v * PT + 'px'; sp.innerHTML = f.innerHTML; f.replaceWith(sp); }); } } else { snap(); it.style = { ...(it.style || {}), [k]: k === 'size' ? +v : v }; changed(); full(); } } return; }
      if (k === 'color') { e.target.previousElementSibling.style.background = v; if (!it) return; if (editing) document.execCommand('foreColor', false, v); else if (it.t === 'shape' && !it.html) { snap(); it.line = v; changed(); full(); } else { snap(); it.style = { ...(it.style || {}), color: v }; it.html = (it.html || '').replace(/color\s*:[^;"]+;?/gi, ''); changed(); full(); } return; }
      if (k === 'fill' || k === 'line') { e.target.previousElementSibling.style.background = v; if (it && it.t === 'shape') { snap(); it[k] = v; changed(); full(); } return; }
      if (k === 'bg') { snap(); S().bg = v; S().bgImg = null; changed(); full(); return; }
      if (k === 'theme') { snap(); const old = th(); deck.theme = v; const nw = th(); deck.slides.forEach(s => { if (!s.bg || s.bg === old.bg) s.bg = null; s.items.forEach(x => { if (x.style && (x.style.color === old.ink || !x.style.color)) x.style.color = nw.ink; if (x.style && x.style.font === old.font) x.style.font = nw.font; if (x.t === 'shape' && x.fill === old.accent) x.fill = nw.accent; }); }); changed(); full(); return; }
      if (k === 'imgfile') {
        const f = e.target.files[0]; e.target.value = ''; if (!f) return;
        const src = await new Promise(r => { const rd = new FileReader(); rd.onload = () => r(rd.result); rd.readAsDataURL(f); });
        const im = await new Promise(r => { const i = new Image(); i.onload = () => r(i); i.src = src; });
        const w = Math.min(500, im.naturalWidth), h = Math.round(w * im.naturalHeight / im.naturalWidth);
        snap(); const n = { id: uid(), t: 'img', ...center(w, Math.min(h, deck.h - 40)), src }; S().items.push(n); sel = n.id; changed(); full();
      }
    });
    el.querySelectorAll('.ribbon .clr').forEach(l => l.addEventListener('click', e => { if (e.target.tagName !== 'INPUT') { e.preventDefault(); const i = l.querySelector('input'); i.dispatchEvent(new Event('change', { bubbles: true })); } }));

    thumbs.addEventListener('click', e => { const t = e.target.closest('.sl-th'); if (!t) return; if (editing) stopEdit(); cur = +t.dataset.i; sel = null; full(); });
    let dragI = null;
    thumbs.addEventListener('dragstart', e => { const t = e.target.closest('.sl-th'); if (t) dragI = +t.dataset.i; });
    thumbs.addEventListener('dragover', e => { if (dragI !== null) e.preventDefault(); });
    thumbs.addEventListener('drop', e => { const t = e.target.closest('.sl-th'); if (dragI === null || !t) return; e.preventDefault(); e.stopPropagation(); const to = +t.dataset.i; if (to !== dragI) { snap(); const [s] = deck.slides.splice(dragI, 1); deck.slides.splice(to, 0, s); cur = to; changed(); full(); } dragI = null; });

    el.addEventListener('keydown', e => {
      const mod = e.ctrlKey || e.metaKey, k = e.key.toLowerCase();
      if (editing) { if (e.key === 'Escape') { e.preventDefault(); stopEdit(); } return; }
      if (e.target.tagName === 'TEXTAREA' || e.target.tagName === 'INPUT' || e.target.tagName === 'SELECT') return;
      const it = sel && item(sel);
      if ((e.key === 'Delete' || e.key === 'Backspace') && it) { e.preventDefault(); cmd('delitem'); }
      else if (mod && k === 'z') { e.preventDefault(); cmd(e.shiftKey ? 'redo' : 'undo'); }
      else if (mod && k === 'y') { e.preventDefault(); cmd('redo'); }
      else if (mod && k === 'd' && it) { e.preventDefault(); snap(); const cp = JSON.parse(JSON.stringify(it)); cp.id = uid(); cp.x += 20; cp.y += 20; S().items.push(cp); sel = cp.id; changed(); full(); }
      else if (mod && k === 's') { e.preventDefault(); saveAs(); }
      else if (e.key === 'F5') { e.preventDefault(); present(); }
      else if (it && /^Arrow/.test(e.key)) { e.preventDefault(); snap(); const d = e.shiftKey ? 10 : 1; if (e.key === 'ArrowLeft') it.x -= d; if (e.key === 'ArrowRight') it.x += d; if (e.key === 'ArrowUp') it.y -= d; if (e.key === 'ArrowDown') it.y += d; changed(); render(); }
      else if (!it && (e.key === 'PageDown' || e.key === 'ArrowDown') && cur < deck.slides.length - 1) { cur++; full(); }
      else if (!it && (e.key === 'PageUp' || e.key === 'ArrowUp') && cur > 0) { cur--; full(); }
      else if (it && e.key === 'Enter' && it.t !== 'img') { e.preventDefault(); startEdit(it.id); }
    });
    el.tabIndex = -1;
    const ro = new ResizeObserver(() => el.classList.contains('on') && fit()); ro.observe(wrapEl);

    /* ---------- slide show ---------- */
    function present(from = cur) {
      if (editing) stopEdit();
      const ov = document.createElement('div'); ov.className = 'sl-show'; document.body.appendChild(ov);
      let i = from;
      const show = () => { const s = Math.min(innerWidth / deck.w, innerHeight / deck.h); ov.innerHTML = `<div style="width:${deck.w * s}px;height:${deck.h * s}px;overflow:hidden"><div style="transform:scale(${s});transform-origin:0 0">${slideHtml(deck.slides[i], false)}</div></div><div class="sl-show-n">${i + 1} / ${deck.slides.length} · Esc to exit</div>`; };
      const close = () => { removeEventListener('keydown', key, true); removeEventListener('resize', show); ov.remove(); if (document.fullscreenElement) document.exitFullscreen().catch(() => {}); cur = i; full(); };
      const key = e => { e.stopPropagation(); if (['ArrowRight', 'ArrowDown', 'PageDown', ' ', 'Enter'].includes(e.key)) { e.preventDefault(); if (i < deck.slides.length - 1) { i++; show(); } else close(); } else if (['ArrowLeft', 'ArrowUp', 'PageUp', 'Backspace'].includes(e.key)) { e.preventDefault(); if (i > 0) { i--; show(); } } else if (e.key === 'Escape') close(); };
      ov.addEventListener('click', e => { if (e.clientX < innerWidth / 4) { if (i > 0) { i--; show(); } } else if (i < deck.slides.length - 1) { i++; show(); } else close(); });
      addEventListener('keydown', key, true); addEventListener('resize', show); show();
      ov.requestFullscreen?.().catch(() => {});
      document.addEventListener('fullscreenchange', function fc() { if (!document.fullscreenElement && ov.isConnected) { document.removeEventListener('fullscreenchange', fc); close(); } });
    }

    /* ---------- save ---------- */
    async function saveAs() {
      if (editing) stopEdit();
      const base = doc.name.replace(/\.[^.]+$/, '');
      const v = await dialog({ title: 'Save presentation', ok: 'Save', body: `<label>File name</label><input type="text" name="n" value="${esc(base)}"><label>Format</label><select name="f"><option value="pptx">PowerPoint (.pptx)</option><option value="pdf">PDF (.pdf), one page per slide</option></select>` });
      if (!v) return; const name = (v.n || 'Presentation').trim();
      try {
        toast('Saving…', 6000);
        const data = v.f === 'pptx' ? await toPptx(deck) : await toPdf();
        if (await saveFile(name + '.' + v.f, data)) { if (v.f === 'pptx') doc.rename(name + '.pptx'); doc.saved(); }
      } catch (e) { console.error(e); toast('Could not save: ' + e.message, 5000); }
    }
    async function toPdf() {
      const pdf = await PDFLib.PDFDocument.create(); const box = document.createElement('div'); box.style.cssText = 'position:absolute;left:0;top:0;z-index:-1'; document.body.appendChild(box);
      try {
        for (const s of deck.slides) {
          box.innerHTML = slideHtml(s, false); box.querySelectorAll('.sl-txt:empty').forEach(n => n.removeAttribute('data-ph'));
          const c = await html2canvas(box.firstElementChild, { scale: 2, backgroundColor: null, logging: false });
          const img = await pdf.embedPng(await (await new Promise(r => c.toBlob(r, 'image/png'))).arrayBuffer());
          const pg = pdf.addPage([deck.w * 0.75, deck.h * 0.75]); pg.drawImage(img, { x: 0, y: 0, width: deck.w * 0.75, height: deck.h * 0.75 });
        }
      } finally { box.remove(); }
      return pdf.save();
    }

    /* ---------- load ---------- */
    const blank = () => ({ id: uid(), bg: null, items: layout('title', th()), notes: '' });
    if (payload?.restore) deck = payload.restore.deck;
    else deck.slides = [blank()];
    if (payload?.file) {
      stage.innerHTML = '<p style="padding:40px;color:#888">Opening…</p>';
      if (payload.file.ext === 'ppt') { toast('Old .ppt files (PowerPoint 97-2003) cannot be opened yet. Save it as .pptx in PowerPoint first.', 7000); full(); }
      else fromPptx(payload.file.buf).then(d => { deck = d; cur = 0; full(); doc.saved(); }).catch(e => { console.error(e); toast('Could not read this presentation: ' + e.message, 6000); full(); });
    } else full();
    setTimeout(fit, 30);

    return {
      exportMain: async () => { if (editing) stopEdit(); return { name: doc.name.replace(/\.[^.]+$/, '') + '.pptx', data: await toPptx(deck) }; },
      serialize: () => { if (editing) { const it = item(editing); const t = stage.querySelector(`[data-id="${editing}"] .sl-txt`); if (it && t) it.html = sanitize(t.innerHTML); } return { deck: JSON.parse(JSON.stringify(deck)) }; },
      onShow: () => { fit(); },
      destroy: () => ro.disconnect()
    };
  }

  /* ---------- .pptx import ---------- */
  const EMU = 9525;
  async function fromPptx(buf) {
    const zip = await JSZip.loadAsync(buf);
    const read = async p => { const f = zip.file(p); return f ? new DOMParser().parseFromString(await f.async('string'), 'application/xml') : null; };
    const relsOf = async p => { const d = await read(p.replace(/([^/]+)$/, '_rels/$1.rels')); const m = {}; d && [...d.getElementsByTagName('Relationship')].forEach(r => m[r.getAttribute('Id')] = r.getAttribute('Target')); return m; };
    const resolve = (base, t) => { if (t.startsWith('/')) return t.slice(1); const parts = base.split('/').slice(0, -1); t.split('/').forEach(x => x === '..' ? parts.pop() : x !== '.' && parts.push(x)); return parts.join('/'); };
    const kids = (n, name) => n ? [...n.children].filter(c => c.localName === name) : [];
    const kid = (n, name) => kids(n, name)[0];
    const deep = (n, name) => n ? n.getElementsByTagNameNS('*', name)[0] : null;
    const pres = await read('ppt/presentation.xml'); const prels = await relsOf('ppt/presentation.xml');
    const sz = deep(pres, 'sldSz'); const W = +(sz?.getAttribute('cx') || 9144000) / EMU, H = +(sz?.getAttribute('cy') || 5143500) / EMU;
    const k = 960 / W; // normalise width to 960 px
    // theme colours
    const themeP = Object.values(await relsOf('ppt/presentation.xml')).find(t => /theme/.test(t));
    const theme = themeP ? await read(resolve('ppt/presentation.xml', themeP)) : null; const scheme = {};
    if (theme) { const cs = deep(theme, 'clrScheme'); cs && [...cs.children].forEach(c => { const v = deep(c, 'srgbClr')?.getAttribute('val') || deep(c, 'sysClr')?.getAttribute('lastClr'); if (v) scheme[c.localName] = '#' + v; }); }
    const mapScheme = { tx1: 'dk1', bg1: 'lt1', tx2: 'dk2', bg2: 'lt2' };
    const colorOf = n => { if (!n) return null; const s = kid(n, 'srgbClr'); if (s) return '#' + s.getAttribute('val'); const c = kid(n, 'schemeClr'); if (c) { const v = c.getAttribute('val'); return scheme[mapScheme[v] || v] || null; } const sy = kid(n, 'sysClr'); return sy ? '#' + (sy.getAttribute('lastClr') || '000000') : null; };
    const xfrmOf = sp => { const x = deep(kid(sp, 'spPr'), 'xfrm') || deep(kid(sp, 'grpSpPr'), 'xfrm') || kid(sp, 'xfrm'); if (!x) return null; const off = kid(x, 'off'), ext = kid(x, 'ext'); if (!off || !ext) return null; return { x: +off.getAttribute('x') / EMU, y: +off.getAttribute('y') / EMU, w: +ext.getAttribute('cx') / EMU, h: +ext.getAttribute('cy') / EMU }; };
    const phOf = sp => { const ph = deep(kid(sp, 'nvSpPr') || kid(sp, 'nvPicPr') || sp, 'ph'); return ph ? { type: ph.getAttribute('type') || 'body', idx: ph.getAttribute('idx') } : null; };
    async function placeholders(path) { const d = await read(path); const out = []; if (!d) return out; for (const sp of d.getElementsByTagNameNS('*', 'sp')) { const ph = phOf(sp), xf = xfrmOf(sp); if (ph && xf) out.push({ ...ph, xf, sp }); } return { doc: d, list: out }; }
    const bgOf = async (d, rels, base) => { const bg = deep(d, 'bg'); if (!bg) return null; const bp = kid(bg, 'bgPr'); if (bp) { const sf = kid(bp, 'solidFill'); if (sf) return { color: colorOf(sf) }; const bf = kid(bp, 'blipFill'); if (bf) { const id = deep(bf, 'blip')?.getAttribute('r:embed'); if (id && rels[id]) return { img: await media(resolve(base, rels[id])) }; } } const ref = kid(bg, 'bgRef'); if (ref) return { color: colorOf(ref) }; return null; };
    const media = async p => { const f = zip.file(p); if (!f) return null; const ext = p.split('.').pop().toLowerCase(); const mime = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', svg: 'image/svg+xml', webp: 'image/webp', bmp: 'image/bmp' }[ext]; if (!mime) return null; return `data:${mime};base64,` + await f.async('base64'); };
    const sldIds = [...(deep(pres, 'sldIdLst')?.children || [])];
    const slides = [];
    for (const s of sldIds) {
      const rid = s.getAttribute('r:id') || s.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
      const sp = resolve('ppt/presentation.xml', prels[rid]); const d = await read(sp); if (!d) continue;
      const rels = await relsOf(sp);
      const layP = Object.values(rels).find(t => /slideLayout/.test(t)); const lp = layP ? resolve(sp, layP) : null;
      const lay = lp ? await placeholders(lp) : { list: [] };
      const mrels = lp ? await relsOf(lp) : {}; const mpP = Object.values(mrels).find(t => /slideMaster/.test(t)); const mp = mpP ? resolve(lp, mpP) : null;
      const mas = mp ? await placeholders(mp) : { list: [] };
      const findPh = ph => { const m = l => l.list?.find(x => (ph.idx && x.idx === ph.idx) || (!ph.idx && x.type === ph.type)) || l.list?.find(x => x.type === ph.type || (['body', 'obj'].includes(ph.type) && ['body', 'obj'].includes(x.type))); return m(lay) || m(mas); };
      const bg = (await bgOf(d, rels, sp)) || (lay.doc && await bgOf(lay.doc, await relsOf(lp), lp)) || (mas.doc && await bgOf(mas.doc, await relsOf(mp), mp));
      const items = [];
      const walk = async (tree, tf) => {
        for (const n of tree.children) {
          const ln = n.localName;
          if (ln === 'grpSp') {
            const x = deep(kid(n, 'grpSpPr'), 'xfrm'); let t2 = tf;
            if (x) { const off = kid(x, 'off'), ext = kid(x, 'ext'), co = kid(x, 'chOff'), ce = kid(x, 'chExt'); if (off && ext && co && ce) { const sx = (+ext.getAttribute('cx') || 1) / (+ce.getAttribute('cx') || 1), sy = (+ext.getAttribute('cy') || 1) / (+ce.getAttribute('cy') || 1); const ox = +off.getAttribute('x') / EMU, oy = +off.getAttribute('y') / EMU, cx = +co.getAttribute('x') / EMU, cy = +co.getAttribute('y') / EMU; t2 = p => tf({ x: ox + (p.x - cx) * sx, y: oy + (p.y - cy) * sy, w: p.w * sx, h: p.h * sy }); } }
            await walk(n, t2); continue;
          }
          if (ln === 'sp' || ln === 'cxnSp') {
            const ph = phOf(n); let xf = xfrmOf(n); let phDef = null;
            if (ph) phDef = findPh(ph); if (!xf && phDef) xf = phDef.xf; if (!xf) continue; xf = tf(xf);
            const spPr = kid(n, 'spPr'); const geom = deep(spPr, 'prstGeom')?.getAttribute('prst') || (ln === 'cxnSp' ? 'line' : 'rect');
            const fill = kid(spPr, 'noFill') ? null : colorOf(kid(spPr, 'solidFill')); const lnE = kid(spPr, 'ln'); const line = lnE && !kid(lnE, 'noFill') ? colorOf(kid(lnE, 'solidFill')) : (ln === 'cxnSp' ? '#000000' : null);
            const tx = kid(n, 'txBody'); const isTitle = ph && /title|ctrTitle/.test(ph.type);
            const defSize = isTitle ? (ph.type === 'ctrTitle' ? 44 : 36) : ph && /body|obj|subTitle/.test(ph.type) ? (ph.type === 'subTitle' ? 22 : 24) : 18;
            const bodyPr = deep(tx, 'bodyPr'); const anchor = bodyPr?.getAttribute('anchor'); const valign = anchor === 'ctr' ? 'middle' : anchor === 'b' ? 'bottom' : (isTitle ? 'middle' : 'top');
            let html = '', firstSize = null, firstColor = null, firstFont = null, align = null;
            const bulletsDefault = ph && /body|obj/.test(ph.type);
            for (const p of kids(tx, 'p')) {
              const pPr = kid(p, 'pPr'); const al = pPr?.getAttribute('algn'); const pa = al === 'ctr' ? 'center' : al === 'r' ? 'right' : al === 'just' ? 'justify' : null; if (align === null) align = pa;
              const bullet = pPr && kid(pPr, 'buChar') ? true : pPr && kid(pPr, 'buNone') ? false : bulletsDefault;
              let ph2 = '';
              for (const r of p.children) {
                if (r.localName === 'br') { ph2 += '<br>'; continue; }
                if (r.localName !== 'r' && r.localName !== 'fld') continue;
                const rp = kid(r, 'rPr'); const t = kid(r, 't')?.textContent || ''; let h = esc(t);
                const szv = rp?.getAttribute('sz'); const col = colorOf(kid(rp, 'solidFill')); const font = deep(rp, 'latin')?.getAttribute('typeface');
                if (firstSize === null && szv) firstSize = Math.round(+szv / 100 * k * 2) / 2; if (firstColor === null && col) firstColor = col; if (firstFont === null && font && !font.startsWith('+')) firstFont = font;
                let st = ''; if (szv && Math.round(+szv / 100 * k * 2) / 2 !== firstSize) st += `font-size:${+szv / 100 * k * PT}px;`; if (col && col !== firstColor) st += `color:${col};`; if (font && !font.startsWith('+') && font !== firstFont) st += `font-family:'${esc(font)}';`;
                if (st) h = `<span style="${st}">${h}</span>`;
                if (rp?.getAttribute('b') === '1') h = `<b>${h}</b>`; if (rp?.getAttribute('i') === '1') h = `<i>${h}</i>`; if (rp?.getAttribute('u') && rp.getAttribute('u') !== 'none') h = `<u>${h}</u>`;
                ph2 += h;
              }
              const lvl = +(pPr?.getAttribute('lvl') || 0);
              const stp = pa && pa !== align ? ` style="text-align:${pa}"` : '';
              html += bullet && ph2 ? `<ul><li${stp}${lvl ? ` style="margin-left:${lvl * 1.5}em"` : ''}>${ph2}</li></ul>` : `<p${stp}>${ph2 || '<br>'}</p>`;
            }
            html = html.replace(/<\/ul><ul>/g, '');
            const hasText = tx && /\S/.test(tx.textContent);
            const style = { size: firstSize || Math.round(defSize * k * 2) / 2, color: firstColor || scheme.dk1 || '#000000', font: firstFont || (scheme && null) || 'Calibri', align: align || (ph?.type === 'ctrTitle' ? 'center' : 'left'), valign, bold: false };
            const box = { x: xf.x * k, y: xf.y * k, w: Math.max(4, xf.w * k), h: Math.max(4, xf.h * k) };
            if (!fill && !line && geom === 'rect') { if (hasText) items.push({ id: uid(), t: 'text', ...box, html, style }); }
            else items.push({ id: uid(), t: 'shape', kind: SHAPES[geom] ? geom : (/arrow/i.test(geom) ? 'rightArrow' : /ellipse|oval/i.test(geom) ? 'ellipse' : /round/i.test(geom) ? 'roundRect' : 'rect'), ...box, fill, line, lineW: Math.max(1, +(lnE?.getAttribute('w') || 12700) / 12700 * PT), html: hasText ? html : '', style });
            continue;
          }
          if (ln === 'pic') {
            let xf = xfrmOf(n); if (!xf) { const ph = phOf(n); const pd = ph && findPh(ph); xf = pd?.xf; } if (!xf) continue; xf = tf(xf);
            const id = deep(n, 'blip')?.getAttribute('r:embed'); const src = id && rels[id] ? await media(resolve(sp, rels[id])) : null;
            if (src) items.push({ id: uid(), t: 'img', x: xf.x * k, y: xf.y * k, w: xf.w * k, h: xf.h * k, src });
            continue;
          }
          if (ln === 'graphicFrame') {
            const tbl = deep(n, 'tbl'); const x = kid(n, 'xfrm'); if (!tbl || !x) continue;
            const off = kid(x, 'off'), ext = kid(x, 'ext'); const xf = tf({ x: +off.getAttribute('x') / EMU, y: +off.getAttribute('y') / EMU, w: +ext.getAttribute('cx') / EMU, h: +ext.getAttribute('cy') / EMU });
            const rows = [...tbl.getElementsByTagNameNS('*', 'tr')].map(tr => kids(tr, 'tc').map(tc => [...tc.getElementsByTagNameNS('*', 't')].map(t => t.textContent).join(' ')));
            items.push({ id: uid(), t: 'table', x: xf.x * k, y: xf.y * k, w: xf.w * k, h: xf.h * k, rows, style: { size: 14, color: scheme.dk1 || '#000000', font: 'Calibri' } });
          }
        }
      };
      const tree = deep(d, 'spTree'); if (tree) await walk(tree, x => x);
      let notes = '';
      const nP = Object.values(rels).find(t => /notesSlide/.test(t));
      if (nP) { const nd = await read(resolve(sp, nP)); if (nd) { for (const s2 of nd.getElementsByTagNameNS('*', 'sp')) { const ph = phOf(s2); if (ph && ph.type === 'body') notes = [...s2.getElementsByTagNameNS('*', 'p')].map(p => [...p.getElementsByTagNameNS('*', 't')].map(t => t.textContent).join('')).join('\n'); } } }
      slides.push({ id: uid(), bg: bg?.color || null, bgImg: bg?.img || null, items, notes });
    }
    if (!slides.length) throw new Error('no slides found');
    return { w: 960, h: Math.round(H * k), theme: 'paper', slides };
  }

  /* ---------- .pptx export ---------- */
  async function toPptx(deck) {
    const P = new PptxGenJS();
    P.defineLayout({ name: 'QUIRE', width: deck.w / 96, height: deck.h / 96 }); P.layout = 'QUIRE';
    const th = THEMES[deck.theme] || THEMES.paper;
    const hex = c => (c || '').replace('#', '').slice(0, 6).toUpperCase() || undefined;
    const IN = v => v / 96;
    const runsOf = (html, st) => {
      const d = document.createElement('div'); d.innerHTML = html || ''; const out = [];
      const walk = (n, f, para) => {
        for (const c of n.childNodes) {
          if (c.nodeType === 3) { if (c.nodeValue) out.push({ text: c.nodeValue, options: { ...f, ...para } }); continue; }
          if (c.nodeType !== 1) continue;
          const g = { ...f }; const t = c.tagName;
          if (t === 'B' || t === 'STRONG') g.bold = true; if (t === 'I' || t === 'EM') g.italic = true; if (t === 'U') g.underline = { style: 'sng' };
          if (c.style?.color) { const m = /rgb\((\d+),\s*(\d+),\s*(\d+)/.exec(c.style.color); g.color = m ? [m[1], m[2], m[3]].map(x => (+x).toString(16).padStart(2, '0')).join('').toUpperCase() : hex(c.style.color); }
          if (c.getAttribute?.('color')) g.color = hex(c.getAttribute('color'));
          if (c.style?.fontSize) g.fontSize = Math.round(parseFloat(c.style.fontSize) / PT);
          if (c.style?.fontFamily) g.fontFace = c.style.fontFamily.split(',')[0].replace(/["']/g, '');
          if (t === 'BR') { out.push({ text: '', options: { ...f, ...para, breakLine: true } }); continue; }
          if (t === 'P' || t === 'DIV' || t === 'LI') {
            const pa = { ...para }; if (t === 'LI') pa.bullet = true; if (c.style?.textAlign) pa.align = c.style.textAlign;
            const before = out.length; walk(c, g, pa);
            if (out.length === before) out.push({ text: '', options: { ...pa } });
            out[out.length - 1].options.breakLine = true; continue;
          }
          walk(c, g, para);
        }
      };
      walk(d, {}, {});
      if (out.length) delete out[out.length - 1].options.breakLine;
      return out.length ? out : [{ text: '' }];
    };
    for (const s of deck.slides) {
      const sl = P.addSlide();
      if (s.bgImg) sl.background = { data: s.bgImg }; else sl.background = { color: hex(s.bg || th.bg) };
      for (const it of s.items) {
        const pos = { x: IN(it.x), y: IN(it.y), w: IN(it.w), h: IN(it.h) };
        const st = it.style || {};
        const tOpts = { fontFace: st.font || th.font, fontSize: st.size || 18, color: hex(st.color || th.ink), align: st.align || 'left', valign: st.valign || 'top', bold: !!st.bold, italic: !!st.italic, margin: 4 };
        if (it.t === 'text') { if (!it.html) continue; sl.addText(runsOf(it.html, st), { ...pos, ...tOpts }); }
        else if (it.t === 'img') sl.addImage({ data: it.src, ...pos });
        else if (it.t === 'table') sl.addTable(it.rows.map((r, i) => r.map(c => ({ text: c, options: { bold: i === 0 } }))), { ...pos, fontFace: st.font || th.font, fontSize: st.size || 14, color: hex(st.color || th.ink), border: { type: 'solid', pt: 1, color: '999999' } });
        else if (it.t === 'shape') {
          const type = { rect: P.ShapeType.rect, roundRect: P.ShapeType.roundRect, ellipse: P.ShapeType.ellipse, triangle: P.ShapeType.triangle, rightArrow: P.ShapeType.rightArrow, line: P.ShapeType.line }[it.kind] || P.ShapeType.rect;
          const sh = { ...pos, fill: it.fill ? { color: hex(it.fill) } : { type: 'none' }, line: it.line ? { color: hex(it.line), width: (it.lineW || 2) / PT } : { type: 'none' } };
          if (it.kind === 'line') { sh.y = IN(it.y + it.h / 2); sh.h = 0; }
          if (it.html) sl.addText(runsOf(it.html, st), { ...sh, ...tOpts, shape: type }); else sl.addShape(type, sh);
        }
      }
      if (s.notes) sl.addNotes(s.notes);
    }
    return P.write({ outputType: 'uint8array' });
  }

  Q.editors.slides = { create };
})();
