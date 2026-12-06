/* ROSEdocs core: tabs, dialogs, toasts, saving, recent files */
window.Q = (() => {
  const $ = (s, r = document) => r.querySelector(s);
  const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const icons = {
    gear: '<circle cx="12" cy="12" r="3"/><path d="M12 2v3M12 19v3M4.2 4.2l2.1 2.1M17.7 17.7l2.1 2.1M2 12h3M19 12h3M4.2 19.8l2.1-2.1M17.7 6.3l2.1-2.1"/>',
    read: '<path d="M4 9v6h4l5 4V5L8 9z"/><path d="M16.5 8.5a5 5 0 0 1 0 7M19 6a8.5 8.5 0 0 1 0 12"/>',
    play: '<path d="M7 4.5v15l12-7.5z" fill="currentColor"/>', pause: '<path d="M7 5h3.5v14H7zM13.5 5H17v14h-3.5z" fill="currentColor"/>',
    prev: '<path d="M6 5v14M18 5 9 12l9 7z"/>', next: '<path d="M18 5v14M6 5l9 7-9 7z"/>', close: '<path d="M6 6l12 12M18 6 6 18"/>',
    share: '<circle cx="18" cy="5" r="2.5"/><circle cx="6" cy="12" r="2.5"/><circle cx="18" cy="19" r="2.5"/><path d="m8.2 10.8 7.6-4.5M8.2 13.2l7.6 4.5"/>',
    undo: '<path d="M9 14 4 9l5-5"/><path d="M4 9h10a6 6 0 0 1 0 12h-3"/>',
    redo: '<path d="m15 14 5-5-5-5"/><path d="M20 9H10a6 6 0 0 0 0 12h3"/>',
    save: '<path d="M5 3h11l4 4v13a1 1 0 0 1-1 1H5a1 1 0 0 1-1-1V4a1 1 0 0 1 1-1z"/><path d="M8 3v5h7V3M8 21v-7h8v7"/>',
    bold: '<path d="M7 4h6a4 4 0 0 1 0 8H7zM7 12h7a4 4 0 0 1 0 8H7z"/>',
    italic: '<path d="M14 4h-4M14 20h-4M15 4 9 20"/>',
    underline: '<path d="M7 4v7a5 5 0 0 0 10 0V4M5 21h14"/>',
    strike: '<path d="M4 12h16M16 6.5C15 5 13.6 4.5 12 4.5c-2.5 0-4 1.3-4 3 0 3.5 8 2.5 8 7 0 2-1.8 3.5-4.3 3.5-2 0-3.5-.8-4.4-2.2"/>',
    left: '<path d="M4 6h16M4 10h10M4 14h16M4 18h10"/>', center: '<path d="M4 6h16M7 10h10M4 14h16M7 18h10"/>',
    right: '<path d="M4 6h16M10 10h10M4 14h16M10 18h10"/>', justify: '<path d="M4 6h16M4 10h16M4 14h16M4 18h16"/>',
    ul: '<circle cx="5" cy="7" r="1"/><circle cx="5" cy="12" r="1"/><circle cx="5" cy="17" r="1"/><path d="M9 7h11M9 12h11M9 17h11"/>',
    ol: '<path d="M10 7h10M10 12h10M10 17h10M4 5h2v4M4 9h3M4 14.5c0-1 2-1 2 0s-2 1.5-2 2.5h2.5"/>',
    indent: '<path d="M10 6h10M10 12h10M10 18h10M4 9l3 3-3 3"/>', outdent: '<path d="M10 6h10M10 12h10M10 18h10M7 9l-3 3 3 3"/>',
    link: '<path d="M10 14a4 4 0 0 0 6 0l3-3a4 4 0 0 0-6-6l-1 1"/><path d="M14 10a4 4 0 0 0-6 0l-3 3a4 4 0 0 0 6 6l1-1"/>',
    image: '<rect x="3" y="4" width="18" height="16" rx="2"/><circle cx="9" cy="10" r="2"/><path d="m21 16-5-5-9 9"/>',
    table: '<rect x="3" y="4" width="18" height="16" rx="1"/><path d="M3 10h18M3 15h18M9 4v16M15 4v16"/>',
    find: '<circle cx="11" cy="11" r="6"/><path d="m20 20-4.5-4.5"/>',
    clear: '<path d="M6 4h12M12 4l-3 16M4 20l16-16"/>',
    color: '<path d="M6 18 11 5h2l5 13M8 13h8"/>', hl: '<path d="m9 15 6-11 4 2-6 11zM9 15l-2 4 4-1"/>',
    sup: '<path d="m4 8 8 10M12 8l-8 10M16 9c0-2 4-2 4 0s-4 2-4 4h4"/>',
    sub: '<path d="m4 6 8 10M12 6 4 16M16 16c0-2 4-2 4 0s-4 2-4 4h4"/>',
    hr: '<path d="M4 12h16"/>', pb: '<path d="M4 9V4h16v5M4 15v5h16v-5M3 12h2M8 12h2M13 12h2M18 12h3"/>',
    sum: '<path d="M18 5H6l6 7-6 7h12"/>', sortA: '<path d="M8 4v16M4 16l4 4 4-4M15 4h4l-4 6h4M15 20l2-6 2 6M15.6 18h2.8"/>',
    sortZ: '<path d="M8 4v16M4 16l4 4 4-4M15 14h4l-4 6h4M15 10l2-6 2 6M15.6 8h2.8"/>',
    rowAdd: '<rect x="3" y="4" width="18" height="6" rx="1"/><path d="M12 14v6M9 17h6"/>', colAdd: '<rect x="4" y="3" width="6" height="18" rx="1"/><path d="M14 12h6M17 9v6"/>',
    rowDel: '<rect x="3" y="4" width="18" height="6" rx="1"/><path d="M9 17h6"/>', colDel: '<rect x="4" y="3" width="6" height="18" rx="1"/><path d="M14 12h6"/>',
    chart: '<path d="M4 20V4M4 20h16M8 16v-5M12 16V8M16 16v-8"/>', freeze: '<rect x="3" y="4" width="18" height="16" rx="1"/><path d="M3 9h18"/><path d="M7 4v5M11 4v5" opacity=".5"/>',
    fill: '<path d="m5 11 7-7 7 7-7 7z"/><path d="M19 15s2 2.5 2 4a2 2 0 0 1-4 0c0-1.5 2-4 2-4z"/>',
    select: '<path d="m5 3 14 7-6 2-2 6z"/>', text: '<path d="M5 6V4h14v2M12 4v16M9 20h6"/>',
    pen: '<path d="M4 20c4-1 5-4 8-8l4-4 3 3-4 4c-4 3-7 4-8 8z"/><path d="m15 6 3 3"/>',
    rect: '<rect x="4" y="6" width="16" height="12" rx="1"/>', white: '<rect x="4" y="6" width="16" height="12" rx="1" fill="currentColor" opacity=".25"/><path d="M8 15l8-6"/>',
    sign: '<path d="M3 17c3-6 5-10 7-10s-2 11 1 11 3-6 5-6 1 4 5 4"/><path d="M3 21h18"/>',
    editText: '<path d="M4 7V5h12v2M10 5v14M7 19h6"/><path d="m14 17 5-5 2 2-5 5h-2z"/>', redact: '<rect x="3" y="8" width="18" height="8" rx="1" fill="currentColor"/><path d="M3 4h8M3 20h12"/>',
    rotate: '<path d="M20 11a8 8 0 1 0-2.3 5.6"/><path d="M20 4v7h-7"/>', trash: '<path d="M4 7h16M10 11v6M14 11v6M6 7l1 13h10l1-13M9 7V4h6v3"/>',
    up: '<path d="m6 15 6-6 6 6"/>', down: '<path d="m6 9 6 6 6-6"/>', plus: '<path d="M12 5v14M5 12h14"/>', minus: '<path d="M5 12h14"/>',
    merge: '<path d="M3 5v14M21 5v14M7 12h10M10 9l-3 3 3 3M14 9l3 3-3 3"/>', addpdf: '<path d="M14 3H6a1 1 0 0 0-1 1v16a1 1 0 0 0 1 1h12a1 1 0 0 0 1-1V8z"/><path d="M14 3v5h5M12 11v6M9 14h6"/>', del: '<path d="M6 6l12 12M18 6 6 18"/>',
    print: '<path d="M7 9V3h10v6M7 17H4v-7h16v7h-3M7 14h10v7H7z"/>', zoomin: '<circle cx="11" cy="11" r="6"/><path d="m20 20-4.5-4.5M8 11h6M11 8v6"/>', zoomout: '<circle cx="11" cy="11" r="6"/><path d="m20 20-4.5-4.5M8 11h6"/>',
    wrap: '<path d="M4 6h16M4 12h13a3 3 0 0 1 0 6h-4M4 18h5M15 16l-2 2 2 2"/>', fx: '<path d="M14 4c-3 0-3 3-3.5 6S9 20 6 20M7 10h7M14 12l6 6M20 12l-6 6"/>'
  };
  const icon = n => `<svg viewBox="0 0 24 24" aria-hidden="true">${icons[n] || ''}</svg>`;
  const tb = (cmd, title, ico, extra = '') => `<button type="button" class="tb" data-cmd="${cmd}" title="${esc(title)}" aria-label="${esc(title)}" ${extra}>${ico.startsWith('<') ? ico : icon(ico)}</button>`;

  /* toast */
  let tt;
  function toast(msg, ms = 2600) { const t = $('#toast'); t.textContent = msg; t.classList.add('on'); clearTimeout(tt); tt = setTimeout(() => t.classList.remove('on'), ms); }

  /* dialog: resolves with an object of named field values, or null */
  function dialog({ title, body = '', ok = 'OK', cancel = 'Cancel', onOpen, danger }) {
    return new Promise(res => {
      const back = $('#dlgBack'), form = $('#dlg');
      $('#dlgTitle').textContent = title; $('#dlgBody').innerHTML = body;
      const okb = $('#dlgOk'); okb.textContent = ok; okb.className = 'btn ' + (danger ? 'red' : 'primary');
      const cb = $('#dlgCancel'); cb.textContent = cancel; cb.hidden = cancel === null;
      back.hidden = false;
      const done = v => { back.hidden = true; form.onsubmit = null; cb.onclick = null; back.onkeydown = null; res(v); };
      form.onsubmit = e => {
        e.preventDefault();
        const out = {};
        form.querySelectorAll('[name]').forEach(i => { out[i.name] = i.type === 'checkbox' ? i.checked : i.value; });
        out._form = form; done(out);
      };
      cb.onclick = () => done(null);
      back.onkeydown = e => { if (e.key === 'Escape') done(null); };
      onOpen && onOpen(form);
      setTimeout(() => (form.querySelector('input,select,textarea') || okb).focus(), 30);
    });
  }
  const confirmBox = (title, text, ok = 'OK', danger) => dialog({ title, body: `<p>${esc(text)}</p>`, ok, danger }).then(v => !!v);

  /* saving files: Claude artifact downloads capability, falling back to a plain browser download */
  let dl;
  const toBytes = async data => typeof data === 'string' ? new TextEncoder().encode(data) : data instanceof Blob ? new Uint8Array(await data.arrayBuffer()) : data instanceof ArrayBuffer ? new Uint8Array(data) : data;
  async function saveFile(filename, data) {
    // saving under the same name as the file that was opened writes straight back to it
    const d = active, src = d && d.source;
    if (src && src.name === filename) {
      try {
        if (src.path && window.quireDesktop && window.quireDesktop.writeFile) {
          const r = await window.quireDesktop.writeFile(src.path, await toBytes(data));
          if (r && r.ok) { toast('Saved to ' + r.name); return true; }
        } else if (src.handle) {
          if (src.handle.requestPermission && (await src.handle.requestPermission({ mode: 'readwrite' })) !== 'granted') throw new Error('no permission');
          const w = await src.handle.createWritable(); await w.write(data instanceof Blob ? data : new Blob([data])); await w.close();
          toast('Saved to ' + filename); return true;
        }
      } catch (e) { console.warn('save back', e); }
    }
    if (window.quireDesktop) { // installed PC app: native Save As dialog
      try {
        const r = await window.quireDesktop.saveFile(filename, await toBytes(data));
        if (r && r.ok) { toast('Saved ' + r.name); if (d && r.path) d.source = { path: r.path, name: r.name }; return true; } toast('Save cancelled'); return false;
      } catch (e) { toast('Could not save: ' + e.message, 5000); return false; }
    }
    try {
      if (dl === undefined) dl = window.claude && window.claude.use ? await window.claude.use('downloads') : null;
    } catch (e) { dl = null; }
    if (dl) {
      try { await dl.save({ filename, data }); toast('Saved ' + filename); return true; }
      catch (e) {
        if (e && e.code === 'declined') { toast('Save cancelled'); return false; }
        if (e && !['unavailable', 'not_granted', 'capability_disabled', 'capability_removed'].includes(e.code)) { toast('Could not save: ' + (e.message || e.code)); return false; }
      }
    }
    const blob = data instanceof Blob ? data : new Blob([data]);
    // phones: offer the share sheet, which includes Save to Drive
    if (matchMedia('(pointer:coarse)').matches && navigator.canShare) {
      const f = new File([blob], filename, { type: blob.type || 'application/octet-stream' });
      if (navigator.canShare({ files: [f] })) {
        const v = await dialog({ title: 'Save ' + filename, body: '<p>Choose <b>Save to Drive</b> in the next list to put it in your Google Drive, or download it to this phone.</p>', ok: 'Save to Drive or an app', cancel: 'Download' });
        if (v) {
          try { await navigator.share({ files: [f], title: filename }); toast('Shared ' + filename); return true; }
          catch (e) { if (e.name === 'AbortError') { toast('Save cancelled'); return false; } }
        }
      }
    }
    const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = filename;
    document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 4000);
    toast('Saved ' + filename); return true;
  }

  /* recent files in IndexedDB (this browser only) */
  const idb = (() => {
    let dbp;
    const open = () => dbp || (dbp = new Promise((res, rej) => {
      try { const r = indexedDB.open('quire', 1); r.onupgradeneeded = () => r.result.createObjectStore('recent', { keyPath: 'id' }); r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error); }
      catch (e) { rej(e); }
    }));
    const tx = async (mode, fn) => { const db = await open(); return new Promise((res, rej) => { const t = db.transaction('recent', mode); const s = t.objectStore('recent'); const r = fn(s); t.oncomplete = () => res(r && r.result); t.onerror = () => rej(t.error); }); };
    return {
      put: v => tx('readwrite', s => s.put(v)).catch(() => {}),
      del: id => tx('readwrite', s => s.delete(id)).catch(() => {}),
      get: id => tx('readonly', s => s.get(id)).catch(() => null),
      all: () => tx('readonly', s => s.getAll()).catch(() => [])
    };
  })();

  /* documents & tabs */
  const editors = {};
  const docs = [];
  let active = null, seq = 0;
  const kindLabel = { writer: 'Document', sheet: 'Spreadsheet', pdf: 'PDF', slides: 'Presentation' };

  function renderTabs() {
    const t = $('#tabs');
    t.innerHTML = docs.map(d => `<div class="tab ${d === active ? 'on' : ''} ${d.dirty ? 'dirty' : ''}" data-id="${d.id}" role="button" tabindex="0" title="${esc(d.name)}"><span class="dot k-${d.kind}"></span><span class="nm">${esc(d.name)}</span><button class="x" data-close="${d.id}" aria-label="Close ${esc(d.name)}">✕</button></div>`).join('');
  }
  $('#tabs').addEventListener('click', e => {
    const c = e.target.closest('[data-close]');
    if (c) { e.stopPropagation(); close(+c.dataset.close); return; }
    const tab = e.target.closest('.tab'); if (tab) activate(+tab.dataset.id);
  });
  $('#tabs').addEventListener('keydown', e => { const tab = e.target.closest('.tab'); if (tab && e.key === 'Enter') activate(+tab.dataset.id); });

  /* Send to Drive (PC app): a copy goes into the Google Drive folder, which syncs to the phone */
  const hasDrive = !!(window.quireDesktop && window.quireDesktop.drive);
  function driveBtnShow() { const b = $('#driveBtn'); if (b) b.hidden = !(hasDrive && active); }
  async function sendToDrive() {
    const d = active; if (!d || !hasDrive) return;
    try {
      let name, data;
      if (!d.dirty && d.orig) { name = d.orig.name; data = new Uint8Array(d.orig.buf); } // untouched file: send it exactly as it is
      else { toast('Preparing ' + d.name + '…', 6000); const x = await d.api.exportMain(); name = x.name; data = await toBytes(x.data); }
      const r = await window.quireDesktop.drive.save(name, data);
      if (r.ok) { toast((r.same ? 'Already in Google Drive: ' : 'Sent to Google Drive: ') + r.path, 5000); d.source = { path: r.path, name: r.name }; if (r.name !== d.name) d.rename(r.name); d.saved(); }
      else if (!r.canceled) toast('Could not send to Drive: ' + (r.error || 'unknown problem'), 6000);
    } catch (e) { console.error(e); toast('Could not send to Drive: ' + e.message, 6000); }
  }

  function showHome() {
    active = null; $('#home').style.display = ''; $('#views').classList.remove('on');
    docs.forEach(d => d.el.classList.remove('on')); renderTabs(); renderRecent(); document.title = 'ROSEdocs'; driveBtnShow();
  }
  function activate(id) {
    const d = docs.find(x => x.id === id); if (!d) return;
    active = d; $('#home').style.display = 'none'; $('#views').classList.add('on');
    docs.forEach(x => x.el.classList.toggle('on', x === d));
    renderTabs(); document.title = d.name + ' · ROSEdocs'; driveBtnShow();
    d.api.onShow && d.api.onShow();
  }
  async function close(id) {
    const d = docs.find(x => x.id === id); if (!d) return;
    if (d.dirty && !(await confirmBox('Close ' + d.name + '?', 'Changes you have not saved as a file are kept in Recent on this device, so you can reopen it from the home screen.', 'Close'))) return;
    await flushAutosave(d);
    d.api.destroy && d.api.destroy(); d.el.remove(); docs.splice(docs.indexOf(d), 1);
    if (active === d) { const n = docs[docs.length - 1]; n ? activate(n.id) : showHome(); } else renderTabs();
  }
  function open(kind, name, payload, recentId) {
    const ed = editors[kind];
    const d = { id: ++seq, kind, name, dirty: false, recentId: recentId || ('r' + Date.now() + Math.random().toString(36).slice(2, 7)) };
    d.el = document.createElement('section'); d.el.className = 'view'; $('#views').appendChild(d.el);
    d.changed = () => { if (!d.dirty) { d.dirty = true; renderTabs(); } scheduleAutosave(d); };
    d.rename = n => { d.name = n; renderTabs(); if (active === d) document.title = n + ' · ROSEdocs'; scheduleAutosave(d); };
    d.saved = () => { d.dirty = false; renderTabs(); };
    docs.push(d);
    try { d.api = ed.create(d, payload); }
    catch (e) { console.error(e); d.el.remove(); docs.pop(); toast('Could not open ' + name + ': ' + e.message, 5000); return null; }
    activate(d.id);
    if (payload) scheduleAutosave(d, 300);
    return d;
  }

  const timers = new Map();
  function scheduleAutosave(d, ms = 1500) { clearTimeout(timers.get(d)); timers.set(d, setTimeout(() => flushAutosave(d), ms)); }
  async function flushAutosave(d) {
    clearTimeout(timers.get(d)); timers.delete(d);
    if (!docs.includes(d) || !d.api || !d.api.serialize) return;
    try { const data = await d.api.serialize(); await idb.put({ id: d.recentId, name: d.name, kind: d.kind, at: Date.now(), data }); } catch (e) { console.warn('autosave', e); }
  }

  async function renderRecent() {
    const list = (await idb.all()).sort((a, b) => b.at - a.at);
    if (list.length > 12) list.splice(12).forEach(r => idb.del(r.id));
    const ul = $('#recent');
    ul.innerHTML = list.length ? list.map(r => `<li data-rid="${esc(r.id)}" tabindex="0"><span class="dot k-${esc(r.kind)}" style="width:10px;height:10px;border-radius:3px"></span><span class="meta"><div>${esc(r.name)}</div><small>${kindLabel[r.kind] || ''} · ${esc(new Date(r.at).toLocaleString([], { dateStyle: 'medium', timeStyle: 'short' }))}</small></span><button class="tab x" data-rdel="${esc(r.id)}" aria-label="Remove from recent">✕</button></li>`).join('')
      : '<li class="empty">Files you open or create appear here, with your latest edits, so you can pick up where you left off.</li>';
  }
  $('#recent').addEventListener('click', async e => {
    const del = e.target.closest('[data-rdel]');
    if (del) { e.stopPropagation(); await idb.del(del.dataset.rdel); renderRecent(); return; }
    const li = e.target.closest('[data-rid]'); if (!li) return;
    const ex = docs.find(d => d.recentId === li.dataset.rid); if (ex) return activate(ex.id);
    const r = await idb.get(li.dataset.rid); if (r) open(r.kind, r.name, { restore: r.data }, r.id);
  });

  /* opening files */
  const ext = n => (n.match(/\.([^.]+)$/) || [, ''])[1].toLowerCase();
  const kindFor = e => ({ docx: 'writer', doc: 'writer', dot: 'writer', dotx: 'writer', rtf: 'writer', odt: 'writer', txt: 'writer', md: 'writer', html: 'writer', htm: 'writer', pdf: 'pdf', pptx: 'slides', ppsx: 'slides', potx: 'slides', ppt: 'slides' }[e] || (['xlsx', 'xlsm', 'xls', 'xlsb', 'xltx', 'ods', 'csv', 'tsv', 'json', 'numbers', 'fods', 'dbf', 'prn'].includes(e) ? 'sheet' : null));
  async function openFile(file, source) {
    const e = ext(file.name); let kind = kindFor(e);
    const buf = await file.arrayBuffer();
    const head = new Uint8Array(buf.slice(0, 5));
    if (!kind && head[0] === 0x25 && head[1] === 0x50 && head[2] === 0x44 && head[3] === 0x46) kind = 'pdf';
    if (!kind) { toast('ROSEdocs cannot open .' + (e || 'unknown') + ' files yet', 4000); return; }
    $('#loading').classList.remove('done'); $('#loading').textContent = 'Opening ' + file.name + '…';
    try { await libsReady(); const d = open(kind, file.name, { file: { name: file.name, ext: e, buf } }); if (d) d.orig = { name: file.name, buf }; if (d && source) d.source = Object.assign({ name: file.name }, source); }
    finally { $('#loading').classList.add('done'); }
  }
  const libsReady = () => new Promise(res => { const chk = () => (window.XLSX && window.HyperFormula && window.pdfjsLib && window.PDFLib && window.mammoth && window.docx && window.ExcelJS && window.JSZip && window.PptxGenJS) ? res() : setTimeout(chk, 100); chk(); });

  return { $, esc, icon, tb, toast, dialog, confirmBox, saveFile, sendToDrive, editors, docs, open, openFile, showHome, activate, close, ext, libsReady, renderRecent, get active() { return active; } };
})();
