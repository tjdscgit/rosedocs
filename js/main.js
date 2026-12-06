/* ROSEdocs: wiring for the home screen, file picking and drag and drop */
{
  const { $ } = Q;
  const counter = { writer: 0, sheet: 0, slides: 0 };
  async function newDoc(kind) {
    await Q.libsReady();
    counter[kind]++;
    Q.open(kind, { writer: `Document ${counter[kind]}.docx`, sheet: `Spreadsheet ${counter[kind]}.xlsx`, slides: `Presentation ${counter[kind]}.pptx` }[kind], null);
  }
  const ACCEPT = $('#fileInput').accept.split(',');
  const pick = async () => {
    if (window.quireDesktop) { for (const f of await window.quireDesktop.openDialog()) await Q.openFile(new File([f.data], f.name), { path: f.path }); return; }
    // desktop Chrome and Edge: keep a link to the file so Save can write back to it
    if (window.showOpenFilePicker && !matchMedia('(pointer:coarse)').matches) {
      try {
        const hs = await showOpenFilePicker({ multiple: true, types: [{ description: 'Documents, spreadsheets, presentations, PDFs', accept: { 'application/octet-stream': ACCEPT } }] });
        for (const h of hs) await Q.openFile(await h.getFile(), { handle: h });
        return;
      } catch (e) { if (e.name === 'AbortError') return; }
    }
    $('#fileInput').click();
  };
  if (window.quireDesktop) window.quireDesktop.onOpenFile(f => Q.openFile(new File([f.data], f.name), { path: f.path }));
  // files shared to the phone app from Drive or another app (see sw.js)
  if (location.search.includes('shared=1') && 'caches' in window) {
    (async () => {
      try {
        const c = await caches.open('rosedocs-shared'); const keys = await c.keys();
        await Q.libsReady();
        for (const k of keys) { const r = await c.match(k); const name = decodeURIComponent(k.url.split('/').pop()); await Q.openFile(new File([await r.blob()], name)); await c.delete(k); }
      } catch (e) { console.warn(e); }
      history.replaceState(null, '', location.pathname);
    })();
  }
  document.querySelectorAll('[data-new]').forEach(b => b.addEventListener('click', () => newDoc(b.dataset.new)));
  document.querySelector('[data-open]').addEventListener('click', pick);
  $('#openBtnTop').addEventListener('click', pick);
  $('#homeBtn').addEventListener('click', () => Q.showHome());
  // PC app: Google Drive folder
  const dv = window.quireDesktop && window.quireDesktop.drive;
  if (window.quireDesktop && window.quireDesktop.version) $('#homeBtn').title = 'Home · ROSEdocs ' + window.quireDesktop.version;
  if (dv) {
    const showDrive = async () => { const i = await dv.info(); $('#driveHome').hidden = false; $('#driveWhere').textContent = i.folder ? 'Files go to ' + i.folder : (i.detected ? 'Found Google Drive at ' + i.detected + '. Choose a folder in it to send files to.' : 'Choose your Google Drive folder, and files you send will show up on your phone.'); $('#driveChange').textContent = i.folder ? 'Change folder' : 'Choose folder'; };
    showDrive();
    $('#driveBtn').addEventListener('click', () => Q.sendToDrive());
    $('#driveChange').addEventListener('click', async () => { if (await dv.choose()) showDrive(); });
    $('#driveCopy').addEventListener('click', async () => { const r = await dv.copy(); showDrive(); if (r.ok) Q.toast(r.names.length ? `Copied ${r.names.length} file${r.names.length === 1 ? '' : 's'} to Google Drive` : 'Nothing copied', 5000); });
  }
  $('#fileInput').addEventListener('change', async e => { for (const f of [...e.target.files]) await Q.openFile(f); e.target.value = ''; });

  let depth = 0;
  addEventListener('dragenter', e => { if (e.dataTransfer?.types?.includes('Files')) { depth++; document.body.classList.add('dragging'); } });
  addEventListener('dragleave', () => { if (--depth <= 0) { depth = 0; document.body.classList.remove('dragging'); } });
  addEventListener('dragover', e => { if (e.dataTransfer?.types?.includes('Files')) e.preventDefault(); });
  addEventListener('drop', async e => {
    if (!e.dataTransfer?.files?.length) return;
    e.preventDefault(); depth = 0; document.body.classList.remove('dragging');
    // keep a link to dropped files where the browser allows it, so Save writes back
    const files = [...e.dataTransfer.files], items = [...e.dataTransfer.items || []].filter(i => i.kind === 'file');
    const handles = await Promise.all(items.map(i => i.getAsFileSystemHandle ? i.getAsFileSystemHandle().catch(() => null) : null));
    for (const [k, f] of files.entries()) await Q.openFile(f, handles[k] && handles[k].kind === 'file' ? { handle: handles[k] } : null);
  });
  addEventListener('keydown', e => {
    const mod = e.ctrlKey || e.metaKey, k = e.key.toLowerCase();
    if (mod && k === 'o') { e.preventDefault(); pick(); }
    // shortcuts pressed while focus is outside the open file still reach it
    const a = Q.active;
    if (a && mod && (k === 'f' || k === 's') && !a.el.contains(e.target)) { e.preventDefault(); a.el.querySelector(`[data-cmd=${k === 'f' ? 'find' : 'save'}]`)?.click(); }
  });

  Q.libsReady().then(() => $('#loading').classList.add('done'));
  setTimeout(() => { if (!$('#loading').classList.contains('done')) $('#loading').textContent = 'Still loading the editors. Check your connection if this does not clear.'; }, 15000);
  Q.renderRecent();
}
/* phone and web app: work offline once installed (only where the page is served from its own website) */
if ('serviceWorker' in navigator && location.protocol === 'https:' && !window.quireDesktop) {
  addEventListener('load', () => navigator.serviceWorker.register('sw.js').catch(() => {}));
}
