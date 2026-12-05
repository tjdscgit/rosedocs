/* ROSEdocs offline support for the phone and web app: keeps the app and its libraries on the device,
   and receives files shared from Google Drive or other apps. */
const VERSION = 'rosedocs-1.3.0';
const APP = ["./", "index.html", "css/app.css", "manifest.webmanifest", "icons/icon-192.png", "icons/icon-512.png", "icons/apple-touch-icon.png", "js/core.js", "js/legacy.js", "js/xlsxio.js", "js/writer.js", "js/sheets.js", "js/pdfedit.js", "js/slides.js", "js/speech.js", "js/main.js"];
const LIBS = [
"https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js",
"https://cdn.jsdelivr.net/npm/hyperformula@3.5.0/dist/hyperformula.full.min.js",
"https://cdn.jsdelivr.net/npm/mammoth@1.9.0/mammoth.browser.min.js",
"https://cdn.jsdelivr.net/npm/docx@9.5.1/dist/index.iife.js",
"https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/build/pdf.min.js",
"https://cdn.jsdelivr.net/npm/pdf-lib@1.17.1/dist/pdf-lib.min.js",
"https://cdn.jsdelivr.net/npm/html2canvas@1.4.1/dist/html2canvas.min.js",
"https://cdn.jsdelivr.net/npm/exceljs@4.4.0/dist/exceljs.min.js",
"https://cdn.jsdelivr.net/npm/jszip@3.10.1/dist/jszip.min.js",
"https://cdn.jsdelivr.net/npm/pptxgenjs@3.12.0/dist/pptxgen.bundle.js",
"https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/build/pdf.worker.min.js"
];
self.addEventListener('install', e => {
  e.waitUntil((async () => {
    const c = await caches.open(VERSION);
    await c.addAll(APP);
    await Promise.all(LIBS.map(u => c.add(new Request(u, { mode: 'cors' })).catch(() => {})));
    self.skipWaiting();
  })());
});
self.addEventListener('activate', e => {
  e.waitUntil((async () => {
    for (const k of await caches.keys()) if (k !== VERSION && k !== 'rosedocs-shared') await caches.delete(k);
    await self.clients.claim();
  })());
});
self.addEventListener('fetch', e => {
  const req = e.request, url = new URL(req.url);
  if (req.method === 'POST' && url.pathname.endsWith('/share-target')) {
    e.respondWith((async () => {
      const form = await req.formData();
      const c = await caches.open('rosedocs-shared');
      for (const f of form.getAll('file')) if (f && f.name) await c.put(new Request('./shared/' + encodeURIComponent(f.name)), new Response(f));
      return Response.redirect('./?shared=1', 303);
    })());
    return;
  }
  if (req.method !== 'GET') return;
  if (url.origin === location.origin) {
    // app files: answer from the device straight away, refresh in the background
    e.respondWith((async () => {
      const c = await caches.open(VERSION);
      const hit = await c.match(req, { ignoreSearch: true });
      const net = fetch(req).then(r => { if (r.ok) c.put(req, r.clone()); return r; }).catch(() => null);
      if (hit) { e.waitUntil(net); return hit; }
      return (await net) || (req.mode === 'navigate' ? c.match('index.html') : Response.error());
    })());
  } else if (/cdn\.jsdelivr\.net|fonts\.(googleapis|gstatic)\.com/.test(url.host)) {
    // libraries and fonts never change at a pinned version: device copy first
    e.respondWith((async () => {
      const c = await caches.open(VERSION);
      const hit = await c.match(req);
      if (hit) return hit;
      const r = await fetch(req);
      if (r.ok || r.type === 'opaque') c.put(req, r.clone());
      return r;
    })());
  }
});
