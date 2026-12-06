/* ROSEdocs read aloud: sentence finding, highlighting, and a player bar.
   Voices: natural offline voices in the Windows app (window.quireDesktop.tts),
   otherwise the device's own voices through speechSynthesis. */
Q.reader = (() => {
  const { esc, icon, toast } = Q;
  const LS = k => { try { return localStorage.getItem('rosedocs.' + k); } catch (e) { return null; } };
  const setLS = (k, v) => { try { localStorage.setItem('rosedocs.' + k, v); } catch (e) {} };

  /* ---------- sentences from the page ---------- */
  const BLOCKS = 'p,h1,h2,h3,h4,h5,h6,li,td,th,blockquote,pre,figcaption,dt,dd,caption';
  const seg = window.Intl && Intl.Segmenter ? new Intl.Segmenter('en', { granularity: 'sentence' }) : null;
  function splitSentences(text) {
    const out = [];
    if (seg) for (const s of seg.segment(text)) out.push([s.index, s.index + s.segment.length]);
    else { const re = /[^.!?]+(?:[.!?]+["')\]]*\s*|$)/g; let m; while ((m = re.exec(text)) && m[0]) out.push([m.index, m.index + m[0].length]); }
    // long sentences are split at commas or spaces so playback starts quickly and highlighting stays close
    const res = [];
    for (let [a, b] of out) {
      while (b - a > 400) {
        const part = text.slice(a, a + 400);
        let cut = Math.max(part.lastIndexOf('; '), part.lastIndexOf(', '), part.lastIndexOf(': '));
        if (cut < 80) cut = part.lastIndexOf(' ');
        if (cut < 40) cut = 399;
        res.push([a, a + cut + 1]); a = a + cut + 1;
      }
      res.push([a, b]);
    }
    return res;
  }
  // root: element to read; opts.pieces: 'spans' to treat each child span as a piece of one block (PDF text layer)
  function sentencesIn(root, opts = {}) {
    const groups = [];
    let g = null;
    const tw = document.createTreeWalker(root, NodeFilter.SHOW_TEXT, { acceptNode: n => (n.parentElement && n.parentElement.closest('script,style,.no-read')) ? NodeFilter.FILTER_REJECT : NodeFilter.FILTER_ACCEPT });
    for (let n = tw.nextNode(); n; n = tw.nextNode()) {
      let block = opts.pieces ? root : n.parentElement.closest(BLOCKS);
      if (!opts.pieces && (!block || !root.contains(block))) { block = n.parentElement.closest('div'); if (!block || !root.contains(block)) block = root; }
      if (!g || g.block !== block) { g = { block, parts: [], text: '' }; groups.push(g); }
      if (opts.pieces && g.text) { const pv = n.parentElement.previousSibling; if (pv && pv.nodeName === 'BR') g.text += '\n'; else if (!/\s$/.test(g.text) && !/^\s/.test(n.data)) g.text += ' '; }
      g.parts.push({ node: n, start: g.text.length }); g.text += n.data;
    }
    const out = [];
    for (const gr of groups) {
      if (!/[\p{L}\p{N}]/u.test(gr.text)) continue;
      const at = pos => { // text offset -> [node, offset]
        let p = gr.parts[0];
        for (const q of gr.parts) { if (q.start <= pos) p = q; else break; }
        return [p.node, Math.min(p.node.data.length, Math.max(0, pos - p.start))];
      };
      // a short line without closing punctuation (a heading, a list item) ends a sentence by itself
      const spans = []; let from = 0;
      // (a line counts as short when it stops well before the usual line width on this page)
      const lens = gr.text.split('\n').map(l => l.trim().length).filter(n => n > 0).sort((a, b) => a - b);
      const usual = lens.length ? lens[Math.floor(lens.length * 0.75)] : 0;
      gr.text.replace(/\n/g, (m, idx) => {
        const line = gr.text.slice(gr.text.lastIndexOf('\n', idx - 1) + 1, idx).trim(), next = gr.text.slice(idx + 1, idx + 3).trim();
        const nextPart = gr.parts.find(q => q.start >= idx + 1), prevPart = [...gr.parts].reverse().find(q => q.start < idx);
        const fs = q => q ? parseFloat(q.node.parentElement.style.fontSize) || 0 : 0;
        const sizeChange = fs(prevPart) && fs(nextPart) && Math.abs(fs(prevPart) - fs(nextPart)) / Math.max(fs(prevPart), fs(nextPart)) > 0.12;
        const short = line.length < (usual < 45 ? 60 : Math.min(60, usual * 0.7));
        if (line && !/[,;:\-–(]$/.test(line) && (sizeChange || (short && /^[^\p{Ll}]/u.test(next)))) { spans.push([from, idx]); from = idx + 1; }
        return m;
      });
      spans.push([from, gr.text.length]);
      const parts = [];
      for (const [f, t] of spans) for (const [a, b] of splitSentences(gr.text.slice(f, t).replace(/[\n\r]/g, ' '))) parts.push([a + f, b + f]);
      for (let [a, b] of parts) {
        while (a < b && /\s/.test(gr.text[a])) a++;
        while (b > a && /\s/.test(gr.text[b - 1])) b--;
        const t = gr.text.slice(a, b);
        if (!/[\p{L}\p{N}]/u.test(t) || /^[\s\d.)(•·\-–]+$/.test(t)) continue; // skip bare list numbers
        const r = document.createRange();
        try { r.setStart(...at(a)); const e = at(b); if (e[0] === r.startContainer && e[1] < r.startOffset) e[1] = r.startOffset; r.setEnd(...e); } catch (err) { continue; }
        out.push({ text: t.replace(/^[^\p{L}\p{N}"'(]+/u, '').replace(/\s+/g, ' '), range: r });
      }
    }
    return out;
  }
  // index of the first sentence at or after a caret / selection start
  function indexFrom(list, node, offset) {
    if (!node) return 0;
    const p = document.createRange(); p.setStart(node, offset); p.collapse(true);
    for (let i = 0; i < list.length; i++) {
      try { if (list[i].range.compareBoundaryPoints(Range.END_TO_START, p) >= 0 || list[i].range.compareBoundaryPoints(Range.END_TO_END, p) > 0) return i; } catch (e) {}
    }
    return 0;
  }

  /* ---------- highlighting ---------- */
  const canHL = !!(window.CSS && CSS.highlights && window.Highlight);
  function highlight(range, scroller) {
    if (canHL) { if (range) CSS.highlights.set('rd-read', new Highlight(range)); else CSS.highlights.delete('rd-read'); }
    if (!range || !scroller) return;
    const r = range.getBoundingClientRect(), s = scroller.getBoundingClientRect();
    if (!r.height && !r.width) return;
    if (r.top < s.top + 60 || r.bottom > s.bottom - 110) scroller.scrollBy({ top: r.top - s.top - s.height * 0.33, behavior: 'smooth' });
  }

  /* ---------- voices ---------- */
  const desk = window.quireDesktop && window.quireDesktop.tts ? window.quireDesktop.tts : null;
  let natural = [];
  const naturalReady = desk ? desk.voices().then(v => { natural = v || []; }).catch(() => { natural = []; }) : Promise.resolve();
  const sysVoices = () => (window.speechSynthesis ? speechSynthesis.getVoices() : []);
  function rankSys(v) {
    const l = (v.lang || '').toLowerCase().replace('_', '-');
    let s = l === 'en-au' ? 0 : l === 'en-gb' ? 1 : l.startsWith('en') ? 2 : 5;
    if (/natural|neural|online|google|premium|enhanced/i.test(v.name)) s -= 0.5;
    return s;
  }
  /* Google Cloud voices (online): the key is kept only on this device */
  let gvoices = [];
  const gkey = () => LS('gkey') || '';
  const ACC = { 'en-AU': 'Australian', 'en-GB': 'British', 'en-US': 'American', 'en-IN': 'Indian' };
  async function loadGoogle() {
    gvoices = [];
    const k = gkey(); if (!k) return;
    try {
      const r = await fetch('https://texttospeech.googleapis.com/v1/voices?key=' + encodeURIComponent(k));
      const j = await r.json(); if (!r.ok) throw new Error(j.error && j.error.message || r.status);
      const rank = n => /Chirp3-HD/.test(n) ? 0 : /Chirp-HD/.test(n) ? 1 : /Studio/.test(n) ? 2 : /Neural2/.test(n) ? 3 : 9;
      gvoices = (j.voices || []).filter(v => ACC[v.languageCodes[0]] && rank(v.name) < 4)
        .sort((a, b) => ['en-AU', 'en-GB', 'en-US', 'en-IN'].indexOf(a.languageCodes[0]) - ['en-AU', 'en-GB', 'en-US', 'en-IN'].indexOf(b.languageCodes[0]) || rank(a.name) - rank(b.name) || a.name.localeCompare(b.name))
        .map(v => ({ id: 'g:' + v.name, kind: 'google', lang: v.languageCodes[0], name: v.name, label: `${v.name.split('-').pop()} (${ACC[v.languageCodes[0]]}, ${v.ssmlGender === 'FEMALE' ? 'female' : v.ssmlGender === 'MALE' ? 'male' : 'voice'}${/HD|Studio/.test(v.name) ? ', HD' : ''})` }));
    } catch (e) { console.warn('google voices', e); toast('Google voices could not load: ' + e.message, 6000); }
  }
  let googleReady = loadGoogle();
  function voiceList() {
    const list = gvoices.slice();
    natural.forEach(v => list.push({ id: 'n:' + v.id, label: v.name, kind: 'natural' }));
    const sys = sysVoices().filter(v => /^en/i.test(v.lang)).sort((a, b) => rankSys(a) - rankSys(b) || a.name.localeCompare(b.name));
    const other = sysVoices().filter(v => !/^en/i.test(v.lang));
    sys.concat(other).forEach(v => list.push({ id: 's:' + v.voiceURI, label: v.name.replace(/^Microsoft |^Google /, '') + ' (' + v.lang + ')', kind: 'system', v }));
    return list;
  }
  function pickVoice() {
    const list = voiceList(), saved = LS('voice');
    return list.find(v => v.id === saved) || list[0] || null;
  }
  if (window.speechSynthesis) speechSynthesis.onvoiceschanged = () => { if (bar && bar.isConnected) fillVoices(); };

  /* ---------- engine ---------- */
  let actx = null, src = null, token = 0;
  const cache = new Map(); // natural audio prefetch: key -> Promise<{samples,sampleRate}>
  const keyOf = (t, v, r) => v + '|' + r + '|' + t;
  const audio = () => { actx = actx || new AudioContext(); if (actx.state === 'suspended') actx.resume(); return actx; };
  // monthly limit on this device, so the PC and the phone together stay inside Google's free million characters
  const month = () => new Date().toISOString().slice(0, 7);
  const usage = () => { try { const u = JSON.parse(LS('gusage') || '{}'); return u.month === month() ? u.chars : 0; } catch (e) { return 0; } };
  const limit = () => +(LS('glimit') || 450000);
  const addUsage = n => setLS('gusage', JSON.stringify({ month: month(), chars: usage() + n }));
  // cut the silence Google puts at both ends, so sentences flow on without gaps
  function trim(buf) {
    const d = buf.getChannelData(0), th = 0.004, sr = buf.sampleRate;
    let a = 0, b = d.length - 1;
    while (a < d.length && Math.abs(d[a]) < th) a++;
    while (b > a && Math.abs(d[b]) < th) b--;
    a = Math.max(0, a - Math.round(sr * 0.02)); b = Math.min(d.length - 1, b + Math.round(sr * 0.14));
    if (b - a < sr * 0.05) return buf;
    const out = audio().createBuffer(buf.numberOfChannels, b - a + 1, sr);
    for (let c = 0; c < buf.numberOfChannels; c++) out.copyToChannel(buf.getChannelData(c).subarray(a, b + 1), c);
    return out;
  }
  async function googleAudio(text, voice, rate) {
    if (usage() + text.length > limit()) throw new Error(`this device has used its ${limit().toLocaleString()} free characters for this month`);
    const body = { input: { text }, voice: { languageCode: voice.lang, name: voice.name }, audioConfig: { audioEncoding: 'MP3', speakingRate: rate } };
    let r = await fetch('https://texttospeech.googleapis.com/v1/text:synthesize?key=' + encodeURIComponent(gkey()), { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body) });
    let j = await r.json();
    if (!r.ok && /speaking_?rate|speakingRate/i.test(j.error && j.error.message || '')) { delete body.audioConfig.speakingRate; r = await fetch('https://texttospeech.googleapis.com/v1/text:synthesize?key=' + encodeURIComponent(gkey()), { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body) }); j = await r.json(); }
    if (!r.ok) throw new Error(j.error && j.error.message || 'Google voice error ' + r.status);
    addUsage(text.length);
    const bin = Uint8Array.from(atob(j.audioContent), c => c.charCodeAt(0));
    return trim(await audio().decodeAudioData(bin.buffer));
  }
  async function deskAudio(text, voice, rate) {
    const a = await desk.speak({ text, voice: voice.id.slice(2), speed: rate });
    if (!a || !a.samples || !a.samples.length) return null;
    const buf = audio().createBuffer(1, a.samples.length, a.sampleRate);
    buf.copyToChannel(a.samples instanceof Float32Array ? a.samples : new Float32Array(a.samples), 0);
    return buf;
  }
  // audio is played through one <audio> element (as a WAV file), which phones keep playing with the screen locked
  function wavUrl(buf) {
    if (!buf) return null;
    const d = buf.getChannelData(0), n = d.length, sr = buf.sampleRate, ab = new ArrayBuffer(44 + n * 2), v = new DataView(ab);
    const w = (o, str) => { for (let i = 0; i < str.length; i++) v.setUint8(o + i, str.charCodeAt(i)); };
    w(0, 'RIFF'); v.setUint32(4, 36 + n * 2, true); w(8, 'WAVE'); w(12, 'fmt '); v.setUint32(16, 16, true); v.setUint16(20, 1, true); v.setUint16(22, 1, true);
    v.setUint32(24, sr, true); v.setUint32(28, sr * 2, true); v.setUint16(32, 2, true); v.setUint16(34, 16, true); w(36, 'data'); v.setUint32(40, n * 2, true);
    for (let i = 0; i < n; i++) { const x = Math.max(-1, Math.min(1, d[i])); v.setInt16(44 + i * 2, x < 0 ? x * 0x8000 : x * 0x7fff, true); }
    return URL.createObjectURL(new Blob([ab], { type: 'audio/wav' }));
  }
  function synth(text, voice, rate) {
    const k = keyOf(text, voice.id, rate);
    if (!cache.has(k)) {
      const p = (voice.kind === 'google' ? googleAudio(text, voice, rate) : deskAudio(text, voice, rate)).then(wavUrl);
      p.catch(() => cache.delete(k)); cache.set(k, p);
      if (cache.size > 24) { const [ok, op] = cache.entries().next().value; cache.delete(ok); op.then(u => u && setTimeout(() => URL.revokeObjectURL(u), 60000)).catch(() => {}); }
    }
    return cache.get(k);
  }
  let player = null;
  const getPlayer = () => { if (!player) { player = new Audio(); player.preload = 'auto'; player.setAttribute('playsinline', ''); } return player; };
  function stopAudio() {
    token++;
    if (src) { try { src.onended = null; src.stop(); } catch (e) {} src = null; }
    if (player) { player.onended = player.onerror = null; player.pause(); }
    if (window.speechSynthesis) speechSynthesis.cancel();
  }
  // speak one sentence; resolves true when finished, false when stopped
  function speakOne(text, voice, rate) {
    const my = ++token;
    if (voice && (voice.kind === 'natural' || voice.kind === 'google')) {
      return synth(text, voice, rate).then(url => new Promise((res, rej) => {
        if (my !== token) return res(false);
        if (!url) return res(true);
        const el = getPlayer();
        el.onended = () => res(my === token);
        el.onerror = () => rej(new Error('audio could not play'));
        el.src = url;
        el.play().catch(e => { if (my === token) rej(e); else res(false); });
      })).catch(e => { console.warn('tts', e); toast((voice.kind === 'google' ? 'The Google voice failed: ' + e.message + '. ' : 'The natural voice could not read this. ') + 'Switching to another voice.', 6000); return 'fail'; });
    }
    return new Promise(res => {
      if (!window.speechSynthesis) { toast('This device has no read-aloud voices.', 4000); return res(false); }
      const u = new SpeechSynthesisUtterance(text);
      if (voice && voice.v) { u.voice = voice.v; u.lang = voice.v.lang; } else u.lang = 'en-AU';
      u.rate = rate;
      let done = false;
      const fin = ok => { if (done) return; done = true; clearInterval(kick); res(ok && my === token); };
      u.onend = () => fin(true);
      u.onerror = e => fin(e.error === 'interrupted' || e.error === 'canceled' ? false : true);
      // Chrome on desktop stops long utterances after about 15 seconds unless nudged
      const kick = setInterval(() => { if (!speechSynthesis.speaking) return; if (/Android/i.test(navigator.userAgent)) return; speechSynthesis.pause(); speechSynthesis.resume(); }, 10000);
      speechSynthesis.speak(u);
    });
  }

  /* ---------- player ---------- */
  let bar = null, sess = null;
  function fillVoices() {
    const sel = bar.querySelector('[data-rv]'), list = voiceList(), cur = pickVoice();
    sel.innerHTML = list.length ? list.map(v => `<option value="${esc(v.id)}"${cur && v.id === cur.id ? ' selected' : ''}>${esc(v.label)}</option>`).join('') : '<option value="">Default voice</option>';
  }
  function ensureBar() {
    if (bar && bar.isConnected) return bar;
    bar = document.createElement('div'); bar.className = 'rd-bar no-read'; bar.setAttribute('role', 'region'); bar.setAttribute('aria-label', 'Read aloud');
    bar.innerHTML = `<button class="ib" data-ra="prev" title="Previous sentence" aria-label="Previous sentence">${icon('prev')}</button>
      <button class="ib play" data-ra="toggle" title="Pause" aria-label="Pause">${icon('pause')}</button>
      <button class="ib" data-ra="next" title="Next sentence" aria-label="Next sentence">${icon('next')}</button>
      <select data-rr aria-label="Reading speed">${[0.75, 0.9, 1, 1.15, 1.3, 1.5, 1.75, 2].map(r => `<option value="${r}">${r}×</option>`).join('')}</select>
      <select data-rv aria-label="Voice"></select>
      <button class="ib" data-ra="voices" title="Voice settings" aria-label="Voice settings">${icon('gear')}</button>
      <span class="rd-pos" aria-live="off"></span>
      <button class="ib" data-ra="stop" title="Stop reading" aria-label="Stop reading">${icon('close')}</button>`;
    document.body.appendChild(bar);
    bar.querySelector('[data-rr]').value = LS('rate') || '1';
    fillVoices();
    bar.addEventListener('click', e => {
      const b = e.target.closest('[data-ra]'); if (!b || !sess) return;
      const a = b.dataset.ra;
      if (a === 'toggle') sess.playing ? pause() : play();
      else if (a === 'stop') stop();
      else if (a === 'next') jump(sess.i + 1);
      else if (a === 'prev') jump(sess.i - 1);
      else if (a === 'voices') voiceSettings();
    });
    bar.querySelector('[data-rr]').addEventListener('change', e => { setLS('rate', e.target.value); if (sess && sess.playing) jump(sess.i); });
    bar.querySelector('[data-rv]').addEventListener('change', e => { setLS('voice', e.target.value); if (sess && sess.playing) jump(sess.i); });
    return bar;
  }
  function setPlayIcon() {
    if (!bar) return;
    const b = bar.querySelector('[data-ra=toggle]');
    b.innerHTML = icon(sess && sess.playing ? 'pause' : 'play');
    b.title = b.ariaLabel = sess && sess.playing ? 'Pause' : 'Read';
    if (sess) bar.querySelector('.rd-pos').textContent = sess.label ? sess.label() : '';
  }
  const rate = () => +(bar && bar.querySelector('[data-rr]').value) || 1;
  const voice = () => { const id = bar && bar.querySelector('[data-rv]').value; return voiceList().find(v => v.id === id) || pickVoice(); };

  async function loop() {
    const s = sess;
    while (s === sess && s.playing) {
      const cur = await s.source.at(s.i);
      if (s !== sess || !s.playing) return;
      if (!cur) { stop(); toast('Finished reading'); return; }
      highlight(cur.range, s.source.scroller);
      setPlayIcon();
      const v = voice(), r = rate();
      if (v && v.kind !== 'system') [1, 2, 3, 4].forEach(d => s.source.at(s.i + d).then(n => { if (n && s === sess) synth(n.text, v, r).catch(() => {}); }).catch(() => {}));
      let ok = await speakOne(cur.text, v, r);
      if (ok === 'fail') { const sys = voiceList().find(x => x.kind !== v.kind); if (sys) { bar.querySelector('[data-rv]').value = sys.id; setLS('voice', sys.id); continue; } stop(); return; }
      if (!ok || s !== sess || !s.playing) return;
      s.i++;
    }
  }
  const msState = st => { try { if ('mediaSession' in navigator) navigator.mediaSession.playbackState = st; } catch (e) {} };
  function play() { if (!sess) return; sess.playing = true; msState('playing'); setPlayIcon(); loop(); }
  function pause() { if (!sess) return; sess.playing = false; stopAudio(); msState('paused'); setPlayIcon(); }
  function jump(i) { if (!sess) return; stopAudio(); sess.i = Math.max(0, i); sess.playing = true; setPlayIcon(); loop(); }
  function stop() {
    stopAudio(); highlight(null); msState('none');
    if (sess && sess.onStop) sess.onStop();
    sess = null; if (bar) { bar.remove(); bar = null; }
  }
  // source: { at(i) -> Promise<{text, range}|null>, start: index, scroller, owner, label() }
  async function start(source) {
    stop();
    await naturalReady; await googleReady;
    audio(); // start sound on this tap (phones need it)
    try { const el = getPlayer(); el.src = 'data:audio/wav;base64,UklGRl4RAABXQVZFZm10IBAAAAABAAEAIlYAAESsAAACABAAZGF0YToRAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA='; el.play().catch(() => {}); } catch (e) {}
    if ('mediaSession' in navigator) {
      try {
        navigator.mediaSession.metadata = new MediaMetadata({ title: (source.owner && source.owner.name) || 'Document', artist: 'ROSEdocs read aloud', artwork: [{ src: 'icons/icon-192.png', sizes: '192x192', type: 'image/png' }, { src: 'icons/icon-512.png', sizes: '512x512', type: 'image/png' }] });
        const h = { play: () => play(), pause: () => pause(), stop: () => stop(), nexttrack: () => sess && jump(sess.i + 1), previoustrack: () => sess && jump(sess.i - 1) };
        for (const [a, f] of Object.entries(h)) { try { navigator.mediaSession.setActionHandler(a, f); } catch (e) {} }
      } catch (e) {}
    }
    sess = { source, i: source.start || 0, playing: true, owner: source.owner, label: source.label };
    ensureBar(); setPlayIcon();
    // unlock audio on this click (phones need a user tap before sound plays)
    if (window.speechSynthesis && /Android|iPhone|iPad/i.test(navigator.userAgent)) { try { speechSynthesis.cancel(); } catch (e) {} }
    loop();
  }
  const activeFor = owner => !!(sess && sess.owner === owner);

  // helper for documents where every sentence is known up front
  function fromList(list, startIdx, scroller, owner) {
    return { at: i => Promise.resolve(list[i] || null), start: startIdx, scroller, owner, label: () => sess ? `${Math.min(sess.i + 1, list.length)} / ${list.length}` : '' };
  }

  async function voiceSettings() {
    const was = sess && sess.playing; if (was) pause();
    const v = await Q.dialog({ title: 'Voice settings', ok: 'Save', body: `<p>For the most natural voices, ROSEdocs can use Google's online voices, including Australian ones. Paste a Google Cloud Text-to-Speech API key below. It is stored only on this device. Leave it empty to use the voices built into this device.</p><label>Google API key</label><input type="text" name="k" autocomplete="off" spellcheck="false" placeholder="AIza…" value="${esc(gkey())}"><label>Monthly limit for this device (characters)</label><input type="number" name="l" min="0" max="1000000" step="10000" value="${limit()}"><p style="color:var(--mute);font-size:13px">Used this month on this device: ${usage().toLocaleString()} characters. Google's HD voices are free for 1,000,000 characters a month across all your devices, so keep the PC and phone limits added together under that. When a device reaches its limit, it switches to its own voices until next month.</p>` });
    if (v) {
      setLS('gkey', (v.k || '').trim()); cache.clear();
      if (v.l !== '' && !isNaN(+v.l)) setLS('glimit', String(Math.max(0, Math.min(1000000, Math.round(+v.l)))));
      googleReady = loadGoogle(); await googleReady;
      if (gvoices.length) { setLS('voice', (gvoices.find(x => x.lang === 'en-AU') || gvoices[0]).id); toast(`${gvoices.length} Google voices ready`); }
      if (bar) fillVoices();
    }
    if (was) play();
  }

  addEventListener('keydown', e => { if (e.key === 'Escape' && sess && !document.querySelector('#dlgBack:not([hidden])')) stop(); });
  return { sentencesIn, indexFrom, start, stop, pause, play, fromList, activeFor, get session() { return sess; } };
})();
