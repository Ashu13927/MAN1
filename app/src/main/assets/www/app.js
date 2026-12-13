(() => {
  'use strict';
  const $ = s => document.querySelector(s);

  /* ---------- helpers ---------- */
  const imgCache = new Map();
  function loadImg(src) {
    if (!imgCache.has(src)) imgCache.set(src, new Promise((res, rej) => {
      const i = new Image(); i.onload = () => res(i); i.onerror = rej; i.src = src;
    }));
    return imgCache.get(src);
  }
  const mctx = document.createElement('canvas').getContext('2d');
  Core.setDeps({
    measure: (t, px, bold) => { mctx.font = `${bold ? '700 ' : '400 '}${px}px ${Core.FONT}`; return mctx.measureText(t).width; },
    JSZip: window.JSZip, PptxGenJS: window.PptxGenJS, DOMParser: window.DOMParser
  });

  let toastTimer = null;
  function toast(msg, ms) {
    const t = $('#toast'); t.textContent = msg; t.classList.remove('hidden');
    clearTimeout(toastTimer); toastTimer = setTimeout(() => t.classList.add('hidden'), ms || 3200);
  }
  function busy(on, text) { $('#busy').classList.toggle('hidden', !on); if (text) $('#busyText').textContent = text; }
  const tick = () => new Promise(r => setTimeout(r, 0));
  function safeName(s) { return (s || 'notes').replace(/[\\/:*?"<>|]+/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 80) || 'notes'; }

  /* ---------- storage (IndexedDB, works offline) ---------- */
  const DB = {
    _db: null,
    open() {
      if (this._db) return Promise.resolve(this._db);
      return new Promise((res, rej) => {
        const r = indexedDB.open('notesdeck', 1);
        r.onupgradeneeded = () => { r.result.createObjectStore('decks', { keyPath: 'id' }); r.result.createObjectStore('meta', { keyPath: 'id' }); };
        r.onsuccess = () => { this._db = r.result; res(r.result); };
        r.onerror = () => rej(r.error);
      });
    },
    async tx(stores, mode, fn) {
      const db = await this.open();
      return new Promise((res, rej) => {
        const t = db.transaction(stores, mode); let out;
        t.oncomplete = () => res(out); t.onerror = () => rej(t.error); t.onabort = () => rej(t.error);
        out = fn(t);
      });
    },
    async put(d) {
      const meta = { id: d.id, title: d.title, updated: d.updated, pages: d.slides.length };
      await this.tx(['decks', 'meta'], 'readwrite', t => { t.objectStore('decks').put(d); t.objectStore('meta').put(meta); });
    },
    async get(id) {
      const db = await this.open();
      return new Promise((res, rej) => { const r = db.transaction('decks').objectStore('decks').get(id); r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error); });
    },
    async list() {
      const db = await this.open();
      return new Promise((res, rej) => { const r = db.transaction('meta').objectStore('meta').getAll(); r.onsuccess = () => res(r.result.sort((a, b) => b.updated - a.updated)); r.onerror = () => rej(r.error); });
    },
    async del(id) { await this.tx(['decks', 'meta'], 'readwrite', t => { t.objectStore('decks').delete(id); t.objectStore('meta').delete(id); }); }
  };

  /* ---------- state ---------- */
  let deck = null, cur = 0, saveTimer = null, reflowTimer = null, drawTimer = null, lastField = 'body';

  function dirty() {
    deck.updated = Date.now();
    clearTimeout(saveTimer); saveTimer = setTimeout(saveNow, 500);
  }
  async function saveNow() {
    clearTimeout(saveTimer); saveTimer = null;
    if (!deck) return;
    try { await DB.put(deck); } catch (e) { toast('Could not save (storage full?)'); }
  }

  /* ---------- screens ---------- */
  function show(id) {
    $('#home').classList.toggle('hidden', id !== 'home');
    $('#editor').classList.toggle('hidden', id !== 'editor');
    window.scrollTo(0, 0);
  }

  async function showHome() {
    flushPending(); await saveNow(); stopMic(); closeSheet();
    deck = null; show('home');
    const list = await DB.list(), ul = $('#deckList'); ul.innerHTML = '';
    $('#emptyHint').classList.toggle('hidden', list.length > 0);
    list.forEach(m => {
      const li = document.createElement('li'); li.className = 'deckitem';
      const meta = document.createElement('div'); meta.className = 'meta';
      const n = document.createElement('div'); n.className = 'name'; n.textContent = m.title || 'Untitled notes';
      const s = document.createElement('div'); s.className = 'sub';
      s.textContent = `${m.pages} page${m.pages === 1 ? '' : 's'} · ${new Date(m.updated).toLocaleDateString(undefined, { day: 'numeric', month: 'short', year: 'numeric' })}`;
      meta.append(n, s); meta.onclick = () => openDeck(m.id);
      const del = document.createElement('button'); del.className = 'icon danger'; del.textContent = '🗑'; del.setAttribute('aria-label', 'Delete ' + m.title);
      del.onclick = async () => { if (confirm(`Delete "${m.title}"? This cannot be undone.`)) { await DB.del(m.id); showHome(); } };
      li.append(meta, del); ul.append(li);
    });
  }

  async function openDeck(idOrDeck) {
    deck = typeof idOrDeck === 'string' ? await DB.get(idOrDeck) : idOrDeck;
    if (!deck) { toast('Could not open these notes'); return showHome(); }
    cur = 0; show('editor'); loadFields(); syncSettings(); refreshView();
  }

  /* ---------- editor view ---------- */
  const S = () => deck.slides[cur];

  function loadFields() {
    $('#deckTitle').value = deck.title;
    $('#slideTitle').value = S().title;
    $('#slideBody').value = S().body;
  }
  function syncSettings() {
    $('#setTheme').value = deck.theme; $('#setSize').value = deck.bodyPt; $('#sizeVal').textContent = deck.bodyPt;
    $('#setBullets').checked = deck.bullets;
  }
  function refreshView(immediateDraw) {
    $('#pageLabel').textContent = `Page ${cur + 1} of ${deck.slides.length}`;
    $('#btnPrev').disabled = cur === 0; $('#btnNext').disabled = cur >= deck.slides.length - 1;
    $('#btnPrev').style.opacity = cur === 0 ? .4 : 1; $('#btnNext').style.opacity = cur >= deck.slides.length - 1 ? .4 : 1;
    updateMeter(); renderThumbs();
    if (immediateDraw) drawPreview(); else { clearTimeout(drawTimer); drawTimer = setTimeout(drawPreview, 100); }
  }
  function drawPreview() {
    if (!deck) return;
    Core.renderSlide(deck, S(), cur, deck.slides.length, $('#preview'), 1.5, loadImg);
  }
  function updateMeter() {
    const p = Core.usage(deck, S()), f = $('#meterFill');
    f.style.width = Math.min(100, p) + '%';
    f.className = p > 100 ? 'full' : p >= 85 ? 'warn' : '';
    const nImg = S().images.length;
    $('#meterText').textContent = S().body.trim()
      ? (p > 100 ? 'Page is full — extra text will move to the next page' : `Page ${p}% full`) + (nImg > Core.MAX_IMG ? ' · extra images will move on' : '')
      : (nImg ? 'Image page' : 'Empty page');
  }
  function renderThumbs() {
    const box = $('#thumbs'); box.innerHTML = '';
    S().images.forEach((im, i) => {
      const d = document.createElement('div'); d.className = 'thumb';
      const img = document.createElement('img'); img.src = im.d; img.alt = 'Image ' + (i + 1);
      const b = document.createElement('button'); b.textContent = '✕'; b.setAttribute('aria-label', 'Remove image');
      b.onclick = () => { S().images.splice(i, 1); dirty(); refreshView(true); };
      d.append(img, b); box.append(d);
    });
  }

  function goto(i) {
    flushPending();
    cur = Math.max(0, Math.min(deck.slides.length - 1, i));
    loadFields(); refreshView(true); window.scrollTo(0, 0);
  }

  /* ---------- auto pagination ---------- */
  function flushPending() { if (reflowTimer) { clearTimeout(reflowTimer); reflowTimer = null; runReflow(); } }

  function runReflow(noFollow) {
    reflowTimer = null;
    if (!deck) return;
    const ta = $('#slideBody');
    const focused = !noFollow && document.activeElement === ta;
    const r = Core.reflow(deck, cur, focused ? ta.selectionStart : undefined);
    if (r.moves) {
      if (focused && r.caretPage !== cur) {     // the caret's text moved on: follow it so typing continues
        cur = r.caretPage; loadFields();
        ta.focus(); ta.setSelectionRange(r.caretPos, r.caretPos);
        toast(`Page full — continuing on page ${cur + 1}`);
      } else {
        const keepPos = ta.selectionStart;
        ta.value = S().body;
        if (focused) { const p = Math.min(keepPos, ta.value.length); ta.setSelectionRange(p, p); }
        toast(`Page was full — extra text moved to page ${cur + 2}`);
      }
    }
    refreshView(true); dirty();
  }
  function scheduleReflow(ms) { clearTimeout(reflowTimer); reflowTimer = setTimeout(runReflow, ms == null ? 700 : ms); }

  /* ---------- editing events ---------- */
  $('#deckTitle').addEventListener('input', e => { deck.title = e.target.value; dirty(); });
  $('#slideTitle').addEventListener('input', e => { S().title = e.target.value; dirty(); refreshView(); });
  $('#slideTitle').addEventListener('focus', () => { lastField = 'title'; });
  $('#slideBody').addEventListener('focus', () => { lastField = 'body'; });
  $('#slideBody').addEventListener('input', e => { S().body = e.target.value; dirty(); refreshView(); scheduleReflow(); });
  $('#slideBody').addEventListener('blur', () => flushPending());

  $('#btnPrev').onclick = () => goto(cur - 1);
  $('#btnNext').onclick = () => goto(cur + 1);

  function addPage() {
    flushPending();
    deck.slides.splice(cur + 1, 0, Core.newSlide()); cur++;
    loadFields(); refreshView(true); dirty(); $('#slideBody').focus();
  }
  $('#btnAddPage').onclick = addPage;
  $('#btnDup').onclick = () => {
    flushPending();
    const c = JSON.parse(JSON.stringify(S())); c.id = Core.newSlide().id; c.cont = false;
    deck.slides.splice(cur + 1, 0, c); cur++; loadFields(); refreshView(true); dirty(); toast('Page duplicated');
  };
  $('#btnUp').onclick = () => { if (cur > 0) { flushPending(); const t = deck.slides.splice(cur, 1)[0]; deck.slides.splice(--cur, 0, t); refreshView(true); dirty(); } };
  $('#btnDown').onclick = () => { if (cur < deck.slides.length - 1) { flushPending(); const t = deck.slides.splice(cur, 1)[0]; deck.slides.splice(++cur, 0, t); refreshView(true); dirty(); } };
  $('#btnDel').onclick = () => {
    flushPending();
    if (!Core.isEmpty(S()) && !confirm('Delete this page?')) return;
    if (deck.slides.length === 1) deck.slides[0] = Core.newSlide();
    else { deck.slides.splice(cur, 1); cur = Math.min(cur, deck.slides.length - 1); }
    loadFields(); refreshView(true); dirty();
  };

  /* look & layout */
  function reflowAllAndRefresh(msg) {
    flushPending();
    const before = deck.slides.length;
    Core.tidy(deck); Core.reflowAll(deck);
    cur = Math.min(cur, deck.slides.length - 1); loadFields(); refreshView(true); dirty();
    const after = deck.slides.length;
    toast(msg || (after === before ? 'Pages re-flowed' : `Pages re-flowed: ${before} → ${after}`));
  }
  $('#btnTidy').onclick = () => reflowAllAndRefresh();
  $('#setTheme').onchange = e => { deck.theme = e.target.value; dirty(); refreshView(true); };
  $('#setSize').oninput = e => { $('#sizeVal').textContent = e.target.value; };
  $('#setSize').onchange = e => { deck.bodyPt = +e.target.value; reflowAllAndRefresh(); };
  $('#setBullets').onchange = e => { deck.bullets = e.target.checked; reflowAllAndRefresh(); };

  /* pages sheet */
  function openSheet(title, node) {
    $('#sheetTitle').textContent = title; const b = $('#sheetBody'); b.innerHTML = ''; b.append(node);
    $('#sheet').classList.remove('hidden'); $('#sheetBack').classList.remove('hidden');
  }
  function closeSheet() { $('#sheet').classList.add('hidden'); $('#sheetBack').classList.add('hidden'); }
  $('#sheetBack').onclick = closeSheet;
  $('#btnPages').onclick = () => {
    flushPending();
    const wrap = document.createElement('div');
    deck.slides.forEach((s, i) => {
      const b = document.createElement('button'); b.className = 'pageitem' + (i === cur ? ' current' : '');
      const n = document.createElement('span'); n.className = 'num'; n.textContent = i + 1;
      const t = document.createElement('span'); t.className = 't';
      t.textContent = s.title.trim() || s.body.trim().split('\n')[0] || (s.images.length ? '(image page)' : '(empty page)');
      b.append(n, t); b.onclick = () => { closeSheet(); goto(i); }; wrap.append(b);
    });
    openSheet(`${deck.slides.length} page${deck.slides.length === 1 ? '' : 's'}`, wrap);
  };

  /* ---------- images ---------- */
  async function fileToImage(file) {
    const url = URL.createObjectURL(file);
    try {
      const img = await loadImg(url);
      const max = 1600, k = Math.min(1, max / Math.max(img.naturalWidth, img.naturalHeight));
      const w = Math.round(img.naturalWidth * k), h = Math.round(img.naturalHeight * k);
      const c = document.createElement('canvas'); c.width = w; c.height = h;
      const x = c.getContext('2d'); const png = file.type === 'image/png';
      if (!png) { x.fillStyle = '#fff'; x.fillRect(0, 0, w, h); }
      x.drawImage(img, 0, 0, w, h);
      return { d: c.toDataURL(png ? 'image/png' : 'image/jpeg', 0.86), w, h };
    } finally { URL.revokeObjectURL(url); }
  }
  async function addImages(files) {
    if (!files.length) return;
    busy(true, 'Adding image…');
    try {
      for (const f of files) S().images.push(await fileToImage(f));
      dirty(); refreshView(true); runReflow(true);     // stay on this page; text that no longer fits moves on
    } catch (e) { toast('Could not read that image'); }
    busy(false);
  }
  $('#btnAddImg').onclick = () => $('#fileImage').click();
  $('#btnCam').onclick = () => $('#fileCamera').click();
  $('#fileImage').onchange = e => { const f = [...e.target.files]; e.target.value = ''; addImages(f); };
  $('#fileCamera').onchange = e => { const f = [...e.target.files]; e.target.value = ''; addImages(f); };

  /* ---------- voice dictation ---------- */
  let rec = null, listening = false;
  function setMicUI(on) { const b = $('#btnMic'); b.classList.toggle('on', on); b.textContent = on ? '■ Stop' : '🎤 Voice'; if (!on) $('#liveText').textContent = ''; }
  function stopMic() { listening = false; if (rec) { try { rec.stop(); } catch (e) { /* ignore */ } } setMicUI(false); }

  function insertText(txt) {
    if (lastField === 'title') {
      const el = $('#slideTitle'); el.value = (el.value ? el.value.replace(/\s+$/, '') + ' ' : '') + txt;
      S().title = el.value; dirty(); refreshView(); return;
    }
    const el = $('#slideBody'); let v = el.value;
    if (v && !/[\s\n]$/.test(v)) v += ' ';
    el.value = v + txt; S().body = el.value;
    const wasFocus = document.activeElement === el;
    dirty(); refreshView();
    // run pagination right away so dictation flows onto new pages hands-free
    const pos = el.value.length;
    const r = Core.reflow(deck, cur, pos);
    if (r.moves) {
      cur = r.caretPage; loadFields(); toast(`Page full — continuing on page ${cur + 1}`);
      const t = $('#slideBody'); t.setSelectionRange(r.caretPos, r.caretPos);
      refreshView(true); dirty();
    } else if (wasFocus) el.setSelectionRange(pos, pos);
  }
  function handleSpoken(t) {
    const s = t.trim(); if (!s) return;
    const n = s.toLowerCase().replace(/[.!?,]+$/, '');
    if (n === 'new page' || n === 'next page') { addPage(); lastField = 'body'; toast('New page'); }
    else if (n === 'new line' || n === 'next line') { const el = $('#slideBody'); el.value += '\n'; S().body = el.value; dirty(); refreshView(); }
    else insertText(s);
  }
  function toggleMic() {
    if (listening) { stopMic(); return; }
    const SR = window.SpeechRecognition || window.webkitSpeechRecognition;
    if (!SR) {
      toast('Built-in voice is not available here. Tap the text box and use your keyboard\'s 🎤 key instead.', 5000);
      $('#slideBody').focus(); return;
    }
    rec = new SR(); rec.lang = $('#micLang').value; rec.continuous = true; rec.interimResults = true;
    rec.onresult = ev => {
      let interim = '';
      for (let i = ev.resultIndex; i < ev.results.length; i++) {
        const r = ev.results[i];
        if (r.isFinal) handleSpoken(r[0].transcript); else interim += r[0].transcript;
      }
      $('#liveText').textContent = interim ? '… ' + interim : '';
    };
    rec.onerror = ev => {
      if (ev.error === 'no-speech' || ev.error === 'aborted') return;
      const msg = { 'not-allowed': 'Microphone permission was denied.', 'service-not-allowed': 'Voice service is blocked on this device.',
        'network': 'Built-in voice needs internet. Use the 🎤 key on your keyboard for offline voice typing.',
        'audio-capture': 'No microphone found.', 'language-not-supported': 'That language is not supported for voice.' }[ev.error] || 'Voice error: ' + ev.error;
      toast(msg, 5500); stopMic();
    };
    rec.onend = () => { if (listening) { try { rec.start(); } catch (e) { stopMic(); } } else setMicUI(false); };
    listening = true;
    try { rec.start(); setMicUI(true); } catch (e) { stopMic(); toast('Could not start the microphone'); }
  }
  $('#btnMic').onclick = toggleMic;
  $('#micLang').onchange = () => { if (listening) { stopMic(); toggleMic(); } };

  /* ---------- import / new ---------- */
  $('#btnNew').onclick = async () => { const d = Core.newDeck(); await DB.put(d); openDeck(d); };
  $('#btnImport').onclick = () => $('#fileImport').click();
  $('#fileImport').onchange = async e => {
    const f = e.target.files[0]; e.target.value = ''; if (!f) return;
    if (!/\.pptx$/i.test(f.name)) {
      toast(/\.ppt$/i.test(f.name) ? 'Old .ppt files are not supported. Open it in PowerPoint or Google Slides and save as .pptx first.' : 'Please choose a .pptx file.', 6000);
      return;
    }
    busy(true, 'Reading your slides…');
    try {
      const d = await Core.importPptx(await f.arrayBuffer(), { getImageSize: async src => { const i = await loadImg(src); return { w: i.naturalWidth, h: i.naturalHeight }; } });
      d.title = f.name.replace(/\.pptx$/i, '');
      await DB.put(d); busy(false); openDeck(d);
      toast(`Imported ${d.slides.length} page${d.slides.length === 1 ? '' : 's'}`);
    } catch (err) { busy(false); toast('Could not read this file: ' + (err.message || err), 6000); }
  };
  $('#btnBack').onclick = showHome;

  /* ---------- export ---------- */
  const IN_APK = /NotesDeckApp/.test(navigator.userAgent) && window.AndroidBridge;
  function download(blob, name) {
    if (IN_APK) {                                   // Android app: hand the file to native code (saves to Downloads)
      const fr = new FileReader();
      const mime = /\.pptx$/i.test(name) ? 'application/vnd.openxmlformats-officedocument.presentationml.presentation' : (/\.pdf$/i.test(name) ? 'application/pdf' : (blob.type || 'application/octet-stream'));
      fr.onloadend = () => { try { window.AndroidBridge.saveFile(name, mime, String(fr.result).split(',')[1]); } catch (e) { toast('Could not save file: ' + e.message, 6000); } };
      fr.readAsDataURL(blob); return;
    }
    const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name;
    document.body.append(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 60000);
  }
  async function makePptx() { return Core.exportPptx(deck, 'blob'); }
  async function makePdf() {
    const { jsPDF } = window.jspdf, n = deck.slides.length;
    const pdf = new jsPDF({ orientation: 'landscape', unit: 'in', format: [Core.SW, Core.SH], compress: true });
    const cv = document.createElement('canvas');
    for (let i = 0; i < n; i++) {
      $('#busyText').textContent = `Making PDF… page ${i + 1} of ${n}`; await tick();
      await Core.renderSlide(deck, deck.slides[i], i, n, cv, 1.4, loadImg);
      if (i > 0) pdf.addPage([Core.SW, Core.SH], 'landscape');
      pdf.addImage(cv.toDataURL('image/jpeg', 0.9), 'JPEG', 0, 0, Core.SW, Core.SH);
    }
    return pdf.output('blob');
  }
  async function doExport(kind) {
    flushPending(); await saveNow(); closeSheet();
    busy(true, kind === 'pdf' ? 'Making PDF…' : 'Making PowerPoint…'); await tick();
    try {
      const base = safeName(deck.title);
      if (kind === 'pptx') download(await makePptx(), base + '.pptx');
      else if (kind === 'pdf') download(await makePdf(), base + '.pdf');
      else if (kind === 'share') {
        const pp = new File([await makePptx()], base + '.pptx', { type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' });
        const pd = new File([await makePdf()], base + '.pdf', { type: 'application/pdf' });
        busy(false);
        await navigator.share({ files: [pp, pd], title: deck.title });
      }
      busy(false); if (kind !== 'share') toast('Saved to your Downloads');
    } catch (err) { busy(false); if (err && err.name !== 'AbortError') toast('Export failed: ' + (err.message || err), 6000); }
  }
  $('#btnExport').onclick = () => {
    flushPending();
    const wrap = document.createElement('div');
    const mk = (label, sub, kind) => { const b = document.createElement('button'); b.className = 'opt'; b.innerHTML = `${label}<small>${sub}</small>`; b.onclick = () => doExport(kind); wrap.append(b); };
    mk('Download PowerPoint (.pptx)', `${deck.slides.length} page(s), fully editable`, 'pptx');
    mk('Download PDF', 'Looks exactly like the preview, any language', 'pdf');
    if (navigator.canShare && navigator.canShare({ files: [new File(['x'], 'x.pdf', { type: 'application/pdf' })] })) mk('Share both…', 'WhatsApp, email, Drive…', 'share');
    openSheet('Export notes', wrap);
  };

  /* ---------- install / offline status / lifecycle ---------- */
  let installEvt = null;
  window.addEventListener('beforeinstallprompt', e => { e.preventDefault(); installEvt = e; $('#btnInstall').classList.remove('hidden'); });
  $('#btnInstall').onclick = async () => { if (!installEvt) return; installEvt.prompt(); await installEvt.userChoice; installEvt = null; $('#btnInstall').classList.add('hidden'); };
  window.addEventListener('appinstalled', () => $('#btnInstall').classList.add('hidden'));

  function offlineBadge(ready) { const p = $('#offlineState'); p.textContent = ready ? 'Works offline ✓' : (navigator.onLine ? 'Preparing offline…' : 'Offline'); p.classList.toggle('ok', !!ready); }
  if (IN_APK) { const p = $('#offlineState'); p.textContent = 'Android app ✓'; p.classList.add('ok'); }
  else if ('serviceWorker' in navigator) {
    navigator.serviceWorker.register('sw.js').then(() => navigator.serviceWorker.ready).then(() => offlineBadge(true)).catch(() => offlineBadge(false));
  } else offlineBadge(false);

  document.addEventListener('visibilitychange', () => { if (document.hidden) { flushPending(); saveNow(); } });
  window.addEventListener('pagehide', () => { flushPending(); saveNow(); });
  window.addEventListener('resize', () => { if (deck) drawPreview(); });

  showHome();
})();
