/* NotesDeck core: data model, layout, auto-pagination, PPTX import/export, slide rendering.
   Works in the browser and in Node (dependencies are injected with Core.setDeps). */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.Core = factory();
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  const SW = 13.333, SH = 7.5;      // slide size in inches (16:9)
  const REF = 100;                  // layout units: pixels per inch
  const MAX_IMG = 3;                // images per page before they flow to the next page
  const FONT = 'system-ui, "Noto Sans", "Noto Sans Devanagari", "Noto Sans Gujarati", Roboto, "Segoe UI", Arial, sans-serif';

  const THEMES = {
    clean: { name: 'Clean',  bg: 'FFFFFF', title: '1B2A41', text: '2B2B2B', accent: '2F6FED', muted: '8A94A6' },
    dark:  { name: 'Dark',   bg: '14181F', title: 'F2F4F8', text: 'D9DEE7', accent: '5B9DFF', muted: '7F8A9C' },
    warm:  { name: 'Warm',   bg: 'FBF6EE', title: '5A2E1B', text: '3A2A22', accent: 'D9622B', muted: '9C8878' }
  };

  const deps = {};
  function setDeps(d) { Object.assign(deps, d); }
  function measure(t, px, bold) {
    return deps.measure ? deps.measure(t, px, !!bold) : t.length * px * 0.52;
  }

  /* ---------- model ---------- */
  function uid() { return Math.random().toString(36).slice(2, 10) + Date.now().toString(36).slice(-4); }
  function newSlide(o) { return Object.assign({ id: uid(), title: '', body: '', images: [], cont: false }, o || {}); }
  function newDeck(title) {
    return { id: uid(), title: title || 'Untitled notes', created: Date.now(), updated: Date.now(),
      theme: 'clean', bodyPt: 22, bullets: true, slides: [newSlide()] };
  }
  function isEmpty(s) { return !s.body.trim() && !s.images.length && !s.title.trim(); }
  function contTitle(t) {
    t = (t || '').replace(/\s*\(cont\.\)$/i, '').trim();
    return t ? t + ' (cont.)' : '';
  }

  /* ---------- layout (all numbers in inches) ---------- */
  function geom(slide) {
    const hasText = (slide.body || '').trim().length > 0;
    const hasImg = slide.images.length > 0;
    const title = { x: 0.7, y: 0.45, w: 11.9, h: 1.0 };
    const body = { x: 0.7, y: 1.65, w: 11.9, h: 5.2 };
    let img = null;
    if (hasImg) {
      if (hasText) { body.w = 7.0; img = { x: 8.0, y: 1.65, w: 4.65, h: 5.2 }; }
      else img = { x: 0.7, y: 1.65, w: 11.9, h: 5.2 };
    }
    return { title, body, img };
  }

  function imageRects(slide) {
    const g = geom(slide);
    if (!g.img) return [];
    const n = slide.images.length, gap = 0.15;
    const cellH = (g.img.h - gap * (n - 1)) / n, cellW = g.img.w;
    return slide.images.map((im, i) => {
      const ar = (im.w && im.h) ? im.w / im.h : 4 / 3;
      let w = cellW, h = w / ar;
      if (h > cellH) { h = cellH; w = h * ar; }
      return { x: g.img.x + (cellW - w) / 2, y: g.img.y + i * (cellH + gap) + (cellH - h) / 2, w, h };
    });
  }

  // Wrap one paragraph into lines. nj = this line continues a split word (join without a space).
  function wrapPara(text, maxW, px, bold) {
    const out = [];
    if (text === '') return [{ t: '', nj: false }];
    const words = text.split(' ');
    let cur = '', curNj = false;
    for (const w of words) {
      const test = cur === '' ? w : cur + ' ' + w;
      if (measure(test, px, bold) <= maxW) { cur = test; continue; }
      if (cur !== '') { out.push({ t: cur, nj: curNj }); cur = ''; curNj = false; }
      if (measure(w, px, bold) <= maxW) { cur = w; continue; }
      let chunk = '', first = true;               // a single very long word: split by characters
      for (const ch of Array.from(w)) {
        if (chunk === '' || measure(chunk + ch, px, bold) <= maxW) chunk += ch;
        else { out.push({ t: chunk, nj: !first }); first = false; chunk = ch; }
      }
      cur = chunk; curNj = !first;
    }
    if (cur !== '' || out.length === 0) out.push({ t: cur, nj: curNj });
    return out;
  }

  function bodyLines(deck, slide) {
    const g = geom(slide);
    const px = deck.bodyPt / 72 * REF;
    const indent = deck.bullets ? 0.35 * REF : 0;
    const maxW = (g.body.w * REF - indent) * 0.95;      // safety margin: PowerPoint wraps slightly differently
    const lines = [];
    (slide.body || '').split('\n').forEach((p, pi) => {
      wrapPara(p, maxW, px).forEach((l, li) => lines.push({ t: l.t, nj: l.nj, pi, first: li === 0 }));
    });
    return { lines, px, g };
  }

  function fitCount(lines, px, H) {
    const lh = px * 1.3, gap = px * 0.35;
    let y = 0, k = 0;
    for (let i = 0; i < lines.length; i++) {
      const add = (i > 0 && lines[i].first) ? gap : 0;
      if (y + add + lh > H + 0.5) break;
      y += add + lh; k = i + 1;
    }
    return k;
  }
  function usedHeight(lines, px) {
    const lh = px * 1.3, gap = px * 0.35;
    let y = 0;
    lines.forEach((l, i) => { y += (i > 0 && l.first ? gap : 0) + lh; });
    return y;
  }
  function usage(deck, slide) {
    if (!slide.body.trim()) return 0;
    const { lines, px, g } = bodyLines(deck, slide);
    return Math.round(usedHeight(lines, px) / (g.body.h * REF) * 100);
  }

  function joinLines(ls) {
    const paras = []; let curPi = -1;
    for (const l of ls) {
      if (l.pi !== curPi) { paras.push(l.t); curPi = l.pi; }
      else paras[paras.length - 1] += (l.nj ? '' : ' ') + l.t;
    }
    return paras.join('\n');
  }

  function splitBody(deck, slide) {
    const { lines, px, g } = bodyLines(deck, slide);
    const k = fitCount(lines, px, g.body.h * REF);
    if (lines.length === 0 || k >= lines.length) return { keep: slide.body, over: null };
    const kk = Math.max(1, k);
    const fl = lines[kk];                                   // first line that moves to the next page
    const joiner = fl.first ? '\n' : (fl.nj ? '' : ' ');   // how the two halves were joined originally
    return { keep: joinLines(lines.slice(0, kk)), over: joinLines(lines.slice(kk)), joiner };
  }

  /* Auto-pagination: text (and extra images) that do not fit on page idx flow onto the next page.
     If the next page is empty, or is a continuation of this page, it is used; otherwise a new
     continuation page is created. Returns { moves, firstOverLen }. */
  function reflow(deck, idx, caretPos) {
    // caretPos (optional): caret offset inside page idx's text. It is followed through the flow,
    // so the result tells the app which page and offset the caret ends up at.
    let i = idx, moves = 0, firstOverLen = 0;
    const cp = (typeof caretPos === 'number') ? { i: idx, pos: caretPos } : null;
    while (i < deck.slides.length && moves < 500) {
      const s = deck.slides[i];
      const sp = splitBody(deck, s);
      const overImgs = s.images.length > MAX_IMG ? s.images.splice(MAX_IMG) : [];
      if (sp.over == null && !overImgs.length) break;
      const over = sp.over == null ? '' : sp.over.replace(/^\n+/, '');
      if (sp.over != null) {
        s.body = sp.keep.replace(/\n+$/, '');
        if (cp && cp.i === i && cp.pos > s.body.length) {
          cp.i = i + 1; cp.pos = Math.min(over.length, Math.max(0, cp.pos - s.body.length - 1));
        }
      }
      let next = deck.slides[i + 1];
      if (!next || !(isEmpty(next) || next.cont)) {
        next = newSlide({ title: contTitle(s.title), cont: true });
        deck.slides.splice(i + 1, 0, next);
      } else if (isEmpty(next)) {
        next.cont = true; next.title = contTitle(s.title);
      }
      if (over) { next.body = over + (next.body.trim() ? '\n' + next.body : ''); next.joinPrev = sp.joiner; }
      if (overImgs.length) next.images = overImgs.concat(next.images);
      if (moves === 0) firstOverLen = over.length;
      moves++; i++;
    }
    return { moves, firstOverLen, caretPage: cp ? cp.i : idx, caretPos: cp ? cp.pos : 0 };
  }
  function reflowAll(deck) {
    let n = 0;
    for (let i = 0; i < deck.slides.length; i++) n += reflow(deck, i).moves;
    return n;
  }
  /* Merge automatic continuation pages back into the page they continue, so a following reflowAll
     can lay the text out again from scratch (used after text size / bullet changes or deleting text).
     A continuation page whose title was edited by hand is treated as its own page and left alone. */
  function tidy(deck) {
    const S = deck.slides, out = [];
    let i = 0;
    while (i < S.length) {
      const head = S[i];
      const auto = contTitle(head.title);
      let j = i + 1;
      while (j < S.length && S[j].cont && S[j].title === auto) {
        const n = S[j];
        if (n.body.trim()) head.body = head.body.trim() ? head.body.replace(/\n+$/, '') + (n.joinPrev == null ? '\n' : n.joinPrev) + n.body : n.body;
        head.images = head.images.concat(n.images);
        j++;
      }
      out.push(head); i = j;
    }
    deck.slides = out;
  }

  function titleFit(title, wIn) {
    const maxW = wIn * REF * 0.95;
    let pt = 34;
    while (pt > 20 && measure(title, pt / 72 * REF, true) > maxW) pt -= 2;
    const lines = wrapPara(title, maxW, pt / 72 * REF, true).slice(0, 2).map(l => l.t);
    return { pt, lines };
  }

  /* ---------- drawing a page onto a canvas (preview + PDF) ---------- */
  async function renderSlide(deck, slide, idx, total, canvas, scale, loadImg) {
    const th = THEMES[deck.theme] || THEMES.clean;
    const S = REF * scale;
    canvas.width = Math.round(SW * S); canvas.height = Math.round(SH * S);
    const c = canvas.getContext('2d');
    c.fillStyle = '#' + th.bg; c.fillRect(0, 0, canvas.width, canvas.height);
    const g = geom(slide);

    c.fillStyle = '#' + th.accent; c.fillRect(0.45 * S, 0.6 * S, 0.08 * S, 0.7 * S);

    c.textAlign = 'left'; c.textBaseline = 'middle';
    if (slide.title.trim()) {
      const tf = titleFit(slide.title, g.title.w);
      const fpx = tf.pt / 72 * S, lh = fpx * 1.2;
      c.fillStyle = '#' + th.title; c.font = `700 ${fpx}px ${FONT}`;
      let y = g.title.y * S + (g.title.h * S - lh * tf.lines.length) / 2 + lh / 2;
      tf.lines.forEach(l => { c.fillText(l, g.title.x * S, y); y += lh; });
    }

    if (slide.body.trim()) {
      const { lines, px } = bodyLines(deck, slide);
      const fpx = px * scale, lh = fpx * 1.3, gap = fpx * 0.35;
      const indent = deck.bullets ? 0.35 * S : 0;
      c.font = `400 ${fpx}px ${FONT}`;
      let y = g.body.y * S;
      lines.forEach((l, i) => {
        if (i > 0 && l.first) y += gap;
        if (deck.bullets && l.first && l.t !== '') {
          c.fillStyle = '#' + th.accent; c.fillText('•', g.body.x * S + 0.06 * S, y + lh / 2);
        }
        c.fillStyle = '#' + th.text; c.fillText(l.t, g.body.x * S + indent, y + lh / 2);
        y += lh;
      });
    }

    const rects = imageRects(slide);
    for (let i = 0; i < rects.length; i++) {
      try {
        const img = await loadImg(slide.images[i].d), r = rects[i];
        c.drawImage(img, r.x * S, r.y * S, r.w * S, r.h * S);
      } catch (e) { /* skip unreadable image */ }
    }

    c.fillStyle = '#' + th.muted; c.font = `400 ${0.17 * S}px ${FONT}`; c.textAlign = 'right';
    c.fillText(`${idx + 1} / ${total}`, 12.65 * S, 7.1 * S);
  }

  /* ---------- PPTX export ---------- */
  async function exportPptx(deck, outputType) {
    const P = new deps.PptxGenJS();
    P.layout = 'LAYOUT_WIDE';
    P.title = deck.title;
    const th = THEMES[deck.theme] || THEMES.clean;
    deck.slides.forEach((s, idx) => {
      const sl = P.addSlide();
      sl.background = { color: th.bg };
      const g = geom(s);
      sl.addShape(P.ShapeType.rect, { x: 0.45, y: 0.6, w: 0.08, h: 0.7, fill: { color: th.accent }, line: { color: th.accent, width: 0 } });
      if (s.title.trim()) {
        const tf = titleFit(s.title, g.title.w);
        sl.addText(s.title, { x: g.title.x, y: g.title.y, w: g.title.w, h: g.title.h, fontFace: 'Calibri',
          fontSize: tf.pt, bold: true, color: th.title, valign: 'middle', margin: 0 });
      }
      if (s.body.trim()) {
        const paras = s.body.split('\n');
        const runs = paras.map((p, i) => ({
          text: p === '' ? ' ' : p,
          options: { bullet: (deck.bullets && p !== '') ? { indent: 25 } : false, breakLine: i < paras.length - 1 }
        }));
        sl.addText(runs, { x: g.body.x, y: g.body.y, w: g.body.w, h: g.body.h, fontFace: 'Calibri',
          fontSize: deck.bodyPt, color: th.text, valign: 'top', margin: 0,
          paraSpaceAfter: Math.round(deck.bodyPt * 0.35), lineSpacingMultiple: 1.08, fit: 'shrink' });
      }
      imageRects(s).forEach((r, i) => sl.addImage({ data: s.images[i].d, x: r.x, y: r.y, w: r.w, h: r.h }));
      sl.addText(`${idx + 1} / ${deck.slides.length}`, { x: 11.4, y: 6.95, w: 1.25, h: 0.3, fontSize: 11,
        color: th.muted, align: 'right', margin: 0, objectName: 'NDPageNum' });
    });
    return P.write({ outputType: outputType || 'blob' });
  }

  /* ---------- PPTX import ---------- */
  const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const MIME = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', webp: 'image/webp', bmp: 'image/bmp' };
  function els(node, local) {
    const l = node.getElementsByTagNameNS('*', local), out = [];
    for (let i = 0; i < l.length; i++) out.push(l[i]);
    return out;
  }
  function kids(node) { const out = []; for (let n = node.firstChild; n; n = n.nextSibling) if (n.nodeType === 1) out.push(n); return out; }
  function lname(n) { return n.localName || n.nodeName.split(':').pop(); }
  function rid(e, name) { return e.getAttribute('r:' + name) || e.getAttributeNS(NS_R, name) || ''; }
  function dirname(p) { const i = p.lastIndexOf('/'); return i < 0 ? '' : p.slice(0, i); }
  function resolvePath(base, t) {
    if (t.startsWith('/')) return t.slice(1);
    const out = [];
    for (const p of (base ? base.split('/') : []).concat(t.split('/'))) {
      if (p === '..') out.pop(); else if (p !== '.' && p !== '') out.push(p);
    }
    return out.join('/');
  }
  function paraText(p) {
    let s = '';
    for (const n of kids(p)) {
      const k = lname(n);
      if (k === 'r' || k === 'fld') { for (const t of els(n, 't')) s += t.textContent; }
      else if (k === 'br') s += ' ';
    }
    return s.trim();
  }

  async function importPptx(buf, opts) {
    opts = opts || {};
    const zip = await deps.JSZip.loadAsync(buf);
    const parse = async path => {
      const f = zip.file(path);
      return f ? new deps.DOMParser().parseFromString(await f.async('string'), 'application/xml') : null;
    };
    const relsOf = async path => {
      const doc = await parse(dirname(path) + '/_rels/' + path.split('/').pop() + '.rels');
      const m = {};
      if (doc) els(doc, 'Relationship').forEach(r => { m[r.getAttribute('Id')] = r.getAttribute('Target'); });
      return m;
    };
    const pres = await parse('ppt/presentation.xml');
    if (!pres) throw new Error('This does not look like a .pptx file');
    const presRels = await relsOf('ppt/presentation.xml');
    const slidePaths = els(pres, 'sldId').map(e => presRels[rid(e, 'id')]).filter(Boolean).map(t => resolvePath('ppt', t));

    const deck = newDeck('Imported notes');
    deck.slides = [];
    for (const sp of slidePaths) {
      const doc = await parse(sp);
      if (!doc) continue;
      const rels = await relsOf(sp);
      const ctx = { title: [], body: [], pics: [] };
      const walk = node => {
        for (const n of kids(node)) {
          const k = lname(n);
          if (k === 'sp') {
            const ph = els(n, 'ph')[0];
            const type = ph ? (ph.getAttribute('type') || 'body') : '';
            if (['sldNum', 'dt', 'ftr', 'hdr'].includes(type)) continue;
            const paras = els(n, 'p').map(paraText).filter(Boolean);
            if (!paras.length) continue;
            const nm = (els(n, 'cNvPr')[0] || { getAttribute: () => '' }).getAttribute('name') || '';
            if (nm === 'NDPageNum' || (!type && paras.length === 1 && /^\d{1,3}(\s*\/\s*\d{1,3})?$/.test(paras[0]))) continue; // page number
            if (type === 'title' || type === 'ctrTitle') ctx.title.push(paras.join(' '));
            else ctx.body.push(...paras);
          } else if (k === 'pic') ctx.pics.push(n);
          else if (k === 'graphicFrame') {
            for (const tr of els(n, 'tr')) {
              const row = els(tr, 'tc').map(tc => els(tc, 'p').map(paraText).filter(Boolean).join(' ')).filter(Boolean).join(' | ');
              if (row) ctx.body.push(row);
            }
          } else if (k === 'grpSp' || k === 'spTree') walk(n);
        }
      };
      const tree = els(doc, 'spTree')[0];
      if (tree) walk(tree);

      let title = ctx.title.join(' ');
      if (!title && ctx.body.length > 1 && ctx.body[0].length <= 70) title = ctx.body.shift();
      const images = [];
      for (const pic of ctx.pics) {
        const blip = els(pic, 'blip')[0];
        if (!blip) continue;
        const target = rels[rid(blip, 'embed')];
        if (!target) continue;
        const path = resolvePath(dirname(sp), target);
        const ext = path.split('.').pop().toLowerCase();
        const file = zip.file(path);
        if (!MIME[ext] || !file) continue;           // skip EMF/WMF/TIFF etc.
        const d = 'data:' + MIME[ext] + ';base64,' + await file.async('base64');
        let size = { w: 0, h: 0 };
        try { if (opts.getImageSize) size = await opts.getImageSize(d); } catch (e) { /* keep 0x0 */ }
        images.push({ d, w: size.w, h: size.h });
      }
      deck.slides.push(newSlide({ title, body: ctx.body.join('\n'), images }));
    }
    if (!deck.slides.length) deck.slides.push(newSlide());
    reflowAll(deck);
    return deck;
  }

  return { SW, SH, REF, MAX_IMG, FONT, THEMES, setDeps, newDeck, newSlide, isEmpty, contTitle, geom, imageRects,
    wrapPara, bodyLines, usage, splitBody, reflow, reflowAll, tidy, titleFit, renderSlide, exportPptx, importPptx };
});
