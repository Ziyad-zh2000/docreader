/* DocReader viewer: picks a renderer for the file and draws it in this page.
 * The Android side serves the file at /doc/file and talks to us through
 * window.Android (meta, onLoaded, onError, onPage, ...). In a desktop browser
 * the page also works with ?src=<url>&name=<file name> for testing. */
'use strict';

const Host = window.Android || null;
const $ = (s, el = document) => el.querySelector(s);
const root = () => document.getElementById('root');

const App = {
  kind: null,        // pdf, docx, sheet, pptx, text, ...
  editable: false,   // can open in the Word editor
  name: '',
  bytes: null,       // Uint8Array of the file
  search: null,      // custom search (PDF); others use WebView find
  gotoPage: null,
};
window.App = App;

function getMeta() {
  if (Host && Host.meta) { try { return JSON.parse(Host.meta()); } catch (e) {} }
  const q = new URLSearchParams(location.search);
  return { name: q.get('name') || q.get('src') || 'file', src: q.get('src'), html: q.get('html'), mime: q.get('mime') || '' };
}

function status(text) {
  const s = document.getElementById('status');
  if (text == null) { s.style.display = 'none'; return; }
  s.style.display = 'flex';
  document.getElementById('statusText').textContent = text;
}

function fail(msg) {
  status(null);
  root().innerHTML = '';
  const d = document.createElement('div');
  d.className = 'error';
  d.textContent = msg;
  root().appendChild(d);
  if (Host && Host.onError) Host.onError(String(msg));
}

function loaded(info) {
  status(null);
  App.kind = info.kind;
  App.editable = !!info.editable;
  if (Host && Host.onLoaded) Host.onLoaded(JSON.stringify(info));
}

function loadScript(src) {
  return new Promise((ok, bad) => {
    if (document.querySelector(`script[src="${src}"]`)) return ok();
    const s = document.createElement('script');
    s.src = src; s.onload = ok; s.onerror = () => bad(new Error('Cannot load ' + src));
    document.head.appendChild(s);
  });
}

function esc(s) {
  return String(s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
}

/* ---------- detecting the real file type ---------- */

function extOf(name) {
  const m = /\.([a-z0-9]+)$/i.exec(name || '');
  return m ? m[1].toLowerCase() : '';
}

function startsWith(b, sig) {
  for (let i = 0; i < sig.length; i++) if (b[i] !== sig[i]) return false;
  return true;
}

async function sniff(bytes, ext, mime) {
  if (startsWith(bytes, [0x25, 0x50, 0x44, 0x46])) return 'pdf';            // %PDF
  // a PDF can have junk before the header
  if (ext === 'pdf' || /pdf/.test(mime)) {
    const head = new TextDecoder('latin1').decode(bytes.subarray(0, 1024));
    if (head.includes('%PDF')) return 'pdf';
  }
  if (startsWith(bytes, [0x50, 0x4b, 0x03, 0x04])) {                          // zip
    const zip = await JSZip.loadAsync(bytes);
    App.zip = zip;
    if (zip.file('word/document.xml')) return 'docx';
    if (zip.file('xl/workbook.xml') || zip.file('xl/workbook.bin')) return 'sheet';
    if (zip.file('ppt/presentation.xml')) return 'pptx';
    const mt = zip.file('mimetype') ? (await zip.file('mimetype').async('string')).trim() : '';
    if (mt.includes('opendocument.text')) return 'odt';
    if (mt.includes('opendocument.spreadsheet')) return 'sheet';
    if (mt.includes('opendocument.presentation')) return 'odp';
    if (mt.includes('epub')) return 'epub';
    return 'zip';
  }
  if (startsWith(bytes, [0xd0, 0xcf, 0x11, 0xe0])) {                          // old Office
    await loadScript('lib/xlsx.full.min.js');
    const cfb = XLSX.CFB.read(bytes, { type: 'array' });
    App.cfb = cfb;
    const names = cfb.FullPaths.map(p => p.split('/').filter(Boolean).pop() || '');
    if (names.includes('WordDocument')) return 'doc';
    if (names.includes('Workbook') || names.includes('Book')) return 'sheet';
    if (names.includes('PowerPoint Document')) return 'ppt';
    if (ext === 'xls') return 'sheet';
    return 'unknown';
  }
  const head = new TextDecoder('latin1').decode(bytes.subarray(0, 512)).trimStart().toLowerCase();
  if (head.startsWith('{\\rtf')) return 'rtf';
  if (/^\x89png|^\xff\xd8\xff|^gif8|^riff....webp|^bm/.test(head) ||
      ['png', 'jpg', 'jpeg', 'gif', 'webp', 'bmp'].includes(ext)) return 'image';
  if (['html', 'htm', 'xhtml', 'mht'].includes(ext) || head.startsWith('<!doctype html') || head.startsWith('<html')) return 'html';
  if (['csv', 'tsv'].includes(ext)) return 'sheet';
  if (ext === 'md' || ext === 'markdown') return 'markdown';
  return 'text';
}

/* ---------- text decoding ---------- */

function decodeText(bytes) {
  if (startsWith(bytes, [0xef, 0xbb, 0xbf])) return new TextDecoder('utf-8').decode(bytes.subarray(3));
  if (startsWith(bytes, [0xff, 0xfe])) return new TextDecoder('utf-16le').decode(bytes.subarray(2));
  if (startsWith(bytes, [0xfe, 0xff])) return new TextDecoder('utf-16be').decode(bytes.subarray(2));
  try { return new TextDecoder('utf-8', { fatal: true }).decode(bytes); }
  catch (e) {
    // Windows-1256 covers Arabic and keeps the French accented letters.
    return new TextDecoder('windows-1256').decode(bytes);
  }
}

/* ---------- main ---------- */

async function main() {
  const meta = getMeta();
  App.name = meta.name || 'file';
  App.meta = meta;
  document.title = App.name;
  if (meta.newDoc) {
    status(null);
    App.kind = 'docx';
    try { await Editor.open(null, { name: App.name, isNew: true }); loaded({ kind: 'docx', editable: true, editing: true }); }
    catch (e) { fail(e.message); }
    return;
  }
  status('Chargement…');
  let bytes;
  try {
    const res = await fetch(meta.src || '/doc/file');
    if (!res.ok) throw new Error('HTTP ' + res.status);
    bytes = new Uint8Array(await res.arrayBuffer());
  } catch (e) {
    return fail('Impossible de lire le fichier. ' + e.message);
  }
  App.bytes = bytes;
  const ext = extOf(App.name);
  let kind;
  try { kind = await sniff(bytes, ext, meta.mime || ''); }
  catch (e) { kind = 'text'; }
  App.kind = kind;
  try {
    switch (kind) {
      case 'pdf': await renderPdf(bytes); break;
      case 'docx': await renderDocx(bytes); break;
      case 'sheet': await renderSheet(bytes, ext); break;
      case 'pptx': await renderPptx(bytes); break;
      case 'doc': await Legacy.renderDoc(App.cfb); break;
      case 'ppt': await Legacy.renderPpt(App.cfb); break;
      case 'odt': await Legacy.renderOdt(App.zip); break;
      case 'odp': await Legacy.renderOdp(App.zip); break;
      case 'epub': await Legacy.renderEpub(App.zip); break;
      case 'rtf': await Legacy.renderRtf(bytes); break;
      case 'image': renderImage(bytes, ext); break;
      case 'html': renderHtml(bytes); break;
      case 'markdown': renderMarkdown(decodeText(bytes)); break;
      case 'zip': fail('Ceci est une archive ZIP, pas un document.'); return;
      case 'unknown': fail('Ce type de fichier n\'est pas pris en charge.'); return;
      default: renderText(decodeText(bytes)); break;
    }
  } catch (e) {
    console.error(e);
    // last resort: show whatever text we can
    if (kind !== 'text' && kind !== 'pdf') {
      try { renderText(decodeText(bytes), 'Impossible d\'afficher la mise en forme (' + e.message + '). Texte brut affiché.'); return; } catch (e2) {}
    }
    fail('Impossible d\'ouvrir ce fichier : ' + (e && e.message ? e.message : e));
  }
}

/* ---------- PDF ---------- */

let pdfjs = null;

function askPassword(wrong) {
  return new Promise(ok => {
    status(null);
    const box = document.createElement('form');
    box.className = 'pwbox';
    box.innerHTML = `<div>${wrong ? 'Mot de passe incorrect. Réessayez :' : 'Ce PDF est protégé. Entrez le mot de passe :'}</div>
      <input type="password" autocomplete="off"><button type="submit">Ouvrir</button>`;
    root().appendChild(box);
    const input = $('input', box);
    input.focus();
    box.onsubmit = e => { e.preventDefault(); box.remove(); status('Ouverture…'); ok(input.value); };
  });
}

async function renderPdf(bytes) {
  pdfjs = pdfjs || await import('./lib/pdf.min.mjs');
  pdfjs.GlobalWorkerOptions.workerSrc = './lib/pdf.worker.min.mjs';
  const task = pdfjs.getDocument({
    data: bytes.slice(),
    standardFontDataUrl: 'lib/standard_fonts/',
    isEvalSupported: false,
    enableXfa: true,
  });
  task.onPassword = async (cb, reason) => cb(await askPassword(reason === pdfjs.PasswordResponses.INCORRECT_PASSWORD));
  const pdf = await task.promise;
  App.pdf = pdf;
  const n = pdf.numPages;
  const box = document.createElement('div');
  box.className = 'pdf';
  root().appendChild(box);
  document.documentElement.classList.add('gray');

  const first = await pdf.getPage(1);
  const v1 = first.getViewport({ scale: 1 });
  const pages = [];
  for (let i = 1; i <= n; i++) {
    const d = document.createElement('div');
    d.className = 'page';
    d.dataset.n = i;
    d.style.aspectRatio = `${v1.width} / ${v1.height}`;
    box.appendChild(d);
    pages.push({ el: d, n: i, rendered: 0, task: null });
  }

  const rendered = new Set();
  const textCache = new Map();
  let hitQuery = '';

  function pixelRatio() {
    const zoom = window.visualViewport ? window.visualViewport.scale : 1;
    return Math.min((window.devicePixelRatio || 1) * Math.max(1, zoom) * 1.25, 6);
  }

  async function draw(p) {
    const ratio = pixelRatio();
    if (p.rendered >= ratio * 0.95 || p.task) return;
    const page = await pdf.getPage(p.n);
    const base = page.getViewport({ scale: 1 });
    p.el.style.aspectRatio = `${base.width} / ${base.height}`;
    const cssW = p.el.clientWidth || box.clientWidth;
    const viewport = page.getViewport({ scale: cssW / base.width });
    let r = ratio;
    const maxPx = 16e6;
    if (viewport.width * viewport.height * r * r > maxPx) r = Math.sqrt(maxPx / (viewport.width * viewport.height));
    const canvas = document.createElement('canvas');
    canvas.width = Math.floor(viewport.width * r);
    canvas.height = Math.floor(viewport.height * r);
    const ctx = canvas.getContext('2d');
    p.task = page.render({ canvasContext: ctx, viewport, transform: r !== 1 ? [r, 0, 0, r, 0, 0] : null });
    try { await p.task.promise; } catch (e) { p.task = null; return; }
    p.task = null;
    const old = p.el.querySelector('canvas');
    if (old) { old.width = 0; old.height = 0; old.remove(); }
    p.el.prepend(canvas);
    p.rendered = r;
    rendered.add(p);
    if (!p.el.querySelector('.textLayer')) {
      const tl = document.createElement('div');
      tl.className = 'textLayer';
      tl.style.setProperty('--scale-factor', viewport.scale);
      tl.style.setProperty('--total-scale-factor', viewport.scale);
      p.el.appendChild(tl);
      try {
        await new pdfjs.TextLayer({ textContentSource: page.streamTextContent(), container: tl, viewport }).render();
        markHits(p);
      } catch (e) {}
    }
    trim();
  }

  function clear(p) {
    if (p.task) { p.task.cancel(); p.task = null; }
    const c = p.el.querySelector('canvas');
    if (c) { c.width = 0; c.height = 0; c.remove(); }
    const t = p.el.querySelector('.textLayer');
    if (t) t.remove();
    p.rendered = 0;
    rendered.delete(p);
  }

  // keep memory bounded: drop pages far from the screen
  function trim() {
    if (rendered.size <= 14) return;
    const cur = currentPage();
    [...rendered].sort((a, b) => Math.abs(b.n - cur) - Math.abs(a.n - cur))
      .slice(0, rendered.size - 14).forEach(clear);
  }

  const io = new IntersectionObserver(entries => {
    for (const e of entries) if (e.isIntersecting) draw(pages[+e.target.dataset.n - 1]);
  }, { rootMargin: '1200px 0px' });
  pages.forEach(p => io.observe(p.el));

  function currentPage() {
    const mid = window.scrollY + window.innerHeight / 3;
    let lo = 0, hi = pages.length - 1;
    while (lo < hi) {
      const m = (lo + hi + 1) >> 1;
      if (pages[m].el.offsetTop <= mid) lo = m; else hi = m - 1;
    }
    return lo + 1;
  }

  let lastPage = 0;
  function reportPage() {
    const c = currentPage();
    if (c !== lastPage) { lastPage = c; if (Host && Host.onPage) Host.onPage(c, n); }
  }
  window.addEventListener('scroll', reportPage, { passive: true });

  // re-draw sharper after a pinch zoom
  let zt = 0;
  if (window.visualViewport) window.visualViewport.addEventListener('resize', () => {
    clearTimeout(zt);
    zt = setTimeout(() => {
      reportPage();
      for (const p of pages) {
        const r = p.el.getBoundingClientRect();
        if (r.bottom > -200 && r.top < window.innerHeight + 200) draw(p);
      }
    }, 350);
  });

  App.gotoPage = k => {
    k = Math.max(1, Math.min(n, k | 0));
    pages[k - 1].el.scrollIntoView();
    reportPage();
  };

  async function pageText(k) {
    if (!textCache.has(k)) {
      const page = await pdf.getPage(k);
      const tc = await page.getTextContent();
      textCache.set(k, tc.items.map(i => i.str + (i.hasEOL ? '\n' : '')).join('').toLowerCase());
    }
    return textCache.get(k);
  }

  function markHits(p) {
    p.el.querySelectorAll('.textLayer .hit').forEach(s => s.classList.remove('hit'));
    if (!hitQuery) return;
    p.el.querySelectorAll('.textLayer span').forEach(s => {
      if (s.textContent.toLowerCase().includes(hitQuery)) s.classList.add('hit');
    });
  }

  // search: returns "page X of Y" text, or "" when nothing found
  let lastHit = 0;
  App.search = async (q, forward = true) => {
    q = (q || '').trim().toLowerCase();
    if (q !== hitQuery) { hitQuery = q; lastHit = 0; rendered.forEach(markHits); }
    if (!q) return '';
    const start = lastHit ? lastHit : currentPage() - (forward ? 1 : -1);
    for (let i = 1; i <= n; i++) {
      let k = forward ? start + i : start - i;
      k = ((k - 1) % n + n) % n + 1;
      if ((await pageText(k)).includes(q)) {
        lastHit = k;
        App.gotoPage(k);
        await draw(pages[k - 1]);
        markHits(pages[k - 1]);
        const hit = pages[k - 1].el.querySelector('.textLayer .hit');
        if (hit) hit.scrollIntoView({ block: 'center' });
        return `Page ${k} / ${n}`;
      }
    }
    return '';
  };
  App.clearSearch = () => { hitQuery = ''; lastHit = 0; rendered.forEach(markHits); };

  loaded({ kind: 'pdf', pages: n, search: 'js', editable: true });
  reportPage();
}

/* ---------- Word (.docx), view mode ---------- */

async function renderDocx(bytes) {
  await loadScript('lib/docx-preview.min.js');
  const box = document.createElement('div');
  box.className = 'docx-view';
  root().appendChild(box);
  document.documentElement.classList.add('gray');
  const styleBox = document.createElement('div');
  await docx.renderAsync(bytes.slice().buffer, box, styleBox, {
    className: 'dx',
    inWrapper: true,
    ignoreWidth: false,
    ignoreHeight: false,
    breakPages: true,
    ignoreLastRenderedPageBreak: true,
    experimental: true,
    renderHeaders: true,
    renderFooters: true,
    renderFootnotes: true,
    renderEndnotes: true,
    useBase64URL: true,
  });
  box.prepend(styleBox);
  // Word bullets use Symbol/Wingdings private characters that phones don't have
  const PUA = { '\uF0B7': '•', '\uF0A7': '▪', '\uF0D8': '➢', '\uF076': '❖', '\uF0FC': '✓', '\uF06E': '■', '\uF071': '❑', '\uF0A8': '◆', '\uF0E0': '➔', '\uF02D': '–' };
  styleBox.querySelectorAll('style').forEach(st => {
    st.textContent = st.textContent.replace(/[\uF000-\uF0FF]/g, c => PUA[c] || '•');
  });
  fitDocxWidth(box);
  window.addEventListener('resize', () => fitDocxWidth(box));
  const pages = box.querySelectorAll('section.dx').length;
  loaded({ kind: 'docx', editable: true, pages });
}

function fitDocxWidth(box) {
  const wrap = box.querySelector('.dx-wrapper') || box;
  wrap.style.zoom = 1;
  let w = 0;
  wrap.querySelectorAll('section.dx').forEach(s => { w = Math.max(w, s.offsetWidth); });
  if (!w) return;
  const avail = document.documentElement.clientWidth - 12;
  wrap.style.zoom = Math.min(1, avail / (w + 16));
}

/* ---------- spreadsheets ---------- */

function colName(c) {
  let s = '';
  for (c++; c > 0; c = (c - 1) / 26 | 0) s = String.fromCharCode(65 + (c - 1) % 26) + s;
  return s;
}

async function renderSheet(bytes, ext) {
  await loadScript('lib/xlsx.full.min.js');
  let wb;
  if (ext === 'csv' || ext === 'tsv') {
    wb = XLSX.read(decodeText(bytes), { type: 'string', raw: false, FS: ext === 'tsv' ? '\t' : undefined });
  } else {
    wb = XLSX.read(bytes, { type: 'array', cellDates: true, cellNF: true });
  }
  const names = wb.SheetNames.filter(n => {
    const s = wb.Workbook && wb.Workbook.Sheets && wb.Workbook.Sheets.find(x => x.name === n);
    return !(s && s.Hidden);
  });
  if (!names.length) names.push(...wb.SheetNames);
  const view = document.createElement('div');
  view.className = 'sheet-view';
  const tabs = document.createElement('div');
  tabs.className = 'sheet-tabs';
  root().append(view, tabs);
  document.documentElement.classList.add('sheet-mode');

  const MAX_ROWS = 3000;
  function show(name, limit = MAX_ROWS) {
    tabs.querySelectorAll('button').forEach(b => b.classList.toggle('on', b.dataset.name === name));
    const ws = wb.Sheets[name];
    view.innerHTML = '';
    view.scrollTo(0, 0);
    if (!ws || !ws['!ref']) { view.innerHTML = '<div class="empty">Feuille vide</div>'; return; }
    const range = XLSX.utils.decode_range(ws['!ref']);
    const r1 = Math.min(range.e.r, range.s.r + limit - 1);
    const c0 = 0, r0 = 0;
    const covered = new Set();
    const spans = new Map();
    for (const m of ws['!merges'] || []) {
      spans.set(m.s.r + ',' + m.s.c, [m.e.r - m.s.r + 1, m.e.c - m.s.c + 1]);
      for (let r = m.s.r; r <= m.e.r; r++) for (let c = m.s.c; c <= m.e.c; c++)
        if (r !== m.s.r || c !== m.s.c) covered.add(r + ',' + c);
    }
    const cols = ws['!cols'] || [];
    const parts = ['<table class="grid"><colgroup><col class="rh">'];
    for (let c = c0; c <= range.e.c; c++) {
      const ci = cols[c];
      if (ci && ci.hidden) { parts.push('<col style="visibility:collapse;width:0">'); continue; }
      const px = ci ? (ci.wpx || (ci.wch ? ci.wch * 7 + 5 : ci.width ? ci.width * 7 : 0)) : 0;
      parts.push(`<col style="width:${Math.max(30, Math.min(px || 80, 600))}px">`);
    }
    parts.push('</colgroup><thead><tr><th class="corner"></th>');
    for (let c = c0; c <= range.e.c; c++) parts.push(`<th>${colName(c)}</th>`);
    parts.push('</tr></thead><tbody>');
    const rowsInfo = ws['!rows'] || [];
    for (let r = r0; r <= r1; r++) {
      if (rowsInfo[r] && rowsInfo[r].hidden) continue;
      parts.push(`<tr><th>${r + 1}</th>`);
      for (let c = c0; c <= range.e.c; c++) {
        const key = r + ',' + c;
        if (covered.has(key)) continue;
        const cell = ws[XLSX.utils.encode_cell({ r, c })];
        const sp = spans.get(key);
        const attrs = sp ? ` rowspan="${sp[0]}" colspan="${sp[1]}"` : '';
        if (!cell) { parts.push(`<td${attrs}></td>`); continue; }
        let text = cell.w != null ? cell.w : cell.v != null ? String(cell.v) : '';
        if (cell.t === 'd' && cell.v instanceof Date && cell.w == null) text = cell.v.toLocaleDateString();
        const cls = cell.t === 'n' ? ' class="num"' : cell.t === 'b' ? ' class="bool"' : cell.t === 'e' ? ' class="err"' : '';
        let html = esc(text);
        if (cell.l && cell.l.Target && /^https?:/i.test(cell.l.Target)) html = `<a href="${esc(cell.l.Target)}">${html}</a>`;
        parts.push(`<td${attrs}${cls}>${html}</td>`);
      }
      parts.push('</tr>');
    }
    parts.push('</tbody></table>');
    view.innerHTML = parts.join('');
    if (r1 < range.e.r) {
      const more = document.createElement('button');
      more.className = 'more';
      more.textContent = `Afficher plus de lignes (${range.e.r - r1} restantes)`;
      more.onclick = () => show(name, limit + 5000);
      view.appendChild(more);
    }
  }

  for (const n of names) {
    const b = document.createElement('button');
    b.textContent = n;
    b.dataset.name = n;
    b.onclick = () => show(n);
    tabs.appendChild(b);
  }
  if (names.length < 2) tabs.style.display = 'none';
  show(names[0]);
  loaded({ kind: 'sheet', sheets: names.length });
}

/* ---------- PowerPoint (.pptx) ---------- */

async function renderPptx(bytes) {
  await loadScript('lib/pptx-preview.umd.js');
  let ratio = 9 / 16;
  try {
    const pres = await App.zip.file('ppt/presentation.xml').async('string');
    const m = /<p:sldSz[^>]*cx="(\d+)"[^>]*cy="(\d+)"/.exec(pres);
    if (m) ratio = +m[2] / +m[1];
  } catch (e) {}
  const box = document.createElement('div');
  box.className = 'pptx-view';
  root().appendChild(box);
  document.documentElement.classList.add('gray');
  const w = Math.max(280, document.documentElement.clientWidth - 16);
  const viewer = pptxPreview.init(box, { width: w, height: Math.round(w * ratio), mode: 'list' });
  await viewer.preview(bytes.slice().buffer);
  const slides = box.querySelectorAll('.pptx-preview-slide-wrapper').length;
  loaded({ kind: 'pptx', pages: slides });
}

/* ---------- simple kinds ---------- */

function renderText(text, note) {
  const wrap = document.createElement('div');
  wrap.className = 'text-view';
  if (note) {
    const n = document.createElement('div');
    n.className = 'note';
    n.textContent = note;
    wrap.appendChild(n);
  }
  const pre = document.createElement('pre');
  pre.dir = 'auto';
  if (text.length > 3e6) text = text.slice(0, 3e6) + '\n\n… (fichier trop long, la suite n\'est pas affichée)';
  pre.textContent = text;
  wrap.appendChild(pre);
  root().appendChild(wrap);
  loaded({ kind: 'text' });
}

function renderImage(bytes, ext) {
  const type = ext === 'jpg' ? 'jpeg' : ext || 'png';
  const img = document.createElement('img');
  img.className = 'image-view';
  img.src = URL.createObjectURL(new Blob([bytes], { type: 'image/' + type }));
  root().appendChild(img);
  loaded({ kind: 'image' });
}

function renderHtml(bytes) {
  // sandboxed: the page's scripts don't run
  const f = document.createElement('iframe');
  f.className = 'html-view';
  f.setAttribute('sandbox', 'allow-same-origin');
  f.srcdoc = decodeText(bytes);
  f.onload = () => {
    try {
      const h = f.contentDocument.documentElement.scrollHeight;
      f.style.height = Math.max(h, window.innerHeight) + 'px';
    } catch (e) {}
  };
  root().appendChild(f);
  loaded({ kind: 'html' });
}

function mdInline(s) {
  return esc(s)
    .replace(/`([^`]+)`/g, '<code>$1</code>')
    .replace(/\*\*([^*]+)\*\*/g, '<b>$1</b>')
    .replace(/\*([^*]+)\*/g, '<i>$1</i>')
    .replace(/\[([^\]]+)\]\((https?:[^)\s]+)\)/g, '<a href="$2">$1</a>');
}

function renderMarkdown(text) {
  const out = [];
  let inCode = false, list = null;
  const closeList = () => { if (list) { out.push(`</${list}>`); list = null; } };
  for (const line of text.split(/\r?\n/)) {
    if (/^```/.test(line)) { closeList(); out.push(inCode ? '</pre>' : '<pre>'); inCode = !inCode; continue; }
    if (inCode) { out.push(esc(line) + '\n'); continue; }
    let m;
    if ((m = /^(#{1,6})\s+(.*)/.exec(line))) { closeList(); out.push(`<h${m[1].length} dir="auto">${mdInline(m[2])}</h${m[1].length}>`); }
    else if ((m = /^\s*[-*+]\s+(.*)/.exec(line))) { if (list !== 'ul') { closeList(); out.push('<ul>'); list = 'ul'; } out.push(`<li dir="auto">${mdInline(m[1])}</li>`); }
    else if ((m = /^\s*\d+[.)]\s+(.*)/.exec(line))) { if (list !== 'ol') { closeList(); out.push('<ol>'); list = 'ol'; } out.push(`<li dir="auto">${mdInline(m[1])}</li>`); }
    else if (/^\s*$/.test(line)) { closeList(); }
    else if (/^>\s?/.test(line)) { closeList(); out.push(`<blockquote dir="auto">${mdInline(line.replace(/^>\s?/, ''))}</blockquote>`); }
    else { closeList(); out.push(`<p dir="auto">${mdInline(line)}</p>`); }
  }
  closeList();
  if (inCode) out.push('</pre>');
  const d = document.createElement('div');
  d.className = 'doc-flow';
  d.innerHTML = out.join('');
  root().appendChild(d);
  loaded({ kind: 'markdown' });
}

App.exportText = () => document.getElementById('root').innerText;

window.addEventListener('DOMContentLoaded', main);
