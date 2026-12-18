/* Word-style editor: French ribbon (Fichier, Accueil, Insertion, Mise en page,
 * Affichage, Révision + Tableau when the caret is in a table) on top of a
 * contenteditable page. DocxModel does the .docx reading and writing. */
'use strict';

const Editor = (() => {
  let model = null;
  let docEl = null;      // the contenteditable element
  let pageEl = null;     // the white page around it
  let ui = null;
  let savedRange = null;
  let dirty = false;
  let undoStack = [], redoStack = [], lastSnap = 0;
  let zoom = 1, viewMode = 'page';
  let pendingSize = null;
  let painter = null;
  let fileName = 'Document.docx';
  let isNew = false;

  const $ = (s, el = document) => el.querySelector(s);
  const $$ = (s, el = document) => [...el.querySelectorAll(s)];
  const h = (tag, attrs = {}, ...children) => {
    const e = document.createElement(tag);
    for (const [k, v] of Object.entries(attrs)) {
      if (k === 'class') e.className = v;
      else if (k === 'html') e.innerHTML = v;
      else if (k.startsWith('on')) e.addEventListener(k.slice(2), v);
      else if (v != null) e.setAttribute(k, v);
    }
    for (const c of children.flat()) if (c != null) e.append(c.nodeType ? c : document.createTextNode(c));
    return e;
  };

  /* ---------- icons (20x20, currentColor) ---------- */
  const I = (d, extra = '') => `<svg viewBox="0 0 20 20" width="20" height="20" fill="currentColor" ${extra}>${d}</svg>`;
  const lines = rows => I(rows.map(([x, y, w]) => `<rect x="${x}" y="${y}" width="${w}" height="1.6" rx=".5"/>`).join(''));
  const ICON = {
    save: I('<path d="M4 3h10l3 3v11H3V3zm2 1v4h7V4zm4 7a2.5 2.5 0 100 5 2.5 2.5 0 000-5z"/>'),
    undo: I('<path d="M8 5V2L3 6.5 8 11V8c3.6 0 6 1.4 7 4.5.3-4.3-2.6-7.3-7-7.5z"/>'),
    redo: I('<path d="M12 5V2l5 4.5-5 4.5V8c-3.6 0-6 1.4-7 4.5C4.7 8.2 7.6 5.2 12 5z"/>'),
    alignLeft: lines([[3, 4, 14], [3, 8, 9], [3, 12, 14], [3, 16, 9]]),
    alignCenter: lines([[3, 4, 14], [5.5, 8, 9], [3, 12, 14], [5.5, 16, 9]]),
    alignRight: lines([[3, 4, 14], [8, 8, 9], [3, 12, 14], [8, 16, 9]]),
    justify: lines([[3, 4, 14], [3, 8, 14], [3, 12, 14], [3, 16, 14]]),
    bullets: I('<circle cx="4" cy="5" r="1.5"/><circle cx="4" cy="10" r="1.5"/><circle cx="4" cy="15" r="1.5"/><rect x="7.5" y="4.2" width="10" height="1.6"/><rect x="7.5" y="9.2" width="10" height="1.6"/><rect x="7.5" y="14.2" width="10" height="1.6"/>'),
    numbers: I('<text x="1.5" y="7" font-size="6" font-family="sans-serif">1</text><text x="1.5" y="12.5" font-size="6" font-family="sans-serif">2</text><text x="1.5" y="18" font-size="6" font-family="sans-serif">3</text><rect x="7.5" y="4.2" width="10" height="1.6"/><rect x="7.5" y="9.7" width="10" height="1.6"/><rect x="7.5" y="15.2" width="10" height="1.6"/>'),
    indentMore: I('<rect x="3" y="3" width="14" height="1.6"/><rect x="9" y="7" width="8" height="1.6"/><rect x="9" y="11" width="8" height="1.6"/><rect x="3" y="15" width="14" height="1.6"/><path d="M3 7l4 2.8L3 12.6z"/>'),
    indentLess: I('<rect x="3" y="3" width="14" height="1.6"/><rect x="9" y="7" width="8" height="1.6"/><rect x="9" y="11" width="8" height="1.6"/><rect x="3" y="15" width="14" height="1.6"/><path d="M7 7L3 9.8l4 2.8z"/>'),
    lineSpacing: I('<rect x="9" y="4" width="9" height="1.6"/><rect x="9" y="9" width="9" height="1.6"/><rect x="9" y="14" width="9" height="1.6"/><path d="M4.5 2L2 5h5zM4.5 18L2 15h5z"/><rect x="3.8" y="4.5" width="1.4" height="11"/>'),
    ltr: I('<path d="M7 3h8v1.6h-1.5V15H12V4.6h-1.5V15H9V9.5a3.2 3.2 0 010-6.4z"/><path d="M3 16.5h11v-2l3.5 3-3.5 3v-2H3z" transform="translate(0 -2)"/>'),
    rtl: I('<path d="M7 3h8v1.6h-1.5V15H12V4.6h-1.5V15H9V9.5a3.2 3.2 0 010-6.4z"/><path d="M17 16.5H6v-2l-3.5 3 3.5 3v-2h11z" transform="translate(0 -2)"/>'),
    shading: I('<path d="M9 2l6 6-6 6-6-6zm0 2.3L5.3 8h7.4z"/><path d="M16 11s2 2.3 2 3.5a2 2 0 01-4 0c0-1.2 2-3.5 2-3.5z"/>'),
    eraser: I('<path d="M11.5 3l5.5 5.5-7 7H5.5l-3-3zm-6 9.5l2 2h1.6l1.8-1.8-3.6-3.6z"/><rect x="11" y="15.5" width="6" height="1.5"/>'),
    paste: I('<path d="M7 2h6v2h3v14H4V4h3zm1 1v2h4V3zM6 6v10h8V6z"/>'),
    cut: I('<circle cx="5.5" cy="14.5" r="2.5" fill="none" stroke="currentColor" stroke-width="1.5"/><circle cx="14.5" cy="14.5" r="2.5" fill="none" stroke="currentColor" stroke-width="1.5"/><path d="M7 12.5L14 2h1.6L8.4 13.3zM13 12.5L6 2H4.4l7.2 11.3z"/>'),
    copy: I('<path d="M6 2h9v12H6zm1.5 1.5v9h6v-9zM3 6h1.5v10.5H12V18H3z"/>'),
    brush: I('<path d="M3 2h11v5H3zm1.5 1.5v2h8v-2zM15 4h2v5H9.5v2H11v7H8v-7h1.5V7.5H15.5V5.5H15z"/>'),
    table: I('<path d="M2 3h16v14H2zm1.5 1.5V8h5V4.5zm6.5 0V8h6.5V4.5zM3.5 9.5V15.5h5V9.5zm6.5 0v6h6.5v-6z"/>'),
    image: I('<path d="M2 3h16v14H2zm1.5 1.5v9.2l4-4 3 3 2-2 4 4V4.5zM13 6a1.8 1.8 0 110 3.6A1.8 1.8 0 0113 6z"/>'),
    pageBreak: I('<path d="M4 2h12v6H4zm1.5 1.5v3h9v-3zM4 12h12v6H4zm1.5 1.5v3h9v-3z"/><rect x="2" y="9.4" width="3" height="1.2"/><rect x="6.5" y="9.4" width="3" height="1.2"/><rect x="11" y="9.4" width="3" height="1.2"/><rect x="15.5" y="9.4" width="3" height="1.2"/>'),
    link: I('<path d="M8.5 11.5l3-3 1 1-3 3zM6 9.5L4 11.5a2.5 2.5 0 003.5 3.5l2-2 1 1-2 2a4 4 0 01-5.6-5.6l2-2zm8 1l2-2A2.5 2.5 0 0012.5 5l-2 2-1-1 2-2a4 4 0 015.6 5.6l-2 2z"/>'),
    symbol: I('<text x="3" y="16" font-size="15" font-family="serif">Ω</text>'),
    date: I('<path d="M3 4h14v13H3zm1.5 4v7.5h11V8zM6 2h1.5v3H6zm6.5 0H14v3h-1.5zM6 10h2v2H6zm3 0h2v2H9zm3 0h2v2h-2z"/>'),
    margins: I('<path d="M3 2h14v16H3zm1.5 1.5v13h11v-13z"/><path d="M6 3.5v13M14 3.5v13M3.5 6h13M3.5 14h13" stroke="currentColor" stroke-dasharray="1 1" fill="none"/>'),
    orientation: I('<path d="M3 5h9v12H3zm1.5 1.5v9h6v-9zM14 3h3v1.5h-3zM8 2h4v1.5H8z"/><path d="M13 8h5v8h-5z" opacity=".5"/>'),
    size: I('<path d="M5 2h7l4 4v12H5zm1.5 1.5v13h8V7h-3.5V3.5z"/>'),
    read: I('<path d="M2 4c2.5-1 5-1 8 1 3-2 5.5-2 8-1v12c-2.5-1-5-1-8 1-3-2-5.5-2-8-1zm1.5 1v9c2-.5 4-.3 5.8.7V5.9C7.2 4.8 5.3 4.6 3.5 5zm13 0c-1.8-.4-3.7-.2-5.8.9v8.8c1.8-1 3.8-1.2 5.8-.7z"/>'),
    pageView: I('<path d="M5 2h10v16H5zm1.5 1.5v13h7v-13zM8 5h4v1.2H8zm0 2.5h4v1.2H8zm0 2.5h4v1.2H8z"/>'),
    mobileView: I('<path d="M6 1h8a1.5 1.5 0 011.5 1.5v15A1.5 1.5 0 0114 19H6a1.5 1.5 0 01-1.5-1.5v-15A1.5 1.5 0 016 1zm0 2v13h8V3zm3 14h2v1H9z"/>'),
    zoomIn: I('<path d="M8 2a6 6 0 014.8 9.6l4.8 4.8-1.2 1.2-4.8-4.8A6 6 0 118 2zm0 1.5a4.5 4.5 0 100 9 4.5 4.5 0 000-9zM7.3 5h1.4v2.3H11v1.4H8.7V11H7.3V8.7H5V7.3h2.3z"/>'),
    zoomOut: I('<path d="M8 2a6 6 0 014.8 9.6l4.8 4.8-1.2 1.2-4.8-4.8A6 6 0 118 2zm0 1.5a4.5 4.5 0 100 9 4.5 4.5 0 000-9zM5 7.3h6v1.4H5z"/>'),
    fitWidth: I('<path d="M2 4h1.5v12H2zm14.5 0H18v12h-1.5zM5 9.3h10v1.4H5zM5 10l3-3v6zm10 0l-3-3v6z"/>'),
    find: I('<path d="M8 2a6 6 0 014.8 9.6l4.8 4.8-1.2 1.2-4.8-4.8A6 6 0 118 2zm0 1.5a4.5 4.5 0 100 9 4.5 4.5 0 000-9z"/>'),
    replace: I('<path d="M3 3h6v6H3zm1.5 1.5v3h3v-3zM11 11h6v6h-6zm1.5 1.5v3h3v-3zM12 4h2.5a2.5 2.5 0 012.5 2.5V8h1.5L16.2 10.5 14 8h1.5V6.5a1 1 0 00-1-1H12zM8 16H5.5A2.5 2.5 0 013 13.5V12H1.5l2.3-2.5L6 12H4.5v1.5a1 1 0 001 1H8z"/>'),
    selectAll: I('<path d="M2 2h3v1.5H3.5V5H2zm5 0h2v1.5H7zm4 0h2v1.5h-2zm4 0h3v3h-1.5V3.5H15zM2 7h1.5v2H2zm14.5 0H18v2h-1.5zM2 11h1.5v2H2zm14.5 0H18v2h-1.5zM2 15h1.5v1.5H5V18H2zm5 1.5h2V18H7zm4 0h2V18h-2zm5.5-1.5H18v3h-3v-1.5h1.5zM6 6h8v8H6z"/>'),
    stats: I('<text x="1" y="9" font-size="8" font-weight="bold" font-family="sans-serif">ABC</text><text x="3" y="18" font-size="8" font-weight="bold" font-family="sans-serif">123</text>'),
    pdf: I('<path d="M4 2h8l4 4v12H4zm1.5 1.5v13h9V7H11V3.5z"/><text x="5.3" y="15" font-size="5.3" font-weight="bold" font-family="sans-serif">PDF</text>'),
    print: I('<path d="M5 2h10v4h2a1 1 0 011 1v7h-3v4H5v-4H2V7a1 1 0 011-1h2zm1.5 1.5V6h7V3.5zm0 9V16.5h7V12.5z"/>'),
    share: I('<path d="M14 2a3 3 0 11-2.6 4.5L7.8 8.6a3 3 0 010 2.8l3.6 2.1A3 3 0 1110.6 15l-3.6-2.1a3 3 0 110-5.8l3.6-2.1A3 3 0 0114 2z"/>'),
    close: I('<path d="M4.4 3.3L10 8.9l5.6-5.6 1.1 1.1-5.6 5.6 5.6 5.6-1.1 1.1-5.6-5.6-5.6 5.6-1.1-1.1 5.6-5.6-5.6-5.6z"/>'),
    saveAs: I('<path d="M4 3h10l3 3v5h-1.5V6.6L13.4 4.5H13V8H6V4.5H4.5v11H9V17H3V3zm3 1.5V6.5h4.5v-2zM15 12l3 3-4.5 4.5H11v-2.5z"/>'),
    chevUp: I('<path d="M10 6l6 6-1.2 1.2L10 8.4l-4.8 4.8L4 12z"/>'),
    chevDown: I('<path d="M10 14l6-6-1.2-1.2L10 11.6 5.2 6.8 4 8z"/>'),
    rowAbove: I('<path d="M2 9h16v8H2zm1.5 1.5v5h13v-5zM9.3 1h1.4v2.8h2.8v1.4h-2.8V8H9.3V5.2H6.5V3.8h2.8z"/>'),
    rowBelow: I('<path d="M2 3h16v8H2zm1.5 1.5v5h13v-5zM9.3 12h1.4v2.8h2.8v1.4h-2.8V19H9.3v-2.8H6.5v-1.4h2.8z"/>'),
    colLeft: I('<path d="M9 2h8v16H9zm1.5 1.5v13h5v-13zM3.8 6.5h1.4v2.8H8v1.4H5.2v2.8H3.8v-2.8H1v-1.4h2.8z"/>'),
    colRight: I('<path d="M3 2h8v16H3zm1.5 1.5v13h5v-13zM14.8 6.5h1.4v2.8H19v1.4h-2.8v2.8h-1.4v-2.8H12v-1.4h2.8z"/>'),
    delRow: I('<path d="M2 7h16v6H2zm1.5 1.5v3h13v-3z"/><path d="M12.5 13.5l1-1 2 2 2-2 1 1-2 2 2 2-1 1-2-2-2 2-1-1 2-2z"/>'),
    delCol: I('<path d="M7 2h6v16H7zm1.5 1.5v13h3v-13z"/><path d="M13.5 12.5l1-1 2 2 2-2 1 1-2 2 2 2-1 1-2-2-2 2-1-1 2-2z"/>'),
    delTable: I('<path d="M2 3h12v10H2zm1.5 1.5v3h4v-3zm5.5 0v3h3.5v-3zM3.5 9v2.5h4V9zm5.5 0v2.5h3.5V9z"/><path d="M12.5 13.5l1-1 2 2 2-2 1 1-2 2 2 2-1 1-2-2-2 2-1-1 2-2z"/>'),
    spaceBefore: I('<rect x="8" y="9" width="10" height="1.6"/><rect x="8" y="13" width="10" height="1.6"/><path d="M4.5 2L2 5h5z"/><rect x="3.8" y="4.5" width="1.4" height="5"/><rect x="2" y="10" width="5" height="1.4"/>'),
    spaceAfter: I('<rect x="8" y="5" width="10" height="1.6"/><rect x="8" y="9" width="10" height="1.6"/><path d="M4.5 18L2 15h5z"/><rect x="3.8" y="10.5" width="1.4" height="5"/><rect x="2" y="8.6" width="5" height="1.4"/>'),
    file: I('<path d="M5 2h7l4 4v12H5zm1.5 1.5v13h8V7h-3.5V3.5z"/>'),
  };

  const FONTS = ['Calibri', 'Calibri Light', 'Cambria', 'Arial', 'Arial Black', 'Times New Roman', 'Georgia', 'Garamond', 'Book Antiqua', 'Verdana', 'Tahoma', 'Trebuchet MS', 'Segoe UI', 'Century Gothic', 'Courier New', 'Comic Sans MS', 'Impact', 'Traditional Arabic', 'Simplified Arabic', 'Arabic Typesetting', 'Sakkal Majalla', 'Amiri', 'Andalus'];
  const SIZES = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];
  const THEME_COLORS = ['FFFFFF', '000000', 'E7E6E6', '44546A', '4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47'];
  const STD_COLORS = ['C00000', 'FF0000', 'FFC000', 'FFFF00', '92D050', '00B050', '00B0F0', '0070C0', '002060', '7030A0'];
  const HL_COLORS = ['FFFF00', '00FF00', '00FFFF', 'FF00FF', '0000FF', 'FF0000', '000080', '008080', '008000', '800080', '800000', '808000', '808080', 'C0C0C0', '000000'];
  const STYLES = [
    ['normal', 'Normal', 'font-size:11pt'],
    ['nospacing', 'Sans interligne', 'font-size:11pt'],
    ['h1', 'Titre 1', 'font-size:14pt;color:#2F5496'],
    ['h2', 'Titre 2', 'font-size:12pt;color:#2F5496'],
    ['h3', 'Titre 3', 'font-size:11pt;color:#1F3763'],
    ['title', 'Titre', 'font-size:20pt;font-family:Calibri Light'],
    ['subtitle', 'Sous-titre', 'font-size:11pt;color:#5A5A5A'],
    ['quote', 'Citation', 'font-size:11pt;font-style:italic;color:#404040'],
  ];
  const SYMBOLS = '© ® ™ € £ $ ¥ ° ± × ÷ ≈ ≠ ≤ ≥ ∞ √ ∑ π µ Ω α β ← → ↑ ↓ ↔ ⇒ ✓ ✗ • ◦ ▪ ■ □ ● ○ ◆ ★ ☆ ♥ ☎ ✉ ☺ § ¶ † ‡ « » “ ” ‘ ’ … – — ½ ¼ ¾ ² ³ ﷺ ﷻ ٪ ؟ ، ؛'.split(' ');

  /* ---------- host (Android) ---------- */
  const Host = window.Android || null;
  const host = (fn, ...a) => { try { if (Host && Host[fn]) return Host[fn](...a); } catch (e) { console.error(e); } return undefined; };

  /* ---------- selection ---------- */

  function inDoc(node) { return node && docEl && docEl.contains(node); }

  function rememberSelection() {
    const sel = getSelection();
    if (sel.rangeCount && inDoc(sel.anchorNode)) savedRange = sel.getRangeAt(0).cloneRange();
  }

  function restoreSelection() {
    if (!savedRange) return false;
    const sel = getSelection();
    sel.removeAllRanges();
    sel.addRange(savedRange);
    return true;
  }

  function range() {
    const sel = getSelection();
    if (sel.rangeCount && inDoc(sel.anchorNode)) return sel.getRangeAt(0);
    if (savedRange) { restoreSelection(); return savedRange; }
    return null;
  }

  function blockOf(node) {
    for (let n = node && node.nodeType === 3 ? node.parentNode : node; n && n !== docEl; n = n.parentNode) {
      if (n.tagName === 'P' || /^H[1-6]$/.test(n.tagName) || (n.tagName === 'DIV' && n.parentNode === docEl)) return n;
    }
    return null;
  }

  function selectedParas() {
    const r = range();
    if (!r) return [];
    if (r.collapsed) { const b = blockOf(r.startContainer); return b ? [b] : []; }
    const out = $$('p', docEl).filter(p => r.intersectsNode(p));
    if (!out.length) { const b = blockOf(r.startContainer); if (b) out.push(b); }
    return out;
  }

  /* ---------- undo / redo ---------- */

  function snapshot(force) {
    const now = Date.now();
    if (!force && now - lastSnap < 1200) return;
    lastSnap = now;
    undoStack.push(docEl.innerHTML);
    if (undoStack.length > 120) undoStack.shift();
    redoStack = [];
    updateUndoButtons();
  }

  function undo() {
    if (!undoStack.length) return;
    redoStack.push(docEl.innerHTML);
    docEl.innerHTML = undoStack.pop();
    lastSnap = 0;
    changed(true);
  }

  function redo() {
    if (!redoStack.length) return;
    undoStack.push(docEl.innerHTML);
    docEl.innerHTML = redoStack.pop();
    lastSnap = 0;
    changed(true);
  }

  function updateUndoButtons() {
    if (!ui) return;
    $('#qUndo', ui).disabled = !undoStack.length;
    $('#qRedo', ui).disabled = !redoStack.length;
  }

  let renumT = 0;
  function changed(skipSnapTime) {
    if (!dirty) { dirty = true; host('setDirty', true); }
    updateUndoButtons();
    clearTimeout(renumT);
    renumT = setTimeout(() => { model.renumber(); updateStatus(); }, 250);
    refreshRibbon();
  }

  // run a change with an undo point before it
  function act(fn) {
    restoreSelection();
    snapshot(true);
    fn();
    rememberSelection();
    changed();
  }

  /* ---------- text formatting ---------- */

  function exec(cmd, val, css = false) {
    act(() => {
      document.execCommand('styleWithCSS', false, css);
      document.execCommand(cmd, false, val);
    });
  }

  function convertSizeMarks() {
    for (const f of $$('font[size="7"]', docEl)) {
      const s = document.createElement('span');
      s.style.fontSize = (pendingSize || 11) + 'pt';
      while (f.firstChild) s.appendChild(f.firstChild);
      f.replaceWith(s);
      $$('[style]', s).forEach(e => { if (e.style.fontSize) e.style.fontSize = ''; });
    }
    for (const s of $$('span[style*="xxx-large"]', docEl)) {
      s.style.fontSize = (pendingSize || 11) + 'pt';
      $$('[style]', s).forEach(e => { if (e.style.fontSize) e.style.fontSize = ''; });
    }
  }

  function setSize(pt) {
    pendingSize = pt;
    act(() => {
      document.execCommand('styleWithCSS', false, false);
      document.execCommand('fontSize', false, '7');
      convertSizeMarks();
    });
  }

  function currentFmt() {
    const r = range();
    if (!r) return null;
    let n = r.startContainer;
    if (n.nodeType === 1 && n.childNodes[r.startOffset]) n = n.childNodes[r.startOffset];
    const el = n.nodeType === 3 ? n.parentElement : n;
    if (!inDoc(el)) return null;
    const cs = getComputedStyle(el);
    return {
      font: (cs.fontFamily || '').split(',')[0].replace(/["']/g, '').trim(),
      size: Math.round(parseFloat(cs.fontSize) * 0.75 * 2) / 2,
      el,
    };
  }

  function growFont(dir) {
    const f = currentFmt();
    const cur = f ? f.size : 11;
    let next;
    if (dir > 0) next = SIZES.find(s => s > cur) || cur + 10;
    else next = [...SIZES].reverse().find(s => s < cur) || Math.max(1, cur - 1);
    setSize(next);
  }

  // all text nodes inside the selection, split at the edges
  function selectedTextNodes() {
    const r = range();
    if (!r || r.collapsed) return [];
    let { startContainer: sc, startOffset: so, endContainer: ec, endOffset: eo } = r;
    if (ec.nodeType === 3 && eo < ec.length) ec.splitText(eo);
    if (sc.nodeType === 3 && so > 0) { sc = sc.splitText(so); if (ec === r.startContainer) ec = sc; so = 0; }
    const nr = document.createRange();
    nr.setStart(sc, so);
    if (ec.nodeType === 3) nr.setEnd(ec, ec.length); else nr.setEnd(ec, eo);
    const out = [];
    const walker = document.createTreeWalker(nr.commonAncestorContainer.nodeType === 3 ? nr.commonAncestorContainer.parentNode : nr.commonAncestorContainer, NodeFilter.SHOW_TEXT);
    for (let t = walker.nextNode(); t; t = walker.nextNode()) if (nr.intersectsNode(t) && t.data) out.push(t);
    const sel = getSelection();
    sel.removeAllRanges();
    sel.addRange(nr);
    return out;
  }

  function changeCase(mode) {
    act(() => {
      const nodes = selectedTextNodes();
      let startOfSentence = true;
      for (const t of nodes) {
        if (mode === 'upper') t.data = t.data.toLocaleUpperCase('fr');
        else if (mode === 'lower') t.data = t.data.toLocaleLowerCase('fr');
        else if (mode === 'title') t.data = t.data.toLocaleLowerCase('fr').replace(/(^|[\s(«"'-])(\p{L})/gu, (m, a, b) => a + b.toLocaleUpperCase('fr'));
        else if (mode === 'sentence') {
          let s = '';
          for (const ch of t.data.toLocaleLowerCase('fr')) {
            if (startOfSentence && /\p{L}/u.test(ch)) { s += ch.toLocaleUpperCase('fr'); startOfSentence = false; }
            else { s += ch; if (/[.!?]/.test(ch)) startOfSentence = true; }
          }
          t.data = s;
        }
      }
    });
  }

  // move the selected content of each paragraph out of its formatting wrappers
  function clearFormatting() {
    act(() => {
      const r = range();
      if (!r || r.collapsed) return;
      const paras = selectedParas();
      const inserted = [];
      for (const p of paras) {
        const sub = document.createRange();
        sub.selectNodeContents(p);
        if (p.contains(r.startContainer) || p === r.startContainer) sub.setStart(r.startContainer, r.startOffset);
        if (p.contains(r.endContainer) || p === r.endContainer) sub.setEnd(r.endContainer, r.endOffset);
        const frag = sub.extractContents();
        const marker = document.createTextNode('');
        sub.insertNode(marker);
        while (marker.parentNode !== p) {
          const parent = marker.parentNode;
          const right = parent.cloneNode(false);
          while (marker.nextSibling) right.appendChild(marker.nextSibling);
          parent.after(right);
          parent.after(marker);
          if (!right.childNodes.length) right.remove();
          if (!parent.childNodes.length) parent.remove();
        }
        const flat = [];
        const walk = n => {
          for (const c of [...n.childNodes]) {
            if (c.nodeType === 3) flat.push(document.createTextNode(c.data));
            else if (c.nodeType === 1 && (c.tagName === 'BR' || c.tagName === 'IMG' || c.classList.contains('opaque'))) flat.push(c);
            else if (c.nodeType === 1) walk(c);
          }
        };
        walk(frag);
        flat.forEach(n => { p.insertBefore(n, marker); inserted.push(n); });
        marker.remove();
        // clear paragraph style back to Normal like Word
      }
      if (inserted.length) {
        const nr = document.createRange();
        nr.setStartBefore(inserted[0]);
        nr.setEndAfter(inserted[inserted.length - 1]);
        const sel = getSelection(); sel.removeAllRanges(); sel.addRange(nr);
      }
    });
  }

  // format painter: copy the look of the caret position, paste on the next selection
  function startPainter() {
    const f = currentFmt();
    if (!f) return;
    const cs = getComputedStyle(f.el);
    let u = false, s = false;
    for (let e = f.el; e && e !== docEl; e = e.parentElement) {
      const d = getComputedStyle(e).textDecorationLine || '';
      if (d.includes('underline')) u = true;
      if (d.includes('line-through')) s = true;
    }
    painter = {
      b: (parseInt(cs.fontWeight, 10) || 400) >= 600, i: cs.fontStyle === 'italic', u, s,
      size: f.size, font: f.font, color: cs.color,
    };
    $('#bPainter', ui).classList.add('on');
    toast('Sélectionnez le texte à mettre en forme');
  }

  function applyPainter() {
    const p = painter;
    painter = null;
    $('#bPainter', ui).classList.remove('on');
    act(() => {
      document.execCommand('styleWithCSS', false, true);
      const st = () => document.queryCommandState.bind(document);
      if (document.queryCommandState('bold') !== p.b) document.execCommand('bold');
      if (document.queryCommandState('italic') !== p.i) document.execCommand('italic');
      if (document.queryCommandState('underline') !== p.u) document.execCommand('underline');
      if (document.queryCommandState('strikeThrough') !== p.s) document.execCommand('strikeThrough');
      document.execCommand('fontName', false, p.font);
      document.execCommand('foreColor', false, p.color);
      pendingSize = p.size;
      document.execCommand('styleWithCSS', false, false);
      document.execCommand('fontSize', false, '7');
      convertSizeMarks();
    });
  }

  /* ---------- paragraph formatting ---------- */

  function paraAct(fn) {
    act(() => {
      for (const p of selectedParas()) { fn(p); model.refreshPara(p); }
      model.renumber();
    });
  }

  function align(visual) {
    paraAct(p => {
      const rtl = p.dir === 'rtl';
      let v = visual;
      if (visual === 'left') v = rtl ? 'end' : 'start';
      else if (visual === 'right') v = rtl ? 'start' : 'end';
      else if (visual === 'justify') v = 'both';
      p.dataset.jc = v;
    });
  }

  function setDir(rtl) {
    paraAct(p => {
      const was = getComputedStyle(p).textAlign;
      p.dataset.bidi = rtl ? '1' : '0';
      // Word flips the alignment with the direction for start/end aligned text
      if (!p.dataset.jc || p.dataset.jc === 'start' || p.dataset.jc === 'end') p.dataset.jc = 'start';
    });
  }

  function lineSpacing(mult) {
    paraAct(p => { p.dataset.line = Math.round(mult * 240); p.dataset.lineRule = 'auto'; });
  }

  function paraSpacing(which, deltaPt, absolute) {
    paraAct(p => {
      const { ppr } = model.effectivePPr(p);
      const cur = ((ppr.spacing || {})[which] || 0) / 20;
      const v = absolute != null ? absolute : Math.max(0, cur + deltaPt);
      p.dataset[which] = Math.round(v * 20);
    });
  }

  function indent(dir) {
    paraAct(p => {
      const { ppr } = model.effectivePPr(p);
      if (ppr.numPr && ppr.numPr.numId && ppr.numPr.numId !== '0' && (p.dataset.list || p.dataset.list === undefined) && p.dataset.list !== 'none' && p.dataset.list) {
        p.dataset.ilvl = Math.max(0, Math.min(8, (+p.dataset.ilvl || 0) + dir));
        return;
      }
      const cur = (ppr.ind && ppr.ind.left) || 0;
      p.dataset.indl = Math.max(0, cur + dir * 709);
    });
  }

  function paraIndent(which, cm) {
    paraAct(p => { p.dataset[which] = Math.round(cm * 567); });
  }

  function toggleList(kind) {
    const paras = selectedParas();
    const all = paras.length && paras.every(p => p.dataset.list === kind);
    paraAct(p => {
      p.dataset.list = all ? 'none' : kind;
      if (all) { delete p.dataset.ilvl; }
    });
  }

  function shadePara(hex) {
    paraAct(p => { p.dataset.shd = hex || ''; });
  }

  function applyStyle(key) {
    const id = model.ensureStyle(key);
    paraAct(p => { p.dataset.pstyle = id; });
  }

  /* ---------- insert ---------- */

  function insertNodeAtCaret(node) {
    const r = range();
    if (!r) { docEl.lastElementChild.appendChild(node); return; }
    r.deleteContents();
    r.insertNode(node);
    const nr = document.createRange();
    nr.setStartAfter(node);
    nr.collapse(true);
    const sel = getSelection(); sel.removeAllRanges(); sel.addRange(nr);
  }

  function newPara(textOrNull) {
    const p = document.createElement('p');
    if (textOrNull) p.textContent = textOrNull; else p.appendChild(document.createElement('br'));
    return p;
  }

  function insertTable(rows, cols) {
    act(() => {
      const t = document.createElement('table');
      t.className = 'bordered';
      const tb = t.createTBody();
      for (let r = 0; r < rows; r++) {
        const tr = tb.insertRow();
        for (let c = 0; c < cols; c++) {
          const td = tr.insertCell();
          const p = newPara();
          td.appendChild(p);
        }
      }
      const cur = selectedParas()[0];
      const after = newPara();
      if (cur && cur.parentNode) { cur.after(t); t.after(after); }
      else { docEl.append(t, after); }
      $$('p', t).concat([after]).forEach(p => model.refreshPara(p));
      const first = $('td p', t);
      const nr = document.createRange(); nr.setStart(first, 0); nr.collapse(true);
      getSelection().removeAllRanges(); getSelection().addRange(nr);
    });
  }

  function insertPageBreak() {
    act(() => {
      const s = document.createElement('span');
      s.className = 'opaque pgbreak';
      s.contentEditable = 'false';
      s.dataset.gen = 'page';
      s.textContent = 'Saut de page';
      insertNodeAtCaret(s);
    });
  }

  function insertText(t) {
    restoreSelection();
    snapshot(true);
    document.execCommand('insertText', false, t);
    rememberSelection();
    changed();
  }

  function insertImage(dataUrl, w, hgt) {
    act(() => {
      const img = document.createElement('img');
      img.src = dataUrl;
      img.dataset.w = w; img.dataset.h = hgt;
      const maxW = model.contentWidthPx();
      img.style.width = Math.min(w, maxW) + 'px';
      insertNodeAtCaret(img);
    });
  }

  /* ---------- tables ---------- */

  function cellCtx() {
    const r = range();
    if (!r) return null;
    const n = r.startContainer.nodeType === 3 ? r.startContainer.parentElement : r.startContainer;
    const td = n.closest && n.closest('td,th');
    if (!td || !inDoc(td)) return null;
    const tr = td.parentElement, table = td.closest('table');
    return { td, tr, table, col: [...tr.cells].indexOf(td) };
  }

  function emptyCell() {
    const td = document.createElement('td');
    const p = newPara();
    td.appendChild(p);
    model.refreshPara(p);
    return td;
  }

  function tableOp(op) {
    const c = cellCtx();
    if (!c) return toast('Placez le curseur dans un tableau');
    act(() => {
      const { tr, table, col } = c;
      if (op === 'rowAbove' || op === 'rowBelow') {
        const nr = document.createElement('tr');
        for (const cell of tr.cells) { const td = emptyCell(); if (cell.colSpan > 1) td.colSpan = cell.colSpan; nr.appendChild(td); }
        op === 'rowAbove' ? tr.before(nr) : tr.after(nr);
      } else if (op === 'colLeft' || op === 'colRight') {
        for (const row of table.rows) {
          const ref = row.cells[Math.min(col, row.cells.length - 1)];
          const td = emptyCell();
          if (!ref) row.appendChild(td); else op === 'colLeft' ? ref.before(td) : ref.after(td);
        }
      } else if (op === 'delRow') {
        if (table.rows.length <= 1) table.remove(); else tr.remove();
      } else if (op === 'delCol') {
        let any = false;
        for (const row of [...table.rows]) { const cell = row.cells[col]; if (cell) cell.remove(); if (row.cells.length) any = true; }
        if (!any) table.remove();
      } else if (op === 'delTable') {
        const after = table.nextElementSibling;
        table.remove();
        if (after) { const r2 = document.createRange(); r2.setStart(after, 0); r2.collapse(true); getSelection().removeAllRanges(); getSelection().addRange(r2); }
      }
    });
  }

  /* ---------- find / replace ---------- */

  function find(text, back) {
    if (!text) return false;
    docEl.focus();
    let ok = window.find(text, false, !!back, true, false, false, false);
    if (ok && !inDoc(getSelection().anchorNode)) ok = window.find(text, false, !!back, true, false, false, false);
    rememberSelection();
    return ok;
  }

  function replaceOne(a, b) {
    const sel = getSelection();
    if (sel.rangeCount && sel.toString().toLowerCase() === a.toLowerCase() && inDoc(sel.anchorNode)) {
      snapshot(true);
      document.execCommand('insertText', false, b);
      changed();
    }
    return find(a);
  }

  function replaceAll(a, b) {
    if (!a) return 0;
    snapshot(true);
    let n = 0;
    const re = new RegExp(a.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'gi');
    const walker = document.createTreeWalker(docEl, NodeFilter.SHOW_TEXT);
    const nodes = [];
    for (let t = walker.nextNode(); t; t = walker.nextNode()) nodes.push(t);
    for (const t of nodes) {
      const v = t.data.replace(re, () => { n++; return b; });
      if (v !== t.data) t.data = v;
    }
    if (n) changed();
    return n;
  }

  /* ---------- page / view ---------- */

  function layoutPage() {
    const pg = model.pageInfo();
    const tw = v => v / 15; // twips -> css px
    if (viewMode === 'page') {
      pageEl.classList.remove('mobile');
      pageEl.style.width = tw(pg.w) + 'px';
      pageEl.style.minHeight = tw(pg.h) + 'px';
      docEl.style.padding = `${tw(pg.top)}px ${tw(pg.right)}px ${tw(pg.bottom)}px ${tw(pg.left)}px`;
    } else {
      pageEl.classList.add('mobile');
      pageEl.style.width = '';
      pageEl.style.minHeight = '';
      docEl.style.padding = '14px 12px 40px';
    }
    applyZoom();
  }

  function fitZoom() {
    const avail = $('#edCanvas', ui).clientWidth - 16;
    const w = model.pageInfo().w / 15;
    return viewMode === 'page' ? Math.max(0.2, Math.min(1, avail / w)) : 1;
  }

  function applyZoom() {
    pageEl.style.zoom = zoom;
    const z = $('#zoomPct', ui);
    if (z) z.textContent = Math.round(zoom * 100) + ' %';
  }

  function setZoom(z) { zoom = Math.max(0.25, Math.min(4, z)); applyZoom(); }

  function setView(mode) {
    viewMode = mode;
    layoutPage();
    zoom = fitZoom();
    applyZoom();
    refreshRibbon();
  }

  function setPage(o) {
    snapshot(true);
    model.setPage(o);
    layoutPage();
    zoom = Math.min(zoom, fitZoom());
    applyZoom();
    changed();
  }

  /* ---------- statistics ---------- */

  function stats() {
    const text = docEl.innerText || '';
    const words = (text.match(/[\p{L}\p{N}][\p{L}\p{N}'’\-]*/gu) || []).length;
    const chars = text.replace(/\n/g, '').length;
    const charsNoSp = text.replace(/\s/g, '').length;
    const paras = $$('p', docEl).filter(p => p.textContent.trim()).length;
    const pg = model.pageInfo();
    const contentH = (pg.h - pg.top - pg.bottom) / 15;
    const pages = Math.max(1, Math.ceil((docEl.scrollHeight - (pg.top + pg.bottom) / 15) / contentH));
    return { words, chars, charsNoSp, paras, pages };
  }

  function updateStatus() {
    if (!ui) return;
    const s = stats();
    $('#stWords', ui).textContent = `${s.words} mot${s.words > 1 ? 's' : ''}`;
    $('#stPages', ui).textContent = viewMode === 'page' ? `≈ ${s.pages} page${s.pages > 1 ? 's' : ''}` : 'Mode mobile';
  }

  /* ---------- UI building ---------- */

  function toast(msg) {
    const t = h('div', { class: 'ed-toast' }, msg);
    document.body.appendChild(t);
    setTimeout(() => t.classList.add('show'), 10);
    setTimeout(() => { t.classList.remove('show'); setTimeout(() => t.remove(), 300); }, 2200);
  }

  function closePopups() { $$('.ed-pop').forEach(p => p.remove()); }

  function popup(anchor, content, cls = '') {
    closePopups();
    const pop = h('div', { class: 'ed-pop ' + cls }, content);
    document.body.appendChild(pop);
    const r = anchor.getBoundingClientRect();
    const vw = document.documentElement.clientWidth;
    pop.style.top = (r.bottom + 4) + 'px';
    const w = pop.offsetWidth;
    pop.style.left = Math.max(4, Math.min(vw - w - 4, r.left)) + 'px';
    const maxH = window.innerHeight - r.bottom - 12;
    pop.style.maxHeight = Math.max(160, maxH) + 'px';
    setTimeout(() => document.addEventListener('pointerdown', function off(e) {
      if (!pop.contains(e.target)) { pop.remove(); document.removeEventListener('pointerdown', off, true); }
    }, true), 0);
    return pop;
  }

  function dialog(title, body, buttons) {
    closePopups();
    const back = h('div', { class: 'ed-dlg-back' });
    const box = h('div', { class: 'ed-dlg' }, h('div', { class: 'ed-dlg-title' }, title), body);
    const row = h('div', { class: 'ed-dlg-btns' });
    const close = () => back.remove();
    for (const [label, fn, primary] of buttons) {
      row.appendChild(h('button', { class: primary ? 'primary' : '', onclick: () => { if (fn && fn() === false) return; close(); } }, label));
    }
    box.appendChild(row);
    back.appendChild(box);
    back.addEventListener('click', e => { if (e.target === back) close(); });
    document.body.appendChild(back);
    const inp = $('input', box);
    if (inp) setTimeout(() => inp.focus(), 50);
    return { close, box };
  }

  // tool button
  function tb(icon, title, fn, opts = {}) {
    const b = h('button', { class: 'tb' + (opts.big ? ' big' : '') + (opts.cls ? ' ' + opts.cls : ''), title, 'aria-label': title, id: opts.id || null });
    b.innerHTML = (opts.text ? `<span class="tb-txt" style="${opts.textStyle || ''}">${opts.text}</span>` : icon || '') + (opts.big ? `<span class="tb-label">${opts.label || title}</span>` : '') + (opts.drop ? '<span class="tb-drop">▾</span>' : '');
    b.addEventListener('click', e => { e.preventDefault(); fn(b, e); });
    return b;
  }

  function group(caption, ...rows) {
    return h('div', { class: 'grp' },
      h('div', { class: 'grp-body' }, rows.map(r => Array.isArray(r) ? h('div', { class: 'grp-row' }, r) : r)),
      h('div', { class: 'grp-cap' }, caption));
  }

  function colorGrid(onPick, withAuto, autoLabel, colors) {
    const wrap = h('div', { class: 'cgrid' });
    if (withAuto) wrap.appendChild(h('button', { class: 'cauto', onclick: () => { closePopups(); onPick(null); } }, autoLabel || 'Automatique'));
    const grid = h('div', { class: 'cg' });
    for (const c of colors || THEME_COLORS.concat(STD_COLORS)) {
      grid.appendChild(h('button', { class: 'csw', style: `background:#${c}`, title: '#' + c, onclick: () => { closePopups(); onPick(c); } }));
    }
    wrap.appendChild(grid);
    return wrap;
  }

  function menu(anchor, items) {
    const list = h('div', { class: 'menu' });
    for (const it of items) {
      if (it === '-') { list.appendChild(h('div', { class: 'msep' })); continue; }
      const [label, fn, style, active] = it;
      const b = h('button', { class: 'mi' + (active ? ' on' : ''), onclick: () => { closePopups(); fn(); } });
      b.innerHTML = `<span style="${style || ''}">${label}</span>`;
      list.appendChild(b);
    }
    return popup(anchor, list);
  }

  const TABS = ['Fichier', 'Accueil', 'Insertion', 'Mise en page', 'Affichage', 'Révision', 'Tableau'];
  let curTab = 'Accueil';
  let collapsed = false;

  function buildRibbon() {
    const tabs = {};
    // ----- Accueil -----
    const fontBox = h('button', { class: 'combo font', id: 'cFont' }, h('span', { class: 'cv' }, 'Calibri'), h('span', { class: 'tb-drop' }, '▾'));
    fontBox.onclick = () => menu(fontBox, FONTS.map(f => [f, () => exec('fontName', f, true), `font-family:${DocxModel.fontStack(f)}`]));
    const sizeBox = h('button', { class: 'combo size', id: 'cSize' }, h('span', { class: 'cv' }, '11'), h('span', { class: 'tb-drop' }, '▾'));
    sizeBox.onclick = () => {
      const custom = h('div', { class: 'size-custom' }, h('input', { type: 'number', min: '1', max: '400', step: '0.5', placeholder: 'Taille' }),
        h('button', { onclick: e => { const v = parseFloat(e.target.previousSibling.value); closePopups(); if (v > 0) setSize(v); } }, 'OK'));
      const pop = menu(sizeBox, SIZES.map(s => [String(s), () => setSize(s)]));
      pop.prepend(custom);
    };
    tabs['Accueil'] = [
      group('Presse-papiers',
        h('div', { class: 'grp-col' },
          tb(ICON.paste, 'Coller', () => {
            const t = host('clipboardText');
            if (t != null) { insertText(t); return; }
            if (navigator.clipboard && navigator.clipboard.readText) navigator.clipboard.readText().then(insertText).catch(() => toast('Appui long dans le texte → Coller'));
          }, { big: true })),
        h('div', { class: 'grp-col' },
          tb(ICON.cut, 'Couper', () => exec('cut')),
          tb(ICON.copy, 'Copier', () => { restoreSelection(); document.execCommand('copy'); toast('Copié'); }),
          tb(ICON.brush, 'Reproduire la mise en forme', () => (painter ? (painter = null, $('#bPainter', ui).classList.remove('on')) : startPainter()), { id: 'bPainter' }))),
      group('Police',
        [fontBox, sizeBox,
          tb('', 'Augmenter la taille de police', () => growFont(1), { text: 'A<sup>▲</sup>' }),
          tb('', 'Réduire la taille de police', () => growFont(-1), { text: 'A<sup>▼</sup>', textStyle: 'font-size:13px' }),
          tb('', 'Modifier la casse', b => menu(b, [
            ['Majuscule en début de phrase.', () => changeCase('sentence')],
            ['minuscules', () => changeCase('lower')],
            ['MAJUSCULES', () => changeCase('upper')],
            ['1re Lettre Des Mots En Majuscule', () => changeCase('title')],
          ]), { text: 'Aa', drop: true }),
          tb(ICON.eraser, 'Effacer toute la mise en forme', clearFormatting)],
        [tb('', 'Gras', () => exec('bold'), { text: 'G', textStyle: 'font-weight:700', id: 'bBold' }),
          tb('', 'Italique', () => exec('italic'), { text: 'I', textStyle: 'font-style:italic;font-family:serif', id: 'bItalic' }),
          tb('', 'Souligné', () => exec('underline'), { text: 'S', textStyle: 'text-decoration:underline', id: 'bUnder' }),
          tb('', 'Barré', () => exec('strikeThrough'), { text: 'abc', textStyle: 'text-decoration:line-through;font-size:12px', id: 'bStrike' }),
          tb('', 'Indice', () => exec('subscript'), { text: 'x<sub>2</sub>', id: 'bSub' }),
          tb('', 'Exposant', () => exec('superscript'), { text: 'x<sup>2</sup>', id: 'bSup' }),
          tb('', 'Couleur de surbrillance du texte', b => popup(b, colorGrid(c => exec('hiliteColor', c ? '#' + c : 'transparent', true), true, 'Aucune couleur', HL_COLORS)), { text: '<span class="hl-ico">ab</span>', drop: true }),
          tb('', 'Couleur de police', b => popup(b, colorGrid(c => exec('foreColor', '#' + (c || '000000'), true), true)), { text: '<span class="fc-ico">A</span>', drop: true })]),
      group('Paragraphe',
        [tb(ICON.bullets, 'Puces', () => toggleList('bullet'), { id: 'bBullets' }),
          tb(ICON.numbers, 'Numérotation', () => toggleList('number'), { id: 'bNumbers' }),
          tb(ICON.indentLess, 'Diminuer le retrait', () => indent(-1)),
          tb(ICON.indentMore, 'Augmenter le retrait', () => indent(1)),
          tb(ICON.ltr, 'Texte de gauche à droite', () => setDir(false), { id: 'bLtr' }),
          tb(ICON.rtl, 'Texte de droite à gauche', () => setDir(true), { id: 'bRtl' })],
        [tb(ICON.alignLeft, 'Aligner à gauche', () => align('left'), { id: 'aLeft' }),
          tb(ICON.alignCenter, 'Centrer', () => align('center'), { id: 'aCenter' }),
          tb(ICON.alignRight, 'Aligner à droite', () => align('right'), { id: 'aRight' }),
          tb(ICON.justify, 'Justifier', () => align('justify'), { id: 'aJustify' }),
          tb(ICON.lineSpacing, 'Interligne et espacement de paragraphe', b => menu(b, [
            ...[1, 1.15, 1.5, 2, 2.5, 3].map(v => [v.toFixed(v % 1 ? 2 : 1).replace('.', ','), () => lineSpacing(v)]),
            '-',
            ['Ajouter un espace avant le paragraphe', () => paraSpacing('before', 12)],
            ['Supprimer l\'espace avant le paragraphe', () => paraSpacing('before', 0, 0)],
            ['Ajouter un espace après le paragraphe', () => paraSpacing('after', 8)],
            ['Supprimer l\'espace après le paragraphe', () => paraSpacing('after', 0, 0)],
          ]), { drop: true }),
          tb(ICON.shading, 'Trame de fond', b => popup(b, colorGrid(c => shadePara(c), true, 'Aucune couleur')), { drop: true })]),
      group('Styles', h('div', { class: 'styles-gal' }, STYLES.map(([k, label, css]) =>
        h('button', { class: 'sty', 'data-style': k, onclick: () => applyStyle(k) }, h('span', { style: css }, label))))),
      group('Édition', h('div', { class: 'grp-col' },
        tb(ICON.find, 'Rechercher', openFind, { cls: 'wide', text: '' }),
        tb(ICON.replace, 'Remplacer', () => openFind(true)),
        tb(ICON.selectAll, 'Sélectionner tout', () => { docEl.focus(); document.execCommand('selectAll'); rememberSelection(); }))),
    ];
    // ----- Insertion -----
    tabs['Insertion'] = [
      group('Pages', h('div', { class: 'grp-col' }, tb(ICON.pageBreak, 'Saut de page', insertPageBreak, { big: true }))),
      group('Tableaux', h('div', { class: 'grp-col' }, tb(ICON.table, 'Tableau', b => popup(b, tablePicker()), { big: true, drop: true }))),
      group('Illustrations', h('div', { class: 'grp-col' }, tb(ICON.image, 'Images', () => {
        rememberSelection();
        if (Host && Host.pickImage) Host.pickImage();
        else pickImageBrowser();
      }, { big: true }))),
      group('Liens', h('div', { class: 'grp-col' }, tb(ICON.link, 'Lien', insertLinkDialog, { big: true }))),
      group('Texte', h('div', { class: 'grp-col' }, tb(ICON.date, 'Date et heure', b => {
        const d = new Date();
        menu(b, [
          [d.toLocaleDateString('fr-FR'), () => insertText(d.toLocaleDateString('fr-FR'))],
          [d.toLocaleDateString('fr-FR', { weekday: 'long', day: 'numeric', month: 'long', year: 'numeric' }), () => insertText(d.toLocaleDateString('fr-FR', { weekday: 'long', day: 'numeric', month: 'long', year: 'numeric' }))],
          [d.toLocaleDateString('fr-FR', { day: 'numeric', month: 'long', year: 'numeric' }), () => insertText(d.toLocaleDateString('fr-FR', { day: 'numeric', month: 'long', year: 'numeric' }))],
          [d.toLocaleTimeString('fr-FR', { hour: '2-digit', minute: '2-digit' }), () => insertText(d.toLocaleTimeString('fr-FR', { hour: '2-digit', minute: '2-digit' }))],
        ]);
      }, { big: true }))),
      group('Symboles', h('div', { class: 'grp-col' }, tb(ICON.symbol, 'Symbole', b => {
        const g = h('div', { class: 'symgrid' }, SYMBOLS.map(s => h('button', { onclick: () => { closePopups(); insertText(s); } }, s)));
        popup(b, g);
      }, { big: true, drop: true }))),
    ];
    // ----- Mise en page -----
    const cm = tw => (tw / 567).toFixed(2).replace('.', ',') + ' cm';
    tabs['Mise en page'] = [
      group('Mise en page',
        h('div', { class: 'grp-col' }, tb(ICON.margins, 'Marges', b => {
          const pg = model.pageInfo();
          menu(b, [
            [`Normales — H ${cm(1417)} G ${cm(1417)}`, () => setPage({ top: 1417, bottom: 1417, left: 1417, right: 1417 })],
            [`Étroites — ${cm(720)}`, () => setPage({ top: 720, bottom: 720, left: 720, right: 720 })],
            [`Modérées — H ${cm(1440)} G ${cm(1080)}`, () => setPage({ top: 1440, bottom: 1440, left: 1080, right: 1080 })],
            [`Larges — G/D ${cm(2880)}`, () => setPage({ top: 1440, bottom: 1440, left: 2880, right: 2880 })],
            '-',
            ['Marges personnalisées…', () => marginsDialog()],
          ]);
        }, { big: true, drop: true })),
        h('div', { class: 'grp-col' }, tb(ICON.orientation, 'Orientation', b => {
          const pg = model.pageInfo();
          menu(b, [
            ['Portrait', () => { if (pg.w > pg.h) setPage({ w: pg.h, h: pg.w, orient: 'portrait' }); }, '', pg.w <= pg.h],
            ['Paysage', () => { if (pg.w < pg.h) setPage({ w: pg.h, h: pg.w, orient: 'landscape' }); }, '', pg.w > pg.h],
          ]);
        }, { big: true, drop: true })),
        h('div', { class: 'grp-col' }, tb(ICON.size, 'Taille', b => {
          const pg = model.pageInfo();
          const land = pg.w > pg.h;
          const S = (w, hh) => land ? { w: hh, h: w } : { w, h: hh };
          menu(b, [
            ['A4 — 21 x 29,7 cm', () => setPage(S(11906, 16838))],
            ['A5 — 14,8 x 21 cm', () => setPage(S(8391, 11906))],
            ['A3 — 29,7 x 42 cm', () => setPage(S(16838, 23811))],
            ['Lettre US — 21,59 x 27,94 cm', () => setPage(S(12240, 15840))],
            ['Legal — 21,59 x 35,56 cm', () => setPage(S(12240, 20160))],
          ]);
        }, { big: true, drop: true }))),
      group('Paragraphe',
        [h('span', { class: 'lbl' }, 'Retrait'),
          tb('', 'Retrait à gauche', b => numberDialog('Retrait à gauche (cm)', v => paraIndent('indl', v)), { text: '⇤ Gauche' }),
          tb('', 'Retrait à droite', b => numberDialog('Retrait à droite (cm)', v => paraIndent('indr', v)), { text: 'Droite ⇥' })],
        [h('span', { class: 'lbl' }, 'Espacement'),
          tb(ICON.spaceBefore, 'Espacement avant', b => menu(b, [0, 6, 12, 18, 24].map(v => [v + ' pt', () => paraSpacing('before', 0, v)])), { drop: true }),
          tb(ICON.spaceAfter, 'Espacement après', b => menu(b, [0, 6, 8, 12, 18, 24].map(v => [v + ' pt', () => paraSpacing('after', 0, v)])), { drop: true }),
          tb('', 'Retrait de première ligne', b => menu(b, [
            ['Aucun', () => paraAct(p => { p.dataset.first = '0'; })],
            ['Première ligne 1,25 cm', () => paraAct(p => { p.dataset.first = '709'; })],
            ['Suspendu 1,25 cm', () => paraAct(p => { p.dataset.first = '-709'; })],
          ]), { text: '1<sup>re</sup> ligne', drop: true })]),
    ];
    // ----- Affichage -----
    tabs['Affichage'] = [
      group('Affichages',
        h('div', { class: 'grp-col' }, tb(ICON.read, 'Mode Lecture', readingMode, { big: true })),
        h('div', { class: 'grp-col' }, tb(ICON.pageView, 'Page', () => setView('page'), { big: true, id: 'vPage' })),
        h('div', { class: 'grp-col' }, tb(ICON.mobileView, 'Mobile', () => setView('mobile'), { big: true, id: 'vMobile' }))),
      group('Zoom',
        h('div', { class: 'grp-col' }, tb(ICON.zoomIn, 'Zoom +', () => setZoom(zoom * 1.25), { big: true })),
        h('div', { class: 'grp-col' }, tb(ICON.zoomOut, 'Zoom −', () => setZoom(zoom / 1.25), { big: true })),
        h('div', { class: 'grp-col' }, tb('', '100 %', () => setZoom(1), { big: true, text: '100' })),
        h('div', { class: 'grp-col' }, tb(ICON.fitWidth, 'Largeur de page', () => setZoom(fitZoom()), { big: true }))),
    ];
    // ----- Révision -----
    tabs['Révision'] = [
      group('Vérification', h('div', { class: 'grp-col' }, tb(ICON.stats, 'Statistiques', showStats, { big: true }))),
      group('Rechercher', h('div', { class: 'grp-col' }, tb(ICON.find, 'Rechercher', () => openFind(false), { big: true })),
        h('div', { class: 'grp-col' }, tb(ICON.replace, 'Remplacer', () => openFind(true), { big: true }))),
    ];
    // ----- Tableau (contextual) -----
    tabs['Tableau'] = [
      group('Lignes et colonnes',
        h('div', { class: 'grp-col' }, tb(ICON.rowAbove, 'Insérer au-dessus', () => tableOp('rowAbove'), { big: true })),
        h('div', { class: 'grp-col' }, tb(ICON.rowBelow, 'Insérer en dessous', () => tableOp('rowBelow'), { big: true })),
        h('div', { class: 'grp-col' }, tb(ICON.colLeft, 'Insérer à gauche', () => tableOp('colLeft'), { big: true })),
        h('div', { class: 'grp-col' }, tb(ICON.colRight, 'Insérer à droite', () => tableOp('colRight'), { big: true }))),
      group('Supprimer',
        h('div', { class: 'grp-col' }, tb(ICON.delRow, 'Supprimer la ligne', () => tableOp('delRow'), { big: true })),
        h('div', { class: 'grp-col' }, tb(ICON.delCol, 'Supprimer la colonne', () => tableOp('delCol'), { big: true })),
        h('div', { class: 'grp-col' }, tb(ICON.delTable, 'Supprimer le tableau', () => tableOp('delTable'), { big: true }))),
      group('Trame', h('div', { class: 'grp-col' }, tb(ICON.shading, 'Trame de la cellule', b => popup(b, colorGrid(c => {
        const ctx = cellCtx(); if (!ctx) return;
        act(() => { ctx.td.style.backgroundColor = c ? '#' + c : ''; ctx.td.dataset.shd = c || ''; });
      }, true, 'Aucune couleur')), { big: true, drop: true }))),
    ];
    return tabs;
  }

  function tablePicker() {
    const box = h('div', { class: 'tpick' });
    const label = h('div', { class: 'tpick-l' }, 'Insérer un tableau');
    const grid = h('div', { class: 'tpick-g' });
    let sel = [0, 0];
    for (let r = 0; r < 8; r++) for (let c = 0; c < 8; c++) {
      const cell = h('div', { class: 'tpc', 'data-r': r, 'data-c': c });
      grid.appendChild(cell);
    }
    const mark = (r, c) => {
      sel = [r, c];
      for (const x of grid.children) x.classList.toggle('on', +x.dataset.r <= r && +x.dataset.c <= c);
      label.textContent = `Tableau ${c + 1} x ${r + 1}`;
    };
    const fromEvt = e => {
      const t = document.elementFromPoint(e.clientX, e.clientY);
      if (t && t.classList.contains('tpc')) mark(+t.dataset.r, +t.dataset.c);
    };
    grid.addEventListener('pointerdown', e => { e.preventDefault(); fromEvt(e); grid.setPointerCapture(e.pointerId); });
    grid.addEventListener('pointermove', fromEvt);
    grid.addEventListener('pointerup', () => { closePopups(); insertTable(sel[0] + 1, sel[1] + 1); });
    box.append(label, grid);
    return box;
  }

  function numberDialog(title, fn) {
    const inp = h('input', { type: 'number', step: '0.1', min: '0', value: '0' });
    dialog(title, h('div', { class: 'ed-dlg-body' }, inp), [['Annuler'], ['OK', () => fn(parseFloat(inp.value) || 0), true]]);
  }

  function marginsDialog() {
    const pg = model.pageInfo();
    const f = {};
    const row = (k, label) => h('label', { class: 'frow' }, h('span', {}, label), f[k] = h('input', { type: 'number', step: '0.1', min: '0', value: (pg[k] / 567).toFixed(2) }), ' cm');
    const body = h('div', { class: 'ed-dlg-body' }, row('top', 'Haut'), row('bottom', 'Bas'), row('left', 'Gauche'), row('right', 'Droite'));
    dialog('Marges', body, [['Annuler'], ['OK', () => setPage({
      top: Math.round(+f.top.value * 567), bottom: Math.round(+f.bottom.value * 567),
      left: Math.round(+f.left.value * 567), right: Math.round(+f.right.value * 567),
    }), true]]);
  }

  function insertLinkDialog() {
    rememberSelection();
    const sel = getSelection().toString();
    const url = h('input', { type: 'url', placeholder: 'https://…' });
    const txt = h('input', { type: 'text', value: sel, placeholder: 'Texte à afficher' });
    dialog('Insérer un lien', h('div', { class: 'ed-dlg-body' },
      h('label', { class: 'frow col' }, 'Adresse', url), h('label', { class: 'frow col' }, 'Texte à afficher', txt)),
      [['Annuler'], ['OK', () => {
        let u = url.value.trim();
        if (!u) return false;
        if (!/^[a-z]+:/i.test(u)) u = 'https://' + u;
        act(() => {
          if (sel && txt.value === sel) document.execCommand('createLink', false, u);
          else {
            const a = document.createElement('a');
            a.href = u; a.textContent = txt.value || u;
            insertNodeAtCaret(a);
          }
        });
      }, true]]);
  }

  function showStats() {
    const s = stats();
    const row = (a, b) => h('div', { class: 'srow' }, h('span', {}, a), h('b', {}, String(b)));
    dialog('Statistiques', h('div', { class: 'ed-dlg-body' },
      row('Pages (approx.)', s.pages), row('Mots', s.words), row('Caractères (espaces non compris)', s.charsNoSp),
      row('Caractères (espaces compris)', s.chars), row('Paragraphes', s.paras)), [['Fermer', null, true]]);
  }

  let findBar = null;
  function openFind(withReplace) {
    rememberSelection();
    if (findBar) findBar.remove();
    const q = h('input', { type: 'search', placeholder: 'Rechercher', value: getSelection().toString().slice(0, 80) });
    const rep = h('input', { type: 'text', placeholder: 'Remplacer par' });
    const info = h('span', { class: 'finfo' });
    const go = back => { const ok = find(q.value, back); info.textContent = ok ? '' : 'Introuvable'; };
    q.addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); go(false); } });
    findBar = h('div', { class: 'findbar' },
      h('div', { class: 'frow1' }, q,
        h('button', { title: 'Précédent', onclick: () => go(true) }, '▲'),
        h('button', { title: 'Suivant', onclick: () => go(false) }, '▼'),
        h('button', { title: 'Fermer', onclick: () => { findBar.remove(); findBar = null; } }, '✕')),
      withReplace ? h('div', { class: 'frow1' }, rep,
        h('button', { onclick: () => { const ok = replaceOne(q.value, rep.value); info.textContent = ok ? '' : 'Terminé'; } }, 'Remplacer'),
        h('button', { onclick: () => { const n = replaceAll(q.value, rep.value); info.textContent = `${n} remplacement(s)`; } }, 'Tout')) : null,
      info);
    $('#edTop', ui).appendChild(findBar);
    setTimeout(() => q.focus(), 30);
  }

  function pickImageBrowser() {
    const inp = h('input', { type: 'file', accept: 'image/*' });
    inp.onchange = () => {
      const f = inp.files[0];
      if (!f) return;
      const r = new FileReader();
      r.onload = () => { const im = new Image(); im.onload = () => insertImage(r.result, im.naturalWidth, im.naturalHeight); im.src = r.result; };
      r.readAsDataURL(f);
    };
    inp.click();
  }

  /* ---------- Fichier (backstage) ---------- */

  function backstage() {
    closePopups();
    const item = (icon, label, fn) => h('button', { class: 'bs-item', onclick: () => { bs.remove(); fn(); } }, h('span', { html: icon }), label);
    const bs = h('div', { class: 'backstage' },
      h('div', { class: 'bs-side' },
        h('button', { class: 'bs-back', onclick: () => { bs.remove(); selectTab('Accueil'); } }, '←'),
        item(ICON.save, 'Enregistrer', () => save('save')),
        item(ICON.saveAs, 'Enregistrer sous', () => save('saveas')),
        item(ICON.pdf, 'Exporter en PDF', () => exportPdf()),
        item(ICON.print, 'Imprimer', () => exportPdf()),
        item(ICON.share, 'Partager', () => save('share')),
        item(ICON.close, 'Fermer', () => close())),
      h('div', { class: 'bs-main' },
        h('h2', {}, 'Informations'),
        h('div', { class: 'bs-file' }, h('span', { html: ICON.file }), fileName),
        h('p', {}, 'Les en-têtes, pieds de page, images, formes et notes de bas de page sont conservés tels quels à l\'enregistrement.')));
    ui.appendChild(bs);
  }

  function selectTab(name) {
    if (name === 'Fichier') { backstage(); return; }
    curTab = name;
    collapsed = false;
    ui.classList.remove('collapsed');
    $$('.tab', ui).forEach(t => t.classList.toggle('on', t.dataset.tab === name));
    $$('.panel', ui).forEach(p => p.hidden = p.dataset.tab !== name);
    $('#edRibbon', ui).scrollLeft = 0;
  }

  function refreshRibbon() {
    if (!ui) return;
    const f = currentFmt();
    const r = range();
    if (f) {
      $('#cFont .cv', ui).textContent = f.font || '';
      $('#cSize .cv', ui).textContent = String(f.size).replace('.', ',');
    }
    const st = c => { try { return document.queryCommandState(c); } catch (e) { return false; } };
    const sel = getSelection();
    const live = sel.rangeCount && inDoc(sel.anchorNode);
    if (live) {
      $('#bBold', ui).classList.toggle('on', st('bold'));
      $('#bItalic', ui).classList.toggle('on', st('italic'));
      $('#bUnder', ui).classList.toggle('on', st('underline'));
      $('#bStrike', ui).classList.toggle('on', st('strikeThrough'));
      $('#bSub', ui).classList.toggle('on', st('subscript'));
      $('#bSup', ui).classList.toggle('on', st('superscript'));
    }
    const p = r && blockOf(r.startContainer);
    if (p) {
      const cs = getComputedStyle(p);
      const rtl = cs.direction === 'rtl';
      let ta = cs.textAlign;
      if (ta === 'start') ta = rtl ? 'right' : 'left';
      if (ta === 'end') ta = rtl ? 'left' : 'right';
      $('#aLeft', ui).classList.toggle('on', ta === 'left');
      $('#aCenter', ui).classList.toggle('on', ta === 'center');
      $('#aRight', ui).classList.toggle('on', ta === 'right');
      $('#aJustify', ui).classList.toggle('on', ta === 'justify');
      $('#bRtl', ui).classList.toggle('on', rtl);
      $('#bLtr', ui).classList.toggle('on', !rtl);
      $('#bBullets', ui).classList.toggle('on', p.dataset.list === 'bullet');
      $('#bNumbers', ui).classList.toggle('on', p.dataset.list === 'number');
      const { ppr } = model.effectivePPr(p);
      const sname = ppr.pStyle && model.styles[ppr.pStyle] ? model.styles[ppr.pStyle].name.toLowerCase() : 'normal';
      const key = { 'normal': 'normal', 'no spacing': 'nospacing', 'heading 1': 'h1', 'heading 2': 'h2', 'heading 3': 'h3', 'title': 'title', 'subtitle': 'subtitle', 'quote': 'quote' }[sname];
      $$('.sty', ui).forEach(b => b.classList.toggle('on', b.dataset.style === key));
    }
    $('#vPage', ui).classList.toggle('on', viewMode === 'page');
    $('#vMobile', ui).classList.toggle('on', viewMode === 'mobile');
    // contextual table tab
    const inTable = !!cellCtx();
    $('.tab[data-tab="Tableau"]', ui).hidden = !inTable;
    if (!inTable && curTab === 'Tableau') selectTab('Accueil');
  }

  function buildUI(title) {
    const tabsDef = buildRibbon();
    ui = h('div', { id: 'editor' });
    const qat = h('div', { class: 'qat' },
      tb(ICON.save, 'Enregistrer', () => save('save'), { id: 'qSave' }),
      tb(ICON.undo, 'Annuler', undo, { id: 'qUndo' }),
      tb(ICON.redo, 'Rétablir', redo, { id: 'qRedo' }),
      h('div', { class: 'qtitle' }, title.replace(/\.[^.]+$/, '') + ' - Word'),
      tb(ICON.read, 'Mode Lecture', readingMode, { id: 'qRead' }));
    const tabRow = h('div', { class: 'tabs' });
    for (const t of TABS) {
      const b = h('button', { class: 'tab' + (t === 'Fichier' ? ' file' : ''), 'data-tab': t, onclick: () => (t === curTab && !collapsed ? toggleCollapse() : selectTab(t)) }, t);
      if (t === 'Tableau') { b.hidden = true; b.classList.add('ctx'); }
      tabRow.appendChild(b);
    }
    tabRow.appendChild(tb(ICON.chevUp, 'Réduire le ruban', toggleCollapse, { id: 'bCollapse', cls: 'collapse' }));
    const ribbon = h('div', { id: 'edRibbon', class: 'ribbon' });
    for (const [name, groups] of Object.entries(tabsDef)) ribbon.appendChild(h('div', { class: 'panel', 'data-tab': name, hidden: name !== 'Accueil' ? '' : null }, groups));
    const top = h('div', { id: 'edTop' }, qat, tabRow, ribbon);
    pageEl = h('div', { class: 'page' });
    docEl = h('div', { id: 'doc', contenteditable: 'true', spellcheck: 'true', class: 'wdoc' });
    pageEl.appendChild(docEl);
    const canvas = h('div', { id: 'edCanvas' }, pageEl);
    const status = h('div', { class: 'statusbar' },
      h('span', { id: 'stPages' }), h('span', { id: 'stWords' }),
      h('span', { class: 'grow' }),
      h('button', { onclick: () => setZoom(zoom / 1.1) }, '−'),
      h('span', { id: 'zoomPct' }, '100 %'),
      h('button', { onclick: () => setZoom(zoom * 1.1) }, '+'));
    ui.append(top, canvas, status);
    // keep the editor's selection when tapping the ribbon
    top.addEventListener('mousedown', e => { if (!e.target.closest('input,textarea,select')) e.preventDefault(); });
    document.addEventListener('mousedown', e => { if (e.target.closest && e.target.closest('.ed-pop,.ed-dlg') && !e.target.closest('input,textarea')) e.preventDefault(); });
    return ui;
  }

  function toggleCollapse() {
    collapsed = !collapsed;
    ui.classList.toggle('collapsed', collapsed);
    $('#bCollapse', ui).innerHTML = collapsed ? ICON.chevDown : ICON.chevUp;
  }

  /* ---------- pinch zoom on the page ---------- */

  function pinch(canvas) {
    let start = null;
    canvas.addEventListener('touchstart', e => {
      if (e.touches.length === 2) {
        const [a, b] = e.touches;
        start = { d: Math.hypot(a.clientX - b.clientX, a.clientY - b.clientY), z: zoom };
      }
    }, { passive: true });
    canvas.addEventListener('touchmove', e => {
      if (start && e.touches.length === 2) {
        const [a, b] = e.touches;
        const d = Math.hypot(a.clientX - b.clientX, a.clientY - b.clientY);
        setZoom(start.z * d / start.d);
        e.preventDefault();
      }
    }, { passive: false });
    canvas.addEventListener('touchend', e => { if (e.touches.length < 2) start = null; });
  }

  /* ---------- events ---------- */

  function wire() {
    document.execCommand('defaultParagraphSeparator', false, 'p');
    docEl.addEventListener('beforeinput', e => {
      if (e.inputType === 'historyUndo') { e.preventDefault(); undo(); return; }
      if (e.inputType === 'historyRedo') { e.preventDefault(); redo(); return; }
      snapshot(e.inputType === 'insertParagraph' || e.inputType.startsWith('delete') && !e.inputType.includes('Content'));
    });
    docEl.addEventListener('input', e => {
      convertSizeMarks();
      if (e.inputType === 'insertParagraph') afterEnter();
      changed();
    });
    docEl.addEventListener('paste', e => {
      const html = e.clipboardData.getData('text/html');
      // our own content keeps its formatting; anything else comes in as text
      if (html && html.includes('data-k')) return;
      const text = e.clipboardData.getData('text/plain');
      if (text != null) {
        e.preventDefault();
        snapshot(true);
        document.execCommand('insertText', false, text);
        changed();
      }
    });
    docEl.addEventListener('click', e => {
      const a = e.target.closest('a');
      if (a && a.href && (e.ctrlKey || e.metaKey)) window.open(a.href);
    });
    document.addEventListener('selectionchange', () => {
      const sel = getSelection();
      if (sel.rangeCount && inDoc(sel.anchorNode)) {
        savedRange = sel.getRangeAt(0).cloneRange();
        if (painter && !sel.isCollapsed) { clearTimeout(wire.pt); wire.pt = setTimeout(() => { if (painter && !getSelection().isCollapsed) applyPainter(); }, 600); }
        clearTimeout(wire.rt);
        wire.rt = setTimeout(refreshRibbon, 80);
      }
    });
    window.addEventListener('resize', () => { if (viewMode === 'page' && zoom > fitZoom() * 1.01 && zoom <= 1) { zoom = fitZoom(); applyZoom(); } });
    pinch($('#edCanvas', ui));
  }

  // after Enter: a heading is followed by its "next" style (Normal)
  function afterEnter() {
    const r = range();
    const p = r && blockOf(r.startContainer);
    if (!p) return;
    const prev = p.previousElementSibling;
    if (prev && prev.tagName === 'P' && !p.textContent) {
      const { ppr } = model.effectivePPr(prev);
      const st = ppr.pStyle && model.styles[ppr.pStyle];
      if (st && st.next && st.next !== st.id) {
        p.dataset.pstyle = st.next;
        // drop the heading's run formatting from the empty new paragraph
        p.innerHTML = '<br>';
        delete p.dataset.list;
      }
    }
    // an empty list item + Enter ends the list
    if (prev && !prev.textContent.trim() && prev.dataset.marker && !p.textContent) {
      prev.dataset.list = 'none';
      model.refreshPara(prev);
      p.remove();
      const nr = document.createRange(); nr.setStart(prev, 0); nr.collapse(true);
      getSelection().removeAllRanges(); getSelection().addRange(nr);
    }
    model.refreshPara(p);
  }

  /* ---------- save / close / read ---------- */

  function toBase64(u8) {
    let s = '';
    const CH = 0x8000;
    for (let i = 0; i < u8.length; i += CH) s += String.fromCharCode.apply(null, u8.subarray(i, i + CH));
    return btoa(s);
  }

  let saving = false;
  async function build() {
    const bytes = await model.save(docEl);
    // the saved package is the new base: reload so the next save starts clean
    App.bytes = bytes;
    const html = docEl.innerHTML;
    await model.load(bytes);
    model.render(docEl);
    return bytes;
  }

  async function save(mode) {
    if (saving) return;
    saving = true;
    const bar = h('div', { class: 'ed-saving' }, 'Enregistrement…');
    document.body.appendChild(bar);
    try {
      const sel = savedRange;
      const bytes = await build();
      const b64 = toBase64(bytes);
      if (Host && Host.saveDocx) Host.saveDocx(b64, isNew && mode === 'save' ? 'saveas' : (mode || 'save'));
      else {
        const a = document.createElement('a');
        a.href = URL.createObjectURL(new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' }));
        a.download = fileName.replace(/\.(doc|docx|rtf|odt|txt)$/i, '') + '.docx';
        a.click();
        onSaved(true, a.download);
      }
      if (mode === 'share') { /* host shares the file */ }
    } catch (e) {
      console.error(e);
      toast('Erreur à l\'enregistrement : ' + e.message);
    } finally {
      bar.remove();
      saving = false;
    }
  }

  function onSaved(ok, name) {
    if (ok) {
      dirty = false;
      isNew = false;
      host('setDirty', false);
      if (name) { fileName = name; $('.qtitle', ui).textContent = name.replace(/\.[^.]+$/, '') + ' - Word'; }
      toast('Document enregistré');
    } else toast('Le document n\'a pas été enregistré');
  }

  function exportPdf() {
    closePopups();
    host('printPage', fileName.replace(/\.[^.]+$/, ''));
    if (!Host) window.print();
  }

  async function readingMode() {
    // show the current state as real pages
    try {
      const bytes = dirty ? await model.save(docEl) : App.bytes;
      if (dirty) { App.bytes = bytes; await model.load(bytes); model.render(docEl); }
      leave();
      document.getElementById('root').innerHTML = '';
      await renderDocx(bytes);
      if (dirty) host('setDirty', true);
    } catch (e) { toast('Erreur : ' + e.message); }
  }

  function leave() {
    if (ui) ui.remove();
    ui = null;
    document.documentElement.classList.remove('editing');
    document.getElementById('root').hidden = false;
    host('setEditing', false);
  }

  function close() {
    if (dirty) {
      dialog('Enregistrer les modifications ?', h('div', { class: 'ed-dlg-body' }, `Voulez-vous enregistrer les modifications apportées à « ${fileName} » ?`), [
        ['Annuler'],
        ['Ne pas enregistrer', () => { dirty = false; host('setDirty', false); host('close'); }],
        ['Enregistrer', () => { save('save').then(() => host('close')); }, true],
      ]);
    } else host('close');
  }

  /* ---------- open ---------- */

  async function open(bytes, opts = {}) {
    fileName = opts.name || (App && App.name) || 'Document.docx';
    isNew = !!opts.isNew;
    if (!/\.docx$/i.test(fileName)) fileName = fileName.replace(/\.[^.]+$/, '') + '.docx';
    model = new DocxModel.Model();
    await model.load(bytes);
    document.getElementById('root').hidden = true;
    document.documentElement.classList.add('editing');
    document.body.appendChild(buildUI(fileName));
    if (opts.html != null) {
      docEl.innerHTML = opts.html;
      $$('p', docEl).forEach(p => model.refreshPara(p));
      model.container = docEl;
      model.renumber();
    } else model.render(docEl);
    undoStack = []; redoStack = []; dirty = !!opts.dirty;
    host('setEditing', true);
    host('setDirty', dirty);
    wire();
    viewMode = document.documentElement.clientWidth >= 700 ? 'page' : 'page';
    layoutPage();
    zoom = fitZoom();
    applyZoom();
    updateUndoButtons();
    updateStatus();
    refreshRibbon();
    // caret at the start
    const first = $('p', docEl);
    if (first && !opts.noFocus) {
      const r = document.createRange(); r.setStart(first, 0); r.collapse(true);
      getSelection().removeAllRanges(); getSelection().addRange(r);
      savedRange = r;
    }
  }

  // public
  return {
    open,
    onSaved,
    insertImage,
    close,
    isDirty: () => dirty,
    isOpen: () => !!ui,
    save,
    _model: () => model,
    _doc: () => docEl,
  };
})();
window.Editor = Editor;

/* PDF -> editable Word: rebuild paragraphs from the PDF's text (layout is simplified) */
async function pdfToHtml(pdf, onProgress) {
  const esc = s => s.replace(/[&<>]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' }[c]));
  const RTL = /[\u0590-\u08FF\uFB1D-\uFDFF\uFE70-\uFEFF]/;
  const out = [];
  let chars = 0;
  for (let k = 1; k <= pdf.numPages; k++) {
    if (onProgress) onProgress(k, pdf.numPages);
    const page = await pdf.getPage(k);
    const vp = page.getViewport({ scale: 1 });
    const tc = await page.getTextContent();
    const items = tc.items.filter(i => i.str != null && i.transform).map(i => {
      const [a, b, c, d, x, y] = i.transform;
      const size = Math.max(1, Math.hypot(c, d) || Math.abs(a));
      const st = tc.styles[i.fontName] || {};
      return { s: i.str.replace(/[\uF0B7\uF0A7\uF06C\uF0D8\uF076\uF0FC]/g, '•'), x, y, w: i.width || 0, size, eol: i.hasEOL, rtl: i.dir === 'rtl' || RTL.test(i.str),
        bold: /bold|black|heavy/i.test((st.fontFamily || '') + ' ' + (i.fontName || '')) };
    }).filter(i => i.s.length);
    chars += items.reduce((n, i) => n + i.s.trim().length, 0);
    // group into lines (same baseline)
    items.sort((p, q) => q.y - p.y || p.x - q.x);
    const lines = [];
    for (const it of items) {
      const ln = lines.find(l => Math.abs(l.y - it.y) < Math.min(l.size, it.size) * 0.45);
      if (ln) { ln.items.push(it); ln.size = Math.max(ln.size, it.size); }
      else lines.push({ y: it.y, size: it.size, items: [it] });
    }
    lines.sort((p, q) => q.y - p.y);
    const lineText = l => {
      const rtl = l.items.filter(i => i.rtl).length > l.items.length / 2;
      const its = [...l.items].sort((p, q) => rtl ? q.x - p.x : p.x - q.x);
      let t = '', prev = null;
      for (const i of its) {
        if (prev) {
          const gap = rtl ? prev.x - (i.x + i.w) : i.x - (prev.x + prev.w);
          if (gap > i.size * 0.18 && !/\s$/.test(t) && !/^\s/.test(i.s)) t += gap > i.size * 2.5 ? '\t' : ' ';
        }
        t += i.s;
        prev = i;
      }
      const bySize = {};
      for (const i of its) bySize[Math.round(i.size * 2)] = (bySize[Math.round(i.size * 2)] || 0) + i.s.length;
      const main = +Object.entries(bySize).sort((p, q) => q[1] - p[1])[0][0] / 2;
      return { t: t.replace(/\s+$/, ''), rtl, main, bold: its.every(i => i.bold), x: Math.min(...its.map(i => i.x)), right: Math.max(...its.map(i => i.x + i.w)) };
    };
    // group lines into paragraphs
    let para = null;
    const flush = () => {
      if (!para) return;
      const sizePt = Math.round(para.size * 2) / 2;
      const center = Math.abs((para.x + para.right) / 2 - vp.width / 2) < vp.width * 0.06 && (para.right - para.x) < vp.width * 0.7;
      const style = `font-size:${Math.min(72, Math.max(6, sizePt))}pt${para.bold ? ';font-weight:700' : ''}`;
      const align = center ? ' style="text-align:center" data-jc="center"' : '';
      out.push(`<p dir="${para.rtl ? 'rtl' : 'ltr'}" data-bidi="${para.rtl ? 1 : 0}"${center ? ' data-jc="center"' : ''}><span style="${style}">${esc(para.text)}</span></p>`);
      para = null;
    };
    let prevY = null;
    for (const l of lines) {
      const lt = lineText(l);
      if (!lt.t.trim()) continue;
      const gap = prevY == null ? 0 : prevY - l.y;
      const newPara = !para || gap > lt.main * 1.75 || Math.abs(lt.main - para.size) > 0.6 || lt.rtl !== para.rtl ||
        /[.:!?؟]$/.test(para.text) && gap > l.size * 1.3 || /^\s*([-•▪●◦*–]|\d+[.)])(\s|$)/.test(lt.t);
      if (newPara) {
        flush();
        para = { text: lt.t, size: lt.main, rtl: lt.rtl, bold: lt.bold, x: lt.x, right: lt.right };
      } else {
        para.text += (para.text.endsWith('-') ? '' : ' ') + lt.t.trim();
        para.x = Math.min(para.x, lt.x); para.right = Math.max(para.right, lt.right);
        para.bold = para.bold && lt.bold;
      }
      prevY = l.y;
    }
    flush();
    if (k < pdf.numPages) out.push('<p><span class="opaque pgbreak" contenteditable="false" data-gen="page">Saut de page</span></p>');
  }
  return { html: out.join(''), chars };
}

// entry points used by the Android toolbar ("Modifier")
App.startEdit = async () => {
  try {
    if (App.kind === 'docx') await Editor.open(App.bytes);
    else if (App.kind === 'pdf') {
      const st = document.getElementById('status');
      st.style.display = 'flex';
      document.getElementById('statusText').textContent = 'Conversion du PDF en Word…';
      const { html, chars } = await pdfToHtml(App.pdf, (k, n) => { document.getElementById('statusText').textContent = `Conversion du PDF en Word… page ${k} / ${n}`; });
      st.style.display = 'none';
      if (chars < 20) {
        if (window.Android && Android.onError) Android.onError('Ce PDF ne contient pas de texte (c\'est une image ou un document scanné) : il ne peut pas être converti en Word.');
        else alert('PDF sans texte');
        return;
      }
      await Editor.open(null, { html, dirty: true, name: App.name.replace(/\.pdf$/i, '') + '.docx', isNew: true });
    }
    else if (App.kind === 'doc') await Editor.open(null, { html: Legacy.docToHtml(), dirty: true });
    else if (App.kind === 'text' || App.kind === 'rtf' || App.kind === 'odt' || App.kind === 'markdown') {
      // bring the text into a new Word document
      const paras = [...document.querySelectorAll('#root p, #root pre')];
      let html = '';
      if (paras.length && App.kind !== 'text') html = paras.map(p => `<p dir="auto">${p.innerHTML}</p>`).join('');
      else html = (document.getElementById('root').innerText || '').split('\n').map(l => `<p>${l.replace(/[&<>]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' }[c])) || '<br>'}</p>`).join('');
      await Editor.open(null, { html, dirty: true });
    }
  } catch (e) {
    console.error(e);
    if (window.Android && Android.onError) Android.onError('Edition impossible : ' + e.message);
  }
};
