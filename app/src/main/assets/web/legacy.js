/* Renderers for older and less common formats:
 * .doc (Word 97-2003), .ppt (PowerPoint 97-2003), .odt, .odp, .rtf, .epub.
 * .doc is converted with its layout by the app (Apache POI, served at /doc/html);
 * when that fails it, like .ppt, is shown as text. */
'use strict';

const Legacy = (() => {
  const u16 = (b, o) => b[o] | (b[o + 1] << 8);
  const u32 = (b, o) => (b[o] | (b[o + 1] << 8) | (b[o + 2] << 16) | (b[o + 3] << 24)) >>> 0;

  function stream(cfb, name) {
    const i = cfb.FullPaths.findIndex(p => p.replace(/\/$/, '').split('/').pop() === name);
    if (i < 0) return null;
    const c = cfb.FileIndex[i].content;
    return c instanceof Uint8Array ? c : new Uint8Array(c);
  }

  function note(text) {
    const n = document.createElement('div');
    n.className = 'note';
    n.textContent = text;
    return n;
  }

  /* ---------- Word 97-2003 ---------- */

  function docText(cfb) {
    const wd = stream(cfb, 'WordDocument');
    if (!wd) throw new Error('No WordDocument stream');
    if (u16(wd, 0) !== 0xA5EC) throw new Error('Not a Word document');
    const flags = u16(wd, 0x0A);
    if (flags & 0x0100) throw new Error('This document is password protected.');
    const table = stream(cfb, (flags & 0x0200) ? '1Table' : '0Table');
    let pos = 32;
    const csw = u16(wd, pos); pos += 2 + csw * 2;
    const cslw = u16(wd, pos); const lw = pos + 2; pos += 2 + cslw * 4;
    const ccpText = u32(wd, lw + 3 * 4);
    pos += 2; // cbRgFcLcb
    const fcClx = u32(wd, pos + 33 * 8), lcbClx = u32(wd, pos + 33 * 8 + 4);
    let text = '';
    if (table && lcbClx) {
      let p = fcClx;
      const end = fcClx + lcbClx;
      while (p < end && table[p] === 0x01) p += 3 + u16(table, p + 1);    // Prc
      if (table[p] === 0x02) {
        const lcb = u32(table, p + 1);
        const plc = p + 5;
        const n = (lcb - 4) / 12;
        const cps = [];
        for (let i = 0; i <= n; i++) cps.push(u32(table, plc + i * 4));
        const parts = [];
        let total = 0;
        for (let i = 0; i < n && total < ccpText; i++) {
          const pcd = plc + (n + 1) * 4 + i * 8;
          let fc = u32(table, pcd + 2);
          const count = cps[i + 1] - cps[i];
          if (fc & 0x40000000) {
            fc = (fc & 0x3FFFFFFF) / 2;
            parts.push(new TextDecoder('windows-1252').decode(wd.subarray(fc, fc + count)));
          } else {
            parts.push(new TextDecoder('utf-16le').decode(wd.subarray(fc, fc + count * 2)));
          }
          total += count;
        }
        text = parts.join('');
      }
    }
    if (!text) {
      // very old files: plain text right after the header
      const fcMin = u32(wd, 0x18), fcMac = u32(wd, 0x1C);
      text = new TextDecoder('windows-1252').decode(wd.subarray(fcMin, fcMac));
    }
    return text.slice(0, ccpText || text.length);
  }

  // turn Word's special characters into paragraphs and tables
  function docBlocks(text) {
    // fields: keep only the shown result
    let out = '', depth = [];
    for (const ch of text) {
      if (ch === '\x13') { depth.push('code'); continue; }
      if (ch === '\x14') { if (depth.length) depth[depth.length - 1] = 'result'; continue; }
      if (ch === '\x15') { depth.pop(); continue; }
      if (depth.length && depth[depth.length - 1] === 'code') continue;
      out += ch;
    }
    out = out.replace(/[\x01\x02\x05\x08]/g, '');
    const blocks = [];
    let para = '', cell = null, row = null, table = null, lastWasCellEnd = false;
    const endTable = () => { if (table) { blocks.push({ table }); table = null; row = null; } };
    for (const ch of out) {
      if (ch === '\x07') {
        if (lastWasCellEnd && !para) {            // row end
          if (row) { table = table || []; table.push(row); }
          row = null; lastWasCellEnd = false;
          continue;
        }
        row = row || [];
        row.push((cell || []).concat([para]));
        cell = null; para = ''; lastWasCellEnd = true;
        continue;
      }
      if (ch === '\r') {
        if (lastWasCellEnd || row) { (cell = cell || []).push(para); para = ''; continue; }
        endTable();
        blocks.push({ p: para }); para = ''; lastWasCellEnd = false;
        continue;
      }
      if (!row && table && ch !== '\x07') endTable();
      lastWasCellEnd = false;
      para += ch;
    }
    if (row) { table = table || []; table.push(row); }
    endTable();
    if (para) blocks.push({ p: para });
    return blocks;
  }

  function paraEl(text) {
    const p = document.createElement('p');
    p.dir = 'auto';
    const pieces = text.split(/\x0B|\x0C/);
    pieces.forEach((s, i) => {
      if (i) p.appendChild(document.createElement('br'));
      p.appendChild(document.createTextNode(s.replace(/\x1E/g, '-').replace(/\x1F/g, '').replace(/\xA0/g, '\u00A0')));
    });
    if (!text) p.innerHTML = '&nbsp;';
    return p;
  }

  // the layout version: tables, right-to-left, fonts, shading, pictures
  async function renderDocLayout() {
    let html;
    try {
      const res = await fetch((App.meta && App.meta.html) || '/doc/html');
      if (!res.ok) { App.docLayoutError = (await res.text().catch(() => '')) || ('HTTP ' + res.status); return false; }
      html = await res.text();
    } catch (e) { App.docLayoutError = String(e); return false; }
    const tpl = document.createElement('template');
    tpl.innerHTML = html;
    const page = tpl.content.querySelector('.wdoc');
    if (!page || !page.textContent.trim() && !page.querySelector('img')) return false;
    const style = tpl.content.querySelector('style');
    if (style) { style.id = 'wdoc-style'; document.head.appendChild(style); }
    page.querySelectorAll('img').forEach(img => { img.onerror = () => img.remove(); });
    const box = document.createElement('div');
    box.className = 'wdoc-view';
    box.appendChild(page);
    document.getElementById('root').appendChild(box);
    document.documentElement.classList.add('gray');
    const fit = () => {
      box.style.zoom = 1;
      const w = page.offsetWidth;
      if (w) box.style.zoom = Math.min(1, (document.documentElement.clientWidth - 12) / (w + 16));
    };
    fit();
    window.addEventListener('resize', fit);
    App.docLayout = page;
    loaded({ kind: 'doc', editable: true, legacy: true });
    return true;
  }

  async function renderDoc(cfb) {
    if (await renderDocLayout()) return;
    const blocks = docBlocks(docText(cfb));
    const page = document.createElement('div');
    page.className = 'doc-flow paper';
    page.appendChild(note('Ancien format Word (.doc) : la mise en page n\'a pas pu être lue, seul le texte est affiché.' + (App.docLayoutError ? ' (' + App.docLayoutError.slice(0, 300) + ')' : '')));
    for (const b of blocks) {
      if (b.p != null) page.appendChild(paraEl(b.p));
      else {
        const t = document.createElement('table');
        t.className = 'bordered';
        for (const r of b.table) {
          const tr = t.insertRow();
          for (const c of r) {
            const td = tr.insertCell();
            c.forEach(x => td.appendChild(paraEl(x)));
          }
        }
        page.appendChild(t);
      }
    }
    document.getElementById('root').appendChild(page);
    App.legacyText = blocks;
    loaded({ kind: 'doc', editable: true, legacy: true });
  }

  // Word has no rowspan: a merged cell continues in the rows below as an empty "vMerge" cell
  function expandRowspans(table) {
    let carry = [];
    for (const tr of [...table.rows]) {
      const cells = [...tr.cells], out = [], next = [];
      const active = carry.slice();
      let col = 0, ci = 0, guard = 0;
      while ((ci < cells.length || active.some(a => a.col >= col)) && guard++ < 500) {
        const a = active.find(x => x.col === col);
        if (a) {
          const td = document.createElement('td');
          td.colSpan = a.span;
          td.className = 'vmerge';
          Object.assign(td.dataset, { vmerge: 'continue', w: a.w || '', borders: a.borders || '' });
          td.innerHTML = '<p><br></p>';
          out.push(td);
          col += a.span;
          if (--a.left > 0) next.push(a);
          continue;
        }
        if (ci >= cells.length) { col++; continue; }
        const td = cells[ci++], span = td.colSpan || 1;
        if (td.rowSpan > 1) {
          td.dataset.vmerge = 'restart';
          next.push({ col, span, left: td.rowSpan - 1, w: td.dataset.w, borders: td.dataset.borders });
          td.removeAttribute('rowspan');
        }
        out.push(td);
        col += span;
      }
      carry = next;
      tr.replaceChildren(...out);
    }
  }

  // the shown layout, with what the editor needs to keep it written as data-* (twips)
  function layoutToEditor(page) {
    const tw = px => Math.round(parseFloat(px || 0) * 15);
    const c = page.cloneNode(true);
    const src = [...page.querySelectorAll('p')], dst = [...c.querySelectorAll('p')];
    src.forEach((p, i) => {
      const cs = getComputedStyle(p), d = dst[i].dataset;
      const rtl = cs.direction === 'rtl';
      d.bidi = rtl ? '1' : '0';
      const a = cs.textAlign;
      d.jc = a === 'center' ? 'center' : a === 'justify' ? 'both'
        : (a === 'right' || (a === 'end' && !rtl) || (a === 'start' && rtl)) === rtl ? 'start' : 'end';
      if (parseFloat(cs.marginTop)) d.before = tw(cs.marginTop);
      if (parseFloat(cs.marginBottom)) d.after = tw(cs.marginBottom);
      else d.after = '0';
      const start = rtl ? cs.marginRight : cs.marginLeft, end = rtl ? cs.marginLeft : cs.marginRight;
      if (parseFloat(start)) d.indl = tw(start);
      if (parseFloat(end)) d.indr = tw(end);
      if (parseFloat(cs.textIndent)) d.first = tw(cs.textIndent);
      dst[i].removeAttribute('class');
      dst[i].removeAttribute('style');
    });
    const st = [...page.querySelectorAll('td, th')], dt = [...c.querySelectorAll('td, th')];
    st.forEach((td, i) => {
      const cs = getComputedStyle(td), d = dt[i].dataset;
      d.w = tw(cs.width);
      const sides = ['Top', 'Left', 'Bottom', 'Right'].map(k => parseFloat(cs['border' + k + 'Width']) > 0 && cs['border' + k + 'Style'] !== 'none');
      d.borders = sides.map(b => (b ? 1 : 0)).join('');
      const va = cs.verticalAlign;
      if (va === 'middle' || va === 'bottom') d.valign = va === 'middle' ? 'center' : 'bottom';
    });
    c.querySelectorAll('table').forEach(t => { if (t.dir === 'rtl') t.dataset.bidi = '1'; expandRowspans(t); });
    // spans keep their look as inline styles (the editor reads computed styles)
    const ss = [...page.querySelectorAll('span')], ds = [...c.querySelectorAll('span')];
    ss.forEach((sp, i) => {
      const cs = getComputedStyle(sp);
      const fam = cs.fontFamily.split(',')[0].trim().replace(/^["']|["']$/g, '');
      ds[i].style.cssText = `font-family:'${fam}';font-size:${cs.fontSize};font-weight:${cs.fontWeight};font-style:${cs.fontStyle};color:${cs.color};text-decoration:${cs.textDecorationLine}`;
      ds[i].removeAttribute('class');
    });
    // floating pictures become inline
    c.querySelectorAll('img').forEach(img => { img.style.float = ''; img.style.margin = ''; });
    return c.innerHTML;
  }

  // a .docx built from the text of a .doc, so it can be edited and saved
  function docToHtml() {
    if (App.docLayout) return layoutToEditor(App.docLayout);
    const parts = [];
    const esc = s => s.replace(/[&<>]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' }[c]));
    const para = s => `<p dir="${/[\u0600-\u06FF]/.test(s) ? 'rtl' : 'ltr'}">${esc(s.replace(/[\x0B\x0C]/g, '\n')).replace(/\n/g, '<br>') || '<br>'}</p>`;
    for (const b of App.legacyText || []) {
      if (b.p != null) parts.push(para(b.p));
      else parts.push('<table class="bordered">' + b.table.map(r => '<tr>' + r.map(c => '<td>' + c.map(para).join('') + '</td>').join('') + '</tr>').join('') + '</table>');
    }
    return parts.join('');
  }

  /* ---------- PowerPoint 97-2003 ---------- */

  function pptSlides(cfb) {
    const s = stream(cfb, 'PowerPoint Document');
    if (!s) throw new Error('No PowerPoint stream');
    const slwt = [];   // from SlideListWithText
    const slides = []; // from Slide containers
    let cur = null, curSlide = null;
    const walk = (start, end, ctx) => {
      let p = start;
      while (p + 8 <= end) {
        const verInst = u16(s, p), type = u16(s, p + 2), len = u32(s, p + 4);
        const body = p + 8, next = body + len;
        if (next > end || len > s.length) break;
        const ver = verInst & 0x0F, inst = verInst >> 4;
        if (type === 0x0FF0) { // SlideListWithText
          if (inst === 0) { cur = null; walk(body, next, 'slwt'); cur = null; }
        } else if (type === 0x03EE) { // Slide
          curSlide = []; slides.push(curSlide);
          walk(body, next, 'slide');
          curSlide = null;
        } else if (type === 0x03F3 && ctx === 'slwt') { // SlidePersistAtom
          cur = []; slwt.push(cur);
        } else if (type === 0x0FA0 || type === 0x0FA8 || type === 0x0FBA) {
          const txt = type === 0x0FA8
            ? new TextDecoder('windows-1252').decode(s.subarray(body, next))
            : new TextDecoder('utf-16le').decode(s.subarray(body, next));
          if (ctx === 'slwt' && cur) cur.push(txt);
          else if (ctx === 'slide' && curSlide) curSlide.push(txt);
        } else if (ver === 0x0F) {
          walk(body, next, ctx);
        }
        p = next;
      }
    };
    walk(0, s.length, null);
    const a = slwt.filter(x => x.length);
    const b = slides.filter(x => x.length);
    return a.length >= b.length ? a : b;
  }

  async function renderPpt(cfb) {
    const slides = pptSlides(cfb);
    const box = document.createElement('div');
    box.className = 'slides-text';
    box.appendChild(note('Ancien format PowerPoint (.ppt) : seul le texte des diapositives est affiché.'));
    slides.forEach((texts, i) => {
      const card = document.createElement('div');
      card.className = 'slide-card';
      const h = document.createElement('div');
      h.className = 'slide-no';
      h.textContent = 'Diapositive ' + (i + 1);
      card.appendChild(h);
      texts.filter(t => !/^___PPT/.test(t)).forEach((t, j) => {
        for (const line of t.split(/[\r\x0B]/)) {
          const p = document.createElement(j === 0 ? 'h3' : 'p');
          p.dir = 'auto';
          p.textContent = line;
          card.appendChild(p);
        }
      });
      box.appendChild(card);
    });
    if (!slides.length) box.appendChild(note('Aucun texte trouvé dans cette présentation.'));
    document.getElementById('root').appendChild(box);
    loaded({ kind: 'ppt', pages: slides.length });
  }

  /* ---------- OpenDocument ---------- */

  const NS = {
    text: 'urn:oasis:names:tc:opendocument:xmlns:text:1.0',
    table: 'urn:oasis:names:tc:opendocument:xmlns:table:1.0',
    draw: 'urn:oasis:names:tc:opendocument:xmlns:drawing:1.0',
    style: 'urn:oasis:names:tc:opendocument:xmlns:style:1.0',
    fo: 'urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0',
    svg: 'urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0',
    xlink: 'http://www.w3.org/1999/xlink',
    office: 'urn:oasis:names:tc:opendocument:xmlns:office:1.0',
  };

  async function odfStyles(zip, doc) {
    const map = {};
    const take = d => {
      for (const s of d.getElementsByTagNameNS(NS.style, 'style')) {
        const name = s.getAttributeNS(NS.style, 'name');
        const parent = s.getAttributeNS(NS.style, 'parent-style-name');
        const css = [];
        const tp = s.getElementsByTagNameNS(NS.style, 'text-properties')[0];
        if (tp) {
          const g = (ns, a) => tp.getAttributeNS(ns, a);
          if (g(NS.fo, 'font-weight') === 'bold') css.push('font-weight:700');
          if (g(NS.fo, 'font-style') === 'italic') css.push('font-style:italic');
          if (g(NS.fo, 'font-size') && !g(NS.fo, 'font-size').endsWith('%')) css.push('font-size:' + g(NS.fo, 'font-size'));
          if (g(NS.fo, 'color')) css.push('color:' + g(NS.fo, 'color'));
          if (g(NS.fo, 'background-color') && g(NS.fo, 'background-color') !== 'transparent') css.push('background-color:' + g(NS.fo, 'background-color'));
          const u = g(NS.style, 'text-underline-style');
          if (u && u !== 'none') css.push('text-decoration:underline');
          const f = g(NS.style, 'font-name');
          if (f) css.push(`font-family:"${f}"`);
        }
        const pp = s.getElementsByTagNameNS(NS.style, 'paragraph-properties')[0];
        if (pp) {
          const ta = pp.getAttributeNS(NS.fo, 'text-align');
          if (ta) css.push('text-align:' + ({ start: 'start', end: 'end', left: 'left', right: 'right', center: 'center', justify: 'justify' }[ta] || 'start'));
          const ml = pp.getAttributeNS(NS.fo, 'margin-left');
          if (ml) css.push('margin-inline-start:' + ml);
          const mb = pp.getAttributeNS(NS.fo, 'margin-bottom');
          if (mb) css.push('margin-bottom:' + mb);
          const wm = pp.getAttributeNS(NS.style, 'writing-mode');
          if (wm && wm.startsWith('rl')) css.push('direction:rtl');
        }
        map[name] = { css: css.join(';'), parent };
      }
    };
    if (zip.file('styles.xml')) take(new DOMParser().parseFromString(await zip.file('styles.xml').async('string'), 'application/xml'));
    take(doc);
    const resolve = (n, seen = new Set()) => {
      const s = map[n];
      if (!s || seen.has(n)) return '';
      seen.add(n);
      return (s.parent ? resolve(s.parent, seen) + ';' : '') + s.css;
    };
    return resolve;
  }

  async function odfImage(zip, href) {
    const f = zip.file(href);
    if (!f) return null;
    const ext = href.split('.').pop().toLowerCase();
    const mime = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', svg: 'image/svg+xml' }[ext] || 'image/png';
    return URL.createObjectURL(new Blob([await f.async('uint8array')], { type: mime }));
  }

  async function odfNodes(node, out, ctx) {
    for (const c of node.childNodes) {
      if (c.nodeType === 3) { out.appendChild(document.createTextNode(c.data)); continue; }
      if (c.nodeType !== 1) continue;
      const n = c.localName, ns = c.namespaceURI;
      const styled = el => { const css = ctx.style(c.getAttributeNS(NS.text, 'style-name') || c.getAttributeNS(NS.table, 'style-name')); if (css) el.style.cssText = css; return el; };
      if (ns === NS.text && (n === 'p' || n === 'h')) {
        const el = styled(document.createElement(n === 'h' ? 'h' + Math.min(6, +c.getAttributeNS(NS.text, 'outline-level') || 2) : 'p'));
        el.dir = 'auto';
        await odfNodes(c, el, ctx);
        if (!el.childNodes.length) el.innerHTML = '&nbsp;';
        out.appendChild(el);
      } else if (ns === NS.text && n === 'span') {
        const el = styled(document.createElement('span'));
        await odfNodes(c, el, ctx);
        out.appendChild(el);
      } else if (ns === NS.text && n === 'a') {
        const el = document.createElement('a');
        el.href = c.getAttributeNS(NS.xlink, 'href') || '#';
        await odfNodes(c, el, ctx);
        out.appendChild(el);
      } else if (ns === NS.text && n === 's') {
        out.appendChild(document.createTextNode('\u00A0'.repeat(+c.getAttributeNS(NS.text, 'c') || 1)));
      } else if (ns === NS.text && n === 'tab') {
        out.appendChild(document.createTextNode('\t'));
      } else if (ns === NS.text && n === 'line-break') {
        out.appendChild(document.createElement('br'));
      } else if (ns === NS.text && n === 'list') {
        const ul = document.createElement('ul');
        await odfNodes(c, ul, ctx);
        out.appendChild(ul);
      } else if (ns === NS.text && (n === 'list-item' || n === 'list-header')) {
        const li = document.createElement('li');
        await odfNodes(c, li, ctx);
        out.appendChild(li);
      } else if (ns === NS.table && n === 'table') {
        const t = document.createElement('table');
        t.className = 'bordered';
        await odfNodes(c, t, ctx);
        out.appendChild(t);
      } else if (ns === NS.table && (n === 'table-row')) {
        const reps = Math.min(+c.getAttributeNS(NS.table, 'number-rows-repeated') || 1, 50);
        for (let i = 0; i < reps; i++) { const tr = document.createElement('tr'); await odfNodes(c, tr, ctx); out.appendChild(tr); }
      } else if (ns === NS.table && (n === 'table-cell' || n === 'covered-table-cell')) {
        if (n === 'covered-table-cell') continue;
        const reps = Math.min(+c.getAttributeNS(NS.table, 'number-columns-repeated') || 1, 30);
        for (let i = 0; i < reps; i++) {
          const td = document.createElement('td');
          const cs = +c.getAttributeNS(NS.table, 'number-columns-spanned') || 1;
          const rs = +c.getAttributeNS(NS.table, 'number-rows-spanned') || 1;
          if (cs > 1) td.colSpan = cs;
          if (rs > 1) td.rowSpan = rs;
          await odfNodes(c, td, ctx);
          out.appendChild(td);
        }
      } else if (ns === NS.draw && n === 'frame') {
        const img = c.getElementsByTagNameNS(NS.draw, 'image')[0];
        const box = c.getElementsByTagNameNS(NS.draw, 'text-box')[0];
        const wrap = document.createElement(ctx.slide ? 'div' : 'span');
        if (ctx.slide) {
          wrap.className = 'odp-frame';
          const g = a => c.getAttributeNS(NS.svg, a);
          wrap.style.cssText = `left:${g('x') || 0};top:${g('y') || 0};width:${g('width') || 'auto'};height:${g('height') || 'auto'}`;
        }
        if (img && img.getAttributeNS(NS.xlink, 'href')) {
          const url = await odfImage(ctx.zip, img.getAttributeNS(NS.xlink, 'href'));
          if (url) {
            const i = document.createElement('img');
            i.src = url;
            i.style.maxWidth = '100%';
            if (ctx.slide) { i.style.width = '100%'; i.style.height = '100%'; i.style.objectFit = 'contain'; }
            else { const w = c.getAttributeNS(NS.svg, 'width'); if (w) i.style.width = w; }
            wrap.appendChild(i);
          }
        } else if (box) await odfNodes(box, wrap, ctx);
        out.appendChild(wrap);
      } else if (ns === NS.draw && (n === 'custom-shape' || n === 'rect' || n === 'ellipse' || n === 'g')) {
        await odfNodes(c, out, ctx);
      } else if (ns === NS.text && (n === 'section' || n === 'soft-page-break' || n === 'sequence' || n === 'date' || n === 'time' || n === 'page-number' || n === 'bookmark-ref' || n === 'note-citation' || n === 'number')) {
        await odfNodes(c, out, ctx);
      } else if (ns === NS.text && (n === 'note-body' || n === 'tracked-changes' || n === 'sequence-decls' || n === 'variable-decls')) {
        // skip
      } else if (ns === NS.table && (n === 'table-column' || n === 'table-columns' || n === 'table-header-columns')) {
        // skip
      } else {
        await odfNodes(c, out, ctx);
      }
    }
  }

  async function renderOdt(zip) {
    const doc = new DOMParser().parseFromString(await zip.file('content.xml').async('string'), 'application/xml');
    const style = await odfStyles(zip, doc);
    const body = doc.getElementsByTagNameNS(NS.office, 'text')[0];
    const page = document.createElement('div');
    page.className = 'doc-flow paper';
    await odfNodes(body, page, { zip, style });
    document.getElementById('root').appendChild(page);
    loaded({ kind: 'odt' });
  }

  async function renderOdp(zip) {
    const doc = new DOMParser().parseFromString(await zip.file('content.xml').async('string'), 'application/xml');
    const style = await odfStyles(zip, doc);
    let w = 28, h = 15.75;
    if (zip.file('styles.xml')) {
      const st = await zip.file('styles.xml').async('string');
      const m = /fo:page-width="([\d.]+)cm"[^>]*fo:page-height="([\d.]+)cm"/.exec(st);
      if (m) { w = +m[1]; h = +m[2]; }
    }
    const box = document.createElement('div');
    box.className = 'odp-view';
    document.getElementById('root').appendChild(box);
    document.documentElement.classList.add('gray');
    const pages = doc.getElementsByTagNameNS(NS.draw, 'page');
    const avail = document.documentElement.clientWidth - 16;
    const pxPerCm = 96 / 2.54;
    for (const pg of pages) {
      const outer = document.createElement('div');
      outer.className = 'odp-outer';
      outer.style.height = (avail * h / w) + 'px';
      const slide = document.createElement('div');
      slide.className = 'odp-slide';
      slide.style.width = w + 'cm';
      slide.style.height = h + 'cm';
      slide.style.transform = `scale(${avail / (w * pxPerCm)})`;
      await odfNodes(pg, slide, { zip, style, slide: true });
      outer.appendChild(slide);
      box.appendChild(outer);
    }
    loaded({ kind: 'odp', pages: pages.length });
  }

  /* ---------- RTF ---------- */

  const CHARSET_CP = { 0: 'windows-1252', 161: 'windows-1253', 162: 'windows-1254', 177: 'windows-1255', 178: 'windows-1256', 186: 'windows-1257', 204: 'windows-1251', 238: 'windows-1250', 222: 'windows-874', 128: 'shift_jis', 134: 'gbk', 136: 'big5', 129: 'euc-kr' };
  const SKIP = new Set(['fonttbl', 'colortbl', 'stylesheet', 'info', 'header', 'headerl', 'headerr', 'headerf', 'footer', 'footerl', 'footerr', 'footerf', 'listtable', 'listoverridetable', 'rsidtbl', 'generator', 'xmlnstbl', 'themedata', 'colorschememapping', 'datastore', 'latentstyles', 'pgdsctbl', 'fldinst', 'object', 'filetbl', 'revtbl', 'pnseclvl', 'mmathPr', 'nonshppict', 'footnote', 'annotation', 'atnid', 'atnauthor', 'bkmkstart', 'bkmkend', 'xe', 'tc', 'shpinst', 'sp', 'sn', 'sv', 'userprops', 'docvar', 'wgrffmtfilter', 'listtext', 'pntext', 'pntxtb', 'pntxta']);

  function parseRtf(src) {
    const out = document.createElement('div');
    out.className = 'doc-flow paper';
    const fonts = {}, colors = [];
    let cp = 'windows-1252';
    // per-group state
    let s = { b: 0, i: 0, u: 0, fs: 24, cf: 0, hl: 0, f: null, uc: 1, skip: 0, dest: null, pict: null };
    const stack = [];
    let p = null, para = { align: '', rtl: false };
    let table = null, row = null, cell = null, inTbl = false;
    let bytes = [];
    let font = null, color = [0, 0, 0], colorSet = false;

    const container = () => (inTbl ? (cell = cell || document.createElement('td')) : out);
    const ensureP = () => {
      if (!p) {
        if (!inTbl && table) { table = null; row = null; }
        p = document.createElement('p');
        if (para.align) p.style.textAlign = para.align;
        p.dir = para.rtl ? 'rtl' : 'auto';
        container().appendChild(p);
      }
      return p;
    };
    const emit = t => {
      if (!t) return;
      if (s.dest === 'fonttbl') { if (font) font.name += t; return; }
      if (s.dest === 'colortbl') {
        for (const ch of t) if (ch === ';') { colors.push(colorSet ? `rgb(${color[0]},${color[1]},${color[2]})` : null); color = [0, 0, 0]; colorSet = false; }
        return;
      }
      if (s.skip || s.pict) return;
      const el = ensureP();
      const css = [];
      if (s.b) css.push('font-weight:700');
      if (s.i) css.push('font-style:italic');
      if (s.u) css.push('text-decoration:underline');
      if (s.fs && s.fs !== 24) css.push('font-size:' + s.fs / 2 + 'pt');
      if (s.cf && colors[s.cf]) css.push('color:' + colors[s.cf]);
      if (s.hl && colors[s.hl]) css.push('background-color:' + colors[s.hl]);
      if (s.f != null && fonts[s.f] && fonts[s.f].name) css.push('font-family:' + DocxModel.fontStack(fonts[s.f].name.replace(/;\s*$/, '').trim()));
      if (css.length) { const span = document.createElement('span'); span.style.cssText = css.join(';'); span.textContent = t; el.appendChild(span); }
      else el.appendChild(document.createTextNode(t));
    };
    const flushBytes = () => {
      if (!bytes.length) return;
      const enc = (s.f != null && fonts[s.f] && fonts[s.f].cp) || cp;
      let t;
      try { t = new TextDecoder(enc).decode(new Uint8Array(bytes)); } catch (e) { t = new TextDecoder('windows-1252').decode(new Uint8Array(bytes)); }
      bytes = [];
      emit(t);
    };
    const endPara = () => { flushBytes(); if (s.skip || s.dest || s.pict) return; if (!p) ensureP().innerHTML = '&nbsp;'; p = null; };
    const finishPict = pc => {
      const hex = pc.hex.replace(/[^0-9a-f]/gi, '');
      if (!pc.type || !hex) return;
      const arr = new Uint8Array(hex.length >> 1);
      for (let k = 0; k < arr.length; k++) arr[k] = parseInt(hex.substr(k * 2, 2), 16);
      const img = document.createElement('img');
      img.src = URL.createObjectURL(new Blob([arr], { type: pc.type }));
      if (pc.w) img.style.width = (pc.w / 15) + 'px';
      img.style.maxWidth = '100%';
      ensureP().appendChild(img);
    };

    let i = 0;
    const n = src.length;
    while (i < n) {
      const ch = src[i];
      if (ch === '{') { flushBytes(); stack.push(s); s = { ...s }; i++; continue; }
      if (ch === '}') {
        flushBytes();
        if (s.dest === 'fonttbl' && font) { fonts[font.id] = font; font = null; }
        const prev = stack.pop() || s;
        if (s.pict && s.pict !== prev.pict) finishPict(s.pict);
        s = prev;
        i++;
        continue;
      }
      if (ch === '\\') {
        const nx = src[i + 1];
        if (nx === "'") { bytes.push(parseInt(src.substr(i + 2, 2), 16) || 0); i += 4; continue; }
        if (nx === '\\' || nx === '{' || nx === '}') { bytes.push(nx.charCodeAt(0)); i += 2; continue; }
        if (nx === '~') { flushBytes(); emit('\u00A0'); i += 2; continue; }
        if (nx === '-' || nx === '_') { i += 2; continue; }
        if (nx === '*') { s.skip = 1; i += 2; continue; }
        if (nx === '\n' || nx === '\r') { endPara(); i += 2; continue; }
        const m = /^([a-zA-Z]+)(-?\d+)? ?/.exec(src.substr(i + 1, 40));
        if (!m) { i += 2; continue; }
        i += 1 + m[0].length;
        const word = m[1], arg = m[2] != null ? +m[2] : null;
        if (word !== 'u') flushBytes();
        if (word === 'fonttbl' || word === 'colortbl') { s.dest = word; continue; }
        if (s.dest === 'fonttbl') {
          if (word === 'f') { if (font) fonts[font.id] = font; font = { id: arg, name: '', cp: null }; }
          else if (word === 'fcharset' && font) font.cp = CHARSET_CP[arg] || null;
          continue;
        }
        if (s.dest === 'colortbl') {
          if (word === 'red') { color[0] = arg; colorSet = true; }
          else if (word === 'green') { color[1] = arg; colorSet = true; }
          else if (word === 'blue') { color[2] = arg; colorSet = true; }
          continue;
        }
        if (SKIP.has(word)) { s.skip = 1; continue; }
        if (word === 'pict') { s.pict = { hex: '', type: null, w: 0 }; s.skip = 0; continue; }
        if (s.pict) {
          if (word === 'pngblip') s.pict.type = 'image/png';
          else if (word === 'jpegblip') s.pict.type = 'image/jpeg';
          else if (word === 'picwgoal') s.pict.w = arg;
          else if (word === 'bin') i += arg || 0;
          continue;
        }
        switch (word) {
          case 'ansicpg': cp = ({ 1252: 'windows-1252', 1256: 'windows-1256', 1251: 'windows-1251', 1250: 'windows-1250', 1253: 'windows-1253', 1254: 'windows-1254', 1255: 'windows-1255', 932: 'shift_jis', 936: 'gbk', 950: 'big5', 949: 'euc-kr' })[arg] || cp; break;
          case 'par': case 'sect': case 'page': endPara(); break;
          case 'line': if (!s.skip) ensureP().appendChild(document.createElement('br')); break;
          case 'tab': emit('\t'); break;
          case 'emdash': emit('—'); break; case 'endash': emit('–'); break;
          case 'bullet': emit('•'); break;
          case 'lquote': emit('‘'); break; case 'rquote': emit('’'); break;
          case 'ldblquote': emit('“'); break; case 'rdblquote': emit('”'); break;
          case 'u': {
            flushBytes();
            emit(String.fromCharCode(arg < 0 ? arg + 65536 : arg));
            let skip = s.uc;
            while (skip > 0 && i < n) {
              if (src[i] === '\\' && src[i + 1] === "'") { i += 4; skip--; }
              else if (src[i] === '\\' || src[i] === '{' || src[i] === '}') break;
              else { i++; skip--; }
            }
            break;
          }
          case 'uc': s.uc = arg || 0; break;
          case 'b': s.b = arg === 0 ? 0 : 1; break;
          case 'i': s.i = arg === 0 ? 0 : 1; break;
          case 'ul': s.u = arg === 0 ? 0 : 1; break;
          case 'ulnone': s.u = 0; break;
          case 'fs': s.fs = arg || 24; break;
          case 'cf': s.cf = arg || 0; break;
          case 'highlight': case 'cb': s.hl = arg || 0; break;
          case 'f': s.f = arg; break;
          case 'plain': s.b = 0; s.i = 0; s.u = 0; s.fs = 24; s.cf = 0; s.hl = 0; break;
          case 'pard': para = { align: '', rtl: false }; inTbl = false; break;
          case 'ql': para.align = 'left'; break; case 'qr': para.align = 'right'; break;
          case 'qc': para.align = 'center'; break; case 'qj': para.align = 'justify'; break;
          case 'rtlpar': para.rtl = true; break; case 'ltrpar': para.rtl = false; break;
          case 'intbl': inTbl = true; break;
          case 'cell': case 'nestcell': {
            flushBytes(); p = null;
            if (!table) { table = document.createElement('table'); table.className = 'bordered'; out.appendChild(table); }
            if (!row) row = table.insertRow();
            row.appendChild(cell || document.createElement('td'));
            cell = null;
            break;
          }
          case 'row': case 'nestrow': row = null; p = null; break;
        }
        continue;
      }
      if (ch === '\r' || ch === '\n') { i++; continue; }
      let j = i;
      while (j < n && src[j] !== '\\' && src[j] !== '{' && src[j] !== '}' && src[j] !== '\r' && src[j] !== '\n') j++;
      const chunk = src.slice(i, j);
      if (s.pict) s.pict.hex += chunk;
      else for (let k = 0; k < chunk.length; k++) bytes.push(chunk.charCodeAt(k) & 0xFF);
      i = j;
    }
    flushBytes();
    return out;
  }

  async function renderRtf(bytes) {
    const src = new TextDecoder('latin1').decode(bytes);
    const out = parseRtf(src);
    // drop empty trailing paragraphs
    while (out.lastChild && out.lastChild.tagName === 'P' && !out.lastChild.textContent.trim() && !out.lastChild.querySelector('img')) out.lastChild.remove();
    document.getElementById('root').appendChild(out);
    loaded({ kind: 'rtf' });
  }

  /* ---------- EPUB ---------- */

  async function renderEpub(zip) {
    const parse = async p => new DOMParser().parseFromString(await zip.file(p).async('string'), 'application/xhtml+xml');
    const container = await parse('META-INF/container.xml');
    const opfPath = container.getElementsByTagName('rootfile')[0].getAttribute('full-path');
    const base = opfPath.replace(/[^/]*$/, '');
    const opf = await parse(opfPath);
    const items = {};
    for (const it of opf.getElementsByTagName('item')) items[it.getAttribute('id')] = it.getAttribute('href');
    const join = (dir, rel) => {
      const out = [];
      for (const part of (dir + rel).split('/')) { if (part === '..') out.pop(); else if (part !== '.') out.push(part); }
      return decodeURIComponent(out.join('/'));
    };
    const book = document.createElement('div');
    book.className = 'doc-flow paper epub';
    for (const ref of opf.getElementsByTagName('itemref')) {
      const href = items[ref.getAttribute('idref')];
      if (!href) continue;
      const path = join(base, href);
      if (!zip.file(path)) continue;
      const d = await parse(path);
      const body = d.getElementsByTagName('body')[0];
      if (!body) continue;
      const dir = path.replace(/[^/]*$/, '');
      const sec = document.createElement('section');
      for (const c of [...body.childNodes]) sec.appendChild(document.importNode(c, true));
      sec.querySelectorAll('script,style,link,iframe,object,embed').forEach(e => e.remove());
      sec.querySelectorAll('*').forEach(e => { for (const a of [...e.attributes]) if (/^on/i.test(a.name)) e.removeAttribute(a.name); });
      for (const img of sec.querySelectorAll('img, image')) {
        const src = img.getAttribute('src') || img.getAttribute('xlink:href') || img.getAttributeNS('http://www.w3.org/1999/xlink', 'href');
        if (!src) continue;
        const f = join(dir, src.split('#')[0]);
        if (zip.file(f)) {
          const url = URL.createObjectURL(new Blob([await zip.file(f).async('uint8array')]));
          if (img.tagName.toLowerCase() === 'image') {
            const i2 = document.createElement('img'); i2.src = url; img.closest('svg') ? img.closest('svg').replaceWith(i2) : img.replaceWith(i2);
          } else img.src = url;
        }
      }
      sec.querySelectorAll('a[href]').forEach(a => { if (!/^https?:/.test(a.getAttribute('href'))) a.removeAttribute('href'); });
      book.appendChild(sec);
    }
    document.getElementById('root').appendChild(book);
    loaded({ kind: 'epub' });
  }

  return { renderDoc, renderPpt, renderOdt, renderOdp, renderRtf, renderEpub, docToHtml };
})();
