/* DocxModel: turns a .docx into editable HTML and back.
 *
 * The idea: keep the original XML in memory and only rewrite what the user
 * changed. Every paragraph, run, table, row and cell in the HTML carries a
 * data-k key that points at its original XML node. On save we walk the HTML,
 * clone the original properties (pPr / rPr / tblPr ...) and apply only the
 * differences between what the user sees now and what the original produced.
 * Things the editor can't edit (images, shapes, footnote marks, equations ...)
 * are shown as locked boxes and written back byte-for-byte. Headers, footers,
 * footnotes, comments and every other part of the package are untouched. */
'use strict';

const DocxModel = (() => {
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
  const CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
  const REL_IMAGE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
  const REL_LINK = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink';
  const REL_NUM = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering';
  const REL_STYLES = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles';

  // schema order of child elements (Word rejects files with wrong order)
  const RPR_ORDER = ['rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'dstrike', 'outline', 'shadow', 'emboss', 'imprint', 'noProof', 'snapToGrid', 'vanish', 'webHidden', 'color', 'spacing', 'w', 'kern', 'position', 'sz', 'szCs', 'highlight', 'u', 'effect', 'bdr', 'shd', 'fitText', 'vertAlign', 'rtl', 'cs', 'em', 'lang', 'eastAsianLayout', 'specVanish', 'oMath'];
  const PPR_ORDER = ['pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr', 'widowControl', 'numPr', 'suppressLineNumbers', 'pBdr', 'shd', 'tabs', 'suppressAutoHyphens', 'kinsoku', 'wordWrap', 'overflowPunct', 'topLinePunct', 'autoSpaceDE', 'autoSpaceDN', 'bidi', 'adjustRightInd', 'snapToGrid', 'spacing', 'ind', 'contextualSpacing', 'mirrorIndents', 'suppressOverlap', 'jc', 'textDirection', 'textAlignment', 'textboxTightWrap', 'outlineLvl', 'divId', 'cnfStyle', 'rPr', 'sectPr', 'pPrChange'];
  const SECT_ORDER = ['headerReference', 'footerReference', 'footnotePr', 'endnotePr', 'type', 'pgSz', 'pgMar', 'paperSrc', 'pgBorders', 'lnNumType', 'pgNumType', 'cols', 'formProt', 'vAlign', 'noEndnote', 'titlePg', 'textDirection', 'bidi', 'rtlGutter', 'docGrid', 'printerSettings', 'sectPrChange'];
  const TCPR_ORDER = ['cnfStyle', 'tcW', 'gridSpan', 'hMerge', 'vMerge', 'tcBorders', 'shd', 'noWrap', 'tcMar', 'textDirection', 'tcFitText', 'vAlign', 'hideMark'];

  const HIGHLIGHT = {
    yellow: 'FFFF00', green: '00FF00', cyan: '00FFFF', magenta: 'FF00FF', blue: '0000FF', red: 'FF0000',
    darkBlue: '000080', darkCyan: '008080', darkGreen: '008000', darkMagenta: '800080', darkRed: '800000',
    darkYellow: '808000', darkGray: '808080', lightGray: 'C0C0C0', black: '000000', white: 'FFFFFF',
  };
  const RTL_CHARS = /[\u0590-\u08FF\uFB1D-\uFDFF\uFE70-\uFEFF]/;

  /* ---------- small XML helpers ---------- */
  const ln = n => n.localName;
  const kids = (el, name) => el ? [...el.children].filter(c => !name || ln(c) === name) : [];
  const kid = (el, name) => el ? [...el.children].find(c => ln(c) === name) || null : null;
  const wattr = (el, a) => {
    if (!el) return null;
    const v = el.getAttributeNS(W, a);
    return v != null && v !== '' ? v : el.getAttribute('w:' + a);
  };
  const isOn = el => {
    if (!el) return undefined;
    const v = wattr(el, 'val');
    return !(v === '0' || v === 'false' || v === 'off' || v === 'none');
  };
  const num = v => (v == null || v === '' || isNaN(+v) ? null : +v);

  function parseXml(s) {
    const d = new DOMParser().parseFromString(s, 'application/xml');
    if (d.getElementsByTagName('parsererror').length) throw new Error('Bad XML in document');
    return d;
  }

  /* ---------- property parsing ---------- */

  function parseRPr(rPr) {
    const o = {};
    if (!rPr) return o;
    for (const c of rPr.children) {
      const n = ln(c);
      switch (n) {
        case 'b': case 'bCs': case 'i': case 'iCs': case 'strike': case 'dstrike': case 'caps':
        case 'smallCaps': case 'vanish': case 'rtl': case 'cs':
          o[n] = isOn(c); break;
        case 'sz': case 'szCs': o[n] = num(wattr(c, 'val')); break;
        case 'color': { const v = wattr(c, 'val'); o.color = v && v !== 'auto' ? v.toUpperCase() : 'auto'; break; }
        case 'highlight': { const v = wattr(c, 'val'); o.highlight = HIGHLIGHT[v] || null; break; }
        case 'shd': { const f = wattr(c, 'fill'); if (f && f !== 'auto') o.shd = f.toUpperCase(); break; }
        case 'u': { const v = wattr(c, 'val'); o.u = !!v && v !== 'none'; break; }
        case 'vertAlign': { const v = wattr(c, 'val'); o.vertAlign = v === 'superscript' ? 'super' : v === 'subscript' ? 'sub' : ''; break; }
        case 'rStyle': o.rStyle = wattr(c, 'val'); break;
        case 'rFonts': {
          o.fonts = {};
          for (const k of ['ascii', 'hAnsi', 'cs', 'eastAsia', 'asciiTheme', 'hAnsiTheme', 'cstheme', 'eastAsiaTheme']) {
            const v = wattr(c, k);
            if (v) o.fonts[k] = v;
          }
          break;
        }
      }
    }
    return o;
  }

  function parsePPr(pPr) {
    const o = {};
    if (!pPr) return o;
    for (const c of pPr.children) {
      const n = ln(c);
      switch (n) {
        case 'pStyle': o.pStyle = wattr(c, 'val'); break;
        case 'jc': o.jc = wattr(c, 'val'); break;
        case 'bidi': o.bidi = isOn(c); break;
        case 'keepNext': o.keepNext = isOn(c); break;
        case 'contextualSpacing': o.contextualSpacing = isOn(c); break;
        case 'spacing': o.spacing = {
          before: num(wattr(c, 'before')), after: num(wattr(c, 'after')),
          line: num(wattr(c, 'line')), lineRule: wattr(c, 'lineRule'),
          beforeAuto: isOn(c) && wattr(c, 'beforeAutospacing') === '1', afterAuto: wattr(c, 'afterAutospacing') === '1',
        }; break;
        case 'ind': o.ind = {
          left: num(wattr(c, 'left') ?? wattr(c, 'start')), right: num(wattr(c, 'right') ?? wattr(c, 'end')),
          firstLine: num(wattr(c, 'firstLine')), hanging: num(wattr(c, 'hanging')),
        }; break;
        case 'numPr': {
          const id = kid(c, 'numId'), lvl = kid(c, 'ilvl');
          o.numPr = { numId: id ? wattr(id, 'val') : null, ilvl: lvl ? +wattr(lvl, 'val') || 0 : 0 };
          break;
        }
        case 'shd': { const f = wattr(c, 'fill'); if (f && f !== 'auto') o.shd = f.toUpperCase(); break; }
        case 'pBdr': o.pBdr = c; break;
        case 'rPr': o.markRPr = parseRPr(c); break;
      }
    }
    return o;
  }

  function mergeSpacing(a, b) {
    if (!a) return b; if (!b) return a;
    const o = { ...a };
    for (const k in b) if (b[k] != null && b[k] !== false) o[k] = b[k];
    return o;
  }

  function mergeP(a, b) {
    const o = { ...a, ...b };
    if (a.spacing || b.spacing) o.spacing = mergeSpacing(a.spacing, b.spacing);
    if (a.ind || b.ind) o.ind = mergeSpacing(a.ind, b.ind);
    return o;
  }

  function mergeR(a, b) {
    const o = { ...a, ...b };
    if (a.fonts || b.fonts) o.fonts = { ...(a.fonts || {}), ...(b.fonts || {}) };
    return o;
  }

  /* ---------- the model ---------- */

  class Model {
    constructor() {
      this.nodes = [];        // data-k -> original XML node
      this.newStyles = {};    // style ids we added (Heading 1 ... ) -> xml string
    }

    key(node) { this.nodes.push(node); return this.nodes.length - 1; }
    node(k) { return k == null || k === '' ? null : this.nodes[+k] || null; }

    async load(bytes) {
      this.zip = bytes ? await JSZip.loadAsync(bytes) : await DocxModel.blankZip();
      const zip = this.zip;
      const read = async p => (zip.file(p) ? zip.file(p).async('string') : null);
      // locate the main part
      const rootRels = parseXml(await read('_rels/.rels'));
      const main = [...rootRels.getElementsByTagNameNS(PKG_REL, 'Relationship')]
        .find(r => /officeDocument$/.test(r.getAttribute('Type')));
      this.mainPath = main ? main.getAttribute('Target').replace(/^\//, '') : 'word/document.xml';
      this.dir = this.mainPath.replace(/[^/]+$/, '');
      this.relsPath = this.dir + '_rels/' + this.mainPath.split('/').pop() + '.rels';
      this.doc = parseXml(await read(this.mainPath));
      this.body = this.doc.getElementsByTagNameNS(W, 'body')[0];
      if (!this.body) throw new Error('Ce document Word (format « Strict ») ne peut pas être modifié ici.');
      const relsXml = await read(this.relsPath);
      this.rels = parseXml(relsXml || `<Relationships xmlns="${PKG_REL}"/>`);
      this.relMap = {};
      for (const r of this.rels.getElementsByTagNameNS(PKG_REL, 'Relationship'))
        this.relMap[r.getAttribute('Id')] = { type: r.getAttribute('Type'), target: r.getAttribute('Target'), mode: r.getAttribute('TargetMode') };
      const relTarget = type => {
        const r = Object.values(this.relMap).find(x => x.type.endsWith('/' + type));
        return r ? this.resolve(r.target) : null;
      };
      this.stylesPath = relTarget('styles');
      this.numberingPath = relTarget('numbering');
      this.themePath = relTarget('theme');
      this.stylesDoc = this.stylesPath ? parseXml(await read(this.stylesPath) || `<w:styles xmlns:w="${W}"/>`) : null;
      this.numDoc = this.numberingPath && zip.file(this.numberingPath) ? parseXml(await read(this.numberingPath)) : null;
      this.themeFonts = { major: 'Calibri Light', minor: 'Calibri', majorCs: 'Times New Roman', minorCs: 'Arial' };
      if (this.themePath && zip.file(this.themePath)) {
        const t = await read(this.themePath);
        const grab = (tag, sub) => {
          const m = new RegExp(`<a:${tag}>[\\s\\S]*?<a:${sub} typeface="([^"]*)"`).exec(t);
          return m ? m[1] : null;
        };
        this.themeFonts.major = grab('majorFont', 'latin') || this.themeFonts.major;
        this.themeFonts.minor = grab('minorFont', 'latin') || this.themeFonts.minor;
        this.themeFonts.majorCs = grab('majorFont', 'cs') || this.themeFonts.majorCs;
        this.themeFonts.minorCs = grab('minorFont', 'cs') || this.themeFonts.minorCs;
      }
      this.readStyles();
      this.readNumbering();
      this.images = {};
      for (const [id, r] of Object.entries(this.relMap)) {
        if (r.type === REL_IMAGE && r.mode !== 'External') {
          const f = zip.file(this.resolve(r.target));
          if (f) {
            const ext = r.target.split('.').pop().toLowerCase();
            const mime = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', svg: 'image/svg+xml', webp: 'image/webp' }[ext];
            if (mime) this.images[id] = URL.createObjectURL(new Blob([await f.async('uint8array')], { type: mime }));
          }
        }
      }
      // final section properties of the body
      this.sectPr = kids(this.body, 'sectPr').pop() || null;
      if (!this.sectPr) {
        this.sectPr = this.doc.createElementNS(W, 'w:sectPr');
        this.body.appendChild(this.sectPr);
      }
    }

    resolve(target) {
      if (target.startsWith('/')) return target.slice(1);
      const parts = (this.dir + target).split('/');
      const out = [];
      for (const p of parts) { if (p === '..') out.pop(); else if (p !== '.') out.push(p); }
      return out.join('/');
    }

    /* ----- styles ----- */
    readStyles() {
      this.styles = {};
      this.defaultR = {};
      this.defaultP = {};
      this.defaultPStyle = null;
      const sd = this.stylesDoc;
      if (!sd) return;
      const dd = sd.getElementsByTagNameNS(W, 'docDefaults')[0];
      if (dd) {
        const rd = dd.getElementsByTagNameNS(W, 'rPrDefault')[0];
        const pd = dd.getElementsByTagNameNS(W, 'pPrDefault')[0];
        if (rd) this.defaultR = parseRPr(kid(rd, 'rPr'));
        if (pd) this.defaultP = parsePPr(kid(pd, 'pPr'));
      }
      for (const s of sd.getElementsByTagNameNS(W, 'style')) {
        const id = wattr(s, 'styleId');
        const name = kid(s, 'name');
        const st = {
          id, type: wattr(s, 'type'),
          name: name ? wattr(name, 'val') : id,
          basedOn: kid(s, 'basedOn') ? wattr(kid(s, 'basedOn'), 'val') : null,
          next: kid(s, 'next') ? wattr(kid(s, 'next'), 'val') : null,
          ppr: parsePPr(kid(s, 'pPr')),
          rpr: parseRPr(kid(s, 'rPr')),
        };
        this.styles[id] = st;
        if (st.type === 'paragraph' && wattr(s, 'default') === '1') this.defaultPStyle = id;
      }
    }

    styleChain(id) {
      const chain = [];
      const seen = new Set();
      while (id && this.styles[id] && !seen.has(id)) { seen.add(id); chain.unshift(this.styles[id]); id = this.styles[id].basedOn; }
      return chain;
    }

    paraStyle(id) {
      id = id || this.defaultPStyle;
      let p = { ...this.defaultP }, r = { ...this.defaultR };
      for (const s of this.styleChain(id)) { p = mergeP(p, s.ppr); r = mergeR(r, s.rpr); }
      return { ppr: p, rpr: r };
    }

    charStyle(id) {
      let r = {};
      for (const s of this.styleChain(id)) r = mergeR(r, s.rpr);
      return r;
    }

    // find a style id by its English built-in name (heading 1, Title ...)
    styleIdByName(name) {
      const lc = name.toLowerCase();
      for (const s of Object.values(this.styles)) if ((s.name || '').toLowerCase() === lc && s.type === 'paragraph') return s.id;
      return null;
    }

    // make sure a built-in paragraph style exists; returns its id
    ensureStyle(builtin) {
      const def = BUILTIN_STYLES[builtin];
      let id = this.styleIdByName(def.name);
      if (id) return id;
      id = def.id;
      if (this.styles[id]) return id;
      const xml = def.xml;
      this.newStyles[id] = xml;
      const el = parseXml(`<w:styles xmlns:w="${W}">${xml}</w:styles>`).documentElement.firstElementChild;
      const name = kid(el, 'name');
      this.styles[id] = {
        id, type: 'paragraph', name: wattr(name, 'val'),
        basedOn: kid(el, 'basedOn') ? wattr(kid(el, 'basedOn'), 'val') : null,
        next: kid(el, 'next') ? wattr(kid(el, 'next'), 'val') : null,
        ppr: parsePPr(kid(el, 'pPr')), rpr: parseRPr(kid(el, 'rPr')),
      };
      return id;
    }

    /* ----- numbering ----- */
    readNumbering() {
      this.abstracts = {};
      this.nums = {};
      if (!this.numDoc) return;
      for (const a of this.numDoc.getElementsByTagNameNS(W, 'abstractNum')) {
        const levels = {};
        for (const l of kids(a, 'lvl')) {
          const il = +wattr(l, 'ilvl') || 0;
          levels[il] = {
            start: kid(l, 'start') ? +wattr(kid(l, 'start'), 'val') : 1,
            fmt: kid(l, 'numFmt') ? wattr(kid(l, 'numFmt'), 'val') : 'decimal',
            text: kid(l, 'lvlText') ? wattr(kid(l, 'lvlText'), 'val') || '' : '',
            ppr: parsePPr(kid(l, 'pPr')),
            font: kid(l, 'rPr') ? parseRPr(kid(l, 'rPr')).fonts : null,
          };
        }
        this.abstracts[wattr(a, 'abstractNumId')] = levels;
      }
      for (const n of this.numDoc.getElementsByTagNameNS(W, 'num')) {
        const an = kid(n, 'abstractNumId');
        const overrides = {};
        for (const o of kids(n, 'lvlOverride')) {
          const so = kid(o, 'startOverride');
          if (so) overrides[+wattr(o, 'ilvl') || 0] = +wattr(so, 'val');
        }
        this.nums[wattr(n, 'numId')] = { abs: an ? wattr(an, 'val') : null, overrides };
      }
    }

    level(numId, ilvl) {
      const n = this.nums[numId];
      if (!n) return null;
      const a = this.abstracts[n.abs];
      return a ? a[ilvl] || a[0] || null : null;
    }

    /* ---------- rendering to HTML ---------- */

    fontName(fonts, cs) {
      if (!fonts) return null;
      if (cs) {
        if (fonts.cs) return fonts.cs;
        if (fonts.cstheme) return /major/.test(fonts.cstheme) ? this.themeFonts.majorCs : this.themeFonts.minorCs;
      }
      if (fonts.ascii) return fonts.ascii;
      if (fonts.hAnsi) return fonts.hAnsi;
      const t = fonts.asciiTheme || fonts.hAnsiTheme;
      if (t) return /major/.test(t) ? this.themeFonts.major : this.themeFonts.minor;
      return null;
    }

    // normalized formatting used both for CSS and for change detection
    fmtOf(rpr, cs) {
      return {
        b: !!(cs && rpr.bCs != null ? rpr.bCs : rpr.b),
        i: !!(cs && rpr.iCs != null ? rpr.iCs : rpr.i),
        u: !!rpr.u,
        s: !!(rpr.strike || rpr.dstrike),
        sz: (cs ? rpr.szCs || rpr.sz : rpr.sz) || 20,
        color: rpr.color && rpr.color !== 'auto' ? rpr.color : '000000',
        hl: rpr.highlight || rpr.shd || '',
        font: this.fontName(rpr.fonts, cs) || this.themeFonts.minor,
        va: rpr.vertAlign || '',
      };
    }

    cssOfFmt(f) {
      const st = [];
      st.push(`font-weight:${f.b ? 700 : 400}`);
      st.push(`font-style:${f.i ? 'italic' : 'normal'}`);
      const dec = [f.u && 'underline', f.s && 'line-through'].filter(Boolean).join(' ');
      st.push(`text-decoration:${dec || 'none'}`);
      st.push(`font-size:${f.sz / 2}pt`);
      st.push(`color:#${f.color}`);
      st.push(`font-family:${fontStack(f.font)}`);
      if (f.hl) st.push(`background-color:#${f.hl}`);
      return st.join(';');
    }

    paraCss(ppr) {
      const st = [];
      const sp = ppr.spacing || {};
      const tw = v => (v / 20) + 'pt';
      st.push(`padding-top:${sp.beforeAuto ? '14pt' : tw(sp.before || 0)}`);
      st.push(`padding-bottom:${sp.afterAuto ? '14pt' : tw(sp.after || 0)}`);
      if (sp.line) {
        if (!sp.lineRule || sp.lineRule === 'auto') st.push(`line-height:${(sp.line / 240 * 1.17).toFixed(3)}`);
        else st.push(`line-height:${tw(sp.line)}`);
      } else st.push('line-height:1.17');
      const ind = ppr.ind || {};
      let start = ind.left || 0;
      let first = ind.firstLine || 0;
      if (ind.hanging) first = -ind.hanging;
      if (ppr.numPr && ppr.numPr.numId && ppr.numPr.numId !== '0') {
        const lv = this.level(ppr.numPr.numId, ppr.numPr.ilvl);
        if (lv && lv.ppr.ind) {
          if (ind.left == null) start = lv.ppr.ind.left || 0;
          if (ind.hanging == null && ind.firstLine == null) first = lv.ppr.ind.hanging ? -lv.ppr.ind.hanging : (lv.ppr.ind.firstLine || 0);
        }
      }
      st.push(`padding-inline-start:${tw(Math.max(0, start))}`);
      st.push(`padding-inline-end:${tw(Math.max(0, ind.right || 0))}`);
      st.push(`text-indent:${tw(first)}`);
      const jc = { left: 'start', start: 'start', right: 'end', end: 'end', center: 'center', both: 'justify', distribute: 'justify' }[ppr.jc] || 'start';
      st.push(`text-align:${jc}`);
      st.push(`background-color:${ppr.shd ? '#' + ppr.shd : 'transparent'}`);
      return st.join(';');
    }

    // full paragraph style (pPr side + rPr side) for a p element
    applyParaStyle(p, ppr, rprBase) {
      const f = this.fmtOf(rprBase, ppr.bidi);
      p.style.cssText = this.paraCss(ppr) + ';' + this.cssOfFmt({ ...f, hl: '' });
      p.dir = ppr.bidi ? 'rtl' : 'ltr';
    }

    // effective pPr for a paragraph element, including editor overrides
    effectivePPr(p) {
      const orig = this.node(p.dataset.k);
      const direct = orig ? parsePPr(kid(orig, 'pPr')) : {};
      const styleId = p.dataset.pstyle || direct.pStyle;
      const base = this.paraStyle(styleId);
      let ppr = mergeP(base.ppr, direct);
      if (p.dataset.pstyle) {
        // a new style replaces direct spacing/indent of the old one? no: Word keeps direct formatting
        ppr.pStyle = p.dataset.pstyle;
      }
      const d = p.dataset;
      if (d.jc) ppr.jc = d.jc;
      if (d.bidi) ppr.bidi = d.bidi === '1';
      if (d.line || d.lineRule || d.before || d.after) {
        ppr.spacing = { ...(ppr.spacing || {}) };
        if (d.line) { ppr.spacing.line = +d.line; ppr.spacing.lineRule = d.lineRule || 'auto'; }
        if (d.before) { ppr.spacing.before = +d.before; ppr.spacing.beforeAuto = false; }
        if (d.after) { ppr.spacing.after = +d.after; ppr.spacing.afterAuto = false; }
      }
      if (d.indl || d.indr || d.first) {
        ppr.ind = { ...(ppr.ind || {}) };
        if (d.indl) ppr.ind.left = +d.indl;
        if (d.indr) ppr.ind.right = +d.indr;
        if (d.first) { const v = +d.first; if (v < 0) { ppr.ind.hanging = -v; ppr.ind.firstLine = null; } else { ppr.ind.firstLine = v; ppr.ind.hanging = null; } }
      }
      if (d.shd != null) ppr.shd = d.shd || null;
      if (d.list) {
        if (d.list === 'none') ppr.numPr = null;
        else ppr.numPr = { numId: d.list === 'bullet' ? '__bullet' : '__number', ilvl: +(d.ilvl || 0) };
      }
      return { ppr, rpr: base.rpr };
    }

    refreshPara(p) {
      const { ppr, rpr } = this.effectivePPr(p);
      this.applyParaStyle(p, ppr, rpr);
    }

    // run-level CSS (only what the run itself sets; the rest is inherited from the p)
    runCss(rpr, paraR, cs) {
      const full = mergeR(paraR, rpr);
      const f = this.fmtOf(full, cs);
      const st = [];
      const has = k => rpr[k] !== undefined;
      if (has('b') || has('bCs') || has('rStyle')) st.push(`font-weight:${f.b ? 700 : 400}`);
      if (has('i') || has('iCs') || has('rStyle')) st.push(`font-style:${f.i ? 'italic' : 'normal'}`);
      if (has('u') || has('strike') || has('dstrike') || has('rStyle')) {
        const dec = [f.u && 'underline', f.s && 'line-through'].filter(Boolean).join(' ');
        st.push(`text-decoration:${dec || 'none'}`);
      }
      if (has('sz') || has('szCs') || has('rStyle') || cs) st.push(`font-size:${f.sz / 2}pt`);
      if (has('color') || has('rStyle')) st.push(`color:#${f.color}`);
      if (has('fonts') || has('rStyle') || cs) st.push(`font-family:${fontStack(f.font)}`);
      if (f.hl) st.push(`background-color:#${f.hl}`);
      if (full.caps) st.push('text-transform:uppercase');
      if (full.smallCaps) st.push('font-variant:small-caps');
      return st.join(';');
    }

    render(container) {
      this.container = container;
      container.innerHTML = '';
      this.renderBlocks(this.body, container);
      if (!container.querySelector('p')) {
        const p = document.createElement('p');
        p.appendChild(document.createElement('br'));
        container.appendChild(p);
        this.refreshPara(p);
      }
      this.renumber();
    }

    renderBlocks(parent, out) {
      for (const el of parent.children) {
        const n = ln(el);
        if (n === 'p') out.appendChild(this.renderPara(el));
        else if (n === 'tbl') out.appendChild(this.renderTable(el));
        else if (n === 'sdt') this.renderBlocks(kid(el, 'sdtContent') || el, out);
        else if (n === 'customXml' || n === 'ins' || n === 'moveTo') this.renderBlocks(el, out);
        else if (n === 'sectPr' || n === 'tcPr' || n === 'trPr' || n === 'tblPr' || n === 'tblGrid' || n === 'sdtPr' || n === 'sdtEndPr' || n === 'bookmarkStart' || n === 'bookmarkEnd' || n === 'proofErr' ||
                 n === 'commentRangeStart' || n === 'commentRangeEnd' || n === 'permStart' || n === 'permEnd' ||
                 n === 'del' || n === 'moveFrom') continue;
        else {
          const d = document.createElement('div');
          d.className = 'opaque-block';
          d.contentEditable = 'false';
          d.dataset.k = this.key(el);
          d.textContent = (el.textContent || '').trim().slice(0, 200) || '[objet]';
          out.appendChild(d);
        }
      }
    }

    renderPara(pEl) {
      const p = document.createElement('p');
      p.dataset.k = this.key(pEl);
      const direct = parsePPr(kid(pEl, 'pPr'));
      const base = this.paraStyle(direct.pStyle);
      const ppr = mergeP(base.ppr, direct);
      this.applyParaStyle(p, ppr, base.rpr);
      this.renderInline(pEl, p, base.rpr, !!ppr.bidi);
      if (!p.textContent && !p.querySelector('img,.opaque,br')) {
        // empty paragraph: use the paragraph mark size so it has the right height
        if (direct.markRPr && direct.markRPr.sz) p.style.fontSize = direct.markRPr.sz / 2 + 'pt';
        p.appendChild(document.createElement('br'));
      }
      return p;
    }

    renderInline(parent, out, paraR, bidi) {
      for (const el of parent.children) {
        const n = ln(el);
        if (n === 'r') this.renderRun(el, out, paraR, bidi);
        else if (n === 'hyperlink') {
          const a = document.createElement('a');
          a.dataset.k = this.key(el);
          const rid = el.getAttributeNS(R, 'id');
          if (rid && this.relMap[rid]) a.href = this.relMap[rid].target;
          else a.href = '#' + (wattr(el, 'anchor') || '');
          this.renderInline(el, a, paraR, bidi);
          out.appendChild(a);
        } else if (n === 'ins' || n === 'moveTo' || n === 'smartTag' || n === 'customXml' || n === 'fldSimple' || n === 'dir' || n === 'bdo') {
          this.renderInline(el, out, paraR, bidi);
        } else if (n === 'sdt') {
          this.renderInline(kid(el, 'sdtContent') || el, out, paraR, bidi);
        } else if (n === 'oMath' || n === 'oMathPara' || n === 'AlternateContent') {
          out.appendChild(this.opaque(el, (el.textContent || '').trim() || '[formule]', 'math'));
        } else if (n === 'commentRangeStart' || n === 'commentRangeEnd' || n === 'bookmarkStart' || n === 'bookmarkEnd') {
          // invisible markers, written back if both ends survive
          out.appendChild(this.opaque(el, '', 'mark'));
        }
        // pPr, bookmarks, comment ranges, proofErr, del, moveFrom: not shown
      }
    }

    opaque(el, label, cls) {
      const s = document.createElement('span');
      s.className = 'opaque' + (cls ? ' ' + cls : '');
      s.contentEditable = 'false';
      s.dataset.k = this.key(el);
      s.textContent = label;
      return s;
    }

    renderRun(rEl, out, paraR, bidi) {
      const rPrEl = kid(rEl, 'rPr');
      const rpr = parseRPr(rPrEl);
      const full = rpr.rStyle ? mergeR(this.charStyle(rpr.rStyle), rpr) : rpr;
      const text = rEl.textContent || '';
      const cs = !!(full.rtl || full.cs || RTL_CHARS.test(text));
      const span = document.createElement('span');
      span.dataset.k = this.key(rEl);
      const css = this.runCss(full, paraR, cs);
      if (css) span.style.cssText = css;
      if (full.vanish) span.classList.add('hidden-text');
      let buf = '';
      const flush = () => { if (buf) { span.appendChild(document.createTextNode(buf)); buf = ''; } };
      let wrap = span;
      if (full.vertAlign) {
        wrap = document.createElement(full.vertAlign === 'super' ? 'sup' : 'sub');
        span.appendChild(wrap);
      }
      const add = node => { flush(); wrap.appendChild(node); };
      const flushTo = () => { if (buf) { wrap.appendChild(document.createTextNode(buf)); buf = ''; } };
      for (const c of rEl.children) {
        const n = ln(c);
        if (n === 't') buf += c.textContent;
        else if (n === 'tab' || n === 'ptab') buf += '\t';
        else if (n === 'noBreakHyphen') buf += '\u2011';
        else if (n === 'softHyphen') buf += '\u00AD';
        else if (n === 'cr') { flushTo(); wrap.appendChild(document.createElement('br')); }
        else if (n === 'br') {
          flushTo();
          const type = wattr(c, 'type');
          if (type === 'page' || type === 'column') {
            const pb = this.opaque(c, type === 'page' ? 'Saut de page' : 'Saut de colonne', 'pgbreak');
            wrap.appendChild(pb);
          } else wrap.appendChild(document.createElement('br'));
        }
        else if (n === 'sym') {
          flushTo();
          const ch = wattr(c, 'char');
          const code = parseInt(ch || '0', 16);
          wrap.appendChild(this.opaque(c, symbolChar(code), 'sym'));
        }
        else if (n === 'drawing' || n === 'pict' || n === 'object' || n === 'AlternateContent') {
          flushTo();
          wrap.appendChild(this.renderDrawing(c));
        }
        else if (n === 'commentReference') {
          flushTo();
          wrap.appendChild(this.opaque(c, '\u{1F4AC}', 'cref'));
        }
        else if (n === 'footnoteReference' || n === 'endnoteReference') {
          flushTo();
          const o = this.opaque(c, wattr(c, 'id') || '*', 'noteref');
          wrap.appendChild(o);
        }
        // rPr, fldChar, instrText, lastRenderedPageBreak, commentReference ...: skipped
      }
      flushTo();
      if (span.childNodes.length) out.appendChild(span);
    }

    renderDrawing(el) {
      const s = document.createElement('span');
      s.className = 'opaque drawing';
      s.contentEditable = 'false';
      s.dataset.k = this.key(el);
      const blip = el.getElementsByTagNameNS('http://schemas.openxmlformats.org/drawingml/2006/main', 'blip')[0];
      const vimg = [...el.getElementsByTagName('*')].find(x => ln(x) === 'imagedata');
      const rid = blip ? (blip.getAttributeNS(R, 'embed') || blip.getAttribute('r:embed')) : vimg ? (vimg.getAttributeNS(R, 'id') || vimg.getAttribute('r:id')) : null;
      const ext = [...el.getElementsByTagName('*')].find(x => ln(x) === 'extent');
      let wpx = null;
      if (ext) wpx = +ext.getAttribute('cx') / 9525;
      if (rid && this.images[rid]) {
        const img = document.createElement('img');
        img.src = this.images[rid];
        if (wpx) img.style.width = wpx + 'px';
        s.appendChild(img);
      } else {
        const txt = (el.textContent || '').trim();
        s.textContent = txt ? txt.slice(0, 300) : '[forme]';
        s.classList.add('shape');
      }
      return s;
    }

    renderTable(tEl) {
      const t = document.createElement('table');
      t.dataset.k = this.key(tEl);
      const tblPr = kid(tEl, 'tblPr');
      const borders = tblPr && kid(tblPr, 'tblBorders');
      let bordered = false;
      if (borders) bordered = kids(borders).some(b => { const v = wattr(b, 'val'); return v && v !== 'none' && v !== 'nil'; });
      const tsId = tblPr && kid(tblPr, 'tblStyle') ? wattr(kid(tblPr, 'tblStyle'), 'val') : null;
      if (!borders && tsId && this.stylesDoc) {
        const st = [...this.stylesDoc.getElementsByTagNameNS(W, 'style')].find(s => wattr(s, 'styleId') === tsId);
        const tb = st && st.getElementsByTagNameNS(W, 'tblBorders')[0];
        if (tb) bordered = kids(tb).some(b => { const v = wattr(b, 'val'); return v && v !== 'none' && v !== 'nil'; });
      }
      t.className = bordered ? 'bordered' : 'gridless';
      if (tblPr && kid(tblPr, 'bidiVisual')) t.dir = 'rtl';
      const tbody = document.createElement('tbody');
      t.appendChild(tbody);
      for (const tr of kids(tEl, 'tr')) {
        const row = document.createElement('tr');
        row.dataset.k = this.key(tr);
        for (const tc of kids(tr, 'tc')) {
          const td = document.createElement('td');
          td.dataset.k = this.key(tc);
          const tcPr = kid(tc, 'tcPr');
          if (tcPr) {
            const gs = kid(tcPr, 'gridSpan');
            if (gs) td.colSpan = +wattr(gs, 'val') || 1;
            const vm = kid(tcPr, 'vMerge');
            if (vm && wattr(vm, 'val') !== 'restart') td.classList.add('vmerge');
            const shd = kid(tcPr, 'shd');
            const fill = shd && wattr(shd, 'fill');
            if (fill && fill !== 'auto') td.style.backgroundColor = '#' + fill;
            const w = kid(tcPr, 'tcW');
            if (w && wattr(w, 'type') === 'dxa') td.style.width = (+wattr(w, 'w') / 15) + 'px';
            const tb = kid(tcPr, 'tcBorders');
            if (tb && kids(tb).some(b => { const v = wattr(b, 'val'); return v && v !== 'none' && v !== 'nil'; })) td.classList.add('bordered');
            const va = kid(tcPr, 'vAlign');
            if (va) td.style.verticalAlign = { center: 'middle', bottom: 'bottom' }[wattr(va, 'val')] || 'top';
          }
          this.renderBlocks(tc, td);
          if (!td.firstChild) { const p = document.createElement('p'); p.appendChild(document.createElement('br')); td.appendChild(p); this.refreshPara(p); }
          row.appendChild(td);
        }
        tbody.appendChild(row);
      }
      return t;
    }

    /* ---------- list numbers ---------- */

    renumber() {
      const counters = {};     // numId -> [level counters]
      const mine = { __bullet: 0, __number: 0 };
      let prevMine = null;
      for (const p of this.container.querySelectorAll('p')) {
        const { ppr } = this.effectivePPr(p);
        const np = ppr.numPr;
        let marker = '';
        if (np && np.numId === '__bullet') { marker = ['•', '◦', '▪'][np.ilvl % 3]; prevMine = null; }
        else if (np && np.numId === '__number') {
          if (prevMine !== '__number') mine.__number = 0;
          mine.__number++;
          marker = mine.__number + '.';
          prevMine = '__number';
        } else if (np && np.numId && np.numId !== '0') {
          prevMine = null;
          const lv = this.level(np.numId, np.ilvl);
          if (lv) {
            const absId = this.nums[np.numId].abs;
            const c = counters[absId] || (counters[absId] = []);
            const il = np.ilvl;
            for (let i = 0; i <= il; i++) if (c[i] == null) {
              const li = this.level(np.numId, i);
              c[i] = (this.nums[np.numId].overrides[i] ?? (li ? li.start : 1)) - 1;
            }
            c[il]++;
            c.length = il + 1;
            if (lv.fmt === 'bullet') marker = bulletChar(lv.text);
            else if (lv.fmt === 'none') marker = '';
            else marker = (lv.text || '').replace(/%(\d)/g, (m, d) => {
              const li = this.level(np.numId, +d - 1);
              return formatNum(c[+d - 1] ?? 1, li ? li.fmt : 'decimal');
            });
          }
        } else prevMine = null;
        if (marker) { p.dataset.marker = marker; p.classList.add('li'); }
        else { delete p.dataset.marker; p.classList.remove('li'); }
      }
    }

    /* ---------- reading formatting back from the HTML ---------- */

    // formatting the user sees for a text node
    fmtOfNode(textNode, block) {
      let el = textNode.parentElement;
      let va = '';
      let szEl = el;
      for (let e = el; e && e !== block; e = e.parentElement) {
        const v = getComputedStyle(e).verticalAlign;
        if (v === 'super' || v === 'sub' || e.tagName === 'SUP' || e.tagName === 'SUB') {
          va = v === 'sub' || e.tagName === 'SUB' ? 'sub' : 'super';
          szEl = e.parentElement;
          break;
        }
      }
      const cs = getComputedStyle(el);
      let u = false, s = false, hl = '';
      for (let e = el; e && e !== block.parentElement; e = e.parentElement) {
        const c = getComputedStyle(e);
        const d = c.textDecorationLine || c.textDecoration || '';
        if (d.includes('underline')) u = true;
        if (d.includes('line-through')) s = true;
        if (!hl && e !== block) {
          const bg = cssHex(c.backgroundColor);
          if (bg) hl = bg;
        }
        if (e === block) break;
      }
      const fam = (cs.fontFamily || '').split(',')[0].trim().replace(/^["']|["']$/g, '');
      return {
        b: (parseInt(cs.fontWeight, 10) || 400) >= 600,
        i: cs.fontStyle === 'italic' || cs.fontStyle.startsWith('oblique'),
        u, s,
        sz: Math.round(parseFloat(getComputedStyle(szEl).fontSize) * 1.5),
        color: cssHex(cs.color) || '000000',
        hl,
        font: fam,
        va,
      };
    }

    /* ---------- writing XML ---------- */

    el(name, attrs) {
      const e = this.doc.createElementNS(W, 'w:' + name);
      if (attrs) for (const [k, v] of Object.entries(attrs)) {
        if (v == null) continue;
        if (k.startsWith('r:')) e.setAttributeNS(R, k, v); else e.setAttributeNS(W, 'w:' + k, String(v));
      }
      return e;
    }

    setChild(parent, name, order, attrs) {
      let c = kid(parent, name);
      if (c) parent.removeChild(c);
      c = this.el(name, attrs);
      const idx = order.indexOf(name);
      const after = [...parent.children].find(x => order.indexOf(ln(x)) > idx);
      parent.insertBefore(c, after || null);
      return c;
    }

    dropChild(parent, name) {
      const c = kid(parent, name);
      if (c) parent.removeChild(c);
    }

    cleanRevisions(pr) {
      for (const n of ['rPrChange', 'pPrChange', 'ins', 'del', 'moveFrom', 'moveTo', 'sectPrChange', 'tblPrChange', 'tcPrChange', 'trPrChange']) {
        for (const c of [...pr.getElementsByTagNameNS(W, n)]) c.parentNode.removeChild(c);
      }
    }

    // apply the differences between what was there and what is shown now
    applyRunDiff(rPr, base, now, cs) {
      const set = (name, attrs) => this.setChild(rPr, name, RPR_ORDER, attrs);
      if (now.b !== base.b) { set('b', now.b ? null : { val: 0 }); set('bCs', now.b ? null : { val: 0 }); }
      if (now.i !== base.i) { set('i', now.i ? null : { val: 0 }); set('iCs', now.i ? null : { val: 0 }); }
      if (now.u !== base.u) set('u', { val: now.u ? 'single' : 'none' });
      if (now.s !== base.s) { set('strike', now.s ? null : { val: 0 }); this.dropChild(rPr, 'dstrike'); }
      if (now.sz !== base.sz && now.sz > 0) { set('sz', { val: now.sz }); set('szCs', { val: now.sz }); }
      if (now.color !== base.color) set('color', { val: now.color });
      if (now.font && now.font.toLowerCase() !== (base.font || '').toLowerCase()) {
        set('rFonts', { ascii: now.font, hAnsi: now.font, cs: now.font, eastAsia: now.font });
      }
      if (now.hl !== base.hl) {
        this.dropChild(rPr, 'highlight'); this.dropChild(rPr, 'shd');
        if (now.hl) {
          const name = Object.keys(HIGHLIGHT).find(k => HIGHLIGHT[k] === now.hl);
          if (name) set('highlight', { val: name });
          else set('shd', { val: 'clear', color: 'auto', fill: now.hl });
        } else if (base.hl) {
          // the style had a highlight: turn it off explicitly
          set('highlight', { val: 'none' });
        }
      }
      if (now.va !== base.va) {
        if (now.va) set('vertAlign', { val: now.va === 'super' ? 'superscript' : 'subscript' });
        else set('vertAlign', { val: 'baseline' });
      }
      if (cs && !kid(rPr, 'rtl') && RTL_CHARS.test(now._text || '')) set('rtl');
    }

    buildRunsFor(block, paraR, bidi, outP) {
      // walks the inline content of a block, yields w:r / w:hyperlink nodes into outP
      const runs = [];      // {baseNode, text, fmt, kind, node}
      const walk = (node, hyperlink) => {
        for (const c of node.childNodes) {
          if (c.nodeType === 3) {
            if (!c.data) continue;
            runs.push({ kind: 'text', text: c.data, textNode: c, hyperlink });
          } else if (c.nodeType === 1) {
            if (c.classList.contains('opaque')) { runs.push({ kind: 'opaque', el: c, hyperlink }); continue; }
            if (c.tagName === 'BR') {
              // the last <br> of a paragraph is only a caret placeholder
              if (isLastInBlock(c, block)) continue;
              runs.push({ kind: 'br', el: c, hyperlink });
              continue;
            }
            if (c.tagName === 'IMG') { runs.push({ kind: 'img', el: c, hyperlink }); continue; }
            if (c.tagName === 'A') { walk(c, c); continue; }
            if (/^(P|DIV|TABLE|UL|OL|LI|H[1-6])$/.test(c.tagName)) { walk(c, hyperlink); continue; }
            walk(c, hyperlink);
          }
        }
      };
      walk(block, null);

      // group into w:r
      let curLink = null, linkEl = null;
      const target = () => (linkEl || outP);
      let last = null;   // {rEl, key, fmtKey}
      const paraFmtCache = new Map();
      for (const it of runs) {
        // hyperlink grouping
        if (it.hyperlink !== curLink) {
          curLink = it.hyperlink;
          linkEl = curLink ? this.makeHyperlink(curLink) : null;
          if (linkEl) outP.appendChild(linkEl);
          last = null;
        }
        const baseSpan = it.kind === 'text' ? closestKeyed(it.textNode.parentElement, block, 'SPAN')
          : closestKeyed((it.el.parentElement), block, 'SPAN');
        const origR = baseSpan ? this.node(baseSpan.dataset.k) : null;
        const origRPr = origR && ln(origR) === 'r' ? kid(origR, 'rPr') : null;
        if (it.kind === 'opaque') {
          if (it.el.dataset.gen === 'page') {
            const r = this.el('r'); r.appendChild(this.el('br', { type: 'page' })); target().appendChild(r);
            last = null;
            continue;
          }
          const orig = this.node(it.el.dataset.k);
          if (!orig) continue;
          const n = ln(orig);
          if (!orig.parentNode || ln(orig.parentNode) !== 'r') {
            target().appendChild(orig.cloneNode(true));
          } else {
            const r = this.el('r');
            if (origRPr) { const rp = origRPr.cloneNode(true); this.cleanRevisions(rp); r.appendChild(rp); }
            r.appendChild(orig.cloneNode(true));
            target().appendChild(r);
          }
          last = null;
          continue;
        }
        if (it.kind === 'img') {
          const drawing = this.newImageDrawing(it.el);
          if (drawing) { const r = this.el('r'); r.appendChild(drawing); target().appendChild(r); }
          last = null;
          continue;
        }
        // text or br: work out the formatting
        const textNode = it.kind === 'text' ? it.textNode : null;
        const fmtNode = textNode || it.el;
        const nowFmt = textNode ? this.fmtOfNode(textNode, block) : this.fmtOfNode({ parentElement: it.el.parentElement }, block);
        const runRpr = origRPr ? parseRPr(origRPr) : {};
        const fullRpr = runRpr.rStyle ? mergeR(this.charStyle(runRpr.rStyle), runRpr) : runRpr;
        const text = textNode ? textNode.data : '';
        const cs = !!(fullRpr.rtl || fullRpr.cs || RTL_CHARS.test(text) || (bidi && !/[A-Za-z0-9]/.test(text)));
        const baseFmt = this.fmtOf(mergeR(paraR, fullRpr), cs);
        if (baseSpan && baseSpan.querySelector('sup,sub') && !fullRpr.vertAlign) { /* user added */ }
        const fk = (baseSpan ? baseSpan.dataset.k : '-') + '|' + JSON.stringify(nowFmt);
        let rEl;
        if (last && last.fk === fk) rEl = last.rEl;
        else {
          rEl = this.el('r');
          let rPr = origRPr ? origRPr.cloneNode(true) : this.el('rPr');
          this.cleanRevisions(rPr);
          nowFmt._text = text;
          this.applyRunDiff(rPr, baseFmt, nowFmt, cs);
          delete nowFmt._text;
          if (rPr.children.length) rEl.appendChild(rPr);
          target().appendChild(rEl);
          last = { rEl, fk };
        }
        if (it.kind === 'br') { rEl.appendChild(this.el('br')); continue; }
        // text: split on tabs
        const parts = text.split('\t');
        parts.forEach((part, idx) => {
          if (idx > 0) rEl.appendChild(this.el('tab'));
          if (!part) return;
          const t = this.el('t');
          t.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
          t.textContent = part.replace(/\u2011/g, '-');
          rEl.appendChild(t);
        });
      }
    }

    makeHyperlink(a) {
      const orig = this.node(a.dataset.k);
      if (orig && ln(orig) === 'hyperlink') {
        const h = orig.cloneNode(false);
        return h;
      }
      const href = a.getAttribute('href') || '';
      const h = this.el('hyperlink');
      if (href.startsWith('#')) h.setAttributeNS(W, 'w:anchor', href.slice(1));
      else h.setAttributeNS(R, 'r:id', this.addRel(REL_LINK, href, true));
      h.setAttributeNS(W, 'w:history', '1');
      return h;
    }

    addRel(type, target, external) {
      const ids = new Set(Object.keys(this.relMap));
      let i = ids.size + 1;
      while (ids.has('rId' + i)) i++;
      const id = 'rId' + i;
      const r = this.rels.createElementNS(PKG_REL, 'Relationship');
      r.setAttribute('Id', id);
      r.setAttribute('Type', type);
      r.setAttribute('Target', target);
      if (external) r.setAttribute('TargetMode', 'External');
      this.rels.documentElement.appendChild(r);
      this.relMap[id] = { type, target, mode: external ? 'External' : null };
      return id;
    }

    newImageDrawing(img) {
      const src = img.getAttribute('src') || '';
      const m = /^data:image\/(png|jpe?g|gif);base64,(.*)$/.exec(src);
      if (!m) return null;
      const ext = m[1] === 'jpeg' ? 'jpg' : m[1];
      this.mediaCount = (this.mediaCount || 0) + 1;
      let name;
      do { name = `media/docreader_${Date.now().toString(36)}_${this.mediaCount}.${ext}`; this.mediaCount++; }
      while (this.zip.file(this.dir + name));
      this.zip.file(this.dir + name, m[2], { base64: true });
      this.pendingTypes = this.pendingTypes || new Set();
      this.pendingTypes.add(ext);
      const rid = this.addRel(REL_IMAGE, name, false);
      let w = +img.dataset.w || img.naturalWidth || 300, h = +img.dataset.h || img.naturalHeight || 200;
      const maxW = this.contentWidthPx();
      const shownW = parseFloat(img.style.width) || Math.min(w, maxW);
      const scale = shownW / w;
      const cx = Math.round(w * scale * 9525), cy = Math.round(h * scale * 9525);
      this.drawId = (this.drawId || 1000) + 1;
      const id = this.drawId;
      const xml = `<w:drawing xmlns:w="${W}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:r="${R}"><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${id}" name="Image ${id}"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="Image ${id}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>`;
      return this.doc.importNode(parseXml(xml).documentElement, true);
    }

    contentWidthPx() {
      const pg = this.pageInfo();
      return (pg.w - pg.left - pg.right) / 15;
    }

    pageInfo() {
      const s = this.sectPr;
      const sz = kid(s, 'pgSz'), mar = kid(s, 'pgMar');
      return {
        w: num(wattr(sz, 'w')) || 11906, h: num(wattr(sz, 'h')) || 16838,
        orient: wattr(sz, 'orient') || 'portrait',
        top: num(wattr(mar, 'top')) ?? 1417, bottom: num(wattr(mar, 'bottom')) ?? 1417,
        left: num(wattr(mar, 'left')) ?? 1417, right: num(wattr(mar, 'right')) ?? 1417,
      };
    }

    setPage(o) {
      const s = this.sectPr;
      const cur = this.pageInfo();
      const n = { ...cur, ...o };
      const sz = kid(s, 'pgSz') || this.setChild(s, 'pgSz', SECT_ORDER);
      sz.setAttributeNS(W, 'w:w', n.w); sz.setAttributeNS(W, 'w:h', n.h);
      if (n.orient === 'landscape') sz.setAttributeNS(W, 'w:orient', 'landscape'); else sz.removeAttributeNS(W, 'orient');
      const mar = kid(s, 'pgMar') || this.setChild(s, 'pgMar', SECT_ORDER, { header: 708, footer: 708, gutter: 0 });
      for (const k of ['top', 'bottom', 'left', 'right']) mar.setAttributeNS(W, 'w:' + k, n[k]);
      if (!wattr(mar, 'header')) mar.setAttributeNS(W, 'w:header', 708);
      if (!wattr(mar, 'footer')) mar.setAttributeNS(W, 'w:footer', 708);
      if (!wattr(mar, 'gutter')) mar.setAttributeNS(W, 'w:gutter', 0);
    }

    buildPara(p, seenKeys, lastOfKey) {
      const orig = this.node(p.dataset.k);
      const out = this.el('p');
      let pPr = orig && kid(orig, 'pPr') ? kid(orig, 'pPr').cloneNode(true) : this.el('pPr');
      this.cleanRevisions(pPr);
      // a section break must stay only once (Enter copies it onto the new paragraph)
      if (orig && lastOfKey.get(p.dataset.k) !== p) this.dropChild(pPr, 'sectPr');
      const d = p.dataset;
      const set = (n, a) => this.setChild(pPr, n, PPR_ORDER, a);
      if (d.pstyle) {
        set('pStyle', { val: d.pstyle });
      }
      // in Word, left/right of a right-to-left paragraph mean start/end
      if (d.jc) set('jc', { val: d.jc === 'start' ? 'left' : d.jc === 'end' ? 'right' : d.jc });
      if (d.bidi) { if (d.bidi === '1') set('bidi'); else set('bidi', { val: 0 }); }
      if (d.line || d.before || d.after) {
        const old = kid(pPr, 'spacing');
        const a = {};
        if (old) for (const at of old.attributes) a[at.localName] = at.value;
        if (d.line) { a.line = d.line; a.lineRule = d.lineRule || 'auto'; }
        if (d.before) { a.before = d.before; delete a.beforeAutospacing; }
        if (d.after) { a.after = d.after; delete a.afterAutospacing; }
        set('spacing', a);
      }
      if (d.indl || d.indr || d.first) {
        const old = kid(pPr, 'ind');
        const a = {};
        if (old) for (const at of old.attributes) a[at.localName] = at.value;
        if (d.indl) { a.left = d.indl; delete a.start; }
        if (d.indr) { a.right = d.indr; delete a.end; }
        if (d.first) { delete a.firstLine; delete a.hanging; const v = +d.first; if (v < 0) a.hanging = -v; else if (v > 0) a.firstLine = v; }
        set('ind', a);
      }
      if (d.shd != null) { if (d.shd) set('shd', { val: 'clear', color: 'auto', fill: d.shd }); else this.dropChild(pPr, 'shd'); }
      if (d.list) {
        if (d.list === 'none') {
          const hadStyleNum = (() => { const { ppr } = this.paraStyle(d.pstyle || parsePPr(pPr).pStyle); return ppr.numPr; })();
          if (hadStyleNum) { const np = set('numPr'); np.appendChild(this.el('ilvl', { val: 0 })); np.appendChild(this.el('numId', { val: 0 })); }
          else this.dropChild(pPr, 'numPr');
        } else {
          const numId = this.ensureListNum(d.list);
          const np = set('numPr');
          np.appendChild(this.el('ilvl', { val: d.ilvl || 0 }));
          np.appendChild(this.el('numId', { val: numId }));
          // the list's own indent should win
          if (!d.indl && !d.first) this.dropChild(pPr, 'ind');
        }
      }
      if (pPr.children.length) out.appendChild(pPr);
      const { ppr, rpr } = this.effectivePPr(p);
      this.buildRunsFor(p, rpr, !!ppr.bidi, out);
      return out;
    }

    ensureListNum(kind) {
      this.listNums = this.listNums || {};
      if (this.listNums[kind]) return this.listNums[kind];
      if (!this.numDoc) {
        this.numDoc = parseXml(`<w:numbering xmlns:w="${W}"/>`);
        this.numberingPath = this.dir + 'numbering.xml';
        this.addRel(REL_NUM, 'numbering.xml', false);
        this.newNumberingPart = true;
      }
      const root = this.numDoc.documentElement;
      const absIds = [...root.getElementsByTagNameNS(W, 'abstractNum')].map(a => +wattr(a, 'abstractNumId'));
      const numIds = [...root.getElementsByTagNameNS(W, 'num')].map(a => +wattr(a, 'numId'));
      const absId = Math.max(-1, ...absIds) + 1;
      const numId = Math.max(0, ...numIds) + 1;
      const lv = [];
      for (let i = 0; i < 9; i++) {
        const left = 720 * (i + 1);
        if (kind === 'bullet') {
          const ch = ['•', 'o', '▪'][i % 3];
          lv.push(`<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="${ch}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${left}" w:hanging="360"/></w:pPr>${ch === 'o' ? '<w:rPr><w:rFonts w:ascii="Courier New" w:hAnsi="Courier New" w:cs="Courier New"/></w:rPr>' : ''}</w:lvl>`);
        } else {
          const f = ['decimal', 'lowerLetter', 'lowerRoman'][i % 3];
          lv.push(`<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="${f}"/><w:lvlText w:val="%${i + 1}."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${left}" w:hanging="360"/></w:pPr></w:lvl>`);
        }
      }
      const absXml = `<w:abstractNum xmlns:w="${W}" w:abstractNumId="${absId}"><w:multiLevelType w:val="hybridMultilevel"/>${lv.join('')}</w:abstractNum>`;
      const absEl = this.numDoc.importNode(parseXml(absXml).documentElement, true);
      const firstNum = [...root.children].find(c => ln(c) === 'num' || ln(c) === 'numIdMacAtCleanup');
      root.insertBefore(absEl, firstNum || null);
      const numEl = this.numDoc.importNode(parseXml(`<w:num xmlns:w="${W}" w:numId="${numId}"><w:abstractNumId w:val="${absId}"/></w:num>`).documentElement, true);
      const cleanup = [...root.children].find(c => ln(c) === 'numIdMacAtCleanup');
      root.insertBefore(numEl, cleanup || null);
      this.listNums[kind] = String(numId);
      return String(numId);
    }

    buildTable(t, seen, lastOfKey) {
      const orig = this.node(t.dataset.k);
      const out = this.el('tbl');
      let ncols = 0;
      for (const tr of t.rows) { let c = 0; for (const td of tr.cells) c += td.colSpan || 1; ncols = Math.max(ncols, c); }
      if (orig && kid(orig, 'tblPr')) { const pr = kid(orig, 'tblPr').cloneNode(true); this.cleanRevisions(pr); out.appendChild(pr); }
      else {
        const pr = this.el('tblPr');
        if (t.dataset.bidi === '1') pr.appendChild(this.el('bidiVisual'));
        pr.appendChild(this.el('tblW', { w: 0, type: 'auto' }));
        const b = this.el('tblBorders');
        for (const side of ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'])
          b.appendChild(this.el(side, { val: 'single', sz: 4, space: 0, color: 'auto' }));
        pr.appendChild(b);
        pr.appendChild(this.el('tblLook', { val: '04A0', firstRow: 1, lastRow: 0, firstColumn: 1, lastColumn: 0, noHBand: 0, noVBand: 1 }));
        out.appendChild(pr);
      }
      const origGrid = orig && kid(orig, 'tblGrid');
      // widths kept from an imported layout (data-w, twips), from a row of single cells
      const fullRow = !orig && [...t.rows].find(tr => tr.cells.length === ncols && [...tr.cells].every(td => td.dataset.w));
      if (origGrid && kids(origGrid, 'gridCol').length === ncols) out.appendChild(origGrid.cloneNode(true));
      else if (fullRow) {
        const g = this.el('tblGrid');
        for (const td of fullRow.cells) g.appendChild(this.el('gridCol', { w: td.dataset.w }));
        out.appendChild(g);
      } else {
        const g = this.el('tblGrid');
        const cw = Math.floor(this.contentWidthPx() * 15 / Math.max(1, ncols));
        for (let i = 0; i < ncols; i++) g.appendChild(this.el('gridCol', { w: cw }));
        out.appendChild(g);
      }
      for (const tr of t.rows) {
        const otr = this.node(tr.dataset.k);
        const row = this.el('tr');
        if (otr && ln(otr) === 'tr') {
          for (const c of kids(otr)) if (ln(c) === 'tblPrEx' || ln(c) === 'trPr') { const x = c.cloneNode(true); this.cleanRevisions(x); row.appendChild(x); }
        }
        for (const td of tr.cells) {
          const otc = this.node(td.dataset.k);
          const tc = this.el('tc');
          let tcPr = otc && ln(otc) === 'tc' && kid(otc, 'tcPr') ? kid(otc, 'tcPr').cloneNode(true) : null;
          if (!tcPr) {
            tcPr = this.el('tcPr');
            const cw = Math.floor(this.contentWidthPx() * 15 / Math.max(1, ncols));
            tcPr.appendChild(this.el('tcW', { w: td.dataset.w || cw * (td.colSpan || 1), type: 'dxa' }));
            if (td.dataset.borders) {
              const b = this.el('tcBorders');
              ['top', 'left', 'bottom', 'right'].forEach((side, i) => {
                b.appendChild(td.dataset.borders[i] === '1' ? this.el(side, { val: 'single', sz: 4, space: 0, color: 'auto' }) : this.el(side, { val: 'nil' }));
              });
              tcPr.appendChild(b);
            }
            if (td.dataset.valign) tcPr.appendChild(this.el('vAlign', { val: td.dataset.valign }));
          }
          this.cleanRevisions(tcPr);
          if (td.dataset.shd != null) {
            if (td.dataset.shd) this.setChild(tcPr, 'shd', TCPR_ORDER, { val: 'clear', color: 'auto', fill: td.dataset.shd });
            else this.dropChild(tcPr, 'shd');
          }
          if (td.dataset.vmerge === 'restart') this.setChild(tcPr, 'vMerge', TCPR_ORDER, { val: 'restart' });
          else if (td.dataset.vmerge === 'continue') this.setChild(tcPr, 'vMerge', TCPR_ORDER);
          if ((td.colSpan || 1) > 1) this.setChild(tcPr, 'gridSpan', TCPR_ORDER, { val: td.colSpan });
          else this.dropChild(tcPr, 'gridSpan');
          tc.appendChild(tcPr);
          this.buildBlocks(td, tc, seen, lastOfKey);
          if (!kids(tc).some(c => ln(c) === 'p' || ln(c) === 'tbl') || ln(tc.lastElementChild) !== 'p') tc.appendChild(this.el('p'));
          row.appendChild(tc);
        }
        out.appendChild(row);
      }
      return out;
    }

    buildBlocks(container, out, seen, lastOfKey) {
      let loose = null; // inline content directly in the container
      const flushLoose = () => {
        if (!loose) return;
        const p = document.createElement('p');
        loose.forEach(n => p.appendChild(n.cloneNode(true)));
        out.appendChild(this.buildParaFromLoose(p));
        loose = null;
      };
      for (const n of [...container.childNodes]) {
        if (n.nodeType === 3) { if (n.data.trim()) (loose = loose || []).push(n); continue; }
        if (n.nodeType !== 1) continue;
        const tag = n.tagName;
        if (tag === 'P' || /^H[1-6]$/.test(tag) || tag === 'LI' || tag === 'BLOCKQUOTE' || tag === 'PRE') {
          flushLoose();
          if (n.querySelector(':scope > p, :scope > div, :scope > table')) { this.buildBlocks(n, out, seen, lastOfKey); continue; }
          out.appendChild(this.buildPara(n, seen, lastOfKey));
        } else if (tag === 'TABLE') {
          flushLoose();
          out.appendChild(this.buildTable(n, seen, lastOfKey));
        } else if (tag === 'DIV' && n.classList.contains('opaque-block')) {
          flushLoose();
          const o = this.node(n.dataset.k);
          if (o) out.appendChild(o.cloneNode(true));
        } else if (tag === 'DIV' || tag === 'UL' || tag === 'OL' || tag === 'SECTION') {
          flushLoose();
          if (tag === 'DIV' && !n.querySelector('p,div,table,li')) out.appendChild(this.buildPara(n, seen, lastOfKey));
          else this.buildBlocks(n, out, seen, lastOfKey);
        } else (loose = loose || []).push(n);
      }
      flushLoose();
    }

    buildParaFromLoose(p) {
      p.style.cssText = '';
      this.container.appendChild(p);
      const x = this.buildPara(p, new Set(), new Map());
      p.remove();
      return x;
    }

    /* ---------- save ---------- */

    async save(container) {
      container = container || this.container;
      const lastOfKey = new Map();
      container.querySelectorAll('p[data-k]').forEach(p => lastOfKey.set(p.dataset.k, p));
      // build the new body
      const body = this.body;
      const newKids = [];
      const frag = { appendChild: n => newKids.push(n) };
      this.buildBlocks(container, frag, new Set(), lastOfKey);
      while (body.firstChild) body.removeChild(body.firstChild);
      newKids.forEach(n => body.appendChild(n));
      if (!newKids.length || ln(newKids[newKids.length - 1]) !== 'p') body.appendChild(this.el('p'));
      this.cleanRevisions(this.sectPr);
      body.appendChild(this.sectPr);
      this.balanceMarkers(body);
      const ser = new XMLSerializer();
      const zip = this.zip;
      zip.file(this.mainPath, xmlDecl(ser.serializeToString(this.doc)));
      zip.file(this.relsPath, xmlDecl(ser.serializeToString(this.rels)));
      // styles we added
      const added = Object.values(this.newStyles);
      if (added.length) {
        if (!this.stylesDoc) {
          this.stylesDoc = parseXml(`<w:styles xmlns:w="${W}"/>`);
          this.stylesPath = this.dir + 'styles.xml';
          this.addRel(REL_STYLES, 'styles.xml', false);
          zip.file(this.relsPath, xmlDecl(ser.serializeToString(this.rels)));
          await this.addOverride('/' + this.stylesPath, 'application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml');
        }
        for (const xml of added) {
          const el = this.stylesDoc.importNode(parseXml(`<w:styles xmlns:w="${W}">${xml}</w:styles>`).documentElement.firstElementChild, true);
          this.stylesDoc.documentElement.appendChild(el);
        }
        this.newStyles = {};
        zip.file(this.stylesPath, xmlDecl(ser.serializeToString(this.stylesDoc)));
      }
      if (this.numDoc && this.listNums) {
        zip.file(this.numberingPath, xmlDecl(ser.serializeToString(this.numDoc)));
        if (this.newNumberingPart) {
          await this.addOverride('/' + this.numberingPath, 'application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml');
          this.newNumberingPart = false;
        }
      }
      if (this.pendingTypes && this.pendingTypes.size) {
        const ctDoc = parseXml(await zip.file('[Content_Types].xml').async('string'));
        const have = new Set([...ctDoc.getElementsByTagNameNS(CT, 'Default')].map(d => d.getAttribute('Extension').toLowerCase()));
        for (const ext of this.pendingTypes) {
          if (have.has(ext)) continue;
          const d = ctDoc.createElementNS(CT, 'Default');
          d.setAttribute('Extension', ext);
          d.setAttribute('ContentType', ext === 'jpg' ? 'image/jpeg' : 'image/' + ext);
          ctDoc.documentElement.insertBefore(d, ctDoc.documentElement.firstChild);
        }
        zip.file('[Content_Types].xml', xmlDecl(ser.serializeToString(ctDoc)));
        this.pendingTypes.clear();
      }
      // the saved file is now the new original: reload keys so a second save works
      const out = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE', compressionOptions: { level: 6 }, mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
      return out;
    }

    // drop comment/bookmark starts or ends whose partner was deleted while editing
    balanceMarkers(body) {
      for (const [a, b] of [['commentRangeStart', 'commentRangeEnd'], ['bookmarkStart', 'bookmarkEnd']]) {
        const starts = [...body.getElementsByTagNameNS(W, a)];
        const ends = [...body.getElementsByTagNameNS(W, b)];
        const sid = new Map(), eid = new Map();
        starts.forEach(e => { const id = wattr(e, 'id'); if (sid.has(id)) e.parentNode.removeChild(e); else sid.set(id, e); });
        ends.forEach(e => { const id = wattr(e, 'id'); if (eid.has(id)) e.parentNode.removeChild(e); else eid.set(id, e); });
        for (const [id, e] of sid) if (!eid.has(id)) e.parentNode.removeChild(e);
        for (const [id, e] of eid) if (!sid.has(id)) e.parentNode.removeChild(e);
      }
      // a comment mark without its reference shows nothing in Word: keep refs once
      const refs = new Set();
      for (const r of [...body.getElementsByTagNameNS(W, 'commentReference')]) {
        const id = wattr(r, 'id');
        if (refs.has(id)) { const run = r.parentNode; run.removeChild(r); if (!run.getElementsByTagNameNS(W, 't').length && run.parentNode) run.parentNode.removeChild(run); }
        refs.add(id);
      }
    }

    async addOverride(part, type) {
      const ctDoc = parseXml(await this.zip.file('[Content_Types].xml').async('string'));
      const o = ctDoc.createElementNS(CT, 'Override');
      o.setAttribute('PartName', part);
      o.setAttribute('ContentType', type);
      ctDoc.documentElement.appendChild(o);
      this.zip.file('[Content_Types].xml', xmlDecl(new XMLSerializer().serializeToString(ctDoc)));
    }
  }

  /* ---------- helpers ---------- */

  function xmlDecl(s) {
    return s.startsWith('<?xml') ? s : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' + s;
  }

  function isLastInBlock(node, block) {
    for (let n = node; n && n !== block; n = n.parentNode) {
      let s = n.nextSibling;
      while (s && s.nodeType === 3 && !s.data) s = s.nextSibling;
      if (s) return false;
    }
    return true;
  }

  function closestKeyed(el, block, tag) {
    for (let e = el; e && e !== block; e = e.parentElement) if (e.tagName === tag && e.dataset.k != null) return e;
    return null;
  }

  function cssHex(c) {
    const m = /rgba?\((\d+),\s*(\d+),\s*(\d+)(?:,\s*([\d.]+))?\)/.exec(c || '');
    if (!m) return '';
    if (m[4] != null && +m[4] === 0) return '';
    return [m[1], m[2], m[3]].map(x => (+x).toString(16).padStart(2, '0')).join('').toUpperCase();
  }

  const SERIF = /times|cambria|georgia|garamond|book|serif|roman|palatino|bodoni|traditional arabic|simplified arabic|amiri|naskh|majalla|arabic typesetting|andalus/i;
  function fontStack(name) {
    const q = `"${String(name).replace(/"/g, '')}"`;
    if (/courier|consolas|mono/i.test(name)) return `${q},monospace`;
    if (/arabic|majalla|amiri|naskh|andalus|kufi|tahoma|arial unicode/i.test(name) && SERIF.test(name)) return `${q},"Noto Naskh Arabic",serif`;
    if (SERIF.test(name)) return `${q},"Noto Serif",serif`;
    return `${q},Carlito,"Noto Sans",sans-serif`;
  }

  function formatNum(n, fmt) {
    switch (fmt) {
      case 'lowerLetter': return letters(n).toLowerCase();
      case 'upperLetter': return letters(n);
      case 'lowerRoman': return roman(n).toLowerCase();
      case 'upperRoman': return roman(n);
      case 'decimalZero': return n < 10 ? '0' + n : String(n);
      case 'arabicAlpha': return 'أبتثجحخدذرزسشصضطظعغفقكلمنهوي'[(n - 1) % 28];
      case 'hindiNumbers': case 'arabicAbjad': return String(n).replace(/\d/g, d => '٠١٢٣٤٥٦٧٨٩'[d]);
      default: return String(n);
    }
  }
  function letters(n) { let s = ''; while (n > 0) { n--; s = String.fromCharCode(65 + n % 26) + s; n = Math.floor(n / 26); } return s; }
  function roman(n) {
    const t = [[1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'], [100, 'C'], [90, 'XC'], [50, 'L'], [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I']];
    let s = ''; for (const [v, r] of t) while (n >= v) { s += r; n -= v; } return s;
  }
  function bulletChar(t) {
    if (!t) return '•';
    const c = t.charCodeAt(0);
    // Symbol / Wingdings private-use bullets
    const map = { 0xF0B7: '•', 0xF0A7: '▪', 0xF0D8: '➢', 0xF076: '❖', 0xF0FC: '✓', 0xF06E: '■', 0xF071: '❑', 0xF0A8: '◆', 0xF02D: '–', 0xF0E0: '➔' };
    if (map[c]) return map[c];
    if (c >= 0xF000) return '•';
    if (t === 'o') return '◦';
    return t;
  }
  function symbolChar(code) {
    const map = { 0xF0B7: '•', 0xF0FC: '✓', 0xF0FB: '✗', 0xF0E0: '➔', 0xF0A7: '▪', 0xF06C: '●', 0xF0D8: '➢' };
    if (map[code]) return map[code];
    if (code >= 0xF000) return String.fromCharCode(code - 0xF000);
    return String.fromCharCode(code || 0x2022);
  }

  /* ---------- built-in styles for documents that don't have them ---------- */

  const BUILTIN_STYLES = {
    normal: { name: 'Normal', id: 'Normal', xml: `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>` },
    nospacing: { name: 'No Spacing', id: 'Sansinterligne', xml: `<w:style w:type="paragraph" w:styleId="Sansinterligne"><w:name w:val="No Spacing"/><w:uiPriority w:val="1"/><w:qFormat/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:style>` },
    h1: { name: 'heading 1', id: 'Titre1', xml: `<w:style w:type="paragraph" w:styleId="Titre1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="9"/><w:qFormat/><w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="240" w:after="0"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:rFonts w:asciiTheme="majorHAnsi" w:eastAsiaTheme="majorEastAsia" w:hAnsiTheme="majorHAnsi" w:cstheme="majorBidi"/><w:color w:val="2F5496"/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr></w:style>` },
    h2: { name: 'heading 2', id: 'Titre2', xml: `<w:style w:type="paragraph" w:styleId="Titre2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="9"/><w:unhideWhenUsed/><w:qFormat/><w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="40" w:after="0"/><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:rFonts w:asciiTheme="majorHAnsi" w:eastAsiaTheme="majorEastAsia" w:hAnsiTheme="majorHAnsi" w:cstheme="majorBidi"/><w:color w:val="2F5496"/><w:sz w:val="26"/><w:szCs w:val="26"/></w:rPr></w:style>` },
    h3: { name: 'heading 3', id: 'Titre3', xml: `<w:style w:type="paragraph" w:styleId="Titre3"><w:name w:val="heading 3"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="9"/><w:unhideWhenUsed/><w:qFormat/><w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="40" w:after="0"/><w:outlineLvl w:val="2"/></w:pPr><w:rPr><w:rFonts w:asciiTheme="majorHAnsi" w:eastAsiaTheme="majorEastAsia" w:hAnsiTheme="majorHAnsi" w:cstheme="majorBidi"/><w:color w:val="1F3763"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:style>` },
    title: { name: 'Title', id: 'Titre', xml: `<w:style w:type="paragraph" w:styleId="Titre"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="10"/><w:qFormat/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/><w:contextualSpacing/></w:pPr><w:rPr><w:rFonts w:asciiTheme="majorHAnsi" w:eastAsiaTheme="majorEastAsia" w:hAnsiTheme="majorHAnsi" w:cstheme="majorBidi"/><w:spacing w:val="-10"/><w:kern w:val="28"/><w:sz w:val="56"/><w:szCs w:val="56"/></w:rPr></w:style>` },
    subtitle: { name: 'Subtitle', id: 'Sous-titre', xml: `<w:style w:type="paragraph" w:styleId="Sous-titre"><w:name w:val="Subtitle"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="11"/><w:qFormat/><w:pPr><w:numPr><w:ilvl w:val="1"/></w:numPr></w:pPr><w:rPr><w:rFonts w:eastAsiaTheme="minorEastAsia"/><w:color w:val="5A5A5A"/><w:spacing w:val="15"/></w:rPr></w:style>` },
    quote: { name: 'Quote', id: 'Citation', xml: `<w:style w:type="paragraph" w:styleId="Citation"><w:name w:val="Quote"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="29"/><w:qFormat/><w:pPr><w:spacing w:before="200" w:after="160"/><w:ind w:left="864" w:right="864"/><w:jc w:val="center"/></w:pPr><w:rPr><w:i/><w:iCs/><w:color w:val="404040"/></w:rPr></w:style>` },
  };

  /* ---------- a blank document ---------- */

  async function blankZip() {
    const zip = new JSZip();
    zip.file('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="${CT}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/><Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>`);
    zip.file('_rels/.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${PKG_REL}"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relationships>`);
    const now = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
    zip.file('docProps/core.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title></dc:title><dc:creator></dc:creator><dcterms:created xsi:type="dcterms:W3CDTF">${now}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${now}</dcterms:modified></cp:coreProperties>`);
    zip.file('docProps/app.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>DocReader</Application></Properties>`);
    zip.file('word/_rels/document.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${PKG_REL}"><Relationship Id="rId1" Type="${REL_STYLES}" Target="styles.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/></Relationships>`);
    zip.file('word/settings.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:settings xmlns:w="${W}"><w:defaultTabStop w:val="708"/><w:characterSpacingControl w:val="doNotCompress"/><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`);
    zip.file('word/styles.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="${W}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:eastAsia="Calibri" w:hAnsi="Calibri" w:cs="Arial"/><w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="fr-FR" w:eastAsia="en-US" w:bidi="ar-MA"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>${Object.values(BUILTIN_STYLES).map(s => s.xml).join('')}<w:style w:type="character" w:default="1" w:styleId="Policepardfaut"><w:name w:val="Default Paragraph Font"/><w:uiPriority w:val="1"/><w:semiHidden/><w:unhideWhenUsed/></w:style><w:style w:type="table" w:default="1" w:styleId="TableauNormal"><w:name w:val="Normal Table"/><w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style></w:styles>`);
    zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="${W}" xmlns:r="${R}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><w:body><w:p/><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/><w:cols w:space="708"/><w:docGrid w:linePitch="360"/></w:sectPr></w:body></w:document>`);
    return zip;
  }

  return { Model, blankZip, fontStack, BUILTIN_STYLES, cssHex, HIGHLIGHT };
})();
