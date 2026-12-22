/* Yankee Text – úprava existujúceho .docx bez straty formátovania.
   Pôvodný súbor (balík) zostáva odložený v prehliadači. render() z neho vytvorí HTML, v ktorom si každý
   odsek, úsek textu a objekt pamätá svoje miesto v pôvodnom XML. save() vezme pôvodný balík a vymení v ňom
   iba to, čo sa zmenilo; nedotknuté odseky, hlavičky, päty, štýly či komentáre ostávajú pôvodné. */

/* Úložisko pôvodných súborov (IndexedDB) */
const Packages = (() => {
  const open = () => new Promise((ok, no) => {
    const r = indexedDB.open('yankee-office-packages', 1);
    r.onupgradeneeded = () => r.result.createObjectStore('p');
    r.onsuccess = () => ok(r.result); r.onerror = () => no(r.error);
  });
  async function run(mode, fn) {
    const db = await open();
    try {
      return await new Promise((ok, no) => { const t = db.transaction('p', mode), q = fn(t.objectStore('p')); t.oncomplete = () => ok(q.result); t.onerror = t.onabort = () => no(t.error); });
    } finally { db.close(); }
  }
  return {
    async put(buf) { const key = Date.now() + '-' + Math.random().toString(36).slice(2, 10); await run('readwrite', s => s.put(buf, key)); return key; },
    get: key => run('readonly', s => s.get(key)),
    /* Zmaže súbory, ktoré už nepatria žiadnemu dokumentu */
    async clean() {
      const used = new Set(Store.list().map(d => d.pkg)), old = Date.now() - 3600000;
      for (const k of await run('readonly', s => s.getAllKeys())) if (!used.has(k) && parseInt(k, 10) < old) await run('readwrite', s => s.delete(k));
    }
  };
})();

const DocxKeep = (() => {
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
  const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
  const esc = s => String(s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const is = (el, ...n) => !!el && el.namespaceURI === W && n.includes(el.localName);
  const kid = (el, n) => el ? [...el.children].find(c => is(c, n)) : undefined;
  const val = (el, n = 'val') => el ? el.getAttributeNS(W, n) : null;
  const on = el => !!el && !['0', 'false', 'off', 'none'].includes(val(el));
  const ser = el => new XMLSerializer().serializeToString(el);
  const parse = t => { const d = new DOMParser().parseFromString(t, 'application/xml'); if (d.getElementsByTagName('parsererror').length) throw new Error('nečitateľné XML'); return d; };
  const HILITE = { yellow: 'FFFF00', green: '00FF00', cyan: '00FFFF', magenta: 'FF00FF', blue: '0000FF', red: 'FF0000', darkBlue: '000080', darkCyan: '008080', darkGreen: '008000', darkMagenta: '800080', darkRed: '800000', darkYellow: '808000', darkGray: '808080', lightGray: 'C0C0C0', black: '000000', white: 'FFFFFF' };
  const WRAP = ['ins', 'moveTo', 'hyperlink', 'smartTag', 'customXml', 'sdt'];
  const SILENT = ['pPr', 'proofErr', 'bookmarkStart', 'bookmarkEnd', 'commentRangeStart', 'commentRangeEnd', 'permStart', 'permEnd', 'moveFromRangeStart', 'moveFromRangeEnd', 'moveToRangeStart', 'moveToRangeEnd'];

  async function load(buf) {
    if (!window.JSZip) await loadScript('vendor/jszip.min.js');
    const zip = await JSZip.loadAsync(buf), text = async p => zip.file(p) ? zip.file(p).async('string') : null;
    const main = await text('word/document.xml'); if (!main) throw new Error('chýba dokument');
    const doc = parse(main), body = kid(doc.documentElement, 'body'); if (!body) throw new Error('chýba text dokumentu');
    const xml = async p => { const t = await text(p); return t ? parse(t) : null; };
    const pkg = { zip, doc, body, styles: await xml('word/styles.xml'), numbering: await xml('word/numbering.xml'), rels: await xml('word/_rels/document.xml.rels'), types: await xml('[Content_Types].xml'), theme: await xml('word/theme/theme1.xml') };
    if (!pkg.types) throw new Error('neúplný balík');
    pkg.all = [...doc.getElementsByTagName('*')];
    pkg.index = new Map(pkg.all.map((e, i) => [e, i]));
    pkg.target = {};
    for (const r of pkg.rels ? pkg.rels.getElementsByTagNameNS('*', 'Relationship') : []) pkg.target[r.getAttribute('Id')] = { to: r.getAttribute('Target'), ext: r.getAttribute('TargetMode') === 'External' };
    readStyles(pkg); readNumbering(pkg);
    return pkg;
  }

  function readStyles(pkg) {
    pkg.style = {}; pkg.heading = {}; pkg.defP = null; pkg.defaults = {};
    if (!pkg.styles) return;
    const root = pkg.styles.documentElement, dd = kid(root, 'docDefaults');
    pkg.defaults = { rPr: kid(kid(dd, 'rPrDefault'), 'rPr'), pPr: kid(kid(dd, 'pPrDefault'), 'pPr') };
    for (const s of root.children) {
      if (!is(s, 'style')) continue;
      const id = val(s, 'styleId'), name = (val(kid(s, 'name')) || '').toLowerCase(), m = /^heading ([1-6])$/.exec(name);
      pkg.style[id] = { id, base: val(kid(s, 'basedOn')), pPr: kid(s, 'pPr'), rPr: kid(s, 'rPr'), level: m ? +m[1] : name === 'title' ? 1 : 0 };
      if (m) pkg.heading[m[1]] = id;
      if (val(s, 'type') === 'paragraph' && ['1', 'true'].includes(val(s, 'default'))) pkg.defP = id;
    }
  }
  function chain(pkg, id) { const out = [], seen = new Set(); while (id && pkg.style[id] && !seen.has(id)) { seen.add(id); out.unshift(pkg.style[id]); id = pkg.style[id].base; } return out; }

  function readNumbering(pkg) {
    pkg.num = {};
    if (!pkg.numbering) return;
    const abs = {}, level = l => ({ fmt: val(kid(l, 'numFmt')) || 'decimal', text: val(kid(l, 'lvlText')) ?? '', start: +(val(kid(l, 'start')) ?? 1), pStyle: val(kid(l, 'pStyle')), pPr: kid(l, 'pPr') });
    for (const a of pkg.numbering.documentElement.children) if (is(a, 'abstractNum')) { const o = abs[val(a, 'abstractNumId')] = {}; for (const l of a.children) if (is(l, 'lvl')) o[val(l, 'ilvl')] = level(l); }
    for (const n of pkg.numbering.documentElement.children) {
      if (!is(n, 'num')) continue;
      const aid = val(kid(n, 'abstractNumId')), lv = { ...(abs[aid] || {}) }, ov = {};
      for (const o of n.children) if (is(o, 'lvlOverride')) { const i = val(o, 'ilvl'); if (kid(o, 'lvl')) lv[i] = level(kid(o, 'lvl')); const s = val(kid(o, 'startOverride')); if (s !== null) ov[i] = +s; }
      pkg.num[val(n, 'numId')] = { aid, lv, ov };
    }
  }

  /* ---------- Vlastnosti písma a odseku podľa štýlov ---------- */
  function font(pkg, f) {
    const th = val(f, 'asciiTheme') || val(f, 'hAnsiTheme');
    if (th && pkg.theme) { const g = pkg.theme.getElementsByTagNameNS('*', /^major/.test(th) ? 'majorFont' : 'minorFont')[0]; const t = g && [...g.children].find(c => c.localName === 'latin')?.getAttribute('typeface'); if (t) return t; }
    return val(f, 'ascii') || val(f, 'hAnsi');
  }
  function mergeRun(pkg, o, rPr) {
    if (!rPr) return o;
    for (const e of rPr.children) {
      if (e.namespaceURI !== W) continue;
      switch (e.localName) {
        case 'rFonts': { const f = font(pkg, e); if (f) o.font = f; break; }
        case 'b': o.b = on(e); break;
        case 'i': o.i = on(e); break;
        case 'u': o.u = on(e); break;
        case 'strike': case 'dstrike': o.s = on(e); break;
        case 'color': o.color = /^[0-9a-f]{6}$/i.test(val(e)) ? val(e) : null; break;
        case 'sz': if (+val(e)) o.size = +val(e) / 2; break;
        case 'highlight': o.bg = HILITE[val(e)] || null; break;
        case 'shd': if (!o.bg) o.bg = /^[0-9a-f]{6}$/i.test(val(e, 'fill')) ? val(e, 'fill') : null; break;
        case 'caps': o.caps = on(e) ? 'text-transform:uppercase' : ''; break;
        case 'smallCaps': o.caps = on(e) ? 'font-variant:small-caps' : ''; break;
        case 'vanish': o.hidden = on(e); break;
        case 'vertAlign': o.va = val(e); break;
      }
    }
    return o;
  }
  function paraInfo(pkg, p) {
    const pPr = kid(p, 'pPr'), sid = val(kid(pPr, 'pStyle')) || pkg.defP, styles = chain(pkg, sid);
    const o = { level: 0, run: mergeRun(pkg, {}, pkg.defaults.rPr), ind: {}, sp: {} };
    const layers = [pkg.defaults.pPr, ...styles.map(s => s.pPr), pPr];
    let numId = null, ilvl = null, fromStyle = null;
    styles.forEach(s => { mergeRun(pkg, o.run, s.rPr); if (s.level) o.level = s.level; });
    layers.forEach((x, k) => { const n = kid(x, 'numPr'); if (!n) return; const a = val(kid(n, 'numId')), b = val(kid(n, 'ilvl')); if (a !== null) { numId = a; fromStyle = k && k <= styles.length ? styles[k - 1].id : null; } if (b !== null) ilvl = b; });
    const num = pkg.num[numId];
    if (num && numId !== '0') {
      if (ilvl === null) ilvl = Object.keys(num.lv).find(i => fromStyle && num.lv[i].pStyle === fromStyle) || '0';
      if (num.lv[ilvl]) o.num = { numId, ilvl: +ilvl, ...num, l: num.lv[ilvl] };
    }
    const own = layers.pop();
    for (const x of [...layers, o.num && o.num.l.pPr, own]) {
      if (!x) continue;
      const i = kid(x, 'ind'), s = kid(x, 'spacing'), j = kid(x, 'jc');
      if (i) { for (const [k, n] of [['left', 'left'], ['left', 'start'], ['right', 'right'], ['right', 'end']]) if (val(i, n) !== null) o.ind[k] = +val(i, n);
        if (val(i, 'firstLine') !== null) o.ind.first = +val(i, 'firstLine'); if (val(i, 'hanging') !== null) o.ind.first = -val(i, 'hanging'); }
      if (s) for (const k of ['before', 'after', 'line', 'lineRule']) if (val(s, k) !== null) o.sp[k] = val(s, k);
      if (j) o.align = { center: 'center', right: 'right', end: 'right', both: 'justify', distribute: 'justify' }[val(j)] || 'left';
    }
    return o;
  }
  /* CSS pre rozdiel medzi písmom odseku a písmom úseku */
  function runCss(o, base) {
    const c = [];
    if (o.font && o.font !== base?.font) c.push(`font-family:'${o.font.replace(/['"\\;<>]/g, '')}'`);
    if (o.size && o.size !== base?.size) c.push(`font-size:${o.size}pt`);
    if ((o.color || null) !== (base?.color || null)) c.push(`color:#${o.color || '000000'}`);
    if (!base || !!o.b !== !!base.b) c.push('font-weight:' + (o.b ? 'bold' : 'normal'));
    if (!base ? o.i : !!o.i !== !!base.i) c.push('font-style:' + (o.i ? 'italic' : 'normal'));
    if (base) {
      const d = [o.u && 'underline', o.s && 'line-through'].filter(Boolean); if (d.length) c.push('text-decoration:' + d.join(' '));
      if (o.bg) c.push('background-color:#' + o.bg);
      if (o.caps) c.push(o.caps);
    }
    return c.join(';');
  }

  /* ---------- .docx -> HTML ---------- */
  async function render(pkg) {
    const id = el => pkg.index.get(el), media = {}, note = { footnoteReference: 0, endnoteReference: 0 };
    for (const [rid, t] of Object.entries(pkg.target)) {
      const m = !t.ext && /\.(png|jpe?g|gif|bmp|webp|svg)$/i.exec(t.to), f = m && pkg.zip.file(t.to.startsWith('/') ? t.to.slice(1) : 'word/' + t.to);
      if (f) media[rid] = `data:image/${{ jpg: 'jpeg', svg: 'svg+xml' }[m[1].toLowerCase()] || m[1].toLowerCase()};base64,` + await f.async('base64');
    }
    const textOf = els => els.map(e => [...(is(e, 't') ? [e] : e.getElementsByTagNameNS(W, 't'))].map(t => t.textContent).join('')).join('');
    const atom = (el, inner, cls = '', end) => `<span data-x="${id(el)}"${end && end !== el ? ` data-xe="${id(end)}"` : ''} contenteditable="false" class="w-atom${cls && ' ' + cls}">${inner}</span>`;

    function picture(el) {
      const blip = el.getElementsByTagNameNS('*', 'blip')[0] || el.getElementsByTagNameNS('*', 'imagedata')[0];
      const src = blip && media[blip.getAttributeNS(R, 'embed') || blip.getAttributeNS(R, 'id')];
      if (!src || el.getElementsByTagNameNS(W, 'txbxContent').length) { const t = textOf([el]).slice(0, 300); return atom(el, esc(t || 'Objekt'), 'w-obj'); }
      const ex = el.getElementsByTagNameNS('*', 'extent')[0], w = ex ? Math.round(ex.getAttribute('cx') / 9525) : 0, h = ex ? Math.round(ex.getAttribute('cy') / 9525) : 0;
      return `<img data-x="${id(el)}" src="${src}"${w && h ? ` style="width:${w}px;aspect-ratio:${w}/${h}"` : ''}>`;
    }
    function run(r, base) {
      const rPr = kid(r, 'rPr'), o = { ...base }; delete o.bg; delete o.u; delete o.s;
      if (base.u) o.u = true; if (base.s) o.s = true; if (base.bg) o.bg = base.bg;
      chain(pkg, val(kid(rPr, 'rStyle'))).forEach(s => mergeRun(pkg, o, s.rPr)); mergeRun(pkg, o, rPr);
      if (o.hidden) return atom(r, '', 'w-hidden');
      let out = '', text = '';
      const css = runCss(o, base), flush = () => {
        if (!text) return;
        const t = esc(text), v = o.va === 'superscript' ? 'sup' : o.va === 'subscript' ? 'sub' : '';
        out += `<span data-r="${id(r)}"${css ? ` style="${css}"` : ''}>${v ? `<${v}>${t}</${v}>` : t}</span>`; text = '';
      };
      for (const c of r.children) {
        if (is(c, 'rPr', 'lastRenderedPageBreak')) continue;
        if (is(c, 't')) text += c.textContent;
        else if (is(c, 'noBreakHyphen')) text += '\u2011';
        else {
          flush();
          if (is(c, 'br', 'cr') && !['page', 'column'].includes(val(c, 'type'))) out += '<br>';
          else if (is(c, 'br')) out += atom(c, 'zlom strany', 'w-break');
          else if (is(c, 'tab', 'ptab')) out += atom(c, '', 'w-tab');
          else if (is(c, 'footnoteReference', 'endnoteReference')) out += atom(c, `<sup>${++note[c.localName]}</sup>`);
          else if (is(c, 'commentReference')) out += atom(c, '💬');
          else if (is(c, 'sym')) out += atom(c, '•');
          else if (is(c, 'fldChar', 'instrText', 'softHyphen', 'annotationRef')) out += atom(c, '', 'w-hidden');
          else out += picture(c);
        }
      }
      flush();
      return out;
    }
    function inline(parent, base) {
      let out = ''; const ch = [...parent.children];
      for (let i = 0; i < ch.length; i++) {
        const c = ch[i];
        if (is(c, ...SILENT) || is(c, 'sdtPr', 'sdtEndPr', 'smartTagPr', 'customXmlPr')) continue;
        if (is(c, 'r')) {
          // Celé pole (číslo strany, odkaz, dátum…) v jednom odseku = jeden neupraviteľný prvok
          if (val(kid(c, 'fldChar'), 'fldCharType') === 'begin') {
            let depth = 0, j = i, sep = -1, end = -1;
            for (; j < ch.length && end < 0; j++) for (const f of ch[j].getElementsByTagNameNS(W, 'fldChar')) {
              const t = val(f, 'fldCharType'); if (t === 'begin') depth++; else if (t === 'separate' && depth === 1) sep = j; else if (t === 'end' && --depth === 0) end = j;
            }
            if (end >= 0) {
              const res = sep < 0 ? [] : ch.slice(sep + 1, end), o = { ...base }; mergeRun(pkg, o, kid(res.find(x => is(x, 'r')), 'rPr'));
              out += atom(c, `<span style="${runCss(o, base)}">${esc(textOf(res)) || '▫'}</span>`, 'w-field', ch[end]); i = end; continue;
            }
          }
          out += run(c, base);
        } else if (is(c, ...WRAP)) {
          const inner = inline(is(c, 'sdt') ? kid(c, 'sdtContent') || c : c, base);
          if (is(c, 'hyperlink')) { const t = pkg.target[c.getAttributeNS(R, 'id')]; out += `<a data-i="${id(c)}" href="${esc(t && t.ext ? t.to : '#' + (val(c, 'anchor') || ''))}">${inner}</a>`; }
          else out += `<span data-i="${id(c)}"${is(c, 'ins', 'moveTo') ? ' class="w-ins"' : ''}>${inner}</span>`;
        } else if (is(c, 'del', 'moveFrom')) out += atom(c, '', 'w-hidden');
        else out += atom(c, esc(c.textContent.slice(0, 200)) || 'Objekt', 'w-field');
      }
      return out;
    }
    function paragraph(p) {
      const o = paraInfo(pkg, p), pt = t => +(t / 20).toFixed(2) + 'pt', css = [];
      let inner = inline(p, o.run);
      const empty = !inner; if (empty) { mergeRun(pkg, o.run, kid(kid(p, 'pPr'), 'rPr')); inner = '<br>'; }
      css.push(runCss(o.run), `margin:${pt(+o.sp.before || 0)} ${pt(o.ind.right || 0)} ${pt(+o.sp.after || 0)} ${pt(o.ind.left || 0)}`);
      if (o.ind.first) css.push('text-indent:' + pt(o.ind.first));
      if (o.sp.line) css.push('line-height:' + (!o.sp.lineRule || o.sp.lineRule === 'auto' ? +(o.sp.line / 240 * 1.2).toFixed(2) : pt(+o.sp.line)));
      if (o.align) css.push('text-align:' + o.align);
      let n = '';
      if (o.num) n = ` data-nl="${esc([o.num.aid, o.num.numId, o.num.ilvl].join(':'))}" data-nf="${esc([o.num.l.fmt, o.num.l.start, o.num.ov[o.num.ilvl] ?? '', o.num.l.text].join('|'))}"`;
      const tag = o.level ? 'h' + o.level : 'p';
      return `<${tag} data-p="${id(p)}"${n} style="${css.join(';')}">${inner}</${tag}>`;
    }
    function table(t) {
      const rows = [...t.children].filter(x => is(x, 'tr')), open = {}, spans = new Map();
      const grid = [...(kid(t, 'tblGrid')?.children || [])].map(g => +val(g, 'w') || 0), total = grid.reduce((a, b) => a + b, 0);
      if ([...t.children].some(x => !is(x, 'tr', 'tblPr', 'tblGrid', ...SILENT)) || rows.some(r => [...r.children].some(x => !is(x, 'tc', 'trPr', 'tblPrEx', ...SILENT)))) return block(t);
      const plan = rows.map(r => {
        let col = +(val(kid(kid(r, 'trPr'), 'gridBefore')) || 0); const cells = [];
        for (const c of r.children) {
          if (!is(c, 'tc')) continue;
          const pr = kid(c, 'tcPr'), span = +(val(kid(pr, 'gridSpan')) || 1), vm = kid(pr, 'vMerge');
          if (vm && val(vm) !== 'restart' && open[col]) spans.set(open[col], spans.get(open[col]) + 1);
          else { if (vm) { open[col] = c; } else delete open[col]; spans.set(c, 1); cells.push([c, span, pr, col]); }
          col += span;
        }
        return cells;
      });
      const layout = kid(kid(t, 'tblPr'), 'tblBorders'), bare = layout && [...layout.children].every(b => ['nil', 'none'].includes(val(b)));
      return `<table data-t="${id(t)}"${bare ? ' class="w-bare"' : ''}><tbody>` + rows.map((r, i) => `<tr data-tr="${id(r)}">` + plan[i].map(([c, span, pr, col]) => {
        const fill = val(kid(pr, 'shd'), 'fill'), w = total ? grid.slice(col, col + span).reduce((a, b) => a + b, 0) / total * 100 : 0;
        const css = [/^[0-9a-f]{6}$/i.test(fill) ? 'background-color:#' + fill : '', w ? `width:${w.toFixed(1)}%` : ''].filter(Boolean).join(';');
        return `<td data-tc="${id(c)}"${span > 1 ? ` colspan="${span}"` : ''}${spans.get(c) > 1 ? ` rowspan="${spans.get(c)}"` : ''}${css ? ` style="${css}"` : ''}>${blocks(c)}</td>`;
      }).join('') + '</tr>').join('') + '</tbody></table>';
    }
    const block = c => `<div data-y="${id(c)}" contenteditable="false" class="w-obj">${esc(textOf([c]).slice(0, 2000)) || 'Objekt'}</div>`;
    function blocks(parent) {
      let out = '';
      for (const c of parent.children) {
        if (is(c, 'p')) out += paragraph(c);
        else if (is(c, 'tbl')) out += table(c);
        else if (is(c, 'sdt') && kid(c, 'sdtContent')) out += `<div data-b="${id(c)}">${blocks(kid(c, 'sdtContent'))}</div>`;
        else if (!is(c, 'tcPr', 'sectPr', ...SILENT)) out += block(c);
      }
      return out;
    }
    return blocks(pkg.body);
  }

  async function toHtml(buf) { return renumber(sanitizeHtml(await render(await load(buf)))); }

  /* ---------- Číslovanie odsekov (1., 1.1., a), •) ---------- */
  function numeral(n, fmt) {
    if (/Letter$/.test(fmt)) { const s = String.fromCharCode(97 + (n - 1) % 26).repeat(Math.ceil(n / 26)); return fmt[0] === 'u' ? s.toUpperCase() : s; }
    if (/Roman$/.test(fmt)) { let s = ''; for (const [v, r] of [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']]) while (n >= v) { s += r; n -= v; } return fmt[0] === 'u' ? s.toUpperCase() : s; }
    return fmt === 'decimalZero' ? String(n).padStart(2, '0') : String(n);
  }
  function renumber(target) {
    const root = typeof target === 'string' ? new DOMParser().parseFromString('<body>' + target, 'text/html').body : target, count = {}, fmts = {}, seen = new Set();
    root.querySelectorAll('[data-nl]').forEach(p => {
      const [aid, num, l] = p.dataset.nl.split(':'), [fmt, start, ov, ...t] = p.dataset.nf.split('|'), lv = +l;
      const c = count[aid] ||= [], f = fmts[aid] ||= [];
      if (ov !== '' && !seen.has(num + ':' + l)) c[lv] = +ov; else c[lv] = c[lv] === undefined ? +start : c[lv] + 1;
      seen.add(num + ':' + l); f[lv] = fmt; c.length = lv + 1;
      const text = t.join('|'), s = fmt === 'bullet' ? ({ '\uF0B7': '•', '\uF0A7': '▪', o: '◦' }[text] || (/[\uE000-\uF8FF]/.test(text) ? '•' : text)) : fmt === 'none' ? text.replace(/%\d/g, '') : text.replace(/%(\d)/g, (_, k) => numeral(c[k - 1] ?? 1, f[k - 1] || 'decimal'));
      if (p.getAttribute('data-num') !== s) p.setAttribute('data-num', s);
    });
    return typeof target === 'string' ? root.innerHTML : undefined;
  }

  /* ---------- HTML -> pôvodný .docx ---------- */
  const R_ORDER = ['rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'dstrike', 'outline', 'shadow', 'emboss', 'imprint', 'noProof', 'snapToGrid', 'vanish', 'webHidden', 'color', 'spacing', 'w', 'kern', 'position', 'sz', 'szCs', 'highlight', 'u', 'effect', 'bdr', 'shd', 'fitText', 'vertAlign', 'rtl', 'cs', 'em', 'lang', 'eastAsianLayout', 'specVanish', 'oMath', 'rPrChange'];
  const P_ORDER = ['pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr', 'widowControl', 'numPr', 'suppressLineNumbers', 'pBdr', 'shd', 'tabs', 'suppressAutoHyphens', 'kinsoku', 'wordWrap', 'overflowPunct', 'topLinePunct', 'autoSpaceDE', 'autoSpaceDN', 'bidi', 'adjustRightInd', 'snapToGrid', 'spacing', 'ind', 'contextualSpacing', 'mirrorIndents', 'suppressOverlap', 'jc', 'textDirection', 'textAlignment', 'textboxTightWrap', 'outlineLvl', 'divId', 'cnfStyle', 'rPr', 'sectPr', 'pPrChange'];
  function put(box, order, name, attrs) { // attrs null = odstrániť
    const old = kid(box, name); if (old) old.remove();
    if (!attrs) return;
    const e = box.ownerDocument.createElementNS(W, 'w:' + name); for (const k in attrs) e.setAttributeNS(W, 'w:' + k, attrs[k]);
    const at = order.indexOf(name); box.insertBefore(e, [...box.children].find(c => order.indexOf(c.localName) > at) || null);
  }

  async function save(buf, html, title) {
    const pkg = await load(buf), { doc, all } = pkg, parser = h => new DOMParser().parseFromString('<body>' + h, 'text/html').body;
    const baseRoot = parser(sanitizeHtml(await render(pkg))), root = parser(sanitizeHtml(html));
    root.querySelectorAll('[data-num]').forEach(e => e.removeAttribute('data-num'));
    const at = (el, k) => el.dataset && el.dataset[k] !== undefined ? all[+el.dataset[k]] : undefined;

    // Východisková podoba každého odseku a úseku, s ktorou porovnávame
    const look = e => e.outerHTML.replace(/ style=""/g, ''); // prehliadač si občas pridá prázdny štýl
    const sig = {}, tagOf = {}, alignOf = {}, runBase = {}, paraBase = {};
    baseRoot.querySelectorAll('[data-p]').forEach(p => {
      const k = p.dataset.p, st = Docx.styleFrom(p, {}); sig[k] = look(p); tagOf[k] = p.tagName; alignOf[k] = p.style.textAlign; paraBase[k] = st;
      (function walk(n, s) { for (const c of n.children) { const t = Docx.styleFrom(c, s); if (c.dataset.r !== undefined) { const v = c.firstElementChild; runBase[c.dataset.r] = v ? Docx.styleFrom(v, t) : t; } else walk(c, t); } })(p, st);
    });
    baseRoot.querySelectorAll('[data-t],[data-b]').forEach(e => { sig[e.dataset.t ?? e.dataset.b] = look(e); });
    const lastUse = {}; root.querySelectorAll('[data-p]').forEach(p => { lastUse[p.dataset.p] = p; });
    const used = new Set(), first = k => !used.has(k) && !!used.add(k);

    /* Zmeny písma oproti pôvodnému úseku */
    function runProps(st) {
      const src = st.r !== undefined ? all[+st.r] : null, para = st.p !== undefined ? all[+st.p] : null;
      let rPr = src && kid(src, 'rPr'); const base = (src && runBase[st.r]) || (para && paraBase[st.p]) || {};
      if (!src && para && !para.getElementsByTagNameNS(W, 'r').length) rPr = kid(kid(para, 'pPr'), 'rPr');
      const box = doc.createElementNS(W, 'w:rPr'); if (rPr) for (const c of rPr.children) if (!is(c, 'ins', 'del', 'moveFrom', 'moveTo', 'rPrChange')) box.appendChild(c.cloneNode(true));
      const set = (n, a) => put(box, R_ORDER, n, a), diff = k => (st[k] || null) !== (base[k] || null);
      if (diff('b')) { set('b', st.b ? {} : { val: '0' }); set('bCs', null); }
      if (diff('i')) { set('i', st.i ? {} : { val: '0' }); set('iCs', null); }
      if (diff('s')) { set('strike', st.s ? {} : { val: '0' }); set('dstrike', null); }
      if (diff('u')) set('u', { val: st.u ? 'single' : 'none' });
      if (diff('color')) set('color', st.color ? { val: st.color } : null);
      if (diff('size')) { const z = st.size && { val: Math.round(st.size * 2) }; set('sz', z); set('szCs', z); }
      if (diff('font') || diff('mono')) { const f = st.mono ? 'Courier New' : st.font; set('rFonts', f ? { ascii: f, hAnsi: f, cs: f } : null); }
      if (diff('bg')) { set('highlight', null); set('shd', st.bg ? { val: 'clear', color: 'auto', fill: st.bg } : null); }
      if (diff('sup') || diff('sub')) set('vertAlign', st.sup || st.sub ? { val: st.sup ? 'superscript' : 'subscript' } : null);
      return box.children.length ? ser(box) : '';
    }
    function shell(el, inner) { // obal prvku s novým obsahom
      const c = el.cloneNode(false), slot = doc.createTextNode('\uE000'); let host = c;
      if (is(el, 'sdt')) { for (const k of el.children) if (is(k, 'sdtPr', 'sdtEndPr')) c.appendChild(k.cloneNode(true)); host = doc.createElementNS(W, 'w:sdtContent'); c.appendChild(host); }
      else for (const k of el.children) if (is(k, 'smartTagPr', 'customXmlPr')) c.appendChild(k.cloneNode(true));
      host.appendChild(slot);
      return ser(c).replace('\uE000', () => inner);
    }
    function atomXml(el) {
      const a = at(el, 'x'); if (!a) return '';
      if (is(a, 'footnoteReference', 'endnoteReference', 'commentReference') && !first('x' + el.dataset.x)) return '';
      const range = is(a, 'commentReference') && [...pkg.body.getElementsByTagNameNS(W, 'commentRangeEnd')].find(e => val(e, 'id') === val(a, 'id')), lead = range ? ser(range) : '';
      if (is(a.parentElement, 'r')) { const pr = kid(a.parentElement, 'rPr'); return `${lead}<w:r>${pr ? ser(pr) : ''}${ser(a)}</w:r>`; }
      const end = at(el, 'xe') || a; let out = '', n = a;
      for (; n; n = n.nextElementSibling) { if (!is(n, ...SILENT)) out += ser(n); if (n === end) break; }
      return out;
    }
    function original(p, el) { // nezmenený odsek
      const c = p.cloneNode(true);
      if (lastUse[el.dataset.p] !== el) { const s = kid(kid(c, 'pPr'), 'sectPr'); if (s) s.remove(); }
      return ser(c);
    }
    function paraXml(el, ctx, api, st) {
      const k = el.dataset.p, p = all[+k]; if (!is(p, 'p')) return null;
      const once = first('p' + k);
      if (!ctx.indent && !ctx.quote && look(el) === sig[k]) return original(p, el);
      const pPr = kid(p, 'pPr') ? kid(p, 'pPr').cloneNode(true) : doc.createElementNS(W, 'w:pPr'), set = (n, a) => put(pPr, P_ORDER, n, a);
      if (lastUse[k] !== el) { const s = kid(pPr, 'sectPr'); if (s) s.remove(); }
      if (el.tagName !== tagOf[k]) { const h = /^H([1-6])$/.exec(el.tagName); set('pStyle', h ? { val: env.heading(+h[1]) } : null); }
      const al = el.style.textAlign || ctx.align || '';
      if (al !== (alignOf[k] || '')) set('jc', al ? { val: { left: 'left', start: 'left', center: 'center', right: 'right', end: 'right', justify: 'both' }[al] || 'left' } : null);
      if (el.dataset.nonum !== undefined) { set('numPr', null); const n = doc.createElementNS(W, 'w:numPr'), i = doc.createElementNS(W, 'w:numId'); i.setAttributeNS(W, 'w:val', '0'); n.appendChild(i);
        pPr.insertBefore(n, [...pPr.children].find(c => P_ORDER.indexOf(c.localName) > P_ORDER.indexOf('numPr')) || null); }
      if (ctx.indent) { const left = (paraInfo(pkg, p).ind.left || 0) + ctx.indent * 720, i = kid(pPr, 'ind'); if (i) { i.setAttributeNS(W, 'w:left', left); i.removeAttributeNS(W, 'start'); } else set('ind', { left }); }
      const marks = n => once ? [...p.children].filter(c => is(c, ...n)).map(ser).join('') : '';
      const runs = api.isBlank(el) ? '' : api.inlines(el, { ...api.styleFrom(el, st), p: k, r: undefined });
      return `<w:p>${pPr.children.length ? ser(pPr) : ''}${marks(['bookmarkStart', 'commentRangeStart', 'permStart'])}${runs}${marks(['bookmarkEnd', 'commentRangeEnd', 'permEnd'])}</w:p>`;
    }
    function tableXml(el, ctx, api, st) {
      const t = at(el, 't'); if (!is(t, 'tbl')) return null;
      if (look(el) === sig[el.dataset.t]) return ser(t);
      const open = {}; let out = '';
      for (const row of el.rows) {
        const tr = at(row, 'tr'); let col = +(val(kid(kid(tr, 'trPr'), 'gridBefore')) || 0), cells = '';
        const under = {}; if (tr) { let x = +(val(kid(kid(tr, 'trPr'), 'gridBefore')) || 0); for (const c of tr.children) if (is(c, 'tc')) { const v = kid(kid(c, 'tcPr'), 'vMerge'); if (v && val(v) !== 'restart') under[x] = c; x += +(val(kid(kid(c, 'tcPr'), 'gridSpan')) || 1); } }
        const carry = () => { while (open[col]) { const o = open[col]; cells += under[col] ? ser(under[col]) : `<w:tc>${ser(o.pr)}<w:p/></w:tc>`; if (!--o.left) delete open[col]; col += o.span; } };
        for (const td of row.cells) {
          carry();
          const tc = at(td, 'tc'), pr = tc && kid(tc, 'tcPr') ? kid(tc, 'tcPr').cloneNode(true) : doc.createElementNS(W, 'w:tcPr'), span = td.colSpan || 1, inner = [];
          api.blocks(td, { indent: 0, align: '' }, inner, { ...api.styleFrom(td, st), bg: st.bg }); // tieňovanie patrí bunke, nie textu
          let body = inner.join(''); if (!/(<\/w:p>|<w:p\/>|<w:p [^<>]*\/>)$/.test(body)) body += '<w:p/>';
          cells += `<w:tc>${pr.children.length ? ser(pr) : ''}${body}</w:tc>`;
          if (td.rowSpan > 1) { const c = pr.cloneNode(true), v = kid(c, 'vMerge'); if (v) v.removeAttributeNS(W, 'val'); open[col] = { pr: c, left: td.rowSpan - 1, span }; }
          col += span;
        }
        carry();
        const props = tr ? [...tr.children].filter(c => is(c, 'trPr', 'tblPrEx')).map(ser).join('') : '';
        out += `<w:tr>${props}${cells}</w:tr>`;
      }
      return `<w:tbl>${['tblPr', 'tblGrid'].map(n => kid(t, n)).filter(Boolean).map(ser).join('')}${out}</w:tbl>`;
    }

    /* Nové obrázky, odkazy, zoznamy a nadpisy sa pridajú do pôvodného balíka */
    const relRoot = () => { if (!pkg.rels) pkg.rels = parse(`<Relationships xmlns="${REL}"/>`); return pkg.rels.documentElement; };
    const addRel = (type, target, external) => {
      let n = 1; while (pkg.target['rIdY' + n]) n++; const rid = 'rIdY' + n; pkg.target[rid] = { to: target, ext: external };
      const e = pkg.rels ? pkg.rels.createElementNS(REL, 'Relationship') : (relRoot(), pkg.rels.createElementNS(REL, 'Relationship'));
      e.setAttribute('Id', rid); e.setAttribute('Type', type); e.setAttribute('Target', target); if (external) e.setAttribute('TargetMode', 'External'); relRoot().appendChild(e); return rid;
    };
    const CT = 'http://schemas.openxmlformats.org/package/2006/content-types', types = pkg.types.documentElement;
    const addType = (tag, key, name, type) => { if ([...types.children].some(c => c.localName === tag && (c.getAttribute(key) || '').toLowerCase() === name.toLowerCase())) return; const e = pkg.types.createElementNS(CT, tag); e.setAttribute(key, name); e.setAttribute('ContentType', type); types.insertBefore(e, tag === 'Default' ? types.firstChild : null); };
    let imgSeq = 0, newAbs = {}, docPr = Math.max(0, ...[...doc.getElementsByTagNameNS('*', 'docPr')].map(e => +e.getAttribute('id') || 0));
    const env = {
      addRel, docPrId: () => ++docPr,
      addMedia(ext, data) { let name; do name = `yankee${++imgSeq}.${ext}`; while (pkg.zip.file('word/media/' + name)); pkg.zip.file('word/media/' + name, data, { base64: true }); addType('Default', 'Extension', ext, 'image/' + (ext === 'jpg' ? 'jpeg' : ext)); return name; },
      heading(n) {
        n = Math.min(n, 6); if (pkg.heading[n]) return pkg.heading[n];
        const sid = 'YankeeHeading' + n; pkg.heading[n] = sid;
        if (pkg.styles) { const s = parse(`<w:style xmlns:w="${W}" w:type="paragraph" w:styleId="${sid}"><w:name w:val="heading ${n}"/><w:next w:val="${esc(pkg.defP || 'Normal')}"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="240" w:after="80"/><w:outlineLvl w:val="${n - 1}"/></w:pPr><w:rPr><w:b/><w:sz w:val="${[40, 32, 26, 24, 22, 22][n - 1]}"/></w:rPr></w:style>`); pkg.styles.documentElement.appendChild(pkg.styles.importNode(s.documentElement, true)); pkg.stylesNew = true; }
        return sid;
      },
      numId(ordered) {
        if (!pkg.numbering) { pkg.numbering = parse(`<w:numbering xmlns:w="${W}"/>`); addRel(R + '/numbering', 'numbering.xml'); addType('Override', 'PartName', '/word/numbering.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml'); }
        const nr = pkg.numbering.documentElement, max = (n, a) => Math.max(0, ...[...nr.children].filter(c => is(c, n)).map(c => +val(c, a) || 0)) + 1;
        const add = (x, before) => nr.insertBefore(pkg.numbering.importNode(parse(x.replace('>', ` xmlns:w="${W}">`)).documentElement, true), before || null);
        pkg.numberingNew = true;
        if (newAbs[ordered] === undefined) { newAbs[ordered] = max('abstractNum', 'abstractNumId'); add(`<w:abstractNum w:abstractNumId="${newAbs[ordered]}"><w:multiLevelType w:val="hybridMultilevel"/>${Docx.listLevels(ordered)}</w:abstractNum>`, [...nr.children].find(c => is(c, 'num', 'numIdMacAtCleanup'))); }
        const n = max('num', 'numId');
        add(`<w:num w:numId="${n}"><w:abstractNumId w:val="${newAbs[ordered]}"/>${ordered ? '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride>' : ''}</w:num>`, [...nr.children].find(c => is(c, 'numIdMacAtCleanup')));
        return n;
      },
      tableStyle: pkg.style.TableGrid ? 'TableGrid' : '',
      runProps,
      inline(el, st, api) {
        if (el.dataset?.x !== undefined) return atomXml(el);
        const w = at(el, 'i'); if (w && is(w, ...WRAP)) return shell(w, api.inlines(el, api.styleFrom(el, st)));
        return null;
      },
      block(el, ctx, st, api) {
        if (el.dataset.p !== undefined) return ctx.list || [...el.children].some(api.isBlock) ? null : paraXml(el, ctx, api, st);
        if (el.dataset.t !== undefined) return tableXml(el, ctx, api, st);
        if (el.dataset.y !== undefined) return at(el, 'y') ? ser(at(el, 'y')) : null;
        const b = at(el, 'b');
        if (is(b, 'sdt')) { if (look(el) === sig[el.dataset.b]) return ser(b); const inner = []; api.blocks(el, ctx, inner, st); return inner.length ? shell(b, inner.join('')) : ''; }
        return null;
      }
    };
    const out = await Docx.convert(root, env);

    // Vloženie do pôvodného dokumentu
    const extra = { w: W, r: R, wp: 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing', a: 'http://schemas.openxmlformats.org/drawingml/2006/main', pic: 'http://schemas.openxmlformats.org/drawingml/2006/picture' };
    const frag = parse(`<x ${Object.entries(extra).map(([k, v]) => `xmlns:${k}="${v}"`).join(' ')}>${out.join('') || '<w:p/>'}</x>`);
    const sect = [...pkg.body.children].filter(c => is(c, 'sectPr')).pop();
    [...pkg.body.childNodes].forEach(n => { if (n !== sect) n.remove(); });
    for (const n of [...frag.documentElement.childNodes]) pkg.body.insertBefore(doc.importNode(n, true), sect || null);
    if (is(sect ? sect.previousElementSibling : pkg.body.lastElementChild, 'tbl')) pkg.body.insertBefore(doc.createElementNS(W, 'w:p'), sect || null);
    tidy(pkg.body);

    const { zip } = pkg, write = (p, d) => zip.file(p, HEAD + ser(d).replace(/^<\?xml[^>]*\?>\s*/, ''));
    write('word/document.xml', doc);
    if (pkg.rels) write('word/_rels/document.xml.rels', pkg.rels);
    write('[Content_Types].xml', pkg.types);
    if (pkg.stylesNew) write('word/styles.xml', pkg.styles);
    if (pkg.numberingNew) write('word/numbering.xml', pkg.numbering);
    return zip.generateAsync({ type: 'blob', mimeType: MIME.docx, compression: 'DEFLATE' });
  }

  /* Po presunoch a mazaní: spárované záložky, komentáre a polia, žiadne dvojité identifikátory */
  function tidy(body) {
    const get = n => [...body.getElementsByTagNameNS(W, n)];
    for (const kind of ['bookmark', 'commentRange', 'perm']) {
      const s = {}, e = {};
      for (const [list, map] of [[get(kind + 'Start'), s], [get(kind + 'End'), e]]) for (const x of list) { const k = val(x, 'id'); if (map[k]) x.remove(); else map[k] = x; }
      for (const k in s) if (!e[k]) s[k].remove(); for (const k in e) if (!s[k]) e[k].remove();
    }
    let depth = 0, bad = false;
    for (const f of get('fldChar')) { const t = val(f, 'fldCharType'); if (t === 'begin') depth++; else if (t === 'end' && --depth < 0) bad = true; }
    if (bad || depth) for (const f of [...get('fldChar'), ...get('instrText')]) f.remove(); // z polí ostane ich text
    const seen = new Set();
    for (const p of [...get('p'), ...get('tr')]) for (const a of [...p.attributes]) if (a.localName === 'paraId') { if (seen.has(a.value)) p.removeAttributeNode(a); seen.add(a.value); }
    const ids = new Set();
    for (const x of get('sdtPr')) { const i = kid(x, 'id'); if (i) { if (ids.has(val(i))) i.remove(); ids.add(val(i)); } }
  }

  return { toHtml, save, renumber };
})();
