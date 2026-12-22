/* Yankee Tabuľky – uloženie do existujúceho .xlsx.
   Do pôvodného súboru sa zapíšu iba zmenené bunky. Všetko ostatné (zlúčené bunky, šírky stĺpcov,
   formáty, grafy, podmienené formátovanie, nastavenie tlače…) zostáva presne také, aké bolo. */
const XlsxPatch = (() => {
  const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
  const STYLE_KEYS = ['b', 'i', 'u', 'color', 'fill', 'f', 'a'];
  const kids = (el, tag) => el ? [...el.children].filter(c => c.localName === tag) : [];
  const kid = (el, tag) => kids(el, tag)[0];
  const isFormula = raw => typeof raw === 'string' && raw[0] === '=';
  const norm = raw => raw === undefined ? undefined : isFormula(raw) ? '=' + Formula.toExcel(raw.slice(1)) : Formula.literal(raw);
  const close = (a, b) => a === b || (typeof a === 'number' && typeof b === 'number' && Math.abs(a - b) <= 1e-9 * Math.max(1, Math.abs(a), Math.abs(b)));

  function parse(text) {
    const d = new DOMParser().parseFromString(text, 'application/xml');
    if (d.getElementsByTagName('parsererror').length) throw new Error('nečitateľné XML');
    return d;
  }
  const serialize = d => HEAD + new XMLSerializer().serializeToString(d).replace(/^<\?xml[^>]*\?>\s*/, '');

  /* Vráti dôvod, prečo sa zmeny nedajú zapísať po bunkách, alebo null */
  function structural(content, base) {
    const a = content.sheets, b = base.sheets;
    return a.length === b.length && a.every((s, i) => s.src === b[i].src && s.name === b[i].name) ? null : 'zmenili sa hárky';
  }

  /* Bunky závislé od zmenených; ak sa to nedá spoľahlivo určiť, vráti null (= všetky) */
  function dependents(sheets, changed) {
    const dirty = new Set(changed), byName = {};
    sheets.forEach((s, i) => { byName[s.name.toLowerCase()] = i; });
    const forms = [];
    for (let si = 0; si < sheets.length; si++) for (const [ref, raw] of Object.entries(sheets[si].cells)) {
      if (!isFormula(raw)) continue;
      const f = raw.replace(/"[^"]*"/g, '""'), areas = [];
      if (/[[\]]|\b(OFFSET|INDIRECT|RAND|RANDBETWEEN|NOW|TODAY)\b/i.test(f)) return null;
      const rest = f.replace(/(?:('(?:[^']|'')+'|[\p{L}_][\p{L}\d_.]*)!)?\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?(?![\p{L}\d_(])/gu, (m, sh, c1, r1, c2, r2) => {
        const t = sh ? byName[sh.replace(/^'|'$/g, '').replace(/''/g, "'").toLowerCase()] : si;
        const x = Formula.parseRef(c1 + r1), y = c2 ? Formula.parseRef(c2 + r2) : x;
        if (t !== undefined && x && y) areas.push([t, x.c, x.r, y.c, y.r]);
        return ' ';
      });
      if (/[\p{L}_][\p{L}\d_.]*(?![\p{L}\d_.(])/u.test(rest.replace(/\b(TRUE|FALSE)\b/gi, '').replace(/[\p{L}\d_.]+\(/gu, '('))) return null; // pomenované oblasti, celé stĺpce
      forms.push([si + '!' + ref, areas]);
    }
    let front = [...dirty].map(k => { const [s, r] = k.split('!'); const p = Formula.parseRef(r); return [+s, p.c, p.r]; });
    for (let round = 0; front.length; round++) {
      if (round > 60) return null;
      const next = [];
      for (const [key, areas] of forms) {
        if (dirty.has(key) || !areas.some(([t, c1, r1, c2, r2]) => front.some(([s, c, r]) => s === t && c >= c1 && c <= c2 && r >= r1 && r <= r2))) continue;
        dirty.add(key);
        const [s, r] = key.split('!'), p = Formula.parseRef(r); next.push([+s, p.c, p.r]);
      }
      front = next;
    }
    return dirty;
  }

  /* Štýly: k pôvodnému štýlu bunky pridá variant len so zmenenými vlastnosťami */
  function styler(doc) {
    const root = doc.documentElement, xfsEl = kid(root, 'cellXfs'), fontsEl = kid(root, 'fonts'), fillsEl = kid(root, 'fills');
    if (!xfsEl || !fontsEl || !fillsEl) throw new Error('chýbajú štýly');
    const memo = {};
    const el = (tag, attrs = {}) => { const e = doc.createElementNS(NS, tag); for (const k in attrs) e.setAttribute(k, attrs[k]); return e; };
    const add = (parent, node, tag) => { parent.appendChild(node); const n = kids(parent, tag).length; parent.setAttribute('count', n); return n - 1; };
    const FONT_ORDER = ['b', 'i', 'strike', 'condense', 'extend', 'outline', 'shadow', 'u', 'vertAlign', 'sz', 'color', 'name', 'family', 'charset', 'scheme'];
    function numFmt(code) {
      let box = kid(root, 'numFmts');
      if (!box) { box = el('numFmts'); root.insertBefore(box, root.firstElementChild); }
      const hit = kids(box, 'numFmt').find(n => n.getAttribute('formatCode') === code);
      if (hit) return hit.getAttribute('numFmtId');
      const id = Math.max(163, ...kids(box, 'numFmt').map(n => +n.getAttribute('numFmtId'))) + 1;
      add(box, el('numFmt', { numFmtId: id, formatCode: code }), 'numFmt');
      return id;
    }
    return (s, from, to) => {
      const diff = STYLE_KEYS.filter(k => (from[k] || '') !== (to[k] || ''));
      if (!diff.length) return s;
      const key = s + '|' + diff.map(k => k + '=' + (to[k] || '')).join(',');
      if (key in memo) return memo[key];
      const src = kids(xfsEl, 'xf')[+s || 0]; if (!src) throw new Error('neznámy štýl');
      const xf = src.cloneNode(true);
      if (diff.some(k => 'biu'.includes(k) || k === 'color')) {
        const font = (kids(fontsEl, 'font')[+xf.getAttribute('fontId') || 0] || el('font')).cloneNode(true);
        for (const k of diff) {
          if (!['b', 'i', 'u', 'color'].includes(k)) continue;
          kids(font, k).forEach(n => n.remove());
          if (to[k]) font.appendChild(k === 'color' ? el('color', { rgb: 'FF' + to[k].slice(1).toUpperCase() }) : el(k));
        }
        [...font.children].sort((a, b) => FONT_ORDER.indexOf(a.localName) - FONT_ORDER.indexOf(b.localName)).forEach(n => font.appendChild(n));
        xf.setAttribute('fontId', add(fontsEl, font, 'font')); xf.setAttribute('applyFont', 1);
      }
      if (diff.includes('fill')) {
        let id = 0;
        if (to.fill) {
          const fill = el('fill'), pat = el('patternFill', { patternType: 'solid' });
          pat.append(el('fgColor', { rgb: 'FF' + to.fill.slice(1).toUpperCase() }), el('bgColor', { indexed: 64 }));
          fill.appendChild(pat); id = add(fillsEl, fill, 'fill');
        }
        xf.setAttribute('fillId', id); xf.setAttribute('applyFill', 1);
      }
      if (diff.includes('f')) { xf.setAttribute('numFmtId', to.f ? numFmt(XlsxIO.Z[to.f]) : 0); xf.setAttribute('applyNumberFormat', 1); }
      if (diff.includes('a')) {
        let al = kid(xf, 'alignment');
        if (!al) { al = el('alignment'); xf.insertBefore(al, xf.firstElementChild); }
        if (to.a) al.setAttribute('horizontal', to.a); else al.removeAttribute('horizontal');
        xf.setAttribute('applyAlignment', 1);
      }
      return (memo[key] = String(add(xfsEl, xf, 'xf')));
    };
  }

  /* base = obsah pôvodného súboru načítaný rovnakým importom */
  async function patch(blob, content, base) {
    if (!window.JSZip) await loadScript('vendor/jszip.min.js');
    const zip = await JSZip.loadAsync(await blob.arrayBuffer());
    const paths = await XlsxIO.sheetPaths(zip);
    const now = Formula.computeWorkbook(content.sheets), was = Formula.computeWorkbook(base.sheets);

    const changed = content.sheets.map((s, i) => {
      const b = base.sheets[i], out = new Map();
      for (const ref of new Set([...Object.keys(s.cells), ...Object.keys(b.cells), ...Object.keys(s.styles || {}), ...Object.keys(b.styles || {})])) {
        const value = norm(s.cells[ref]) !== norm(b.cells[ref]);
        const from = (b.styles || {})[ref] || {}, to = (s.styles || {})[ref] || {};
        if (value || STYLE_KEYS.some(k => (from[k] || '') !== (to[k] || ''))) out.set(ref, { value, from, to });
      }
      return out;
    });
    if (!changed.some(m => m.size)) return blob;
    const valueKeys = changed.flatMap((m, i) => [...m].filter(([, c]) => c.value).map(([ref]) => i + '!' + ref));
    const dirty = valueKeys.length ? dependents(content.sheets, valueKeys) : new Set();

    let stylesDoc = null, styleOf = null;
    const restyle = async (s, c) => {
      if (!styleOf) { const f = zip.file('xl/styles.xml'); if (!f) throw new Error('chýbajú štýly'); stylesDoc = parse(await f.async('string')); styleOf = styler(stylesDoc); }
      return styleOf(s, c.from, c.to);
    };

    for (let i = 0; i < content.sheets.length; i++) {
      if (!changed[i].size && !valueKeys.length) continue;
      const file = zip.file(paths[base.sheets[i].src]);
      if (!file) throw new Error('chýba hárok');
      const doc = parse(await file.async('string')), data = kid(doc.documentElement, 'sheetData');
      if (!data) throw new Error('hárok bez údajov');
      const el = tag => doc.createElementNS(NS, tag);
      const rows = new Map(), cells = new Map();
      for (const row of kids(data, 'row')) {
        if (!row.hasAttribute('r')) throw new Error('riadky bez čísel');
        rows.set(+row.getAttribute('r') - 1, row);
        for (const c of kids(row, 'c')) { if (!c.hasAttribute('r')) throw new Error('bunky bez adries'); cells.set(c.getAttribute('r'), c); }
      }
      const colStyle = c => { const col = kids(kid(doc.documentElement, 'cols'), 'col').find(x => +x.getAttribute('min') <= c + 1 && +x.getAttribute('max') >= c + 1); return col?.getAttribute('style') || '0'; };

      const setValue = (cell, v, keepFormula) => {
        [...cell.children].forEach(n => { if (!(keepFormula && n.localName === 'f')) n.remove(); });
        cell.removeAttribute('t'); cell.removeAttribute('cm'); cell.removeAttribute('vm');
        if (v === undefined || v === '' && !keepFormula) return;
        const isF = !!kid(cell, 'f');
        if (Formula.isErr(v)) return; // prepočíta Excel / LibreOffice
        if (typeof v === 'string' && !isF) {
          const is = el('is'), t = el('t'); t.textContent = v; t.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
          is.appendChild(t); cell.appendChild(is); cell.setAttribute('t', 'inlineStr'); return;
        }
        const e = el('v');
        if (typeof v === 'boolean') { cell.setAttribute('t', 'b'); e.textContent = v ? '1' : '0'; }
        else if (typeof v === 'number') e.textContent = String(v);
        else { cell.setAttribute('t', 'str'); e.textContent = v; }
        cell.appendChild(e);
      };

      // Spoločné (shared) vzorce, ktorých hlavná bunka sa mení, rozpíšeme do jednotlivých buniek
      const broken = new Set();
      for (const [ref, c] of changed[i]) { const f = c.value && kid(cells.get(ref), 'f'); if (f && f.getAttribute('t') === 'shared' && f.hasAttribute('ref')) broken.add(f.getAttribute('si')); }
      if (broken.size) for (const [ref, cell] of cells) {
        const f = kid(cell, 'f'); if (!f || f.getAttribute('t') !== 'shared' || !broken.has(f.getAttribute('si'))) continue;
        if (!isFormula(base.sheets[i].cells[ref])) throw new Error('spoločný vzorec mimo načítanej oblasti');
        const plain = el('f'); plain.textContent = base.sheets[i].cells[ref].slice(1); f.replaceWith(plain);
      }

      for (const [ref, ch] of changed[i]) {
        const p = Formula.parseRef(ref); let cell = cells.get(ref);
        if (!cell) {
          let row = rows.get(p.r);
          if (!row) {
            row = el('row'); row.setAttribute('r', p.r + 1);
            data.insertBefore(row, kids(data, 'row').find(x => +x.getAttribute('r') - 1 > p.r) || null);
            rows.set(p.r, row);
          }
          row.removeAttribute('spans');
          cell = el('c'); cell.setAttribute('r', ref);
          const s = row.getAttribute('customFormat') === '1' ? row.getAttribute('s') : colStyle(p.c);
          if (s && s !== '0') cell.setAttribute('s', s);
          row.insertBefore(cell, kids(row, 'c').find(x => Formula.parseRef(x.getAttribute('r')).c > p.c) || null);
          cells.set(ref, cell);
        }
        const s = cell.getAttribute('s') || '0', s2 = await restyle(s, ch);
        if (s2 !== s) cell.setAttribute('s', s2);
        if (!ch.value) continue;
        const raw = content.sheets[i].cells[ref];
        setValue(cell, undefined);
        if (isFormula(raw)) { const f = el('f'); f.textContent = Formula.toExcel(raw.slice(1)); cell.appendChild(f); setValue(cell, now[i][ref], true); }
        else setValue(cell, now[i][ref]);
      }

      // Uložené výsledky ostatných vzorcov: prepíšeme len tie, ktoré vieme počítať rovnako ako pôvodný program
      if (valueKeys.length) for (const [ref, cell] of cells) {
        const f = kid(cell, 'f'), v = kid(cell, 'v');
        if (!f || !v || changed[i].get(ref)?.value || (dirty && !dirty.has(i + '!' + ref))) continue;
        const t = cell.getAttribute('t');
        const cached = t === 'str' ? v.textContent : t === 'b' ? v.textContent === '1' : t === 'e' ? null : Number(v.textContent);
        const before = was[i][ref], after = now[i][ref];
        if (cached !== null && close(before, cached) && !Formula.isErr(after)) { if (!close(after, cached)) setValue(cell, after, true); }
        else setValue(cell, undefined, true);
      }

      const dim = kid(doc.documentElement, 'dimension');
      if (dim && cells.size) {
        let c1 = Infinity, r1 = Infinity, c2 = 0, r2 = 0;
        for (const ref of cells.keys()) { const p = Formula.parseRef(ref); if (!p) continue; c1 = Math.min(c1, p.c); r1 = Math.min(r1, p.r); c2 = Math.max(c2, p.c); r2 = Math.max(r2, p.r); }
        dim.setAttribute('ref', Formula.makeRef(c1, r1) + ':' + Formula.makeRef(c2, r2));
      }
      zip.file(file.name, serialize(doc));
    }
    if (stylesDoc) zip.file('xl/styles.xml', serialize(stylesDoc));

    if (valueKeys.length) {
      // Pri otvorení nech Excel všetko prepočíta; poradie výpočtu si vytvorí nanovo
      const wb = parse(await zip.file('xl/workbook.xml').async('string')), root = wb.documentElement;
      let calc = kid(root, 'calcPr');
      if (!calc) {
        calc = wb.createElementNS(NS, 'calcPr');
        const after = ['oleSize', 'customWorkbookViews', 'pivotCaches', 'smartTagPr', 'smartTagTypes', 'webPublishing', 'fileRecoveryPr', 'webPublishObjects', 'extLst'];
        root.insertBefore(calc, [...root.children].find(c => after.includes(c.localName)) || null);
      }
      calc.setAttribute('fullCalcOnLoad', '1');
      zip.file('xl/workbook.xml', serialize(wb));
      if (zip.file('xl/calcChain.xml')) {
        zip.remove('xl/calcChain.xml');
        for (const [path, tag, attr] of [['[Content_Types].xml', 'Override', 'PartName'], ['xl/_rels/workbook.xml.rels', 'Relationship', 'Target']]) {
          const d = parse(await zip.file(path).async('string'));
          [...d.getElementsByTagNameNS('*', tag)].filter(n => /calcChain\.xml$/.test(n.getAttribute(attr))).forEach(n => n.remove());
          zip.file(path, serialize(d));
        }
      }
    }
    return zip.generateAsync({ type: 'blob', mimeType: MIME.xlsx, compression: 'DEFLATE' });
  }

  return { patch, structural };
})();
