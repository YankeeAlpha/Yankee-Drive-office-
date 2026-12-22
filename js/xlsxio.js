/* Yankee Tabuľky – import/export .xlsx, .xls, .ods, .csv (knižnica SheetJS / xlsx-js-style) */
const XlsxIO = (() => {
  const MAX_ROWS = 5000, MAX_COLS = 104; // limit importu (A..CZ)
  const ensure = () => window.XLSX ? Promise.resolve() : loadScript('vendor/xlsx.bundle.js');

  function delimOf(text) {
    const first = text.split('\n')[0];
    return first.includes('\t') ? '\t' : (first.match(/;/g) || []).length > (first.match(/,/g) || []).length ? ';' : ',';
  }
  function parseCSV(text) {
    const delim = delimOf(text);
    const rows = []; let row = [], field = '', q = false;
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (q) {
        if (ch === '"') { if (text[i + 1] === '"') { field += '"'; i++; } else q = false; }
        else field += ch;
      } else if (ch === '"') q = true;
      else if (ch === delim) { row.push(field); field = ''; }
      else if (ch === '\n') { row.push(field); rows.push(row); row = []; field = ''; }
      else if (ch !== '\r') field += ch;
    }
    if (field || row.length) { row.push(field); rows.push(row); }
    return rows;
  }

  function fmtFromZ(z) {
    if (!z || z === 'General') return '';
    if (/%/.test(z)) return 'pct';
    if (/€|EUR/i.test(z)) return 'eur';
    if (window.XLSX && XLSX.SSF.is_date(z)) return 'date';
    if (/0[.,]00/.test(z)) return 'n2';
    return '';
  }
  // Text, ktorý vyzerá ako číslo, vzorec alebo PRAVDA, označíme apostrofom (IČO 00123456 ostane textom)
  const asText = v => typeof v === 'string' && (v[0] === "'" || v[0] === '=' || Formula.literal(v) !== v) ? "'" + v : v;

  /* CSV zo starších programov býva vo Windows-1250 */
  function decodeCSV(buf) {
    try { return { text: new TextDecoder('utf-8', { fatal: true, ignoreBOM: true }).decode(buf), enc: 'utf-8' }; }
    catch (e) { return { text: new TextDecoder('windows-1250').decode(buf), enc: 'windows-1250' }; }
  }
  function encodeCSV(text, enc) {
    if (enc !== 'windows-1250') return new Blob([text], { type: 'text/csv' });
    const map = new Map();
    new TextDecoder('windows-1250').decode(Uint8Array.from({ length: 256 }, (_, i) => i)).split('').forEach((ch, i) => map.set(ch, i));
    const bytes = [...text].map(ch => map.get(ch));
    if (bytes.includes(undefined)) return new Blob(['\uFEFF' + text], { type: 'text/csv' }); // znak mimo Windows-1250
    return new Blob([Uint8Array.from(bytes)], { type: 'text/csv' });
  }

  /* Uloženie späť do CSV v pôvodnom tvare: oddeľovač, kódovanie, konce riadkov, nezmenené hodnoty */
  function writeCSV(sheet, fmt) {
    const values = Formula.computeWorkbook([sheet])[0], { delim, nl, end, bom, enc } = fmt;
    let mr = -1, mc = (fmt.cols || 1) - 1;
    for (const ref of Object.keys(sheet.cells)) { const p = Formula.parseRef(ref); if (p) { mr = Math.max(mr, p.r); mc = Math.max(mc, p.c); } }
    const lines = [];
    for (let r = 0; r <= mr; r++) {
      const row = [];
      for (let c = 0; c <= mc; c++) {
        const ref = Formula.makeRef(c, r), raw = sheet.cells[ref] ?? '';
        let v = raw[0] === "'" ? raw.slice(1) : raw;
        if (raw[0] === '=') { v = values[ref]; v = typeof v === 'number' ? (delim === ',' ? String(v) : String(v).replace('.', ',')) : String(v); }
        row.push(v.includes(delim) || /["\n\r]/.test(v) ? '"' + v.replace(/"/g, '""') + '"' : v);
      }
      lines.push(row.join(delim));
    }
    return encodeCSV((bom ? '\uFEFF' : '') + lines.join(nl) + (end && lines.length ? nl : ''), enc);
  }

  const rgb = c => c && c.rgb && /^[0-9A-F]{6,8}$/i.test(c.rgb) ? '#' + c.rgb.slice(-6).toLowerCase() : '';

  async function read(blob, ext) {
    if (ext === 'csv' || ext === 'tsv') {
      const cells = {}, { text: full, enc } = decodeCSV(await blob.arrayBuffer());
      const bom = full[0] === '\uFEFF', text = bom ? full.slice(1) : full, rows = parseCSV(text);
      let truncated = rows.length > MAX_ROWS, cols = 1;
      rows.forEach((row, r) => { cols = Math.max(cols, row.length); row.forEach((v, c) => {
        if (v === '') return;
        if (r >= MAX_ROWS || c >= MAX_COLS) { truncated = true; return; }
        cells[Formula.makeRef(c, r)] = v[0] === "'" || v[0] === '=' || /^\+\d|^0\d/.test(v) ? "'" + v : v; // telefóny, PSČ, IČO
      }); });
      const csv = { delim: delimOf(text), nl: text.includes('\r\n') ? '\r\n' : '\n', end: /\n$/.test(text), bom, enc, cols: Math.min(cols, MAX_COLS) };
      return { sheets: [{ name: 'Hárok1', cells, styles: {}, charts: [] }], csv, ...(truncated ? { truncated } : {}) };
    }
    await ensure();
    const buf = await blob.arrayBuffer();
    const wb = XLSX.read(buf, { type: 'array', cellFormula: true, cellStyles: true, cellNF: true });
    const fonts = await readFontStyles(buf).catch(() => ({}));
    let truncated = false;
    const sheets = wb.SheetNames.map(name => {
      const ws = wb.Sheets[name], cells = {}, styles = {};
      if (ws['!ref']) {
        const range = XLSX.utils.decode_range(ws['!ref']);
        if (range.e.r >= MAX_ROWS || range.e.c >= MAX_COLS) truncated = true;
        for (let r = range.s.r; r <= Math.min(range.e.r, MAX_ROWS - 1); r++) {
          for (let c = range.s.c; c <= Math.min(range.e.c, MAX_COLS - 1); c++) {
            const addr = XLSX.utils.encode_cell({ r, c }), cell = ws[addr];
            if (!cell) continue;
            const ref = Formula.makeRef(c, r);
            let raw;
            if (cell.f) raw = '=' + cell.f;
            else if (cell.t === 'n') raw = String(cell.v);
            else if (cell.t === 'b') raw = cell.v ? 'TRUE' : 'FALSE';
            else if (cell.t === 'd' || cell.t === 'e') raw = cell.w || String(cell.v);
            else if (cell.t === 's') raw = asText(cell.v);
            if (raw !== undefined && raw !== '') cells[ref] = raw;
            const st = {};
            const f = fmtFromZ(cell.z); if (f) st.f = f;
            const s = cell.s || {};
            if (s.patternType === 'solid' && rgb(s.fgColor) && rgb(s.fgColor) !== '#ffffff') st.fill = rgb(s.fgColor);
            if (s.font) { if (s.font.bold) st.b = 1; if (s.font.italic) st.i = 1; if (s.font.underline) st.u = 1; if (rgb(s.font.color) && rgb(s.font.color) !== '#000000') st.color = rgb(s.font.color); }
            if (s.alignment && ['left', 'center', 'right'].includes(s.alignment.horizontal)) st.a = s.alignment.horizontal;
            Object.assign(st, (fonts[name] || {})[addr]);
            if (Object.keys(st).length) styles[ref] = st;
          }
        }
      }
      return { name: name.slice(0, 40), src: name, cells, styles, charts: [] };
    });
    return { sheets: sheets.length ? sheets : [{ name: 'Hárok1', cells: {}, styles: {}, charts: [] }], ...(truncated ? { truncated } : {}) };
  }

  /* Názov hárka -> cesta k jeho XML v súbore .xlsx */
  async function sheetPaths(zip) {
    const out = {}, rels = {};
    const xml = async path => { const f = zip.file(path); return f ? new DOMParser().parseFromString(await f.async('string'), 'application/xml') : null; };
    const wbDoc = await xml('xl/workbook.xml'), relDoc = await xml('xl/_rels/workbook.xml.rels');
    if (!wbDoc || !relDoc) return out;
    [...relDoc.getElementsByTagNameNS('*', 'Relationship')].forEach(r => { rels[r.getAttribute('Id')] = r.getAttribute('Target'); });
    for (const sh of wbDoc.getElementsByTagNameNS('*', 'sheet')) {
      const rid = sh.getAttribute('r:id') || sh.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
      const target = rels[rid]; if (!target) continue;
      out[sh.getAttribute('name')] = target.startsWith('/') ? target.slice(1) : 'xl/' + target.replace(/^\.\//, '');
    }
    return out;
  }

  /* Písmo (tučné, kurzíva, podčiarknutie, farba) a zarovnanie priamo z XML súboru .xlsx */
  async function readFontStyles(buf) {
    if (!window.JSZip) await loadScript('vendor/jszip.min.js');
    const zip = await JSZip.loadAsync(buf);
    const xml = async path => { const f = zip.file(path); return f ? new DOMParser().parseFromString(await f.async('string'), 'application/xml') : null; };
    const stylesDoc = await xml('xl/styles.xml'), paths = await sheetPaths(zip);
    if (!stylesDoc) return {};
    const kids = (el, tag) => el ? [...el.children].filter(c => c.localName === tag) : [];
    const first = (el, tag) => kids(el, tag)[0];
    const fontsEl = stylesDoc.getElementsByTagNameNS('*', 'fonts')[0];
    const fontList = kids(fontsEl, 'font').map(f => {
      const st = {};
      const on = tag => { const e = first(f, tag); return e && e.getAttribute('val') !== '0' && e.getAttribute('val') !== 'false' && e.getAttribute('val') !== 'none'; };
      if (on('b')) st.b = 1; if (on('i')) st.i = 1; if (on('u')) st.u = 1;
      const col = first(f, 'color')?.getAttribute('rgb');
      if (col && /^[0-9A-F]{6,8}$/i.test(col) && !/000000$/i.test(col)) st.color = '#' + col.slice(-6).toLowerCase();
      return st;
    });
    const xfs = kids(stylesDoc.getElementsByTagNameNS('*', 'cellXfs')[0], 'xf').map(xf => {
      const st = { ...(fontList[+xf.getAttribute('fontId') || 0] || {}) };
      const h = first(xf, 'alignment')?.getAttribute('horizontal');
      if (['left', 'center', 'right'].includes(h)) st.a = h;
      return st;
    });
    const out = {};
    for (const name in paths) {
      const f = zip.file(paths[name]); if (!f) continue;
      const text = await f.async('string'), map = {};
      for (const m of text.matchAll(/<c\b([^>]*)>|<c\b([^>]*)\/>/g)) {
        const attrs = m[1] || m[2] || '';
        const r = /\br="([A-Z]+\d+)"/.exec(attrs), si = /\bs="(\d+)"/.exec(attrs);
        if (r && si && xfs[+si[1]] && Object.keys(xfs[+si[1]]).length) map[r[1]] = xfs[+si[1]];
      }
      out[name] = map;
    }
    return out;
  }

  const Z = { n2: '#,##0.00', eur: '#,##0.00 "€"', pct: '0.00%', date: 'd.m.yyyy' };

  async function write(content, bookType = 'xlsx') {
    await ensure();
    const values = Formula.computeWorkbook(content.sheets);
    const wb = XLSX.utils.book_new();
    const used = new Set();
    content.sheets.forEach((sheet, si) => {
      const ws = {};
      let mr = 0, mc = 0;
      const refs = new Set([...Object.keys(sheet.cells), ...Object.keys(sheet.styles || {})]);
      for (const ref of refs) {
        const p = Formula.parseRef(ref); if (!p) continue;
        mr = Math.max(mr, p.r); mc = Math.max(mc, p.c);
        const raw = sheet.cells[ref], v = values[si][ref], st = (sheet.styles || {})[ref] || {};
        const cell = {};
        if (raw === undefined) cell.t = 'z';
        else if (Formula.isErr(v)) { cell.t = 'e'; cell.v = 15; cell.w = String(v); }
        else if (typeof v === 'number') { cell.t = 'n'; cell.v = v; }
        else if (typeof v === 'boolean') { cell.t = 'b'; cell.v = v; }
        else { cell.t = 's'; cell.v = String(v ?? ''); }
        if (typeof raw === 'string' && raw[0] === '=') cell.f = Formula.toExcel(raw.slice(1));
        if (st.f && Z[st.f]) cell.z = Z[st.f];
        const s = {};
        const font = {};
        if (st.b) font.bold = true; if (st.i) font.italic = true; if (st.u) font.underline = true;
        if (st.color) font.color = { rgb: st.color.slice(1).toUpperCase() };
        if (Object.keys(font).length) s.font = font;
        if (st.fill) s.fill = { patternType: 'solid', fgColor: { rgb: st.fill.slice(1).toUpperCase() } };
        if (st.a) s.alignment = { horizontal: st.a };
        if (cell.z) s.numFmt = cell.z;
        if (Object.keys(s).length) cell.s = s;
        ws[XLSX.utils.encode_cell({ r: p.r, c: p.c })] = cell;
      }
      ws['!ref'] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: mr, c: mc } });
      ws['!cols'] = Array.from({ length: mc + 1 }, () => ({ wch: 14 }));
      let name = (sheet.name || 'Hárok' + (si + 1)).replace(/[\\/?*[\]:]/g, '_').slice(0, 31);
      while (used.has(name.toLowerCase())) name = name.slice(0, 28) + '_' + si;
      used.add(name.toLowerCase());
      XLSX.utils.book_append_sheet(wb, ws, name);
    });
    const out = XLSX.write(wb, { type: 'array', bookType, compression: true });
    const mime = bookType === 'ods' ? 'application/vnd.oasis.opendocument.spreadsheet' : MIME.xlsx;
    return new Blob([out], { type: mime });
  }

  /* Čo by zmizlo pri úplnom prepísaní zošita (keď sa nedajú zapísať len zmenené bunky) */
  async function risks(blob) {
    if (!window.JSZip) await loadScript('vendor/jszip.min.js');
    const zip = await JSZip.loadAsync(await blob.arrayBuffer()), names = Object.keys(zip.files), out = [];
    const app = zip.file('docProps/app.xml') ? await zip.file('docProps/app.xml').async('string') : '';
    if (!/<Application>SheetJS<\/Application>/.test(app)) out.push('zlúčené bunky, šírky stĺpcov, orámovanie a nastavenie tlače');
    if (names.some(n => /^xl\/(charts|drawings|media)\/[^/]+$/.test(n))) out.push('grafy a obrázky');
    if (names.some(n => /^xl\/(pivotTables|tables)\//.test(n))) out.push('kontingenčné a formátované tabuľky');
    if (names.some(n => /^xl\/(comments|threadedComments)/.test(n))) out.push('komentáre');
    return out;
  }

  return { read, write, writeCSV, risks, sheetPaths, Z, parseCSV };
})();
