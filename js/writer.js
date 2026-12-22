/* Yankee Text – textový editor */
(() => {
  const editor = document.getElementById('editor');
  const doc = openOrCreate('writer', 'Nový dokument', '');
  editor.innerHTML = doc.content || '';

  const autosave = makeAutosave(doc, () => editor.innerHTML, document.getElementById('status'));
  bindTitle(doc, document.getElementById('title'), autosave);

  document.execCommand('styleWithCSS', false, true);

  // Chrome po vytvorení zoznamu presunie kurzor na začiatok riadka, preto si pamätáme jeho polohu v riadku
  const lineOf = n => (n.nodeType === 1 ? n : n.parentElement).closest('li,p,h1,h2,h3,h4,h5,h6,td,th,div');
  function caretColumn() {
    const s = getSelection(); if (!s.isCollapsed || !s.anchorNode) return 0;
    const r = document.createRange(); r.setStart(lineOf(s.anchorNode), 0); r.setEnd(s.anchorNode, s.anchorOffset);
    return r.toString().length;
  }
  function restoreColumn(left) {
    const s = getSelection(); if (!s.anchorNode || !editor.contains(s.anchorNode)) return;
    const w = document.createTreeWalker(lineOf(s.anchorNode), NodeFilter.SHOW_TEXT);
    for (let n; (n = w.nextNode()); left -= n.length) if (left <= n.length) { s.collapse(n, left); return; }
  }

  function exec(cmd, val) {
    editor.focus();
    const column = /List$/.test(cmd) ? caretColumn() : 0;
    document.execCommand(cmd, false, val ?? null);
    if (column) restoreColumn(column);
    changed();
  }

  // Tlačidlá panela
  document.querySelectorAll('[data-cmd]').forEach(b =>
    b.addEventListener('mousedown', e => {
      e.preventDefault();
      // Tlačidlo zoznamu na číslovanom odseku z Wordu číslovanie vypne
      const nums = /^insert(Un)?orderedList$/i.test(b.dataset.cmd) ? selected('[data-nl]') : [];
      if (nums.length) { nums.forEach(unnumber); changed(); } else exec(b.dataset.cmd);
    }));

  document.getElementById('block').onchange = e => setBlock(e.target.value);
  document.getElementById('font').onchange = e => exec('fontName', e.target.value);
  document.getElementById('size').onchange = e => exec('fontSize', e.target.value);
  document.getElementById('fore').oninput = e => exec('foreColor', e.target.value);
  document.getElementById('back').oninput = e => exec('hiliteColor', e.target.value);

  document.getElementById('link').onclick = () => {
    const url = prompt('Adresa odkazu (https://…):', 'https://');
    if (url && url !== 'https://') exec('createLink', url);
  };

  document.getElementById('img').onchange = e => {
    const f = e.target.files[0]; if (!f) return;
    const r = new FileReader();
    r.onload = () => exec('insertImage', r.result);
    r.readAsDataURL(f);
    e.target.value = '';
  };

  document.getElementById('table').onclick = () => {
    const rows = parseInt(prompt('Počet riadkov:', '3'), 10);
    const cols = parseInt(prompt('Počet stĺpcov:', '3'), 10);
    if (!(rows > 0 && cols > 0 && rows <= 100 && cols <= 20)) return;
    let html = '<table><tbody>';
    for (let r = 0; r < rows; r++) {
      html += '<tr>' + Array(cols).fill(r === 0 ? '<th>&nbsp;</th>' : '<td>&nbsp;</td>').join('') + '</tr>';
    }
    exec('insertHTML', html + '</tbody></table><p><br></p>');
  };

  document.getElementById('date').onclick = () =>
    exec('insertText', new Date().toLocaleDateString('sk-SK'));

  // Nájsť a nahradiť
  function findReplace() {
    const what = prompt('Nájsť:'); if (!what) return;
    const withWhat = prompt(`Nahradiť „${what}“ za (nechajte prázdne pre iba počítanie):`);
    const walker = document.createTreeWalker(editor, NodeFilter.SHOW_TEXT);
    let count = 0, node;
    const nodes = [];
    while ((node = walker.nextNode())) nodes.push(node);
    for (const n of nodes) {
      const parts = n.nodeValue.split(what);
      if (parts.length > 1) {
        count += parts.length - 1;
        if (withWhat !== null && withWhat !== '') n.nodeValue = parts.join(withWhat);
      }
    }
    if (withWhat) changed();
    alert(withWhat ? `Nahradených výskytov: ${count}` : `Nájdených výskytov: ${count}`);
  }
  document.getElementById('find').onclick = findReplace;

  // Počítadlo slov
  const wc = document.getElementById('wc');
  function updateCount() {
    const text = editor.innerText.trim();
    const words = text ? text.split(/\s+/).length : 0;
    wc.textContent = `Slová: ${words} · Znaky: ${text.length}`;
  }

  // Stav tlačidiel
  function updateState() {
    document.querySelectorAll('[data-cmd]').forEach(b => {
      try { b.classList.toggle('active', document.queryCommandState(b.dataset.cmd)); } catch (e) { }
    });
  }

  function changed() { DocxKeep.renumber(editor); autosave.schedule(); updateCount(); }

  /* Odseky z pôvodného .docx (data-p) si musia svoj pôvod udržať aj po zmene typu odseku */
  const selected = sel => { const s = getSelection(); return s.rangeCount ? [...editor.querySelectorAll(sel)].filter(e => s.getRangeAt(0).intersectsNode(e)) : []; };
  function setBlock(tag) {
    const before = selected('[data-p]').map(e => e.cloneNode(false));
    exec('formatBlock', '<' + tag + '>');
    const after = selected('p,h1,h2,h3,h4,h5,h6,pre,blockquote').filter(e => !e.querySelector('p,h1,h2,h3,h4,h5,h6,pre'));
    if (before.length === after.length) after.forEach((e, i) => {
      if (e.dataset.p !== undefined) return;
      for (const a of ['data-p', 'data-nl', 'data-nf', 'data-nonum']) if (before[i].hasAttribute(a)) e.setAttribute(a, before[i].getAttribute(a));
      e.style.textAlign = before[i].style.textAlign;
    });
    changed();
  }
  const unnumber = p => { ['data-nl', 'data-nf', 'data-num'].forEach(a => p.removeAttribute(a)); p.dataset.nonum = ''; p.style.textIndent = ''; };
  editor.addEventListener('input', changed);
  document.addEventListener('selectionchange', updateState);

  // Klávesové skratky
  document.addEventListener('keydown', e => {
    if (!(e.ctrlKey || e.metaKey)) return;
    const k = e.key.toLowerCase();
    if (k === 's') { e.preventDefault(); nativeFile.save(e.shiftKey); }
    else if (k === 'h') { e.preventDefault(); findReplace(); }
    else if (k === 'p') { e.preventDefault(); window.print(); }
  });
  editor.addEventListener('keydown', e => {
    if (e.key === 'Backspace') { // na začiatku číslovaného odseku zruší číslo, ako vo Worde
      const s = getSelection(), p = s.isCollapsed && s.anchorNode && (s.anchorNode.nodeType === 1 ? s.anchorNode : s.anchorNode.parentElement).closest('[data-nl]');
      if (p) { const r = document.createRange(); r.setStart(p, 0); r.setEnd(s.anchorNode, s.anchorOffset); if (!r.toString() && !r.cloneContents().querySelector('img,.w-atom')) { e.preventDefault(); unnumber(p); changed(); return; } }
    }
    if (e.key === 'Tab') { e.preventDefault(); exec(e.shiftKey ? 'outdent' : 'indent'); }
  });

  // Text skopírovaný z iného dokumentu nesmie odkazovať na odseky tohto súboru
  let copied = null;
  for (const t of ['copy', 'cut']) editor.addEventListener(t, () => { copied = getSelection().toString().replace(/\s+/g, ''); });
  editor.addEventListener('paste', e => {
    const html = e.clipboardData.getData('text/html');
    if (!/\sdata-(p|r|x|i|t|b|y)=/.test(html) || copied === e.clipboardData.getData('text/plain').replace(/\s+/g, '')) return;
    e.preventDefault();
    const box = new DOMParser().parseFromString(sanitizeHtml(html.replace(/^[\s\S]*<!--StartFragment-->|<!--EndFragment-->[\s\S]*$/g, '')), 'text/html').body;
    box.querySelectorAll('.w-atom:not(img),.w-obj').forEach(n => n.replaceWith(n.textContent));
    box.querySelectorAll('*').forEach(n => { for (const a of [...n.attributes]) if (/^data-/.test(a.name)) n.removeAttribute(a.name); });
    exec('insertHTML', box.innerHTML);
  });

  // Nový / Otvoriť
  document.getElementById('new').onclick = () => {
    autosave.saveNow();
    location.href = 'writer.html';
  };
  document.getElementById('open').onchange = async e => {
    const f = e.target.files[0]; e.target.value = ''; if (!f) return;
    autosave.saveNow();
    try { const nd = await importFile(f, f.name); location.href = PAGE_FOR[nd.type] + '?id=' + nd.id; }
    catch (err) { alert(err.message); }
  };

  // Export
  function fullHtml() {
    return `<!doctype html><html><head><meta charset="utf-8"><title>${escapeHtml(doc.title)}</title>
<style>body{font-family:Calibri,Arial,sans-serif;font-size:11pt;line-height:1.5;max-width:800px;margin:40px auto}
table{border-collapse:collapse;width:100%}td,th{border:1px solid #999;padding:4px 8px}</style></head>
<body>${editor.innerHTML}</body></html>`;
  }
  /* kept = zmeny sa zapísali do pôvodného súboru; inak vznikol nový jednoduchý .docx */
  async function makeDocx() {
    const file = { name: safeName(doc.title) + '.docx', mimeType: MIME.docx };
    const pkg = doc.pkg && await Packages.get(doc.pkg).catch(() => null);
    if (pkg) {
      try { return { ...file, blob: await DocxKeep.save(pkg, editor.innerHTML, doc.title), kept: true, pkg }; }
      catch (err) { console.warn('Zápis do pôvodného dokumentu zlyhal:', err); }
    }
    return { ...file, blob: await Docx.fromHtml(editor.innerHTML, doc.title) };
  }
  document.getElementById('export').onchange = async e => {
    const v = e.target.value; e.target.value = '';
    const name = safeName(doc.title);
    try {
      if (v === 'docx') download(name + '.docx', (await makeDocx()).blob);
      else if (v === 'html') download(name + '.html', fullHtml(), 'text/html;charset=utf-8');
      else if (v === 'txt') download(name + '.txt', editor.innerText, 'text/plain;charset=utf-8');
      else if (v === 'pdf') window.print();
    } catch (err) { alert('Export zlyhal: ' + err.message); }
  };

  DriveUI.menu(document.getElementById('driveSlot'), doc, {
    statusEl: document.getElementById('status'),
    saves: [{ label: 'Uložiť na Drive (.docx)', make: () => { autosave.saveNow(); return makeDocx(); } }]
  });

  const nativeFile = NativeFile.attach(doc, autosave, document.getElementById('status'), {
    ext: 'docx', direct: ['docx'],
    async build(ext, original, disk) {
      const f = await makeDocx();
      const risks = !disk ? [] : f.kept ? (await Docx.risks(await disk.arrayBuffer())).filter(r => r === Docx.SIGNATURE) : await Docx.risks(await disk.arrayBuffer());
      return { blob: f.blob, risks };
    }
  });
  NativeFile.bindOpen(document.getElementById('open'));

  updateCount();
  editor.focus();
})();
