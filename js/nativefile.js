/* Yankee Office – ukladanie priamo do súborov v počítači.
   Funguje, keď stránku spustil spúšťač YankeeOS (lokálny server s adresami /__native, /__file…).
   Inde (web, file://) sa nič nemení a Ctrl+S ukladá do prehliadača ako doteraz. */
const NativeFile = (() => {
  let caps = null, leaving = false;
  const ready = location.protocol === 'http:' && location.hostname === 'localhost'
    ? fetch('__native', { cache: 'no-store' }).then(r => r.ok ? r.json() : null).then(c => (caps = c)).catch(() => null)
    : Promise.resolve(null);
  const extOf = name => (name.match(/\.([^.]+)$/) || [, ''])[1].toLowerCase();
  const post = (url, body, headers = {}) => fetch(url, { method: 'POST', body, cache: 'no-store', headers: { 'X-Yankee-Office': '1', ...headers } });
  const infoOf = r => JSON.parse(decodeURIComponent(r.headers.get('X-File-Info')));

  /* Dokument zo súboru: rovnaký súbor sa otvorí v tom istom dokumente, aby sa nemnožili kópie */
  async function openResponse(r) {
    if (r.status === 204) return;
    if (!r.ok) throw new Error('Súbor sa nepodarilo načítať.');
    const info = infoOf(r), blob = await r.blob();
    const old = Store.list().find(d => d.file && d.file.handle === info.handle);
    const stale = old && old.type === 'writer' && !old.pkg && !old.dirty; // načítané staršou verziou, bez formátovania
    if (old && old.file.rev === info.rev && !stale) { location.href = PAGE_FOR[old.type] + '?id=' + old.id; return; }
    const fresh = await importFile(blob, info.name);
    if (old) {
      if (old.dirty) {
        // Súbor zmenil iný program a my máme vlastné neuložené úpravy: ponecháme obe verzie
        old.title += ' (neuložené úpravy)'; delete old.file; delete old.dirty;
        Store.save(old); leaving = true;
        alert('Súbor medzitým zmenil iný program. Otvára sa jeho nová verzia a vaše neuložené úpravy zostali v prehľade ako „' + old.title + '“.');
      } else {
        (old.content?.sheets || []).forEach(s => { const n = fresh.content?.sheets?.find(x => x.name === s.name); if (n && s.charts?.length) n.charts = s.charts; });
        Store.remove(old.id);
      }
    }
    fresh.file = info;
    if (Store.save(fresh)) location.href = PAGE_FOR[fresh.type] + '?id=' + fresh.id;
  }

  /* Tlačidlo „Otvoriť" použije systémové okno, aby sa dalo ukladať späť do súboru */
  function bindOpen(input) {
    let busy = false;
    input.addEventListener('click', async e => {
      if (!caps || !caps.dialogs) return;
      e.preventDefault();
      if (busy) return;
      busy = true;
      try { await openResponse(await post('__dialog/open', '')); }
      catch (err) { alert(err.message); }
      busy = false;
    });
  }

  function choose(title, body, buttons) {
    return new Promise(resolve => {
      const d = DriveUI.dialog(title, body, buttons.map(b => ({ label: b.label, primary: b.primary, onClick: dlg => { resolve(b.value); dlg.close(); } })));
      d.addEventListener('close', () => resolve(null));
    });
  }

  /* opts.ext       prípona pre „Uložiť ako"
     opts.direct    prípony, do ktorých vieme zapísať späť
     opts.build(ext, original, disk) -> { blob, risks: [čo by sa stratilo], note }
                    (original = súbor na disku, z ktorého dokument vznikol, alebo null; disk = súbor, ktorý sa prepíše)
     opts.saved()   po úspešnom uložení */
  function attach(doc, autosave, statusEl, opts) {
    let busy = false;
    const label = () => {
      if (!doc.file) return;
      statusEl.textContent = doc.dirty ? '● Neuložené v súbore ' + doc.file.name : 'Uložené v súbore ' + doc.file.name;
      statusEl.title = doc.file.path;
    };
    autosave.onChange = () => { if (doc.file) doc.dirty = true; };
    autosave.onSaved = label;

    async function original() {
      if (!doc.file) return null;
      const r = await fetch('__file/' + doc.file.handle, { cache: 'no-store' });
      if (!r.ok) return null;
      return { info: infoOf(r), blob: await r.blob() };
    }

    async function store(r, gen, out) {
      doc.file = await r.json();
      doc.dirty = autosave.generation() !== gen;
      if (!doc.dirty) delete doc.dirty;
      if (opts.saved) opts.saved(out);
      autosave.saveNow();
      toast('Uložené: ' + doc.file.path + (out.note ? '\n' + out.note : ''), out.note ? 7000 : 3500);
    }

    async function saveAs(disk) {
      if (!caps.dialogs) throw new Error('Chýba knižnica GTK (sudo apt install python3-gi gir1.2-gtk-3.0). Zatiaľ použite „Stiahnuť ako…“.');
      const gen = autosave.generation();
      const same = disk && disk.info.rev === doc.file.rev && extOf(disk.info.name) === opts.ext;
      const out = await opts.build(opts.ext, same ? disk.blob : null);
      const r = await post('__saveas', out.blob, {
        'X-File-Name': encodeURIComponent(safeName(doc.title)), 'X-File-Ext': opts.ext, ...(doc.file ? { 'X-Near': doc.file.handle } : {})
      });
      if (r.status === 204) return;
      if (!r.ok) throw new Error(problem(r.status));
      await store(r, gen, out);
    }

    const problem = s => ({
      403: 'Súbor je iba na čítanie alebo naň nemáte práva. Použite „Uložiť ako…“.',
      404: 'Súbor alebo jeho priečinok už neexistuje.',
      413: 'Dokument je príliš veľký.',
      507: 'Na disku nie je dosť miesta.'
    })[s] || 'Súbor sa nepodarilo uložiť (chyba ' + s + ').';

    async function save(as) {
      if (!caps) { autosave.saveNow(); return; }
      if (busy) return;
      busy = true;
      try {
        autosave.saveNow();
        const disk = await original();
        if (as || !doc.file) return await saveAs(disk);
        const ext = extOf(doc.file.name);
        if (!opts.direct.includes(ext)) {
          toast(`Do formátu .${ext} sa ukladať nedá, uložte dokument ako .${opts.ext}.`, 6000);
          return await saveAs(null);
        }
        if (!disk) {
          toast('Pôvodný súbor sa nenašiel. Vyberte, kam dokument uložiť.', 6000);
          return await saveAs(null);
        }
        if (disk.info.rev !== doc.file.rev) {
          const v = await choose('Súbor zmenil iný program', `<p><b>${escapeHtml(doc.file.name)}</b> sa od otvorenia zmenil mimo tohto okna. Ak ho prepíšete, zmeny z druhého programu z neho zmiznú (zostanú v zálohe).</p>`, [
            { label: 'Prepísať', value: 'over' }, { label: 'Uložiť ako nový súbor', value: 'as', primary: true }]);
          if (v === 'as') return await saveAs(null);
          if (v !== 'over') return;
          return await write(disk, null, ext);
        }
        await write(disk, disk.blob, ext);
      } catch (err) { alert('Uloženie zlyhalo: ' + err.message); }
      finally { busy = false; label(); }
    }

    async function write(disk, base, ext) {
      const gen = autosave.generation();
      const out = await opts.build(ext, base, disk.blob);
      if (out.risks && out.risks.length) {
        const v = await choose('Časť súboru by sa stratila', `<p>Pri uložení do pôvodného súboru <b>${escapeHtml(doc.file.name)}</b> sa neprenesie:</p>
          <ul>${out.risks.map(x => `<li>${escapeHtml(x)}</li>`).join('')}</ul>
          <p>Odporúčame uložiť nový súbor a pôvodný nechať tak. Ak ho prepíšete, pôvodná verzia zostane v zálohe.</p>`, [
          { label: 'Prepísať pôvodný', value: 'over' }, { label: 'Uložiť ako nový súbor', value: 'as', primary: true }]);
        if (v === 'as') return saveAs(disk);
        if (v !== 'over') return;
      }
      const r = await post('__file/' + doc.file.handle, out.blob, { 'X-Base-Rev': disk.info.rev });
      if (r.status === 409) throw new Error('Súbor práve zmenil iný program. Skúste uložiť znova.');
      if (!r.ok) throw new Error(problem(r.status));
      await store(r, gen, out);
    }

    ready.then(c => {
      if (!c) return;
      const at = document.getElementById('new');
      for (const [text, title, as] of [['Uložiť', 'Uložiť do súboru (Ctrl+S)', false], ['Uložiť ako…', 'Uložiť ako nový súbor (Ctrl+Shift+S)', true]]) {
        const b = document.createElement('button');
        b.className = 'tb-btn'; b.id = as ? 'saveAs' : 'save'; b.textContent = text; b.title = title;
        b.onclick = () => save(as);
        at.before(b);
      }
      label();
    });
    window.addEventListener('beforeunload', e => { if (caps && doc.file && doc.dirty && !leaving) e.preventDefault(); });
    return { save };
  }

  return { ready, attach, bindOpen, openResponse };
})();
