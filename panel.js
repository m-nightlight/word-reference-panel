/* The panel beside the text. It only reads the document; nothing is sent. The one thing it can store in the
   document is Word's own "start this add-in" setting, when "Open when I click a citation" is ticked. */
(function () {
  'use strict';
  const $ = id => document.getElementById(id);
  let DOC = { sources: [], cites: [] }, here = [], canJump = false, ready = false;
  const nth = {}; // which of a source's places was shown last

  /* ----- reading ----- */
  const FIELDS = 'items/code,items/result/text';
  async function readRange(ctx, range) { // → [{code, text}], from the fields or, failing that, the XML
    if (canJump) {
      const f = range.fields; f.load(FIELDS); await ctx.sync();
      const got = f.items.map(x => ({ code: x.code, text: x.result.text }));
      if (got.some(x => Cites.parseCode(x.code))) return got;
    }
    const x = range.getOoxml(); await ctx.sync();
    if (!x.value.includes('ZOTERO_ITEM')) return [];
    const got = Cites.fieldsFromXml(x.value);
    return got.map(g => Object.assign(g, { fromXml: true }));
  }
  async function readAll() {
    await Word.run(async ctx => {
      const got = await readRange(ctx, ctx.document.body);
      DOC = Cites.collect(got);
      DOC.jump = canJump && !got.some(g => g.fromXml);
    });
    drawAll();
  }
  async function readHere() {
    const fields = await Word.run(async ctx => {
      const ps = ctx.document.getSelection().paragraphs; ps.load('items'); await ctx.sync();
      const items = ps.items.slice(0, 20); // with much selected, the first paragraphs are enough
      if (!canJump) { const out = []; for (const p of items) out.push(...await readRange(ctx, p)); return out; }
      items.forEach(p => p.fields.load(FIELDS)); await ctx.sync();
      return items.flatMap(p => p.fields.items.map(x => ({ code: x.code, text: x.result.text })));
    });
    const cites = Cites.collect(fields).cites, known = new Map(DOC.sources.map(s => [s.key, s]));
    here = [...new Set(cites.flatMap(c => c.keys))];
    // a new source, or other numbers than before: Zotero has changed the document since it was read
    return here.some(k => !known.has(k)) || cites.some(c => c.nums.length === c.keys.length && c.nums.length &&
      c.keys.map(k => (known.get(k) || {}).number).sort((a, b) => a - b).join() !== [...c.nums].sort((a, b) => a - b).join());
  }

  // One reading at a time; what is asked for meanwhile is done once, after it
  let busy = false, next = null, timer;
  async function update(all) {
    if (busy) { next = next || all; if (next == null) next = false; return; }
    busy = true; $('refresh').disabled = true;
    try {
      if (all) await readAll();
      if (await readHere() && !all) { await readAll(); }
      drawHere(); say('');
    } catch (e) { say('Could not read the document: ' + (e.message || e)); }
    busy = false; $('refresh').disabled = false;
    if (next != null) { const n = next; next = null; update(n); }
  }

  /* ----- the citation under the cursor, and opening the panel for it -----
     With the shared runtime in manifest.xml this page keeps running when the panel is closed, and in documents where
     the option is on Word starts it, hidden, with the document. An older manifest.xml or Word has none of this. */
  let auto = false, shown = null, last = null, clicked = []; // shown: null until Word has said; last: the citation it was opened for
  async function underCursor() { // → the field code of the citation the cursor is in, or null
    if (!canJump) return null;
    return Word.run(async ctx => {
      const sel = ctx.document.getSelection(), fs = sel.paragraphs.getFirst().fields;
      sel.load('isEmpty'); fs.load(FIELDS); await ctx.sync();
      const cites = fs.items.filter(x => Cites.parseCode(x.code));
      if (!cites.length) return null;
      const at = cites.map(x => x.result.compareLocationWith(sel)); await ctx.sync();
      const i = at.findIndex((a, i) => a.value === 'Contains' || a.value === 'Equal' ||
        // at its very edge the cursor may as well be in the text beside it, unless the citation is too short to have a middle
        /^Contains(Start|End)$/.test(a.value) && (!sel.isEmpty || cites[i].result.text.trim().length < 2));
      return i < 0 ? null : cites[i].code;
    });
  }
  async function moved() {
    let code = null;
    try { code = await underCursor(); } catch (e) { /* the text changed meanwhile: the next move will tell */ }
    clicked = code ? Cites.parseCode(code).items.map(it => it.key) : [];
    const unsure = shown === null && auto; // started by Word or by the button? Showing a panel that is open does no harm
    if (shown !== false && !(unsure && code)) { last = code; return update(false); }
    if (!code) { last = null; return; }
    if (!auto || code === last) return; // closed by hand: stays closed until another citation, or this one again later
    last = code;
    try { await Office.addin.showAsTaskpane(); if (!shown || unsure) { shown = true; update(true); } } catch (e) { /* stays closed */ }
  }
  async function setUpAuto() {
    try {
      if (!canJump || !Office.context.requirements.isSetSupported('SharedRuntime', '1.1')) return;
      auto = await Office.addin.getStartupBehavior() === Office.StartupBehavior.load;
      await Office.addin.onVisibilityModeChanged(m => {
        const was = shown; shown = m.visibilityMode === Office.VisibilityMode.taskpane;
        if (shown && was === false) update(true);
      });
    } catch (e) { return; } // installed with an older manifest.xml
    $('auto').checked = auto; $('autobox').hidden = false;
  }
  $('auto').addEventListener('change', async () => {
    const on = $('auto').checked;
    try { await Office.addin.setStartupBehavior(on ? Office.StartupBehavior.load : Office.StartupBehavior.none); auto = on; shown = true; }
    catch (e) { $('auto').checked = auto; say('Could not save the choice: ' + (e.message || e)); }
  });

  /* ----- drawing: only textContent, as the text comes from the document ----- */
  const el = (tag, cls, text) => { const e = document.createElement(tag); if (cls) e.className = cls; if (text != null) e.textContent = text; return e; };
  function row(s, full) {
    const r = el('div', full && clicked.includes(s.key) ? 'src on' : 'src');
    const num = el('span', 'num', s.number != null ? '[' + s.number + ']' + (s.unsure ? '?' : '') : '•');
    if (s.unsure) num.title = 'Only cited together with others, so this number is a guess. A Zotero bibliography in the document settles it.';
    r.append(num);
    const b = el('div', 'body'); r.append(b);
    b.append(el('div', 'title', s.title || 'No details stored for this source'));
    const meta = el('div', 'meta'); meta.append(el('span', 'by', [Cites.authors(s.names), s.year].filter(Boolean).join(', ')));
    if (s.where) { if (full) meta.firstChild.append(s.year || s.names.length ? '. ' : '', el('i', '', s.where)); else r.title = s.where; }
    const acts = el('div', 'acts'), n = s.at.length;
    if (DOC.jump && n) {
      const go = el('button', 'link', n === 1 ? 'Show in text' : 'Show in text (' + n + ')');
      go.title = n === 1 ? 'Go to where it is cited' : 'Cited in ' + n + ' places: click again for the next';
      go.onclick = () => jump(s); acts.append(go);
    } else if (n) acts.append(el('span', 'by', 'Cited ' + (n === 1 ? 'once' : n + ' times')));
    const href = s.doi ? 'https://doi.org/' + encodeURI(s.doi) : s.url;
    if (href) { const a = el('a', 'link', s.doi ? 'DOI' : 'Web page'); a.href = href; a.target = '_blank'; a.rel = 'noopener noreferrer'; acts.append(a); }
    let abs = null;
    if (full && s.abstract) {
      abs = el('p', 'abs', s.abstract); abs.hidden = true;
      const t = el('button', 'link', 'Abstract'); t.setAttribute('aria-expanded', 'false');
      t.onclick = () => { abs.hidden = !abs.hidden; t.setAttribute('aria-expanded', String(!abs.hidden)); }; acts.append(t);
    }
    meta.append(acts); b.append(meta); if (abs) b.append(abs);
    return r;
  }
  function drawHere() {
    const by = new Map(DOC.sources.map(s => [s.key, s])), list = here.map(k => by.get(k)).filter(Boolean);
    const on = s => clicked.includes(s.key) ? 0 : 1; // the one clicked first
    list.sort((a, b) => on(a) - on(b) || (a.number || 1e9) - (b.number || 1e9));
    $('here').replaceChildren(...(list.length ? list.map(s => row(s, true)) : [el('p', 'empty', 'No references in this paragraph.')]));
  }
  function drawAll() {
    const q = $('q').value.toLowerCase().split(/\s+/).filter(Boolean);
    const list = DOC.sources.filter(s => { const t = [s.number != null ? '[' + s.number + ']' : '', s.title, s.names.join(' '), s.year, s.where].join(' ').toLowerCase(); return q.every(w => /^\d{1,3}$/.test(w) ? String(s.number) === w : t.includes(w)); });
    $('count').textContent = DOC.sources.length ? (q.length ? list.length + ' of ' : '') + DOC.sources.length : '';
    $('all').replaceChildren(...(list.length ? list.map(s => row(s, false)) : [el('p', 'empty', DOC.sources.length ? 'Nothing matches.' : 'No Zotero citations found in this document.')]));
    $('help').hidden = DOC.sources.length > 0;
  }
  const say = t => { $('msg').textContent = t; $('msg').hidden = !t; };

  /* ----- going to a citation ----- */
  async function jump(s) {
    try {
      const moved = await Word.run(async ctx => {
        const f = ctx.document.body.fields; f.load('items/code'); await ctx.sync();
        // counted anew, as the text may have changed since it was read
        const at = f.items.map((x, i) => [i, Cites.parseCode(x.code)]).filter(([, c]) => c && c.items.some(it => it.key === s.key)).map(([i]) => i);
        if (!at.length) return true;
        nth[s.key] = nth[s.key] == null ? 0 : (nth[s.key] + 1) % at.length;
        f.items[Math.min(at[nth[s.key]], f.items.length - 1)].result.select(); await ctx.sync();
        return at.length !== s.at.length;
      });
      if (moved) update(true);
    } catch (e) { say('Could not go there: ' + (e.message || e)); }
  }

  /* ----- start ----- */
  $('q').addEventListener('input', drawAll);
  $('refresh').addEventListener('click', () => ready && update(true));
  if (typeof Office === 'undefined') { say('This page is the panel of a Word add-in. Open it from Word.'); return; }
  Office.onReady(info => {
    if (info.host !== Office.HostType.Word) { say('This page is the panel of a Word add-in. Open it from Word.'); return; }
    canJump = Office.context.requirements.isSetSupported('WordApi', '1.4');
    ready = true;
    Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, () => { clearTimeout(timer); timer = setTimeout(moved, 250); });
    setUpAuto(); update(true);
  });
})();
