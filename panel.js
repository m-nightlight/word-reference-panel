/* The panel beside the text. It only reads the document, and nothing is sent. The one thing that
   changes it is "Print…", which adds comments after a question, and can remove them. */
(function () {
  'use strict';
  const $ = id => document.getElementById(id);
  let DOC = { sources: [], cites: [] }, here = [], clicked = [], canJump = false, ready = false;
  const tried = new Set(); // paragraphs the whole document was read again for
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
  // The references of the paragraph and which of them the cursor is in, in as few round trips to Word as possible
  async function readHere() {
    let at = null;
    const fields = await Word.run(async ctx => {
      const sel = ctx.document.getSelection(), ps = sel.paragraphs; ps.load('items');
      if (!canJump) {
        await ctx.sync();
        const out = []; for (const p of ps.items.slice(0, 20)) out.push(...await readRange(ctx, p)); return out;
      }
      const first = ps.getFirst().fields; first.load(FIELDS); sel.load('isEmpty'); await ctx.sync();
      const more = ps.items.slice(1, 20); more.forEach(p => p.fields.load(FIELDS)); // with much selected, the first paragraphs are enough
      const cites = more.length ? [] : first.items.filter(x => Cites.parseCode(x.code));
      const where = cites.map(x => x.result.compareLocationWith(sel));
      if (more.length || cites.length) await ctx.sync();
      const i = where.findIndex((w, i) => w.value === 'Contains' || w.value === 'Equal' ||
        // at its very edge the cursor may as well be in the text beside it, unless the citation is too short to have a middle
        /^Contains(Start|End)$/.test(w.value) && (!sel.isEmpty || cites[i].result.text.trim().length < 2));
      if (i >= 0) at = cites[i].code;
      return [...first.items, ...more.flatMap(p => p.fields.items)].map(x => ({ code: x.code, text: x.result.text }));
    });
    const cites = Cites.collect(fields).cites, known = new Map(DOC.sources.map(s => [s.key, s]));
    here = [...new Set(cites.flatMap(c => c.keys))];
    clicked = at ? Cites.parseCode(at).items.map(it => it.key) : [];
    // a new source, or other numbers than before: Zotero has changed the document since it was read
    const stale = here.some(k => !known.has(k)) || cites.some(c => c.nums.length === c.keys.length && c.nums.length &&
      c.keys.map(k => (known.get(k) || {}).number).sort((a, b) => a - b).join() !== [...c.nums].sort((a, b) => a - b).join());
    // a paragraph that still differs after the whole document was read is not worth reading it all for again
    const sign = stale ? JSON.stringify(cites.map(c => [c.keys, c.nums])) : '', again = stale && !tried.has(sign);
    if (stale) tried.add(sign);
    return again;
  }

  // One reading at a time; what is asked for meanwhile is done once, after it
  let busy = false, next = null, timer;
  async function update(all) {
    if (busy) { next = next || all; if (next == null) next = false; return; }
    busy = true; $('refresh').disabled = true;
    try {
      if (all) await readAll();
      const stale = await readHere();
      if (stale && !all) { drawHere(); await readAll(); }
      drawHere(); say('');
    } catch (e) { say('Could not read the document: ' + (e.message || e)); }
    busy = false; $('refresh').disabled = false;
    if (next != null) { const n = next; next = null; update(n); }
  }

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
    $('print').hidden = !(DOC.jump && DOC.sources.length);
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

  /* ----- comments in the margin, for a printout ----- */
  const MARK = '\u2063\u2060\u2063'; // invisible, first in each of our comments, so that only those are removed
  const ours = new Set(); // their ids too, in case Word drops the mark
  async function ourComments(ctx) {
    const cs = ctx.document.body.getComments(); cs.load('items/id,items/content'); await ctx.sync();
    return cs.items.filter(c => ours.has(c.id) || String(c.content).startsWith(MARK));
  }
  async function planNotes(ctx) { // → [{field, text}]: a paragraph's references together, at its first citation
    const fs = ctx.document.body.fields; fs.load(FIELDS); await ctx.sync();
    const all = fs.items.map(x => ({ code: x.code, text: x.result.text })), got = Cites.collect(all);
    const next = got.cites.slice(1).map((c, i) => fs.items[got.cites[i].index].result.paragraphs.getFirst().getRange('Whole').compareLocationWith(fs.items[c.index].result));
    await ctx.sync();
    const groups = [];
    got.cites.forEach((c, i) => {
      if (i && /^(Contains|Equal)/.test(next[i - 1].value)) groups[groups.length - 1].keys.push(...c.keys);
      else groups.push({ field: fs.items[c.index], keys: [...c.keys] });
    });
    const texts = Cites.marginNotes(groups.map(g => g.keys), got.sources);
    return groups.map((g, i) => ({ field: g.field, text: texts[i] })).filter(g => g.text);
  }
  // Word is asked one thing at a time: what the cursor does meanwhile waits
  async function alone(fn) {
    while (busy) await new Promise(r => setTimeout(r, 50));
    busy = true; $('refresh').disabled = $('print').disabled = true;
    try { await fn(); } catch (e) { show(['That did not work: ' + (e.message || e)], [['Close', hide]]); }
    busy = false; $('refresh').disabled = $('print').disabled = false;
    if (next != null) { const n = next; next = null; update(n); }
  }
  const hide = () => { $('margin').hidden = true; };
  function show(lines, buttons) {
    const acts = el('div', 'acts');
    buttons.forEach(([label, fn, main]) => { const b = el('button', main ? 'main' : 'link', label); b.onclick = fn; acts.append(b); });
    $('margin').replaceChildren(...lines.map(l => el('p', '', l)), acts); $('margin').hidden = false;
  }
  const many = n => n + (n === 1 ? ' comment' : ' comments');
  const ask = () => alone(async () => {
    show(['Reading the document…'], []);
    const [n, old] = await Word.run(async ctx => [(await planNotes(ctx)).length, (await ourComments(ctx)).length]);
    const name = decodeURIComponent(String(Office.context.document.url || '').split(/[\\/]/).pop().replace(/%(?![0-9a-f]{2})/gi, '%25'));
    show([n ? 'Puts the references as comments in the margin, one per paragraph, so that they are printed beside the text.' : 'There are no citations to comment on.',
      ...(n ? ['Do this in a copy of the document. This one is ' + (name ? '“' + name + '”' : 'not saved yet') + '.'] : [])],
      [...(n ? [[old ? 'Update ' + many(n) : 'Add ' + many(n), add, true]] : []), ...(old ? [['Remove ' + many(old), remove]] : []), ['Cancel', hide]]);
  });
  const add = () => alone(async () => {
    show(['Adding the comments…'], []);
    let done = 0, total = 0;
    try {
      await Word.run(async ctx => {
        const plan = await planNotes(ctx); total = plan.length;
        (await ourComments(ctx)).forEach(c => c.delete()); await ctx.sync(); ours.clear();
        for (let i = 0; i < plan.length; i += 25) { // some at a time, as Word has a limit on how much it takes at once
          const made = plan.slice(i, i + 25).map(g => { const c = g.field.result.insertComment(MARK + g.text); c.load('id'); return c; });
          await ctx.sync(); made.forEach(c => ours.add(c.id)); done += made.length;
        }
      });
    } catch (e) {
      return show(['Stopped before all ' + many(total) + ' were in: ' + (e.message || e)], [['Remove them', remove], ['Close', hide]]);
    }
    show(['Added ' + many(done) + '. Now choose File → Print.', 'If they are missing in the preview, choose to print the document with markup.'], [['Remove them', remove], ['Close', hide]]);
  });
  const remove = () => alone(async () => {
    const n = await Word.run(async ctx => { const cs = await ourComments(ctx); cs.forEach(c => c.delete()); await ctx.sync(); return cs.length; });
    ours.clear(); show(['Removed ' + many(n) + '. Other comments are untouched.'], [['Close', hide]]);
  });

  /* ----- start ----- */
  $('print').addEventListener('click', ask);
  $('q').addEventListener('input', drawAll);
  $('refresh').addEventListener('click', () => { if (ready) { tried.clear(); update(true); } });
  if (typeof Office === 'undefined') { say('This page is the panel of a Word add-in. Open it from Word.'); return; }
  Office.onReady(info => {
    if (info.host !== Office.HostType.Word) { say('This page is the panel of a Word add-in. Open it from Word.'); return; }
    canJump = Office.context.requirements.isSetSupported('WordApi', '1.4');
    ready = true;
    Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, () => { clearTimeout(timer); timer = setTimeout(() => update(false), 80); });
    update(true);
  });
})();
