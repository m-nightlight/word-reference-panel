/* Reads Zotero's citations from Word's field codes. No Word or network calls in here, so it can be tested alone.
   A Zotero citation is a field whose code is: ADDIN ZOTERO_ITEM CSL_CITATION {json}
   with, for each source, citationItems[].itemData = title, author, issued, DOI, abstract … */
(function (root) {
  'use strict';
  const plain = s => String(s == null ? '' : s).replace(/<[^>]+>/g, '').replace(/\s+/g, ' ').trim();

  // The sources of one citation, or null when the field is something else
  function parseCode(code) {
    code = String(code || '');
    if (!code.includes('ZOTERO_ITEM')) return null;
    const a = code.indexOf('{'), b = code.lastIndexOf('}');
    if (a < 0 || b < a) return null;
    let j;
    try { j = JSON.parse(code.slice(a, b + 1)); } catch (e) {
      try { j = JSON.parse(code.slice(a, b + 1).replace(/[\u0000-\u001f]/g, ' ')); } catch (e2) { return null; }
    }
    const items = (Array.isArray(j.citationItems) ? j.citationItems : []).filter(Boolean).map(source);
    return items.length ? { items, plain: plain(j.properties && j.properties.plainCitation) } : null;
  }

  function source(ci) {
    const d = ci.itemData || {}, uri = [].concat(ci.uris || ci.uri || [])[0] || '';
    const people = [d.author, d.editor, d['container-author']].find(x => Array.isArray(x) && x.length) || [];
    const names = people.map(p => plain(p.family ? [p['non-dropping-particle'], p.family].filter(Boolean).join(' ') : p.literal || p.given)).filter(Boolean);
    const when = d.issued || {}, parts = when['date-parts'] && when['date-parts'][0];
    const year = parts && parts[0] ? String(parts[0]) : (String(when.raw || when.literal || '').match(/\d{4}/) || [''])[0];
    const doi = plain(d.DOI).replace(/^https?:\/\/(dx\.)?doi\.org\//i, '');
    const title = plain(d.title);
    return { key: uri || (doi && 'doi:' + doi.toLowerCase()) || 'id:' + (ci.id || title), title, names, year, doi,
      where: plain(d['container-title'] || d.publisher), abstract: plain(d.abstract),
      url: /^https?:\/\//i.test(d.URL || '') ? d.URL : '' };
  }
  const authors = n => n.length > 3 ? n[0] + ' et al.' : n.length > 1 ? n.slice(0, -1).join(', ') + ' & ' + n[n.length - 1] : n[0] || '';

  // The numbers a citation shows: "[1], [3]–[5]" → [1,3,4,5]; "[2, p. 14]" → [2]; "(Lee, 2019)" → []
  function numbers(text) {
    text = String(text || '').trim();
    const list = s => {
      const out = [];
      for (const part of s.split(/[,;]/)) {
        const m = part.trim().match(/^(\d{1,4})(?:\s*[-–—]\s*(\d{1,4}))?$/);
        if (!m) return null;
        const a = +m[1], b = +(m[2] || m[1]);
        if (b < a || b - a > 200) return null;
        for (let i = a; i <= b; i++) out.push(i);
      }
      return out;
    };
    const uniq = a => [...new Set(a)];
    if (!/[[(]/.test(text)) return uniq(list(text) || []);            // superscript styles: 1,3–5
    if (/^\(/.test(text)) return uniq(list(text.replace(/[()]/g, '')) || []).filter(n => n < 1000); // (1,3) but not (2019)
    const out = [], re = /\[([^\]]*)\]/g;
    let m, end = 0, last = null;
    while ((m = re.exec(text))) {
      const got = list(m[1]) || (m[1].match(/^\s*(\d{1,4})\b(?=\s*[,:])/) ? [+m[1].match(/\d+/)[0]] : []);
      if (!got.length) { last = null; end = re.lastIndex; continue; }
      if (last != null && /^\s*[-–—]\s*$/.test(text.slice(end, m.index)) && got[0] > last && got[0] - last <= 200)
        for (let i = last + 1; i < got[0]; i++) out.push(i);
      out.push(...got); last = got[got.length - 1]; end = re.lastIndex;
    }
    return uniq(out);
  }

  /* All sources of the document from its citations, in order: [{code, text}] → {sources, cites}.
     A citation of one source says its number outright. In "[3]–[5]" the order Zotero stored need not be the
     order shown, so what is known from other citations is taken away first, then the
     bibliography is asked; only what is left goes by order, and is marked unsure. */
  function collect(fields) {
    const by = new Map(), cites = [];
    fields.forEach((f, index) => {
      const c = parseCode(f.code);
      if (!c) return;
      const shown = plain(f.text) || c.plain, keys = [];
      c.items.forEach(it => {
        if (!by.has(it.key)) by.set(it.key, Object.assign({ number: null, at: [] }, it));
        const s = by.get(it.key);
        if (!s.title && it.title) Object.assign(s, it);
        if (!keys.includes(it.key)) { keys.push(it.key); s.at.push(index); }
      });
      cites.push({ index, shown, keys, nums: numbers(shown) });
    });
    const taken = new Set(), set = (k, n) => { by.get(k).number = n; taken.add(n); };
    const left = c => [c.keys.filter(k => by.get(k).number == null), c.nums.filter(n => !taken.has(n))];
    const certain = () => {
      for (let again = true; again;) {
        again = false;
        for (const c of cites) {
          if (c.nums.length !== c.keys.length) continue;
          const [k, n] = left(c);
          if (k.length === 1 && n.length === 1) { set(k[0], n[0]); again = true; continue; }
          // [1]–[3] = x, y, z and [2], [3] = z, x: then y is 1
          for (const d of cites) {
            if (d === c || d.nums.length !== d.keys.length) continue;
            const [k2, n2] = left(d), kr = k.filter(x => !k2.includes(x)), nr = n.filter(x => !n2.includes(x));
            if (k2.length && kr.length === 1 && nr.length === 1 && k2.every(x => k.includes(x)) && n2.every(x => n.includes(x))) { set(kr[0], nr[0]); again = true; break; }
          }
        }
      }
    };
    certain();
    const letters = s => plain(s).toLowerCase().replace(/[^\p{L}\p{N}]+/gu, '');
    const bib = fields.filter(f => String(f.code || '').includes('ZOTERO_BIBL')).flatMap(f => String(f.text || '').split(/(?=\[\d{1,4}\])/))
      .map(e => [+(e.match(/^\[(\d{1,4})\]/) || [])[1], letters(e)]).filter(([n]) => n);
    if (bib.length) {
      for (const c of cites) for (const k of left(c)[0]) {
        const t = letters(by.get(k).title), hit = t.length > 5 ? bib.filter(([n, e]) => c.nums.includes(n) && !taken.has(n) && e.includes(t)) : [];
        if (hit.length === 1) set(k, hit[0][0]);
      }
      certain();
    }
    for (const c of cites) {
      if (c.nums.length !== c.keys.length) continue;
      const [k, n] = left(c);
      if (k.length && k.length === n.length) {
        n.sort((a, b) => a - b);
        k.forEach((x, i) => { set(x, n[i]); by.get(x).unsure = true; });
        certain();
      }
    }
    const sources = [...by.values()];
    sources.sort((a, b) => (a.number == null) - (b.number == null) || (a.number || 0) - (b.number || 0) || a.at[0] - b.at[0]);
    return { sources, cites };
  }

  // For Word versions that do not give the field codes: the same list from the document's XML
  function fieldsFromXml(xml) {
    const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
    const doc = new DOMParser().parseFromString(xml, 'application/xml'), out = [], open = [];
    const val = (el, n) => el.getAttributeNS(W, n) || el.getAttribute('w:' + n) || '';
    const walk = el => {
      for (const n of el.children) {
        if (n.namespaceURI !== W) { walk(n); continue; }
        const t = n.localName, top = open[open.length - 1];
        if (t === 'fldChar') {
          const k = val(n, 'fldCharType');
          if (k === 'begin') { const f = { code: '', text: '', result: false }; open.push(f); out.push(f); }
          else if (k === 'separate' && top) top.result = true;
          else if (k === 'end') open.pop();
        } else if (t === 'fldSimple') {
          const f = { code: val(n, 'instr'), text: '', result: true };
          out.push(f); open.push(f); walk(n); open.pop();
        } else if (t === 'instrText') { if (top && !top.result) top.code += n.textContent; }
        else if (t === 't') { if (top && top.result) top.text += n.textContent; }
        else if (t !== 'del') walk(n);
      }
    };
    const body = doc.getElementsByTagNameNS(W, 'body')[0];
    if (body) walk(body);
    return out.map(f => ({ code: f.code, text: f.text }));
  }

  // Comments for the margin of a printout: one text per paragraph (its source keys, in order), as short as it can be.
  // A source is given with its title the first time; later its number and author are enough, together on one line.
  function marginNotes(paragraphs, sources) {
    const by = new Map(sources.map(s => [s.key, s])), seen = new Set();
    const cut = t => t.length <= 90 ? t : t.slice(0, 90).replace(/[\s,;:.–-]+\S*$/, '') + '…';
    const label = s => [s.number != null ? '[' + s.number + ']' + (s.unsure ? '?' : '') : '', s.names.length > 2 ? s.names[0] + ' et al.' : s.names.join(' & '), s.year].filter(Boolean).join(' ');
    return paragraphs.map(keys => {
      const list = [...new Set(keys)].map(k => by.get(k)).filter(Boolean).sort((a, b) => (a.number || 1e9) - (b.number || 1e9));
      const first = list.filter(s => !seen.has(s.key)), again = list.filter(s => seen.has(s.key) && s.number != null); // (Lee, 2019) needs no reminder
      first.forEach(s => seen.add(s.key));
      const lines = first.map(s => [label(s), cut(s.title)].filter(Boolean).join('. ').replace(/\.\. /, '. '));
      if (again.length) lines.push('Above: ' + again.map(label).join('; '));
      return lines.join('\n');
    });
  }

  const api = { parseCode, marginNotes, numbers, collect, authors, fieldsFromXml };
  if (typeof module !== 'undefined') module.exports = api; else root.Cites = api;
})(this);
