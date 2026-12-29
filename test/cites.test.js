const test = require('node:test'), assert = require('node:assert'), C = require('../cites.js');
const item = (id, extra) => ({ id, uris: ['http://zotero.org/users/1/items/K' + id], itemData: Object.assign({ title: 'Title ' + id, author: [{ family: 'Lee', given: 'A' }, { family: 'Berg', given: 'B' }], issued: { 'date-parts': [['2019', 3]] } }, extra) });
const cite = (text, ...ids) => ({ text, code: ' ADDIN ZOTERO_ITEM CSL_CITATION ' + JSON.stringify({ properties: { plainCitation: text }, citationItems: ids.map(i => item(i)) }) + ' ' });
const nums = r => Object.fromEntries(r.sources.map(s => [s.title.slice(6), s.number]));

test('numbers as styles show them', () => {
  for (const [t, want] of [['[1]', [1]], ['[1], [3]–[5]', [1, 3, 4, 5]], ['[1]-[3]', [1, 2, 3]], ['[1,3-4]', [1, 3, 4]], ['[2, p. 14]', [2]], ['[2, p. 14], [7]', [2, 7]],
    ['1,3–5', [1, 3, 4, 5]], ['(4, 6)', [4, 6]], ['(Lee, 2019)', []], ['(2019)', []], ['Lee [sic]', []], ['', []]]) assert.deepEqual(C.numbers(t), want, t);
});
test('a source and its details', () => {
  const c = C.parseCode('ADDIN ZOTERO_ITEM CSL_CITATION ' + JSON.stringify({ citationItems: [item(1, { title: 'Heat in <i>homes</i>', DOI: 'https://doi.org/10.1/AB' }), { id: 9 }] }));
  assert.equal(c.items[0].title, 'Heat in homes'); assert.equal(c.items[0].doi, '10.1/AB'); assert.equal(c.items[0].year, '2019');
  assert.equal(C.authors(c.items[0].names), 'Lee & Berg'); assert.equal(c.items[1].title, '');
  for (const x of ['', 'PAGE', 'ADDIN ZOTERO_BIBL {} CSL_BIBLIOGRAPHY', 'ADDIN ZOTERO_ITEM CSL_CITATION {broken']) assert.equal(C.parseCode(x), null);
});
test('numbers go to the right source, whatever order Zotero stored', () => {
  // [1], [2] stored as b, a; a is [1] on its own elsewhere
  assert.deepEqual(nums(C.collect([cite('[1], [2]', 'b', 'a'), cite('[1]', 'a')])), { a: 1, b: 2 });
  assert.deepEqual(nums(C.collect([cite('[1]–[3]', 'x', 'y', 'z'), cite('[2], [3]', 'z', 'x')])), { y: 1, x: 2, z: 3 });
});
test('the bibliography settles a group cited nowhere else; without it the number is marked', () => {
  const group = cite('[1]–[3]', 'xxxx', 'yyyy', 'zzzz'), bib = { code: ' ADDIN ZOTERO_BIBL {} CSL_BIBLIOGRAPHY ', text: '[1]\tA. Lee, “Title zzzz,” 2019.\r[2]\tA. Lee, “Title yyyy,” 2019.\r[3]\tA. Lee, “Title xxxx,” 2019.' };
  const r = C.collect([group, bib]);
  assert.deepEqual(nums(r), { zzzz: 1, yyyy: 2, xxxx: 3 }); assert.ok(!r.sources.some(s => s.unsure));
  assert.ok(C.collect([group]).sources.every(s => s.unsure));
});
test('places are counted, other fields skipped, author-year has no numbers', () => {
  const r = C.collect([{ code: 'PAGE', text: '3' }, cite('[1]', 'a'), cite('[2]', 'b'), cite('[1]', 'a')]);
  assert.deepEqual(r.sources.map(s => [s.number, s.at]), [[1, [1, 3]], [2, [2]]]);
  assert.equal(C.collect([cite('(Lee and Berg, 2019)', 'a')]).sources[0].number, null);
});

test('margin notes: title once, then a short reminder; nothing to say gives an empty note', () => {
  const s = (key, number, names, title, extra) => Object.assign({ key, number, names, title, year: '2020' }, extra);
  const src = [s('a', 1, ['Lee'], 'One'), s('b', 2, ['Lee', 'Berg'], 'Two'), s('c', 3, ['Lee', 'Berg', 'Ek'], 'A long title '.repeat(12), { unsure: true })];
  const [p, q, r] = C.marginNotes([['b', 'a', 'b'], ['c', 'a', 'b'], []], src);
  assert.equal(p, '[1] Lee 2020. One\n[2] Lee & Berg 2020. Two');
  assert.match(q, /^\[3\]\? Lee et al\. 2020\. A long .{60,80}…\nAbove: \[1\] Lee 2020; \[2\] Lee & Berg 2020$/);
  assert.equal(r, '');
  assert.deepEqual(C.marginNotes([['x'], ['x']], [s('x', null, ['Lee'], 'One')]), ['Lee 2020. One', '']);
});
