// node --test scripts/test_dj_music.mjs   the pure half of assets/dj-music.js
import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { fold, readArtist, pickArtists, freshness, ago, mins } from '../assets/dj-music.js';
const NOW = Date.parse('2026-12-30T12:00:00Z');
const A = (n, o = {}) => readArtist({ n, s: [{ d: '2027-01-15', v: 'Pacha' }], ...o }, NOW);
const F = { q: '', genre: '', venue: '', sort: 'buzz', follow: false, songs: true };
test('search folds accents and dashes, and nothing hides a name you typed', () => {
  const l = [A('Âme', { ok: true, cnt: 7, top: 9 }), A('DāM‐FunK'), A('Jackie Hollander')], q = (s) => pickArtists(l, { ...F, q: s }).rows.map((a) => a.name);
  assert.deepEqual(q('ame'), ['Âme']); assert.deepEqual(q('dam-funk'), ['DāM‐FunK']); assert.deepEqual(q('hollander'), ['Jackie Hollander']); assert.deepEqual(q('hollandar'), []);
});
test('the folding is the dashboard’s and the crate’s', () => {
  const body = (f) => fs.readFileSync(new URL('../' + f, import.meta.url), 'utf8').match(/(?:searchFold|fold)\s*=\s*\(?s\)?\s*=>([\s\S]*?);\r?\n/)[1].replace(/\s/g, '');
  assert.equal(body('assets/dj-music.js'), body('dashboard.html')); assert.equal(body('assets/dj-music.js'), body('dj.html'));
});
test('“with songs only” says how many it hides', () => { const r = pickArtists([A('a', { ok: true, cnt: 3 }), A('b'), A('c', { ok: false })], F); assert.equal(r.rows.length, 1); assert.equal(r.noSongs, 2); });
test('venue filter reads every show, not only the first; following works', () => {
  const l = [A('a', { s: [{ d: '2027-01-02', v: 'Nebula' }, { d: '2027-01-01', v: 'SILO' }] }), A('b')];
  assert.equal(l[0].next, '2027-01-01'); assert.deepEqual(pickArtists(l, { ...F, songs: false, venue: 'Nebula' }).rows.map((a) => a.name), ['a']);
  assert.deepEqual(pickArtists(l, { ...F, songs: false, follow: true }, new Set(['b'])).rows.map((a) => a.name), ['b']);
});
test('unknown is not zero: nothing measured = no buzz, sorted last', () => {
  const x = A('x'), y = A('y', { ok: true, cnt: 1, fol: 100, top: 1000 }); assert.equal(x.buzz, null); assert.equal(x.songs, null); assert.equal(x.followers, null); assert.notEqual(y.buzz, null);
  assert.deepEqual(pickArtists([x, y], { ...F, songs: false }).rows.map((a) => a.name), ['y', 'x']);
});
test('title-only names are flagged only when every show is', () => { assert.ok(A('x', { s: [{ d: '2027-01-01', t: true }] }).titleOnly); assert.ok(!A('x', { s: [{ d: '2027-01-01', t: true }, { d: '2027-01-02' }] }).titleOnly); assert.ok(!A('x', { s: [] }).titleOnly); });
test('freshness is the oldest source; a late or vanished one is named', () => {
  const s = (h, n = 10, b = 4) => ({ updated: new Date(NOW - h * 36e5).toISOString(), shows: n, no_lineup: b });
  const f = freshness({ sources: { ra: s(2), dice: s(50), tm: s(1) } }, NOW); assert.deepEqual(f.stale, ['DICE']); assert.equal(ago(f.updated, NOW), '2 days ago'); assert.equal(f.blankPct, 40);
  assert.deepEqual(freshness({ sources: { ra: s(2), tm: s(1) } }, NOW).stale, ['DICE']); assert.equal(freshness(null), null);
});
test('small formats', () => { assert.equal(mins(158944), '2:38'); assert.equal(ago(new Date(NOW - 5 * 36e5).toISOString(), NOW), '5 hours ago'); assert.equal(ago(new Date(NOW - 25 * 36e5).toISOString(), NOW), '1 day ago'); assert.equal(fold('Theø'), 'theo'); });
