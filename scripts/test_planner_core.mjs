// node scripts/test_planner_core.mjs  — Block Planner page rules.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import * as P from '../assets/planner-core.js';

const blk = (id, key, start, end, extra = {}) => ({ gcal_event_id: id, planner_key: key, start_at: start, end_at: end, deleted_in_gcal: false, ...extra });

test('opener origins: allowlisted sites + localhost only', () => {
  for (const o of ['https://comewith.org', 'https://www.comewith.org', 'https://jsd-ops.netlify.app', 'http://localhost:8702', 'http://127.0.0.1:5173'])
    assert.equal(P.isAllowedOrigin(o), true, o);
  for (const o of ['https://evil.com', 'https://comewith.org.evil.com', 'http://comewith.org', 'https://localhost', 'null', null, undefined])
    assert.equal(P.isAllowedOrigin(o), false, String(o));
});

test('dates are New York dates; weeks start Monday', () => {
  assert.equal(P.etDate('2026-12-11T01:00:00Z'), '2026-12-10'); // 8pm ET Thursday
  assert.equal(P.mondayOf('2026-12-04'), '2026-11-30');
  assert.equal(P.mondayOf('2026-12-06'), '2026-11-30'); // Sunday belongs to the week before
  assert.equal(P.mondayOf('2026-12-07'), '2026-12-07');
  assert.deepEqual(P.weekDays('2026-12-07').slice(-1), ['2026-12-13']);
  assert.equal(P.etTime('2026-12-04T20:00:00Z'), '3pm');
  assert.equal(P.etTime('2026-12-08T22:30:00Z'), '5:30pm');
});

test('load bar counts blanks as unknown, not zero', () => {
  const b = blk('a', 'dev', '2026-12-07T14:00:00Z', '2026-12-07T16:00:00Z');
  assert.deepEqual(P.blockLoad(b, []), { capacity: 120, assigned: 0, unestimated: 0, estimated: 0, pct: null });
  const l = P.blockLoad(b, [{ est_minutes: 60 }, { est_minutes: 90 }, { est_minutes: null }]);
  assert.equal(l.pct, 125); assert.equal(l.unestimated, 1);
});

test('carryover: ended block with open tasks -> next same-key block, never auto', () => {
  const now = '2026-12-09T12:00:00Z';
  const blocks = [
    blk('adm1', 'cw-admin', '2026-12-08T20:00:00Z', '2026-12-08T22:30:00Z'),
    blk('adm2', 'cw-admin', '2026-12-15T20:00:00Z', '2026-12-15T22:30:00Z'),
    blk('adm0', 'cw-admin', '2026-12-12T20:00:00Z', '2026-12-12T22:30:00Z', { deleted_in_gcal: true }),
    blk('dev1', 'dev', '2026-12-08T14:00:00Z', '2026-12-08T16:00:00Z'),
    blk('ctx', null, '2026-12-08T14:00:00Z', '2026-12-08T16:00:00Z'),
  ];
  const links = [
    { block_gcal_event_id: 'adm1', task_source: 'comewith', task_id: 't1', position: 0 },
    { block_gcal_event_id: 'adm1', task_source: 'comewith', task_id: 't2', position: 1 },
    { block_gcal_event_id: 'dev1', task_source: 'comewith', task_id: 't2', position: 0 },
  ];
  const tasks = new Map([['comewith:t1', { done: false }], ['comewith:t2', { done: true }]]);
  const c = P.carryoverPrompts(blocks, links, tasks, now);
  assert.equal(c.length, 1);
  assert.equal(c[0].block.gcal_event_id, 'adm1');
  assert.deepEqual(c[0].open.map(l => l.task_id), ['t1']);
  assert.equal(c[0].next.gcal_event_id, 'adm2'); // skips the deleted one
});

test('orphans: deleted-in-GCal blocks that still hold tasks', () => {
  const blocks = [blk('x', 'flex', 'a', 'b', { deleted_in_gcal: true }), blk('y', 'flex', 'a', 'b', { deleted_in_gcal: true })];
  const o = P.orphanedBlocks(blocks, [{ block_gcal_event_id: 'x', task_source: 'comewith', task_id: '1', position: 0 }]);
  assert.deepEqual(o.map(x => x.block.gcal_event_id), ['x']);
});

test('link done: source wins; completed_at is only the fallback', () => {
  const l = { task_source: 'jsdops', task_id: '9', completed_at: '2026-12-01' };
  assert.equal(P.linkDone(l, new Map()), true);
  assert.equal(P.linkDone(l, new Map([['jsdops:9', { done: false }]])), false);
});

test('task filters', () => {
  const T = [
    { source: 'comewith', id: '1', title: 'Book Signal', project: 'DI', priority: 'high', due: '2026-12-01', done: false, owners: ['Keith'], notes: null, context: 'DI #4' },
    { source: 'comewith', id: '2', title: 'Pick tracks', project: 'CWR', priority: null, due: null, done: false, owners: [], notes: 'thirty', context: null },
    { source: 'comewith', id: '3', title: 'Old', project: 'CW', priority: 'medium', due: '2026-12-08', done: true, owners: ['Martin'], notes: null, context: null },
  ];
  const idx = new Map([['comewith:2', ['b1']]]);
  const ids = (f) => P.filterTasks(T, f, idx, '2026-12-04').map(t => t.id);
  assert.deepEqual(ids({}), ['1', '2', '3']);
  assert.deepEqual(ids({ hideDone: true }), ['1', '2']);
  assert.deepEqual(ids({ project: 'DI' }), ['1']);
  assert.deepEqual(ids({ priority: 'none' }), ['2']);
  assert.deepEqual(ids({ owner: 'unassigned' }), ['2']);
  assert.deepEqual(ids({ owner: 'Keith' }), ['1']);
  assert.deepEqual(ids({ owners: ['Keith', 'Martin'] }), ['1', '3']);
  assert.deepEqual(ids({ owners: ['Keith', 'unassigned'] }), ['1', '2']);
  assert.deepEqual(ids({ owners: [] }), ['1', '2', '3']);
  assert.deepEqual(ids({ due: 'overdue' }), ['1']);
  assert.deepEqual(ids({ due: 'week' }), ['1', '3']);
  assert.deepEqual(ids({ unplanned: true }), ['1', '3']);
  assert.deepEqual(ids({ plan: 'unplanned' }), ['1', '3']);
  assert.deepEqual(ids({ plan: 'planned' }), ['2']);
  assert.deepEqual(ids({ block: 'b1' }), ['2']);
  assert.deepEqual(ids({ block: 'nope' }), []);
  assert.deepEqual(ids({ q: 'thirty' }), ['2']);
  assert.deepEqual(P.sortTasks(T).map(t => t.id), ['1', '2', '3']);
});

test('reorder helper', () => {
  assert.deepEqual(P.moveItem(['a', 'b', 'c'], 0, 2), ['b', 'c', 'a']);
  assert.deepEqual(P.moveItem(['a', 'b', 'c'], 2, 0), ['c', 'a', 'b']);
  assert.deepEqual(P.moveItem(['a'], 5, 0), ['a']);
});

test('visible range: 5 days from the anchor, or the Mon-Sun week; arrows step by the span', () => {
  assert.deepEqual(P.visibleDays('2026-12-04', '5day'), ['2026-12-04', '2026-12-05', '2026-12-06', '2026-12-07', '2026-12-08']);
  assert.deepEqual(P.visibleDays('2026-12-04', 'week')[0], '2026-11-30');
  assert.equal(P.visibleDays('2026-12-04', 'week').length, 7);
  assert.equal(P.stepAnchor('2026-12-04', '5day', 1), '2026-12-09');
  assert.equal(P.stepAnchor('2026-12-04', '5day', -1), '2026-11-29');
  assert.equal(P.stepAnchor('2026-12-04', 'week', 1), '2026-12-07');
});

test('264: worked-on history, carried links, block counts', () => {
  const now = '2026-12-10T12:00:00.000Z';
  const blocks = [
    { gcal_event_id: 'b1', planner_key: 'admin', start_at: '2026-12-08T14:00:00.000Z', end_at: '2026-12-08T16:00:00.000Z' },
    { gcal_event_id: 'b2', planner_key: 'admin', start_at: '2026-12-09T14:00:00.000Z', end_at: '2026-12-09T16:00:00.000Z' },
    { gcal_event_id: 'b3', planner_key: 'admin', start_at: '2026-12-11T14:00:00.000Z', end_at: '2026-12-11T16:00:00.000Z' },
  ];
  const links = [
    { id: 'a1', block_gcal_event_id: 'b1', task_source: 'comewith', task_id: 'A', outcome: 'worked' },
    { id: 'a2', block_gcal_event_id: 'b2', task_source: 'comewith', task_id: 'A', outcome: 'worked' },
    { id: 'a3', block_gcal_event_id: 'b3', task_source: 'comewith', task_id: 'A', outcome: null },
    { id: 'c1', block_gcal_event_id: 'b2', task_source: 'comewith', task_id: 'C', outcome: null },
  ];
  const tk = new Map([['comewith:A', { done: false }], ['comewith:C', { done: false }]]);
  assert.deepEqual(P.planLinks(links).map(l => l.id), ['a3', 'c1']);
  assert.equal(P.timeLogged(links, 'comewith:A').sessions, 2);
  assert.equal(P.timeLogged(links, 'comewith:C').sessions, 0);
  assert.equal(P.carriedOn(links[0], links, blocks), true);
  assert.equal(P.carriedOn(links[3], links, blocks), false);
  // b2 ended: A was carried to b3 (no prompt for it); C is still waiting
  const pr = P.carryoverPrompts(blocks, links, tk, now);
  assert.deepEqual(pr.map(p => [p.block.gcal_event_id, p.open.map(l => l.id)]), [['b2', ['c1']]]);
  // a done task counts the block it was finished in
  assert.equal(P.timeLogged([...links, { block_gcal_event_id: 'b3', task_source: 'comewith', task_id: 'C', completed_at: now }], 'comewith:C').sessions, 1);
});

test('◐ closes the task out of its block at once; the time adds up across blocks', () => {
  const now = '2026-12-10T12:00:00.000Z';
  const L = (id, block, x) => ({ id, block_gcal_event_id: block, task_source: 'comewith', task_id: 'A', position: 0, ...x });
  const running = { gcal_event_id: 'r', planner_key: 'dev', start_at: '2026-12-10T11:00:00.000Z', end_at: '2026-12-10T15:00:00.000Z' };
  const ended = { gcal_event_id: 'e', planner_key: 'dev', start_at: '2026-12-09T11:00:00.000Z', end_at: '2026-12-09T15:00:00.000Z' };
  const later = { gcal_event_id: 'n', planner_key: 'dev', start_at: '2026-12-11T11:00:00.000Z', end_at: '2026-12-11T15:00:00.000Z' };
  const gone = { gcal_event_id: 'g', planner_key: 'dev', start_at: '2026-12-12T11:00:00.000Z', end_at: '2026-12-12T15:00:00.000Z', deleted_in_gcal: true };
  const tk = new Map([['comewith:A', { done: false }]]);
  const task = { source: 'comewith', id: 'A', title: 'A', done: false, owners: [], project: 'CW' };
  const closed = [L('1', 'e', { outcome: 'worked', est_minutes: 240 }), L('2', 'r', { outcome: 'worked', est_minutes: 90 }), L('3', 'g', { outcome: 'worked', est_minutes: null })];
  // unplanned again while its block is still running, no carryover or re-home prompt
  assert.equal(P.filterTasks([task], { plan: 'unplanned' }, P.taskBlockIndex(P.planLinks(closed)), '2026-12-10').length, 1);
  assert.deepEqual(P.carryoverPrompts([ended, running, later], closed, tk, now), []);
  assert.deepEqual(P.orphanedBlocks([gone], closed), []);
  assert.equal(P.openLinks(closed, tk).length, 0);
  // an estimate in the next block is not time logged; a blank session is counted, not zeroed
  const next = [...closed, L('4', 'n', { outcome: null, est_minutes: 60 })];
  assert.deepEqual(P.timeLogged(next, 'comewith:A'), { minutes: 330, sessions: 3, blank: 1 });
  assert.equal(P.openLinks(next, tk).length, 1);
  assert.deepEqual([0, 45, 60, 330].map(P.fmtMinutes), ['0m', '45m', '1h', '5h 30m']);
});
