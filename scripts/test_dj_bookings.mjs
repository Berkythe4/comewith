// node scripts/test_dj_bookings.mjs  - tests for assets/dj-bookings.js
import assert from 'node:assert/strict';
import { test } from 'node:test';
import * as D from '../assets/dj-bookings.js';

test('null fee is not zero: stage stays played, balance null', () => {
  const b = { id: 'a', status: 'played', fee: null };
  assert.equal(D.balanceOf(b, 0), null);
  assert.equal(D.stageOf(b, 0), 'played');
});

test('paid is derived from payments reaching the fee', () => {
  const b = { id: 'a', status: 'played', fee: 500 };
  const pays = [{ booking_id: 'a', amount: 200 }, { booking_id: 'b', amount: 999 }];
  assert.equal(D.paidOf('a', pays), 200);
  assert.equal(D.stageOf(b, 200), 'played');
  assert.equal(D.stageOf(b, 500), 'paid');
  assert.equal(D.stageOf({ ...b, status: 'confirmed' }, 500), 'confirmed'); // deposit in full before the gig is not "paid"
  assert.equal(D.stageOf({ ...b, status: 'cancelled' }, 0), 'closed');
});

test('yearTotals counts no-fee gigs instead of zeroing them; ignores deleted', () => {
  const bookings = [
    { id: 'a', status: 'played', fee: 500, event_date: '2026-03-01' },
    { id: 'b', status: 'confirmed', fee: null, event_date: '2026-05-01' },
    { id: 'c', status: 'inquiry', fee: 9999, event_date: '2026-05-01' },
    { id: 'd', status: 'played', fee: 300, event_date: '2025-12-01' },
    { id: 'e', status: 'played', fee: 100, event_date: '2026-01-01', deleted_at: 'x' },
  ];
  const pays = [{ booking_id: 'a', amount: 200, paid_on: '2026-03-02' }, { booking_id: 'e', amount: 100, paid_on: '2026-01-02' }];
  const t = D.yearTotals(bookings, pays, 2026);
  assert.deepEqual(t, { booked: 500, bookedCount: 1, noFee: 1, received: 200, outstanding: 600, owedCount: 2 });
});

test('parseDelimited: CSV quotes, TSV paste, BOM, CRLF', () => {
  assert.deepEqual(D.parseDelimited('﻿Date,Venue\r\n"12/5/2026","Elsewhere, Rooftop"\r\n'), [['Date', 'Venue'], ['12/5/2026', 'Elsewhere, Rooftop']]);
  assert.deepEqual(D.parseDelimited('Date\tVenue\n2026-12-05\tNowadays\n\n'), [['Date', 'Venue'], ['2026-12-05', 'Nowadays']]);
  assert.deepEqual(D.parseDelimited('a,b\n"say ""hi""",2'), [['a', 'b'], ['say "hi"', '2']]);
});

test('parseDate: formats, invalid dates and yearless dates held', () => {
  assert.equal(D.parseDate('2026-12-05'), '2026-12-05');
  assert.equal(D.parseDate('12/5/2026'), '2026-12-05');
  assert.equal(D.parseDate('12/5/26'), '2026-12-05');
  assert.equal(D.parseDate('Dec 5, 2026'), '2026-12-05');
  assert.equal(D.parseDate('Saturday, December 5th 2026'), '2026-12-05');
  assert.equal(D.parseDate('5 Dec 2026'), '2026-12-05');
  assert.equal(D.parseDate(46361), '2026-12-05'); // Excel serial
  assert.equal(D.parseDate('2/30/2026'), null);
  assert.equal(D.parseDate('Dec 5'), null);
  assert.equal(D.parseDate('soon'), null);
});

test('parseMoney', () => {
  assert.equal(D.parseMoney('$1,200.50'), 1200.5);
  assert.equal(D.parseMoney('0'), 0);
  assert.equal(D.parseMoney('TBD'), null);
  assert.equal(D.parseMoney(''), null);
  assert.equal(D.parseMoney('300 + drinks'), null);
});

test('guessMapping uses each column once', () => {
  const m = D.guessMapping(['Date', 'Club', 'Promoter', 'Email', 'Fee', 'Paid?', 'Notes']);
  assert.equal(m.event_date, 0); assert.equal(m.venue_name, 1); assert.equal(m.promoter_name, 2);
  assert.equal(m.fee, 4); assert.equal(m.paid, 5); assert.equal(m.status, -1); assert.equal(m.event_name, -1);
});

test('buildImport: holds unreadable rows, dedupes, infers status, paid yes = fee', () => {
  const rows = [
    ['Date', 'Venue', 'Fee', 'Paid', 'Status'],
    ['11/1/2026', 'Nowadays', '$400', 'yes', ''],
    ['1/10/2027', 'Elsewhere', '600', '', ''],
    ['someday', 'Basement', '200', '', ''],
    ['11/1/2026', 'nowadays', '400', '', ''],          // same gig again
    ['12/1/2026', 'Mood Ring', 'TBD', 'yes', 'hold'],   // paid yes with no fee -> note, no payment
    ['12/2/2026', 'Bossa', '300 + drinks', '150', ''],  // unreadable fee kept in notes, partial payment -> played
    ['12/3/2026', '', '', '', ''],
  ];
  const map = D.guessMapping(rows[0]);
  const r = D.buildImport(rows, map, { today: '2026-12-20', existingRefs: new Set() });
  assert.equal(r.ready.length, 4);
  assert.equal(r.held.length, 2);
  assert.match(r.held[0].reason, /someday/);
  assert.equal(r.duplicates.length, 1);
  const [nowadays, elsewhere, mood, bossa] = r.ready;
  assert.equal(nowadays.booking.status, 'played'); assert.equal(nowadays.paidAmount, 400);
  assert.equal(elsewhere.booking.status, 'confirmed'); assert.equal(elsewhere.paidAmount, null);
  assert.equal(mood.booking.status, 'hold'); assert.equal(mood.booking.fee, null); assert.equal(mood.paidAmount, null);
  assert.match(mood.booking.notes, /amount unknown/);
  assert.equal(bossa.booking.fee, null); assert.match(bossa.booking.notes, /300 \+ drinks/); assert.equal(bossa.paidAmount, 150);
  // re-import against stored refs = all duplicates
  const again = D.buildImport(rows, map, { today: '2026-12-20', existingRefs: new Set(r.ready.map((x) => x.booking.external_ref)) });
  assert.equal(again.ready.length, 0);
});

test('set time parsing', () => {
  const rows = [['Date', 'Event', 'Set time'], ['2026-12-31', 'NYE', '11pm-1am']];
  const r = D.buildImport(rows, D.guessMapping(rows[0]), { today: '2026-12-20' });
  assert.equal(r.ready[0].booking.set_start, '23:00');
  assert.equal(r.ready[0].booking.set_end, '01:00');
});

test('homeStats: year counts, next gig, rolling months newest right, needs ranked', () => {
  const today = '2026-12-20';
  const bookings = [
    { id: 'a', status: 'played', engagement: 'dj_set', fee: 0, event_date: '2026-03-01', venue_name: 'Signal', city: 'Brooklyn' },
    { id: 'b', status: 'played', engagement: 'other', fee: 225, event_date: '2026-10-31', venue_name: 'Refuge' },
    { id: 'c', status: 'played', engagement: 'dj_set', fee: 400, event_date: '2026-11-14', venue_name: 'Signal', city: 'Brooklyn' },
    { id: 'd', status: 'confirmed', fee: null, event_date: '2026-12-23' },
    { id: 'e', status: 'inquiry', source: 'request', event_date: '2027-01-10' },
    { id: 'f', status: 'confirmed', fee: 100, event_date: '2026-12-01' },
    { id: 'g', status: 'played', fee: 50, event_date: '2025-06-01', deleted_at: 'x' },
  ];
  const pays = [{ booking_id: 'b', amount: 225, paid_on: '2026-12-17' }, { booking_id: 'c', amount: 100, paid_on: '2026-11-20' }];
  const h = D.homeStats(bookings, pays, today);
  assert.equal(h.playedYear, 3); assert.equal(h.djYear, 2); assert.equal(h.otherYear, 1);
  assert.equal(h.next.id, 'd'); assert.equal(h.daysToNext, 3);
  assert.equal(h.months.length, 12); assert.equal(h.months[11].ym, '2026-12'); assert.equal(h.months[0].ym, '2026-01');
  assert.equal(h.months[9].received, 225); assert.equal(h.months[11].received, 0); assert.equal(h.months[10].gigs, 1); // paid in Dec, sits on the Oct gig
  assert.deepEqual(h.needs.map((n) => n.kind), ['reply', 'mark', 'owed', 'fee']);
  assert.deepEqual(h.venues[0], { name: 'Signal', n: 2 });
  assert.equal(h.allTime.played, 3); assert.equal(h.allTime.since, '2026-03-01');
});

test('profileChecklist', () => {
  const c = D.profileChecklist({ photo_url: 'x', bio: 'short', instagram: '@a', booking_requests_open: false }, { publicGigs: 9 });
  assert.equal(c.done, 3); assert.equal(c.total, 6);
});

test('engagement normalisation on import', () => {
  assert.equal(D.normEngagement('DJ Set'), 'dj_set');
  assert.equal(D.normEngagement('Hosting'), 'hosting');
  assert.equal(D.normEngagement('blackjack'), 'other');
  const rows = [['Date', 'Venue', 'Type'], ['2026-01-01', 'X', 'host'], ['2026-01-02', 'Y', '']];
  const r = D.buildImport(rows, D.guessMapping(rows[0]), { today: '2026-12-20' });
  assert.deepEqual(r.ready.map((x) => x.booking.engagement), ['hosting', 'dj_set']);
});

test('futureEarnings: confirmed net of deposits, pending separate, no-fee counted', () => {
  const b = [
    { id: 'a', status: 'confirmed', fee: 400, event_date: '2027-01-01' },
    { id: 'b', status: 'hold', fee: 300, event_date: '2027-02-01' },
    { id: 'c', status: 'confirmed', fee: null, event_date: '2027-03-01' },
    { id: 'd', status: 'confirmed', fee: 0, event_date: '2027-03-06' },
    { id: 'e', status: 'confirmed', fee: 999, event_date: '2026-01-01' },
  ];
  assert.deepEqual(D.futureEarnings(b, [{ booking_id: 'a', amount: 100 }], '2026-12-20'),
    { confirmed: 300, confirmedCount: 1, pending: 300, pendingCount: 1, noFee: 1 });
});

test('groupOf', () => {
  const t = '2026-12-20';
  assert.equal(D.groupOf({ status: 'hold' }, 0, t), 'reply');
  assert.equal(D.groupOf({ status: 'confirmed', event_date: '2027-01-01' }, 0, t), 'upcoming');
  assert.equal(D.groupOf({ status: 'confirmed', event_date: '2026-12-01' }, 0, t), 'settle');
  assert.equal(D.groupOf({ status: 'played', fee: null }, 0, t), 'settle');
  assert.equal(D.groupOf({ status: 'played', fee: 100 }, 50, t), 'settle');
  assert.equal(D.groupOf({ status: 'played', fee: 0 }, 0, t), 'history');
  assert.equal(D.groupOf({ status: 'cancelled' }, 0, t), 'closed');
});

test('invoiceTotals matches the template for qty x rate', () => {
  assert.deepEqual(D.invoiceTotals([{ qty: 1, unit_price: 400 }, { qty: 2, unit_price: 20.005 }], [{ amount: 100 }]), { total: 440.01, paid: 100, balance: 340.01 });
});

test('contacts: search ranks prefix first; duplicate by email or name', () => {
  const cs = [{ id: 1, display_name: 'JSD Drip' }, { id: 2, display_name: 'Frick Frack BlackJack', email: 'x@y.com' }, { id: 3, display_name: 'Adam', company: 'Drip Co' }];
  assert.deepEqual(D.searchContacts(cs, 'drip').map((c) => c.id), [3, 1].sort((a, b) => a - b).length ? [3, 1] : []);
  assert.equal(D.findDuplicateContact(cs, { email: 'X@y.com' }).id, 2);
  assert.equal(D.findDuplicateContact(cs, { display_name: 'jsd drip' }).id, 1);
  assert.equal(D.findDuplicateContact(cs, { display_name: 'New' }), null);
});

test('fanCandidates: hidden Come With gigs, own bookings, unannounced events locked', () => {
  const shown = [{ event_id: 'E1' }, { booking_id: 'B9' }];
  const eventGigs = [{ event_id: 'E1', hidden: false }, { event_id: 'E2', event_name: 'Hidden one', event_date: '2026-05-01', hidden: true }];
  const bookings = [
    { id: 'B1', status: 'played', event_date: '2026-06-01', event_name: 'Mine' },
    { id: 'B2', status: 'played', event_date: '2026-06-02', come_with_event_id: 'E1' },
    { id: 'B3', status: 'confirmed', event_date: '2027-03-06', come_with_event_id: 'E404', event_name: 'DI #4' },
    { id: 'B4', status: 'inquiry', event_date: '2027-01-01' },
    { id: 'B9', status: 'played', event_date: '2026-01-01' },
  ];
  const c = D.fanCandidates(bookings, shown, eventGigs);
  assert.deepEqual(c.map((x) => [x.id, x.can]), [['B3', false], ['B1', true], ['E2', true]]);
});

test('an invoice counts as owed when no fee was set (agreedOf / billedByBooking)', () => {
  const invoices = [
    { booking_id: 'r', status: 'sent', lines: [{ qty: 1, unit_price: 200 }] },
    { booking_id: 'v', status: 'sent', lines: [{ qty: 1, unit_price: 100 }] },
    { booking_id: 'v', status: 'void', lines: [{ qty: 1, unit_price: 999 }] },
    { booking_id: 'v', status: 'draft', lines: [{ qty: 1, unit_price: 50 }] },
  ];
  const billed = D.billedByBooking(invoices);
  assert.deepEqual(billed, { r: 200, v: 100 });
  const bookings = [
    { id: 'r', status: 'played', fee: null, event_date: '2026-10-31', billed: billed.r },
    { id: 'v', status: 'played', fee: null, event_date: '2026-10-30', billed: billed.v },
    { id: 'f', status: 'played', fee: 100, event_date: '2026-08-16', billed: 999 }, // the agreed fee wins over invoices
  ];
  const payments = [{ booking_id: 'f', amount: 100, paid_on: '2026-09-08' }];
  const t = D.yearTotals(bookings, payments, 2026);
  assert.equal(t.outstanding, 300);
  assert.equal(t.owedCount, 2);
  assert.equal(D.stageOf(bookings[2], 100), 'paid');
  assert.equal(D.agreedOf({ fee: null, billed: null }), null); // nothing agreed, nothing billed: still "not set"
});

test('a payment Come With reports is not received until the artist confirms it (279)', () => {
  const bookings = [{ id: 'r', status: 'played', fee: 200, event_date: '2026-10-31' }];
  const pending = [{ booking_id: 'r', amount: 200, paid_on: '2026-12-22', confirmed_at: null, cw_expense_id: 'x' }];
  assert.equal(D.paidOf('r', pending), 0);
  assert.equal(D.yearTotals(bookings, pending, 2026).outstanding, 200);
  const h = D.homeStats(bookings, pending, '2026-12-22');
  assert.equal(h.needs[0].kind, 'confirm');
  const confirmed = [{ ...pending[0], confirmed_at: '2026-12-22T10:00:00Z' }];
  assert.equal(D.yearTotals(bookings, confirmed, 2026).outstanding, 0);
  assert.equal(D.yearTotals(bookings, confirmed, 2026).received, 200);
});

test('money formatting puts the minus before the dollar sign', () => {
  assert.equal(D.fmtMoney(-14.99), '−$14.99');
  assert.equal(D.fmtMoney(1350), '$1,350');
});

test('history reads in plain words; reason codes have labels (284)', () => {
  assert.equal(D.describeActivity({ entity: 'booking', action: 'updated', changes: { status: ['confirmed', 'cancelled'], status_reason: [null, 'event_cancelled'], fee: [0, 300] } }),
    'Booking: status: confirmed → cancelled; fee: $0 → $300');
  assert.equal(D.reasonLabel('fee_too_low'), 'Fee too low');
  assert.ok(D.statusNeedsReason('declined') && !D.statusNeedsReason('played'));
});

test('the import template maps every column with no fixing', () => {
  const m = D.guessMapping(D.IMPORT_TEMPLATE[0]);
  for (const f of D.FIELDS) assert.ok(m[f.key] >= 0, f.key + ' unmapped');
});

test('money sits on the GIG date: a late cost and a late payment land in the gig month (Keith, 2026-12-21)', () => {
  assert.deepEqual(D.monthsBetween('2025-11', '2026-02'), ['2025-11', '2025-12', '2026-01', '2026-02']);
  const bookings = [
    { id: 'v', status: 'played', fee: null, billed: 100, event_date: '2026-10-30' },  // Vampire Ball: invoiced, unpaid, cost entered in Dec
    { id: 'r', status: 'played', fee: null, billed: 200, event_date: '2026-10-31' },  // Refuge: invoiced, no money moved yet
    { id: 'h', status: 'played', fee: 1350, event_date: '2026-10-12' },               // paid later, in November
    { id: 'x', status: 'declined', fee: 500, event_date: '2026-10-05' },              // declined, no money: not shown
  ];
  const payments = [{ booking_id: 'h', amount: 1350, paid_on: '2026-11-21' }, { booking_id: 'r', amount: 200, paid_on: '2026-12-22', confirmed_at: null }];
  const costs = [{ booking_id: 'v', amount: 50, cost_date: '2026-12-21' }, { booking_id: null, amount: 20, cost_date: '2026-12-02' }];
  const r = D.rangePL(bookings, payments, costs, '2026-10', '2026-12', null);
  const oct = r.months[0], dec = r.months[2];
  assert.deepEqual(oct.gigs.map((g) => g.id), ['h', 'v', 'r']);
  assert.equal(oct.earned, 1650); assert.equal(oct.received, 1350); assert.equal(oct.costs, 50); assert.equal(oct.owed, 300);
  assert.equal(oct.pending, 200); assert.equal(oct.profit, 1600);
  assert.equal(r.months[1].received, 0); // November: the payment date does not move money out of October
  assert.equal(dec.costs, 20); assert.equal(dec.gigs[0].id, null); // only the business cost uses its own date
  const onlyV = D.rangePL(bookings, payments, costs, '2026-10', '2026-12', new Set(['v']));
  assert.equal(onlyV.costs, 50); assert.equal(onlyV.businessCosts, 0); assert.equal(onlyV.profit, 50);
  assert.equal(D.yearTotals(bookings, payments, 2026).received, 1350);
});

test('no fee on purpose: $0 earned, nothing owed, no "record your fee" prompt, reason has a label (293)', () => {
  const b = { id: 'n', status: 'played', no_fee: true, no_fee_reason: 'favor', fee: 0, event_date: '2026-11-01' };
  assert.equal(D.agreedOf(b), 0);
  const g = D.gigMoney(b, [], []);
  assert.equal(g.earned, 0); assert.equal(g.owed, 0); assert.equal(g.noValue, false);
  assert.equal(D.homeStats([b], [], '2026-12-01').needs.filter((n) => n.kind === 'fee').length, 0);
  assert.equal(D.homeStats([{ ...b, no_fee: false, fee: null }], [], '2026-12-01').needs.filter((n) => n.kind === 'fee').length, 1);
  assert.equal(D.reasonLabel('promo'), 'Promo / exposure');
  assert.equal(D.describeActivity({ entity: 'booking', action: 'updated', changes: { no_fee: [false, true], no_fee_reason: [null, 'benefit'] } }),
    'Booking: no fee: no → yes; no-fee reason: — → Benefit / charity');
});

// ---- import matching (2026-12-21)
const CT = [
  { id: 'sam', kind: 'person', display_name: 'Sam Lee', company: 'Night Owls', email: 'sam@x.com', phone: '(555) 010-0100' },
  { id: 'owls', kind: 'company', display_name: 'Night Owls' },
  { id: 'alex1', kind: 'person', display_name: 'Alex Kim', company: 'A' }, { id: 'alex2', kind: 'person', display_name: 'Alex Kim', company: 'B' },
  { id: 'good', kind: 'venue', display_name: 'Good Room', city: 'Brooklyn' }, { id: 'gone', kind: 'person', display_name: 'Old One', deleted_at: 'x' },
];
test('matchPerson: email, phone and exact name match by themselves', () => {
  assert.deepEqual(D.matchPerson({ name: 'S. Lee', email: 'SAM@x.com' }, CT), { id: 'sam', how: 'same email' });
  assert.deepEqual(D.matchPerson({ name: 'Sammy', phone: '+1 555-010-0100' }, CT), { id: 'sam', how: 'same phone' });
  assert.deepEqual(D.matchPerson({ name: ' sam  LEE ' }, CT), { id: 'sam', how: 'same name' });
  assert.deepEqual(D.matchPerson({ company: 'Night Owls' }, CT), { id: 'owls', how: 'same name' });
});
test('matchPerson: a contradiction or a similar name is only ever suggested', () => {
  const clash = D.matchPerson({ name: 'Sam Lee', email: 'other@x.com' }, CT);
  assert.equal(clash.id, undefined); assert.equal(clash.suggest[0], 'sam');
  const sam = D.matchPerson({ name: 'Sam' }, CT); assert.equal(sam.id, undefined); assert.ok(sam.suggest.includes('sam'));
  const two = D.matchPerson({ name: 'Alex Kim' }, CT); assert.equal(two.id, undefined); assert.deepEqual(two.suggest.slice(0, 2), ['alex1', 'alex2']);
  assert.equal(D.matchPerson({ name: 'Alex Kim', company: 'b' }, CT).id, 'alex2');
  assert.deepEqual(D.matchPerson({ name: 'Zed Quux' }, CT), { suggest: [] });
  assert.deepEqual(D.matchPerson({ name: 'Old One' }, CT), { suggest: [] }); // deleted contacts never match
});
test('matchVenue: boroughs are one city, another city is not the same room', () => {
  const dir = { id: 'cw1', display_name: 'Elsewhere', city: 'New York' };
  assert.equal(D.matchVenue({ name: 'GOOD ROOM', city: 'NYC' }, CT, null).id, 'good');
  const syd = D.matchVenue({ name: 'Good Room', city: 'Sydney' }, CT, null); assert.equal(syd.id, undefined); assert.deepEqual(syd.suggest, ['good']);
  assert.equal(D.matchVenue({ name: 'Elsewhere', city: 'Brooklyn' }, CT, dir).dir, dir);
  const la = D.matchVenue({ name: 'Elsewhere', city: 'Los Angeles' }, CT, dir); assert.equal(la.dir, undefined); assert.equal(la.dirMaybe, dir);
  assert.equal(D.matchVenue({ name: 'Elsewhere Rooftop' }, [...CT, { id: 'els', kind: 'venue', display_name: 'Elsewhere', cw_venue_id: 'cw1' }], dir).id, 'els');
});
test('importParties: one person with and without an email is one group; symbols survive', () => {
  const r = (b) => ({ booking: b });
  const g = D.importParties([r({ promoter_name: 'Sam Lee', promoter_email: 'sam@x.com', venue_name: 'Theø', city: 'Brooklyn' }), r({ promoter_name: 'sam lee', venue_name: 'THEØ', city: 'NYC' }), r({ promoter_company: 'Night Owls' }), r({ event_name: 'x' })]);
  assert.equal(g.people.length, 1); assert.deepEqual(g.people[0].rows, [0, 1]); assert.equal(g.people[0].name, 'Sam Lee');
  assert.deepEqual(g.orgs.map((o) => [o.name, o.rows]), [['Night Owls', [2]]]); // a company with no person is an org, not a person
  assert.equal(g.venues.length, 1); assert.equal(g.venues[0].name, 'Theø');
  assert.equal(D.orgContact(g.orgs[0]).kind, 'company'); assert.equal(D.personContact(g.people[0]).kind, 'person');
});
test('linkBooking keeps the sheet value where the contact is blank, and never touches external_ref', () => {
  const b = { external_ref: 'imp:1', promoter_name: 'S Lee', promoter_email: 'new@x.com', venue_name: 'good room', city: null };
  const o = D.linkBooking(b, { id: 'c', kind: 'person', display_name: 'Sam Lee', company: null, email: null }, CT[4]);
  assert.equal(o.external_ref, 'imp:1'); assert.equal(o.promoter_name, 'Sam Lee'); assert.equal(o.promoter_email, 'new@x.com');
  assert.equal(o.venue_name, 'Good Room'); assert.equal(o.city, 'Brooklyn'); assert.equal(o.venue_contact_id, 'good');
  assert.deepEqual(D.linkBooking(b, null, null), b);
});
test('venueContact carries public details only; waited reads in plain units', () => {
  const v = D.venueContact({ id: 'cw1', display_name: 'BASEMENT', address: '52-19 Flushing Ave', capacity: 1500, ra_url: 'https://ra.co/clubs/165976' });
  assert.equal(v.notes, 'Capacity 1,500 · https://ra.co/clubs/165976'); assert.equal(v.email, undefined); assert.equal(v.cw_venue_id, 'cw1');
  assert.equal(D.waited('2026-01-01T00:00:00Z', '2026-01-01T00:30:00Z'), '30 min'); assert.equal(D.waited('2026-01-01T00:00:00Z', '2026-01-02T00:00:00Z'), '24 h'); assert.equal(D.waited('2026-01-01T00:00:00Z', '2026-01-04T00:00:00Z'), '3 d');
});

// ---- 306: people, stages, pay, shows (alpha feedback 2026-12-26)
const ELS = { id: 'els', kind: 'venue', display_name: 'Elsewhere', city: 'Brooklyn', rooms: ['The Hall', 'Zone One', 'Loft'] };
const ELSDIR = { id: 'cwE', display_name: 'Elsewhere', city: 'Brooklyn', venue_type: 'club', rooms: ['The Hall', 'Zone One', 'Loft', 'Chatroom'] };
test('roomIn: a stage is what is left of the name; a city is not a stage', () => {
  assert.equal(D.roomIn('Elsewhere Loft', 'Elsewhere'), 'Loft');
  assert.equal(D.roomIn('Elsewhere - Zone One', 'ELSEWHERE'), 'Zone One');
  assert.equal(D.roomIn('Elsewhere (Rooftop)', 'Elsewhere'), 'Rooftop');
  assert.equal(D.roomIn('Chatroom at Elsewhere', 'Elsewhere'), 'Chatroom');
  assert.equal(D.roomIn('Elsewhere, Brooklyn', 'Elsewhere'), null);
  assert.equal(D.roomIn('Elsewhere', 'Elsewhere'), null);
  assert.equal(D.roomIn('Elsewherever Loft', 'Elsewhere'), null);
  assert.equal(D.roomIn("Dead Letter No. 9 Patio", 'Dead Letter No.9'), 'Patio');
});
test('venueLabel mirrors dj_venue_label; baseVenue takes the stage back off', () => {
  assert.equal(D.venueLabel('Elsewhere', 'Chatroom'), 'Elsewhere Chatroom');
  assert.equal(D.venueLabel('Elsewhere', 'Elsewhere Loft'), 'Elsewhere Loft');
  assert.equal(D.venueLabel('Elsewhere', ' '), 'Elsewhere'); assert.equal(D.venueLabel(null, null), null);
  assert.equal(D.baseVenue({ venue_name: 'Elsewhere Loft', venue_room: 'Loft' }), 'Elsewhere');
  assert.equal(D.baseVenue({ venue_name: 'Elsewhere Loft' }), 'Elsewhere Loft');
});
test('matchVenue: a known stage links by itself, an unknown one is only suggested', () => {
  assert.deepEqual(D.matchVenue({ name: 'Elsewhere Loft' }, [ELS]), { id: 'els', how: 'stage at Elsewhere', room: 'Loft' });
  assert.equal(D.matchVenue({ name: 'Elsewhere Zone 1' }, [ELS]).room, 'Zone One'); // the spelling on file wins
  const unk = D.matchVenue({ name: 'Elsewhere Chatroom' }, [ELS]); assert.equal(unk.id, undefined); assert.equal(unk.suggest[0], 'els');
  const viaList = D.matchVenue({ name: 'Elsewhere Chatroom' }, [], null, { Elsewhere: ELSDIR }); assert.equal(viaList.dir, ELSDIR); assert.equal(viaList.room, 'Chatroom');
  assert.equal(D.matchVenue({ name: 'Elsewhere Chatroom' }, [{ ...ELS, cw_venue_id: 'cwE' }], null, { Elsewhere: ELSDIR }).id, 'els');
  const mystery = D.matchVenue({ name: 'Elsewhere Basement' }, [], null, { Elsewhere: ELSDIR }); assert.equal(mystery.dir, undefined); assert.equal(mystery.dirMaybe, ELSDIR);
  assert.equal(D.matchVenue({ name: 'Elsewhere', room: 'Loft' }, [ELS]).room, 'Loft');
  const la = D.matchVenue({ name: 'Elsewhere Loft', city: 'Los Angeles' }, [ELS]); assert.equal(la.id, undefined);
});
test('venueAsks never asks about a scrap of a name', () => {
  assert.deepEqual(D.venueAsks('Elsewhere Loft'), ['Elsewhere Loft', 'Elsewhere']);
  assert.ok(!D.venueAsks('For The Record').includes('For'));
});
test('matchOrg: the venue you play can be who booked you; a person never is', () => {
  assert.deepEqual(D.matchOrg({ name: 'elsewhere' }, [ELS]), { id: 'els', how: 'same name' });
  assert.deepEqual(D.matchOrg({ name: 'Sam Lee' }, CT), { suggest: [] });
  assert.equal(D.matchOrg({ name: 'Earthy Delights' }, [{ id: 'e', kind: 'company', display_name: 'Earthly Delights' }]).id, undefined);
  assert.deepEqual(D.matchOrg({ name: 'Earthy Delights' }, [{ id: 'e', kind: 'company', display_name: 'Earthly Delights' }]).suggest, ['e']);
});
test('linkBooking: Elsewhere booked you, Arianna is the person there, Chatroom is the stage', () => {
  const ari = { id: 'ari', kind: 'person', display_name: 'Arianna', email: 'a@x.com', org_id: 'els' };
  const o = D.linkBooking({ external_ref: 'r', promoter_name: 'Ar', promoter_company: 'Elsewhere', venue_name: 'Elsewhere Chatroom' }, ari, ELS, { org: ELS, room: 'Chatroom' });
  assert.equal(o.contact_id, 'els'); assert.equal(o.booker_person_id, 'ari'); assert.equal(o.venue_contact_id, 'els');
  assert.equal(o.venue_name, 'Elsewhere Chatroom'); assert.equal(o.venue_room, 'Chatroom');
  assert.deepEqual([o.promoter_name, o.promoter_company, o.promoter_email], ['Arianna', 'Elsewhere', 'a@x.com']);
});
test('radio is its own type of work, even as "Radio set"', () => {
  for (const x of ['Radio Show', 'radio', 'Radio set', 'radio mix']) assert.equal(D.normEngagement(x), 'radio', x);
  assert.equal(D.engagementLabel('radio'), 'Radio show');
});
test('pay per hour: total / DJs / hours; never $0, never from a 13 hour typo', () => {
  assert.equal(D.shareOf(400, 2), 200); assert.equal(D.shareOf(100, 3), 33.33); assert.equal(D.shareOf(null, 2), null); assert.equal(D.shareOf(100, 0), null);
  const b = { id: 'x', status: 'played', fee: 200, set_start: '23:00:00', set_end: '01:00:00' };
  assert.equal(D.hoursOf(b), 2); assert.equal(D.payPerHour(b, []), 100);
  assert.equal(D.payPerHour({ ...b, set_hours: 4 }, []), 50);              // typed hours win
  assert.equal(D.payPerHour({ ...b, no_fee: true, fee: 0 }, []), null);     // a comp has no rate
  assert.equal(D.payPerHour({ ...b, set_start: null }, []), null);
  assert.equal(D.hoursOf({ set_start: '12:00', set_end: '01:00' }), null); assert.equal(D.clockHours({ set_start: '12:00', set_end: '01:00' }), 13);
  assert.equal(D.payPerHour({ ...b, fee: null }, [{ booking_id: 'x', amount: 300 }]), 150); // % of bar, only the payment is known
  const st = D.payStats([b, { ...b, id: 'y', set_start: null, fee: 500 }, { ...b, id: 'z', no_fee: true, fee: 0 }, { ...b, id: 'q', status: 'cancelled' }], []);
  assert.deepEqual(st, { rate: 100, hours: 2, counted: 1, paidGigs: 2 });
});
test('percent, hours, payment type and venue type read the way people type them', () => {
  assert.equal(D.parsePercent('15%'), 15); assert.equal(D.parsePercent(0.15), 15); assert.equal(D.parsePercent('0'), null); assert.equal(D.parsePercent('150'), null);
  assert.equal(D.parseHours('2.5'), 2.5); assert.equal(D.parseHours('1:30'), 1.5); assert.equal(D.parseHours('90 min'), 1.5); assert.equal(D.parseHours('all night'), null);
  assert.deepEqual(['Flat fee', '10% of bar', 'door split', '$200 guarantee + 20%', 'hourly', 'Comp', 'free', 'pizza'].map(D.normPayType), ['flat', 'percent_bar', 'percent_door', 'guarantee_plus', 'hourly', 'comp', 'comp', 'other']);
  assert.deepEqual(['Club', 'Bar', 'DIY', 'wine bar', 'Radio station'].map(D.normVenueType), ['club', 'bar', 'diy', 'restaurant', 'radio']);
  assert.equal(D.payLabel({ pay_type: 'percent_bar', pay_percent: 10 }), '10% of bar'); assert.equal(D.payLabel({ no_fee: true }), 'Free gig'); assert.equal(D.payLabel({}), '');
});
const HX = ['Date', 'Event', 'Type', 'Venue', 'Stage', 'Venue type', 'Company', 'Promoter', 'Fee', 'Payment type', 'Percent', 'Set total', 'DJs', 'Hours', 'Paid', 'Paid on', 'Status'];
const imp = (rows, o = {}) => D.buildImport([HX, ...rows], D.guessMapping(HX), { today: '2026-12-26', ...o });
test('import: the new columns land, comp needs no fee, split fills the share', () => {
  const r = imp([
    ['2026-03-01', 'A', 'Radio show', 'Elsewhere', 'Loft', 'Club', 'Elsewhere', '', '', 'Flat fee', '', '400', '2', '2', '200', '3/20/2026', ''],
    ['2026-03-02', 'B', '', 'Bar X', '', 'Bar', '', '', '150', '% of bar', 0.1, '', '', '', '', 'later', 'Played'],
    ['2026-03-03', 'C', '', 'Y', '', '', '', '', '', 'Comp', '', '', '', '', '', '', ''],
  ]);
  const [a, b, c] = r.ready;
  assert.deepEqual([a.booking.engagement, a.booking.venue_room, a.venueType, a.booking.fee, a.booking.set_hours, a.paidAmount, a.paidOn], ['radio', 'Loft', 'club', 200, 2, 200, '2026-03-20']);
  assert.deepEqual([b.booking.pay_type, b.booking.pay_percent, b.booking.notes], ['percent_bar', 10, 'Payment date in sheet: later']);
  assert.deepEqual([c.booking.no_fee, c.booking.fee, c.booking.no_fee_reason, c.booking.pay_type], [true, 0, 'other', null]);
  assert.equal(new Set(r.ready.map((x) => Object.keys(x.booking).sort().join())).size, 1); // one shape: a bulk insert nulls a missing key
});
test('import again with new columns: blanks fill in, nothing already there changes, nothing doubles', () => {
  const st = { id: 's1', event_date: '2026-03-01', event_name: 'A', venue_name: 'Elsewhere Loft', fee: 100, city: null, engagement: 'dj_set', external_ref: 'imp:old', status: 'played', promoter_company: 'Mine' };
  const pays = [{ id: 'p1', booking_id: 's1', amount: 100, paid_on: '2026-03-01', method: 'from import' }];
  const row = ['2026-03-01', 'A', 'Radio show', 'Elsewhere', 'Loft', '', 'Elsewhere', 'Arianna', '999', 'Flat fee', '', '', '', '2', '100', '2026-03-20', ''];
  const r = imp([row], { existing: [st], payments: pays });
  assert.equal(r.ready.length, 0); assert.equal(r.duplicates.length, 1);
  assert.deepEqual(r.duplicates[0].fill, { booking: { set_hours: 2, pay_type: 'flat', engagement: 'radio', promoter_name: 'Arianna' }, payment: { id: 'p1', paid_on: '2026-03-20' } });
  assert.equal(imp([row], { existing: [{ ...st, set_hours: 2, pay_type: 'flat', engagement: 'radio', promoter_name: 'Ari' }], payments: [{ ...pays[0], paid_on: '2026-03-20' }] }).duplicates[0].fill, undefined);
  assert.equal(imp([row, row.map((x, i) => i === 3 ? 'Other Place' : x)], { existing: [st] }).ready.length, 1); // two gigs that day: only one is already in
  assert.equal(imp([row], { existing: [{ ...st, deleted_at: 'x', external_ref: 'imp:2026-03-01|elsewhere|a' }], existingRefs: new Set(['imp:2026-03-01|elsewhere|a']) }).duplicates[0].fill, undefined);
  const paidByHand = [{ ...pays[0], method: 'Venmo' }]; assert.equal(imp([row], { existing: [st], payments: paidByHand }).duplicates[0].fill.payment, undefined);
});
test('showsByMonth: played + confirmed, by kind, newest last; cancelled never counts', () => {
  const B = (d, e, s = 'played') => ({ event_date: d, engagement: e, status: s });
  const m = D.showsByMonth([B('2026-11-01', 'dj_set'), B('2026-11-09', 'radio'), B('2026-12-30', undefined, 'confirmed'), B('2026-12-01', 'hosting'), B('2026-12-02', 'dj_set', 'cancelled')], '2026-10', '2026-12', '2026-12-26');
  assert.deepEqual(m.map((x) => [x.ym, x.dj, x.radio, x.other, x.total, x.up]), [['2026-10', 0, 0, 0, 0, 0], ['2026-11', 1, 1, 0, 2, 0], ['2026-12', 1, 0, 1, 2, 1]]);
});
test('home counts Elsewhere once, whatever the stage', () => {
  const b = (id, r) => ({ id, status: 'played', event_date: '2026-03-01', venue_name: 'Elsewhere ' + r, venue_room: r, fee: 1 });
  assert.deepEqual(D.homeStats([b('1', 'Loft'), b('2', 'Chatroom')], [], '2026-12-26').venues, [{ name: 'Elsewhere', n: 2 }]);
});
test('tidyLists finds what needs a person', () => {
  const t = D.tidyLists([{ id: '1', status: 'played', venue_name: 'X', fee: 0 }, { id: '2', status: 'played', venue_name: 'X', venue_contact_id: 'v', fee: 0, no_fee: true, no_fee_reason: 'promo' }, { id: '3', status: 'played', fee: 5, set_start: '12:00', set_end: '01:00' }],
    [{ id: 'c', kind: 'venue', display_name: 'Jupiter Disco', company: 'Laila' }, { id: 'd', kind: 'person', display_name: 'Sam', company: 'Owls' }, { id: 'e', kind: 'person', display_name: 'Al', company: 'Owls', org_id: 'o' }]);
  assert.deepEqual([t.unlinked.map((b) => b.id), t.freeNoReason.map((b) => b.id), t.longSets.map((b) => b.id), t.personInCompany.map((c) => c.id), t.loosePeople.map((c) => c.id)], [['1'], ['1'], ['3'], ['c'], ['d']]);
});
test('history says what changed on the new fields', () => {
  assert.equal(D.describeActivity({ entity: 'booking', action: 'updated', changes: { pay_type: [null, 'percent_bar'], venue_room: [null, 'Loft'], booker_person_id: [null, 'x'] } }), 'Booking: payment type: — → % of bar; stage: — → Loft; person who booked you changed');
  assert.equal(D.describeActivity({ entity: 'contact', action: 'updated', changes: { rooms: [[], ['Loft', 'Hall']] } }), 'Contact: stages: — → Loft, Hall');
});
test('role boxes follow what the contact is, and never drop a saved role', () => {
  const codes = (k, s) => D.roleBoxes(k, s).map((x) => x[0]);
  assert.ok(!codes('person').includes('my collective') && !codes('person').includes('venue') && codes('person').includes('vendor'));
  assert.ok(codes('company').includes('my collective') && !codes('company').includes('artist')); assert.deepEqual(codes('venue', ['venue']), ['promoter', 'customer']);
  assert.deepEqual(D.roleBoxes('person', ['collective']).at(-1), ['collective', 'Collective']); // kept, visible
  assert.equal(D.contactRoleLabel('agent', 'company'), 'Agency'); assert.equal(D.contactRoleLabel('agent'), 'Agent'); assert.equal(D.contactRoleLabel('odd one'), 'Odd one');
  assert.equal(D.functionLabel('vendors'), 'Vendor coordinator');
  for (const w of ['Free gig', 'comp', 'free']) assert.equal(D.normPayType(w), 'comp');
});
test('dupePairs asks about the same contact twice, and only that', () => {
  const c = (id, kind, display_name, x = {}) => ({ id, kind, display_name, ...x });
  const P = D.dupePairs([c('1', 'venue', 'Elsewhere Loft'), c('2', 'venue', 'Elsewhere', { email: 'e@x.co' }), c('3', 'person', 'Ari T', { phone: '(555) 010-0999' }), c('4', 'person', 'Arianna', { phone: '+1 555 010 0999', email: 'a@x.co' }),
    c('5', 'person', 'Elsewhere'), c('6', 'company', 'Earthly Things'), c('7', 'company', 'Earthy Things'), c('8', 'company', 'Refuge', { deleted_at: 'x' }), c('9', 'venue', 'Refuge'), c('10', 'person', 'Sam'), c('11', 'person', 'Pam')]);
  assert.deepEqual(P.map((p) => [p.keep.id, p.drop.id, p.why, p.room]), [['2', '1', 'a stage of the other?', 'Loft'], ['4', '3', 'same phone', null], ['6', '7', 'nearly the same name', null]]);
  assert.equal(P[0].key, 'dupe:1:2');
});

// ---- export + email (assets/dj-share.js)
const X = await import('../assets/dj-share.js');
test('mail links: right app, everything encoded, a phone always gets its own mail app', () => {
  const m = { to: 'a+b@x.co', cc: 'c@x.co, d@x.co', subject: 'Loft & Co · 50%', body: 'Hi Bo,\n\nSee you?' }, p = (u) => new URL(u).searchParams;
  const g = X.mailUrl('gmail', m, { from: 'me@gmail.com' }); assert.ok(g.startsWith('https://mail.google.com/mail/?')); assert.ok(!/[+ ]/.test(g));
  assert.deepEqual([p(g).get('to'), p(g).get('cc'), p(g).get('su'), p(g).get('body'), p(g).get('authuser')], ['a+b@x.co', 'c@x.co,d@x.co', m.subject, m.body, 'me@gmail.com']);
  for (const [k, h] of [['outlook', 'outlook.live.com'], ['office365', 'outlook.office.com'], ['yahoo', 'compose.mail.yahoo.com']]) { const u = X.mailUrl(k, m); assert.equal(new URL(u).host, h); assert.equal(p(u).get('subject'), m.subject); assert.equal(p(u).get('body'), m.body); assert.equal(p(u).get('to'), m.to); }
  assert.equal(X.mailUrl('device', { to: 'a@x.co' }), 'mailto:a@x.co'); assert.ok(X.mailUrl('gmail', m, { phone: true }).startsWith('mailto:a%2Bb@x.co?')); assert.ok(/%0D%0A%0D%0ASee/.test(X.mailUrl('device', m)));
  assert.equal(X.mailUrl('device', { to: 'a@x.co?bcc=evil@x.co', subject: 's' }), 'mailto:a@x.co%3Fbcc%3Devil@x.co?subject=s'); // an address can't add fields
  assert.ok(X.isWebMail('gmail', false) && !X.isWebMail('gmail', true) && !X.isWebMail('device', false));
  assert.deepEqual(['a@gmail.com', 'a@hotmail.co.uk', 'a@yahoo.com', 'a@icloud.com', 'a@comewith.org', ''].map(X.guessMailApp), ['gmail', 'outlook', 'yahoo', 'device', '', '']);
});
test('csv: quotes what it must, disarms formulas, leaves handles, phones and amounts alone', () => {
  assert.equal(X.csvCell('=HYPERLINK("http://x","y")'), '"\'=HYPERLINK(""http://x"",""y"")"'); assert.equal(X.csvCell("+cmd|' /C calc'!A0"), "'+cmd|' /C calc'!A0"); assert.equal(X.csvCell('@SUM(A1)'), "'@SUM(A1)");
  for (const v of ['@refugenyc', '+1 (555) 010-0199', '-25.50', 'Ari Test']) assert.equal(X.csvCell(v), v); assert.equal(X.csvCell(-3), '-3'); assert.equal(X.csvCell(null), '');
  assert.equal(X.csvText(['A', 'B'], [['x,y', 'l1\nl2']]), '\ufeffA,B\r\n"x,y","l1\nl2"');
});
test('calendar file: the feed’s rules - times, midnight, holds, and nothing private', () => {
  const t = X.icsText([{ id: '1', status: 'confirmed', event_date: '2026-12-31', event_name: 'NYE, big', venue_name: 'Loft', city: 'NYC', set_start: '23:00:00', set_end: '01:30:00', fee: 777, notes: 'secret', promoter_name: 'Bo', promoter_email: 'bo@x.co' },
    { id: '2', status: 'hold', event_date: '2027-01-02', venue_name: 'Ø'.repeat(60) }, { id: '3', status: 'cancelled', event_date: '2027-01-02' }, { id: '4', status: 'confirmed', event_date: null }], { name: 'Ari' });
  assert.equal(t.split('BEGIN:VEVENT').length - 1, 2); assert.ok(/DTSTART:20261231T230000\r\nDTEND:20270101T013000/.test(t)); assert.ok(t.includes('SUMMARY:NYE\\, big @ Loft')); assert.ok(/DTSTART;VALUE=DATE:20270102\r\nDTEND;VALUE=DATE:20270103/.test(t));
  assert.ok(t.includes('[Hold] ') && !/777|secret|bo@x/.test(t)); assert.ok(t.split('\r\n').every((l) => new TextEncoder().encode(l).length <= 75)); assert.ok(t.replace(/\r\n /g, '').includes('Ø'.repeat(60)));
});
test('contact cards: names split, companies are companies, private notes stay out', () => {
  const v = X.vcfText([{ kind: 'person', display_name: 'Ari De Test', company: 'Loft; Inc', email: 'a@x.co', phone: '555', instagram: '@ari', notes: 'secret' }, { kind: 'venue', display_name: 'Elsewhere', city: 'Brooklyn' }]);
  assert.ok(v.includes('N:Test;Ari De;;;') && v.includes('ORG:Loft\\; Inc') && v.includes('URL:https://instagram.com/ari') && v.includes('N:;Elsewhere;;;;') === false && v.includes('N:Elsewhere;;;;') && v.includes('X-ABShowAs:COMPANY') && !v.includes('secret'));
  assert.equal(v.split('END:VCARD').length - 1, 2);
});
test('mail apps: the codes are the ones the database accepts', async () => {
  const sql = (await import('node:fs')).readFileSync(new URL('../supabase/migrations/319_dj_email_app.sql', import.meta.url), 'utf8');
  assert.deepEqual(X.MAIL_APPS.map((a) => a[0]), [...sql.match(/email_app in \(([^)]*)\)/)[1].matchAll(/'(\w+)'/g)].map((m) => m[1]));
});

// ---- help (assets/dj-help.js): every icon has a home, every step leads somewhere
const H = await import('../assets/dj-help.js');
const PAGE = (await import('node:fs')).readFileSync(new URL('../bookings.html', import.meta.url), 'utf8');
test('help: every info icon points at something that is on the page, once', () => {
  assert.deepEqual(H.TIPS.map((t) => t[0]).filter((id) => !PAGE.includes(`id="${id}"`)), []);
  assert.equal(new Set(H.TIPS.map((t) => t[0])).size, H.TIPS.length);
  for (const k of Object.keys(H.DRAWN)) assert.ok(PAGE.includes(`inf('${k}'`) || new RegExp(`: '${k}'`).test(PAGE), 'drawn tip not used: ' + k);
});
test('help: every step belongs to a phase, has instructions, and opens a real screen', () => {
  const steps = [...H.STEPS, H.HELP_STEP], ids = steps.map((s) => s.id);
  for (const s of H.STEPS) assert.ok(H.PHASES.some((p) => p[0] === s.phase), s.id);
  for (const s of steps) { assert.ok(s.how.length >= 3 && s.sum && s.name, s.id); const [tab] = s.go[0].split(':'); assert.ok(['new-booking', 'new-invoice', 'note'].includes(tab) || PAGE.includes(`data-tab="${tab}"`), s.go[0]); }
  for (const [id, text, o = {}] of H.TIPS) { assert.ok(text.length > 10 && text.length < 260, id); if (o.step) assert.ok(ids.includes(o.step), id + ' -> ' + o.step); }
});
