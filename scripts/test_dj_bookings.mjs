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
  assert.equal(g.people.length, 2); assert.deepEqual(g.people[0].rows, [0, 1]); assert.equal(g.people[0].name, 'Sam Lee');
  assert.equal(g.venues.length, 1); assert.equal(g.venues[0].name, 'Theø');
  assert.equal(D.personContact(g.people[1]).kind, 'company');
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
