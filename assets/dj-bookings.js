// assets/dj-bookings.js — the maths and parsing behind bookings.html (the DJ booking tool).
// Pure functions only: the page loads, renders and writes; every rule lives here and is tested by
// `node scripts/test_dj_bookings.mjs`.
//
// Rules:
//  * "Paid" is DERIVED: a played gig whose payments reach its fee. Never a stored status.
//  * Only CONFIRMED payments count (279). A payment Come With reports (confirmed_at null) is money the artist
//    has not yet confirmed receiving: it is listed for them to confirm, never added to received / paid.
//  * A null fee is "not set", never $0. Totals report how many gigs had no fee instead of counting zero.
//  * What a gig is WORTH is agreedOf(b): the fee if one was agreed, else what was actually invoiced for it
//    (b.billed = live sent/paid invoice totals, attached by the page from dj_invoices). Every money figure
//    (owed, booked, coming in, settle/paid) reads agreedOf, never b.fee directly, so an invoice counts the
//    moment it is sent - the back end's rule that a bill is a receivable until it is settled.
//  * Import never guesses a date: a row whose date cannot be read is HELD and listed, not imported.

export const STATUSES = ['inquiry', 'hold', 'confirmed', 'played', 'declined', 'cancelled'];
export const STAGES = [
  { key: 'inquiry', label: 'Inquiry' },
  { key: 'hold', label: 'Hold' },
  { key: 'confirmed', label: 'Confirmed' },
  { key: 'played', label: 'Played · to settle' },
  { key: 'paid', label: 'Paid / settled' },
  { key: 'closed', label: 'Declined / cancelled' },
];

const num = (v) => (v == null || v === '' ? null : Number(v));
export const agreedOf = (b) => { if (b && b.no_fee) return 0; const f = num(b && b.fee); if (f != null) return f; const v = num(b && b.billed); return v ? v : null; };
// Totals of each booking's live invoices (sent or paid; drafts and voids are not a claim on anyone).
export function billedByBooking(invoices) {
  const out = {};
  for (const i of invoices || []) {
    if (!i.booking_id || i.deleted_at || !['sent', 'paid'].includes(i.status)) continue;
    const t = (i.lines || []).reduce((s, l) => s + Math.round((Number(l.qty) || 0) * (Number(l.unit_price) || 0) * 100) / 100, 0);
    out[i.booking_id] = Math.round(((out[i.booking_id] || 0) + t) * 100) / 100;
  }
  return out;
}

export const isConfirmed = (p) => !!p && p.confirmed_at !== null;   // undefined (older rows, tests) = confirmed
export const isPendingCw = (p) => !!p && p.confirmed_at === null && !p.disputed_at;
export function paidOf(bookingId, payments) {
  let s = 0;
  for (const p of payments || []) if (p.booking_id === bookingId && isConfirmed(p)) s += Number(p.amount) || 0;
  return Math.round(s * 100) / 100;
}

export function balanceOf(b, paid) {
  const fee = agreedOf(b);
  if (fee == null) return null;
  return Math.round((fee - (paid || 0)) * 100) / 100;
}

export function stageOf(b, paid) {
  if (b.status === 'declined' || b.status === 'cancelled') return 'closed';
  if (b.status === 'played') {
    const bal = balanceOf(b, paid);
    return bal != null && bal <= 0 ? 'paid' : 'played';
  }
  return b.status;
}

// Money for one calendar year. booked = fees of confirmed/played gigs dated in the year;
// received = payments dated in the year; outstanding = what played gigs (any year) still owe.
export function yearTotals(bookings, payments, year) {
  const live = (bookings || []).filter((b) => !b.deleted_at);
  const inYear = (d) => d && String(d).slice(0, 4) === String(year);
  let booked = 0, bookedCount = 0, noFee = 0, received = 0, outstanding = 0, owedCount = 0;
  for (const b of live) {
    if (!['confirmed', 'played'].includes(b.status)) continue;
    if (inYear(b.event_date)) {
      const a = agreedOf(b); if (a == null) noFee++; else { booked += a; bookedCount++; }
    }
    if (b.status === 'played') {
      const bal = balanceOf(b, paidOf(b.id, payments));
      if (bal != null && bal > 0) { outstanding += bal; owedCount++; }
    }
  }
  const liveIds = new Set(live.map((b) => b.id));
  // Gig-date rule (Keith, 2026-12-21): a gig's money belongs to the GIG's date, whenever it was paid.
  const dateOf = Object.fromEntries(live.map((b) => [b.id, b.event_date]));
  for (const p of payments || []) if (liveIds.has(p.booking_id) && isConfirmed(p) && inYear(dateOf[p.booking_id])) received += Number(p.amount) || 0;
  const r = (x) => Math.round(x * 100) / 100;
  return { booked: r(booked), bookedCount, noFee, received: r(received), outstanding: r(outstanding), owedCount };
}

// ---------------------------------------------------------------- import

// CSV or TSV (a paste from a spreadsheet is TSV). Handles quoted fields, "" escapes, CRLF.
export function parseDelimited(text) {
  text = String(text || '').replace(/^﻿/, '');
  const first = text.split(/\r?\n/, 1)[0] || '';
  const delim = (first.match(/\t/g) || []).length > (first.match(/,/g) || []).length ? '\t' : ',';
  const rows = []; let row = [], cell = '', q = false;
  for (let i = 0; i < text.length; i++) {
    const c = text[i];
    if (q) {
      if (c === '"') { if (text[i + 1] === '"') { cell += '"'; i++; } else q = false; }
      else cell += c;
    } else if (c === '"' && cell === '') q = true;
    else if (c === delim) { row.push(cell); cell = ''; }
    else if (c === '\n' || c === '\r') {
      if (c === '\r' && text[i + 1] === '\n') i++;
      row.push(cell); rows.push(row); row = []; cell = '';
    } else cell += c;
  }
  if (cell !== '' || row.length) { row.push(cell); rows.push(row); }
  return rows.filter((r) => r.some((c) => String(c).trim() !== ''));
}

export const FIELDS = [
  { key: 'event_date', label: 'Date', re: /^(date|day|gig date|event date|show date|when)$/ },
  { key: 'event_name', label: 'Event', re: /^(event|event name|party|show|gig|name|title)$/ },
  { key: 'venue_name', label: 'Venue', re: /^(venue|club|location|place|room)$/ },
  { key: 'city', label: 'City', re: /^(city|town|market)$/ },
  { key: 'promoter_name', label: 'Promoter / contact', re: /^(promoter|contact|booker|booked by|client|host|promoter name|contact name)$/ },
  { key: 'promoter_company', label: 'Company', re: /^(company|org|organisation|organization|collective|agency)$/ },
  { key: 'promoter_email', label: 'Email', re: /^(email|e-mail|contact email|promoter email)$/ },
  { key: 'promoter_phone', label: 'Phone', re: /^(phone|tel|mobile|cell|number)$/ },
  { key: 'fee', label: 'Fee', re: /^(fee|rate|pay|price|amount|guarantee|fee \(\$\)|total)$/ },
  { key: 'paid', label: 'Paid (amount or yes/no)', re: /^(paid|received|amount paid|paid\?|payment)$/ },
  { key: 'status', label: 'Status', re: /^(status|stage|state|confirmed\?)$/ },
  { key: 'set_time', label: 'Set time', re: /^(set|set time|time|slot|set times)$/ },
  { key: 'notes', label: 'Notes', re: /^(notes|note|comments|details|info)$/ },
  { key: 'engagement', label: 'Type (DJ set, hosting…)', re: /^(type|kind|engagement|work|gig type)$/ },
];

// Header index for each field, or -1. Each column is used at most once.
export function guessMapping(headers) {
  const h = headers.map((x) => String(x || '').trim().toLowerCase().replace(/\s+/g, ' '));
  const used = new Set(), map = {};
  for (const f of FIELDS) {
    const i = h.findIndex((x, j) => !used.has(j) && f.re.test(x));
    map[f.key] = i; if (i >= 0) used.add(i);
  }
  return map;
}

const MONTHS = { jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, sept: 9, oct: 10, nov: 11, dec: 12 };
const pad = (n) => String(n).padStart(2, '0');
function ymd(y, m, d) {
  if (y < 100) y += 2000;
  const dt = new Date(Date.UTC(y, m - 1, d));
  if (dt.getUTCFullYear() !== y || dt.getUTCMonth() !== m - 1 || dt.getUTCDate() !== d) return null;
  return `${y}-${pad(m)}-${pad(d)}`;
}

// Returns 'YYYY-MM-DD' or null. US order (M/D/Y) for slashed dates; a year is required
// (a yearless "Dec 5" is ambiguous across a multi-year sheet, so it is held, not guessed).
export function parseDate(v) {
  if (v == null || v === '') return null;
  if (v instanceof Date) return isNaN(v) ? null : ymd(v.getFullYear(), v.getMonth() + 1, v.getDate());
  if (typeof v === 'number' && v > 20000 && v < 80000) { // Excel serial
    const dt = new Date(Date.UTC(1899, 11, 30) + v * 864e5);
    return ymd(dt.getUTCFullYear(), dt.getUTCMonth() + 1, dt.getUTCDate());
  }
  const s = String(v).trim().replace(/^(mon|tue|tues|wed|thu|thur|thurs|fri|sat|sun)[a-z]*,?\s+/i, '');
  let m;
  if ((m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/))) return ymd(+m[1], +m[2], +m[3]);
  if ((m = s.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{2,4})$/))) return ymd(+m[3], +m[1], +m[2]);
  const mon = (w) => MONTHS[w.slice(0, 3).toLowerCase()] || null;
  if ((m = s.match(/^([a-z]{3,9})\.?\s+(\d{1,2})(?:st|nd|rd|th)?,?\s+(\d{4})$/i)) && mon(m[1]))
    return ymd(+m[3], mon(m[1]), +m[2]);
  if ((m = s.match(/^(\d{1,2})(?:st|nd|rd|th)?\s+([a-z]{3,9})\.?,?\s+(\d{4})$/i)) && mon(m[2]))
    return ymd(+m[3], mon(m[2]), +m[1]);
  return null;
}

// '$1,200.50' -> 1200.5; '' / 'tbd' / 'free?' -> null; '0' -> 0.
export function parseMoney(v) {
  if (v == null) return null;
  if (typeof v === 'number') return isFinite(v) ? Math.round(v * 100) / 100 : null;
  const s = String(v).trim().replace(/[$€£,\s]|usd/gi, '');
  if (!/^-?\d+(\.\d+)?$/.test(s)) return null;
  return Math.round(Number(s) * 100) / 100;
}

export function normStatus(v) {
  const s = String(v || '').trim().toLowerCase();
  if (!s) return null;
  if (/cancel/.test(s)) return 'cancelled';
  if (/declin|pass|no$|^no\b|lost/.test(s)) return 'declined';
  if (/inquir|enquir|request|lead|pending|asked/.test(s)) return 'inquiry';
  if (/hold|tentative|pencil/.test(s)) return 'hold';
  if (/play|done|complete|past|paid/.test(s)) return 'played';
  if (/confirm|booked|yes|signed|contract/.test(s)) return 'confirmed';
  return null;
}

const keyPart = (s) => String(s || '').toLowerCase().normalize('NFKD').replace(/[̀-ͯ]/g, '').replace(/[^a-z0-9]+/g, '');
export function importRef(b) { return 'imp:' + [b.event_date, keyPart(b.venue_name), keyPart(b.event_name)].join('|'); }

function parseSetTime(v) {
  const m = String(v || '').match(/(\d{1,2})(?::(\d{2}))?\s*(am|pm)?\s*(?:-|–|to)\s*(\d{1,2})(?::(\d{2}))?\s*(am|pm)?/i);
  if (!m) return {};
  const t = (h, mm, ap) => { h = +h; if (ap) { ap = ap.toLowerCase(); if (ap === 'pm' && h < 12) h += 12; if (ap === 'am' && h === 12) h = 0; } return h > 23 ? null : `${pad(h)}:${pad(+(mm || 0))}`; };
  return { set_start: t(m[1], m[2], m[3] || m[6]), set_end: t(m[4], m[5], m[6]) };
}

// rows: array of arrays (header row first). Returns { ready, held, duplicates }.
//   ready[i] = { booking, paidAmount }   (paidAmount null = no payment row to create)
//   held[i]  = { line, values, reason }
// existingRefs: Set of external_ref already stored (incl. deleted) - those count as duplicates.
export function buildImport(rows, mapping, { today, existingRefs = new Set() } = {}) {
  const ready = [], held = [], duplicates = [];
  const seen = new Set();
  const get = (r, k) => (mapping[k] >= 0 ? r[mapping[k]] : undefined);
  const str = (v) => { const s = v == null ? '' : String(v).trim(); return s || null; };
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i], line = i + 1;
    const rawDate = get(r, 'event_date');
    const event_date = parseDate(rawDate);
    if (!event_date) { held.push({ line, values: r, reason: rawDate ? `can't read the date "${rawDate}"` : 'no date' }); continue; }
    const b = {
      event_date,
      event_name: str(get(r, 'event_name')), venue_name: str(get(r, 'venue_name')), city: str(get(r, 'city')),
      promoter_name: str(get(r, 'promoter_name')), promoter_company: str(get(r, 'promoter_company')),
      promoter_email: str(get(r, 'promoter_email'))?.toLowerCase() || null, promoter_phone: str(get(r, 'promoter_phone')),
      notes: str(get(r, 'notes')), source: 'import', engagement: normEngagement(get(r, 'engagement')) || 'dj_set',
      ...parseSetTime(get(r, 'set_time')),
    };
    if (!b.event_name && !b.venue_name) { held.push({ line, values: r, reason: 'no event or venue name' }); continue; }
    const rawFee = get(r, 'fee');
    b.fee = parseMoney(rawFee);
    if (b.fee == null && str(rawFee) && !/^(tbd|tba|\?|-|n\/a)$/i.test(String(rawFee).trim())) {
      b.notes = [b.notes, `Fee in sheet: ${String(rawFee).trim()}`].filter(Boolean).join('\n');
    }
    b.status = normStatus(get(r, 'status')) || (today && event_date < today ? 'played' : 'confirmed');
    // Paid: an amount, or yes/no. "yes" means the whole fee - only when a fee is known.
    let paidAmount = null;
    const rawPaid = get(r, 'paid');
    const pm = parseMoney(rawPaid);
    if (pm != null && pm > 0) paidAmount = pm;
    else if (/^(y|yes|paid|true|x|✓|✔)$/i.test(String(rawPaid || '').trim())) {
      if (b.fee != null && b.fee > 0) paidAmount = b.fee;
      else b.notes = [b.notes, 'Marked paid in sheet, amount unknown'].filter(Boolean).join('\n');
    }
    if (paidAmount != null && b.status !== 'played' && today && event_date < today) b.status = 'played';
    b.external_ref = importRef(b);
    if (existingRefs.has(b.external_ref) || seen.has(b.external_ref)) { duplicates.push({ line, booking: b }); continue; }
    seen.add(b.external_ref);
    ready.push({ booking: b, paidAmount });
  }
  return { ready, held, duplicates };
}

export function fmtMoney(v) {
  if (v == null) return '—';
  const n = Number(v);
  return (n < 0 ? '−$' : '$') + Math.abs(n).toLocaleString('en-US', { minimumFractionDigits: n % 1 ? 2 : 0, maximumFractionDigits: 2 });
}

// ---------------------------------------------------------------- engagement + home

export const ENGAGEMENTS = [
  { key: 'dj_set', label: 'DJ set' },
  { key: 'live', label: 'Live / performance' },
  { key: 'hosting', label: 'Hosting' },
  { key: 'production', label: 'Production' },
  { key: 'other', label: 'Other work' },
];
export const engagementLabel = (k) => (ENGAGEMENTS.find((e) => e.key === k) || ENGAGEMENTS[0]).label;
export function normEngagement(v) {
  const s = String(v || '').trim().toLowerCase();
  if (!s) return null;
  if (/dj|set|b2b|mix/.test(s)) return 'dj_set';
  if (/live|perform|pa\b/.test(s)) return 'live';
  if (/host|mc/.test(s)) return 'hosting';
  if (/produc|crew|sound|tech/.test(s)) return 'production';
  return 'other';
}

const ymOf = (d) => String(d).slice(0, 7);
function addMonths(ym, n) { let [y, m] = ym.split('-').map(Number); m += n; while (m < 1) { m += 12; y--; } while (m > 12) { m -= 12; y++; } return `${y}-${pad(m)}`; }
const daysBetween = (a, b) => Math.round((Date.parse(b + 'T00:00:00Z') - Date.parse(a + 'T00:00:00Z')) / 864e5);

// Everything the Home screen shows, from the same rows the other tabs use.
export function homeStats(bookings, payments, today) {
  const live = (bookings || []).filter((b) => !b.deleted_at);
  const year = today.slice(0, 4);
  const played = live.filter((b) => b.status === 'played');
  const playedYear = played.filter((b) => b.event_date && b.event_date.startsWith(year));
  const djYear = playedYear.filter((b) => (b.engagement || 'dj_set') === 'dj_set').length;
  const t = yearTotals(live, payments, year);

  const upcoming = live.filter((b) => b.event_date && b.event_date >= today && ['inquiry', 'hold', 'confirmed'].includes(b.status))
    .sort((a, b) => a.event_date.localeCompare(b.event_date));
  const next = upcoming.find((b) => b.status === 'confirmed') || null;

  // Rolling 12 months ending this month, newest at the right.
  const endYm = ymOf(today), months = [];
  for (let i = 11; i >= 0; i--) months.push({ ym: addMonths(endYm, -i), gigs: 0, dj: 0, received: 0 });
  const idx = Object.fromEntries(months.map((m, i) => [m.ym, i]));
  for (const b of played) { const i = idx[ymOf(b.event_date || '')]; if (i != null) { months[i].gigs++; if ((b.engagement || 'dj_set') === 'dj_set') months[i].dj++; } }
  const liveIds = new Set(live.map((b) => b.id));
  const gigDate = Object.fromEntries(live.map((b) => [b.id, b.event_date || '']));
  for (const p of payments || []) { if (!liveIds.has(p.booking_id) || !isConfirmed(p)) continue; const i = idx[ymOf(gigDate[p.booking_id])]; if (i != null) months[i].received = Math.round((months[i].received + Number(p.amount)) * 100) / 100; }

  // What needs the artist, most urgent first.
  const needs = [];
  const byId = Object.fromEntries(live.map((b) => [b.id, b]));
  for (const p of payments || []) {
    if (!byId[p.booking_id]) continue;
    if (isPendingCw(p)) needs.push({ b: byId[p.booking_id], p, kind: 'confirm', rank: -1, text: `Come With reports paying you ${fmtMoney(p.amount)} — confirm you received it` });
    else if (p.disputed_at) needs.push({ b: byId[p.booking_id], p, kind: 'disputed', rank: 1, text: `You flagged ${fmtMoney(p.amount)} as not received — waiting on Come With` });
  }
  for (const b of live) {
    const paid = paidOf(b.id, payments), bal = balanceOf(b, paid);
    if (b.status === 'inquiry') needs.push({ b, kind: 'reply', rank: 0, text: b.source === 'request' ? 'New request from your profile — reply' : 'Inquiry waiting on you' });
    else if (b.status === 'confirmed' && b.event_date && b.event_date < today) needs.push({ b, kind: 'mark', rank: 1, text: 'Already happened — mark it played' });
    else if (b.status === 'played' && bal != null && bal > 0) needs.push({ b, kind: 'owed', rank: 2, text: `${fmtMoney(bal)} still owed` });
    else if (b.status === 'played' && agreedOf(b) == null) needs.push({ b, kind: 'fee', rank: 3, text: 'Played — record what you were paid' });
    else if (b.status === 'confirmed' && b.deposit_due && b.deposit_amount && paid < Number(b.deposit_amount) && daysBetween(today, b.deposit_due) <= 7)
      needs.push({ b, kind: 'deposit', rank: 3, text: `Deposit ${fmtMoney(b.deposit_amount)} due ${b.deposit_due < today ? 'and late' : 'soon'}` });
    else if (b.status === 'confirmed' && b.event_date && b.event_date >= today && agreedOf(b) == null) needs.push({ b, kind: 'fee', rank: 4, text: 'No fee agreed yet' });
  }
  needs.sort((x, y) => x.rank - y.rank || String(x.b.event_date || '').localeCompare(String(y.b.event_date || '')));

  // Where they've played (all time, played only), by venue then city.
  const venues = {}, cities = {};
  for (const b of played) {
    if (b.venue_name) venues[b.venue_name] = (venues[b.venue_name] || 0) + 1;
    if (b.city) cities[b.city] = (cities[b.city] || 0) + 1;
  }
  const top = (o) => Object.entries(o).sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0])).map(([name, n]) => ({ name, n }));
  const firstDate = played.map((b) => b.event_date).filter(Boolean).sort()[0] || null;

  return {
    year, playedYear: playedYear.length, djYear, otherYear: playedYear.length - djYear,
    received: t.received, outstanding: t.outstanding, owedCount: t.owedCount,
    next, daysToNext: next ? daysBetween(today, next.event_date) : null, upcoming,
    months, needs, venues: top(venues), cities: top(cities),
    allTime: { played: played.length, venues: Object.keys(venues).length, since: firstDate },
  };
}

// How complete the public profile is. Each item: done, and what to do about it.
export function profileChecklist(p, { publicGigs = 0 } = {}) {
  const items = [
    { key: 'photo', label: 'Profile photo', done: !!p.photo_url },
    { key: 'bio', label: 'A bio of a few lines', done: (p.bio || '').trim().length >= 80 },
    { key: 'instagram', label: 'Instagram', done: !!p.instagram },
    { key: 'soundcloud', label: 'SoundCloud (so people can hear you)', done: !!p.soundcloud },
    { key: 'gigs', label: '3+ gigs showing on your profile', done: publicGigs >= 3 },
    { key: 'book', label: '“Book me” button switched on', done: !!p.booking_requests_open },
  ];
  return { items, done: items.filter((i) => i.done).length, total: items.length };
}

// ---------------------------------------------------------------- future earnings, list groups, invoices, contacts

// Upcoming money: confirmed gigs with a fee (minus what's already in), plus what holds / inquiries would add.
export function futureEarnings(bookings, payments, today) {
  let confirmed = 0, confirmedCount = 0, pending = 0, pendingCount = 0, noFee = 0;
  for (const b of (bookings || []).filter((x) => !x.deleted_at && x.event_date && x.event_date >= today)) {
    const live = ['confirmed', 'hold', 'inquiry'].includes(b.status);
    if (!live) continue;
    const a = agreedOf(b);
    if (a == null) { if (b.status === 'confirmed') noFee++; continue; }
    const left = Math.max(0, a - paidOf(b.id, payments));
    if (b.status === 'confirmed') { confirmed += left; if (a > 0) confirmedCount++; }
    else { pending += a; pendingCount++; }
  }
  const r = (x) => Math.round(x * 100) / 100;
  return { confirmed: r(confirmed), confirmedCount, pending: r(pending), pendingCount, noFee };
}

// Which list section a booking belongs in (Bookings tab).
export const GROUPS = [
  { key: 'reply', label: 'Waiting on you', hint: 'Inquiries and holds to answer' },
  { key: 'upcoming', label: 'Coming up', hint: 'Confirmed' },
  { key: 'settle', label: 'To settle', hint: 'Played but not fully paid, or not marked played yet' },
  { key: 'history', label: 'History', hint: 'Played and settled' },
  { key: 'closed', label: 'Declined & cancelled', hint: '' },
];
export function groupOf(b, paid, today) {
  if (b.status === 'declined' || b.status === 'cancelled') return 'closed';
  if (b.status === 'inquiry' || b.status === 'hold') return 'reply';
  if (b.status === 'confirmed') return b.event_date && b.event_date < today ? 'settle' : 'upcoming';
  const bal = balanceOf(b, paid);
  return agreedOf(b) == null || (bal != null && bal > 0) ? 'settle' : 'history';
}

// Invoice arithmetic - mirrors invoice-doc/template.ts computeTotals() for what the artist tool can make
// (no discounts, no tax). The emailed PDF is computed there; this is only so the editor shows the same number.
export function invoiceTotals(lines, payments) {
  const r = (x) => Math.round((x + Number.EPSILON) * 100) / 100;
  let total = 0;
  for (const l of lines || []) total += r((Number(l.qty) || 0) * (Number(l.unit_price) || 0));
  total = r(total);
  const paid = r((payments || []).reduce((t, p) => t + (Number(p.amount) || 0), 0));
  return { total, paid, balance: r(total - paid) };
}

// Contact search: name, company, email, phone, instagram; best (prefix) matches first.
export function searchContacts(contacts, q) {
  const s = String(q || '').trim().toLowerCase();
  const live = (contacts || []).filter((c) => !c.deleted_at);
  if (!s) return live.slice().sort((a, b) => a.display_name.localeCompare(b.display_name));
  const scored = [];
  for (const c of live) {
    const hay = [c.display_name, c.company, c.email, c.phone, c.instagram].map((x) => String(x || '').toLowerCase());
    if (!hay.some((h) => h.includes(s))) continue;
    scored.push({ c, k: hay[0].startsWith(s) ? 0 : hay.some((h) => h.startsWith(s)) ? 1 : 2 });
  }
  return scored.sort((a, b) => a.k - b.k || a.c.display_name.localeCompare(b.c.display_name)).map((x) => x.c);
}
// Possible duplicate before creating: same email, or same name.
export function findDuplicateContact(contacts, { display_name, email }) {
  const e = String(email || '').trim().toLowerCase(), n = String(display_name || '').trim().toLowerCase();
  return (contacts || []).find((c) => !c.deleted_at && ((e && (c.email || '').toLowerCase() === e) || (n && c.display_name.toLowerCase() === n))) || null;
}

// "What fans see" editor. shown = v_artist_gigs rows; eventGigs = dj_event_gigs() (Come With gigs incl. hidden).
// Returns the rows that could be added, each with why it can or cannot be.
export function fanCandidates(bookings, shown, eventGigs) {
  const shownBooking = new Set(shown.filter((g) => g.booking_id).map((g) => g.booking_id));
  const shownEvent = new Set(shown.filter((g) => g.event_id).map((g) => g.event_id));
  const announced = new Set((eventGigs || []).map((g) => g.event_id));
  const out = [];
  for (const g of eventGigs || []) if (g.hidden) out.push({ kind: 'event', id: g.event_id, name: g.event_name, date: g.event_date, venue: g.venue_name, can: true });
  for (const b of bookings || []) {
    if (b.deleted_at || shownBooking.has(b.id) || !b.event_date || !['confirmed', 'played'].includes(b.status)) continue;
    if (b.come_with_event_id && shownEvent.has(b.come_with_event_id)) continue;   // already on via the Come With event
    if (b.come_with_event_id && announced.has(b.come_with_event_id)) continue;   // hidden Come With gig: listed above
    const locked = b.come_with_event_id && !announced.has(b.come_with_event_id);
    out.push({ kind: 'booking', id: b.id, name: b.event_name || b.venue_name, date: b.event_date, venue: b.venue_name,
      can: !locked, why: locked ? 'Come With hasn’t announced this event yet' : null });
  }
  return out.sort((a, b) => String(b.date).localeCompare(String(a.date)));
}

// ---------------------------------------------------------------- costs + profit & loss (280)
// Category names follow the back end's expense categories where they fit, so the two read the same.
export const COST_CATEGORIES = ['Travel', 'Equipment', 'Software', 'Music', 'Marketing', 'Contractors',
  'Meals / Event Supplies', 'Platform fees', 'Professional Development', 'Other'];
const r2 = (x) => Math.round((x + Number.EPSILON) * 100) / 100;
export function costsOf(bookingId, costs) {
  return r2((costs || []).filter((c) => c.booking_id === bookingId && !c.deleted_at).reduce((s, c) => s + (Number(c.amount) || 0), 0));
}
// Net for one gig: CONFIRMED money in minus its costs.
export function gigNet(b, payments, costs) {
  const received = paidOf(b.id, payments), cost = costsOf(b.id, costs);
  return { received, costs: cost, net: r2(received - cost) };
}
// ---------------------------------------------------------------- reason codes (284)
// The DB CHECKs hold the same codes; a label lives only here. Add a code = add it in BOTH places.
export const REASONS = {
  declined: [['date_taken', 'Already booked that date'], ['fee_too_low', 'Fee too low'], ['not_a_fit', 'Not the right fit'],
    ['too_far', 'Too far / travel'], ['no_response', 'They stopped replying'], ['other', 'Other']],
  cancelled: [['event_cancelled', 'Event was cancelled'], ['promoter_cancelled', 'Promoter cancelled me'], ['artist_cancelled', 'I cancelled'],
    ['rescheduled', 'Moved to another date'], ['emergency', 'Illness / emergency'], ['other', 'Other']],
  void: [['mistake', 'Made in error'], ['replaced', 'Replaced by a new invoice'], ['gig_cancelled', 'Gig was cancelled'],
    ['paid_another_way', 'Paid another way'], ['other', 'Other']],
  dispute: [['nothing_arrived', 'Nothing arrived'], ['wrong_amount', 'Wrong amount arrived'], ['other', 'Other']],
  // 293: why a gig is played for no fee on purpose.
  nofee: [['favor', 'Favor for a friend'], ['promo', 'Promo / exposure'], ['own_event', 'My own event'], ['benefit', 'Benefit / charity'],
    ['showcase', 'Showcase / audition'], ['practice', 'Open decks / practice'], ['other', 'Other']],
};
export const reasonLabel = (code) => { for (const k in REASONS) for (const [c, l] of REASONS[k]) if (c === code) return l; return code || ''; };
// A status that needs a reason before it can be saved.
export const statusNeedsReason = (s) => s === 'declined' || s === 'cancelled';

// One line of history in plain words. Field names are mapped; anything unmapped is shown as-is.
const FIELD = { status: 'status', fee: 'fee', event_date: 'date', event_name: 'event', venue_name: 'venue', city: 'city', set_start: 'set start',
  set_end: 'set end', show_start: 'show start', show_end: 'show end', promoter_name: 'contact', promoter_company: 'company', promoter_email: 'email',
  promoter_phone: 'phone', deposit_amount: 'deposit', deposit_due: 'deposit due', notes: 'notes', is_public: 'on profile', engagement: 'type of work',
  amount: 'amount', paid_on: 'date', method: 'how', confirmed_at: 'confirmed', disputed_at: 'not received', sent_at: 'sent', viewed_at: 'viewed',
  category: 'category', cost_date: 'date', description: 'what', due_date: 'due', bill_to_name: 'bill to', bill_to_email: 'bill-to email', lines: 'lines',
  client_contact_id: 'customer', no_fee: 'no fee', no_fee_reason: 'no-fee reason', no_fee_note: 'no-fee note', contact_id: 'who booked you', venue_contact_id: 'venue', display_name: 'name', email: 'email', phone: 'phone' };
const HIDE = new Set(['status_reason', 'status_note', 'void_reason', 'void_note', 'dispute_reason', 'dispute_note', 'cw_expense_id', 'invoice_id', 'deleted_at', 'come_with_event_id', 'external_ref', 'source', 'request_message', 'reference', 'to_come_with', 'contact_id', 'venue_contact_id', 'client_contact_id', 'paid_at']);
const show = (k, v) => v == null || v === '' ? '—' : k === 'no_fee' ? (v ? 'yes' : 'no') : k === 'no_fee_reason' ? reasonLabel(v) : /fee|amount|deposit_amount/.test(k) ? fmtMoney(v) : k === 'is_public' ? (v ? 'yes' : 'no') : /_at$/.test(k) ? String(v).slice(0, 10) : k === 'lines' ? 'edited' : String(v);
export function describeActivity(a) {
  const what = { booking: 'Booking', payment: 'Payment', invoice: 'Invoice', cost: 'Cost', contact: 'Contact', link: 'Social link', person: 'Person tagged' }[a.entity] || a.entity;
  if (a.action !== 'updated') return `${what} ${a.action}`;
  const parts = Object.entries(a.changes || {}).filter(([k]) => !HIDE.has(k)).map(([k, [o, n]]) => k === 'lines' ? 'lines edited' : `${FIELD[k] || k.replace(/_/g, ' ')}: ${show(k, o)} → ${show(k, n)}`);
  const ids = Object.keys(a.changes || {}).filter((k) => ['contact_id', 'venue_contact_id', 'client_contact_id'].includes(k)).map((k) => `${FIELD[k]} changed`);
  return `${what}: ${[...parts, ...ids].join('; ') || 'updated'}`;
}

// ---------------------------------------------------------------- import template
// Every header here is one guessMapping() recognises, so a filled-in template maps with no fixing (tested).
export const IMPORT_TEMPLATE = [
  ['Date', 'Event', 'Venue', 'City', 'Promoter', 'Company', 'Email', 'Phone', 'Fee', 'Paid', 'Status', 'Set time', 'Type', 'Notes'],
  ['2026-03-14', 'Spring Thing', 'Elsewhere', 'Brooklyn', 'Sam Lee', 'Night Owls', 'sam@example.com', '555-0100', '400', '400', 'Played', '11pm-1am', 'DJ set', 'Paid by Venmo'],
  ['2026-04-02', 'Warehouse Party', 'Knockdown Center', 'Queens', 'Alex Kim', '', 'alex@example.com', '', '600', '200', 'Confirmed', '1am-3am', 'DJ set', 'Deposit received'],
];

// ---------------------------------------------------------------- money filters (range + gigs) - 2026-12-21
// A month range 'YYYY-MM'..'YYYY-MM' inclusive.
export function monthsBetween(from, to) {
  const out = []; let [y, m] = from.split('-').map(Number); const [ty, tm] = to.split('-').map(Number);
  while (y < ty || (y === ty && m <= tm)) { out.push(`${y}-${String(m).padStart(2, '0')}`); if (++m > 12) { m = 1; y++; } if (out.length > 600) break; }
  return out;
}
// GIG-DATE basis (Keith, 2026-12-21: "each event revenue and cost must be logged for the same date"). Everything tied
// to a gig - what it is worth, what has been paid for it, what it cost - sits on the GIG's date, so a month shows each
// gig whole and moving a gig's date moves all of its money with it. Only business costs (no gig) use their own date.
// A gig is worth its agreed fee, else what was invoiced, else what was paid; a declined / cancelled gig is worth only
// what was actually paid. Owed = worth - paid on played gigs. Unconfirmed Come With payments are 'pending', not paid.
export const EARNING = ['confirmed', 'played'];
export function gigMoney(b, payments, costs) {
  const received = paidOf(b.id, payments), cost = costsOf(b.id, costs), agreed = agreedOf(b), earning = EARNING.includes(b.status);
  const pending = r2((payments || []).filter((p) => p.booking_id === b.id && isPendingCw(p)).reduce((s, p) => s + (Number(p.amount) || 0), 0));
  const earned = earning ? r2(Math.max(agreed ?? 0, received)) : received;
  const owed = b.status === 'played' && agreed != null ? r2(Math.max(0, agreed - received)) : 0;
  return { earned, received, pending, costs: cost, owed, profit: r2(earned - cost), noValue: earning && agreed == null && !received };
}
export function rangePL(bookings, payments, costs, from, to, gigIds) {
  const live = (bookings || []).filter((b) => !b.deleted_at && (!gigIds || gigIds.has(b.id)));
  const ms = monthsBetween(from, to), idx = Object.fromEntries(ms.map((m, i) => [m, i]));
  const Z = () => ({ earned: 0, received: 0, pending: 0, costs: 0, owed: 0, profit: 0 });
  const months = ms.map((ym) => ({ ym, ...Z(), business: 0, gigs: [] })), tot = { ...Z(), business: 0 };
  const add = (o, g) => { for (const k of ['earned', 'received', 'pending', 'costs', 'owed', 'profit']) o[k] = r2(o[k] + (g[k] || 0)); };
  const byGig = [];
  for (const b of live) {
    const i = idx[String(b.event_date || '').slice(0, 7)]; if (i == null) continue;
    const g = { id: b.id, b, ...gigMoney(b, payments, costs) };
    if (!EARNING.includes(b.status) && !g.received && !g.costs) continue; // an inquiry / declined gig with no money is not money
    months[i].gigs.push(g); add(months[i], g); add(tot, g); byGig.push(g);
  }
  if (!gigIds) for (const c of costs || []) {
    if (c.deleted_at || c.booking_id) continue;
    const i = idx[String(c.cost_date || '').slice(0, 7)]; if (i == null) continue;
    const a = Number(c.amount) || 0, g = { costs: a, profit: -a };
    months[i].business = r2(months[i].business + a); add(months[i], g); add(tot, g); tot.business = r2(tot.business + a);
  }
  for (const m of months) {
    m.gigs.sort((x, y) => String(x.b.event_date).localeCompare(String(y.b.event_date)));
    if (m.business) m.gigs.push({ id: null, b: null, earned: 0, received: 0, pending: 0, costs: m.business, owed: 0, profit: -m.business });
  }
  byGig.sort((x, y) => String(y.b.event_date).localeCompare(String(x.b.event_date)));
  return { ...tot, businessCosts: tot.business, months, byGig };
}

// ---------------------------------------------------------------- import: match rows to contacts - 2026-12-21
// Auto-match ONLY on something that identifies: the same email, the same phone, or the same name with nothing that
// contradicts it (two different emails, two different cities). Anything merely similar is a SUGGESTION a person picks:
// a wrong link moves a gig's money and history onto somebody else.
export const normName = (s) => String(s || '').normalize('NFKD').replace(/[̀-ͯ]/g, '').toLowerCase().replace(/&/g, ' and ').replace(/['’]/g, '').replace(/[^\p{L}\p{N}]+/gu, ' ').trim();
const phoneKey = (p) => { const d = String(p || '').replace(/\D/g, ''); return d.length >= 10 ? d.slice(-10) : ''; };
const lc = (s) => String(s || '').trim().toLowerCase();
const NYC = new Set(['new york', 'new york city', 'nyc', 'ny', 'new york ny', 'manhattan', 'brooklyn', 'brooklyn ny', 'bk', 'queens', 'queens ny', 'bronx', 'the bronx', 'staten island', 'ridgewood', 'bushwick', 'williamsburg', 'long island city']);
const cityKey = (c) => { const n = normName(c); return NYC.has(n) ? 'nyc' : n; };
const cityOk = (a, b) => !cityKey(a) || !cityKey(b) || cityKey(a) === cityKey(b);
// 0..1: shared letter pairs, or 0.8 when one name's words are all inside the other's ("Sam" / "Sam Lee").
export function similarity(a, b) {
  a = normName(a); b = normName(b); if (!a || !b) return 0; if (a === b) return 1;
  const A = a.split(' '), B = b.split(' '), [s, l] = A.length <= B.length ? [A, B] : [B, A];
  if (s.join('').length >= 3 && s.every((w) => l.includes(w))) return 0.8;
  const pairs = (x) => { x = x.replace(/ /g, ''); const o = []; for (let i = 0; i < x.length - 1; i++) o.push(x.slice(i, i + 2)); return o; };
  const p = pairs(a), q = pairs(b), n = p.length + q.length; let hit = 0;
  for (const x of p) { const i = q.indexOf(x); if (i >= 0) { hit++; q.splice(i, 1); } }
  return n ? (2 * hit) / n : 0;
}
const top = (list, score, min) => list.map((c) => ({ c, s: score(c) })).filter((x) => x.s >= min).sort((a, b) => b.s - a.s).slice(0, 4).map((x) => x.c.id);
const only = (list) => (list.length === 1 ? list[0] : null);

// p = { name, company, email, phone } -> { id, how } (auto) or { suggest: [ids] }
export function matchPerson(p, contacts) {
  const live = (contacts || []).filter((c) => !c.deleted_at && c.kind !== 'venue');
  const label = p.name || p.company, n = normName(label);
  const pick = (list) => only(list) || only(list.filter((c) => n && normName(c.display_name) === n));
  const e = lc(p.email), ph = phoneKey(p.phone);
  const byE = e ? live.filter((c) => lc(c.email) === e) : [];
  if (pick(byE)) return { id: pick(byE).id, how: 'same email' };
  const byP = ph ? live.filter((c) => phoneKey(c.phone) === ph) : [];
  const clash = (c) => (e && c.email && lc(c.email) !== e) || (ph && phoneKey(c.phone) && phoneKey(c.phone) !== ph);
  if (pick(byP) && !(e && pick(byP).email && lc(pick(byP).email) !== e)) return { id: pick(byP).id, how: 'same phone' };
  const named = n ? live.filter((c) => normName(c.display_name) === n) : [];
  const ok = named.filter((c) => !clash(c));
  const co = normName(p.company);
  const hit = named.length === 1 ? only(ok) : only(ok.filter((c) => co && normName(c.company) === co));
  if (hit) return { id: hit.id, how: 'same name' };
  const first = [...new Set([...byE, ...byP, ...named].map((c) => c.id))];
  const like = top(live, (c) => Math.max(similarity(label, c.display_name), co && p.name ? 0.95 * similarity(p.company, c.display_name) : 0, co && c.company ? 0.9 * similarity(p.company, c.company) : 0), 0.6);
  return { suggest: [...new Set([...first, ...like])].slice(0, 5) };
}

// v = { name, city }; dir = this name's row from Come With's public venue list, or null.
export function matchVenue(v, contacts, dir) {
  const live = (contacts || []).filter((c) => !c.deleted_at), venues = live.filter((c) => c.kind === 'venue'), n = normName(v.name);
  const named = venues.filter((c) => normName(c.display_name) === n && cityOk(v.city, c.city));
  if (only(named)) return { id: named[0].id, how: 'same name' };
  if (dir) { const have = only(venues.filter((c) => c.cw_venue_id === dir.id)); if (have && cityOk(v.city, dir.city)) return { id: have.id, how: 'same venue' }; }
  const suggest = [...new Set([...named.map((c) => c.id), ...live.filter((c) => normName(c.display_name) === n).map((c) => c.id), ...top(venues, (c) => similarity(v.name, c.display_name), 0.6)])].slice(0, 5);
  if (dir && !named.length && cityOk(v.city, dir.city)) return { dir, how: 'venue list', suggest };
  return { suggest, dirMaybe: dir || undefined };
}

// The distinct people and venues in the rows about to be imported. rows = indexes into ready[].
// Rows are one person when they share an email, or (no email) a phone, or a name + company; a row with only a name
// joins the one group that has that name, so "Sam Lee" with and without his email is one contact, not two.
export function importParties(ready) {
  const people = new Map(), venues = new Map(), loose = [];
  const add = (map, key, base, i) => { const g = map.get(key) || map.set(key, { key, ...base, rows: [] }).get(key); g.rows.push(i); for (const k of Object.keys(base)) if (!g[k] && base[k]) g[k] = base[k]; return g; };
  ready.forEach(({ booking: b }, i) => {
    const p = { name: b.promoter_name, company: b.promoter_company, email: b.promoter_email, phone: b.promoter_phone };
    if (p.email) add(people, 'e:' + lc(p.email), p, i);
    else if (phoneKey(p.phone)) add(people, 'p:' + phoneKey(p.phone), p, i);
    else if (p.name || p.company) loose.push([p, i]);
    if (b.venue_name) add(venues, 'v:' + normName(b.venue_name) + '|' + cityKey(b.city), { name: b.venue_name, city: b.city }, i);
  });
  for (const [p, i] of loose) {
    const n = normName(p.name || p.company), co = normName(p.company);
    const same = [...people.values()].filter((g) => !g.key.startsWith('n:') && normName(g.name || g.company) === n && (!co || !g.company || normName(g.company) === co));
    if (same.length === 1) add(people, same[0].key, p, i); else add(people, 'n:' + n + '|' + (p.name ? co : ''), p, i);
  }
  return { people: [...people.values()], venues: [...venues.values()] };
}
export const personContact = (g) => ({ kind: g.name || !g.company ? 'person' : 'company', display_name: g.name || g.company || g.email || g.phone, company: g.name ? g.company || null : null, email: g.email ? lc(g.email) : null, phone: g.phone || null, roles: ['promoter'] });
// A venue from the public list -> a contact row (what "autofill" writes, in the form, the pickers and the import).
export const venueContact = (r) => ({ kind: 'venue', display_name: r.display_name, address: r.address || null, city: r.city || null, phone: r.phone || null, website: r.website || null, instagram: r.instagram || null, roles: ['venue'],
  notes: [r.capacity ? `Capacity ${Number(r.capacity).toLocaleString('en-US')}` : '', r.ra_url || ''].filter(Boolean).join(' · ') || null, cw_venue_id: r.id });
// The booking's link + the name snapshot it prints. The sheet's own value stays wherever the contact has a blank.
export function linkBooking(b, person, venue) {
  const o = { ...b };
  if (person) Object.assign(o, { contact_id: person.id, promoter_name: person.kind === 'person' ? person.display_name : b.promoter_name, promoter_company: (person.kind === 'person' ? person.company : person.display_name) || b.promoter_company, promoter_email: person.email || b.promoter_email, promoter_phone: person.phone || b.promoter_phone });
  if (venue) Object.assign(o, { venue_contact_id: venue.id, venue_name: venue.display_name, city: b.city || venue.city || null });
  return o;
}
// "3 h" / "2 d" - how long a note waited.
export function waited(from, to) {
  const m = Math.max(0, Math.round((new Date(to || Date.now()) - new Date(from)) / 60000));
  return m < 60 ? `${m} min` : m < 2880 ? `${Math.round(m / 60)} h` : `${Math.round(m / 1440)} d`;
}
