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
export const agreedOf = (b) => { const f = num(b && b.fee); if (f != null) return f; const v = num(b && b.billed); return v ? v : null; };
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
  for (const p of payments || []) if (liveIds.has(p.booking_id) && isConfirmed(p) && inYear(p.paid_on)) received += Number(p.amount) || 0;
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
  for (const p of payments || []) { if (!liveIds.has(p.booking_id) || !isConfirmed(p)) continue; const i = idx[ymOf(p.paid_on)]; if (i != null) months[i].received = Math.round((months[i].received + Number(p.amount)) * 100) / 100; }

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
// A year's P&L on a CASH basis, like the back end's cash view: money in = confirmed payments dated in the year,
// money out = costs dated in the year (gig costs and business costs alike). By month (Jan..Dec), and by gig for
// gigs dated in the year. Business costs (no gig) are reported on their own line.
export function yearPL(bookings, payments, costs, year) {
  const y = String(year), live = (bookings || []).filter((b) => !b.deleted_at), ids = new Set(live.map((b) => b.id));
  const months = Array.from({ length: 12 }, (_, i) => ({ ym: `${y}-${String(i + 1).padStart(2, '0')}`, received: 0, costs: 0, net: 0 }));
  let received = 0, cost = 0, business = 0;
  for (const p of payments || []) {
    if (!ids.has(p.booking_id) || !isConfirmed(p) || String(p.paid_on || '').slice(0, 4) !== y) continue;
    const m = +String(p.paid_on).slice(5, 7) - 1; months[m].received = r2(months[m].received + Number(p.amount)); received += Number(p.amount);
  }
  for (const c of costs || []) {
    if (c.deleted_at || String(c.cost_date || '').slice(0, 4) !== y) continue;
    if (c.booking_id && !ids.has(c.booking_id)) continue;
    const m = +String(c.cost_date).slice(5, 7) - 1; months[m].costs = r2(months[m].costs + Number(c.amount)); cost += Number(c.amount);
    if (!c.booking_id) business += Number(c.amount);
  }
  for (const m of months) m.net = r2(m.received - m.costs);
  const byGig = live.filter((b) => String(b.event_date || '').slice(0, 4) === y && ['confirmed', 'played'].includes(b.status))
    .map((b) => ({ b, ...gigNet(b, payments, costs) })).filter((g) => g.received || g.costs)
    .sort((a, b) => String(b.b.event_date).localeCompare(String(a.b.event_date)));
  return { received: r2(received), costs: r2(cost), net: r2(received - cost), businessCosts: r2(business), months, byGig };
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
  client_contact_id: 'customer', contact_id: 'who booked you', venue_contact_id: 'venue', display_name: 'name', email: 'email', phone: 'phone' };
const HIDE = new Set(['status_reason', 'status_note', 'void_reason', 'void_note', 'dispute_reason', 'dispute_note', 'cw_expense_id', 'invoice_id', 'deleted_at', 'come_with_event_id', 'external_ref', 'source', 'request_message', 'reference', 'to_come_with', 'contact_id', 'venue_contact_id', 'client_contact_id', 'paid_at']);
const show = (k, v) => v == null || v === '' ? '—' : /fee|amount|deposit_amount/.test(k) ? fmtMoney(v) : k === 'is_public' ? (v ? 'yes' : 'no') : /_at$/.test(k) ? String(v).slice(0, 10) : k === 'lines' ? 'edited' : String(v);
export function describeActivity(a) {
  const what = { booking: 'Booking', payment: 'Payment', invoice: 'Invoice', cost: 'Cost', contact: 'Contact' }[a.entity] || a.entity;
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
// Cash-basis P&L over a month range, optionally limited to a set of bookings (gigIds = Set | null).
// With a gig filter, business costs (no gig) are left out - they belong to no gig.
export function rangePL(bookings, payments, costs, from, to, gigIds) {
  const live = (bookings || []).filter((b) => !b.deleted_at && (!gigIds || gigIds.has(b.id))), ids = new Set(live.map((b) => b.id));
  const ms = monthsBetween(from, to), idx = Object.fromEntries(ms.map((m, i) => [m, i]));
  const months = ms.map((ym) => ({ ym, received: 0, costs: 0, net: 0, byGig: {} }));
  const slot = (m, id) => (m.byGig[id || ''] ||= { id: id || null, received: 0, costs: 0 });
  let received = 0, cost = 0, business = 0;
  for (const p of payments || []) {
    if (!ids.has(p.booking_id) || !isConfirmed(p)) continue;
    const i = idx[String(p.paid_on || '').slice(0, 7)]; if (i == null) continue;
    const a = Number(p.amount) || 0; months[i].received = r2(months[i].received + a); slot(months[i], p.booking_id).received += a; received += a;
  }
  for (const c of costs || []) {
    if (c.deleted_at) continue;
    if (c.booking_id ? !ids.has(c.booking_id) : !!gigIds) continue;
    const i = idx[String(c.cost_date || '').slice(0, 7)]; if (i == null) continue;
    const a = Number(c.amount) || 0; months[i].costs = r2(months[i].costs + a); slot(months[i], c.booking_id).costs += a; cost += a;
    if (!c.booking_id) business += a;
  }
  for (const m of months) { m.net = r2(m.received - m.costs); m.gigs = Object.values(m.byGig).map((g) => ({ ...g, received: r2(g.received), costs: r2(g.costs), net: r2(g.received - g.costs) })); delete m.byGig; }
  const inRange = (d) => { const k = String(d || '').slice(0, 7); return k >= from && k <= to; };
  const byGig = live.filter((b) => inRange(b.event_date) && ['confirmed', 'played'].includes(b.status))
    .map((b) => ({ b, ...gigNet(b, payments, costs) })).filter((g) => g.received || g.costs)
    .sort((a, b) => String(b.b.event_date).localeCompare(String(a.b.event_date)));
  return { received: r2(received), costs: r2(cost), net: r2(received - cost), businessCosts: r2(business), months, byGig };
}
