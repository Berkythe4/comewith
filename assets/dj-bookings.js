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
  { key: 'venue_room', label: 'Stage / room', re: /^(stage|stage ?\/ ?room|room ?\/ ?stage|venue stage|venue room|stage name)$/ },
  { key: 'venue_type', label: 'Venue type (club, bar, DIY…)', re: /^(venue type|type of venue|venue kind)$/ },
  { key: 'city', label: 'City', re: /^(city|town|market)$/ },
  { key: 'promoter_name', label: 'Person who booked you', re: /^(promoter|contact|booker|booked by|client|host|promoter name|contact name)$/ },
  { key: 'promoter_company', label: 'Company / collective / venue that booked you', re: /^(company|org|organisation|organization|collective|agency)$/ },
  { key: 'promoter_email', label: 'Email', re: /^(email|e-mail|contact email|promoter email)$/ },
  { key: 'promoter_phone', label: 'Phone', re: /^(phone|tel|mobile|cell|number)$/ },
  { key: 'fee', label: 'Fee (your share)', re: /^(fee|rate|pay|price|amount|guarantee|fee \(\$\)|total)$/ },
  { key: 'paid', label: 'Paid (amount or yes/no)', re: /^(paid|received|amount paid|paid\?|payment)$/ },
  { key: 'paid_on', label: 'Payment date', re: /^(paid on|payment date|date paid|paid date|pay date|date of payment)$/ },
  { key: 'pay_type', label: 'Payment type (flat, % of bar, free…)', re: /^(payment type|pay type|type of payment|deal|deal type)$/ },
  { key: 'pay_percent', label: 'Percent', re: /^(percent|percentage|%|pay %|% of bar|% of door)$/ },
  { key: 'set_total', label: 'Total for the set (all DJs)', re: /^(set total|total for the set|total for set|total payment|total pay)$/ },
  { key: 'dj_count', label: 'Number of DJs', re: /^(djs|dj count|# of djs|number of djs|no\. of djs|# djs)$/ },
  { key: 'set_hours', label: 'Hours played', re: /^(hours|hrs|set length|hours played|number of hours|# of hours|set hours)$/ },
  { key: 'status', label: 'Status', re: /^(status|state|confirmed\?)$/ },
  { key: 'set_time', label: 'Set time', re: /^(set|set time|time|slot|set times)$/ },
  { key: 'notes', label: 'Notes', re: /^(notes|note|comments|details|info)$/ },
  { key: 'engagement', label: 'Type (DJ set, radio show…)', re: /^(type|kind|engagement|work|gig type)$/ },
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
// existing / payments: the artist's stored rows. A row that is already in comes back as a duplicate with `stored` and, when
// the sheet knows something the booking doesn't, `fill` (see fillBlanks) - that is how a sheet with new columns catches
// old gigs up without importing them twice.
export function buildImport(rows, mapping, { today, existingRefs = new Set(), existing = [], payments = [] } = {}) {
  const ready = [], held = [], duplicates = [];
  const seen = new Set(), claimed = new Set();
  const byRef = new Map(existing.filter((b) => b.external_ref).map((b) => [b.external_ref, b]));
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
      set_start: null, set_end: null, ...parseSetTime(get(r, 'set_time')),
      venue_room: str(get(r, 'venue_room')), pay_type: null, pay_percent: null, set_total: parseMoney(get(r, 'set_total')),
      dj_count: null, set_hours: parseHours(get(r, 'set_hours')), no_fee: false, no_fee_reason: null, no_fee_note: null,
    };
    const typed = !!normEngagement(get(r, 'engagement')), venueType = normVenueType(get(r, 'venue_type'));
    const djs = Math.round(Number(String(get(r, 'dj_count') ?? '').replace(/[^0-9.]/g, ''))); if (djs >= 1 && djs <= 50) b.dj_count = djs;
    if (b.set_total != null && b.set_total < 0) b.set_total = null;
    if (!b.event_name && !b.venue_name) { held.push({ line, values: r, reason: 'no event or venue name' }); continue; }
    const rawFee = get(r, 'fee');
    b.fee = parseMoney(rawFee);
    const payRaw = get(r, 'pay_type'), deal = normPayType(payRaw);
    if (deal === 'comp' || (b.fee == null && normPayType(rawFee) === 'comp')) {
      // Comp in the sheet = no fee on purpose (293). The sheet rarely says why, so the reason is "Other", said plainly.
      Object.assign(b, { fee: 0, no_fee: true, no_fee_reason: 'other', no_fee_note: 'Free in your sheet' });
    } else {
      b.pay_type = deal;
      b.pay_percent = parsePercent(get(r, 'pay_percent')) ?? (/%/.test(String(payRaw || '')) ? parsePercent(payRaw) : null);
      if (b.fee == null && !str(rawFee) && b.set_total != null && b.dj_count) b.fee = shareOf(b.set_total, b.dj_count);
    }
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
    const rawOn = get(r, 'paid_on'), paidOn = parseDate(rawOn);
    if (str(rawOn) && !paidOn) b.notes = [b.notes, `Payment date in sheet: ${String(rawOn).trim()}`].filter(Boolean).join('\n');
    b.external_ref = importRef(b);
    const row = { booking: b, paidAmount, paidOn, typed, venueType };
    // Already in: the same row, or the same event on the same day (its venue may have been tidied since).
    let stored = byRef.get(b.external_ref);
    if (!stored && !existingRefs.has(b.external_ref) && b.event_name) {
      const same = existing.filter((x) => !x.deleted_at && !claimed.has(x.id) && x.event_date === b.event_date && keyPart(x.event_name) === keyPart(b.event_name));
      if (same.length === 1) stored = same[0];
    }
    if (stored && claimed.has(stored.id)) stored = null;
    if (stored || existingRefs.has(b.external_ref) || seen.has(b.external_ref)) {
      if (stored) claimed.add(stored.id);
      const fill = stored && !stored.deleted_at ? fillBlanks(stored, row, payments) : null;
      duplicates.push({ line, booking: b, ...(stored ? { stored } : {}), ...(fill ? { fill } : {}) }); continue;
    }
    seen.add(b.external_ref);
    ready.push(row);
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
  { key: 'radio', label: 'Radio show' },
  { key: 'live', label: 'Live / performance' },
  { key: 'hosting', label: 'Hosting' },
  { key: 'production', label: 'Production' },
  { key: 'other', label: 'Other work' },
];
export const engagementLabel = (k) => (ENGAGEMENTS.find((e) => e.key === k) || ENGAGEMENTS[0]).label;
export function normEngagement(v) {
  const s = String(v || '').trim().toLowerCase();
  if (!s) return null;
  if (/radio|broadcast/.test(s)) return 'radio';   // before the DJ rule: "Radio set" is a radio show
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
  for (let i = 11; i >= 0; i--) months.push({ ym: addMonths(endYm, -i), gigs: 0, dj: 0, radio: 0, received: 0 });
  const idx = Object.fromEntries(months.map((m, i) => [m.ym, i]));
  for (const b of played) { const i = idx[ymOf(b.event_date || '')]; if (i != null) { months[i].gigs++; if ((b.engagement || 'dj_set') === 'dj_set') months[i].dj++; else if (b.engagement === 'radio') months[i].radio++; } }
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
    const vn = baseVenue(b); if (vn) venues[vn] = (venues[vn] || 0) + 1;   // Elsewhere Loft + Elsewhere Chatroom = Elsewhere x2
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
    const hay = [c.display_name, c.company, c.email, c.phone, c.instagram, ...(c.rooms || []), ...(c.places || [])].map((x) => String(x || '').toLowerCase());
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
  client_contact_id: 'customer', no_fee: 'no fee', no_fee_reason: 'no-fee reason', no_fee_note: 'no-fee note', contact_id: 'who booked you', venue_contact_id: 'venue', display_name: 'name', email: 'email', phone: 'phone',
  venue_room: 'stage', booker_person_id: 'person who booked you', pay_type: 'payment type', pay_percent: 'percent', set_total: 'set total', dj_count: 'DJs', set_hours: 'hours',
  org_id: 'works at', contact_function: 'what they do', venue_type: 'venue type', rooms: 'stages' };
const HIDE = new Set(['status_reason', 'status_note', 'void_reason', 'void_note', 'dispute_reason', 'dispute_note', 'cw_expense_id', 'invoice_id', 'deleted_at', 'come_with_event_id', 'external_ref', 'source', 'request_message', 'reference', 'to_come_with', 'contact_id', 'venue_contact_id', 'client_contact_id', 'booker_person_id', 'org_id', 'merged_into', 'contact_id', 'paid_at']);
const show = (k, v) => v == null || v === '' || (Array.isArray(v) && !v.length) ? '—' : Array.isArray(v) ? v.join(', ') : k === 'pay_type' ? payTypeLabel(v) : k === 'venue_type' ? venueTypeLabel(v) : k === 'contact_function' ? functionLabel(v) : k === 'engagement' ? engagementLabel(v) : k === 'set_total' ? fmtMoney(v) : k === 'no_fee' ? (v ? 'yes' : 'no') : k === 'no_fee_reason' ? reasonLabel(v) : /fee|amount|deposit_amount/.test(k) ? fmtMoney(v) : k === 'is_public' ? (v ? 'yes' : 'no') : /_at$/.test(k) ? String(v).slice(0, 10) : k === 'lines' ? 'edited' : String(v);
export function describeActivity(a) {
  const what = { booking: 'Booking', payment: 'Payment', invoice: 'Invoice', cost: 'Cost', contact: 'Contact', link: 'Social link', person: 'Person tagged', venue_link: 'Venue link' }[a.entity] || a.entity;
  if (a.action !== 'updated') return `${what} ${a.action}`;
  const parts = Object.entries(a.changes || {}).filter(([k]) => !HIDE.has(k)).map(([k, [o, n]]) => k === 'lines' ? 'lines edited' : `${FIELD[k] || k.replace(/_/g, ' ')}: ${show(k, o)} → ${show(k, n)}`);
  const ids = Object.keys(a.changes || {}).filter((k) => ['contact_id', 'venue_contact_id', 'client_contact_id', 'booker_person_id', 'org_id'].includes(k)).map((k) => `${FIELD[k]} changed`);
  return `${what}: ${[...parts, ...ids].join('; ') || 'updated'}`;
}

// ---------------------------------------------------------------- import template
// Every header here is one guessMapping() recognises, so a filled-in template maps with no fixing (tested).
export const IMPORT_TEMPLATE = [
  ['Date', 'Event', 'Type', 'Venue', 'Stage', 'Venue type', 'City', 'Company', 'Promoter', 'Email', 'Phone', 'Fee', 'Payment type', 'Percent', 'Set total', 'DJs', 'Hours', 'Paid', 'Paid on', 'Status', 'Set time', 'Notes'],
  ['2026-03-14', 'Spring Thing', 'DJ set', 'Elsewhere', 'Loft', 'Club', 'Brooklyn', 'Night Owls', 'Sam Lee', 'sam@example.com', '555-0100', '200', 'Flat fee', '', '400', '2', '2', '200', '2026-03-20', 'Played', '11pm-1am', 'Paid by Venmo'],
  ['2026-04-02', 'Happy hour', 'DJ set', 'Corner Bar', '', 'Bar', 'Queens', 'Corner Bar', 'Alex Kim', 'alex@example.com', '', '150', '% of bar', '10', '', '', '3', '', '', 'Confirmed', '6pm-9pm', ''],
  ['2026-04-09', 'Morning Show', 'Radio show', 'Some Radio', '', 'Radio station', 'Brooklyn', 'Some Radio', '', '', '', '', 'Free gig', '', '', '', '1', '', '', 'Played', '10am-11am', ''],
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
export const cityOk = (a, b) => !cityKey(a) || !cityKey(b) || cityKey(a) === cityKey(b);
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

// p = { name, company, email, phone } -> { id, how } (auto) or { suggest: [ids] }. A company with no person is matchOrg's job.
export function matchPerson(p, contacts) {
  const live = (contacts || []).filter((c) => !c.deleted_at && c.kind !== 'venue' && (p.name ? c.kind === 'person' || !c.kind : true));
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
  const like = top(live, (c) => Math.max(similarity(label, c.display_name), co && c.company ? 0.9 * similarity(p.company, c.company) : 0), 0.6);
  return { suggest: [...new Set([...first, ...like])].slice(0, 5) };
}
// Who booked you, as a company: a company OR a venue contact ("Elsewhere" booked you at Elsewhere). o = { name, email }.
export function matchOrg(o, contacts) {
  const live = (contacts || []).filter((c) => !c.deleted_at && (c.kind === 'company' || c.kind === 'venue')), n = normName(o.name);
  const named = live.filter((c) => normName(c.display_name) === n);
  const hit = only(named) || only(named.filter((c) => c.kind === 'venue')) || only(named.filter((c) => o.email && lc(c.email) === lc(o.email)));
  if (hit) return { id: hit.id, how: 'same name' };
  return { suggest: [...new Set([...named.map((c) => c.id), ...top(live, (c) => similarity(o.name, c.display_name), 0.6)])].slice(0, 5) };
}

// A stage inside a venue: "Elsewhere Loft" at Elsewhere = "Loft"; "Chatroom at Elsewhere" = "Chatroom". Words only, never
// spelling guesses. A city after the name ("Elsewhere, Brooklyn") is not a stage.
export function roomIn(full, base) {
  const F = String(full || '').trim().split(/\s+/), n = normName(base); if (!n) return null;
  const clean = (t) => { const x = t.join(' ').replace(/^[\s\-–—·:,(@\/|]+|[\s\-–—·:,)(@\/|]+$/g, ''); return normName(x) && !NYC.has(normName(x)) ? x : null; };
  for (let k = 1; k < F.length; k++) {
    if (normName(F.slice(0, k).join(' ')) === n && normName(F.slice(k).join(' '))) return clean(F.slice(k));
    if (/^(at|@)$/i.test(F[k]) && normName(F.slice(k + 1).join(' ')) === n) return clean(F.slice(0, k));
  }
  return null;
}
const NUM = { one: '1', two: '2', three: '3', four: '4', five: '5' };
export const roomKey = (r) => normName(r).split(' ').filter((w) => w !== 'the').map((w) => NUM[w] || w).join(' ');
// The spelling already on file for a stage ("Zone 1" -> "Zone One"), or null.
export const knownRoom = (rooms, r) => (rooms || []).find((x) => roomKey(x) === roomKey(r)) || null;
// Names worth asking the public venue list about: the name itself, and what is left when trailing words are a stage.
export function venueAsks(name) {
  const w = String(name || '').trim().split(/\s+/), out = [String(name || '').trim()];
  for (let k = w.length - 1; k >= 1 && k >= w.length - 3; k--) { const x = w.slice(0, k).join(' ').replace(/[\s\-–—·:,(@\/|]+$/, ''); if (normName(x).length >= 4) out.push(x); }
  return [...new Set(out)];
}

// v = { name, city, room }; dir = this name's row from Come With's public venue list, or null; dirs = every row asked for.
// -> { id | dir, how, room } (auto) or { suggest, dirMaybe }. A stage links by itself only when that venue is already
// known to have it; otherwise the venue is suggested and picking it files the stage.
export function matchVenue(v, contacts, dir, dirs = {}) {
  const live = (contacts || []).filter((c) => !c.deleted_at), venues = live.filter((c) => c.kind === 'venue'), n = normName(v.name);
  const withRoom = (o, base) => { const r = v.room || roomIn(v.name, base); return r ? { ...o, room: r } : o; };
  const named = venues.filter((c) => normName(c.display_name) === n && cityOk(v.city, c.city));
  if (only(named)) return withRoom({ id: named[0].id, how: 'same name' }, named[0].display_name);
  if (dir) { const have = only(venues.filter((c) => c.cw_venue_id === dir.id)); if (have && cityOk(v.city, dir.city)) return withRoom({ id: have.id, how: 'same venue' }, dir.display_name); }
  const inside = venues.map((c) => ({ c, r: roomIn(v.name, c.display_name) })).filter((x) => x.r && cityOk(v.city, x.c.city));
  const sure = only(inside.filter((x) => knownRoom(x.c.rooms, x.r)));
  if (sure) return { id: sure.c.id, how: `stage at ${sure.c.display_name}`, room: knownRoom(sure.c.rooms, sure.r) };
  const suggest = [...new Set([...inside.map((x) => x.c.id), ...named.map((c) => c.id), ...live.filter((c) => normName(c.display_name) === n && c.kind !== 'person').map((c) => c.id), ...top(venues, (c) => similarity(v.name, c.display_name), 0.6)])].slice(0, 5);
  if (dir && !named.length && cityOk(v.city, dir.city)) return withRoom({ dir, how: 'venue list', suggest }, dir.display_name);
  if (!dir) for (const ask of venueAsks(v.name).slice(1)) {
    const d = dirs[ask]; if (!d || !cityOk(v.city, d.city)) continue;
    const r = roomIn(v.name, d.display_name); if (!r) continue;
    const have = only(venues.filter((c) => c.cw_venue_id === d.id)), k = knownRoom(d.rooms, r);
    if (k) return have ? { id: have.id, how: `stage at ${d.display_name}`, room: k } : { dir: d, how: `stage at ${d.display_name}`, room: k, suggest };
    return { suggest, dirMaybe: have ? undefined : d };
  }
  return { suggest, dirMaybe: dir || undefined };
}

// The distinct people and venues in the rows about to be imported. rows = indexes into ready[].
// Rows are one person when they share an email, or (no email) a phone, or a name + company; a row with only a name
// joins the one group that has that name, so "Sam Lee" with and without his email is one contact, not two.
// orgs = the companies, collectives and venues that did the booking, one per name; a row with a company and no person is
// only an org. Two venue rows are one venue when name, stage and city agree.
export function importParties(ready) {
  const people = new Map(), venues = new Map(), orgs = new Map(), loose = [];
  const add = (map, key, base, i) => { const g = map.get(key) || map.set(key, { key, ...base, rows: [] }).get(key); g.rows.push(i); for (const k of Object.keys(base)) if (!g[k] && base[k]) g[k] = base[k]; return g; };
  const nameless = [];
  ready.forEach(({ booking: b, venueType }, i) => {
    const p = { name: b.promoter_name, company: b.promoter_company, email: b.promoter_email, phone: b.promoter_phone };
    if (p.company && normName(p.company)) add(orgs, 'o:' + normName(p.company), p.name ? { name: p.company } : { name: p.company, email: p.email, phone: p.phone }, i);
    if (!p.name && p.company) { if (p.email) nameless.push([p, i]); }
    else if (p.email) add(people, 'e:' + lc(p.email), p, i);
    else if (phoneKey(p.phone)) add(people, 'p:' + phoneKey(p.phone), p, i);
    else if (p.name) loose.push([p, i]);
    if (b.venue_name) add(venues, 'v:' + normName(b.venue_name) + '|' + roomKey(b.venue_room) + '|' + cityKey(b.city), { name: b.venue_name, room: b.venue_room || null, city: b.city, type: venueType || null }, i);
  });
  for (const [p, i] of nameless) if (people.has('e:' + lc(p.email))) add(people, 'e:' + lc(p.email), {}, i);
  for (const [p, i] of loose) {
    const n = normName(p.name), co = normName(p.company);
    const same = [...people.values()].filter((g) => !g.key.startsWith('n:') && normName(g.name || g.company) === n && (!co || !g.company || normName(g.company) === co));
    if (same.length === 1) add(people, same[0].key, p, i); else add(people, 'n:' + n + '|' + co, p, i);
  }
  return { venues: [...venues.values()], orgs: [...orgs.values()], people: [...people.values()] };
}
export const personContact = (g) => ({ kind: 'person', display_name: g.name || g.email || g.phone, email: g.email ? lc(g.email) : null, phone: g.phone || null, roles: ['promoter'] });
export const orgContact = (g) => ({ kind: 'company', display_name: g.name, email: g.email ? lc(g.email) : null, phone: g.phone || null, roles: ['promoter'] });
// A venue from the public list -> a contact row (what "autofill" writes, in the form, the pickers and the import).
export const venueContact = (r) => ({ kind: 'venue', display_name: r.display_name, address: r.address || null, city: r.city || null, phone: r.phone || null, website: r.website || null, instagram: r.instagram || null, roles: ['venue'],
  venue_type: r.venue_type || null, rooms: r.rooms || [],
  notes: [r.capacity ? `Capacity ${Number(r.capacity).toLocaleString('en-US')}` : '', r.ra_url || ''].filter(Boolean).join(' · ') || null, cw_venue_id: r.id });
// Who booked it, as the booking prints it. contact = a person, company or venue; person = the person there, when contact
// is a company or venue. Mirrors dj_contact_snapshots() (306) - change both.
export function bookerSnapshot(contact, person) {
  if (!contact) return {};
  const solo = contact.kind === 'person';
  return { promoter_name: solo ? contact.display_name : person?.display_name || null, promoter_company: solo ? contact.company || null : contact.display_name,
    promoter_email: person?.email || contact.email || null, promoter_phone: person?.phone || contact.phone || null };
}
// The booking's links + the name snapshots it prints. The sheet's own value stays wherever the contact has a blank.
export function linkBooking(b, person, venue, { org, room } = {}) {
  const o = { ...b }, booker = org || person;
  if (booker) {
    const snap = bookerSnapshot(booker, org ? person : null);
    Object.assign(o, { contact_id: booker.id, booker_person_id: org && person ? person.id : null });
    for (const k of Object.keys(snap)) o[k] = snap[k] || b[k];
  }
  const rm = room !== undefined ? room : b.venue_room;
  if (venue) Object.assign(o, { venue_contact_id: venue.id, venue_room: rm || null, venue_name: venueLabel(venue.display_name, rm), city: b.city || venue.city || null });
  else if (rm) o.venue_name = venueLabel(b.venue_name, rm);
  return o;
}

// ---------------------------------------------------------------- stages, venue types, pay (306, 2026-12-26)
// Same codes as the DB CHECKs, and the same lists the back end uses (venues.venue_type, venue_contacts.function).
export const VENUE_TYPES = [['club', 'Club'], ['bar', 'Bar'], ['diy', 'DIY'], ['restaurant', 'Restaurant / café'], ['festival', 'Festival'],
  ['outdoor', 'Outdoor / rooftop'], ['radio', 'Radio station'], ['private', 'Private space'], ['other', 'Other']];
// What someone does at a company or venue. Same codes and names as CONTACT_FUNCTIONS in dashboard.html - change both.
export const CONTACT_FUNCTIONS = [['booking', 'Booking'], ['production', 'Production / stage'], ['sound', 'Sound'], ['day_of', 'Day of show'], ['vendors', 'Vendor coordinator'], ['marketing', 'Marketing'],
  ['accounts', 'Payments / accounting'], ['gm', 'General manager'], ['owner', 'Owner'], ['security', 'Door / security'], ['other', 'Other']];
// What a contact is TO THE ARTIST. It depends on what the contact is: a venue is never an "agent", a person is never a
// collective. 'venue' is written for every venue and never shown as a box, because "This is a" already says it.
export const CONTACT_ROLES = {
  person: [['promoter', 'Promoter / host'], ['artist', 'Artist / DJ'], ['agent', 'Agent'], ['manager', 'Manager'], ['venue_staff', 'Venue / event staff'], ['crew', 'Crew'], ['photographer', 'Photo / video'], ['vendor', 'Vendor'], ['customer', 'Pays me'], ['other', 'Other']],
  company: [['promoter', 'Promoter'], ['collective', 'Collective'], ['my collective', 'My own collective'], ['agent', 'Agency'], ['vendor', 'Vendor'], ['customer', 'Pays me'], ['other', 'Other']],
  venue: [['promoter', 'Books me directly'], ['customer', 'Pays me']],
};
export const contactRoleLabel = (r, kind) => (((CONTACT_ROLES[kind] || []).find((x) => x[0] === r)) || Object.values(CONTACT_ROLES).flat().find((x) => x[0] === r) || [r, r[0].toUpperCase() + r.slice(1)])[1];
// The boxes for one kind, plus anything already saved that this kind does not list, so a save never drops it silently.
export function roleBoxes(kind, saved) {
  const base = CONTACT_ROLES[kind] || CONTACT_ROLES.person;
  return [...base, ...(saved || []).filter((r) => !base.some((x) => x[0] === r) && !(r === 'venue' && kind === 'venue')).map((r) => [r, contactRoleLabel(r, kind)])];
}
export const PAY_TYPES = [['flat', 'Flat fee'], ['percent_bar', '% of bar'], ['percent_door', '% of door'], ['guarantee_plus', 'Guarantee + %'], ['hourly', 'Hourly'], ['other', 'Other']];
const labelIn = (list) => (k) => (list.find((x) => x[0] === k) || [])[1] || '';
export const venueTypeLabel = labelIn(VENUE_TYPES), functionLabel = labelIn(CONTACT_FUNCTIONS), payTypeLabel = labelIn(PAY_TYPES);
export const payHasPercent = (k) => k === 'percent_bar' || k === 'percent_door' || k === 'guarantee_plus';
// "10% of bar", "Free gig" - how a gig paid, in words. A free gig is no_fee (293), never a pay_type. A sheet may still say "comp".
export const payLabel = (b) => b.no_fee ? 'Free gig' : !b.pay_type ? '' : payHasPercent(b.pay_type) && b.pay_percent ? (b.pay_type === 'guarantee_plus' ? `Guarantee + ${Number(b.pay_percent)}%` : `${Number(b.pay_percent)}${payTypeLabel(b.pay_type)}`) : payTypeLabel(b.pay_type);
export function normVenueType(v) {
  const s = String(v || '').trim().toLowerCase(); if (!s) return null;
  if (/radio/.test(s)) return 'radio'; if (/diy|warehouse|loft party/.test(s)) return 'diy'; if (/club/.test(s)) return 'club';
  if (/festival/.test(s)) return 'festival'; if (/restaurant|caf|wine/.test(s)) return 'restaurant'; if (/bar|pub|tavern|lounge/.test(s)) return 'bar';
  if (/outdoor|roof|park/.test(s)) return 'outdoor'; if (/private|house|home/.test(s)) return 'private';
  return 'other';
}
export function normPayType(v) {
  const s = String(v || '').trim().toLowerCase(); if (!s) return null;
  if (/^(comp|comped|free|free gig|no fee|unpaid|for free)$/.test(s)) return 'comp';
  if (/guarantee|\bvs\b|versus|\bplus\b|\+/.test(s)) return 'guarantee_plus';
  if (/bar/.test(s)) return 'percent_bar'; if (/door|gate|ticket/.test(s)) return 'percent_door';
  if (/hour|\bhr/.test(s)) return 'hourly'; if (/flat|fixed|set fee/.test(s)) return 'flat';
  return 'other';
}
// A spreadsheet stores 15% as 0.15.
export function parsePercent(v) {
  const m = String(v ?? '').match(/\d+(\.\d+)?/); if (!m) return null;
  let n = Number(m[0]); if (n > 0 && n < 1 && !/%/.test(String(v))) n *= 100;
  return n > 0 && n <= 100 ? r2(n) : null;
}
export function parseHours(v) {
  const s = String(v ?? '').trim().toLowerCase(); if (!s) return null;
  let m, n = null;
  if ((m = s.match(/^(\d+):(\d{2})$/))) n = +m[1] + +m[2] / 60;
  else if ((m = s.match(/^(\d+(?:\.\d+)?)\s*(m|min|mins|minutes)$/))) n = +m[1] / 60;
  else if ((m = s.match(/^(\d+(?:\.\d+)?)\s*(h|hr|hrs|hour|hours)?$/))) n = +m[1];
  return n > 0 && n <= 24 ? r2(n) : null;
}
export const shareOf = (total, djs) => (total == null || !(Number(djs) > 0) ? null : r2(Number(total) / Number(djs)));
// Mirrors dj_venue_label() (306) - change both.
export function venueLabel(name, room) {
  const n = String(name || '').trim(), r = String(room || '').trim();
  return !r ? name : r.toLowerCase().startsWith(n.toLowerCase()) ? r : `${n} ${r}`;
}
export function baseVenue(b) {
  const n = b.venue_name || '', r = String(b.venue_room || '').trim();
  return r && n.toLowerCase().endsWith(' ' + r.toLowerCase()) ? n.slice(0, -r.length - 1) : n;
}
// Clock length of the set, across midnight. null = no times.
export function clockHours(b) {
  if (!b.set_start || !b.set_end) return null;
  const m = (t) => { const [h, x] = String(t).split(':').map(Number); return h * 60 + (x || 0); };
  let d = m(b.set_end) - m(b.set_start); if (d <= 0) d += 1440;
  return r2(d / 60);
}
// Hours typed in win; else the set times. Over 12 hours of clock is a typo ("12-1" read as noon), not a set: no number.
export function hoursOf(b) {
  const h = num(b.set_hours); if (h != null && h > 0) return h;
  const c = clockHours(b); return c != null && c <= 12 ? c : null;
}
// What the artist made per hour. null = can't be said (no hours, no pay, or a comp) - never $0.
export function payPerHour(b, payments) {
  const h = hoursOf(b), pay = Math.max(agreedOf(b) || 0, paidOf(b.id, payments || []));
  return h && pay > 0 ? r2(pay / h) : null;
}
// Across gigs: total pay / total hours, over the gigs that have both, and how many paid gigs that covers.
export function payStats(bookings, payments) {
  let pay = 0, hours = 0, counted = 0, paidGigs = 0;
  for (const b of bookings || []) {
    if (b.deleted_at || !EARNING.includes(b.status)) continue;
    const p = Math.max(agreedOf(b) || 0, paidOf(b.id, payments || [])); if (!(p > 0)) continue;
    paidGigs++; const h = hoursOf(b); if (!h) continue;
    counted++; pay += p; hours += h;
  }
  return { rate: hours ? r2(pay / hours) : null, hours: r2(hours), counted, paidGigs };
}
// Shows per month, oldest first (newest at the right edge). Played + confirmed only; `up` = still to come.
export const SHOW_KINDS = [['dj', 'DJ sets', '#74a81c'], ['radio', 'Radio shows', '#4f8ff0'], ['other', 'Other work', '#c98a1e']];
export function showsByMonth(bookings, from, to, today) {
  const ms = monthsBetween(from, to).map((ym) => ({ ym, dj: 0, radio: 0, other: 0, total: 0, up: 0 })), idx = Object.fromEntries(ms.map((m, i) => [m.ym, i]));
  for (const b of bookings || []) {
    if (b.deleted_at || !EARNING.includes(b.status)) continue;
    const m = ms[idx[String(b.event_date || '').slice(0, 7)]]; if (!m) continue;
    const e = b.engagement || 'dj_set'; m[e === 'dj_set' ? 'dj' : e === 'radio' ? 'radio' : 'other']++; m.total++;
    if (b.event_date > today) m.up++;
  }
  return ms;
}

// What a sheet knows that a stored booking doesn't. BLANKS ONLY: nothing already filled in is changed, with two named
// exceptions that were never a decision - the default "DJ set" when the sheet says otherwise, and an imported payment
// dated on the gig because the old sheet had no payment date. -> { booking, payment, newPayment, venueType } or null.
export function fillBlanks(st, row, payments) {
  const b = row.booking, p = {};
  for (const k of ['city', 'set_start', 'set_end', 'set_total', 'dj_count', 'set_hours']) if (st[k] == null && b[k] != null) p[k] = b[k];
  if (!st.no_fee) {
    if (b.no_fee && !(Number(st.fee) > 0)) Object.assign(p, { no_fee: true, fee: 0, no_fee_reason: b.no_fee_reason, no_fee_note: b.no_fee_note });
    else if (!b.no_fee) for (const k of ['fee', 'pay_type', 'pay_percent']) if (st[k] == null && b[k] != null) p[k] = b[k];
  }
  if (row.typed && (st.engagement || 'dj_set') === 'dj_set' && b.engagement !== 'dj_set') p.engagement = b.engagement;
  if (!st.contact_id) for (const k of ['promoter_name', 'promoter_company', 'promoter_email', 'promoter_phone']) if (!st[k] && b[k]) p[k] = b[k];
  if (!st.venue_contact_id && !st.venue_name && b.venue_name) p.venue_name = venueLabel(b.venue_name, b.venue_room);
  if (st.venue_contact_id && !st.venue_room && b.venue_room) { p.venue_room = b.venue_room; p.venue_name = venueLabel(st.venue_name, b.venue_room); }
  const out = {}; if (Object.keys(p).length) out.booking = p;
  const mine = (payments || []).filter((x) => x.booking_id === st.id);
  if (row.paidOn && mine.length === 1 && !mine[0].cw_expense_id && mine[0].method === 'from import' && mine[0].paid_on === st.event_date && mine[0].paid_on !== row.paidOn) out.payment = { id: mine[0].id, paid_on: row.paidOn };
  if (!mine.length && row.paidAmount && !st.come_with_event_id && !(p.no_fee || st.no_fee)) out.newPayment = { amount: row.paidAmount, paid_on: row.paidOn || st.event_date };
  if (row.venueType && st.venue_contact_id) out.venueType = row.venueType;
  return Object.keys(out).length ? out : null;
}

// Contacts that may be the same one twice. Only ever a question: the page asks, and a merge is the artist's button.
// keep = the better one to keep (more filled in; the plain venue rather than "venue + stage"); room = the stage in the other's name.
export function dupePairs(contacts) {
  const ct = (contacts || []).filter((c) => !c.deleted_at), out = [], ph = (c) => String(c.phone || '').replace(/\D/g, '').slice(-10);
  const score = (c) => ['email', 'phone', 'instagram', 'website', 'address', 'cw_venue_id', 'cw_actor_id'].filter((k) => c[k]).length + (c.kind === 'venue' ? 1 : 0);
  for (let i = 0; i < ct.length; i++) for (let j = i + 1; j < ct.length; j++) {
    const a = ct[i], b = ct[j]; if ((a.kind === 'person') !== (b.kind === 'person')) continue;
    const na = normName(a.display_name), nb = normName(b.display_name);
    const ra = a.kind === 'venue' && b.kind === 'venue' ? roomIn(a.display_name, b.display_name) : null, rb = a.kind === 'venue' && b.kind === 'venue' ? roomIn(b.display_name, a.display_name) : null;
    const why = na && na === nb ? 'same name' : a.email && lc(a.email) === lc(b.email || '') ? 'same email' : ph(a).length === 10 && ph(a) === ph(b) ? 'same phone' : ra || rb ? 'a stage of the other?' : Math.min(na.length, nb.length) >= 5 && similarity(a.display_name, b.display_name) >= 0.8 ? 'nearly the same name' : null;
    if (!why) continue;
    const keepA = ra ? false : rb ? true : score(a) >= score(b);
    out.push({ keep: keepA ? a : b, drop: keepA ? b : a, why, room: ra || rb || null, key: 'dupe:' + [a.id, b.id].sort().join(':') });
  }
  return out;
}

// "To tidy": what a contact list needs from its owner. Plain lists; the page decides nothing by itself.
export function tidyLists(bookings, contacts) {
  const live = (bookings || []).filter((b) => !b.deleted_at), ct = (contacts || []).filter((c) => !c.deleted_at);
  return {
    unlinked: live.filter((b) => (b.venue_name && !b.venue_contact_id) || ((b.promoter_name || b.promoter_company) && !b.contact_id)),
    loosePeople: ct.filter((c) => c.kind === 'person' && c.company && !c.org_id),
    personInCompany: ct.filter((c) => c.kind !== 'person' && c.company && normName(c.company) !== normName(c.display_name)),
    freeNoReason: live.filter((b) => b.status === 'played' && !b.no_fee && b.fee != null && Number(b.fee) === 0 && !(Number(b.billed) > 0)),
    longSets: live.filter((b) => b.set_hours == null && clockHours(b) > 8),
  };
}
// "3 h" / "2 d" - how long a note waited.
export function waited(from, to) {
  const m = Math.max(0, Math.round((new Date(to || Date.now()) - new Date(from)) / 60000));
  return m < 60 ? `${m} min` : m < 2880 ? `${Math.round(m / 60)} h` : `${Math.round(m / 1440)} d`;
}
