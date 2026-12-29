// The rental rules, once. Used by the public form (rental-agreement.html), the dashboard, and the `rental` edge function
// (shipped with it through supabase/functions/rental/shared.txt), so a total can never be worked out two ways.
//
// DAYS (Keith, 2026-12-28): counted by calendar date. Friday to Sunday is 2 days, same day is 1, times never add a day.
// SALES TAX (Keith, 2026-12-28): off until he turns it on. On the rental after any discount, plus delivery when delivery is
// taxable. Never on the refundable deposit. Rounded once, to the cent. With tax off, totals say TAX_NOTE.
// LATE FEE: half the daily rate of everything rented, for each calendar day past the return date.

const DAY = 864e5;
const cents = (n) => Math.round(n * 100) / 100;
/** Whole calendar days from one date to another ("2027-01-08" or "2027-01-08T18:00"). */
export const dateGap = (from, to) => Math.round((Date.parse(String(to).slice(0, 10) + 'T00:00:00Z') - Date.parse(String(from).slice(0, 10) + 'T00:00:00Z')) / DAY);
export const rentalDays = (pickup, ret) => Math.max(1, dateGap(pickup, ret));
export const lateDays = (due, actual) => Math.max(0, dateGap(due, actual));

/** counts = { cdj: 3, v10: 1 }. Each gear is charged as the ONE catalog item for that many units (3 CDJs = the bundle). */
export function pickGear(catalog, counts) {
  const lines = [], missing = [];
  for (const [pool, n] of Object.entries(counts || {})) {
    if (!(Number(n) > 0)) continue;
    const it = catalog.find((c) => c.pool === pool && Number(c.units) === Number(n));
    if (it) lines.push(it); else missing.push(pool);
  }
  lines.sort((a, b) => catalog.indexOf(a) - catalog.indexOf(b));
  return { lines: lines.map(({ key, label, detail, rate, pool, units }) => ({ key, label, detail, rate: Number(rate), pool, units: Number(units) })), missing };
}
/** Ticked item keys -> counts: a pair plus a single is three units. */
export function countsOf(catalog, keys) {
  const c = {};
  for (const k of new Set(keys)) { const it = catalog.find((x) => x.key === k); if (it) c[it.pool] = (c[it.pool] || 0) + Number(it.units); }
  return c;
}
// WORK (315): lines for delivery, setup, hours... Never discounted, never shared with the gear's owner. Taxed unless switched off.
export const WORK_TYPES = [['delivery', 'Delivery'], ['setup', 'Setup'], ['breakdown', 'Breakdown'], ['event_hours', 'Event hours'], ['dj', 'DJ'], ['other', 'Other']];
export const workAmount = (w) => Math.round(Math.round(Number(w.qty) * 100) * Math.round(Number(w.rate) * 100) / 100) / 100;
// FILMING AND EDITING (Keith, 2026-12-28; 316). The packages, once. PRICES are Rental settings (film_rates, by `rate`), never here.
// shoot_* lines hold the camera and the audio interface for the day; every line here is split 80/20 with the person who does the job.
// unit: what the quantity counts. No unit = a flat price. `has` is what the package covers, for suggestPackage() only.
export const FILM = [
  { type: 'shoot_record', rate: 'record', label: 'Record', detail: 'Up to 1 hour of filming, 2 angles, mixer audio, raw files', has: { hours: 1 } },
  { type: 'shoot_set_video', rate: 'set_video', label: 'Set Video', detail: 'Up to 1 hour of filming, 2 angles, mixer audio, raw files, full edited set', has: { hours: 1, edits: 1 } },
  { type: 'shoot_set_social', rate: 'set_social', label: 'Set + Social', detail: 'Up to 1 hour of filming, 2 angles, mixer audio, raw files, full edited set, 3 social clips', has: { hours: 1, edits: 1, clips: 1 } },
  { type: 'shoot_full_night', rate: 'full_night', label: 'Full Night', detail: 'Up to 4 hours of filming, 2 angles, mixer audio, cut into sets, 6 social clips from any sets', has: { hours: 4, cuts: 1, clips: 2 } },
  { type: 'shoot_event', rate: 'event', label: 'Event', detail: 'Up to 4 hours of filming, 60 to 90 second highlight film, 3 social clips', has: { hours: 4, film: 1, clips: 1 } },
  { type: 'shoot_extra_hour', rate: 'extra_hour', label: 'Extra filming hour', unit: 'hour', detail: '', has: { hours: 1 } },
  { type: 'edit_cut_sets', rate: 'cut_sets', label: 'Cut into sets', detail: 'Any number of sets, each trimmed and exported as its own file with mixer audio. Not a full edit', has: { cuts: 1 } },
  { type: 'edit_clips', rate: 'clips', label: 'Social clips', unit: 'set', detail: '3 clips per set', has: { clips: 1 } },
  { type: 'edit_hour', rate: 'edit_hour', label: 'Other editing', unit: 'hour', detail: '' },
  { type: 'film_rush', rate: 'rush_pct', label: '48-hour rush', detail: '' },
];
export const filmOf = (type) => FILM.find((f) => f.type === type);
export const isShoot = (w) => /^shoot_/.test(w.type);
export const FILM_GEAR = ['osmo_pocket3', 'audio_interface'];
/** The rush is a percent of the filming and editing lines, before any discount. */
export const rushAmount = (lines, pct) => cents(lines.filter((w) => filmOf(w.type) && w.type !== 'film_rush').reduce((t, w) => t + Math.round(workAmount(w) * 100), 0) * Number(pct) / 1e4);
export const unitWord = (unit, n) => `${Number(n)} ${unit}${Number(n) === 1 ? '' : 's'}`;
/** The unit a work line is counted in: hours, sets, or null for a flat price. */
export const unitOf = (w) => (filmOf(w.type) ? filmOf(w.type).unit || null : w.hourly ? 'hour' : null);

/** A package that covers these lines for less, or null. Only ever a suggestion: it prices what the package does not cover as extra lines. */
export function suggestPackage(work, rates) {
  const film = work.filter((w) => filmOf(w.type)?.has), need = { hours: 0, edits: 0, cuts: 0, clips: 0, film: 0 };
  for (const w of film) for (const [k, v] of Object.entries(filmOf(w.type).has)) need[k] = k === 'cuts' ? 1 : need[k] + v * Number(w.qty || 1);
  if (!need.hours) return null;
  const now = cents(film.reduce((t, w) => t + workAmount(w), 0)); let best = null;
  for (const p of FILM.filter((f) => isShoot(f) && !f.unit)) {
    const over = (k) => Math.max(0, need[k] - (p.has[k] || 0));
    if (over('edits') || over('film')) continue;                       // a full edit or a highlight film is only sold inside its package
    const extra = [['shoot_extra_hour', over('hours')], ['edit_cut_sets', over('cuts')], ['edit_clips', Math.ceil(over('clips'))]].filter(([, n]) => n > 0);
    const total = cents(Number(rates[p.rate]) + extra.reduce((t, [k, n]) => t + n * Number(rates[filmOf(k).rate]), 0));
    if (total < now && (!best || total < best.total)) best = { type: p.type, label: p.label, detail: p.detail, extra: extra.map(([type, qty]) => ({ type, qty, label: filmOf(type).label })), total, now, saves: cents(now - total) };
  }
  return best;
}
/** Splits whole cents over parts in proportion, adding up exactly: the same sums as rental_spread() in the database. */
export function spread(amount, parts) {
  const a = Math.round(amount * 100), c = parts.map((p) => Math.max(0, Math.round(p * 100))), tot = c.reduce((t, x) => t + x, 0); let run = 0, last = 0;
  return c.map((x) => { run += x; const n = 2 * a * run + tot, d = 2 * tot, r = tot ? (n - n % d) / d : 0, v = r - last; last = r; return v / 100; });
}
/** tax: null = off, or { rate: 8.875, delivery: true, exempt: false }. Whole-number maths, so half a cent always rounds up.
 *  The discount comes off the gear, filming and editing lines in proportion. Never off delivery or other work. */
export function price(lines, days, delivery = 0, discount = 0, tax = null, work = []) {
  const per_day = cents(lines.reduce((t, l) => t + Number(l.rate), 0)), subtotal = cents(per_day * days);
  const add = (l) => cents(l.reduce((t, w) => t + workAmount(w), 0)), fl = work.filter((w) => filmOf(w.type)), ot = work.filter((w) => !filmOf(w.type)), film = add(fl), wk = add(ot);
  const cut = spread(discount, [...lines.map((l) => Number(l.rate) * days), ...fl.map(workAmount)]).slice(lines.length);   // what comes off each filming line
  const filmCut = cents(cut.reduce((t, x) => t + x, 0)), filmTax = cents(fl.reduce((t, w, i) => t + (w.taxable ? workAmount(w) - cut[i] : 0), 0)), wkTax = add(ot.filter((w) => w.taxable));
  const before = cents(subtotal + film - discount + delivery + wk), exempt = !!(tax && tax.exempt);
  const taxable = tax && !exempt ? cents(subtotal - cents(discount - filmCut) + filmTax + (tax.delivery ? delivery : 0) + wkTax) : 0;
  const tax_amount = tax && !exempt ? Math.round(Math.round(taxable * 100) * Math.round(tax.rate * 1000) / 1e5) / 100 : 0;
  return { days, per_day, subtotal, delivery_fee: delivery, tax_delivery: tax ? !!tax.delivery : true, work: wk, film, film_net: cents(film - filmCut), discount, before_tax: before, tax_rate: tax && !exempt ? tax.rate : null, tax_exempt: exempt, taxable, tax: tax_amount,
    total: cents(before + tax_amount), late_fee: cents(per_day / 2) };
}
export const usd = (n) => '$' + Number(n || 0).toLocaleString('en-US', { minimumFractionDigits: Number(n) % 1 ? 2 : 0, maximumFractionDigits: 2 });
export const TAX_NOTE = 'plus sales tax if applicable';
export const taxLabel = (rate) => `Sales tax (${Number(rate)}%)`;
/** Neither taxed nor exempt: tax is switched off. */
export const taxOff = (m) => m.tax_rate == null && !m.tax_exempt;
export const dayWord = (n) => `${n} day${n === 1 ? '' : 's'}`;
