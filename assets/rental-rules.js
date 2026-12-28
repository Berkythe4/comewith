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
/** tax: null = off, or { rate: 8.875, delivery: true, exempt: false }. Whole-number maths, so half a cent always rounds up. */
export function price(lines, days, delivery = 0, discount = 0, tax = null, work = []) {
  const per_day = cents(lines.reduce((t, l) => t + Number(l.rate), 0)), subtotal = cents(per_day * days);
  const wk = cents(work.reduce((t, w) => t + workAmount(w), 0)), wkTax = cents(work.reduce((t, w) => t + (w.taxable ? workAmount(w) : 0), 0));
  const before = cents(subtotal - discount + delivery + wk), exempt = !!(tax && tax.exempt);
  const taxable = tax && !exempt ? cents(subtotal - discount + (tax.delivery ? delivery : 0) + wkTax) : 0;
  const tax_amount = tax && !exempt ? Math.round(Math.round(taxable * 100) * Math.round(tax.rate * 1000) / 1e5) / 100 : 0;
  return { days, per_day, subtotal, delivery_fee: delivery, tax_delivery: tax ? !!tax.delivery : true, work: wk, discount, before_tax: before, tax_rate: tax && !exempt ? tax.rate : null, tax_exempt: exempt, taxable, tax: tax_amount,
    total: cents(before + tax_amount), late_fee: cents(per_day / 2) };
}
export const usd = (n) => '$' + Number(n || 0).toLocaleString('en-US', { minimumFractionDigits: Number(n) % 1 ? 2 : 0, maximumFractionDigits: 2 });
export const TAX_NOTE = 'plus sales tax if applicable';
export const taxLabel = (rate) => `Sales tax (${Number(rate)}%)`;
/** Neither taxed nor exempt: tax is switched off. */
export const taxOff = (m) => m.tax_rate == null && !m.tax_exempt;
export const dayWord = (n) => `${n} day${n === 1 ? '' : 's'}`;
