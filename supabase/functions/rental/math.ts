// Checks on what a browser sends. The rules themselves (days, bundles, totals, late fee) are in rental-rules.js, shared
// with the public form and the dashboard. Prices always come from the catalog the DATABASE returned.

import { countsOf, filmOf, pickGear, price, rentalDays, rushAmount, unitOf, WORK_TYPES } from "./rental-rules.js";

export type Line = { key: string; label: string; detail: string | null; rate: number; pool: string; units: number };
export type Item = Line & { gear: string | null; gear_detail: string | null };
export class Bad extends Error {}

const LOCAL = /^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2})$/;

/** "2027-01-08T18:00" as a clock reading, ignoring time zones. */
export function wall(s: unknown): number {
  const m = LOCAL.exec(String(s ?? ""));
  if (!m) throw new Bad("Please pick a pickup and return date and time.");
  const t = Date.UTC(+m[1], +m[2] - 1, +m[3], +m[4], +m[5]);
  if (new Date(t).toISOString().slice(0, 16) !== s) throw new Bad("That date does not exist.");
  return t;
}

/** The same clock reading in Brooklyn, as a real instant. */
export function nyToUtc(local: string): string {
  const w = wall(local);
  const offset = (at: number) => {
    const p = Object.fromEntries(new Intl.DateTimeFormat("en-US", {
      timeZone: "America/New_York", hourCycle: "h23", year: "numeric", month: "numeric", day: "numeric", hour: "numeric", minute: "numeric",
    }).formatToParts(new Date(at)).map((x) => [x.type, +x.value]));
    return Date.UTC(p.year, p.month - 1, p.day, p.hour, p.minute) - at;
  };
  const first = w - offset(w);
  return new Date(w - offset(first)).toISOString();
}

export function daysOf(pickup: string, ret: string): number {
  if (wall(ret) <= wall(pickup)) throw new Bad("The return has to be after the pickup.");
  const d = rentalDays(pickup, ret);
  if (d > 60) throw new Bad("For rentals over 60 days, please email us.");
  return d;
}

/** `gear` = { cdj: 3 } from the public form, or `items` = catalog keys from the dashboard. A pair plus a single IS all three. */
export function linesOf(b: { gear?: unknown; items?: unknown }, catalog: Item[]): Line[] {
  let counts: Record<string, number> = {};
  if (Array.isArray(b.items)) {
    for (const k of b.items) if (!catalog.some((c) => c.key === k)) throw new Bad("One of those items is not available to rent.");
    counts = countsOf(catalog, b.items);
  } else if (b.gear && typeof b.gear === "object") {
    for (const [k, v] of Object.entries(b.gear)) if (Number(v) > 0) counts[k] = Number(v);
  }
  const { lines, missing } = pickGear(catalog, counts);
  if (missing.length) {
    const c = catalog.filter((x) => x.pool === missing[0]);
    throw new Bad(c.length ? `We only have ${Math.max(...c.map((x) => Number(x.units)))} of the ${c[0].gear || c[0].label}.` : "One of those items is not available to rent.");
  }
  if (!lines.length) throw new Bad("Please pick at least one item.");
  return lines as Line[];
}

export function amount(v: unknown, what: string): number {
  if (v == null || v === "") return 0;
  const n = Number(v);
  if (!Number.isFinite(n) || n < 0 || n > 100000) throw new Bad(`${what} has to be a dollar amount.`);
  return Math.round(n * 100) / 100;
}

export type Work = { type: string; description: string; hourly: boolean; qty: number; rate: number; taxable: boolean; detail?: string; unit?: string | null };
export type FilmRates = Record<string, number>;
/** Lines of work from the dashboard: hours x rate, or a flat amount (one of them). Filming and editing lines (316) take their
 *  contents from the package list and, when no price is typed, the price from Rental settings. The rush is always worked out here,
 *  on the lines sent with it plus `covered` (filming already on the invoice that no rush has been charged for). */
export function workOf(v: unknown, film: FilmRates | null = null, covered: Work[] = []): Work[] {
  if (v == null) return [];
  if (!Array.isArray(v) || v.length > 40) throw new Bad("Those work lines could not be read.");
  const out: Work[] = v.filter((w) => w?.type !== "film_rush").map((w) => {
    const f = filmOf(String(w?.type ?? ""));
    if (f) {
      if (!film) throw new Bad("Filming and editing is paid with its own split. Pick who does the job on the booking.");
      const unit = unitOf(w), qty = unit ? amount(w.qty, unit === "hour" ? "Hours" : "Sets") : 1, rate = amount(w.rate == null || w.rate === "" ? film[f.rate] : w.rate, `The ${f.label} price`);
      if (!(qty > 0 && rate > 0)) throw new Bad(`"${f.label}" needs ${unit ? `${unit}s and ` : ""}a price.`);
      if (unit === "set" && qty % 1) throw new Bad(`"${f.label}" needs a whole number of sets.`);
      return { type: f.type, description: String(w.description ?? "").trim().slice(0, 200) || f.label, detail: f.detail, unit, hourly: unit === "hour", qty, rate, taxable: w.taxable !== false };
    }
    const type = String(w?.type ?? ""), name = WORK_TYPES.find(([k]) => k === type)?.[1];
    if (!name) throw new Bad("Pick a type for each work line.");
    const hourly = w.hourly === true, qty = hourly ? amount(w.qty, "Hours") : 1, rate = amount(w.rate, hourly ? "The hourly rate" : "The work amount");
    if (!(qty > 0 && rate > 0)) throw new Bad(`"${String(w.description || name).slice(0, 60)}" needs ${hourly ? "hours and a rate" : "an amount"}.`);
    return { type, description: String(w.description ?? "").trim().slice(0, 200) || name, hourly, qty, rate, taxable: w.taxable !== false };
  });
  const rush = v.filter((w) => w?.type === "film_rush");
  if (rush.length) {
    if (!film) throw new Bad("Filming and editing is paid with its own split. Pick who does the job on the booking.");
    if (rush.length > 1) throw new Bad("One rush line is enough: it covers all the filming and editing.");
    const rate = rushAmount([...covered, ...out], film.rush_pct);
    if (!(rate > 0)) throw new Bad("Add the filming or editing first, then the rush.");
    out.push({ type: "film_rush", description: `48-hour rush (+${film.rush_pct}%)`, detail: `${film.rush_pct}% of the filming and editing`, unit: null, hourly: false, qty: 1, rate, taxable: rush[0].taxable !== false });
  }
  return out;
}

export type Tax = { rate: number; delivery: boolean; exempt: boolean } | null;
export function taxRate(v: unknown, usual: number): number {
  if (v == null || String(v).trim() === "") return usual;
  const n = Number(v);
  if (!Number.isFinite(n) || n < 0 || n > 20) throw new Bad("The sales tax rate has to be between 0 and 20 percent.");
  return Math.round(n * 1000) / 1000;
}
export function total(lines: Line[], days: number, delivery = 0, discount = 0, tax: Tax = null, work: Work[] = []) {
  const p = price(lines, days, delivery, discount, tax, work);
  if (Math.round(discount * 100) > Math.round((p.subtotal + p.film) * 100)) throw new Bad("The discount is more than the rental. It comes off gear, filming and editing only.");
  return p;
}
