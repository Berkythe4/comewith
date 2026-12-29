// What the `rental` function does, with its I/O passed in so scripts/test_rental_flow.mjs can run this very file
// against a throwaway Postgres.
//
//  public   catalog                       what can be rented, prices, terms, payment method NAMES, default times
//           availability {pickup, return}          units free per gear, never who has the rest
//           submit {gear, pickup, return, delivery, name, email, phone, payment, expect, terms_id, ...}
//                                         -> signed by the customer, waiting for Come With; emails both sides
//  token    view {token}                  the form (or, once signed, the signed copy)
//           sign {token, rev, name, phone, payment}     -> saves the exact offer, emails both sides
//  staff    quote / send / countersign / picked_up / returned / paid / deposit_returned / resend
//           money / owed / people (Financials = all) · charge / uncharge / refund / cancel / work_save / payout / owners_set (master)
//
//           316: quote / send also take {service: true, film_at, location} = filming or editing with no gear; charge takes film_at;
//           crew {id, pct, crew} (master) picks who does the job, and their work pay follows; done = a booking with nothing to return
//
// Prices, days, totals and terms are worked out here from the database; nothing a browser sends as a price is read,
// except the staff-only delivery fee, deposit and discount.

import { amount, Bad, daysOf, type FilmRates, type Item, type Line, linesOf, nyToUtc, type Tax, taxRate, total, wall, type Work, workOf } from "./math.ts";
import { FILM_GEAR, filmOf, isShoot, workAmount } from "./rental-rules.js";
import { agreementPdf, button, CONSENT, CONSENT_TAP, esc, fullHtml, invoiceTable, mail, type Method, payHtml, signaturesHtml, summaryHtml, serviceTermsFor, TAX_SMALL, taxOff, TERMS, TERMS_ID, termsFor, termsHtml, titleOf, usd, when, words } from "./doc.ts";

// deno-lint-ignore no-explicit-any
type Any = any;
export type Staff = { id: string | null; name: string; is_owner: boolean; is_master: boolean; sees_money?: boolean };
export type Deps = {
  rpc: (fn: string, args?: Record<string, unknown>) => Promise<Any>;           // throws Error(message)
  staff: () => Promise<Staff | null>;                                          // who is calling, if they may use Agreements
  email: (m: { to: string; subject: string; html: string; reply_to?: string; attachments?: { filename: string; content: string }[] }) => Promise<void>;   // throws on failure
  site: string; ip: string; agent: string; now?: () => number;
};
export type Reply = { status: number; body: Any };
class Denied extends Error {}

const EMAIL = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
const clip = (v: unknown, n: number) => String(v ?? "").trim().slice(0, n);
const ok = (body: Any): Reply => ({ status: 200, body });
const no = (status: number, error: string, code?: string): Reply => ({ status, body: { error, code } });

const SAID: Record<string, [number, string]> = {
  RENTAL_GONE: [404, "This link is not active. Email berky@comewith.org and we will send a new one."],
  RENTAL_EXPIRED: [410, "This link has expired. Email berky@comewith.org and we will send a new one."],
  RENTAL_SIGNED: [409, "This agreement is already signed."],
  RENTAL_CHANGED: [409, "Come With updated this form. Please check it again, then sign."],
  RENTAL_LIMIT: [429, "We already have your rentals from today. Email berky@comewith.org if you need another."],
};

export async function handle(b: Any, d: Deps): Promise<Reply> {
  try {
    return await route(b, d);
  } catch (e) {
    const m = (e as Error).message || "";
    if (e instanceof Bad) return no(400, m);
    if (e instanceof Denied) return no(403, m);
    for (const k in SAID) if (m.includes(k)) return no(SAID[k][0], SAID[k][1], k);
    if (m.includes("RENTAL_CONFLICT: ")) return no(409, "Already booked. " + m.split("RENTAL_CONFLICT: ")[1], "RENTAL_CONFLICT");
    console.error("rental", b?.action, m);
    // Our own guard messages are written for people; anything else stays in the log.
    if (/^(This rental|The renter|Countersign|Mark it|A rental|The invoice|This booking)/.test(m)) return no(409, m);
    return no(500, "Something went wrong. Please try again.");
  }
}

async function build(b: Any, d: Deps) {
  if (b.service === true) {                       // filming or editing on its own: one date, nothing picked up or returned
    const at = String(b.film_at ?? "");
    try { wall(at); } catch { throw new Bad("Please pick the date and time."); }
    if (wall(at) < now(d) - 864e5) throw new Bad("That date is in the past.");
    return { lines: [] as Line[], days: 0, start: nyToUtc(at), end: nyToUtc(at), pickup: at, ret: at, keys: [] as string[] };
  }
  const catalog: Item[] = await d.rpc("rental_catalog");
  const lines = linesOf(b, catalog);
  const pickup = String(b.pickup ?? ""), ret = String(b.return ?? "");
  const days = daysOf(pickup, ret);
  const start = nyToUtc(pickup), end = nyToUtc(ret);
  if (Date.parse(end) < now(d)) throw new Bad("Those dates are in the past.");
  return { lines, days, start, end, pickup, ret, keys: lines.map((l) => l.key) };
}
/** A shoot holds the camera and the interface from midnight of its day to noon the next, the same as our own events do. */
function shootOf(b: Any, work: Work[], fallback: string) {
  if (!work.some((w) => filmOf(w.type))) return { film_at: null, hold: null };
  const film_at = String(b.film_at || fallback), day = new Date(wall(film_at)).toISOString().slice(0, 10), next = new Date(wall(film_at) + 864e5).toISOString().slice(0, 10);
  return { film_at, hold: work.some(isShoot) ? { reserves: FILM_GEAR, start: nyToUtc(day + "T00:00"), end: nyToUtc(next + "T12:00") } : null };
}
function person(b: Any) {
  const name = clip(b.name, 120), email = clip(b.email, 200).toLowerCase();
  if (name.length < 2) throw new Bad("Please add the renter's full name.");
  if (!EMAIL.test(email)) throw new Bad("Please add a valid email.");
  return { name, email };
}
function phoneOf(b: Any) {
  const phone = clip(b.phone, 40);
  if (phone.replace(/\D/g, "").length < 10) throw new Bad("Please add a phone number with area code.");
  return phone;
}
/** Sends, records what happened on the rental, and never throws: a signature must not be lost to a mail outage. */
async function tell(d: Deps, id: string, key: string, m: Parameters<Deps["email"]>[0]): Promise<string | null> {
  let failed: string | null = null;
  try { await d.email(m); } catch (e) { failed = (e as Error).message || "failed"; console.error("rental email", key, failed); }
  await d.rpc("rental_log_email", { p_id: id, p_entry: { [key]: { at: new Date().toISOString(), ok: !failed, error: failed } } }).catch(() => {});
  return failed;
}
type Config = { methods: Method[]; alert_email: string | null; pickup_time: string; return_time: string; pickup_location: string; tax_on: boolean; tax_rate: number; tax_delivery: boolean; company: string; signer: string; film_rates: FilmRates; film_share_pct: number };
const config = (d: Deps): Promise<Config> => d.rpc("rental_config");
const onKeys = (c: Config) => c.methods.filter((m) => m.on).map((m) => m.key);
const payFor = (c: Config, key: string) => payHtml(c.methods.find((m) => m.key === key), key);
const taxOf = (c: Config, rate: unknown = null, exempt = false): Tax => c.tax_on ? { rate: taxRate(rate, Number(c.tax_rate)), delivery: c.tax_delivery, exempt } : null;
const taxCols = (m: Any) => ({ tax_rate: m.tax_rate, tax_amount: m.tax, taxable_amount: m.taxable, tax_exempt: m.tax_exempt });
const now = (d: Deps) => d.now?.() ?? Date.now();
const b64 = (u: Uint8Array) => { let s = ""; for (let i = 0; i < u.length; i += 8192) s += String.fromCharCode(...u.subarray(i, i + 8192)); return btoa(s); };
const counter = (a: Any) => a.admin_signed_at ? { name: a.admin_signature_url, at: a.admin_signed_at } : null;
const first = (s: Any) => esc(s.customer.name.split(" ")[0]);
const longDate = (day: string) => esc(new Date(day.slice(0, 10) + "T12:00Z").toLocaleDateString("en-US", { timeZone: "UTC", month: "long", day: "numeric", year: "numeric" }));
const invoiceUrl = (d: Deps, m: Any) => `${d.site}/invoice.html?t=${m.invoice.token}`;
const live = (m: Any) => m?.invoice && m.invoice.status !== "void";
const invoiceLine = (d: Deps, m: Any) => live(m) ? `<p style="margin:18px 0 0;"><strong>Invoice ${esc(m.invoice.no)}:</strong> total ${usd(m.totals.total)}, ` +
  (Number(m.totals.balance) > 0 ? `<strong>${usd(m.totals.balance)} due</strong>` : "paid in full") + ".</p>" + button(invoiceUrl(d, m), "View your invoice") : "";
/** Who may sign for the company, exactly as it stood when the renter signed. */
const signerFor = (me: Staff, c: Config, s: Any) => me.is_owner ? (s?.company ? s.owner : c.signer) : `${me.name}, ${s?.company || c.company}`;
const dash = (d: Deps, id: string) => `${d.site}/dashboard.html?goto=rental&id=${id}`;

/** Both sides' copies. Once countersigned it is the final one, with the signed PDF attached. */
async function copies(d: Deps, a: Any) {
  const s = a.signed_snapshot, c = counter(a), html = fullHtml(s, c), cfg = await config(d), dates = when(s.pickup_local), co = s.company, W = words(s);
  const m = c ? await d.rpc("rental_money", { p_id: a.id }) : null;
  const pay = a.paid_at || a.status === "cancelled" ? "" : payFor(cfg, s.signed.payment_method);
  const attachments = c ? [{ filename: `Come-With-${W.file}-Agreement-${s.pickup_local.slice(0, 10)}.pdf`, content: b64(agreementPdf(s, c)) }] : undefined;
  const toCustomer = c
    ? { subject: `${W.Noun} confirmed: ${dates}`, html: mail(`Your ${W.noun} is confirmed`, `<p>Both sides have signed. Your final signed copy is attached as a PDF.</p>${invoiceLine(d, m)}${pay}${html}`, co) }
    : { subject: `You signed: Come With ${W.what}, ${dates}`, html: mail("We have your signature", `<p>Your copy is below. The ${W.noun} is confirmed once Come With signs, and you will get the final copy then.</p>${pay}${html}`, co) };
  const toOwner = c
    ? { subject: `Final copy: ${s.customer.name}, ${dates}`, html: mail(`${W.Noun} confirmed: ${s.customer.name}`, button(dash(d, a.id), `Open the ${W.noun}`) + html, co) }
    : { subject: `Signed by customer, needs you: ${s.customer.name}, ${dates}`, html: mail(`${s.customer.name} signed`,
        (s.quote_delivery ? "<p><strong>They want delivery.</strong> Add the fee and send it to them to approve before you countersign.</p>" : "") +
        (a.source === "public" ? "<p>Signed on the public form, so no gear is held yet. Availability is checked again when you countersign.</p>" : "") +
        button(dash(d, a.id), s.quote_delivery ? "Open and add the delivery fee" : "Open and countersign") + html, co) };
  const key = c ? "final" : "signed";
  const [x, y] = await Promise.all([
    tell(d, a.id, key + "_customer", { to: s.customer.email, attachments, ...toCustomer }),
    cfg.alert_email ? tell(d, a.id, key + "_owner", { to: cfg.alert_email, reply_to: s.customer.email, attachments, ...toOwner }) : Promise.resolve("no alert email"),
  ]);
  return { customer_emailed: !x, owner_emailed: !y };
}

/** The private form. Also used to resend it exactly as it is. */
async function sendForm(d: Deps, a: Any) {
  const o = a.offer, m = o.money, W = words(o), link = `${d.site}/sign.html?rental=${a.link_token}`;
  const items = [...o.lines.map((l: Any) => l.label), ...(o.work || []).map((w: Any) => w.description)];
  const failed = await tell(d, a.id, "form_customer", { to: o.customer.email, subject: `Your ${W.what} with Come With: review and sign`,
    html: mail(`Your ${W.noun} is ready to sign`, `<p>Hi ${first(o)},</p><p>Check the details, read the terms and sign on your phone. It takes about two minutes, with nothing to download or print.</p>` +
      `<p>${items.map(esc).join("<br>")}<br>${o.kind === "service" ? esc(when(o.film_at)) : `${esc(when(o.pickup_local))} to ${esc(when(o.return_local))}`}<br><strong>Total ${usd(m.total)}</strong>${taxOff(m) ? TAX_SMALL : ""}${o.deposit ? `, plus a ${usd(o.deposit)} damage deposit` : ""}</p>` +
      button(link, "Review and sign") + `<p style="font-size:14px;">This link is private to you and works until ${esc(new Date(a.link_expires_at).toLocaleString("en-US", { timeZone: "America/New_York", month: "long", day: "numeric", hour: "numeric", minute: "2-digit" }))}. Questions? Just reply.</p>`, o.company) });
  return { link, failed };
}
/** Money mails, all built from what is on file, so a resend says the same thing. */
async function moneyMail(d: Deps, id: string, kind: "receipt" | "refund" | "invoice"): Promise<string | null> {
  const [a, m, cfg] = await Promise.all([d.rpc("rental_get", { p_id: id }), d.rpc("rental_money", { p_id: id }), config(d)]), s = a.signed_snapshot, t = m.totals, W = words(s);
  const owes = Number(t.balance) > 0, pay = owes ? payFor(cfg, s.signed.payment_method) : "", bill = live(m) ? button(invoiceUrl(d, m), "View your invoice") : "";
  const last = m.payments.filter((p: Any) => (kind === "refund") === (Number(p.amount) < 0)).at(-1);
  let subject: string, title: string, body: string;
  if (kind === "invoice") {
    subject = `Invoice ${m.invoice.no} updated: ${usd(t.balance)} due`; title = "Your invoice was updated";
    body = `<p>Hi ${first(s)},</p><p>We updated the invoice for your ${W.noun}. Your signed agreement has not changed. ${owes ? `<strong>${usd(t.balance)} is due.</strong>` : "Nothing is due."}</p>`;
  } else if (kind === "refund") {
    const v = usd(-Number(last.amount)); subject = `Refund: ${v} from your Come With ${W.noun}`; title = "Refund sent";
    body = `<p>Hi ${first(s)},</p><p>We refunded <strong>${v}</strong> by ${esc(last.method)} on ${longDate(last.on)}${Number(last.tax) ? `, including ${usd(-Number(last.tax))} of sales tax` : ""}.${a.status === "cancelled" ? ` This ${W.noun} is cancelled.` : ""}</p>`;
  } else {
    const v = last ? usd(last.amount) : ""; subject = last ? `Receipt: ${v} for your Come With ${W.noun}` : "Receipt: your damage deposit"; title = last ? "Payment received" : "Deposit received";
    body = (last ? `<p>Thanks, ${first(s)}. We received <strong>${v}</strong> by ${esc(last.method)} on ${longDate(last.on)}${Number(last.tax) ? `, including ${usd(last.tax)} of sales tax` : ""}. ${owes ? `<strong>${usd(t.balance)} is still due.</strong>` : "You are paid in full."}</p>` : `<p>Thanks, ${first(s)}.</p>`) +
      (a.deposit_received_at ? `<p>We also have your <strong>${usd(a.deposit_amount)} damage deposit</strong>. It is separate from the rental payment.</p>` : "");
  }
  return await tell(d, id, `${kind}_customer`, { to: s.customer.email, subject, html: mail(title, body + invoiceTable(m) + bill + pay, s.company) });
}
const METHODS = ["Venmo", "Zelle", "Cash"], SOURCES = ["bank", "personal", "paypal", "other"];
function moved(b: Any, d: Deps, how: string[], where: string) {
  const date = String(b.date ?? ""), method = String(b.method ?? ""), source = String(b.cash_source ?? "");
  wall(date + "T00:00");
  if (Date.parse(date + "T00:00Z") > now(d) + 864e5) throw new Bad("That date is in the future.");
  if (!how.includes(method)) throw new Bad("Pick how it was paid.");
  if (!SOURCES.includes(source)) throw new Bad(where);
  return { p_date: date, p_method: method, p_cash_source: source };
}
const UUID = /^[0-9a-f-]{36}$/i;

async function route(b: Any, d: Deps): Promise<Reply> {
  const action = String(b?.action ?? "");

  // ------------------------------------------------------------ public
  if (action === "catalog") {
    const [items, c] = await Promise.all([d.rpc("rental_catalog"), config(d)]);
    return ok({ items, terms: TERMS, terms_id: TERMS_ID, consent: CONSENT_TAP, payments: onKeys(c), pickup_time: c.pickup_time, return_time: c.return_time, pickup_location: c.pickup_location, tax: taxOf(c), company: c.company, signer: c.signer });
  }
  if (action === "availability") {
    const pickup = String(b.pickup ?? ""), ret = String(b.return ?? "");
    daysOf(pickup, ret);
    return ok({ free: await d.rpc("rental_free", { p_start: nyToUtc(pickup), p_end: nyToUtc(ret) }) });
  }
  if (action === "submit") {
    if (clip(b.website, 10)) return ok({ ok: true });                                     // honeypot: pretend
    const r = await build(b, d), cfg = await config(d), money = total(r.lines, r.days, 0, 0, taxOf(cfg));
    // The page shows a price; the price is OURS. If they differ, nothing is signed until the renter has seen the new one.
    if (Number(b.expect) !== money.total) return no(409, `The price changed since you opened this page. Your new total is ${usd(money.total)}. Please check it and sign again.`, "RENTAL_PRICE");
    if (b.terms_id !== TERMS_ID) return no(409, "The terms were updated since you opened this page. Please read them again, then sign.", "RENTAL_TERMS");
    const who = person(b), phone = phoneOf(b), payment = String(b.payment ?? ""), delivery = clip(b.delivery, 300) || null;
    if (b.how === "Delivery" && !delivery) throw new Bad("Please add your delivery address.");
    if (!onKeys(cfg).includes(payment)) return no(409, "That way to pay is not available any more. Please pick another.", "RENTAL_PAYMENT");
    if (wall(r.pickup) < now(d) - 864e5) throw new Bad("That pickup date is in the past.");
    const taken: Any[] = await d.rpc("rental_conflicts", { p_items: r.keys, p_start: r.start, p_end: r.end });
    if (taken.length) return no(409, `Not available on your dates: ${taken.map((c) => c.label).join(", ")}. Please change your gear or dates.`, "RENTAL_TAKEN");
    const offer = { customer: who, lines: r.lines, pickup_local: r.pickup, return_local: r.ret, delivery, quote_delivery: !!delivery, pickup_place: cfg.pickup_location, money, deposit: 0,
      note: null, renter_note: clip(b.note, 1000) || null, terms: termsFor(money.late_fee), consent: CONSENT_TAP, company: cfg.company, owner: cfg.signer };
    const s = await d.rpc("rental_submit", { p: { ...who, phone, payment, delivery_address: delivery, note: offer.renter_note, lines: r.lines, start: r.start, end: r.end,
      pickup_local: r.pickup, days: r.days, subtotal: money.subtotal, total: money.total, late_fee: money.late_fee, ...taxCols(money), offer, ip: d.ip, agent: clip(d.agent, 300) } });
    const sent = await copies(d, await d.rpc("rental_get", { p_id: s.id }));
    return ok({ ok: true, link: `${d.site}/sign.html?rental=${s.token}`, total: usd(money.total), tax_off: taxOff(money), pay: payFor(cfg, payment), customer_emailed: sent.customer_emailed });
  }

  // ------------------------------------------------------------ the renter, by private link
  if (action === "view" || action === "sign") {
    const token = clip(b.token, 100);
    if (!/^[0-9a-f]{48}$/.test(token)) return no(404, SAID.RENTAL_GONE[1], "RENTAL_GONE");
    if (action === "sign") {
      const name = clip(b.name, 120), payment = String(b.payment ?? "");
      if (name.length < 2) throw new Bad("Please type your full name.");
      const phone = phoneOf(b);
      if (!onKeys(await config(d)).includes(payment)) throw new Bad("Please pick how you will pay.");
      const id = await d.rpc("rental_sign", { p_token: token, p_rev: Number(b.rev) || 0, p_name: name, p_phone: phone, p_payment: payment, p_ip: d.ip, p_agent: clip(d.agent, 300) });
      const sent = await copies(d, await d.rpc("rental_get", { p_id: id }));
      return ok({ ok: true, ...sent });
    }
    const a = await d.rpc("rental_get", { p_token: token });
    if (!a || !a.offer || a.status === "cancelled") return no(404, SAID.RENTAL_GONE[1], "RENTAL_GONE");
    if (a.client_signed_at) {
      const m = a.admin_signed_at ? await d.rpc("rental_money", { p_id: a.id }) : null;
      return ok({ signed: true, title: titleOf(a.signed_snapshot), noun: words(a.signed_snapshot).noun, invoice: live(m) ? { no: m.invoice.no, url: invoiceUrl(d, m), total: usd(m.totals.total), balance: Number(m.totals.balance) > 0 ? usd(m.totals.balance) : "" } : null, countersigned: !!a.admin_signed_at, summary: summaryHtml(a.signed_snapshot), terms: termsHtml(a.signed_snapshot),
        signatures: signaturesHtml(a.signed_snapshot, counter(a)), pay: a.paid_at ? "" : payFor(await config(d), a.signed_snapshot.signed.payment_method) });
    }
    if (Date.parse(a.link_expires_at) < now(d)) return no(410, SAID.RENTAL_EXPIRED[1], "RENTAL_EXPIRED");
    return ok({ signed: false, title: titleOf(a.offer), noun: words(a.offer).noun, rev: a.offer_rev, phone: a.customer_phone || "", payment: a.payment_method || "", total: usd(a.total_amount), tax_off: taxOff(a.offer.money), payments: onKeys(await config(d)),
      summary: summaryHtml(a.offer), terms: termsHtml(a.offer) });
  }

  // ------------------------------------------------------------ staff
  const me = await d.staff();
  if (!me) return no(401, "Please sign in to the dashboard.");

  if (action === "quote" || action === "send") {
    const r = await build(b, d), service = b.service === true;
    const delivery = service ? 0 : amount(b.delivery_fee, "Delivery fee"), deposit = service ? 0 : amount(b.deposit, "Deposit"), discount = amount(b.discount, "Discount");
    const cfg = await config(d), id = b.id ? String(b.id) : null;
    // Exempt = Keith has a certificate on file for this email. It is looked up here; a browser cannot claim it.
    const exempt: boolean = cfg.tax_on && EMAIL.test(clip(b.email, 200)) ? await d.rpc("rental_is_exempt", { p_email: clip(b.email, 200) }) : false;
    const work = workOf(b.work, cfg.film_rates), film = work.some((w) => filmOf(w.type));
    if (service && !film) throw new Bad("Add at least one filming or editing line.");
    const shoot = shootOf(b, work, r.pickup), hold = shoot.hold, money = total(r.lines, r.days, delivery, discount, taxOf(cfg, b.tax_rate, exempt), work);
    if (action === "quote") {
      return ok({ lines: r.lines, work, money, deposit, film_at: shoot.film_at,
        conflicts: await d.rpc("rental_check", { p_items: r.keys, p_start: r.start, p_end: r.end, p_reserves: hold?.reserves ?? [], p_hold_start: hold?.start ?? null, p_hold_end: hold?.end ?? null, p_exclude: id }) });
    }
    const who = person(b), address = service ? "" : clip(b.delivery_address, 300), location = clip(b.location, 300), note = clip(b.note, 1500);
    if (delivery && !address) throw new Bad("Add the delivery address, or set the delivery fee to 0.");
    if (hold && service && !location) throw new Bad("Add where the filming is.");
    const filming = film ? { kind: service ? "service" : "both", film_at: shoot.film_at, shoot: !!hold, location: location || null, revision_rate: Number(cfg.film_rates.edit_hour) } : {};
    const offer = { ...filming, customer: who, lines: r.lines, work, pickup_local: r.pickup, return_local: r.ret, delivery: address || null, pickup_place: cfg.pickup_location, money, deposit, note: note || null,
      terms: service ? serviceTermsFor(cfg.film_rates.edit_hour) : film ? [...termsFor(money.late_fee), ...serviceTermsFor(cfg.film_rates.edit_hour, TERMS.length)] : termsFor(money.late_fee),
      consent: film ? CONSENT.replace("Equipment Rental Agreement", titleOf(filming)) : CONSENT, company: cfg.company, owner: cfg.signer };
    const s = await d.rpc("rental_send", { p_user: me.id, p: { id, service_only: service, location: location || null, reserves: hold?.reserves ?? [], hold_start: hold?.start ?? null, hold_end: hold?.end ?? null, ...who, lines: r.lines, start: r.start, end: r.end, pickup_local: r.pickup, days: r.days,
      delivery_address: address || null, delivery_fee: delivery, discount, subtotal: money.subtotal, total: money.total, deposit, late_fee: money.late_fee, ...taxCols(money), offer } });
    const { link, failed } = await sendForm(d, await d.rpc("rental_get", { p_id: s.id }));
    return ok({ id: s.id, link, expires_at: s.expires_at, emailed: !failed, email_error: failed, money });
  }

  // ---- money across rentals
  const master = (what: string) => { if (!me.is_master) throw new Denied(`Only Keith or Martin can ${what}.`); };
  const sees = () => { if (!me.is_master && !me.sees_money) throw new Denied("You do not have access to rental money."); };
  if (action === "people") { sees(); return ok(await d.rpc("rental_people")); }
  if (action === "owed") { sees(); return ok(await d.rpc("rental_owed")); }
  if (action === "payout") {
    master("pay people out");
    const ids = [...new Set((Array.isArray(b.ids) ? b.ids : []).map(String))] as string[];
    if (!ids.length || ids.some((x) => !UUID.test(x))) throw new Bad("Tick at least one amount.");
    return ok({ ok: true, ...(await d.rpc("rental_payout", { p_ids: ids, ...moved(b, d, [...METHODS, "Bank transfer", "Other"], "Pick where the money came from."), p_user: me.id })) });
  }
  if (action === "owners_set") {
    master("change who owns the gear");
    const owners = (Array.isArray(b.owners) ? b.owners : []).map((o: Any) => ({ actor_id: String(o.actor_id ?? ""), pct: Number(o.pct) }));
    if (owners.some((o: Any) => !UUID.test(o.actor_id) || !(o.pct > 0 && o.pct <= 100))) throw new Bad("Each owner needs a name and a share.");
    await d.rpc("rental_owners_set", { p_pool: clip(b.pool, 40), p_owners: owners });
    return ok({ ok: true });
  }

  const id = clip(b.id, 40);
  if (!UUID.test(id)) return no(400, "Which rental?");
  if (action === "crew") {
    master("pick who does the job");
    const pct = b.pct == null || String(b.pct).trim() === "" ? null : Number(b.pct), crew = (Array.isArray(b.crew) ? b.crew : []).map((o: Any) => ({ actor_id: String(o.actor_id ?? ""), pct: Number(o.pct) }));
    if (pct !== null && !(pct >= 0 && pct <= 100)) throw new Bad("Their share has to be between 0 and 100.");
    if (crew.some((o: Any) => !UUID.test(o.actor_id) || !(o.pct > 0 && o.pct <= 100))) throw new Bad("Each row needs a person and a part.");
    if (new Set(crew.map((o: Any) => o.actor_id)).size !== crew.length) throw new Bad("Someone is on there twice.");
    if (crew.length && Math.abs(crew.reduce((t: number, o: Any) => t + o.pct, 0) - 100) > 1e-9) throw new Bad("Their parts have to add up to 100%.");
    return ok({ ok: true, ...(await d.rpc("rental_crew_set", { p_id: id, p_pct: pct, p_crew: JSON.stringify(crew), p_user: me.id })) });
  }
  if (action === "money") { sees(); return ok(await d.rpc("rental_money", { p_id: id })); }
  if (action === "countersign") {
    master("countersign");
    const pct = b.share == null || String(b.share).trim() === "" ? null : Number(b.share);
    if (pct !== null && !(pct >= 0 && pct <= 100)) throw new Bad("The gear owner share has to be between 0 and 100.");
    const [c, a] = await Promise.all([config(d), d.rpc("rental_get", { p_id: id })]);
    const r = await d.rpc("rental_mark", { p_id: id, p_what: action, p_name: signerFor(me, c, a?.signed_snapshot), p_pct: pct, p_user: me.id });
    return ok({ ok: true, ...r, ...(r.did ? await copies(d, await d.rpc("rental_get", { p_id: id })) : {}) });
  }
  if (action === "paid") {
    master("record payments");
    const how = moved(b, d, METHODS, "Pick where the money landed.");
    const r = await d.rpc("rental_paid", { p_id: id, ...how, p_deposit: b.deposit === true, p_user: me.id,
      p_amount: b.amount == null || b.amount === "" ? undefined : amount(b.amount, "The payment"), p_balance: b.balance == null ? undefined : amount(b.balance, "The balance") });
    if (!r.did) return ok({ ok: true, ...r });
    return ok({ ok: true, ...r, receipt_emailed: !(await moneyMail(d, id, "receipt")) });
  }
  if (action === "charge") {
    master("add charges");
    const late = b.late ? Math.floor(Number(b.late.days)) : 0;
    if (b.late && !(late >= 1 && late <= 365)) throw new Bad("How many days late?");
    const lines = b.late ? [{ type: "late_fee", qty: late, taxable: false }]   // never taxed (Keith, 2026-12-28)
      : await (async () => {
        const [cfg, m, a] = await Promise.all([config(d), d.rpc("rental_money", { p_id: id }), d.rpc("rental_get", { p_id: id })]), had = (m?.lines || []).filter((l: Any) => l.kind === "film");
        const covered = had.some((l: Any) => l.type === "film_rush") ? [] : had.map((l: Any) => ({ ...l, qty: Number(l.qty), rate: Number(l.rate) }));
        const out: Any[] = workOf(b.work, cfg.film_rates, covered);
        // A shoot added now holds the camera and interface. One already on the booking keeps the date it has.
        if (out.some(isShoot) && a && !(a.reserves || []).length) {
          if (!b.film_at) throw new Bad("Pick the filming date.");
          out[0] = { ...out[0], hold: shootOf(b, out, "").hold };
        }
        return out;
      })();
    if (!lines.length) throw new Bad("Add at least one work line.");
    const r = await d.rpc("rental_charge", { p_id: id, p_lines: JSON.stringify(lines), p_user: me.id });
    return ok({ ok: true, ...r, emailed: !(await moneyMail(d, id, "invoice")) });
  }
  if (action === "uncharge") {
    master("remove charges");
    if (!UUID.test(String(b.line))) return no(400, "Which line?");
    const r = await d.rpc("rental_uncharge", { p_id: id, p_line: b.line });
    return ok({ ok: true, ...r, emailed: !(await moneyMail(d, id, "invoice")) });
  }
  if (action === "refund") {
    master("refund a payment");
    const r = await d.rpc("rental_refund", { p_id: id, p_amount: amount(b.amount, "The refund"), ...moved(b, d, METHODS, "Pick where the money came from."), p_user: me.id });
    return ok({ ok: true, ...r, emailed: !(await moneyMail(d, id, "refund")) });
  }
  if (action === "cancel") {
    const a = await d.rpc("rental_get", { p_id: id });
    if (a?.admin_signed_at) master("cancel a confirmed rental");
    const back = amount(b.refund, "The refund");
    const r = await d.rpc("rental_cancel", { p_id: id, ...(back ? { p_refund: back, ...moved(b, d, METHODS, "Pick where the money came from.") } : {}), p_user: me.id });
    return ok({ ok: true, ...r, ...(back && r.did ? { emailed: !(await moneyMail(d, id, "refund")) } : {}) });
  }
  if (action === "work_save") {
    master("set work pay");
    if (b.remove === true) return ok({ ok: true, ...(await d.rpc("rental_work_save", { p_id: id, p: { payable_id: clip(b.payable_id, 40), remove: true }, p_user: me.id })) });
    const [w] = workOf([{ type: b.type, description: b.description, hourly: b.hourly, qty: b.qty, rate: b.rate }]);
    if (!UUID.test(String(b.actor_id))) throw new Bad("Pick who did the work.");
    return ok({ ok: true, ...(await d.rpc("rental_work_save", { p_user: me.id, p_id: id, p: { payable_id: b.payable_id || undefined, actor_id: b.actor_id, type: w.type, description: w.description,
      hours: w.hourly ? w.qty : undefined, rate: w.hourly ? w.rate : undefined, amount: workAmount(w) } })) });
  }
  if (action === "picked_up" || action === "returned" || action === "done" || action === "deposit_returned") return ok({ ok: true, ...(await d.rpc("rental_mark", { p_id: id, p_what: action })) });
  if (action === "resend") {                // exactly what is on file, nothing re-priced
    const a = await d.rpc("rental_get", { p_id: id }), key = String(b.mail ?? "");
    if (!a) return no(404, "That rental is gone.");
    if (key === "form") {
      if (a.status !== "sent" || !a.offer || Date.parse(a.link_expires_at) < now(d)) return no(409, "That form is signed or its link has expired. Use Edit / resend.");
      return ok({ ok: true, emailed: !(await sendForm(d, a)).failed });
    }
    if (!a.signed_snapshot) return no(409, "The renter has not signed yet.");
    if (key === "receipt" || key === "refund" || key === "invoice") {
      const m = await d.rpc("rental_money", { p_id: id });
      if (!m?.invoice || (key !== "invoice" && !m.payments.some((p: Any) => (key === "refund") === (Number(p.amount) < 0)) && !(key === "receipt" && a.deposit_received_at))) return no(409, "There is nothing to resend.");
      return ok({ ok: true, emailed: !(await moneyMail(d, id, key)) });
    }
    return ok({ ok: true, ...(await copies(d, a)) });
  }
  return no(400, "Unknown action");
}
