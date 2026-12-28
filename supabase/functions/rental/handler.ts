// What the `rental` function does, with its I/O passed in so scripts/test_rental_flow.mjs can run this very file
// against a throwaway Postgres.
//
//  public   catalog                       what can be rented, prices, terms, payment method NAMES, default times
//           availability {pickup, return}          units free per gear, never who has the rest
//           submit {gear, pickup, return, delivery, name, email, phone, payment, expect, terms_id, ...}
//                                         -> signed by the customer, waiting for Come With; emails both sides
//  token    view {token}                  the form (or, once signed, the signed copy)
//           sign {token, rev, name, phone, payment}     -> saves the exact offer, emails both sides
//  staff    quote / send / countersign / picked_up / returned / paid / deposit_returned / resend_copy
//
// Prices, days, totals and terms are worked out here from the database; nothing a browser sends as a price is read,
// except the staff-only delivery fee, deposit and discount.

import { amount, Bad, daysOf, type Item, linesOf, nyToUtc, type Tax, taxRate, total, wall } from "./math.ts";
import { agreementPdf, button, CONSENT, CONSENT_TAP, esc, fullHtml, mail, type Method, OWNER, payHtml, signaturesHtml, summaryHtml, TAX_SMALL, taxOff, TERMS, TERMS_ID, termsFor, termsHtml, usd, when } from "./doc.ts";

// deno-lint-ignore no-explicit-any
type Any = any;
export type Staff = { id: string | null; name: string; is_owner: boolean; is_master: boolean };
export type Deps = {
  rpc: (fn: string, args?: Record<string, unknown>) => Promise<Any>;           // throws Error(message)
  staff: () => Promise<Staff | null>;                                          // who is calling, if they may use Agreements
  email: (m: { to: string; subject: string; html: string; reply_to?: string; attachments?: { filename: string; content: string }[] }) => Promise<void>;   // throws on failure
  site: string; ip: string; agent: string; now?: () => number;
};
export type Reply = { status: number; body: Any };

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
    for (const k in SAID) if (m.includes(k)) return no(SAID[k][0], SAID[k][1], k);
    if (m.includes("RENTAL_CONFLICT: ")) return no(409, "Already booked. " + m.split("RENTAL_CONFLICT: ")[1], "RENTAL_CONFLICT");
    console.error("rental", b?.action, m);
    // Our own guard messages are written for people; anything else stays in the log.
    if (/^(This rental|The renter|Countersign|Mark it|A rental)/.test(m)) return no(409, m);
    return no(500, "Something went wrong. Please try again.");
  }
}

async function build(b: Any, d: Deps) {
  const catalog: Item[] = await d.rpc("rental_catalog");
  const lines = linesOf(b, catalog);
  const pickup = String(b.pickup ?? ""), ret = String(b.return ?? "");
  const days = daysOf(pickup, ret);
  const start = nyToUtc(pickup), end = nyToUtc(ret);
  if (Date.parse(end) < now(d)) throw new Bad("Those dates are in the past.");
  return { lines, days, start, end, pickup, ret, keys: lines.map((l) => l.key) };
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
type Config = { methods: Method[]; alert_email: string | null; pickup_time: string; return_time: string; pickup_location: string; tax_on: boolean; tax_rate: number; tax_delivery: boolean };
const config = (d: Deps): Promise<Config> => d.rpc("rental_config");
const onKeys = (c: Config) => c.methods.filter((m) => m.on).map((m) => m.key);
const payFor = (c: Config, key: string) => payHtml(c.methods.find((m) => m.key === key), key);
const taxOf = (c: Config, rate: unknown = null, exempt = false): Tax => c.tax_on ? { rate: taxRate(rate, Number(c.tax_rate)), delivery: c.tax_delivery, exempt } : null;
const taxCols = (m: Any) => ({ tax_rate: m.tax_rate, tax_amount: m.tax, taxable_amount: m.taxable, tax_exempt: m.tax_exempt });
const now = (d: Deps) => d.now?.() ?? Date.now();
const b64 = (u: Uint8Array) => { let s = ""; for (let i = 0; i < u.length; i += 8192) s += String.fromCharCode(...u.subarray(i, i + 8192)); return btoa(s); };
const counter = (a: Any) => a.admin_signed_at ? { name: a.admin_signature_url, at: a.admin_signed_at } : null;
const dash = (d: Deps, id: string) => `${d.site}/dashboard.html?goto=rental&id=${id}`;

/** Both sides' copies. Once countersigned it is the final one, with the signed PDF attached. */
async function copies(d: Deps, a: Any) {
  const s = a.signed_snapshot, c = counter(a), html = fullHtml(s, c), cfg = await config(d), dates = when(s.pickup_local);
  const pay = payFor(cfg, s.signed.payment_method);
  const attachments = c ? [{ filename: `Come-With-Rental-Agreement-${s.pickup_local.slice(0, 10)}.pdf`, content: b64(agreementPdf(s, c)) }] : undefined;
  const toCustomer = c
    ? { subject: `Rental confirmed: ${dates}`, html: mail("Your rental is confirmed", `<p>Both sides have signed. Your final signed copy is attached as a PDF.</p>${pay}${html}`) }
    : { subject: `You signed: Come With equipment rental, ${dates}`, html: mail("We have your signature", `<p>Your copy is below. The rental is confirmed once Come With signs, and you will get the final copy then.</p>${pay}${html}`) };
  const toOwner = c
    ? { subject: `Final copy: ${s.customer.name}, ${dates}`, html: mail(`Rental confirmed: ${s.customer.name}`, html) }
    : { subject: `Signed by customer, needs you: ${s.customer.name}, ${dates}`, html: mail(`${s.customer.name} signed`,
        (s.quote_delivery ? "<p><strong>They want delivery.</strong> Add the fee and send it to them to approve before you countersign.</p>" : "") +
        (a.source === "public" ? "<p>Signed on the public form, so no gear is held yet. Availability is checked again when you countersign.</p>" : "") +
        button(dash(d, a.id), s.quote_delivery ? "Open and add the delivery fee" : "Open and countersign") + html) };
  const key = c ? "final" : "signed";
  const [x, y] = await Promise.all([
    tell(d, a.id, key + "_customer", { to: s.customer.email, attachments, ...toCustomer }),
    cfg.alert_email ? tell(d, a.id, key + "_owner", { to: cfg.alert_email, reply_to: s.customer.email, attachments, ...toOwner }) : Promise.resolve("no alert email"),
  ]);
  return { customer_emailed: !x, owner_emailed: !y };
}

async function route(b: Any, d: Deps): Promise<Reply> {
  const action = String(b?.action ?? "");

  // ------------------------------------------------------------ public
  if (action === "catalog") {
    const [items, c] = await Promise.all([d.rpc("rental_catalog"), config(d)]);
    return ok({ items, terms: TERMS, terms_id: TERMS_ID, consent: CONSENT_TAP, payments: onKeys(c), pickup_time: c.pickup_time, return_time: c.return_time, pickup_location: c.pickup_location, tax: taxOf(c) });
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
      note: null, renter_note: clip(b.note, 1000) || null, terms: termsFor(money.late_fee), consent: CONSENT_TAP, owner: OWNER };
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
      return ok({ signed: true, countersigned: !!a.admin_signed_at, summary: summaryHtml(a.signed_snapshot), terms: termsHtml(a.signed_snapshot),
        signatures: signaturesHtml(a.signed_snapshot, counter(a)), pay: a.paid_at ? "" : payFor(await config(d), a.signed_snapshot.signed.payment_method) });
    }
    if (Date.parse(a.link_expires_at) < now(d)) return no(410, SAID.RENTAL_EXPIRED[1], "RENTAL_EXPIRED");
    return ok({ signed: false, rev: a.offer_rev, phone: a.customer_phone || "", payment: a.payment_method || "", total: usd(a.total_amount), tax_off: taxOff(a.offer.money), payments: onKeys(await config(d)),
      summary: summaryHtml(a.offer), terms: termsHtml(a.offer) });
  }

  // ------------------------------------------------------------ staff
  const me = await d.staff();
  if (!me) return no(401, "Please sign in to the dashboard.");

  if (action === "quote" || action === "send") {
    const r = await build(b, d);
    const delivery = amount(b.delivery_fee, "Delivery fee"), deposit = amount(b.deposit, "Deposit"), discount = amount(b.discount, "Discount");
    const cfg = await config(d), id = b.id ? String(b.id) : null;
    // Exempt = Keith has a certificate on file for this email. It is looked up here; a browser cannot claim it.
    const exempt: boolean = cfg.tax_on && EMAIL.test(clip(b.email, 200)) ? await d.rpc("rental_is_exempt", { p_email: clip(b.email, 200) }) : false;
    const money = total(r.lines, r.days, delivery, discount, taxOf(cfg, b.tax_rate, exempt));
    if (action === "quote") {
      return ok({ lines: r.lines, money, deposit, conflicts: await d.rpc("rental_conflicts", { p_items: r.keys, p_start: r.start, p_end: r.end, p_exclude: id }) });
    }
    const who = person(b), address = clip(b.delivery_address, 300), note = clip(b.note, 1500);
    if (delivery && !address) throw new Bad("Add the delivery address, or set the delivery fee to 0.");
    const offer = { customer: who, lines: r.lines, pickup_local: r.pickup, return_local: r.ret, delivery: address || null, pickup_place: cfg.pickup_location, money, deposit, note: note || null,
      terms: termsFor(money.late_fee), consent: CONSENT, owner: OWNER };
    const s = await d.rpc("rental_send", { p_user: me.id, p: { id, ...who, lines: r.lines, start: r.start, end: r.end, pickup_local: r.pickup, days: r.days,
      delivery_address: address || null, delivery_fee: delivery, discount, subtotal: money.subtotal, total: money.total, deposit, late_fee: money.late_fee, ...taxCols(money), offer } });
    const link = `${d.site}/sign.html?rental=${s.token}`;
    const failed = await tell(d, s.id, "form_customer", { to: who.email, subject: `Your equipment rental with Come With: review and sign`,
      html: mail("Your rental is ready to sign", `<p>Hi ${esc(who.name.split(" ")[0])},</p><p>Check the details, read the terms and sign on your phone. It takes about two minutes, with nothing to download or print.</p>` +
        `<p>${r.lines.map((l) => esc(l.label)).join("<br>")}<br>${esc(when(r.pickup))} to ${esc(when(r.ret))}<br><strong>Total ${usd(money.total)}</strong>${taxOff(money) ? TAX_SMALL : ""}${deposit ? `, plus a ${usd(deposit)} damage deposit` : ""}</p>` +
        button(link, "Review and sign") + `<p style="font-size:14px;">This link is private to you and works until ${esc(new Date(s.expires_at).toLocaleString("en-US", { timeZone: "America/New_York", month: "long", day: "numeric", hour: "numeric", minute: "2-digit" }))}. Questions? Just reply.</p>`) });
    return ok({ id: s.id, link, expires_at: s.expires_at, emailed: !failed, email_error: failed, money });
  }

  const id = clip(b.id, 40);
  if (!/^[0-9a-f-]{36}$/i.test(id)) return no(400, "Which rental?");
  if (action === "countersign") {
    if (!me.is_master) return no(403, "Only Keith or Martin can countersign.");
    const r = await d.rpc("rental_mark", { p_id: id, p_what: action, p_name: me.is_owner ? OWNER : me.name });
    return ok({ ok: true, ...r, ...(r.did ? await copies(d, await d.rpc("rental_get", { p_id: id })) : {}) });
  }
  if (action === "paid") {
    if (!me.is_master) return no(403, "Only Keith or Martin can record payments.");
    const date = String(b.date ?? ""), method = String(b.method ?? ""), source = String(b.cash_source ?? "");
    wall(date + "T00:00");
    if (Date.parse(date + "T00:00Z") > now(d) + 864e5) throw new Bad("The payment date is in the future.");
    if (!["Venmo", "Zelle", "Cash"].includes(method)) throw new Bad("Pick how they paid.");
    if (!["bank", "personal", "paypal", "other"].includes(source)) throw new Bad("Pick where the money landed.");
    const r = await d.rpc("rental_paid", { p_id: id, p_date: date, p_method: method, p_cash_source: source, p_deposit: b.deposit === true, p_user: me.id });
    if (!r.did) return ok({ ok: true, ...r });
    const a = await d.rpc("rental_get", { p_id: id }), s = a.signed_snapshot;
    const failed = await tell(d, id, "receipt_customer", { to: s.customer.email, subject: `Receipt: ${usd(a.total_amount)} for your Come With rental`,
      html: mail("Payment received", `<p>Thanks, ${esc(s.customer.name.split(" ")[0])}. We received <strong>${usd(a.total_amount)}</strong> by ${esc(method)} on ${esc(new Date(date + "T12:00Z").toLocaleDateString("en-US", { timeZone: "UTC", month: "long", day: "numeric", year: "numeric" }))}.</p>` +
        (a.deposit_received_at ? `<p>We also have your <strong>${usd(a.deposit_amount)} damage deposit</strong>. It is separate from the rental payment above.</p>` : "") + summaryHtml(s, true)) });
    return ok({ ok: true, ...r, receipt_emailed: !failed });
  }
  if (action === "picked_up" || action === "returned" || action === "deposit_returned") return ok({ ok: true, ...(await d.rpc("rental_mark", { p_id: id, p_what: action })) });
  if (action === "resend_copy") {
    const a = await d.rpc("rental_get", { p_id: id });
    if (!a?.signed_snapshot) return no(409, "The renter has not signed yet.");
    return ok({ ok: true, ...(await copies(d, a)) });
  }
  return no(400, "Unknown action");
}
