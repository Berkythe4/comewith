// What the `rental` function does, with its I/O passed in so scripts/test_rental_flow.mjs can run this very file
// against a throwaway Postgres.
//
//  public   catalog                       what can be rented, with prices
//           request {items, pickup, return, name, email, phone, message, website}   -> a DRAFT + an email to the owner
//  token    view {token}                  the form (or, once signed, the signed copy)
//           sign {token, rev, name, phone, payment}     -> saves the exact offer, emails both sides
//  staff    quote / send / countersign / picked_up / returned / resend_copy
//
// Prices, days, totals and terms are worked out here from the database; nothing a browser sends as a price is read,
// except the staff-only delivery fee, deposit and discount.

import { amount, Bad, type Item, nyToUtc, pickItems, price, rentalDays, wall } from "./math.ts";
import { button, CONSENT, esc, fullHtml, mail, OWNER, PAYMENTS, signaturesHtml, summaryHtml, termsFor, termsHtml, usd, when } from "./doc.ts";

// deno-lint-ignore no-explicit-any
type Any = any;
export type Staff = { id: string | null; name: string; is_owner: boolean; is_master: boolean };
export type Deps = {
  rpc: (fn: string, args?: Record<string, unknown>) => Promise<Any>;           // throws Error(message)
  staff: () => Promise<Staff | null>;                                          // who is calling, if they may use Agreements
  ownerEmail: () => Promise<string | null>;
  email: (m: { to: string; subject: string; html: string; reply_to?: string }) => Promise<void>;   // throws on failure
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
  RENTAL_LIMIT: [429, "We already have your request. We will be in touch."],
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
    if (/^(This rental|The renter|Countersign|Mark it)/.test(m)) return no(409, m);
    return no(500, "Something went wrong. Please try again.");
  }
}

async function build(b: Any, d: Deps) {
  const catalog: Item[] = await d.rpc("rental_catalog");
  const lines = pickItems(b.items, catalog);
  const pickup = String(b.pickup ?? ""), ret = String(b.return ?? "");
  const days = rentalDays(pickup, ret);
  const start = nyToUtc(pickup), end = nyToUtc(ret);
  if (Date.parse(end) < (d.now?.() ?? Date.now())) throw new Bad("Those dates are in the past.");
  return { lines, days, start, end, pickup, ret, keys: lines.map((l) => l.key) };
}
function person(b: Any) {
  const name = clip(b.name, 120), email = clip(b.email, 200).toLowerCase();
  if (name.length < 2) throw new Bad("Please add the renter's full name.");
  if (!EMAIL.test(email)) throw new Bad("Please add a valid email.");
  return { name, email };
}
/** Sends, records what happened on the rental, and never throws: a signature must not be lost to a mail outage. */
async function tell(d: Deps, id: string, key: string, m: Parameters<Deps["email"]>[0]): Promise<string | null> {
  let failed: string | null = null;
  try { await d.email(m); } catch (e) { failed = (e as Error).message || "failed"; console.error("rental email", key, failed); }
  await d.rpc("rental_log_email", { p_id: id, p_entry: { [key]: { at: new Date().toISOString(), ok: !failed, error: failed } } }).catch(() => {});
  return failed;
}
const counter = (a: Any) => a.admin_signed_at ? { name: a.admin_signature_url, at: a.admin_signed_at } : null;
const dash = (d: Deps, id: string) => `${d.site}/dashboard.html?goto=rental&id=${id}`;

async function copies(d: Deps, a: Any) {
  const s = a.signed_snapshot, c = counter(a), html = fullHtml(s, c), owner = await d.ownerEmail();
  const dates = when(s.pickup_local);
  const toCustomer = c
    ? { subject: `Rental confirmed: ${dates}`, html: mail("Your rental is confirmed", `<p>Both sides have signed. This is your final copy.</p>${html}`) }
    : { subject: `You signed: Come With equipment rental, ${dates}`, html: mail("We have your signature", `<p>Your copy is below. The rental is confirmed once Come With signs, and you will get the final copy then.</p>${html}`) };
  const toOwner = c
    ? { subject: `Final copy: ${s.customer.name}, ${dates}`, html: mail(`Rental confirmed: ${s.customer.name}`, html) }
    : { subject: `Signed, needs your countersignature: ${s.customer.name}`, html: mail(`${s.customer.name} signed`, button(dash(d, a.id), "Open and countersign") + html) };
  const key = c ? "final" : "signed";
  const [x, y] = await Promise.all([
    tell(d, a.id, key + "_customer", { to: s.customer.email, ...toCustomer }),
    owner ? tell(d, a.id, key + "_owner", { to: owner, reply_to: s.customer.email, ...toOwner }) : Promise.resolve("no owner email"),
  ]);
  return { customer_emailed: !x, owner_emailed: !y };
}

async function route(b: Any, d: Deps): Promise<Reply> {
  const action = String(b?.action ?? "");

  // ------------------------------------------------------------ public
  if (action === "catalog") {
    return ok({ items: (await d.rpc("rental_catalog")).map((c: Item) => ({ key: c.key, label: c.label, detail: c.detail, rate: c.rate })) });
  }
  if (action === "request") {
    if (clip(b.website, 10)) return ok({ ok: true });                                     // honeypot: pretend
    const who = person(b), phone = clip(b.phone, 40), message = clip(b.message, 1500);
    const r = await build(b, d), p = price(r.lines, r.days);
    if (wall(r.pickup) < (d.now?.() ?? Date.now()) - 864e5) throw new Bad("That pickup date is in the past.");
    const conflicts: Any[] = await d.rpc("rental_conflicts", { p_items: r.keys, p_start: r.start, p_end: r.end });
    const never = conflicts.find((c) => c.need > c.have);
    if (never) throw new Bad(`We only have ${never.have} of those: ${never.label}.`);
    const id = await d.rpc("rental_request", { p: { ...who, phone, message, lines: r.lines, start: r.start, end: r.end, pickup_local: r.pickup,
      days: r.days, subtotal: p.subtotal, late_fee: p.late_fee } });
    const owner = await d.ownerEmail();
    if (owner) {
      await tell(d, id, "request_owner", { to: owner, reply_to: who.email, subject: `Rental request: ${who.name}, ${when(r.pickup)}`,
        html: mail(`Rental request from ${who.name}`,
          (conflicts.length ? `<p style="background:#FFF0D0;padding:10px 12px;"><strong>Not all free on those dates:</strong> ${conflicts.map((c) => `${esc(c.label)} (${c.free} of ${c.have} free; ${esc(c.with.join(", "))})`).join("; ")}</p>` : "") +
          `<p>${r.lines.map((l) => esc(l.label)).join("<br>")}</p><p>${esc(when(r.pickup))} to ${esc(when(r.ret))}<br>${r.days} day${r.days === 1 ? "" : "s"}, ${usd(p.subtotal)} at list price</p>` +
          `<p>${esc(who.email)}${phone ? "<br>" + esc(phone) : ""}</p>${message ? `<p style="white-space:pre-wrap;">${esc(message)}</p>` : ""}` +
          button(dash(d, id), "Review and send the form") + `<p>Nothing is held and nothing was sent to them yet.</p>`) });
    }
    return ok({ ok: true });                                                               // never says what else is booked
  }

  // ------------------------------------------------------------ the renter, by private link
  if (action === "view" || action === "sign") {
    const token = clip(b.token, 100);
    if (!/^[0-9a-f]{48}$/.test(token)) return no(404, SAID.RENTAL_GONE[1], "RENTAL_GONE");
    if (action === "sign") {
      const name = clip(b.name, 120), phone = clip(b.phone, 40), payment = String(b.payment ?? "");
      if (name.length < 2) throw new Bad("Please type your full name.");
      if (phone.replace(/\D/g, "").length < 10) throw new Bad("Please add a phone number with area code.");
      if (!PAYMENTS.includes(payment)) throw new Bad("Please pick how you will pay.");
      const id = await d.rpc("rental_sign", { p_token: token, p_rev: Number(b.rev) || 0, p_name: name, p_phone: phone, p_payment: payment, p_ip: d.ip, p_agent: clip(d.agent, 300) });
      const sent = await copies(d, await d.rpc("rental_get", { p_id: id }));
      return ok({ ok: true, ...sent });
    }
    const a = await d.rpc("rental_get", { p_token: token });
    if (!a || !a.offer || a.status === "cancelled") return no(404, SAID.RENTAL_GONE[1], "RENTAL_GONE");
    if (a.client_signed_at) {
      return ok({ signed: true, countersigned: !!a.admin_signed_at, summary: summaryHtml(a.signed_snapshot), terms: termsHtml(a.signed_snapshot),
        signatures: signaturesHtml(a.signed_snapshot, counter(a)) });
    }
    if (Date.parse(a.link_expires_at) < (d.now?.() ?? Date.now())) return no(410, SAID.RENTAL_EXPIRED[1], "RENTAL_EXPIRED");
    return ok({ signed: false, rev: a.offer_rev, phone: a.customer_phone || "", total: usd(a.total_amount), payments: PAYMENTS,
      summary: summaryHtml(a.offer), terms: termsHtml(a.offer) });
  }

  // ------------------------------------------------------------ staff
  const me = await d.staff();
  if (!me) return no(401, "Please sign in to the dashboard.");

  if (action === "quote" || action === "send") {
    const r = await build(b, d);
    const delivery = amount(b.delivery_fee, "Delivery fee"), deposit = amount(b.deposit, "Deposit"), discount = amount(b.discount, "Discount");
    const money = price(r.lines, r.days, delivery, discount), id = b.id ? String(b.id) : null;
    if (action === "quote") {
      return ok({ lines: r.lines, money, deposit, conflicts: await d.rpc("rental_conflicts", { p_items: r.keys, p_start: r.start, p_end: r.end, p_exclude: id }) });
    }
    const who = person(b), address = clip(b.delivery_address, 300), note = clip(b.note, 1500);
    if (delivery && !address) throw new Bad("Add the delivery address, or set the delivery fee to 0.");
    const offer = { customer: who, lines: r.lines, pickup_local: r.pickup, return_local: r.ret, delivery: address || null, money, deposit, note: note || null,
      terms: termsFor(money.late_fee), consent: CONSENT, owner: OWNER };
    const s = await d.rpc("rental_send", { p_user: me.id, p: { id, ...who, lines: r.lines, start: r.start, end: r.end, pickup_local: r.pickup, days: r.days,
      delivery_address: address || null, delivery_fee: delivery, discount, subtotal: money.subtotal, total: money.total, deposit, late_fee: money.late_fee, offer } });
    const link = `${d.site}/sign.html?rental=${s.token}`;
    const failed = await tell(d, s.id, "form_customer", { to: who.email, subject: `Your equipment rental with Come With: review and sign`,
      html: mail("Your rental is ready to sign", `<p>Hi ${esc(who.name.split(" ")[0])},</p><p>Check the details, read the terms and sign on your phone. It takes about two minutes, with nothing to download or print.</p>` +
        `<p>${r.lines.map((l) => esc(l.label)).join("<br>")}<br>${esc(when(r.pickup))} to ${esc(when(r.ret))}<br><strong>Total ${usd(money.total)}</strong>${deposit ? `, plus a ${usd(deposit)} damage deposit` : ""}</p>` +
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
  if (action === "picked_up" || action === "returned") return ok({ ok: true, ...(await d.rpc("rental_mark", { p_id: id, p_what: action })) });
  if (action === "resend_copy") {
    const a = await d.rpc("rental_get", { p_id: id });
    if (!a?.signed_snapshot) return no(409, "The renter has not signed yet.");
    return ok({ ok: true, ...(await copies(d, a)) });
  }
  return no(400, "Unknown action");
}
