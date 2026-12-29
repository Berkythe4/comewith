// The agreement: its terms, and the renderers used by the signing page, every email and the PDF.
// Clauses 1, 3, 4 and 5 are the published ones word for word (commit 51d92b1); 2 and 6 are Keith's wording of 2026-12-28.
// The public form shows THESE (from the catalog reply), so what is read is what is saved. A change here only affects
// agreements made afterwards: each one carries its own copy of the terms.

import { dayWord, TAX_NOTE, taxLabel, taxOff, unitOf, unitWord, usd, workAmount } from "./rental-rules.js";
import { PAGE, Pdf, wrap } from "./pdf.ts";
export { taxOff, usd };
export const TAX_SMALL = ` <span style="font-size:13px;font-weight:400;">${TAX_NOTE}</span>`;

// Who rents the gear out and who signs for them are Rental settings, saved with each agreement. One made before 315 has no company on it and stays that way.
const companyOf = (o: { company?: string }) => o.company || "Come With";
/** "$75/set × 5 sets", or nothing for a flat price. */
// deno-lint-ignore no-explicit-any
const each = (w: any, x = "×") => { const u = unitOf(w); return u ? `${usd(w.rate)}/${u} ${x} ${unitWord(u, w.qty)}` : ""; };
// What to call it (316): a gear rental, a rental with filming on it, or filming / editing with no gear at all.
// deno-lint-ignore no-explicit-any
export const titleOf = (o: any): string => o?.kind === "service" ? "Filming and Editing Agreement" : o?.kind === "both" ? "Equipment Rental and Filming Agreement" : "Equipment Rental Agreement";
// deno-lint-ignore no-explicit-any
export const words = (o: any) => o?.kind === "service" ? { noun: "booking", Noun: "Booking", what: "filming and editing", file: "Filming", who: "Client" }
  : { noun: "rental", Noun: "Rental", what: o?.kind === "both" ? "equipment rental and filming" : "equipment rental", file: "Rental", who: "Renter" };
export const TERMS: [string, string][] = [
  ["1. Renter responsibilities", "Renter agrees to use all equipment safely and for its intended purpose. Renter assumes full financial liability for any damage, theft, loss, or destruction during the rental period. Equipment must be returned in the same condition as received. Normal wear does not include scratches, dents, liquid damage, or functional impairment."],
  ["2. Late returns", "Equipment not returned by the agreed deadline will incur a late fee of half the daily rental rate for each day late (${LATE_FEE} per day for this rental). If equipment is not returned by the deadline and Come With has not agreed to an extension in writing, Come With may, at its discretion, report the equipment as stolen."],
  ["3. Damage and liability", "In the event of damage, Renter is responsible for the full cost of repair or replacement at current market value. Come With is not responsible for injury, loss, or damage to third parties. Renter agrees to indemnify and hold harmless Come With from any claims arising from Renter's use of the equipment."],
  ["4. Cancellation", "Cancellations with fewer than 48 hours notice may forfeit any deposit paid. Cancellations with 48+ hours notice are eligible for a full refund of any deposit."],
  ["5. Governing law", "This Agreement is governed by the laws of the State of New York. Disputes shall be resolved in the courts of New York County."],
  ["6. Confirmation", "This Agreement takes effect when Come With countersigns it. If a delivery fee or damage deposit applies, Come With will send it for Renter's approval first."],
];
// FILMING AND EDITING (316). A booking with no gear uses all of these; a rental with filming on it adds all but the last two to its own.
export const SERVICE_TERMS: [string, string][] = [
  ["The work", "Come With will do the filming and editing listed in this Agreement, on the date shown. Filming time runs from the agreed start time. Client arranges permission to film at the location and, where mixer audio is included, access to the mixer."],
  ["Delivery and changes", "Files are delivered by download link within 14 days after filming, or after Come With has received all of Client's footage when Come With is only editing. With the 48-hour rush, they are delivered within 48 hours instead. One round of changes is included if Client asks within 14 days of delivery. After that, changes are ${EDIT_RATE} per hour. Client should keep their own copy: Come With may delete the files 30 days after delivery."],
  ["Payment", "Payment is due before the final files are delivered."],
  ["Cancelling or moving the date", "Filming cancelled with 48+ hours notice is refunded in full. With fewer than 48 hours notice, Come With may keep up to half of the filming and editing price. Editing that has already started is charged for the work done. If Come With cannot film on the date, Client may pick a new date or get a full refund for that work."],
  ["Using the footage", "Once paid in full, Client may use the finished files anywhere, including online and to promote themselves. Come With may show the footage as an example of its work unless Client asks in writing not to. Client is responsible for the rights to any music in the footage and for telling guests that filming is taking place."],
  ["If something goes wrong", "If footage or audio is lost or cannot be used because of Come With, Come With will refund the price of that work. That refund is the most Come With owes for the filming and editing. Client is responsible for damage to Come With's filming equipment caused by Client or Client's guests."],
  ["Governing law", "This Agreement is governed by the laws of the State of New York. Disputes shall be resolved in the courts of New York County."],
  ["Confirmation", "This Agreement takes effect when Come With countersigns it."],
];
/** after = how many rental clauses come first; the law and confirmation clauses are already in those. */
export const serviceTermsFor = (editRate: number, after = 0) => (after ? SERVICE_TERMS.slice(0, -2) : SERVICE_TERMS).map(([h, t], i) =>
  [`${after + i + 1}. ${after ? "Filming and editing: " + h.toLowerCase() : h}`, (after && !i ? "In the filming and editing terms, Client means Renter. " : "") + t.replace("${EDIT_RATE}", usd(editRate))]);
export const CONSENT = "By signing below, both parties confirm they have read and agreed to the terms of this Equipment Rental Agreement. This agreement is legally binding upon execution.";
export const CONSENT_TAP = "By tapping Sign and send, you sign this Agreement electronically with the name above and agree to its terms.";
/** Changes whenever the wording does, so a page opened before a change cannot sign words it never showed. */
export const TERMS_ID = (() => { let h = 5381; for (const c of JSON.stringify([TERMS, CONSENT_TAP])) h = ((h * 33) ^ c.charCodeAt(0)) >>> 0; return h.toString(36); })();

export const esc = (s: unknown) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]!));
export const when = (local: string) => new Date(local + ":00Z").toLocaleString("en-US",
  { timeZone: "UTC", weekday: "short", month: "short", day: "numeric", year: "numeric", hour: "numeric", minute: "2-digit" });
const stamp = (iso: string) => new Date(iso).toLocaleString("en-US",
  { timeZone: "America/New_York", month: "short", day: "numeric", year: "numeric", hour: "numeric", minute: "2-digit" }) + " ET";
export const termsFor = (lateFee: number) => TERMS.map(([h, t]) => [h, t.replace("${LATE_FEE}", usd(lateFee))]);

export const DAYS_NOTE = "Days are counted by date: Friday to Sunday is 2 days, same day is 1.";
export const changesNote = (o: { revision_rate: number }) => `Filming and editing includes one round of changes, then ${usd(o.revision_rate)}/hour.`;
const H = "font-size:13px;letter-spacing:.08em;text-transform:uppercase;color:#8C2A1C;margin:26px 0 8px;";
const row = (k: string, v: string, strong = false) =>
  `<tr><td style="padding:9px 10px 9px 0;border-bottom:1px solid #ddd6cb;${strong ? "font-weight:700;" : ""}">${k}</td>` +
  `<td style="padding:9px 0;border-bottom:1px solid #ddd6cb;text-align:right;white-space:nowrap;${strong ? "font-weight:700;font-size:18px;" : ""}">${v}</td></tr>`;

// deno-lint-ignore no-explicit-any
export function summaryHtml(o: any, paid = false): string {
  const m = o.money, d = dayWord(m.days), svc = o.kind === "service";
  // deno-lint-ignore no-explicit-any
  const film = (o.work || []).filter((w: any) => w.unit !== undefined), other = (o.work || []).filter((w: any) => w.unit === undefined);
  // deno-lint-ignore no-explicit-any
  const workRow = (w: any) => row(esc(w.description) + [w.detail, each(w)].filter(Boolean).map((x) => `<br><span style="font-size:13px;color:#6b6156;white-space:normal;">${esc(x)}</span>`).join(""), usd(workAmount(w)));
  const filmWhen = o.film_at ? `<p style="margin:0 0 4px;"><strong>${o.shoot ? "Filming" : "Editing due"}:</strong> ${esc(when(o.film_at))}</p>${o.location ? `<p style="margin:0 0 4px;"><strong>Where:</strong> ${esc(o.location)}</p>` : ""}` : "";
  return `<h2 style="${H}">${svc ? "Booking" : "Rental"}</h2>
  ${o.company ? `<p style="margin:0 0 4px;"><strong>${svc ? "Booked with" : "Rented from"}:</strong> ${esc(o.company)} (“Come With”)</p>` : ""}
  <p style="margin:0 0 4px;"><strong>${words(o).who}:</strong> ${esc(o.customer.name)} (${esc(o.customer.email)})</p>
  ${svc ? filmWhen : `<p style="margin:0 0 4px;"><strong>Pickup:</strong> ${esc(when(o.pickup_local))}</p>
  <p style="margin:0 0 4px;"><strong>Return by:</strong> ${esc(when(o.return_local))}</p>
  <p style="margin:0;"><strong>${o.delivery ? "Delivery to" : "Pickup place"}:</strong> ${esc(o.delivery || o.pickup_place)}</p>${filmWhen}`}
  <h2 style="${H}">${svc ? "Work and price" : "Equipment and price"}</h2>
  <table role="presentation" style="width:100%;border-collapse:collapse;">
  ${o.lines.map((l: any) => row(`${esc(l.label)}<br><span style="font-size:13px;color:#6b6156;">${l.detail ? esc(l.detail) + " · " : ""}${usd(l.rate)}/day × ${d}</span>`, usd(l.rate * m.days))).join("")}
  ${film.map(workRow).join("")}
  ${m.discount ? row("Discount", "−" + usd(m.discount)) : ""}${o.quote_delivery ? row("Delivery", "To be quoted") : m.delivery_fee ? row("Delivery", usd(m.delivery_fee)) : ""}
  ${other.map(workRow).join("")}
  ${taxOff(m) ? "" : row("Subtotal", usd(m.before_tax)) + (m.tax_exempt ? row("Sales tax", "Exempt") : row(taxLabel(m.tax_rate), usd(m.tax)))}
  ${row((o.quote_delivery ? "Total before delivery" : "Total") + (taxOff(m) && !paid ? "<br>" + TAX_SMALL : ""), usd(m.total), true)}
  ${o.deposit ? row(`Damage deposit<br><span style="font-size:13px;color:#6b6156;">Separate from the total</span>`, usd(o.deposit)) : ""}
  </table>
  <p style="font-size:13px;color:#6b6156;margin:8px 0 0;">${[svc ? "" : DAYS_NOTE, film.length ? changesNote(o) : ""].filter(Boolean).join(" ")}</p>
  ${o.note ? `<h2 style="${H}">Additional notes</h2><p style="margin:0;white-space:pre-wrap;">${esc(o.note)}</p>` : ""}
  ${o.renter_note ? `<h2 style="${H}">${words(o).who}'s note (not part of the terms)</h2><p style="margin:0;white-space:pre-wrap;">${esc(o.renter_note)}</p>` : ""}`;
}

// deno-lint-ignore no-explicit-any
export const termsHtml = (o: any): string => `<h2 style="${H}">Terms &amp; conditions</h2>` +
  o.terms.map(([h, t]: [string, string]) => `<h3 style="font-size:15px;margin:14px 0 4px;">${esc(h)}</h3><p style="margin:0;">${esc(t)}</p>`).join("") +
  `<p style="margin:16px 0 0;">${esc(o.consent)}</p>`;

// deno-lint-ignore no-explicit-any
export function signaturesHtml(s: any, counter?: { name: string; at: string } | null): string {
  return `<h2 style="${H}">Signatures</h2>
  <p style="margin:0 0 4px;"><strong>${words(s).who}:</strong> ${esc(s.signed.name)}, signed ${esc(stamp(s.signed.at))}</p>
  <p style="margin:0 0 4px;"><strong>Phone:</strong> ${esc(s.signed.phone)} · <strong>Payment:</strong> ${esc(s.signed.payment_method)}</p>
  <p style="margin:0;"><strong>${esc(companyOf(s))}:</strong> ${counter ? `${esc(counter.name)}, signed ${esc(stamp(counter.at))}` : `not signed yet. The ${words(s).noun} is confirmed once Come With signs.`}</p>`;
}

// deno-lint-ignore no-explicit-any
export const fullHtml = (s: any, counter?: { name: string; at: string } | null) => summaryHtml(s) + termsHtml(s) + signaturesHtml(s, counter);

export type Method = { key: string; on: boolean; details: string; note: string };
/** Where to send the money. Private: only for someone who has signed, never for the public form. Not part of the agreement. */
export function payHtml(m: Method | undefined, key: string): string {
  const has = m && m.details.trim();
  return `<h2 style="${H}">How to pay</h2><p style="margin:0;"><strong>${esc(key)}:</strong> ${has ? esc(m.details) : "Berky will send payment details."}</p>` +
    (m && m.note.trim() ? `<p style="margin:4px 0 0;white-space:pre-wrap;">${esc(m.note)}</p>` : "");
}

/** The signed copy as a real PDF, built only from the saved snapshot. */
// deno-lint-ignore no-explicit-any
export function agreementPdf(s: any, counter: { name: string; at: string } | null): Uint8Array {
  const pdf = new Pdf(titleOf(s), companyOf(s)), L = 54, W = PAGE.W - 108, end = PAGE.H - 54, m = s.money, svc = s.kind === "service";
  let pg = pdf.addPage(), y = 62;
  const room = (h: number) => { if (y + h > end) { pg = pdf.addPage(); y = 62; } };
  const para = (t: string, size = 10, bold = false, color = "#1A1410") => {
    for (const ln of wrap(t, size, W, bold)) { room(size * 1.4); pg.text(L, y, ln, { size, bold, color }); y += size * 1.4; }
  };
  const head = (t: string) => { room(46); y += 12; pg.text(L, y, t.toUpperCase(), { size: 9, bold: true, color: "#8C2A1C", spacing: 0.8 }); y += 16; };
  const line = (l: string, r: string, sub = "", bold = false) => {
    room(sub ? 30 : 20); pg.text(L, y, l, { size: 10, bold }); pg.text(L, y, r, { size: 10, bold, align: "right", width: W });
    if (sub) { y += 12; pg.text(L, y, sub, { size: 8.5, color: "#6B6156" }); }
    y += 6; pg.line(L, y, L + W, y, { w: 0.5, color: "#DDD5C9" }); y += 13;
  };
  pg.text(L, y, "COME WITH", { size: 20, bold: true, spacing: 1 }); y += 18;
  pg.text(L, y, titleOf(s), { size: 12, color: "#C13B2A" }); y += 8; pg.line(L, y, L + W, y, { w: 1.5 }); y += 8;
  head(svc ? "Booking" : "Rental");
  if (s.company) para(`${svc ? "Booked with" : "Rented from"}: ${s.company} ("Come With")`);
  para(`${words(s).who}: ${s.customer.name} (${s.customer.email})`);
  if (!svc) { para(`Pickup: ${when(s.pickup_local)}`); para(`Return by: ${when(s.return_local)}`); para(`${s.delivery ? "Delivery to" : "Pickup place"}: ${s.delivery || s.pickup_place}`); }
  if (s.film_at) { para(`${s.shoot ? "Filming" : "Editing due"}: ${when(s.film_at)}`); if (s.location) para(`Where: ${s.location}`); }
  head(svc ? "Work and price" : "Equipment and price");
  // deno-lint-ignore no-explicit-any
  const film = (s.work || []).filter((w: any) => w.unit !== undefined), other = (s.work || []).filter((w: any) => w.unit === undefined);
  // deno-lint-ignore no-explicit-any
  const workLine = (w: any) => line(w.description, usd(workAmount(w)), [w.detail, each(w, "x")].filter(Boolean).join(" - "));
  // deno-lint-ignore no-explicit-any
  for (const l of s.lines as any[]) line(l.label, usd(l.rate * m.days), `${l.detail ? l.detail + " - " : ""}${usd(l.rate)}/day x ${dayWord(m.days)}`);
  film.forEach(workLine);
  if (m.discount) line("Discount", "-" + usd(m.discount));
  if (s.quote_delivery) line("Delivery", "To be quoted"); else if (m.delivery_fee) line("Delivery", usd(m.delivery_fee));
  other.forEach(workLine);
  if (!taxOff(m)) { line("Subtotal", usd(m.before_tax)); if (m.tax_exempt) line("Sales tax", "Exempt"); else line(taxLabel(m.tax_rate), usd(m.tax)); }
  line(s.quote_delivery ? "Total before delivery" : "Total", usd(m.total), taxOff(m) ? TAX_NOTE : "", true);
  if (s.deposit) line("Damage deposit", usd(s.deposit), "Separate from the total");
  if (!svc) para(DAYS_NOTE, 8.5, false, "#6B6156");
  if (film.length) para(changesNote(s), 8.5, false, "#6B6156");
  if (s.note) { head("Additional notes"); para(s.note); }
  if (s.renter_note) { head(`${words(s).who}'s note (not part of the terms)`); para(s.renter_note); }
  head("Terms and conditions");
  for (const [h, t] of s.terms) { room(40); para(h, 10, true); para(t); y += 5; }
  para(s.consent);
  head("Signatures");
  para(`${words(s).who}: ${s.signed.name}, signed ${stamp(s.signed.at)}`); para(`Phone: ${s.signed.phone}    Payment: ${s.signed.payment_method}`);
  para(`${companyOf(s)}: ${counter ? `${counter.name}, signed ${stamp(counter.at)}` : "not signed yet"}`);
  return pdf.build();
}

/** What the customer owes, from the invoice: every line, tax, total, paid, balance. The deposit stays apart. */
// deno-lint-ignore no-explicit-any
export function invoiceTable(m: any): string {
  const t = m.totals, n = (v: number) => usd(v);
  return `<h2 style="${H}">Invoice ${esc(m.invoice.no)}</h2><table role="presentation" style="width:100%;border-collapse:collapse;">` +
    m.lines.map((l: any) => row(esc(l.description) + (l.extra ? ` <span style="font-size:13px;color:#8C2A1C;">added after signing</span>` : "") +
      (l.kind === "film" ? [l.detail, each(l)].filter(Boolean).map((x) => `<br><span style="font-size:13px;color:#6b6156;">${esc(x)}</span>`).join("") : Number(l.qty) !== 1 || l.hourly ? `<br><span style="font-size:13px;color:#6b6156;">${n(l.rate)} × ${l.kind === "work" ? unitWord("hour", l.qty) : l.kind === "delivery" ? l.qty : dayWord(Number(l.qty)) + (l.kind === "late_fee" ? " late" : "")}</span>` : "") +
      (Number(l.discount) ? `<br><span style="font-size:13px;color:#6b6156;">less discount ${n(l.discount)}</span>` : ""), n(l.amount))).join("") +
    (m.invoice.tax_on ? row(taxLabel(m.invoice.tax_rate), n(t.tax)) : "") + row("Total", n(t.total), true) +
    (Number(t.paid) ? row("Paid", "−" + n(t.paid)) : "") + (Number(t.refunded) ? row("Refunded to you", n(t.refunded)) : "") + (Number(t.paid) || Number(t.balance) ? row("Balance due", n(t.balance), true) : "") +
    (Number(m.deposit) ? row(`Damage deposit<br><span style="font-size:13px;color:#6b6156;">Separate from the total · ${{ due: "due at pickup", held: "received", returned: "returned" }[m.deposit_state as string]}</span>`, n(m.deposit)) : "") + "</table>";
}

export const button = (href: string, label: string) =>
  `<p style="margin:24px 0;"><a href="${esc(href)}" style="display:inline-block;background:#C13B2A;color:#fff;padding:15px 26px;text-decoration:none;font-weight:700;">${esc(label)}</a></p>`;
export const mail = (title: string, body: string, company = "Come With") =>
  `<!doctype html><html><body style="font-family:system-ui,-apple-system,Segoe UI,sans-serif;font-size:16px;color:#1A1410;line-height:1.55;max-width:600px;margin:20px auto;padding:0 16px;">` +
  `<p style="font-weight:700;letter-spacing:.08em;margin:0 0 14px;">COME WITH</p><h1 style="font-size:22px;line-height:1.25;margin:0 0 14px;">${esc(title)}</h1>${body}` +
  `<p style="font-size:13px;color:#6b6156;margin-top:30px;">${esc(company)} · Brooklyn, NY · berky@comewith.org</p></body></html>`;
