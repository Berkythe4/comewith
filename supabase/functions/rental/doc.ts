// The agreement: its terms, and the renderers used by the signing page, every email and the PDF.
// Clauses 1, 3, 4 and 5 are the published ones word for word (commit 51d92b1); 2 and 6 are Keith's wording of 2026-12-28.
// The public form shows THESE (from the catalog reply), so what is read is what is saved. A change here only affects
// agreements made afterwards: each one carries its own copy of the terms.

import { dayWord, TAX_NOTE, taxLabel, taxOff, usd, workAmount } from "./rental-rules.js";
import { PAGE, Pdf, wrap } from "./pdf.ts";
export { taxOff, usd };
export const TAX_SMALL = ` <span style="font-size:13px;font-weight:400;">${TAX_NOTE}</span>`;

// Who rents the gear out and who signs for them are Rental settings, saved with each agreement. One made before 315 has no company on it and stays that way.
const companyOf = (o: { company?: string }) => o.company || "Come With";
const hours = (n: number) => `${n} hour${n === 1 ? "" : "s"}`;
export const TERMS: [string, string][] = [
  ["1. Renter responsibilities", "Renter agrees to use all equipment safely and for its intended purpose. Renter assumes full financial liability for any damage, theft, loss, or destruction during the rental period. Equipment must be returned in the same condition as received. Normal wear does not include scratches, dents, liquid damage, or functional impairment."],
  ["2. Late returns", "Equipment not returned by the agreed deadline will incur a late fee of half the daily rental rate for each day late (${LATE_FEE} per day for this rental). If equipment is not returned by the deadline and Come With has not agreed to an extension in writing, Come With may, at its discretion, report the equipment as stolen."],
  ["3. Damage and liability", "In the event of damage, Renter is responsible for the full cost of repair or replacement at current market value. Come With is not responsible for injury, loss, or damage to third parties. Renter agrees to indemnify and hold harmless Come With from any claims arising from Renter's use of the equipment."],
  ["4. Cancellation", "Cancellations with fewer than 48 hours notice may forfeit any deposit paid. Cancellations with 48+ hours notice are eligible for a full refund of any deposit."],
  ["5. Governing law", "This Agreement is governed by the laws of the State of New York. Disputes shall be resolved in the courts of New York County."],
  ["6. Confirmation", "This Agreement takes effect when Come With countersigns it. If a delivery fee or damage deposit applies, Come With will send it for Renter's approval first."],
];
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
const H = "font-size:13px;letter-spacing:.08em;text-transform:uppercase;color:#8C2A1C;margin:26px 0 8px;";
const row = (k: string, v: string, strong = false) =>
  `<tr><td style="padding:9px 10px 9px 0;border-bottom:1px solid #ddd6cb;${strong ? "font-weight:700;" : ""}">${k}</td>` +
  `<td style="padding:9px 0;border-bottom:1px solid #ddd6cb;text-align:right;white-space:nowrap;${strong ? "font-weight:700;font-size:18px;" : ""}">${v}</td></tr>`;

// deno-lint-ignore no-explicit-any
export function summaryHtml(o: any, paid = false): string {
  const m = o.money, d = dayWord(m.days);
  return `<h2 style="${H}">Rental</h2>
  ${o.company ? `<p style="margin:0 0 4px;"><strong>Rented from:</strong> ${esc(o.company)} (“Come With”)</p>` : ""}
  <p style="margin:0 0 4px;"><strong>Renter:</strong> ${esc(o.customer.name)} (${esc(o.customer.email)})</p>
  <p style="margin:0 0 4px;"><strong>Pickup:</strong> ${esc(when(o.pickup_local))}</p>
  <p style="margin:0 0 4px;"><strong>Return by:</strong> ${esc(when(o.return_local))}</p>
  <p style="margin:0;"><strong>${o.delivery ? "Delivery to" : "Pickup place"}:</strong> ${esc(o.delivery || o.pickup_place)}</p>
  <h2 style="${H}">Equipment and price</h2>
  <table role="presentation" style="width:100%;border-collapse:collapse;">
  ${o.lines.map((l: any) => row(`${esc(l.label)}<br><span style="font-size:13px;color:#6b6156;">${l.detail ? esc(l.detail) + " · " : ""}${usd(l.rate)}/day × ${d}</span>`, usd(l.rate * m.days))).join("")}
  ${m.discount ? row("Discount", "−" + usd(m.discount)) : ""}${o.quote_delivery ? row("Delivery", "To be quoted") : m.delivery_fee ? row("Delivery", usd(m.delivery_fee)) : ""}
  ${(o.work || []).map((w: any) => row(esc(w.description) + (w.hourly ? `<br><span style="font-size:13px;color:#6b6156;">${usd(w.rate)}/hour × ${hours(w.qty)}</span>` : ""), usd(workAmount(w)))).join("")}
  ${taxOff(m) ? "" : row("Subtotal", usd(m.before_tax)) + (m.tax_exempt ? row("Sales tax", "Exempt") : row(taxLabel(m.tax_rate), usd(m.tax)))}
  ${row((o.quote_delivery ? "Total before delivery" : "Total") + (taxOff(m) && !paid ? "<br>" + TAX_SMALL : ""), usd(m.total), true)}
  ${o.deposit ? row(`Damage deposit<br><span style="font-size:13px;color:#6b6156;">Separate from the total</span>`, usd(o.deposit)) : ""}
  </table>
  <p style="font-size:13px;color:#6b6156;margin:8px 0 0;">${DAYS_NOTE}</p>
  ${o.note ? `<h2 style="${H}">Additional notes</h2><p style="margin:0;white-space:pre-wrap;">${esc(o.note)}</p>` : ""}
  ${o.renter_note ? `<h2 style="${H}">Renter's note (not part of the terms)</h2><p style="margin:0;white-space:pre-wrap;">${esc(o.renter_note)}</p>` : ""}`;
}

// deno-lint-ignore no-explicit-any
export const termsHtml = (o: any): string => `<h2 style="${H}">Terms &amp; conditions</h2>` +
  o.terms.map(([h, t]: [string, string]) => `<h3 style="font-size:15px;margin:14px 0 4px;">${esc(h)}</h3><p style="margin:0;">${esc(t)}</p>`).join("") +
  `<p style="margin:16px 0 0;">${esc(o.consent)}</p>`;

// deno-lint-ignore no-explicit-any
export function signaturesHtml(s: any, counter?: { name: string; at: string } | null): string {
  return `<h2 style="${H}">Signatures</h2>
  <p style="margin:0 0 4px;"><strong>Renter:</strong> ${esc(s.signed.name)}, signed ${esc(stamp(s.signed.at))}</p>
  <p style="margin:0 0 4px;"><strong>Phone:</strong> ${esc(s.signed.phone)} · <strong>Payment:</strong> ${esc(s.signed.payment_method)}</p>
  <p style="margin:0;"><strong>${esc(companyOf(s))}:</strong> ${counter ? `${esc(counter.name)}, signed ${esc(stamp(counter.at))}` : "not signed yet. The rental is confirmed once Come With signs."}</p>`;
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
  const pdf = new Pdf("Equipment Rental Agreement", companyOf(s)), L = 54, W = PAGE.W - 108, end = PAGE.H - 54, m = s.money;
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
  pg.text(L, y, "Equipment Rental Agreement", { size: 12, color: "#C13B2A" }); y += 8; pg.line(L, y, L + W, y, { w: 1.5 }); y += 8;
  head("Rental");
  if (s.company) para(`Rented from: ${s.company} ("Come With")`);
  para(`Renter: ${s.customer.name} (${s.customer.email})`); para(`Pickup: ${when(s.pickup_local)}`); para(`Return by: ${when(s.return_local)}`);
  para(`${s.delivery ? "Delivery to" : "Pickup place"}: ${s.delivery || s.pickup_place}`);
  head("Equipment and price");
  // deno-lint-ignore no-explicit-any
  for (const l of s.lines as any[]) line(l.label, usd(l.rate * m.days), `${l.detail ? l.detail + " - " : ""}${usd(l.rate)}/day x ${dayWord(m.days)}`);
  if (m.discount) line("Discount", "-" + usd(m.discount));
  if (s.quote_delivery) line("Delivery", "To be quoted"); else if (m.delivery_fee) line("Delivery", usd(m.delivery_fee));
  for (const w of (s.work || []) as any[]) line(w.description, usd(workAmount(w)), w.hourly ? `${usd(w.rate)}/hour x ${hours(w.qty)}` : "");
  if (!taxOff(m)) { line("Subtotal", usd(m.before_tax)); if (m.tax_exempt) line("Sales tax", "Exempt"); else line(taxLabel(m.tax_rate), usd(m.tax)); }
  line(s.quote_delivery ? "Total before delivery" : "Total", usd(m.total), taxOff(m) ? TAX_NOTE : "", true);
  if (s.deposit) line("Damage deposit", usd(s.deposit), "Separate from the total");
  para(DAYS_NOTE, 8.5, false, "#6B6156");
  if (s.note) { head("Additional notes"); para(s.note); }
  if (s.renter_note) { head("Renter's note (not part of the terms)"); para(s.renter_note); }
  head("Terms and conditions");
  for (const [h, t] of s.terms) { room(40); para(h, 10, true); para(t); y += 5; }
  para(s.consent);
  head("Signatures");
  para(`Renter: ${s.signed.name}, signed ${stamp(s.signed.at)}`); para(`Phone: ${s.signed.phone}    Payment: ${s.signed.payment_method}`);
  para(`${companyOf(s)}: ${counter ? `${counter.name}, signed ${stamp(counter.at)}` : "not signed yet"}`);
  return pdf.build();
}

/** What the customer owes, from the invoice: every line, tax, total, paid, balance. The deposit stays apart. */
// deno-lint-ignore no-explicit-any
export function invoiceTable(m: any): string {
  const t = m.totals, n = (v: number) => usd(v);
  return `<h2 style="${H}">Invoice ${esc(m.invoice.no)}</h2><table role="presentation" style="width:100%;border-collapse:collapse;">` +
    m.lines.map((l: any) => row(esc(l.description) + (l.extra ? ` <span style="font-size:13px;color:#8C2A1C;">added after signing</span>` : "") +
      (Number(l.qty) !== 1 || l.hourly ? `<br><span style="font-size:13px;color:#6b6156;">${n(l.rate)} × ${l.kind === "work" ? hours(Number(l.qty)) : l.kind === "delivery" ? l.qty : dayWord(Number(l.qty)) + (l.kind === "late_fee" ? " late" : "")}</span>` : "") +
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
