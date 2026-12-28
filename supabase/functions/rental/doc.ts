// The agreement: its terms, and the one renderer used by the signing page and every email.
// TERMS are rental-agreement.html's, word for word (commit 51d92b1; rental.test.ts compares them).
// A change here only affects forms sent afterwards: each sent form carries its own copy of the terms.

export const OWNER = "Berky (Keith Berkman)";
export const PAYMENTS = ["Venmo", "Zelle", "Cash"];
export const TERMS: [string, string][] = [
  ["1 — Renter responsibilities", "Renter agrees to use all equipment safely and for its intended purpose. Renter assumes full financial liability for any damage, theft, loss, or destruction during the rental period. Equipment must be returned in the same condition as received. Normal wear does not include scratches, dents, liquid damage, or functional impairment."],
  ["2 — Late returns", "Equipment not returned by the agreed deadline will incur a late fee of ${LATE_FEE} per day. If equipment is not returned by the deadline and Come With has not agreed to an extension in writing, Come With may, at its discretion, report the equipment as stolen."],
  ["3 — Damage & liability", "In the event of damage, Renter is responsible for the full cost of repair or replacement at current market value. Come With is not responsible for injury, loss, or damage to third parties. Renter agrees to indemnify and hold harmless Come With from any claims arising from Renter's use of the equipment."],
  ["4 — Cancellation", "Cancellations with fewer than 48 hours notice may forfeit any deposit paid. Cancellations with 48+ hours notice are eligible for a full refund of any deposit."],
  ["5 — Governing law", "This Agreement is governed by the laws of the State of New York. Disputes shall be resolved in the courts of New York County."],
];
export const CONSENT = "By signing below, both parties confirm they have read and agreed to the terms of this Equipment Rental Agreement. This agreement is legally binding upon execution.";

export const esc = (s: unknown) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]!));
export const usd = (n: unknown) => "$" + Number(n || 0).toLocaleString("en-US", { minimumFractionDigits: Number(n) % 1 ? 2 : 0, maximumFractionDigits: 2 });
export const when = (local: string) => new Date(local + ":00Z").toLocaleString("en-US",
  { timeZone: "UTC", weekday: "short", month: "short", day: "numeric", year: "numeric", hour: "numeric", minute: "2-digit" });
const stamp = (iso: string) => new Date(iso).toLocaleString("en-US",
  { timeZone: "America/New_York", month: "short", day: "numeric", year: "numeric", hour: "numeric", minute: "2-digit" }) + " ET";
export const termsFor = (lateFee: number) => TERMS.map(([h, t]) => [h, t.replace("${LATE_FEE}", usd(lateFee))]);

const H = "font-size:13px;letter-spacing:.08em;text-transform:uppercase;color:#8C2A1C;margin:26px 0 8px;";
const row = (k: string, v: string, strong = false) =>
  `<tr><td style="padding:9px 10px 9px 0;border-bottom:1px solid #ddd6cb;${strong ? "font-weight:700;" : ""}">${k}</td>` +
  `<td style="padding:9px 0;border-bottom:1px solid #ddd6cb;text-align:right;white-space:nowrap;${strong ? "font-weight:700;font-size:18px;" : ""}">${v}</td></tr>`;

// deno-lint-ignore no-explicit-any
export function summaryHtml(o: any): string {
  const m = o.money, d = `${m.days} day${m.days === 1 ? "" : "s"}`;
  return `<h2 style="${H}">Rental</h2>
  <p style="margin:0 0 4px;"><strong>Renter:</strong> ${esc(o.customer.name)} (${esc(o.customer.email)})</p>
  <p style="margin:0 0 4px;"><strong>Pickup:</strong> ${esc(when(o.pickup_local))}</p>
  <p style="margin:0 0 4px;"><strong>Return by:</strong> ${esc(when(o.return_local))}</p>
  <p style="margin:0;"><strong>${o.delivery ? "Delivery to" : "Pickup"}:</strong> ${esc(o.delivery || "Brooklyn, NY (Come With will confirm the address)")}</p>
  <h2 style="${H}">Equipment and price</h2>
  <table role="presentation" style="width:100%;border-collapse:collapse;">
  ${o.lines.map((l: any) => row(`${esc(l.label)}<br><span style="font-size:13px;color:#6b6156;">${l.detail ? esc(l.detail) + " · " : ""}${usd(l.rate)}/day × ${d}</span>`, usd(l.rate * m.days))).join("")}
  ${m.discount ? row("Discount", "−" + usd(m.discount)) : ""}${m.delivery_fee ? row("Delivery", usd(m.delivery_fee)) : ""}
  ${row("Total", usd(m.total), true)}
  ${o.deposit ? row(`Damage deposit<br><span style="font-size:13px;color:#6b6156;">Separate from the total</span>`, usd(o.deposit)) : ""}
  </table>
  <p style="font-size:13px;color:#6b6156;margin:8px 0 0;">A rental day is 24 hours; part of a day counts as a day.</p>
  ${o.note ? `<h2 style="${H}">Additional notes</h2><p style="margin:0;white-space:pre-wrap;">${esc(o.note)}</p>` : ""}`;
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
  <p style="margin:0;"><strong>Come With:</strong> ${counter ? `${esc(counter.name)}, signed ${esc(stamp(counter.at))}` : "not signed yet. The rental is confirmed once Come With signs."}</p>`;
}

// deno-lint-ignore no-explicit-any
export const fullHtml = (s: any, counter?: { name: string; at: string } | null) => summaryHtml(s) + termsHtml(s) + signaturesHtml(s, counter);

export const button = (href: string, label: string) =>
  `<p style="margin:24px 0;"><a href="${esc(href)}" style="display:inline-block;background:#C13B2A;color:#fff;padding:15px 26px;text-decoration:none;font-weight:700;">${esc(label)}</a></p>`;
export const mail = (title: string, body: string) =>
  `<!doctype html><html><body style="font-family:system-ui,-apple-system,Segoe UI,sans-serif;font-size:16px;color:#1A1410;line-height:1.55;max-width:600px;margin:20px auto;padding:0 16px;">` +
  `<p style="font-weight:700;letter-spacing:.08em;margin:0 0 14px;">COME WITH</p><h1 style="font-size:22px;line-height:1.25;margin:0 0 14px;">${esc(title)}</h1>${body}` +
  `<p style="font-size:13px;color:#6b6156;margin-top:30px;">Come With · Brooklyn, NY · berky@comewith.org</p></body></html>`;
