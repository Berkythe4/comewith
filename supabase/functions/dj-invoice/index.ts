// dj-invoice
//
// Invoices from an ARTIST (booking tool, bookings.html) to whoever booked them. Same renderer as Come With's
// own invoices: template.ts + pdf.ts are shipped from invoice-doc/ via shared.txt, so the PDF and the web view
// are one layout and one set of totals for both products. Never copy them in here.
//
// POST JSON. Deployed --no-verify-jwt because `view` is public (the client's link); every other action
// checks the caller's JWT itself and only ever touches the caller's own rows.
//   pdf  { invoice_id }                       -> { filename, pdf_base64, totals }   (owner)
//   send { invoice_id, to?, message? }        -> emails PDF + link from "<Artist> via Come With",
//                                                reply-to the artist; marks sent   (owner)
//   view { token }                            -> { html, css, totals } for dj-invoice.html; stamps viewed_at
// Money: the template's computeTotals(), fed the booking's recorded payments, is the only arithmetic.
// Secrets: RESEND_API_KEY + FROM_EMAIL (the sending domain; the artist's name replaces the display name).

import { createClient } from "npm:@supabase/supabase-js@2";
import { renderInvoicePdf, invoiceHtml, computeTotals, INVOICE_CSS, type InvoiceDoc } from "./template.ts";

const CORS = {
  "Access-Control-Allow-Origin": "*",
  "Access-Control-Allow-Headers": "authorization, x-client-info, apikey, content-type",
  "Access-Control-Allow-Methods": "POST, OPTIONS",
};
const JH = { ...CORS, "Content-Type": "application/json" };
const SITE = "https://comewith.org";
const EMAIL = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
const ok = (b: unknown) => new Response(JSON.stringify(b), { headers: JH });
const err = (s: number, m: string) => new Response(JSON.stringify({ error: m }), { status: s, headers: JH });
const esc = (s: string) => s.replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]!));
const b64 = (bytes: Uint8Array) => { let s = ""; for (let i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode(...bytes.subarray(i, i + 0x8000)); return btoa(s); };

const admin = () => createClient(Deno.env.get("SUPABASE_URL")!, Deno.env.get("SUPABASE_SERVICE_ROLE_KEY")!);

async function buildDoc(a: ReturnType<typeof admin>, inv: Record<string, any>) {
  const [{ data: st }, { data: actor }, { data: pays }, { data: u }] = await Promise.all([
    a.from("dj_settings").select("*").eq("owner_user_id", inv.owner_user_id).maybeSingle(),
    a.from("actors").select("display_name").eq("user_id", inv.owner_user_id).is("deleted_at", null).order("created_at").limit(1).maybeSingle(),
    inv.booking_id ? a.from("dj_booking_payments").select("amount, paid_on, method").eq("booking_id", inv.booking_id) : Promise.resolve({ data: [] }),
    a.auth.admin.getUserById(inv.owner_user_id),
  ]);
  const name = st?.business_name || actor?.display_name || "Artist";
  const replyTo = st?.invoice_email || u?.user?.email || null;
  const methods = Array.isArray(st?.payment_methods) ? st.payment_methods.filter((m: any) => m && (m.label || m.detail)) : [];
  const doc: InvoiceDoc = {
    invoice_no: inv.invoice_no, status: inv.status, issue_date: inv.issue_date, due_date: inv.due_date,
    bill_to_name: inv.bill_to_name, bill_to_email: inv.bill_to_email, bill_to_address: inv.bill_to_address,
    event_name: inv.event_name, event_date: inv.event_date, currency: "USD", notes: inv.notes,
    tax_enabled: false, pay_paypal: false, pay_wire: false, pay_extra: methods.length > 0,
    lines: (inv.lines || []).map((l: any) => ({ description: String(l.description || ""), detail: l.detail || null, qty: Number(l.qty) || 0, unit_price: Number(l.unit_price) || 0, taxable: false })),
    payments: (pays || []).map((p: any) => ({ paid_on: p.paid_on, amount: Number(p.amount), method: p.method })),
    settings: {
      biz_name: name, biz_legal_name: st?.legal_name || null, biz_address: st?.address || null,
      biz_email: replyTo, biz_phone: st?.phone || null, biz_website: "comewith.org",
      extra_methods: methods, footer_note: st?.invoice_footer || `${name} · invoiced with Come With · comewith.org`,
    },
    pay_url: `${SITE}/dj-invoice.html?t=${inv.public_token}`,
  };
  return { doc, name, replyTo };
}
const fileName = (d: InvoiceDoc) => `Invoice ${d.invoice_no}${d.bill_to_name ? " - " + d.bill_to_name.replace(/[\\/:*?"<>|]/g, "") : ""}.pdf`;

Deno.serve(async (req) => {
  if (req.method === "OPTIONS") return new Response(null, { headers: CORS });
  if (req.method !== "POST") return err(405, "POST only");
  const b = await req.json().catch(() => ({}));
  const action = String(b.action || "");
  const a = admin();

  if (action === "view") {
    const token = String(b.token || "");
    if (!/^[0-9a-f-]{36}$/i.test(token)) return err(404, "Invoice not found.");
    const { data: inv } = await a.from("dj_invoices").select("*").eq("public_token", token).is("deleted_at", null).maybeSingle();
    if (!inv || inv.status === "draft") return err(404, "Invoice not found.");
    if (!inv.viewed_at) await a.from("dj_invoices").update({ viewed_at: new Date().toISOString() }).eq("id", inv.id);
    const { doc } = await buildDoc(a, inv);
    if (b.pdf === true) return ok({ filename: fileName(doc), pdf_base64: b64(renderInvoicePdf(doc)) });
    return ok({ html: invoiceHtml(doc, { standalone: false }), css: INVOICE_CSS, totals: computeTotals(doc), invoice_no: inv.invoice_no });
  }

  // Everything else: the caller's own invoice.
  const jwt = (req.headers.get("Authorization") || "").replace(/^Bearer\s+/i, "");
  const { data: who } = await a.auth.getUser(jwt);
  if (!who?.user) return err(401, "Please sign in again.");
  const { data: inv } = await a.from("dj_invoices").select("*").eq("id", String(b.invoice_id || "")).eq("owner_user_id", who.user.id).is("deleted_at", null).maybeSingle();
  if (!inv) return err(404, "Invoice not found.");
  if (!(inv.lines || []).length) return err(400, "Add at least one line first.");
  const { doc, name, replyTo } = await buildDoc(a, inv);
  const totals = computeTotals(doc);

  if (action === "pdf") return ok({ filename: fileName(doc), pdf_base64: b64(renderInvoicePdf(doc)), totals });

  if (action === "send") {
    if (inv.status === "void") return err(400, "This invoice is void.");
    const to = String(b.to || inv.bill_to_email || "").trim().toLowerCase();
    if (!EMAIL.test(to)) return err(400, "Add the email address to send it to.");
    const key = Deno.env.get("RESEND_API_KEY"), fromEnv = Deno.env.get("FROM_EMAIL");
    if (!key || !fromEnv) return err(503, "Email isn't configured yet. Ask Come With.");
    const addr = (fromEnv.match(/<([^>]+)>/)?.[1] || fromEnv).trim();
    const from = `${name.replace(/[<>"]/g, "")} via Come With <${addr}>`;
    // Sending marks it sent first, so the emailed PDF and link say SENT, not DRAFT.
    if (inv.status === "draft") doc.status = "sent";
    const link = `${SITE}/dj-invoice.html?t=${inv.public_token}`;
    const msg = String(b.message || "").trim().slice(0, 4000);
    const html = `<div style="font-family:Arial,Helvetica,sans-serif;font-size:15px;line-height:1.55;color:#1A1410">
      ${msg ? `<p style="white-space:pre-wrap">${esc(msg)}</p>` : `<p>Hi${inv.bill_to_name ? " " + esc(inv.bill_to_name.split(" ")[0]) : ""},</p><p>Please find invoice ${esc(inv.invoice_no)} attached${inv.event_name ? " for " + esc(inv.event_name) : ""}.</p>`}
      <p><strong>Amount due: ${totals.balance.toLocaleString("en-US", { style: "currency", currency: "USD" })}</strong>${inv.due_date ? ` · due ${esc(inv.due_date)}` : ""}</p>
      <p><a href="${link}">View the invoice online</a></p>
      <p>Thanks,<br>${esc(name)}</p>
      <p style="color:#8A7F72;font-size:12px">Reply to this email to reach ${esc(name)} directly.</p></div>`;
    const r = await fetch("https://api.resend.com/emails", {
      method: "POST", headers: { Authorization: `Bearer ${key}`, "Content-Type": "application/json" },
      body: JSON.stringify({ from, to, reply_to: replyTo || undefined, subject: `Invoice ${inv.invoice_no} from ${name}`, html,
        attachments: [{ filename: fileName(doc), content: b64(renderInvoicePdf(doc)) }] }),
    });
    if (!r.ok) { console.error("dj-invoice send", r.status, await r.text()); return err(502, "The email didn't go out. Try again in a minute."); }
    await a.from("dj_invoices").update({ status: inv.status === "draft" ? "sent" : inv.status, sent_at: new Date().toISOString(), sent_to: to }).eq("id", inv.id);
    return ok({ ok: true, sent_to: to, totals });
  }
  return err(400, "unknown action");
});
