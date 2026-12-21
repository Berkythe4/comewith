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
//   file_cw { invoice_id }                    -> an invoice TO Come With becomes ONE bill in Come With's books (276):
//                                                expenses row, status invoiced, Contractors, on the booking's Come With
//                                                event; re-filing updates it; a paid bill is never touched  (owner)
//   unfile_cw { invoice_id }                  -> soft-deletes that bill (external_ref kept, §128) unless paid (owner)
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
    // An invoice's payments are the artist's CONFIRMED payments (279) recorded against it (282), plus - on an
    // ordinary invoice - the booking's payments recorded against no invoice (older rows, payments typed on the
    // booking). A bill to Come With counts ONLY its own: the booking's other money came from the client, who paid
    // Come With, not the artist. Owner-filtered, so a stray invoice_id on someone else's row can never count.
    inv.booking_id
      ? a.from("dj_booking_payments").select("amount, paid_on, method, invoice_id, cw_expense_id").eq("booking_id", inv.booking_id).eq("owner_user_id", inv.owner_user_id).not("confirmed_at", "is", null)
          .then((r: any) => ({ data: (r.data || []).filter((p: any) => p.invoice_id === inv.id || (!inv.to_come_with && !p.invoice_id && !p.cw_expense_id)) }))
      : Promise.resolve({ data: [] }),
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
  return { doc, name, replyTo, st };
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
  const { doc, name, replyTo, st } = await buildDoc(a, inv);
  const totals = computeTotals(doc);

  if (action === "pdf") return ok({ filename: fileName(doc), pdf_base64: b64(renderInvoicePdf(doc)), totals });

  if (action === "send") {
    if (inv.status === "void") return err(400, "This invoice is void.");
    const to = String(b.to || inv.bill_to_email || "").trim().toLowerCase();
    if (!EMAIL.test(to)) return err(400, "Add the email address to send it to.");
    // CC: what the artist typed for this send, else their saved default. Comma-separated, each one checked.
    const ccRaw = b.cc !== undefined ? String(b.cc || "") : String(st?.send_cc || "");
    const cc = ccRaw.split(/[,;\s]+/).map((x) => x.trim().toLowerCase()).filter(Boolean);
    const badCc = cc.find((x) => !EMAIL.test(x));
    if (badCc) return err(400, `"${badCc}" isn't an email address.`);
    if (cc.length > 5) return err(400, "Five CC addresses at most.");
    // A reminder is a send after the first one. Same invoice, same link; it is logged, and it never changes status.
    const reminder = !!inv.sent_at && inv.status !== "draft";
    const key = Deno.env.get("RESEND_API_KEY"), fromEnv = Deno.env.get("FROM_EMAIL");
    if (!key || !fromEnv) return err(503, "Email isn't configured yet. Ask Come With.");
    const addr = (fromEnv.match(/<([^>]+)>/)?.[1] || fromEnv).trim();
    const from = `${name.replace(/[<>"]/g, "")} via Come With <${addr}>`;
    // Sending marks it sent first, so the emailed PDF and link say SENT, not DRAFT.
    if (inv.status === "draft") doc.status = "sent";
    const link = `${SITE}/dj-invoice.html?t=${inv.public_token}`;
    const due = totals.balance.toLocaleString("en-US", { style: "currency", currency: "USD" });
    const fill = (s: string) => s.replace(/\{no\}/g, inv.invoice_no).replace(/\{event\}/g, inv.event_name || "").replace(/\{name\}/g, name)
      .replace(/\{amount\}/g, due).replace(/\{due\}/g, inv.due_date || "").replace(/\{client\}/g, (inv.bill_to_name || "").split(" ")[0]);
    const msg = fill(String(b.message ?? (reminder ? "" : st?.send_message || "")).trim()).slice(0, 4000);
    const subject = fill(String(b.subject || "").trim() || (reminder ? `Reminder: invoice {no} from {name}` : String(st?.send_subject || "").trim() || `Invoice {no} from {name}`)).slice(0, 200);
    // Files the artist attached to this invoice ride along. One that can't be read FAILS the send (same rule as
    // the back end, 247): an email that says "attached" and arrives without it is worse than one not yet sent.
    const { data: atts } = await a.from("dj_invoice_attachments").select("file_id, dj_booking_files(file_path, file_name, owner_user_id)").eq("invoice_id", inv.id).eq("owner_user_id", inv.owner_user_id);
    const extra: { filename: string; content: string }[] = [];
    let bytes = 0;
    for (const x of atts || []) {
      const f = (x as any).dj_booking_files;
      if (!f || f.owner_user_id !== inv.owner_user_id) return err(400, "An attached file is missing - nothing was sent. Remove it and try again.");
      const { data: blob, error: dlErr } = await a.storage.from("dj-files").download(f.file_path);
      if (dlErr || !blob) return err(500, `Could not read the attachment "${f.file_name}" - nothing was sent.`);
      const buf = new Uint8Array(await blob.arrayBuffer());
      bytes += buf.length; extra.push({ filename: f.file_name, content: b64(buf) });
    }
    if (bytes > 20 * 1024 * 1024) return err(413, "The attachments are too large to email together (over 20 MB). Remove some and send again.");
    const html = `<div style="font-family:Arial,Helvetica,sans-serif;font-size:15px;line-height:1.55;color:#1A1410">
      ${msg ? `<p style="white-space:pre-wrap">${esc(msg)}</p>` : `<p>Hi${inv.bill_to_name ? " " + esc(inv.bill_to_name.split(" ")[0]) : ""},</p><p>${reminder ? `A friendly reminder that invoice ${esc(inv.invoice_no)}${inv.event_name ? " for " + esc(inv.event_name) : ""} is still open. It's attached again here.` : `Please find invoice ${esc(inv.invoice_no)} attached${inv.event_name ? " for " + esc(inv.event_name) : ""}.`}</p>`}
      <p><strong>Amount due: ${due}</strong>${inv.due_date ? ` · due ${esc(inv.due_date)}` : ""}</p>
      <p><a href="${link}">View the invoice online</a></p>
      <p>Thanks,<br>${esc(name)}</p>
      <p style="color:#8A7F72;font-size:12px">Reply to this email to reach ${esc(name)} directly.</p></div>`;
    const r = await fetch("https://api.resend.com/emails", {
      method: "POST", headers: { Authorization: `Bearer ${key}`, "Content-Type": "application/json" },
      body: JSON.stringify({ from, to, cc: cc.length ? cc : undefined, reply_to: replyTo || undefined, subject, html,
        attachments: [{ filename: fileName(doc), content: b64(renderInvoicePdf(doc)) }, ...extra] }),
    });
    if (!r.ok) { console.error("dj-invoice send", r.status, await r.text()); return err(502, "The email didn't go out. Try again in a minute."); }
    await a.from("dj_invoices").update({ status: inv.status === "draft" ? "sent" : inv.status, sent_at: new Date().toISOString(), sent_to: to }).eq("id", inv.id);
    await a.from("dj_invoice_sends").insert({ owner_user_id: inv.owner_user_id, invoice_id: inv.id, kind: reminder ? "reminder" : "sent", sent_to: to, cc: cc.join(", ") || null, subject, attachments: extra.length });
    return ok({ ok: true, sent_to: to, cc, reminder, attachments: extra.length, totals });
  }
  if (action === "file_cw" || action === "unfile_cw") {
    if (!inv.to_come_with) return err(400, "This invoice isn't addressed to Come With.");
    const ref = `dj_invoice:${inv.id}`;
    const { data: ex } = await a.from("expenses").select("id, status, deleted_at").eq("external_ref", ref).maybeSingle();
    if (ex && ex.status === "paid" && !ex.deleted_at) return err(409, "Come With has already paid this bill, so it can't be changed. Ask Come With.");
    if (action === "unfile_cw") {
      if (ex && !ex.deleted_at) await a.from("expenses").update({ deleted_at: new Date().toISOString() }).eq("id", ex.id);
      await a.from("dj_invoices").update({ cw_expense_id: null }).eq("id", inv.id);
      return ok({ ok: true, unfiled: !!ex });
    }
    if (inv.status === "void") return err(400, "This invoice is void.");
    if (!inv.booking_id) return err(400, "Link this invoice to the booking it's for first.");
    const { data: bk } = await a.from("dj_bookings").select("come_with_event_id").eq("id", inv.booking_id).eq("owner_user_id", who.user.id).maybeSingle();
    if (!bk?.come_with_event_id) return err(400, "This booking isn't linked to a Come With event, so Come With can't file the bill against one.");
    const [{ data: ev }, { data: act }, { data: prof }] = await Promise.all([
      a.from("events").select("id, name, series").eq("id", bk.come_with_event_id).is("deleted_at", null).maybeSingle(),
      a.from("actors").select("id, display_name").eq("user_id", who.user.id).is("deleted_at", null).order("created_at").limit(1).maybeSingle(),
      a.from("profiles").select("role, deleted_at").eq("id", who.user.id).maybeSingle(),
    ]);
    if (!ev) return err(404, "That Come With event no longer exists.");
    if (!act) return err(403, "Your login isn't linked to an artist profile.");
    // Only an artist on that night's lineup (or a Come With admin) can bill Come With for it.
    const isAdmin = !!prof && !prof.deleted_at && ["master_admin", "sub_admin"].includes(prof.role);
    const { count } = await a.from("event_participants").select("event_id", { count: "exact", head: true }).eq("event_id", ev.id).eq("actor_id", act.id);
    if (!isAdmin && !count) return err(403, "You're not on that event's lineup, so it can't be billed to Come With from here.");
    if (!(totals.total > 0)) return err(400, "The invoice total is $0.");
    // Same rule as ledgerForSeries() in dashboard.html - change both.
    const ledger = /dance infusion/i.test(ev.series || "") ? "dance_infusion" : /consulting/i.test(ev.series || "") ? "consulting" : "come_with";
    const what = (inv.lines || []).map((l: any) => String(l.description || "")).filter(Boolean).join(", ");
    const row = {
      date: inv.issue_date, due_date: inv.due_date, amount: totals.total, category: "Contractors", vendor: act.display_name,
      vendor_actor_id: act.id, event_id: ev.id, ledger, status: "invoiced", funded_by: "business", settled_at: null,
      description: `${act.display_name} invoice ${inv.invoice_no}${what ? " - " + what : ""} (filed from the booking tool)`.slice(0, 500),
      external_ref: ref, deleted_at: null,
    };
    const r = ex ? await a.from("expenses").update(row).eq("id", ex.id).select("id").single() : await a.from("expenses").insert(row).select("id").single();
    if (r.error) { console.error("dj-invoice file_cw", r.error); return err(500, "Couldn't file it with Come With: " + r.error.message); }
    await a.from("dj_invoices").update({ cw_expense_id: r.data.id, status: inv.status === "draft" ? "sent" : inv.status,
      sent_at: inv.sent_at || new Date().toISOString(), sent_to: inv.sent_to || "Come With (filed in its books)" }).eq("id", inv.id);
    return ok({ ok: true, expense_id: r.data.id, amount: totals.total, event: ev.name, ledger, updated: !!ex });
  }
  return err(400, "unknown action");
});
