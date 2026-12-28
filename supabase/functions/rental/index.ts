// rental - the equipment rental flow (313). Rules live in handler.ts; this file only connects it to the world.
//
// Deployed --no-verify-jwt: a renter has no login. Public actions are listed in handler.ts; a renter is known only by the
// 192-bit token in their link; staff actions check the caller here (service key, or a signed-in user with the Agreements module).
// Every database call is a service-role-only rental_* function.
// Secrets: RESEND_API_KEY + FROM_EMAIL (either missing = the rental still saves and the reply says the email failed). The email that gets alerts is in rental_settings.

import { createClient } from "npm:@supabase/supabase-js@2";
import { handle } from "./handler.ts";

const CORS = {
  "Access-Control-Allow-Origin": "*",
  "Access-Control-Allow-Headers": "authorization, x-client-info, apikey, content-type",
  "Access-Control-Allow-Methods": "POST, OPTIONS",
};
const JH = { ...CORS, "Content-Type": "application/json", "Cache-Control": "no-store" };
const URL_ = Deno.env.get("SUPABASE_URL")!, SRK = Deno.env.get("SUPABASE_SERVICE_ROLE_KEY")!;
const REPLY_TO = Deno.env.get("REPLY_TO_EMAIL") || "berky@comewith.org";

Deno.serve(async (req) => {
  if (req.method === "OPTIONS") return new Response(null, { headers: CORS });
  if (req.method !== "POST") return new Response(JSON.stringify({ error: "POST only" }), { status: 405, headers: JH });
  const body = await req.json().catch(() => ({}));
  const admin = createClient(URL_, SRK);
  const auth = req.headers.get("Authorization") || "", bearer = auth.replace(/^Bearer\s+/i, "");

  const r = await handle(body, {
    site: "https://comewith.org",
    ip: (req.headers.get("x-forwarded-for") || "").split(",")[0].trim(),
    agent: req.headers.get("user-agent") || "",
    rpc: async (fn, args) => {
      const { data, error } = await admin.rpc(fn, args);
      if (error) throw new Error(error.message);
      return data;
    },
    staff: async () => {
      if (bearer && bearer === SRK) return { id: null, name: "Come With", is_owner: true, is_master: true, sees_money: true };
      if (!bearer) return null;
      const asUser = createClient(URL_, Deno.env.get("SUPABASE_ANON_KEY")!, { global: { headers: { Authorization: auth } } });
      const { data: { user } } = await asUser.auth.getUser(bearer);
      if (!user) return null;
      const { data: may } = await asUser.rpc("user_can_access_module", { p_key: "agreements" });
      if (may !== true) return null;
      const { data: sees } = await asUser.rpc("can_see_financials");
      const { data: p } = await admin.from("profiles").select("full_name, role, is_owner").eq("id", user.id).single();
      return p ? { id: user.id, name: p.full_name || "Come With", is_owner: !!p.is_owner, is_master: p.role === "master_admin", sees_money: sees === true } : null;
    },
    email: async (m) => {
      const key = Deno.env.get("RESEND_API_KEY"), from = Deno.env.get("FROM_EMAIL");
      if (!key || !from) throw new Error("email not configured");
      const res = await fetch("https://api.resend.com/emails", {
        method: "POST", headers: { Authorization: `Bearer ${key}`, "Content-Type": "application/json" },
        body: JSON.stringify({ from, reply_to: REPLY_TO, ...m }), signal: AbortSignal.timeout(15000),
      });
      if (!res.ok) throw new Error(`Resend ${res.status}: ${(await res.text()).slice(0, 200)}`);
    },
  });
  return new Response(JSON.stringify(r.body), { status: r.status, headers: JH });
});
