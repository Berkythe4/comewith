// radio-nightly: one slice of the nightly refresh per call (323). pg_cron -> radio_refresh_kick() -> here, every 5 minutes
// from 5 to 7 AM New York. Answers at once and works in the background: pull-dice makes its own calls through pg_net,
// so it must never wait behind the pg_net call that started this one.
import { createClient } from "https://esm.sh/@supabase/supabase-js@2";
import { FEEDS, LABEL, feedCall, feedProblems, finalStatus, nextStep, savedOf } from "./steps.ts";
declare const EdgeRuntime: { waitUntil(p: Promise<unknown>): void };

const URL_ = Deno.env.get("SUPABASE_URL")!, SRK = Deno.env.get("SUPABASE_SERVICE_ROLE_KEY")!;
const JH = { "Content-Type": "application/json" };
const reply = (s: number, b: unknown) => new Response(JSON.stringify(b), { status: s, headers: JH });
const db = createClient(URL_, SRK, { auth: { persistSession: false } });
const BUDGET = 95_000, TRIES = 3;   // the runtime stops a worker at ~150 s

async function call(fn: string, body: unknown, ms: number) {
  const r = await fetch(`${URL_}/functions/v1/${fn}`, { method: "POST", signal: AbortSignal.timeout(ms),
    headers: { ...JH, Authorization: `Bearer ${SRK}`, apikey: SRK }, body: JSON.stringify(body) });
  const j = await r.json().catch(() => null);
  if (!r.ok || !j) throw new Error(j?.error || `HTTP ${r.status}`);
  return j;
}

async function work(run: any) {
  const t0 = Date.now(), left = () => BUDGET - (Date.now() - t0);
  let step: string = run.step, attempts: number = run.attempts, state = run.state || {};
  const log = run.log || [], problems: string[] = run.problems || [];
  const save = async (extra = {}) => {
    const { error } = await db.from("radio_refresh_runs").update({ step, attempts, state, log, problems, ...extra }).eq("id", run.id).eq("status", "running");
    if (error) throw new Error("run save: " + error.message);
  };
  const advance = () => { step = nextStep(step); attempts = 0; state = { gaveUp: state.gaveUp || [] }; };

  const giveUp = (why: string) => {
    problems.push(`${LABEL[step]}: did not work after ${TRIES} tries (${why.slice(0, 120)})`);
    state.gaveUp = [...(state.gaveUp || []), step]; advance();
  };
  if (step !== "done" && attempts >= TRIES) { giveUp("it was cut off each time"); await save(); }

  while (step !== "done" && left() > 0) {
    if (step.startsWith("dice") && left() < BUDGET - 15_000) break;   // DICE can need the whole slice
    try {
      if (FEEDS.includes(step)) {
        const { fn, body } = feedCall(step), d = await call(fn, body, 130_000), bad = feedProblems(step, d);
        // Something was missing: ask once more on the next slice before calling it a problem.
        if (bad.length && attempts < 1) { attempts++; log.push({ step, at: new Date().toISOString(), again: bad }); await save(); break; }
        problems.push(...bad); log.push({ step, at: new Date().toISOString(), saved: savedOf(d), status: d.status, from: d.from, to: d.to });
        advance(); await save(); continue;
      }
      if (!state.todo) {
        const { data, error } = await db.rpc("radio_refresh_todo", { p_kind: step });
        if (error) throw new Error(error.message);
        state = { ...state, todo: data || [], again: [], n: (data || []).length, hit: 0 }; await save();
      }
      while (state.todo.length && left() > 0) {
        const part: string[] = state.todo.slice(0, step === "match" ? 25 : 8);
        // A batch that fails is set aside for the second pass; it must not end the step for everyone after it.
        const d = await call(step === "match" ? "sc-match" : "sc-enrich", step === "match" ? { names: part, write: true } : { urls: part, maxMinutes: 15 }, 50_000)
          .catch((e) => { console.error(step, e?.message || e); return { unread: part, results: [] } as any; });
        state.hit += step === "match" ? (d.results || []).filter((x: any) => x.matched).length : part.length - (d.unread || []).length;
        state.again.push(...(d.unread || [])); state.todo = state.todo.slice(part.length); attempts = 0; await save();
      }
      if (state.todo.length) break;
      if (state.again.length && !state.second) { state = { ...state, todo: state.again, again: [], second: true }; await save(); continue; }
      if (state.again.length) problems.push(`${LABEL[step]}: SoundCloud did not answer for ${state.again.length} artists (${state.again.slice(0, 3).join(", ")})`);
      log.push({ step, at: new Date().toISOString(), asked: state.n, done: state.hit, missed: state.again.length });
      advance(); await save();
    } catch (e) {
      const why = e instanceof Error ? e.message : String(e);
      attempts++; log.push({ step, at: new Date().toISOString(), error: why.slice(0, 200) });
      if (attempts >= TRIES) giveUp(why);
      await save(); break;
    }
  }
  if (step === "done") {
    const { error } = await db.rpc("radio_refresh_finish", { p_id: run.id, p_status: finalStatus(state.gaveUp || [], problems), p_problems: problems });
    if (error) throw new Error("finish: " + error.message);
  } else await save({ busy_since: null });
}

Deno.serve(async (req) => {
  if (req.method !== "POST") return reply(405, { error: "POST only" });
  const bearer = (req.headers.get("Authorization") || "").replace(/^Bearer\s+/i, "");
  // The gateway has already checked the signature (verify_jwt), so the role claim can be trusted.
  const role = (() => { try { return JSON.parse(atob(bearer.split(".")[1].replace(/-/g, "+").replace(/_/g, "/"))).role; } catch { return null; } })();
  if (bearer !== SRK && role !== "service_role") return reply(401, { error: "service only" });
  const { data, error } = await db.rpc("radio_refresh_claim");
  if (error) return reply(500, { error: error.message });
  const run = Array.isArray(data) ? data[0] : data;
  if (!run?.id) return reply(200, { ok: true, idle: true });
  EdgeRuntime.waitUntil(work(run).catch((e) => console.error("radio-nightly:", e?.message || e)));
  return reply(202, { ok: true, step: run.step });
});
