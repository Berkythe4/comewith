// social-mcp data layer. Service role, server-side only - the key never leaves
// the function. It is scoped by CODE to social_posts, social_post_notes, the
// profiles lookups that find an owner, notifications (the bell, for an approved
// move) and connector_log. There is no
// delete anywhere in this file, and the only update is the conditional one.
import { createClient } from "npm:@supabase/supabase-js@2";
import type { Post, Store } from "./tools.ts";

const COLS = "id,title,scheduled_for,posted_at,account,format,phase,stage,brief,claude_caption," +
  "claude_drafted_at,caption,asset_url,asset_path,asset_attached_at,linked_post_id,platform,owner_id,results,deleted_at," +
  "co_owner_id,owner:profiles!owner_id(email,is_owner),co_owner:profiles!co_owner_id(email,is_owner),notes:social_post_notes(count)";

const flat = (r: any): Post => {
  const { notes, owner, co_owner, ...p } = r;
  return { ...p, note_count: (notes && notes[0] && notes[0].count) || 0,
           owner_email: owner?.email ?? null, owner_is_site_owner: !!owner?.is_owner,
           co_owner_email: co_owner?.email ?? null, co_owner_is_site_owner: !!co_owner?.is_owner };
};
const must = <T>(res: { data: T; error: any }): T => {
  if (res.error) throw new Error(res.error.message);
  return res.data;
};
// A hard ceiling with a stated reason, not a silent one: 120 days of posts is a
// few hundred rows at most, and PostgREST truncates at 1000 without saying so.
const LIMIT = 900;

export function supabaseStore(url: string, serviceKey: string): Store {
  const sb = createClient(url, serviceKey, { auth: { persistSession: false } });
  return {
    async listPosts({ fromIso, toIso, stage, account, platform, ownerId }) {
      let q = sb.from("social_posts").select(COLS).is("deleted_at", null)
        .gte("scheduled_for", fromIso).lt("scheduled_for", toIso);
      if (stage) q = q.eq("stage", stage);
      if (account) q = q.eq("account", account);
      if (platform) q = q.eq("platform", platform);
      // Either owner: a "both" post is Keith's AND Janelle's.
      if (ownerId) q = q.or(`owner_id.eq.${ownerId},co_owner_id.eq.${ownerId}`);
      const rows = must(await q.order("scheduled_for").order("id").limit(LIMIT)) as any[];
      if (rows.length >= LIMIT) throw new Error(`more than ${LIMIT} posts in range - ask for a shorter range`);
      return rows.map(flat);
    },
    async listPosted({ fromIso, toIso }) {
      const rows = must(await sb.from("social_posts").select(COLS).is("deleted_at", null).eq("stage", "posted")
        .or(`and(posted_at.gte.${fromIso},posted_at.lt.${toIso}),` +
            `and(posted_at.is.null,scheduled_for.gte.${fromIso},scheduled_for.lt.${toIso})`)
        .order("id").limit(LIMIT)) as any[];
      if (rows.length >= LIMIT) throw new Error(`more than ${LIMIT} posts in range - ask for a shorter range`);
      return rows.map(flat);
    },
    async getPost(id) {
      const r = must(await sb.from("social_posts").select(COLS).eq("id", id).maybeSingle());
      return r ? flat(r) : null;
    },
    async findByTitleBetween(title, fromIso, toIso) {
      const rows = must(await sb.from("social_posts").select(COLS).is("deleted_at", null)
        .ilike("title", title.replace(/[%_\\]/g, (c) => "\\" + c))
        .gte("scheduled_for", fromIso).lt("scheduled_for", toIso)) as any[];
      return rows.map(flat);
    },
    async insertPost(row) {
      return flat(must(await sb.from("social_posts").insert(row).select(COLS).single()));
    },
    async updatePostIfStage(id, expectStage, patch) {
      const r = must(await sb.from("social_posts").update(patch).eq("id", id).eq("stage", expectStage)
        .is("deleted_at", null).select(COLS).maybeSingle());
      return r ? flat(r) : null;
    },
    async insertNote(postId, body, authorName) {
      return must(await sb.from("social_post_notes")
        .insert({ post_id: postId, body, author_name: authorName, author_id: null })
        .select("id,created_at").single()) as { id: string; created_at: string };
    },
    async profileIdByEmail(email) {
      const r = must(await sb.from("profiles").select("id").eq("email", email).is("deleted_at", null).maybeSingle()) as any;
      return r ? r.id : null;
    },
    async siteOwnerId() {
      const r = must(await sb.from("profiles").select("id").eq("is_owner", true).is("deleted_at", null).maybeSingle()) as any;
      return r ? r.id : null;
    },
    // The bell (notifications). Written by the connector only for a move Keith
    // approved in chat; from_user_id null = "from the system".
    async notify(userId, title, body, postId) {
      must(await sb.from("notifications").insert({
        user_id: userId, from_user_id: null, kind: "claude_moved", title, body, subject_type: "post", subject_id: postId,
      }));
    },
    async log(entry) {
      await sb.from("connector_log").insert({ connector: "social-mcp", ...entry });
    },
  };
}
