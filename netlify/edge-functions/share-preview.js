// Link previews for event, artist and radio-episode pages.
//
// Those pages fill themselves in with JavaScript, which link-preview robots
// (iMessage, WhatsApp, Instagram, Slack, Facebook) do not run. For those robots
// only, this writes the real title, text and picture into the page's <head>.
// People's requests pass straight through. Any failure serves the page unchanged.
// Reads public views only, with the same public key the pages use.
const SB = 'https://yaytdosxfhcqatmhctzk.supabase.co';
const KEY = 'sb_publishable_IkigzWOTU3ZSMK9DxqwwJw_AaQkShCi';
const PHOTO = SB + '/storage/v1/object/public/event-photos/';
const ROBOT = /bot|crawl|spider|facebookexternalhit|facebookcatalog|whatsapp|slack|discord|telegram|linkedin|pinterest|skype|embed|preview|vkshare|redditbot|google-/i;
const UUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

const esc = s => String(s ?? '').replace(/\s+/g, ' ').trim().replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const cut = (s, n) => { s = String(s ?? '').replace(/\s+/g, ' ').trim(); return s.length <= n ? s : s.slice(0, n - 1).replace(/\s+\S*$/, '') + '…'; };
const day = d => new Date(d + 'T12:00:00Z').toLocaleDateString('en-US', { month: 'long', day: 'numeric', year: 'numeric', timeZone: 'UTC' });

async function get(path) {
  const r = await fetch(SB + path, { headers: { apikey: KEY, Authorization: 'Bearer ' + KEY }, signal: AbortSignal.timeout(4000) });
  return r.ok ? r.json() : null;
}
function ytThumb(e) {
  const urls = [...(Array.isArray(e.recap_videos) ? e.recap_videos.map(v => v?.url) : []), e.youtube_url];
  for (const u of urls) { const m = /(?:youtu\.be\/|v=|embed\/|shorts\/)([\w-]{11})/.exec(u || ''); if (m) return 'https://img.youtube.com/vi/' + m[1] + '/hqdefault.jpg'; }
  return null;
}

export async function cardFor(url, load = get) {
  const page = url.pathname.replace(/\.html$/, ''), id = url.searchParams.get('id') || '';
  if (page === '/event' && UUID.test(id)) {
    const e = (await load('/rest/v1/v_public_recap?select=*&id=eq.' + id))?.[0];
    if (!e) return null;
    const where = [e.event_date && day(e.event_date), e.venue_name].filter(Boolean).join(', ');
    return { title: e.name, text: [where, e.recap_blurb].filter(Boolean).join('. '), image: e.hero_image_path ? PHOTO + e.hero_image_path : ytThumb(e) };
  }
  if (page === '/artist' && UUID.test(id)) {
    const a = (await load('/rest/v1/v_public_artists?select=display_name,bio,photo_path&id=eq.' + id))?.[0];
    return a ? { title: a.display_name + ' | Come With', text: a.bio || 'Sets, gigs and links.', image: a.photo_path ? PHOTO + a.photo_path : null } : null;
  }
  const slug = url.searchParams.get('s');
  if (page === '/radio' && slug) {
    const s = ((await load('/functions/v1/get-station?list=1'))?.stations || []).find(x => x.slug === slug);
    return s ? { title: s.name + (s.mix_by && !String(s.name).includes(s.mix_by) ? ', mixed by ' + s.mix_by : ''), text: s.desc_public || 'Every track is by an artist playing NYC soon.', image: s.cover_url || s.artwork_url || null } : null;
  }
  return null;
}

export function writeHead(html, card, href) {
  const title = esc(cut(card.title, 90)), text = esc(cut(card.text, 200));
  const tags = [['og:title', title], ['og:description', text], ['og:url', esc(href)], ...(card.image ? [['og:image', esc(card.image)]] : [])];
  const gone = [...tags.map(t => t[0]), 'twitter:title', 'twitter:description', 'twitter:card'];
  let out = html.replace(/<meta\s+(?:property|name)="([^"]+)"[^>]*>\s*/g, (m, k) => gone.includes(k) ? '' : m);
  const add = '<title>' + title + '</title>\n' + tags.map(t => `<meta property="${t[0]}" content="${t[1]}">`).join('\n') + '\n<meta name="twitter:card" content="summary_large_image">';
  return out.replace(/<title>[\s\S]*?<\/title>/, () => add);
}

export default async (request, context) => {
  if (request.method !== 'GET' || !ROBOT.test(request.headers.get('user-agent') || '')) return;
  const res = await context.next();
  try {
    if (res.status !== 200 || !/text\/html/.test(res.headers.get('content-type') || '')) return res;
    const url = new URL(request.url), card = await cardFor(url);
    if (!card) return res;
    const html = writeHead(await res.clone().text(), card, url.href);
    const headers = new Headers(res.headers);
    ['content-length', 'content-encoding', 'etag'].forEach(h => headers.delete(h));
    return new Response(html, { status: 200, headers });
  } catch (_) { return res; }
};

export const config = { path: ['/event', '/event.html', '/artist', '/artist.html', '/radio', '/radio.html'], onError: 'bypass' };
