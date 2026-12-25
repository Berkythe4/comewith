// Artwork gallery for a radio episode (305). Several covers per episode; the one the site shows is
// sc_playlists.cover_url and nothing else, so "On the site" can never disagree with the page.
// Uploading only adds to the gallery, except the first image on an episode with no cover.
const BUCKET = 'radio-mixes';

// Always re-encoded through a canvas: the browser decodes print-colour (CMYK) and wide-gamut files
// into sRGB, so what is stored looks the same on the site, SoundCloud and YouTube.
export async function prepareArt(file, toJpeg = (f) => f, maxDim = 1600) {
  const src = await toJpeg(file);
  const bmp = await createImageBitmap(src).catch(() => null);
  if (!bmp) throw new Error('could not read ' + (file.name || 'that file') + ' as an image');
  const k = Math.min(1, maxDim / Math.max(bmp.width, bmp.height));
  const c = document.createElement('canvas');
  c.width = Math.max(1, Math.round(bmp.width * k)); c.height = Math.max(1, Math.round(bmp.height * k));
  const x = c.getContext('2d', { colorSpace: 'srgb' });
  x.imageSmoothingQuality = 'high';
  x.fillStyle = '#fff'; x.fillRect(0, 0, c.width, c.height);     // a transparent PNG would go black
  x.drawImage(bmp, 0, 0, c.width, c.height);
  for (let q = 0.92; ; q -= 0.06) {
    const blob = await new Promise(r => c.toBlob(r, 'image/jpeg', q));
    if (!blob) throw new Error('could not convert ' + (file.name || 'that file'));
    if (blob.size <= 2 * 1024 * 1024 || q < 0.5) return blob;
  }
}

export function galleryHtml(rows, current, name, esc) {
  const cards = rows.map(r => {
    const on = r.url === current;
    const dl = (k, label, tip) => `<button type="button" class="hub-mini" data-art-dl="${k}" data-id="${esc(r.id)}" title="${tip}">${label}</button>`;
    return `<div data-art-card style="width:178px;border:2px solid ${on ? 'var(--green,#2E8E72)' : 'var(--border-strong)'};border-radius:10px;padding:8px;">
      <img src="${esc(r.url)}" alt="Cover for ${esc(name)}" loading="lazy" style="width:100%;aspect-ratio:1;object-fit:cover;border-radius:6px;display:block;background:var(--surface-2);">
      <div style="margin:7px 0 6px;">${on
        ? '<span class="hub-mini on" style="display:block;text-align:center;cursor:default;">✓ On the site</span>'
        : `<button type="button" class="hub-mini" data-art-use data-id="${esc(r.id)}" style="width:100%;">Show on the site</button>`}</div>
      <div class="li-sub" style="margin-bottom:3px;">⬇ Download for</div>
      <div style="display:flex;gap:4px;flex-wrap:wrap;">${dl('sc', 'SoundCloud', 'Square JPG, under 2 MB')}${dl('yt', 'YouTube', '1280×720 JPG, under 2 MB: the whole cover over a blurred fill')}${dl('orig', 'Original', r.original_path ? 'Exactly the file that was uploaded' : 'The file stored here (uploaded before originals were kept)')}</div>
      ${on ? '' : `<button type="button" class="hub-mini danger" data-art-del data-id="${esc(r.id)}" style="margin-top:4px;">✕ Delete</button>`}
    </div>`;
  }).join('');
  return `<div style="display:flex;gap:10px;flex-wrap:wrap;">${cards || '<div class="li-sub">No artwork yet. The site is using the station artwork above.</div>'}</div>
    <div style="display:flex;gap:8px;flex-wrap:wrap;align-items:center;margin-top:10px;">
      <label class="hub-btn ghost" style="cursor:pointer;">⬆ Add artwork<input type="file" data-art-file multiple accept="image/*,.heic,.heif" style="display:none;"></label>
      ${current ? '<button type="button" class="hub-mini" data-art-none title="Keeps every image here; the site goes back to the station artwork">Use the station artwork instead</button>' : ''}
      <span class="li-sub" data-art-status></span></div>
    <div class="kpi-hint" style="margin:6px 0 0;">Changes here save right away. Adding artwork does not change the site until you pick it, unless the episode has none yet. Print-colour files are converted for you.</div>`;
}

// ctx: { sb, esc, toast, toJpeg, download(kind, url, name, btn), onCover(url) }
export async function mountArtGallery(box, ep, ctx) {
  const { sb, esc, toast } = ctx;
  let rows = [], current = ep.cover_url || null, busy = false;
  const status = (t) => { const s = box.querySelector('[data-art-status]'); if (s) s.textContent = t; };
  const draw = () => { box.innerHTML = galleryHtml(rows, current, ep.name || 'episode', esc); };
  async function load() {
    const [a, p] = await Promise.all([
      sb.from('radio_episode_art').select('id,url,storage_path,original_path,created_at').eq('playlist_id', ep.id).order('created_at', { ascending: false }),
      sb.from('sc_playlists').select('cover_url').eq('id', ep.id).single(),
    ]);
    if (a.error || p.error) throw (a.error || p.error);
    rows = a.data || []; current = p.data.cover_url || null;
  }
  async function setCover(url) {
    const { data, error } = await sb.from('sc_playlists').update({ cover_url: url, updated_at: new Date().toISOString() }).eq('id', ep.id).select('id');
    if (error) throw error;
    if (!data || !data.length) throw new Error('the episode was not updated');
    current = url; ctx.onCover(url);
  }
  async function add(files) {
    let n = 0;
    for (const f of files) {
      status(`Adding ${n + 1} of ${files.length}…`);
      const blob = await prepareArt(f, ctx.toJpeg);
      const stamp = Date.now(), path = `covers/${ep.id}_${stamp}.jpg`;
      const ext = ((f.name || '').match(/\.([A-Za-z0-9]{2,5})$/) || [])[1] || 'jpg';
      const original = `originals/${ep.id}_${stamp}.${ext.toLowerCase()}`;
      const raw = await sb.storage.from(BUCKET).upload(original, f, { upsert: false, contentType: f.type || undefined });
      if (raw.error) throw raw.error;
      const up = await sb.storage.from(BUCKET).upload(path, blob, { upsert: false, contentType: 'image/jpeg' });
      if (up.error) throw up.error;
      const url = sb.storage.from(BUCKET).getPublicUrl(path).data.publicUrl;
      const { error } = await sb.from('radio_episode_art').insert({ playlist_id: ep.id, url, storage_path: path, original_path: original });
      if (error) throw error;
      if (!current) await setCover(url);
      n++;
    }
    toast(n === 1 ? 'Artwork added' : n + ' images added', 'ok');
  }
  async function remove(row) {
    if (!confirm('Delete this image for good? The one on the site is not affected.')) return;
    await load();                                  // someone may have just put it on the site
    if (row.url === current) throw new Error('that image is on the site now. Pick another one first');
    const { data, error } = await sb.from('radio_episode_art').delete().eq('id', row.id).select('id');
    if (error) throw error;
    if (!data || !data.length) throw new Error('that image was not deleted');
    const files = [row.storage_path, row.original_path].filter(Boolean);
    if (files.length) await sb.storage.from(BUCKET).remove(files);
    toast('Image deleted', 'ok');
  }
  async function run(fn) {
    if (busy) return;
    busy = true;
    try { await fn(); } catch (e) { toast('Artwork: ' + (e.message || e), 'err'); }
    try { await load(); } catch (_) { /* keep what is on screen */ }
    busy = false; draw();
  }
  box.addEventListener('click', (e) => {
    const b = e.target.closest('button'); if (!b) return;
    const row = rows.find(r => r.id === b.dataset.id);
    if (b.dataset.artDl) { 
      if (!row) return;
      const raw = b.dataset.artDl === 'orig' && row.original_path;
      ctx.download(b.dataset.artDl, raw ? sb.storage.from(BUCKET).getPublicUrl(raw).data.publicUrl : row.url, ep.name || 'cover', b);
      return;
    }
    if ('artUse' in b.dataset && row) run(async () => { status('Saving…'); await setCover(row.url); toast('Now on the site', 'ok'); });
    else if ('artNone' in b.dataset) run(async () => { await setCover(null); toast('The site is using the station artwork', 'ok'); });
    else if ('artDel' in b.dataset && row) run(() => remove(row));
  });
  box.addEventListener('change', (e) => {
    if (!e.target.matches('[data-art-file]')) return;
    e.stopPropagation();
    const files = [...e.target.files]; e.target.value = '';
    if (files.length) run(() => add(files));
  });
  try { await load(); draw(); } catch (e) { box.innerHTML = `<div class="li-sub">Could not load the artwork: ${esc(e.message || String(e))}</div>`; }
}
