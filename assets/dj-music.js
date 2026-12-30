// assets/dj-music.js - the Music tab of the DJ tool (bookings.html, 324): find who is playing NYC, hear their songs,
// build your own sets. Sets, picks, passes and follows are the DJ's alone (owner-only rows, no team access, on purpose).
// The listings are shared facts from dj_music_pool() / dj_music_songs(). The top half is pure and tested
// (scripts/test_dj_music.mjs); mountMusic() draws the screen.
import { scScoreArtist, buzzSort } from './buzz.js';

// Same folding as searchFold() in dashboard.html and dj.html: change all three.
export const fold = (s) => String(s || '').toLowerCase().normalize('NFD')
  .replace(/[\u0300-\u036f]/g, '').replace(/ø/g, 'o').replace(/æ/g, 'ae').replace(/ß/g, 'ss').replace(/ł/g, 'l').replace(/đ/g, 'd').replace(/ı/g, 'i')
  .replace(/[\u2010-\u2015]/g, '-').replace(/[\u2018\u2019]/g, "'");
const nameKey = (s) => fold(s).trim();

/** One pool row -> what the list needs. Buzz inputs mirror scArtistData() in dashboard.html: unknown stays unknown. */
export function readArtist(r, now = Date.now()) {
  const raf = r.raf || 0, a = { name: r.n, key: nameKey(r.n), shows: (r.s || []).slice().sort((x, y) => x.d.localeCompare(y.d)), sc: r.sc || null, ig: r.ig || null,
    city: r.city || null, genres: r.g || [], mine: !!r.mine, scanned: r.ok === true, songs: r.ok === true ? r.cnt || 0 : null, followers: Math.max(r.ok ? r.fol || 0 : 0, raf) || null };
  a.next = a.shows[0]?.d || null; a.titleOnly = a.shows.length > 0 && a.shows.every((s) => s.t);
  const c = { topPlays: r.top || 0, topTrack: a.scanned && r.top != null ? {} : null, reach: Math.max(raf, a.scanned ? r.fol || 0 : 0), raFollowers: raf, demand: r.att || 0, demandKnown: r.att != null,
    songCount: r.cnt || 0, scanOk: a.scanned, editorial: !!r.pick, recent: !!r.new && now - Date.parse(r.new) < 183 * 864e5 };
  scScoreArtist(c); a.buzz = c.buzz; a.cov = c.coverage;
  return a;
}
/** Filters + sort. A name search always reaches everyone: no other box may hide the artist you typed (LEARNINGS §185). */
export function pickArtists(list, f, followed = new Set()) {
  const q = nameKey(f.q), byName = q ? list.filter((a) => a.key.includes(q)) : list;
  const out = byName.filter((a) => (!f.genre || a.genres.includes(f.genre)) && (!f.venue || a.shows.some((s) => s.v === f.venue)) && (!f.follow || followed.has(a.key)) && (q || !f.songs || a.songs > 0));
  const S = { buzz: (a, b) => buzzSort(b.buzz) - buzzSort(a.buzz), soon: (a, b) => (a.next || '9').localeCompare(b.next || '9'), reach: (a, b) => (b.followers || 0) - (a.followers || 0), name: () => 0 };
  return { rows: out.sort((a, b) => (S[f.sort] || S.buzz)(a, b) || a.key.localeCompare(b.key)), noSongs: q ? 0 : byName.length - byName.filter((a) => a.songs > 0).length };
}
export function ago(iso, now = Date.now()) {
  const h = Math.floor((now - Date.parse(iso)) / 36e5);
  return h < 1 ? 'less than an hour ago' : h < 24 ? `${h} hour${h === 1 ? '' : 's'} ago` : `${Math.floor(h / 24)} day${h < 48 ? '' : 's'} ago`;
}
export const SOURCES = { ra: 'Resident Advisor', dice: 'DICE', tm: 'Ticketmaster' };
/** "Updated" is the OLDEST source, so one stuck feed can't hide behind two fresh ones; stale names the late ones. */
export function freshness(st, now = Date.now()) {
  const src = Object.entries(st?.sources || {}); if (!src.length) return null;
  const stale = [...Object.keys(SOURCES).filter((k) => !st.sources[k]), ...src.filter(([, v]) => now - Date.parse(v.updated) > 36 * 36e5).map(([k]) => k)].map((k) => SOURCES[k] || k);
  const total = src.reduce((t, [, v]) => t + v.shows, 0), blank = src.reduce((t, [, v]) => t + v.no_lineup, 0);
  return { updated: src.map(([, v]) => v.updated).sort()[0], stale, shows: total, blankPct: total ? Math.round(100 * blank / total) : 0 };
}
export const mins = (ms) => ms ? `${Math.floor(ms / 6e4)}:${String(Math.floor(ms / 1e3) % 60).padStart(2, '0')}` : '';
const safeUrl = (u) => /^https?:\/\//i.test(u || '') ? u : '';

export function mountMusic({ sb, all, esc, fmtD, fmtShort, todayISO, addDaysISO, plural, toast, report, exportSet }) {
  const $ = (id) => document.getElementById(id), root = $('t-music');
  const M = { view: 'find', from: todayISO(), weeks: 4, f: { q: '', genre: '', venue: '', sort: 'buzz', follow: false, songs: true }, limit: 40, open: new Set(), songs: {}, all: {}, pool: null, sets: [], tracks: [], watch: [], adds: [], cur: null, set: null, hq: '' };
  const nf = (n) => n == null ? '' : n >= 1e6 ? (n / 1e6).toFixed(1).replace('.0', '') + 'M' : n >= 1e3 ? Math.round(n / 1e3) + 'K' : String(n);
  const followed = () => new Set(M.watch.map((w) => nameKey(w.name)));
  const picks = (id) => M.tracks.filter((t) => t.set_id === id && !t.passed).sort((a, b) => a.sort - b.sort || a.created_at.localeCompare(b.created_at));
  const setName = (id) => M.sets.find((s) => s.id === id)?.name || '';
  const fail = (e) => { toast(e?.message || String(e), true); return true; };
  const opts = (list, cur, first) => (first ? `<option value="">${first}</option>` : '') + list.map(([v, l]) => `<option value="${esc(v)}" ${v === cur ? 'selected' : ''}>${esc(l)}</option>`).join('');

  async function loadMine() {
    [M.sets, M.tracks, M.watch, M.adds] = await Promise.all(['dj_sets', 'dj_set_tracks', 'dj_watch'].map((t) => all(t, '*')).concat(all('dj_listing_adds', '*')));
    M.adds = M.adds.filter((a) => a.owner_user_id === M.uid);   // a master admin may read everyone's submissions; this list is only yours
    M.sets.sort((a, b) => b.created_at.localeCompare(a.created_at));
    if (!M.sets.some((s) => s.id === M.cur)) M.cur = M.sets.find((s) => !s.done)?.id || null;
  }
  async function loadPool() {
    const n = M.req = (M.req || 0) + 1; M.pool = null; M.err = ''; draw();
    const { data, error } = await sb.rpc('dj_music_pool', { p_from: M.from, p_weeks: M.weeks });
    if (n !== M.req) return;   // a newer window was asked for meanwhile
    if (error) M.err = error.message; else { M.pool = (data.artists || []).map((r) => readArtist(r)); M.to = data.to; }
    draw();
  }
  M.start = async () => {
    if (M.busy) return; M.busy = true;
    try {
      if (!M.uid) M.uid = (await sb.auth.getSession()).data.session?.user.id;
      const [st] = await Promise.all([sb.rpc('radio_data_status'), loadMine()]); M.st = st.data;
    } catch (e) { fail('Could not load your music: ' + e.message); }
    M.busy = false;
    if (!M.pool || Date.now() - (M.at || 0) > 36e5) { M.at = Date.now(); loadPool(); } else draw();
  };

  // ---------------------------------------------------------------- drawing
  function draw() {
    const fr = freshness(M.st), V = [['find', 'Find music'], ['sets', `My sets ${M.sets.length}`], ['history', 'History'], ['added', `Added by me ${M.adds.length}`]];
    const keep = document.activeElement?.id, at = document.activeElement?.selectionStart;
    root.innerHTML = `<div class="toolbar"><div class="seg" id="muSeg">${V.map(([k, l]) => `<button data-mview="${k}" class="${M.view === k ? 'on' : ''}">${l}</button>`).join('')}</div><span style="flex:1"></span>
        <button class="btn sm" id="muAdd" data-madd="show">＋ Add a show or artist</button></div>
      <div class="munote small"><span><b>Built from public listings</b> on Resident Advisor, DICE and Ticketmaster, plus SoundCloud. Shows, lineups and links can be missing or wrong${fr?.blankPct ? `, and ${fr.blankPct}% of upcoming shows list no artists at all` : ''}.
        ${fr ? `Updated ${esc(ago(fr.updated))}.${fr.stale.length ? ` <b class="muwarn">${esc(fr.stale.join(' and '))} ${fr.stale.length > 1 ? 'are' : 'is'} behind.</b>` : ''}` : ''}</span> <button class="btn sm" id="muReport" data-mreport="">Report something missing</button></div>
      <div id="muBody">${({ find: drawFind, sets: drawSets, history: drawHistory, added: drawAdded })[M.view]()}</div>`;
    if (keep && keep.startsWith('mu')) { const el = $(keep); el?.focus(); try { if (at != null) el.setSelectionRange(at, at); } catch { /* not a text box */ } }
  }
  const setPicker = () => `<label class="small muted row" style="gap:6px">Adding songs to <select id="muCur" style="width:auto;max-width:230px">${M.sets.length ? opts(M.sets.filter((s) => !s.done || s.id === M.cur).map((s) => [s.id, s.name]), M.cur, M.cur ? '' : 'Pick a set') : '<option value="">No set yet</option>'}</select></label><button class="btn sm" data-mnew>＋ New set</button>`;
  function drawFind() {
    const wk = [1, 2, 3, 4, 6, 8, 12];
    const top = `<div class="toolbar" style="margin-top:12px"><input id="muQ" placeholder="Search an artist…" value="${esc(M.f.q)}" style="max-width:230px" aria-label="Search an artist">
      <label class="small muted row" style="gap:6px">Playing from <input type="date" id="muFrom" value="${M.from}" min="${todayISO()}" style="width:auto"></label>
      <select id="muWeeks" style="width:auto" aria-label="How far ahead">${wk.map((w) => `<option value="${w}" ${w === M.weeks ? 'selected' : ''}>next ${plural(w, 'week')}</option>`).join('')}</select>
      <select id="muSort" style="width:auto" aria-label="Sort">${opts([['buzz', 'Buzz'], ['soon', 'Soonest show'], ['reach', 'Most followers'], ['name', 'A to Z']], M.f.sort)}</select></div>`;
    if (M.err) return top + `<div class="card err">The listings did not load: ${esc(M.err)} <button class="btn sm" data-mretry>Try again</button></div>`;
    if (!M.pool) return top + '<div class="card muted">Loading who’s playing…</div>';
    const fl = followed(), { rows, noSongs } = pickArtists(M.pool, M.f, fl);
    const count = (get) => { const m = new Map(); M.pool.forEach((a) => new Set(get(a)).forEach((x) => x && m.set(x, (m.get(x) || 0) + 1))); return [...m].sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0])).map(([k, n]) => [k, `${k} (${n})`]); };
    return top + `<div class="row" style="margin-bottom:10px"><select id="muGenre" style="width:auto;max-width:200px" aria-label="Genre">${opts(count((a) => a.genres), M.f.genre, 'Any genre')}</select>
      <select id="muVenue" style="width:auto;max-width:240px" aria-label="Venue">${opts(count((a) => a.shows.map((s) => s.v)), M.f.venue, 'Any venue')}</select>
      <label class="small row" style="gap:6px"><input type="checkbox" id="muSongs" ${M.f.songs ? 'checked' : ''}> With songs only</label><label class="small row" style="gap:6px"><input type="checkbox" id="muFollow" ${M.f.follow ? 'checked' : ''}> ★ Following</label><span style="flex:1"></span>${setPicker()}</div>
      <p class="small muted" id="muCount" style="margin:0 0 8px">${plural(rows.length, 'artist')} of ${M.pool.length} playing ${esc(fmtShort(M.from))} to ${esc(fmtShort(M.to))}.${M.f.songs && noSongs ? ` “With songs only” is hiding ${noSongs} with no songs we can read.` : ''}</p>
      <div class="list">${rows.slice(0, M.limit).map((a) => artistRow(a, fl)).join('') || `<div class="muted" style="padding:16px 6px">Nobody matches.${M.f.q ? ` Know they’re playing? <a data-madd="show" data-name="${esc(M.f.q)}">Add the show</a> or <a data-mreport="${esc(M.f.q)}">report it missing</a>.` : ''}</div>`}</div>
      ${rows.length > M.limit ? `<div class="row" style="justify-content:center;margin-top:12px"><button class="btn sm" data-mmore>Show more (${rows.length - M.limit} left)</button></div>` : ''}`;
  }
  function artistRow(a, fl) {
    const s = a.shows[0], more = a.shows.length - 1, on = fl.has(a.key), open = M.open.has(a.key);
    const chips = [a.buzz != null ? `<span class="pill pub" title="Buzz: plays, followers, RSVPs and catalogue, out of 100. Scored on ${a.cov}% of those.">${a.buzz}</span>` : '', a.mine ? '<span class="pill eng">added by you</span>' : '', a.titleOnly ? '<span class="pill hot" title="Their name is only in the event’s title. It could be a tribute night, so check the event.">⚠ check event</span>' : ''].join(' ');
    return `<div class="murow" data-mk="${esc(a.key)}"><div class="mumain"><div class="t">${esc(a.name)} ${chips}</div>
        <div class="s">${s ? `${safeUrl(s.u) ? `<a href="${esc(s.u)}" target="_blank" rel="noopener">` : ''}${esc(fmtD(s.d, { weekday: 'short', month: 'short', day: 'numeric' }))} · ${esc(s.v || 'Venue not listed')}${safeUrl(s.u) ? '</a>' : ''}${more ? ` · +${more} more` : ''}` : 'No show listed'}${a.genres.length ? ' · ' + esc(a.genres.slice(0, 3).join(', ')) : ''}${a.followers ? ` · ${nf(a.followers)} followers` : ''}${a.city ? ' · ' + esc(a.city) : ''}</div></div>
      <div class="muacts"><button class="btn sm ${on ? 'on' : ''}" data-mfollow="${esc(a.key)}" aria-pressed="${on}" aria-label="Follow ${esc(a.name)}">${on ? '★' : '☆'}</button>
        ${a.songs ? `<button class="btn sm" data-mopen="${esc(a.key)}" aria-expanded="${open}">${open ? '▾' : '▸'} ${plural(a.songs, 'song')}</button>` : `<span class="small dim2">${a.sc ? (a.scanned ? 'no songs' : 'songs not read yet') : 'no SoundCloud'}</span>`}</div>
      ${open ? `<div class="musongs">${a.shows.length > 1 ? `<div class="small muted" style="padding:4px 0">All shows: ${a.shows.map((x) => `${esc(fmtD(x.d, { month: 'short', day: 'numeric' }))} ${esc(x.v || '')}`).join(' · ')}</div>` : ''}${songRows(a)}</div>` : ''}</div>`;
  }
  function songRows(a) {
    const list = M.songs[a.sc]; if (!list) return '<div class="small muted">Loading songs…</div>'; if (list === 'err') return '<div class="small err">The songs did not load. Close and open it again.</div>';
    if (!list.length) return '<div class="small muted">Only long DJ sets on their page, no single songs.</div>';
    const full = M.all[a.key], show = full ? list : list.slice(0, 12);
    return show.map((x) => {
      const inSets = M.tracks.filter((t) => t.sc_track_id === String(x.id)), here = inSets.find((t) => t.set_id === M.cur), was = inSets.filter((t) => t !== here);
      return `<div class="musong"><button class="btn ghost sm" data-mplay="${esc(x.u)}" aria-label="Play ${esc(x.t)}">▶</button><div class="mumain"><div>${esc(x.t)}</div><div class="s small muted">${[x.at ? esc(fmtShort(x.at)) : '', x.p != null ? nf(x.p) + ' plays' : '', mins(x.ms)].filter(Boolean).join(' · ')}${was.length ? ` · <span class="muwarn">${was.map((t) => (t.passed ? 'passed in ' : 'in ') + esc(setName(t.set_id))).join(', ')}</span>` : ''}</div></div>
        ${here ? `<span class="small ${here.passed ? 'muted' : 'ok'}" style="margin:0">${here.passed ? 'Passed' : '✓ In set'}</span><button class="btn ghost sm" data-mundo="${here.id}">Undo</button>` : `<button class="btn sm" data-mpick="${esc(x.id)}" data-a="${esc(a.key)}">＋ Add</button><button class="btn ghost sm" data-mpass="${esc(x.id)}" data-a="${esc(a.key)}" title="Not for this set">Pass</button>`}</div>`;
    }).join('') + (list.length > show.length ? `<button class="btn ghost sm" data-mall="${esc(a.key)}">Show all ${list.length}</button>` : '');
  }
  function drawSets() {
    if (M.set && M.sets.some((s) => s.id === M.set)) {
      const s = M.sets.find((x) => x.id === M.set), tr = picks(s.id), ms = tr.reduce((t, x) => t + (x.duration_ms || 0), 0);
      return `<div class="card" style="margin-top:12px"><div class="row" style="margin-bottom:12px"><button class="btn ghost sm" data-msets>← All sets</button><span style="flex:1"></span><button class="btn sm" data-mexp>⬇ Export</button><button class="btn sm" data-mdone>${s.done ? 'Reopen' : '✓ Mark done'}</button><button class="btn danger sm" data-mdel>Delete</button></div>
        <div class="g2"><label class="f">Name<input id="mu_name" data-msave="name" maxlength="120" value="${esc(s.name)}"></label><label class="f">Date you’re playing it (optional)<input type="date" id="mu_date" data-msave="play_date" value="${s.play_date || ''}"></label></div>
        <label class="f">Notes<textarea id="mu_notes" data-msave="notes" rows="2" maxlength="4000" style="min-height:0">${esc(s.notes)}</textarea></label>
        <p class="small muted" style="margin-bottom:6px">${plural(tr.length, 'song')}${ms ? ' · ' + Math.round(ms / 6e4) + ' min' : ''}</p>
        ${tr.map((t, i) => `<div class="musong"><button class="btn ghost sm" data-mplay="${esc(t.permalink_url)}" aria-label="Play ${esc(t.title)}">▶</button><span class="small dim2">${i + 1}</span><div class="mumain"><div>${esc(t.title)}</div><div class="s small muted">${esc(t.artist_name)}${t.show_date ? ` · playing ${esc(fmtShort(t.show_date))}${t.show_venue ? ' at ' + esc(t.show_venue) : ''}` : ''}${t.duration_ms ? ' · ' + mins(t.duration_ms) : ''}</div></div>
          <button class="btn ghost sm" data-mmove="-1" data-id="${t.id}" ${i ? '' : 'disabled'} aria-label="Move up">↑</button><button class="btn ghost sm" data-mmove="1" data-id="${t.id}" ${i < tr.length - 1 ? '' : 'disabled'} aria-label="Move down">↓</button><button class="btn ghost sm" data-mundo="${t.id}" aria-label="Remove">✕</button></div>`).join('') || '<div class="muted">No songs yet. Go to Find music, open an artist and press ＋ Add.</div>'}</div>`;
    }
    return `<div class="row" style="margin:12px 0"><button class="btn pri sm" data-mnew>＋ New set</button></div><div class="list">${M.sets.map((s) => `<div class="murow" style="cursor:pointer" data-mset="${s.id}"><div class="mumain"><div class="t">${esc(s.name)} ${s.done ? '<span class="pill">done</span>' : ''}</div><div class="s">${plural(picks(s.id).length, 'song')}${s.play_date ? ' · ' + esc(fmtShort(s.play_date)) : ''}</div></div><span class="muted">›</span></div>`).join('') || '<div class="muted" style="padding:16px 6px">No sets yet. A set is your own list of songs for a gig, a mix or a radio show.</div>'}</div>`;
  }
  function drawHistory() {
    const q = nameKey(M.hq), rows = M.tracks.filter((t) => !q || fold([t.title, t.artist_name, setName(t.set_id)].join(' ')).includes(q)).sort((a, b) => b.created_at.localeCompare(a.created_at));
    return `<div class="toolbar" style="margin-top:12px"><input id="muHQ" placeholder="Search songs, artists, sets…" value="${esc(M.hq)}" style="max-width:280px" aria-label="Search history"></div>
      <p class="small muted" style="margin-bottom:8px">Every song you added or passed on, newest first. Deleting a set removes its songs from here.</p>
      <div class="list">${rows.slice(0, 300).map((t) => `<div class="musong"><button class="btn ghost sm" data-mplay="${esc(t.permalink_url)}" aria-label="Play ${esc(t.title)}">▶</button><div class="mumain"><div>${esc(t.title)}</div><div class="s small muted">${esc(t.artist_name)} · ${t.passed ? 'passed in' : 'added to'} ${esc(setName(t.set_id))} · ${esc(fmtShort(t.created_at.slice(0, 10)))}</div></div></div>`).join('') || '<div class="muted" style="padding:16px 6px">Nothing here yet.</div>'}</div>${rows.length > 300 ? `<p class="small muted">Showing the newest 300 of ${rows.length}. Search to narrow it.</p>` : ''}`;
  }
  const ST = { pending: ['eng', 'you see it, waiting for approval'], approved: ['pub', 'everyone sees it'], declined: ['hot', 'not added'] };
  function drawAdded() {
    return `<p class="small muted" style="margin:12px 0">You see what you add right away. Other DJs see it once Come With approves it. Songs show up after the next nightly update.</p><div class="list">${M.adds.slice().sort((a, b) => b.created_at.localeCompare(a.created_at)).map((a) => `<div class="murow"><div class="mumain"><div class="t">${esc(a.artists.join(', '))} <span class="pill ${ST[a.status][0]}">${ST[a.status][1]}</span></div><div class="s">${a.kind === 'show' ? `${esc(fmtShort(a.event_date))} · ${esc(a.venue_name)}` : 'Artist'}${a.decision_note ? ' · Come With: ' + esc(a.decision_note) : ''}</div></div>${a.status !== 'approved' ? `<button class="btn ghost sm" data-mrm="${a.id}">Remove</button>` : ''}</div>`).join('') || '<div class="muted" style="padding:16px 6px">You haven’t added anything yet.</div>'}</div>`;
  }

  // ---------------------------------------------------------------- actions
  const artist = (k) => M.pool?.find((a) => a.key === k);
  async function newSet() {
    const name = prompt('Name your set', 'New set'); if (!name?.trim()) return null;
    const { data, error } = await sb.from('dj_sets').insert({ name: name.trim().slice(0, 120) }).select().single(); if (error) { fail(error); return null; }
    M.sets.unshift(data); M.cur = data.id; return data;
  }
  async function choose(id, key, passed) {
    if (!M.cur && !await newSet()) return;
    const a = artist(key), x = M.songs[a.sc].find((s) => String(s.id) === id), sh = a.shows[0], set = M.cur;
    const { data, error } = await sb.from('dj_set_tracks').insert({ set_id: set, sc_track_id: id, title: x.t, artist_name: a.name, permalink_url: x.u, artwork_url: x.art, duration_ms: x.ms, show_date: sh?.d || null, show_venue: sh?.v || null, show_url: sh?.u || null,
      passed, sort: Math.max(0, ...M.tracks.filter((t) => t.set_id === set).map((t) => t.sort)) + 1 }).select().single();
    if (error) return fail(error.code === '23505' ? 'That song is already in this set' : error);
    M.tracks.push(data); draw();
  }
  function play(u) {
    if (!/^https:\/\/(www\.)?soundcloud\.com\//i.test(u || '')) return toast('No SoundCloud link for this song', true);
    $('muPlay').classList.remove('hidden'); $('muFrame').src = `https://w.soundcloud.com/player/?url=${encodeURIComponent(u)}&auto_play=true&color=%23a7e02e&show_comments=false`;
  }
  $('muStop').onclick = () => { $('muFrame').src = 'about:blank'; $('muPlay').classList.add('hidden'); };
  function openAdd(kind, name) {
    M.force = false; $('maMsg').textContent = ''; $('maGo').textContent = 'Add it';
    for (const id of ['ma_artists', 'ma_date', 'ma_venue', 'ma_title', 'ma_url', 'ma_sc', 'ma_note']) $(id).value = '';
    $('ma_artists').value = name || ''; $('ma_kind').value = kind || 'show'; $('ma_date').min = todayISO(); kindBox(); $('maModal').classList.remove('hidden'); setTimeout(() => $('ma_artists').focus(), 50);
  }
  const kindBox = () => $('maShow').classList.toggle('hidden', $('ma_kind').value !== 'show');
  $('ma_kind').onchange = () => { M.force = false; $('maGo').textContent = 'Add it'; kindBox(); };
  $('maModal').addEventListener('input', () => { if (M.force) { M.force = false; $('maGo').textContent = 'Add it'; $('maMsg').textContent = ''; } });
  $('maGo').onclick = async () => {
    const v = (id) => $(id).value.trim(), kind = $('ma_kind').value;
    $('maGo').disabled = true;
    const { data, error } = await sb.rpc('dj_add_listing', { p: { kind, artists: v('ma_artists').split('\n').map((x) => x.trim()).filter(Boolean), event_date: v('ma_date'), venue_name: v('ma_venue'), title: v('ma_title'), url: v('ma_url'), soundcloud: v('ma_sc'), note: v('ma_note'), force: M.force } });
    $('maGo').disabled = false; $('maMsg').className = 'err';
    if (error) { $('maMsg').textContent = error.message; return; }
    if (data.duplicate) { M.force = true; $('maMsg').textContent = `Already listed: ${data.duplicate}. If yours is different, press “Add it anyway”.`; $('maGo').textContent = 'Add it anyway'; return; }
    $('maModal').classList.add('hidden'); toast('Added. You see it now, everyone else once Come With approves it');
    await loadMine().catch(fail); loadPool();
  };

  root.addEventListener('click', async (e) => {
    const b = e.target.closest('[data-mview],[data-madd],[data-mreport],[data-mretry],[data-mnew],[data-mmore],[data-mfollow],[data-mopen],[data-mall],[data-mplay],[data-mpick],[data-mpass],[data-mundo],[data-mset],[data-msets],[data-mexp],[data-mdone],[data-mdel],[data-mmove],[data-mrm]'); if (!b) return;
    const d = b.dataset;
    if (d.mview) { M.view = d.mview; M.set = null; return draw(); }
    if ('madd' in d) return openAdd(d.madd, d.name);
    if ('mreport' in d) return report(d.mreport ? `Missing from the listings: ${d.mreport}\n` : '');
    if ('mretry' in d) return loadPool();
    if ('mnew' in d) { const s = await newSet(); if (s && M.view === 'sets') M.set = s.id; return draw(); }
    if ('mmore' in d) { M.limit += 60; return draw(); }
    if ('mplay' in d) return play(d.mplay);
    if (d.mall) { M.all[d.mall] = true; return draw(); }
    if (d.mset) { M.set = d.mset; return draw(); }
    if ('msets' in d) { M.set = null; return draw(); }
    if ('mexp' in d) return exportSet(M.sets.find((s) => s.id === M.set), picks(M.set));
    if (d.mopen) {
      const a = artist(d.mopen); if (M.open.delete(a.key)) return draw();
      M.open.add(a.key); if (M.songs[a.sc] === 'err') delete M.songs[a.sc]; draw();
      if (!M.songs[a.sc]) { const { data, error } = await sb.rpc('dj_music_songs', { p_keys: [a.sc] }); M.songs[a.sc] = error ? 'err' : (data[a.sc] || []).sort((x, y) => (y.at || '').localeCompare(x.at || '')); draw(); }
      return;
    }
    if (b.disabled) return; b.disabled = true;   // one press, one write
    try {
      if (d.mpick || d.mpass) return await choose(d.mpick || d.mpass, d.a, !!d.mpass);
      if (d.mfollow) {
        const w = M.watch.find((x) => nameKey(x.name) === d.mfollow);
        const { data, error } = w ? await sb.from('dj_watch').delete().eq('id', w.id) : await sb.from('dj_watch').insert({ name: artist(d.mfollow).name }).select().single();
        if (error) return fail(error); if (w) M.watch = M.watch.filter((x) => x !== w); else M.watch.push(data); return draw();
      }
      if (d.mundo) { const { error } = await sb.from('dj_set_tracks').delete().eq('id', d.mundo); if (error) return fail(error); M.tracks = M.tracks.filter((t) => t.id !== d.mundo); return draw(); }
      if (d.mmove) {
        const l = picks(M.set), i = l.findIndex((t) => t.id === d.id), j = i + Number(d.mmove); if (!l[j]) return; [l[i], l[j]] = [l[j], l[i]];
        const ch = l.map((t, n) => [t, n + 1]).filter(([t, n]) => t.sort !== n);
        const res = await Promise.all(ch.map(([t, n]) => sb.from('dj_set_tracks').update({ sort: n }).eq('id', t.id))); const bad = res.find((r) => r.error);
        if (bad) { fail(bad.error); await loadMine(); } else ch.forEach(([t, n]) => { t.sort = n; }); return draw();
      }
      const s = M.sets.find((x) => x.id === M.set);
      if ('mdone' in d) { const { error } = await sb.from('dj_sets').update({ done: !s.done }).eq('id', s.id); if (error) return fail(error); s.done = !s.done; if (s.done && M.cur === s.id) M.cur = M.sets.find((x) => !x.done)?.id || null; return draw(); }
      if ('mdel' in d) { if (!confirm(`Delete “${s.name}” and its songs? This can’t be undone.`)) return; const { error } = await sb.from('dj_sets').delete().eq('id', s.id); if (error) return fail(error); M.set = null; await loadMine(); return draw(); }
      if (d.mrm) { const { error } = await sb.rpc('dj_remove_listing', { p_id: d.mrm }); if (error) return fail(error); await loadMine(); return loadPool(); }
    } catch (err) { fail(err); } finally { if (b.isConnected) b.disabled = false; }
  });
  let tm; root.addEventListener('input', (e) => { const id = e.target.id; if (id !== 'muQ' && id !== 'muHQ') return; clearTimeout(tm); tm = setTimeout(() => { if (id === 'muQ') { M.f.q = $('muQ').value; M.limit = 40; } else M.hq = $('muHQ').value; draw(); }, 200); });
  root.addEventListener('change', async (e) => {
    const t = e.target, v = t.value;
    if (t.dataset.msave) {
      const s = M.sets.find((x) => x.id === M.set), k = t.dataset.msave, val = v.trim() || null; if (k === 'name' && !val) { t.value = s.name; return; }
      const { error } = await sb.from('dj_sets').update({ [k]: val }).eq('id', s.id); if (error) return fail(error); s[k] = val; return toast('Saved');
    }
    if (t.id === 'muFrom') { M.from = v && v >= todayISO() ? v : todayISO(); M.f.genre = M.f.venue = ''; return loadPool(); }
    if (t.id === 'muWeeks') { M.weeks = Number(v); M.f.genre = M.f.venue = ''; return loadPool(); }
    if (t.id === 'muCur') { M.cur = v || null; return draw(); }
    const f = { muSort: 'sort', muGenre: 'genre', muVenue: 'venue', muSongs: 'songs', muFollow: 'follow' }[t.id];
    if (f) { M.f[f] = t.type === 'checkbox' ? t.checked : v; M.limit = 40; draw(); }
  });
  M.everything = async () => { if (!M.uid) M.uid = (await sb.auth.getSession()).data.session?.user.id; await loadMine(); return M.sets.flatMap((s) => M.tracks.filter((t) => t.set_id === s.id).sort((a, b) => a.sort - b.sort)); };
  M.setName = setName;
  return M;
}
