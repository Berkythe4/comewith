// What a rig needs, from the gear on it. Rules are Keith's (2026-12-23). The assign picker is the
// only reader; the tags (used_with / part / pieces) live on equipment_inventory (300).
// Tests: node scripts/test_gear_needs.mjs
export const GEAR_GROUPS = { cdj: 'CDJs', mixer: 'Mixers', speaker: 'Speakers', interface: 'Audio interface' };
export const GEAR_PARTS = {
  device: 'Units', power: 'Power cables', rca: 'RCA cables', ethernet: 'Ethernet', switch: 'Ethernet splitter',
  digital: 'Digital coaxial', xlr: 'XLR', rca_xlr: 'RCA to XLR', ts: '1/4 inch', usb: 'USB', strip: 'Power strips',
  case: 'Cases', stand: 'Stands', wireless: 'Wireless link', headphones: 'Headphones', other: 'Other', listing: 'Rental listing',
};
const has = (i, g) => (i.used_with || []).includes(g);
const pieces = (i) => Number(i.pieces) || 1;
const count = (items, test) => items.filter(test).reduce((n, i) => n + pieces(i), 0);

/** What plugs into the back of a speaker (equipment_inventory.signal_in, 301). */
export const SIGNAL_IN = { xlr: 'XLR, one each', xlr_stereo: 'XLR, a single one takes both left and right', ts: '1/4 inch' };

/** hookup: how sound reaches the speakers - 'mixer' (XLR), 'interface' or 'rca' (both need RCA to XLR). */
export function gearNeeds(items, hookup = 'mixer') {
  const dev = (g) => count(items, i => i.part === 'device' && has(i, g));
  const cdj = dev('cdj'), mixer = dev('mixer'), spk = dev('speaker'), iface = dev('interface');
  const spkIn = (...v) => count(items, i => i.part === 'device' && has(i, 'speaker') && v.includes(i.signal_in || 'xlr'));
  const ts = spkIn('ts'), stereo = spkIn('xlr_stereo'), xlrSpk = stereo + spkIn('xlr');
  const out = [];
  // `of` = the kind of gear the need belongs to, so the picker can show one kind at a time.
  let of = 'cdj';
  const need = (label, n, part, group, optional = false) => {
    if (n < 1) return;
    const match = (i) => i.part === part && (!group || has(i, group));
    out.push({ label, need: n, have: count(items, match), match, optional, of });
  };
  need('CDJ power cable', cdj, 'power', 'cdj');
  need('CDJ RCA-RCA', cdj, 'rca', 'cdj');
  need('Ethernet, one per CDJ', cdj, 'ethernet', 'cdj');
  need('Ethernet splitter (links the CDJs)', cdj >= 2 ? 1 : 0, 'switch', 'cdj');
  need('CDJ case', cdj, 'case', 'cdj');
  of = 'mixer';
  need('Mixer power cable', mixer, 'power', 'mixer');
  need('Mixer case', mixer, 'case', 'mixer');
  need('Headphones', mixer ? 1 : 0, 'headphones', null, true);
  of = 'speaker';
  need('Speaker power cable', spk, 'power', 'speaker');
  need(stereo === 1 && xlrSpk === 1 ? 'XLR (left + right into one speaker)' : 'XLR for the speakers', stereo ? Math.max(2, xlrSpk) : xlrSpk, 'xlr', 'speaker');
  need('1/4 inch cable (KRK monitor)', ts, 'ts', 'speaker');
  need('Speaker stand', spk, 'stand', 'speaker', true);
  if (xlrSpk && hookup !== 'mixer') need('RCA to XLR (left + right)', 2, 'rca_xlr', 'speaker');
  if (hookup === 'interface' && xlrSpk) need('Audio interface', 1, 'device', 'interface');
  of = 'interface';
  need('USB for the interface', iface, 'usb', 'interface');
  of = 'all';
  need('Power strip', cdj + mixer + spk ? 1 : 0, 'strip', null);
  return out;
}

/** The needs to show while looking at one kind of gear ('' = everything). The power strip is everyone's. */
export const needsFor = (needs, group) => needs.filter(n => !group || n.of === group || n.of === 'all');

/** Ids to add so nothing required is short, within `group` if given. Takes only gear in hand; never touches optional lines. */
export function fillNeeds(items, pool, hookup, group = '') {
  const chosen = [...items], ids = new Set(items.map(i => i.id)), added = [];
  // Adding a device can create a need (the audio interface wants USB), so go again until a pass adds nothing.
  for (let before = -1; before !== added.length;) {
    before = added.length;
    for (const n of needsFor(gearNeeds(chosen, hookup), group)) {
      if (n.optional) continue;
      let short = n.need - n.have;
      // Made for exactly this job first, then matched sets ("XLR 25 ft x2"), then tag order.
      const free = pool.filter(i => i.status === 'available' && !ids.has(i.id) && n.match(i))
        .sort((x, y) => (x.used_with.length - y.used_with.length) || (pieces(y) - pieces(x)) || String(x.serial_number || '').localeCompare(String(y.serial_number || '')));
      for (const i of free) {
        if (short < 1) break;
        ids.add(i.id); added.push(i.id); chosen.push(i); short -= pieces(i);
      }
    }
  }
  return added;
}

/** "cdj", "CDJs", "speakers", "mixer power", "W035" all work: every word must match something. */
export function gearSearch(item, text) {
  const hay = [item.name, item.category, item.brand, item.model, item.serial_number, GEAR_PARTS[item.part],
    ...(item.used_with || []), ...(item.used_with || []).map(g => GEAR_GROUPS[g])].filter(Boolean).join(' ').toLowerCase();
  return String(text || '').toLowerCase().split(/\s+/).filter(Boolean)
    .every(w => hay.includes(w) || (w.length > 3 && w.endsWith('s') && hay.includes(w.slice(0, -1))));
}
