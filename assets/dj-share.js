// assets/dj-share.js - getting things OUT of the DJ booking tool (bookings.html): an email opened in the artist's OWN
// mail app, and export files (CSV cells, calendar .ics, contact cards .vcf). Pure functions, tested in
// scripts/test_dj_bookings.mjs. Nothing here sends anything: the artist presses Send in their own mailbox.

// ---- email. dj_settings.email_app holds one of these codes (CHECK in migration 319 - add one in both).
export const MAIL_APPS = [
  ['gmail', 'Gmail', 'Gmail or a work address run by Google'],
  ['outlook', 'Outlook.com', 'Outlook, Hotmail or Live'],
  ['office365', 'Outlook for work', 'Microsoft 365, through your job or school'],
  ['yahoo', 'Yahoo Mail', ''],
  ['device', 'Mail app', 'Apple Mail, iCloud, Outlook or whatever opens email on this device'],
];
export const mailLabel = (k) => (MAIL_APPS.find((a) => a[0] === k) || MAIL_APPS[4])[1];
// A suggestion from the address they sign in with. '' = no idea, so ask.
export function guessMailApp(email) {
  const d = String(email || '').toLowerCase().split('@')[1] || '';
  if (d === 'gmail.com' || d === 'googlemail.com') return 'gmail';
  if (/^(outlook|hotmail|live|msn)\./.test(d)) return 'outlook';
  if (/^(yahoo|ymail|rocketmail)\./.test(d)) return 'yahoo';
  if (/^(icloud|me|mac)\.com$/.test(d)) return 'device';
  return '';
}
// The link that opens a new, filled-in message. On a phone it is always mailto:, which opens the phone's own default
// mail app; the web versions of Gmail and Outlook are poor there. encodeURIComponent throughout: a "+" for a space
// shows up as a plus sign in some of these.
export function mailUrl(app, { to, cc, subject, body } = {}, { from, phone } = {}) {
  const list = (v) => (Array.isArray(v) ? v : String(v || '').split(/[,;\s]+/)).map((x) => String(x).trim()).filter(Boolean).join(',');
  const q = (o) => Object.entries(o).filter(([, v]) => v).map(([k, v]) => `${k}=${encodeURIComponent(v)}`).join('&');
  const T = list(to), C = list(cc), s = String(subject || ''), b = String(body || '');
  if (!phone) {
    if (app === 'gmail') return 'https://mail.google.com/mail/?' + q({ authuser: from, view: 'cm', fs: '1', tf: 'cm', to: T, cc: C, su: s, body: b });
    if (app === 'outlook') return 'https://outlook.live.com/mail/0/deeplink/compose?' + q({ to: T, cc: C, subject: s, body: b });
    if (app === 'office365') return 'https://outlook.office.com/mail/deeplink/compose?' + q({ to: T, cc: C, subject: s, body: b });
    if (app === 'yahoo') return 'https://compose.mail.yahoo.com/?' + q({ to: T, cc: C, subject: s, body: b });
  }
  const rest = q({ cc: C, subject: s, body: b.replace(/\r?\n/g, '\r\n') });
  return 'mailto:' + T.split(',').map((x) => encodeURIComponent(x).replace(/%40/g, '@')).join(',') + (rest ? '?' + rest : '');
}
export const isWebMail = (app, phone) => !phone && ['gmail', 'outlook', 'office365', 'yahoo'].includes(app);

// ---- CSV. Text from a public "Book me" form ends up in these files, and a spreadsheet RUNS a cell that starts like a
// formula. Those get a leading apostrophe; an @handle, a +1 phone number and a plain negative number are left alone.
export function csvCell(v) {
  let s = v == null ? '' : String(v);
  if (typeof v !== 'number' && (/^[=\t\r]/.test(s) || (/^[+\-@].*[(|!]/s.test(s) && !/^\+?[\d\s().-]+$/.test(s)))) s = "'" + s;
  return /[",\r\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
}
export const csvText = (head, rows) => '\ufeff' + [head, ...rows].map((r) => r.map(csvCell).join(',')).join('\r\n');

// ---- calendar + contact cards
const T = (s) => String(s ?? '').replace(/\\/g, '\\\\').replace(/;/g, '\\;').replace(/,/g, '\\,').replace(/\r?\n/g, '\\n');
// Lines fold at 75 BYTES, never through the middle of a character.
function fold(line) {
  const enc = new TextEncoder(), out = []; let cur = '', n = 0;
  for (const ch of line) { const w = enc.encode(ch).length; if (n + w > 74) { out.push(cur); cur = ' '; n = 1; } cur += ch; n += w; }
  out.push(cur); return out.join('\r\n');
}
const ymd = (d) => d.replace(/-/g, '');
const nextDay = (d) => { const t = new Date(d + 'T00:00:00Z'); t.setUTCDate(t.getUTCDate() + 1); return t.toISOString().slice(0, 10); };
// Same privacy rule and same UID as the calendar feed (dj-calendar): status, event, venue, times, contact NAME. Never
// fees, emails, phones or notes. Declined, cancelled and undated bookings are left out, as in the feed.
export const inIcs = (b) => !!b.event_date && ['inquiry', 'hold', 'confirmed', 'played'].includes(b.status);
export function icsText(bookings, { name = 'Bookings', now = new Date() } = {}) {
  const stamp = now.toISOString().replace(/[-:]/g, '').replace(/\.\d+/, ''), hm = (t) => t.slice(0, 5).replace(':', '') + '00';
  const out = ['BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//Come With//Artist bookings//EN', 'CALSCALE:GREGORIAN', 'METHOD:PUBLISH', `X-WR-CALNAME:${T(name)}`];
  for (const b of bookings.filter(inIcs)) {
    const pre = { inquiry: '[Inquiry] ', hold: '[Hold] ' }[b.status] || '', [st, en] = b.set_start ? [b.set_start, b.set_end] : [b.show_start, b.show_end];
    out.push('BEGIN:VEVENT', `UID:${b.id}@bookings.comewith.org`, `DTSTAMP:${stamp}`);
    if (st) out.push(`DTSTART:${ymd(b.event_date)}T${hm(st)}`, en ? `DTEND:${ymd(en <= st ? nextDay(b.event_date) : b.event_date)}T${hm(en)}` : 'DURATION:PT2H');
    else out.push(`DTSTART;VALUE=DATE:${ymd(b.event_date)}`, `DTEND;VALUE=DATE:${ymd(nextDay(b.event_date))}`);
    out.push(`SUMMARY:${T(pre + (b.event_name || b.venue_name || 'Booking') + (b.event_name && b.venue_name ? ' @ ' + b.venue_name : ''))}`);
    const loc = [b.venue_name, b.city].filter(Boolean).join(', '), who = [b.promoter_name, b.promoter_company].filter(Boolean).join(', ');
    if (loc) out.push(`LOCATION:${T(loc)}`);
    if (who) out.push(`DESCRIPTION:${T('Contact: ' + who)}`);
    out.push(`STATUS:${pre ? 'TENTATIVE' : 'CONFIRMED'}`, 'END:VEVENT');
  }
  out.push('END:VCALENDAR');
  return out.map(fold).join('\r\n') + '\r\n';
}
// vCard 3.0: what iPhone, Android, Google and Outlook contacts all read. Private notes stay out: a card gets passed on.
export function vcfText(contacts) {
  return contacts.map((c) => {
    const nm = String(c.display_name || '').trim(), person = c.kind === 'person', cut = nm.lastIndexOf(' ');
    const ig = String(c.instagram || '').trim(), web = String(c.website || '').trim();
    return ['BEGIN:VCARD', 'VERSION:3.0', person ? `N:${cut > 0 ? T(nm.slice(cut + 1)) + ';' + T(nm.slice(0, cut)) : ';' + T(nm)};;;` : `N:${T(nm)};;;;`, `FN:${T(nm)}`,
      person ? (c.company ? `ORG:${T(c.company)}` : '') : `ORG:${T(nm)}`, person ? '' : 'X-ABShowAs:COMPANY',
      c.email ? `EMAIL;TYPE=INTERNET:${T(c.email)}` : '', c.phone ? `TEL:${T(c.phone)}` : '',
      c.address || c.city ? `ADR:;;${T(c.address || '')};${c.address ? '' : T(c.city)};;;` : '',
      web ? `URL:${T(/^https?:/i.test(web) ? web : 'https://' + web)}` : '', ig ? `URL:${T(/^https?:/i.test(ig) ? ig : 'https://instagram.com/' + ig.replace(/^@/, ''))}` : '',
      'END:VCARD'].filter(Boolean).map(fold).join('\r\n');
  }).join('\r\n') + '\r\n';
}
