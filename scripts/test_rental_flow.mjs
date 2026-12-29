// The equipment rental flow end to end, on a throwaway Postgres (PGlite) and a phone-size browser. Touches nothing real.
//
//   node scripts/test_rental_flow.mjs [--shots <dir>]     (run it beside test_rental_money.mjs; the setup is rental_test_kit.mjs)
//
// Needs @electric-sql/pglite and playwright-core (looked up in the repo, then in RENTAL_TEST_DEPS), and Microsoft Edge.
import fs from 'node:fs';
import path from 'node:path';
import { execFileSync } from 'node:child_process';
import { as, call as run, D, db, errs, finish, fits, is, JANELLE, M, mail, open, openDash, OWNER, PHONE, q, R, ROOT, rpc, shot, shots, STAFF, throws, URL0 } from './rental_test_kit.mjs';
let mails = [], mailDown = false;
const call = (b, s) => { mail.down = mailDown; return run(b, s); };
const SIGNER = 'Keith Berkman, Member, Come With LLC';
const ME = 'renter@example.test';
const base = { name: 'Sam Renter', email: ME, items: ['cdj_pair'], pickup: '2030-06-07T18:00', return: '2030-06-09T18:00' };

// ------------------------------------------------------------------ 1. rules
const show = (ref, f) => execFileSync('git', ['-C', ROOT, 'show', `${ref}:${f}`], { encoding: 'utf8', maxBuffer: 5e7 });
{
  const old = show('51d92b1', 'rental-agreement.html');
  const text = (h) => h.replace(/<input[^>]*>/g, '{X}').replace(/<[^>]+>/g, '').replace(/&amp;/g, '&').replace(/\s+/g, ' ').trim();
  const pub = [...old.matchAll(/clause-num">([\s\S]*?)<\/div>\s*<div class="clause-text">([\s\S]*?)<\/div>/g)].map((m) => text(m[2]));
  is('clauses 1, 3, 4, 5 are the published ones, word for word', pub.length === 5 && [0, 2, 3, 4].every((i) => pub[i] === D.TERMS[i][1]));
  is('clause 2 changed only where Keith changed it', pub[1].replace('a late fee of ${X} per day.', 'a late fee of half the daily rental rate for each day late (${X} per day for this rental).') === D.TERMS[1][1].replace('${LATE_FEE}', '${X}'), pub[1]);
  is('clause 6: takes effect when Come With countersigns', D.TERMS.length === 6 && /takes effect when Come With countersigns it\. If a delivery fee or damage deposit applies/.test(D.TERMS[5][1]));
  is('the consent line is the published one', text(old).includes(D.CONSENT));
  const list = fs.readFileSync(path.join(ROOT, 'equipment-list.html'), 'utf8').replace(/<style[\s\S]*?<\/style>/, '').replace(/<[^>]+>/g, '\n').replace(/\n\s*/g, '\n');
  const cat = Object.fromEntries((await rpc('rental_catalog')).map((c) => [c.key, Number(c.rate)]));
  const on = (label) => Number(new RegExp(label.replace(/[()+]/g, '\\$&') + '[\\s\\S]*?\\$(\\d+)').exec(list)?.[1]);
  const names = { cdj_pair: '\nPioneer CDJ-3000\n', cdj_single: 'CDJ-3000 Single', cdj_trio: 'CDJ-3000 Trio', djm_v10: 'Pioneer DJM-V10-LF', ddj_flx4: 'Pioneer DDJ-FLX4', sl1200: 'Technics SL-1200M7B',
    wave8_pair: '\nAlphaTheta Wave 8\n', wave8_single: 'Wave 8 Single', thump118s: 'Mackie Thump118S 18"', krk5: 'KRK Rokit 5', jackery: 'Jackery Explorer 300 + Solar', headphones: 'DJ Headphones', osmo_pocket3: 'DJI Osmo Pocket 3', audio_interface: 'Focusrite Audio Interface' };
  const off = Object.entries(names).filter(([k, l]) => on(l) !== cat[k]).map(([k, l]) => `${k}: list ${on(l)}, db ${cat[k]}`);
  for (const k in cat) if (!(cat[k] > 0)) off.push(k);
  is('all 14 database prices equal equipment-list.html', Object.keys(cat).length === 14 && !off.length, off);
  is('days by date: Fri-Sun = 2, same day = 1, times never add one', M.daysOf('2030-06-07T18:00', '2030-06-09T18:00') === 2 && M.daysOf('2030-06-07T09:00', '2030-06-09T23:00') === 2 && M.daysOf('2030-06-07T10:00', '2030-06-07T19:00') === 1 && M.daysOf('2030-06-07T23:00', '2030-06-08T01:00') === 1 && M.daysOf('2030-11-02T18:00', '2030-11-04T18:00') === 2);
  is('late days by date', R.lateDays('2030-06-09', '2030-06-09') === 0 && R.lateDays('2030-06-09', '2030-06-11') === 2);
  is('Brooklyn time converts in both seasons', M.nyToUtc('2030-01-08T18:00') === '2030-01-08T23:00:00.000Z' && M.nyToUtc('2030-07-08T18:00') === '2030-07-08T22:00:00.000Z');
  const T = { rate: 8.875, delivery: true, exempt: false }, P = (sub, del, disc, tax) => R.price([{ rate: sub }], 1, del, disc, tax);
  is('tax: after discount, with delivery, to the cent', P(384, 50, 34, T).tax === 35.5 && P(384, 50, 34, T).total === 435.5 && P(384, 50, 34, { ...T, delivery: false }).tax === 31.06 && P(384, 50, 34, { ...T, delivery: false }).taxable === 350);
  is('tax: half a cent rounds up, exempt and off are zero', P(4, 0, 0, { ...T, rate: 0.125 }).tax === 0.01 && P(384, 0, 0, { ...T, exempt: true }).total === 384 && P(384, 0, 0, null).total === 384);
}

// ------------------------------------------------------------------ 2. pricing and double-booking
let r = await call({ action: 'quote', ...base, items: ['cdj_pair', 'cdj_single'], delivery_fee: 40, deposit: 200 }, STAFF);
is('pair + single is charged as all three: $550 x 2 + $40; late fee is half', r.body.money?.total === 1140 && r.body.money.late_fee === 275, r.body);
is('a price or total sent by a browser is ignored', (await call({ action: 'quote', ...base, total: 1, rate: 1, lines: [{ key: 'cdj_pair', rate: 1 }] }, STAFF)).body.money.total === 792);
is('staff actions refuse a stranger', (await Promise.all(['quote', 'send', 'countersign', 'returned', 'resend_copy'].map((action) => call({ action, ...base, id: OWNER })))).every((x) => x.status === 401));
r = await call({ action: 'send', ...base, name: 'A', email: 'a@example.test', items: ['cdj_pair'] , name: 'First Renter' }, STAFF);
const first = r.body; is('send works and holds the pair', r.status === 200 && /sign\.html\?rental=[0-9a-f]{48}$/.test(first.link), r.body);
r = await call({ action: 'send', ...base, email: 'b@example.test' }, STAFF);
is('second pair on overlapping dates is refused, naming who has it', r.status === 409 && /1 of 3 free/.test(r.body.error) && /First Renter/.test(r.body.error), r.body);
is('refused send leaves nothing behind', (await q(`select 1 from agreements where customer_email = 'b@example.test'`)).length === 0 && (await q(`select 1 from actors where email = 'b@example.test'`)).length === 0);
is('all three refused while a pair is out', (await call({ action: 'send', ...base, items: ['cdj_trio'] }, STAFF)).status === 409);
r = await call({ action: 'send', ...base, items: ['cdj_single'], email: 'c@example.test' }, STAFF);
is('the third unit can still go', r.status === 200, r.body); const single = r.body;
is('a fourth unit cannot', (await call({ action: 'send', ...base, items: ['cdj_single'] }, STAFF)).status === 409);
is('other gear is unaffected', (await call({ action: 'quote', ...base, items: ['wave8_pair'] }, STAFF)).body.conflicts.length === 0);
r = await call({ action: 'quote', ...base, items: ['cdj_trio'], pickup: '2030-06-09T18:00', return: '2030-06-10T18:00' }, STAFF);
is('pickup the minute the last rental ends is fine', r.body.conflicts?.length === 0, r.body);
r = await call({ action: 'quote', ...base, items: ['cdj_single', 'djm_v10'], pickup: '2030-12-31T10:00', return: '2031-01-01T10:00' }, STAFF);
is('gear on our own event counts (NYE)', r.body.conflicts?.length === 2 && r.body.conflicts[0].with[0] === 'NYE show', r.body.conflicts);
const two = await Promise.all([1, 2].map((i) => call({ action: 'send', ...base, name: 'Race ' + i, email: `race${i}@example.test`, items: ['cdj_pair'], pickup: '2030-08-01T10:00', return: '2030-08-02T10:00' }, STAFF)));
is('two sends for the last pair: one wins', two.map((x) => x.status).sort().join() === '200,409');
await db.query(`insert into events (name,event_date,status) values ('Summer', '2030-06-08', 'planning')`);
const assign = (sn, ev) => throws(() => db.query(`insert into equipment_usage (equipment_id,event_id) select e.id, v.id from equipment_inventory e, events v where e.serial_number=$1 and v.name=$2`, [sn, ev]));
is('rented gear cannot be assigned to our event', /rented out/.test(await assign('D006', 'Summer')));
is('free gear still can', (await assign('S007', 'Summer')) === '');
await db.query(`update agreements set status='cancelled' where id = $1`, [first.id]);
is('cancelling frees the gear', (await call({ action: 'quote', ...base }, STAFF)).body.conflicts.length === 0);
is('a cancelled form no longer opens', (await call({ action: 'view', token: first.link.slice(-48) })).status === 404);
await db.query(`update agreements set hold_until = now() - interval '1 minute' where id = $1`, [single.id]); await db.query(`update agreement_links set expires_at = now() - interval '1 minute' where agreement_id = $1`, [single.id]);
is('an expired form stops holding gear and cannot be signed', (await call({ action: 'quote', ...base, items: ['cdj_trio'] }, STAFF)).body.conflicts.length === 0
  && (await call({ action: 'sign', token: single.link.slice(-48), rev: 1, name: 'Late', phone: '7185550100', payment: 'Cash' })).status === 410);

// ------------------------------------------------------------------ 3. who can read or forge what
for (const t of ['agreements', 'agreement_links', 'rental_items', 'rental_settings', 'rental_tax_exemptions', 'rental_tax_log']) is(`anon cannot read ${t}`, /permission denied/.test(await throws(() => as('anon', null, `select * from ${t}`))));
for (const f of [`rental_get(null, 'x')`, `rental_send('{}')`, `rental_sign('x',1,'x','x','x','x','x')`, 'rental_catalog()', 'rental_busy()', 'rental_config()', `rental_submit('{}')`, `rental_is_exempt('x')`, `rental_free(now(), now())`, `rental_paid(null, null, null, null, null)`])
  for (const role of ['anon', 'authenticated']) is(`${role} cannot call ${f.split('(')[0]}`, /permission denied/.test(await throws(() => as(role, OWNER, `select ${f}`))));
is('staff cannot forge a signature over REST', /cannot be edited/.test(await throws(() => as('authenticated', JANELLE, `update agreements set client_signed_at = now(), client_signature_url='x' where id='${single.id}'`))));
is('staff cannot change the price of a form that is out', /Edit \/ resend/.test(await throws(() => as('authenticated', JANELLE, `update agreements set total_amount = 1 where id='${single.id}'`))));
const jan = await as('authenticated', JANELLE, `update rental_settings set pickup_location = 'x' returning id`);
is('only a master admin can edit settings or mark someone exempt', jan.length === 0 && /row-level security/.test(await throws(() => as('authenticated', JANELLE, `insert into rental_tax_exemptions (email,name,certificate_path) values ('a@b.co','a','p')`))));
is('nobody can write the tax log by hand', /permission denied/.test(await throws(() => as('authenticated', OWNER, `insert into rental_tax_log values (gen_random_uuid(), now(), 1, 1, 1, 1, false)`))));
is('nobody can sign a rental without its terms (old mark-signed path)', /without its terms/.test(await throws(() => db.query(`update agreements set client_signed_at = now(), status='signed' where id = $1`, [single.id]))));
is('guessing a token gets nothing', (await call({ action: 'view', token: 'a'.repeat(48) })).status === 404 && (await call({ action: 'view', token: "' or 1=1" })).status === 404);

// ------------------------------------------------------------------ 4. the pages
const phone = await open(PHONE, null);

const setCfg = (s, a = []) => db.query(`update rental_settings set ${s}`, a);
const tot = () => phone.innerText('#barTot'), bar = () => phone.innerText('#barTxt');
const pdfText = (m) => [...Buffer.from(m.attachments[0].content, 'base64').toString('latin1').matchAll(/\(((?:\\.|[^\\)])*)\) Tj/g)].map((x) => x[1].replace(/\\(.)/g, '$1')).join(' ');
const alerts = []; phone.on('dialog', (x) => { alerts.push(x.message()); x.accept(); });
const settle = () => phone.waitForLoadState('networkidle');
const qty = (g, n) => phone.tap(`[data-q="${g}"][data-n="${n}"]`), flip = (g) => phone.tap(`[data-g="${g}"]`);
await phone.addInitScript(() => { window.__taps = 0; addEventListener('click', (e) => { if (e.isTrusted) window.__taps++; }, true); });

await phone.goto(URL0 + '/equipment-list.html');
is('the list says plus sales tax if applicable', /plus sales tax if applicable/.test(await phone.innerText('body')));
await Promise.all([phone.waitForURL(/rental-agreement/), phone.tap('a.cta')]); await phone.waitForSelector('[data-q="cdj"]');
is('form shows 11 kinds of gear, fits a phone, 16px inputs', (await phone.locator('#gear > *').count()) === 11 && await fits(phone) && (await phone.evaluate(() => parseFloat(getComputedStyle(document.querySelector('#nm')).fontSize))) >= 16);
let t2 = ''; const seen = [];
for (const [tap, want] of [[() => qty('cdj', 1), '$198'], [() => qty('cdj', 2), '$396'], [() => qty('cdj', 3), '$550'], [() => flip('jackery'), '$610'], [() => qty('wave8', 1), '$682'], [() => qty('wave8', 2), '$742'], [() => flip('jackery'), '$682'], [() => qty('cdj', 0), '$132']]) { await tap(); seen.push([await tot(), want]); }
is('the pinned total updates on every tap, bundle price included', seen.every(([a, b]) => a === b), seen);
is('tax off: "plus sales tax if applicable" by both totals', /plus sales tax if applicable/.test(await bar()) && /plus sales tax if applicable/.test(await phone.innerText('#fees .tot')));
await phone.fill('#pd', '2030-07-05'); await phone.fill('#rd', '2030-07-07'); await settle();
is('Fri to Sun is 2 days; a later return time adds none', await tot() === '$264' && (await phone.fill('#rt', '23:00'), await settle(), await tot()) === '$264');
await phone.fill('#rd', '2030-07-05'); await settle(); is('same day is 1 day', await tot() === '$132'); await phone.fill('#rd', '2030-07-07'); await phone.fill('#rt', '12:00');
is('six clauses, late fee is half a day ($66)', (await phone.locator('#terms p').count()) === 6 && /half the daily rental rate for each day late \(\$66 per day for this rental\)/.test(await phone.innerText('#terms')));
await phone.fill('#pd', '2030-12-31'); await phone.fill('#rd', '2031-01-01'); await phone.dispatchEvent('#rd', 'change'); await settle(); await phone.waitForSelector('[data-q="cdj"][data-n="1"]:disabled');
const nye = await phone.innerText('#gear');
is('gear booked on his dates shows as unavailable, without saying who has it', (nye.match(/Not available on your dates/g) || []).length === 2 && await phone.isDisabled('[data-g="v10"]') && !/NYE/.test(nye) && await phone.isEnabled('[data-g="sub"]')); await shot(phone, '1-form-unavailable');

// settings changes reach the form
await setCfg(`methods = '[{"key":"Venmo","on":true,"details":"@secret-handle","note":"Add your name"},{"key":"Zelle","on":false,"details":"z@secret.test","note":""},{"key":"Cash","on":true,"details":"","note":""}]', pickup_time='14:00', return_time='15:30', pickup_location='Bushwick, Brooklyn'`);
let wire = ''; phone.on('response', async (x) => { if (/functions/.test(x.url())) wire += await x.text().catch(() => ''); });
await phone.goto(URL0 + '/rental-agreement.html'); await phone.waitForSelector('[data-q="cdj"]'); await settle();
is('settings show on the form: methods, times, place', (await phone.innerText('#pay')).replace(/\s+/g, ' ') === 'Venmo Cash' && await phone.inputValue('#pt') === '14:00' && await phone.inputValue('#rt') === '15:30' && /Bushwick, Brooklyn/.test(await phone.innerText('#how')));
is('payment details never reach the page before signing', wire.length > 500 && !/secret/.test(wire));

// one visit, counting taps
await phone.evaluate(() => { window.__taps = 0; }); mails = mail.out = [];
await flip('sub'); await phone.tap('#pd'); await phone.fill('#pd', '2030-07-12'); await phone.tap('#rd'); await phone.fill('#rd', '2030-07-14');
await phone.tap('#nm'); await phone.fill('#nm', 'Riley <b>Test</b>'); await phone.tap('#em'); await phone.fill('#em', ME); await phone.tap('#ph'); await phone.fill('#ph', '718 555 0100'); await settle();
await db.query(`update equipment_inventory set daily_rate = 105 where serial_number='S003'`);
await phone.tap('#go'); await phone.waitForFunction(() => /price changed/.test(document.querySelector('#msg').textContent)); await settle();
is('price changed since the page opened: new total shown, nothing signed', await tot() === '$210' && /new total is \$210/.test(alerts.at(-1)) && !(await q(`select 1 from agreements where source='public'`)).length && mails.length === 0);
await db.query(`update equipment_inventory set daily_rate = 99 where serial_number='S003'`); const taps0 = await phone.evaluate(() => window.__taps) - 1;
await phone.tap('#go'); await phone.waitForFunction(() => document.querySelector('#barTot').textContent === '$198'); await settle(); await shot(phone, '2-form-filled');
await phone.tap('#go'); await phone.waitForSelector('#done:not([hidden])'); await shot(phone, '3-form-signed');
const taps = taps0 + 1; is(`taps from opening the page to signed, one item: ${taps} (plus the phone's own date picker)`, taps === 7, taps);
const done = await phone.innerText('#done');
is('after signing: total, not yet confirmed, and how to pay', /total of \$198, plus sales tax if applicable/.test(done) && /confirmed once/.test(done) && /@secret-handle/.test(done) && /Add your name/.test(done), done);
const [pubA] = await q(`select * from agreements where source='public'`);
is('saved as signed by customer, with exact items, price and terms', pubA.status === 'signed' && !pubA.admin_signed_at && pubA.signed_snapshot.money.total === 198 && pubA.signed_snapshot.lines[0].rate === 99 && pubA.signed_snapshot.terms.length === 6 && pubA.signed_snapshot.terms[1][1].includes('($49.50 per day') && pubA.signed_snapshot.signed.name === 'Riley <b>Test</b>' && pubA.signed_snapshot.signed.payment_method === 'Venmo' && !JSON.stringify(pubA.signed_snapshot).includes('secret'));
is('both sides emailed; the name is escaped; Keith gets a countersign button', mails.length === 2 && mails.every((m) => !m.html.includes('<b>Test</b>')) && mails.some((m) => m.to === 'owner@example.test' && m.html.includes(`goto=rental&amp;id=${pubA.id}`)) && mails.find((m) => m.to === ME).html.includes('@secret-handle'));
const pubBody = { action: 'submit', gear: { sub: 1 }, pickup: '2030-07-12T12:00', return: '2030-07-14T12:00', name: 'Sam Two', email: 'two@example.test', phone: '7185550101', payment: 'Venmo', expect: 198, terms_id: D.TERMS_ID };
r = await call(pubBody); is('a public signature holds nothing: a second person can sign for the same dates', r.status === 200, r.body); const second = (await q(`select id from agreements where customer_email='two@example.test'`))[0].id;
is('server refuses: made-up price, old terms, method that is off, booked gear, short phone', (await call({ ...pubBody, expect: 1 })).body.code === 'RENTAL_PRICE' && (await call({ ...pubBody, terms_id: 'x' })).body.code === 'RENTAL_TERMS' && (await call({ ...pubBody, payment: 'Zelle' })).body.code === 'RENTAL_PAYMENT'
  && (await call({ ...pubBody, gear: { v10: 1 }, pickup: '2030-12-31T12:00', return: '2031-01-01T12:00', expect: 154 })).body.code === 'RENTAL_TAKEN' && (await call({ ...pubBody, phone: '123' })).status === 400);
for (let i = 0; i < 2; i++) await call(pubBody);
is('fourth form from one address in a day is stopped', (await call(pubBody)).status === 429);
is('a bot that fills the hidden field is ignored', (await call({ ...pubBody, email: 'bot@example.test', website: 'x' })).status === 200 && !(await q(`select 1 from agreements where customer_email='bot@example.test'`)).length);
mails = mail.out = []; r = await call({ action: 'countersign', id: pubA.id }, STAFF);
const fin = mails.find((m) => m.to === ME);
is('countersign: final signed PDF to both, with how to pay in the email', r.status === 200 && mails.length === 2 && mails.every((m) => /^JVBERi0/.test(m.attachments?.[0]?.content || '')) && /@secret-handle/.test(fin.html));
const pt = pdfText(fin).replace(/\s+/g, ' ');
is('the PDF has everything: items, total, six clauses, both signatures, no payment details', ['Mackie Thump118S', '$99/day x 2 days', '$198', 'plus sales tax if applicable', SIGNER, 'Riley <b>Test</b>, signed', '($49.50 per day for this rental)'].every((x) => pt.includes(x)) && D.TERMS.every(([h]) => pt.includes(h)) && pt.includes(D.TERMS[5][1]) && !pt.includes('secret'), pt.slice(0, 300));
if (shots) fs.writeFileSync(path.join(shots, 'agreement.pdf'), Buffer.from(fin.attachments[0].content, 'base64'));
r = await call({ action: 'countersign', id: second }, STAFF);
is('availability is checked again at the countersignature', r.status === 409 && /0 of 1 free/.test(r.body.error) && !(await q('select admin_signed_at from agreements where id=$1', [second]))[0].admin_signed_at, r.body);
await setCfg(`methods = jsonb_set(methods, '{0,details}', '"@new-handle"')`);
is('a settings change never alters a signed agreement', JSON.stringify((await q('select signed_snapshot s from agreements where id=$1', [pubA.id]))[0].s) === JSON.stringify(pubA.signed_snapshot));
await setCfg(`methods = '[{"key":"Venmo","on":true,"details":"","note":""},{"key":"Zelle","on":true,"details":"","note":""},{"key":"Cash","on":true,"details":"","note":""}]', pickup_time='12:00', return_time='12:00'`);

// tax ON, delivery, prefilled link
await setCfg('tax_on = true');
await phone.goto(URL0 + `/rental-agreement.html?gear=wave8:2,jackery&pickup=2030-07-05&return=2030-07-07&name=Riley%20Test&email=${ME}&phone=7185550100`); await phone.waitForFunction(() => document.querySelector('#barTot').textContent === '$418.08');
is('tax on: subtotal, Sales tax (8.875%), total and pinned total', (t2 = await phone.innerText('#fees'), ['Subtotal', '$384', 'Sales tax (8.875%)', '$34.08', '$418.08'].every((x) => t2.includes(x))) && /incl\. \$34\.08 tax/.test(await bar()) && !/if applicable/.test(t2)); await shot(phone, '4-form-tax');
await phone.evaluate(() => { window.__taps = 0; }); await phone.tap('#how [data-v="Delivery"]'); await phone.tap('#pay [data-v="Zelle"]'); await phone.fill('#addr', '1 Test St, Hoboken');
await phone.tap('#go'); await phone.waitForSelector('#done:not([hidden])');
is('prefilled link: no typing; blank details say Berky will send them', /Berky will send payment details/.test(await phone.innerText('#done')) && /before delivery/.test(await phone.innerText('#done')));
const [draft] = await q(`select * from agreements where source='public' and delivery_address is not null`);
is('tax rate and amount are saved with the signature', Number(draft.tax_rate) === 8.875 && Number(draft.tax_amount) === 34.08 && draft.signed_snapshot.money.tax === 34.08);
is('delivery asked for: cannot be countersigned before the fee is approved', (await call({ action: 'countersign', id: draft.id }, STAFF)).status === 409);

// dashboard
const dash = await openDash();
await dash.goto(`${URL0}/dashboard.html?goto=rental&id=${draft.id}`);
await dash.waitForSelector('#kpiModalBody [data-rental-do=edit]'); await dash.click('#kpiModalBody [data-rental-do=edit]');
await dash.waitForSelector('#rentalQuote strong');
is('the email button opens it, filled in', (await dash.inputValue('#rf_email')) === ME && (await dash.locator('[name=item]:checked').count()) === 2 && (await dash.inputValue('#rf_pickup')) === '2030-07-05T12:00');
await dash.fill('#rf_delivery_fee', '50'); await dash.fill('#rf_delivery_address', '1 Test St, Hoboken'); await dash.fill('#rf_deposit', '300'); await dash.fill('#rf_discount', '34'); await dash.fill('#rf_tax_rate', '6.625');
await dash.waitForFunction(() => /Total \$426\.50/.test(document.querySelector('#rentalQuote').innerText));
is('dashboard: ($384 - $34 + $50) + 6.625% out-of-town tax = $426.50, deposit untaxed', /26\.50 sales tax \(6\.625%\)/.test(await dash.innerText('#rentalQuote'))); await shot(dash, '2-dashboard-form', false);
mails = mail.out = []; await dash.click('#kpiModalSubmit'); await dash.waitForSelector('[data-rental-copy]');
const link = await dash.getAttribute('[data-rental-copy]', 'data-rental-copy');
is('"Send rental form" emails the renter and gives a copyable link', mails.length === 1 && mails[0].to === ME && mails[0].html.includes(link));
is('the finished dialog says Done, not Send again', (await dash.innerText('#kpiModalSubmit')).toLowerCase() === 'done'); await shot(dash, '3-dashboard-sent', false); await dash.click('#kpiModalSubmit');
const token = link.slice(-48), priv = (await q(`select * from agreements where replaces=$1`, [draft.id]))[0];
is('the first signature is kept, closed, and replaced by the new form', (await q('select status, signed_snapshot s from agreements where id=$1', [draft.id]))[0].status === 'cancelled' && priv.status === 'sent' && Number(priv.tax_rate) === 6.625);

// ---- the renter signs
await phone.goto(`${URL0}/sign.html?rental=${token}`); await phone.waitForSelector('#rentalForm');
const t0 = Date.now(), txt = await phone.innerText('.rental');
is('he sees rates, days, total, deposit and both dates', ['$132/day × 2 days', '$60/day × 2 days', 'Sales tax (6.625%)', '$26.50', '$426.50', '$300', 'Jul 5, 2030', 'Jul 7, 2030', '1 Test St'].every((x) => txt.includes(x)), txt.slice(0, 400));
is('he reads all six clauses with the late fee filled in', D.TERMS.every(([h, t]) => txt.toLowerCase().includes(h.toLowerCase()) && txt.includes(t.replace('${LATE_FEE}', '$96'))));
is('only phone, payment and name can be edited', (await phone.locator('.rental input').count()) === 5 && (await phone.locator('.rental textarea, .rental select, .rental [contenteditable]').count()) === 0);
is('sign page fits a phone; inputs are 16px (no zoom)', await fits(phone) && (await phone.evaluate(() => parseFloat(getComputedStyle(document.querySelector('#rName')).fontSize))) >= 16);
await shot(phone, '4-sign');
is('his phone and way to pay carry over from the first form', await phone.inputValue('#rPhone') === '7185550100' && await phone.isChecked('input[value=Zelle]')); await phone.fill('#rPhone', ''); await phone.tap('#rBtn'); is('no phone: told so', /phone number/.test(await phone.innerText('#rMsg')));
await phone.fill('#rPhone', '718 555 0100'); await phone.tap('#rBtn'); is('no name: told so', /full name/.test(await phone.innerText('#rMsg')));
// Keith changes the price while he is looking at it
await call({ action: 'send', id: priv.id, name: 'Riley Test', email: ME, items: ['wave8_pair', 'jackery'], pickup: '2030-07-05T12:00', return: '2030-07-07T12:00', delivery_fee: 60, delivery_address: '1 Test St, Hoboken', deposit: 300, tax_rate: 6.625 }, STAFF);
is('an old link dies when a new form is sent', (await call({ action: 'view', token })).status === 404);
const token2 = (await q('select token from agreement_links where agreement_id=$1', [priv.id]))[0].token;
is('an out-of-date screen cannot sign new terms', (await call({ action: 'sign', token: token2, rev: 1, name: 'Riley Test', phone: '7185550100', payment: 'Zelle' })).body.code === 'RENTAL_CHANGED');
await phone.goto(`${URL0}/sign.html?rental=${token2}`); await phone.waitForSelector('#rentalForm');
await phone.fill('#rPhone', '718 555 0100'); await phone.locator('.pay label', { hasText: 'Zelle' }).tap(); await phone.fill('#rName', 'Riley Q. Test');
mails = mail.out = []; await phone.tap('#rBtn'); await phone.waitForSelector('.state.ok');
is('signed on the phone, with no login, PDF or printing', /Signed\. Thank you/.test(await phone.innerText('.state.ok'))); console.log(`      (scripted phone time from first view to signed: ${((Date.now() - t0) / 1000).toFixed(1)}s)`);
await shot(phone, '5-signed');
is('both sides are emailed the full terms', mails.length === 2 && [ME, 'owner@example.test'].every((a) => mails.some((m) => m.to === a)) && mails.every((m) => D.TERMS.every(([, t]) => m.html.includes(D.esc(t.replace('${LATE_FEE}', '$96'))))));
const [s] = await q('select * from agreements where id=$1', [priv.id]);
is('saved exactly: items, prices, terms, name, phone, payment, time', s.status === 'signed' && s.signed_snapshot.lines.length === 2 && s.signed_snapshot.money.total === 473.42 && s.signed_snapshot.money.tax === 29.42 && s.signed_snapshot.terms.length === 6
  && s.signed_snapshot.signed.name === 'Riley Q. Test' && s.signed_snapshot.signed.phone === '718 555 0100' && s.signed_snapshot.signed.payment_method === 'Zelle' && s.signed_snapshot.signed.ip === '203.0.113.9');
is('signing twice changes nothing', (await call({ action: 'sign', token: token2, rev: 2, name: 'Someone Else', phone: '7185550199', payment: 'Cash' })).body.code === 'RENTAL_SIGNED');
await db.query(`update equipment_inventory set daily_rate = 999 where serial_number='A006'`);
is('a later price change does not touch the signed copy', /\$60\/day/.test((await call({ action: 'view', token: token2 })).body.summary)); await db.query(`update equipment_inventory set daily_rate = 60 where serial_number='A006'`);
await setCfg('tax_rate = 9.5, tax_on = false'); is('a later tax change does not touch it either', /6\.625%/.test((await call({ action: 'view', token: token2 })).body.summary) && Number((await q('select tax_amount from agreements where id=$1', [priv.id]))[0].tax_amount) === 29.42); await setCfg('tax_rate = 8.875, tax_on = true');
is('nobody can edit what was signed', /is signed/.test(await throws(() => db.query('update agreements set total_amount = 1 where id=$1', [priv.id]))) && /is signed/.test(await throws(() => db.query(`update agreements set signed_snapshot = '{}' where id=$1`, [priv.id]))));
is('a sub admin cannot countersign', (await call({ action: 'countersign', id: priv.id }, { id: JANELLE, name: 'Janelle', is_owner: false, is_master: false })).status === 403);

// ---- countersign, pickup, return, from the dashboard
const rowBtn = (w) => dash.locator(`#agrTable [data-rental-do="${w}"][data-id="${priv.id}"]`);
await dash.goto(`${URL0}/dashboard.html?goto=rental&id=${priv.id}`); await dash.waitForSelector('#kpiModalBody [data-rental-do=countersign]'); await shot(dash, '6-countersign', false);
mails = mail.out = []; await dash.click('#kpiModalBody [data-rental-do=countersign]'); await rowBtn('picked_up').waitFor();
is('one click countersigns; both get the final copy', mails.length === 2 && mails.every((m) => m.html.includes(SIGNER) && !m.html.includes('not signed yet')) && /confirmed/i.test(mails.find((m) => m.to === ME).subject));
await phone.reload(); await phone.waitForSelector('.state.ok'); is('his link now shows it confirmed', /Both sides have signed/.test(await phone.innerText('.state.ok')) && (await phone.innerText('.rental')).includes(SIGNER));
// mark paid: income without the tax, the tax on its own, the deposit apart
mails = mail.out = []; await rowBtn('paid').click(); await dash.waitForSelector('#rp_src'); await dash.selectOption('#rp_src', 'bank'); await dash.check('#rp_dep'); await shot(dash, '7-mark-paid', false); await dash.click('#kpiModalSubmit'); await rowBtn('paid').waitFor({ state: 'detached' });
const inc = await q('select * from income where agreement_id=$1', [priv.id]), [lg] = await q('select * from rental_tax_log where agreement_id=$1', [priv.id]);
is('Mark paid: $444 of income before tax and without the deposit, gear and delivery apart', inc.length === 2 && Number(inc.find((x) => x.category === 'Equipment rental').amount) === 384 && Number(inc.find((x) => x.category === 'Rental delivery').amount) === 60 && inc.every((x) => x.ledger === 'come_with' && x.cash_source === 'bank' && x.event_na === true && x.event_id === null), inc);
is('the tax is recorded apart from income', Number(lg.tax) === 29.42 && Number(lg.taxable) === 444 && Number(lg.sales) === 444 && Number(lg.tax_rate) === 6.625);
is('receipt emailed: amount, tax line, deposit listed separately', mails.length === 1 && mails[0].to === ME && /Receipt: \$473\.42/.test(mails[0].subject) && /Sales tax \(6\.625%\)/.test(mails[0].html) && /\$300 damage deposit<\/strong>\. It is separate/.test(mails[0].html));
r = await call({ action: 'paid', id: priv.id, date: '2026-12-28', method: 'Cash', cash_source: 'bank' }, STAFF);
is('marking paid twice records nothing more; a sub admin cannot', r.body.did === false && (await q('select 1 from income where agreement_id=$1', [priv.id])).length === 2 && (await call({ action: 'paid', id: priv.id }, { id: JANELLE, name: 'J', is_owner: false, is_master: false })).status === 403);
await dash.click('#panel-agreements [data-rental-tax]'); await dash.waitForSelector('#rt_total');
is('tax total for filing, by date range', (await dash.innerText('#rt_total')) === '$29.42' && (await dash.fill('#rt_from', '2020-01-01'), await dash.fill('#rt_to', '2020-02-01'), await dash.dispatchEvent('#rt_to', 'change'), await dash.waitForFunction(() => document.querySelector('#rt_total')?.textContent === '$0.00'), true));
await dash.fill('#rx_name', 'Some Charity'); await dash.fill('#rx_email', 'Charity@Example.test'); await dash.click('#rx_add'); await dash.waitForTimeout(150);
const none = (await q('select 1 from rental_tax_exemptions')).length === 0;
await dash.setInputFiles('#rx_file', { name: 'st119.pdf', mimeType: 'application/pdf', buffer: Buffer.from('%PDF-1.4') }); await dash.click('#rx_add'); await dash.waitForSelector('[data-exempt-view]'); await shot(dash, '8-sales-tax', false);
is('tax-exempt needs a certificate; then it is attached privately', none && (await q('select email, certificate_path p from rental_tax_exemptions'))[0].p.startsWith('tax-exempt/') && (await dash.evaluate(() => window.__up.length)) === 1);
r = await call({ action: 'quote', ...base, email: 'charity@example.test', items: ['krk5'] }, STAFF);
is('an exempt customer pays no tax on a form you send', r.body.money.tax_exempt === true && r.body.money.total === 56, r.body);
r = await call({ ...pubBody, gear: { krk: 1 }, email: 'charity@example.test', expect: 60.97, pickup: '2030-10-04T12:00', return: '2030-10-06T12:00' });
const ch = (await q(`select id from agreements where customer_email='charity@example.test'`))[0];
is('typing an exempt email on the public form does not remove tax; countersigning is stopped until resent', r.status === 200 && ch && /tax-exempt/.test((await call({ action: 'countersign', id: ch.id }, STAFF)).body.error), r.body);
await dash.click('#kpiModalSubmit');

// settings screen
await dash.goto(`${URL0}/dashboard.html?goto=rental-settings&id=1`); await dash.waitForSelector('#rs_loc');
is('the settings link opens Rental settings; tax on with no certificate number warns', /no Certificate of Authority/.test(await dash.innerText('#rs_warn')) && /no Certificate of Authority/.test(await dash.innerText('#rentalRemind')) && /no payment details/.test(await dash.innerText('#rentalRemind')));
await dash.fill('[data-method=Venmo] [data-f=details]', '@come-with-test'); await dash.uncheck('[data-method=Cash] [data-f=on]'); await dash.fill('#rs_alert', 'alerts@example.test'); await dash.fill('#rs_loc', 'Ridgewood, Queens'); await dash.uncheck('#rs_tax'); await dash.fill('#rs_cert', 'TEST-123'); await shot(dash, '9-settings', false);
await dash.click('#kpiModalSubmit'); await dash.waitForSelector('#kpiModalOverlay:not(.show)', { state: 'attached' });
await phone.goto(URL0 + '/rental-agreement.html'); await phone.waitForSelector('[data-q="cdj"]'); await settle();
is('saved settings are on the form straight away, tax off again', (await phone.innerText('#pay')).replace(/\s+/g, ' ') === 'Venmo Zelle' && /Ridgewood, Queens/.test(await phone.innerText('#how')) && /if applicable/.test(await phone.innerText('#fees .tot')));
const [log] = await q(`select * from audit_log where table_name='rental_settings' order by id desc limit 1`);
is('settings changes are logged: who, old and new', log.actor_id === OWNER && log.old_data.pickup_location === 'Bushwick, Brooklyn' && log.new_data.pickup_location === 'Ridgewood, Queens');
mails = mail.out = []; await call({ ...pubBody, gear: { krk: 1 }, email: 'alert@example.test', expect: 56, pickup: '2030-10-11T12:00', return: '2030-10-13T12:00' });
is('alerts go to the address in settings', mails.some((m) => m.to === 'alerts@example.test') && !mails.some((m) => m.to === 'owner@example.test'));
await setCfg('alert_email = null'); await dash.goto(`${URL0}/dashboard.html?goto=rental&id=${priv.id}`); await dash.waitForSelector('#kpiModalOverlay.show'); await dash.click('#kpiModalSubmit');
await rowBtn('picked_up').click(); await rowBtn('returned').waitFor(); await rowBtn('returned').click(); await rowBtn('deposit_returned').click(); await dash.waitForFunction((id) => !document.querySelector(`#agrTable [data-rental-do][data-id="${id}"]`), priv.id);
is('the deposit is tracked in and out, never as income', (({ deposit_received_at: a, deposit_returned_at: b }) => !!a && !!b)((await q('select * from agreements where id=$1', [priv.id]))[0]) && Number((await q('select sum(amount) s from income where agreement_id is not null'))[0].s) === 444);
is('picked up, then returned, frees the gear', (await q('select status, returned_at from agreements where id=$1', [priv.id]))[0].status === 'completed' && (await call({ action: 'quote', ...base, items: ['wave8_pair'], pickup: '2030-07-05T12:00', return: '2030-07-07T12:00' }, STAFF)).body.conflicts.length === 0);
await shot(dash, '7-list', false);
mailDown = true; r = await call({ action: 'send', ...base, items: ['krk5'], email: 'down@example.test' }, STAFF);
is('email down: the form is still made, and says so', r.status === 200 && r.body.emailed === false && !!r.body.link);
r = await call({ action: 'sign', token: r.body.link.slice(-48), rev: 1, name: 'Down Test', phone: '7185550100', payment: 'Zelle' });
is('email down: the signature is still saved', r.status === 200 && r.body.customer_emailed === false && (await q(`select client_signed_at from agreements where customer_email='down@example.test'`))[0].client_signed_at !== null);
await finish();
