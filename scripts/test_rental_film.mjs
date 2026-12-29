// Filming and editing (316), on a throwaway database with the real function, dashboard, signing page and invoice. Run beside the other two rental suites:
//
//   RENTAL_TEST_DEPS=<folder> node scripts/test_rental_film.mjs [--shots <dir>]
import { as, call, D, db, finish, fits, invoiceDoc, is, JAN, JANELLE, KEITH, mail, one, open, openDash, OWNER, PHONE, q, R, shot, STAFF, throws, URL0 } from './rental_test_kit.mjs';

const N = Number, near = (a, b) => Math.abs(N(a) - N(b)) < 0.0001, c2 = (n) => Math.round(n * 100) / 100;
const CREW = (await one(`select id from actors where display_name = 'Casey Crew'`)).id, KYLE = (await one(`select id from actors where display_name = 'Kyle Taber'`)).id;
const row = (id) => one('select * from agreements where id=$1', [id]), money = async (id) => (await call({ action: 'money', id }, STAFF)).body;
let day = Date.UTC(2031, 0, 6); const nextDay = () => { day += 7 * 864e5; return new Date(day).toISOString().slice(0, 10); };
const L = (type, x = {}) => ({ type, ...x }), plus = (d, n) => new Date(Date.parse(d) + n * 864e5).toISOString().slice(0, 10);
const film = (work, o = {}) => call({ action: 'send', service: true, name: 'Film Client', email: 'film@example.test', film_at: nextDay() + 'T20:00', location: 'Elsewhere, Brooklyn', work, ...o }, STAFF);
const sign = (link) => call({ action: 'sign', token: link.slice(-48), rev: 1, name: 'Film Client', phone: '7185550100', payment: 'Venmo' });
async function job(work, o) { const r = await film(work, o); if (r.status !== 200) throw new Error(JSON.stringify(r.body)); await sign(r.body.link); const c = await call({ action: 'countersign', id: r.body.id }, STAFF); if (c.status !== 200) throw new Error(JSON.stringify(c.body)); return r.body.id; }
const crew = (id, list, pct) => call({ action: 'crew', id, pct, crew: list.map(([actor_id, p]) => ({ actor_id, pct: p })) }, STAFF);
const pay = (id, x = {}) => call({ action: 'paid', id, date: '2026-12-28', method: 'Venmo', cash_source: 'bank', ...x }, STAFF);
const owed = async (id) => Object.fromEntries((await q(`select p.actor_id || ':' || p.kind k, sum(p.amount) s from rental_payables p join expenses e on e.id=p.expense_id and e.deleted_at is null and e.amount = p.amount where p.agreement_id=$1 and p.reversed_at is null group by 1`, [id])).map((x) => [x.k, N(x.s)]));

// ---------------------------------------------------------------- the figures Keith gave
const rates = (await one('select film_rates r from rental_settings')).r;
is('prices start as given', JSON.stringify(R.FILM.map((f) => rates[f.rate])) === '[175,250,325,650,750,100,150,75,75,25]', rates);
is('the old single clip, 3 clips and full set edit presets are not there', !R.FILM.some((f) => /single clip|full set edit/i.test(f.label)) && R.FILM.length === 10);
for (const [name, work, total, them, us] of [
  ['Record', [L('shoot_record')], 175, 140, 35], ['Set Video', [L('shoot_set_video')], 250, 200, 50],
  ['Set + Social $325 = $260 / $65', [L('shoot_set_social')], 325, 260, 65],
  ['Full Night $650 = $520 / $130', [L('shoot_full_night')], 650, 520, 130],
  ['Event $750 = $600 / $150', [L('shoot_event')], 750, 600, 150],
  ['5 sets cut, clips for all 5 = $150 + $375 = $525', [L('edit_cut_sets'), L('edit_clips', { qty: 5 })], 525, 420, 105],
  ['Full Night + 1 extra hour = $750', [L('shoot_full_night'), L('shoot_extra_hour', { qty: 1 })], 750, 600, 150],
  ['Set + Social with the 48-hour rush = $406.25, split $325 / $81.25', [L('shoot_set_social'), L('film_rush', { rate: 1 })], 406.25, 325, 81.25],
  ['a $350 job = $280 / $70', [L('shoot_set_social', { rate: 350 })], 350, 280, 70],
  ['$350 with the rush = $437.50, split $350 / $87.50', [L('shoot_set_social', { rate: 350 }), L('film_rush')], 437.5, 350, 87.5]]) {
  const id = await job(work), before = await money(id); await crew(id, [[KEITH, 100]]); await pay(id); const m = await money(id), o = await owed(id);
  is(name, N(m.totals.total) === total && o[KEITH + ':film'] === them && N(m.now.keeps) === us && N(m.full.keeps) === us && N(before.full.keeps) === us && Object.keys(o).length === 1, { total: m.totals, o, now: m.now });
}
is('picking me books it in both sets of books; the income is Filming and editing', (await q(`select 1 from rental_payables p join income i on i.id=p.income_id and i.ledger='consulting' and i.internal and i.amount=p.amount where p.kind='film'`)).length === 10
  && N((await one(`select count(*) n from income where category='Filming and editing' and ledger='come_with'`)).n) === 10);

// ---------------------------------------------------------------- one invoice: CDJs and Set + Social
const d1 = nextDay(), combo = { action: 'send', items: ['cdj_trio'], name: 'Combo C', email: 'combo@example.test', pickup: d1 + 'T12:00', return: plus(d1, 1) + 'T12:00', work: [L('shoot_set_social'), { type: 'setup', description: 'Setup', rate: 80 }] };
let r = await call(combo, STAFF); const co = r.body.id; await sign(r.body.link); await call({ action: 'countersign', id: co }, STAFF); await crew(co, [[CREW, 100]]); await pay(co); let m = await money(co), o = await owed(co);
is('CDJs + Set + Social on one invoice: $955; $440 gear owner, $260 to the person, no extra gear share for the camera', N(m.totals.total) === 955 && o[KEITH + ':gear'] === 440 && o[CREW + ':film'] === 260 && Object.keys(o).length === 2 && near(m.now.keeps, 955 - 440 - 260), { o, now: m.now });
const cs = (await row(co)).signed_snapshot;
is('it has the six rental clauses, then the filming ones, numbered on', cs.terms.length === 12 && cs.terms[5][0] === '6. Confirmation' && /^7\. Filming and editing: the work/.test(cs.terms[6][0]) && /Client means Renter/.test(cs.terms[6][1]) && /Equipment Rental and Filming Agreement/.test(cs.consent), cs.terms.map((t) => t[0]));
is('setup keeps the old rule: nobody is owed until I add it', !Object.keys(o).some((k) => k.endsWith(':work')));

// ---------------------------------------------------------------- two people, another share, odd cents
const two = await job([L('shoot_set_social')]); await crew(two, [[KEITH, 60], [CREW, 40]]); o = await owed(two);
is('two people share the 80%: 60 / 40 of $260 = $156 / $104', o[KEITH + ':film'] === 156 && o[CREW + ':film'] === 104, o);
await crew(two, [[KEITH, 33.33], [CREW, 33.33], [KYLE, 33.34]], 70); o = await owed(two); m = await money(two);
is('three people and 70% for this job: to the cent, replacing the old amounts', near(o[KEITH + ':film'] + o[CREW + ':film'] + o[KYLE + ':film'], 227.5) && near(m.full.keeps, 97.5) && N(m.film.pct) === 70, o);
is('refused: parts that are not 100%, the same person twice, a bad share', (await crew(two, [[KEITH, 50]])).status === 400 && (await crew(two, [[KEITH, 50], [KEITH, 50]])).status === 400 && (await crew(two, [[KEITH, 100]], 101)).status === 400);
await crew(two, []); is('nobody picked: nothing owed, and it says how much is waiting', !Object.keys(await owed(two)).length && N((await money(two)).film.due) === 227.5);

// ---------------------------------------------------------------- discount and tax
const disc = await job([L('shoot_set_social')], { discount: 25 }); await crew(disc, [[KEITH, 100]]); m = await money(disc); o = await owed(disc);
is('discount first: $325 - $25 = $300, split $240 / $60', N(m.totals.total) === 300 && o[KEITH + ':film'] === 240 && near(m.full.keeps, 60), o);
is('a discount bigger than the job is refused', (await film([L('shoot_record')], { discount: 176 })).status === 400);
await db.query(`update rental_settings set tax_on = true, tax_certificate='T'`);
const d2 = nextDay(), tx = await call({ ...combo, items: ['cdj_trio'], discount: 87.5, delivery_fee: 50, delivery_address: 'x', pickup: d2 + 'T12:00', return: plus(d2, 1) + 'T12:00', work: [L('shoot_set_social'), L('edit_hour', { qty: 1.5, taxable: false }), L('film_rush')] }, STAFF);
await sign(tx.body.link); r = await call({ action: 'countersign', id: tx.body.id }, STAFF); await crew(tx.body.id, [[KEITH, 100]]); await pay(tx.body.id); m = await money(tx.body.id); o = await owed(tx.body.id);
const fl = 325 + 112.5 + c2(437.5 * 0.25), gross = 550 + fl, filmNet = c2(fl - 87.5 * fl / gross), doc = (await invoiceDoc({ action: 'view', token: m.invoice.token })).body;
is('tax on: the discount comes off gear and filming in proportion; the share is before tax', Math.abs(N(m.film.net) - filmNet) < 0.011 && near(o[KEITH + ':film'], Math.round(N(m.film.net) * 80) / 100) && N(m.totals.tax) > 0 && near(m.now.keeps, N(m.now.paid) - N(m.now.tax) - N(m.now.share) - N(m.now.film)), { net: m.film.net, filmNet, o });
is('tax on: signed total, invoice and invoice page agree to the cent', N((await row(tx.body.id)).total_amount) === N(m.totals.total) && doc.totals.total === N(m.totals.total), [m.totals.total, doc.totals]);
let bad = 0, cases = 0; const types = R.FILM.map((f) => f.type).filter((t) => t !== 'film_rush'), rnd = (n) => Math.floor(Math.random() * n);
for (let i = 0; i < 40; i++) {
  const w = Array.from({ length: 1 + rnd(4) }, () => { const t = types[rnd(types.length)], u = R.filmOf(t).unit; return L(t, { qty: u === 'set' ? 1 + rnd(5) : u ? (1 + rnd(12)) / 4 : 1, rate: rnd(2) ? c2(1 + Math.random() * 700) : '', taxable: !!rnd(3) }); }); if (rnd(2)) w.push(L('film_rush', { taxable: !!rnd(2) }));
  const dd = nextDay(), gear = rnd(2), x = await call({ action: 'send', name: 'Random', email: 'r@example.test', work: w, discount: c2(Math.random() * 60), tax_rate: c2(Math.random() * 10), ...(gear ? { items: ['cdj_pair', 'thump118s'], pickup: dd + 'T12:00', return: plus(dd, 1 + rnd(3)) + 'T12:00' } : { service: true, film_at: dd + 'T20:00', location: 'x' }) }, STAFF);
  cases++; if (x.status !== 200) { bad++; console.log(x.body); continue; } await sign(x.body.link); if ((await call({ action: 'countersign', id: x.body.id }, STAFF)).status !== 200) bad++;     // the database refuses if its total differs by a cent
}
is(`${cases} random bookings: the form and the database agree to the cent`, !bad, bad);
await db.query('update rental_settings set tax_on = false');

// ---------------------------------------------------------------- the camera is held
const h = nextDay(), hold = await film([L('shoot_full_night')], { film_at: h + 'T22:00', name: 'Night Owl' }), G = (items, from, to) => call({ action: 'send', items, name: 'Gear G', email: 'gear@example.test', pickup: from, return: to }, STAFF);
r = await G(['osmo_pocket3'], h + 'T12:00', plus(h, 1) + 'T12:00'); is('a filming booking blocks renting the Pocket 3 that day', r.status === 409 && /DJI Osmo Pocket 3/.test(r.body.error) && /Night Owl \(filming\)/.test(r.body.error), r.body);
is('and the audio interface', (await G(['audio_interface'], h + 'T09:00', h + 'T18:00')).status === 409);
r = await call({ action: 'availability', pickup: h + 'T12:00', return: plus(h, 1) + 'T12:00' }); is('the public form shows both as taken, and never why', r.body.free.osmo === 0 && r.body.free.interface === 0 && r.body.free.cdj === 3 && !/Owl/.test(JSON.stringify(r.body)));
is('both are free again at noon the next day', (await G(['osmo_pocket3', 'audio_interface'], plus(h, 1) + 'T12:00', plus(h, 2) + 'T12:00')).status === 200);
r = await film([L('shoot_record')], { film_at: plus(h, 2) + 'T10:00' }); is('the other way round: filming is refused while the Pocket 3 is rented', r.status === 409 && /Gear G/.test(r.body.error), r.body);
is('editing only holds nothing, so it can go on the same day', (await film([L('edit_cut_sets')], { film_at: h + 'T20:00', location: '' })).status === 200);
await db.query(`insert into events (name,event_date,status) values ('Own show', $1, 'planning')`, [h]);
is('it cannot be assigned to one of our events that day', /rented out/.test(await throws(() => db.query(`insert into equipment_usage (equipment_id,event_id) select e.id, v.id from equipment_inventory e, events v where e.serial_number='C001' and v.name='Own show'`))));
const s1 = nextDay(), self = { items: ['osmo_pocket3'], pickup: s1 + 'T12:00', return: plus(s1, 1) + 'T12:00', name: 'Self', email: 's@example.test', work: [L('shoot_record')] };
r = await call({ action: 'send', ...self }, STAFF); is('one booking cannot rent the Pocket 3 and be filmed with it', r.status === 409 && /this same booking/.test(r.body.error) && (await call({ action: 'quote', ...self }, STAFF)).body.conflicts.length === 1, r.body);
await call({ action: 'cancel', id: hold.body.id }, STAFF); is('cancelling frees the camera', (await G(['osmo_pocket3'], h + 'T01:00', plus(h, 1) + 'T09:00')).status === 200);

// ---------------------------------------------------------------- after signing
const late = await G(['cdj_pair'], nextDay() + 'T12:00', plus(new Date(day).toISOString().slice(0, 10), 1) + 'T12:00'); await sign(late.body.link); await call({ action: 'countersign', id: late.body.id }, STAFF); const lid = late.body.id, ld = new Date(day).toISOString().slice(0, 10), snap = JSON.stringify((await row(lid)).signed_snapshot);
is('adding filming after signing asks for the date', /filming date/.test((await call({ action: 'charge', id: lid, work: [L('shoot_record')] }, STAFF)).body.error));
await crew(lid, [[KEITH, 100]]).then((x) => is('no person can be picked while there is no filming on it', x.status === 409, x.body));
r = await call({ action: 'charge', id: lid, work: [L('shoot_record')], film_at: ld + 'T21:00' }, STAFF); await crew(lid, [[CREW, 100]]);
is('added after signing: on the invoice, camera held, signed copy untouched', r.status === 200 && (await owed(lid))[CREW + ':film'] === 140 && JSON.stringify((await row(lid)).signed_snapshot) === snap && (await G(['osmo_pocket3'], ld + 'T12:00', plus(ld, 1) + 'T12:00')).status === 409, r.body);
await call({ action: 'charge', id: lid, work: [L('edit_clips', { qty: 2 }), L('film_rush')] }, STAFF); m = await money(lid);
is('the work pay follows the invoice; a rush added now covers what was already there: 25% of $325', N(m.film.net) === 406.25 && (await owed(lid))[CREW + ':film'] === 325, m.film);
const line = (t) => m.lines.find((l) => l.type === t).id;
is('a line the rush was worked out from stays until the rush is gone', /Remove the rush first/.test((await call({ action: 'uncharge', id: lid, line: line('edit_clips') }, STAFF)).body.error));
for (const t of ['film_rush', 'edit_clips', 'shoot_record']) await call({ action: 'uncharge', id: lid, line: line(t) }, STAFF);
is('taking the lines off takes the pay back and frees the camera', !(await owed(lid))[CREW + ':film'] && (await G(['osmo_pocket3'], ld + 'T12:00', plus(ld, 1) + 'T12:00')).status === 200 && N((await row(lid)).balance_due) === 396);
r = await call({ action: 'charge', id: lid, work: [L('shoot_record')], film_at: ld + 'T21:00' }, STAFF); is('and it cannot be added back once the camera is rented; nothing is half saved', r.status === 409 && N((await row(lid)).balance_due) === 396, r.body);

const ref = await job([L('shoot_set_social')]); await crew(ref, [[KEITH, 50], [CREW, 50]]); await pay(ref);
const back = (amount) => call({ action: 'refund', id: ref, amount, date: '2026-12-28', method: 'Venmo', cash_source: 'bank' }, STAFF);
await back(25); o = await owed(ref); is('a refund shrinks the unpaid share: 80% of $300', o[KEITH + ':film'] === 120 && o[CREW + ':film'] === 120, o);
const cp = (await one(`select id from rental_payables where agreement_id=$1 and actor_id=$2 and reversed_at is null`, [ref, CREW])).id; await call({ action: 'payout', ids: [cp], date: '2026-12-28', method: 'Zelle', cash_source: 'bank' }, STAFF);
is('someone already paid out cannot be cut', (await crew(ref, [[KEITH, 100]])).status === 409 && (await owed(ref))[CREW + ':film'] === 120);
await back(300); m = await money(ref); is('a full refund takes back what is unpaid and flags what was paid', !(await owed(ref))[KEITH + ':film'] && m.flags.length === 1 && N(m.flags[0].amount) === 120, m.flags);
const can = await job([L('shoot_event')]); await crew(can, [[KEITH, 100]]); await call({ action: 'cancel', id: can }, STAFF); is('cancelling takes the pay back', !Object.keys(await owed(can)).length);
is('the owed list shows it under work', (await call({ action: 'owed' }, STAFF)).body.owed.every((x) => ['gear', 'work'].includes(x.kind)));

// ---------------------------------------------------------------- who may do what
is('only Keith or Martin pick people; strangers cannot', (await call({ action: 'crew', id: two, crew: [] }, JAN)).status === 403 && (await call({ action: 'crew', id: two, crew: [] })).status === 401);
is('the public cannot read who works a job', /permission denied/.test(await throws(() => as('anon', null, 'select * from rental_film_crew'))) && /permission denied/.test(await throws(() => as('authenticated', OWNER, `insert into rental_film_crew (agreement_id, actor_id, pct) values ('${two}', '${KEITH}', 100)`))));
is('nor call the new functions', (await Promise.all(['rental_crew_set(null,null,null)', 'rental_film_sync(null)', 'rental_check(null,null,null,null,null,null)'].map((f) => throws(() => as('authenticated', OWNER, 'select ' + f))))).every((e) => /permission denied/.test(e)));
is('the hold and the share cannot be changed around the booking screen', /booking screen/.test(await throws(() => as('authenticated', JANELLE, `update agreements set reserves='[]' where id='${two}'`))) && /booking screen/.test(await throws(() => as('authenticated', OWNER, `update agreements set film_share_pct=1 where id='${two}'`))));
is('a signed booking is frozen', /is signed/.test(await throws(() => db.query(`update agreements set service_only=false where id=$1`, [two]))));
is('the public catalog does not carry the filming prices or the split', !/film_|175/.test(JSON.stringify((await call({ action: 'catalog' })).body)));

// ---------------------------------------------------------------- suggestions
const S = (w) => R.suggestPackage(w.map((x) => ({ qty: 1, rate: rates[R.filmOf(x.type).rate], ...x })), rates);
let g = S([L('shoot_record'), L('shoot_extra_hour', { qty: 3 }), L('edit_cut_sets'), L('edit_clips', { qty: 2 })]);
is('separate lines that match Full Night and cost more: suggested, with the saving', g?.type === 'shoot_full_night' && g.now === 775 && g.total === 650 && g.saves === 125, g);
g = S([L('shoot_record'), L('shoot_extra_hour', { qty: 3 }), L('edit_cut_sets'), L('edit_clips', { qty: 3 })]); is('what the package leaves out is priced on top', g?.type === 'shoot_full_night' && g.total === 725 && g.extra[0].type === 'edit_clips' && g.extra[0].qty === 1, g);
is('no suggestion when nothing is saved or nothing matches', [[L('shoot_set_video'), L('edit_clips')], [L('shoot_full_night'), L('shoot_extra_hour')], [L('edit_cut_sets'), L('edit_clips', { qty: 5 })], [L('shoot_event')], [L('shoot_set_video'), L('shoot_set_video')]].every((w) => S(w) === null));

// ---------------------------------------------------------------- the screens
const dash = await openDash(), phone = await open(PHONE, null), body = '#kpiModalBody ';
const shut = async () => { await dash.click('#kpiModalCancel'); await dash.waitForSelector('#kpiModalOverlay:not(.show)', { state: 'attached' }); };
await dash.goto(`${URL0}/dashboard.html?goto=rental-settings&id=1`); await dash.waitForSelector('#rs_f_record');
is('Rental settings has every filming price, the rush and the 80%', await dash.locator('[data-film-rate]').count() === 10 && await dash.inputValue('#rs_f_full_night') === '650' && await dash.inputValue('#rs_fshare') === '80'); await shot(dash, 'f1-settings');
await dash.fill('#rs_f_record', '180'); await dash.click('#kpiModalSubmit'); await dash.waitForSelector('#kpiModalOverlay:not(.show)', { state: 'attached' });
is('a price changed there is the price used', N((await one('select film_rates r from rental_settings')).r.record) === 180 && (await call({ action: 'quote', service: true, film_at: '2035-01-01T20:00', work: [L('shoot_record')] }, STAFF)).body.money.total === 180);
await db.query(`update rental_settings set film_rates = film_rates || '{"record":175}'`);
await dash.waitForSelector('#agrTable tbody tr'); await dash.click('#panel-agreements [data-rental-film]'); await dash.waitForSelector('#rf_film_at');
is('Book filming or editing: no items, no pickup, no deposit', !(await dash.locator('[name=item]').count()) && !(await dash.locator('#rf_pickup, #rf_deposit, #rf_delivery_fee').count()));
await dash.fill('#rf_name', 'Dana DJ'); await dash.fill('#rf_email', 'dana@example.test'); await dash.fill('#rf_film_at', '2034-03-04T22:00'); await dash.fill('#rf_location', 'Refuge, Brooklyn');
const add = async (type, qty) => { await dash.click(body + '[data-work-add]'); const l = dash.locator(body + '[data-work]').last(); await l.locator('[data-w=type]').selectOption(type); if (qty) { await dash.locator(body + '[data-work]').last().locator('[data-w=qty]').fill(String(qty)); } };
await add('shoot_extra_hour', 3); await add('edit_cut_sets'); await add('edit_clips', 2); await dash.waitForSelector('[data-suggest=shoot_full_night]'); await dash.waitForFunction(() => /Total \$775/.test(document.querySelector('#rentalQuote').innerText));
is('the suggestion shows and nothing is switched by itself', /\$125\.00 less/.test(await dash.innerText('[data-suggest]')) && await dash.locator(body + '[data-work]').count() === 4); await shot(dash, 'f2-suggest');
await dash.click('[data-suggest-use]'); await add('film_rush'); await dash.waitForFunction(() => /Total \$812\.50/.test(document.querySelector('#rentalQuote').innerText));
is('Use Full Night switches it; the rush is 25%; the split is shown', /\$650\.00 to who does the job, \$162\.50 to Come With/.test(await dash.innerText('#rentalQuote')) && !(await dash.locator('[data-suggest]').count()), await dash.innerText('#rentalQuote')); await shot(dash, 'f3-form');
mail.out = []; await dash.click('#kpiModalSubmit'); await dash.waitForSelector('[data-rental-copy]'); const link = await dash.getAttribute('[data-rental-copy]', 'data-rental-copy'); await dash.click('#kpiModalSubmit');
await phone.goto(`${URL0}/sign.html?rental=${link.slice(-48)}`); await phone.waitForSelector('#rentalForm'); const seen = await phone.innerText('body'); await shot(phone, 'f4-sign');
const GEARY = /renter|equipment rental|late return|pickup|return by|damage deposit|daily rental/i;
is('the client signs service terms: no gear-rental wording anywhere', /filming and editing agreement/i.test(seen) && /Full Night/.test(seen) && /Refuge, Brooklyn/.test(seen) && /\$812\.50/.test(seen) && !GEARY.test(seen) && await fits(phone), seen.match(GEARY)?.[0]);
is('all eight service clauses are on the page, with the changes price', D.SERVICE_TERMS.length === 8 && D.SERVICE_TERMS.every(([t], i) => seen.includes(`${i + 1}. ${t}`)) && /\$75 per hour/.test(seen));
await phone.fill('#rPhone', '718 555 0100'); await phone.locator('.pay label').first().tap(); await phone.fill('#rName', 'Dana DJ'); await phone.tap('#rBtn'); await phone.waitForSelector('.state.ok');
const id = (await one(`select id from agreements where customer_name='Dana DJ'`)).id; await dash.goto(`${URL0}/dashboard.html?goto=rental&id=${id}`); await dash.waitForSelector(body + '[data-rental-do=countersign]'); await dash.click(body + '[data-rental-do=countersign]'); await dash.waitForSelector(`#agrTable [data-rental-do=done][data-id="${id}"]`);
const view = async () => { await dash.locator(`tr[data-agrview="${id}"] td`).first().click(); await dash.waitForSelector('#rentalMoney[data-ready]'); };
await view(); is('it says nobody is picked and how much is waiting', /Nobody is picked yet: \$650\.00/.test(await dash.innerText('#rmCrew')) && N((await money(id)).full.keeps) === 162.5);
await dash.click(body + '[data-rental-do=crew]'); await dash.waitForSelector('[data-crew]'); await dash.click('#rcr_add'); await dash.locator('[data-c=who]').nth(0).selectOption(KEITH); await dash.locator('[data-c=who]').nth(1).selectOption(CREW); await dash.locator('[data-c=pct]').nth(0).fill('70'); await dash.locator('[data-c=pct]').nth(1).fill('30'); await shot(dash, 'f5-crew', false);
await dash.click('#kpiModalSubmit'); await dash.waitForFunction(() => /Casey Crew \(30%\)/.test(document.querySelector('#rmCrew')?.innerText || '')); o = await owed(id);
is('picking two people makes both work pays by itself: $455 / $195', o[KEITH + ':film'] === 455 && o[CREW + ':film'] === 195 && await dash.locator('#rmWork tr').count() === 2, o); await shot(dash, 'f6-money');
await shut(); await dash.click(`#agrTable [data-rental-do=paid][data-id="${id}"]`); await dash.waitForSelector('#rp_src'); await dash.selectOption('#rp_src', 'bank'); await dash.click('#kpiModalSubmit'); await dash.waitForFunction((i) => /paid/.test(document.querySelector(`tr[data-agrview="${i}"]`)?.innerText || '') && !document.querySelector(`#agrTable [data-rental-do=paid][data-id="${i}"]`), id);
await dash.click(`#agrTable [data-rental-do=done][data-id="${id}"]`); await dash.waitForFunction((i) => /done · paid/.test(document.querySelector(`tr[data-agrview="${i}"]`)?.innerText || ''), id); is('Mark paid and Mark done work with no gear to hand back', true);
const toDana = mail.out.filter((x) => x.to === 'dana@example.test'), strip = (x) => (x.subject + ' ' + x.html).replace(/<[^>]+>/g, ' ');
is('every email to the client is about filming, not a rental: form, signed, confirmed, receipt', toDana.length === 4 && toDana.every((x) => !GEARY.test(strip(x)) && !/\brental\b/i.test(strip(x))), toDana.map((x) => [x.subject, strip(x).match(/.{20}\brental\b.{10}/i)?.[0]]));
const pdf = [...Buffer.from(toDana.find((x) => x.attachments).attachments[0].content, 'base64').toString('latin1').matchAll(/\(((?:\\.|[^\\)])*)\) Tj/g)].map((x) => x[1].replace(/\\(.)/g, '$1')).join(' ');
is('the signed PDF too', /Filming and Editing Agreement/.test(pdf) && /Full Night/.test(pdf) && /48-hour rush/.test(pdf) && !GEARY.test(pdf) && !/\brental\b/i.test(pdf), pdf.match(/.{20}\brental\b.{10}/i)?.[0]);
const inv = (await money(id)).invoice; await phone.goto(`${URL0}/invoice.html?t=${inv.token}`); await phone.waitForSelector('.inv'); const it = await phone.innerText('.inv'); await shot(phone, 'f7-invoice');
is('the invoice names the packages and what is in them', /Full Night/.test(it) && /6 social clips/.test(it) && /\$812\.50/.test(it) && !/Equipment rental/.test(it) && await fits(phone), it.slice(0, 400));
await phone.goto(URL0 + '/equipment-list.html'); const list = await phone.innerText('body');
is('price list: both items, and "Need it filmed or edited? Ask us" above the button', /DJI Osmo Pocket 3[\s\S]*\$54/.test(list) && /Focusrite Audio Interface[\s\S]*\$15/.test(list) && /Need it filmed or edited\? Ask us[\s\S]*Ready to rent\?/i.test(list) && await fits(phone)); await shot(phone, 'f8-list');
await finish();
