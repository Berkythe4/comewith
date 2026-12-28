// Who gets what on a rental (315): the final end-to-end scenarios A to J, by clicking the real dashboard signed in as Keith, the real form and
// signing page on a phone, and the real invoice page. Throwaway database, captured emails. Run beside test_rental_flow.mjs:
//
//   RENTAL_TEST_DEPS=<folder> node scripts/test_rental_money.mjs [--shots <dir>]
import { as, call, db, finish, fits, invoiceDoc, is, JAN, JANELLE, KEITH, mail, one, open, openDash, OWNER, PHONE, q, R, shot, STAFF, throws, URL0 } from './rental_test_kit.mjs';

const N = Number, near = (a, b) => Math.abs(N(a) - N(b)) < 0.0001;
const KYLE = (await one(`select id from actors where display_name = 'Kyle Taber'`)).id, CREW = (await one(`select id from actors where display_name = 'Casey Crew'`)).id;
const books = async () => (await one(`select jsonb_build_object('pl', (select jsonb_agg(to_jsonb(v) order by v.period, v.ledger) from v_pl_summary v), 'cash', (select jsonb_agg(to_jsonb(c)) from v_cash_position c),
  'both', (select coalesce(sum(revenue - cost), 0) from v_pl_monthly_vs_budget), 'cw', (select coalesce(sum(net_profit), 0) from v_pl_summary where ledger='come_with'), 'cwc', (select coalesce(sum(net_profit), 0) from v_pl_summary where ledger='consulting')) j`)).j;
const start = await books(), money = async (id) => (await call({ action: 'money', id }, STAFF)).body;
const row = (id) => one('select * from agreements where id=$1', [id]);
const owed = async (id) => Object.fromEntries((await q(`select p.actor_id || ':' || p.kind k, sum(p.amount) s from rental_payables p join expenses e on e.id=p.expense_id where p.agreement_id=$1 and p.reversed_at is null and e.status='accrued' and e.deleted_at is null and e.ledger='come_with' group by 1`, [id])).map((x) => [x.k, N(x.s)]));

const phone = await open(PHONE, null), dash = await openDash();
await dash.goto(`${URL0}/dashboard.html?goto=rental-settings&id=1`); await dash.waitForSelector('#rs_loc');
is('settings start at: owner share 80%, Come With LLC, Keith Berkman, Member; sub is 50/50 with Kyle Taber', await dash.inputValue('#rs_share') === '80' && await dash.inputValue('#rs_company') === 'Come With LLC' && await dash.inputValue('#rs_signer') === 'Keith Berkman' && await dash.inputValue('#rs_title') === 'Member'
  && JSON.stringify(await dash.locator('[data-pool=sub] [data-owner]').evaluateAll((l) => l.map((o) => [o.querySelector('select').selectedOptions[0].textContent, o.querySelector('input').value]).sort())) === '[["Come With Consulting","50"],["Kyle Taber","50"]]' && await dash.isVisible('[data-pool=cdj] [data-own-none]')); await shot(dash, 'm1-settings', false);
await dash.locator('[data-pool=sub] [data-o=pct]').first().fill('60'); await dash.click('#kpiModalSubmit'); await dash.waitForTimeout(150);
is('owners that do not add up to 100% are refused', await dash.isVisible('#rs_loc') && N((await one('select sum(pct) s from rental_owners')).s) === 100);
await dash.locator('[data-pool=sub] [data-o=pct]').first().fill('50'); await dash.click('[data-pool=krk] [data-own-add]'); await dash.selectOption('[data-pool=krk] [data-o=who]', CREW); await dash.click('#kpiModalSubmit');
await dash.waitForSelector('#kpiModalOverlay:not(.show)', { state: 'attached' });
is('an owner can be set per kind of gear from the dashboard', (await one(`select actor_id, pct from rental_owners where pool='krk'`))?.actor_id === CREW);

// ---- what Keith clicks
const pick = '#kpiModalBody ', shut = async () => { await dash.click('#kpiModalCancel'); await dash.waitForSelector('#kpiModalOverlay:not(.show)', { state: 'attached' }); };
const view = async (id) => { if (await dash.isVisible('#kpiModalOverlay.show')) await shut(); await dash.click('#panel-agreements [data-agrclear]'); await dash.locator(`tr[data-agrview="${id}"] td`).first().click(); await dash.waitForSelector(`#rentalMoney[data-id="${id}"]`, { state: 'attached' }); if ((await row(id)).admin_signed_at) await dash.waitForSelector('#rentalMoney[data-ready]'); else await dash.waitForSelector('#rv_share, #rentalMoney:empty', { state: 'attached' }); };
const refresh = async () => { await dash.goto(`${URL0}/dashboard.html?goto=rental-settings&id=1`); await dash.waitForSelector('#rs_loc'); await shut(); await dash.waitForSelector('#agrTable tbody tr'); };
const fillWork = async (i, w) => { const r = dash.locator(pick + '[data-work]').nth(i); await r.locator('[data-w=type]').selectOption(w.type); await r.locator('[data-w=description]').fill(w.description || ''); if (w.hours) { await r.locator('[data-w=hourly]').selectOption('1'); await r.locator('[data-w=qty]').fill(String(w.hours)); } await r.locator('[data-w=rate]').fill(String(w.rate)); if (w.taxable === false) await r.locator('[data-w=taxable]').uncheck(); };
async function send(o) {
  if (await dash.isVisible('#kpiModalOverlay.show')) await shut();
  await dash.click('#panel-agreements [data-rental-new]'); await dash.waitForSelector('#rf_name'); await dash.fill('#rf_name', o.name); await dash.fill('#rf_email', o.name.replace(/\W/g, '').toLowerCase() + '@example.test');
  for (const i of o.items) await dash.check(`[name=item][value=${i}]`);
  await dash.fill('#rf_pickup', o.from + 'T12:00'); await dash.fill('#rf_return', o.to + 'T12:00');
  if (o.delivery) { await dash.fill('#rf_delivery_fee', String(o.delivery)); await dash.fill('#rf_delivery_address', '1 Test St'); }
  if (o.deposit) await dash.fill('#rf_deposit', String(o.deposit)); if (o.discount) await dash.fill('#rf_discount', String(o.discount));
  for (const [i, w] of (o.work || []).entries()) { await dash.click(pick + '[data-work-add]'); await fillWork(i, w); }
  if (o.quote) await dash.waitForFunction((t) => document.querySelector('#rentalQuote').innerText.includes(t), o.quote);
  if (o.shot) await shot(dash, o.shot, false);
  await dash.click('#kpiModalSubmit'); await dash.waitForSelector('[data-rental-copy]'); const link = await dash.getAttribute('[data-rental-copy]', 'data-rental-copy'); await dash.click('#kpiModalSubmit');
  await phone.goto(`${URL0}/sign.html?rental=${link.slice(-48)}`); await phone.waitForSelector('#rentalForm'); const seen = await phone.innerText('.rental');
  await phone.fill('#rPhone', '718 555 0100'); await phone.locator('.pay label').first().tap(); await phone.fill('#rName', o.name); await phone.tap('#rBtn'); await phone.waitForSelector('.state.ok');
  await refresh(); return { id: (await one('select agreement_id i from agreement_links where token=$1', [link.slice(-48)])).i, seen, token: link.slice(-48) };
}
const act = (w, extra = '') => dash.locator(`${pick}[data-rental-do=${w}]${extra}`).first();
const settled = async (id, f) => { for (let i = 0; i < 100; i++) { if (await f()) return true; await dash.waitForTimeout(50); } return false; };
async function countersign(id, share) { await view(id); if (share != null) await dash.fill('#rv_share', String(share)); await act('countersign').click(); await dash.waitForSelector(`#agrTable [data-rental-do=paid][data-id="${id}"]`); }
async function paid(id, { amount, dep, src = 'bank', method = 'Venmo' } = {}) {
  if (await dash.isVisible('#kpiModalOverlay.show')) await shut(); const before = N((await one('select count(*) n from rental_payments')).n);
  await dash.click(`#agrTable [data-rental-do=paid][data-id="${id}"]`); await dash.waitForSelector('#rp_src'); if (amount != null) await dash.fill('#rp_amt', String(amount)); await dash.selectOption('#rp_src', src); await dash.selectOption('#rp_method', method); if (dep) await dash.check('#rp_dep');
  await dash.click('#kpiModalSubmit'); await settled(id, async () => N((await one('select count(*) n from rental_payments')).n) > before); await dash.waitForSelector('#kpiModalOverlay:not(.show)', { state: 'attached' }); await dash.waitForSelector(`tr[data-agrview="${id}"]`);
}
async function workpay(id, who, { line, amount } = {}) {
  await view(id); const n = (await owed(id))[who + ':work'] || 0;
  await (line ? dash.locator('#rmLines tr', { hasText: line }).locator('[data-rental-do=workpay]') : act('workpay', ':not([data-line]):not([data-pay])')).click(); await dash.waitForSelector('#rk_who'); await dash.selectOption('#rk_who', who);
  if (amount != null) await dash.locator(pick + '[data-w=rate]').fill(String(amount));
  await dash.click('#kpiModalSubmit'); await settled(id, async () => ((await owed(id))[who + ':work'] || 0) !== n); await dash.waitForSelector('#rentalMoney[data-ready]');
}
const sums = async () => Object.fromEntries(await dash.locator('#rmSplit [data-sum]').evaluateAll((l) => l.map((x) => [x.dataset.sum, Number(x.textContent.replace(/[$,]/g, '').replace('−', '-'))])));
async function payout(match, src = 'bank') {
  if (await dash.isVisible('#kpiModalOverlay.show')) await shut(); await dash.click('#panel-agreements [data-rental-owed]'); await dash.waitForSelector('[data-owed]');
  const boxes = dash.locator('#kpiModalBody tr', { hasText: match }).locator('[data-owed]'), k = await boxes.count(); for (let i = 0; i < k; i++) await boxes.nth(i).check();
  const said = await dash.innerText('#ro_sum'); await dash.selectOption('#rp_src', src); await shot(dash, 'm-payout', false); await dash.click('#kpiModalSubmit'); await dash.waitForFunction((m) => ![...document.querySelectorAll('#kpiModalBody tr')].some((t) => t.innerText.includes(m) && t.querySelector('[data-owed]')), match);
  await shut(); return { k, said };
}

// ---------------------------------------------------------------- I (and A): phone, equipment list > form > signed > invoice
await phone.goto(URL0 + '/equipment-list.html'); await Promise.all([phone.waitForURL(/rental-agreement/), phone.tap('a.cta')]); await phone.waitForSelector('[data-q="cdj"]');
const co = await phone.innerText('#co');
await phone.tap('[data-q="cdj"][data-n="3"]'); await phone.fill('#pd', '2030-01-05'); await phone.fill('#rd', '2030-01-06'); await phone.fill('#nm', 'Avery A'); await phone.fill('#em', 'avery@example.test'); await phone.fill('#ph', '718 555 0100'); await phone.waitForLoadState('networkidle');
await phone.tap('#go'); await phone.waitForSelector('#done:not([hidden])'); const copyUrl = await phone.getAttribute('#copy', 'href');
const A = (await one(`select id from agreements where customer_name='Avery A'`)).id; await refresh(); mail.out = [];
await countersign(A); const finalA = mail.out.find((m) => m.to === 'avery@example.test');
await phone.goto(`${URL0}/sign.html?${copyUrl.split('?')[1]}`); await phone.waitForSelector('a[href*="invoice.html"]'); const inv = await phone.getAttribute('a[href*="invoice.html"]', 'href');
await phone.goto(URL0 + '/invoice.html?' + inv.split('?')[1]); await phone.waitForSelector('.inv'); const invTxt = await phone.innerText('.inv'); await shot(phone, 'm2-invoice-phone');
is('I. phone width: list > form > signed > invoice, and each page fits', /Come With LLC/.test(co) && /Keith Berkman, Member, Come With LLC/.test(co) && await fits(phone) && await phone.evaluate(() => document.querySelector('table.lines').getBoundingClientRect().right <= document.querySelector('.inv').getBoundingClientRect().right + 1) && ['Come With LLC', 'CDJ-3000', '$550.00', 'CW-', 'Berky will send payment details'].every((x) => invTxt.includes(x)), invTxt.slice(0, 500));
is('I. the final email links the invoice and names Come With LLC', finalA.html.includes(inv.split('t=')[1]) && /Come With LLC/.test(finalA.html) && finalA.html.includes('Keith Berkman, Member, Come With LLC'));

mail.out = []; await paid(A); let m = await money(A), o = await owed(A);
is('A. $550 CDJ bundle, pickup: $440 owner, $110 Come With', o[KEITH + ':gear'] === 440 && N(m.now.keeps) === 110 && N(m.full.keeps) === 110 && Object.keys(o).length === 1, { o, m: m.now });
await view(A); let s = await sums(); is('A. the rental shows customer paid, tax, owner share, work pay and what Come With keeps', s['now-paid'] === 550 && s['now-share'] === -440 && s['now-keeps'] === 110 && s['full-keeps'] === 110, s); await shot(dash, 'm3-rental-money', false);
let mir = await one(`select i.* from rental_payables p join income i on i.id=p.income_id where p.agreement_id=$1`, [A]), exp = await one(`select e.* from rental_payables p join expenses e on e.id=p.expense_id where p.agreement_id=$1`, [A]);
is('A. booked as an unpaid come_with cost and the matching unpaid consulting income', N(exp.amount) === 440 && exp.status === 'accrued' && exp.ledger === 'come_with' && mir.ledger === 'consulting' && mir.status === 'accrued' && N(mir.amount) === 440);
is('A. receipt emailed, paid in full', mail.out.length === 1 && /Receipt: \$550/.test(mail.out[0].subject) && /paid in full/.test(mail.out[0].html));

// ---- the price list, from the Equipment screen
await dash.context().grantPermissions(['clipboard-read', 'clipboard-write']); if (await dash.isVisible('#kpiModalOverlay.show')) await shut(); await dash.click('[data-tab="equipment"]'); await dash.click('[data-pl-copy]'); await dash.waitForTimeout(100); await shot(dash, 'm6-equipment', false);
is('Equipment screen: copy, email or open the customer price list', await dash.evaluate(() => navigator.clipboard.readText()) === 'https://comewith.org/equipment-list.html' && decodeURIComponent(await dash.getAttribute('[data-pl-mail]', 'href')).includes('https://comewith.org/equipment-list.html') && await dash.isVisible('#equipPriceList a[target=_blank]'));
await dash.click('[data-tab="agreements"]'); await dash.waitForSelector('#agrTable tbody tr');

// ---------------------------------------------------------------- B and C
const job = { items: ['cdj_trio'], delivery: 60, work: [{ type: 'event_hours', description: 'On site', hours: 4, rate: 40 }], quote: 'Total $770.00' };
const B = await send({ ...job, name: 'Blair B', from: '2030-02-05', to: '2030-02-06', shot: 'm4-form-work' });
is('B. work added before signing is on the form and in the total they approve', /On site/.test(B.seen) && /\$40\/hour × 4 hours/.test(B.seen) && /\$770/.test(B.seen) && /Rented from: Come With LLC/.test(B.seen));
await countersign(B.id); await paid(B.id); o = await owed(B.id); m = await money(B.id);
is('B. nothing is owed to a worker until a person is picked', !Object.keys(o).some((k) => k.endsWith(':work')) && N(m.now.keeps) === 330, o);
await workpay(B.id, KEITH, { line: 'Delivery' }); await workpay(B.id, KEITH, { line: 'On site' }); o = await owed(B.id); s = await sums(); m = await money(B.id);
is('B. $770 paid; I am owed $440 gear + $220 work; Come With keeps $110', N(m.now.paid) === 770 && o[KEITH + ':gear'] === 440 && o[KEITH + ':work'] === 220 && s['now-keeps'] === 110 && s['full-keeps'] === 110, { o, s });
is('B. income by kind: gear 550, delivery 60, work 160, all Come With', JSON.stringify((await q(`select category c, amount a from income where agreement_id=$1 order by amount`, [B.id])).map((x) => [x.c, N(x.a)])) === '[["Rental delivery",60],["Rental work",160],["Equipment rental",550]]');
const C = await send({ ...job, name: 'Cameron C', from: '2030-03-05', to: '2030-03-06' }); await countersign(C.id); await paid(C.id); await workpay(C.id, CREW, { line: 'Delivery' }); await workpay(C.id, CREW, { line: 'On site' }); o = await owed(C.id); m = await money(C.id);
is('C. a contractor does the work: owed $220, I am owed $440, Come With keeps $110', o[CREW + ':work'] === 220 && o[KEITH + ':gear'] === 440 && N(m.now.keeps) === 110 && !(await one(`select 1 from rental_payables where agreement_id=$1 and actor_id=$2 and income_id is not null`, [C.id, CREW])), o);

// ---------------------------------------------------------------- D
const Dd = await send({ name: 'Drew D', items: ['thump118s'], from: '2030-04-05', to: '2030-04-06' }); await countersign(Dd.id); await paid(Dd.id); o = await owed(Dd.id); m = await money(Dd.id);
is('D. $99 sub: $39.60 me, $39.60 Kyle, $19.80 Come With', o[KEITH + ':gear'] === 39.6 && o[KYLE + ':gear'] === 39.6 && N(m.now.keeps) === 19.8, { o, m: m.now });
is('D. Kyle is an expense only, never consulting income', !(await one('select 1 from rental_payables where actor_id=$1 and income_id is not null', [KYLE])));

// payout and the combined books
const mid = await books(); let po = await payout('Blair B');
is('pay out: several amounts at once, gear and work apart, with the date and method', po.k === 3 && /\$660\.00/.test(po.said) && (await q(`select e.* from expenses e join rental_payables p on p.expense_id=e.id where p.agreement_id=$1`, [B.id])).every((e) => e.status === 'paid' && e.payment_method === 'Zelle' && e.settled_at && e.cash_source === 'bank'), po);
is('pay out: my consulting income turns received by itself', (await q(`select i.* from income i join rental_payables p on p.income_id=i.id where p.agreement_id=$1`, [B.id])).every((i) => i.status === 'received' && i.cash_source === 'personal'));
const kept = 110 * 3 + 19.8, mine = 440 + 660 + 440 + 39.6;
is('books: Come With profit is what it keeps; consulting income is what I am owed', near(mid.cw - start.cw, kept) && near(mid.cwc - start.cwc, mine), mid);
is('books added together count the money once', near(mid.both - start.both, kept + mine), [mid.both, start.both]);
await dash.evaluate(() => 0); await dash.click('[data-tab="income"]').catch(() => {}); await dash.waitForSelector('#incomeAgg .hub-card'); const agg = await dash.innerText('#incomeAgg');
const allIn = N((await one(`select sum(amount) s from income where deleted_at is null and not internal`)).s);
is('Revenue screen, all books: Come With paying Consulting is left out and says so', agg.includes('$' + allIn.toLocaleString('en-US', { minimumFractionDigits: 2 })) && /not counting \$1,579\.60 Come With pays Consulting/i.test(agg), agg);
await dash.click('[data-tab="expenses"]'); await dash.waitForSelector('#expAgg .hub-card'); is('Expenses screen does the same', /not counting \$1,579\.60/i.test(await dash.innerText('#expAgg'))); 
await dash.click('[data-tab="agreements"]'); await dash.waitForSelector('#agrTable tbody tr');

// ---------------------------------------------------------------- E: tax, discount, late fee, deposit, override
await db.query(`update rental_settings set tax_on = true, tax_certificate = 'T'`); mail.out = [];
const E = await send({ name: 'Emery E', items: ['cdj_pair', 'thump118s'], from: '2030-05-05', to: '2030-05-07', discount: 100, deposit: 250, delivery: 50, work: [{ type: 'setup', description: 'Setup', rate: 80, taxable: false }], quote: 'deposit $250' });
const e0 = await row(E.id), gearE = (396 + 99) * 2 - 100, taxE = Math.round((gearE + 50) * 8.875) / 100;      // setup is not taxable
is('E. tax after the discount, on delivery, not on the untaxed work line', N(e0.tax_amount) === taxE && near(e0.total_amount, gearE + 50 + 80 + taxE), [e0.tax_amount, taxE, e0.total_amount]);
await countersign(E.id, 70); is('E. the share can be changed for one rental before countersigning, and is saved', N((await row(E.id)).owner_share_pct) === 70 && /saved when/.test(await throws(() => db.query('update agreements set owner_share_pct=80 where id=$1', [E.id]))));
let iv = await one('select * from v_invoice_totals t join invoices i on i.id=t.invoice_id where i.agreement_id=$1', [E.id]), t = N(e0.total_amount);
is('E. the invoice total equals the signed total to the cent, on the page too', N(iv.total) === t && (await invoiceDoc({ action: 'view', token: iv.public_token })).body.totals.total === t, [iv.total, t]);
await paid(E.id, { dep: true }); o = await owed(E.id); m = await money(E.id); const own = Math.round(gearE * 70) / 100, subShare = own * 99 / 495 / 2;
is('E. bundles and the discount spread by daily rate: the owners’ 70%', near((o[KEITH + ':gear'] || 0) + (o[KYLE + ':gear'] || 0), own) && Math.abs(o[KYLE + ':gear'] - subShare) <= 0.011, { o, own, subShare });
is('E. tax and deposit are nobody’s income', N((await one('select sum(amount) s from income where agreement_id=$1', [E.id])).s) === gearE + 130 && N((await one('select sum(tax) s from rental_tax_log where agreement_id=$1', [E.id])).s) === taxE && m.deposit_state === 'held');
await dash.click(`#agrTable [data-rental-do=picked_up][data-id="${E.id}"]`); await dash.waitForSelector(`#agrTable [data-rental-do=returned][data-id="${E.id}"]`); await dash.click(`#agrTable [data-rental-do=returned][data-id="${E.id}"]`); await dash.waitForSelector(`#agrTable [data-rental-do=deposit_returned][data-id="${E.id}"]`);
await db.query(`alter table agreements disable trigger rental_guard`); await db.query(`update agreements set returned_at='2030-05-09T16:00Z', picked_up_at='2030-05-05T16:00Z' where id=$1`, [E.id]); await db.query(`alter table agreements enable trigger rental_guard`); await refresh();
await view(E.id); mail.out = []; await act('late').click(); await dash.waitForSelector('#rl_days'); const daysLate = await dash.inputValue('#rl_days'); await dash.click('#kpiModalSubmit'); await settled(E.id, async () => N((await row(E.id)).balance_due) > 0);
const late = 2 * 247.5, lateTax = N(((await row(E.id)).balance_due)) - late;
is('E. late fee: two days at half the daily rate, never taxed even with tax on, emailed, and the rental is due again', daysLate === '2' && lateTax === 0 && (await row(E.id)).paid_at === null && mail.out.length === 1 && /Late return/.test(mail.out[0].html), [daysLate, lateTax]);
await dash.waitForSelector('#rentalMoney[data-ready]'); await paid(E.id); o = await owed(E.id); is('E. the owners get 70% of the late fee too', near((o[KEITH + ':gear'] || 0) + (o[KYLE + ':gear'] || 0), Math.round((gearE + late) * 70) / 100), o);
await dash.click(`#agrTable [data-rental-do=deposit_returned][data-id="${E.id}"]`); await settled(E.id, async () => !!(await row(E.id)).deposit_returned_at); m = await money(E.id);
is('E. deposit returned, and never in the money kept', m.deposit_state === 'returned' && near(m.now.keeps, N(m.now.paid) - N(m.now.tax) - N(m.now.share)) && !JSON.stringify(m.payments).includes('250'));
await db.query(`update rental_settings set tax_on = false`); await refresh();

// ---------------------------------------------------------------- F: work after signing, two partial payments
const F = await send({ name: 'Finley F', items: ['cdj_trio'], from: '2030-06-05', to: '2030-06-06', delivery: 60 }); await countersign(F.id); const snap = JSON.stringify((await row(F.id)).signed_snapshot), tot0 = (await row(F.id)).total_amount;
await view(F.id); mail.out = []; await act('charge').click(); await dash.waitForSelector('#rw_list'); await fillWork(0, { type: 'breakdown', description: 'Breakdown crew', hours: 1.5, rate: 60 }); await dash.click('#kpiModalSubmit'); await settled(F.id, async () => N((await row(F.id)).balance_due) === 700); await dash.waitForSelector('#rentalMoney[data-ready]');
const fa = await row(F.id), page = await invoiceDoc({ action: 'view', token: (await money(F.id)).invoice.token });
is('F. a line added after signing goes on the invoice; the signed agreement is untouched', JSON.stringify(fa.signed_snapshot) === snap && fa.total_amount === tot0 && page.body.totals.total === 700 && /Breakdown crew/.test(page.body.html));
is('F. the customer is emailed the update with the new balance', mail.out.length === 1 && mail.out[0].to === 'finleyf@example.test' && /updated: \$700 due/.test(mail.out[0].subject) && /added after signing/.test(mail.out[0].html));
mail.out = []; await paid(F.id, { amount: 233.33 }); m = await money(F.id); const p1 = m.payments[0];
is('F. a part payment is spread in proportion, to the cent', near(N(p1.gear) + N(p1.delivery) + N(p1.work), 233.33) && Math.abs(p1.gear - 233.33 * 550 / 700) < 0.011 && Math.abs(p1.delivery - 233.33 * 60 / 700) < 0.011 && N(m.totals.balance) === 466.67 && near(m.now.share, Math.round(p1.gear * 80) / 100) && /\$466\.67 is still due/.test(mail.out[0].html), m.payments);
await paid(F.id); m = await money(F.id); o = await owed(F.id);
is('F. the second payment lands exactly: 550 / 60 / 90, $440 owed, paid', near(m.payments.reduce((x, y) => x + N(y.gear), 0), 550) && near(m.payments.reduce((x, y) => x + N(y.work), 0), 90) && o[KEITH + ':gear'] === 440 && N(m.totals.balance) === 0 && !!(await row(F.id)).paid_at, m.payments);
is('F. more than the balance, or a stale screen, is refused', /left to pay/.test((await call({ action: 'paid', id: F.id, amount: 5, date: '2026-12-28', method: 'Cash', cash_source: 'bank' }, STAFF)).body.error) && /changed/.test((await call({ action: 'paid', id: F.id, amount: 0, balance: 700, date: '2026-12-28', method: 'Cash', cash_source: 'bank' }, STAFF)).body.error));
await workpay(F.id, CREW, { amount: 900 }); is('warns when Come With would lose money', /Come With loses/.test(await dash.innerText('[data-negative]'))); await act('workpay_del').click(); await settled(F.id, async () => !(await owed(F.id))[CREW + ':work']);

// ---------------------------------------------------------------- G: cancel, refund
const G1 = await send({ name: 'Gale G', items: ['cdj_single'], from: '2030-07-05', to: '2030-07-06', work: [{ type: 'dj', description: 'DJ set', rate: 100 }] }); await countersign(G1.id); await workpay(G1.id, CREW, { line: 'DJ set' });
const gTok = (await money(G1.id)).invoice.token; await act('cancel').click(); await dash.waitForFunction(() => /Cancel rental/.test(document.querySelector('#kpiModalTitle').textContent)); await dash.click('#kpiModalSubmit'); await settled(G1.id, async () => (await row(G1.id)).status === 'cancelled');
is('G. cancel before payment: unpaid work pay reversed, invoice void, gear free', !Object.keys(await owed(G1.id)).length && (await invoiceDoc({ action: 'view', token: gTok })).status === 404 && (await call({ action: 'quote', items: ['cdj_trio'], pickup: '2030-07-05T12:00', return: '2030-07-06T12:00' }, STAFF)).body.conflicts.length === 0);
await dash.waitForSelector('#rentalMoney[data-ready]'); mail.out = [];
const G2 = await send({ name: 'Hollis H', items: ['cdj_trio'], from: '2030-07-15', to: '2030-07-16' }); await countersign(G2.id); await paid(G2.id); await payout('Hollis H'); mail.out = [];
await view(G2.id); await act('refund').click(); await dash.waitForSelector('#rr_amt'); await dash.fill('#rr_amt', '275'); await dash.selectOption('#rp_src', 'bank'); await dash.click('#kpiModalSubmit'); await settled(G2.id, async () => N((await one('select count(*) n from rental_payments where agreement_id=$1', [G2.id])).n) === 2); await dash.waitForSelector('[data-flag]');
m = await money(G2.id); is('G. refund after a payout: what was paid out is flagged, not undone', /Berky was already paid \$220\.00 of gear share/.test(await dash.innerText('[data-flag]')) && N(m.now.paid) === 275 && N(m.now.share) === 440 && N(m.now.keeps) === -165 && mail.out.some((x) => /Refund: \$275/.test(x.subject)), m.now); await shot(dash, 'm5-refund-flag', false);
is('G. the refund is negative income', N((await one('select sum(amount) s from income where agreement_id=$1', [G2.id])).s) === 275);
await shut(); await dash.click('#panel-agreements [data-rental-owed]'); await dash.waitForSelector('[data-flag]'); is('G. the flag is on the owed screen too', /paid \$220\.00 too much for Hollis H/.test(await dash.innerText('[data-flag]'))); await shut();
const G3 = await send({ name: 'Indy I', items: ['cdj_trio'], from: '2030-07-25', to: '2030-07-26' }); await countersign(G3.id); await paid(G3.id); await view(G3.id); await act('refund').click(); await dash.waitForSelector('#rr_amt'); await dash.fill('#rr_amt', '50.55'); await dash.selectOption('#rp_src', 'bank'); await dash.click('#kpiModalSubmit'); await settled(G3.id, async () => (await owed(G3.id))[KEITH + ':gear'] !== 440);
is('G. refund before a payout: the unpaid share shrinks in both books, no flag', near((await owed(G3.id))[KEITH + ':gear'], Math.round(499.45 * 80) / 100) && near((await one('select i.amount from income i join rental_payables p on p.income_id=i.id where p.agreement_id=$1 and i.deleted_at is null', [G3.id])).amount, 399.56) && !(await money(G3.id)).flags.length);
await dash.waitForSelector('#rentalMoney[data-ready]'); await act('cancel').click(); await dash.waitForSelector('#rr_amt'); await dash.selectOption('#rp_src', 'bank'); await dash.click('#kpiModalSubmit'); await settled(G3.id, async () => (await row(G3.id)).status === 'cancelled');
is('G. cancel with a full refund leaves nothing owed and nothing kept', !Object.keys(await owed(G3.id)).length && N((await money(G3.id)).now.keeps) === 0 && N((await one('select sum(amount) s from income where agreement_id=$1', [G3.id])).s) === 0);

// ---------------------------------------------------------------- H: double-booking, failed email
await dash.waitForTimeout(100); if (await dash.isVisible('#kpiModalOverlay.show')) await shut();
const H = await send({ name: 'Jules J', items: ['cdj_pair'], from: '2030-08-05', to: '2030-08-06' });
await dash.click('#panel-agreements [data-rental-new]'); await dash.waitForSelector('#rf_name'); await dash.fill('#rf_name', 'Second S'); await dash.fill('#rf_email', 's@example.test'); await dash.check('[name=item][value=cdj_pair]'); await dash.fill('#rf_pickup', '2030-08-05T12:00'); await dash.fill('#rf_return', '2030-08-06T12:00');
await dash.waitForFunction(() => /Already booked/.test(document.querySelector('#rentalQuote').innerText)); await dash.click('#kpiModalSubmit'); await dash.waitForTimeout(300);
is('H. double-booking is shown while typing and refused on send', await dash.isVisible('#rf_name') && !(await one(`select 1 from agreements where customer_name='Second S'`))); await shut();
mail.down = true; await countersign(H.id); mail.down = false; mail.out = []; await refresh(); await view(H.id);
is('H. a failed email is shown on the rental', /failed: mail is down/.test(await dash.innerText('#kpiModalBody'))); await act('resend', '[data-mail=copies]').click(); await settled(H.id, async () => mail.out.length === 2);
is('H. Resend sends it again and clears the failure', mail.out.length === 2 && Object.values((await row(H.id)).email_log).every((v) => v.ok) && mail.out.some((x) => x.attachments?.length));

// ---------------------------------------------------------------- J: who can see and change what
const id = B.id, tables = ['rental_owners', 'rental_split', 'rental_payments', 'rental_payables', 'v_pl_internal', 'agreements', 'rental_settings', 'rental_tax_log'];
is('J. the public cannot read any rental or money table', (await Promise.all(tables.map((x) => throws(() => call({ action: 'nope' }).then(() => as('anon', null, `select * from ${x}`)))))).every((x) => /permission denied/.test(x)));
for (const f of ['rental_money(null)', 'rental_owed()', 'rental_people()', `rental_refund(null,1,now()::date,'x','x')`, `rental_payout('{}',now()::date,'x','x')`, `rental_charge(null,'[]')`, `rental_work_save(null,'{}')`, 'rental_cancel(null)', `rental_owners_set('sub','[]')`, 'rental_me()']) for (const role of ['anon', 'authenticated']) if (!/permission denied/.test(await throws(() => as(role, OWNER, `select ${f}`)))) is(`J. ${role} can call ${f}`, false);
const staffOnly = ['money', 'owed', 'people', 'charge', 'uncharge', 'refund', 'cancel', 'work_save', 'payout', 'owners_set', 'paid', 'resend'];
is('J. every money action refuses a stranger', (await Promise.all(staffOnly.map((action) => call({ action, id, ids: [id] })))).every((x) => x.status === 401));
is('J. staff without financial access see and change no money', (await Promise.all(staffOnly.filter((x) => x !== 'resend').map((action) => call({ action, id, ids: [id] }, JAN)))).every((x) => x.status === 403) && !(await as('authenticated', JANELLE, 'select * from rental_payables')).length && !(await as('authenticated', JANELLE, 'select * from v_pl_internal')).length);
const incId = (await one('select id from income where agreement_id=$1 limit 1', [id])).id, invId = (await one('select id from invoices where agreement_id=$1', [id])).id, by = (sql) => throws(() => as('authenticated', OWNER, sql));
is('J. rental money cannot be edited from the other screens, even by Keith', (await Promise.all([`update income set amount=1 where id='${incId}'`, `delete from income where id='${incId}'`, `update invoices set status='void' where id='${invId}'`, `insert into invoice_payments (invoice_id, amount) values ('${invId}', 5)`, `delete from invoice_lines where invoice_id='${invId}'`, `update expenses set amount=1 where id in (select expense_id from rental_payables)`].reduce((a, x) => (a.push(by(x)), a), []))).every((x) => /rental/.test(x)));
is('J. a confirmed rental cannot be deleted or cancelled around the money', /stays on file/.test(await by(`update agreements set deleted_at=now() where id='${id}'`)) && /Cancel rental/.test(await by(`update agreements set status='cancelled' where id='${id}'`)));
is('ordinary income and invoices still work as before', await by(`update income set amount = 1001 where amount = 1000`) === '' && await by(`insert into invoices (invoice_no) values ('CW-T')`) === '' && await by(`update expenses set amount = 201 where amount = 200`) === '');
const pubTxt = JSON.stringify((await call({ action: 'catalog' })).body); is('J. the public form shows nothing about owners or shares', !/owner|share|Kyle/i.test(pubTxt.replace(/"terms":\[.*?\]\]/, '')), pubTxt.slice(-300));

// rounding: every split adds up
let bad = 0; for (let i = 0; i < 400; i++) { const a = Math.round(Math.random() * 1e5) / 100, parts = [1, 2, 3, 4].map(() => Math.round(Math.random() * 1e5) / 100), tot = parts.reduce((x, y) => x + y, 0), v = (await one('select rental_spread($1::numeric, $2::numeric[]) v', [Math.min(a, tot).toFixed(2), parts])).v.map(N); if (!near(v.reduce((x, y) => x + y, 0), Math.min(a, tot).toFixed(2)) || v.some((x, k) => x < 0 || x > parts[k] + 0.0001)) bad++; }
is('400 random splits add up to the cent and never overfill a part', bad === 0, bad);
bad = 0; for (let i = 0; i < 200; i++) { const w = { qty: Math.round(Math.random() * 1e3) / 100, rate: Math.round(Math.random() * 1e4) / 100 }; if (!near((await one('select round($1::numeric * $2::numeric, 2) v', [w.qty, w.rate])).v, R.workAmount(w))) bad++; }
is('200 random hours x rate: the form and the database agree', bad === 0, bad);
await finish();
