import assert from 'node:assert/strict';
import { gearNeeds, needsFor, fillNeeds, gearSearch } from '../assets/gear-needs.js';
let id = 0;
const g = (part, used_with, x = {}) => ({ id: ++id, name: part, part, used_with, pieces: 1, status: 'available', serial_number: 'T' + String(id).padStart(3, '0'), ...x });
const line = (items, label, h) => gearNeeds(items, h).find(n => n.label.startsWith(label));
const cdjs = [1, 2, 3].map(() => g('device', ['cdj'])), mixer = g('device', ['mixer']), spk = [1, 2].map(() => g('device', ['speaker']));
const rig = [...cdjs, mixer, ...spk];
for (const [l, n] of [['CDJ power', 3], ['CDJ RCA', 3], ['Ethernet, one', 3], ['Ethernet splitter', 1], ['Mixer power', 1], ['Speaker power', 2], ['XLR', 2], ['Power strip', 1]])
  assert.equal(line(rig, l).need, n, l);
assert.equal(line(rig, 'RCA to XLR'), undefined);                       // mixer straight to speakers
assert.equal(line(rig, 'RCA to XLR', 'rca').need, 2);
assert.equal(line(rig, 'Audio interface', 'interface').need, 1);
assert.equal(line([cdjs[0]], 'Ethernet splitter'), undefined);          // one CDJ links to nothing
assert.deepEqual(gearNeeds([]), []);
const spkPower = g('power', ['speaker']);
assert.equal(line([...rig, spkPower], 'CDJ power').have, 0);            // a speaker cable is not a CDJ cable
assert.equal(line([...rig, g('xlr', ['speaker'], { pieces: 2 })], 'XLR').have, 2);
const own = [1, 2, 3].map(() => g('power', ['cdj'])), out = g('power', ['cdj'], { status: 'rented' }), wish = g('power', ['cdj'], { status: 'wishlist' });
const shared = g('ethernet', ['cdj', 'mixer'], { serial_number: 'A0' }), exact = g('ethernet', ['cdj'], { serial_number: 'Z9' }), kase = g('case', ['cdj']);
const add = fillNeeds([cdjs[0]], [out, wish, ...own, shared, exact, kase]);
assert.ok(add.includes(own[0].id) && !add.includes(own[1].id));         // exactly one
assert.ok(!add.includes(out.id) && !add.includes(wish.id));             // never gear we do not have here
assert.ok(add.includes(exact.id) && !add.includes(shared.id));
assert.ok(add.includes(kase.id));                                       // a CDJ always travels in its case
assert.ok(!fillNeeds([mixer], [g('headphones', ['mixer'])]).includes(id)); // optional stays a choice
const wave = () => g('device', ['speaker'], { signal_in: 'xlr_stereo' }), krk = g('device', ['speaker'], { signal_in: 'ts' });
assert.equal(line([wave()], 'XLR').need, 2);                            // one Wave 8 takes left and right
assert.equal(line([wave(), wave()], 'XLR').need, 2);
assert.equal(line([wave(), wave(), wave()], 'XLR').need, 3);
assert.equal(line([krk], 'XLR'), undefined);
assert.equal(line([krk], '1/4 inch').need, 1);
assert.equal(line([krk], 'RCA to XLR', 'rca'), undefined);
assert.equal(line([wave(), krk], 'XLR').need, 2);
assert.ok(needsFor(gearNeeds(rig), 'cdj').every(n => !/Mixer|Speaker/.test(n.label)));   // CDJ view: no mixer power
const mp = g('power', ['mixer']);
assert.ok(!fillNeeds(rig, [mp], 'mixer', 'cdj').includes(mp.id) && fillNeeds(rig, [mp], 'mixer').includes(mp.id));
const w = { name: 'cat5 5ft BLACK', category: 'Wire', used_with: ['cdj'], part: 'ethernet', serial_number: 'W013' };
for (const q of ['cdj', 'CDJs', 'cdj ethernet', 'w013', '']) assert.ok(gearSearch(w, q), q);
assert.ok(!gearSearch(w, 'speaker'));
assert.ok(gearSearch({ name: 'XLR 6ft', used_with: ['speaker', 'mixer'], part: 'xlr' }, 'speakers'));
const iface = g('device', ['interface']), usb = g('usb', ['interface']);
assert.ok([iface.id, usb.id].every(x => fillNeeds([spk[0]], [iface, usb], 'interface').includes(x)));   // one click, both
assert.ok(!fillNeeds([spk[0]], [g('xlr', ['speaker'], { pieces: 2 }), g('xlr', ['speaker'])], 'mixer').includes(id));  // the pair covers it
console.log('gear needs: all passed');
