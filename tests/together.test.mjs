// 30 Dec 2026 (OF-60): the rules of bridge/hetu/together.js, without a browser. The real editor: tests/live.
import test from 'node:test';
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
const Room = createRequire(import.meta.url)('../bridge/hetu/together.js');

// Every person has a Room of their own; all of them take the same messages.
const world = (kind = 'word', names = ['a', 'b']) => {
  const heard = {}; const rooms = {}; let seq = 0;
  for (const n of [...names, 'watch']) rooms[n] = new Room({ kind, emit: (to, m) => { if (to === n) (heard[n] ||= []).push(m); } });
  const put = (from, data, at = 1000 + seq, k = 'msg') => { seq++; for (const r of Object.values(rooms)) r.take({ seq, at, from, kind: k, data: JSON.parse(JSON.stringify(data || null)) }); };
  const m = (from, d, at) => put(from, { t: 'm', d }, at);
  const join = (from, view = false, print = 'p') => put(from, { t: 'join', user: { id: from.slice(0, 1), name: from.toUpperCase() }, view, print });
  const take = (n) => { const x = heard[n] || []; heard[n] = []; return x; };
  const same = () => { const pic = (r) => JSON.stringify([r.changes, r.locks, r.people, r.saveLock, r.waitFor, r.waiting, r.past, r.refused, r.changedAt]); for (const r of Object.values(rooms)) assert.equal(pic(r), pic(rooms.watch)); };
  return { put, m, join, take, rooms, same, seq: () => seq };
};
const save = (list, x = {}) => ({ type: 'saveChanges', changes: JSON.stringify(list), startSaveChanges: true, endSaveChanges: true, deleteIndex: null, releaseLocks: true, ...x });
const types = (l) => l.map((x) => x.type);

test('the first person is in at once; the second waits until the first has handed over what was typed alone', () => {
  const w = world(); w.join('a');
  assert.deepEqual(types(w.take('a')), ['auth']);
  w.m('a', { type: 'isSaveLock' }); w.m('a', save(['one', 'two'])); w.take('a');
  w.join('b');
  assert.deepEqual(types(w.take('b')), ['waitAuth']);
  assert.equal(w.take('a')[0].waitAuth, true);
  w.m('a', { type: 'unLockDocument', unlock: true, deleteIndex: 1 }); // "two" was taken back
  const b = w.take('b'); assert.deepEqual(types(b), ['authChanges', 'auth']);
  assert.deepEqual(b[0].changes.map((c) => c.change), ['"one"']); assert.equal(b[1].participants.length, 2);
  assert.notEqual(b[1].participants[0].indexUser, b[1].participants[1].indexUser); w.same();
});
test('the first person leaves while the second waits: the second is in', () => {
  const w = world(); w.join('a'); w.join('b'); w.take('b'); w.put('a', null, 5, 'leave');
  assert.ok(types(w.take('b')).includes('auth')); w.same();
});
test('a third person who comes while the second waits comes after them', () => {
  const w = world('word', ['a', 'b', 'c']); w.join('a'); w.join('b'); w.join('c'); assert.deepEqual(w.take('c'), []);
  w.m('a', { type: 'isSaveLock' }); w.m('a', save(['x'], { unlock: true }));
  assert.ok(types(w.take('b')).includes('auth')); assert.ok(types(w.take('c')).includes('auth')); assert.equal(w.rooms.a.people.length, 3); w.same();
});
test('one hands over at a time; the change numbers are the same for all', () => {
  const w = world(); w.join('a'); w.join('b'); w.m('a', { type: 'unLockDocument', unlock: true }); w.take('a'); w.take('b');
  w.m('a', { type: 'isSaveLock' }); w.m('b', { type: 'isSaveLock' });
  assert.equal(w.take('a').at(-1).saveLock, false); assert.equal(w.take('b').at(-1).saveLock, true);
  w.m('b', save(['not allowed'])); assert.deepEqual(types(w.take('b')), ['hetuLost']); assert.equal(w.rooms.a.changes.length, 0);
  w.m('a', save(['1', '2']));
  assert.deepEqual(w.take('a').map((x) => [x.type, x.index, x.syncChangesIndex]), [['unSaveLock', 0, 2]]);
  const got = w.take('b')[0]; assert.equal(got.type, 'saveChanges'); assert.equal(got.changesIndex, 2); assert.equal(got.changes.length, 2); w.same();
});
test('a big change in parts counts only as a whole; half of it is nothing when the person goes', () => {
  const w = world(); w.join('a'); w.join('b'); w.m('a', { type: 'unLockDocument', unlock: true }); w.take('a'); w.take('b');
  w.m('a', { type: 'isSaveLock' }); w.m('a', save(['1'], { endSaveChanges: false }));
  assert.equal(w.take('a').at(-1).type, 'savePartChanges'); assert.deepEqual(w.take('b'), []);
  w.m('a', save(['2'], { startSaveChanges: false })); assert.equal(w.take('b')[0].changes.length, 2);
  w.m('a', { type: 'isSaveLock' }); w.m('a', save(['3'], { endSaveChanges: false })); w.put('a', null, 9, 'leave');
  assert.equal(w.rooms.b.changes.length, 2); w.m('b', { type: 'isSaveLock' }); assert.equal(w.take('b').at(-1).saveLock, false); w.same();
});
test('the save lock of somebody who does not answer ends after a minute', () => {
  const w = world(); w.join('a'); w.join('b'); w.m('a', { type: 'unLockDocument', unlock: true }); w.m('a', { type: 'isSaveLock' }, 100000);
  w.m('b', { type: 'isSaveLock' }, 130000); assert.equal(w.take('b').at(-1).saveLock, true);
  w.m('b', { type: 'isSaveLock' }, 160000); assert.equal(w.take('b').at(-1).saveLock, false);
});
const cellAt = (c, r, guid, c2 = c, r2 = r) => ({ sheetId: 's1', type: 1, subType: null, guid, rangeOrObjectId: { c1: c, r1: r, c2, r2 } });
const ready = (kind) => { const w = world(kind); w.join('a'); w.join('b'); w.m('a', { type: 'unLockDocument', unlock: true }); w.take('a'); w.take('b'); return w; };
test('sheets: the second person who wants the same cells is refused, hears who has them, and hears when they are free', () => {
  const w = ready('cell');
  w.m('a', { type: 'getLock', block: [cellAt(1, 1, 'g1', 3, 3)], seen: 3 }); w.take('a'); w.take('b');
  w.m('b', { type: 'getLock', block: [cellAt(2, 2, 'g2')], seen: 3 });
  const no = w.take('b')[0]; assert.equal(no.hetuRefused, true); assert.equal(no.locks.g2.user, 'a1'); assert.deepEqual(w.take('a'), []);
  w.m('b', { type: 'getLock', block: [cellAt(8, 8, 'g3')], seen: 3 }); assert.equal(w.take('b')[0].locks.g3.user, 'b2'); w.take('a');
  w.m('a', { type: 'isSaveLock' }); w.m('a', save(['x'])); const s = w.take('b').at(-1);
  assert.deepEqual(s.locks.map((l) => l.block.guid).sort(), ['g1', 'g2']); assert.equal(w.rooms.a.refused.length, 0);
  // He has been given that change: now he may.
  w.m('b', { type: 'getLock', block: [cellAt(2, 2, 'g4')], seen: w.seq() }); assert.equal(w.take('b')[0].locks.g4.user, 'b2'); w.same();
});
test('asked before he had been given the other person\'s change of that cell: refused, and free again at once', () => {
  const w = ready('cell'); const seen = w.seq();
  w.m('a', { type: 'getLock', block: [cellAt(1, 1, 'g1')], seen }); w.m('a', { type: 'isSaveLock' }); w.m('a', save(['x'])); w.take('b');
  w.m('b', { type: 'getLock', block: [cellAt(1, 1, 'g2')], seen }); assert.deepEqual(types(w.take('b')), ['getLock', 'releaseLock']); assert.deepEqual(Object.keys(w.rooms.b.locks), []); w.same();
});
test('sheets: a row put in above moves the lock of the other person', () => {
  const w = ready('cell'); w.m('b', { type: 'getLock', block: [cellAt(1, 5, 'g')], seen: 3 });
  w.m('a', { type: 'isSaveLock' }); w.m('a', save(['row'], { isExcel: true, isCoAuthoring: true, excelAdditionalInfo: JSON.stringify({ indexCols: null, indexRows: { s1: { _arrElements: [{ _recalcType: 1, _position: 2, _count: 1, m_bIsSaveIndex: false }] } } }) }));
  assert.equal(w.rooms.a.locks.g.block.rangeOrObjectId.r1, 6); w.same();
});
test('slides: a text box of a slide that somebody else has taken is refused; another slide is not', () => {
  const w = ready('slide');
  w.m('a', { type: 'getLock', block: [{ type: 2, val: 'S1', guid: 'S1' }], seen: 3 }); w.take('b');
  w.m('b', { type: 'getLock', block: [{ type: 1, slideId: 'S1', objId: 'o', guid: 'o' }], seen: 4 }); assert.equal(w.take('b')[0].hetuRefused, true);
  w.m('b', { type: 'getLock', block: [{ type: 1, slideId: 'S2', objId: 'o2', guid: 'o2' }], seen: 4 }); assert.equal(w.take('b')[0].locks.o2.user, 'b2');
});
test('docs: the same paragraph setting is one person\'s at a time', () => {
  const w = ready('word'); w.m('a', { type: 'getLock', block: ['p1'], seen: 3 }); w.m('b', { type: 'getLock', block: ['p1'], seen: 3 });
  assert.equal(w.take('b').at(-1).locks.p1.user, 'a1'); w.put('a', null, 9, 'leave'); assert.ok(w.take('b').some((x) => x.type === 'releaseLock' && x.locks[0].block === 'p1')); w.same();
});
test('another opened file: refused, and the others notice nothing', () => {
  const w = world(); w.join('a'); w.take('a'); w.join('b', false, 'other'); assert.deepEqual(types(w.take('b')), ['hetuDiffers']); assert.deepEqual(w.take('a'), []); assert.equal(w.rooms.a.people.length, 1);
});
test('somebody who has left, or was never in, changes nothing', () => {
  const w = world(); w.join('a'); w.put('a', null, 5, 'leave'); w.m('a', { type: 'isSaveLock' }); w.m('a', save(['x'])); w.m('x', save(['y'])); assert.equal(w.rooms.b.changes.length, 0); w.same();
});
test('random runs of 4 people and 20,000 messages: every Room is always the same, no lock is held by two or by nobody', () => {
  let z = 7; const rnd = (n) => { z = (z * 1103515245 + 12345) & 0x7fffffff; return z % n; };
  for (const kind of ['word', 'cell', 'slide']) {
    const names = ['a', 'b', 'c', 'd']; const w = world(kind, names); const inside = new Set(); let gen = 0; const id = {};
    for (let i = 0; i < 6700; i++) {
      const n = names[rnd(4)];
      if (!inside.has(n)) { if (rnd(5) === 0) { id[n] = n; if (!w.rooms.a.person(n)) { w.join(n); inside.add(n); } } continue; }
      const block = kind === 'word' ? [`p${rnd(5)}`] : kind === 'cell' ? [cellAt(rnd(5), rnd(5), `g${gen++}`)] : [{ type: 1, slideId: `S${rnd(2)}`, objId: `o${rnd(4)}`, guid: `o${rnd(4)}` }];
      switch (rnd(9)) {
        case 0: case 1: w.m(n, { type: 'isSaveLock' }, 1000 * i); break;
        case 2: w.m(n, save(['c' + i], { unlock: rnd(2) === 0, releaseLocks: rnd(3) > 0 }), 1000 * i); break;
        case 3: w.m(n, { type: 'unSaveLock' }, 1000 * i); break;
        case 4: case 5: case 6: w.m(n, { type: 'getLock', block, seen: Math.max(0, w.seq() - rnd(12)) }, 1000 * i); break;
        case 7: w.m(n, { type: 'unLockDocument', unlock: true, releaseLocks: true, isSave: rnd(2) === 0 }, 1000 * i); break;
        default: if (rnd(12) === 0) { w.put(n, null, 1000 * i, 'leave'); inside.delete(n); }
      }
      if (i % 50 === 0) {
        w.same(); const r = w.rooms.watch; const l = Object.values(r.locks);
        for (const x of l) { assert.ok(r.person(x.from), 'held by somebody who is here'); for (const y of l) assert.ok(x === y || x.from === y.from || !r.meets(x.block, y.block), 'two people in one place'); }
        assert.ok(!r.waitFor || r.person(r.waitFor));
      }
    }
    assert.ok(w.rooms.watch.changes.length > 200, kind + w.rooms.watch.changes.length);
  }
});
