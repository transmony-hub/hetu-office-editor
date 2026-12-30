// 31 Dec 2026 (OF-60): bridge.js and together.js together, two pages, a line that is moved by hand. The editor here is only a list of what
// it was told; the real one: tests/live. What is checked: the editor never waits for the line where it need not (it takes no
// key while it waits), and nobody's file ever becomes another one because of that.
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import vm from 'node:vm';

const src = (f) => fs.readFileSync(new URL(`../bridge/hetu/${f}`, import.meta.url), 'utf8');
const APP = 'https://app.hetuchat.com';
const tick = (ms = 12) => new Promise((r) => setTimeout(r, ms));
const js = (x) => JSON.parse(JSON.stringify(x));

async function page(me, line, name = 'a.xlsx') {
  const p = { me, told: [], app: [], out: [], closed: [], canSave: false, calls: {} };
  let onApp; let config;
  const parent = { postMessage(m) { if (m.type === 'liveOut') p.out.push(new Uint8Array(m.bytes)); else p.app.push(m); } };
  const api = {
    asc_registerCallback(n, fn) { (p.calls[n] ||= []).push(fn); }, asc_closeCellEditor(cancel) { p.closed.push(cancel); p.cell(0); }, asc_isDocumentCanSave: () => p.canSave,
    getJsApi() { return {}; }, callCommand() {}, asc_Save() { p.fire('asc_onApplyChanges'); }
  };
  p.fire = (n, x) => (p.calls[n] || []).forEach((f) => f(x));
  p.cell = (s) => p.fire('asc_onEditCell', s);
  const files = new Map(); const FS = { mkdir() {}, readdir: () => ['.', '..'], unlink() {}, writeFile(f, b) { files.set(f, b); }, readFile: () => new Uint8Array([1, 2, 3]), isDir: () => false, stat: () => ({}) };
  const win = {
    HETU_OFFICE_APP_ORIGINS: [APP], parent, localStorage: { clear() {} }, sessionStorage: { clear() {} }, navigator: { language: 'en' }, screen: { width: 1400, height: 900 },
    matchMedia: () => ({ matches: false }), location: { href: 'https://e.test/', origin: 'https://e.test' }, console: { error() {}, log() {} },
    addEventListener(t, fn) { if (t === 'message') onApp = fn; }, DocsAPI: { DocEditor: function (id, c) { config = c; this.destroyEditor = () => {}; } },
    document: { currentScript: { src: 'https://e.test/v/b/hetu/bridge.js' }, createElement: () => ({}), querySelector: () => ({ contentWindow: { editorCell: api, addEventListener() {} } }),
      head: { appendChild() { setTimeout(() => { win.Module.FS = FS; win.Module.ccall = () => 0; win.Module.onRuntimeInitialized(); }, 0); } } },
    HetuOfficeAsk: { can: () => true }, URL: Object.assign(function (...a) { return new URL(...a); }, { createObjectURL: () => 'blob:x', revokeObjectURL() {} }), Blob, crypto: globalThis.crypto, atob, btoa,
    setTimeout, clearTimeout, Promise, Date, Math, JSON, Object, Array, String, Number, Uint8Array, DataView, ArrayBuffer, TextEncoder, TextDecoder
  };
  win.window = win; vm.createContext(win); for (const f of ['together.js', 'bridge.js']) vm.runInContext(src(f), win, { filename: f });
  p.tell = (type, x = {}) => onApp({ origin: APP, source: parent, data: { hetuOffice: 1, type, ...x } });
  p.tell('open', { name, bytes: new Uint8Array([80, 75]).buffer, live: { me, id: me, name: me } }); await tick();
  const io = win.HetuOfficeSocketIO(); io.on('message', (m) => p.told.push(js(m))); await tick();
  p.say = (m) => io.emit('message', m); p.say({ type: 'auth', user: {} }); await tick(); config.events.onDocumentReady();
  p.took = () => p.told.splice(0); p.failed = () => p.app.filter((m) => m.type === 'liveFailed').map((m) => m.reason);
  line.pages.push(p); line.log.forEach((e) => line.give(p, e)); await tick(); return p;
}
// The server: takes what the pages gave out (one page or all), numbers it, hands it to everybody.
const wire = () => { const l = { pages: [], seq: 0, log: [], give: (q, e) => q.tell('liveIn', { seq: e.seq, at: 1000 + e.seq, from: e.from, kind: 'msg', bytes: e.b.slice().buffer }) }; l.move = async (...only) => { for (let n = 1; n;) { n = 0; for (const p of only.length ? only : l.pages) for (const b of p.out.splice(0)) { n++; const e = { seq: ++l.seq, from: p.me, b }; l.log.push(e); for (const q of l.pages) l.give(q, e); } await tick(); } }; return l; };
const lock = (id, c, r) => ({ type: 'getLock', block: [{ guid: id, sheetId: 's', type: 1, subType: null, rangeOrObjectId: { c1: c, r1: r, c2: c, r2: r } }] });
const over = (list, x = {}) => ({ type: 'saveChanges', changes: JSON.stringify(list), startSaveChanges: true, endSaveChanges: true, isExcel: true, isCoAuthoring: true, deleteIndex: null, releaseLocks: true, ...x });
const pair = async () => { const l = wire(); const a = await page('a', l); await l.move(); const b = await page('b', l); await l.move(); a.say({ type: 'unLockDocument', unlock: true, deleteIndex: null }); await tick(); await l.move(); a.took(); b.took(); return { l, a, b }; };
const turn = async (l, p) => { p.say({ type: 'isSaveLock' }); await tick(560); await l.move(); p.took(); p.say({ type: 'isSaveLock' }); await tick(); assert.equal(p.took()[0].saveLock, false); };

test('two people: my turn is asked for while the editor goes on; it never waits for the line', async () => {
  const { l, a, b } = await pair();
  a.say({ type: 'isSaveLock' }); await tick(); assert.deepEqual(a.took(), [{ type: 'saveLock', saveLock: true }], 'an answer at once: not now');
  await tick(560); assert.equal(a.out.length, 1); await l.move(); assert.deepEqual(a.took(), [], 'that it is my turn now is not said unasked');
  a.say({ type: 'isSaveLock' }); await tick(); assert.deepEqual(a.took(), [{ type: 'saveLock', saveLock: false }]);
  a.say(over(['x', 'y'])); await tick(); const m = a.took(); assert.deepEqual([m[0].type, m[0].index, m[0].syncChangesIndex], ['unSaveLock', 0, 2], 'handed over: the numbers are known before the line has said so');
  await l.move(); assert.deepEqual(a.took(), [], 'not told twice'); const got = b.took().find((x) => x.type === 'saveChanges'); assert.equal(got.changes.length, 2); assert.equal(got.syncChangesIndex, 2);
  await turn(l, b); b.say(over(['z'])); await tick(); assert.deepEqual(b.took().map((x) => [x.index, x.syncChangesIndex]), [[2, 3]]); await l.move(); assert.deepEqual([a.failed(), b.failed()], [[], []]);
});
test('a turn that the editor does not use is given back', async () => {
  const { l, a, b } = await pair(); a.say({ type: 'isSaveLock' }); await tick(560); await l.move();
  b.say({ type: 'isSaveLock' }); await tick(560); assert.equal(b.out.length, 0, 'Ben waits: it is known to be Anna\'s turn'); await tick(1100); assert.equal(a.out.length, 1); await l.move(); a.took();
  await turn(l, b); assert.deepEqual([a.failed(), b.failed()], [[], []]);
});
test('a cell is given at once; rows wait for the answer; a cell that is known to be somebody else\'s is not given', async () => {
  const { l, a, b } = await pair();
  a.cell(1); a.say(lock('g1', 1, 1)); await tick(); assert.equal(a.took()[0].locks.g1.user, 'a1'); await l.move(); assert.equal(a.took().filter((m) => m.locks.g1).length, 0, 'not told twice');
  assert.equal(b.took()[0].locks.g1.user, 'a1'); b.say(lock('g2', 1, 1)); await tick(); assert.deepEqual(b.took(), []); await l.move(); assert.equal(b.took()[0].locks.g2.user, 'a1');
  const row = lock('g3', 5, 5); row.block[0].subType = 4; b.say(row); await tick(); assert.deepEqual(b.took(), []); await l.move(); assert.equal(b.took()[0].locks.g3.user, 'b2');
});
test('the same cell at one moment: the later one, still typing, has his cell closed without its value', async () => {
  const { l, a, b } = await pair(); a.cell(1); b.cell(1); a.say(lock('g1', 1, 1)); b.say(lock('g2', 1, 1)); await tick(); b.took();
  await l.move(a); await l.move(b); assert.deepEqual(b.closed, [true]); assert.deepEqual(a.closed, []); assert.equal(b.took().some((m) => m.locks && m.locks.g2), false); assert.deepEqual([a.failed(), b.failed()], [[], []]);
});
test('... and when he has left the cell already, or is in the next one, his file is opened again; nothing of it was handed over', async () => {
  for (const next of [false, true]) {
    const { l, a, b } = await pair(); await turn(l, b); // it is even his turn
    b.say(over([])); await tick(); await l.move(); b.took(); b.say({ type: 'isSaveLock' }); await tick(560); await l.move(); b.took();
    b.cell(1); b.say(lock('g2', 1, 1)); a.cell(1); a.say(lock('g1', 1, 1)); await tick(); b.cell(0); if (next) b.cell(1); b.took();
    b.say({ type: 'isSaveLock' }); await tick(); assert.equal(b.took()[0].saveLock, true, 'not before the word about the cell');
    const n = l.log.length; await l.move(a); await l.move(b); assert.deepEqual(b.failed(), ['again']); assert.deepEqual(a.failed(), []);
    assert.ok(!l.log.slice(n).some((x) => new TextDecoder().decode(x.b).includes('saveChanges')));
  }
});
test('no "Ask Hetu" while several people have the file open', async () => {
  const { a } = await pair(); assert.equal(a.app.find((m) => m.type === 'opened').ask, undefined); assert.equal(a.app.find((m) => m.type === 'opened').live, '1');
  a.tell('askRead', { id: 'q' }); await tick(); assert.deepEqual(a.app.filter((m) => m.type.startsWith('ask')).map((m) => [m.type, m.reason]), [['askFailed', 'format']]);
});
