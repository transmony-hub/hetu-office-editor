// 29 Dec 2026 ("Ask Hetu"): bridge/hetu/ask.js and its messages in bridge.js, with a small stand-in for the editor's
// document functions. The same code is checked on the real engine by tests/engine/ask.engine.mjs.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import vm from 'node:vm';

const read = (f) => fs.readFileSync(new URL(`../bridge/hetu/${f}`, import.meta.url), 'utf8');
const APP = 'https://app.hetuchat.com';
const tick = (ms = 5) => new Promise((r) => setTimeout(r, ms));

// A document of plain paragraphs, one run each, with undo and redo.
function engine(lines) {
  const doc = { ps: lines.map((t) => ({ t })) };
  const past = []; const future = [];
  const snap = () => JSON.stringify(doc.ps);
  const run = (p) => ({ GetClassType: () => 'run', GetText: () => p.t, ClearContent() { p.t = ''; }, AddText(x) { p.t += x; }, AddLineBreak() { p.t += '\n'; }, ToJSON: () => JSON.stringify({ content: p.odd ? [p.t, { type: 'drawing' }] : [p.t] }) });
  const para = (p) => ({ p, GetText: () => p.t + '\r\n', GetInternalId: () => 'x', GetStyle: () => null, GetNumbering: () => null, GetParentTableCell: () => null, GetElementsCount: () => 1, GetElement: () => run(p),
    Copy: () => para({ ...p }), Delete() { doc.ps.splice(doc.ps.indexOf(p), 1); }, InsertParagraph(n, where) { doc.ps.splice(doc.ps.indexOf(p) + (where === 'after' ? 1 : 0), 0, n.p); }, SetStyle() {} });
  const Api = { GetDocument: () => ({ GetAllParagraphs: () => doc.ps.map(para), GetElementsCount: () => doc.ps.length, GetRangeBySelect: () => null, GetStyle: () => null }), CreateParagraph: () => para({ t: '' }) };
  const api = {
    commands: 0, breakNext: false, getJsApi: () => Api,
    callCommand(code, recalc, done) {
      api.commands++; past.push(snap());
      let r;
      if (api.breakNext) { doc.ps[0].t = 'half'; r = 'broken'; } else r = vm.runInNewContext(code, { Api });
      if (snap() === past.at(-1)) past.pop();
      setTimeout(() => done(r), 0);
    },
    Undo() { if (past.length) { future.push(snap()); doc.ps = JSON.parse(past.pop()); } },
    Redo() { if (future.length) { past.push(snap()); doc.ps = JSON.parse(future.pop()); } },
    asc_nativeGetFile: () => 'BIN',
  };
  return { api, doc, past, texts: () => doc.ps.map((p) => p.t) };
}

async function page(lines = ['Dear Ms Rao,', 'The price is 100.00 GBP each.'], { withAsk = true, name = 'offer.docx' } = {}) {
  const e = engine(lines); const sent = []; const listeners = []; let config = null;
  const parent = { postMessage(msg, origin) { sent.push({ msg, origin }); } };
  const win = {
    HETU_OFFICE_APP_ORIGINS: [APP], HETU_OFFICE_BUILD: {}, parent, localStorage: { clear() {} }, sessionStorage: { clear() {} }, navigator: { languages: ['en'] }, screen: { width: 1400, height: 900 }, matchMedia: () => ({ matches: false }),
    location: { href: 'https://ed.example/index.html', origin: 'https://ed.example' }, console: { error() {} }, addEventListener(t, f) { if (t === 'message') listeners.push(f); },
    DocsAPI: { DocEditor: function (id, c) { config = c; this.destroyEditor = () => {}; } },
    document: { currentScript: { src: 'https://ed.example/v/1/hetu/bridge.js' }, querySelector: () => ({ contentWindow: { editor: e.api, addEventListener() {} } }), createElement: () => ({}),
      head: { appendChild() { setTimeout(() => { const files = new Map(); const m = win.Module; m.FS = { mkdir() {}, writeFile: (p, d) => files.set(p, d), readFile: () => new Uint8Array([1]), unlink() {}, readdir: () => [], stat: () => ({}), isDir: () => false }; m.ccall = () => 0; m.onRuntimeInitialized(); }, 0); } } },
    URL, Blob, crypto: globalThis.crypto, setTimeout, clearTimeout, Promise, Date, Math, JSON, Object, Array, String, Number, Uint8Array, ArrayBuffer, TextEncoder, TextDecoder,
  };
  win.window = win; vm.createContext(win);
  if (withAsk) vm.runInContext(read('ask.js'), win);
  vm.runInContext(read('bridge.js'), win);
  const say = (data) => { for (const f of listeners) f({ origin: APP, source: parent, data: { hetuOffice: 1, ...data } }); };
  say({ type: 'open', name, bytes: new Uint8Array([80, 75, 3, 4]).buffer });
  await tick(); config.events.onDocumentReady();
  const ask = async (type, id, body) => { sent.length = 0; say({ type, id, ...(body && { bytes: new TextEncoder().encode(JSON.stringify(body)).buffer }) }); await tick(); return sent.map((s) => s.msg).find((m) => m.type.startsWith('ask')); };
  return { ...e, sent, say, ask, win, opened: () => sent.map((s) => s.msg).find((m) => m.type === 'opened') };
}

test('"opened" says ask: "1" only when this build can do it', async () => {
  assert.equal((await page()).opened().ask, '1');
  assert.equal((await page(undefined, { withAsk: false })).opened().ask, undefined);
  assert.equal((await page(undefined, { name: 'x.pdf' })).opened()?.ask, undefined);
});

test('askRead gives the text and changes nothing (no command, no undo step)', async () => {
  const p = await page();
  const m = await p.ask('askRead', 'q1');
  assert.equal(m.type, 'askText'); assert.equal(m.id, 'q1');
  assert.deepEqual(JSON.parse(new TextDecoder().decode(new Uint8Array(m.bytes))), { kind: 'docs', from: 0, count: 2, parts: [{ t: 'Dear Ms Rao,' }, { t: 'The price is 100.00 GBP each.' }] });
  assert.equal(p.api.commands, 0); assert.equal(p.past.length, 0);
});

test('askApply is one step; askUndo takes back exactly that, and only while nothing else changed', async () => {
  const p = await page();
  const ops = [{ op: 'insert', after: 1, text: 'Delivery is free of charge.' }, { op: 'replace', at: 1, text: 'The price is 90.00 GBP each.', was: 'The price is 100.00 GBP each.' }];
  assert.equal((await p.ask('askUndo', 'u0')).reason, 'changed', 'nothing to take back yet');
  assert.equal((await p.ask('askApply', 'a1', { ops })).type, 'askDone');
  assert.deepEqual(p.texts(), ['Dear Ms Rao,', 'The price is 90.00 GBP each.', 'Delivery is free of charge.']);
  assert.equal(p.past.length, 1);
  assert.equal((await p.ask('askUndo', 'u1')).type, 'askDone');
  assert.deepEqual(p.texts(), ['Dear Ms Rao,', 'The price is 100.00 GBP each.']);
  await p.ask('askApply', 'a2', { ops });
  p.doc.ps[0].t = 'Dear Asha,'; // the person went on typing
  assert.equal((await p.ask('askUndo', 'u2')).reason, 'changed');
  assert.equal(p.texts()[2], 'Delivery is free of charge.', 'their work and ours stay');
});

test('the file says something else by now, or holds a picture there: nothing is changed', async () => {
  const p = await page();
  assert.equal((await p.ask('askApply', 'a', { ops: [{ op: 'insert', after: 0, text: 'x' }, { op: 'replace', at: 1, text: 'y', was: 'old' }] })).reason, 'changed');
  p.doc.ps[1].odd = true;
  assert.equal((await p.ask('askApply', 'b', { ops: [{ op: 'replace', at: 1, text: 'y', was: 'The price is 100.00 GBP each.' }] })).reason, 'special');
  // Review, 30 Dec 2026: nor is the paragraph with the picture taken out.
  assert.equal((await p.ask('askApply', 'c', { ops: [{ op: 'delete', at: 1, was: 'The price is 100.00 GBP each.' }] })).reason, 'special');
  assert.equal(p.texts().length, 2);
  p.doc.ps[1].odd = false; assert.equal((await p.ask('askApply', 'd', { ops: [{ op: 'delete', at: 1, was: 'The price is 100.00 GBP each.' }] })).type, 'askDone');
});

test('a change that stops half way is taken back at once', async () => {
  const p = await page(); p.api.breakNext = true;
  assert.equal((await p.ask('askApply', 'a', { ops: [{ op: 'insert', after: 0, text: 'x' }] })).reason, 'failed');
  assert.deepEqual(p.texts(), ['Dear Ms Rao,', 'The price is 100.00 GBP each.']);
});

test('only plain changes are taken; what comes from the app never runs as code', async () => {
  const p = await page(); const { cleanOps, safeFormula } = p.win.HetuOfficeAsk;
  for (const bad of [[], null, [{ op: 'run', code: 'alert(1)' }], [{ op: 'insert', after: -2, text: 'x' }], [{ op: 'insert', after: 0.5, text: 'x' }], [{ op: 'replace', at: 0, text: 'x' }], [{ op: 'insert', after: 0, text: 'x'.repeat(6001) }], Array(61).fill({ op: 'insert', after: 0, text: 'x' })]) assert.equal(cleanOps('docx', bad), null, JSON.stringify(bad)?.slice(0, 60));
  assert.equal(cleanOps('xlsx', [{ op: 'set', cell: 'A1:B2', value: '1', was: '' }]), null);
  const evil = '"); throw 1; ("\u2028</script>';
  assert.equal((await p.ask('askApply', 'a', { ops: [{ op: 'insert', after: 1, text: evil }] })).type, 'askDone');
  assert.equal(p.texts()[2], evil);
  for (const ok of ['=SUM(B2:B3)', '-5', '+44 20', '12.5%', 'Together', '=B2*0.2', '=IF(A1="x",1,0)']) assert.equal(safeFormula(ok), true, ok);
  for (const no of ['=WEBSERVICE("https://x")', '=HYPERLINK("http://x","y")', '=IMPORTRANGE("a","b")', "=cmd|' /C calc'!A0", '@SUM(1)', "='[other.xlsx]S'!A1", '= webservice ("x")', '+HYPERLINK("a")', '=IMAGE("https://x")']) assert.equal(safeFormula(no), false, no);
});

test('closed, no id, or an unknown address: no text leaves the editor', async () => {
  const p = await page();
  p.sent.length = 0; p.say({ type: 'askRead' }); await tick(); assert.equal(p.sent.length, 0);
  p.say({ type: 'close' }); assert.equal((await p.ask('askRead', 'q')).reason, 'closed');
});
