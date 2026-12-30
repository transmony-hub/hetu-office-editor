// 29 Dec 2026 ("Ask Hetu"): bridge/hetu/ask.js on the REAL ONLYOFFICE engine (its public source, not minified), in Chrome.
// Not part of `node --test tests/*.mjs`: it needs the engine's source and a browser. Run by hand after a change of ask.js:
//   SDKJS_DIR=<checkout of ONLYOFFICE/sdkjs at the tag in UPSTREAM.env> PLAYWRIGHT_FROM=<folder with node_modules/playwright-core> \
//   CHROME=/usr/bin/google-chrome node tests/engine/ask.engine.mjs
import assert from 'node:assert/strict';
import fs from 'node:fs';
import http from 'node:http';
import path from 'node:path';
import { createRequire } from 'node:module';

const ROOT = path.resolve(process.env.SDKJS_DIR || '');
if (!process.env.SDKJS_DIR || !fs.existsSync(path.join(ROOT, 'configs/word.json'))) { console.log('SDKJS_DIR is not set: not run'); process.exit(2); }
const { chromium } = createRequire(path.join(path.resolve(process.env.PLAYWRIGHT_FROM || '.'), 'x.js'))('playwright-core');
const HELP = {
  word: ['tests/word/common/common', 'tests/word/common/editor', 'tests/word/common/document', 'tests/word/common/measurer'],
  cell: ['cell/document/empty', 'tests/cell/shortcuts/measurer', 'tests/cell/shortcuts/events', 'tests/cell/shortcuts/workbook', 'tests/cell/js-api/common'],
  slide: ['tests/slide/common/editor', 'tests/slide/common/demonstrationManager', 'tests/slide/common/thumbnails', 'tests/slide/common/presentation', 'tests/slide/common/measurer'],
};
const list = (k) => { const c = JSON.parse(fs.readFileSync(`${ROOT}/configs/${k}.json`, 'utf8')).sdk; return [...c.min, ...c.common].map((f) => '/' + f.replace(/^(\.\.\/)+/, '')).map((f) => (k === 'slide' && f.includes('TableId.js') ? '/tests/slide/common/common.js' : f)); };
const srv = http.createServer((q, r) => {
  const u = new URL(q.url, 'http://x');
  if (u.pathname === '/page') {
    const k = u.searchParams.get('k');
    r.setHeader('content-type', 'text/html');
    return r.end(`<!doctype html><meta charset="utf-8"><body><div id="editor_sdk"></div><script>window.QUnit={module(){},test(){},testStart(){}};</script>${['/vendor/jquery.min.js', '/vendor/xregexp-all-min.js', ...list(k), ...HELP[k].map((x) => `/${x}.js`), '/ask.js'].map((x) => `<script src="${x}"></script>`).join('\n')}</body>`);
  }
  const f = u.pathname === '/ask.js' ? new URL('../../bridge/hetu/ask.js', import.meta.url) : path.join(ROOT, path.normalize(u.pathname));
  if (!fs.existsSync(f)) { r.statusCode = 404; return r.end(); }
  r.setHeader('content-type', 'text/javascript'); r.end(fs.readFileSync(f));
});
await new Promise((ok) => srv.listen(0, '127.0.0.1', ok));
const browser = await chromium.launch({ executablePath: process.env.CHROME || undefined, args: ['--no-sandbox', '--disable-background-networking', '--disable-component-update', '--disable-sync', '--no-first-run'] });
const open = async (k) => { const p = await browser.newPage(); await p.goto(`http://127.0.0.1:${srv.address().port}/page?k=${k}`, { waitUntil: 'load', timeout: 120000 }); return p; };
let n = 0; const ok = (name) => { n++; console.log('ok', name); };

const w = await open('word');
const docs = await w.evaluate(() => {
  const E = AscTest.Editor; const A = HetuOfficeAsk; const W = AscBuilder.Word.Api; const P = AscCommon.DocumentEditorApi.prototype;
  for (const k of Object.getOwnPropertyNames(P)) if (/^(sync_|_?on|asc_on)/i.test(k) && !(k in E)) E[k] = () => {};
  E.getJsApi = () => W; window.g_asc_plugins = { api: E }; for (const k of Object.keys(W)) if (typeof W[k] === 'function' && !(k in E)) E[k] = W[k].bind(E);
  let D;
  const start = () => { AscTest.CreateLogicDocument(); AscCommon.History.Clear(); AscTest.ClearDocument(); D = AscTest.GetLogicDocument(); E.getLogicDocument = () => D; };
  const doc = () => W.GetDocument();
  const add = (runs, style) => { const q = W.CreateParagraph(); for (const [t, bold] of runs) { const r = W.CreateRun(); r.AddText(t); if (bold) r.SetBold(true); q.AddElement(r); } if (style) q.SetStyle(doc().GetStyle(style)); doc().Push(q); return q; };
  const apply = (ops) => { const c = A.cleanOps('docx', ops); if (!c) return 'refused'; D.StartAction(AscDFH.historydescription_BuilderScript); const r = AscCommon.safePluginEval(A.applyScript('docx', c)); D.Recalculate(); D.FinalizeAction(); return r; };
  const read = () => JSON.parse(A.read('docx', W)); const lines = () => read().parts.map((x) => (x.h ? '#' : x.b ? '*' : '') + x.t);
  const runs = (q) => Array.from({ length: q.GetElementsCount() }, (_, i) => q.GetElement(i)).filter((x) => x.GetClassType() === 'run' && x.GetText()).map((x) => x.GetText() + (x.GetTextPr().GetBold() ? '!' : ''));
  const o = {};
  start(); add([['Offer for Rose Trading']], 'Heading 1'); add([['Dear Ms Rao,']]); add([['Thank you for your '], ['enquiry', true], ['. We can deliver 20 chairs.']]); add([['The price is 100.00 GBP each.']]); AscCommon.History.Clear();
  const before = JSON.stringify(read());
  o.read = lines(); o.quiet = AscCommon.History.Is_Clear ? AscCommon.History.Is_Clear() : true;
  o.apply = apply([{ op: 'insert', after: 3, text: 'Delivery is free of charge for orders above 1,000 GBP.' }, { op: 'insert', after: 3, text: 'Kind regards' }, { op: 'replace', at: 2, text: 'Thank you for your enquiry. We can deliver 25 chairs.', was: 'Thank you for your enquiry. We can deliver 20 chairs.' }, { op: 'insert', after: 1, style: 'bullet', text: 'A point' }, { op: 'delete', at: 1, was: 'Dear Ms Rao,' }]);
  o.after = lines(); o.runs = runs(doc().GetAllParagraphs().find((q) => q.GetText().startsWith('Thank')));
  D.Document_Undo(); o.undone = JSON.stringify(read()) === before;
  o.changed = apply([{ op: 'insert', after: 0, text: 'x' }, { op: 'replace', at: 1, text: 'x', was: 'something else' }]); o.same = JSON.stringify(read()) === before;
  // A link: the words before it may change, the link stays; a change inside it is refused.
  start(); const l = add([['See our site: hetuchat.com']]); l.GetRange(14, 25).AddHyperlink('https://hetuchat.com', 'x'); o.linkKinds = Array.from({ length: l.GetElementsCount() }, (_, i) => l.GetElement(i)?.GetClassType()); const lt = read().parts.find((x) => x.t.startsWith('See')); const li = read().parts.findIndex((x) => x.t.startsWith('See')); o.linkText = lt && lt.t;
  o.linkBefore = apply([{ op: 'replace', at: li, text: lt.t.replace('our site', 'our new site'), was: lt.t }]); const lt2 = read().parts[li].t; o.linkAfter = lt2; o.linkInside = apply([{ op: 'replace', at: li, text: lt2.replace('hetuchat', 'other'), was: lt2 }]);
  // A picture in the paragraph.
  start(); const pic = add([['Our logo: ']]); const sh = W.CreateShape('rect', 36000 * 20, 36000 * 20, W.CreateNoFill(), W.CreateStroke(0, W.CreateNoFill())); pic.AddDrawing(sh);
  const at = read().parts.findIndex((x) => x.t.startsWith('Our logo')); const t = read().parts[at];
  o.picture = apply([{ op: 'replace', at, text: 'Our new logo: ', was: t.t }]); o.pictureThere = doc().GetAllDrawingObjects().length;
  o.nextToPicture = apply([{ op: 'insert', after: at, text: 'Below the logo' }]); o.pictureOnce = doc().GetAllDrawingObjects().length;
  // Review, 30 Dec 2026: a paragraph that holds only a picture reads as an empty line; "remove the empty lines" never takes the picture.
  start(); add([['Above']]); const only = add([]); only.AddDrawing(W.CreateShape('rect', 36000 * 20, 36000 * 20, W.CreateNoFill(), W.CreateStroke(0, W.CreateNoFill()))); add([]); add([['Below']]);
  const holder = doc().GetAllParagraphs().findIndex((q) => q.GetAllDrawingObjects && q.GetAllDrawingObjects().length > 0); const blank = read().parts.findIndex((x, i) => i > holder && !x.t);
  o.alone = [read().parts[holder].t, apply([{ op: 'delete', at: holder, was: read().parts[holder].t }, { op: 'delete', at: blank, was: '' }]), doc().GetAllDrawingObjects().length, read().parts.length];
  o.blank = [apply([{ op: 'delete', at: blank, was: '' }]), read().parts.length];
  start(); add([['Above']]); const gone = add([['See our site: hetuchat.com']]); gone.GetRange(14, 25).AddHyperlink('https://hetuchat.com', 'x'); const gi = read().parts.findIndex((x) => x.t.startsWith('See'));
  o.linkLine = [apply([{ op: 'delete', at: gi, was: read().parts[gi].t }]), lines().some((x) => x.startsWith('See'))];
  // An empty file, Arabic, Hindi, a line break.
  start(); add([]); o.empty = apply([{ op: 'insert', after: 0, text: 'مرحبا\nनमस्ते' }]); o.emptyText = lines().filter(Boolean);
  // A long file: cut, and said so.
  start(); for (let i = 0; i < 900; i++) add([[`Line ${i} with some words in it to fill the page`]]); const L = read(); o.long = [L.parts.length < L.count, L.from];
  // A table: a cell's only paragraph is emptied, never taken out.
  start(); add([['Before']]); const tb = W.CreateTable(2, 1); doc().Push(tb); tb.GetCell(0, 0).GetContent().GetElement(0).AddText('Chairs'); const ti = read().parts.findIndex((x) => x.t === 'Chairs');
  o.cell = read().parts[ti].c; o.cellDelete = apply([{ op: 'delete', at: ti, was: 'Chairs' }]); o.cellAfter = read().parts[ti].t;
  return o;
});
assert.deepEqual(docs.read.filter(Boolean), ['#Offer for Rose Trading', 'Dear Ms Rao,', 'Thank you for your enquiry. We can deliver 20 chairs.', 'The price is 100.00 GBP each.']); ok('docs: read');
assert.equal(docs.apply, 'ok'); assert.deepEqual(docs.after.filter(Boolean), ['#Offer for Rose Trading', '*A point', 'Thank you for your enquiry. We can deliver 25 chairs.', 'The price is 100.00 GBP each.', 'Delivery is free of charge for orders above 1,000 GBP.', 'Kind regards']); ok('docs: insert, replace, delete');
assert.deepEqual(docs.runs, ['Thank you for your ', 'enquiry!', '. We can deliver 25 chairs.']); ok('docs: the bold word stays bold');
assert.equal(docs.undone, true); ok('docs: one undo brings everything back');
assert.deepEqual([docs.changed, docs.same], ['changed', true]); ok('docs: another text by now = nothing is changed');
assert.deepEqual([docs.picture, docs.pictureThere, docs.nextToPicture, docs.pictureOnce], ['ok', 1, 'ok', 1]); ok('docs: a picture is never lost and never doubled');
assert.deepEqual([docs.alone.slice(0, 3), docs.blank], [['', 'special', 1], ['ok', docs.alone[3] - 1]], JSON.stringify([docs.alone, docs.blank])); ok('docs: a picture alone in its paragraph is not an empty line that can go');
assert.deepEqual(docs.linkLine, ['ok', false]); ok('docs: a line with a link can be taken out');
assert.deepEqual([docs.linkKinds, docs.linkBefore, docs.linkAfter, docs.linkInside], [['run', 'hyperlink', 'run'], 'ok', 'See our new site: hetuchat.com', 'special']); ok('docs: a link stays, a change inside it is refused');
assert.deepEqual([docs.empty, docs.emptyText], ['ok', ['مرحبا\nनमस्ते']]); ok('docs: an empty file, Arabic, Hindi, a line break');
assert.deepEqual([docs.cell, docs.cellDelete, docs.cellAfter], [1, 'ok', '']); ok('docs: a table cell');
assert.deepEqual(docs.long, [true, 0]); ok('docs: a long file is cut and says so');

const c = await open('cell');
const sheets = await c.evaluate(async () => {
  const ed = AscTest.Editor; const S = ed.getJsApi(); const A = HetuOfficeAsk; const ws = S.GetActiveSheet(); const put = (a, v) => ws.GetRange(a).SetValue(v); const o = {};
  put('A1', 'Product'); put('B1', 'Total'); put('A2', 'Office chair, 20'); put('B2', '2000'); put('A3', 'Desk lamp, 5'); put('B3', '=60*2'); ws.GetRange('B2').SetNumberFormat('#,##0.00'); AscCommon.History.Clear();
  const read = () => JSON.parse(A.read('xlsx', S)); const cells = () => Object.fromEntries(read().parts.map((x) => [x.a, x.t || x.v])); const before = A.words('xlsx', S);
  o.type = typeof ed.callCommand; o.read = read().parts.map((x) => `${x.a}=${x.v}`);
  // Through the editor's own command (its plugin manager), as bridge.js does; the bench has no fonts to load.
  Asc.createPluginsManager(ed); AscCommon.g_font_loader.LoadFonts = (f, cb) => cb();
  const apply = (ops) => new Promise((done) => { const x = A.cleanOps('xlsx', ops); if (!x) return done('refused'); ed.callCommand(A.applyScript('xlsx', x, ws.GetName()), true, done); return undefined; });
  o.apply = await Promise.race([apply([{ op: 'set', cell: 'A4', value: 'Together', was: '', bold: true }, { op: 'set', cell: 'B4', value: '=SUM(B2:B3)', was: '', like: 'B2' }]), new Promise((r) => setTimeout(() => r('no answer'), 5000))]);
  o.after = cells(); ed.asc_Undo ? AscCommon.History.Undo() : 0; o.undone = A.words('xlsx', S) === before;
  o.changed = await Promise.race([apply([{ op: 'set', cell: 'B2', value: '1', was: '5' }]), new Promise((r) => setTimeout(() => r('no answer'), 5000))]);
  o.clear = await Promise.race([apply([{ op: 'set', cell: 'A3', value: '', was: 'Desk lamp, 5' }]), new Promise((r) => setTimeout(() => r('no answer'), 5000))]); o.cleared = cells().A3;
  return o;
});
assert.equal(sheets.type, 'function'); assert.deepEqual(sheets.read, ['A1=Product', 'B1=Total', 'A2=Office chair, 20', 'B2=2000', 'A3=Desk lamp, 5', 'B3==60*2']); ok('sheets: read');
assert.equal(sheets.apply, 'ok'); assert.deepEqual([sheets.after.A4, sheets.after.B4], ['Together', '2,120.00']); ok('sheets: a line with the total, with the number format of the column');
assert.equal(sheets.undone, true); ok('sheets: one undo brings everything back');
assert.deepEqual([sheets.changed, sheets.clear, sheets.cleared], ['changed', 'ok', undefined]); ok('sheets: another value by now = nothing is changed; a cell can be emptied');

const s = await open('slide');
const slides = await s.evaluate(() => {
  const ed = AscTest.Editor; const S = AscBuilder.Slide.Api; const A = HetuOfficeAsk; const P = AscCommon.SlideEditorApi.prototype; const o = {};
  for (const k of Object.getOwnPropertyNames(P)) if (typeof P[k] === 'function' && !(k in ed)) ed[k] = /^(sync_|_?on)/i.test(k) ? () => {} : P[k].bind(ed);
  ed.getJsApi = () => S; window.g_asc_plugins = { api: ed }; const D = AscTest.CreateLogicDocument();
  const pr = S.GetPresentation(); if (!pr.GetSlidesCount()) pr.AddSlide(S.CreateSlide());
  const sh = S.CreateShape('rect', 300 * 36000, 130 * 36000, S.CreateNoFill(), S.CreateStroke(0, S.CreateNoFill())); pr.GetSlideByIndex(0).AddObject(sh);
  const dc = sh.GetDocContent(); dc.GetElement(0).AddText('Office chairs for 2027'); const q = S.CreateParagraph(); q.AddText('20 chairs'); dc.Push(q); AscCommon.History.Clear();
  const read = () => JSON.parse(A.read('pptx', S)).parts; const i = read().find((x) => x.t === '20 chairs'); void D;
  AscCommon.History.Create_NewPoint(0); o.apply = AscCommon.safePluginEval(A.applyScript('pptx', A.cleanOps('pptx', [{ op: 'replace', slide: i.s, shape: i.k, at: i.p, text: '25 chairs, in January', was: '20 chairs' }])));
  o.after = read().map((x) => x.t); AscCommon.History.Undo(); o.undone = read().map((x) => x.t);
  o.gone = AscCommon.safePluginEval(A.applyScript('pptx', A.cleanOps('pptx', [{ op: 'replace', slide: 9, shape: 0, at: 0, text: 'x', was: 'y' }])));
  return o;
});
assert.deepEqual(slides, { apply: 'ok', after: ['Office chairs for 2027', '25 chairs, in January'], undone: ['Office chairs for 2027', '20 chairs'], gone: 'changed' }); ok('slides: read, replace, undo, a slide that is gone');
await browser.close(); srv.close();
console.log(`ask.engine: ${n} checks PASSED on the real engine`);
