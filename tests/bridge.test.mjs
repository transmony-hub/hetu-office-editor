// Hetu Office bridge: message tests (Copyright (C) 2026 TRANSMONY Ltd., AGPL v3).
// Runs bridge/hetu/bridge.js in a small fake browser page (node:vm) with a fake editor and a fake x2t, and checks the
// messages to and from the Hetu app: the origin checks, and (19 Dec 2026) requestSave, export / exported /
// exportFailed for download, PDF, CSV and print, pictures from a file kept in the page (with the code of
// patches/sdkjs/0003, and no network request), and a second save while one runs (no answer of its own).
//   node --test tests/
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import vm from 'node:vm';
import { fileURLToPath } from 'node:url';

const here = path.dirname(fileURLToPath(import.meta.url));
const BRIDGE = fs.readFileSync(path.join(here, '..', 'bridge', 'hetu', 'bridge.js'), 'utf8');
const APP = 'https://app.hetuchat.com';
const EDITOR = 'https://editor.example.cloudfront.net';
const FONT_KEY = [0xA0, 0x66, 0xD6, 0x20, 0x14, 0x96, 0x47, 0xFA, 0x95, 0x69, 0xB8, 0x50, 0xB0, 0x41, 0x49, 0x48];
const plain = (o) => JSON.parse(JSON.stringify(o));
const tick = (ms = 0) => new Promise((r) => setTimeout(r, ms));

// A plain TrueType file start (00 01 00 00) and the same file as the editor's server scrambles it.
const PLAIN_FONT = Uint8Array.from({ length: 64 }, (_, i) => (i < 4 ? [0, 1, 0, 0][i] : i));
const SERVED_FONT = PLAIN_FONT.map((b, i) => (i < 32 ? b ^ FONT_KEY[i % 16] : b));
// The editor's font list (sdkjs/common/AllFonts.js, as served): file ids, and per font name its files
// (regular, italic, bold, bold italic; -1 = none).
const ALL_FONTS_JS = '\uFEFFwindow["__all_fonts_js_version__"] = 2;\n\nwindow["__fonts_files"] = [\n"000",\n"001",\n"002",\n"003"\n];\n' +
  'window["__fonts_infos"] = [\n["Liberation Sans",1,0,-1,-1,3,0,-1,-1],\n["Other Font",2,0,-1,-1,-1,-1,-1,-1]\n];\n' +
  'window["__fonts_ranges"] = [];\n';
// A print drawing that names "Liberation Sans" (font name command 41, 16-bit length, UTF-16LE), then some drawing.
const FONT_NAME = 'Liberation Sans';
const PRINT_DRAWING = Uint8Array.from([202, 41, FONT_NAME.length, 0,
  ...[...FONT_NAME].flatMap((c) => [c.charCodeAt(0), 0]), 42, 16, 0, 0, 0, 80, 1, 0, 65, 0]);

function fakeFS() {
  const files = new Map();
  const dirs = new Set(['/']);
  return {
    files,
    mkdir(p) { if (dirs.has(p)) throw new Error('exists'); dirs.add(p); },
    writeFile(p, data) {
      files.set(p, typeof data === 'string' ? new TextEncoder().encode(data) : new Uint8Array(data));
    },
    readFile(p) { if (!files.has(p)) throw new Error('ENOENT ' + p); return files.get(p).slice(); },
    unlink(p) { if (!files.delete(p)) throw new Error('ENOENT ' + p); },
    readdir(d) {
      if (!dirs.has(d)) throw new Error('ENOENT ' + d);
      return ['.', '..', ...[...files.keys()].filter((f) => path.posix.dirname(f) === d).map((f) => path.posix.basename(f))];
    },
    stat(p) { return { mode: dirs.has(p) ? 1 : 0 }; },
    isDir(mode) { return mode === 1; }
  };
}

// An XMLHttpRequest that sends nothing and records { method, url } of every request opened.
function recordingXhr(requests) {
  return function XMLHttpRequest() {
    this.open = (method, url) => { requests.push({ method: String(method).toUpperCase(), url: String(url) }); };
    this.setRequestHeader = () => {};
    this.send = () => {};
  };
}

function setup({ fileName = 'report.docx', x2tFails = false, noFontList = false, abortOn = null, picture = false, exportWait = 0 } = {}) {
  const sent = []; // messages to the app: { msg, origin, transfer }
  const listeners = { message: [] };
  const conversions = []; // x2t params.xml of each conversion
  const editorCalls = []; // calls the bridge made on the fake editor
  const fetched = []; // addresses the bridge fetched
  const requests = []; // every network request of the bridge page: { method, url } (fetch and XMLHttpRequest)
  const x2tLoads = []; // the file system of each x2t started (a fresh one after an x2t stopped)
  let aborted = false;
  const fs = fakeFS();
  let editorConfig = null;

  // The editor frame (ONLYOFFICE inside the bridge page): the parts the bridge uses.
  const frameListeners = [];
  const frameWin = {
    Asc: {
      asc_CDownloadOptions: function (fileType) {
        this.fileType = fileType;
        this.advancedOptions = null;
        this.asc_setAdvancedOptions = (o) => { this.advancedOptions = o; };
      },
      asc_CTextOptions: function (codePage, delimiter) { this.codePage = codePage; this.delimiter = delimiter; }
    },
    addEventListener(type, fn, capture) { frameListeners.push({ type, fn, capture: !!capture }); }
  };
  // The patched editor: Download as / Print hand the file to window.HetuOfficeDownloadAs (patches/sdkjs/0002), with
  // the number the bridge put on the options (hetuSeq; none for the person's own menu or keys).
  const api = {
    lastDone: null,
    busy: false,
    isLongAction() { return api.busy; },
    asc_nativeGetFile: () => 'DOCY;v5;0;',
    asc_closeCellEditor() { editorCalls.push('closeCellEditor'); },
    asc_DownloadAs(opts) {
      editorCalls.push({ downloadAs: opts.fileType, advanced: opts.advancedOptions });
      const req = { c: 'save', outputformat: opts.fileType, title: 'x', nobase64: true, isPrint: false, hetuSeq: opts.hetuSeq };
      if (opts.advancedOptions) { req.codepage = opts.advancedOptions.codePage; req.delimiter = opts.advancedOptions.delimiter; }
      const data = opts.fileType === 0x0201 ? PRINT_DRAWING.slice() : new Uint8Array([1, 2, 3]);
      win.HetuOfficeDownloadAs(req, data, (ok) => { api.lastDone = ok; });
    },
    asc_Print(opts) {
      editorCalls.push('print');
      win.HetuOfficeDownloadAs({ c: 'save', outputformat: 0x0201, nobase64: true, isPrint: true, hetuSeq: opts && opts.hetuSeq },
        new Uint8Array([7, 7]), (ok) => { api.lastDone = ok; });
    }
  };
  frameWin.editor = api;
  const iframe = { contentWindow: frameWin };

  const parent = {
    postMessage(msg, origin, transfer) { sent.push({ msg, origin, transfer: transfer || [] }); }
  };
  const win = {
    HETU_OFFICE_APP_ORIGINS: [APP, 'https://app.mygalaxy.global'],
    HETU_OFFICE_BUILD: { onlyofficeVersion: '9.3.0', onlyofficeBuild: 140 },
    parent,
    localStorage: { clear() {} },
    sessionStorage: { clear() {} },
    navigator: { languages: ['en'], language: 'en' },
    screen: { width: 1400, height: 900 },
    matchMedia: () => ({ matches: false }),
    location: { href: EDITOR + '/index.html', origin: EDITOR },
    console: { error() {}, log() {} },
    addEventListener(type, fn, capture) { (listeners[type] = listeners[type] || []).push({ fn, capture: !!capture }); },
    DocsAPI: {
      DocEditor: function (id, config) { editorConfig = config; this.destroyEditor = () => {}; }
    },
    document: {
      currentScript: { src: EDITOR + '/v/b1/hetu/bridge.js' },
      querySelector: (sel) => (sel === 'iframe[name="frameEditor"]' ? iframe : null),
      createElement: (tag) => ({ tag }),
      head: {
        appendChild() {
          // x2t.js "loads": the fake converter.
          setTimeout(() => {
            const mod = win.Module;
            const mfs = x2tLoads.length ? fakeFS() : fs;
            x2tLoads.push(mfs);
            mod.FS = mfs;
            mod.ccall = (name, ret, types, args) => {
              const xml = new TextDecoder().decode(mfs.readFile(args[0]));
              conversions.push(xml);
              if (abortOn && !aborted && abortOn.test(xml)) {
                aborted = true; // as WebAssembly out of memory: the module is dead
                mod.onAbort('OOM');
                throw new Error('Aborted(OOM)');
              }
              if (x2tFails && !/Editor\.bin/.test(xml)) return 89;
              const to = /<m_sFileTo>([^<]*)<\/m_sFileTo>/.exec(xml)[1];
              if (picture && to === '/working/Editor.bin') mfs.writeFile('/working/media/image1.png', new Uint8Array([137, 80, 78, 71]));
              mfs.writeFile(to, new TextEncoder().encode('OUT ' + path.posix.basename(to)));
              return 0;
            };
            mod.onRuntimeInitialized();
          }, 0);
        }
      }
    },
    fetch: async (url, init) => {
      const u = String(url);
      fetched.push(u);
      requests.push({ method: String((init && init.method) || 'GET').toUpperCase(), url: u });
      if (u.startsWith('data:')) return globalThis.fetch(u); // a pasted picture (read in the page, no network)
      if (u === EDITOR + '/v/b1/sdkjs/common/AllFonts.js' && !noFontList) return { ok: true, text: async () => ALL_FONTS_JS };
      if (u === EDITOR + '/v/b1/fonts/001' || u === EDITOR + '/v/b1/fonts/003') return { ok: true, arrayBuffer: async () => SERVED_FONT.slice().buffer };
      return { ok: false, status: 404 };
    },
    XMLHttpRequest: recordingXhr(requests),
    URL,
    Blob,
    crypto: globalThis.crypto,
    atob: globalThis.atob,
    // exportWait: the bridge's 60 s "busy" wait, shortened for a test
    setTimeout: (fn, ms) => setTimeout(fn, exportWait && ms === 60000 ? exportWait : ms),
    clearTimeout,
    Promise,
    Date,
    Math,
    JSON,
    Object,
    Array,
    String,
    Number,
    Uint8Array,
    ArrayBuffer,
    TextEncoder,
    TextDecoder
  };
  win.window = win;
  vm.createContext(win);
  vm.runInContext(BRIDGE, win, { filename: 'bridge.js' });

  function fromApp(data, { origin = APP, source = parent } = {}) {
    for (const l of listeners.message) l.fn({ origin, source, data });
  }
  function key(target, init) {
    const e = {
      key: init.key, code: init.code || '', keyCode: init.keyCode || 0, ctrlKey: !!init.ctrl, metaKey: !!init.meta, shiftKey: !!init.shift,
      altKey: false, repeat: false, defaultPrevented: !!init.prevented, stopped: false,
      preventDefault() { this.defaultPrevented = true; },
      stopImmediatePropagation() { this.stopped = true; }
    };
    const list = target === 'frame' ? frameListeners : (listeners.keydown || []).map((l) => ({ type: 'keydown', ...l }));
    for (const l of list.filter((x) => x.type === 'keydown' && x.capture)) l.fn(e);
    if (!e.stopped) for (const l of list.filter((x) => x.type === 'keydown' && !x.capture)) l.fn(e);
    return e;
  }
  async function open(name = fileName) {
    fromApp({ hetuOffice: 1, type: 'open', name, bytes: new Uint8Array([80, 75, 3, 4]).buffer });
    await tick(5);
    assert.ok(editorConfig, 'the editor was started');
    editorConfig.events.onAppReady();
    editorConfig.events.onDocumentReady();
  }
  const types = () => sent.map((s) => s.msg.type);
  const last = (type) => [...sent].reverse().find((s) => s.msg.type === type);
  return { win, api, sent, fs, conversions, editorCalls, fetched, requests, x2tLoads, fromApp, key, open, types, last, get config() { return editorConfig; } };
}

test('starts with "ready" to the allowed app addresses only, never "*"', () => {
  const t = setup();
  assert.deepEqual(t.types(), ['ready', 'ready']);
  assert.deepEqual(t.sent.map((s) => s.origin), [APP, 'https://app.mygalaxy.global']);
});

test('origin check: messages from other addresses, other windows or another version are ignored', async () => {
  const t = setup();
  t.sent.length = 0;
  const msg = { hetuOffice: 1, type: 'open', name: 'a.docx', bytes: new Uint8Array([1]).buffer };
  t.fromApp(msg, { origin: 'https://evil.example' });
  t.fromApp(msg, { source: {} }); // right address, but not the window that framed the editor
  t.fromApp({ ...msg, hetuOffice: 2 });
  t.fromApp({ hetuOffice: 1, type: 'export', id: 'x1', format: 'pdf' }, { origin: 'https://evil.example' });
  await tick(5);
  assert.equal(t.config, null, 'the editor was not started');
  assert.deepEqual(t.sent, [], 'nothing was answered');
});

test('origin check: after the first good message, only that address is listened to and answered', async () => {
  const t = setup();
  await t.open();
  t.sent.length = 0;
  t.fromApp({ hetuOffice: 1, type: 'export', id: 'x1', format: 'docx' }, { origin: 'https://app.mygalaxy.global' });
  await tick(5);
  assert.deepEqual(t.sent, [], 'the other allowed address is ignored now');
  t.fromApp({ hetuOffice: 1, type: 'export', id: 'x2', format: 'docx' });
  await tick(5);
  assert.ok(t.sent.length > 0);
  for (const s of t.sent) assert.equal(s.origin, APP);
});

test('the editor is set up with Download as and Print on', async () => {
  const t = setup();
  await t.open();
  assert.equal(t.config.document.permissions.download, true);
  assert.equal(t.config.document.permissions.print, true);
  assert.deepEqual(t.types().slice(-1), ['opened']);
});

test('export docx: the app gets "exported" with the file, moved not copied', async () => {
  const t = setup();
  await t.open();
  t.fromApp({ hetuOffice: 1, type: 'export', id: 'req-1', format: 'docx' });
  await tick(5);
  const m = t.last('exported');
  assert.ok(m, 'exported was sent');
  assert.deepEqual(Object.keys(m.msg).sort(), ['bytes', 'format', 'hetuOffice', 'id', 'mime', 'name', 'purpose', 'type']);
  assert.equal(m.msg.hetuOffice, 1);
  assert.equal(m.msg.id, 'req-1');
  assert.equal(m.msg.purpose, 'download');
  assert.equal(m.msg.format, 'docx');
  assert.equal(m.msg.name, 'report.docx');
  assert.equal(m.msg.mime, 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
  assert.ok(m.msg.bytes instanceof ArrayBuffer || Object.prototype.toString.call(m.msg.bytes) === '[object ArrayBuffer]');
  assert.equal(new TextDecoder().decode(new Uint8Array(m.msg.bytes)), 'OUT export.docx');
  assert.equal(m.transfer.length, 1);
  assert.equal(m.transfer[0], m.msg.bytes);
  assert.equal(m.origin, APP);
  assert.equal(t.api.lastDone, true, 'the editor is told it went well');
  assert.deepEqual(t.editorCalls.filter((c) => c.downloadAs), [{ downloadAs: 0x0041, advanced: null }]);
  const xml = t.conversions.at(-1);
  assert.match(xml, /<m_sFileFrom>\/working\/export\.bin<\/m_sFileFrom>/);
  assert.match(xml, /<m_sFileTo>\/working\/export\.docx<\/m_sFileTo>/);
  assert.ok(!t.fs.files.has('/working/export.bin') && !t.fs.files.has('/working/export.docx'), 'nothing left in x2t');
});

test('export pdf: the print drawing goes to x2t with the fonts it names, unscrambled', async () => {
  const t = setup();
  await t.open();
  t.fromApp({ hetuOffice: 1, type: 'export', id: 'p', format: 'pdf' });
  await tick(10);
  const m = t.last('exported');
  assert.equal(m.msg.format, 'pdf');
  assert.equal(m.msg.purpose, 'download');
  assert.equal(m.msg.mime, 'application/pdf');
  assert.equal(m.msg.name, 'report.pdf');
  const xml = t.conversions.at(-1);
  assert.match(xml, /<m_nFormatFrom>8196<\/m_nFormatFrom>/);
  assert.match(xml, /<m_nFormatTo>513<\/m_nFormatTo>/);
  assert.match(xml, /<m_sFontDir>\/working\/fonts\/<\/m_sFontDir>/);
  assert.match(xml, /<m_bIsNoBase64>true<\/m_bIsNoBase64>/);
  assert.deepEqual([...t.fs.files.get('/working/fonts/001.ttf')], [...PLAIN_FONT]);
  assert.deepEqual([...t.fs.files.get('/working/fonts/003.ttf')], [...PLAIN_FONT], 'the bold file of the font too');
  assert.ok(!t.fs.files.has('/working/fonts/002.ttf'), 'fonts the drawing does not name are not fetched');
  assert.ok(!t.fetched.includes(EDITOR + '/v/b1/fonts/002'));
  assert.ok(t.fetched.every((u) => u.startsWith(EDITOR + '/v/b1/')), 'only the editor\'s own files are fetched');
});

test('export pdf: a base64 drawing works too, and the font list is fetched once', async () => {
  const t = setup();
  await t.open();
  const done = [];
  const b64 = Buffer.from(PRINT_DRAWING).toString('base64');
  t.win.HetuOfficeDownloadAs({ c: 'save', outputformat: 0x0201, nobase64: false, isPrint: false }, b64, (ok) => done.push(ok));
  await tick(10);
  assert.match(t.conversions.at(-1), /<m_bIsNoBase64>false<\/m_bIsNoBase64>/);
  assert.ok(t.fs.files.has('/working/fonts/001.ttf'), 'font names found in the base64 drawing');
  t.fromApp({ hetuOffice: 1, type: 'export', id: 'p2', format: 'pdf' });
  await tick(10);
  assert.deepEqual(done, [true]);
  assert.equal(t.last('exported').msg.id, 'p2');
  assert.equal(t.fetched.filter((u) => u.endsWith('/AllFonts.js')).length, 1);
});

test('export pdf: without the font list the export fails, never a PDF without its text', async () => {
  const t = setup({ noFontList: true });
  await t.open();
  t.fromApp({ hetuOffice: 1, type: 'export', id: 'p3', format: 'pdf' });
  await tick(10);
  assert.deepEqual(plain(t.last('exportFailed').msg), { hetuOffice: 1, type: 'exportFailed', id: 'p3', purpose: 'download', format: 'pdf', reason: 'convert' });
  assert.equal(t.last('exported'), undefined);
  assert.equal(t.api.lastDone, false, 'the editor is told it failed');
});

test('export csv: only for spreadsheets, UTF-8 and comma', async () => {
  const doc = setup();
  await doc.open();
  doc.fromApp({ hetuOffice: 1, type: 'export', id: 'c1', format: 'csv' });
  await tick(5);
  assert.deepEqual(plain(doc.last('exportFailed').msg), { hetuOffice: 1, type: 'exportFailed', id: 'c1', purpose: 'download', format: 'csv', reason: 'format' });
  assert.equal(doc.last('exported'), undefined);

  const sheet = setup({ fileName: 'Budget 2027.xlsx' });
  await sheet.open();
  sheet.fromApp({ hetuOffice: 1, type: 'export', id: 'c2', format: 'csv' });
  await tick(5);
  const m = sheet.last('exported');
  assert.equal(m.msg.name, 'Budget 2027.csv');
  assert.equal(m.msg.mime, 'text/csv');
  const call = sheet.editorCalls.find((c) => c.downloadAs);
  assert.equal(call.downloadAs, 0x0104);
  assert.equal(call.advanced.codePage, 46);
  assert.equal(call.advanced.delimiter, 4);
  assert.match(sheet.conversions.at(-1), /<m_nFormatTo>260<\/m_nFormatTo><m_nCsvTxtEncoding>46<\/m_nCsvTxtEncoding><m_nCsvDelimiter>4<\/m_nCsvDelimiter>/);
  assert.ok(sheet.editorCalls.includes('closeCellEditor'), 'a cell being typed in is finished first');
});

test('CSV from the editor\'s own dialog: UTF-8 / UTF-16 kept, any other encoding becomes UTF-8', async () => {
  const t = setup({ fileName: 'Budget.xlsx' });
  await t.open();
  const done = [];
  const csv = (codepage) => t.win.HetuOfficeDownloadAs({ c: 'save', outputformat: 0x0104, codepage, delimiter: 2, nobase64: false, isPrint: false },
    'XLSY;v2;0;', (ok) => done.push(ok));
  csv(48);
  await tick(5);
  assert.match(t.conversions.at(-1), /<m_nCsvTxtEncoding>48<\/m_nCsvTxtEncoding><m_nCsvDelimiter>2<\/m_nCsvDelimiter>/);
  csv(1251); // windows-1251: this x2t cannot write it
  await tick(5);
  assert.match(t.conversions.at(-1), /<m_nCsvTxtEncoding>46<\/m_nCsvTxtEncoding>/);
  assert.deepEqual(done, [true, true]);
  assert.equal(t.sent.filter((x) => x.msg.type === 'exported' && x.msg.format === 'csv').length, 2);
});

test('export: unknown formats and bad ids', async () => {
  const t = setup({ fileName: 'deck.pptx' });
  await t.open();
  t.fromApp({ hetuOffice: 1, type: 'export', id: 'x', format: 'docx' });
  t.fromApp({ hetuOffice: 1, type: 'export', id: 'y', format: 'exe' });
  await tick(5);
  assert.deepEqual(t.sent.filter((s) => s.msg.type === 'exportFailed').map((s) => [s.msg.id, s.msg.reason]), [['x', 'format'], ['y', 'format']]);
  t.fromApp({ hetuOffice: 1, type: 'export', id: '<script>', format: 'pptx' });
  await tick(5);
  assert.equal(t.last('exported').msg.id, '', 'an id that does not fit is not echoed');
});

test('print (app or Ctrl+P): a PDF with purpose "print"', async () => {
  const t = setup();
  await t.open();
  t.fromApp({ hetuOffice: 1, type: 'export', id: 'pr1', purpose: 'print', format: 'docx' });
  await tick(10);
  assert.ok(t.editorCalls.includes('print'), 'the editor\'s own print path was used');
  const m = t.last('exported');
  assert.equal(m.msg.id, 'pr1');
  assert.equal(m.msg.purpose, 'print');
  assert.equal(m.msg.format, 'pdf');
  assert.equal(m.msg.mime, 'application/pdf');
});

test('the editor\'s own File > Download as: exported with id ""', async () => {
  const t = setup({ fileName: 'Budget.xlsx' });
  await t.open();
  const Opts = t.win.document.querySelector('iframe[name="frameEditor"]').contentWindow.Asc.asc_CDownloadOptions;
  t.api.asc_DownloadAs(new Opts(0x0101));
  await tick(5);
  const m = t.last('exported');
  assert.equal(m.msg.id, '');
  assert.equal(m.msg.format, 'xlsx');
  assert.equal(m.msg.name, 'Budget.xlsx');
});

test('a failed conversion is "exportFailed" (never "error", so a waiting save is not failed)', async () => {
  const t = setup({ x2tFails: true });
  await t.open();
  t.fromApp({ hetuOffice: 1, type: 'export', id: 'f1', format: 'pdf' });
  await tick(10);
  assert.deepEqual(plain(t.last('exportFailed').msg), { hetuOffice: 1, type: 'exportFailed', id: 'f1', purpose: 'download', format: 'pdf', reason: 'convert' });
  assert.equal(t.last('error'), undefined);
  assert.equal(t.api.lastDone, false, 'the editor shows its own error message');
});

test('export before a file is open, or after close: exportFailed "closed"', async () => {
  const t = setup();
  t.fromApp({ hetuOffice: 1, type: 'export', id: 'e', format: 'pdf' });
  assert.equal(t.last('exportFailed').msg.reason, 'closed');
  await t.open();
  t.fromApp({ hetuOffice: 1, type: 'close' });
  t.fromApp({ hetuOffice: 1, type: 'export', id: 'e2', format: 'pdf' });
  assert.equal(t.last('exportFailed').msg.id, 'e2');
  assert.equal(t.last('exportFailed').msg.reason, 'closed');
});

test('Ctrl+S / Cmd+S in the editor: requestSave, and the browser\'s Save dialog is blocked', async () => {
  const t = setup();
  await t.open();
  t.sent.length = 0;
  const e = t.key('frame', { key: 's', keyCode: 83, ctrl: true });
  assert.equal(e.defaultPrevented, true);
  assert.equal(e.stopped, true);
  assert.deepEqual(t.types(), ['requestSave']);
  t.key('frame', { key: 's', keyCode: 83, meta: true }); // a second press at once (key bounce): asked once
  assert.deepEqual(t.types(), ['requestSave']);
  await tick(850);
  t.key('frame', { key: 'S', keyCode: 83, meta: true });
  assert.deepEqual(t.types(), ['requestSave', 'requestSave']);
  const shift = t.key('frame', { key: 'S', keyCode: 83, ctrl: true, shift: true }); // the editor's "Download as"
  assert.equal(shift.defaultPrevented, false);
  const plain = t.key('frame', { key: 's', keyCode: 83 });
  assert.equal(plain.defaultPrevented, false);
  assert.deepEqual(t.types(), ['requestSave', 'requestSave']);
  // On the bridge page itself too.
  await tick(850);
  const outer = t.key('page', { key: 's', keyCode: 83, ctrl: true });
  assert.equal(outer.defaultPrevented, true);
  assert.deepEqual(t.types(), ['requestSave', 'requestSave', 'requestSave']);
});

test('Ctrl+P: left to the editor when it takes it, otherwise the bridge prints', async () => {
  const t = setup();
  await t.open();
  t.key('frame', { key: 'p', keyCode: 80, ctrl: true, prevented: true }); // the editor opened its print panel
  await tick(10);
  assert.ok(!t.editorCalls.includes('print'));
  const e = t.key('frame', { key: 'p', keyCode: 80, ctrl: true });
  assert.equal(e.defaultPrevented, true);
  await tick(10);
  assert.ok(t.editorCalls.includes('print'));
  assert.equal(t.last('exported').msg.purpose, 'print');
});

test('a PDF opened for viewing is exported and printed as it is', async () => {
  const t = setup({ fileName: 'scan.pdf' });
  t.fromApp({ hetuOffice: 1, type: 'open', name: 'scan.pdf', bytes: new Uint8Array([37, 80, 68, 70]).buffer });
  await tick(5);
  t.config.events.onDocumentReady();
  t.fromApp({ hetuOffice: 1, type: 'export', id: 'v', format: 'pdf' });
  const m = t.last('exported');
  assert.deepEqual([...new Uint8Array(m.msg.bytes)], [37, 80, 68, 70]);
  assert.equal(m.msg.name, 'scan.pdf');
  t.key('frame', { key: 's', keyCode: 83, ctrl: true });
  assert.equal(t.last('requestSave'), undefined, 'nothing to save in a PDF opened for viewing');
});

test('F5 / Ctrl+R the editor did not use are blocked (they would reload the page and lose changes)', async () => {
  const t = setup();
  await t.open();
  assert.equal(t.key('frame', { key: 'F5', keyCode: 116 }).defaultPrevented, true);
  assert.equal(t.key('frame', { key: 'F5', keyCode: 116, shift: true }).defaultPrevented, true);
  assert.equal(t.key('frame', { key: 'r', keyCode: 82, ctrl: true }).defaultPrevented, true);
  assert.equal(t.key('frame', { key: 'r', keyCode: 82 }).defaultPrevented, false, 'typing r is untouched');
  assert.equal(t.key('frame', { key: 'b', keyCode: 66, ctrl: true }).defaultPrevented, false, 'other keys are the editor\'s');
});

test('keys work on any keyboard layout (Russian, Arabic, Hindi letters in e.key)', async () => {
  const t = setup();
  await t.open();
  t.sent.length = 0;
  const e = t.key('frame', { key: 'ы', code: 'KeyS', keyCode: 83, ctrl: true });
  assert.equal(e.defaultPrevented, true);
  assert.deepEqual(t.types(), ['requestSave']);
  assert.equal(t.key('frame', { key: 'к', code: 'KeyR', keyCode: 82, ctrl: true }).defaultPrevented, true, 'no reload');
  assert.equal(t.key('frame', { key: 'ы', code: 'KeyS', keyCode: 83 }).defaultPrevented, false, 'typing is untouched');
  // AZERTY: the letter wins over the physical key.
  assert.equal(t.key('frame', { key: 'a', code: 'KeyQ', keyCode: 65, ctrl: true }).defaultPrevented, false);
});

test('export while the editor is busy, or closed while waiting: answered at once', async () => {
  const t = setup();
  await t.open();
  t.api.busy = true;
  t.fromApp({ hetuOffice: 1, type: 'export', id: 'b1', format: 'pdf' });
  assert.equal(t.last('exportFailed').msg.reason, 'busy');
  assert.equal(t.editorCalls.filter((c) => c.downloadAs).length, 0);
  t.api.busy = false;
  t.api.asc_DownloadAs = () => {}; // the editor takes the request but has not handed it over yet
  t.fromApp({ hetuOffice: 1, type: 'export', id: 'b2', format: 'pdf' });
  t.fromApp({ hetuOffice: 1, type: 'close' });
  assert.deepEqual(plain(t.last('exportFailed').msg), { hetuOffice: 1, type: 'exportFailed', id: 'b2', purpose: 'download', format: 'pdf', reason: 'closed' });
});

test('a PDF opened for viewing: the viewer\'s own Download hands the file to the app', async () => {
  const t = setup({ fileName: 'scan.pdf' });
  t.fromApp({ hetuOffice: 1, type: 'open', name: 'scan.pdf', bytes: new Uint8Array([37, 80, 68, 70]).buffer });
  await tick(5);
  t.config.events.onDocumentReady();
  // The viewer asks the (stand-in) server for the original file.
  const socket = t.win.HetuOfficeSocketIO();
  const got = [];
  socket.on('message', (m) => got.push(m));
  await tick(5);
  socket.emit('message', { type: 'openDocument', message: { c: 'pathurl', data: 'origin.pdf' } });
  await tick(5);
  const m = t.last('exported');
  assert.equal(m.msg.id, '');
  assert.equal(m.msg.purpose, 'download');
  assert.deepEqual([...new Uint8Array(m.msg.bytes)], [37, 80, 68, 70]);
  assert.ok(!got.some((x) => x.type === 'documentOpen' && x.data && x.data.type === 'pathurl'), 'no answer to the viewer');
});

test('a PDF is read in this browser: the editor gets its blob: address (directUrl), never asks a server for it', async () => {
  const pdf = setup({ fileName: 'scan.pdf' });
  pdf.fromApp({ hetuOffice: 1, type: 'open', name: 'scan.pdf', bytes: new Uint8Array([37, 80, 68, 70]).buffer });
  await tick(5);
  assert.match(pdf.config.document.directUrl, /^blob:/);
  const doc = setup();
  await doc.open();
  assert.equal(doc.config.document.directUrl, undefined, 'Office files are handed over by the stand-in server');
});

test('print with a page range (Word, PowerPoint): only those pages, through x2t PDF -> PDF', async () => {
  const t = setup();
  await t.open();
  const done = [];
  const print = (printPages) => t.win.HetuOfficeDownloadAs({ c: 'save', outputformat: 0x0201, nobase64: true, isPrint: true, printPages },
    PRINT_DRAWING.slice(), (ok) => done.push(ok));
  print('2-3');
  await tick(10);
  const pick = t.conversions.at(-1);
  assert.match(t.conversions.at(-2), /<m_nFormatFrom>8196<\/m_nFormatFrom>/);
  assert.match(pick, /<m_sFileFrom>\/working\/pages-in\.pdf<\/m_sFileFrom>/);
  assert.match(pick, /<m_nFormatFrom>513<\/m_nFormatFrom><m_nFormatTo>513<\/m_nFormatTo><m_sJsonParams>{"printPages":"2-3"}<\/m_sJsonParams>/);
  assert.equal(new TextDecoder().decode(new Uint8Array(t.last('exported').msg.bytes)), 'OUT pages-out.pdf');
  assert.equal(t.last('exported').msg.purpose, 'print');
  for (const all of ['all', undefined, '1;rm -rf', '"},"x":"']) {
    const n = t.conversions.length;
    print(all);
    await tick(10);
    assert.equal(t.conversions.length, n + 1, 'every page: one conversion only (' + all + ')');
    assert.doesNotMatch(t.conversions.at(-1), /m_sJsonParams/);
  }
  assert.deepEqual(done, [true, true, true, true, true]);
});

test('print with a page range: a spreadsheet lays out its own range; a viewed PDF is cut too', async () => {
  const sheet = setup({ fileName: 'Budget.xlsx' });
  await sheet.open();
  sheet.win.HetuOfficeDownloadAs({ c: 'save', outputformat: 0x0201, nobase64: true, isPrint: true, printPages: '2' }, PRINT_DRAWING.slice(), () => {});
  await tick(10);
  assert.doesNotMatch(sheet.conversions.at(-1), /m_sJsonParams/);

  const pdf = setup({ fileName: 'scan.pdf' });
  pdf.fromApp({ hetuOffice: 1, type: 'open', name: 'scan.pdf', bytes: new Uint8Array([37, 80, 68, 70]).buffer });
  await tick(5);
  pdf.config.events.onDocumentReady();
  pdf.win.HetuOfficeDownloadAs({ c: 'save', outputformat: 0x0201, nobase64: true, isPrint: true, printPages: '1,3-' }, null, () => {});
  await tick(10);
  assert.match(pdf.conversions.at(-1), /{"printPages":"1,3-"}/);
  assert.equal(new TextDecoder().decode(new Uint8Array(pdf.last('exported').msg.bytes)), 'OUT pages-out.pdf');
});

test('an x2t that stopped (out of memory) is replaced: the next save works, with the file\'s pictures', async () => {
  const t = setup({ abortOn: /print\.bin/, picture: true });
  await t.open();
  t.fromApp({ hetuOffice: 1, type: 'export', id: 'big', format: 'pdf' });
  await tick(10);
  assert.equal(t.last('exportFailed').msg.reason, 'convert');
  t.fromApp({ hetuOffice: 1, type: 'save' });
  await tick(400);
  assert.ok(t.last('saved'), 'saved after x2t stopped');
  assert.equal(t.x2tLoads.length, 2, 'a fresh x2t');
  assert.deepEqual([...t.x2tLoads[1].files.get('/working/media/image1.png')], [137, 80, 78, 71], 'the file\'s picture is there for the save');
  t.fromApp({ hetuOffice: 1, type: 'export', id: 'again', format: 'pdf' });
  await tick(10);
  assert.equal(t.last('exported').msg.id, 'again');
});

test('a late copy of an app request answered "busy" is dropped; the person\'s own download right after is delivered', async () => {
  const t = setup({ exportWait: 20 });
  await t.open();
  let handOver = null;
  t.api.asc_DownloadAs = (opts) => {
    assert.equal(typeof opts.hetuSeq, 'number', 'the app\'s request is numbered');
    handOver = () => t.win.HetuOfficeDownloadAs({ c: 'save', outputformat: opts.fileType, nobase64: true, hetuSeq: opts.hetuSeq }, new Uint8Array([1]), () => {});
  };
  t.fromApp({ hetuOffice: 1, type: 'export', id: 'slow', format: 'docx' });
  await tick(60);
  assert.equal(t.last('exportFailed').msg.reason, 'busy');
  // The person's own Download as of the same format right after: delivered.
  const own = [];
  t.win.HetuOfficeDownloadAs({ c: 'save', outputformat: 0x0041, nobase64: true }, new Uint8Array([1]), (ok) => own.push(ok));
  await tick(10);
  assert.equal(t.last('exported').msg.id, '');
  assert.deepEqual(own, [true]);
  const n = t.sent.filter((x) => x.msg.type === 'exported').length;
  handOver(); // the editor finally hands the app's copy over
  await tick(10);
  assert.equal(t.sent.filter((x) => x.msg.type === 'exported').length, n, 'the late tagged copy is not sent');
});

test('a request that failed to start ("convert") records nothing: the next copies are delivered', async () => {
  const t = setup();
  await t.open();
  const real = t.api.asc_DownloadAs;
  t.api.asc_DownloadAs = () => { throw new Error('editor error'); };
  t.fromApp({ hetuOffice: 1, type: 'export', id: 'x1', format: 'docx' });
  await tick(5);
  assert.equal(t.last('exportFailed').msg.reason, 'convert');
  t.api.asc_DownloadAs = real;
  t.win.HetuOfficeDownloadAs({ c: 'save', outputformat: 0x0041, nobase64: true }, new Uint8Array([1]), () => {});
  await tick(10);
  assert.equal(t.last('exported').msg.id, '', 'the person\'s own copy');
  t.fromApp({ hetuOffice: 1, type: 'export', id: 'x2', format: 'docx' });
  await tick(10);
  assert.equal(t.last('exported').msg.id, 'x2');
});

// ---- Pictures from a file (19 Dec 2026, patches/sdkjs/0003) ------------------------------------------------------
// The code patches/sdkjs/0003 adds to sdkjs common/editorscommon.js, taken from the patch itself (each run of added
// lines): the two helpers, the guard at the top of UploadImageFiles and the guard at the top of UploadImageUrls.
const PATCH_0003 = fs.readFileSync(path.join(here, '..', 'patches', 'sdkjs', '0003-hetu-local-images.patch'), 'utf8');
function addedRuns(patch) {
  const runs = [];
  let run = null;
  for (const line of patch.split('\n')) {
    if (line.startsWith('+') && !line.startsWith('+++')) {
      if (!run) runs.push(run = []);
      run.push(line.slice(1));
    } else {
      run = null;
    }
  }
  return runs.map((r) => r.join('\n'));
}
const [HELPERS_0003, FILES_GUARD_0003, URLS_GUARD_0003, ...MORE_0003] = addedRuns(PATCH_0003);
const ERR = { No: 0, UplImageSize: -9, UplImageExt: -10, UplImageFileCount: -11, UplImageUrl: -13 }; // sdkjs errorCodes.js

// The editor frame with the patched UploadImageFiles / UploadImageUrls. After each guard, a stand-in for the rest of
// the upstream function: it POSTs the picture to the document server's upload address, as upstream does.
function patchedEditor(parent) {
  const requests = [];
  const documentUrls = {};
  const frame = {
    parent,
    Asc: { c_oAscError: { ID: ERR } },
    g_oDocumentUrls: { addUrls(urls) { Object.assign(documentUrls, urls); } },
    XMLHttpRequest: recordingXhr(requests),
    fetch: async (url, init) => { requests.push({ method: String((init && init.method) || 'GET').toUpperCase(), url: String(url) }); },
    Object,
    Array,
    String
  };
  frame.window = frame;
  vm.createContext(frame);
  vm.runInContext(HELPERS_0003 + `
function UploadImageFiles(files, documentId, documentUserId, jwt, shardKey, wopiSrc, userSessionId, callback) {
  if (files.length > 0) {
${FILES_GUARD_0003}
    var xhr = new XMLHttpRequest();
    xhr.open('POST', '../../../../upload/' + documentId, true);
    xhr.send(files[0]);
  } else {
    callback(Asc.c_oAscError.ID.UplImageFileCount);
  }
}
function UploadImageUrls(files, documentId, documentUserId, jwt, shardKey, wopiSrc, userSessionId, callback) {
  if (files.length > 0) {
${URLS_GUARD_0003}
    var xhr = new XMLHttpRequest();
    xhr.open('POST', '../../../../upload/' + documentId, true);
    xhr.send(files[0]);
  } else {
    callback(Asc.c_oAscError.ID.UplImageFileCount);
  }
}
window.UploadImageFiles = UploadImageFiles;
window.UploadImageUrls = UploadImageUrls;
`, frame, { filename: 'editorscommon.js (patches/sdkjs/0003)' });
  const upload = (files) => new Promise((resolve) => {
    frame.UploadImageFiles(files, 'doc-1', 'u', 'jwt', '', '', '', (error, urls) => resolve({ error, urls }));
  });
  return { frame, requests, documentUrls, upload };
}

const JPEG = Uint8Array.from([0xFF, 0xD8, 0xFF, 0xE0, 1, 2, 3]);
const PNG = Uint8Array.from([137, 80, 78, 71, 13, 10, 26, 10]);

test('patches/sdkjs/0003 has the helpers and one guard in each upload function, nothing more', () => {
  assert.equal(MORE_0003.length, 0);
  assert.match(HELPERS_0003, /function hetuLocalParent\(\)/);
  assert.match(HELPERS_0003, /function hetuUploadImageFiles\(hetuParent, files, callback\)/);
  assert.match(FILES_GUARD_0003, /hetuUploadImageFiles\(hetuParent, files, callback\);\s*return;/);
  assert.match(URLS_GUARD_0003, /callback\(\[\]\);\s*return;/);
  assert.doesNotMatch(HELPERS_0003 + FILES_GUARD_0003 + URLS_GUARD_0003, /XMLHttpRequest|fetch\(|sUploadServiceLocalUrl/);
});

test('Insert > Image > From file: the picture is kept in the bridge and the editor gets its blob: address', async () => {
  const t = setup();
  await t.open();
  const ed = patchedEditor(t.win);
  const { error, urls } = await ed.upload([new File([JPEG], 'Holiday photo.JPG', { type: 'image/jpeg' })]);
  assert.equal(error, ERR.No);
  assert.equal(urls.length, 1);
  assert.match(urls[0], /^blob:/);
  assert.deepEqual(ed.documentUrls, { 'media/hetu1.jpg': urls[0] }, 'added to the document\'s media, as the upload server\'s answer is');
  // The picture goes into the saved file: x2t gets it beside the editor's file.
  t.fromApp({ hetuOffice: 1, type: 'save' });
  await tick(400);
  assert.ok(t.last('saved'), 'saved');
  assert.deepEqual([...t.fs.files.get('/working/media/hetu1.jpg')], [...JPEG]);
});

test('pictures from a file: several at once (drag and drop), one address each, in order; pasted ones share the numbering', async () => {
  const t = setup({ fileName: 'deck.pptx' });
  await t.open();
  const ed = patchedEditor(t.win);
  const files = [new File([PNG], 'a.png', { type: 'image/png' }), new File([JPEG], 'b.jpeg', { type: 'image/jpeg' }),
    new File([PNG], 'scan', { type: 'image/png' })]; // no extension: taken from the type
  const { error, urls } = await ed.upload(files);
  assert.equal(error, ERR.No);
  assert.equal(urls.length, 3);
  assert.deepEqual(Object.keys(ed.documentUrls), ['media/hetu1.png', 'media/hetu2.jpg', 'media/hetu3.png']);
  assert.deepEqual(Object.values(ed.documentUrls), [...urls]);
  assert.equal(new Set(urls).size, 3);
  // A pasted picture afterwards gets the next number (the stand-in server's imgurls).
  const socket = t.win.HetuOfficeSocketIO();
  const got = [];
  socket.on('message', (m) => got.push(m));
  await tick(5);
  socket.emit('message', { type: 'openDocument', message: { c: 'imgurls', data: ['data:image/png;base64,iVBORw0KGgo='] } });
  await tick(100);
  const answer = got.find((m) => m.type === 'documentOpen' && m.data && m.data.type === 'imgurls');
  assert.equal(answer.data.data.urls[0].path, 'media/hetu4.png');
});

test('pictures from a file: no network request at all (only GET of the editor\'s own files is ever allowed)', async () => {
  const t = setup();
  await t.open();
  const ed = patchedEditor(t.win);
  const before = t.requests.length;
  await ed.upload([new File([JPEG], 'p.jpg', { type: 'image/jpeg' })]);
  await ed.upload([new File([PNG], 'x.exe', { type: 'application/octet-stream' })]);
  const urlsAnswer = await new Promise((resolve) => ed.frame.UploadImageUrls(['data'], 'doc-1', 'u', 'jwt', '', '', '', resolve));
  assert.deepEqual([...urlsAnswer], [], 'UploadImageUrls (desktop app only) answers as a failed upload, without a request');
  assert.deepEqual(ed.requests, [], 'the editor made no request');
  assert.deepEqual(t.requests.slice(before), [], 'the bridge made no request');
  for (const r of [...t.requests, ...ed.requests]) assert.equal(r.method, 'GET', r.url);
  // The check itself works: outside Hetu (no bridge) the same code POSTs to the upload address, as upstream does.
  const outside = patchedEditor({});
  outside.frame.UploadImageFiles([new File([JPEG], 'p.jpg')], 'doc-1', 'u', 'jwt', '', '', '', () => {});
  assert.deepEqual(outside.requests, [{ method: 'POST', url: '../../../../upload/doc-1' }]);
});

test('pictures from a file: a file that is not a picture, too big, unreadable, or no file open: the editor\'s error, nothing kept', async () => {
  const t = setup();
  await t.open();
  const ed = patchedEditor(t.win);
  assert.equal((await ed.upload([new File([PNG], 'virus.exe', { type: 'application/x-msdownload' })])).error, ERR.UplImageExt);
  const big = { name: 'huge.png', type: 'image/png', size: 25000001, arrayBuffer: async () => new ArrayBuffer(8) };
  assert.equal((await ed.upload([big])).error, ERR.UplImageSize);
  // TIFF: the editor's file dialog takes it, but a browser cannot draw it (the document server would convert it).
  assert.equal((await ed.upload([new File([PNG], 'scan.tif', { type: 'image/tiff' })])).error, ERR.UplImageExt);
  assert.equal((await ed.upload([new File([PNG], 'scan.TIFF', { type: '' })])).error, ERR.UplImageExt);
  assert.equal((await ed.upload([new File([PNG], 'scan', { type: 'image/tiff' })])).error, ERR.UplImageExt);
  assert.equal((await ed.upload([new File([PNG], 'ok.png', { type: 'image/png' }), new File([PNG], 'b.tiff')])).error, ERR.UplImageExt);
  const broken = { name: 'b.png', type: 'image/png', size: 8, arrayBuffer: async () => { throw new Error('gone'); } };
  // One good and one unreadable picture: neither is kept.
  assert.equal((await ed.upload([new File([PNG], 'ok.png', { type: 'image/png' }), broken])).error, ERR.UplImageUrl);
  assert.deepEqual(ed.documentUrls, {});
  t.fromApp({ hetuOffice: 1, type: 'save' });
  await tick(400);
  assert.deepEqual([...t.fs.files.keys()].filter((f) => f.startsWith('/working/media/')), [], 'nothing went to x2t');
  // A bridge without the picture stand-in (an older page) or a closed file: an error, never an upload.
  const old = patchedEditor({ HetuOfficeSocketIO() {} });
  assert.equal((await old.upload([new File([PNG], 'a.png')])).error, ERR.UplImageUrl);
  assert.deepEqual(old.requests, []);
  t.fromApp({ hetuOffice: 1, type: 'close' });
  assert.equal((await ed.upload([new File([PNG], 'a.png')])).error, ERR.UplImageUrl);
  assert.deepEqual(ed.requests, []);
});

// ---- Save while a save runs (19 Dec 2026, audit M3 left to the app) ------------------------------------------
test('a second save while the first is running gets no answer of its own: exactly one "saved" follows', async () => {
  const t = setup();
  await t.open();
  t.sent.length = 0;
  t.fromApp({ hetuOffice: 1, type: 'save' });
  t.fromApp({ hetuOffice: 1, type: 'save' });
  await tick(5);
  assert.deepEqual(t.sent, [], 'no immediate answer (an "error" would fail the app\'s waiting save)');
  await tick(400);
  assert.deepEqual(t.types(), ['saved']);
  // Once the first is done, a new save works again.
  t.fromApp({ hetuOffice: 1, type: 'save' });
  await tick(400);
  assert.deepEqual(t.types(), ['saved', 'saved']);
});
