// 30 Dec 2026 (OF-60): two real browser pages with the real built editor and this repo's bridge, for the tests in this folder.
// Not part of `node --test tests/*.mjs` (it needs a built editor and Chrome). By hand:
//   SITE=<an unpacked release .tar.gz> PLAYWRIGHT_FROM=<folder with node_modules/playwright-core> CHROME=/usr/bin/google-chrome \
//   FILES=<folder with blank.docx, tpl-letter.docx, tpl-budget.xlsx, tpl-pitch.pptx> node tests/live/together.live.mjs
// The editor's address and the app's address are two origins, as on the real site. The "server" here only numbers what
// it is given and hands it to everybody, late and to each page at another speed.
import fs from 'node:fs';
import http from 'node:http';
import path from 'node:path';
import { createRequire } from 'node:module';
import { fileURLToPath } from 'node:url';

const here = path.dirname(fileURLToPath(import.meta.url));
const repo = path.resolve(here, '../..');
export const SITE = path.resolve(process.env.SITE || '');
export const FILES = path.resolve(process.env.FILES || '');
if (!process.env.SITE || !fs.existsSync(path.join(SITE, 'v'))) { console.log('SITE is not set: not run'); process.exit(2); }
const { chromium } = createRequire(path.join(path.resolve(process.env.PLAYWRIGHT_FROM || '.'), 'x.js'))('playwright-core');
const base = `v/${fs.readdirSync(path.join(SITE, 'v'))[0]}`;
const TYPES = { '.html': 'text/html', '.js': 'text/javascript', '.css': 'text/css', '.json': 'application/json', '.wasm': 'application/wasm', '.svg': 'image/svg+xml', '.png': 'image/png' };
const listen = (fn) => new Promise((ok) => { const s = http.createServer(fn); s.listen(0, '127.0.0.1', () => ok([s, `http://127.0.0.1:${s.address().port}`])); });

const HOST = `<!doctype html><meta charset="utf-8"><style>html,body,iframe{margin:0;border:0;width:100%;height:100%;overflow:hidden}</style><body><script>
const got = []; let frame, wait = [];
const b64 = (b) => { const u = new Uint8Array(b); let s = ''; for (let i = 0; i < u.length; i += 32768) s += String.fromCharCode.apply(null, u.subarray(i, i + 32768)); return btoa(s); };
const un = (s) => Uint8Array.from(atob(s), (c) => c.charCodeAt(0)).buffer;
window.start = (editor) => { frame = document.createElement('iframe'); frame.setAttribute('sandbox', 'allow-scripts allow-same-origin'); frame.src = editor; window.ORIGIN = new URL(editor).origin; document.body.appendChild(frame); };
window.addEventListener('message', (e) => { if (e.source !== frame.contentWindow || e.origin !== window.ORIGIN) return; const d = e.data;
  if (d.type === 'liveOut') { window.liveOut(b64(d.bytes)); return; }
  if (d.type === 'livePass') { window.livePass(b64(d.bytes)); return; }
  const m = { ...d }; if (m.bytes) m.bytes = b64(m.bytes); got.push(m);
  if (d.type === 'dirty') window.dirty = d.dirty;
  wait = wait.filter((w) => { const at = got.findIndex((x) => w.types.includes(x.type)); if (at < 0) return true; w.ok(got.splice(at, 1)[0]); return false; }); });
window.tell = (type, extra = {}, bytes) => { const m = { hetuOffice: 1, type, ...extra }; const t = []; if (bytes) { m.bytes = un(bytes); t.push(m.bytes); } frame.contentWindow.postMessage(m, window.ORIGIN, t); };
window.answer = (types, ms = 60000) => new Promise((ok, no) => { const at = got.findIndex((x) => types.includes(x.type)); if (at >= 0) return ok(got.splice(at, 1)[0]); wait.push({ types, ok }); setTimeout(() => no(new Error('no ' + types + '; got ' + got.map((g) => g.type + (g.reason || '')))), ms); });
</script></body>`;

export async function kit({ headless = true } = {}) {
  let appOrigin;
  const [s1, app] = await listen((q, r) => { r.setHeader('content-type', 'text/html'); r.end(HOST); });
  appOrigin = app;
  const [s2, editor] = await listen((q, r) => {
    const p = decodeURIComponent(new URL(q.url, 'http://x').pathname);
    let body;
    if (p === '/') body = fs.readFileSync(path.join(repo, 'bridge/index.html'), 'utf8').replaceAll('__BASE__', base).replaceAll('__CHANGED__', 'test');
    else if (p === `/${base}/hetu/origins.js`) body = `window.HETU_OFFICE_APP_ORIGINS = ['${appOrigin}'];`;
    else if (p.startsWith(`/${base}/hetu/`) && fs.existsSync(path.join(repo, 'bridge/hetu', path.basename(p)))) body = fs.readFileSync(path.join(repo, 'bridge/hetu', path.basename(p)));
    else { const f = path.join(SITE, path.normalize(p)); if (!f.startsWith(SITE) || !fs.existsSync(f) || fs.statSync(f).isDirectory()) { r.statusCode = 404; return r.end(); } body = fs.readFileSync(f); }
    r.setHeader('content-type', TYPES[path.extname(p)] || (p === '/' ? 'text/html' : 'application/octet-stream'));
    r.end(body);
  });
  const browser = await chromium.launch({ headless, executablePath: process.env.CHROME || undefined, args: ['--no-sandbox', '--disable-background-networking', '--no-first-run'] });
  return { app, editor, browser, close: async () => { await browser.close(); s1.close(); s2.close(); } };
}

// The numbering server of the test. Holds only bytes.
export class Relay {
  constructor() { this.log = []; this.pages = new Map(); this.bytes = 0; this.passes = 0; }
  add(from, kind, bytes) {
    const e = { seq: this.log.length + 1, at: Date.now(), from, kind, bytes };
    this.log.push(e); this.bytes += bytes ? bytes.length * 0.75 : 0;
    for (const p of this.pages.values()) p.push(e);
  }
  leave(from) { this.pages.delete(from); this.add(from, 'leave'); }
}

export class Person {
  constructor(k, relay, me, name, { lag = 40 } = {}) { Object.assign(this, { k, relay, me, name, lag }); this.queue = Promise.resolve(); this.errors = []; }
  push(e) {
    const due = Date.now() + this.lag;
    this.queue = this.queue.then(async () => {
      if (due > Date.now()) await new Promise((ok) => setTimeout(ok, due - Date.now()));
      if (this.held) await this.held;
      await this.page.evaluate(([x, b]) => window.tell('liveIn', x, b), [{ seq: e.seq, at: e.at, from: e.from, kind: e.kind }, e.bytes]).catch(() => {});
    });
  }
  async open(name, b64, { live = true, view = false } = {}) {
    const ctx = await this.k.browser.newContext({ viewport: { width: 1280, height: 860 } });
    this.page = await ctx.newPage();
    this.page.on('pageerror', (e) => this.errors.push(String(e.message)));
    this.page.on('console', (m) => { if (m.type() === 'error' || /Hetu Office/.test(m.text())) this.errors.push(m.text()); });
    let out = Promise.resolve();
    await this.page.exposeFunction('liveOut', (b) => { const due = Date.now() + this.lag; out = out.then(async () => { if (due > Date.now()) await new Promise((ok) => setTimeout(ok, due - Date.now())); this.relay.add(this.me, 'msg', b); }); });
    await this.page.exposeFunction('livePass', (b) => { this.relay.passes++; for (const p of this.relay.pages.values()) if (p !== this) p.page.evaluate(([f, x]) => window.tell('livePass', { from: f }, x), [this.me, b]).catch(() => {}); });
    await this.page.goto(this.k.app);
    await this.page.evaluate((e) => window.start(e), this.k.editor + '/');
    await this.page.evaluate(() => window.answer(['ready', 'error']));
    this.ext = name.split('.').pop();
    await this.page.evaluate(([n, b, o]) => window.tell('open', { name: n, ...o }, b), [name, b64, { ...(view && { view: true }), ...(live && { live: { me: this.me, id: this.me.split('-')[0], name: this.name } }) }]);
    if (live) { for (const e of this.relay.log) this.push(e); this.relay.pages.set(this.me, this); }
    const r = await this.page.evaluate(() => window.answer(['opened', 'error', 'liveFailed'], 90000));
    if (r.type !== 'opened') throw new Error(`${this.name}: ${r.type} ${r.reason} ${this.errors.join(' | ')}`);
    return this;
  }
  get bridge() { return this.page.frames().find((f) => f.url() === this.k.editor + '/'); }
  get inner() { return this.page.frames().find((f) => /\/main\/index/.test(f.url())); }
  text() { return this.bridge.evaluate((ext) => { const w = document.querySelector('iframe[name="frameEditor"]').contentWindow; const api = w.editor || w.editorCell || w.Asc.editor; return window.HetuOfficeAsk.words(ext, api.getJsApi()); }, this.ext); }
  async save() { await this.page.evaluate(() => window.tell('save')); const m = await this.page.evaluate(() => window.answer(['saved', 'error'], 60000)); if (m.type !== 'saved') throw new Error('save: ' + m.reason); return m; }
  tell(type, extra) { return this.page.evaluate(([t, x]) => window.tell(t, x), [type, extra]); }
  dirty() { return this.page.evaluate(() => window.dirty === true); }
  async close({ say = true } = {}) { if (say) this.relay.leave(this.me); await this.page.context().close(); }
}
export const until = async (what, fn, ms = 20000) => { const t = Date.now(); let last; for (;;) { last = await fn(); if (last) return last; if (Date.now() - t > ms) throw new Error('not in time: ' + what); await new Promise((ok) => setTimeout(ok, 150)); } };
export const file = (n) => fs.readFileSync(path.join(FILES, n)).toString('base64');
