#!/usr/bin/env node
// Hetu Office: puts the built parts together into the site that is served (Copyright (C) 2026 TRANSMONY Ltd., AGPL v3).
//
//   node tools/assemble.mjs --webapps <web-apps/deploy/web-apps> --sdkjs <sdkjs/deploy/sdkjs> --fonts <dir>
//        --x2t <dir with x2t.js, x2t.wasm> --upstream <dir with sdkjs/ and web-apps/ sources> --out <site>
//        --build <build id> --changed "<date>"
//
// The site:
//   index.html                     the bridge page (no-cache; the only file outside v/)
//   v/<build>/hetu/                bridge.js, ask.js, together.js, origins.js, bridge.css, build.json
//   v/<build>/web-apps/ sdkjs/     the ONLYOFFICE editors as built
//   v/<build>/fonts/               fonts (ONLYOFFICE core-fonts only)
//   v/<build>/x2t/                 the converter (WebAssembly)
//   v/<build>/LICENSE.txt, NOTICE.txt, 3DPARTY-*.md
//
// The editor's address sends a Content-Security-Policy without 'unsafe-inline' for scripts, so the inline <script>
// blocks of the built pages are moved into files beside them (same code, same order), and the one inline handler
// web-apps uses (a stylesheet loaded with media="print" onload="this.media='all'") becomes a plain stylesheet.
// The service worker of the editors (it caches files in the browser) is left out.
import fs from 'node:fs';
import path from 'node:path';
import crypto from 'node:crypto';
import { fileURLToPath } from 'node:url';

const args = {};
for (let i = 2; i < process.argv.length; i += 2) args[process.argv[i].replace(/^--/, '')] = process.argv[i + 1];
for (const k of ['webapps', 'sdkjs', 'fonts', 'x2t', 'upstream', 'out', 'build', 'changed']) {
  if (!args[k]) throw new Error(`missing --${k}`);
}
if (!/^[0-9A-Za-z.\-]+$/.test(args.build)) throw new Error('bad --build');

const repo = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const out = path.resolve(args.out);
const base = `v/${args.build}`;
const root = path.join(out, base);
const problems = [];

function copyDir(from, to) {
  fs.mkdirSync(to, { recursive: true });
  fs.cpSync(from, to, { recursive: true });
}
function walk(dir, fn) {
  for (const e of fs.readdirSync(dir, { withFileTypes: true })) {
    const p = path.join(dir, e.name);
    if (e.isDirectory()) walk(p, fn);
    else fn(p);
  }
}

fs.rmSync(out, { recursive: true, force: true });
copyDir(args.webapps, path.join(root, 'web-apps'));
copyDir(args.sdkjs, path.join(root, 'sdkjs'));
// Fonts: AllFonts.js and the previews go into sdkjs/common, the font files into fonts/.
copyDir(path.join(args.fonts, 'sdkjs'), path.join(root, 'sdkjs'));
copyDir(path.join(args.fonts, 'fonts'), path.join(root, 'fonts'));
fs.mkdirSync(path.join(root, 'x2t'), { recursive: true });
for (const f of ['x2t.js', 'x2t.wasm']) fs.copyFileSync(path.join(args.x2t, f), path.join(root, 'x2t', f));
copyDir(path.join(repo, 'bridge', 'hetu'), path.join(root, 'hetu'));

// No service worker (it would keep the editor's files in the browser's Cache storage).
fs.rmSync(path.join(root, 'sdkjs', 'common', 'serviceworker'), { recursive: true, force: true });
walk(root, (p) => {
  if (path.basename(p) === 'document_editor_service_worker.js') fs.rmSync(p);
});

// The editors' help pages are not offered (customization.help is off): left out, they are most of the files.
for (const app of fs.readdirSync(path.join(root, 'web-apps', 'apps'))) {
  for (const part of ['main', 'mobile']) {
    fs.rmSync(path.join(root, 'web-apps', 'apps', app, part, 'resources', 'help'), { recursive: true, force: true });
  }
}

// Inline scripts -> files.
let moved = 0;
let pages = 0;
const handlers = [];
walk(root, (p) => {
  if (!/\.html?$/i.test(p)) return;
  let html = fs.readFileSync(p, 'utf8');
  const before = html;
  html = html.replace(/\smedia=(["'])print\1\s+onload=(["'])this\.media=(\\?['"])all\3\2/gi, ' media="all"');
  let n = 0;
  html = html.replace(/<script\b([^>]*)>([\s\S]*?)<\/script\s*>/gi, (all, attrs, code) => {
    if (/\bsrc\s*=/i.test(attrs)) return all;
    const type = /\btype\s*=\s*["']?([^"'\s>]+)/i.exec(attrs);
    if (type && !/^(text|application)\/(javascript|ecmascript)$|^module$/i.test(type[1])) return all;
    if (!code.trim()) return all;
    n += 1;
    const hash = crypto.createHash('sha256').update(code).digest('hex').slice(0, 10);
    const name = `${path.basename(p).replace(/\.html?$/i, '')}.inline-${n}-${hash}.js`;
    fs.writeFileSync(path.join(path.dirname(p), name), code);
    return `<script${attrs} src="${name}"></script>`;
  });
  const tagHandlers = html.match(/<[a-z][^>]*\son[a-z]+\s*=\s*["'][^>]*>/gi) || [];
  for (const t of tagHandlers) handlers.push(`${path.relative(root, p)}: ${t.slice(0, 160)}`);
  if (html !== before) {
    fs.writeFileSync(p, html);
    pages += 1;
    moved += n;
  }
});
console.log(`inline scripts moved to files: ${moved} in ${pages} pages`);
if (handlers.length) {
  console.log(`inline event handlers left (blocked by the CSP; listed for review): ${handlers.length}`);
  for (const h of handlers.slice(0, 60)) console.log(`  ${h}`);
}
// The editor pages themselves must have none left.
for (const h of handlers) {
  if (/^web-apps\/apps\/(document|spreadsheet|presentation|pdf)editor\/(main|mobile)\/index(_loader)?\.html:/.test(h.replace(/\\/g, '/'))) {
    problems.push(`inline handler in an editor page: ${h}`);
  }
}

// Notices.
fs.copyFileSync(path.join(repo, 'LICENSE.txt'), path.join(root, 'LICENSE.txt'));
fs.copyFileSync(path.join(repo, 'NOTICE.txt'), path.join(root, 'NOTICE.txt'));
for (const [name, from] of [['3DPARTY-sdkjs.md', 'sdkjs/3DPARTY.md'], ['3DPARTY-web-apps.md', 'web-apps/3DPARTY.md']]) {
  const src = path.join(args.upstream, from);
  if (fs.existsSync(src)) fs.copyFileSync(src, path.join(root, name));
}
const pins = Object.fromEntries(fs.readFileSync(path.join(repo, 'UPSTREAM.env'), 'utf8').split('\n')
  .filter((l) => /^[A-Z0-9_]+=/.test(l)).map((l) => [l.slice(0, l.indexOf('=')), l.slice(l.indexOf('=') + 1)]));
fs.writeFileSync(path.join(root, 'hetu', 'build.json'), JSON.stringify({
  build: args.build,
  source: 'https://github.com/transmony-hub/hetu-office-editor',
  commit: process.env.GITHUB_SHA || '',
  changed: args.changed,
  upstream: pins
}, null, 2) + '\n');
// The ONLYOFFICE version for the bridge's stand-in server (it must name the same version as the editor).
fs.writeFileSync(path.join(root, 'hetu', 'build.js'), '// Written by tools/assemble.mjs from UPSTREAM.env.\n' +
  'window.HETU_OFFICE_BUILD = ' + JSON.stringify({
    build: args.build,
    onlyofficeVersion: pins.ONLYOFFICE_VERSION,
    onlyofficeBuild: Number(pins.ONLYOFFICE_BUILD)
  }) + ';\n');

// The bridge page.
let index = fs.readFileSync(path.join(repo, 'bridge', 'index.html'), 'utf8');
index = index.replaceAll('__BASE__', base).replaceAll('__CHANGED__', args.changed);
fs.writeFileSync(path.join(out, 'index.html'), index);

// Checks.
const must = [
  'web-apps/apps/api/documents/api.js',
  'web-apps/apps/documenteditor/main/index.html',
  'web-apps/apps/spreadsheeteditor/main/index.html',
  'web-apps/apps/presentationeditor/main/index.html',
  'web-apps/apps/pdfeditor/main/index.html',
  // the built screens (the build must not have skipped them)
  ...['documenteditor', 'spreadsheeteditor', 'presentationeditor', 'pdfeditor'].flatMap((a) =>
    [`web-apps/apps/${a}/main/app.js`, `web-apps/apps/${a}/main/code.js`]),
  // the phone screens (bridge.js uses them on phones)
  ...['documenteditor', 'spreadsheeteditor', 'presentationeditor'].flatMap((a) =>
    [`web-apps/apps/${a}/mobile/index.html`, `web-apps/apps/${a}/mobile/dist/js/app.js`]),
  'sdkjs/word/sdk-all-min.js',
  'sdkjs/cell/sdk-all-min.js',
  'sdkjs/slide/sdk-all-min.js',
  'sdkjs/common/AllFonts.js',
  'x2t/x2t.js',
  'x2t/x2t.wasm',
  'hetu/ask.js',
  'hetu/together.js',
  'hetu/bridge.js',
  'hetu/origins.js',
  'hetu/build.js'
];
for (const m of must) if (!fs.existsSync(path.join(root, m))) problems.push(`missing ${m}`);
const fontCount = fs.existsSync(path.join(root, 'fonts')) ? fs.readdirSync(path.join(root, 'fonts')).length : 0;
if (fontCount < 20) problems.push(`only ${fontCount} font files`);
// Our changes to the editor (patches/sdkjs: the local stand-in server, and since 19 Dec 2026 the local Download as /
// Print) must be in the built engine of every editor the app opens.
for (const ed of ['word', 'cell', 'slide']) {
  const dir = path.join(root, 'sdkjs', ed);
  for (const mark of ['HetuOfficeSocketIO', 'HetuOfficeDownloadAs']) {
    let found = false;
    if (fs.existsSync(dir)) {
      for (const f of fs.readdirSync(dir)) {
        if (/^sdk-all.*\.js$/.test(f) && fs.readFileSync(path.join(dir, f), 'utf8').includes(mark)) found = true;
      }
    }
    if (!found) problems.push(`the Hetu change ${mark} is not in sdkjs/${ed}`);
  }
}
// Plain files and folders only (the deploy refuses links too).
walk(out, (p) => { if (fs.lstatSync(p).isSymbolicLink()) problems.push(`link: ${path.relative(out, p)}`); });
// No inline scripts left anywhere.
walk(out, (p) => {
  if (!/\.html?$/i.test(p)) return;
  const html = fs.readFileSync(p, 'utf8');
  const re = /<script\b([^>]*)>([\s\S]*?)<\/script\s*>/gi;
  let m;
  while ((m = re.exec(html))) {
    const type = /\btype\s*=\s*["']?([^"'\s>]+)/i.exec(m[1]);
    const js = !type || /^(text|application)\/(javascript|ecmascript)$|^module$/i.test(type[1]);
    if (js && !/\bsrc\s*=/i.test(m[1]) && m[2].trim()) problems.push(`inline script left in ${path.relative(out, p)}`);
  }
});
let files = 0;
let bytes = 0;
walk(out, (p) => { files += 1; bytes += fs.statSync(p).size; });
console.log(`site: ${files} files, ${(bytes / 1e6).toFixed(1)} MB, ${fontCount} fonts, build ${args.build}`);
if (problems.length) {
  console.error(problems.map((p) => `PROBLEM: ${p}`).join('\n'));
  process.exit(1);
}
