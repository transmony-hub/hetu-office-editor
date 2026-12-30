/*
 * Hetu Office bridge.
 * Copyright (C) 2026 TRANSMONY Ltd. Licensed under the GNU Affero General Public License v3 (see LICENSE.txt).
 *
 * This page is the editor frame that the Hetu app opens. It holds the ONLYOFFICE editors (web-apps + sdkjs, built
 * from the pinned upstream versions, see UPSTREAM.env) and does three things:
 *
 * 1. Talks to the Hetu app (window.parent) with the Hetu Office messages, version 1, both ways
 *    { hetuOffice: 1, type, ... }:
 *      editor -> app: ready | opened | dirty { dirty } | saved { bytes } | error
 *                     | requestSave | exported { id, purpose, format, name, mime, bytes } | exportFailed { id, purpose,
 *                     format, reason } | askText { id, bytes } | askDone { id } | askFailed { id, reason }
 *      app -> editor: open { name, bytes } | save | clean | close | export { id, format, purpose }
 *                     | askRead { id } | askApply { id, bytes } | askUndo { id }
 *    and, only for a file that two people have open (OF-60, 30 Dec 2026, together.js):
 *      editor -> app: ready carries live: "1" | liveOut { bytes } | livePass { bytes } | liveFailed { reason } | saved carries seq
 *      app -> editor: open carries view: true (reading only) and live { me, id, name }
 *                     | liveIn { seq, at, from, kind, bytes } | livePass { from, bytes } | liveSaved { seq }
 *                     | liveEnd { reason }
 *    Messages are taken only from window.parent with an allowed origin (hetu/origins.js), and sent only to that
 *    origin (never "*"). After answering save, "dirty: true" is sent again on the next change; "clean" clears the
 *    flag only when nothing changed since that save.
 *    19 Dec 2026 (Mukul: "files must work exactly like MS Office: save, download, PDF, print, and the shortcuts"):
 *      - requestSave: Ctrl+S / Cmd+S inside the editor. The app runs its own save (it sends "save"; the file is locked
 *        and saved as a new version there, with the conflict check). The browser's Save dialog never opens here.
 *      - export { id, format, purpose }: the app asks for a copy. format = the file's own type (docx | xlsx | pptx),
 *        pdf, or csv (spreadsheets: the active sheet, UTF-8, comma); purpose = "download" (default) or "print" (a PDF
 *        laid out for printing; format is then pdf). id: 1-64 letters, digits, "-" or "_", given back as it is.
 *      - exported: the copy, moved (not copied) to the app, from an export request OR from the editor's own
 *        File > Download as (id "", purpose "download") / Print, Ctrl+P (id "", purpose "print"). With purpose "print"
 *        the app prints the PDF itself: this frame is sandboxed without allow-modals, so it cannot open the print
 *        dialog. The app decides where a download goes (device, Drive or Vault folder, chat).
 *      - exportFailed: no copy (reason: format | busy | closed | convert). Never "error", so a save waiting for its
 *        answer is not failed by a failed export.
 *    29 Dec 2026 ("Ask Hetu", ask.js; the bar is in the app):
 *      - opened carries ask: "1" when this build can do the following (an app with an older editor shows no bar).
 *      - askRead: the text of the open file, for the question the person sent -> askText (bytes = JSON, UTF-8). The app
 *        asks for it only after the person pressed the button that says so. Nothing in the file changes.
 *      - askApply { bytes }: the changes the person accepted (JSON), as ONE undo step -> askDone. Checked again here.
 *      - askUndo: takes that step back, only while nothing else was changed since -> askDone.
 *      - askFailed reason: busy | closed | format | changed (the file says something else by now) | special (a picture,
 *        link or field is in the way) | failed. In each case nothing in the file is changed.
 * 2. Converts the file in this browser with x2t (ONLYOFFICE core, compiled to WebAssembly): .docx/.xlsx/.pptx to the
 *    editor's own format on open, and back on save, export (also to PDF and CSV) and print. Nothing is uploaded
 *    anywhere. For a PDF the fonts the print drawing names are fetched again from this address (they are the editor's
 *    own files, from the browser's cache) and given to x2t.
 * 3. Stands in for the ONLYOFFICE document server: the one upstream change (patches/sdkjs) makes the editor use
 *    window.parent.HetuOfficeSocketIO (below) instead of a network socket. It answers the editor the way a single-user
 *    server does (licence, auth, open, locks, save acknowledgements) and keeps nothing. The second change
 *    (patches/sdkjs/0002) sends "Download as" and "Print" to window.parent.HetuOfficeDownloadAs (below) instead.
 *    The third (patches/sdkjs/0003, 19 Dec 2026) hands pictures from a file (Insert > Image > From file, drag and
 *    drop, a picture fill) to window.parent.HetuOfficeUploadImages (below) instead of uploading them: they are kept
 *    in this page, as pasted pictures are.
 *
 * 4. Two people in one file (OF-60, 30 Dec 2026; together.js). The editor's own co-editing messages are not answered here
 *    at once: they go to the app (liveOut), which locks them with the file's own key and sends them through Hetu's
 *    server. The server can only number them. They come back (liveIn) in the same order to everybody, and the Room of
 *    together.js, the same in every browser, works out the answers. This page still has no network and no key.
 *      - liveOut: one piece (at most LIVE_PIECE bytes) of a message; the app sends the pieces one after the other.
 *        The editor itself does not wait for that way wherever the Room knows the answer already (31 Dec 2026, liveTurn,
 *        liveHandOver, liveEarly): it takes no key while it waits.
 *      - livePass: where the person's cursor is; not kept, may be lost.
 *      - liveFailed reason: differs (the opened file is not the same as the other person's: other version of the editor)
 *        | again (we both wrote in the same cell in the same moment: open the file again) | order (a message is missing) | lost (away too long, somebody else went on) | big (too much at once).
 *        The file then stays open for reading and for a copy; nothing more is sent.
 *      - saved { seq }: every change up to that number is in the file that was handed over.
 *
 * Rules (checked in review): no storage (localStorage, IndexedDB, Cache), no navigation, no network except the
 * editor's own files from this address.
 */
(function () {
  'use strict';

  var VERSION = 1;
  var APP_ORIGINS = (window.HETU_OFFICE_APP_ORIGINS || []).slice();
  // The ONLYOFFICE version of this build (hetu/build.js, written by tools/assemble.mjs from UPSTREAM.env): the
  // stand-in server must name the same version as the editor, or the editor asks to reload.
  var BUILD = {
    version: String((window.HETU_OFFICE_BUILD && window.HETU_OFFICE_BUILD.onlyofficeVersion) || '9.3.0'),
    number: Number((window.HETU_OFFICE_BUILD && window.HETU_OFFICE_BUILD.onlyofficeBuild) || 140)
  };
  var KINDS = {
    docx: { documentType: 'word', mode: 'edit', x2t: true },
    xlsx: { documentType: 'cell', mode: 'edit', x2t: true },
    pptx: { documentType: 'slide', mode: 'edit', x2t: true },
    pdf: { documentType: 'pdf', mode: 'view', x2t: false }
  };
  // What a file can be exported as (19 Dec 2026): its own type, PDF, and for spreadsheets CSV. The numbers are
  // ONLYOFFICE's file type codes (sdkjs common/commonDefines.js c_oAscFileType, the same as x2t's).
  var FORMATS = {
    docx: { code: 0x0041, mime: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' },
    xlsx: { code: 0x0101, mime: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' },
    pptx: { code: 0x0081, mime: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' },
    csv: { code: 0x0104, mime: 'text/csv' },
    pdf: { code: 0x0201, mime: 'application/pdf' }
  };
  var EXPORTS = { docx: ['docx', 'pdf'], xlsx: ['xlsx', 'pdf', 'csv'], pptx: ['pptx', 'pdf'], pdf: ['pdf'] };
  var CANVAS_PDF = 0x2004; // x2t: the editor's print drawing (AVS_OFFICESTUDIO_FILE_CANVAS_PDF)
  var EXPORT_WAIT = 60000; // an export the editor did not start within this time is answered "busy"
  var CONVERT_WAIT = 120000; // a conversion not finished within this time is answered "convert" (editor unblocked)
  var LANGS = ['en', 'ar', 'de', 'es', 'fr', 'hi', 'it', 'ja', 'ko', 'nl', 'pl', 'pt', 'ru', 'tr', 'uk', 'zh'];

  // Where this script is served from (v/<build>/hetu/bridge.js): x2t and the editor files are beside it.
  var BASE = (function () {
    var s = document.currentScript && document.currentScript.src;
    return s ? new URL('../', s).href : new URL('./', location.href).href;
  })();

  var appOrigin = null; // fixed by the first good message
  var state = 'idle'; // idle -> opening -> open -> closed
  var editor = null;
  var kind = null;
  var fileExt = '';
  var blobUrls = [];
  var dirty = false;
  var announceNext = false; // after a save: say "dirty: true" again on the next change
  var changedSinceSave = false;
  // The editor's own "modified" state: true from an edit until the editor has handed that edit to the (stand-in)
  // server, which it does on a timer (about 2 s). Used by save, so edits made BEFORE a save are not taken for
  // edits made after it.
  var editorModified = false;
  var saving = false;
  var mediaFiles = {}; // 'media/x.png' -> bytes written into x2t for save and export (the file's and pasted pictures)
  var docName = ''; // the name the file was opened with
  var pdfBytes = null; // a PDF opened for viewing: exported / printed as it is
  var pendingExport = null; // { id, format, purpose, timer }: the app's export request until the editor hands it over
  var exporting = 0; // conversions running
  // The app's export requests are numbered (exportSeq) and the number goes with the editor's options to
  // HetuOfficeDownloadAs (patches/sdkjs/0002, hetuSeq). A copy whose request was already answered "busy" is dropped
  // (busySeqs), so the app never takes it for a download or print the person started; a copy without a number is the
  // person's own (menu, Ctrl+P) and is always handed over (19 Dec 2026).
  var exportSeq = 0;
  var busySeqs = {};
  var fontBytes = {}; // font file id -> bytes for x2t (public font files of this editor, kept until the page goes)

  var live = null; // two people in one file (OF-60, 30 Dec 2026): see "Two people in one file" below
  var livePictures = {}; // path -> address of a picture the other person put in
  var viewing = false; // opened for reading only (30 Dec 2026, OF-60)
  function canEdit() { return !!kind && kind.mode === 'edit' && !viewing; }

  // ---------------------------------------------------------------------------------------------------------------
  // Storage: the editors keep small UI settings in localStorage. Nothing of the document is kept there, but the rule
  // is "nothing in the browser's storage", so it is wiped when this page starts and when the editor closes, and no
  // service worker or cache is left behind.
  function wipeStorage() {
    try { window.localStorage.clear(); } catch (e) { /* storage blocked: nothing to wipe */ }
    try { window.sessionStorage.clear(); } catch (e) { /* idem */ }
    try {
      if (navigator.serviceWorker && navigator.serviceWorker.getRegistrations) {
        navigator.serviceWorker.getRegistrations().then(function (rs) {
          rs.forEach(function (r) { r.unregister(); });
        }, function () {});
      }
    } catch (e) { /* idem */ }
    try {
      if (window.caches && window.caches.keys) {
        window.caches.keys().then(function (ks) {
          ks.forEach(function (k) { window.caches.delete(k); });
        }, function () {});
      }
    } catch (e) { /* idem */ }
  }

  // ---------------------------------------------------------------------------------------------------------------
  // Messages to and from the Hetu app.
  function post(type, extra, transfer) {
    if (window.parent === window) return;
    var msg = { hetuOffice: VERSION, type: type };
    if (extra) for (var k in extra) if (Object.prototype.hasOwnProperty.call(extra, k)) msg[k] = extra[k];
    var targets = appOrigin ? [appOrigin] : APP_ORIGINS;
    for (var i = 0; i < targets.length; i++) {
      try {
        // A transferred buffer can be moved only once; it goes only to the one known origin.
        window.parent.postMessage(msg, targets[i], appOrigin ? (transfer || []) : []);
      } catch (e) { /* a parent with another origin: dropped by the browser */ }
    }
  }

  function fail(reason, err) {
    if (err && window.console) console.error('Hetu Office:', reason, err);
    post('error', { reason: String(reason || 'error') });
  }

  function setDirty() {
    changedSinceSave = true;
    if (!dirty || announceNext) {
      dirty = true;
      announceNext = false;
      post('dirty', { dirty: true });
    }
  }

  window.addEventListener('message', function (e) {
    if (e.source !== window.parent || window.parent === window) return;
    if (APP_ORIGINS.indexOf(e.origin) < 0) return;
    if (appOrigin && e.origin !== appOrigin) return;
    var d = e.data;
    if (!d || typeof d !== 'object' || d.hetuOffice !== VERSION || typeof d.type !== 'string') return;
    appOrigin = e.origin;
    try {
      switch (d.type) {
        case 'open': onOpen(d.name, d.bytes, d); break;
        case 'save': onSave(); break;
        case 'clean': onClean(); break;
        case 'close': onClose(); break;
        case 'export': onExport(d); break;
        case 'liveIn': if (live) liveIn(d); break;
        case 'livePass': if (live) livePassIn(d); break;
        case 'liveSaved': if (live) liveSaved(d.seq); break;
        case 'liveEnd': if (live) liveFail(String(d.reason || 'ended'), true); break;
        case 'askRead': case 'askApply': case 'askUndo': onAsk(d); break;
        default: break;
      }
    } catch (err) {
      fail(d.type, err);
    }
  });

  // ---------------------------------------------------------------------------------------------------------------
  // x2t (WebAssembly), loaded on the first open.
  var x2tPromise = null;
  function loadX2t() {
    if (x2tPromise) return x2tPromise;
    var started = new Promise(function (resolve, reject) {
      var mod = window.Module = {};
      mod['print'] = function () {};
      mod['printErr'] = function () {};
      mod['onAbort'] = function (what) {
        // A stopped x2t (e.g. out of memory on a large file) cannot be used again: the next open, save or export
        // starts a fresh one (19 Dec 2026). The open file's pictures are kept in mediaFiles for it.
        if (x2tPromise === started) x2tPromise = null;
        reject(new Error('x2t stopped: ' + what));
      };
      mod['onRuntimeInitialized'] = function () {
        try {
          var fs = window.Module['FS'];
          ['/working', '/working/media', '/working/fonts', '/working/themes'].forEach(function (p) {
            try { fs.mkdir(p); } catch (e) { /* already there */ }
          });
          resolve(window.Module);
        } catch (e) { reject(e); }
      };
      var s = document.createElement('script');
      // An absolute address: x2t's start-up code reads it to find x2t.wasm beside it.
      s.src = new URL('x2t/x2t.js', BASE).href;
      s.onerror = function () { reject(new Error('x2t not loaded')); };
      document.head.appendChild(s);
    });
    x2tPromise = started;
    started.catch(function () { if (x2tPromise === started) x2tPromise = null; });
    return started;
  }

  function x2tClear(x2t) {
    var fs = x2t['FS'];
    ['/working', '/working/media', '/working/themes'].forEach(function (dir) {
      var names = [];
      try { names = fs.readdir(dir); } catch (e) { return; }
      names.forEach(function (n) {
        if (n === '.' || n === '..') return;
        var p = dir + '/' + n;
        try { if (!fs.isDir(fs.stat(p).mode)) fs.unlink(p); } catch (e) { /* ignore */ }
      });
    });
  }

  function xmlEscape(s) {
    return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  }

  // extra (optional): more x2t parameters as XML elements (PDF: formats, fonts; CSV: encoding, delimiter).
  function x2tConvert(x2t, from, to, extra) {
    var fs = x2t['FS'];
    var params = '<?xml version="1.0" encoding="utf-8"?>' +
      '<TaskQueueDataConvert xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" ' +
      'xmlns:xsd="http://www.w3.org/2001/XMLSchema">' +
      '<m_sFileFrom>' + xmlEscape(from) + '</m_sFileFrom>' +
      '<m_sThemeDir>/working/themes</m_sThemeDir>' +
      '<m_sFileTo>' + xmlEscape(to) + '</m_sFileTo>' +
      (extra || '<m_bIsNoBase64>false</m_bIsNoBase64>') +
      '</TaskQueueDataConvert>';
    fs.writeFile('/working/params.xml', params);
    var code = x2t['ccall']('main1', 'number', ['string'], ['/working/params.xml']);
    var out;
    try { out = fs.readFile(to); } catch (e) { out = null; }
    if (!out || !out.length) throw new Error('x2t ' + from + ' -> ' + to + ' failed (' + code + ')');
    return out;
  }

  // ---------------------------------------------------------------------------------------------------------------
  // Open.
  function extOf(name) {
    var m = /\.([a-z0-9]+)$/i.exec(String(name || ''));
    return m ? m[1].toLowerCase() : '';
  }

  function blobUrl(bytes, type) {
    var u = URL.createObjectURL(new Blob([bytes], { type: type || 'application/octet-stream' }));
    blobUrls.push(u);
    return u;
  }

  function mimeOf(name) {
    var e = extOf(name);
    return {
      png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp',
      svg: 'image/svg+xml', webp: 'image/webp', tif: 'image/tiff', tiff: 'image/tiff', emf: 'image/x-emf',
      wmf: 'image/x-wmf'
    }[e] || 'application/octet-stream';
  }

  function onOpen(name, bytes, opts) {
    if (state !== 'idle') throw new Error('already ' + state);
    var buf = bytes instanceof ArrayBuffer ? new Uint8Array(bytes)
      : (ArrayBuffer.isView(bytes) ? new Uint8Array(bytes.buffer, bytes.byteOffset, bytes.byteLength) : null);
    fileExt = extOf(name);
    kind = KINDS[fileExt];
    if (!buf || !buf.length || !kind) throw new Error('not a file Hetu Office opens');
    state = 'opening';
    var title = String(name).slice(0, 200);
    docName = title;
    pdfBytes = kind.x2t ? null : buf.slice();
    viewing = opts && opts.view === true;
    if (kind.x2t && opts && opts.live && typeof opts.live === 'object') startLive(opts.live);

    var prepared = kind.x2t ? loadX2t().then(function (x2t) {
      x2tClear(x2t);
      var fs = x2t['FS'];
      var input = '/working/document.' + fileExt;
      fs.writeFile(input, buf);
      var bin = x2tConvert(x2t, input, '/working/Editor.bin');
      fs.unlink(input);
      if (live) livePrint(bin);
      var urls = { 'Editor.bin': blobUrl(bin) };
      var media = [];
      try { media = fs.readdir('/working/media'); } catch (e) { media = []; }
      media.forEach(function (m) {
        if (m === '.' || m === '..') return;
        var pic = fs.readFile('/working/media/' + m);
        mediaFiles['media/' + m] = pic; // kept: a fresh x2t (after one stopped) needs them for the next save
        urls['media/' + m] = blobUrl(pic, mimeOf(m));
      });
      try { fs.unlink('/working/Editor.bin'); } catch (e) { /* ignore */ }
      return urls;
    }) : Promise.resolve({ 'origin.pdf': blobUrl(buf, 'application/pdf') });

    prepared.then(function (urls) {
      if (state !== 'opening') return;
      server.urls = urls;
      startEditor(title, urls);
    }).catch(function (err) {
      state = 'idle';
      fail('open', err);
    });
  }

  function pickLang() {
    var l = String((navigator.languages && navigator.languages[0]) || navigator.language || 'en').toLowerCase();
    var short = l.split('-')[0];
    if (LANGS.indexOf(short) < 0) return 'en';
    if (short === 'pt') return l.indexOf('br') > 0 ? 'pt-BR' : 'pt';
    if (short === 'zh') return 'zh';
    return short;
  }

  function isPhone() {
    try {
      return window.matchMedia('(pointer: coarse)').matches && Math.min(screen.width, screen.height) < 700;
    } catch (e) { return false; }
  }

  function randomId() {
    var a = new Uint8Array(12);
    crypto.getRandomValues(a);
    return Array.prototype.map.call(a, function (b) { return ('0' + b.toString(16)).slice(-2); }).join('');
  }

  function startEditor(title, urls) {
    var key = 'hetu-' + randomId();
    server.reset();
    editor = new window.DocsAPI.DocEditor('hetu-editor', {
      type: isPhone() ? 'mobile' : 'desktop',
      width: '100%',
      height: '100%',
      documentType: kind.documentType,
      document: {
        title: title,
        // Not fetched: the stand-in server hands over the converted file (blob: address) itself.
        url: 'hetu-local:' + key,
        // A PDF: the editor first reads its start (is it a form?) from here, in this browser, instead of asking the
        // document server for it (19 Dec 2026). Office files have none: the stand-in server hands them over.
        directUrl: (urls && urls['origin.pdf']) || undefined,
        fileType: fileExt,
        key: key,
        permissions: {
          edit: canEdit(),
          comment: canEdit(),
          review: canEdit(),
          fillForms: canEdit(),
          modifyFilter: true,
          modifyContentControl: true,
          // 19 Dec 2026: File > Download as and Print are on; the copies go to the app (HetuOfficeDownloadAs).
          download: true,
          print: true,
          copy: true,
          chat: false,
          protect: false
        }
      },
      editorConfig: {
        mode: canEdit() ? 'edit' : 'view',
        lang: pickLang(),
        user: live ? { id: live.id, name: live.name } : { id: 'hetu', name: 'Hetu' },
        coEditing: { mode: 'fast', change: false },
        customization: {
          autosave: true,
          forcesave: false,
          chat: false,
          comments: true,
          help: false,
          feedback: false,
          plugins: false,
          macros: false,
          goback: false,
          close: { visible: false },
          compactHeader: false,
          hideRightMenu: true,
          uiTheme: 'theme-light',
          features: { spellcheck: { mode: false, change: false } },
          mobile: { forceView: false, disableForceDesktop: true }
        }
      },
      events: {
        onAppReady: function () { watchKeys(); },
        onDocumentReady: function () {
          watchKeys();
          if (state !== 'opening') return;
          state = 'open';
          dirty = false;
          changedSinceSave = false;
          announceNext = false;
          editorModified = false;
          askStep = null;
          var can = {};
          if (canAsk()) can.ask = '1';
          if (window.HetuOfficeRoom) can.live = '1';
          if (live) liveWarm(function () { if (state === 'open') post('opened', can); });
          else post('opened', can);
        },
        onDocumentStateChange: function (e) {
          if (!e) return;
          editorModified = e.data === true;
          if (live) return liveDirty();
          if (state === 'open' && e.data === true) setDirty();
        },
        // The editor reports only errors it cannot go on from (web-apps reportError): always passed on.
        onError: function (e) {
          fail('editor ' + (e && e.data ? e.data.errorCode : ''));
        }
      }
    });
  }

  // ---------------------------------------------------------------------------------------------------------------
  // Save: the editor's current state, converted back to the Office file, handed to the app (moved, not copied).
  function editorApi() {
    var frame = document.querySelector('iframe[name="frameEditor"]');
    var w = frame && frame.contentWindow;
    if (!w) return null;
    return w.editor || w.editorCell || (w.Asc && w.Asc.editor) || null;
  }

  // Waits (at most about 6 s) until the editor has handed its pending edits over, so that every edit made before
  // the save is in the file AND has already been counted; an edit after the file is taken then really is "after".
  // The editor's state messages come a moment later (they are posted between the frames), hence the first 300 ms,
  // e.g. for the cell that was just finished.
  function editsHandedOver() {
    return new Promise(function (resolve, reject) {
      var started = Date.now();
      (function check() {
        var waited = Date.now() - started;
        if (live && !live.ended) {
          // Everything the other person did must be in the file that is handed over, or it would be missing in the Vault.
          if (waited >= 300 && !editorModified && liveSettled()) return resolve();
          if (state !== 'open' || waited > 15000) return reject(new Error('the changes of the other person are not in yet'));
        } else if (waited >= 300 && (!editorModified || state !== 'open' || waited > 6000)) return resolve();
        setTimeout(check, 100);
      })();
    });
  }

  function onSave() {
    if (state !== 'open' || !kind || !kind.x2t) throw new Error('nothing to save');
    if (saving) return; // the app waits for the answer of the first save
    var api = editorApi();
    if (!api || typeof api.asc_nativeGetFile !== 'function') throw new Error('editor not ready');
    // A spreadsheet cell being typed in is finished first (as Enter would).
    try { if (typeof api.asc_closeCellEditor === 'function') api.asc_closeCellEditor(); } catch (e) { /* ignore */ }
    saving = true;
    editsHandedOver().then(function () {
      if (state !== 'open') throw new Error('closed');
      return takeFile(api);
    }).catch(function (err) {
      fail('save', err);
    }).then(function () {
      saving = false;
    });
  }

  function takeFile(api) {
    var bin = api.asc_nativeGetFile();
    if (typeof bin !== 'string' || !bin.length) throw new Error('editor gave no file');
    var seq = live ? String(live.room.seq) : undefined;
    // Taken now: changes after this point are "after the save".
    changedSinceSave = false;
    announceNext = true;
    return loadX2t().then(function (x2t) {
      var fs = x2t['FS'];
      Object.keys(mediaFiles).forEach(function (p) {
        try { fs.writeFile('/working/' + p, mediaFiles[p]); } catch (e) { /* ignore */ }
      });
      fs.writeFile('/working/save.bin', bin);
      var out = '/working/save.' + fileExt;
      var bytes = x2tConvert(x2t, '/working/save.bin', out);
      try { fs.unlink('/working/save.bin'); } catch (e) { /* ignore */ }
      try { fs.unlink(out); } catch (e) { /* ignore */ }
      var copy = bytes.slice().buffer;
      post('saved', seq === undefined ? { bytes: copy } : { bytes: copy, seq: seq }, [copy]);
    });
  }

  function onClean() {
    if (live) return; // liveSaved says up to where the file is saved
    if (!changedSinceSave) {
      dirty = false;
      announceNext = false;
    }
  }

  function onClose() {
    state = 'closed';
    editorModified = false;
    endExport('closed');
    askStep = null;
    busySeqs = {};
    pdfBytes = null;
    try { if (editor) editor.destroyEditor(); } catch (e) { /* ignore */ }
    editor = null;
    blobUrls.forEach(function (u) { try { URL.revokeObjectURL(u); } catch (e) { /* ignore */ } });
    blobUrls = [];
    mediaFiles = {};
    if (live) { clearTimeout(live.cursorTimer); clearTimeout(live.turnTimer); }
    live = null;
    livePictures = {};
    viewing = false;
    server.reset();
    if (x2tPromise) x2tPromise.then(x2tClear, function () {});
    wipeStorage();
  }

  // ---------------------------------------------------------------------------------------------------------------
  // "Ask Hetu" (29 Dec 2026): the text of the file for one question, and the change the person accepted. ask.js holds
  // what runs inside the editor.
  var askStep = null; // the last accepted change: { before, after } = the file's text, for "Undo"
  var asking = false;

  function canAsk() {
    // 31 Dec 2026 (OF-60): not while several people have the file open. One step of "Ask Hetu" and its "Undo" look at the
    // whole file, which the others change meanwhile. The app shows no bar there; asked all the same, the answer is "format".
    if (live) return false;
    var api = editorApi();
    return !!(window.HetuOfficeAsk && canEdit() && window.HetuOfficeAsk.can(fileExt) && api &&
      typeof api.getJsApi === 'function' && typeof api.callCommand === 'function');
  }

  function onAsk(d) {
    var id = cleanId(d.id);
    var no = function (reason, err) {
      if (err && window.console) console.error('Hetu Office:', 'ask', String(err && err.message)); // never the text
      post('askFailed', { id: id, reason: reason });
    };
    if (!id) return;
    if (state !== 'open') return no('closed');
    if (!canAsk()) return no('format');
    if (asking || saving || exporting || pendingExport) return no('busy');
    var api = editorApi();
    try { if (typeof api.isLongAction === 'function' && api.isLongAction()) return no('busy'); } catch (e) { /* ignore */ }
    var A = window.HetuOfficeAsk;
    var textNow = function () { return A.words(fileExt, api.getJsApi()); };
    var undo = function () { if (kind.documentType === 'cell') api.asc_Undo(); else api.Undo(); };
    var redo = function () { if (kind.documentType === 'cell') api.asc_Redo(); else api.Redo(); };
    try {
      // A spreadsheet cell being typed in is finished first (as Enter would).
      try { if (typeof api.asc_closeCellEditor === 'function') api.asc_closeCellEditor(); } catch (e) { /* ignore */ }
      if (d.type === 'askRead') {
        var out = new TextEncoder().encode(A.read(fileExt, api.getJsApi())).buffer;
        return post('askText', { id: id, bytes: out }, [out]);
      }
      if (d.type === 'askUndo') {
        // Only our own change, and only when nothing else happened since; else the person uses Ctrl+Z.
        if (!askStep || textNow() !== askStep.after) return no('changed');
        undo();
        if (textNow() !== askStep.before) { redo(); return no('changed'); }
        askStep = null;
        return post('askDone', { id: id });
      }
      var b = d.bytes instanceof ArrayBuffer ? new Uint8Array(d.bytes) : null;
      if (!b || !b.length || b.length > 400000) return no('failed');
      var body = JSON.parse(new TextDecoder().decode(b));
      var ops = A.cleanOps(fileExt, body && body.ops);
      if (!ops) return no('failed');
      var before = textNow();
      asking = true;
      var ended = false;
      var timer = setTimeout(function () { finish('failed'); }, 20000);
      var finish = function (r) {
        if (ended) return;
        ended = true;
        clearTimeout(timer);
        asking = false;
        if (state !== 'open') return no('closed');
        try {
          if (r === 'ok') {
            askStep = { before: before, after: textNow() };
            return post('askDone', { id: id });
          }
          if (r === 'changed' || r === 'special') return no(r);
          // Stopped half way, or the editor did not keep it: what was done is taken back.
          if (textNow() !== before) undo();
          return no('failed');
        } catch (e) { return no('failed', e); }
      };
      return api.callCommand(A.applyScript(fileExt, ops, body.sheet), true, finish);
    } catch (err) {
      asking = false;
      return no('failed', err);
    }
  }

  // ---------------------------------------------------------------------------------------------------------------
  // Export, PDF and print (19 Dec 2026). Every copy is made here, with x2t, and moved to the app ("exported"). The
  // editor's own File > Download as and Print come here through window.HetuOfficeDownloadAs (patches/sdkjs/0002); the
  // app's "export" request asks the editor for the same thing, so both give the same file.
  function frameWindow() {
    var frame = document.querySelector('iframe[name="frameEditor"]');
    return (frame && frame.contentWindow) || null;
  }

  function cleanId(v) {
    return typeof v === 'string' && /^[A-Za-z0-9_-]{1,64}$/.test(v) ? v : '';
  }

  function exportName(format) {
    var base = String(docName || 'document').replace(/\.[A-Za-z0-9]{1,5}$/, '') || 'document';
    return base + '.' + format;
  }

  function canExport(format) {
    return !!(kind && EXPORTS[fileExt] && EXPORTS[fileExt].indexOf(format) >= 0);
  }

  // Ends the app's pending request: with the result's id, or (result null) answered "busy"/"closed".
  function endExport(reasonIfFailed) {
    var p = pendingExport;
    pendingExport = null;
    if (!p) return null;
    clearTimeout(p.timer);
    if (reasonIfFailed === 'busy') busySeqs[p.seq] = true;
    if (reasonIfFailed) {
      post('exportFailed', { id: p.id, purpose: p.purpose, format: p.format, reason: reasonIfFailed });
      return null;
    }
    return p;
  }

  function onExport(d) {
    var id = cleanId(d.id);
    var purpose = d.purpose === 'print' ? 'print' : 'download';
    var format = purpose === 'print' ? 'pdf' : String(d.format || '').toLowerCase();
    var no = function (reason) { post('exportFailed', { id: id, purpose: purpose, format: format, reason: reason }); };
    if (state !== 'open') return no('closed');
    if (!FORMATS[format] || !canExport(format)) return no('format');
    if (pendingExport || exporting || saving) return no('busy');
    if (!kind.x2t) {
      // A PDF opened for viewing: it is already the file.
      deliver({ id: id, purpose: purpose, format: 'pdf' }, pdfBytes.slice());
      return undefined;
    }
    var w = frameWindow();
    var api = editorApi();
    if (!w || !w.Asc || !api) return no('busy');
    // The editor ignores Download as / Print while it is busy with something else: say so at once.
    try { if (typeof api.isLongAction === 'function' && api.isLongAction()) return no('busy'); } catch (e) { /* ignore */ }
    var seq = ++exportSeq;
    pendingExport = { id: id, format: format, purpose: purpose, seq: seq,
      timer: setTimeout(function () { endExport('busy'); }, EXPORT_WAIT) };
    try {
      // A spreadsheet cell being typed in is finished first (as Enter would).
      try { if (typeof api.asc_closeCellEditor === 'function') api.asc_closeCellEditor(); } catch (e) { /* ignore */ }
      var opts = new w.Asc.asc_CDownloadOptions(purpose === 'print' ? null : FORMATS[format].code);
      opts['hetuSeq'] = seq;
      if (purpose === 'print') {
        api.asc_Print(opts);
      } else {
        if (format === 'csv') opts.asc_setAdvancedOptions(new w.Asc.asc_CTextOptions(46, 4)); // UTF-8, comma
        api.asc_DownloadAs(opts);
      }
    } catch (err) {
      if (window.console) console.error('Hetu Office:', 'export', err);
      endExport('convert');
    }
    return undefined;
  }

  // The patched editor hands over "Download as" / "Print" here. req: { c, outputformat, title, codepage, delimiter,
  // delimiterChar, nobase64, isPrint, printPages, hetuSeq }; data: the editor's file (its own format) or, for PDF, its print
  // drawing.
  // Returns true (taken); done(true) when the copy went to the app, done(false) shows the editor's error message.
  window.HetuOfficeDownloadAs = function (req, data, done) {
    var finish = function (ok) { try { done(ok === true); } catch (e) { /* editor gone */ } };
    req = req || {};
    var format = null;
    for (var f in FORMATS) if (FORMATS[f].code === req.outputformat) format = f;
    var purpose = req.isPrint ? 'print' : 'download';
    var seq = typeof req.hetuSeq === 'number' ? req.hetuSeq : 0;
    if (seq && busySeqs[seq]) {
      // The copy of an app request already answered "busy": not handed to the app.
      delete busySeqs[seq];
      finish(true);
      return true;
    }
    var p = seq && pendingExport && pendingExport.seq === seq ? endExport(null) : null;
    var job = { id: p ? p.id : '', purpose: purpose, format: format || String(req.outputformat) };
    var failed = function (reason, err) {
      if (err && window.console) console.error('Hetu Office:', 'export', err);
      post('exportFailed', { id: job.id, purpose: job.purpose, format: job.format, reason: reason });
      finish(false);
    };
    if (state !== 'open') { failed('closed'); return true; }
    if (!format || !canExport(format) || (purpose === 'print' && format !== 'pdf')) { failed('format'); return true; }
    if (req.c !== 'save' && req.c !== 'savefromorigin') { failed('format'); return true; }
    // The print panel's page range (Word, PowerPoint, a viewed PDF; a spreadsheet lays out its own range).
    var pages = format === 'pdf' && kind.documentType !== 'cell' ? printPages(req.printPages) : '';
    if (!kind.x2t && !pages) { deliver(job, pdfBytes.slice()); finish(true); return true; }
    if (kind.x2t && (data === null || data === undefined || !data.length)) { failed('convert'); return true; }
    exporting += 1;
    var over = false;
    var timer = setTimeout(function () {
      if (over) return;
      over = true;
      exporting -= 1;
      failed('convert', new Error('conversion took too long'));
    }, CONVERT_WAIT);
    var work = kind.x2t ? convertCopy(format, req, data) : Promise.resolve(pdfBytes.slice());
    work.then(function (bytes) {
      return pages ? keepPages(bytes, pages) : bytes;
    }).then(function (bytes) {
      if (over) return;
      deliver(job, bytes);
      finish(true);
    }, function (err) {
      if (!over) failed('convert', err);
    }).then(function () {
      if (over) return;
      over = true;
      clearTimeout(timer);
      exporting -= 1;
    });
    return true;
  };

  function deliver(job, bytes) {
    var copy = bytes.buffer.byteLength === bytes.byteLength && bytes.byteOffset === 0 ? bytes.buffer : bytes.slice().buffer;
    post('exported', {
      id: job.id,
      purpose: job.purpose,
      format: job.format,
      name: exportName(job.format),
      mime: FORMATS[job.format].mime,
      bytes: copy
    }, [copy]);
  }

  // "2-3", "1,4-" (as the print panel gives it; "current" is already a number there); "" = every page.
  function printPages(v) {
    var pages = typeof v === 'string' ? v.replace(/\s+/g, '') : '';
    return pages.length <= 200 && /^\d+(-\d*)?(,\d+(-\d*)?)*$/.test(pages) ? pages : '';
  }

  // A PDF with only the chosen pages: x2t PDF -> PDF with the page range (as ONLYOFFICE's converter prints a range).
  function keepPages(bytes, pages) {
    return loadX2t().then(function (x2t) {
      var fs = x2t['FS'];
      if (state !== 'open') throw new Error('closed');
      fs.writeFile('/working/pages-in.pdf', bytes);
      try {
        return x2tConvert(x2t, '/working/pages-in.pdf', '/working/pages-out.pdf',
          '<m_nFormatFrom>' + FORMATS.pdf.code + '</m_nFormatFrom>' +
          '<m_nFormatTo>' + FORMATS.pdf.code + '</m_nFormatTo>' +
          '<m_sJsonParams>' + xmlEscape(JSON.stringify({ printPages: pages })) + '</m_sJsonParams>' +
          '<m_bIsNoBase64>true</m_bIsNoBase64>');
      } finally {
        try { fs.unlink('/working/pages-in.pdf'); } catch (e) { /* ignore */ }
        try { fs.unlink('/working/pages-out.pdf'); } catch (e) { /* ignore */ }
      }
    });
  }

  // x2t: the editor's file -> docx/xlsx/pptx/csv, or its print drawing -> PDF (with the fonts it used).
  function convertCopy(format, req, data) {
    var fontsReady = format === 'pdf' ? loadFonts(data) : Promise.resolve([]);
    return Promise.all([loadX2t(), fontsReady]).then(function (r) {
      var x2t = r[0];
      var fs = x2t['FS'];
      if (state !== 'open') throw new Error('closed');
      Object.keys(mediaFiles).forEach(function (m) {
        try { fs.writeFile('/working/' + m, mediaFiles[m]); } catch (e) { /* ignore */ }
      });
      var input = format === 'pdf' ? '/working/print.bin' : '/working/export.bin';
      var out = '/working/export.' + format;
      var extra;
      if (format === 'pdf') {
        r[1].forEach(function (font) {
          try { fs.writeFile('/working/fonts/' + font.name, font.bytes); } catch (e) { /* ignore */ }
        });
        extra = '<m_nFormatFrom>' + CANVAS_PDF + '</m_nFormatFrom>' +
          '<m_nFormatTo>' + FORMATS.pdf.code + '</m_nFormatTo>' +
          '<m_sFontDir>/working/fonts/</m_sFontDir>' +
          '<m_sTitle>' + xmlEscape(exportName('pdf')) + '</m_sTitle>' +
          '<m_bIsNoBase64>' + (typeof data === 'string' ? 'false' : 'true') + '</m_bIsNoBase64>';
      } else if (format === 'csv') {
        // UTF-8 (46) or UTF-16 LE/BE (48/49): the encodings this x2t writes itself (patches/x2t/0001); any other
        // choice in the editor's CSV dialog becomes UTF-8, never a file with damaged letters.
        var cp = [46, 48, 49].indexOf(req.codepage) >= 0 ? req.codepage : 46;
        var delim = typeof req.delimiter === 'number' && req.delimiter >= 0 ? req.delimiter : 4; // comma
        extra = '<m_nFormatTo>' + FORMATS.csv.code + '</m_nFormatTo>' + // x2t does not tell CSV from its name
          '<m_nCsvTxtEncoding>' + cp + '</m_nCsvTxtEncoding>' +
          '<m_nCsvDelimiter>' + delim + '</m_nCsvDelimiter>' +
          (typeof req.delimiterChar === 'string' && req.delimiterChar.length === 1
            ? '<m_nCsvDelimiterChar>' + xmlEscape(req.delimiterChar) + '</m_nCsvDelimiterChar>' : '') +
          '<m_bIsNoBase64>false</m_bIsNoBase64>';
      }
      // A copy made in this page (the editor's array belongs to its own frame).
      fs.writeFile(input, typeof data === 'string' ? data : new Uint8Array(data));
      try {
        return x2tConvert(x2t, input, out, extra);
      } finally {
        try { fs.unlink(input); } catch (e) { /* ignore */ }
        try { fs.unlink(out); } catch (e) { /* ignore */ }
      }
    });
  }

  // The font files the print drawing uses (the document's fonts and any fallback the editor picked, e.g. Arabic or
  // Devanagari), fetched again from this editor's own fonts folder. The drawing names its fonts ("font name"
  // commands); this editor's AllFonts.js maps a name to its files (regular, italic, bold, bold italic). The served
  // copies are lightly scrambled (first 32 bytes, as ONLYOFFICE serves them); x2t needs the plain font file.
  var FONT_KEY = [0xA0, 0x66, 0xD6, 0x20, 0x14, 0x96, 0x47, 0xFA, 0x95, 0x69, 0xB8, 0x50, 0xB0, 0x41, 0x49, 0x48];
  function isFontFile(b) {
    if (!b || b.length < 12) return false;
    var tag = String.fromCharCode(b[0], b[1], b[2], b[3]);
    return (b[0] === 0 && b[1] === 1 && b[2] === 0 && b[3] === 0) || tag === 'true' || tag === 'OTTO' || tag === 'ttcf';
  }
  function plainFont(bytes) {
    if (isFontFile(bytes)) return bytes;
    var b = bytes.slice();
    for (var i = 0; i < Math.min(32, b.length); i++) b[i] ^= FONT_KEY[i % 16];
    return isFontFile(b) ? b : null;
  }
  var FONT_NAME_CMD = 41; // ctFontName in the editor's drawing: then a 16-bit length and UTF-16LE characters
  var fontTable = null; // font name -> file ids, from this editor's sdkjs/common/AllFonts.js
  function fontFilesByName() {
    if (fontTable) return Promise.resolve(fontTable);
    return fetch(new URL('sdkjs/common/AllFonts.js', BASE).href, { credentials: 'same-origin' }).then(function (r) {
      if (!r.ok) throw new Error('fonts list ' + r.status);
      return r.text();
    }).then(function (text) {
      // Read as data (never run): window["__fonts_files"] = [ids]; window["__fonts_infos"] = [[name, file, face,
      // italic file, face, bold file, face, bold italic file, face], ...];
      var files = JSON.parse(/window\["__fonts_files"\]\s*=\s*(\[[\s\S]*?\]);/.exec(text)[1]);
      var infos = JSON.parse(/window\["__fonts_infos"\]\s*=\s*(\[[\s\S]*?\]\s*\]);/.exec(text)[1]);
      var table = Object.create(null);
      infos.forEach(function (info) {
        var ids = [];
        [1, 3, 5, 7].forEach(function (k) {
          var id = files[info[k]];
          if (typeof id === 'string' && /^[A-Za-z0-9_-][A-Za-z0-9_.-]{0,63}$/.test(id) && ids.indexOf(id) < 0) ids.push(id);
        });
        if (typeof info[0] === 'string') table[info[0]] = ids;
      });
      fontTable = table;
      return table;
    });
  }
  function drawingBytes(data) {
    if (typeof data !== 'string') return new Uint8Array(data);
    try {
      var bin = atob(data);
      var b = new Uint8Array(bin.length);
      for (var i = 0; i < bin.length; i++) b[i] = bin.charCodeAt(i);
      return b;
    } catch (e) { return new Uint8Array(0); }
  }
  // The font names in the drawing. A byte that only looks like the command gives a name not in the table: ignored.
  // Not covered (rare): fonts embedded in the document (not in AllFonts.js) and the symbol fonts of form check boxes
  // (written without the command); x2t then uses a fallback font for them.
  function drawingFontNames(b, table) {
    var names = [];
    for (var i = 0; i + 3 < b.length; i++) {
      if (b[i] !== FONT_NAME_CMD) continue;
      var n = b[i + 1] | (b[i + 2] << 8);
      if (n < 1 || n > 128 || i + 3 + 2 * n > b.length) continue;
      var s = '';
      for (var k = 0; k < n; k++) s += String.fromCharCode(b[i + 3 + 2 * k] | (b[i + 4 + 2 * k] << 8));
      if (table[s] && names.indexOf(s) < 0) names.push(s);
    }
    return names;
  }
  function loadFonts(data) {
    return fontFilesByName().then(function (table) {
      var ids = [];
      drawingFontNames(drawingBytes(data), table).forEach(function (name) {
        table[name].forEach(function (id) { if (ids.indexOf(id) < 0) ids.push(id); });
      });
      return ids;
    }).then(fetchFonts); // no font list: the export fails ("convert") rather than giving a PDF without its text
  }
  function fetchFonts(ids) {
    return Promise.all(ids.map(function (id) {
      if (fontBytes[id]) return Promise.resolve({ name: id + '.ttf', bytes: fontBytes[id] });
      return fetch(new URL('fonts/' + id, BASE).href, { credentials: 'same-origin' }).then(function (r) {
        if (!r.ok) throw new Error('font ' + r.status);
        return r.arrayBuffer();
      }).then(function (ab) {
        var plain = plainFont(new Uint8Array(ab));
        if (!plain) return null;
        fontBytes[id] = plain;
        return { name: id + '.ttf', bytes: plain };
      }).catch(function () { return null; });
    })).then(function (list) { return list.filter(Boolean); });
  }

  // ---------------------------------------------------------------------------------------------------------------
  // Keys (19 Dec 2026). Ctrl+S / Cmd+S asks the app to save (requestSave); the browser's Save dialog is blocked.
  // Ctrl+P is the editor's own print (its print panel, then "exported" with purpose "print"); only when nothing in
  // the editor took it does the bridge start the print itself. F5 and Ctrl+R the editor does not use are blocked (they
  // would reload the page). The other Office keys are the editor's own (docs/SHORTCUTS.md).
  var lastSaveKey = 0;
  // The letter of the key, on any keyboard layout: e.key when it is a Latin letter (QWERTY, AZERTY ...), otherwise
  // the physical key (Russian, Arabic, Hindi layouts give another letter in e.key).
  function isKey(e, letter, code) {
    var k = String(e.key || '').toLowerCase();
    if (/^[a-z]$/.test(k)) return k === letter;
    return e.code === 'Key' + letter.toUpperCase() || e.keyCode === code;
  }
  function onKeyFirst(e) {
    if (!(e.ctrlKey || e.metaKey) || e.altKey || e.shiftKey || !isKey(e, 's', 83)) return;
    e.preventDefault();
    e.stopImmediatePropagation();
    if (e.repeat || state !== 'open' || !kind || !kind.x2t) return;
    var now = Date.now();
    if (now - lastSaveKey < 800) return;
    lastSaveKey = now;
    post('requestSave');
  }
  function onKeyLast(e) {
    if (e.defaultPrevented) return;
    // F5 / Ctrl+R / Cmd+R that the editor did not use (Word's "Go to", PowerPoint's slide show, Excel's fill right)
    // would reload the whole Hetu page and lose the unsaved changes: blocked.
    if (e.key === 'F5' || e.keyCode === 116 || ((e.ctrlKey || e.metaKey) && !e.altKey && isKey(e, 'r', 82))) {
      e.preventDefault();
      return;
    }
    if (!(e.ctrlKey || e.metaKey) || e.altKey || e.shiftKey || !isKey(e, 'p', 80)) return;
    e.preventDefault();
    if (!e.repeat && state === 'open') startPrint();
  }
  function startPrint() {
    if (pendingExport || exporting) return;
    onExport({ purpose: 'print' });
  }
  function watch(w) {
    try {
      if (!w || w.__hetuOfficeKeys) return;
      w.__hetuOfficeKeys = true;
      w.addEventListener('keydown', onKeyFirst, true);
      w.addEventListener('keydown', onKeyLast, false);
    } catch (e) { /* not this page's frame */ }
  }
  function watchKeys() { watch(frameWindow()); }
  watch(window);

  // ---------------------------------------------------------------------------------------------------------------
  // The stand-in document server (one user, this browser only). It answers like ONLYOFFICE DocumentServer 9.3
  // (DocService/sources/DocsCoServer.js) does for a single user, and stores nothing.
  var server = {
    urls: null,
    socket: null,
    locks: {},
    changes: 0,
    userId: 'hetu',
    imageN: 0,
    opened: false,
    reset: function () {
      this.opened = false;
      this.socket = null;
      this.locks = {};
      this.changes = 0;
      this.imageN = 0;
    },
    // Two people may put a picture in at the same moment: the name carries the person's number.
    pictureName: function (ext) {
      return 'media/hetu' + (live && live.index ? live.index + 'x' : '') + (++this.imageN) + '.' + ext;
    },
    send: function (obj, had, before) {
      var s = this.socket;
      if (s) s._deliver(obj, had, before);
      else if (had) had();
    },
    license: function () {
      this.send({
        type: 'license',
        license: {
          type: 3, // Success (the open-source licence)
          light: false,
          mode: 0,
          rights: 1, // Edit
          buildVersion: BUILD.version,
          buildNumber: BUILD.number,
          protectionSupport: false,
          isAnonymousSupport: true,
          liveViewerSupport: false,
          branding: false,
          customization: false,
          advancedApi: false
        }
      });
    },
    onMessage: function (data) {
      if (!data || typeof data !== 'object') return;
      if (live && data.type !== 'openDocument') return liveMessage(data);
      switch (data.type) {
        case 'auth': this.auth(data); break;
        case 'getLock': this.getLock(data); break;
        case 'isSaveLock': this.send({ type: 'saveLock', saveLock: false }); break;
        case 'saveChanges': this.saveChanges(data); break;
        case 'unSaveLock': this.send({ type: 'unSaveLock', index: -1, time: -1, syncChangesIndex: -1 }); break;
        case 'unLockDocument': this.unLockDocument(data); break;
        case 'getMessages': this.send({ type: 'message' }); break;
        case 'openDocument': this.openDocument(data.message); break;
        default: break; // close, cursor, clientLog, extendSession, authChangesAck, forceSaveStart, rpc, message
      }
    },
    auth: function (data) {
      var user = data.user || {};
      var indexUser = 1;
      this.userId = String(user.id || 'hetu') + indexUser;
      var now = Date.now();
      this.send({
        type: 'auth',
        result: 1,
        sessionId: randomId(),
        sessionTimeConnect: now,
        participants: [{
          id: this.userId,
          idOriginal: String(user.id || 'hetu'),
          username: String(user.username || 'Hetu'),
          indexUser: indexUser,
          view: kind ? !canEdit() : false,
          connectionId: randomId(),
          isCloseCoAuthoring: false
        }],
        locks: data.editorType === 0 ? {} : [],
        indexUser: indexUser,
        buildVersion: BUILD.version,
        buildNumber: BUILD.number,
        licenseType: 3,
        settings: {},
        openedAt: now
      });
      this.handOver(now);
    },
    // The file is handed over once, on the first sign-in of this editor; a later sign-in (reconnect) must not reload
    // it (the edits would be lost).
    handOver: function (now) {
      if (this.urls && !this.opened) {
        this.opened = true;
        this.send({ type: 'documentOpen', data: { type: 'open', status: 'ok', openedAt: now, data: this.urls } });
      }
    },
    getLock: function (data) {
      var blocks = Array.isArray(data.block) ? data.block : [];
      var t = Date.now();
      for (var i = 0; i < blocks.length; i++) {
        var b = blocks[i];
        var id = (b && b.guid) || b;
        this.locks[typeof id === 'string' ? id : JSON.stringify(id)] = { time: t, user: this.userId, block: b };
      }
      this.send({ type: 'getLock', locks: this.locks });
    },
    saveChanges: function (data) {
      var n = 0;
      try {
        var list = typeof data.changes === 'string' ? JSON.parse(data.changes) : data.changes;
        n = Array.isArray(list) ? list.length : 0;
      } catch (e) { n = 0; }
      var deleteIndex = -1;
      if (data.startSaveChanges && data.deleteIndex !== null && data.deleteIndex !== undefined) {
        deleteIndex = data.deleteIndex;
        if (deleteIndex !== -1 && deleteIndex < this.changes) this.changes = deleteIndex;
      }
      var startIndex = this.changes;
      this.changes += n;
      if (n > 0 || deleteIndex !== -1) setDirty();
      var changesIndex = (deleteIndex === -1 && data.startSaveChanges) ? startIndex : -1;
      if (data.endSaveChanges) {
        if (data.releaseLocks) this.locks = {};
        this.send({ type: 'unSaveLock', index: changesIndex, time: Date.now(), syncChangesIndex: this.changes });
      } else {
        this.send({ type: 'savePartChanges', changesIndex: changesIndex, syncChangesIndex: this.changes });
      }
    },
    unLockDocument: function (data) {
      if (data.deleteIndex !== null && data.deleteIndex !== undefined && data.deleteIndex !== -1 &&
          data.deleteIndex < this.changes) {
        this.changes = data.deleteIndex;
      }
      if (data.releaseLocks) {
        var mine = [];
        for (var k in this.locks) if (Object.prototype.hasOwnProperty.call(this.locks, k)) {
          mine.push({ block: this.locks[k].block, user: this.locks[k].user, time: Date.now(), changes: null });
        }
        this.locks = {};
        if (mine.length) this.send({ type: 'releaseLock', locks: mine });
      }
      if (data.isSave) this.send({ type: 'unSaveLock', index: -1, time: -1, syncChangesIndex: -1 });
    },
    // Pasted images: the editor asks the server to store them and give back addresses. Here they stay in this page
    // (blob: addresses) and are handed to x2t on save. Images from other web addresses are not fetched.
    openDocument: function (message) {
      if (!message) return;
      var self = this;
      if (message.c === 'pathurl' && pdfBytes && state === 'open') {
        // A PDF opened for viewing, File > Download: the file itself goes to the app (as "exported"); the editor gets
        // no answer, so it neither downloads nor shows an error (it started no action for this).
        deliver({ id: '', purpose: 'download', format: 'pdf' }, pdfBytes.slice());
        return;
      }
      if (message.c !== 'imgurls') {
        // Other server requests (passwords, reopen, ...) need the real server: answered "not possible" so the editor
        // goes on. Download as and Print do not come here (patches/sdkjs/0002, HetuOfficeDownloadAs).
        this.send({ type: 'documentOpen', data: { type: String(message.c || ''), status: 'err', data: '-1' } });
        return;
      }
      var items = Array.isArray(message.data) ? message.data : [];
      Promise.all(items.map(function (src) {
        if (typeof src !== 'string' || !/^(data:image\/|blob:)/i.test(src)) return Promise.resolve(null);
        if (/^blob:/i.test(src) && src.indexOf('blob:' + location.origin + '/') !== 0) return Promise.resolve(null);
        return fetch(src).then(function (r) { return r.blob(); }).then(function (blob) {
          var ext = ({ 'image/png': 'png', 'image/jpeg': 'jpg', 'image/gif': 'gif', 'image/bmp': 'bmp',
            'image/svg+xml': 'svg', 'image/webp': 'webp' })[blob.type] || 'png';
          if (live && blob.size > LIVE_PICTURE) return null;
          var path = self.pictureName(ext);
          return blob.arrayBuffer().then(function (ab) {
            mediaFiles[path] = new Uint8Array(ab);
            if (live) livePicture(path, mediaFiles[path]);
            return { path: path, url: blobUrl(blob, blob.type) };
          });
        }).catch(function () { return null; });
      })).then(function (urls) {
        // One answer per picture, in the same order (the editor matches them by position), as the server does.
        var failed = 0;
        var list = urls.map(function (u) {
          if (u) return u;
          failed += 1;
          return { url: 'error', path: 'error' };
        });
        self.send({
          type: 'documentOpen',
          data: { type: 'imgurls', status: 'ok', data: { urls: list, error: failed ? -104 : 0 } } // -104 = UPLOAD_URL
        });
      });
    }
  };

  // Pictures from a file (19 Dec 2026): Insert > Image > From file, drag and drop, a picture fill of a shape. The
  // patched editor (patches/sdkjs/0003, UploadImageFiles) hands the File objects here instead of uploading them to
  // the document server's address. They are kept like pasted pictures (above): the bytes in mediaFiles for x2t on
  // save and export, a blob: address for the editor. Nothing is sent anywhere.
  // done(list, reason): list = one { path: 'media/hetuN.ext', url: 'blob:...' } per file, in the same order (the
  // editor adds them to the document's media, as with the upload server's answer); or null and a reason when none was
  // kept: 'ext' (not a picture the editor takes, or TIFF), 'size' (over IMAGE_MAX), 'read' (could not be read, or no
  // file open). TIFF is refused: the document server converts it, but here it would stay a TIFF the browser cannot draw.
  // Returns true: taken (done is always called later, once).
  var IMAGE_EXTS = { png: 'png', jpg: 'jpg', jpeg: 'jpg', jpe: 'jpg', gif: 'gif', bmp: 'bmp', svg: 'svg',
    webp: 'webp' };
  var IMAGE_TYPES = { 'image/png': 'png', 'image/jpeg': 'jpg', 'image/gif': 'gif', 'image/bmp': 'bmp',
    'image/svg+xml': 'svg', 'image/webp': 'webp' };
  var IMAGE_MAX = 25000000; // the editor's own limit for one picture (sdkjs c_oAscImageUploadProp.MaxFileSize)
  window.HetuOfficeUploadImages = function (files, done) {
    var answered = false;
    var finish = function (list, reason) {
      if (answered) return;
      answered = true;
      try { done(list, reason); } catch (e) { if (window.console) console.error('Hetu Office:', 'picture', e); }
    };
    // Answered later, never inside the editor's own call (as the upload server's answer comes).
    var later = function (list, reason) { setTimeout(function () { finish(list, reason); }, 0); };
    var picks = [];
    try {
      for (var i = 0; files && i < files.length; i++) {
        var f = files[i];
        var nameExt = f ? extOf(f.name) : '';
        var ext = f && nameExt !== 'tif' && nameExt !== 'tiff'
          ? (IMAGE_EXTS[nameExt] || IMAGE_TYPES[String(f.type || '').toLowerCase()]) : null;
        if (!f || typeof f.arrayBuffer !== 'function') { later(null, 'read'); return true; }
        if (!ext) { later(null, 'ext'); return true; }
        if (typeof f.size === 'number' && f.size > (live ? LIVE_PICTURE : IMAGE_MAX)) { later(null, 'size'); return true; }
        picks.push({ file: f, ext: ext });
      }
    } catch (e) { later(null, 'read'); return true; }
    if (state !== 'open' || !canEdit() || !picks.length) { later(null, 'read'); return true; }
    var opened = editor;
    Promise.all(picks.map(function (p) {
      return Promise.resolve(p.file.arrayBuffer()).then(function (ab) {
        var bytes = new Uint8Array(ab);
        if (!bytes.length || bytes.length > IMAGE_MAX) throw new Error('picture size ' + bytes.length);
        return bytes;
      });
    })).then(function (all) {
      if (state !== 'open' || editor !== opened) return finish(null, 'read');
      // Kept only when every picture was read, so a failed insert leaves nothing behind.
      finish(all.map(function (bytes, k) {
        var path = server.pictureName(picks[k].ext);
        mediaFiles[path] = bytes;
        if (live) livePicture(path, bytes);
        return { path: path, url: blobUrl(bytes, mimeOf(path)) };
      }));
    }, function (err) {
      if (window.console) console.error('Hetu Office:', 'picture', err);
      finish(null, 'read');
    });
    return true;
  };

  // ---------------------------------------------------------------------------------------------------------------
  // Two people in one file (OF-60, 30 Dec 2026; the rules are in together.js, the messages at the top of this file).
  var LIVE_PIECE = 60000; // bytes in one message to the app
  var LIVE_PIECES = 100; // at most this many pieces for one message (about 6 MB)
  var LIVE_PICTURE = 2000000; // the biggest picture that can be put in while two people have the file open
  var LIVE_CURSOR = 1000; // ms between two cursor messages
  var LIVE_ROUND = 500; // ms between two rounds of handing over my changes
  var LIVE_KEEP = 1500; // ms that my turn to hand over is kept for an editor that is busy (a cell is being typed in)

  function startLive(o) {
    if (!window.HetuOfficeRoom) throw new Error('this editor cannot open a file for two people');
    live = {
      me: String(o.me || ''), id: String(o.id || 'hetu').slice(0, 64), name: String(o.name || '').slice(0, 120),
      raw: 0, // the last number taken from the server
      n: 0, // my own messages, counted (inside the lock: the server can neither repeat nor drop one unseen)
      heard: {}, // from -> the last message of that person
      pieces: {}, // from -> the message that is coming in pieces
      index: 0, print: '', joined: false, ended: false,
      saving: false, // my change is on its way: the editor's own repeat after a minute is not sent again
      given: 0, taken: 0, // the last change of the other person given to my editor / put into the file by it
      waiting: 0, // messages for my editor that it has not had yet
      inCell: false, // a cell is being typed in
      cellN: 0, // which one (counted)
      early: {}, // locks the editor was given before the answer: id -> the cell that was being typed in (0 = none)
      turn: '', // my turn to hand over: '' | 'asked' | 'mine'
      turnTimer: null, turnWait: 0,
      direct: false, // this round goes the long way: every answer comes over the line (alone, or somebody waits for me)
      ends: [], // for each round on its way: { eat: the editor has had its answer already, end: which number it was told }
      fed: 0, // the number of the last one it has had
      savedTo: 0, askedAt: 0, cursorAt: 0, cursorTimer: null, cursor: null
    };
    live.room = new window.HetuOfficeRoom({
      kind: kind.documentType, build: { version: BUILD.version, number: BUILD.number }, emit: liveAnswer, picture: livePictureIn
    });
  }

  // What the file looks like once opened (FNV-1a, 2 x 32 bits). Changes only fit when both start from exactly the same.
  function livePrint(bin) {
    var a = 0x811c9dc5, b = 0x1b873593;
    for (var i = 0; i < bin.length; i++) {
      a = Math.imul(a ^ bin[i], 0x01000193);
      b = Math.imul(b ^ bin[i], 0x01000193) + 0x9e3779b9 | 0;
    }
    live.print = BUILD.version + '.' + BUILD.number + '-' + bin.length + '-' + (a >>> 0).toString(16) + '-' + (b >>> 0).toString(16);
  }

  // When the first change of the other person comes in, the editor loads every style of the file's fonts and takes no keys
  // until they are there: that would swallow two or three letters of a person who is typing. So this is done once while
  // the file opens: the editor is given a change that belongs to nothing (4 zero bytes = no object; it is dropped by the
  // editor and never leaves this page). A font that comes into the file later still does it once, as in ONLYOFFICE itself.
  function liveWarm(then) {
    var ended = false; var busy = 0;
    var finish = function () { if (!ended) { ended = true; clearTimeout(timer); then(); } };
    var timer = setTimeout(finish, 6000);
    if (kind.documentType === 'cell' || !canEdit() || live.ended) return finish();
    var api = editorApi(); var applied = false; var l = live;
    var check = function () { if (applied && busy <= 0) setTimeout(finish, 50); };
    try {
      api.asc_registerCallback('asc_onStartAction', function (type) { if (type === 1) busy += 1; });
      api.asc_registerCallback('asc_onEndAction', function (type) { if (type === 1) busy -= 1; check(); });
      api.asc_registerCallback('asc_onApplyChanges', function () { applied = true; setTimeout(check, 0); });
      server.send({
        type: 'saveChanges', endSaveChanges: true, locks: [], excelAdditionalInfo: null,
        changes: [{ change: JSON.stringify('4;AAAAAA=='), user: 'hetu-none', useridoriginal: 'hetu-none', time: 0 }],
        changesIndex: l.room.changes.length, syncChangesIndex: l.room.changes.length
      }, function () { api.asc_Save(true); });
    } catch (e) { finish(); }
    return undefined;
  }

  function liveFail(reason, quiet) {
    if (!live || live.ended) return;
    live.ended = true;
    clearTimeout(live.cursorTimer);
    clearTimeout(live.turnTimer);
    if (!quiet) post('liveFailed', { reason: reason });
    // The editor's own way out: the file stays readable, nothing more can be typed.
    server.send({ type: 'drop', code: 4001, description: '' });
  }

  function liveSend(d) {
    if (!live || live.ended) return;
    var bytes = new TextEncoder().encode(JSON.stringify(d));
    var of = Math.max(1, Math.ceil(bytes.length / LIVE_PIECE));
    if (of > LIVE_PIECES) return liveFail('big');
    live.n += 1;
    for (var i = 0; i < of; i++) {
      var part = bytes.subarray(i * LIVE_PIECE, (i + 1) * LIVE_PIECE);
      var out = new Uint8Array(8 + part.length);
      new DataView(out.buffer).setUint32(0, live.n);
      new DataView(out.buffer).setUint16(4, i);
      new DataView(out.buffer).setUint16(6, of);
      out.set(part, 8);
      post('liveOut', { bytes: out.buffer }, [out.buffer]);
    }
  }

  function liveIn(m) {
    if (live.ended) return;
    var seq = Number(m.seq); var from = String(m.from || '');
    if (seq <= live.raw) return; // had it
    if (seq !== live.raw + 1) return liveFail('order');
    live.raw = seq;
    var done = function (kindOf, data) {
      live.room.take({ seq: seq, at: Number(m.at) || 0, from: from, kind: kindOf, data: data });
      liveDirty();
    };
    if (m.kind === 'leave') {
      delete live.pieces[from];
      done('leave');
      if (from === live.me) liveFail('lost');
      return;
    }
    var b = m.bytes instanceof ArrayBuffer ? new Uint8Array(m.bytes) : null;
    if (!b || b.length < 8) return liveFail('order');
    var v = new DataView(b.buffer);
    var n = v.getUint32(0), i = v.getUint16(4), of = v.getUint16(6);
    var last = live.heard[from] || 0;
    if (n <= last) return; // the server handed the same message out twice
    var p = live.pieces[from];
    if (!p || p.n !== n) p = live.pieces[from] = { n: n, of: of, next: 0, parts: [], size: 0 };
    if (i < p.next) return; // the same piece twice
    if (n !== last + 1 || of !== p.of || i !== p.next || of > LIVE_PIECES) return liveFail('order');
    p.parts.push(b.subarray(8));
    p.size += b.length - 8;
    p.next += 1;
    if (p.next < p.of) return;
    delete live.pieces[from];
    live.heard[from] = n;
    var all = new Uint8Array(p.size); var at = 0;
    p.parts.forEach(function (x) { all.set(x, at); at += x.length; });
    var data = null;
    try { data = JSON.parse(new TextDecoder().decode(all)); } catch (e) { return liveFail('order'); }
    done('msg', data);
  }

  // The editor's own messages.
  function liveMessage(data) {
    if (live.ended) return;
    switch (data.type) {
      case 'auth':
        if (live.joined) return;
        if (!liveWatch()) return liveFail('order'); // could not tell when the other's changes are in the file
        live.joined = true;
        liveSend({ t: 'join', user: { id: live.id, name: live.name }, view: !canEdit(), print: live.print });
        return;
      case 'saveChanges': return liveHandOver(data);
      case 'getLock':
        liveEarly(data.block);
        return liveSend({ t: 'm', d: { type: data.type, block: data.block, seen: live.fed } });
      case 'isSaveLock': return liveTurn();
      case 'unSaveLock':
        live.ends.push({ eat: false });
        return liveSend({ t: 'm', d: { type: data.type } });
      case 'unLockDocument':
        // Asked every time the editor took in a change of the other person: sent only when it says something.
        if (!data.unlock && !data.isSave && noIndex(data.deleteIndex) && !(data.releaseLocks && liveHasLocks())) return;
        var now = data.isSave && !live.direct && noIndex(data.deleteIndex);
        if (data.isSave) live.ends.push({ eat: now });
        liveSend({ t: 'm', d: { type: data.type, unlock: data.unlock, isSave: data.isSave, deleteIndex: data.deleteIndex,
          releaseLocks: data.releaseLocks } });
        if (now) server.send({ type: 'unSaveLock', index: -1, time: -1, syncChangesIndex: -1 });
        return;
      case 'cursor': return liveCursor(data.cursor);
      case 'getMessages': return server.send({ type: 'message' });
      case 'rpc': return livePaths(data);
      default: return; // close, clientLog, extendSession, authChangesAck, forceSaveStart, message
    }
  }
  function noIndex(i) { return i === null || i === undefined || i === -1; }

  // ---- no waiting for the line while somebody types (31 Dec 2026) ----
  // The editor takes no key while it waits for an answer of its server: in a spreadsheet "5 Enter 7 Enter" became 57 in one
  // cell, because the answers travel through Hetu's server and back. So it gets its answers here, at once, wherever the
  // Room already knows them:
  //   - my turn to hand over (isSaveLock): "not now" until the turn really is mine, which is asked for meanwhile. The editor
  //     asks again by itself some 25 times a second and goes on taking keys;
  //   - handed over (saveChanges): while the turn is mine nobody else can add a change, so the numbers are certain. The Room's
  //     own answer is compared when it comes; if it ever were another one, the file is closed for writing ("order");
  //   - a cell (getLock): given at once when nobody has it as far as is known here. Somebody else may have asked a moment
  //     earlier: then a cell still being typed in is closed without its value, and one already left means "again", as
  //     before. Nothing is handed over while such an answer is open, so nobody else ever gets a value that was refused.
  function liveTurn() {
    var l = live; var r = l.room; var held = r.saveLock;
    if (l.turn === 'mine') {
      for (var id in l.early) if (id) return server.send({ type: 'saveLock', saveLock: true });
      clearTimeout(l.turnTimer);
      l.turn = '';
      return server.send({ type: 'saveLock', saveLock: false });
    }
    if (l.turn === '' && (r.people.length < 2 || r.waitFor)) l.direct = true;
    else server.send({ type: 'saveLock', saveLock: true });
    if (l.turn !== '') return undefined;
    if (!l.direct && held && held.from !== l.me) { // somebody else's turn: asked when it is over (or after 5 seconds all the same)
      l.turnWait = l.turnWait || Date.now();
      if (Date.now() - l.turnWait < 5000) return undefined;
    }
    l.turnWait = 0;
    if (!l.direct) l.turn = 'asked';
    // Half a second between two rounds is enough for the eye.
    setTimeout(function () {
      if (l !== live || l.ended) return;
      l.askedAt = Date.now();
      liveSend({ t: 'm', d: { type: 'isSaveLock' } });
    }, Math.max(0, l.askedAt + LIVE_ROUND - Date.now()));
    return undefined;
  }
  function liveTurnIs(mine) {
    var l = live;
    l.turn = mine ? 'mine' : '';
    if (!mine) return;
    clearTimeout(l.turnTimer);
    l.turnTimer = setTimeout(function () { // the editor did not come back for it: the others may
      if (l !== live || l.ended || l.turn !== 'mine') return;
      l.turn = '';
      l.ends.push({ eat: true });
      liveSend({ t: 'm', d: { type: 'unSaveLock' } });
    }, LIVE_KEEP);
  }
  function liveHandOver(data) {
    if (data.reSave && live.saving) return; // the first one still comes
    var end; var from = live.room.changes.length;
    if (!live.direct && data.startSaveChanges && data.endSaveChanges && noIndex(data.deleteIndex)) {
      try { end = from + (typeof data.changes === 'string' ? JSON.parse(data.changes) : data.changes).length; } catch (e) { end = undefined; }
    }
    live.saving = true;
    if (data.endSaveChanges) live.ends.push({ eat: end !== undefined, end: end });
    liveSend({ t: 'm', d: { type: data.type, changes: data.changes, startSaveChanges: data.startSaveChanges,
      endSaveChanges: data.endSaveChanges, isCoAuthoring: data.isCoAuthoring, isExcel: data.isExcel,
      deleteIndex: data.deleteIndex, excelAdditionalInfo: data.excelAdditionalInfo, unlock: data.unlock,
      releaseLocks: data.releaseLocks } });
    if (end !== undefined) server.send({ type: 'unSaveLock', index: from, time: Date.now(), syncChangesIndex: end });
  }
  function liveEarly(blocks) {
    var r = live.room; var me = r.userOf(live.me);
    if (kind.documentType !== 'cell' || !me || r.people.length < 2 || r.waitFor || !Array.isArray(blocks) || !blocks.length) return;
    var plain = blocks.every(function (b) { // cells only; rows, columns, sheets and drawings wait for the answer
      return b && b.guid && b.type === 1 && (b.subType === null || b.subType === undefined) && !r.holder(live.me, b, live.fed);
    });
    if (!plain) return;
    var locks = {};
    blocks.forEach(function (b) {
      live.early[b.guid] = live.inCell ? live.cellN : 0;
      locks[b.guid] = { time: Date.now(), user: me.id, block: b };
    });
    server.send({ type: 'getLock', locks: locks });
  }
  // The Room's word about cells that were given early: the editor has had it, unless somebody else was first.
  function liveEarlyAnswer(msg) {
    var me = live.room.userOf(live.me); var late = null;
    for (var id in live.early) if (msg.locks[id]) {
      if (!me || msg.locks[id].user !== me.id) late = live.early[id];
      delete live.early[id];
      delete msg.locks[id];
    }
    if (late === null) return true;
    msg.hetuRefused = false;
    if (!late || !live.inCell || late !== live.cellN) { liveFail('again'); return false; }
    try { editorApi().asc_closeCellEditor(true); } catch (e) { liveFail('again'); return false; } // true = without its value
    return true;
  }

  function liveHasLocks() {
    var l = live.room.locks;
    for (var k in l) if (l[k].from === live.me) return true;
    return false;
  }

  // The answers of the Room; only mine are for this editor.
  function liveAnswer(to, msg) {
    if (!live || to !== live.me) return;
    if (msg.type === 'hetuDiffers') return liveFail('differs');
    if (msg.type === 'hetuLost') return liveFail('lost');
    if (msg.type === 'savePartChanges' || msg.type === 'unSaveLock') live.saving = false;
    if (msg.type === 'saveLock' && !live.direct) return liveTurnIs(!msg.saveLock);
    if (msg.type === 'saveLock' && msg.saveLock) live.direct = false;
    if (msg.type === 'unSaveLock') {
      var round = live.ends.shift() || { eat: false };
      if (round.end !== undefined && round.end !== msg.syncChangesIndex) return liveFail('order');
      live.direct = false;
      if (round.eat) return undefined;
    }
    if (msg.type === 'getLock' && !liveEarlyAnswer(msg)) return undefined;
    if (msg.type === 'auth') live.index = msg.indexUser;
    var change = msg.type === 'saveChanges' ? live.room.seq : 0;
    var l = live;
    if (change) l.given = change;
    l.waiting += 1;
    var number = live.room.seq;
    if (msg.hetuRefused) {
      delete msg.hetuRefused;
      server.send(msg, function () { l.waiting -= 1; l.fed = number; }, liveRefused);
      return;
    }
    server.send(msg, function () { l.waiting -= 1; l.fed = number; });
    if (msg.type === 'auth') server.handOver(msg.openedAt);
  }
  // Just before the editor hears that a place belongs to the other person. While a cell is being typed in, the editor
  // closes it without taking the value; every other action waits for the answer. But a cell that was typed and left
  // within that moment is in my sheet already, and the editor has no way back: the file is opened again (reason "again"),
  // so that both see the same. What I typed in that moment is gone; the app says so.
  function liveRefused() {
    if (!live || live.ended || kind.documentType !== 'cell') return;
    var api = editorApi();
    try { if (!live.inCell && api.asc_isDocumentCanSave()) liveFail('again'); } catch (e) { liveFail('again'); }
  }
  // True when my editor has put everything it was given into the file.
  function liveSettled() { return live.waiting === 0 && !live.saving && live.taken >= live.given; }
  function liveWatch() {
    try {
      editorApi().asc_registerCallback('asc_onApplyChanges', function () { if (live) live.taken = live.given; });
      if (kind.documentType === 'cell') {
        // 0 = the cell is closed, everything else = it is being typed in (c_oAscCellEditorState)
        editorApi().asc_registerCallback('asc_onEditCell', function (s) {
          if (!live) return;
          if (s !== 0 && !live.inCell) live.cellN += 1;
          live.inCell = s !== 0;
        });
      }
      return true;
    } catch (e) { return false; }
  }

  function liveDirty() {
    if (!live || state !== 'open') return;
    var now = editorModified || live.saving || live.room.changedAt > live.savedTo;
    if (now === dirty) return;
    dirty = now;
    post('dirty', { dirty: now });
  }
  function liveSaved(seq) {
    live.savedTo = Math.max(live.savedTo, Number(seq) || 0);
    liveDirty();
  }

  // Cursor: the newest place, at most once a second; nothing is kept.
  function liveCursor(cursor) {
    if (typeof cursor !== 'string' || cursor.length > 20000) return;
    live.cursor = cursor;
    if (live.cursorTimer) return;
    var l = live;
    l.cursorTimer = setTimeout(function () {
      l.cursorTimer = null;
      l.cursorAt = Date.now();
      if (l.ended || l !== live) return;
      var out = new TextEncoder().encode(l.cursor).buffer;
      post('livePass', { bytes: out }, [out]);
    }, Math.max(0, l.cursorAt + LIVE_CURSOR - Date.now()));
  }
  function livePassIn(m) {
    var p = live.room.person(String(m.from || ''));
    if (live.ended || !p || m.from === live.me || !(m.bytes instanceof ArrayBuffer) || m.bytes.byteLength > 80000) return;
    server.send({ type: 'cursor', messages: [{ cursor: new TextDecoder().decode(m.bytes), time: Date.now(), user: p.user.id,
      useridoriginal: p.user.idOriginal }] });
  }

  // Pictures travel like the changes (locked by the app), before the change that shows them.
  function livePicture(path, bytes) {
    var s = '';
    for (var i = 0; i < bytes.length; i += 32768) s += String.fromCharCode.apply(null, bytes.subarray(i, i + 32768));
    liveSend({ t: 'pic', path: path, data: btoa(s) });
  }
  function livePictureIn(path, data) {
    if (!/^media\/hetu\d+x\d+\.(png|jpg|gif|bmp|svg|webp)$/.test(path) || mediaFiles[path] || data.length > LIVE_PICTURE * 1.4) return;
    var s = atob(data); var b = new Uint8Array(s.length);
    for (var i = 0; i < s.length; i++) b[i] = s.charCodeAt(i);
    mediaFiles[path] = b;
    livePictures[path] = blobUrl(b, mimeOf(path));
    if (server.urls && !server.opened) server.urls[path] = livePictures[path];
  }
  function livePaths(data) {
    var d = data.data || {};
    if (d.type !== 'pathurls') return server.send({ type: 'rpc', responseKey: data.responseKey, data: { status: 'err' } });
    var list = (Array.isArray(d.data) ? d.data : []).map(function (p) { return livePictures[p] || (server.urls && server.urls[p]) || ''; });
    return server.send({ type: 'rpc', responseKey: data.responseKey, data: { status: 'ok', data: list } });
  }

  // The socket.io stand-in the patched editor asks for (getSocketIO in sdkjs common/editorscommon.js).
  function FakeSocket() {
    var self = this;
    this._h = {};
    this._ioh = {};
    this.connected = false;
    this.io = {
      opts: {},
      on: function (ev, fn) { (self._ioh[ev] = self._ioh[ev] || []).push(fn); return this; },
      reconnectionAttempts: function () { return this; },
      reconnectionDelay: function () { return this; },
      reconnectionDelayMax: function () { return this; }
    };
    server.socket = this;
    setTimeout(function () { self.connect(); }, 0);
  }
  FakeSocket.prototype.on = function (ev, fn) {
    (this._h[ev] = this._h[ev] || []).push(fn);
    return this;
  };
  FakeSocket.prototype._fire = function (ev, arg) {
    var list = (this._h[ev] || []).slice();
    for (var i = 0; i < list.length; i++) {
      try { list[i](arg); } catch (e) { if (window.console) console.error('Hetu Office:', e); }
    }
  };
  FakeSocket.prototype._deliver = function (obj, had, before) {
    var self = this;
    obj = JSON.parse(JSON.stringify(obj)); // a copy, as over a socket (nothing shared between the two pages)
    setTimeout(function () {
      if (before) before();
      if (self.connected && server.socket === self) self._fire('message', obj);
      if (had) had();
    }, 0);
  };
  FakeSocket.prototype.connect = function () {
    if (this.connected || state === 'closed') return this;
    server.socket = this;
    this.connected = true;
    this._fire('connect');
    server.license();
    return this;
  };
  FakeSocket.prototype.disconnect = function () {
    if (!this.connected) return this;
    this.connected = false;
    this._fire('disconnect', 'io client disconnect');
    return this;
  };
  FakeSocket.prototype.close = FakeSocket.prototype.disconnect;
  FakeSocket.prototype.emit = function (ev, data) {
    if (ev !== 'message' || !this.connected) return this;
    var copy;
    try { copy = JSON.parse(JSON.stringify(data)); } catch (e) { return this; }
    setTimeout(function () { server.onMessage(copy); }, 0);
    return this;
  };

  window.HetuOfficeSocketIO = function () { return new FakeSocket(); };

  // ---------------------------------------------------------------------------------------------------------------
  wipeStorage();
  if (window.parent !== window && window.DocsAPI && window.DocsAPI.DocEditor) {
    post('ready', window.HetuOfficeRoom ? { live: '1' } : undefined);
  } else if (window.parent !== window) {
    post('error', { reason: 'editor files missing' });
  }
})();
