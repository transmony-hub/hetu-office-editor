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
 *      app -> editor: open { name, bytes } | save | clean | close
 *    Messages are taken only from window.parent with an allowed origin (hetu/origins.js), and sent only to that
 *    origin (never "*"). After answering save, "dirty: true" is sent again on the next change; "clean" clears the
 *    flag only when nothing changed since that save.
 * 2. Converts the file in this browser with x2t (ONLYOFFICE core, compiled to WebAssembly): .docx/.xlsx/.pptx to the
 *    editor's own format on open, and back on save. Nothing is uploaded anywhere.
 * 3. Stands in for the ONLYOFFICE document server: the one upstream change (patches/sdkjs) makes the editor use
 *    window.parent.HetuOfficeSocketIO (below) instead of a network socket. It answers the editor the way a single-user
 *    server does (licence, auth, open, locks, save acknowledgements) and keeps nothing.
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
  var mediaFiles = {}; // 'media/x.png' -> bytes written into x2t for the save (pasted images)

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
        case 'open': onOpen(d.name, d.bytes); break;
        case 'save': onSave(); break;
        case 'clean': onClean(); break;
        case 'close': onClose(); break;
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
    x2tPromise = new Promise(function (resolve, reject) {
      var mod = window.Module = {};
      mod['print'] = function () {};
      mod['printErr'] = function () {};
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
    return x2tPromise;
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

  function x2tConvert(x2t, from, to) {
    var fs = x2t['FS'];
    var params = '<?xml version="1.0" encoding="utf-8"?>' +
      '<TaskQueueDataConvert xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" ' +
      'xmlns:xsd="http://www.w3.org/2001/XMLSchema">' +
      '<m_sFileFrom>' + xmlEscape(from) + '</m_sFileFrom>' +
      '<m_sThemeDir>/working/themes</m_sThemeDir>' +
      '<m_sFileTo>' + xmlEscape(to) + '</m_sFileTo>' +
      '<m_bIsNoBase64>false</m_bIsNoBase64>' +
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

  function onOpen(name, bytes) {
    if (state !== 'idle') throw new Error('already ' + state);
    var buf = bytes instanceof ArrayBuffer ? new Uint8Array(bytes)
      : (ArrayBuffer.isView(bytes) ? new Uint8Array(bytes.buffer, bytes.byteOffset, bytes.byteLength) : null);
    fileExt = extOf(name);
    kind = KINDS[fileExt];
    if (!buf || !buf.length || !kind) throw new Error('not a file Hetu Office opens');
    state = 'opening';
    var title = String(name).slice(0, 200);

    var prepared = kind.x2t ? loadX2t().then(function (x2t) {
      x2tClear(x2t);
      var fs = x2t['FS'];
      var input = '/working/document.' + fileExt;
      fs.writeFile(input, buf);
      var bin = x2tConvert(x2t, input, '/working/Editor.bin');
      fs.unlink(input);
      var urls = { 'Editor.bin': blobUrl(bin) };
      var media = [];
      try { media = fs.readdir('/working/media'); } catch (e) { media = []; }
      media.forEach(function (m) {
        if (m === '.' || m === '..') return;
        urls['media/' + m] = blobUrl(fs.readFile('/working/media/' + m), mimeOf(m));
      });
      try { fs.unlink('/working/Editor.bin'); } catch (e) { /* ignore */ }
      return urls;
    }) : Promise.resolve({ 'origin.pdf': blobUrl(buf, 'application/pdf') });

    prepared.then(function (urls) {
      if (state !== 'opening') return;
      server.urls = urls;
      startEditor(title);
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

  function startEditor(title) {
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
        fileType: fileExt,
        key: key,
        permissions: {
          edit: kind.mode === 'edit',
          comment: kind.mode === 'edit',
          review: kind.mode === 'edit',
          fillForms: kind.mode === 'edit',
          modifyFilter: true,
          modifyContentControl: true,
          download: false,
          print: false,
          copy: true,
          chat: false,
          protect: false
        }
      },
      editorConfig: {
        mode: kind.mode,
        lang: pickLang(),
        user: { id: 'hetu', name: 'Hetu' },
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
        onDocumentReady: function () {
          if (state !== 'opening') return;
          state = 'open';
          dirty = false;
          changedSinceSave = false;
          announceNext = false;
          editorModified = false;
          post('opened');
        },
        onDocumentStateChange: function (e) {
          if (!e) return;
          editorModified = e.data === true;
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
    return new Promise(function (resolve) {
      var started = Date.now();
      (function check() {
        var waited = Date.now() - started;
        if (waited >= 300 && (!editorModified || state !== 'open' || waited > 6000)) return resolve();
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
      post('saved', { bytes: copy }, [copy]);
    });
  }

  function onClean() {
    if (!changedSinceSave) {
      dirty = false;
      announceNext = false;
    }
  }

  function onClose() {
    state = 'closed';
    editorModified = false;
    try { if (editor) editor.destroyEditor(); } catch (e) { /* ignore */ }
    editor = null;
    blobUrls.forEach(function (u) { try { URL.revokeObjectURL(u); } catch (e) { /* ignore */ } });
    blobUrls = [];
    mediaFiles = {};
    server.reset();
    if (x2tPromise) x2tPromise.then(x2tClear, function () {});
    wipeStorage();
  }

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
    send: function (obj) {
      var s = this.socket;
      if (s) s._deliver(obj);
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
          view: kind ? kind.mode !== 'edit' : false,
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
      // The file is handed over once, on the first sign-in of this editor; a later sign-in (reconnect) must not
      // reload it (the edits would be lost).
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
      if (message.c !== 'imgurls') {
        // Download-as, print, passwords etc. need the real server: answered "not possible" so the editor goes on.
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
          var path = 'media/hetu' + (++self.imageN) + '.' + ext;
          return blob.arrayBuffer().then(function (ab) {
            mediaFiles[path] = new Uint8Array(ab);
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
  FakeSocket.prototype._deliver = function (obj) {
    var self = this;
    obj = JSON.parse(JSON.stringify(obj)); // a copy, as over a socket (nothing shared between the two pages)
    setTimeout(function () { if (self.connected && server.socket === self) self._fire('message', obj); }, 0);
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
    post('ready');
  } else if (window.parent !== window) {
    post('error', { reason: 'editor files missing' });
  }
})();
