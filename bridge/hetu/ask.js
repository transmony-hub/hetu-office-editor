/*
 * Hetu Office: "Ask Hetu" (29 Dec 2026, approved picture of 28 Dec 2026).
 * Copyright (C) 2026 TRANSMONY Ltd. Licensed under the GNU Affero General Public License v3 (see LICENSE.txt).
 *
 * What the Hetu app needs from the open file for its "Ask Hetu" bar, run inside the editor with its own public
 * document functions (api.callCommand, the way ONLYOFFICE runs a macro), so one change is ONE undo step (Ctrl+Z):
 *   read:  the text of the open file (paragraphs, cells of the sheet that shows, texts of the slides). Changes nothing.
 *   apply: the changes the person accepted ("Use it" in the app), a list of plain values:
 *     docx: { op: 'insert', after, text, style } | { op: 'replace', at, text, was } | { op: 'delete', at, was }
 *     xlsx: { op: 'set', cell, value, was, bold? }
 *     pptx: { op: 'replace', slide, shape, at, text, was }
 *   "was" is the text the change was made for: when the file says something else by now, NOTHING is changed.
 * The functions below are fixed program text; what comes from the app goes in only as data (JSON), never as code.
 * Nothing here sends anything anywhere: bridge.js hands the text to the app, which asks the person first.
 */
(function (root) {
  'use strict';

  // Limits: what the app sends in one question fits in one message (bytes of UTF-8).
  var MAX_BYTES = 24000;
  var MAX_CELLS = 1500;
  var MAX_OPS = 60;
  var MAX_TEXT = 6000;

  // ---- the functions that run inside the editor (Api = the editor's document functions, scope = our data) ----

  // The words of a paragraph without its end mark (in a table cell the engine writes a tab or a new line for it).
  function paragraphText(p) {
    var t = String(p['GetText']({ 'Numbering': false, 'NewLineSeparator': '\n' }));
    var cell = false;
    try { cell = !!p['GetParentTableCell'](); } catch (e) { cell = false; }
    return cell ? t.replace(/(\t|\r?\n|\r)$/, '') : t.replace(/[\r\n]+$/, '');
  }

  // Only plain words in it: such a paragraph may be copied for its looks (a picture or a field is never doubled). With
  // [links]: words and links, all of it seen by the person in the crossed-out text: such a paragraph may be taken out. One
  // with a picture reads as an empty line, so without this "remove the empty lines" took the picture (review, 30 Dec 2026).
  function onlyWords(p, links) {
    for (var i = 0; i < p['GetElementsCount'](); i++) {
      var el = p['GetElement'](i);
      if (links && el && el['GetClassType']() === 'hyperlink') { if (onlyWords(el)) continue; return false; }
      if (!el || el['GetClassType']() !== 'run') return false;
      try {
        if (!(JSON.parse(el['ToJSON'](false))['content'] || []).every(function (c) { return typeof c === 'string' || (c && (c['type'] === 'break' || c['type'] === 'tab')); })) return false;
      } catch (e) { return false; }
    }
    return true;
  }

  // New words for a paragraph. Only the part that differs is written, so a bold word or a link before or after it stays as
  // it is. Returns false, and changes nothing, when that part holds something that is not plain text (a picture, a
  // footnote, a field, a link): those are never lost for a new sentence.
  function setParagraphText(Api, p, text, dry) {
    var i;
    var el;
    var segs = [];
    var own = paragraphText(p);
    var runText = function (r) { return String(r['GetText']({ 'NewLineSeparator': '\n' }) || ''); };
    for (i = 0; i < p['GetElementsCount'](); i++) {
      el = p['GetElement'](i);
      var kind = el ? el['GetClassType']() : '';
      if (kind === 'run') segs.push({ run: el, t: runText(el) });
      else if (kind === 'hyperlink') {
        var h = '';
        for (var k = 0; k < el['GetElementsCount'](); k++) { var x = el['GetElement'](k); if (x && x['GetText']) h += runText(x); }
        segs.push({ t: h });
      } else segs.push({ t: '', odd: true });
    }
    var whole = segs.map(function (s) { return s.t; }).join('');
    if (whole.replace(/[\r\n\t]+$/, '') !== own.replace(/[\r\n\t]+$/, '')) return false;
    if (own === text) return true;
    var a = 0;
    while (a < own.length && a < text.length && own.charAt(a) === text.charAt(a)) a++;
    var z = 0;
    while (z < own.length - a && z < text.length - a && own.charAt(own.length - 1 - z) === text.charAt(text.length - 1 - z)) z++;
    var end = own.length - z; // own[a, end) is replaced by the middle of the new text
    var middle = text.slice(a, text.length - z);
    var plain = function (r) {
      try {
        return (JSON.parse(r['ToJSON'](false))['content'] || []).every(function (c) {
          return typeof c === 'string' || (c && (c['type'] === 'break' || c['type'] === 'tab'));
        });
      } catch (e) { return false; }
    };
    var write = [];
    var home = -1; // the piece that takes the new words: the one the change begins in (or ends before)
    var pos = 0;
    for (i = 0; i < segs.length; i++) {
      var from = pos;
      var to = pos + segs[i].t.length;
      pos = to;
      var cutA = Math.max(from, a);
      var cutB = Math.min(to, end);
      if (cutB > cutA) {
        if (!segs[i].run || !plain(segs[i].run)) return false;
        write.push({ i: i, t: segs[i].t.slice(0, cutA - from) + segs[i].t.slice(cutB - from) , at: cutA - from });
        if (home < 0) home = write.length - 1;
      }
    }
    if (home < 0 && middle) {
      // Only new words: into the text that ends where they begin (else the one that begins there).
      pos = 0;
      var pick = -1;
      for (i = 0; i < segs.length; i++) {
        var b = pos;
        pos += segs[i].t.length;
        if (!segs[i].run || !segs[i].t.length || !plain(segs[i].run)) continue;
        if (b < a && a <= pos) { pick = i; write.push({ i: i, t: segs[i].t, at: a - b }); break; }
        if (b === a) { pick = i; write.push({ i: i, t: segs[i].t, at: 0 }); break; }
      }
      if (pick < 0) {
        for (i = 0; i < segs.length && pick < 0; i++) if (segs[i].run && !segs[i].t.length && plain(segs[i].run)) { pick = i; write.push({ i: i, t: '', at: 0 }); }
        if (pick < 0) {
          if (own.length) return false;
          if (dry) return true;
          var fresh = Api['CreateRun']();
          p['AddElement'](fresh, 0);
          segs = [{ run: fresh, t: '' }];
          write.push({ i: 0, t: '', at: 0 });
        }
      }
      home = write.length - 1;
    }
    if (dry) return true;
    for (i = 0; i < write.length; i++) {
      var w = write[i];
      var t = i === home ? w.t.slice(0, w.at) + middle + w.t.slice(w.at) : w.t;
      var r = segs[w.i].run;
      r['ClearContent']();
      t.split('\n').forEach(function (line, n) { if (n) r['AddLineBreak'](); if (line) r['AddText'](line); });
    }
    return true;
  }

  function docsRead(Api, scope) {
    var doc = Api['GetDocument']();
    var ps = doc['GetAllParagraphs']();
    var bytes = function (s) { var n = 0; for (var i = 0; i < s.length; i++) { var c = s.charCodeAt(i); n += c < 128 ? 1 : c < 2048 ? 2 : 3; } return n; };
    var textOf = paragraphText;
    var sel = [];
    try { var r = doc['GetRangeBySelect'](); if (r) sel = r['GetAllParagraphs']().map(function (p) { return p['GetInternalId'](); }); } catch (e) { sel = []; }
    var all = ps.map(function (p) {
      var o = { t: textOf(p) };
      try { var st = p['GetStyle'](); var n = st ? st['GetName']() : ''; if (/^(heading [1-9]|title|subtitle)$/i.test(n)) o.h = n; } catch (e) { /* no style */ }
      try { if (p['GetNumbering']()) o.b = 1; } catch (e) { /* no list */ }
      try { if (p['GetParentTableCell']()) o.c = 1; } catch (e) { /* not in a table */ }
      if (sel.length > 1 && sel.indexOf(p['GetInternalId']()) >= 0) o.s = 1;
      return o;
    });
    // A long file: from the marked part on (or from the start), as much as fits; the app says that it was not all.
    var from = 0;
    var total = 0;
    all.forEach(function (o) { total += bytes(o.t) + 24; });
    if (total > scope.max) for (var i = 0; i < all.length; i++) if (all[i].s) { from = Math.max(0, i - 2); break; }
    var out = [];
    var used = 0;
    for (var k = from; k < all.length; k++) {
      used += bytes(all[k].t) + 24;
      if (used > scope.max) break;
      out.push(all[k]);
    }
    return JSON.stringify({ kind: 'docs', from: from, count: all.length, parts: out });
  }

  function docsApply(Api, scope) {
    var doc = Api['GetDocument']();
    var ps = doc['GetAllParagraphs']();
    var textOf = paragraphText;
    var ops = scope.ops;
    var i;
    // First everything is checked, then everything is done.
    for (i = 0; i < ops.length; i++) {
      var o = ops[i];
      var at = o.op === 'insert' ? o.after : o.at;
      if (o.op === 'insert' && at === -1) at = 0;
      if (at < 0 || at >= ps.length) return 'changed';
      if (typeof o.was === 'string' && textOf(ps[at]) !== o.was) return 'changed';
      if (o.op === 'replace' && !setParagraphText(Api, ps[at], o.text, true)) return 'special';
      if (o.op === 'delete' && !onlyWords(ps[at], true)) return 'special';
    }
    var isHead = function (p) { try { var s = p['GetStyle'](); return !!s && /^(heading [1-9]|title|subtitle)$/i.test(s['GetName']()); } catch (e) { return false; } };
    var isList = function (p) { try { return !!p['GetNumbering'](); } catch (e) { return false; } };
    var last = {}; // several new paragraphs after the same one keep their order
    ops.filter(function (x) { return x.op === 'replace'; }).forEach(function (x) { setParagraphText(Api, ps[x.at], x.text); });
    var bullets = null;
    ops.filter(function (x) { return x.op === 'insert'; }).forEach(function (x) {
      var first = x.after === -1;
      var next = ps[first ? 0 : x.after];
      var place = last[x.after] || next;
      // The new paragraph looks like its neighbour: a copy of it with the new words; never a copy of a heading for text.
      var like = null;
      var tries = [next].concat(ps.slice(first ? 0 : x.after + 1, (first ? 0 : x.after) + 4)).concat(first ? [] : ps.slice(Math.max(0, x.after - 3), x.after).reverse());
      for (var t = 0; t < tries.length && !like; t++) {
        if (!textOf(tries[t])) continue;
        if (x.style === 'heading' ? isHead(tries[t]) : x.style === 'bullet' ? isList(tries[t]) && !isHead(tries[t]) : !isHead(tries[t]) && !isList(tries[t])) like = tries[t];
      }
      var p = like && onlyWords(like) ? like['Copy']() : null;
      if (!p) { p = Api['CreateParagraph'](); if (like && x.style !== 'bullet') { var ls = like['GetStyle'](); if (ls) p['SetStyle'](ls); } }
      if (!like && x.style === 'heading') { var h = doc['GetStyle']('Heading 2'); if (h) p['SetStyle'](h); }
      place['InsertParagraph'](p, first && !last[x.after] ? 'before' : 'after', true);
      setParagraphText(Api, p, '');
      setParagraphText(Api, p, x.text);
      if (!like && x.style === 'bullet') {
        if (!bullets) bullets = doc['CreateNumbering']('bullet');
        p['SetNumbering'](bullets['GetLevel'](0));
      }
      last[x.after] = p;
    });
    ops.filter(function (x) { return x.op === 'delete'; }).forEach(function (x) {
      // The only paragraph of a table cell (or of the file) cannot go: it becomes empty.
      if (!ps[x.at]['GetParentTableCell']() && doc['GetElementsCount']() > 1) ps[x.at]['Delete'](); else setParagraphText(Api, ps[x.at], '');
    });
    return 'ok';
  }

  function sheetsRead(Api, scope) {
    var ws = Api['GetActiveSheet']();
    var used = ws['GetUsedRange']();
    var rows = used['GetRowsCount']();
    var cols = Math.min(used['GetColumnsCount'](), 60);
    var bytes = function (s) { var n = 0; for (var i = 0; i < s.length; i++) { var c = s.charCodeAt(i); n += c < 128 ? 1 : c < 2048 ? 2 : 3; } return n; };
    var name = function (c) { var s = ''; for (c += 1; c > 0; c = Math.floor((c - 1) / 26)) s = String.fromCharCode(65 + ((c - 1) % 26)) + s; return s; };
    var parts = [];
    var size = 0;
    var all = 0;
    var more = false;
    for (var r = 0; r < rows && !more; r++) {
      for (var c = 0; c < cols; c++) {
        var cell = ws['GetRangeByNumber'](r, c);
        var v = String(cell['GetValue']() === null || cell['GetValue']() === undefined ? '' : cell['GetValue']());
        if (!v) continue;
        var f = String(cell['GetFormula']() || '').replace(/^=\s+/, '='); // the editor writes "= SUM(...)"
        var shown = String(cell['GetText']() || '');
        var o = { a: name(c) + (r + 1), v: f.charAt(0) === '=' ? f : v };
        if (shown && shown !== o.v) o.t = shown;
        size += bytes(o.v) + bytes(o.t || '') + 24;
        if (size > scope.max || ++all > scope.cells) { more = true; break; }
        parts.push(o);
      }
    }
    var sel = '';
    try { sel = String(Api['GetSelection']()['GetAddress'](false, false, 'xlA1', false) || ''); } catch (e) { sel = ''; }
    return JSON.stringify({ kind: 'sheets', sheet: String(ws['GetName']()), sel: sel, rows: rows, cols: used['GetColumnsCount'](), more: more, parts: parts });
  }

  function sheetsApply(Api, scope) {
    var ws = Api['GetActiveSheet']();
    if (String(ws['GetName']()) !== scope.sheet) return 'changed';
    var now = function (cell) {
      var f = String(cell['GetFormula']() || '').replace(/^=\s+/, '=');
      var v = cell['GetValue']();
      return f.charAt(0) === '=' ? f : String(v === null || v === undefined ? '' : v);
    };
    var i;
    for (i = 0; i < scope.ops.length; i++) if (typeof scope.ops[i].was === 'string' && now(ws['GetRange'](scope.ops[i].cell)) !== scope.ops[i].was) return 'changed';
    for (i = 0; i < scope.ops.length; i++) {
      var o = scope.ops[i];
      var cell = ws['GetRange'](o.cell);
      if (cell['SetValue'](o.value) === false) return 'failed';
      if (o.bold) cell['SetBold'](true);
      if (o.like) cell['SetNumberFormat'](ws['GetRange'](o.like)['GetNumberFormat']());
    }
    return 'ok';
  }

  function slidesRead(Api, scope) {
    var pr = Api['GetPresentation']();
    var bytes = function (s) { var n = 0; for (var i = 0; i < s.length; i++) { var c = s.charCodeAt(i); n += c < 128 ? 1 : c < 2048 ? 2 : 3; } return n; };
    var count = pr['GetSlidesCount']();
    var parts = [];
    var size = 0;
    var more = false;
    for (var s = 0; s < count && !more; s++) {
      var shapes = pr['GetSlideByIndex'](s)['GetAllShapes']();
      for (var k = 0; k < shapes.length && !more; k++) {
        var content = shapes[k]['GetDocContent']();
        if (!content) continue;
        for (var e = 0; e < content['GetElementsCount'](); e++) {
          var p = content['GetElement'](e);
          if (!p || p['GetClassType']() !== 'paragraph') continue;
          var t = paragraphText(p);
          size += bytes(t) + 32;
          if (size > scope.max) { more = true; break; }
          parts.push({ s: s, k: k, p: e, t: t });
        }
      }
    }
    return JSON.stringify({ kind: 'slides', count: count, cur: pr['GetCurSlideIndex'](), more: more, parts: parts });
  }

  function slidesApply(Api, scope) {
    var pr = Api['GetPresentation']();
    var find = function (o) {
      var sl = pr['GetSlideByIndex'](o.slide);
      var sh = sl ? sl['GetAllShapes']()[o.shape] : null;
      var c = sh ? sh['GetDocContent']() : null;
      var p = c && o.at >= 0 && o.at < c['GetElementsCount']() ? c['GetElement'](o.at) : null;
      return p && p['GetClassType']() === 'paragraph' ? p : null;
    };
    var found = [];
    var i;
    for (i = 0; i < scope.ops.length; i++) {
      var p = find(scope.ops[i]);
      if (!p || (typeof scope.ops[i].was === 'string' && paragraphText(p) !== scope.ops[i].was)) return 'changed';
      found.push(p);
    }
    for (i = 0; i < found.length; i++) if (!setParagraphText(Api, found[i], scope.ops[i].text, true)) return 'special';
    for (i = 0; i < found.length; i++) setParagraphText(Api, found[i], scope.ops[i].text);
    return 'ok';
  }

  var READ = { docx: docsRead, xlsx: sheetsRead, pptx: slidesRead };
  var APPLY = { docx: docsApply, xlsx: sheetsApply, pptx: slidesApply };

  // What the editor runs to apply: the fixed program text plus the data as JSON (U+2028 / U+2029 written out: they end a
  // line in older engines). 'broken' = it stopped half way: bridge.js takes it back at once.
  function script(fn, scope) {
    return '(function () { ' + paragraphText.toString() + onlyWords.toString() + setParagraphText.toString() + '; try { return (' + fn.toString() + ')(Api, ' +
      JSON.stringify(scope).replace(/\u2028/g, '\\u2028').replace(/\u2029/g, '\\u2029') + '); } catch (e) { return "broken"; } })();';
  }

  // The app's changes, checked again here: only the fields and kinds above, nothing else goes into the editor.
  function cleanOps(ext, raw) {
    if (!Array.isArray(raw) || !raw.length || raw.length > MAX_OPS) return null;
    var whole = function (v, min) { return typeof v === 'number' && isFinite(v) && Math.floor(v) === v && v >= min && v < 100000; };
    var text = function (v) { return typeof v === 'string' && v.length <= MAX_TEXT; };
    var out = [];
    for (var i = 0; i < raw.length; i++) {
      var o = raw[i] && typeof raw[i] === 'object' ? raw[i] : {};
      var was = typeof o.was === 'string' ? o.was : undefined;
      if (ext === 'docx' && o.op === 'insert' && whole(o.after, -1) && text(o.text)) {
        out.push({ op: 'insert', after: o.after, text: o.text, style: o.style === 'heading' || o.style === 'bullet' ? o.style : 'text', was: was });
      } else if (ext === 'docx' && o.op === 'replace' && whole(o.at, 0) && text(o.text) && was !== undefined) {
        out.push({ op: 'replace', at: o.at, text: o.text, was: was });
      } else if (ext === 'docx' && o.op === 'delete' && whole(o.at, 0) && was !== undefined) {
        out.push({ op: 'delete', at: o.at, was: was });
      } else if (ext === 'xlsx' && o.op === 'set' && /^[A-Z]{1,3}[1-9][0-9]{0,6}$/.test(String(o.cell)) && text(o.value) && was !== undefined && safeFormula(o.value)) {
        out.push({ op: 'set', cell: String(o.cell), value: o.value, was: was, bold: o.bold === true, like: /^[A-Z]{1,3}[1-9][0-9]{0,6}$/.test(String(o.like)) ? String(o.like) : undefined });
      } else if (ext === 'pptx' && o.op === 'replace' && whole(o.slide, 0) && whole(o.shape, 0) && whole(o.at, 0) && text(o.text) && was !== undefined) {
        out.push({ op: 'replace', slide: o.slide, shape: o.shape, at: o.at, text: o.text, was: was });
      } else return null;
    }
    return out;
  }

  // A formula may only calculate inside this file: nothing that opens an address, another file or a program.
  function safeFormula(v) {
    if (!/^\s*[=+@-]/.test(v)) return true;
    if (/^\s*[+-]?[\d.,\s]+%?$/.test(v)) return true;
    if (!/^=/.test(v)) return false;
    return !/(WEBSERVICE|FILTERXML|HYPERLINK|IMPORT[A-Z]*|RTD|DDE|CALL|EXEC|REGISTER|IMAGE|CUBE[A-Z]*|INFO|MACRO|EVALUATE)\s*\(|https?:|file:|ftp:|\\\\|\[|\|/i.test(v);
  }

  root.HetuOfficeAsk = {
    MAX_BYTES: MAX_BYTES,
    can: function (ext) { return Object.prototype.hasOwnProperty.call(READ, ext); },
    // Reading runs here, on the editor's functions (getJsApi): no undo step, no "unsaved changes".
    read: function (ext, jsApi) { return READ[ext](jsApi, { max: MAX_BYTES, cells: MAX_CELLS }); },
    // All the words of the file (of the sheet that shows), without what only looking changes (marked text, the used area).
    words: function (ext, jsApi) {
      var all = JSON.parse(READ[ext](jsApi, { max: 1e12, cells: 1e6 }));
      return JSON.stringify([all.sheet || '', all.parts.map(function (x) { if (ext === 'docx') delete x.s; return x; })]);
    },
    applyScript: function (ext, ops, sheet) { return script(APPLY[ext], { ops: ops, sheet: typeof sheet === 'string' ? sheet : '' }); },
    cleanOps: cleanOps,
    safeFormula: safeFormula
  };
})(typeof window === 'undefined' ? globalThis : window);
