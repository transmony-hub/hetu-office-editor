/*
 * Hetu Office: two people in one file (OF-60, 30 Dec 2026).
 * Copyright (C) 2026 TRANSMONY Ltd. Licensed under the GNU Affero General Public License v3 (see LICENSE.txt).
 *
 * The rules in this file (sign-in order, locks, save lock, change numbers, the moving of spreadsheet locks) follow
 * ONLYOFFICE DocumentServer 9.3.0.140, DocService/sources/DocsCoServer.js, (c) Ascensio System SIA, AGPL v3, changed:
 * there is no document server here. Instead:
 *
 *   - every browser that has the file open runs this same Room;
 *   - every message of every editor goes, LOCKED by the app (the editor never has a key), through Hetu's server, which
 *     can only number the messages (1, 2, 3 ...) and hand them to everybody, the sender included;
 *   - each Room takes the messages in that one order, so every Room comes to the same answers (who has a lock, whose
 *     change is first), and gives its own editor only what is meant for it.
 *
 * So nothing here may depend on anything but the messages and their order: no clock (the time comes with the message),
 * no random number.
 *
 * Entry (Room.take): { seq, at (ms, from the server), from (who, given by the server), kind: 'msg' | 'leave', data }.
 *   'leave' is written by the server (somebody closed or was away too long). data = what an editor sent:
 *   { t: 'join', user: { id, name }, view, print } | { t: 'm', d: <message of the ONLYOFFICE editor> }
 *   | { t: 'pic', path, data } (a picture put into the file: base64).
 */
(function (root) {
  'use strict';

  var SAVE_LOCK_MS = 60000; // expire.saveLock of the document server
  var has = function (o, k) { return Object.prototype.hasOwnProperty.call(o, k); };
  var copy = function (o) { return o === undefined ? undefined : JSON.parse(JSON.stringify(o)); };

  // ---- the moving of spreadsheet locks when rows or columns come or go (CRecalcIndex of the document server) ----
  var ADD = 1, REMOVE = 2; // c_oAscRecalcIndexTypes
  function moveForMe(list, position) { // CRecalcIndex.getLockMe2
    for (var i = list.length - 1; i >= 0; --i) {
      var e = list[i];
      if (e.save === true && position >= e.pos) position += e.type === ADD ? -1 : +1;
    }
    return position;
  }
  function turned(info) { // _addRecalcIndex: the other way round, for the others
    if (info === null || info === undefined) return null;
    var out = {}; var n = 0;
    for (var sheet in info) if (has(info, sheet)) {
      out[sheet] = [];
      var els = (info[sheet] && info[sheet]._arrElements) || [];
      for (; n < els.length; ++n) {
        var e = els[n];
        if (e.m_bIsSaveIndex === true) continue;
        for (var c = 0; c < e._count; ++c) {
          out[sheet].push({ type: e._recalcType === ADD ? REMOVE : ADD, pos: e._position, save: true });
        }
      }
    }
    return out;
  }

  // ---- does a wanted lock meet a lock that is there ----
  var EL = { Range: 1, Object: 2, Sheet: 3 }; // c_oAscLockTypeElem
  var SUB = { DeleteColumns: 1, InsertColumns: 2, DeleteRows: 3, InsertRows: 4, ChangeProperties: 5 };
  var PRES = { Object: 1, Slide: 2, Presentation: 3 }; // c_oAscLockTypeElemPresentation
  function rangesMeet(a, b) { return !(b.c1 > a.c2 || b.c2 < a.c1 || b.r1 > a.r2 || b.r2 < a.r1); }
  function cellMeets(want, old) { // compareExcelBlock
    if (want.subType !== null && old.subType !== null) return true;
    if ((SUB.ChangeProperties === old.subType && EL.Sheet !== want.type) ||
        (SUB.ChangeProperties === want.subType && EL.Sheet !== old.type)) return false;
    if (want.type === EL.Range) {
      if (old.type === EL.Range) {
        if (SUB.InsertRows === old.subType || SUB.InsertColumns === old.subType) return false;
        return rangesMeet(want.rangeOrObjectId, old.rangeOrObjectId);
      }
      return old.type === EL.Sheet;
    }
    if (want.type === EL.Sheet) return true;
    if (want.type === EL.Object) {
      return old.type === EL.Sheet || (old.type === EL.Object && old.rangeOrObjectId === want.rangeOrObjectId);
    }
    return false;
  }
  function slideMeets(want, old) { // comparePresentationBlock
    if (want.type === PRES.Presentation) return old.type === PRES.Presentation && want.val === old.val;
    if (want.type === PRES.Slide) {
      if (old.type === PRES.Slide) return want.val === old.val;
      return old.type === PRES.Object && want.val === old.slideId;
    }
    if (want.type === PRES.Object) {
      if (old.type === PRES.Slide) return want.slideId === old.val;
      return old.type === PRES.Object && want.objId === old.objId;
    }
    return false;
  }

  /*
   * opts: kind 'word' | 'cell' | 'slide'; emit(from, message) = an answer for that person's editor (each browser keeps
   * only its own); picture(path, base64) = a picture came; build { version, number }.
   */
  function Room(opts) {
    this.kind = opts.kind;
    this.emit = opts.emit || function () {};
    this.picture = opts.picture || function () {};
    this.build = opts.build || { version: '', number: 0 };
    this.seq = 0; // the last message taken
    this.changedAt = 0; // the number of the message that changed the file last
    this.print = null; // what the first person's opened file looked like (a hash): everybody must start from the same
    this.people = []; // in the order they came
    this.lastIndex = 0;
    this.changes = [];
    this.locks = {};
    this.refused = []; // { to, holder, user, block }: a lock that was not given, until its holder lets go
    this.past = []; // locks that were given back: { from, user, block, until (the number of that message) }
    this.saveLock = null; // { from, until }
    this.partial = null; // a big change that comes in parts: { from, start, list }
    this.waitFor = null; // the first editor, who must hand over his changes before the second may start
    this.waiting = []; // who waits for that
    this.later = []; // who came in the meantime
  }

  Room.prototype.person = function (from) {
    for (var i = 0; i < this.people.length; i++) if (this.people[i].from === from) return this.people[i];
    return null;
  };
  Room.prototype.userOf = function (from) { var p = this.person(from); return p ? p.user : null; };
  Room.prototype.list = function () { return this.people.map(function (p) { return copy(p.user); }); };
  Room.prototype.others = function (from, fn) {
    var t = this;
    this.people.slice().forEach(function (p) {
      if (p.from !== from && t.waiting.indexOf(p.from) < 0) fn(p);
    });
  };

  // Takes the next message (the bridge has checked that none is missing). False = it was taken before.
  Room.prototype.take = function (e) {
    if (!(e.seq > this.seq)) return false;
    this.seq = e.seq;
    var at = Number(e.at) || 0;
    if (e.kind === 'leave') { this.leave(e.from, at); return true; }
    var d = e.data;
    if (!d || typeof d !== 'object') return true;
    if (d.t === 'join') { this.join(e.from, d, at); return true; }
    if (!this.person(e.from)) return true; // somebody who has left already
    if (d.t === 'pic') { this.picture(String(d.path || ''), String(d.data || '')); return true; }
    if (d.t !== 'm' || !d.d) return true;
    switch (d.d.type) {
      case 'getLock': this.getLock(e.from, d.d, at); break;
      case 'isSaveLock': this.askSave(e.from, at); break;
      case 'saveChanges': this.saveChanges(e.from, d.d, at); break;
      case 'unSaveLock': this.unSave(e.from, -1, -1, -1, at); break;
      case 'unLockDocument': this.unlock(e.from, d.d, at); break;
      default: break;
    }
    return true;
  };

  // ---- coming and going ----
  Room.prototype.join = function (from, d, at) {
    if (this.person(from) || this.later.some(function (x) { return x.from === from; })) return;
    if (this.waitFor) { this.later.push({ from: from, d: d }); return; } // one at a time
    if (this.print === null) this.print = String(d.print || '');
    if (String(d.print || '') !== this.print) { this.emit(from, { type: 'hetuDiffers' }); return; }
    var index = ++this.lastIndex;
    var idOriginal = String((d.user && d.user.id) || 'hetu').slice(0, 64);
    var user = {
      id: idOriginal + index,
      idOriginal: idOriginal,
      username: String((d.user && d.user.name) || '').slice(0, 120),
      indexUser: index,
      view: d.view === true,
      connectionId: from,
      isCloseCoAuthoring: false
    };
    this.people.push({ from: from, user: user });
    var editors = this.people.filter(function (p) { return !p.user.view; });
    var first = null;
    for (var i = 0; i < editors.length && !first; i++) if (editors[i].from !== from) first = editors[i];
    var wait = editors.length === 2 && !user.view && !!first;
    if (wait) {
      this.waitFor = first.from;
      this.waiting.push(from);
      this.emit(from, { type: 'waitAuth', lockDocument: copy(first.user) });
    } else {
      this.signIn(from, at);
    }
    this.tellPeople(from, wait, at);
  };
  Room.prototype.tellPeople = function (from, wait, at) {
    var t = this; var list = this.list();
    this.others(from, function (p) {
      t.emit(p.from, { type: 'connectState', participantsTimestamp: at, participants: list, waitAuth: !!wait });
    });
  };
  Room.prototype.signIn = function (from, at) {
    var p = this.person(from);
    if (!p) return;
    if (this.changes.length) this.emit(from, { type: 'authChanges', changes: copy(this.changes) });
    var locks = this.locks;
    this.emit(from, {
      type: 'auth', result: 1, sessionId: from, sessionTimeConnect: at, participants: this.list(),
      locks: copy(this.kind === 'word' ? locks : Object.keys(locks).map(function (k) { return locks[k]; })),
      indexUser: p.user.indexUser, buildVersion: this.build.version, buildNumber: this.build.number, licenseType: 3,
      settings: {}, openedAt: at
    });
  };
  Room.prototype.endWait = function (at) {
    var t = this; var go = this.waiting;
    this.waitFor = null;
    this.waiting = [];
    go.forEach(function (from) { t.signIn(from, at); });
    var later = this.later;
    this.later = [];
    later.forEach(function (x) { t.join(x.from, x.d, at); });
  };
  Room.prototype.leave = function (from, at) {
    this.later = this.later.filter(function (x) { return x.from !== from; });
    if (!this.person(from)) return;
    this.people = this.people.filter(function (p) { return p.from !== from; });
    this.waiting = this.waiting.filter(function (x) { return x !== from; });
    this.refused = this.refused.filter(function (r) { return r.to !== from; });
    if (this.saveLock && this.saveLock.from === from) this.saveLock = null;
    if (this.partial && this.partial.from === from) this.partial = null; // half a change is no change
    this.releaseLocks(from, at);
    this.tellPeople(from, false, at);
    if (this.waitFor && (this.waitFor === from || !this.waiting.length)) this.endWait(at);
  };

  // ---- locks ----
  // Changed by TRANSMONY (30 Dec 2026): an editor asks for a lock and may go on before it has the answer. The document
  // server gives the same cells to two people when both ask within one round trip (it compares only the ids, which are
  // random for cells); each then has the other's value on the screen, for good. Here the second one is refused:
  //   - the wanted place meets a lock that somebody else has now, or
  //   - somebody else had it and changed it, and the asker had not been given that yet when he asked (d.seen).
  // The asker hears who has it (as if the lock had been there before he asked) and is told again when it is free.
  Room.prototype.takeLocks = function (from) {
    var out = [];
    for (var k in this.locks) if (has(this.locks, k) && this.locks[k].from === from) {
      out.push(this.locks[k]);
      this.past.push({ from: from, user: this.locks[k].user, block: this.locks[k].block, until: this.seq });
      delete this.locks[k];
    }
    if (this.past.length > 400) this.past = this.past.slice(-400);
    return out;
  };
  function gone(list, at) {
    return list.map(function (e) { return { block: copy(e.block), user: e.user, time: at, changes: null }; });
  }
  // What to: hears when holder lets go: the holder's locks and the ones that to: had wanted.
  Room.prototype.freedFor = function (to, holder, list) {
    var mine = this.refused.filter(function (r) { return r.to === to && r.holder === holder; });
    this.refused = this.refused.filter(function (r) { return mine.indexOf(r) < 0; });
    return list.concat(mine);
  };
  Room.prototype.releaseLocks = function (from, at) {
    var t = this; var list = this.takeLocks(from);
    if (!list.length) return;
    this.emit(from, { type: 'releaseLock', locks: gone(list, at) });
    this.others(from, function (p) { t.emit(p.from, { type: 'releaseLock', locks: gone(t.freedFor(p.from, from, list), at) }); });
  };
  Room.prototype.meets = function (want, old) {
    if (!want || !old) return false;
    if (this.kind === 'word') return want === old;
    if (this.kind === 'slide') return slideMeets(want, old);
    if (want.type === EL.Sheet && old.type === EL.Sheet) return true;
    return want.sheetId === old.sheetId && cellMeets(want, old);
  };
  Room.prototype.holder = function (from, block, seen) {
    for (var k in this.locks) if (has(this.locks, k) && this.locks[k].from !== from && this.meets(block, this.locks[k].block)) {
      return { from: this.locks[k].from, user: this.locks[k].user, now: true };
    }
    for (var i = this.past.length - 1; i >= 0; i--) {
      var p = this.past[i];
      if (p.until <= seen) break; // he had been given everything from here on back
      if (p.from !== from && this.meets(block, p.block)) return { from: p.from, user: p.user, now: false };
    }
    return null;
  };
  Room.prototype.getLock = function (from, d, at) {
    var t = this;
    var blocks = Array.isArray(d.block) ? d.block : [];
    var user = this.userOf(from).id;
    var seen = typeof d.seen === 'number' ? d.seen : this.seq;
    var no = [];
    blocks.forEach(function (b) { var h = t.holder(from, b, seen); if (h) no.push({ to: from, holder: h.from, user: h.user, now: h.now, block: copy(b) }); });
    var ok = !no.length;
    if (ok) {
      var fresh = {}; var clash = false; var added = {};
      blocks.forEach(function (b) { fresh[String((b && b.guid) || b)] = { time: at, user: user, from: from, block: copy(b) }; });
      for (var id in fresh) if (has(fresh, id)) {
        if (has(this.locks, id)) clash = true;
        else { this.locks[id] = fresh[id]; added[id] = true; }
      }
      // As the document server: only when a wanted lock was there already are the blocks compared.
      if (clash && this.kind !== 'word' && !this.mayLock(from, blocks, fresh)) {
        for (var a in added) if (has(added, a)) delete this.locks[a];
      }
    }
    var all = {};
    for (var k in this.locks) if (has(this.locks, k)) {
      all[k] = { time: this.locks[k].time, user: this.locks[k].user, block: this.locks[k].block };
    }
    if (ok) {
      this.emit(from, { type: 'getLock', locks: copy(all) });
      this.others(from, function (p) { t.emit(p.from, { type: 'getLock', locks: copy(all) }); });
      return;
    }
    // The editor waits for an answer to exactly the ids it asked for: all of them belong to the other person for now.
    var why = no[0];
    no = blocks.map(function (b) { return { to: from, holder: why.holder, user: why.user, block: copy(b) }; });
    var mine = copy(all);
    no.forEach(function (n) { mine[String((n.block && n.block.guid) || n.block)] = { time: at, user: n.user, block: n.block }; });
    this.emit(from, { type: 'getLock', locks: mine, hetuRefused: true });
    if (why.now) this.refused = this.refused.concat(no);
    else this.emit(from, { type: 'releaseLock', locks: gone(no, at) });
  };
  Room.prototype.mayLock = function (from, blocks, fresh) { // _checkLockExcel, _checkLockPresentation
    if (!blocks.length) return false;
    for (var i = 0; i < blocks.length; i++) {
      var want = blocks[i];
      for (var k in this.locks) if (has(this.locks, k)) {
        if (this.locks[k] === fresh[k]) continue; // just added
        var l = this.locks[k]; var old = l.block; var mine = l.from === from;
        if (!old) continue;
        if (this.kind === 'slide') {
          if (!mine && slideMeets(want, old)) return false;
          continue;
        }
        if (mine && want.sheetId === old.sheetId && want.type === EL.Object && old.type === EL.Object &&
            old.rangeOrObjectId === want.rangeOrObjectId) return false; // sent again
        if (want.type === EL.Sheet && old.type === EL.Sheet) {
          if (!mine) return false; // one person at a time adds or removes sheets
          if (want.sheetId === old.sheetId) return false;
          continue;
        }
        if (mine || want.sheetId !== old.sheetId) continue;
        if (cellMeets(want, old)) return false;
      }
    }
    return true;
  };

  // ---- the changes ----
  Room.prototype.askSave = function (from, at) {
    var l = this.saveLock;
    var free = !l || l.from === from || at >= l.until;
    if (free) {
      if (l && l.from !== from && this.partial) this.partial = null;
      this.saveLock = { from: from, until: at + SAVE_LOCK_MS };
    }
    this.emit(from, { type: 'saveLock', saveLock: !free });
  };
  Room.prototype.unSave = function (from, index, time, sync, at) {
    if (this.saveLock && this.saveLock.from !== from && at < this.saveLock.until) return;
    this.saveLock = null;
    this.emit(from, { type: 'unSaveLock', index: index, time: time, syncChangesIndex: sync });
  };
  Room.prototype.cut = function (index) { // deleteIndex: a person alone took changes back that were handed over
    if (index === null || index === undefined || index === -1 || index >= this.changes.length || index < 0) return false;
    this.changes.length = index;
    return true;
  };
  Room.prototype.saveChanges = function (from, d, at) {
    var t = this; var user = this.userOf(from);
    var l = this.saveLock;
    if (l && l.from !== from && at < l.until) { this.emit(from, { type: 'hetuLost' }); return; }
    this.saveLock = { from: from, until: at + SAVE_LOCK_MS };
    var list = [];
    try { list = typeof d.changes === 'string' ? JSON.parse(d.changes) : d.changes; } catch (e) { list = []; }
    if (!Array.isArray(list)) list = [];
    var del = d.startSaveChanges && d.deleteIndex !== null && d.deleteIndex !== undefined ? d.deleteIndex : -1;
    if (d.startSaveChanges) {
      if (this.cut(del)) this.changedAt = this.seq;
      this.partial = { from: from, start: this.changes.length, list: [] };
    }
    var part = this.partial;
    if (!part || part.from !== from) { this.emit(from, { type: 'hetuLost' }); return; } // a part without its start
    list.forEach(function (c) {
      part.list.push({ docid: 'hetu', change: JSON.stringify(c), time: at, user: user.id, useridoriginal: user.idOriginal });
    });
    var end = part.start + part.list.length;
    var index = del === -1 && d.startSaveChanges ? part.start : -1;
    if (!d.endSaveChanges) {
      this.emit(from, { type: 'savePartChanges', changesIndex: index, syncChangesIndex: end });
      return;
    }
    this.partial = null;
    if (part.list.length) this.changedAt = this.seq;
    this.changes = this.changes.concat(part.list);
    if (this.kind === 'cell' && d.isExcel && d.isCoAuthoring !== false && d.excelAdditionalInfo) {
      this.moveLocks(from, d.excelAdditionalInfo);
    }
    var freed = d.releaseLocks ? this.takeLocks(from) : [];
    this.others(from, function (p) {
      t.emit(p.from, {
        type: 'saveChanges', changes: copy(part.list), changesIndex: end, syncChangesIndex: end, endSaveChanges: true,
        locks: gone(t.freedFor(p.from, from, freed), at), excelAdditionalInfo: d.excelAdditionalInfo
      });
    });
    if (d.unlock && this.waitFor === from) this.endWait(at);
    this.unSave(from, index, at, end, at);
  };
  Room.prototype.moveLocks = function (from, info) { // _recalcLockArray
    try { info = JSON.parse(info); } catch (e) { return; }
    var cols = turned(info && info.indexCols); var rows = turned(info && info.indexRows);
    for (var k in this.locks) if (has(this.locks, k)) {
      var l = this.locks[k]; var b = l.block;
      if (l.from === from || !b || b.type !== EL.Range || b.subType === SUB.InsertColumns || b.subType === SUB.InsertRows) continue;
      var r = b.rangeOrObjectId;
      if (cols && has(cols, b.sheetId)) { r.c1 = moveForMe(cols[b.sheetId], r.c1); r.c2 = moveForMe(cols[b.sheetId], r.c2); }
      if (rows && has(rows, b.sheetId)) { r.r1 = moveForMe(rows[b.sheetId], r.r1); r.r2 = moveForMe(rows[b.sheetId], r.r2); }
    }
  };
  Room.prototype.unlock = function (from, d, at) { // unLockDocument -> checkEndAuthLock
    if (this.cut(d.deleteIndex)) this.changedAt = this.seq;
    if (d.unlock && this.waitFor === from) this.endWait(at);
    if (d.releaseLocks) this.releaseLocks(from, at);
    if (d.isSave) this.unSave(from, -1, -1, -1, at);
  };

  root.HetuOfficeRoom = Room;
  if (typeof module !== 'undefined' && module.exports) module.exports = Room;
})(typeof window !== 'undefined' ? window : globalThis);
