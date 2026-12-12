/**
 * eazyBIM marketing system: backend on Google Apps Script (free, stores data in this Google Sheet).
 * Install: open the Google Sheet > Extensions > Apps Script, paste this file,
 * set the team password in Project Settings > Script properties: ADMIN_PASSWORD,
 * then Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
 * Put the web app URL in config.js (window.EZ_API).
 */
var COLS = ['tasks', 'offices', 'plan', 'gate', 'surveys', 'cfg', 'waitlist'];
var EV_TYPES = ['open', 'start', 'step', 'answer', 'leave', 'back', 'wvisit'];
var SEGS = ['office', 'engineer', 'owner', 'contractor'];
var TEAM_TYPES = ['sent', 'call', 'email', 'wa', 'note'];
var MAX_EVENTS = 5000;

/* ---------- helpers ---------- */
function P() { return PropertiesService.getScriptProperties(); }
function secret_() {
  var s = P().getProperty('SECRET');
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); P().setProperty('SECRET', s); }
  return s;
}
function password_() {
  return P().getProperty('ADMIN_PASSWORD') || (typeof PRIVATE_PASSWORD !== 'undefined' ? PRIVATE_PASSWORD : '');
}
function b64_(bytes) { return Utilities.base64EncodeWebSafe(bytes).replace(/=+$/, ''); }
function sign_(s) { return b64_(Utilities.computeHmacSha256Signature(s, secret_(), Utilities.Charset.UTF_8)); }
function makeToken_() {
  var p = b64_(Utilities.newBlob(JSON.stringify({ exp: Date.now() + 30 * 864e5 })).getBytes());
  return p + '.' + sign_(p);
}
function authed_(t) {
  var parts = String(t || '').split('.');
  if (parts.length !== 2 || sign_(parts[0]) !== parts[1]) return false;
  try {
    var p = parts[0]; while (p.length % 4) p += '=';
    return JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(p)).getDataAsString()).exp > Date.now();
  } catch (e) { return false; }
}
function clip_(v, n) { return String(v == null ? '' : v).slice(0, n); }
function today_() { return Utilities.formatDate(new Date(), 'Asia/Riyadh', 'yyyy-MM-dd'); }
function rev_() { return +(P().getProperty('REV') || 1); }
function bump_() { var r = rev_() + 1; P().setProperty('REV', String(r)); return r; }
function rateOk_(key, perMin) {
  var c = CacheService.getScriptCache(), k = 'rl:' + key + ':' + Math.floor(Date.now() / 60000);
  var n = +(c.get(k) || 0) + 1; c.put(k, String(n), 120);
  return n <= perMin;
}
function out_(obj) { return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON); }
function cleanCtx_(c) {
  c = c && typeof c === 'object' ? c : {};
  var o = {};
  ['device', 'os', 'browser', 'lang', 'tz', 'screen', 'ref', 'net', 'utm'].forEach(function (k) { if (c[k] != null) o[k] = clip_(c[k], 200); });
  return o;
}
function cleanGeo_(g) {
  g = g && typeof g === 'object' ? g : {};
  return { country: clip_(g.country, 60), city: clip_(g.city, 80), region: clip_(g.region, 80), isp: clip_(g.isp, 120) };
}

/* ---------- storage (sheets) ---------- */
function ss_() { return SpreadsheetApp.getActive(); }
function sheet_(name, header) {
  var s = ss_().getSheetByName(name);
  if (!s) { s = ss_().insertSheet(name); s.appendRow(header); s.setFrozenRows(1); }
  return s;
}
function docsSheet_() { return sheet_('docs', ['col', 'id', 'json']); }
function evSheet_() { return sheet_('events', ['time', 'type', 'office', 'session', 'step', 'value', 'ip', 'city', 'country', 'device', 'json']); }
function waitSheet_() { return sheet_('قائمة الانتظار', ['التاريخ', 'الاسم', 'الفئة', 'المكتب/الشركة', 'المنطقة', 'المدينة', 'الجوال', 'الإيميل', 'المصدر', 'الجهاز', 'IP']); }
function respSheet_() { return sheet_('الردود', ['التاريخ', 'المكتب', 'الشراكة', 'هل تفيدك', 'المدة (ث)', 'الجهاز', 'المتصفح', 'المدينة', 'الدولة', 'IP']); }

function loadDocs_() {
  var s = docsSheet_(), vals = s.getDataRange().getValues(), c = {}, idx = {};
  COLS.forEach(function (k) { c[k] = {}; });
  for (var i = 1; i < vals.length; i++) {
    var col = vals[i][0], id = String(vals[i][1]);
    if (!c[col]) continue;
    try { c[col][id] = JSON.parse(vals[i][2]); idx[col + '/' + id] = i + 1; } catch (e) {}
  }
  if (vals.length <= 1 && typeof SEED !== 'undefined') { seed_(); return loadDocs_(); }
  return { c: c, idx: idx };
}
function seed_() {
  var rows = [];
  COLS.forEach(function (col) {
    var m = SEED[col] || {};
    Object.keys(m).forEach(function (id) { rows.push([col, id, JSON.stringify(m[id])]); });
  });
  if (rows.length) docsSheet_().getRange(2, 1, rows.length, 3).setValues(rows);
}
function putDoc_(col, id, doc, idx) {
  var s = docsSheet_(), row = idx[col + '/' + id], json = JSON.stringify(doc);
  if (json.length > 49000) throw new Error('too_large');
  if (row) s.getRange(row, 3).setValue(json);
  else s.appendRow([col, id, json]);
}
function addEvent_(ev) {
  var g = ev.geo || {}, ctx = ev.ctx || {};
  evSheet_().appendRow([new Date(ev.ts), ev.type, ev.off || '', ev.sid || '', ev.step || '', ev.val || '', ev.ip || '', g.city || '', g.country || '', ctx.device || '', JSON.stringify(ev)]);
}
function loadEvents_() {
  var s = evSheet_(), n = s.getLastRow() - 1;
  if (n <= 0) return [];
  var start = Math.max(2, s.getLastRow() - MAX_EVENTS + 1);
  var vals = s.getRange(start, 11, s.getLastRow() - start + 1, 1).getValues(), out = [];
  for (var i = 0; i < vals.length; i++) { try { var e = JSON.parse(vals[i][0]); e.id = start + i; out.push(e); } catch (x) {} }
  return out;
}
function officeByTok_(c, tok) {
  if (!tok) return null;
  for (var id in c.offices) if (c.offices[id].tok && c.offices[id].tok === tok) return [id, c.offices[id]];
  return null;
}

/* ---------- routes ---------- */
function doGet(e) {
  var q = (e && e.parameter) || {};
  if (q.p === 'meta') return out_(meta_(q.o));
  return out_({ ok: true, app: 'eazyBIM' });
}
function meta_(o) {
  var d = loadDocs_(), hit = officeByTok_(d.c, clip_(o, 40));
  return { status: 200, office: hit ? hit[1].n : null, platform: (d.c.cfg.main || {}).platformUrl || '' };
}
function doPost(e) {
  var b;
  try { b = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (x) { return out_({ status: 400, error: 'bad_json' }); }
  try { return out_(route_(b)); }
  catch (x) { return out_({ status: x.message === 'too_large' ? 413 : 500, error: String(x.message || x) }); }
}
function withLock_(fn) {
  var l = LockService.getScriptLock(); l.waitLock(25000);
  try { return fn(); } finally { l.releaseLock(); }
}
function route_(b) {
  var p = String(b.p || '');
  if (p === 'meta') return meta_(b.o);

  if (p === 'event' || p === 'submit') {
    var sid = clip_(b.sid, 40).replace(/[^\w-]/g, '');
    if (!sid) return { status: 400, error: 'sid' };
    if (!rateOk_('s:' + sid, 60)) return { status: 429, error: 'rate' };
    return withLock_(function () {
      var d = loadDocs_(), hit = officeByTok_(d.c, clip_(b.o, 40));
      var base = { ts: Date.now(), sid: sid, off: hit ? hit[0] : '', ip: clip_(b.ip, 60), ua: clip_(b.ua, 300), geo: cleanGeo_(b.geo), ctx: cleanCtx_(b.ctx) };
      if (p === 'event') {
        var type = clip_(b.type, 20);
        if (EV_TYPES.indexOf(type) < 0) return { status: 400, error: 'type' };
        base.type = type; base.step = clip_(b.step, 30); base.val = clip_(b.val, 200); base.t = +b.t || 0; base.active = +b.active || 0;
        addEvent_(base); bump_();
        return { status: 200, ok: true };
      }
      var a = b.answers && typeof b.answers === 'object' ? b.answers : {};
      var answers = { partner: clip_(a.partner, 60), useful: clip_(a.useful, 4000) };
      if (!answers.partner || !answers.useful.trim()) return { status: 400, error: 'missing' };
      var typed = clip_(b.name, 200).trim();
      if (!hit && !typed) return { status: 400, error: 'name' };
      var doc = { off: hit ? hit[0] : '', offName: hit ? hit[1].n : typed, typed: typed, date: today_(), a: answers, src: 'link',
        dur: +b.dur || 0, active: +b.active || 0, ip: base.ip, geo: base.geo, ua: base.ua, ctx: base.ctx, at: Date.now() };
      putDoc_('surveys', sid, doc, d.idx);
      if (hit) { var o = hit[1]; o.st = 2; o.last = today_(); putDoc_('offices', hit[0], o, d.idx); }
      base.type = 'submit'; base.t = doc.dur; base.active = doc.active; base.val = answers.partner;
      addEvent_(base);
      respSheet_().appendRow([doc.date, doc.offName, answers.partner, answers.useful, Math.round(doc.dur / 1000), doc.ctx.device || '', doc.ctx.browser || '', doc.geo.city, doc.geo.country, doc.ip]);
      bump_();
      return { status: 200, ok: true };
    });
  }

  if (p === 'join') {
    var jsid = clip_(b.sid, 40).replace(/[^\w-]/g, '');
    if (!jsid) return { status: 400, error: 'sid' };
    if (!rateOk_('j:' + jsid, 5) || !rateOk_('join', 120)) return { status: 429, error: 'rate' };
    var seg = clip_(b.seg, 20), name = clip_(b.name, 120).trim(), phone = clip_(b.phone, 30).trim(), email = clip_(b.email, 120).trim().toLowerCase();
    if (SEGS.indexOf(seg) < 0 || name.length < 2 || (!phone && !email)) return { status: 400, error: 'missing' };
    return withLock_(function () {
      var d = loadDocs_(), pd = phone.replace(/[^\d]/g, '').slice(-9), id = 'w' + jsid.slice(0, 20), old = null;
      for (var k in d.c.waitlist) {
        var w = d.c.waitlist[k];
        if ((pd && String(w.phone || '').replace(/[^\d]/g, '').slice(-9) === pd) || (email && w.email === email)) { id = k; old = w; break; }
      }
      var doc = { name: name, org: clip_(b.org, 160), seg: seg, region: clip_(b.region, 40), city: clip_(b.city, 60), phone: phone, email: email,
        src: clip_(b.src, 40), ip: clip_(b.ip, 60), geo: cleanGeo_(b.geo), ctx: cleanCtx_(b.ctx), ua: clip_(b.ua, 300),
        date: old ? old.date : today_(), at: old ? old.at : Date.now(), upd: Date.now(), st: old ? (+old.st || 0) : 0, note: old ? (old.note || '') : '' };
      putDoc_('waitlist', id, doc, d.idx);
      if (!old) waitSheet_().appendRow([doc.date, name, seg, doc.org, doc.region, doc.city, phone, email, doc.src, doc.ctx.device || '', doc.ip]);
      bump_();
      return { status: 200, ok: true, again: !!old };
    });
  }

  if (p === 'login') {
    if (!rateOk_('login', 20)) return { status: 429, error: 'rate' };
    var pw = password_();
    if (!pw || String(b.password || '') !== pw) return { status: 401, error: 'wrong' };
    return { status: 200, token: makeToken_() };
  }

  if (!authed_(b.token)) return { status: 401, error: 'auth' };

  if (p === 'data') {
    var r = rev_();
    if (+b.rev && +b.rev === r) return { status: 200, rev: r, same: true };
    return { status: 200, rev: r, c: loadDocs_().c, events: loadEvents_() };
  }
  if (p === 'put' || p === 'del') {
    var col = String(b.col || ''), id = clip_(b.id, 80);
    if (COLS.indexOf(col) < 0 || !/^[\w-]+$/.test(id)) return { status: 400, error: 'col' };
    return withLock_(function () {
      var d = loadDocs_();
      if (p === 'put') {
        if (!b.doc || typeof b.doc !== 'object' || Array.isArray(b.doc)) return { status: 400, error: 'body' };
        putDoc_(col, id, b.doc, d.idx);
      } else if (d.idx[col + '/' + id]) docsSheet_().deleteRow(d.idx[col + '/' + id]);
      return { status: 200, ok: true, rev: bump_() };
    });
  }
  if (p === 'log') {
    var t = clip_(b.type, 20);
    if (TEAM_TYPES.indexOf(t) < 0) return { status: 400, error: 'type' };
    return withLock_(function () {
      var ev = { ts: Date.now(), sid: '', off: clip_(b.off, 40), type: t, val: clip_(b.val, 300), team: true };
      addEvent_(ev);
      return { status: 200, ok: true, ev: ev, rev: bump_() };
    });
  }
  if (p === 'csv') {
    var esc = function (v) { return '"' + String(v == null ? '' : v).replace(/"/g, '""') + '"'; };
    var rows = [['التاريخ', 'المكتب', 'الشراكة', 'هل تفيدك', 'مدة التعبئة (ث)', 'المدة الفعلية (ث)', 'الجهاز', 'النظام', 'المتصفح', 'الدولة', 'المدينة', 'IP', 'المصدر']];
    var sv = loadDocs_().c.surveys;
    Object.keys(sv).forEach(function (k) {
      var s = sv[k], a = s.a || {}, c = s.ctx || {}, g = s.geo || {};
      rows.push([s.date, s.offName, a.partner, a.useful, Math.round((s.dur || 0) / 1000), Math.round((s.active || 0) / 1000), c.device, c.os, c.browser, g.country, g.city, s.ip, s.src]);
    });
    return { status: 200, csv: '﻿' + rows.map(function (r) { return r.map(esc).join(','); }).join('\r\n') };
  }
  return { status: 404, error: 'not_found' };
}

/* Run once from the editor to check everything works. */
function selfTest() {
  var d = loadDocs_();
  Logger.log('offices: ' + Object.keys(d.c.offices).length + ', rev: ' + rev_() + ', password set: ' + (!!password_()));
}
