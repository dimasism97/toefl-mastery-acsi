/* Mock layanan Google Apps Script untuk MODE DEMO (browser) dan pengujian (Node).
   Menjalankan Code.gs yang sama persis dengan versi produksi, tetapi datanya disimpan
   di memori / localStorage, email OTP ditampilkan di layar, dan foto proktor disimpan lokal. */
(function (G) {
  'use strict';
  var STORE_KEY = 'acsi_demo_db_v1';
  var DB = null;               // { sheets:{name:[[...]]}, props:{}, drive:{folders:{}}, mail:[] }
  var SEED = null;
  var persist = function () { try { if (G.localStorage) G.localStorage.setItem(STORE_KEY, JSON.stringify(DB)); } catch (e) {} };

  /* ---------- sha256 (sinkron) ---------- */
  function sha256Bytes(ascii) {
    function rr(v, a) { return (v >>> a) | (v << (32 - a)); }
    var bytes = typeof TextEncoder !== 'undefined' ? Array.from(new TextEncoder().encode(ascii)) : Array.from(Buffer.from(ascii, 'utf8'));
    var K = [], H = [], isP = {}, c = 2;
    while (K.length < 64) { if (!isP[c]) { for (var i = 0; i < 313; i += c) isP[i] = c; H.push((Math.pow(c, .5) * 4294967296) | 0); K.push((Math.pow(c, 1 / 3) * 4294967296) | 0); } c++; }
    H = H.slice(0, 8);
    var l = bytes.length * 8; bytes.push(0x80); while (bytes.length % 64 - 56) bytes.push(0);
    for (var s = 7; s >= 0; s--) bytes.push(s > 3 ? 0 : (l >>> (s * 8)) & 255);
    for (var j = 0; j < bytes.length; j += 64) {
      var w = [], a = H.slice(0);
      for (i = 0; i < 64; i++) {
        if (i < 16) w[i] = (bytes[j + i * 4] << 24) | (bytes[j + i * 4 + 1] << 16) | (bytes[j + i * 4 + 2] << 8) | bytes[j + i * 4 + 3];
        else { var w15 = w[i - 15], w2 = w[i - 2]; w[i] = (w[i - 16] + (rr(w15, 7) ^ rr(w15, 18) ^ (w15 >>> 3)) + w[i - 7] + (rr(w2, 17) ^ rr(w2, 19) ^ (w2 >>> 10))) | 0; }
        var t1 = a[7] + (rr(a[4], 6) ^ rr(a[4], 11) ^ rr(a[4], 25)) + ((a[4] & a[5]) ^ (~a[4] & a[6])) + K[i] + w[i];
        var t2 = (rr(a[0], 2) ^ rr(a[0], 13) ^ rr(a[0], 22)) + ((a[0] & a[1]) ^ (a[0] & a[2]) ^ (a[1] & a[2]));
        a = [(t1 + t2) | 0].concat(a); a[4] = (a[4] + t1) | 0; a.pop();
      }
      for (i = 0; i < 8; i++) H[i] = (H[i] + a[i]) | 0;
    }
    var out = []; H.forEach(function (h) { for (var k = 3; k >= 0; k--) out.push((h >>> (k * 8)) & 255); });
    return out;
  }
  function b64(bytes) {
    if (typeof btoa !== 'undefined') { var s = ''; bytes.forEach(function (b) { s += String.fromCharCode(b & 255); }); return btoa(s); }
    return Buffer.from(bytes.map(function (b) { return b & 255; })).toString('base64');
  }
  function pad(n) { return ('0' + n).slice(-2); }
  function cell(v) {
    if (typeof v === 'string' && /^\d{4}-\d{2}-\d{2}( \d{2}:\d{2}:\d{2})?$/.test(v)) return { __d: v.replace(' ', 'T') };
    return v;
  }
  function uncell(v) { return v && typeof v === 'object' && v.__d ? new Date(v.__d) : v; }

  /* ---------- Spreadsheet ---------- */
  function Range(sheet, r, c, nr, nc) { this.s = sheet; this.r = r; this.c = c; this.nr = nr; this.nc = nc; }
  Range.prototype.getValues = function () {
    var rows = DB.sheets[this.s], out = [];
    for (var i = 0; i < this.nr; i++) { var row = rows[this.r - 1 + i] || [], o = []; for (var j = 0; j < this.nc; j++) { var v = row[this.c - 1 + j]; o.push(v === undefined || v === null ? '' : uncell(v)); } out.push(o); }
    return out;
  };
  Range.prototype.setValue = function (v) { var rows = DB.sheets[this.s]; while (rows.length < this.r) rows.push([]); rows[this.r - 1][this.c - 1] = cell(v); persist(); return this; };
  Range.prototype.setFontWeight = function () { return this; };
  function Sheet(name) { this.name = name; }
  Sheet.prototype.getDataRange = function () { var rows = DB.sheets[this.name]; var nc = 0; rows.forEach(function (r) { nc = Math.max(nc, r.length); }); return new Range(this.name, 1, 1, rows.length, nc); };
  Sheet.prototype.getRange = function (r, c, nr, nc) { return new Range(this.name, r, c, nr || 1, nc || 1); };
  Sheet.prototype.getLastColumn = function () { var nc = 0; DB.sheets[this.name].forEach(function (r) { nc = Math.max(nc, r.length); }); return nc; };
  Sheet.prototype.getLastRow = function () { return DB.sheets[this.name].length; };
  Sheet.prototype.appendRow = function (arr) { DB.sheets[this.name].push(arr.map(cell)); persist(); return this; };
  Sheet.prototype.deleteRow = function (i) { DB.sheets[this.name].splice(i - 1, 1); persist(); };
  Sheet.prototype.setFrozenRows = function () {}; Sheet.prototype.hideSheet = function () {};
  var SS = {
    getSheetByName: function (n) { return DB.sheets[n] ? new Sheet(n) : null; },
    insertSheet: function (n) { DB.sheets[n] = []; persist(); return new Sheet(n); }
  };
  G.SpreadsheetApp = { getActiveSpreadsheet: function () { return SS; } };

  /* ---------- Services ---------- */
  var cache = {};
  G.CacheService = { getScriptCache: function () { return {
    get: function (k) { var o = cache[k]; return o && o.exp > Date.now() ? o.v : null; },
    put: function (k, v, sec) { cache[k] = { v: String(v), exp: Date.now() + (sec || 600) * 1000 }; },
    remove: function (k) { delete cache[k]; },
    getAll: function (ks) { var o = {}; ks.forEach(function (k) { var c = cache[k]; if (c && c.exp > Date.now()) o[k] = c.v; }); return o; },
    putAll: function (m, sec) { Object.keys(m).forEach(function (k) { cache[k] = { v: String(m[k]), exp: Date.now() + (sec || 600) * 1000 }; }); } }; } };
  G.LockService = { getScriptLock: function () { return { waitLock: function () {}, releaseLock: function () {} }; } };
  G.PropertiesService = { getScriptProperties: function () { return {
    getProperty: function (k) { return DB.props[k] === undefined ? null : DB.props[k]; },
    setProperty: function (k, v) { DB.props[k] = String(v); persist(); } }; } };
  G.Session = { getScriptTimeZone: function () { return 'Asia/Jakarta'; } };
  G.Logger = { log: function (m) { if (G.console) console.log('[GAS]', m); } };
  G.MailApp = {
    sendEmail: function (o, subj, body) { var m = typeof o === 'object' ? o : { to: o, subject: subj, body: body }; DB.mail.push({ to: m.to, subject: m.subject, at: Date.now() }); persist(); if (G.onDemoMail) G.onDemoMail(m); },
    getRemainingDailyQuota: function () { return 100; }
  };
  G.ContentService = { MimeType: { JSON: 'json' }, createTextOutput: function (t) { return { _t: t, setMimeType: function () { return this; }, getContent: function () { return this._t; } }; } };
  G.Utilities = {
    DigestAlgorithm: { SHA_256: 'sha256' },
    computeDigest: function (alg, s) { return sha256Bytes(String(s)); },
    base64Encode: function (bytes) { return bytes && bytes.__b64 !== undefined ? bytes.__b64 : b64(bytes); },
    base64Decode: function (s) { return s; },
    newBlob: function (data, type, name) { return { data: data, type: type, name: name }; },
    getUuid: function () { return 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, function (c) { var r = Math.random() * 16 | 0; return (c === 'x' ? r : (r & 3 | 8)).toString(16); }); },
    formatDate: function (d, tz, fmt) {
      var Y = d.getFullYear(), M = pad(d.getMonth() + 1), D = pad(d.getDate()), h = pad(d.getHours()), m = pad(d.getMinutes()), s = pad(d.getSeconds());
      return fmt.replace('yyyy', Y).replace('MM', M).replace('dd', D).replace('HH', h).replace('mm', m).replace('ss', s);
    }
  };
  function Folder(path) { this.path = path; }
  Folder.prototype.getFoldersByName = function (n) { return iter(DB.drive.folders[this.path + '/' + n] ? [new Folder(this.path + '/' + n)] : []); };
  Folder.prototype.createFolder = function (n) { DB.drive.folders[this.path + '/' + n] = { files: {} }; persist(); return new Folder(this.path + '/' + n); };
  Folder.prototype.getFilesByName = function (n) {
    var self = this;
    if (this.path === '/' + (SEED && SEED.rtFolder) && SEED.bank) { return iter(n === 'BANK.json' ? [{ getBlob: function () { return { getDataAsString: function () { return JSON.stringify(SEED.bank); } }; } }] : []); }
    var f = DB.drive.folders[this.path].files[n]; return iter(f ? [{ getBlob: function () { return { getDataAsString: function () { return f; } }; } }] : []);
  };
  Folder.prototype.createFile = function (blob) {
    var id = 'demo-' + Date.now();
    if (/^image\/jpeg$/.test(blob.type) && this.path.indexOf('Foto') >= 0) { DB.drive.files = DB.drive.files || {}; DB.drive.files[id] = blob.data; persist(); return { getId: function () { return id; }, getUrl: function () { return 'demo://' + id; } }; } var store = G.__demoSnaps = G.__demoSnaps || [];
    store.push({ folder: this.path, name: blob.name, data: blob.data }); if (store.length > 30) store.shift();
    DB.drive.folders[this.path].files[blob.name] = '(foto disimpan lokal di mode demo)'; persist();
    return { getUrl: function () { return 'demo://' + id + '/' + blob.name; } };
  };
  function iter(a) { var i = 0; return { hasNext: function () { return i < a.length; }, next: function () { return a[i++]; } }; }
  G.DriveApp = {
    getFoldersByName: function (n) {
      if (SEED && n === SEED.rtFolder) return iter([new Folder('/' + n)]);
      return iter(DB.drive.folders['/' + n] ? [new Folder('/' + n)] : []);
    },
    createFolder: function (n) { DB.drive.folders['/' + n] = { files: {} }; persist(); return new Folder('/' + n); },
    getFileById: function (id) { var d = (DB.drive.files || {})[id]; if (d === undefined) throw new Error('File tidak ditemukan'); return {
      getBlob: function () { return { getBytes: function () { return { __b64: d }; } }; },
      setTrashed: function () { delete DB.drive.files[id]; persist(); } }; }
  };

  /* ---------- Inisialisasi ---------- */
  G.MockGAS = {
    init: function (seed, opts) {
      SEED = seed; opts = opts || {};
      var saved = null;
      try { saved = !opts.fresh && G.localStorage && JSON.parse(G.localStorage.getItem(STORE_KEY) || 'null'); } catch (e) {}
      if (saved && saved.version === seed.version) { DB = saved; }
      else {
        DB = { version: seed.version, sheets: {}, props: {}, drive: { folders: {} }, mail: [] };
        Object.keys(seed.sheets).forEach(function (n) { DB.sheets[n] = seed.sheets[n].map(function (r) { return r.map(cell); }); });
        persist();
      }
    },
    reset: function () { try { G.localStorage.removeItem(STORE_KEY); } catch (e) {} cache = {}; },
    db: function () { return DB; }
  };
})(typeof window !== 'undefined' ? window : globalThis);
