/**
 * ACSI TOEFL ITP — Backend Aplikasi Siswa
 * Google Apps Script yang terikat (bound) ke Google Sheet database.
 *
 * Cara pasang singkat (lengkapnya di PANDUAN SETUP):
 *  1. Buka Google Sheet database → Extensions → Apps Script → tempel file ini.
 *  2. Jalankan fungsi setup() sekali (izinkan akses Sheet, Drive, Gmail).
 *  3. Deploy → New deployment → Web app → Execute as: Me, Who has access: Anyone.
 *  4. Salin URL web app ke config.js aplikasi (API_URL).
 *
 * Semua jawaban dinilai DI SINI. Kunci jawaban tidak pernah dikirim ke browser
 * sebelum tes dikumpulkan, dan kunci real test tidak pernah dikirim sama sekali.
 */

var SH = { SISWA:'Siswa', SET:'Pengaturan', MATERI:'Materi', KUNCI:'Kunci', HASIL:'Hasil',
           SESI:'Sesi', OTP:'OTP', PROKTOR:'Proktor', PROGRES:'Progres' };

var CONV = {"50":[68,null,67],"49":[67,null,66],"48":[66,null,65],"47":[65,null,63],"46":[63,null,61],"45":[62,null,60],"44":[61,null,59],"43":[60,null,58],"42":[59,null,57],"41":[58,null,56],"40":[57,68,55],"39":[57,67,54],"38":[56,65,54],"37":[55,63,53],"36":[54,61,52],"35":[54,60,52],"34":[53,58,51],"33":[52,57,50],"32":[52,56,49],"31":[51,55,48],"30":[51,54,48],"29":[50,53,47],"28":[49,52,46],"27":[49,51,46],"26":[48,50,45],"25":[48,49,44],"24":[47,48,43],"23":[47,47,43],"22":[46,46,42],"21":[45,45,41],"20":[45,44,40],"19":[44,43,39],"18":[43,42,38],"17":[42,41,37],"16":[41,40,36],"15":[41,40,35],"14":[39,38,34],"13":[38,37,32],"12":[37,36,31],"11":[35,35,30],"10":[33,33,29],"9":[32,31,28],"8":[32,29,28],"7":[31,27,27],"6":[30,26,26],"5":[29,25,25],"4":[28,23,24],"3":[27,22,23],"2":[26,21,23],"1":[25,20,22],"0":[24,20,21]};   // tabel konversi skor mentah → skor skala (Listening, Structure, Reading)

/* ===================== ROUTER ===================== */
function doGet(e) {
  if (e && e.parameter && e.parameter.action === 'verify') return out_(verify_(e.parameter));
  return out_({ ok: true, app: 'TOEFL Mastery API', time: new Date().toISOString() });
}

function doPost(e) {
  var req = {};
  try { req = JSON.parse(e.postData.contents || '{}'); } catch (err) { return out_({ ok:false, error:'Format permintaan tidak valid.' }); }
  var publicActions = { ping:1, requestOtp:1, verifyOtp:1, verify:1 };
  try {
    var fn = API[req.action];
    if (!fn) return out_({ ok:false, error:'Aksi tidak dikenal: ' + req.action });
    var user = null;
    if (!publicActions[req.action]) {
      user = auth_(req.token);
      if (!user) return out_({ ok:false, error:'Sesi berakhir. Silakan login lagi.', code:'AUTH' });
    }
    return out_(fn(req, user));
  } catch (err) {
    console.error(err && err.stack || err);
    return out_({ ok:false, error: String(err && err.message || err) });
  }
}

function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

var API = {
  ping: function () { return { ok:true }; },
  requestOtp: requestOtp_,
  verifyOtp: verifyOtp_,
  verify: verify_,
  me: me_,
  logout: logout_,
  saveProgress: saveProgress_,
  logQuiz: logQuiz_,
  submitTryout: submitTryout_,
  startReal: startReal_,
  snap: snap_,
  violation: violation_,
  submitReal: submitReal_,
  results: results_,
  certificate: certificate_,
  updateProfile: updateProfile_,
  photo: photo_,
  ebooks: ebooks_,
  ebookFile: ebookFile_
};

/* ===================== UTIL SHEET ===================== */
function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function sheet_(name) { var s = ss_().getSheetByName(name); if (!s) throw new Error('Sheet "' + name + '" tidak ditemukan. Jalankan setup().'); return s; }
function rows_(name) {
  var s = sheet_(name), v = s.getDataRange().getValues(), h = v.shift();
  return v.map(function (r, i) { var o = { _row: i + 2 }; h.forEach(function (k, j) { o[k] = r[j]; }); return o; });
}
function headers_(name) { return sheet_(name).getRange(1, 1, 1, sheet_(name).getLastColumn()).getValues()[0]; }
function append_(name, obj) {
  var h = headers_(name); sheet_(name).appendRow(h.map(function (k) { return obj[k] === undefined ? '' : obj[k]; }));
}
function update_(name, rowNum, obj) {
  var h = headers_(name), s = sheet_(name);
  Object.keys(obj).forEach(function (k) { var c = h.indexOf(k); if (c >= 0) s.getRange(rowNum, c + 1).setValue(obj[k]); });
}
function setting_(key, def) {
  var c = CacheService.getScriptCache(), hit = c.get('set_' + key);
  if (hit !== null) return hit;
  var r = rows_(SH.SET).filter(function (x) { return String(x.kunci).trim() === key; })[0];
  var v = r ? String(r.nilai).trim() : (def === undefined ? '' : String(def));
  if (v === '' && def !== undefined) v = String(def);
  c.put('set_' + key, v, 300);
  return v;
}
function norm_(email) { return String(email || '').trim().toLowerCase(); }
function now_() { return new Date(); }
function fmtDate_(d) { return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss'); }
function toStr_(v) { return v instanceof Date ? fmtDate_(v) : String(v === undefined || v === null ? '' : v); }
function uid_() { return Utilities.getUuid().replace(/-/g, ''); }
function hash_(s) { return 'h_' + Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s)).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, ''); }
function lock_(fn) { var l = LockService.getScriptLock(); l.waitLock(25000); try { return fn(); } finally { l.releaseLock(); } }

/* ===================== SISWA & AUTH ===================== */
function student_(email) {
  email = norm_(email);
  var r = rows_(SH.SISWA).filter(function (x) { return norm_(x.email) === email; })[0];
  if (!r) return null;
  return r;
}
function studentProblem_(st) {
  if (!st) return 'Email belum terdaftar. Hubungi admin ACSI untuk aktivasi akun.';
  if (String(st.status).toLowerCase() !== 'aktif') return 'Akun Anda belum aktif atau sudah dinonaktifkan. Hubungi admin.';
  if (st.berlaku_sampai && new Date(st.berlaku_sampai) < now_()) return 'Masa aktif akun Anda sudah habis. Hubungi admin untuk perpanjangan.';
  return '';
}
function access_(st) {
  var a = String(st.akses || 'ecourse,quiz,tryout,realtest').toLowerCase().split(/[,;\s]+/).filter(String);
  var m = {}; a.forEach(function (k) { m[k] = true; });
  if (ebookOwned_(st).length) m.ebook = true;
  return m;
}

/* ===================== E-BOOK TOEFL ITP SERIES =====================
   Kolom "ebook" di sheet Siswa: kosong = tidak punya; "semua" = 10 e-book; atau daftar nomor, mis. "1,3,7".
   Menulis "ebook" di kolom akses juga memberi akses ke semua e-book.
   File PDF disimpan di folder Drive EBOOK_FOLDER (default "ACSI_Ebook"), nama file diawali "ACSI-01", "ACSI-02", dst. */
var EBOOK_ALL = ['01','02','03','04','05','06','07','08','09','10'];
function ebookOwned_(st) {
  var v = String(st.ebook || '').toLowerCase().trim(), akses = String(st.akses || '').toLowerCase();
  if (!v && /(^|[,;\s])ebook([,;\s]|$)/.test(akses)) v = 'semua';
  if (!v || v === '-' || v === 'tidak') return [];
  if (/semua|all|paket|lengkap/.test(v)) return EBOOK_ALL.slice();
  var out = [];
  v.split(/[,;\s]+/).forEach(function (x) { var n = Number(x); if (n >= 1 && n <= 10) { var k = String(n).padStart(2, '0'); if (out.indexOf(k) < 0) out.push(k); } });
  return out;
}
function ebookFolder_() {
  var name = setting_('EBOOK_FOLDER', 'ACSI_Ebook');
  var it = DriveApp.getFoldersByName(name); if (!it.hasNext()) throw new Error('Folder e-book "' + name + '" tidak ditemukan di Drive. Hubungi admin.');
  return it.next();
}
function ebooks_(req, st) {
  return { ok:true, owned: ebookOwned_(st), beli: setting_('EBOOK_BUY_URL', '') };
}
function ebookFile_(req, st) {
  var no = String(Number(req.no) || '').padStart(2, '0');
  if (ebookOwned_(st).indexOf(no) < 0) return { ok:false, error:'Anda belum memiliki akses ke e-book #' + no + '.' };
  var files = ebookFolder_().getFiles(), f = null;
  while (files.hasNext()) { var x = files.next(); if (x.getName().indexOf('ACSI-' + no) === 0 && /\.pdf$/i.test(x.getName())) { f = x; break; } }
  if (!f) return { ok:false, error:'File e-book #' + no + ' belum diunggah admin.' };
  return { ok:true, no: no, nama: f.getName(), data: Utilities.base64Encode(f.getBlob().getBytes()) };
}

function requestOtp_(req) {
  var email = norm_(req.email), st = student_(email), p = studentProblem_(st);
  if (p) return { ok:false, error:p };
  if (setting_('LOGIN_MODE', 'otp') === 'email') return issueSession_(st);
  return lock_(function () {
    var hourAgo = new Date(Date.now() - 3600 * 1000);
    var recent = rows_(SH.OTP).filter(function (o) { return norm_(o.email) === email && new Date(o.dibuat) > hourAgo; });
    if (recent.length >= 5) return { ok:false, error:'Terlalu banyak permintaan kode. Coba lagi dalam 1 jam.' };
    var code = String(Math.floor(100000 + Math.random() * 900000));
    var minutes = Number(setting_('OTP_MINUTES', 10));
    append_(SH.OTP, { email: email, kode_hash: hash_(email + ':' + code), dibuat: fmtDate_(now_()),
      kedaluwarsa: fmtDate_(new Date(Date.now() + minutes * 60000)), dipakai: '' });
    var brand = setting_('BRAND', 'ACSI · Academic School of Indonesia');
    MailApp.sendEmail({
      to: email,
      subject: 'Kode masuk ' + code + ' — ' + brand,
      name: setting_('MAIL_SENDER_NAME', 'ACSI TOEFL'),
      htmlBody: '<div style="font-family:Arial,sans-serif;max-width:480px">' +
        '<p>Halo ' + (st.nama || '') + ',</p><p>Kode masuk aplikasi TOEFL ITP Anda:</p>' +
        '<p style="font-size:32px;letter-spacing:8px;font-weight:bold;color:#1A1E63">' + code + '</p>' +
        '<p>Kode berlaku ' + minutes + ' menit. Jangan bagikan kode ini kepada siapa pun.</p>' +
        '<p style="color:#888;font-size:12px">' + brand + '</p></div>'
    });
    return { ok:true, mode:'otp', minutes: minutes };
  });
}

function verifyOtp_(req) {
  var email = norm_(req.email), code = String(req.code || '').trim(), st = student_(email), p = studentProblem_(st);
  if (p) return { ok:false, error:p };
  return lock_(function () {
    var h = hash_(email + ':' + code);
    var o = rows_(SH.OTP).filter(function (x) { return norm_(x.email) === email && x.kode_hash === h && !x.dipakai; })
      .filter(function (x) { return new Date(x.kedaluwarsa) > now_(); })[0];
    if (!o) return { ok:false, error:'Kode salah atau sudah kedaluwarsa.' };
    update_(SH.OTP, o._row, { dipakai: fmtDate_(now_()) });
    return issueSession_(st);
  });
}

function issueSession_(st) {
  var token = uid_() + uid_();
  var days = Number(setting_('SESSION_DAYS', 14));
  append_(SH.SESI, { token_hash: hash_(token), email: norm_(st.email), dibuat: fmtDate_(now_()),
    kedaluwarsa: fmtDate_(new Date(Date.now() + days * 86400000)), aktif: 'ya' });
  return { ok:true, token: token };
}

function auth_(token) {
  if (!token) return null;
  var c = CacheService.getScriptCache(), key = 'ses_' + hash_(token).slice(0, 40), email = c.get(key);
  if (!email) {
    var h = hash_(token);
    var s = rows_(SH.SESI).filter(function (x) { return x.token_hash === h && x.aktif === 'ya' && new Date(x.kedaluwarsa) > now_(); })[0];
    if (!s) return null;
    email = norm_(s.email); c.put(key, email, 600);
  }
  var st = student_(email);
  if (studentProblem_(st)) return null;
  return st;
}

function logout_(req) {
  lock_(function () {
    var h = hash_(req.token);
    rows_(SH.SESI).filter(function (x) { return x.token_hash === h; }).forEach(function (x) { update_(SH.SESI, x._row, { aktif:'tidak' }); });
  });
  CacheService.getScriptCache().remove('ses_' + hash_(req.token).slice(0, 40));
  return { ok:true };
}

/* ===================== PROFIL & MATERI ===================== */
function me_(req, st) {
  var email = norm_(st.email), acc = access_(st);
  var materi = rows_(SH.MATERI).filter(function (m) { return String(m.aktif || 'ya').toLowerCase() !== 'tidak'; })
    .map(function (m) { return { pertemuan: Number(m.pertemuan), kode: m.kode, judul: m.judul, video_url: m.video_url, ebook_url: m.ebook_url }; });
  var prog = rows_(SH.PROGRES).filter(function (p) { return norm_(p.email) === email; })
    .map(function (p) { return { pertemuan: Number(p.pertemuan), selesai: p.selesai === 'ya', skor_quiz: p.skor_quiz }; });
  var hasil = rows_(SH.HASIL).filter(function (r) { return norm_(r.email) === email; });
  var realUsed = hasil.filter(function (r) { return r.jenis === 'realtest' && ['dibatalkan admin', 'dihentikan'].indexOf(r.status) < 0; }).length;
  var quota = Number(st.kuota_real_test === '' ? setting_('DEFAULT_REALTEST_QUOTA', 1) : st.kuota_real_test);
  return { ok:true,
    profil: profile_(st, hasil, acc),
    realtest: { kuota: quota, terpakai: realUsed, sisa: Math.max(0, quota - realUsed), berjalan: hasil.filter(function (r) { return r.jenis === 'realtest' && r.status === 'berjalan'; }).map(function (r) { return r.id; })[0] || '' },
    pengaturan: { listening_menit: Number(setting_('RT_LISTENING_MIN', 35)), structure_menit: Number(setting_('RT_STRUCTURE_MIN', 25)), reading_menit: Number(setting_('RT_READING_MIN', 55)),
      snapshot_detik: Number(setting_('SNAPSHOT_SECONDS', 60)), maks_pelanggaran: Number(setting_('REALTEST_MAX_VIOLATIONS', 3)), stop_at: Number(setting_('REALTEST_STOP_AT', 6)), wa_admin: setting_('WA_ADMIN', ''),
      ai: { aktif: setting_('AI_PROCTOR', 'TRUE').toUpperCase() === 'TRUE', tanpa_wajah: Number(setting_('AI_NO_FACE_SEC', 5)), banyak_wajah: Number(setting_('AI_MULTI_FACE_SEC', 3)), menoleh: Number(setting_('AI_LOOK_AWAY_SEC', 6)), objek: setting_('AI_OBJECTS', 'cell phone,book,laptop'), objek_min: Number(setting_('AI_OBJECT_MIN', 0.5)) },
      sertifikat_tryout: setting_('CERT_FROM_TRYOUT', 'FALSE').toUpperCase() === 'TRUE' },
    materi: materi, progres: prog, hasil: hasil.map(resultSummary_) };
}

/* ===================== PROFIL ===================== */
var PROFILE_FIELDS = ['nama_panggilan','no_hp','jenis_kelamin','tempat_lahir','tanggal_lahir','instansi','kota','target_skor'];
function dateOnly_(v) { if (!v) return ''; if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd'); return String(v).slice(0, 10); }
function nameLocked_(hasil) { return hasil.some(function (r) { return r.jenis === 'realtest' && (r.no_sertifikat || r.status === 'valid'); }); }
function profile_(st, hasil, acc) {
  var p = { email: norm_(st.email), nama: st.nama, paket: st.paket, akses: Object.keys(acc || access_(st)),
    berlaku_sampai: st.berlaku_sampai ? fmtDate_(new Date(st.berlaku_sampai)).slice(0, 10) : '' };
  PROFILE_FIELDS.forEach(function (k) { p[k] = st[k] === undefined || st[k] === null ? '' : String(st[k]); });
  p.tanggal_lahir = dateOnly_(st.tanggal_lahir);
  p.foto = st.foto_id ? String(st.foto_id) : '';
  p.foto_sertifikat = String(st.foto_sertifikat || '').toLowerCase() === 'ya';
  p.nama_terkunci = nameLocked_(hasil || []);
  p.diperbarui = st.profil_diperbarui ? toStr_(st.profil_diperbarui) : '';
  return p;
}
function photoFolder_() {
  var name = setting_('PHOTO_FOLDER', 'ACSI_Foto_Siswa');
  var it = DriveApp.getFoldersByName(name); return it.hasNext() ? it.next() : DriveApp.createFolder(name);
}
function photoData_(id) {
  if (!id) return '';
  var c = CacheService.getScriptCache(), k = 'foto_' + id, got = c.get(k); if (got) return got;
  var b = DriveApp.getFileById(id).getBlob();
  var d = 'data:image/jpeg;base64,' + Utilities.base64Encode(b.getBytes());
  if (d.length < 95000) c.put(k, d, 21600);
  return d;
}
function clean_(v, max) { return String(v === undefined || v === null ? '' : v).replace(/[<>]/g, '').replace(/\s+/g, ' ').trim().slice(0, max || 80); }

function updateProfile_(req, st) {
  var email = norm_(st.email), d = req.data || {};
  var hasil = rows_(SH.HASIL).filter(function (r) { return norm_(r.email) === email; });
  var upd = {};
  if (d.nama !== undefined) {
    var nm = clean_(d.nama, 60);
    if (nm !== String(st.nama)) {
      if (nameLocked_(hasil)) return { ok:false, error:'Nama sudah tercetak di sertifikat sehingga terkunci. Hubungi admin bila ada salah ketik.' };
      if (nm.length < 3) return { ok:false, error:'Nama lengkap minimal 3 huruf.' };
      upd.nama = nm;
    }
  }
  if (d.nama_panggilan !== undefined) upd.nama_panggilan = clean_(d.nama_panggilan, 20);
  if (d.no_hp !== undefined) { var hp = String(d.no_hp).replace(/\D/g, ''); if (hp.indexOf('0') === 0) hp = '62' + hp.slice(1); if (hp && (hp.length < 9 || hp.length > 15)) return { ok:false, error:'Nomor HP tidak valid.' }; upd.no_hp = hp; }
  if (d.jenis_kelamin !== undefined) { if (['', 'Laki-laki', 'Perempuan'].indexOf(d.jenis_kelamin) < 0) return { ok:false, error:'Jenis kelamin tidak valid.' }; upd.jenis_kelamin = d.jenis_kelamin; }
  if (d.tempat_lahir !== undefined) upd.tempat_lahir = clean_(d.tempat_lahir, 40);
  if (d.tanggal_lahir !== undefined) { var tl = String(d.tanggal_lahir).trim(); if (tl && !/^\d{4}-\d{2}-\d{2}$/.test(tl)) return { ok:false, error:'Format tanggal lahir tidak valid.' }; upd.tanggal_lahir = tl; }
  if (d.instansi !== undefined) upd.instansi = clean_(d.instansi, 80);
  if (d.kota !== undefined) upd.kota = clean_(d.kota, 40);
  if (d.target_skor !== undefined) { var ts = String(d.target_skor).trim(); if (ts && (!(Number(ts) >= 310 && Number(ts) <= 677))) return { ok:false, error:'Target skor harus antara 310 dan 677.' }; upd.target_skor = ts; }
  if (d.foto_sertifikat !== undefined) upd.foto_sertifikat = d.foto_sertifikat ? 'ya' : 'tidak';
  if (req.foto || req.hapus_foto) {
    if (st.foto_id) { try { DriveApp.getFileById(String(st.foto_id)).setTrashed(true); } catch (e) {} CacheService.getScriptCache().remove('foto_' + st.foto_id); }
    upd.foto_id = '';
    if (req.foto) {
      var b64 = String(req.foto).replace(/^data:image\/\w+;base64,/, '');
      if (b64.length > 200000) return { ok:false, error:'Foto terlalu besar.' };
      var f = photoFolder_().createFile(Utilities.newBlob(Utilities.base64Decode(b64), 'image/jpeg', email.replace(/[^a-z0-9]+/g, '_') + '_' + Date.now() + '.jpg'));
      upd.foto_id = f.getId();
    }
  }
  upd.profil_diperbarui = fmtDate_(now_());
  lock_(function () { var row = student_(email); update_(SH.SISWA, row._row, upd); });
  var fresh = student_(email);
  return { ok:true, profil: profile_(fresh, hasil, access_(fresh)) };
}
function photo_(req, st) {
  var id = String(req.foto || st.foto_id || '');
  if (!id || id !== String(st.foto_id)) return { ok:false, error:'Foto tidak ditemukan.' };
  return { ok:true, foto: photoData_(id) };
}

function saveProgress_(req, st) {
  var email = norm_(st.email), n = Number(req.pertemuan);
  return lock_(function () {
    var r = rows_(SH.PROGRES).filter(function (p) { return norm_(p.email) === email && Number(p.pertemuan) === n; })[0];
    var o = { email: email, pertemuan: n, selesai: req.selesai ? 'ya' : 'tidak', skor_quiz: req.skor_quiz === undefined ? '' : req.skor_quiz, diperbarui: fmtDate_(now_()) };
    if (r) update_(SH.PROGRES, r._row, o); else append_(SH.PROGRES, o);
    return { ok:true };
  });
}

function logQuiz_(req, st) {
  lock_(function () {
    append_(SH.HASIL, { id: 'MQ' + uid_().slice(0, 10), email: norm_(st.email), nama: st.nama, jenis: 'mini quiz', paket: String(req.label || ''),
      mulai: fmtDate_(now_()), selesai: fmtDate_(now_()), total: Number(req.benar || 0) + '/' + Number(req.jumlah || 0), status: 'selesai' });
  });
  return { ok:true };
}

/* ===================== PENILAIAN ===================== */
/** Semua kunci (53 paket) sekaligus, di-cache 6 jam: { '01': {jenis, kunci, kategori}, ... } */
function allKeys_() {
  var c = CacheService.getScriptCache(), hit = c.get('keys_all');
  if (hit) return JSON.parse(hit);
  var m = {};
  rows_(SH.KUNCI).forEach(function (r) { m[String(r.paket).padStart(2, '0')] = { jenis: r.jenis, kunci: String(r.kunci), kategori: String(r.kategori || '') }; });
  try { c.put('keys_all', JSON.stringify(m), 21600); } catch (e) {}
  return m;
}
function notes_(pk) {
  var r = rows_(SH.KUNCI).filter(function (x) { return String(x.paket).padStart(2, '0') === pk; })[0];
  try { return JSON.parse(String(r && r.catatan || '[]')); } catch (e) { return []; }
}
/** refs: 140 elemen "pk:n" (n = nomor soal asli 1–140). Untuk try out biasa refs = paket yang sama berurutan. */
function grade_(refs, answers) {
  var K = allKeys_(), ans = String(answers || ''), raw = [0, 0, 0], per = {}, detail = [], key = '';
  for (var i = 0; i < 140; i++) {
    var p = refs[i].split(':'), k = K[p[0]], n = Number(p[1]);
    if (!k) throw new Error('Kunci paket ' + p[0] + ' tidak ditemukan.');
    var kk = k.kunci.charAt(n - 1), c = k.kategori.split(',')[n - 1] || '-', sec = i < 50 ? 0 : (i < 90 ? 1 : 2), ok = (ans.charAt(i) || '-') === kk;
    key += kk; if (ok) raw[sec]++;
    per[c] = per[c] || [0, 0]; per[c][1]++; if (ok) per[c][0]++;
    detail.push(ok ? 1 : 0);
  }
  var conv = [CONV[String(raw[0])][0], CONV[String(raw[1])][1], CONV[String(raw[2])][2]];
  var total = Math.round((conv[0] + conv[1] + conv[2]) * 10 / 3);
  return { raw: raw, skala: conv, total: total, cefr: cefr_(total), kategori: per, benar: detail, kunci: key };
}
function seqRefs_(pk) { var r = []; for (var i = 1; i <= 140; i++) r.push(pk + ':' + i); return r; }
function cefr_(t) { return t >= 627 ? 'C1' : t >= 543 ? 'B2' : t >= 460 ? 'B1' : t >= 337 ? 'A2' : 'A1'; }

function resultSummary_(r) {
  return { id: r.id, jenis: r.jenis, paket: String(r.paket).replace(/^P(?=\d)/, ''), mulai: toStr_(r.mulai), selesai: toStr_(r.selesai),
    listening: r.listening, structure: r.structure, reading: r.reading, total: r.total, cefr: r.cefr, status: r.status,
    pelanggaran: r.pelanggaran, no_sertifikat: r.no_sertifikat };
}

function submitTryout_(req, st) {
  var acc = access_(st); if (!acc.tryout) return { ok:false, error:'Paket Anda tidak termasuk try out.' };
  var pk = String(req.paket).padStart(2, '0'), K = allKeys_();
  if (!K[pk] || K[pk].jenis !== 'tryout') return { ok:false, error:'Paket ini bukan paket try out.' };
  var g = grade_(seqRefs_(pk), req.jawaban), id = 'TO' + uid_().slice(0, 10);
  var cert = setting_('CERT_FROM_TRYOUT', 'FALSE').toUpperCase() === 'TRUE';
  lock_(function () {
    append_(SH.HASIL, { id: id, email: norm_(st.email), nama: st.nama, jenis: 'tryout', paket: 'P' + pk,
      mulai: req.mulai || '', selesai: fmtDate_(now_()), durasi_menit: Math.round(Number(req.durasi || 0) / 60),
      jawaban: 'J:' + String(req.jawaban || ''), listening: g.skala[0], structure: g.skala[1], reading: g.skala[2],
      benar_l: g.raw[0], benar_s: g.raw[1], benar_r: g.raw[2], total: g.total, cefr: g.cefr, status: 'selesai',
      no_sertifikat: cert ? nextCertNo_() : '' });
  });
  return { ok:true, id: id, raw: g.raw, skala: g.skala, total: g.total, cefr: g.cefr, kategori: g.kategori,
    kunci: g.kunci, catatan: notes_(pk), benar: g.benar };
}

/* ===================== REAL TEST: BANK SOAL ACAK ===================== */
/** BANK.json (di folder Drive REALTEST_DATA_FOLDER) berisi isi 53 paket TANPA kunci (real test memakai 34–53). Di-cache per paket. */
function bank_(pks) {
  var c = CacheService.getScriptCache(), keys = pks.map(function (p) { return 'bank_' + p; }), got = c.getAll(keys), out = {}, miss = [];
  pks.forEach(function (p) { if (got['bank_' + p]) out[p] = JSON.parse(got['bank_' + p]); else miss.push(p); });
  if (miss.length) {
    var name = setting_('REALTEST_DATA_FOLDER', 'ACSI_RealTest_Data');
    var it = DriveApp.getFoldersByName(name); if (!it.hasNext()) throw new Error('Folder bank soal "' + name + '" tidak ditemukan di Drive.');
    var f = it.next().getFilesByName('BANK.json'); if (!f.hasNext()) throw new Error('File BANK.json tidak ditemukan di folder ' + name + '.');
    var all = JSON.parse(f.next().getBlob().getDataAsString('UTF-8')), put = {};
    Object.keys(all).forEach(function (p) { var t = JSON.stringify(all[p]); if (t.length < 95000) put['bank_' + p] = t; });
    try { c.putAll(put, 21600); } catch (e) {}
    miss.forEach(function (p) { if (!all[p]) throw new Error('Paket ' + p + ' tidak ada di BANK.json'); out[p] = all[p]; });
  }
  return out;
}
function pool_() {
  var out = [];
  setting_('REALTEST_POOL', '34-53,84-103').split(/[,\s]+/).filter(String).forEach(function (x) {
    var m = x.match(/^(\d+)-(\d+)$/);
    if (m) for (var i = Number(m[1]); i <= Number(m[2]); i++) out.push(String(i).padStart(2, '0'));
    else out.push(String(Number(x)).padStart(2, '0'));
  });
  var K = allKeys_();   // hanya paket yang kuncinya ada di sheet Kunci (salah ketik di pengaturan tidak membuat tes gagal)
  out = out.filter(function (p, i) { return out.indexOf(p) === i && K[p]; });
  if (!out.length) throw new Error('REALTEST_POOL tidak berisi paket yang valid. Periksa sheet Pengaturan.');
  return out;
}
function pick_(a) { return a[Math.floor(Math.random() * a.length)]; }
function shuffle_(a) { a = a.slice(); for (var i = a.length - 1; i > 0; i--) { var j = Math.floor(Math.random() * (i + 1)), t = a[i]; a[i] = a[j]; a[j] = t; } return a; }
/** Susun 140 soal acak. Listening: slot dipertahankan (audio menyebut nomor soal), diambil dari beberapa paket acak.
    Structure, Written Expression, dan Reading: diambil acak dari seluruh pool. */
function pickRefs_() {
  var pool = pool_(), nL = Math.max(1, Math.min(pool.length, Number(setting_('REALTEST_LISTEN_PKGS', 4))));
  var L = shuffle_(pool).slice(0, nL), refs = [];
  for (var s = 1; s <= 30; s++) refs.push(pick_(L) + ':' + s);                      // Part A
  [31, 35, 39, 43, 47].forEach(function (st) { var p = pick_(L); for (var k = 0; k < 4; k++) refs.push(p + ':' + (st + k)); }); // Part B & C
  function uniq(from, to, count) {
    var cand = []; pool.forEach(function (p) { for (var n = from; n <= to; n++) cand.push(p + ':' + n); });
    return shuffle_(cand).slice(0, count);
  }
  refs = refs.concat(uniq(51, 65, 15), uniq(66, 90, 25));
  var pas = shuffle_(pool.map(function (p) { return [0, 1, 2, 3, 4].map(function (k) { return p + ':' + k; }); }).reduce(function (a, b) { return a.concat(b); }, [])).slice(0, 5);
  pas.forEach(function (pp) { var p = pp.split(':')[0], k = Number(pp.split(':')[1]); for (var q = 0; q < 10; q++) refs.push(p + ':' + (91 + k * 10 + q)); });
  return refs;
}
/** Bangun isi tes (tanpa kunci) dari daftar refs. Dipakai saat mulai & saat melanjutkan. */
function formFromRefs_(refs) {
  var pks = refs.map(function (r) { return r.split(':')[0]; }).filter(function (p, i, a) { return a.indexOf(p) === i; });
  var B = bank_(pks), items = [], groups = [], passages = [], pmap = {};
  refs.forEach(function (ref, i) {
    var p = ref.split(':')[0], n = Number(ref.split(':')[1]), src = B[p], it = JSON.parse(JSON.stringify(src.items[n - 1]));
    it.n = i + 1;
    if (i < 50) {
      it.no = i + 1; it.src = src.audio; it.sg = src.seg[it.audio];
      var g = (src.groups || []).filter(function (x) { return x.start === n; })[0];
      if (g) groups.push({ type: g.type, intro: g.intro, start: n, src: src.audio, sg: src.seg[g.file], file: g.file });
    } else if (i < 90) {
      it.no = i - 49; it.part = i < 65 ? 'Structure' : 'Written Expression';
    } else {
      var pk = p + ':' + it.p;
      if (pmap[pk] === undefined) { pmap[pk] = passages.length; passages.push(src.passages[it.p]); }
      it.p = pmap[pk]; it.no = i - 89; it.part = 'Passage ' + (it.p + 1);
    }
    delete it.audio; delete it.cat;
    items.push(it);
  });
  return { items: items, groups: groups, passages: passages };
}

function startReal_(req, st) {
  var acc = access_(st); if (!acc.realtest) return { ok:false, error:'Paket Anda tidak termasuk real test.' };
  if (!req.persetujuan) return { ok:false, error:'Anda harus menyetujui aturan real test dan penggunaan kamera.' };
  var email = norm_(st.email);
  return lock_(function () {
    var hasil = rows_(SH.HASIL).filter(function (r) { return norm_(r.email) === email && r.jenis === 'realtest'; });
    var running = hasil.filter(function (r) { return r.status === 'berjalan'; })[0];
    var refs, id, mulai;
    if (running) {
      id = running.id; refs = String(running.soal).replace(/^S:/, '').split(','); mulai = toStr_(running.mulai);
      if ((now_() - new Date(running.mulai)) / 60000 > totalMinutes_() + 15) {
        update_(SH.HASIL, running._row, { status: 'kedaluwarsa', selesai: fmtDate_(now_()) });
        return { ok:false, error:'Waktu real test sebelumnya sudah habis dan tidak dikumpulkan. Hubungi admin.' };
      }
    } else {
      var quota = Number(st.kuota_real_test === '' ? setting_('DEFAULT_REALTEST_QUOTA', 1) : st.kuota_real_test);
      var used = hasil.filter(function (r) { return ['dibatalkan admin', 'dihentikan'].indexOf(r.status) < 0; }).length;
      if (used >= quota) return { ok:false, error:'Kuota real test Anda sudah habis (' + used + '/' + quota + ').' };
      var today = Utilities.formatDate(now_(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
      var stopsToday = hasil.filter(function (r) { return r.status === 'dihentikan' && toStr_(r.mulai).slice(0, 10) === today; }).length;
      var maxR = Number(setting_('REALTEST_MAX_RESTART_PER_DAY', 3));
      if (stopsToday >= maxR) return { ok:false, error:'Real test Anda sudah dihentikan ' + stopsToday + 'x hari ini karena pelanggaran. Coba lagi besok atau hubungi admin.' };
      refs = pickRefs_(); id = 'RT' + uid_().slice(0, 10); mulai = fmtDate_(now_());
      append_(SH.HASIL, { id: id, email: email, nama: st.nama, jenis: 'realtest', paket: 'ACAK', mulai: mulai,
        status: 'berjalan', pelanggaran: 0, perangkat: String(req.perangkat || '').slice(0, 200), soal: 'S:' + refs.join(',') });
    }
    return { ok:true, id: id, mulai_server: mulai, data: formFromRefs_(refs), stop_at: Number(setting_('REALTEST_STOP_AT', 6)) };
  });
}
function totalMinutes_() { return Number(setting_('RT_LISTENING_MIN', 35)) + Number(setting_('RT_STRUCTURE_MIN', 25)) + Number(setting_('RT_READING_MIN', 55)); }

function attempt_(st, id) {
  var r = rows_(SH.HASIL).filter(function (x) { return x.id === id && norm_(x.email) === norm_(st.email) && x.jenis === 'realtest'; })[0];
  if (!r) throw new Error('Sesi real test tidak ditemukan.');
  return r;
}

function snapFolder_(id) {
  var name = setting_('SNAPSHOT_FOLDER', 'ACSI_Proktor_Snapshot');
  var it = DriveApp.getFoldersByName(name), root = it.hasNext() ? it.next() : DriveApp.createFolder(name);
  var sub = root.getFoldersByName(id); return sub.hasNext() ? sub.next() : root.createFolder(id);
}

function snap_(req, st) {
  var r = attempt_(st, req.id); if (r.status !== 'berjalan') return { ok:false, error:'Tes sudah selesai.' };
  var b64 = String(req.gambar || '').replace(/^data:image\/\w+;base64,/, '');
  if (!b64 || b64.length > 400000) return { ok:false, error:'Gambar tidak valid.' };
  var f = snapFolder_(req.id).createFile(Utilities.newBlob(Utilities.base64Decode(b64), 'image/jpeg',
    Utilities.formatDate(now_(), Session.getScriptTimeZone(), 'HHmmss') + '_' + String(req.alasan || 'rutin').replace(/\W+/g, '-') + '.jpg'));
  append_(SH.PROKTOR, { id_tes: req.id, email: norm_(st.email), waktu: fmtDate_(now_()), jenis: 'foto', detail: String(req.alasan || 'rutin'), foto: f.getUrl() });
  return { ok:true };
}

function violation_(req, st) {
  var r = attempt_(st, req.id); if (r.status !== 'berjalan') return { ok:true, stop: r.status === 'dihentikan' };
  return lock_(function () {
    var n = Number(r.pelanggaran || 0) + 1, stopAt = Number(setting_('REALTEST_STOP_AT', 6)), stop = n >= stopAt;
    var upd = { pelanggaran: n };
    if (stop) { upd.status = 'dihentikan'; upd.selesai = fmtDate_(now_()); upd.catatan_sistem = 'Dihentikan otomatis: ' + n + ' pelanggaran'; }
    update_(SH.HASIL, r._row, upd);
    append_(SH.PROKTOR, { id_tes: req.id, email: norm_(st.email), waktu: fmtDate_(now_()), jenis: stop ? 'DIHENTIKAN' : 'pelanggaran', detail: String(req.jenis || '') + ' ' + String(req.detail || '').slice(0, 200) });
    return { ok:true, pelanggaran: n, stop_at: stopAt, stop: stop };
  });
}

function submitReal_(req, st) {
  var r = attempt_(st, req.id);
  if (r.status === 'dihentikan') return { ok:false, stop:true, error:'Tes ini sudah dihentikan karena pelanggaran. Ulangi real test dari awal.' };
  if (r.status !== 'berjalan') return { ok:false, error:'Tes ini sudah dikumpulkan.' };
  var g = grade_(String(r.soal).replace(/^S:/, '').split(','), req.jawaban);
  var mins = (now_() - new Date(r.mulai)) / 60000;
  var maxV = Number(setting_('REALTEST_MAX_VIOLATIONS', 3)), viol = Number(r.pelanggaran || 0);
  var flags = [];
  if (viol >= maxV) flags.push(viol + ' pelanggaran');
  if (mins > totalMinutes_() + 10) flags.push('melebihi waktu (' + Math.round(mins) + ' menit)');
  if (req.kamera_mati) flags.push('kamera terputus');
  var needReview = flags.length > 0 || setting_('CERT_REQUIRE_REVIEW', 'FALSE').toUpperCase() === 'TRUE';
  var status = needReview ? 'perlu review' : 'valid';
  return lock_(function () {
    var no = status === 'valid' ? nextCertNo_() : '';
    update_(SH.HASIL, r._row, { selesai: fmtDate_(now_()), durasi_menit: Math.round(mins), jawaban: 'J:' + String(req.jawaban || ''),
      listening: g.skala[0], structure: g.skala[1], reading: g.skala[2], benar_l: g.raw[0], benar_s: g.raw[1], benar_r: g.raw[2],
      total: g.total, cefr: g.cefr, status: status, catatan_sistem: flags.join('; '), no_sertifikat: no });
    var admin = setting_('ADMIN_EMAIL', '');
    if (admin && needReview) {
      try { MailApp.sendEmail(admin, 'Real test perlu review: ' + st.nama, st.nama + ' (' + st.email + ')\nID: ' + r.id + '\nSkor: ' + g.total + '\nCatatan: ' + flags.join('; ') + '\nBuka sheet Hasil untuk mengubah status menjadi "valid" atau "tidak valid".'); } catch (e) {}
    }
    return { ok:true, id: r.id, raw: g.raw, skala: g.skala, total: g.total, cefr: g.cefr, status: status, catatan: flags, no_sertifikat: no,
      kategori: g.kategori };
  });
}

/* ===================== SERTIFIKAT ===================== */
function roman_(m) { return ['I','II','III','IV','V','VI','VII','VIII','IX','X','XI','XII'][m]; }
function nextCertNo_() {
  var p = PropertiesService.getScriptProperties(), n = Number(p.getProperty('CERT_SEQ') || setting_('CERT_START', 0)) + 1;
  p.setProperty('CERT_SEQ', String(n));
  var d = now_();
  return setting_('CERT_PREFIX', 'ACSI/TOEFL') + '/' + ('000' + n).slice(-4) + '/' + roman_(d.getMonth()) + '/' + d.getFullYear();
}

function certificate_(req, st) {
  var r = rows_(SH.HASIL).filter(function (x) { return x.id === req.id && norm_(x.email) === norm_(st.email); })[0];
  if (!r) return { ok:false, error:'Hasil tidak ditemukan.' };
  if (!r.no_sertifikat) {
    // admin dapat mengubah status "perlu review" → "valid"; nomor dibuat saat sertifikat pertama kali diminta
    if (r.status === 'valid' || (r.jenis === 'tryout' && setting_('CERT_FROM_TRYOUT', 'FALSE').toUpperCase() === 'TRUE')) {
      var no = lock_(function () { var n = nextCertNo_(); update_(SH.HASIL, r._row, { no_sertifikat: n }); return n; });
      r.no_sertifikat = no;
    } else return { ok:false, error: r.status === 'perlu review' ? 'Hasil Anda sedang ditinjau admin. Sertifikat terbit setelah dinyatakan valid.' : 'Sertifikat tidak tersedia untuk hasil ini.' };
  }
  return { ok:true, sertifikat: certPayload_(r) };
}
function certPayload_(r) {
  var stu = student_(r.email) || {}, foto = '';
  if (String(stu.foto_sertifikat || '').toLowerCase() === 'ya' && stu.foto_id) { try { foto = photoData_(String(stu.foto_id)); } catch (e) { foto = ''; } }
  return { nama: r.nama, foto: foto, tempat_lahir: stu.tempat_lahir ? String(stu.tempat_lahir) : '', tanggal_lahir: dateOnly_(stu.tanggal_lahir), no: r.no_sertifikat, total: r.total, listening: r.listening, structure: r.structure, reading: r.reading,
    cefr: r.cefr, tanggal: r.selesai ? Utilities.formatDate(r.selesai instanceof Date ? r.selesai : new Date(String(r.selesai).replace(' ','T')), Session.getScriptTimeZone(), 'yyyy-MM-dd') : '',
    jenis: r.jenis, verifikasi: setting_('APP_URL', '') ? setting_('APP_URL', '') + '#verifikasi/' + encodeURIComponent(r.no_sertifikat) : '' };
}

function verify_(req) {
  var no = String(req.no || '').trim(); if (!no) return { ok:false, error:'Nomor sertifikat kosong.' };
  var r = rows_(SH.HASIL).filter(function (x) { return String(x.no_sertifikat).trim() === no; })[0];
  if (!r) return { ok:true, ditemukan: false };
  var valid = r.status === 'valid' || r.jenis === 'tryout';
  var c = certPayload_(r);
  return { ok:true, ditemukan: true, valid: valid, nama: c.nama, foto: c.foto, total: c.total, listening: c.listening, structure: c.structure, reading: c.reading, cefr: c.cefr, tanggal: c.tanggal, jenis: c.jenis, status: r.status };
}

function results_(req, st) {
  return { ok:true, hasil: rows_(SH.HASIL).filter(function (r) { return norm_(r.email) === norm_(st.email); }).map(resultSummary_) };
}

/* ===================== SETUP & PERAWATAN ===================== */
var HEADERS = {
  Siswa: ['email','nama','no_hp','paket','akses','kuota_real_test','berlaku_sampai','status','tanggal_daftar','catatan',
          'nama_panggilan','jenis_kelamin','tempat_lahir','tanggal_lahir','instansi','kota','target_skor','foto_id','foto_sertifikat','profil_diperbarui','ebook'],
  Pengaturan: ['kunci','nilai','keterangan'],
  Materi: ['pertemuan','kode','judul','video_url','ebook_url','aktif'],
  Kunci: ['paket','jenis','kunci','catatan','kategori'],
  Hasil: ['id','email','nama','jenis','paket','mulai','selesai','durasi_menit','listening','structure','reading','benar_l','benar_s','benar_r','total','cefr','status','pelanggaran','catatan_sistem','no_sertifikat','perangkat','jawaban','soal'],
  Sesi: ['token_hash','email','dibuat','kedaluwarsa','aktif'],
  OTP: ['email','kode_hash','dibuat','kedaluwarsa','dipakai'],
  Proktor: ['id_tes','email','waktu','jenis','detail','foto'],
  Progres: ['email','pertemuan','selesai','skor_quiz','diperbarui']
};

/** Jalankan sekali setelah menempel skrip. Aman dijalankan ulang. */
function setup() {
  var ss = ss_();
  Object.keys(HEADERS).forEach(function (name) {
    var s = ss.getSheetByName(name) || ss.insertSheet(name);
    if (s.getLastRow() === 0) { s.appendRow(HEADERS[name]); s.setFrozenRows(1); s.getRange(1, 1, 1, HEADERS[name].length).setFontWeight('bold'); }
    else { // migrasi: tambahkan kolom baru di ujung kanan bila belum ada
      var have = s.getRange(1, 1, 1, s.getLastColumn()).getValues()[0].map(String);
      HEADERS[name].filter(function (h) { return have.indexOf(h) < 0; }).forEach(function (h) { var c = s.getLastColumn() + 1; s.getRange(1, c).setValue(h).setFontWeight('bold'); });
    }
  });
  ['Kunci','Sesi','OTP'].forEach(function (n) { try { ss.getSheetByName(n).hideSheet(); } catch (e) {} });
  var name = setting_('SNAPSHOT_FOLDER', 'ACSI_Proktor_Snapshot');
  if (!DriveApp.getFoldersByName(name).hasNext()) DriveApp.createFolder(name);
  var eb = setting_('EBOOK_FOLDER', 'ACSI_Ebook');
  if (!DriveApp.getFoldersByName(eb).hasNext()) DriveApp.createFolder(eb);
  var ebf = DriveApp.getFoldersByName(eb).next().getFiles(), nPdf = 0; while (ebf.hasNext()) { if (/\.pdf$/i.test(ebf.next().getName())) nPdf++; }
  Logger.log('Folder e-book "' + eb + '": ' + nPdf + ' file PDF.');
  var rt = setting_('REALTEST_DATA_FOLDER', 'ACSI_RealTest_Data');
  var ok = DriveApp.getFoldersByName(rt).hasNext();
  Logger.log('Setup selesai. Folder data real test "' + rt + '": ' + (ok ? 'ditemukan' : 'BELUM ADA — pastikan folder berisi BANK.json ada di Drive akun ini.'));
  MailApp.getRemainingDailyQuota();  // memicu izin Gmail
}

/** Opsional: pasang trigger harian untuk membersihkan OTP & sesi lama. */
function cleanup() {
  lock_(function () {
    [SH.OTP, SH.SESI].forEach(function (n) {
      var s = sheet_(n), v = s.getDataRange().getValues(), h = v[0], ci = h.indexOf('kedaluwarsa');
      for (var i = v.length - 1; i >= 1; i--) if (new Date(v[i][ci]) < new Date(Date.now() - 86400000)) s.deleteRow(i + 1);
    });
  });
}

/** Tes cepat dari editor: ganti email lalu jalankan. */
function testLogin() {
  Logger.log(JSON.stringify(requestOtp_({ email: 'email-siswa@contoh.com' })));
}
