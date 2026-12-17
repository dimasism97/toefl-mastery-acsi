/* =========================================================================
   ACSI AI Proctor — pengawas ujian yang berjalan 100% di perangkat siswa.
   Model (Human / TensorFlow.js, MIT) dimuat dari folder ai/models; tidak ada
   video yang dikirim ke server. Yang dikirim hanya: jenis pelanggaran + foto
   kecil saat pelanggaran (lewat aplikasi, bukan modul ini).

   Yang dipantau (bisa diatur dari sheet Pengaturan):
     • tanpa wajah   — wajah tidak terlihat (keluar frame / kamera ditutup)
     • banyak wajah  — ada orang lain di depan kamera
     • menoleh       — kepala/mata menghadap ke samping terus-menerus
     • objek         — HP, buku, atau laptop lain terlihat di kamera
     • gelap         — kamera tertutup / ruangan terlalu gelap
   Setiap kondisi punya "peringatan dini" (siswa diberi hitung mundur untuk
   memperbaiki posisi) sebelum dihitung sebagai pelanggaran.
   ========================================================================= */
(function (G) {
  'use strict';
  var human = null, loading = null;

  function cfgHuman(base) {
    return {
      modelBasePath: base, backend: 'webgl', debug: false, async: true, warmup: 'none', cacheSensitivity: 0,
      face: { enabled: true, detector: { rotation: false, maxDetected: 4, minConfidence: 0.5, return: false },
        mesh: { enabled: true }, iris: { enabled: true }, emotion: { enabled: false }, description: { enabled: false },
        antispoof: { enabled: false }, liveness: { enabled: false }, attention: { enabled: false } },
      body: { enabled: false }, hand: { enabled: false }, segmentation: { enabled: false }, filter: { enabled: false },
      object: { enabled: true, modelPath: 'centernet.json', minConfidence: 0.3, maxDetected: 6 },
      gesture: { enabled: true }
    };
  }

  function load(base) {
    if (human) return Promise.resolve(human);
    if (loading) return loading;
    loading = (async function () {
      var H = G.Human && (G.Human.Human || G.Human.default || G.Human);
      if (!H) throw new Error('Modul AI belum termuat.');
      var h = new H(cfgHuman(base || 'ai/models/'));
      try { await h.load(); }
      catch (e) { h.config.backend = 'cpu'; await h.load(); }
      human = h; return h;
    })();
    return loading;
  }

  function luma(video) {
    try {
      var c = luma.c || (luma.c = document.createElement('canvas')); c.width = 48; c.height = 36;
      var x = c.getContext('2d', { willReadFrequently: true }); x.drawImage(video, 0, 0, 48, 36);
      var d = x.getImageData(0, 0, 48, 36).data, s = 0;
      for (var i = 0; i < d.length; i += 4) s += 0.299 * d[i] + 0.587 * d[i + 1] + 0.114 * d[i + 2];
      return s / (d.length / 4);
    } catch (e) { return 128; }
  }

  /* Analisis satu hasil deteksi → kondisi saat ini */
  function analyse(r, video, opts) {
    var faces = (r.face || []).filter(function (f) { return (f.score || f.boxScore || 0) >= 0.5; });
    var st = { faces: faces.length, noFace: faces.length === 0, multi: faces.length >= 2, look: false, object: null, dark: false, box: null, yaw: 0 };
    if (faces.length === 1) {
      var f = faces[0], rot = f.rotation || {}, ang = rot.angle || {}, gaze = rot.gaze || {};
      st.yaw = ang.yaw || 0; st.box = f.box;
      var gest = (r.gesture || []).filter(function (g) { return g.face === 0; }).map(function (g) { return g.gesture; });
      var side = gest.some(function (g) { return /facing (left|right)|looking (left|right)/.test(g); });
      var bearing = Math.abs(Math.sin(gaze.bearing || 0)), strength = gaze.strength || 0;
      st.look = Math.abs(st.yaw) > (opts.yawMax || 0.5) || (side && Math.abs(st.yaw) > 0.3) || (strength > 0.7 && bearing > 0.85 && Math.abs(st.yaw) > 0.2);
    }
    var bad = (opts.objects || []).map(function (s) { return s.trim().toLowerCase(); });
    (r.object || []).forEach(function (o) {
      if (bad.indexOf(String(o.label).toLowerCase()) >= 0 && o.score >= (opts.objectMin || 0.5) && (!st.object || o.score > st.object.score)) st.object = { label: o.label, score: o.score };
    });
    st.dark = luma(video) < 20;
    return st;
  }

  var LABEL = {
    tanpa_wajah: 'Wajah tidak terlihat di kamera',
    banyak_wajah: 'Terdeteksi lebih dari satu orang',
    menoleh: 'Pandangan sering ke samping',
    objek: 'Terdeteksi benda terlarang',
    gelap: 'Kamera tertutup / terlalu gelap'
  };
  var OBJ = { 'cell phone': 'HP', book: 'buku', laptop: 'laptop lain', 'tv': 'layar lain', remote: 'remote/HP' };

  /* Monitor: memanggil onWarn (peringatan dini), onViolation (pelanggaran), onStatus (tiap deteksi) */
  function Monitor(video, opts) {
    this.video = video; this.o = opts || {}; this.on = false; this.tick = 0;
    this.since = {}; this.fired = {}; this.objHits = 0; this.slow = 0;
    this.limits = { tanpa_wajah: (this.o.noFaceSec || 5) * 1000, banyak_wajah: (this.o.multiSec || 3) * 1000,
      menoleh: (this.o.lookSec || 6) * 1000, objek: 1500, gelap: 3000 };
  }
  Monitor.prototype.start = function () { if (this.on) return; this.on = true; this.loop(); };
  Monitor.prototype.stop = function () { this.on = false; clearTimeout(this.t); };
  Monitor.prototype.loop = async function () {
    if (!this.on) return;
    var t0 = performance.now(), self = this, v = this.video, st = null;
    try {
      if (v && v.readyState >= 2 && v.videoWidth) {
        var withObj = (this.tick % (this.slow > 1 ? 8 : 4) === 0) && this.slow < 3;
        var r = await human.detect(v, { object: { enabled: withObj } });
        st = analyse(r, v, this.o); st.objChecked = withObj; this.tick++;
        if (withObj) this.objHits = st.object ? this.objHits + 1 : 0;
        this.evaluate(st);
      }
    } catch (e) { /* detik berikutnya dicoba lagi */ }
    var dt = performance.now() - t0;
    this.slow = dt > 2500 ? this.slow + 1 : Math.max(0, this.slow - 1);
    if (st && this.o.onStatus) this.o.onStatus(st, dt);
    this.t = setTimeout(function () { self.loop(); }, Math.max(350, Math.min(2500, 900 - dt)));
  };
  Monitor.prototype.evaluate = function (st) {
    var now = Date.now(), self = this;
    var active = {
      tanpa_wajah: st.noFace && !st.dark,
      banyak_wajah: st.multi,
      menoleh: !st.noFace && !st.multi && st.look,
      objek: st.objChecked ? this.objHits >= 2 && !!st.object : !!this.since.objek && !!st.object,
      gelap: st.dark
    };
    Object.keys(active).forEach(function (k) {
      if (!active[k]) { delete self.since[k]; delete self.fired[k]; if (self.o.onClear) self.o.onClear(k); return; }
      if (!self.since[k]) self.since[k] = now;
      var el = now - self.since[k], lim = self.limits[k];
      var cool = self.fired[k] ? lim + 8000 : lim;              // setelah pelanggaran, kondisi harus berlanjut lebih lama untuk dihitung lagi
      var startWarn = self.fired[k] ? lim : lim * 0.35;
      if (el >= startWarn && el < cool && self.o.onWarn) self.o.onWarn(k, Math.ceil((cool - el) / 1000), self.text(k, st));
      if (el >= cool) {
        self.fired[k] = (self.fired[k] || 0) + 1; self.since[k] = now - lim;  // mulai jendela cooldown
        if (self.o.onViolation) self.o.onViolation(k, self.text(k, st));
      }
    });
  };
  Monitor.prototype.text = function (k, st) {
    if (k === 'objek' && st.object) return 'Terdeteksi ' + (OBJ[st.object.label] || st.object.label) + ' di kamera';
    return LABEL[k];
  };

  /* Kalibrasi: butuh tepat satu wajah, menghadap layar, cahaya cukup */
  async function calibrate(video) {
    var r = await human.detect(video, { object: { enabled: false } });
    var st = analyse(r, video, { objects: [] });
    return { ok: st.faces === 1 && !st.look && !st.dark, st: st };
  }

  G.ACSIProctor = { load: load, Monitor: Monitor, calibrate: calibrate, label: LABEL,
    backend: function () { try { return human && human.tf.getBackend(); } catch (e) { return ''; } } };
})(window);
