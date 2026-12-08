/* SIMKEU — Sistem Informasi Keuangan Fakultas Teknik Universitas Janabadra · aplikasi web (GitHub Pages) */
(function () {
  'use strict';
  var CFG = window.SIMKEU_CONFIG || {};
  var XLSX_CDN = 'https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js';

  // ============================== STATE ==============================
  var S = { token: null, user: null, info: null, data: null, tahun: String(new Date().getFullYear()), idx: null, f: {} };
  try {
    S.token = localStorage.getItem('simkeu_token');
    S.user = JSON.parse(localStorage.getItem('simkeu_user') || 'null');
    S.tahun = localStorage.getItem('simkeu_tahun') || S.tahun;
  } catch (e) { }

  var BLN = ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'];
  var BULAN = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
  var JAD = { TP: 'Tenaga Pengajar', AA: 'Asisten Ahli', L: 'Lektor', LK: 'Lektor Kepala', GB: 'Guru Besar' };
  var SDOSEN = { FT: 'Dosen tetap FT', NONFT: 'Dosen tetap UJB non-FT', LUAR: 'Dosen tidak tetap / luar UJB' };
  var PRODI = { TS: 'Teknik Sipil', TM: 'Teknik Mesin', IF: 'Informatika', MTS: 'Magister Teknik Sipil' };
  var MENUNGGU = { Diajukan: 1, Diverifikasi: 1 };
  var SIAP_BAYAR = { Disetujui: 1, 'Dibayar sebagian': 1 };
  var TERIKAT = { Disetujui: 1, 'Dibayar sebagian': 1, Dibayar: 1 };

  // ============================== UTIL ==============================
  function $(s, r) { return (r || document).querySelector(s); }
  function $$(s, r) { return Array.prototype.slice.call((r || document).querySelectorAll(s)); }
  function esc(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
  function num(n, dig) { if (n == null || n === '' || isNaN(n)) return '–'; return Number(n).toLocaleString('id-ID', { maximumFractionDigits: dig == null ? 2 : dig }); }
  function rp(n) { if (n === '' || n == null || isNaN(n)) return '–'; var v = Math.round(Number(n)); return (v < 0 ? '−' : '') + 'Rp' + Math.abs(v).toLocaleString('id-ID'); }
  function rpS(n) { // ringkas: 1,2 jt / 3,4 M
    var v = Number(n || 0), a = Math.abs(v), s = v < 0 ? '−' : '';
    if (a >= 1e9) return s + 'Rp' + (a / 1e9).toLocaleString('id-ID', { maximumFractionDigits: 2 }) + ' M';
    if (a >= 1e6) return s + 'Rp' + (a / 1e6).toLocaleString('id-ID', { maximumFractionDigits: 1 }) + ' jt';
    return rp(v);
  }
  function parseRp(s) {
    if (typeof s === 'number') return s;
    var t = String(s || '').replace(/rp/ig, '').replace(/\s/g, '');
    if (!t) return 0;
    if (/^\d{1,3}(\.\d{3})+(,\d+)?$/.test(t)) t = t.replace(/\./g, '').replace(',', '.');
    else if (/^\d{1,3}(,\d{3})+$/.test(t)) t = t.replace(/,/g, '');
    else t = t.replace(',', '.');
    var n = Number(t); return isNaN(n) ? NaN : n;
  }
  function parseNum(s) { var n = Number(String(s == null ? '' : s).replace(',', '.')); return isNaN(n) ? NaN : n; }
  function tgl(s) { var m = String(s || '').match(/^(\d{4})-(\d{2})-(\d{2})/); return m ? new Date(+m[1], +m[2] - 1, +m[3]) : null; }
  function fmtTgl(s) { var d = s instanceof Date ? s : tgl(s); if (!d) return '–'; return d.getDate() + ' ' + BLN[d.getMonth()] + ' ' + d.getFullYear(); }
  function fmtTglPanjang(s) { var d = s instanceof Date ? s : tgl(s); if (!d) return '–'; return d.getDate() + ' ' + BULAN[d.getMonth()] + ' ' + d.getFullYear(); }
  function fmtWaktu(s) { if (!s) return '–'; var d = tgl(s); return d ? fmtTgl(d) + (String(s).length > 10 ? ' ' + String(s).slice(11, 16) : '') : esc(s); }
  function today() { var d = new Date(); return d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2) + '-' + ('0' + d.getDate()).slice(-2); }
  function bulanDari(s) { return Number(String(s || '').slice(5, 7)) || 0; }
  function namaPendek(n) { return String(n || '').split(',')[0].trim(); }
  function sum(arr, fn) { return arr.reduce(function (a, x) { return a + (Number(fn(x)) || 0); }, 0); }
  function sortBy(arr, fn, desc) { return arr.slice().sort(function (a, b) { var x = fn(a), y = fn(b); return (x < y ? -1 : x > y ? 1 : 0) * (desc ? -1 : 1); }); }
  function groupBy(arr, fn) { var m = {}; arr.forEach(function (x) { var k = fn(x); (m[k] = m[k] || []).push(x); }); return m; }
  function pct(a, b) { return b ? Math.round(a / b * 1000) / 10 : 0; }
  function bool(v) { return v === true || v === 'TRUE' || v === 1 || v === '1'; }
  function debounce(fn, ms) { var t; return function () { var a = arguments, s = this; clearTimeout(t); t = setTimeout(function () { fn.apply(s, a); }, ms); }; }
  function psClass(st) { return 'ps ps-' + String(st || 'Draf').replace(/\s+/g, '-'); }
  // label status sesuai alur BNI Direct FT: WD II approve, Dekan release
  function lblStatus(st) {
    var alur = (S.data && S.data.pengaturan && S.data.pengaturan.alur) || 'WD2-Dekan';
    if (st === 'Diajukan') return alur === 'Dekan' ? 'Menunggu release Dekan' : 'Menunggu approval WD II';
    if (st === 'Diverifikasi') return 'Disetujui WD II';
    if (st === 'Disetujui') return alur === 'WD2' ? 'Disetujui WD II' : 'Dirilis Dekan';
    return st || 'Draf';
  }
  function psBadge(st) { return '<span class="' + psClass(st) + '">' + esc(lblStatus(st)) + '</span>'; }
  function opt(v, label, cur) { return '<option value="' + esc(v) + '"' + (String(v) === String(cur == null ? '' : cur) ? ' selected' : '') + '>' + esc(label == null ? v : label) + '</option>'; }

  function terbilang(n) {
    n = Math.floor(Math.abs(Number(n) || 0));
    var a = ['', 'satu', 'dua', 'tiga', 'empat', 'lima', 'enam', 'tujuh', 'delapan', 'sembilan', 'sepuluh', 'sebelas'];
    function t(x) {
      if (x < 12) return a[x];
      if (x < 20) return t(x - 10) + ' belas';
      if (x < 100) return t(Math.floor(x / 10)) + ' puluh ' + t(x % 10);
      if (x < 200) return 'seratus ' + t(x - 100);
      if (x < 1000) return t(Math.floor(x / 100)) + ' ratus ' + t(x % 100);
      if (x < 2000) return 'seribu ' + t(x - 1000);
      if (x < 1e6) return t(Math.floor(x / 1000)) + ' ribu ' + t(x % 1000);
      if (x < 1e9) return t(Math.floor(x / 1e6)) + ' juta ' + t(x % 1e6);
      if (x < 1e12) return t(Math.floor(x / 1e9)) + ' miliar ' + t(x % 1e9);
      return t(Math.floor(x / 1e12)) + ' triliun ' + t(x % 1e12);
    }
    var s = n === 0 ? 'nol' : t(n);
    s = s.replace(/\s+/g, ' ').trim() + ' rupiah';
    return s.charAt(0).toUpperCase() + s.slice(1);
  }

  function toast(msg, err) {
    var t = $('#toast'); t.textContent = msg; t.className = 'toast show' + (err ? ' err' : '');
    clearTimeout(toast._t); toast._t = setTimeout(function () { t.className = 'toast' + (err ? ' err' : ''); }, err ? 5500 : 2800);
  }
  function modal(html, opts) {
    opts = opts || {};
    var root = $('#modal-root');
    var bg = document.createElement('div'); bg.className = 'modal-bg';
    bg.innerHTML = '<div class="modal' + (opts.wide ? ' wide' : '') + '" role="dialog" aria-modal="true">' + html + '</div>';
    root.appendChild(bg);
    var close = function () { bg.remove(); document.removeEventListener('keydown', onKey); if (opts.onClose) opts.onClose(); };
    var onKey = function (e) { if (e.key === 'Escape' && !opts.sticky) close(); };
    document.addEventListener('keydown', onKey);
    bg.addEventListener('mousedown', function (e) { if (e.target === bg && !opts.sticky) close(); });
    $$('[data-close]', bg).forEach(function (b) { b.addEventListener('click', close); });
    var m = $('.modal', bg);
    var f = $('input:not([type=checkbox]),select,textarea', m); if (f && !opts.noFocus) setTimeout(function () { f.focus(); }, 30);
    return { el: m, close: close };
  }
  function konfirmasi(judul, pesan, label, danger) {
    return new Promise(function (res) {
      var m = modal('<h2>' + esc(judul) + '</h2><div>' + pesan + '</div><div class="actions"><button class="btn" data-close>Batal</button><button class="btn ' + (danger ? 'danger' : 'primary') + '" id="ya">' + esc(label || 'Ya') + '</button></div>', { noFocus: true });
      $('#ya', m.el).onclick = function () { m.close(); res(true); };
      $$('[data-close]', m.el).forEach(function (b) { b.addEventListener('click', function () { res(false); }); });
    });
  }
  function tanyaTeks(judul, pesan, label, wajib, danger) {
    return new Promise(function (res) {
      var m = modal('<h2>' + esc(judul) + '</h2><p class="muted">' + pesan + '</p><textarea id="tq" rows="3"></textarea><div class="actions"><button class="btn" data-close>Batal</button><button class="btn ' + (danger ? 'danger' : 'primary') + '" id="ya">' + esc(label || 'Simpan') + '</button></div>');
      $('#ya', m.el).onclick = function () { var v = $('#tq', m.el).value.trim(); if (wajib && !v) return toast('Isian wajib diisi.', true); m.close(); res(v); };
      $$('[data-close]', m.el).forEach(function (b) { b.addEventListener('click', function () { res(null); }); });
    });
  }

  // ============================== API ==============================
  function api(action, data) {
    if (!CFG.API_URL || /GANTI_DENGAN/.test(CFG.API_URL)) return Promise.reject(new Error('URL API belum diatur di config.js.'));
    return fetch(CFG.API_URL, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ action: action, data: data || {}, token: S.token }) })
      .then(function (r) { if (!r.ok) throw new Error('Server merespons ' + r.status); return r.json(); })
      .then(function (j) {
        if (!j.ok) { if (/^Sesi/.test(j.error || '') && S.token) logout(true); throw new Error(j.error || 'Terjadi kesalahan.'); }
        return j.data;
      });
  }
  function busy(btn, p) {
    if (!btn) return p;
    var old = btn.innerHTML; btn.disabled = true; btn.innerHTML = '⏳ ' + old;
    return p.then(function (x) { btn.disabled = false; btn.innerHTML = old; return x; }, function (e) { btn.disabled = false; btn.innerHTML = old; throw e; });
  }
  function gagal(e) { toast(e.message || String(e), true); }
  function simpanSesi() { try { localStorage.setItem('simkeu_token', S.token || ''); localStorage.setItem('simkeu_user', JSON.stringify(S.user)); } catch (e) { } }
  function logout(expired) {
    S.token = null; S.user = null; S.data = null; S.idx = null;
    try { localStorage.removeItem('simkeu_token'); localStorage.removeItem('simkeu_user'); } catch (e) { }
    if (expired) toast('Sesi berakhir. Silakan masuk kembali.', true);
    location.hash = '#/login';
    render();
  }
  function isAdmin() { return S.user && S.user.peran === 'admin'; }
  function isPejabat() { return S.user && S.user.peran === 'pejabat'; }
  function tingkat() { return (S.user && S.user.tingkat) || ''; }
  function isDekan() { return tingkat() === 'dekan'; }
  function bisaAnggaran() { return isAdmin() || isDekan(); }
  function peng() { return (S.data && S.data.pengaturan) || {}; }

  // pengajuan yang menunggu keputusan akun ini
  function menungguSaya(p) {
    if (!isPejabat()) return false;
    var alur = peng().alur || 'WD2-Dekan';
    if (tingkat() === 'wd2') return p.status === 'Diajukan' && alur !== 'Dekan';
    if (tingkat() === 'dekan') return p.status === 'Diverifikasi' || (p.status === 'Diajukan' && alur === 'Dekan');
    return false;
  }
  function bisaMemutus(p) {
    if (!isPejabat()) return false;
    if (tingkat() === 'dekan') return !!MENUNGGU[p.status];
    return menungguSaya(p);
  }
  function posisi(p) {
    var alur = peng().alur || 'WD2-Dekan';
    if (p.status === 'Diajukan') return alur === 'Dekan' ? 'menunggu release Dekan' : 'menunggu approval WD II';
    if (p.status === 'Diverifikasi') return 'menunggu release Dekan';
    if (p.status === 'Disetujui') return 'konfirmasi hasil transfer';
    if (p.status === 'Dibayar sebagian') return 'sisa ' + rp(p.netto - p.dibayar);
    if (p.status === 'Revisi') return 'diperbaiki admin';
    if (p.status === 'Draf') return 'belum diajukan';
    return '';
  }

  // ============================== DATA ==============================
  function loadData(force) {
    if (S.data && !force && S.data.tahun === S.tahun) return Promise.resolve(S.data);
    return api('muat', { tahun: S.tahun }).then(function (d) {
      S.data = d; indexData(); isiDatalist(); updateNav();
      return d;
    });
  }
  function indexData() {
    var d = S.data, idx = { akun: {}, induk: {}, pen: {}, pj: {}, rinPj: {}, kelLabel: {} };
    d.akun.forEach(function (a) {
      idx.akun[a.kode] = a;
      (idx.induk[a.induk || a.kode] = idx.induk[a.induk || a.kode] || []).push(a);
      var k = String(a.kelompok || '').split(' ')[0]; if (k) idx.kelLabel[k] = String(a.kelompok).slice(k.length + 1);
      var b = String(a.bagian || '').split(' ')[0]; if (b) idx.kelLabel[b] = String(a.bagian).slice(b.length + 1);
    });
    d.penerima.forEach(function (p) { idx.pen[p.id] = p; });
    d.pengajuan.forEach(function (p) { idx.pj[p.id] = p; });
    d.rincian.forEach(function (r) { (idx.rinPj[r.pengajuan_id] = idx.rinPj[r.pengajuan_id] || []).push(r); });
    S.idx = idx;
  }
  function isiDatalist() {
    var bel = [], pen = [];
    S.data.akun.forEach(function (a) {
      if (a.aktif === false) return;
      var s = '<option value="' + esc(a.kode + ' · ' + a.uraian) + '">' + (a.tarif !== '' ? esc(rp(a.tarif) + (a.satuan ? ' ' + a.satuan : '')) : 'tarif bebas') + '</option>';
      (a.jenis === 'Pendapatan' ? pen : bel).push(s);
    });
    $('#dlBelanja').innerHTML = bel.join('');
    $('#dlPendapatan').innerHTML = pen.join('');
    $('#dlPenerima').innerHTML = S.data.penerima.filter(function (p) { return p.aktif !== false; }).map(function (p) {
      return '<option value="' + esc(labelPen(p)) + '">' + esc([p.jenis, p.prodi, p.bank ? p.bank + ' ' + p.no_rek : 'belum ada rekening'].filter(Boolean).join(' · ')) + '</option>';
    }).join('');
  }
  function labelPen(p) { return p.nama + (p.npp ? ' · ' + p.npp : ''); }
  function cariPenerima(label) {
    label = String(label || '').trim(); if (!label) return null;
    var l = label.toLowerCase();
    return S.data.penerima.find(function (p) { return labelPen(p).toLowerCase() === l; }) ||
      S.data.penerima.find(function (p) { return p.nama.toLowerCase() === l || (p.npp && String(p.npp) === label); }) || null;
  }
  function kodeDariLabel(s) { return String(s || '').split(' · ')[0].trim(); }
  function labelAkun(kode) { var a = S.idx.akun[kode]; return a ? a.kode + ' · ' + a.uraian : kode; }
  function namaPos(kode) {
    var a = S.idx.akun[kode]; if (a) return a.uraian;
    if (S.idx.kelLabel[kode]) return S.idx.kelLabel[kode];
    var g = S.idx.induk[kode]; if (g) return judulGrup(g);
    if (/^P\.\d+b?$/.test(kode)) { var x = S.data.akun.find(function (a) { return a.kelompok.indexOf(kode + ' ') === 0; }); if (x) return x.kelompok.slice(kode.length + 1); }
    if (kode === 'P') return 'Seluruh pendapatan';
    return kode;
  }
  function judulGrup(leaves) {
    var parts = leaves.map(function (a) { return a.uraian.split(' — '); });
    var com = [];
    for (var i = 0; i < parts[0].length; i++) { var w = parts[0][i]; if (parts.every(function (p) { return p[i] === w; })) com.push(w); else break; }
    return com.join(' — ') || leaves[0].uraian;
  }
  function cocok(kode, prefix) { return kode === prefix || kode.indexOf(prefix + '.') === 0; }
  function rekBayar(metode) { return metode === 'Tunai' ? 'Kas tunai' : 'Operasional'; }
  var REK_LBL = { Tampungan: 'Rek. Tampungan', Operasional: 'Rek. Operasional', 'Kas tunai': 'Kas tunai' };
  // realisasi belanja = baris pengajuan yang dibayar (bruto) + belanja kas tunai/rekening berkode pos
  function belanjaRealisasi() {
    var out = [];
    S.data.rincian.forEach(function (r) {
      if (r.status_bayar !== 'Dibayar' || String(r.tgl_bayar).slice(0, 4) !== S.tahun) return;
      var p = S.idx.pj[r.pengajuan_id] || {};
      out.push({ akun_kode: r.akun_kode, tanggal: r.tgl_bayar, bruto: Number(r.bruto), pajak: Number(r.pajak), netto: Number(r.netto), sumber: r.metode === 'Tunai' ? 'Tunai' : 'BNI Direct',
        rekening: rekBayar(r.metode), uraian: r.uraian, nama: r.nama, penerima_id: r.penerima_id, npp: r.npp, pengajuan_id: r.pengajuan_id, nomor: p.nomor || '', judul: p.judul || '', ref: r.ref_bayar });
    });
    S.data.kas.forEach(function (k) {
      if (k.jenis !== 'Keluar' || !k.akun_kode) return;
      out.push({ akun_kode: k.akun_kode, tanggal: k.tanggal, bruto: Number(k.jumlah), pajak: 0, netto: Number(k.jumlah), sumber: k.rekening === 'Kas tunai' ? 'Kas tunai' : 'Rekening',
        rekening: k.rekening, uraian: k.uraian, nama: '', kas_id: k.id, no_bukti: k.no_bukti, nomor: k.nomor, judul: k.uraian });
    });
    return out;
  }
  var KODE_BANK = { 'BNI': '009', 'BRI': '002', 'MANDIRI': '008', 'BCA': '014', 'BSI': '451', 'BTN': '200', 'BPD DIY': '112', 'CIMB NIAGA': '022', 'MUAMALAT': '147', 'DANAMON': '011', 'PERMATA': '013', 'BJB': '110', 'JATENG': '113', 'OCBC NISP': '028', 'PANIN': '019', 'MEGA': '426' };
  function kodeBank(b) {
    var u = String(b || '').toUpperCase().replace(/^BANK\s+/, '').trim();
    if (KODE_BANK[u]) return KODE_BANK[u];
    var k = Object.keys(KODE_BANK).find(function (x) { return u.indexOf(x) >= 0; });
    return k ? KODE_BANK[k] : '';
  }

  // tarif otomatis: pilih akun dalam satu induk yang cocok dengan atribut penerima
  function resolveTarif(induk, pen, moda) {
    var cand = (S.idx.induk[induk] || []).filter(function (a) { return a.aktif !== false; });
    if (!cand.length) return { akun: null, pesan: 'kelompok tarif tidak ditemukan' };
    var has = function (k) { return cand.some(function (a) { return a[k]; }); };
    var alasan = [];
    if (has('jad')) { var j = (pen && pen.jad) || 'TP'; cand = cand.filter(function (a) { return a.jad === j; }); if (!cand.length) alasan.push('JAD ' + j); }
    if (has('pend') && cand.length) { var pd = (pen && pen.pendidikan) || ''; var c2 = cand.filter(function (a) { return a.pend === pd; }); if (!c2.length) alasan.push('pendidikan ' + (pd || '?')); cand = c2; }
    if (has('moda') && cand.length) cand = cand.filter(function (a) { return a.moda === (moda || 'offline'); });
    if (has('sdosen') && cand.length) { var sd = (pen && pen.status) || ''; var c3 = cand.filter(function (a) { return String(a.sdosen).split('|').indexOf(sd) >= 0; }); if (!c3.length) alasan.push('status dosen ' + (sd ? SDOSEN[sd] : 'belum diisi')); cand = c3; }
    if (cand.length === 1) return { akun: cand[0] };
    if (!cand.length) return { akun: null, pesan: 'tidak ada tarif untuk ' + alasan.join(', ') };
    return { akun: cand[0], pesan: 'lebih dari satu tarif cocok, periksa kembali' };
  }
  // kelompok akun (nomenklatur 2026) yang relevan untuk tiap kategori pengajuan
  var KAT_POS = {
    'Honor Mengajar': ['B.1', 'D.4'],
    'Honor Pembimbingan & Ujian Akhir': ['B.7', 'B.8', 'D.5', 'D.7'],
    'Honor Ujian & Vakasi': ['B.3', 'D.5'],
    'Honor Tugas/Kepanitiaan': ['B.2', 'B.4', 'A.9', 'A.11', 'A.12', 'A.13', 'C.1', 'C.8', 'D.6'],
    'Tunjangan & Insentif': ['A.1', 'A.2', 'A.3', 'A.4', 'A.5', 'A.6', 'C.7', 'D.1', 'D.2', 'D.3'],
    'Perjalanan Dinas': ['A.7'],
    'Subsidi Penelitian & Publikasi': ['C.2', 'C.3', 'C.4', 'C.5', 'C.6'],
    'Kegiatan Akademik & Kemahasiswaan': ['C.1', 'C.8', 'C.9', 'C.10', 'D.6', 'B.4'],
    'Operasional & Perlengkapan': ['A.10', 'A.14', 'A.15', 'B.5', 'B.6'],
    'Kesejahteraan': ['A.8']
  };
  function kelompokKategori(kat) { return KAT_POS[kat] || null; }
  function dalamKategori(a, kat) {
    var ks = kelompokKategori(kat); if (!ks) return true;
    var k = String(a.kelompok || '').split(' ')[0];
    return ks.indexOf(k) >= 0;
  }
  // satu pengajuan bisa berisi beberapa kategori ("A; B")
  var UBAH_BOLEH = ['Draf', 'Revisi', 'Diajukan', 'Diverifikasi'];
  function katList(v) { return (Array.isArray(v) ? v : String(v || '').split(/\s*[;,]\s*/)).filter(Boolean); }
  function fmtKat(v) { return katList(v).join(', '); }
  function katDariAkun(a) {
    if (!a) return 'Lainnya';
    var k = String(a.kelompok || '').split(' ')[0];
    var hit = Object.keys(KAT_POS).filter(function (c) { return KAT_POS[c].indexOf(k) >= 0; });
    return hit[0] || 'Lainnya';
  }
  function dalamKategoriList(a, kats) {
    kats = katList(kats).filter(function (c) { return KAT_POS[c]; });
    return !kats.length || kats.some(function (c) { return dalamKategori(a, c); });
  }
  // kategori sebuah baris: kategori usulan yang mencakup akunnya; bila tidak ada, tebak dari kelompok akun
  function katBaris(a, kats) {
    var c = katList(kats).filter(function (k) { return KAT_POS[k] && a && dalamKategori(a, k); });
    return c[0] || katDariAkun(a);
  }
  // kategori final usulan = kategori terpilih yang punya baris + kategori baris yang belum tercakup
  function katDariRincian(rows, kats) {
    var out = [];
    rows.forEach(function (r) { var a = S.idx.akun[r.akun_kode]; if (!a) return; var k = katBaris(a, kats); if (out.indexOf(k) < 0) out.push(k); });
    if (!out.length) out = katList(kats).slice();
    return S.data.opsi.kategori.filter(function (k) { return out.indexOf(k) >= 0; });
  }
  // ringkasan per kategori → kelompok tarif (dipakai di editor & rincian usulan)
  function ringkasKelompok(rows, kats, brutoOf) {
    var g = {};
    rows.forEach(function (r) {
      var a = S.idx.akun[r.akun_kode]; if (!a) return;
      var k = katBaris(a, kats), kel = a.kelompok || a.induk || a.kode;
      g[k] = g[k] || {}; g[k][kel] = g[k][kel] || { n: 0, b: 0, pen: {} };
      g[k][kel].n++; g[k][kel].b += brutoOf(r); g[k][kel].pen[r.penerima_id || r.nama] = 1;
    });
    var ks = S.data.opsi.kategori.filter(function (k) { return g[k]; });
    if (!ks.length) return '';
    return '<table class="t"><thead><tr><th>Kategori</th><th>Kelompok tarif</th><th class="r">Penerima</th><th class="r">Baris</th><th class="r">Bruto</th></tr></thead><tbody>' +
      ks.map(function (k) {
        var kels = Object.keys(g[k]).sort(function (a, b) { return a.localeCompare(b, 'id', { numeric: true }); });
        return kels.map(function (kel, i) {
          var x = g[k][kel];
          return '<tr>' + (i ? '' : '<td rowspan="' + kels.length + '" class="name">' + esc(k) + '<div class="tiny muted money">' + rp(sum(kels, function (q) { return g[k][q].b; })) + '</div></td>') +
            '<td class="small">' + esc(kel) + '</td><td class="r">' + Object.keys(x.pen).length + '</td><td class="r">' + x.n + '</td><td class="r money">' + rp(x.b) + '</td></tr>';
        }).join('');
      }).join('') + '</tbody></table>';
  }
  function grupBertarifOtomatis() {
    var out = [];
    Object.keys(S.idx.induk).forEach(function (k) {
      var g = S.idx.induk[k].filter(function (a) { return a.jenis === 'Belanja' && a.aktif !== false; });
      if (g.length > 1 && g.some(function (a) { return a.jad || a.pend || a.sdosen || a.moda; })) out.push({ induk: k, label: judulGrup(g), leaves: g });
    });
    return out;
  }

  // ============================== GRAFIK ==============================
  function chartCols(labels, series, opts) {
    opts = opts || {};
    var W = 1000, H = opts.h || 250, pl = 54, pr = 8, pt = 14, pb = 26, plotW = W - pl - pr, plotH = H - pt - pb;
    var max = 1; series.forEach(function (s) { s.values.forEach(function (v) { if (v > max) max = v; }); });
    var step = Math.pow(10, Math.floor(Math.log10(max))); var nice = Math.ceil(max / step) * step; if (nice / step > 5 && step >= 1) nice = Math.ceil(max / (step * 2)) * step * 2;
    var gw = plotW / labels.length, bw = Math.min(18, (gw - 6) / series.length);
    var svg = '<svg viewBox="0 0 ' + W + ' ' + H + '" role="img">';
    [0, 0.25, 0.5, 0.75, 1].forEach(function (t) { var y = pt + plotH * (1 - t); svg += '<line class="grid" x1="' + pl + '" x2="' + (W - pr) + '" y1="' + y + '" y2="' + y + '"/><text x="' + (pl - 6) + '" y="' + (y + 4) + '" text-anchor="end">' + esc(rpS(nice * t).replace('Rp', '')) + '</text>'; });
    labels.forEach(function (l, i) {
      var x0 = pl + gw * i + (gw - bw * series.length) / 2;
      series.forEach(function (s, j) {
        var v = s.values[i] || 0, h = plotH * v / nice;
        svg += '<rect x="' + (x0 + j * bw).toFixed(1) + '" y="' + (pt + plotH - h).toFixed(1) + '" width="' + (bw - 2).toFixed(1) + '" height="' + Math.max(0, h).toFixed(1) + '" rx="2" fill="' + s.color + '" data-tip="' + esc(s.name + ' · ' + l + '|' + rp(v)) + '"/>';
      });
      svg += '<text x="' + (pl + gw * i + gw / 2) + '" y="' + (H - 8) + '" text-anchor="middle">' + esc(l) + '</text>';
    });
    svg += '</svg>';
    var legend = '<div class="legend">' + series.map(function (s) { return '<span><i style="background:' + s.color + '"></i>' + esc(s.name) + '</span>'; }).join('') + '</div>';
    return '<div class="chart">' + legend + svg + '</div>';
  }
  function chartRank(items, opts) {
    opts = opts || {};
    if (!items.length) return '<div class="empty">Belum ada data.</div>';
    var W = 640, rowH = 26, pl = opts.pl || 210, pr = 92, H = items.length * rowH + 6;
    var max = Math.max.apply(null, items.map(function (d) { return d.value; }).concat([1]));
    var svg = '<svg viewBox="0 0 ' + W + ' ' + H + '">';
    items.forEach(function (d, i) {
      var y = i * rowH + 4, w = (W - pl - pr) * d.value / max;
      var lbl = d.label.length > 34 ? d.label.slice(0, 33) + '…' : d.label;
      svg += '<text class="lbl" x="' + (pl - 8) + '" y="' + (y + 15) + '" text-anchor="end">' + esc(lbl) + '</text>';
      svg += '<rect x="' + pl + '" y="' + (y + 3) + '" width="' + Math.max(1, w).toFixed(1) + '" height="' + (rowH - 9) + '" rx="3" fill="' + (d.color || 'var(--bar)') + '" data-tip="' + esc(d.label + '|' + rp(d.value) + (d.sub ? '|' + d.sub : '')) + '"/>';
      svg += '<text class="val" x="' + (pl + w + 6).toFixed(1) + '" y="' + (y + 15) + '">' + esc(rpS(d.value)) + '</text>';
    });
    return '<div class="chart">' + svg + '</svg></div>';
  }
  document.addEventListener('mousemove', function (e) {
    var t = e.target.closest && e.target.closest('[data-tip]'); var tip = $('#tip');
    if (!t || !t.getAttribute('data-tip')) { tip.hidden = true; return; }
    var parts = t.getAttribute('data-tip').split('|');
    tip.innerHTML = '<b>' + esc(parts[0]) + '</b>' + parts.slice(1).map(function (x) { return '<br>' + esc(x); }).join('');
    tip.hidden = false;
    var x = e.clientX + 14, y = e.clientY + 14; if (x + 290 > window.innerWidth) x = e.clientX - 290;
    tip.style.left = x + 'px'; tip.style.top = y + 'px';
  });

  // ============================== EXCEL ==============================
  function loadXlsx() {
    if (window.XLSX) return Promise.resolve(window.XLSX);
    return new Promise(function (res, rej) {
      var s = document.createElement('script'); s.src = XLSX_CDN;
      s.onload = function () { res(window.XLSX); }; s.onerror = function () { rej(new Error('Gagal memuat pustaka Excel (SheetJS). Periksa koneksi internet.')); };
      document.head.appendChild(s);
    });
  }
  function unduhExcel(nama, sheets) {
    return loadXlsx().then(function (X) {
      var wb = X.utils.book_new();
      sheets.forEach(function (s) {
        var ws = X.utils.aoa_to_sheet(s.rows);
        ws['!cols'] = (s.rows[0] || []).map(function (h, i) { var w = Math.max.apply(null, s.rows.slice(0, 300).map(function (r) { return String(r[i] == null ? '' : r[i]).length; })); return { wch: Math.min(60, Math.max(6, w + 2)) }; });
        X.utils.book_append_sheet(wb, ws, s.name.slice(0, 31));
      });
      X.writeFile(wb, nama);
    }).catch(gagal);
  }
  function unduhTeks(nama, isi, mime) {
    var b = new Blob([isi], { type: mime || 'text/csv;charset=utf-8' });
    var a = document.createElement('a'); a.href = URL.createObjectURL(b); a.download = nama; document.body.appendChild(a); a.click();
    setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 500);
  }
  // baca file Excel/CSV → array objek dengan kunci header (huruf kecil, spasi → _)
  // CSV dibaca sebagai teks apa adanya agar tanggal dd/mm/yyyy tidak ditafsirkan sebagai format AS
  function bacaWorkbook(X, file) {
    if (/\.(csv|txt)$/i.test(file.name || '')) return file.text().then(function (t) { return X.read(t.replace(/^\ufeff/, ''), { type: 'string', raw: true }); });
    return file.arrayBuffer().then(function (buf) { return X.read(buf, { cellDates: true }); });
  }
  function bacaExcel(file, semuaSheet) {
    return loadXlsx().then(function (X) {
      return bacaWorkbook(X, file).then(function (wb) {
        var rows = [];
        (semuaSheet ? wb.SheetNames : wb.SheetNames.slice(0, 1)).forEach(function (n) { rows = rows.concat(X.utils.sheet_to_json(wb.Sheets[n], { defval: '', raw: true })); });
        return rows.map(function (r) {
          var o = {};
          Object.keys(r).forEach(function (k) {
            var v = r[k];
            if (v instanceof Date) v = v.getFullYear() + '-' + ('0' + (v.getMonth() + 1)).slice(-2) + '-' + ('0' + v.getDate()).slice(-2);
            o[String(k).trim().toLowerCase().replace(/[^a-z0-9]+/g, '_').replace(/^_|_$/g, '')] = typeof v === 'string' ? v.trim() : v;
          });
          return o;
        }).filter(function (o) { return Object.keys(o).some(function (k) { return o[k] !== ''; }); });
      });
    });
  }
  function pilihFile(accept) {
    return new Promise(function (res) {
      var i = document.createElement('input'); i.type = 'file'; i.accept = accept || '.xlsx,.xls,.csv';
      i.onchange = function () { res(i.files[0] || null); }; i.click();
    });
  }

  // ============================== NAV & ROUTER ==============================
  function updateNav() {
    var nav = $('#nav'), um = $('#usermenu');
    if (!S.user) { $('#topbar').hidden = true; return; }
    $('#topbar').hidden = false;
    if (S.data) $('#brandSub').textContent = (peng().singkatan ? peng().fakultas + ' · UJB' : 'Fakultas Teknik · UJB');
    var items = [['#/', 'Dashboard']];
    var pj = S.data ? S.data.pengajuan : [];
    if (isPejabat()) {
      var n = pj.filter(menungguSaya).length;
      items.push(['#/persetujuan', 'Persetujuan' + (n ? '<span class="dot">' + n + '</span>' : '')]);
    }
    items.push(['#/pengajuan', 'Pengajuan']);
    if (isAdmin()) {
      var nb = pj.filter(function (p) { return SIAP_BAYAR[p.status]; }).length;
      var nr = pj.filter(function (p) { return p.status === 'Revisi'; }).length;
      if (nr) items[items.length - 1][1] += '<span class="dot">' + nr + '</span>';
      items.push(['#/pembayaran', 'Pembayaran' + (nb ? '<span class="dot">' + nb + '</span>' : '')]);
    }
    items.push(['#/penerimaan', 'Penerimaan'], ['#/kas', 'Kas'], ['#/anggaran', 'Anggaran'], ['#/jabatan', 'Jabatan'], ['#/laporan', 'Laporan'], ['#/master', 'Master']);
    var h = location.hash.replace(/\/$/, '') || '#/';
    var cur = h.split('/').slice(0, 2).join('/'); if (cur === '#') cur = '#/';
    nav.innerHTML = items.map(function (it) { return '<a href="' + it[0] + '"' + (cur === it[0] ? ' class="on"' : '') + '>' + it[1] + '</a>'; }).join('');
    var ys = $('#yearsel');
    var thn = (S.data && S.data.tahunAda) || [S.tahun];
    if (thn.indexOf(S.tahun) < 0) thn = [S.tahun].concat(thn);
    var cy = String(new Date().getFullYear() + 1); if (thn.indexOf(cy) < 0) thn = [cy].concat(thn);
    ys.innerHTML = thn.map(function (y) { return opt(y, 'TA ' + y, S.tahun); }).join('');
    ys.onchange = function () { S.tahun = ys.value; try { localStorage.setItem('simkeu_tahun', S.tahun); } catch (e) { } S.data = null; render(); };
    var roleLbl = { admin: 'Admin', pejabat: tingkat() === 'dekan' ? 'Dekan' : 'WD II', pemantau: 'Pemantau' }[S.user.peran] || S.user.peran;
    um.innerHTML = '<button class="userbtn" id="ubtn"><span>' + esc(namaPendek(S.user.nama)) + '</span><span class="role">' + esc(roleLbl) + '</span></button>' +
      '<div class="dropdown" id="udrop" hidden><div class="tiny muted" style="padding:6px 12px">' + esc(S.user.username) + (S.user.jabatan ? ' · ' + esc(S.user.jabatan) : '') + '</div>' +
      '<button id="uReload">Muat ulang data</button><button id="uPass">Ganti password</button><button id="uOut">Keluar</button></div>';
    $('#ubtn').onclick = function (e) { e.stopPropagation(); $('#udrop').hidden = !$('#udrop').hidden; };
    $('#uPass').onclick = function () { $('#udrop').hidden = true; formGantiPassword(false); };
    $('#uReload').onclick = function () { $('#udrop').hidden = true; S.data = null; render(); };
    $('#uOut').onclick = function () { logout(); };
    $('#navtoggle').onclick = function (e) { e.stopPropagation(); nav.classList.toggle('open'); };
  }
  document.addEventListener('click', function () { var d = $('#udrop'); if (d) d.hidden = true; var n = $('#nav'); if (n) n.classList.remove('open'); });

  var ROUTES = {};
  function render() {
    var parts = location.hash.replace(/^#\/?/, '').replace(/\/$/, '').split('/');
    var r = parts[0] || '';
    if (r === 'reset') return pgReset(parts);
    if (!S.token || !S.user) { if (r !== 'login') { location.hash = '#/login'; return; } return pgLogin(); }
    if (r === 'login') { location.hash = '#/'; return; }
    var fn = ROUTES[r || 'dashboard'];
    if (!fn) { location.hash = '#/'; return; }
    if (S._dirty && S._dirty !== location.hash) { S._dirty = null; }
    updateNav(); window.scrollTo(0, 0);
    if (S.data && S.data.tahun === S.tahun) return fn(parts);
    setApp('<div class="boot">Memuat data keuangan TA ' + esc(S.tahun) + '…</div>');
    loadData().then(function () { fn(parts); }).catch(function (e) {
      setApp('<div class="card empty">Gagal memuat data: ' + esc(e.message) + '<br><br><button class="btn" onclick="location.reload()">Muat ulang</button></div>');
    });
  }
  window.addEventListener('hashchange', render);
  function setApp(html) { $('#app').innerHTML = html; }
  function refresh(parts) { return loadData(true).then(function () { updateNav(); render(); }); }

  // ============================== LOGIN ==============================
  function pgLogin() {
    $('#topbar').hidden = true;
    setApp('<div class="login-wrap" style="margin:-22px -20px -60px"><div class="login-side"><div>' +
      '<svg viewBox="0 0 32 32" width="46" height="46"><rect width="32" height="32" rx="8" fill="#274a75"/><rect x="6" y="10" width="20" height="13" rx="3" fill="#fff"/><circle cx="16" cy="16.5" r="3.2" fill="#e9a23b"/><path d="M9 8h14" stroke="#e9a23b" stroke-width="2.4" stroke-linecap="round"/></svg>' +
      '<h1>SIMKEU</h1><p>Sistem Informasi Keuangan Fakultas Teknik Universitas Janabadra — pembayaran honor, persetujuan pejabat, penerimaan, dan kas dalam satu tempat.</p>' +
      '<ul><li>Honor mengajar, pembimbingan, ujian, dan tugas dihitung otomatis dari tarif resmi</li><li>Persetujuan berjenjang Wakil Dekan II dan Dekan</li><li>File transfer massal ke rekening dosen/pegawai dan slip pembayaran</li><li>Pencatatan penerimaan, buku kas, dan realisasi anggaran</li></ul></div>' +
      '<div class="foot">Acuan tarif: Tarif Pendapatan dan Belanja FT 2026</div></div>' +
      '<div class="login-main"><div class="login-box"><h2>Masuk</h2><div class="muted">Akun pejabat dan admin keuangan.</div>' +
      '<form id="fLogin"><label class="f">Username / email<input name="username" autocomplete="username" required></label>' +
      '<label class="f">Password<input name="password" type="password" autocomplete="current-password" required></label>' +
      '<button class="btn primary" style="justify-content:center;padding:11px">Masuk</button>' +
      '<a href="#" id="lupa" class="small">Lupa password?</a></form></div></div></div>');
    $('#fLogin').onsubmit = function (e) {
      e.preventDefault();
      var fd = new FormData(e.target);
      busy($('button', e.target), api('login', { username: fd.get('username'), password: fd.get('password') })).then(function (r) {
        S.token = r.token; S.user = r.user; simpanSesi(); S.data = null;
        location.hash = '#/'; render();
        if (r.user.harus_ganti) setTimeout(function () { formGantiPassword(true); }, 300);
      }).catch(gagal);
    };
    $('#lupa').onclick = function (e) {
      e.preventDefault();
      var m = modal('<h2>Lupa password</h2><p class="muted">Masukkan username atau email. Bila akun memiliki email, tautan reset akan dikirim. Bila tidak, hubungi admin keuangan.</p><label class="f">Username / email<input id="lpU"></label><div class="actions"><button class="btn" data-close>Batal</button><button class="btn primary" id="lpGo">Kirim</button></div>');
      $('#lpGo', m.el).onclick = function () { busy(this, api('lupaPassword', { username: $('#lpU', m.el).value })).then(function (r) { m.close(); toast(r.pesan); }).catch(gagal); };
    };
  }
  function pgReset(parts) {
    $('#topbar').hidden = true;
    var u = decodeURIComponent(parts[1] || ''), k = parts[2] || '';
    setApp('<div class="login-main" style="min-height:80vh"><div class="login-box card"><h2>Atur ulang password</h2><div class="muted">Akun: <b>' + esc(u) + '</b></div>' +
      '<form id="fR"><label class="f">Password baru<input name="p1" type="password" required minlength="8"><span class="hint">Min. 8 karakter, kombinasi huruf dan angka</span></label>' +
      '<label class="f">Ulangi password<input name="p2" type="password" required></label><button class="btn primary">Simpan</button></form></div></div>');
    $('#fR').onsubmit = function (e) {
      e.preventDefault(); var fd = new FormData(e.target);
      if (fd.get('p1') !== fd.get('p2')) return toast('Password tidak sama.', true);
      busy($('button', e.target), api('resetPassword', { username: u, kode: k, password: fd.get('p1') })).then(function (r) { toast(r.pesan); location.hash = '#/login'; }).catch(gagal);
    };
  }
  function formGantiPassword(wajib) {
    var m = modal('<h2>' + (wajib ? 'Ganti password awal' : 'Ganti password') + '</h2>' + (wajib ? '<p class="callout">Demi keamanan data keuangan, ganti password awal sebelum melanjutkan.</p>' : '') +
      '<div class="form" style="grid-template-columns:1fr"><label class="f">Password lama<input id="gpL" type="password"></label><label class="f">Password baru<input id="gpB" type="password"><span class="hint">Min. 8 karakter, kombinasi huruf dan angka</span></label><label class="f">Ulangi password baru<input id="gpU" type="password"></label></div>' +
      '<div class="actions">' + (wajib ? '' : '<button class="btn" data-close>Batal</button>') + '<button class="btn primary" id="gpGo">Simpan</button></div>', { sticky: wajib });
    $('#gpGo', m.el).onclick = function () {
      if ($('#gpB', m.el).value !== $('#gpU', m.el).value) return toast('Password baru tidak sama.', true);
      busy(this, api('gantiPassword', { lama: $('#gpL', m.el).value, baru: $('#gpB', m.el).value })).then(function (r) {
        S.token = r.token; S.user = r.user; simpanSesi(); m.close(); toast('Password berhasil diganti.');
      }).catch(gagal);
    };
  }

  // ============================== DASHBOARD ==============================
  ROUTES.dashboard = pgDashboard;
  function penerimaanSah() { return S.data.penerimaan.filter(function (r) { return r.status !== 'Batal'; }); }
  function rincianDibayar() { return S.data.rincian.filter(function (r) { return r.status_bayar === 'Dibayar' && String(r.tgl_bayar).slice(0, 4) === S.tahun; }); }
  function saldoRek(k, f) { var r = (S.data.saldo.rekening || {})[k] || {}; return Number(r[f || 'sekarang'] || 0); }
  function posTidakTumpang(list) {
    // ambil pos yang tidak berada di dalam pos lain (hindari hitung ganda)
    return list.filter(function (a) { return !list.some(function (b) { return b !== a && a.akun_kode !== b.akun_kode && cocok(a.akun_kode, b.akun_kode); }); });
  }
  function pgDashboard() {
    var d = S.data, th = S.tahun;
    var pen = penerimaanSah(), paid = belanjaRealisasi();
    var pj = d.pengajuan;
    var tunggu = pj.filter(function (p) { return MENUNGGU[p.status]; });
    var siap = pj.filter(function (p) { return SIAP_BAYAR[p.status]; });
    var bulanIni = new Date().getMonth() + 1;
    var isThisYear = String(new Date().getFullYear()) === th;
    var penM = [], belM = [];
    for (var m = 1; m <= 12; m++) {
      penM.push(sum(pen.filter(function (r) { return bulanDari(r.tanggal) === m; }), function (r) { return r.jumlah; }));
      belM.push(sum(paid.filter(function (r) { return bulanDari(r.tanggal) === m; }), function (r) { return r.bruto; }));
    }
    var totPen = sum(pen, function (r) { return r.jumlah; }), totBel = sum(paid, function (r) { return r.bruto; }), totNet = sum(paid, function (r) { return r.netto; });
    var agB = posTidakTumpang(d.anggaran.filter(function (a) { return a.akun_kode.charAt(0) !== 'P'; }));
    var paguB = sum(agB, function (a) { return a.pagu; });
    var tiles = [
      { cls: 'accent', v: rpS(saldoRek('Tampungan')), l: 'Saldo Rek. Tampungan', dd: 'penerimaan VA mahasiswa', href: '#/kas/Tampungan' },
      { cls: 'accent', v: rpS(saldoRek('Operasional')), l: 'Saldo Rek. Operasional', dd: 'sumber BNI Direct', href: '#/kas/Operasional' },
      { cls: '', v: rpS(saldoRek('Kas tunai')), l: 'Saldo kas tunai', dd: 'dipegang pemegang kas', href: '#/kas/Kas%20tunai' },
      { cls: 'good', v: rpS(totPen), l: 'Penerimaan TA ' + th, dd: isThisYear ? 'bulan ini ' + rpS(penM[bulanIni - 1]) : pen.length + ' transaksi', href: '#/penerimaan' },
      { cls: 'blue', v: rpS(totBel), l: 'Realisasi belanja (bruto)', dd: 'BNI Direct + kas tunai, keluar ' + rpS(totNet), href: '#/laporan' },
      { cls: 'warn', v: tunggu.length + '<small>' + rpS(sum(tunggu, function (p) { return p.bruto; })) + '</small>', l: 'Menunggu approval / release', dd: tunggu.filter(function (p) { return p.status === 'Diverifikasi'; }).length + ' sudah disetujui WD II, menunggu Dekan', href: isPejabat() ? '#/persetujuan' : '#/pengajuan/s/menunggu' },
      { cls: 'blue', v: siap.length + '<small>' + rpS(sum(siap, function (p) { return p.netto - (p.dibayar || 0); })) + '</small>', l: 'Dirilis, belum dikonfirmasi', dd: 'cek hasil transfer di BNI Direct', href: isAdmin() ? '#/pembayaran' : '#/pengajuan/s/siap' },
      { cls: d.saldo.utangPajak > 0 ? 'bad' : '', v: rpS(d.saldo.utangPajak), l: 'PPh dipotong belum disetor', dd: 'seluruh periode', href: '#/kas' }
    ];
    if (paguB) tiles.push({ cls: '', v: num(pct(totBel, paguB), 1) + '<small>%</small>', l: 'Realisasi anggaran belanja', dd: rpS(totBel) + ' dari pagu ' + rpS(paguB), href: '#/anggaran' });
    var html = '<div class="pagehead"><div><h1>Dashboard Keuangan</h1><p>' + esc(peng().fakultas || 'Fakultas Teknik') + ' · Tahun anggaran ' + th + ' · data per ' + fmtWaktu(d.server) + '</p></div>' +
      '<div class="row">' + (isAdmin() ? '<a class="btn primary" href="#/pengajuan/baru">+ Pengajuan pembayaran</a><a class="btn" href="#/penerimaan/baru">+ Penerimaan</a>' : '') + '<button class="btn" id="reload">↻ Muat ulang</button></div></div>';
    html += '<div class="tiles">' + tiles.map(function (t) { return '<a class="tile ' + t.cls + '" href="' + t.href + '"><div class="v money">' + t.v + '</div><div class="l">' + t.l + '</div><div class="d">' + esc(t.dd) + '</div></a>'; }).join('') + '</div>';
    // daftar tindakan
    var aksiList = '';
    if (isPejabat()) {
      var my = pj.filter(menungguSaya);
      var lain = isDekan() ? pj.filter(function (p) { return p.status === 'Diajukan' && !menungguSaya(p); }) : [];
      aksiList = '<div class="card"><h2>Menunggu keputusan Anda <a class="btn sm" href="#/persetujuan">Semua</a></h2>' + miniPj(my, 'Tidak ada pengajuan yang menunggu keputusan Anda.') +
        (lain.length ? '<div class="sub" style="margin-top:12px">Masih di Wakil Dekan II (' + lain.length + ') — Dekan dapat langsung memutuskan bila perlu.</div>' + miniPj(lain.slice(0, 3)) : '') + '</div>';
    } else if (isAdmin()) {
      var perlu = sortBy(pj.filter(function (p) { return p.status === 'Revisi' || SIAP_BAYAR[p.status] || p.status === 'Draf'; }), function (p) { return { Revisi: 0, Disetujui: 1, 'Dibayar sebagian': 1, Draf: 2 }[p.status]; });
      aksiList = '<div class="card"><h2>Perlu tindakan admin <a class="btn sm" href="#/pengajuan">Semua</a></h2><div class="sub">Pengajuan dikembalikan, siap dibayar, atau masih draf</div>' + miniPj(perlu.slice(0, 7), 'Tidak ada pekerjaan tertunda.') + '</div>';
    } else {
      aksiList = '<div class="card"><h2>Sedang diproses</h2>' + miniPj(tunggu.concat(siap).slice(0, 7), 'Tidak ada pengajuan dalam proses.') + '</div>';
    }
    var terakhir = sortBy(pj.filter(function (p) { return p.bayar_tgl; }), function (p) { return p.bayar_tgl; }, true).slice(0, 6);
    html += '<div class="grid g2" style="margin-top:16px">' + aksiList +
      '<div class="card"><h2>Pembayaran terakhir</h2>' + miniPj(terakhir, 'Belum ada pembayaran pada tahun ini.', true) + '</div></div>';
    html += '<div class="card"><h2>Penerimaan dan belanja per bulan · ' + th + '</h2><div class="sub">Penerimaan menurut tanggal diterima; belanja menurut tanggal dibayar (BNI Direct dan kas tunai, bruto)</div>' +
      chartCols(BLN, [{ name: 'Penerimaan', color: '#0a8a1f', values: penM }, { name: 'Realisasi belanja', color: '#2370cd', values: belM }]) + '</div>';
    var belK = groupBy(paid, function (r) { var a = S.idx.akun[r.akun_kode]; return a ? String(a.kelompok).split(' ')[0] : '?'; });
    var penK = groupBy(pen, function (r) { var a = S.idx.akun[r.akun_kode]; return a ? String(a.kelompok).split(' ')[0] : '?'; });
    var rank = function (g, fn) { return sortBy(Object.keys(g).map(function (k) { return { label: k + ' ' + namaPos(k), value: sum(g[k], fn), sub: g[k].length + ' baris' }; }), function (x) { return x.value; }, true).slice(0, 8); };
    html += '<div class="grid g2"><div class="card"><h2>Belanja terbesar per kelompok akun</h2><div class="sub">Realisasi TA ' + th + '</div>' + chartRank(rank(belK, function (r) { return r.bruto; })) + '</div>' +
      '<div class="card"><h2>Penerimaan per kelompok akun</h2><div class="sub">TA ' + th + '</div>' + chartRank(rank(penK, function (r) { return r.jumlah; }).map(function (x) { x.color = '#0a8a1f'; return x; })) + '</div></div>';
    if (d.anggaran.length) {
      var pos = sortBy(d.anggaran.map(realisasiPos), function (x) { return x.persen; }, true).slice(0, 8);
      html += '<div class="card"><h2>Realisasi anggaran <a class="btn sm" href="#/anggaran">Rincian</a></h2><div class="sub">Pos dengan serapan tertinggi</div>' + pos.map(posRow).join('') + '</div>';
    }
    if (isAdmin() && d.simpeg && (!d.simpeg.terhubung || d.simpeg.galat)) html = '<div class="callout bad" style="margin-bottom:14px">' + (d.simpeg.terhubung ? '<b>Sinkron SIMPEG gagal:</b> ' + esc(d.simpeg.galat) : '<b>SIMPEG belum terhubung.</b> Daftar dosen & tendik FT diambil dari SIMPEG — isi ID spreadsheet SIMPEG di <a href="#/master/pengaturan">Master → Pengaturan</a>.') + '</div>' + html;
    setApp(html);
    $('#reload').onclick = function () { busy(this, loadData(true)).then(function () { updateNav(); pgDashboard(); }).catch(gagal); };
  }
  function miniPj(list, kosong, bayar) {
    if (!list.length) return '<div class="empty">' + esc(kosong || 'Tidak ada data.') + '</div>';
    return '<ul class="listmini">' + list.map(function (p) {
      return '<li><a class="grow" href="#/pengajuan/' + p.id + '"><div class="ttl">' + esc(p.judul) + '</div><div class="tiny muted">' + esc(p.nomor) + ' · ' + (bayar ? 'dibayar ' + fmtTgl(p.bayar_tgl) : fmtTgl(p.tanggal)) + ' · ' + p.jml_baris + ' baris</div></a>' +
        '<div style="text-align:right"><div class="money" style="font-weight:700">' + rp(bayar ? p.dibayar : p.bruto) + '</div>' + psBadge(p.status) + '</div></li>';
    }).join('') + '</ul>';
  }

  // ============================== DAFTAR PENGAJUAN ==============================
  ROUTES.pengajuan = function (parts) {
    if (parts[1] === 'baru') return pgEditor(null);
    if (parts[1] === 's') { S.f.pj = Object.assign(fPj(), { grup: parts[2] || '' }); return pgPengajuanList('pengajuan'); }
    if (parts[1] && parts[2] === 'ubah') return pgEditor(parts[1]);
    if (parts[1]) return pgDetail(parts[1]);
    pgPengajuanList('pengajuan');
  };
  ROUTES.persetujuan = function () { if (!isPejabat()) { location.hash = '#/pengajuan'; return; } pgPersetujuan(); };
  ROUTES.pembayaran = function () { pgPengajuanList('pembayaran'); };
  var GRUP = { '': 'Semua', draf: 'Draf & revisi', menunggu: 'Menunggu approval/release', siap: 'Dirilis, belum dikonfirmasi', dibayar: 'Dibayar', tolak: 'Ditolak' };
  function inGrup(p, g) {
    switch (g) {
      case 'draf': return p.status === 'Draf' || p.status === 'Revisi';
      case 'menunggu': return !!MENUNGGU[p.status];
      case 'siap': return !!SIAP_BAYAR[p.status];
      case 'dibayar': return p.status === 'Dibayar' || p.status === 'Dibayar sebagian';
      case 'tolak': return p.status === 'Ditolak';
      default: return true;
    }
  }
  function fPj() { return S.f.pj || (S.f.pj = { grup: '', kategori: '', bulan: '', q: '' }); }
  function pgPengajuanList(mode) {
    var f = mode === 'pembayaran' ? { grup: 'siap', kategori: '', bulan: '', q: (S.f.pb || {}).q || '' } : fPj();
    var judul = mode === 'pembayaran' ? 'Pembayaran' : 'Pengajuan Pembayaran';
    var desk = mode === 'pembayaran' ? 'Usulan yang sudah dirilis Dekan di BNI Direct — periksa hasil transfer lalu konfirmasi per baris' : 'Usulan pengeluaran: honor mengajar, pembimbingan, ujian, tugas, tunjangan, dan belanja lain';
    var html = '<div class="pagehead"><div><h1>' + judul + '</h1><p>' + desk + ' · TA ' + S.tahun + '</p></div><div class="row">' +
      (isAdmin() && mode !== 'pembayaran' ? '<a class="btn primary" href="#/pengajuan/baru">+ Pengajuan baru</a>' : '') +
      '<button class="btn" id="xls">⬇ Excel</button></div></div>';
    html += '<div class="filters">' + (mode === 'pembayaran' ? '' : '<div class="chipset" id="grp">' + Object.keys(GRUP).map(function (k) { return '<button class="chip' + (f.grup === k ? ' on' : '') + '" data-g="' + k + '">' + GRUP[k] + ' <span class="cnt"></span></button>'; }).join('') + '</div>') +
      (mode === 'pembayaran' ? '' : '<select id="fKat"><option value="">Kategori: semua</option>' + S.data.opsi.kategori.map(function (k) { return opt(k, k, f.kategori); }).join('') + '</select>' +
        '<select id="fBln"><option value="">Bulan: semua</option>' + BULAN.map(function (b, i) { return opt(i + 1, b, f.bulan); }).join('') + '</select>') +
      '<input type="search" id="fQ" placeholder="Cari nomor, judul, periode, nama penerima…" value="' + esc(f.q) + '"><span class="count" id="fCount"></span></div>';
    html += '<div class="card" style="padding:0"><div class="tablewrap" style="border:0"><table class="t"><thead><tr><th>Nomor</th><th>Tanggal</th><th>Judul / periode</th><th>Kategori</th><th class="r">Baris</th><th class="r">Bruto</th><th class="r">PPh</th><th class="r">Netto</th>' +
      (mode === 'pembayaran' ? '<th class="r">Sisa bayar</th>' : '') + '<th>Status</th></tr></thead><tbody id="tb"></tbody><tfoot id="tf"></tfoot></table></div></div>';
    setApp(html);
    var rows = [];
    var draw = function () {
      var q = f.q.trim().toLowerCase();
      var base = S.data.pengajuan.filter(function (p) {
        if (f.kategori && katList(p.kategori).indexOf(f.kategori) < 0) return false;
        if (f.bulan && bulanDari(p.tanggal) !== Number(f.bulan)) return false;
        if (q) {
          var hay = (p.nomor + ' ' + p.judul + ' ' + p.periode + ' ' + p.kategori).toLowerCase();
          if (hay.indexOf(q) < 0 && !(S.idx.rinPj[p.id] || []).some(function (r) { return String(r.nama).toLowerCase().indexOf(q) >= 0; })) return false;
        }
        return true;
      });
      $$('#grp .chip').forEach(function (c) { $('.cnt', c).textContent = base.filter(function (p) { return inGrup(p, c.getAttribute('data-g')); }).length; });
      rows = sortBy(base.filter(function (p) { return inGrup(p, f.grup); }), function (p) { return (p.tanggal || '') + p.nomor; }, true);
      $('#fCount').textContent = rows.length + ' pengajuan';
      $('#tb').innerHTML = rows.length ? rows.map(function (p) {
        return '<tr class="click" data-id="' + p.id + '"><td class="nowrap"><b>' + esc(p.nomor) + '</b></td><td style="white-space:nowrap">' + fmtTgl(p.tanggal) + '</td><td><div class="name">' + esc(p.judul) + '</div><div class="tiny">' + esc([p.periode, p.sumber_dana && p.sumber_dana !== 'Fakultas' ? 'Dana ' + p.sumber_dana : '', p.prodi].filter(Boolean).join(' · ')) + '</div></td>' +
          '<td class="small">' + esc(fmtKat(p.kategori)) + '</td><td class="r">' + p.jml_baris + '</td><td class="r money">' + rp(p.bruto) + '</td><td class="r money muted">' + rp(p.pajak) + '</td><td class="r money"><b>' + rp(p.netto) + '</b></td>' +
          (mode === 'pembayaran' ? '<td class="r money"><b>' + rp(p.netto - (p.dibayar || 0)) + '</b></td>' : '') +
          '<td>' + psBadge(p.status) + '<div class="who-wait">' + esc(posisi(p)) + '</div></td></tr>';
      }).join('') : '<tr><td colspan="10" class="empty">' + (mode === 'pembayaran' ? 'Tidak ada pengajuan yang menunggu pembayaran.' : 'Tidak ada pengajuan yang cocok.') + '</td></tr>';
      $('#tf').innerHTML = rows.length > 1 ? '<tr><td colspan="5" class="r"><b>Jumlah</b></td><td class="r money"><b>' + rp(sum(rows, function (p) { return p.bruto; })) + '</b></td><td class="r money">' + rp(sum(rows, function (p) { return p.pajak; })) + '</td><td class="r money"><b>' + rp(sum(rows, function (p) { return p.netto; })) + '</b></td>' +
        (mode === 'pembayaran' ? '<td class="r money"><b>' + rp(sum(rows, function (p) { return p.netto - (p.dibayar || 0); })) + '</b></td>' : '') + '<td></td></tr>' : '';
      $$('#tb tr[data-id]').forEach(function (tr) { tr.onclick = function () { location.hash = '#/pengajuan/' + tr.getAttribute('data-id'); }; });
    };
    $$('#grp .chip').forEach(function (c) { c.onclick = function () { f.grup = c.getAttribute('data-g'); $$('#grp .chip').forEach(function (x) { x.classList.toggle('on', x === c); }); draw(); }; });
    if ($('#fKat')) $('#fKat').onchange = function () { f.kategori = this.value; draw(); };
    if ($('#fBln')) $('#fBln').onchange = function () { f.bulan = this.value; draw(); };
    $('#fQ').oninput = debounce(function () { f.q = $('#fQ').value; if (mode === 'pembayaran') S.f.pb = { q: f.q }; draw(); }, 200);
    $('#xls').onclick = function () {
      unduhExcel('Pengajuan_' + S.tahun + '.xlsx', [{ name: 'Pengajuan', rows: [['Nomor', 'Tanggal', 'Judul', 'Periode', 'Kategori', 'Sumber dana', 'Prodi', 'Baris', 'Bruto', 'PPh', 'Netto', 'Dibayar', 'Status', 'Diverifikasi', 'Disetujui', 'Tanggal bayar']]
        .concat(rows.map(function (p) { return [p.nomor, p.tanggal, p.judul, p.periode, p.kategori, p.sumber_dana, p.prodi, p.jml_baris, p.bruto, p.pajak, p.netto, p.dibayar || 0, lblStatus(p.status), p.verif_oleh, p.setuju_oleh, p.bayar_tgl]; })) }]);
    };
    draw();
  }

  function pgPersetujuan() {
    var pj = S.data.pengajuan;
    var my = sortBy(pj.filter(menungguSaya), function (p) { return p.diajukan_tgl; });
    var lain = isDekan() ? pj.filter(function (p) { return p.status === 'Diajukan' && !menungguSaya(p); }) : pj.filter(function (p) { return p.status === 'Diverifikasi'; });
    var riw = sortBy(pj.filter(function (p) { return (p.riwayat || []).some(function (h) { return h.u === S.user.nama && /Disetujui|Diverifikasi|Ditolak|revisi/.test(h.a); }); }), function (p) { return p.diperbarui; }, true).slice(0, 15);
    var alurTxt = { 'WD2-Dekan': 'bendahara pengeluaran membuat usulan → Wakil Dekan II approve → Dekan release (sama dengan BNI Direct)' + (peng().batas_dekan ? ' · nominal ≤ ' + rp(peng().batas_dekan) + ' cukup WD II' : ''), WD2: 'Cukup disetujui Wakil Dekan II', Dekan: 'Langsung release Dekan' }[peng().alur || 'WD2-Dekan'];
    var tbl = function (list, aksi) {
      if (!list.length) return '<div class="empty">Tidak ada.</div>';
      return '<div class="tablewrap"><table class="t"><thead><tr><th>Nomor</th><th>Judul</th><th>Diajukan</th><th class="r">Baris</th><th class="r">Bruto</th><th class="r">Netto</th><th>Status</th>' + (aksi ? '<th></th>' : '') + '</tr></thead><tbody>' +
        list.map(function (p) {
          return '<tr class="click" data-id="' + p.id + '"><td><b>' + esc(p.nomor) + '</b></td><td><div class="name">' + esc(p.judul) + '</div><div class="tiny">' + esc([fmtKat(p.kategori), p.periode].filter(Boolean).join(' · ')) + '</div></td><td class="small">' + fmtWaktu(p.diajukan_tgl) + '</td>' +
            '<td class="r">' + p.jml_baris + '</td><td class="r money">' + rp(p.bruto) + '</td><td class="r money"><b>' + rp(p.netto) + '</b></td><td>' + psBadge(p.status) + '</td>' +
            (aksi ? '<td class="r" style="white-space:nowrap"><button class="btn sm" data-lihat="' + p.id + '">Periksa</button> <button class="btn sm primary" data-ok="' + p.id + '">' + labelAksi(p) + '</button></td>' : '') + '</tr>';
        }).join('') + '</tbody></table></div>';
    };
    setApp('<div class="pagehead"><div><h1>' + (isDekan() ? 'Release' : 'Approval') + ' pengeluaran</h1><p>' + esc(S.user.jabatan || '') + ' · Alur: ' + esc(alurTxt) + '</p></div></div>' +
      '<div class="card"><h2>Menunggu keputusan Anda <span class="badge">' + my.length + '</span></h2><div class="sub">Klik baris untuk memeriksa rincian penerima sebelum memutuskan</div>' + tbl(my, true) + '</div>' +
      (lain.length ? '<div class="card"><h2>' + (isDekan() ? 'Masih di Wakil Dekan II' : 'Menunggu Dekan') + '</h2><div class="sub">' + (isDekan() ? 'Dekan tetap dapat langsung memutuskan dari halaman rincian.' : 'Sudah Anda verifikasi.') + '</div>' + tbl(lain, false) + '</div>' : '') +
      '<div class="card"><h2>Riwayat keputusan Anda</h2>' + tbl(riw, false) + '</div>');
    $$('tr[data-id]').forEach(function (tr) { tr.onclick = function (e) { if (e.target.closest('button')) return; location.hash = '#/pengajuan/' + tr.getAttribute('data-id'); }; });
    $$('[data-lihat]').forEach(function (b) { b.onclick = function () { location.hash = '#/pengajuan/' + b.getAttribute('data-lihat'); }; });
    $$('[data-ok]').forEach(function (b) {
      b.onclick = function () {
        var p = S.idx.pj[b.getAttribute('data-ok')];
        konfirmasi(labelAksi(p) + ' ' + p.nomor + '?', '<p><b>' + esc(p.judul) + '</b><br>' + p.jml_baris + ' baris · bruto ' + rp(p.bruto) + ' · ditransfer ' + rp(p.netto) + '</p><p class="muted small">Disarankan memeriksa rincian penerima terlebih dahulu. ' + (isDekan() ? 'Lakukan juga release di BNI Direct.' : 'Lakukan juga approval di BNI Direct.') + '</p>', labelAksi(p)).then(function (y) {
          if (!y) return;
          busy(b, api('prosesPengajuan', { id: p.id, aksi: 'setujui', versi: (p.riwayat || []).length })).then(function (r) { toast(p.nomor + ' → ' + r.status); return refresh(); }).catch(gagal);
        });
      };
    });
  }

  // ============================== RINCIAN PENGAJUAN ==============================
  function pgDetail(id) {
    setApp('<div class="boot">Memuat pengajuan…</div>');
    api('detailPengajuan', { id: id }).then(function (r) { drawDetail(r.pengajuan, r.rincian); }).catch(function (e) { setApp('<div class="card empty">' + esc(e.message) + '<br><br><a class="btn" href="#/pengajuan">Kembali</a></div>'); });
  }
  function stepper(p) {
    var alur = peng().alur || 'WD2-Dekan';
    var steps = [{ k: 'buat', b: 'Dibuat', t: fmtTgl(p.dibuat_tgl) }, { k: 'aju', b: 'Diajukan', t: p.diajukan_tgl ? fmtTgl(p.diajukan_tgl) : '' }];
    if (alur !== 'Dekan') steps.push({ k: 'wd', b: 'Approval WD II', t: p.verif_tgl ? fmtTgl(p.verif_tgl) : '' });
    if (alur !== 'WD2') steps.push({ k: 'dk', b: 'Release Dekan', t: p.setuju_tgl && (alur === 'Dekan' || p.setuju_oleh !== p.verif_oleh) ? fmtTgl(p.setuju_tgl) : '' });
    steps.push({ k: 'bayar', b: 'Transfer terkonfirmasi', t: p.bayar_tgl ? fmtTgl(p.bayar_tgl) : '' });
    var lvl = { Draf: 1, Revisi: 1, Ditolak: 1, Diajukan: 2, Diverifikasi: 3, Disetujui: steps.length - 1, 'Dibayar sebagian': steps.length - 1, Dibayar: steps.length }[p.status] || 1;
    if (alur === 'Dekan' && p.status === 'Diverifikasi') lvl = 2;
    if (p.status === 'Disetujui' && alur === 'WD2-Dekan' && !p.setuju_tgl) lvl = 3;
    return '<div class="steps">' + steps.map(function (s, i) {
      var cls = i < lvl ? 'done' : (i === lvl ? 'cur' : '');
      if ((p.status === 'Ditolak' || p.status === 'Revisi') && i === 1) cls = 'bad';
      return '<div class="s ' + cls + '"><i></i><b>' + esc(s.b) + '</b>' + esc(s.t || (cls === 'cur' ? 'sekarang' : '')) + '</div>';
    }).join('') + '</div>';
  }
  function drawDetail(p, rin) {
    var bisaUbah = isAdmin() && (p.status === 'Draf' || p.status === 'Revisi');
    var bisaUbahAju = isAdmin() && (p.status === 'Diajukan' || p.status === 'Diverifikasi');
    var bisaBayar = isAdmin() && (p.status === 'Disetujui' || p.status === 'Dibayar sebagian' || p.status === 'Dibayar');
    var dibayar = rin.filter(function (r) { return r.status_bayar === 'Dibayar'; });
    var tanpaRek = rin.filter(function (r) { return !r.no_rek && r.status_bayar !== 'Dibayar'; });
    var html = '<div class="pagehead"><div><div class="small"><a href="#/pengajuan">← Pengajuan</a></div><h1>' + esc(p.judul) + '</h1>' +
      '<p>' + esc(p.nomor) + ' · ' + fmtTglPanjang(p.tanggal) + ' · ' + esc(fmtKat(p.kategori)) + (p.periode ? ' · ' + esc(p.periode) : '') + ' · Dana ' + esc(p.sumber_dana || 'Fakultas') + (p.prodi ? ' · ' + esc(PRODI[p.prodi] || p.prodi) : '') + '</p></div>' +
      '<div class="row">' + psBadge(p.status) +
      (bisaUbah ? '<a class="btn" href="#/pengajuan/' + p.id + '/ubah">✎ Ubah</a><button class="btn primary" id="ajukan">Ajukan ke pejabat</button>' : '') +
      (bisaUbahAju ? '<a class="btn" href="#/pengajuan/' + p.id + '/ubah" title="Usulan belum dirilis Dekan, masih bisa diubah. Perubahan dikirim ulang ke pejabat.">✎ Ubah</a>' : '') +
      (isAdmin() ? '<button class="btn" id="salin">⧉ Salin</button>' : '') +
      (isAdmin() && ['Draf', 'Revisi', 'Ditolak'].indexOf(p.status) >= 0 ? '<button class="btn danger" id="hapus">Hapus</button>' : '') +
      '<button class="btn" id="cetak">🖨 Daftar pembayaran</button>' + (dibayar.length ? '<button class="btn" id="slip">🖨 Slip</button>' : '') + '<button class="btn" id="xls">⬇ Excel</button></div></div>';
    html += '<div class="card">' + stepper(p) + '</div>';
    if (p.status === 'Revisi' || p.status === 'Ditolak') {
      var last = (p.riwayat || []).filter(function (h) { return /revisi|Ditolak/.test(h.a); }).pop();
      if (last) html += '<div class="callout ' + (p.status === 'Ditolak' ? 'bad' : '') + '" style="margin-top:16px"><b>' + esc(last.a) + ' oleh ' + esc(last.u) + '</b> (' + fmtWaktu(last.w) + '): ' + esc(last.c) + '</div>';
    }
    if (bisaMemutus(p)) {
      var lbl = labelAksi(p);
      var lompat = isDekan() && p.status === 'Diajukan' && (peng().alur || 'WD2-Dekan') !== 'Dekan';
      html += '<div class="card decide"><h2>Keputusan ' + esc(S.user.jabatan || 'pejabat') + '</h2>' +
        '<p class="small">' + (isDekan() ? 'Release di SIMKEU dicatat sebagai persetujuan akhir. Lakukan juga <b>release</b> transaksi ini di BNI Direct.' : 'Lakukan juga <b>approval</b> transaksi ini di BNI Direct.') + '</p>' +
        (lompat ? '<p class="small">Usulan ini belum disetujui Wakil Dekan II. Bila Anda melakukan release sekarang, approval WD II dilewati dan tercatat di riwayat.</p>' : '') +
        '<label class="f">Catatan (wajib bila dikembalikan/ditolak)<textarea id="cat" placeholder="mis. volume SKS sudah sesuai jadwal"></textarea></label>' +
        '<div class="row" style="margin-top:10px"><button class="btn primary" id="okBtn">✓ ' + lbl + '</button><button class="btn" id="revBtn">↩ Kembalikan untuk revisi</button><button class="btn danger" id="tolakBtn">✕ Tolak</button>' +
        '<span class="spacer"></span><span class="small muted">Total dibayarkan: <b class="money">' + rp(p.netto) + '</b> kepada ' + jmlPenerima(rin) + ' penerima</span></div></div>';
    }
    html += '<div class="tiles" style="margin-top:16px">' +
      '<div class="tile"><div class="v money">' + rp(p.bruto) + '</div><div class="l">Jumlah bruto</div><div class="d">' + p.jml_baris + ' baris · ' + jmlPenerima(rin) + ' penerima</div></div>' +
      '<div class="tile"><div class="v money">' + rp(p.pajak) + '</div><div class="l">Potongan PPh</div><div class="d">disetor ke kas negara</div></div>' +
      '<div class="tile accent"><div class="v money">' + rp(p.netto) + '</div><div class="l">Dibayarkan (netto)</div><div class="d">' + esc(terbilang(p.netto)) + '</div></div>' +
      '<div class="tile ' + (p.status === 'Dibayar' ? 'good' : '') + '"><div class="v money">' + rp(p.dibayar || 0) + '</div><div class="l">Sudah dibayar</div><div class="d">' + dibayar.length + ' dari ' + rin.length + ' baris' + (p.bayar_tgl ? ' · ' + fmtTgl(p.bayar_tgl) : '') + '</div></div></div>';
    var bisaFile = isAdmin() && ['Draf', 'Revisi', 'Diajukan', 'Diverifikasi', 'Disetujui', 'Dibayar sebagian'].indexOf(p.status) >= 0;
    if (bisaFile) {
      html += '<div class="card" style="border-left:4px solid var(--good)"><h2>BNI Direct</h2><div class="sub">' +
        (bisaBayar ? 'Usulan sudah dirilis Dekan. Periksa status transfer di BNI Direct, lalu konfirmasi baris yang berhasil (atau tandai gagal).' : 'Unggah file ini di BNI Direct (maker) agar WD II dapat approve dan Dekan release transaksi yang sama.') + '</div>' +
        (tanpaRek.length ? '<div class="callout bad" style="margin-bottom:10px">' + tanpaRek.length + ' baris belum memiliki nomor rekening: ' + esc(uniq(tanpaRek.map(function (r) { return namaPendek(r.nama); })).join(', ')) + '. Lengkapi di Master → Penerima atau bayar tunai.</div>' : '') +
        '<div class="row"><button class="btn" id="trfCsv">⬇ File BNI Direct (CSV)</button><button class="btn" id="trf">⬇ File BNI Direct (Excel)</button>' + (bisaBayar && p.status !== 'Dibayar' ? '<button class="btn primary" id="bayar">✓ Konfirmasi hasil transfer…</button>' : '') +
        '<span class="tiny muted">Rekening sumber: ' + esc((peng().operasional_bank || 'BNI') + ' ' + (peng().operasional_rek || '(atur di Pengaturan)')) + ' · urutan kolom: ' + esc(peng().bni_kolom || '') + '</span></div></div>';
    } else if (bisaBayar) {
      html += '<div class="card"><div class="row"><span class="muted small">Pembayaran selesai. Koreksi status per baris (mis. transfer dikembalikan bank) tetap bisa dilakukan.</span><span class="spacer"></span><button class="btn sm" id="bayar">Koreksi pembayaran…</button></div></div>';
    }
    // tabel rincian
    var byPen = groupBy(rin, function (r) { return r.penerima_id || r.nama; });
    html += '<div class="card"><h2>Rincian pembayaran <span class="row"><label class="check small" style="padding:0"><input type="checkbox" id="grpPen"> kelompokkan per penerima</label></span></h2><div class="tablewrap"><table class="t"><thead><tr><th>No</th><th>Penerima</th><th>Akun / uraian</th><th class="r">Volume</th><th class="r">Tarif</th><th class="r">Bruto</th><th class="r">PPh</th><th class="r">Netto</th><th>Rekening</th><th>Bayar</th></tr></thead><tbody id="rinTb"></tbody>' +
      '<tfoot><tr><td colspan="5" class="r"><b>Jumlah</b></td><td class="r money"><b>' + rp(p.bruto) + '</b></td><td class="r money">' + rp(p.pajak) + '</td><td class="r money"><b>' + rp(p.netto) + '</b></td><td colspan="2"></td></tr></tfoot></table></div></div>';
    var ring = ringkasKelompok(rin, p.kategori, function (r) { return Number(r.bruto || 0); });
    if (ring && katDariRincian(rin, p.kategori).length + uniq(rin.map(function (r) { return (S.idx.akun[r.akun_kode] || {}).kelompok; })).length > 2) html += '<div class="card"><h2>Ringkasan per kategori & kelompok tarif</h2><div class="tablewrap">' + ring + '</div></div>';
    var ubahTerakhir = (p.riwayat || []).filter(function (h) { return h.a === 'Diubah setelah diajukan'; }).pop();
    if (ubahTerakhir && (p.status === 'Diajukan' || p.status === 'Diverifikasi')) html = html.replace('<div class="card">' + stepper(p) + '</div>', '<div class="card">' + stepper(p) + '</div><div class="callout warn" style="margin-top:16px"><b>Diubah admin setelah diajukan</b> · ' + esc(ubahTerakhir.u) + ' · ' + fmtWaktu(ubahTerakhir.w) + (ubahTerakhir.c ? ': ' + esc(ubahTerakhir.c) : '') + '</div>');
    html += '<div class="grid g2"><div class="card"><h2>Riwayat</h2><ul class="timeline">' + (p.riwayat || []).slice().reverse().map(function (h) {
      return '<li><b>' + esc(h.a) + '</b> · ' + esc(h.u) + (h.j ? ' <span class="tiny muted">(' + esc(h.j) + ')</span>' : '') + '<div class="w">' + fmtWaktu(h.w) + '</div>' + (h.c ? '<div class="c">' + esc(h.c) + '</div>' : '') + '</li>';
    }).join('') + '</ul></div><div class="card"><h2>Keterangan</h2><dl class="kv">' +
      '<dt>Dibuat oleh</dt><dd>' + esc(p.dibuat_oleh) + ' · ' + fmtWaktu(p.dibuat_tgl) + '</dd>' +
      '<dt>Approval WD II</dt><dd>' + (p.verif_oleh ? esc(p.verif_oleh) + ' · ' + fmtWaktu(p.verif_tgl) : '–') + '</dd>' +
      '<dt>Release Dekan</dt><dd>' + (p.setuju_oleh ? esc(p.setuju_oleh) + ' · ' + fmtWaktu(p.setuju_tgl) : '–') + '</dd>' +
      '<dt>Pembayaran</dt><dd>' + (p.bayar_tgl ? fmtTgl(p.bayar_tgl) + ' · ' + esc(p.metode || '') + (p.ref_bayar ? ' · ref ' + esc(p.ref_bayar) : '') : '–') + '</dd>' +
      '<dt>Catatan</dt><dd>' + (p.catatan ? esc(p.catatan) : '–') + '</dd></dl></div></div>';
    setApp(html);
    var drawRin = function () {
      var grp = $('#grpPen').checked;
      var list = grp ? [].concat.apply([], Object.keys(byPen).map(function (k) { return byPen[k]; })) : rin;
      var out = '', lastPen = null;
      list.forEach(function (r) {
        var k = r.penerima_id || r.nama;
        if (grp && k !== lastPen) {
          var g = byPen[k];
          out += '<tr><td colspan="5" style="background:#f7f9fb"><b>' + esc(r.nama) + '</b> <span class="tiny muted">' + esc(r.npp || '') + '</span></td><td class="r money" style="background:#f7f9fb"><b>' + rp(sum(g, function (x) { return x.bruto; })) + '</b></td><td class="r money" style="background:#f7f9fb">' + rp(sum(g, function (x) { return x.pajak; })) + '</td><td class="r money" style="background:#f7f9fb"><b>' + rp(sum(g, function (x) { return x.netto; })) + '</b></td><td colspan="2" style="background:#f7f9fb"></td></tr>';
          lastPen = k;
        }
        var pn = S.idx.pen[r.penerima_id];
        out += '<tr><td>' + r.no + '</td><td>' + (grp ? '' : '<div class="name">' + esc(r.nama) + '</div><div class="tiny">' + esc([r.npp, pn ? (pn.jad ? pn.jad : '') + (pn.pendidikan ? ' ' + pn.pendidikan : '') : ''].filter(Boolean).join(' · ')) + '</div>') + '</td>' +
          '<td><div class="small">' + esc(r.uraian) + '</div><div class="tiny muted">' + esc(r.akun_kode) + (r.ket ? ' · ' + esc(r.ket) : '') + '</div></td>' +
          '<td class="r" style="white-space:nowrap">' + num(r.volume) + (r.pengali !== 1 ? ' × ' + num(r.pengali) : '') + '<div class="tiny muted">' + esc(r.satuan || '') + '</div></td><td class="r money">' + rp(r.tarif) + '</td><td class="r money">' + rp(r.bruto) + '</td>' +
          '<td class="r money muted">' + (r.pajak ? rp(r.pajak) + '<div class="tiny">' + num(r.pajak_persen) + '%</div>' : '–') + '</td><td class="r money"><b>' + rp(r.netto) + '</b></td>' +
          '<td class="small">' + (r.no_rek ? esc(r.bank) + '<div class="tiny">' + esc(r.no_rek) + '</div>' : '<span class="warnline">–</span>') + '</td>' +
          '<td>' + (r.status_bayar ? '<span class="' + psClass(r.status_bayar) + '">' + esc(r.status_bayar) + '</span><div class="tiny muted">' + (r.tgl_bayar ? fmtTgl(r.tgl_bayar) : esc(r.ket || '')) + '</div>' : '<span class="tiny muted">belum</span>') + '</td></tr>';
      });
      $('#rinTb').innerHTML = out;
    };
    $('#grpPen').onchange = drawRin; drawRin();
    var done = function (msg) { return function () { toast(msg); return refresh(); }; };
    if ($('#ajukan')) $('#ajukan').onclick = function () {
      var b = this;
      konfirmasi('Ajukan ' + p.nomor + '?', '<p>Pengajuan akan dikirim ke pejabat untuk ' + ((peng().alur || 'WD2-Dekan') === 'Dekan' ? 'disetujui Dekan' : 'diverifikasi Wakil Dekan II') + '. Selama belum dirilis Dekan, admin masih bisa mengubahnya; setiap perubahan dikirim ulang ke pejabat (approval WD II diulang).</p><p><b>' + rp(p.netto) + '</b> netto kepada ' + jmlPenerima(rin) + ' penerima.</p>', 'Ajukan').then(function (y) {
        if (y) busy(b, api('ajukanPengajuan', { id: p.id })).then(done('Pengajuan dikirim ke pejabat.')).catch(gagal);
      });
    };
    if ($('#salin')) $('#salin').onclick = function () {
      var m = modal('<h2>Salin pengajuan</h2><p class="muted">Membuat draf baru dengan penerima, akun, volume, dan tarif yang sama — cocok untuk honor/tunjangan bulanan. Rekening diambil ulang dari data penerima terbaru.</p><div class="form" style="grid-template-columns:1fr"><label class="f">Judul baru<input id="sJ" value="' + esc(p.judul) + '"></label><label class="f">Periode<input id="sP" value="' + esc(p.periode || '') + '" placeholder="mis. November 2026"></label></div><div class="actions"><button class="btn" data-close>Batal</button><button class="btn primary" id="sGo">Salin</button></div>');
      $('#sGo', m.el).onclick = function () { busy(this, api('salinPengajuan', { id: p.id, judul: $('#sJ', m.el).value, periode: $('#sP', m.el).value })).then(function (n) { m.close(); toast('Draf ' + n.nomor + ' dibuat.'); return loadData(true).then(function () { location.hash = '#/pengajuan/' + n.id + '/ubah'; }); }).catch(gagal); };
    };
    if ($('#hapus')) $('#hapus').onclick = function () {
      var b = this;
      konfirmasi('Hapus ' + p.nomor + '?', 'Pengajuan dan seluruh rinciannya akan dihapus permanen.', 'Hapus', true).then(function (y) {
        if (y) busy(b, api('hapusPengajuan', { id: p.id })).then(function () { toast('Pengajuan dihapus.'); return loadData(true).then(function () { location.hash = '#/pengajuan'; }); }).catch(gagal);
      });
    };
    var proses = function (aksi, btn) {
      var cat = $('#cat').value.trim();
      if (aksi !== 'setujui' && !cat) { $('#cat').focus(); return toast('Tuliskan catatan untuk admin.', true); }
      var go = function () { busy(btn, api('prosesPengajuan', { id: p.id, aksi: aksi, catatan: cat, versi: (p.riwayat || []).length })).then(function (r) { toast(p.nomor + ' → ' + r.status); return refresh(); }).catch(gagal); };
      if (aksi === 'tolak') konfirmasi('Tolak pengajuan?', 'Pengajuan yang ditolak tidak dapat diajukan ulang (admin perlu membuat pengajuan baru).', 'Tolak', true).then(function (y) { if (y) go(); });
      else go();
    };
    if ($('#okBtn')) { $('#okBtn').onclick = function () { proses('setujui', this); }; $('#revBtn').onclick = function () { proses('kembalikan', this); }; $('#tolakBtn').onclick = function () { proses('tolak', this); }; }
    $('#cetak').onclick = function () { cetakDaftar(p, rin); };
    if ($('#slip')) $('#slip').onclick = function () { cetakSlip(p, dibayar); };
    $('#xls').onclick = function () {
      unduhExcel(p.nomor + '.xlsx', [{ name: 'Rincian', rows: [['No', 'Nama', 'NPP', 'Kode akun', 'Uraian', 'Volume', 'Pengali', 'Satuan', 'Tarif', 'Bruto', 'PPh %', 'PPh', 'Netto', 'Bank', 'No rekening', 'Atas nama', 'Status bayar', 'Tgl bayar', 'Ref']]
        .concat(rin.map(function (r) { return [r.no, r.nama, r.npp, r.akun_kode, r.uraian, r.volume, r.pengali, r.satuan, r.tarif, r.bruto, r.pajak_persen, r.pajak, r.netto, r.bank, r.no_rek, r.atas_nama, r.status_bayar, r.tgl_bayar, r.ref_bayar]; })) }]);
    };
    if ($('#trf')) { $('#trf').onclick = function () { fileTransfer(p, rin, 'xlsx'); }; $('#trfCsv').onclick = function () { fileTransfer(p, rin, 'csv'); }; }
    if ($('#bayar')) $('#bayar').onclick = function () { formBayar(p, rin); };
  }
  function labelAksi(p) { return isDekan() ? 'Release' : (p.status === 'Diajukan' ? 'Approve' : 'Setujui'); }
  function uniq(a) { var m = {}; return a.filter(function (x) { if (m[x]) return false; m[x] = 1; return true; }); }
  function jmlPenerima(rin) { return uniq(rin.map(function (r) { return r.penerima_id || r.nama; })).length; }

  // ---------- transfer & pembayaran ----------
  function grupTransfer(rin) {
    var g = {};
    rin.filter(function (r) { return r.status_bayar !== 'Dibayar'; }).forEach(function (r) {
      var pn = S.idx.pen[r.penerima_id];
      var bank = (pn && pn.no_rek ? pn.bank : r.bank) || '', rek = (pn && pn.no_rek ? pn.no_rek : r.no_rek) || '', an = (pn && pn.no_rek ? (pn.atas_nama || pn.nama) : r.atas_nama) || r.nama;
      var k = rek ? bank + '|' + rek : 'tanpa|' + (r.penerima_id || r.nama);
      if (!g[k]) g[k] = { nama: r.nama, npp: r.npp, bank: bank, rek: rek, an: an, email: r.email, jumlah: 0, n: 0 };
      g[k].jumlah += Number(r.netto); g[k].n++;
    });
    return Object.keys(g).map(function (k) { return g[k]; });
  }
  var KOLOM_BNI = {
    no: { label: 'No', val: function (x, i) { return i + 1; } },
    no_rek: { label: 'Rekening Tujuan', val: function (x) { return x.rek; } },
    nama_rek: { label: 'Nama Pemilik Rekening', val: function (x) { return x.an; } },
    nama: { label: 'Nama Penerima', val: function (x) { return x.nama; } },
    nominal: { label: 'Nominal', val: function (x) { return x.jumlah; } },
    bank: { label: 'Bank Tujuan', val: function (x) { return x.bank; } },
    kode_bank: { label: 'Kode Bank', val: function (x) { return kodeBank(x.bank); } },
    jenis: { label: 'Jenis Transfer', val: function (x) { return /BNI/i.test(x.bank) ? 'INHOUSE' : 'ONLINE'; } },
    berita: { label: 'Berita', val: function (x, i, p, b) { return b; } },
    email: { label: 'Email', val: function (x) { return x.email || ''; } },
    npp: { label: 'NPP', val: function (x) { return x.npp || ''; } },
    ref: { label: 'Referensi', val: function (x, i, p) { return p.nomor + '-' + (i + 1); } },
    rek_sumber: { label: 'Rekening Sumber', val: function () { return peng().operasional_rek || ''; } },
    mata_uang: { label: 'Mata Uang', val: function () { return 'IDR'; } }
  };
  function fileTransfer(p, rin, fmt) {
    var g = grupTransfer(rin);
    var ok = g.filter(function (x) { return x.rek; }), tanpa = g.filter(function (x) { return !x.rek; });
    var berita = (p.nomor + ' ' + p.judul).replace(/[^\w .\/-]/g, ' ').replace(/\s+/g, ' ').slice(0, 35).trim();
    var gp = peng();
    var cols = String(gp.bni_kolom || 'no_rek,nama_rek,nominal,bank,kode_bank,berita,email').split(',').map(function (x) { return x.trim(); }).filter(function (x) { return KOLOM_BNI[x]; });
    var head = cols.map(function (c) { return KOLOM_BNI[c].label; });
    var rows = ok.map(function (x, i) { return cols.map(function (c) { return KOLOM_BNI[c].val(x, i, p, berita); }); });
    var nama = 'BNIDirect_' + p.nomor;
    var withHead = gp.bni_header !== false && gp.bni_header !== 'FALSE';
    if (fmt === 'csv') {
      var sep = gp.bni_pemisah === ';' ? ';' : (gp.bni_pemisah === 'tab' ? '\t' : ',');
      var csv = (withHead ? [head] : []).concat(rows).map(function (r) { return r.map(function (c) { c = String(c == null ? '' : c); return c.indexOf(sep) >= 0 || /["\n]/.test(c) ? '"' + c.replace(/"/g, '""') + '"' : c; }).join(sep); }).join('\r\n');
      unduhTeks(nama + '.csv', csv);
    } else {
      var sheets = [{ name: 'Transfer', rows: (withHead ? [head] : []).concat(rows) }, { name: 'Ringkasan', rows: [['Usulan', p.nomor + ' ' + p.judul], ['Jumlah transfer', ok.length], ['Total', sum(ok, function (x) { return x.jumlah; })], ['Rekening sumber', (gp.operasional_bank || 'BNI') + ' ' + (gp.operasional_rek || '') + ' a.n. ' + (gp.operasional_an || '')]] }];
      if (tanpa.length) sheets.push({ name: 'Tanpa rekening', rows: [['Nama', 'NPP', 'Jumlah (Rp)', 'Keterangan']].concat(tanpa.map(function (x) { return [x.nama, x.npp || '', x.jumlah, 'Lengkapi rekening atau bayar tunai']; })) });
      unduhExcel(nama + '.xlsx', sheets);
    }
    toast(ok.length + ' transfer · ' + rp(sum(ok, function (x) { return x.jumlah; })) + (tanpa.length ? ' · ' + tanpa.length + ' penerima tanpa rekening' : ''), !!tanpa.length);
  }
  function formBayar(p, rin) {
    var belum = rin.filter(function (r) { return r.status_bayar !== 'Dibayar'; });
    var html = '<h2>Konfirmasi hasil transfer · ' + esc(p.nomor) + '</h2><p class="muted small">Cocokkan dengan status transaksi di BNI Direct. Centang baris yang sudah berhasil ditransfer/dibayarkan. Baris yang ditolak bank dapat ditandai <b>Gagal</b> agar dibayar ulang setelah rekening diperbaiki.</p>' +
      '<div class="formgrid2"><label class="f">Tanggal bayar<input type="date" id="bT" value="' + today() + '"></label><label class="f">Metode<select id="bM">' + S.data.opsi.metode.map(function (m) { return opt(m, m, 'Transfer'); }).join('') + '</select></label>' +
      '<label class="f">No. referensi / bukti transfer<input id="bR" placeholder="mis. nomor referensi CMS bank"></label><label class="f">Keterangan (untuk Gagal)<input id="bK" placeholder="mis. rekening tidak aktif"></label></div>' +
      '<div class="row" style="margin:12px 0 6px"><label class="check" style="padding:0"><input type="checkbox" id="bAll" checked> pilih semua yang belum dibayar</label><span class="spacer"></span><span class="small" id="bSum"></span></div>' +
      '<div class="picklist">' + rin.map(function (r) {
        var sudah = r.status_bayar === 'Dibayar';
        return '<label><input type="checkbox" class="bc" value="' + r.id + '"' + (sudah ? '' : ' checked') + ' data-n="' + r.netto + '"><span><b>' + esc(r.nama) + '</b><br><span class="tiny muted">' + esc(r.uraian) + '</span></span><span class="tiny"><b class="money">' + rp(r.netto) + '</b><br>' + (r.no_rek ? esc(r.bank + ' ' + r.no_rek) : '<span class="warnline">tanpa rekening</span>') + (r.status_bayar ? '<br><span class="' + psClass(r.status_bayar) + '">' + esc(r.status_bayar) + '</span>' : '') + '</span></label>';
      }).join('') + '</div>' +
      '<label class="check"><input type="checkbox" id="bE" checked> Kirim email pemberitahuan/slip ke penerima yang punya email</label>' +
      '<div class="actions"><button class="btn" data-close>Batal</button><button class="btn danger" id="bGagal">Tandai gagal</button><button class="btn" id="bBelum" title="Kembalikan ke belum dibayar">Batalkan status</button><button class="btn primary" id="bGo">✓ Tandai dibayar</button></div>';
    var m = modal(html, { wide: true, noFocus: true });
    var upd = function () { var c = $$('.bc:checked', m.el); $('#bSum', m.el).innerHTML = c.length + ' baris · <b class="money">' + rp(sum(c, function (x) { return x.getAttribute('data-n'); })) + '</b>'; };
    $$('.bc', m.el).forEach(function (c) { c.onchange = upd; }); upd();
    $('#bAll', m.el).onchange = function () { var on = this.checked; $$('.bc', m.el).forEach(function (c) { var r = rin.find(function (x) { return x.id === c.value; }); c.checked = on && r.status_bayar !== 'Dibayar'; }); upd(); };
    var kirim = function (status, btn) {
      var ids = $$('.bc:checked', m.el).map(function (c) { return c.value; });
      if (!ids.length) return toast('Pilih baris terlebih dahulu.', true);
      if (status === 'Gagal' && !$('#bK', m.el).value.trim()) return toast('Isi keterangan gagal.', true);
      busy(btn, api('bayarPengajuan', { id: p.id, rincian_ids: ids, status: status, tanggal: $('#bT', m.el).value, metode: $('#bM', m.el).value, ref: $('#bR', m.el).value, ket: $('#bK', m.el).value, kirim_email: status === 'Dibayar' && $('#bE', m.el).checked }))
        .then(function (r) { m.close(); toast(r.pengajuan.nomor + ' → ' + r.pengajuan.status + (r.emailTerkirim ? ' · ' + r.emailTerkirim + ' email terkirim' : '')); return refresh(); }).catch(gagal);
    };
    $('#bGo', m.el).onclick = function () { kirim('Dibayar', this); };
    $('#bGagal', m.el).onclick = function () { kirim('Gagal', this); };
    $('#bBelum', m.el).onclick = function () { kirim('', this); };
    if (!belum.length) $('#bAll', m.el).checked = false;
  }

  // ---------- cetak ----------
  function bukaCetak(judul, body) {
    var w = window.open('', '_blank');
    if (!w) return toast('Izinkan pop-up untuk mencetak.', true);
    w.document.write('<!DOCTYPE html><html lang="id"><head><meta charset="utf-8"><title>' + esc(judul) + '</title><style>' +
      'body{font-family:Arial,Helvetica,sans-serif;font-size:11px;color:#000;margin:18px}h1{font-size:15px;margin:0}h2{font-size:13px;margin:4px 0}.kop{display:flex;justify-content:space-between;align-items:flex-end;border-bottom:2px solid #000;padding-bottom:6px;margin-bottom:10px}' +
      'table{width:100%;border-collapse:collapse}th,td{border:1px solid #444;padding:3px 5px;vertical-align:top}th{background:#eee}td.r,th.r{text-align:right}.nb td{border:0;padding:2px 4px}.ttd{display:flex;justify-content:space-between;gap:20px;margin-top:22px;text-align:center}.ttd div{flex:1}.ttd .sp{height:58px}' +
      '.slip{border:1px dashed #555;padding:10px 12px;margin-bottom:12px;page-break-inside:avoid}.muted{color:#555}@media print{body{margin:8mm}.np{display:none}}</style></head><body>' +
      '<div class="np" style="margin-bottom:10px"><button onclick="window.print()">Cetak</button></div>' + body + '</body></html>');
    w.document.close();
  }
  function kop() {
    var g = peng();
    return '<div class="kop"><div><h1>' + esc(String(g.fakultas || 'Fakultas Teknik').toUpperCase()) + '</h1><div>' + esc(String(g.instansi || 'Universitas Janabadra').toUpperCase()) + '</div><div class="muted">' + esc(g.alamat || '') + '</div></div><div class="muted">SIMKEU · dicetak ' + fmtWaktu(new Date().toISOString().replace('T', ' ')) + '</div></div>';
  }
  function cetakDaftar(p, rin) {
    var g = peng();
    var pejabat = S.data.pejabat || [];
    var wd = pejabat.find(function (x) { return x.tingkat === 'wd2'; }) || {}, dk = pejabat.find(function (x) { return x.tingkat === 'dekan'; }) || {};
    var body = kop() + '<h2 style="text-align:center">DAFTAR PEMBAYARAN ' + esc(katList(p.kategori).length === 1 ? String(p.kategori).toUpperCase() : '') + '</h2><div style="text-align:center;margin-bottom:8px">' + esc(p.judul) + (p.periode ? ' — ' + esc(p.periode) : '') + '</div>' +
      '<table class="nb" style="width:auto;margin-bottom:8px"><tr><td>Nomor</td><td>: ' + esc(p.nomor) + '</td><td style="padding-left:30px">Status</td><td>: ' + esc(p.status) + '</td></tr><tr><td>Tanggal</td><td>: ' + fmtTglPanjang(p.tanggal) + '</td><td style="padding-left:30px">Sumber dana</td><td>: ' + esc(p.sumber_dana || 'Fakultas') + '</td></tr></table>' +
      '<table><thead><tr><th>No</th><th>Nama</th><th>Uraian</th><th class="r">Vol</th><th class="r">Tarif</th><th class="r">Bruto</th><th class="r">PPh</th><th class="r">Diterima</th><th>Rekening</th><th style="width:70px">Tanda tangan</th></tr></thead><tbody>' +
      rin.map(function (r, i) { return '<tr><td>' + (i + 1) + '</td><td>' + esc(r.nama) + (r.npp ? '<br><span class="muted">' + esc(r.npp) + '</span>' : '') + '</td><td>' + esc(r.uraian) + '<br><span class="muted">' + esc(r.akun_kode) + '</span></td><td class="r">' + num(r.volume) + (r.pengali !== 1 ? '×' + num(r.pengali) : '') + '</td><td class="r">' + num(r.tarif, 0) + '</td><td class="r">' + num(r.bruto, 0) + '</td><td class="r">' + num(r.pajak, 0) + '</td><td class="r"><b>' + num(r.netto, 0) + '</b></td><td>' + esc(r.bank || '') + ' ' + esc(r.no_rek || '') + '</td><td>' + (i % 2 ? '' : (i + 1) + '.') + '</td></tr>'; }).join('') +
      '<tr><th colspan="5" class="r">JUMLAH</th><th class="r">' + num(p.bruto, 0) + '</th><th class="r">' + num(p.pajak, 0) + '</th><th class="r">' + num(p.netto, 0) + '</th><th colspan="2"></th></tr></tbody></table>' +
      '<p><b>Terbilang:</b> <i>' + esc(terbilang(p.netto)) + '</i></p>' +
      '<div class="ttd"><div>Diusulkan oleh,<br>Bendahara Pengeluaran<div class="sp"></div><b>' + esc(g.nama_admin || g.nama_pemegang_kas || p.dibuat_oleh) + '</b></div>' +
      ((g.alur || 'WD2-Dekan') !== 'Dekan' ? '<div>Disetujui,<br>Wakil Dekan II<div class="sp">' + (p.verif_tgl ? '<br><span class="muted">disetujui elektronik<br>' + fmtWaktu(p.verif_tgl) + '</span>' : '') + '</div><b>' + esc(p.verif_oleh || g.nama_wd2 || wd.nama || '') + '</b>' + (g.npp_wd2 || wd.npp ? '<br>NPP ' + esc(g.npp_wd2 || wd.npp) : '') + '</div>' : '') +
      ((g.alur || 'WD2-Dekan') !== 'WD2' ? '<div>' + esc(g.kota || 'Yogyakarta') + ', ' + fmtTglPanjang(p.setuju_tgl || p.tanggal) + '<br>Dirilis, Dekan<div class="sp">' + (p.setuju_tgl && p.setuju_oleh !== p.verif_oleh ? '<br><span class="muted">disetujui elektronik<br>' + fmtWaktu(p.setuju_tgl) + '</span>' : '') + '</div><b>' + esc((p.setuju_oleh && p.setuju_oleh !== p.verif_oleh ? p.setuju_oleh : '') || g.nama_dekan || dk.nama || '') + '</b>' + (g.npp_dekan ? '<br>NPP ' + esc(g.npp_dekan) : '') + '</div>' : '') + '</div>';
    bukaCetak('Daftar pembayaran ' + p.nomor, body);
  }
  function cetakSlip(p, rows) {
    var g = groupBy(rows, function (r) { return r.penerima_id || r.nama; });
    var body = Object.keys(g).map(function (k) {
      var rs = g[k], r0 = rs[0];
      return '<div class="slip">' + kop() + '<h2>BUKTI PEMBAYARAN</h2><table class="nb" style="width:auto"><tr><td>Nama</td><td>: <b>' + esc(r0.nama) + '</b></td></tr><tr><td>NPP</td><td>: ' + esc(r0.npp || '–') + '</td></tr><tr><td>Pembayaran</td><td>: ' + esc(p.judul) + (p.periode ? ' (' + esc(p.periode) + ')' : '') + '</td></tr><tr><td>Nomor</td><td>: ' + esc(p.nomor) + '</td></tr></table>' +
        '<table style="margin-top:6px"><thead><tr><th>Uraian</th><th class="r">Volume</th><th class="r">Tarif</th><th class="r">Bruto</th><th class="r">PPh</th><th class="r">Diterima</th></tr></thead><tbody>' +
        rs.map(function (r) { return '<tr><td>' + esc(r.uraian) + '</td><td class="r">' + num(r.volume) + (r.pengali !== 1 ? '×' + num(r.pengali) : '') + '</td><td class="r">' + num(r.tarif, 0) + '</td><td class="r">' + num(r.bruto, 0) + '</td><td class="r">' + num(r.pajak, 0) + '</td><td class="r">' + num(r.netto, 0) + '</td></tr>'; }).join('') +
        '<tr><th colspan="3" class="r">JUMLAH</th><th class="r">' + num(sum(rs, function (r) { return r.bruto; }), 0) + '</th><th class="r">' + num(sum(rs, function (r) { return r.pajak; }), 0) + '</th><th class="r">' + num(sum(rs, function (r) { return r.netto; }), 0) + '</th></tr></tbody></table>' +
        '<p>Dibayarkan ' + (r0.metode === 'Tunai' ? 'tunai' : 'melalui transfer ke ' + esc(r0.bank || '') + ' ' + esc(r0.no_rek || '')) + ' pada ' + fmtTglPanjang(r0.tgl_bayar) + (r0.ref_bayar ? ' (ref ' + esc(r0.ref_bayar) + ')' : '') + '.<br><i>' + esc(terbilang(sum(rs, function (r) { return r.netto; }))) + '</i></p></div>';
    }).join('');
    bukaCetak('Slip ' + p.nomor, body);
  }

  // ============================== EDITOR PENGAJUAN ==============================
  var E = null;
  window.addEventListener('beforeunload', function (e) { if (E && E.dirty) { e.preventDefault(); e.returnValue = ''; } });
  function pgEditor(id) {
    if (!isAdmin()) { location.hash = '#/pengajuan'; return; }
    var mulai = function (p, rin) {
      E = { p: p, dirty: false, kat: katList(p.kategori), rows: rin.map(function (r) {
        var pn = S.idx.pen[r.penerima_id];
        return { penerima_id: r.penerima_id || '', nama: r.nama, label: pn ? labelPen(pn) : r.nama, akun_kode: r.akun_kode, uraian: r.uraian, volume: r.volume, pengali: r.pengali,
          satuan: r.satuan, tarif: r.tarif, pajak_persen: r.pajak_persen, bank: r.bank, no_rek: r.no_rek, atas_nama: r.atas_nama, ket: r.ket };
      }) };
      drawEditor();
    };
    if (!id) return mulai({ tanggal: today(), kategori: '', sumber_dana: 'Fakultas', judul: '', periode: '', prodi: '', catatan: '' }, []);
    setApp('<div class="boot">Memuat pengajuan…</div>');
    api('detailPengajuan', { id: id }).then(function (r) {
      if (UBAH_BOLEH.indexOf(r.pengajuan.status) < 0) { toast('Pengajuan berstatus ' + lblStatus(r.pengajuan.status) + ' tidak dapat diubah' + (r.pengajuan.status === 'Disetujui' ? ' karena sudah dirilis Dekan.' : '.'), true); location.hash = '#/pengajuan/' + id; return; }
      mulai(r.pengajuan, r.rincian);
    }).catch(gagal);
  }
  function pajakDefault(row) {
    var pn = S.idx.pen[row.penerima_id];
    if (pn && pn.pajak_persen !== '' && pn.pajak_persen != null) return Number(pn.pajak_persen);
    return Number(peng().pajak_default || 0);
  }
  function hitungRow(r) {
    var v = parseNum(r.volume === '' ? 1 : r.volume), k = parseNum(r.pengali === '' || r.pengali == null ? 1 : r.pengali), t = parseRp(r.tarif);
    var bruto = (v > 0 && k > 0 && t >= 0) ? Math.round(v * k * t) : 0;
    var pp = r.pajak_persen === '' || r.pajak_persen == null ? pajakDefault(r) : parseNum(r.pajak_persen);
    var pajak = Math.round(bruto * (pp || 0) / 100);
    return { bruto: bruto, pp: pp, pajak: pajak, netto: bruto - pajak };
  }
  function cekRow(r) {
    var w = [];
    if (!String(r.nama || '').trim()) w.push('nama penerima kosong');
    var a = S.idx.akun[r.akun_kode];
    if (!a) w.push('akun belum dipilih/tidak dikenal'); else if (a.jenis !== 'Belanja') w.push('bukan akun belanja');
    if (!(parseNum(r.volume) > 0)) w.push('volume harus > 0');
    if (isNaN(parseRp(r.tarif))) w.push('tarif tidak valid');
    if (r.warn) w.push(r.warn);
    return w;
  }
  function sudahDiajukan() { return E.p.id && ['Diajukan', 'Diverifikasi'].indexOf(E.p.status) >= 0; }
  function drawKat() {
    var cnt = {};
    E.rows.forEach(function (r) { var a = S.idx.akun[r.akun_kode]; if (a) { var k = katBaris(a, E.kat); cnt[k] = (cnt[k] || 0) + 1; } });
    $('#hKat').innerHTML = S.data.opsi.kategori.map(function (k) {
      return '<button type="button" class="chip' + (E.kat.indexOf(k) >= 0 ? ' on' : '') + '" data-k="' + esc(k) + '">' + esc(k) + (cnt[k] ? ' <span class="cnt">' + cnt[k] + '</span>' : '') + '</button>';
    }).join('');
    $$('#hKat .chip').forEach(function (c) {
      c.onclick = function () { var k = c.getAttribute('data-k'), i = E.kat.indexOf(k); if (i >= 0) E.kat.splice(i, 1); else E.kat.push(k); E.dirty = true; drawKat(); };
    });
  }
  // baris dari akun di luar kategori terpilih → kategori itu ikut tercentang
  function sinkronKat() {
    E.rows.forEach(function (r) { var a = S.idx.akun[r.akun_kode]; if (!a) return; var k = katBaris(a, E.kat); if (E.kat.indexOf(k) < 0) E.kat.push(k); });
    drawKat();
    var h = ringkasKelompok(E.rows, E.kat, function (r) { return hitungRow(r).bruto; });
    $('#edRing').innerHTML = h ? '<h3 style="margin:14px 0 6px;font-size:14px">Ringkasan per kategori & kelompok tarif</h3><div class="tablewrap">' + h + '</div>' : '';
  }
  function drawEditor() {
    var p = E.p;
    var html = '<div class="pagehead"><div><div class="small"><a href="' + (p.id ? '#/pengajuan/' + p.id : '#/pengajuan') + '" id="back">← Batal</a></div><h1>' + (p.id ? 'Ubah ' + esc(p.nomor) : 'Pengajuan pembayaran baru') + '</h1>' +
      '<p>Tarif terisi otomatis dari akun; untuk honor mengajar/transport gunakan <b>+ Banyak penerima</b> agar tarif dipilih sesuai JAD, pendidikan, dan status dosen.</p></div></div>';
    if (sudahDiajukan()) html += '<div class="callout warn" style="margin-bottom:16px"><b>Usulan ini sudah diajukan' + (p.status === 'Diverifikasi' ? ' dan sudah di-approve WD II' : '') + '.</b> Perubahan langsung dikirim ulang ke pejabat' +
      (p.status === 'Diverifikasi' ? '; <b>approval WD II dibatalkan</b> dan WD II perlu approve ulang' : '') + '. Bila file sudah diunggah ke BNI Direct, batalkan transaksi lama di BNI Direct lalu unggah file yang baru.' +
      '<label class="f" style="margin-top:8px">Alasan / catatan perubahan untuk pejabat<input id="hUbah" placeholder="mis. tambah honor transport, koreksi SKS Bp. Bambang"></label></div>';
    html += '<div class="card"><div class="form">' +
      '<label class="f full">Judul<input id="hJudul" value="' + esc(p.judul) + '" placeholder="mis. Honor Mengajar Kelas B bulan Oktober 2026"></label>' +
      '<div class="f full"><span>Kategori <span class="hint">boleh lebih dari satu · ikut tercentang otomatis sesuai akun pada rincian</span></span><div class="chipset" id="hKat" style="margin-top:4px"></div></div>' +
      '<label class="f">Tanggal pengajuan<input type="date" id="hTgl" value="' + esc(p.tanggal) + '"></label>' +
      '<label class="f">Periode<input id="hPer" value="' + esc(p.periode || '') + '" placeholder="mis. Oktober 2026 / Gasal 2026/2027"></label>' +
      '<label class="f">Sumber dana<select id="hDana">' + ['Fakultas', 'Universitas', 'Hibah/Kerja sama', 'Lainnya'].map(function (k) { return opt(k, k, p.sumber_dana); }).join('') + '</select></label>' +
      '<label class="f">Program studi<select id="hProdi">' + opt('', 'Fakultas (umum)', p.prodi) + Object.keys(PRODI).map(function (k) { return opt(k, PRODI[k], p.prodi); }).join('') + '</select></label>' +
      '<label class="f full">Catatan untuk pejabat<input id="hCat" value="' + esc(p.catatan || '') + '" placeholder="opsional, mis. dasar SK Dekan No. …"></label></div></div>';
    html += '<div class="card"><h2>Rincian penerima <span class="row"><button class="btn sm" id="addRow">+ Baris</button><button class="btn sm primary" id="addBatch">+ Banyak penerima (tarif otomatis)</button><button class="btn sm primary" id="addJab">+ Dari jabatan struktural</button><button class="btn sm" id="imp">⬆ Impor Excel</button><button class="btn sm ghost" id="tpl">⬇ Templat</button></span></h2>' +
      '<div class="tablewrap"><table class="t ed"><thead><tr><th>#</th><th>Penerima</th><th>Akun & uraian</th><th class="r">Volume</th><th class="r">×</th><th class="r">Tarif</th><th class="r">Bruto</th><th class="r">PPh %</th><th class="r">Netto</th><th></th></tr></thead><tbody id="edTb"></tbody></table></div>' +
      '<div id="edRing"></div><div class="notice" style="margin-top:8px">Volume × pengali × tarif = bruto. Pengali dipakai mis. untuk jumlah bulan. PPh % kosong = mengikuti data penerima/pengaturan (' + num(peng().pajak_default || 0) + '%).</div></div>';
    html += '<div class="sumbar"><div><div class="k">Baris</div><div class="v" id="sN">0</div></div><div><div class="k">Penerima</div><div class="v" id="sP">0</div></div><div><div class="k">Bruto</div><div class="v" id="sB">0</div></div><div><div class="k">PPh</div><div class="v" id="sT">0</div></div><div><div class="k">Netto</div><div class="v" id="sNet">0</div></div>' +
      '<span class="spacer"></span>' + (sudahDiajukan() ? '<button class="btn amber" id="save">Simpan perubahan & kirim ulang</button>' : '<button class="btn" id="save">Simpan draf</button><button class="btn amber" id="saveAju">Simpan & ajukan</button>') + '</div>';
    setApp(html);
    ['hJudul', 'hTgl', 'hPer', 'hDana', 'hProdi', 'hCat'].forEach(function (k) { $('#' + k).addEventListener('input', function () { E.dirty = true; }); });
    $('#back').onclick = function (e) { if (E.dirty && !confirm('Perubahan belum disimpan. Tinggalkan halaman?')) e.preventDefault(); else E.dirty = false; };
    $('#addRow').onclick = function () { E.rows.push({ volume: 1, pengali: 1, tarif: '', pajak_persen: '' }); E.dirty = true; drawRows(); var ins = $$('#edTb input.pen'); if (ins.length) ins[ins.length - 1].focus(); };
    $('#addBatch').onclick = formBatch;
    $('#addJab').onclick = formDariJabatan;
    $('#imp').onclick = imporRincian;
    $('#tpl').onclick = templatRincian;
    $('#save').onclick = function () { simpanEditor(false, this); };
    if ($('#saveAju')) $('#saveAju').onclick = function () { simpanEditor(true, this); };
    drawRows();
  }
  function rekText(r) {
    var pn = S.idx.pen[r.penerima_id];
    if (pn) return pn.no_rek ? '<span class="rk">' + esc(pn.bank + ' ' + pn.no_rek) + ' · ' + esc([pn.jad, pn.pendidikan, pn.status].filter(Boolean).join(' ')) + '</span>' : '<span class="rk miss">belum ada rekening · ' + esc([pn.jad, pn.pendidikan, pn.status].filter(Boolean).join(' ')) + '</span>';
    if (!r.nama) return '';
    return '<span class="rk' + (r.no_rek ? '' : ' miss') + '" data-rek>' + (r.no_rek ? esc(r.bank + ' ' + r.no_rek) : 'bukan data master · atur rekening') + ' ✎</span>';
  }
  function drawRows() {
    var tb = $('#edTb');
    if (!E.rows.length) { tb.innerHTML = '<tr><td colspan="10" class="empty">Belum ada rincian. Tambahkan baris, banyak penerima sekaligus, atau impor dari Excel. Satu usulan boleh berisi beberapa kategori dan kelompok tarif.</td></tr>'; totalEditor(); sinkronKat(); return; }
    tb.innerHTML = E.rows.map(function (r, i) {
      var h = hitungRow(r), w = cekRow(r), a = S.idx.akun[r.akun_kode];
      return '<tr data-i="' + i + '" class="' + (w.length ? 'warnrow' : '') + '" title="' + esc(w.join('; ')) + '"><td class="tiny">' + (i + 1) + '</td>' +
        '<td><input class="pen" list="dlPenerima" value="' + esc(r.label || r.nama || '') + '" placeholder="Nama / NPP">' + rekText(r) + '</td>' +
        '<td><input class="ak" list="dlBelanja" value="' + esc(r.akun_kode ? labelAkun(r.akun_kode) : '') + '" placeholder="Kode atau nama akun"><input class="ur" style="margin-top:3px;font-size:12px" value="' + esc(r.uraian || '') + '" placeholder="' + esc(a ? a.uraian : 'uraian') + '"></td>' +
        '<td><input class="n vol" value="' + esc(r.volume) + '" inputmode="decimal"><div class="tiny muted" style="text-align:right">' + esc(r.satuan || (a && a.satuan) || '') + '</div></td>' +
        '<td><input class="n kal" style="width:52px" value="' + esc(r.pengali == null ? 1 : r.pengali) + '" inputmode="decimal"></td>' +
        '<td><input class="n tarif" value="' + esc(r.tarif === '' ? '' : num(parseRp(r.tarif), 0)) + '" inputmode="numeric"></td>' +
        '<td class="r money c-b">' + rp(h.bruto) + '</td>' +
        '<td><input class="n pp" style="width:56px" value="' + esc(r.pajak_persen === '' || r.pajak_persen == null ? '' : r.pajak_persen) + '" placeholder="' + num(pajakDefault(r)) + '"></td>' +
        '<td class="r money c-n"><b>' + rp(h.netto) + '</b>' + (h.pajak ? '<div class="tiny muted">PPh ' + rp(h.pajak) + '</div>' : '') + '</td>' +
        '<td><button class="x" title="Hapus baris">✕</button></td></tr>';
    }).join('');
    $$('#edTb tr[data-i]').forEach(function (tr) {
      var i = Number(tr.getAttribute('data-i')), r = E.rows[i];
      var upd = function () { E.dirty = true; var h = hitungRow(r); $('.c-b', tr).textContent = rp(h.bruto); $('.c-n', tr).innerHTML = '<b>' + rp(h.netto) + '</b>' + (h.pajak ? '<div class="tiny muted">PPh ' + rp(h.pajak) + '</div>' : ''); var w = cekRow(r); tr.className = w.length ? 'warnrow' : ''; tr.title = w.join('; '); totalEditor(); };
      $('.pen', tr).onchange = function () {
        var pn = cariPenerima(this.value);
        r.label = this.value; r.warn = '';
        if (pn) {
          r.penerima_id = pn.id; r.nama = pn.nama; r.label = labelPen(pn);
          var a = S.idx.akun[r.akun_kode];
          if (a && (a.jad || a.pend || a.sdosen)) { var res = resolveTarif(a.induk, pn, a.moda); if (res.akun) { r.akun_kode = res.akun.kode; if (res.akun.tarif !== '') r.tarif = res.akun.tarif; r.uraian = res.akun.uraian; } r.warn = res.pesan || ''; }
        } else { r.penerima_id = ''; r.nama = this.value.trim(); }
        drawRows();
      };
      $('.ak', tr).onchange = function () {
        var kode = kodeDariLabel(this.value), a = S.idx.akun[kode];
        if (!a) { var m = S.data.akun.filter(function (x) { return x.jenis === 'Belanja' && (x.uraian.toLowerCase().indexOf(this.value.toLowerCase()) >= 0); }, this); if (m.length === 1) a = m[0]; }
        r.warn = '';
        if (a) {
          if ((a.jad || a.pend || a.sdosen) && r.penerima_id) { var res = resolveTarif(a.induk, S.idx.pen[r.penerima_id], a.moda); if (res.akun && res.akun.kode !== a.kode && !res.pesan) a = res.akun; }
          r.akun_kode = a.kode; r.uraian = a.uraian; r.satuan = a.satuan; if (a.tarif !== '') r.tarif = a.tarif;
        } else r.akun_kode = kode;
        drawRows();
      };
      $('.ur', tr).oninput = function () { r.uraian = this.value; E.dirty = true; };
      $('.vol', tr).oninput = function () { r.volume = this.value; upd(); };
      $('.kal', tr).oninput = function () { r.pengali = this.value; upd(); };
      $('.tarif', tr).oninput = function () { r.tarif = this.value; upd(); };
      $('.tarif', tr).onblur = function () { var v = parseRp(this.value); if (!isNaN(v) && this.value !== '') this.value = num(v, 0); };
      $('.pp', tr).oninput = function () { r.pajak_persen = this.value; upd(); };
      $('.x', tr).onclick = function () { E.rows.splice(i, 1); E.dirty = true; drawRows(); };
      var rk = $('[data-rek]', tr); if (rk) rk.onclick = function () { formRekening(r); };
    });
    totalEditor(); sinkronKat();
  }
  function totalEditor() {
    var b = 0, t = 0, n = 0, pen = {};
    E.rows.forEach(function (r) { var h = hitungRow(r); b += h.bruto; t += h.pajak; n += h.netto; if (r.nama) pen[r.penerima_id || r.nama] = 1; });
    $('#sN').textContent = E.rows.length; $('#sP').textContent = Object.keys(pen).length;
    $('#sB').textContent = rp(b); $('#sT').textContent = rp(t); $('#sNet').textContent = rp(n);
    if ($('#edRing') && $('#edRing').innerHTML) { var h = ringkasKelompok(E.rows, E.kat, function (r) { return hitungRow(r).bruto; }); $('#edRing .tablewrap').innerHTML = h; }
  }
  function formRekening(r) {
    var m = modal('<h2>Rekening ' + esc(r.nama) + '</h2><p class="muted small">Untuk penerima di luar data master (mis. vendor). Penerima tetap sebaiknya didaftarkan di Master → Penerima.</p><div class="form"><label class="f">Bank<input id="rB" value="' + esc(r.bank || '') + '"></label><label class="f">Nomor rekening<input id="rN" value="' + esc(r.no_rek || '') + '"></label><label class="f full">Atas nama<input id="rA" value="' + esc(r.atas_nama || r.nama) + '"></label></div><div class="actions"><button class="btn" data-close>Batal</button><button class="btn primary" id="rGo">Simpan</button></div>');
    $('#rGo', m.el).onclick = function () { r.bank = $('#rB', m.el).value.trim(); r.no_rek = $('#rN', m.el).value.replace(/[\s.-]/g, ''); r.atas_nama = $('#rA', m.el).value.trim(); E.dirty = true; m.close(); drawRows(); };
  }
  function simpanEditor(ajukan, btn) {
    var p = E.p;
    var head = { id: p.id, judul: $('#hJudul').value.trim(), kategori: katDariRincian(E.rows, E.kat), tanggal: $('#hTgl').value, periode: $('#hPer').value.trim(), sumber_dana: $('#hDana').value, prodi: $('#hProdi').value, catatan: $('#hCat').value.trim() };
    if (!head.judul) { $('#hJudul').focus(); return toast('Judul wajib diisi.', true); }
    if (!E.rows.length) return toast('Tambahkan minimal satu baris rincian.', true);
    var salah = E.rows.map(function (r, i) { var w = cekRow(r).filter(function (x) { return x !== r.warn; }); return w.length ? 'Baris ' + (i + 1) + ': ' + w.join(', ') : ''; }).filter(Boolean);
    if (salah.length) return toast(salah.slice(0, 3).join(' · ') + (salah.length > 3 ? ' · …' : ''), true);
    var rin = E.rows.map(function (r) {
      return { penerima_id: r.penerima_id || '', nama: r.nama, akun_kode: r.akun_kode, uraian: r.uraian, volume: parseNum(r.volume), pengali: parseNum(r.pengali === '' || r.pengali == null ? 1 : r.pengali),
        satuan: r.satuan || (S.idx.akun[r.akun_kode] || {}).satuan || '', tarif: parseRp(r.tarif), pajak_persen: r.pajak_persen === '' || r.pajak_persen == null ? '' : parseNum(r.pajak_persen),
        bank: r.bank, no_rek: r.no_rek, atas_nama: r.atas_nama, ket: r.ket };
    });
    var kirimUlang = sudahDiajukan();
    busy(btn, api('simpanPengajuan', { pengajuan: head, rincian: rin, catatan_ubah: kirimUlang ? $('#hUbah').value.trim() : '' }).then(function (res) {
      E.dirty = false;
      if (!ajukan) return res;
      return api('ajukanPengajuan', { id: res.pengajuan.id }).then(function () { return res; });
    })).then(function (res) {
      toast(kirimUlang ? res.pengajuan.nomor + ' diubah dan dikirim ulang ke pejabat.' : ajukan ? res.pengajuan.nomor + ' disimpan dan diajukan ke pejabat.' : res.pengajuan.nomor + ' disimpan sebagai ' + res.pengajuan.status + '.');
      E = null;
      return loadData(true).then(function () { location.hash = '#/pengajuan/' + res.pengajuan.id; });
    }).catch(gagal);
  }

  function formBatch() {
    var kat = E.kat.filter(function (k) { return KAT_POS[k]; })[0] || '';
    var semuaG = grupBertarifOtomatis();
    var keDosen = /^Honor (Mengajar|Pembimbingan|Ujian)/.test(kat);
    var f = { jenis: keDosen ? '@dosen' : '', prodi: '', status: '', q: '' };
    var opsiK = function (semua) {
      var grups = semuaG.filter(function (g) { return semua || dalamKategori(g.leaves[0], kat); });
      var leaves = S.data.akun.filter(function (a) { return a.jenis === 'Belanja' && a.aktif !== false && (semua || dalamKategori(a, kat)); });
      var perK = groupBy(leaves, function (a) { return a.kelompok; });
      return (grups.length ? '<optgroup label="Tarif otomatis (sesuai JAD/pendidikan/status dosen)">' + grups.map(function (g) { return '<option value="@' + esc(g.induk) + '">' + esc(g.induk + ' · ' + g.label) + ' (otomatis, ' + g.leaves.length + ' tarif)</option>'; }).join('') + '</optgroup>' : '') +
        Object.keys(perK).map(function (k) { return '<optgroup label="' + esc(k) + '">' + perK[k].map(function (a) { return '<option value="#' + esc(a.kode) + '">' + esc(a.kode + ' · ' + a.uraian) + (a.tarif !== '' ? ' — ' + rp(a.tarif) : ' — tarif bebas') + '</option>'; }).join('') + '</optgroup>'; }).join('') +
        '<optgroup label="Lainnya"><option value="">Akun lain (ketik kode/nama)…</option></optgroup>';
    };
    var lain = S.data.opsi.kategori.filter(function (k) { return KAT_POS[k] && E.kat.indexOf(k) < 0; });
    var opsiKat = (E.kat.some(function (k) { return KAT_POS[k]; }) ? '<optgroup label="Kategori usulan ini">' + E.kat.filter(function (k) { return KAT_POS[k]; }).map(function (k) { return opt(k, k, kat); }).join('') + '</optgroup>' : '') +
      '<optgroup label="Kategori lain">' + lain.map(function (k) { return opt(k, k, kat); }).join('') + '</optgroup><option value=""' + (kat ? '' : ' selected') + '>Semua akun belanja</option>';
    var html = '<h2>Tambah banyak penerima</h2><p class="muted small">Pilih kelompok tarif lalu centang penerima. Untuk kelompok bertanda <b>otomatis</b>, tarif tiap orang dipilih dari JAD, pendidikan, dan status dosen di data penerima. <b>Volume (mis. jumlah SKS atau kehadiran) bisa berbeda tiap orang</b>: isi kotak volume di sebelah kanan nama; yang dikosongkan memakai volume bawaan.</p>' +
      '<div class="formgrid2"><label class="f">Kategori <span class="hint">menentukan daftar kelompok tarif; usulan boleh berisi beberapa kategori</span><select id="gKat">' + opsiKat + '</select></label>' +
      '<label class="f">Kelompok tarif / akun <span class="hint" id="gKH"></span><select id="gK"></select></label>' +
      '<label class="f" id="gAkW" hidden>Akun<input id="gAk" list="dlBelanja" placeholder="Kode atau nama akun"></label>' +
      '<label class="f" id="gModaW">Moda perkuliahan<select id="gModa"><option value="offline">Offline (luring)</option><option value="online">Online (daring)</option></select></label>' +
      '<label class="f">Volume bawaan <span class="hint" id="gSat"></span><input id="gVol" value="1" inputmode="decimal"><span class="hint">dipakai bila volume per orang dikosongkan</span></label>' +
      '<label class="f">Pengali (mis. jumlah bulan)<input id="gKal" value="1" inputmode="decimal"></label>' +
      '<label class="f">Keterangan tambahan pada uraian<input id="gKet" placeholder="opsional, mis. MK Struktur Beton II"></label></div>' +
      '<div class="filters" style="position:static;margin:12px 0 8px;box-shadow:none"><select id="pJ"><option value="">Jenis: semua</option>' + opt('@dosen', 'Semua dosen (FT + luar FT)', f.jenis) + S.data.opsi.jenisPenerima.map(function (j) { return opt(j, j, f.jenis); }).join('') + '</select>' +
      '<select id="pPr"><option value="">Prodi: semua</option>' + uniq(S.data.penerima.map(function (p) { return p.prodi; }).filter(Boolean)).sort().map(function (x) { return opt(x, x); }).join('') + '</select>' +
      '<select id="pSt"><option value="">Status dosen: semua</option>' + Object.keys(SDOSEN).map(function (k) { return opt(k, SDOSEN[k]); }).join('') + '</select>' +
      '<input type="search" id="pQ" placeholder="Cari nama/NPP"><label class="check" style="padding:0"><input type="checkbox" id="pAll"> pilih semua yang tampil</label><span class="count" id="pCnt"></span></div>' +
      '<div class="picklist" id="pList"></div><div class="notice" style="margin-top:6px">Dosen & tendik FT berasal dari SIMPEG. Dosen dari luar FT ditambahkan di Master → Penerima → <i>Penerima lain</i>.</div>' +
      '<div class="actions"><button class="btn" data-close>Batal</button><button class="btn" id="gGo2" title="Penerima yang dicentang tetap terpilih, lalu pilih kelompok tarif lain (mis. honor mengajar lalu transport)">Tambahkan & pilih kelompok lain</button><button class="btn primary" id="gGo">Tambahkan</button></div>';
    var m = modal(html, { wide: true, noFocus: true });
    var isiK = function () { var v = $('#gK', m.el).value; $('#gK', m.el).innerHTML = opsiK(!kat); if (v && $$('#gK option', m.el).some(function (o) { return o.value === v; })) $('#gK', m.el).value = v; $('#gKH', m.el).textContent = kelompokKategori(kat) ? kelompokKategori(kat).join(', ') : 'semua akun'; };
    isiK();
    var dipilih = {}, volOrang = {};
    var volDari = function (id) { var v = volOrang[id]; return v !== undefined && String(v).trim() !== '' ? v : ($('#gVol', m.el).value || 1); };
    var curGrup = function () { var v = $('#gK', m.el).value; return v.charAt(0) === '@' ? semuaG.find(function (g) { return g.induk === v.slice(1); }) : null; };
    var curAkun = function () { var v = $('#gK', m.el).value; if (v.charAt(0) === '#') return S.idx.akun[v.slice(1)]; if (v.charAt(0) === '@') return null; return S.idx.akun[kodeDariLabel($('#gAk', m.el).value)]; };
    var syncK = function () {
      var g = curGrup();
      $('#gAkW', m.el).hidden = $('#gK', m.el).value !== '';
      $('#gModaW', m.el).hidden = !(g && g.leaves.some(function (a) { return a.moda; }));
      var sat = g ? (g.leaves[0].satuan || '') : ((curAkun() || {}).satuan || '');
      $('#gSat', m.el).textContent = sat ? '(' + sat + ')' : '';
      drawList();
    };
    var drawList = function () {
      var g = curGrup(), moda = $('#gModa', m.el).value, q = f.q.toLowerCase();
      var list = S.data.penerima.filter(function (p) {
        return p.aktif !== false && (!f.jenis || p.jenis === f.jenis || (f.jenis === '@dosen' && /^Dosen/.test(p.jenis))) && (!f.prodi || p.prodi === f.prodi) && (!f.status || p.status === f.status) &&
          (!q || (p.nama + ' ' + p.npp).toLowerCase().indexOf(q) >= 0);
      });
      list = sortBy(list, function (p) { return p.nama.toLowerCase(); });
      $('#pCnt', m.el).textContent = Object.keys(dipilih).length + ' dipilih · ' + list.length + ' tampil';
      $('#pList', m.el).innerHTML = list.map(function (p) {
        var info = '', tarif = null;
        if (g) { var res = resolveTarif(g.induk, p, moda); if (res.akun && res.akun.tarif !== '') tarif = Number(res.akun.tarif); info = res.akun && !res.pesan ? '<b class="money">' + rp(res.akun.tarif) + '</b>' : '<span class="warnline">' + esc(res.pesan) + '</span>'; }
        else { var ak0 = curAkun(); if (ak0 && ak0.tarif !== '') tarif = Number(ak0.tarif); }
        return '<label><input type="checkbox" value="' + p.id + '"' + (dipilih[p.id] ? ' checked' : '') + '><span><b>' + esc(p.nama) + '</b><br><span class="tiny muted">' + esc([p.npp, p.jenis, p.prodi, p.jad && JAD[p.jad], p.pendidikan, p.status && SDOSEN[p.status]].filter(Boolean).join(' · ')) + '</span></span>' +
          '<span class="tiny">' + info + '<br><span class="pb" data-t="' + (tarif == null ? '' : tarif) + '"></span></span>' +
          '<input class="pv" data-id="' + p.id + '" value="' + esc(volOrang[p.id] !== undefined ? volOrang[p.id] : '') + '" placeholder="' + esc($('#gVol', m.el).value || 1) + '" title="Volume untuk ' + esc(p.nama) + '" inputmode="decimal" style="width:64px;text-align:right;flex:none;padding:5px 7px"></label>';
      }).join('') || '<div class="empty">Tidak ada penerima. Tambahkan di Master → Penerima atau sinkron dari SIMPEG.</div>';
      var hitungPb = function (lab) {
        var pb = $('.pb', lab), t = pb.getAttribute('data-t'), id = $('.pv', lab).getAttribute('data-id');
        var v = parseNum(volDari(id)), k = parseNum($('#gKal', m.el).value || 1);
        pb.textContent = t !== '' && v > 0 ? '= ' + rp(Math.round(Number(t) * v * (k > 0 ? k : 1))) : '';
      };
      var cnt = function () { $('#pCnt', m.el).textContent = Object.keys(dipilih).length + ' dipilih · ' + list.length + ' tampil'; };
      $$('#pList label', m.el).forEach(function (lab) {
        var c = $('input[type=checkbox]', lab), pv = $('.pv', lab);
        c.onchange = function () { if (c.checked) dipilih[c.value] = 1; else delete dipilih[c.value]; cnt(); };
        pv.onclick = function (e) { e.preventDefault(); e.stopPropagation(); pv.focus(); };
        pv.oninput = function () { volOrang[c.value] = pv.value; if (pv.value.trim() !== '' && !c.checked) { c.checked = true; dipilih[c.value] = 1; cnt(); } hitungPb(lab); };
        pv.onkeydown = function (e) { if (e.key === 'Enter' || e.key === 'ArrowDown' || e.key === 'ArrowUp') { e.preventDefault(); var all = $$('#pList .pv', m.el), i = all.indexOf(pv) + (e.key === 'ArrowUp' ? -1 : 1); if (all[i]) { all[i].focus(); all[i].select(); } } };
        hitungPb(lab);
      });
      $('#pAll', m.el).onchange = function () { var on = this.checked; list.forEach(function (p) { if (on) dipilih[p.id] = 1; else delete dipilih[p.id]; }); drawList(); };
    };
    $('#gK', m.el).onchange = syncK; $('#gAk', m.el).onchange = syncK; $('#gModa', m.el).onchange = drawList;
    $('#gKat', m.el).onchange = function () { kat = this.value; isiK(); syncK(); };
    $('#gVol', m.el).oninput = debounce(drawList, 250); $('#gKal', m.el).oninput = debounce(drawList, 250);
    $('#pJ', m.el).onchange = function () { f.jenis = this.value; drawList(); };
    $('#pPr', m.el).onchange = function () { f.prodi = this.value; drawList(); };
    $('#pSt', m.el).onchange = function () { f.status = this.value; drawList(); };
    $('#pQ', m.el).oninput = debounce(function () { f.q = $('#pQ', m.el).value; drawList(); }, 150);
    var tambah = function (lanjut) {
      var ids = Object.keys(dipilih);
      if (!ids.length) return toast('Pilih minimal satu penerima.', true);
      var g = curGrup(), moda = $('#gModa', m.el).value, ket = $('#gKet', m.el).value.trim();
      var ak = g ? null : curAkun();
      if (!g && !ak) return toast('Pilih akun belanja.', true);
      var kal = $('#gKal', m.el).value || 1, gagalN = 0;
      var salahVol = ids.filter(function (id) { return !(parseNum(volDari(id)) > 0); });
      if (salahVol.length) return toast('Volume tidak valid untuk ' + salahVol.map(function (id) { return namaPendek(S.idx.pen[id].nama); }).slice(0, 3).join(', '), true);
      sortBy(ids.map(function (id) { return S.idx.pen[id]; }), function (p) { return p.nama.toLowerCase(); }).forEach(function (p) {
        var a = ak, warn = '';
        if (g) { var res = resolveTarif(g.induk, p, moda); a = res.akun; warn = res.pesan || ''; if (!a) gagalN++; }
        E.rows.push({ penerima_id: p.id, nama: p.nama, label: labelPen(p), akun_kode: a ? a.kode : '', uraian: a ? a.uraian + (ket ? ' — ' + ket : '') : (ket || ''), satuan: a ? a.satuan : '',
          volume: volDari(p.id), pengali: kal, tarif: a && a.tarif !== '' ? a.tarif : '', pajak_persen: '', warn: warn });
      });
      if (kat && E.kat.indexOf(kat) < 0) E.kat.push(kat);
      E.dirty = true; drawRows();
      var lbl = g ? g.induk + ' · ' + g.label : ak.kode + ' · ' + ak.uraian;
      toast(ids.length + ' baris ' + lbl + ' ditambahkan' + (gagalN ? ' · ' + gagalN + ' tanpa tarif cocok (baris kuning)' : '') + (lanjut ? ' · pilih kelompok tarif berikutnya' : ''), !!gagalN);
      if (!lanjut) return m.close();
      volOrang = {}; $('#gKet', m.el).value = ''; $('#gVol', m.el).value = 1; $('#gKal', m.el).value = 1;
      $('#gK', m.el).focus(); drawList();
    };
    $('#gGo', m.el).onclick = function () { tambah(false); };
    $('#gGo2', m.el).onclick = function () { tambah(true); };
    syncK();
  }

  function templatRincian() {
    unduhExcel('Templat_rincian_pengajuan.xlsx', [
      { name: 'Rincian', rows: [['npp', 'nama', 'kode_akun', 'volume', 'pengali', 'tarif', 'uraian', 'pajak_persen', 'ket'],
        ['1001', 'Contoh Dosen, S.T., M.T.', 'B.1.1.1', 3, 1, '', '', '', 'kode induk = tarif otomatis sesuai JAD/pendidikan'],
        ['', 'CV Contoh Vendor', 'B.6.2', 1, 1, 1250000, 'Fotokopi bahan ujian', 0, '']] },
      { name: 'Kode akun belanja', rows: [['kode', 'uraian', 'tarif', 'satuan', 'induk (untuk tarif otomatis)']].concat(S.data.akun.filter(function (a) { return a.jenis === 'Belanja' && a.aktif !== false; }).map(function (a) { return [a.kode, a.uraian, a.tarif, a.satuan, a.jad || a.pend || a.sdosen ? a.induk : '']; })) }
    ]);
  }
  function imporRincian() {
    pilihFile().then(function (file) {
      if (!file) return;
      bacaExcel(file).then(function (rows) {
        var n = 0, warnN = 0;
        rows.forEach(function (x) {
          var kode = String(x.kode_akun || x.akun || x.kode || '').trim();
          var pn = (x.npp ? S.data.penerima.find(function (p) { return String(p.npp) === String(x.npp).trim(); }) : null) || cariPenerima(x.nama);
          var a = S.idx.akun[kode], warn = '';
          if (!a && S.idx.induk[kode]) { var res = resolveTarif(kode, pn, String(x.moda || '').toLowerCase() || 'offline'); a = res.akun; warn = res.pesan || ''; }
          if (!a) warn = 'kode akun "' + kode + '" tidak dikenal';
          if (!pn && x.nama) warn = (warn ? warn + '; ' : '') + 'tidak ada di data master penerima';
          if (warn) warnN++;
          var tarif = x.tarif !== '' && x.tarif != null ? parseRp(x.tarif) : (a && a.tarif !== '' ? a.tarif : '');
          E.rows.push({ penerima_id: pn ? pn.id : '', nama: pn ? pn.nama : String(x.nama || '').trim(), label: pn ? labelPen(pn) : String(x.nama || ''), akun_kode: a ? a.kode : kode,
            uraian: x.uraian || (a ? a.uraian : ''), satuan: a ? a.satuan : '', volume: x.volume === '' || x.volume == null ? 1 : x.volume, pengali: x.pengali === '' || x.pengali == null ? 1 : x.pengali,
            tarif: tarif, pajak_persen: x.pajak_persen === '' || x.pajak_persen == null ? '' : x.pajak_persen, ket: x.ket || '', warn: warn });
          n++;
        });
        E.dirty = true; drawRows();
        toast(n + ' baris diimpor' + (warnN ? ' · ' + warnN + ' perlu diperiksa (baris kuning)' : ''), !!warnN);
      }).catch(gagal);
    });
  }

  // ============================== PENERIMAAN ==============================
  ROUTES.penerimaan = function (parts) { pgPenerimaan(); if (parts[1] === 'baru' && isAdmin()) formPenerimaan(null); };
  function pgPenerimaan() {
    var f = S.f.pn || (S.f.pn = { bulan: '', kel: '', prodi: '', metode: '', status: 'Tercatat', q: '' });
    var all = S.data.penerimaan;
    var kels = uniq(all.map(function (r) { var a = S.idx.akun[r.akun_kode]; return a ? a.kelompok : ''; }).filter(Boolean)).sort(function (a, b) { return a.localeCompare(b, 'id', { numeric: true }); });
    var html = '<div class="pagehead"><div><h1>Penerimaan</h1><p>Pembayaran mahasiswa via VA BNI masuk ke Rek. Tampungan' + (peng().nama_bendahara_penerimaan ? ' (' + esc(peng().nama_bendahara_penerimaan) + ')' : '') + ' · TA ' + S.tahun + '</p></div><div class="row">' +
      (isAdmin() ? '<button class="btn primary" id="rk">⬆ Rekening koran BNI</button><button class="btn" id="add">+ Catat penerimaan</button><button class="btn" id="imp">⬆ Impor Excel</button>' : '') + '<button class="btn" id="xls">⬇ Excel</button></div></div>' +
      '<div class="tiles" id="pnTiles"></div>' +
      '<div class="filters" style="margin-top:16px"><select id="fB"><option value="">Bulan: semua</option>' + BULAN.map(function (b, i) { return opt(i + 1, b, f.bulan); }).join('') + '</select>' +
      '<select id="fK"><option value="">Kelompok: semua</option>' + kels.map(function (k) { return opt(k, k.length > 50 ? k.slice(0, 49) + '…' : k, f.kel); }).join('') + '</select>' +
      '<select id="fP"><option value="">Prodi: semua</option>' + Object.keys(PRODI).map(function (k) { return opt(k, PRODI[k], f.prodi); }).join('') + '</select>' +
      '<select id="fM"><option value="">Metode: semua</option>' + S.data.opsi.metode.map(function (k) { return opt(k, k, f.metode); }).join('') + '</select>' +
      '<select id="fS">' + opt('Tercatat', 'Tercatat', f.status) + opt('Batal', 'Dibatalkan', f.status) + opt('', 'Semua status', f.status) + '</select>' +
      '<input type="search" id="fQ" placeholder="Cari pembayar, NIM, referensi, uraian…" value="' + esc(f.q) + '"><span class="count" id="fCount"></span></div>' +
      '<div class="card" style="padding:0"><div class="tablewrap" style="border:0"><table class="t"><thead><tr><th>Nomor</th><th>Tanggal</th><th>Akun / uraian</th><th>Pembayar</th><th>Prodi</th><th class="r">Jumlah</th><th>Metode / ref</th><th>Status</th>' + (isAdmin() ? '<th></th>' : '') + '</tr></thead><tbody id="tb"></tbody></table></div><div class="pager" id="pg" style="padding:0 12px 10px"></div></div>';
    setApp(html);
    var rows = [], page = 0, PER = 100;
    var draw = function () {
      var q = f.q.trim().toLowerCase();
      rows = sortBy(all.filter(function (r) {
        var a = S.idx.akun[r.akun_kode];
        return (!f.bulan || bulanDari(r.tanggal) === Number(f.bulan)) && (!f.kel || (a && a.kelompok === f.kel)) && (!f.prodi || r.prodi === f.prodi) && (!f.metode || r.metode === f.metode) &&
          (!f.status || r.status === f.status) && (!q || (r.nomor + ' ' + r.pembayar + ' ' + r.nim + ' ' + r.ref + ' ' + r.uraian + ' ' + r.akun_kode).toLowerCase().indexOf(q) >= 0);
      }), function (r) { return r.tanggal + r.nomor; }, true);
      var sah = rows.filter(function (r) { return r.status !== 'Batal'; });
      var perProdi = groupBy(sah, function (r) { return r.prodi || '–'; });
      $('#pnTiles').innerHTML = '<div class="tile accent"><div class="v money">' + rpS(sum(sah, function (r) { return r.jumlah; })) + '</div><div class="l">Total penerimaan (sesuai filter)</div><div class="d">' + sah.length + ' transaksi</div></div>' +
        Object.keys(perProdi).sort().slice(0, 5).map(function (k) { return '<div class="tile"><div class="v money">' + rpS(sum(perProdi[k], function (r) { return r.jumlah; })) + '</div><div class="l">' + esc(PRODI[k] || (k === '–' ? 'Fakultas / umum' : k)) + '</div><div class="d">' + perProdi[k].length + ' transaksi</div></div>'; }).join('');
      $('#fCount').textContent = rows.length + ' baris';
      var pageRows = rows.slice(page * PER, page * PER + PER);
      $('#tb').innerHTML = pageRows.length ? pageRows.map(function (r) {
        return '<tr data-id="' + r.id + '"><td><b>' + esc(r.nomor) + '</b></td><td style="white-space:nowrap">' + fmtTgl(r.tanggal) + '</td><td><div class="small">' + esc(r.uraian) + '</div><div class="tiny muted">' + esc(r.akun_kode) + (r.volume && r.volume !== 1 ? ' · ' + num(r.volume) + ' × ' + rp(r.tarif) : '') + '</div></td>' +
          '<td>' + esc(r.pembayar || '–') + (r.nim ? '<div class="tiny muted">' + esc(r.nim) + '</div>' : '') + '</td><td>' + esc(r.prodi || '') + '</td><td class="r money"><b>' + rp(r.jumlah) + '</b></td>' +
          '<td class="small">' + esc(r.metode) + (r.ref ? '<div class="tiny muted">' + esc(r.ref) + '</div>' : '') + '</td><td><span class="' + psClass(r.status) + '"' + (r.batal_alasan ? ' data-tip="Dibatalkan ' + esc(r.batal_oleh) + '|' + esc(r.batal_alasan) + '"' : '') + '>' + esc(r.status) + '</span></td>' +
          (isAdmin() ? '<td class="r" style="white-space:nowrap">' + (r.status !== 'Batal' ? '<button class="btn sm" data-ed>Ubah</button> <button class="btn sm danger" data-bt>Batalkan</button>' : '') + '</td>' : '') + '</tr>';
      }).join('') : '<tr><td colspan="9" class="empty">Belum ada penerimaan yang cocok.</td></tr>';
      var np = Math.ceil(rows.length / PER);
      $('#pg').innerHTML = np > 1 ? '<button class="btn sm" id="pv"' + (page ? '' : ' disabled') + '>‹</button> Halaman ' + (page + 1) + ' / ' + np + ' <button class="btn sm" id="nx"' + (page < np - 1 ? '' : ' disabled') + '>›</button>' : '';
      if ($('#pv')) { $('#pv').onclick = function () { page--; draw(); }; $('#nx').onclick = function () { page++; draw(); }; }
      $$('#tb tr[data-id]').forEach(function (tr) {
        var r = all.find(function (x) { return x.id === tr.getAttribute('data-id'); });
        var e1 = $('[data-ed]', tr), e2 = $('[data-bt]', tr);
        if (e1) e1.onclick = function () { formPenerimaan(r); };
        if (e2) e2.onclick = function () {
          tanyaTeks('Batalkan ' + r.nomor + '?', 'Penerimaan tidak dihapus, tetapi ditandai batal dan tidak dihitung. Tuliskan alasannya.', 'Batalkan', true, true).then(function (al) {
            if (al) api('batalPenerimaan', { id: r.id, alasan: al }).then(function () { toast('Penerimaan dibatalkan.'); return refresh(); }).catch(gagal);
          });
        };
      });
    };
    var reset = function () { page = 0; draw(); };
    $('#fB').onchange = function () { f.bulan = this.value; reset(); }; $('#fK').onchange = function () { f.kel = this.value; reset(); };
    $('#fP').onchange = function () { f.prodi = this.value; reset(); }; $('#fM').onchange = function () { f.metode = this.value; reset(); };
    $('#fS').onchange = function () { f.status = this.value; reset(); };
    $('#fQ').oninput = debounce(function () { f.q = $('#fQ').value; reset(); }, 200);
    if ($('#add')) { $('#add').onclick = function () { formPenerimaan(null); }; $('#imp').onclick = imporPenerimaan; $('#rk').onclick = function () { imporRekeningKoran('Tampungan'); }; }
    $('#xls').onclick = function () {
      unduhExcel('Penerimaan_' + S.tahun + '.xlsx', [{ name: 'Penerimaan', rows: [['Nomor', 'Tanggal', 'Kode akun', 'Uraian', 'Kelompok', 'Prodi', 'Pembayar', 'NIM', 'Volume', 'Tarif', 'Jumlah', 'Metode', 'Referensi', 'Catatan', 'Status', 'Dicatat oleh']]
        .concat(rows.map(function (r) { var a = S.idx.akun[r.akun_kode] || {}; return [r.nomor, r.tanggal, r.akun_kode, r.uraian, a.kelompok || '', r.prodi, r.pembayar, r.nim, r.volume, r.tarif, r.jumlah, r.metode, r.ref, r.catatan, r.status, r.dibuat_oleh]; })) }]);
    };
    draw();
  }
  function formPenerimaan(r) {
    r = r || { tanggal: today(), volume: 1, metode: 'Virtual account', rekening: 'Tampungan' };
    var m = modal('<h2>' + (r.id ? 'Ubah ' + esc(r.nomor) : 'Catat penerimaan') + '</h2><div class="form">' +
      '<label class="f full">Akun pendapatan<input id="pA" list="dlPendapatan" value="' + esc(r.akun_kode ? labelAkun(r.akun_kode) : '') + '" placeholder="Ketik kode atau nama, mis. SPP, Pendaftaran, Thesis"></label>' +
      '<label class="f">Tanggal diterima<input type="date" id="pT" value="' + esc(r.tanggal) + '"></label>' +
      '<label class="f">Volume <span class="hint" id="pSat"></span><input id="pV" value="' + esc(r.volume || 1) + '" inputmode="decimal"></label>' +
      '<label class="f">Tarif<input id="pTr" value="' + esc(r.tarif === '' || r.tarif == null ? '' : num(r.tarif, 0)) + '" inputmode="numeric"></label>' +
      '<label class="f">Jumlah diterima (Rp)<input id="pJ" value="' + esc(r.jumlah ? num(r.jumlah, 0) : '') + '" inputmode="numeric"><span class="hint">otomatis volume × tarif, boleh diubah</span></label>' +
      '<label class="f">Nama pembayar<input id="pN" value="' + esc(r.pembayar || '') + '"></label><label class="f">NIM<input id="pNim" value="' + esc(r.nim || '') + '"></label>' +
      '<label class="f">Prodi<select id="pP">' + opt('', 'Fakultas / umum', r.prodi) + Object.keys(PRODI).map(function (k) { return opt(k, PRODI[k], r.prodi); }).join('') + '</select></label>' +
      '<label class="f">Metode<select id="pM">' + S.data.opsi.metode.map(function (k) { return opt(k, k, r.metode); }).join('') + '</select></label>' +
      '<label class="f">No. referensi / bukti<input id="pR" value="' + esc(r.ref || '') + '" placeholder="mis. nomor VA / mutasi"></label>' +
      '<label class="f full">Catatan<input id="pC" value="' + esc(r.catatan || '') + '"></label></div>' +
      '<div class="actions"><button class="btn" data-close>Batal</button>' + (r.id ? '' : '<button class="btn" id="pGo2">Simpan & catat lagi</button>') + '<button class="btn primary" id="pGo">Simpan</button></div>',
      { onClose: function () { if (S._pnDirty) { S._pnDirty = false; refresh(); } } });
    var el = m.el, manual = !!r.id;
    var hit = function () {
      if (manual) return;
      var t = parseRp($('#pTr', el).value), v = parseNum($('#pV', el).value);
      if (t > 0 && v > 0) $('#pJ', el).value = num(Math.round(t * v), 0);
    };
    $('#pA', el).onchange = function () {
      var a = S.idx.akun[kodeDariLabel(this.value)];
      if (!a) return;
      $('#pSat', el).textContent = a.satuan ? '(' + a.satuan + ')' : '';
      if (a.tarif !== '') $('#pTr', el).value = num(a.tarif, 0);
      if (a.prodi) $('#pP', el).value = a.prodi;
      manual = false; hit();
    };
    $('#pV', el).oninput = hit; $('#pTr', el).oninput = hit;
    $('#pJ', el).oninput = function () { manual = true; };
    var simpan = function (lagi, btn) {
      var kode = kodeDariLabel($('#pA', el).value);
      if (!S.idx.akun[kode] || S.idx.akun[kode].jenis !== 'Pendapatan') return toast('Pilih akun pendapatan dari daftar.', true);
      var data = { id: r.id, rekening: r.rekening || 'Tampungan', akun_kode: kode, tanggal: $('#pT', el).value, volume: parseNum($('#pV', el).value), tarif: $('#pTr', el).value === '' ? '' : parseRp($('#pTr', el).value), jumlah: parseRp($('#pJ', el).value),
        pembayar: $('#pN', el).value.trim(), nim: $('#pNim', el).value.trim(), prodi: $('#pP', el).value, metode: $('#pM', el).value, ref: $('#pR', el).value.trim(), catatan: $('#pC', el).value.trim(), uraian: S.idx.akun[kode].uraian };
      busy(btn, api('simpanPenerimaan', { penerimaan: data })).then(function (x) {
        toast(x.nomor + ' tersimpan · ' + rp(x.jumlah));
        if (lagi) { $('#pN', el).value = ''; $('#pNim', el).value = ''; $('#pR', el).value = ''; $('#pN', el).focus(); S._pnDirty = true; return; }
        S._pnDirty = true; m.close();
      }).catch(gagal);
    };
    $('#pGo', el).onclick = function () { simpan(false, this); };
    if ($('#pGo2', el)) $('#pGo2', el).onclick = function () { simpan(true, this); };
  }
  function imporPenerimaan() {
    var m = modal('<h2>Impor penerimaan dari Excel</h2><p class="muted small">Cocok untuk rekap pembayaran mahasiswa dari bank/SIAKAD. Kolom: <code>tanggal, kode_akun, jumlah</code> (wajib) serta <code>pembayar, nim, prodi, volume, tarif, metode, ref, catatan, uraian</code>. Bila <code>jumlah</code> kosong, dihitung volume × tarif akun. Referensi yang sudah tercatat ditolak agar tidak dobel.</p>' +
      '<div class="row"><button class="btn" id="iT">⬇ Templat</button><button class="btn primary" id="iF">Pilih file…</button></div><div id="iRes" style="margin-top:12px"></div><div class="actions"><button class="btn" data-close>Tutup</button></div>', { wide: true });
    $('#iT', m.el).onclick = function () {
      unduhExcel('Templat_penerimaan.xlsx', [{ name: 'Penerimaan', rows: [['tanggal', 'kode_akun', 'pembayar', 'nim', 'prodi', 'volume', 'tarif', 'jumlah', 'metode', 'ref', 'catatan'], [today(), 'P.3.1.1', 'Nama Mahasiswa', '24110001', 'TS', 1, '', 1100000, 'Transfer', 'VA-0001', '']] },
        { name: 'Kode akun pendapatan', rows: [['kode', 'uraian', 'tarif', 'satuan', 'prodi']].concat(S.data.akun.filter(function (a) { return a.jenis === 'Pendapatan'; }).map(function (a) { return [a.kode, a.uraian, a.tarif, a.satuan, a.prodi]; })) }]);
    };
    $('#iF', m.el).onclick = function () {
      pilihFile().then(function (file) {
        if (!file) return;
        bacaExcel(file).then(function (rows) {
          rows = rows.map(function (x) { x.kode_akun = x.kode_akun || x.akun || x.kode; return x; });
          return api('imporPenerimaan', { rows: rows, cekSaja: true }).then(function (r) {
            $('#iRes', m.el).innerHTML = '<div class="callout' + (r.galat.length ? ' bad' : ' info') + '"><b>' + r.valid + ' baris valid</b> dari ' + rows.length + ' · total ' + rp(sum(rows, function (x) { return parseRp(x.jumlah) || 0; })) +
              (r.galat.length ? '<br>' + r.galat.length + ' galat:<ul>' + r.galat.slice(0, 12).map(function (g) { return '<li>' + esc(g) + '</li>'; }).join('') + (r.galat.length > 12 ? '<li>…</li>' : '') + '</ul>' : '') + '</div>' +
              (r.valid ? '<div class="row" style="margin-top:10px"><button class="btn primary" id="iGo">Simpan ' + r.valid + ' baris valid' + (r.galat.length ? ' (lewati galat)' : '') + '</button></div>' : '');
            if ($('#iGo', m.el)) $('#iGo', m.el).onclick = function () {
              busy(this, api('imporPenerimaan', { rows: rows, abaikanGalat: true })).then(function (x) { m.close(); toast(x.disimpan + ' penerimaan diimpor.'); return refresh(); }).catch(gagal);
            };
          });
        }).catch(gagal);
      });
    };
  }

  // ============================== KAS (per rekening) ==============================
  ROUTES.kas = function (parts) { pgKas(decodeURIComponent(parts[1] || '')); };
  function kasLabel(k) {
    if (k.jenis === 'Pindah buku') return k.rekening === 'Operasional' && k.rekening_tujuan === 'Kas tunai' ? 'Dropping kas' : 'Pindah buku';
    return k.jenis;
  }
  // baris buku kas untuk satu rekening ('' = gabungan, pindah buku antar-rekening tidak ditampilkan)
  function bkuRows(rek) {
    var d = S.data, ev = [];
    var pen = groupBy(penerimaanSah().filter(function (r) { return !rek || (r.rekening || 'Tampungan') === rek; }), function (r) { return r.tanggal; });
    Object.keys(pen).forEach(function (t) { ev.push({ tgl: t, jenis: 'Penerimaan', uraian: pen[t].length + ' transaksi penerimaan (VA)', masuk: sum(pen[t], function (r) { return r.jumlah; }), keluar: 0, link: '#/penerimaan' }); });
    var bayar = groupBy(rincianDibayar().filter(function (r) { return !rek || rekBayar(r.metode) === rek; }), function (r) { return r.pengajuan_id + '|' + r.tgl_bayar + '|' + rekBayar(r.metode); });
    Object.keys(bayar).forEach(function (k) {
      var rs = bayar[k], p = S.idx.pj[rs[0].pengajuan_id] || {};
      var akun = uniq(rs.map(function (r) { return r.akun_kode; }));
      ev.push({ tgl: rs[0].tgl_bayar, jenis: rs[0].metode === 'Tunai' ? 'Bayar tunai' : 'BNI Direct', kode: akun.length === 1 ? akun[0] : akun.length + ' pos', uraian: (p.nomor || '') + ' ' + (p.judul || '') + ' (' + rs.length + ' baris' + (sum(rs, function (r) { return r.pajak; }) ? ', PPh ' + rp(sum(rs, function (r) { return r.pajak; })) : '') + ')',
        masuk: 0, keluar: sum(rs, function (r) { return r.netto; }), link: '#/pengajuan/' + p.id, bukti: rs[0].ref_bayar || '' });
    });
    d.kas.forEach(function (k) {
      var asal = k.rekening || 'Operasional';
      if (k.jenis === 'Pindah buku') {
        if (!rek) return;
        if (asal === rek) ev.push({ tgl: k.tanggal, jenis: kasLabel(k), uraian: k.uraian + ' → ' + REK_LBL[k.rekening_tujuan], masuk: 0, keluar: k.jumlah, kas: k, bukti: k.no_bukti });
        else if (k.rekening_tujuan === rek) ev.push({ tgl: k.tanggal, jenis: kasLabel(k), uraian: k.uraian + ' ← ' + REK_LBL[asal], masuk: k.jumlah, keluar: 0, kas: k, bukti: k.no_bukti });
        return;
      }
      if (rek && asal !== rek) return;
      var masuk = k.jenis === 'Saldo awal' || k.jenis === 'Masuk';
      ev.push({ tgl: k.tanggal, jenis: k.jenis, kode: k.akun_kode || '', uraian: k.uraian + (k.ref && !/^RK-/.test(k.ref) ? ' · ' + k.ref : '') + (rek ? '' : ' (' + REK_LBL[asal] + ')'), masuk: masuk ? k.jumlah : 0, keluar: masuk ? 0 : k.jumlah, kas: k, bukti: k.no_bukti });
    });
    ev = sortBy(ev, function (e) { return e.tgl + (e.jenis === 'Saldo awal' ? '0' : e.masuk ? '1' : '2'); });
    var s = rek ? saldoRek(rek, 'awalTahun') : d.saldo.awalTahun;
    ev.forEach(function (e) { s += e.masuk - e.keluar; e.saldo = s; });
    return ev;
  }
  function pgKas(rek) {
    if (rek && !REK_LBL[rek]) rek = '';
    var d = S.data, ev = bkuRows(rek);
    var f = S.f.kas || (S.f.kas = { bulan: String(new Date().getFullYear()) === S.tahun ? String(new Date().getMonth() + 1) : '' });
    var masuk = sum(ev, function (e) { return e.masuk; }), keluar = sum(ev, function (e) { return e.keluar; });
    var awal = rek ? saldoRek(rek, 'awalTahun') : d.saldo.awalTahun;
    var pemegang = { Tampungan: peng().nama_bendahara_penerimaan, Operasional: peng().nama_admin || peng().nama_pemegang_kas, 'Kas tunai': peng().nama_pemegang_kas }[rek] || '';
    var html = '<div class="pagehead"><div><h1>Buku Kas ' + (rek ? REK_LBL[rek] : '(gabungan)') + '</h1><p>TA ' + S.tahun + (rek ? (pemegang ? ' · dipegang ' + esc(pemegang) : '') + (rek !== 'Kas tunai' && peng()[rek.toLowerCase() + '_rek'] ? ' · ' + esc(peng()[rek.toLowerCase() + '_bank'] + ' ' + peng()[rek.toLowerCase() + '_rek']) : '') : ' · semua rekening, tanpa pindah buku antar-rekening') + '</p></div><div class="row">' +
      (isAdmin() ? '<button class="btn primary" id="add">+ Mutasi</button>' + (rek === 'Kas tunai' ? '<button class="btn" id="addBel">+ Belanja kas tunai</button>' : '') + (rek === 'Tampungan' || rek === 'Operasional' ? '<button class="btn" id="rk">⬆ Rekening koran</button>' : '') : '') + '<button class="btn" id="xls">⬇ Excel</button></div></div>' +
      '<div class="tabs">' + [['', 'Gabungan'], ['Tampungan', 'Rek. Tampungan'], ['Operasional', 'Rek. Operasional'], ['Kas tunai', 'Kas tunai']].map(function (t) { return '<button data-r="' + esc(t[0]) + '"' + (t[0] === rek ? ' class="on"' : '') + '>' + t[1] + ' <span class="tiny muted">' + rpS(t[0] ? saldoRek(t[0]) : d.saldo.sekarang) + '</span></button>'; }).join('') + '</div>' +
      '<div class="tiles"><div class="tile"><div class="v money">' + rpS(awal) + '</div><div class="l">Saldo awal TA ' + S.tahun + '</div></div>' +
      '<div class="tile good"><div class="v money">' + rpS(masuk) + '</div><div class="l">Masuk</div></div><div class="tile blue"><div class="v money">' + rpS(keluar) + '</div><div class="l">Keluar</div></div>' +
      '<div class="tile accent"><div class="v money">' + rpS(awal + masuk - keluar) + '</div><div class="l">Saldo akhir TA ' + S.tahun + '</div><div class="d">saldo saat ini ' + rp(rek ? saldoRek(rek) : d.saldo.sekarang) + '</div></div>' +
      (rek ? '' : '<div class="tile ' + (d.saldo.utangPajak > 0 ? 'bad' : '') + '"><div class="v money">' + rpS(d.saldo.utangPajak) + '</div><div class="l">PPh dipotong belum disetor</div><div class="d">catat penyetoran sebagai mutasi "Setor pajak"</div></div>') + '</div>' +
      '<div class="filters" style="margin-top:16px"><select id="fB"><option value="">Bulan: semua</option>' + BULAN.map(function (b, i) { return opt(i + 1, b, f.bulan); }).join('') + '</select><span class="count">' +
      { '': 'Pilih tab rekening untuk mencatat mutasi.', Tampungan: 'Pembayaran mahasiswa (VA) masuk ke sini; dana dipindahkan ke Rek. Operasional sebelum pembayaran.', Operasional: 'Sumber transfer BNI Direct; dropping kas ke kas tunai.', 'Kas tunai': 'Belanja kecil dicatat dengan kode pos agar masuk realisasi anggaran.' }[rek] + '</span></div>' +
      '<div class="card" style="padding:0"><div class="tablewrap" style="border:0"><table class="t"><thead><tr><th>Tanggal</th><th>Jenis</th><th>Kode pos</th><th>Bukti</th><th>Uraian</th><th class="r">Masuk</th><th class="r">Keluar</th><th class="r">Saldo</th>' + (isAdmin() ? '<th></th>' : '') + '</tr></thead><tbody id="tb"></tbody></table></div></div>';
    setApp(html);
    var draw = function () {
      var list = ev.filter(function (e) { return !f.bulan || bulanDari(e.tgl) === Number(f.bulan); });
      var pre = f.bulan ? ev.filter(function (e) { return bulanDari(e.tgl) < Number(f.bulan); }) : [];
      var s0 = pre.length ? pre[pre.length - 1].saldo : awal;
      $('#tb').innerHTML = '<tr><td></td><td colspan="6"><b>' + (f.bulan ? 'Saldo bulan sebelumnya' : 'Saldo awal tahun') + '</b></td><td class="r money"><b>' + rp(s0) + '</b></td>' + (isAdmin() ? '<td></td>' : '') + '</tr>' +
        (list.length ? list.map(function (e) {
          return '<tr><td style="white-space:nowrap">' + fmtTgl(e.tgl) + '</td><td><span class="tag ' + (e.masuk ? 'g' : (e.jenis === 'Setor pajak' ? 'w' : '')) + '">' + esc(e.jenis) + '</span></td><td class="small">' + esc(e.kode || '') + '</td><td class="tiny">' + esc(e.bukti || '') + '</td>' +
            '<td class="small">' + (e.link ? '<a href="' + e.link + '">' + esc(e.uraian) + '</a>' : esc(e.uraian)) + '</td>' +
            '<td class="r money">' + (e.masuk ? rp(e.masuk) : '') + '</td><td class="r money">' + (e.keluar ? rp(e.keluar) : '') + '</td><td class="r money"><b>' + rp(e.saldo) + '</b></td>' +
            (isAdmin() ? '<td class="r">' + (e.kas ? '<button class="btn sm" data-k="' + e.kas.id + '">Ubah</button>' : '') + '</td>' : '') + '</tr>';
        }).join('') : '<tr><td colspan="9" class="empty">Belum ada mutasi.</td></tr>');
      $$('[data-k]').forEach(function (b) { b.onclick = function () { formKas(d.kas.find(function (k) { return k.id === b.getAttribute('data-k'); })); }; });
    };
    $$('.tabs button[data-r]').forEach(function (b) { b.onclick = function () { location.hash = '#/kas' + (b.getAttribute('data-r') ? '/' + encodeURIComponent(b.getAttribute('data-r')) : ''); }; });
    $('#fB').onchange = function () { f.bulan = this.value; draw(); };
    if ($('#add')) $('#add').onclick = function () { formKas(null, rek || 'Operasional'); };
    if ($('#addBel')) $('#addBel').onclick = function () { formKas({ tanggal: today(), rekening: 'Kas tunai', jenis: 'Keluar' }, 'Kas tunai'); };
    if ($('#rk')) $('#rk').onclick = function () { imporRekeningKoran(rek); };
    $('#xls').onclick = function () {
      unduhExcel('Buku_Kas_' + (rek || 'Gabungan').replace(/\s/g, '_') + '_' + S.tahun + '.xlsx', [{ name: (rek || 'Gabungan') + ' ' + S.tahun, rows: [['Tanggal', 'Jenis', 'Kode pos', 'Bukti', 'Uraian', 'Masuk', 'Keluar', 'Saldo'], ['', '', '', '', 'Saldo awal tahun', '', '', awal]].concat(ev.map(function (e) { return [e.tgl, e.jenis, e.kode || '', e.bukti || '', e.uraian, e.masuk || '', e.keluar || '', e.saldo]; })) }]);
    };
    draw();
  }
  function formKas(k, rekDefault) {
    k = k || { tanggal: today(), jenis: rekDefault === 'Kas tunai' ? 'Keluar' : 'Pindah buku', rekening: rekDefault || 'Operasional', rekening_tujuan: rekDefault === 'Tampungan' ? 'Operasional' : 'Kas tunai' };
    var rekOpt = function (cur) { return S.data.opsi.rekening.map(function (r) { return opt(r, REK_LBL[r], cur); }).join(''); };
    var m = modal('<h2>' + (k.id ? 'Ubah mutasi ' + esc(k.nomor) : 'Mutasi kas / rekening') + '</h2><p class="muted small">Contoh: <b>Pindah buku</b> Rek. Tampungan → Rek. Operasional sebelum membayar honor; <b>Dropping kas</b> Rek. Operasional → Kas tunai; <b>Keluar</b> dengan kode pos untuk belanja kas tunai; <b>Masuk</b> mis. subsidi minum universitas atau pengembalian SPJ; <b>Setor pajak</b>; <b>Saldo awal</b>.</p><div class="form">' +
      '<label class="f">Rekening<select id="kRk">' + rekOpt(k.rekening || 'Operasional') + '</select></label>' +
      '<label class="f">Jenis<select id="kJ">' + S.data.opsi.jenisKas.map(function (j) { return opt(j, j, k.jenis); }).join('') + '</select></label>' +
      '<label class="f" id="kTjW">Rekening tujuan<select id="kTj">' + rekOpt(k.rekening_tujuan || 'Operasional') + '</select></label>' +
      '<label class="f" id="kAkW">Kode pos (realisasi anggaran)<input id="kAk" list="dlBelanja" value="' + esc(k.akun_kode ? labelAkun(k.akun_kode) : '') + '" placeholder="mis. A.15 Operasional fakultas"></label>' +
      '<label class="f">Tanggal<input type="date" id="kT" value="' + esc(k.tanggal) + '"></label><label class="f">No. bukti / urut<input id="kNb" value="' + esc(k.no_bukti || '') + '"></label>' +
      '<label class="f">Jumlah (Rp)<input id="kN" value="' + esc(k.jumlah ? num(k.jumlah, 0) : '') + '" inputmode="numeric"></label><label class="f">Referensi<input id="kR" value="' + esc(k.ref || '') + '"></label>' +
      '<label class="f full">Uraian<input id="kU" value="' + esc(k.uraian || '') + '" placeholder="mis. Bensin mobil fakultas / Dropping kas November"></label></div>' +
      '<div class="actions">' + (k.id ? '<button class="btn danger" id="kDel">Hapus</button><span class="spacer"></span>' : '') + '<button class="btn" data-close>Batal</button>' + (k.id ? '' : '<button class="btn" id="kGo2">Simpan & catat lagi</button>') + '<button class="btn primary" id="kGo">Simpan</button></div>',
      { onClose: function () { if (S._kasDirty) { S._kasDirty = false; refresh(); } } });
    var el = m.el;
    var sync = function () { var j = $('#kJ', el).value; $('#kTjW', el).hidden = j !== 'Pindah buku'; $('#kAkW', el).hidden = j !== 'Keluar'; };
    $('#kJ', el).onchange = sync; sync();
    var simpan = function (lagi, btn) {
      var j = $('#kJ', el).value;
      var data = { id: k.id, rekening: $('#kRk', el).value, jenis: j, rekening_tujuan: j === 'Pindah buku' ? $('#kTj', el).value : '', akun_kode: j === 'Keluar' ? kodeDariLabel($('#kAk', el).value) : '',
        tanggal: $('#kT', el).value, no_bukti: $('#kNb', el).value, jumlah: parseRp($('#kN', el).value), ref: $('#kR', el).value, uraian: $('#kU', el).value };
      if (j === 'Keluar' && data.rekening === 'Kas tunai' && !data.akun_kode && !confirm('Belanja kas tunai tanpa kode pos tidak masuk realisasi anggaran. Lanjutkan?')) return;
      busy(btn, api('simpanKas', { kas: data })).then(function (x) {
        toast(x.nomor + ' tersimpan · ' + rp(x.jumlah)); S._kasDirty = true;
        if (lagi) { $('#kU', el).value = ''; $('#kN', el).value = ''; $('#kNb', el).value = ''; $('#kU', el).focus(); return; }
        m.close();
      }).catch(gagal);
    };
    $('#kGo', el).onclick = function () { simpan(false, this); };
    if ($('#kGo2', el)) $('#kGo2', el).onclick = function () { simpan(true, this); };
    if ($('#kDel', el)) $('#kDel', el).onclick = function () {
      var b = this; konfirmasi('Hapus mutasi?', esc(k.uraian) + ' · ' + rp(k.jumlah), 'Hapus', true).then(function (y) { if (y) busy(b, api('hapusKas', { id: k.id })).then(function () { S._kasDirty = true; m.close(); toast('Mutasi dihapus.'); }).catch(gagal); });
    };
  }

  // ---------- impor rekening koran BNI ----------
  function parseAmt(v) {
    if (typeof v === 'number') return v;
    var s = String(v || '').replace(/[^\d,.\-]/g, '');
    if (!s) return 0;
    if (/^-?\d{1,3}(,\d{3})+(\.\d+)?$/.test(s)) s = s.replace(/,/g, '');
    else if (/^-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(s)) s = s.replace(/\./g, '').replace(',', '.');
    else if (/^-?\d+,\d{1,2}$/.test(s)) s = s.replace(',', '.');
    var n = Number(s); return isNaN(n) ? 0 : n;
  }
  var BLN_EN = { jan: 1, feb: 2, mar: 3, apr: 4, may: 5, mei: 5, jun: 6, jul: 7, aug: 8, agu: 8, agt: 8, sep: 9, oct: 10, okt: 10, nov: 11, dec: 12, des: 12 };
  function normTgl(v) {
    if (!v) return '';
    if (typeof v === 'number' && v > 20000 && v < 80000) { var d = new Date(Math.round((v - 25569) * 86400000)); return d.toISOString().slice(0, 10); }
    var s = String(v).trim(), m;
    if ((m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/))) return m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
    if ((m = s.match(/^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{2,4})/))) { var y = m[3].length === 2 ? '20' + m[3] : m[3]; return y + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2); }
    if ((m = s.match(/^(\d{1,2})[\s\-\/]([A-Za-z]{3})[A-Za-z]*[\s\-\/](\d{2,4})/)) && BLN_EN[m[2].toLowerCase()]) { var y2 = m[3].length === 2 ? '20' + m[3] : m[3]; return y2 + '-' + ('0' + BLN_EN[m[2].toLowerCase()]).slice(-2) + '-' + ('0' + m[1]).slice(-2); }
    return '';
  }
  // baca tabel dengan deteksi baris judul (rekening koran biasanya diawali beberapa baris informasi)
  function bacaTabel(file) {
    return loadXlsx().then(function (X) {
      return bacaWorkbook(X, file).then(function (wb) {
        var aoa = X.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, defval: '', raw: true });
        var kunci = /tanggal|tgl|date|keterangan|uraian|description|remark|debet|debit|kredit|credit|mutasi|saldo|balance|journal|jurnal/i;
        var hi = 0, best = 0;
        aoa.slice(0, 40).forEach(function (r, i) { var n = r.filter(function (c) { return kunci.test(String(c)); }).length; if (n > best) { best = n; hi = i; } });
        var head = aoa[hi].map(function (h, i) { return String(h || 'kolom ' + (i + 1)).trim(); });
        var rows = aoa.slice(hi + 1).filter(function (r) { return r.some(function (c) { return c !== '' && c != null; }); }).map(function (r) {
          return r.map(function (c) { return c instanceof Date ? c.getFullYear() + '-' + ('0' + (c.getMonth() + 1)).slice(-2) + '-' + ('0' + c.getDate()).slice(-2) : c; });
        });
        return { head: head, rows: rows };
      });
    });
  }
  function tebakKolom(head) {
    var f = function (re) { var i = head.findIndex(function (h) { return re.test(h); }); return i; };
    return {
      tanggal: f(/^(tgl|tanggal|post|date|trans|value)/i) >= 0 ? f(/^(tgl|tanggal|post|date|trans|value)/i) : f(/tanggal|date/i),
      ket: f(/keterangan|uraian|description|remark|deskripsi|narasi|berita/i),
      debet: f(/^(debet|debit|db|mutasi debet|withdraw)/i) >= 0 ? f(/^(debet|debit|db|mutasi debet|withdraw)/i) : f(/debet|debit/i),
      kredit: f(/^(kredit|credit|cr|mutasi kredit|deposit)/i) >= 0 ? f(/^(kredit|credit|cr|mutasi kredit|deposit)/i) : f(/kredit|credit/i),
      jumlah: f(/^(mutasi|amount|jumlah|nominal)$/i),
      dk: f(/^(d\/k|db\/cr|dk|d\/c|tipe|type|jenis)$/i),
      ref: f(/journal|jurnal|ref|no\.? ?transaksi|teller/i)
    };
  }
  function imporRekeningKoran(rek) {
    rek = rek || 'Tampungan';
    var st = { data: null, map: null, rows: [], akunDef: '' };
    var m = modal('<h2>Impor rekening koran ' + esc(REK_LBL[rek]) + '</h2><p class="muted small">Unggah mutasi rekening dari BNI (Excel/CSV rekening koran atau mutasi BNI Direct). Baris <b>kredit</b> dicatat sebagai <b>penerimaan</b> (pilih akun pendapatannya); baris <b>debet</b> dicatat sebagai <b>pindah buku</b> ke rekening lain atau <b>keluar</b>. Mutasi yang sudah pernah diimpor otomatis dilewati.</p>' +
      '<div class="row"><button class="btn primary" id="rkF">Pilih file…</button><span class="small muted" id="rkInfo"></span></div><div id="rkMap" style="margin-top:10px"></div><div id="rkTbl" style="margin-top:10px"></div>' +
      '<div class="actions"><button class="btn" data-close>Tutup</button><button class="btn primary" id="rkGo" disabled>Simpan</button></div>', { wide: true, noFocus: true });
    var el = m.el;
    var hash = function (s) { var h = 0; for (var i = 0; i < s.length; i++) { h = ((h << 5) - h + s.charCodeAt(i)) | 0; } return (h >>> 0).toString(36); };
    var bangun = function () {
      var mp = st.map, cnt = {};
      st.rows = st.data.rows.map(function (r) {
        var tgl = normTgl(r[mp.tanggal]), ket = String(mp.ket >= 0 ? r[mp.ket] : '').trim();
        var db = 0, cr = 0;
        if (mp.debet >= 0 || mp.kredit >= 0) { db = Math.abs(parseAmt(mp.debet >= 0 ? r[mp.debet] : 0)); cr = Math.abs(parseAmt(mp.kredit >= 0 ? r[mp.kredit] : 0)); }
        else if (mp.jumlah >= 0) { var a = parseAmt(r[mp.jumlah]), dk = String(mp.dk >= 0 ? r[mp.dk] : '').toUpperCase(); if (/^D/.test(dk) || a < 0) db = Math.abs(a); else cr = Math.abs(a); }
        if (!tgl || (!db && !cr)) return null;
        var base = String(mp.ref >= 0 && r[mp.ref] ? r[mp.ref] : '') || (tgl + '|' + (db || cr) + '|' + ket);
        cnt[base] = (cnt[base] || 0) + 1;
        var ref = 'RK-' + rek.charAt(0) + '-' + (mp.ref >= 0 && r[mp.ref] ? String(r[mp.ref]).trim() : hash(base)) + (cnt[base] > 1 ? '-' + cnt[base] : '');
        var tindakan = cr ? 'penerimaan' : (/operasional|pindah|o\/b|overbook|setor|trf ke/i.test(ket) || rek === 'Tampungan' ? 'pindah' : 'keluar');
        if (cr && rek !== 'Tampungan') tindakan = 'masuk';
        if (/saldo awal|opening|saldo akhir|closing|total/i.test(ket) && !tgl) return null;
        return { tanggal: tgl, keterangan: ket, debet: db, kredit: cr, jumlah: db || cr, ref: ref, tindakan: tindakan, akun_kode: '' };
      }).filter(Boolean);
      gambar();
    };
    var gambar = function () {
      var pen = st.rows.filter(function (r) { return r.kredit; }), db = st.rows.filter(function (r) { return r.debet; });
      $('#rkTbl', el).innerHTML = '<div class="row" style="margin-bottom:8px"><b>' + st.rows.length + ' mutasi</b><span class="small muted">kredit ' + pen.length + ' · ' + rp(sum(pen, function (r) { return r.kredit; })) + ' — debet ' + db.length + ' · ' + rp(sum(db, function (r) { return r.debet; })) + '</span><span class="spacer"></span>' +
        '<label class="small">Akun pendapatan untuk semua kredit <input id="rkAk" list="dlPendapatan" style="width:300px" placeholder="mis. P.3.1.1 SPP Tetap Kelas B — Teknik Sipil" value="' + esc(st.akunDef ? labelAkun(st.akunDef) : '') + '"></label></div>' +
        '<div class="tablewrap" style="max-height:380px"><table class="t ed"><thead><tr><th>Tanggal</th><th>Keterangan</th><th class="r">Debet</th><th class="r">Kredit</th><th>Dicatat sebagai</th><th>Akun / tujuan</th></tr></thead><tbody>' +
        st.rows.map(function (r, i) {
          var opsi = r.kredit ? [['penerimaan', 'Penerimaan'], ['masuk', 'Kas masuk lain'], ['abaikan', 'Abaikan']] : [['pindah', 'Pindah buku'], ['keluar', 'Keluar'], ['abaikan', 'Abaikan']];
          return '<tr data-i="' + i + '"><td style="white-space:nowrap">' + fmtTgl(r.tanggal) + '</td><td class="small" style="max-width:320px">' + esc(r.keterangan) + '</td><td class="r money">' + (r.debet ? rp(r.debet) : '') + '</td><td class="r money">' + (r.kredit ? rp(r.kredit) : '') + '</td>' +
            '<td><select class="tdk">' + opsi.map(function (o) { return opt(o[0], o[1], r.tindakan); }).join('') + '</select></td>' +
            '<td>' + (r.kredit ? '<input class="rak" list="dlPendapatan" placeholder="akun default" value="' + esc(r.akun_kode ? labelAkun(r.akun_kode) : '') + '">' : '<select class="rtj">' + S.data.opsi.rekening.filter(function (x) { return x !== rek; }).map(function (x) { return opt(x, REK_LBL[x], r.rekening_tujuan || (rek === 'Tampungan' ? 'Operasional' : 'Kas tunai')); }).join('') + '</select>') + '</td></tr>';
        }).join('') + '</tbody></table></div>';
      $('#rkAk', el).onchange = function () { st.akunDef = kodeDariLabel(this.value); };
      $$('#rkTbl tr[data-i]', el).forEach(function (tr) {
        var r = st.rows[Number(tr.getAttribute('data-i'))];
        $('.tdk', tr).onchange = function () { r.tindakan = this.value; };
        var a = $('.rak', tr); if (a) a.onchange = function () { r.akun_kode = kodeDariLabel(this.value); };
        var t = $('.rtj', tr); if (t) t.onchange = function () { r.rekening_tujuan = this.value; };
      });
      $('#rkGo', el).disabled = !st.rows.length;
    };
    var mapUi = function () {
      var h = st.data.head, mp = st.map;
      var sel = function (k, lbl) { return '<label class="f">' + lbl + '<select data-m="' + k + '">' + opt(-1, '–', mp[k]) + h.map(function (x, i) { return opt(i, x, mp[k]); }).join('') + '</select></label>'; };
      $('#rkMap', el).innerHTML = '<details' + (mp.tanggal < 0 || (mp.debet < 0 && mp.kredit < 0 && mp.jumlah < 0) ? ' open' : '') + '><summary class="small">Pemetaan kolom (terdeteksi otomatis — ubah bila tidak sesuai)</summary><div class="form" style="grid-template-columns:repeat(4,1fr);margin-top:8px">' +
        sel('tanggal', 'Tanggal') + sel('ket', 'Keterangan') + sel('debet', 'Debet') + sel('kredit', 'Kredit') + sel('jumlah', 'Jumlah (bila satu kolom)') + sel('dk', 'Penanda D/K') + sel('ref', 'No. referensi/jurnal') + '</div></details>';
      $$('[data-m]', el).forEach(function (s) { s.onchange = function () { mp[s.getAttribute('data-m')] = Number(s.value); bangun(); }; });
    };
    $('#rkF', el).onclick = function () {
      pilihFile('.xlsx,.xls,.csv').then(function (file) {
        if (!file) return;
        bacaTabel(file).then(function (t) {
          st.data = t; st.map = tebakKolom(t.head);
          $('#rkInfo', el).textContent = file.name + ' · ' + t.rows.length + ' baris';
          mapUi(); bangun();
        }).catch(gagal);
      });
    };
    $('#rkGo', el).onclick = function () {
      var b = this;
      var rows = st.rows.map(function (r) { var o = Object.assign({}, r); if (o.tindakan === 'penerimaan' && !o.akun_kode) o.akun_kode = st.akunDef; return o; });
      var kurang = rows.filter(function (r) { return r.tindakan === 'penerimaan' && !r.akun_kode; }).length;
      if (kurang) return toast(kurang + ' baris kredit belum punya akun pendapatan. Isi akun default atau per baris, atau pilih Abaikan.', true);
      busy(b, api('imporRekeningKoran', { rekening: rek, rows: rows })).then(function (r) {
        if (r.galat.length && !r.disimpan) {
          return konfirmasi('Ada ' + r.galat.length + ' baris bermasalah', '<ul>' + r.galat.slice(0, 8).map(function (g) { return '<li>' + esc(g) + '</li>'; }).join('') + '</ul><p>Simpan baris lain yang valid?</p>', 'Simpan yang valid').then(function (y) {
            if (!y) return;
            return api('imporRekeningKoran', { rekening: rek, rows: rows, abaikanGalat: true }).then(selesai);
          });
        }
        selesai(r);
      }).catch(gagal);
      function selesai(r) { m.close(); toast(r.penerimaan + ' penerimaan, ' + r.kas + ' mutasi kas tersimpan' + (r.dobel ? ' · ' + r.dobel + ' sudah ada (dilewati)' : '')); refresh(); }
    };
  }

  // ============================== ANGGARAN ==============================
  ROUTES.anggaran = function (parts) { if (parts[1] === 'susun') { if (!bisaAnggaran()) { location.hash = '#/anggaran'; return; } return pgSusunPagu(); } pgAnggaran(); };
  function pgSusunPagu() {
    var agBy = {}; S.data.anggaran.forEach(function (a) { agBy[a.akun_kode] = a; });
    var leaves = S.data.akun.filter(function (a) { return a.jenis === 'Belanja' && (a.aktif !== false || agBy[a.kode]); });
    var f = { bag: '', q: '', isi: false };
    var bags = uniq(leaves.map(function (a) { return a.bagian; }));
    var st = {};
    leaves.forEach(function (a) { var g = agBy[a.kode]; st[a.kode] = { tarif: g && g.tarif !== '' && g.tarif != null ? g.tarif : a.tarif, volume: g ? g.volume : '', satuan: g ? g.satuan : String(a.satuan || '').replace(/^per\s+/i, ''), pagu: g ? g.pagu : '', ada: !!g, ubah: false }; });
    setApp('<div class="pagehead"><div><div class="small"><a href="#/anggaran">← Anggaran</a></div><h1>Susun pagu per pos · ' + S.tahun + '</h1><p>Pagu = tarif × volume (mis. 300.000 × 12 bulan). Tarif terisi dari nomenklatur; boleh diubah untuk anggaran. Pos dengan volume/pagu kosong tidak disimpan.</p></div>' +
      '<div class="row"><button class="btn primary" id="save">Simpan pagu</button></div></div>' +
      '<div class="filters"><select id="fB"><option value="">Bagian: semua</option>' + bags.map(function (b) { return opt(b, b); }).join('') + '</select><input type="search" id="fQ" placeholder="Cari kode / uraian…"><label class="check" style="padding:0"><input type="checkbox" id="fI"> hanya yang berpagu</label><span class="count" id="fC"></span></div>' +
      '<div class="card" style="padding:0"><div class="tablewrap" style="border:0"><table class="t ed"><thead><tr><th>Kode</th><th>Item</th><th class="r">Tarif</th><th class="r">Volume</th><th>Satuan</th><th class="r">Pagu</th></tr></thead><tbody id="tb"></tbody></table></div></div>' +
      '<div class="sumbar"><div><div class="k">Pos berpagu</div><div class="v" id="sN">0</div></div><div><div class="k">Total pagu belanja</div><div class="v" id="sT">0</div></div><span class="spacer"></span><button class="btn amber" id="save2">Simpan pagu</button></div>');
    var hitung = function (x) { var t = parseRp(x.tarif), v = parseNum(x.volume); return x.volume !== '' && x.volume != null && t >= 0 && v >= 0 ? Math.round(t * v) : parseRp(x.pagu) || 0; };
    var total = function () { var n = 0, t = 0; Object.keys(st).forEach(function (k) { var p = hitung(st[k]); if (p) { n++; t += p; } }); $('#sN').textContent = n; $('#sT').textContent = rp(t); };
    var draw = function () {
      var q = f.q.toLowerCase(), lastK = '', out = '', n = 0;
      leaves.forEach(function (a) {
        var x = st[a.kode];
        if (f.bag && a.bagian !== f.bag) return;
        if (q && (a.kode + ' ' + a.uraian).toLowerCase().indexOf(q) < 0) return;
        if (f.isi && !hitung(x)) return;
        n++;
        if (a.kelompok !== lastK) { out += '<tr><td colspan="6" style="background:#f7f9fb"><b>' + esc(a.kelompok) + '</b></td></tr>'; lastK = a.kelompok; }
        out += '<tr data-k="' + esc(a.kode) + '"><td class="tiny" style="white-space:nowrap">' + esc(a.kode) + '</td><td class="small">' + esc(a.uraian) + '</td><td><input class="n tarif" value="' + esc(x.tarif === '' || x.tarif == null ? '' : num(parseRp(x.tarif), 0)) + '"></td>' +
          '<td><input class="n vol" value="' + esc(x.volume === '' || x.volume == null ? '' : x.volume) + '" placeholder="–"></td><td><input class="sat" style="width:120px" value="' + esc(x.satuan || '') + '"></td><td class="r money c-p">' + (hitung(x) ? rp(hitung(x)) : '<input class="n pg" style="width:110px" placeholder="atau isi pagu">') + '</td></tr>';
      });
      $('#tb').innerHTML = out || '<tr><td colspan="6" class="empty">Tidak ada pos.</td></tr>';
      $('#fC').textContent = n + ' pos';
      $$('#tb tr[data-k]').forEach(function (tr) {
        var x = st[tr.getAttribute('data-k')];
        var upd = function () { x.ubah = true; var p = hitung(x); var c = $('.c-p', tr); if (p && x.volume !== '') c.innerHTML = rp(p); total(); };
        $('.tarif', tr).oninput = function () { x.tarif = this.value === '' ? '' : parseRp(this.value); upd(); };
        $('.vol', tr).oninput = function () { x.volume = this.value.trim() === '' ? '' : parseNum(this.value); if (x.volume === '') $('.c-p', tr).innerHTML = '<input class="n pg" style="width:110px" placeholder="atau isi pagu">'; bindPg(); upd(); };
        $('.sat', tr).oninput = function () { x.satuan = this.value; x.ubah = true; };
        var bindPg = function () { var pg = $('.pg', tr); if (pg) pg.oninput = function () { x.pagu = parseRp(this.value) || ''; x.ubah = true; total(); }; };
        bindPg();
      });
      total();
    };
    $('#fB').onchange = function () { f.bag = this.value; draw(); };
    $('#fQ').oninput = debounce(function () { f.q = $('#fQ').value; draw(); }, 200);
    $('#fI').onchange = function () { f.isi = this.checked; draw(); };
    var simpan = function () {
      var list = Object.keys(st).filter(function (k) { return st[k].ubah; }).map(function (k) {
        var x = st[k], vol = x.volume === '' || x.volume == null ? '' : x.volume;
        return { tahun: S.tahun, akun_kode: k, tarif: x.tarif, volume: vol, satuan: x.satuan, pagu: vol === '' ? (x.pagu || 0) : '', hapusBilaNol: true };
      });
      if (!list.length) return toast('Belum ada perubahan.');
      busy(this, api('simpanAnggaran', { list: list })).then(function () { toast(list.length + ' pos disimpan.'); return loadData(true).then(function () { location.hash = '#/anggaran'; }); }).catch(gagal);
    };
    $('#save').onclick = simpan; $('#save2').onclick = simpan;
    draw();
  }
  function realisasiPos(a) {
    var kode = a.akun_kode, pend = kode.charAt(0) === 'P';
    var real = 0, terikat = 0;
    if (pend) real = sum(penerimaanSah().filter(function (r) { return cocok(r.akun_kode, kode); }), function (r) { return r.jumlah; });
    else {
      real = sum(belanjaRealisasi().filter(function (r) { return cocok(r.akun_kode, kode); }), function (r) { return r.bruto; });
      terikat = sum(S.data.rincian.filter(function (r) { var p = S.idx.pj[r.pengajuan_id]; return p && TERIKAT[p.status] && r.status_bayar !== 'Dibayar' && String(p.tanggal).slice(0, 4) === S.tahun && cocok(r.akun_kode, kode); }), function (r) { return r.bruto; });
    }
    return { a: a, kode: kode, nama: namaPos(kode), pend: pend, pagu: a.pagu, real: real, terikat: terikat, persen: pct(real + terikat, a.pagu) };
  }
  function posRow(x) {
    var p1 = x.pagu ? Math.min(100, x.real / x.pagu * 100) : 0, p2 = x.pagu ? Math.min(100 - p1, x.terikat / x.pagu * 100) : 0;
    var over = x.real + x.terikat > x.pagu && x.pagu > 0;
    return '<div class="pos-row"><div class="top"><div><span class="kd">' + esc(x.kode) + '</span><span class="nm">' + esc(x.nama) + '</span></div><div class="small"><b class="money">' + rp(x.real) + '</b>' + (x.terikat ? ' + <span class="money" style="color:#0c7c86">' + rp(x.terikat) + ' disetujui</span>' : '') +
      ' / <span class="money">' + rp(x.pagu) + '</span> · <span class="' + (over ? 'over' : '') + '">' + num(x.persen, 1) + '%</span></div></div>' +
      '<div class="bar2"><i style="width:' + p1 + '%;background:' + (x.pend ? 'var(--good)' : over ? 'var(--bad)' : 'var(--bar)') + '"></i><i style="width:' + p2 + '%;background:#7cc7cf"></i></div></div>';
  }
  function opsiPos() {
    var m = {};
    S.data.akun.forEach(function (a) {
      var b = String(a.bagian || '').split(' ')[0], k = String(a.kelompok || '').split(' ')[0];
      if (b) m[b] = m[b] || a.bagian;
      if (k) m[k] = m[k] || a.kelompok;
      if (a.induk && a.induk !== k && (S.idx.induk[a.induk] || []).length > 1) m[a.induk] = m[a.induk] || a.induk + ' ' + judulGrup(S.idx.induk[a.induk]);
      m[a.kode] = a.kode + ' ' + a.uraian;
    });
    m.P = 'P Seluruh pendapatan';
    return Object.keys(m).sort(function (x, y) { return x.localeCompare(y, 'id', { numeric: true }); }).map(function (k) { return { kode: k, label: m[k] }; });
  }
  function pgAnggaran() {
    var list = S.data.anggaran.map(realisasiPos);
    var bel = sortBy(list.filter(function (x) { return !x.pend; }), function (x) { return x.kode; }), pen = sortBy(list.filter(function (x) { return x.pend; }), function (x) { return x.kode; });
    var topB = posTidakTumpang(S.data.anggaran.filter(function (a) { return a.akun_kode.charAt(0) !== 'P'; })).map(realisasiPos);
    var topP = posTidakTumpang(S.data.anggaran.filter(function (a) { return a.akun_kode.charAt(0) === 'P'; })).map(realisasiPos);
    var tile = function (arr, l, cls) { var pg = sum(arr, function (x) { return x.pagu; }), rl = sum(arr, function (x) { return x.real; }); return '<div class="tile ' + cls + '"><div class="v money">' + (pg ? num(pct(rl, pg), 1) + '<small>%</small>' : '–') + '</div><div class="l">' + l + '</div><div class="d">' + rpS(rl) + ' dari ' + rpS(pg) + '</div></div>'; };
    var html = '<div class="pagehead"><div><h1>Anggaran ' + S.tahun + '</h1><p>Pagu per kode akun/kelompok dan realisasinya. Pos dapat berupa bagian (A–D), kelompok (mis. B.1), atau akun rinci.</p></div><div class="row">' +
      (bisaAnggaran() ? '<a class="btn primary" href="#/anggaran/susun">Susun pagu per pos</a><button class="btn" id="add">+ Pos / target</button>' : '') + '<button class="btn" id="xls">⬇ Excel</button></div></div>' +
      '<div class="tiles">' + tile(topB, 'Realisasi belanja (dibayar)', 'blue') + tile(topP, 'Realisasi pendapatan', 'good') +
      '<div class="tile"><div class="v money">' + rpS(sum(topB, function (x) { return x.terikat; })) + '</div><div class="l">Belanja disetujui belum dibayar</div><div class="d">sudah mengikat pagu</div></div></div>' +
      '<div class="grid g2" style="margin-top:16px"><div class="card"><h2>Belanja</h2><div class="sub">Biru = dibayar · hijau muda = disetujui belum dibayar · merah = melampaui pagu</div>' + (bel.length ? bel.map(function (x) { return posEdit(x); }).join('') : '<div class="empty">Belum ada pos anggaran belanja.</div>') + '</div>' +
      '<div class="card"><h2>Pendapatan (target)</h2><div class="sub">Realisasi dari penerimaan tercatat</div>' + (pen.length ? pen.map(function (x) { return posEdit(x); }).join('') : '<div class="empty">Belum ada target pendapatan.</div>') + '</div></div>';
    setApp(html);
    $$('[data-pos]').forEach(function (b) { b.onclick = function () { formPos(S.data.anggaran.find(function (a) { return a.id === b.getAttribute('data-pos'); })); }; });
    if ($('#add')) $('#add').onclick = function () { formPos(null); };
    $('#xls').onclick = function () {
      unduhExcel('Anggaran_' + S.tahun + '.xlsx', [{ name: 'Anggaran ' + S.tahun, rows: [['Kode', 'Pos', 'Jenis', 'Pagu', 'Realisasi', 'Disetujui belum dibayar', 'Sisa', '%', 'Catatan']].concat(list.map(function (x) { return [x.kode, x.nama, x.pend ? 'Pendapatan' : 'Belanja', x.pagu, x.real, x.terikat, x.pagu - x.real - x.terikat, x.persen, x.a.catatan]; })) }]);
    };
  }
  function posEdit(x) { return '<div style="position:relative">' + posRow(x) + (bisaAnggaran() ? '<button class="btn sm ghost" style="position:absolute;right:-8px;bottom:-2px" data-pos="' + x.a.id + '">✎</button>' : '') + (x.a.catatan ? '<div class="tiny muted" style="margin-top:-6px;padding-bottom:6px">' + esc(x.a.catatan) + '</div>' : '') + '</div>'; }
  function formPos(a) {
    a = a || { tahun: S.tahun, akun_kode: '', pagu: '' };
    var ops = opsiPos();
    var m = modal('<h2>' + (a.id ? 'Ubah pos anggaran' : 'Pos anggaran ' + esc(S.tahun)) + '</h2><datalist id="dlPos">' + ops.map(function (o) { return '<option value="' + esc(o.kode + ' · ' + o.label.slice(o.kode.length + 1)) + '">'; }).join('') + '</datalist>' +
      '<div class="form"><label class="f full">Kode akun / kelompok<input id="aK" list="dlPos" value="' + esc(a.akun_kode ? a.akun_kode + ' · ' + namaPos(a.akun_kode) : '') + '"' + (a.id ? ' disabled' : '') + ' placeholder="mis. B.1 (Dosen mengajar kelas B) atau P.18"></label>' +
      '<label class="f">Pagu (Rp)<input id="aP" value="' + esc(a.pagu ? num(a.pagu, 0) : '') + '" inputmode="numeric"></label><label class="f">Catatan<input id="aC" value="' + esc(a.catatan || '') + '"></label></div>' +
      '<div class="actions">' + (a.id ? '<button class="btn danger" id="aDel">Hapus</button><span class="spacer"></span>' : '') + '<button class="btn" data-close>Batal</button><button class="btn primary" id="aGo">Simpan</button></div>');
    $('#aGo', m.el).onclick = function () {
      busy(this, api('simpanAnggaran', { tahun: S.tahun, akun_kode: a.id ? a.akun_kode : kodeDariLabel($('#aK', m.el).value), pagu: parseRp($('#aP', m.el).value), catatan: $('#aC', m.el).value }))
        .then(function () { m.close(); toast('Pos anggaran tersimpan.'); return refresh(); }).catch(gagal);
    };
    if ($('#aDel', m.el)) $('#aDel', m.el).onclick = function () { busy(this, api('hapusAnggaran', { id: a.id })).then(function () { m.close(); toast('Pos dihapus.'); return refresh(); }).catch(gagal); };
  }

  // ============================== LAPORAN ==============================
  ROUTES.laporan = pgLaporan;
  function ttdBlok(judulKiri) {
    var g = peng();
    return { kota: (g.kota || 'Yogyakarta') + ', ' + fmtTglPanjang(today()), dekan: g.nama_dekan || '', wd2: g.nama_wd2 || '', kas: g.nama_pemegang_kas || g.nama_admin || '' };
  }
  function ttdRows(ncol) {
    var t = ttdBlok(), pad = function (arr) { var r = arr.slice(); while (r.length < ncol) r.push(''); return r; };
    var c = Math.max(4, ncol - 3);
    var row = function (a, b, d) { var r = new Array(ncol).fill(''); r[1] = a; r[Math.floor(ncol / 2)] = b; r[c] = d; return r; };
    return [[], row('', '', t.kota), row('Mengetahui, Dekan', 'Wakil Dekan II', 'Pemegang Kas'), [], [], [], row(t.dekan, t.wd2, t.kas)];
  }
  function ttdHtml() {
    var t = ttdBlok();
    return '<div class="grid g3 small" style="margin-top:18px;text-align:center"><div>Mengetahui,<br>Dekan<br><br><br><b>' + esc(t.dekan || '…') + '</b></div><div><br>Wakil Dekan II<br><br><br><b>' + esc(t.wd2 || '…') + '</b></div><div>' + esc(t.kota) + '<br>Pemegang Kas<br><br><br><b>' + esc(t.kas || '…') + '</b></div></div>';
  }
  // --- data Realisasi format FT ---
  function dataRealisasi() {
    var bel = belanjaRealisasi(), ag = S.data.anggaran.filter(function (a) { return a.akun_kode.charAt(0) !== 'P'; });
    var agBy = {}; ag.forEach(function (a) { agBy[a.akun_kode] = a; });
    var kelompok = {}, urutK = [];
    S.data.akun.forEach(function (a) {
      if (a.jenis !== 'Belanja') return;
      var k = String(a.kelompok).split(' ')[0];
      if (!kelompok[k]) { kelompok[k] = { kode: k, nama: String(a.kelompok).slice(k.length + 1), bagian: a.bagian, leaves: [] }; urutK.push(k); }
      kelompok[k].leaves.push(a);
    });
    var out = [];
    urutK.forEach(function (k) {
      var K = kelompok[k];
      var posAg = ag.filter(function (a) { return a.akun_kode !== k && cocok(a.akun_kode, k); });
      posAg = posAg.filter(function (a) { return !posAg.some(function (b) { return b !== a && cocok(a.akun_kode, b.akun_kode); }); });
      var kodes = posAg.map(function (a) { return a.akun_kode; });
      bel.forEach(function (r) { if (cocok(r.akun_kode, k) && !kodes.some(function (c) { return cocok(r.akun_kode, c); }) && kodes.indexOf(r.akun_kode) < 0) kodes.push(r.akun_kode); });
      if (!kodes.length && !agBy[k]) return;
      kodes.sort(function (a, b) { return a.localeCompare(b, 'id', { numeric: true }); });
      var pos = kodes.map(function (c) {
        var a = agBy[c] || {}, ak = S.idx.akun[c];
        var bln = []; for (var m = 1; m <= 12; m++) bln.push(sum(bel.filter(function (r) { return cocok(r.akun_kode, c) && bulanDari(r.tanggal) === m; }), function (r) { return r.bruto; }));
        return { kode: c, uraian: ak ? ak.uraian : namaPos(c), tarif: a.tarif !== '' && a.tarif != null ? a.tarif : (ak ? ak.tarif : ''), satuan: a.satuan || (ak ? ak.satuan : ''), volume: a.volume, pagu: Number(a.pagu || 0), bln: bln, jumlah: sum(bln, function (x) { return x; }) };
      });
      var paguK = agBy[k] ? Number(agBy[k].pagu) : sum(pos, function (p) { return p.pagu; });
      var realK = sum(pos, function (p) { return p.jumlah; });
      out.push({ kode: k, nama: K.nama, bagian: K.bagian, pos: pos, pagu: paguK, real: realK, saldo: paguK - realK });
    });
    return out;
  }
  function dataBni() {
    var g = groupBy(belanjaRealisasi().filter(function (r) { return r.sumber === 'BNI Direct'; }), function (r) { return r.pengajuan_id + '|' + r.akun_kode + '|' + r.tanggal; });
    return sortBy(Object.keys(g).map(function (k) {
      var rs = g[k], r0 = rs[0];
      return { tanggal: r0.tanggal, kode: r0.akun_kode, uraian: r0.judul + (rs.length === 1 && r0.nama ? ' — ' + r0.nama : ' (' + rs.length + ' penerima)'), jumlah: sum(rs, function (r) { return r.netto; }), bruto: sum(rs, function (r) { return r.bruto; }), nomor: r0.nomor, pid: r0.pengajuan_id };
    }), function (x) { return x.tanggal + x.kode; });
  }
  function pgLaporan() {
    var f = S.f.lap || (S.f.lap = { tab: 'realisasi', dari: 1, sampai: 12 });
    var tabs = { realisasi: 'Realisasi pengeluaran (format FT)', bni: 'Pembayaran BNI Direct', kastunai: 'Laporan kas tunai', bulanan: 'Ringkasan bulanan', belanja: 'Belanja per akun', penerimaan: 'Penerimaan per akun', penerima: 'Rekap per penerima (PPh)', kategori: 'Per kategori' };
    setApp('<div class="pagehead"><div><h1>Laporan</h1><p>TA ' + S.tahun + ' · realisasi = pembayaran BNI Direct/tunai yang dikonfirmasi + belanja kas tunai berkode pos</p></div><div class="row">' +
      '<select id="lD" style="width:auto">' + BULAN.map(function (b, i) { return opt(i + 1, 'Dari ' + b, f.dari); }).join('') + '</select><select id="lS" style="width:auto">' + BULAN.map(function (b, i) { return opt(i + 1, 's.d. ' + b, f.sampai); }).join('') + '</select>' +
      '<button class="btn primary" id="xls">⬇ Unduh Excel</button></div></div><div class="tabs" id="tabs">' + Object.keys(tabs).map(function (k) { return '<button data-t="' + k + '"' + (f.tab === k ? ' class="on"' : '') + '>' + tabs[k] + '</button>'; }).join('') + '</div><div id="lapBody"></div>');
    var cur = null;
    var inR = function (s) { var b = bulanDari(s); return b >= f.dari && b <= f.sampai; };
    var tblSederhana = function (head, rows, catatan) {
      var isNum = head.map(function (h, i) { return rows.length && rows.every(function (r) { return typeof r[i] === 'number'; }); });
      var foot = head.map(function (h, i) { return i === 0 ? 'JUMLAH' : (isNum[i] ? sum(rows, function (r) { return r[i]; }) : ''); });
      var fmt = function (c, i) { return /Transaksi|Baris|Pengajuan/.test(head[i]) ? num(c, 0) : rp(c); };
      cur = { excel: function (judul) { return [{ name: tabs[f.tab], rows: [[(peng().fakultas || 'Fakultas Teknik') + ' ' + (peng().instansi || '')], [judul], []].concat([head]).concat(rows).concat([foot]) }]; } };
      return '<div class="card" style="padding:0"><div class="tablewrap" style="border:0"><table class="t"><thead><tr>' + head.map(function (h, i) { return '<th' + (isNum[i] ? ' class="r"' : '') + '>' + esc(h) + '</th>'; }).join('') + '</tr></thead><tbody>' +
        (rows.length ? rows.map(function (r) { return '<tr>' + r.map(function (c, i) { return isNum[i] ? '<td class="r money">' + fmt(c, i) + '</td>' : '<td' + (i === 1 ? ' class="small"' : '') + '>' + esc(c) + '</td>'; }).join('') + '</tr>'; }).join('') : '<tr><td colspan="' + head.length + '" class="empty">Tidak ada data pada periode ini.</td></tr>') +
        '</tbody>' + (rows.length > 1 ? '<tfoot><tr>' + foot.map(function (c, i) { return isNum[i] ? '<td class="r money"><b>' + fmt(c, i) + '</b></td>' : '<td><b>' + esc(c) + '</b></td>'; }).join('') + '</tr></tfoot>' : '') + '</table></div></div>' + (catatan ? '<p class="notice">' + catatan + '</p>' : '');
    };
    var draw = function () {
      var bel = belanjaRealisasi().filter(function (r) { return inR(r.tanggal); });
      var pen = penerimaanSah().filter(function (r) { return inR(r.tanggal); });
      var html = '';
      if (f.tab === 'realisasi') {
        var R = dataRealisasi(), lastB = '';
        var totP = sum(R, function (k) { return k.pagu; }), totR = sum(R, function (k) { return k.real; });
        html = '<div class="card" style="padding:0"><div style="padding:12px 16px"><b>REALISASI PENGELUARAN TAHUN ' + esc(S.tahun) + '</b><div class="small muted">Didasarkan pada: ' + esc(peng().dasar_pagu || '(isi "dasar pagu" di Pengaturan, mis. Pemasukan TA 2025/2026)') + ' · seluruh bulan TA ' + S.tahun + '</div></div><div class="tablewrap" style="border:0"><table class="t" style="font-size:12px"><thead><tr><th>Kode</th><th>Item pengeluaran</th><th class="r">Pagu (tarif)</th><th>Satuan</th><th class="r">Vol</th><th class="r">Besaran/thn</th><th class="r">Total anggaran</th>' +
          BLN.map(function (b) { return '<th class="r">' + b + '</th>'; }).join('') + '<th class="r">Jumlah</th><th class="r">Jumlah realisasi</th><th class="r">Saldo</th></tr></thead><tbody>';
        R.forEach(function (K) {
          if (K.bagian !== lastB) { html += '<tr><td colspan="22" style="background:#e9eef6"><b>' + esc(K.bagian) + '</b></td></tr>'; lastB = K.bagian; }
          html += '<tr><td><b>' + esc(K.kode) + '</b></td><td colspan="21"><b>' + esc(K.nama) + '</b></td></tr>';
          K.pos.forEach(function (p) {
            html += '<tr><td class="tiny">' + esc(p.kode) + '</td><td class="small" style="min-width:220px">' + esc(p.uraian) + '</td><td class="r">' + (p.tarif !== '' ? num(p.tarif, 0) : '') + '</td><td class="tiny">' + esc(p.satuan || '') + '</td><td class="r">' + (p.volume !== '' && p.volume != null ? num(p.volume) : '') + '</td><td class="r">' + (p.pagu ? num(p.pagu, 0) : '') + '</td><td></td>' +
              p.bln.map(function (v) { return '<td class="r">' + (v ? num(v, 0) : '') + '</td>'; }).join('') + '<td class="r"><b>' + num(p.jumlah, 0) + '</b></td><td></td><td></td></tr>';
          });
          html += '<tr style="background:#f7f9fb"><td></td><td class="small"><i>Jumlah ' + esc(K.kode) + '</i></td><td colspan="4"></td><td class="r"><b>' + num(K.pagu, 0) + '</b></td><td colspan="13"></td><td class="r"><b>' + num(K.real, 0) + '</b></td><td class="r ' + (K.saldo < 0 ? 'over' : '') + '"><b>' + num(K.saldo, 0) + '</b></td></tr>';
        });
        html += '<tr style="background:#e9eef6"><td colspan="6"><b>JUMLAH REALISASI PENGELUARAN</b></td><td class="r"><b>' + num(totP, 0) + '</b></td><td colspan="13"></td><td class="r"><b>' + num(totR, 0) + '</b></td><td class="r"><b>' + num(totP - totR, 0) + '</b></td></tr></tbody></table></div></div>' + ttdHtml() +
          '<p class="notice">Pagu per pos diisi di Anggaran → <a href="#/anggaran/susun">Susun pagu per pos</a> (tarif × volume). Saldo merah = melampaui anggaran.</p>';
        cur = { excel: function () {
          var head = ['KODE', 'ITEM PENGELUARAN', 'PAGU', 'SATUAN', 'VOLUME', 'BESARAN PENGELUARAN PER TAHUN', 'TOTAL ANGGARAN PER TAHUN'].concat(BULAN).concat(['Jumlah', 'Jumlah Realisasi Pos Anggaran', 'Saldo Anggaran']);
          var rows = [['REALISASI PENGELUARAN TAHUN ' + S.tahun], [String(peng().fakultas || 'Fakultas Teknik').toUpperCase() + ' ' + String(peng().instansi || '').toUpperCase()], ['Didasarkan pada', ': ' + (peng().dasar_pagu || '')], [], head], lb = '';
          R.forEach(function (K) {
            if (K.bagian !== lb) { rows.push([String(K.bagian).split(' ')[0] + '.', String(K.bagian).slice(String(K.bagian).indexOf(' ') + 1).toUpperCase()]); lb = K.bagian; }
            rows.push([K.kode + '.', K.nama.toUpperCase()]);
            K.pos.forEach(function (p) { rows.push([p.kode, p.uraian, p.tarif === '' ? '' : p.tarif, p.satuan || '', p.volume === '' || p.volume == null ? '' : p.volume, p.pagu || '', ''].concat(p.bln.map(function (v) { return v || ''; })).concat([p.jumlah, '', ''])); });
            var sub = ['', '', '', '', '', '', K.pagu]; for (var i = 0; i < 12; i++) sub.push(''); rows.push(sub.concat(['', K.real, K.saldo]));
          });
          var tot = ['JUMLAH REALISASI PENGELUARAN', '', '', '', '', '', totP]; for (var j = 0; j < 12; j++) tot.push(''); rows.push(tot.concat(['', totR, totP - totR]));
          return [{ name: 'Realisasi', rows: rows.concat(ttdRows(head.length)) }];
        } };
      } else if (f.tab === 'bni') {
        var B = dataBni().filter(function (x) { return inR(x.tanggal); });
        var byM = groupBy(B, function (x) { return bulanDari(x.tanggal); });
        html = '<div class="card" style="padding:0"><div style="padding:12px 16px"><b>PEMBAYARAN MELALUI BNI DIRECT</b><div class="small muted">' + esc(String(peng().fakultas || '').toUpperCase() + ' ' + String(peng().instansi || '').toUpperCase()) + ' · TAHUN ' + S.tahun + ' · rekening ' + esc((peng().operasional_bank || 'BNI') + ' ' + (peng().operasional_rek || '')) + '</div></div><div class="tablewrap" style="border:0"><table class="t"><thead><tr><th>No</th><th>No pos</th><th>Uraian</th><th class="r">Jumlah</th><th>Tanggal</th><th>Usulan</th></tr></thead><tbody>';
        Object.keys(byM).sort(function (a, b) { return a - b; }).forEach(function (m) {
          html += '<tr><td colspan="6" style="background:#f7f9fb"><b>' + BULAN[m - 1] + '</b></td></tr>';
          byM[m].forEach(function (x, i) { html += '<tr><td>' + (i + 1) + '</td><td class="small">' + esc(x.kode) + '</td><td class="small">' + esc(x.uraian) + '</td><td class="r money">' + rp(x.jumlah) + '</td><td style="white-space:nowrap">' + fmtTgl(x.tanggal) + '</td><td class="tiny"><a href="#/pengajuan/' + x.pid + '">' + esc(x.nomor) + '</a></td></tr>'; });
          html += '<tr><td></td><td></td><td class="r"><b>JUMLAH ' + BULAN[m - 1].toUpperCase() + '</b></td><td class="r money"><b>' + rp(sum(byM[m], function (x) { return x.jumlah; })) + '</b></td><td colspan="2"></td></tr>';
        });
        html += (B.length ? '<tr style="background:#e9eef6"><td colspan="3" class="r"><b>JUMLAH</b></td><td class="r money"><b>' + rp(sum(B, function (x) { return x.jumlah; })) + '</b></td><td colspan="2"></td></tr>' : '<tr><td colspan="6" class="empty">Belum ada pembayaran BNI Direct yang dikonfirmasi pada periode ini.</td></tr>') + '</tbody></table></div></div>' + ttdHtml() +
          '<p class="notice">Jumlah = nominal yang ditransfer (setelah potongan PPh bila ada), per usulan dan kode pos.</p>';
        cur = { excel: function () {
          var rows = [['PEMBAYARAN MELALUI BNI DIRECT'], [String(peng().fakultas || '').toUpperCase() + ' ' + String(peng().instansi || '').toUpperCase()], ['TAHUN ' + S.tahun], ['No', 'No Pos', 'Uraian', 'Jumlah', 'Tanggal', 'Jml per bulan', 'No usulan']];
          Object.keys(byM).sort(function (a, b) { return a - b; }).forEach(function (m) {
            rows.push(['', '', BULAN[m - 1]]);
            byM[m].forEach(function (x, i) { rows.push([i + 1, x.kode, x.uraian, x.jumlah, x.tanggal, '', x.nomor]); });
            rows.push(['', '', 'JUMLAH', sum(byM[m], function (x) { return x.jumlah; }), '', sum(byM[m], function (x) { return x.jumlah; })]);
          });
          rows.push(['', '', 'JUMLAH TOTAL', sum(B, function (x) { return x.jumlah; })]);
          return [{ name: 'BNI Direct', rows: rows.concat(ttdRows(7)) }];
        } };
      } else if (f.tab === 'kastunai') {
        var ev = bkuRows('Kas tunai'), blocks = [];
        for (var mm = f.dari; mm <= f.sampai; mm++) {
          var pre = ev.filter(function (e) { return bulanDari(e.tgl) < mm; });
          var s0 = pre.length ? pre[pre.length - 1].saldo : saldoRek('Kas tunai', 'awalTahun');
          var list = ev.filter(function (e) { return bulanDari(e.tgl) === mm; });
          blocks.push({ m: mm, s0: s0, list: list });
        }
        html = blocks.map(function (bk) {
          return '<div class="card" style="padding:0"><div style="padding:12px 16px"><b>LAPORAN PENGELUARAN ANGGARAN ' + esc(String(peng().fakultas || 'FAKULTAS TEKNIK').toUpperCase()) + '</b><div class="small muted">TAHUN ' + S.tahun + ' · BULAN : ' + BULAN[bk.m - 1].toUpperCase() + ' ' + S.tahun + ' · kas tunai</div></div><div class="tablewrap" style="border:0"><table class="t"><thead><tr><th>Kode pos</th><th>No urut</th><th>Tanggal</th><th>Keterangan</th><th class="r">Debet</th><th class="r">Kredit</th><th class="r">Saldo</th></tr></thead><tbody>' +
            '<tr><td colspan="3"></td><td><b>Saldo bulan sebelumnya</b></td><td class="r money"><b>' + rp(bk.s0) + '</b></td><td></td><td></td></tr>' +
            bk.list.map(function (e) { return '<tr><td class="small">' + esc(e.kode || '') + '</td><td class="tiny">' + esc(e.bukti || '') + '</td><td style="white-space:nowrap">' + fmtTgl(e.tgl) + '</td><td class="small">' + esc(e.uraian) + '</td><td class="r money">' + (e.masuk ? rp(e.masuk) : '') + '</td><td class="r money">' + (e.keluar ? rp(e.keluar) : '') + '</td><td class="r money">' + rp(e.saldo) + '</td></tr>'; }).join('') +
            '<tr style="background:#f7f9fb"><td colspan="3"></td><td><b>JUMLAH</b></td><td class="r money"><b>' + rp(bk.s0 + sum(bk.list, function (e) { return e.masuk; })) + '</b></td><td class="r money"><b>' + rp(sum(bk.list, function (e) { return e.keluar; })) + '</b></td><td class="r money"><b>' + rp(bk.list.length ? bk.list[bk.list.length - 1].saldo : bk.s0) + '</b></td></tr></tbody></table></div></div>';
        }).join('') + ttdHtml() + '<p class="notice">Debet = dropping kas dari Rek. Operasional dan kas masuk lain; kredit = belanja kas tunai dan pembayaran tunai. Seperti format lama, JUMLAH debet termasuk saldo bulan sebelumnya.</p>';
        cur = { excel: function () {
          var rows = [];
          blocks.forEach(function (bk) {
            rows.push(['LAPORAN PENGELUARAN ANGGARAN ' + String(peng().fakultas || 'FAKULTAS TEKNIK').toUpperCase()], ['TAHUN ' + S.tahun], ['BULAN : ' + BULAN[bk.m - 1].toUpperCase() + ' ' + S.tahun], ['Kode Pos', 'No Urut', 'Tanggal', 'Keterangan', 'Debet', 'Kredit', 'Saldo'], ['', '', '', 'Saldo bulan sebelumnya', bk.s0, '', '']);
            bk.list.forEach(function (e) { rows.push([e.kode || '', e.bukti || '', e.tgl, e.uraian, e.masuk || '', e.keluar || '', e.saldo]); });
            rows.push(['', '', '', 'JUMLAH', bk.s0 + sum(bk.list, function (e) { return e.masuk; }), sum(bk.list, function (e) { return e.keluar; }), bk.list.length ? bk.list[bk.list.length - 1].saldo : bk.s0], [], []);
          });
          return [{ name: 'Kas tunai', rows: rows.concat(ttdRows(7)) }];
        } };
      } else if (f.tab === 'bulanan') {
        var rows = [];
        for (var m = f.dari; m <= f.sampai; m++) {
          var pm = sum(pen.filter(function (r) { return bulanDari(r.tanggal) === m; }), function (r) { return r.jumlah; });
          var bm = bel.filter(function (r) { return bulanDari(r.tanggal) === m; });
          rows.push([BULAN[m - 1], pm, sum(bm.filter(function (r) { return r.sumber === 'BNI Direct'; }), function (r) { return r.bruto; }), sum(bm.filter(function (r) { return r.sumber !== 'BNI Direct'; }), function (r) { return r.bruto; }), sum(bm, function (r) { return r.bruto; }), sum(bm, function (r) { return r.pajak; })]);
        }
        html = tblSederhana(['Bulan', 'Penerimaan', 'Belanja BNI Direct', 'Belanja tunai/kas', 'Total realisasi belanja', 'PPh dipotong'], rows);
      } else if (f.tab === 'belanja') {
        var g = groupBy(bel, function (r) { return r.akun_kode; });
        html = tblSederhana(['Kode', 'Uraian', 'Kelompok', 'Baris', 'Bruto', 'PPh', 'Netto'], Object.keys(g).sort(function (a, b) { return a.localeCompare(b, 'id', { numeric: true }); }).map(function (k) { var a = S.idx.akun[k] || {}; return [k, a.uraian || '', a.kelompok || '', g[k].length, sum(g[k], function (r) { return r.bruto; }), sum(g[k], function (r) { return r.pajak; }), sum(g[k], function (r) { return r.netto; })]; }));
      } else if (f.tab === 'penerimaan') {
        var g2 = groupBy(pen, function (r) { return r.akun_kode; });
        html = tblSederhana(['Kode', 'Uraian', 'Kelompok', 'Prodi', 'Transaksi', 'Jumlah'], Object.keys(g2).sort(function (a, b) { return a.localeCompare(b, 'id', { numeric: true }); }).map(function (k) { var a = S.idx.akun[k] || {}; return [k, a.uraian || '', a.kelompok || '', a.prodi || '', g2[k].length, sum(g2[k], function (r) { return r.jumlah; })]; }));
      } else if (f.tab === 'penerima') {
        var g3 = groupBy(bel.filter(function (r) { return r.nama; }), function (r) { return r.penerima_id || r.nama; });
        html = tblSederhana(['Nama', 'NPP', 'NPWP', 'Jenis', 'Status', 'Transaksi', 'Bruto', 'PPh dipotong', 'Netto diterima'], sortBy(Object.keys(g3).map(function (k) { var rs = g3[k], pn = S.idx.pen[rs[0].penerima_id] || {}; return [rs[0].nama, rs[0].npp || pn.npp || '', pn.npwp || '', pn.jenis || 'Non-master', pn.status ? SDOSEN[pn.status] : '', rs.length, sum(rs, function (r) { return r.bruto; }), sum(rs, function (r) { return r.pajak; }), sum(rs, function (r) { return r.netto; })]; }), function (r) { return String(r[0]).toLowerCase(); }),
          'Rekap ini membantu penyusunan bukti potong PPh. Kolom PPh berasal dari persen yang diterapkan pada tiap baris pembayaran.');
      } else {
        // satu usulan bisa berisi beberapa kategori → dihitung per baris rincian
        var g4 = groupBy(S.data.rincian.filter(function (r) { var p = S.idx.pj[r.pengajuan_id]; return p && String(p.tanggal).slice(0, 4) === S.tahun && inR(p.tanggal); }), function (r) { return katBaris(S.idx.akun[r.akun_kode], S.idx.pj[r.pengajuan_id].kategori); });
        html = tblSederhana(['Kategori', 'Pengajuan', 'Baris', 'Bruto dirilis', 'Dibayar (netto)', 'Menunggu approval/release (bruto)'], S.data.opsi.kategori.filter(function (k) { return g4[k]; }).map(function (k) {
          var rs = g4[k], st = function (r) { return S.idx.pj[r.pengajuan_id].status; };
          return [k, uniq(rs.map(function (r) { return r.pengajuan_id; })).length, rs.length, sum(rs.filter(function (r) { return TERIKAT[st(r)]; }), function (r) { return r.bruto; }), sum(rs.filter(function (r) { return r.status_bayar === 'Dibayar'; }), function (r) { return r.netto; }), sum(rs.filter(function (r) { return MENUNGGU[st(r)]; }), function (r) { return r.bruto; })];
        }), 'Satu usulan bisa berisi beberapa kategori, sehingga jumlah usulan per kategori bisa lebih besar dari total usulan.');
      }
      $('#lapBody').innerHTML = html;
    };
    $$('#tabs button').forEach(function (b) { b.onclick = function () { f.tab = b.getAttribute('data-t'); $$('#tabs button').forEach(function (x) { x.classList.toggle('on', x === b); }); draw(); }; });
    $('#lD').onchange = function () { f.dari = Number(this.value); if (f.sampai < f.dari) { f.sampai = f.dari; $('#lS').value = f.dari; } draw(); };
    $('#lS').onchange = function () { f.sampai = Number(this.value); if (f.sampai < f.dari) { f.dari = f.sampai; $('#lD').value = f.sampai; } draw(); };
    $('#xls').onclick = function () {
      var per = BULAN[f.dari - 1] + (f.sampai !== f.dari ? '–' + BULAN[f.sampai - 1] : '') + ' ' + S.tahun;
      unduhExcel('Laporan_' + tabs[f.tab].replace(/[^\w]+/g, '_') + '_' + S.tahun + '.xlsx', cur.excel(tabs[f.tab] + ' · ' + per));
    };
    draw();
  }

  // ============================== JABATAN STRUKTURAL ==============================
  // Jabatan → akun dasar pembayaran; penugasan = siapa memegang jabatan pada periode tertentu.
  ROUTES.jabatan = function (parts) { pgJabatan(parts[1] === 'daftar' ? 'daftar' : 'pemegang'); };
  function jabById(id) { return (S.data.jabatan || []).find(function (j) { return j.id === id; }); }
  function aktifPada(t, tgl) { return String(t.mulai) <= tgl && (!t.selesai || String(t.selesai) >= tgl); }
  function penugasanAktif(tgl) { return (S.data.penugasan || []).filter(function (t) { return aktifPada(t, tgl); }); }
  function jabatanOrang(pid, tgl) {
    return penugasanAktif(tgl || today()).filter(function (t) { return t.penerima_id === pid; }).map(function (t) { return jabById(t.jabatan_id); }).filter(Boolean);
  }
  function akunJabatan(j) { return String(j.akun_kode || '').split(',').map(function (k) { return k.trim(); }).filter(function (k) { return k && S.idx.akun[k]; }); }
  function tagAkun(k) { var a = S.idx.akun[k]; return '<span class="tag" title="' + esc(a.uraian) + '">' + esc(k) + ' · ' + (a.tarif !== '' ? esc(rpS(a.tarif)) : 'bebas') + '</span>'; }

  function pgJabatan(tab) {
    var f = S.f.jab || (S.f.jab = { tgl: today(), unit: '', riwayat: false, q: '' });
    var jab = S.data.jabatan || [];
    var aktif = penugasanAktif(f.tgl);
    var kosong = jab.filter(function (j) { return j.aktif !== false && !aktif.some(function (t) { return t.jabatan_id === j.id; }); });
    var html = '<div class="pagehead"><div><h1>Jabatan struktural & tugas tambahan</h1><p>Dasar pembayaran tunjangan, insentif, dan subsidi berbasis jabatan. Setiap jabatan terhubung ke kode akun (tarif) di nomenklatur; pemegangnya diambil dari daftar dosen & tendik FT (SIMPEG).</p></div>' +
      '<div class="row">' + (isAdmin() ? (tab === 'daftar' ? '<button class="btn primary" id="addJ">+ Jabatan</button>' : '<button class="btn primary" id="addP">+ Penugasan</button>') : '') + '<button class="btn" id="xls">⬇ Excel</button></div></div>' +
      '<div class="tabs"><button data-t="pemegang"' + (tab === 'pemegang' ? ' class="on"' : '') + '>Pemegang jabatan</button><button data-t="daftar"' + (tab === 'daftar' ? ' class="on"' : '') + '>Daftar jabatan & akun</button></div>';
    if (tab === 'pemegang') {
      html += '<div class="tiles"><div class="tile accent"><div class="v">' + aktif.length + '</div><div class="l">Penugasan aktif</div><div class="d">per ' + fmtTgl(f.tgl) + '</div></div>' +
        '<div class="tile"><div class="v">' + uniq(aktif.map(function (t) { return t.penerima_id; })).length + '</div><div class="l">Orang memegang jabatan</div></div>' +
        '<div class="tile ' + (kosong.length ? 'warn' : 'good') + '"><div class="v">' + kosong.length + '</div><div class="l">Jabatan belum terisi</div></div>' +
        '<div class="tile"><div class="v money">' + rpS(sum(aktif, function (t) { var j = jabById(t.jabatan_id); return j ? sum(akunJabatan(j).filter(function (k) { return /bulan/.test(S.idx.akun[k].satuan || ''); }), function (k) { return S.idx.akun[k].tarif || 0; }) : 0; })) + '</div><div class="l">Perkiraan tunjangan bulanan</div><div class="d">akun bersatuan "per bulan"</div></div></div>' +
        '<div class="filters" style="margin-top:16px"><label class="small">Per tanggal <input type="date" id="fT" value="' + esc(f.tgl) + '" style="width:auto"></label>' +
        '<select id="fU"><option value="">Unit: semua</option>' + uniq(jab.map(function (j) { return j.unit; }).filter(Boolean)).map(function (u) { return opt(u, PRODI[u] || u, f.unit); }).join('') + '</select>' +
        '<input type="search" id="fQ" placeholder="Cari jabatan / nama…" value="' + esc(f.q) + '"><label class="check" style="padding:0"><input type="checkbox" id="fR"' + (f.riwayat ? ' checked' : '') + '> tampilkan riwayat</label><span class="count" id="fC"></span></div>' +
        '<div class="card" style="padding:0"><div class="tablewrap" style="border:0"><table class="t"><thead><tr><th>Jabatan</th><th>Pemegang</th><th>Periode</th><th>SK</th><th>Akun dasar pembayaran</th>' + (isAdmin() ? '<th></th>' : '') + '</tr></thead><tbody id="tb"></tbody></table></div></div>';
    } else {
      html += '<div class="callout info" style="margin-bottom:12px">Satu jabatan bisa terhubung ke beberapa akun, mis. <b>Ketua Prodi Teknik Sipil</b> → tunjangan kinerja (A.1.4), subsidi komunikasi prodi (A.15.6), insentif kehadiran (A.3.1), dan Tim PDDIKTI (A.12.2.2). Saat membuat usulan, hanya akun yang sesuai kategori usulan yang diambil.</div>' +
        '<div class="card" style="padding:0"><div class="tablewrap" style="border:0"><table class="t"><thead><tr><th>Jabatan</th><th>Jenis</th><th>Unit</th><th>Akun dasar pembayaran</th><th>Pemegang saat ini</th><th>Status</th></tr></thead><tbody>' +
        (jab.length ? jab.map(function (j) {
          var p = aktif.filter(function (t) { return t.jabatan_id === j.id; }).map(function (t) { var pn = S.idx.pen[t.penerima_id]; return pn ? namaPendek(pn.nama) : '?'; });
          return '<tr class="' + (isAdmin() ? 'click' : '') + '" data-j="' + j.id + '"><td class="name">' + esc(j.nama) + (j.catatan ? '<div class="tiny muted">' + esc(j.catatan) + '</div>' : '') + '</td><td class="small">' + esc(j.jenis) + '</td><td class="small">' + esc(PRODI[j.unit] || j.unit || '') + '</td>' +
            '<td>' + (akunJabatan(j).map(tagAkun).join(' ') || '<span class="warnline small">belum ada akun</span>') + '</td><td class="small">' + (p.length ? esc(p.join(', ')) : '<span class="muted">–</span>') + '</td><td>' + (j.aktif !== false ? '<span class="st st-ok">Aktif</span>' : '<span class="st st-bad">Nonaktif</span>') + '</td></tr>';
        }).join('') : '<tr><td colspan="6" class="empty">Belum ada jabatan.</td></tr>') + '</tbody></table></div></div>';
    }
    setApp(html);
    $$('.tabs button[data-t]').forEach(function (b) { b.onclick = function () { location.hash = '#/jabatan' + (b.getAttribute('data-t') === 'daftar' ? '/daftar' : ''); }; });
    if ($('#addJ')) $('#addJ').onclick = function () { formJabatan(null); };
    if ($('#addP')) $('#addP').onclick = function () { formPenugasan(null); };
    $$('tr[data-j]').forEach(function (tr) { if (isAdmin()) tr.onclick = function () { formJabatan(jabById(tr.getAttribute('data-j'))); }; });
    var rowsX = [];
    if (tab === 'pemegang') {
      var draw = function () {
        var q = f.q.toLowerCase(), out = '', n = 0;
        rowsX = [];
        jab.filter(function (j) { return (j.aktif !== false || f.riwayat) && (!f.unit || j.unit === f.unit); }).forEach(function (j) {
          var list = (S.data.penugasan || []).filter(function (t) { return t.jabatan_id === j.id && (f.riwayat || aktifPada(t, f.tgl)); });
          list = sortBy(list, function (t) { return t.mulai; }, true);
          var cocokQ = function (t) { var pn = S.idx.pen[t.penerima_id]; return !q || (j.nama + ' ' + (pn ? pn.nama : '')).toLowerCase().indexOf(q) >= 0; };
          if (!list.length) {
            if (q && j.nama.toLowerCase().indexOf(q) < 0) return;
            out += '<tr><td class="name">' + esc(j.nama) + '<div class="tiny muted">' + esc([j.jenis, PRODI[j.unit] || j.unit].filter(Boolean).join(' · ')) + '</div></td><td><span class="warnline small">belum diisi</span></td><td></td><td></td><td>' + akunJabatan(j).map(tagAkun).join(' ') + '</td>' +
              (isAdmin() ? '<td class="r"><button class="btn sm primary" data-isi="' + j.id + '">+ Isi</button></td>' : '') + '</tr>';
            return;
          }
          list.filter(cocokQ).forEach(function (t, i) {
            var pn = S.idx.pen[t.penerima_id] || {}, aktifNow = aktifPada(t, f.tgl);
            n++;
            rowsX.push([j.nama, j.jenis, j.unit, pn.nama || '', pn.npp || '', pn.jenis || '', t.mulai, t.selesai || '', t.sk || '', akunJabatan(j).join(', ')]);
            out += '<tr' + (aktifNow ? '' : ' style="opacity:.6"') + '><td class="name">' + (i ? '' : esc(j.nama) + '<div class="tiny muted">' + esc([j.jenis, PRODI[j.unit] || j.unit].filter(Boolean).join(' · ')) + '</div>') + '</td>' +
              '<td><div class="name">' + esc(pn.nama || '(penerima tidak ditemukan)') + '</div><div class="tiny muted">' + esc([pn.npp, pn.jenis].filter(Boolean).join(' · ')) + (pn.aktif === false ? ' · <span class="warnline">nonaktif di SIMPEG</span>' : '') + '</div></td>' +
              '<td class="small" style="white-space:nowrap">' + fmtTgl(t.mulai) + ' – ' + (t.selesai ? fmtTgl(t.selesai) : 'sekarang') + (aktifNow ? '' : '<div class="tiny muted">tidak aktif per tanggal ini</div>') + '</td>' +
              '<td class="tiny">' + esc(t.sk || '') + '</td><td>' + (i ? '' : akunJabatan(j).map(tagAkun).join(' ')) + '</td>' +
              (isAdmin() ? '<td class="r" style="white-space:nowrap"><button class="btn sm" data-ub="' + t.id + '">Ubah</button>' + (aktifNow && !t.selesai ? ' <button class="btn sm" data-akhir="' + t.id + '">Akhiri</button>' : '') + '</td>' : '') + '</tr>';
          });
        });
        $('#tb').innerHTML = out || '<tr><td colspan="6" class="empty">Tidak ada data.</td></tr>';
        $('#fC').textContent = n + ' penugasan';
        $$('[data-isi]').forEach(function (b) { b.onclick = function () { formPenugasan({ jabatan_id: b.getAttribute('data-isi'), mulai: f.tgl }); }; });
        $$('[data-ub]').forEach(function (b) { b.onclick = function () { formPenugasan(S.data.penugasan.find(function (t) { return t.id === b.getAttribute('data-ub'); })); }; });
        $$('[data-akhir]').forEach(function (b) {
          b.onclick = function () {
            var t = S.data.penugasan.find(function (x) { return x.id === b.getAttribute('data-akhir'); });
            var m = modal('<h2>Akhiri penugasan</h2><p>' + esc((S.idx.pen[t.penerima_id] || {}).nama || '') + ' sebagai <b>' + esc((jabById(t.jabatan_id) || {}).nama || '') + '</b></p><label class="f">Tanggal terakhir menjabat<input type="date" id="aS" value="' + today() + '"></label><div class="actions"><button class="btn" data-close>Batal</button><button class="btn primary" id="aGo">Simpan</button></div>');
            $('#aGo', m.el).onclick = function () { busy(this, api('simpanPenugasan', { penugasan: Object.assign({}, t, { selesai: $('#aS', m.el).value }) })).then(function () { m.close(); toast('Penugasan diakhiri.'); return refresh(); }).catch(gagal); };
          };
        });
      };
      $('#fT').onchange = function () { f.tgl = this.value || today(); pgJabatan('pemegang'); };
      $('#fU').onchange = function () { f.unit = this.value; draw(); };
      $('#fR').onchange = function () { f.riwayat = this.checked; draw(); };
      $('#fQ').oninput = debounce(function () { f.q = $('#fQ').value; draw(); }, 200);
      draw();
    }
    $('#xls').onclick = function () {
      if (tab === 'daftar') return unduhExcel('Jabatan_SIMKEU.xlsx', [{ name: 'Jabatan', rows: [['Jabatan', 'Jenis', 'Unit', 'Kode akun', 'Uraian akun', 'Aktif']].concat(jab.map(function (j) { return [j.nama, j.jenis, j.unit, akunJabatan(j).join(', '), akunJabatan(j).map(function (k) { return S.idx.akun[k].uraian; }).join('; '), j.aktif !== false ? 'YA' : 'TIDAK']; })) }]);
      unduhExcel('Pemegang_jabatan_' + f.tgl + '.xlsx', [{ name: 'Pemegang jabatan', rows: [['Jabatan', 'Jenis', 'Unit', 'Nama', 'NPP', 'Jenis pegawai', 'Mulai', 'Selesai', 'SK', 'Kode akun']].concat(rowsX) }]);
    };
  }

  function formJabatan(j) {
    var baru = !j; j = j || { jenis: 'Struktural', aktif: true, akun_kode: '' };
    var kode = akunJabatan(j).slice();
    var m = modal('<h2>' + (baru ? 'Jabatan baru' : esc(j.nama)) + '</h2><div class="form">' +
      '<label class="f full">Nama jabatan<input id="jN" value="' + esc(j.nama || '') + '"></label>' +
      '<label class="f">Jenis<select id="jJ">' + opt('Struktural', 'Struktural', j.jenis) + opt('Tugas tambahan', 'Tugas tambahan', j.jenis) + '</select></label>' +
      '<label class="f">Unit<select id="jU">' + opt('FT', 'Fakultas', j.unit) + Object.keys(PRODI).map(function (k) { return opt(k, PRODI[k], j.unit); }).join('') + '</select></label>' +
      '<div class="f full"><span>Akun dasar pembayaran <span class="hint">tarif diambil dari akun; satu jabatan boleh beberapa akun</span></span><div id="jK" style="display:flex;flex-wrap:wrap;gap:6px;margin:6px 0"></div>' +
      '<div class="row"><input id="jA" list="dlBelanja" placeholder="Ketik kode/nama akun, mis. A.1.4" style="flex:1"><button class="btn sm" id="jAdd">+ Tambah akun</button></div></div>' +
      '<label class="f full">Catatan<input id="jC" value="' + esc(j.catatan || '') + '"></label>' +
      '<label class="check full"><input type="checkbox" id="jAk"' + (j.aktif !== false ? ' checked' : '') + '> Aktif</label></div>' +
      '<div class="actions">' + (!baru ? '<button class="btn danger" id="jDel">Hapus</button><span class="spacer"></span>' : '') + '<button class="btn" data-close>Batal</button><button class="btn primary" id="jGo">Simpan</button></div>', { wide: true });
    var el = m.el;
    var chips = function () {
      $('#jK', el).innerHTML = kode.length ? kode.map(function (k, i) { var a = S.idx.akun[k]; return '<span class="tag" style="padding:4px 8px">' + esc(k + ' · ' + (a ? a.uraian : '?') + (a && a.tarif !== '' ? ' — ' + rp(a.tarif) : '')) + ' <button class="x" data-i="' + i + '" style="font-size:12px;padding:0 2px">✕</button></span>'; }).join('') : '<span class="muted small">Belum ada akun.</span>';
      $$('#jK .x', el).forEach(function (b) { b.onclick = function () { kode.splice(Number(b.getAttribute('data-i')), 1); chips(); }; });
    };
    var tambah = function () { var k = kodeDariLabel($('#jA', el).value); var a = S.idx.akun[k]; if (!a || a.jenis !== 'Belanja') return toast('Pilih akun belanja dari daftar.', true); if (kode.indexOf(k) < 0) kode.push(k); $('#jA', el).value = ''; chips(); };
    $('#jAdd', el).onclick = tambah; $('#jA', el).onchange = tambah;
    chips();
    $('#jGo', el).onclick = function () {
      busy(this, api('simpanJabatan', { jabatan: { id: j.id, nama: $('#jN', el).value, jenis: $('#jJ', el).value, unit: $('#jU', el).value, akun_kode: kode, catatan: $('#jC', el).value, aktif: $('#jAk', el).checked } }))
        .then(function () { m.close(); toast('Jabatan tersimpan.'); return refresh(); }).catch(gagal);
    };
    if ($('#jDel', el)) $('#jDel', el).onclick = function () {
      var b = this; konfirmasi('Hapus jabatan ' + esc(j.nama) + '?', 'Jabatan yang sudah punya riwayat penugasan hanya dinonaktifkan.', 'Hapus', true).then(function (y) {
        if (y) busy(b, api('hapusJabatan', { id: j.id })).then(function (r) { m.close(); toast(r.nonaktif ? 'Jabatan dinonaktifkan.' : 'Jabatan dihapus.'); return refresh(); }).catch(gagal);
      });
    };
  }

  function formPenugasan(t) {
    t = t || { mulai: today() };
    var pn = S.idx.pen[t.penerima_id];
    var jab = (S.data.jabatan || []).filter(function (j) { return j.aktif !== false || j.id === t.jabatan_id; });
    var m = modal('<h2>' + (t.id ? 'Ubah penugasan' : 'Penugasan jabatan') + '</h2><div class="form">' +
      '<label class="f full">Jabatan<select id="pJ">' + opt('', '– pilih –', t.jabatan_id) + jab.map(function (j) { return opt(j.id, j.nama + (j.unit && j.unit !== 'FT' ? ' (' + j.unit + ')' : ''), t.jabatan_id); }).join('') + '</select><span class="hint" id="pJA"></span></label>' +
      '<label class="f full">Dosen / tendik<input id="pP" list="dlPenerima" value="' + esc(pn ? labelPen(pn) : '') + '" placeholder="Ketik nama atau NPP (data SIMPEG FT)"></label>' +
      '<label class="f">Mulai menjabat<input type="date" id="pM" value="' + esc(t.mulai || '') + '"></label><label class="f">Selesai <span class="hint">kosong = masih menjabat</span><input type="date" id="pS" value="' + esc(t.selesai || '') + '"></label>' +
      '<label class="f full">Nomor SK<input id="pSK" value="' + esc(t.sk || '') + '" placeholder="mis. SK Dekan No. 012/FT-UJB/I/2026"></label>' +
      '<label class="f full">Catatan<input id="pC" value="' + esc(t.catatan || '') + '"></label></div>' +
      '<div class="actions">' + (t.id ? '<button class="btn danger" id="pDel">Hapus</button><span class="spacer"></span>' : '') + '<button class="btn" data-close>Batal</button><button class="btn primary" id="pGo">Simpan</button></div>');
    var el = m.el;
    var info = function () { var j = jabById($('#pJ', el).value); $('#pJA', el).innerHTML = j ? 'Dasar pembayaran: ' + (akunJabatan(j).map(tagAkun).join(' ') || 'belum ada akun') : ''; };
    $('#pJ', el).onchange = info; info();
    $('#pGo', el).onclick = function () {
      var p = cariPenerima($('#pP', el).value);
      if (!p) return toast('Pilih dosen/tendik dari daftar.', true);
      busy(this, api('simpanPenugasan', { penugasan: { id: t.id, jabatan_id: $('#pJ', el).value, penerima_id: p.id, mulai: $('#pM', el).value, selesai: $('#pS', el).value, sk: $('#pSK', el).value, catatan: $('#pC', el).value } }))
        .then(function () { m.close(); toast('Penugasan tersimpan.'); return refresh(); }).catch(gagal);
    };
    if ($('#pDel', el)) $('#pDel', el).onclick = function () {
      var b = this; konfirmasi('Hapus penugasan?', 'Gunakan <b>Akhiri</b> bila pejabat sudah selesai menjabat agar riwayatnya tetap ada. Hapus hanya untuk data yang salah input.', 'Hapus', true).then(function (y) {
        if (y) busy(b, api('hapusPenugasan', { id: t.id })).then(function () { m.close(); toast('Penugasan dihapus.'); return refresh(); }).catch(gagal);
      });
    };
  }

  // ---------- editor: tambah baris dari jabatan ----------
  function formDariJabatan() {
    var kats = E.kat.filter(function (k) { return KAT_POS[k]; });
    var ks = uniq([].concat.apply([], kats.map(function (k) { return KAT_POS[k]; })));
    var st = { tgl: $('#hTgl') && $('#hTgl').value ? $('#hTgl').value : today(), semua: !kats.length, vol: {}, off: {} };
    var m = modal('<h2>Tambah dari jabatan struktural</h2><p class="muted small">Baris dibuat dari pemegang jabatan yang aktif pada tanggal acuan, untuk setiap akun dasar pembayaran jabatannya' + (kats.length ? ' yang termasuk kategori usulan (' + esc(kats.join(', ')) + ' → ' + ks.join(', ') + ')' : '') + '. Atur pemegang jabatan di menu <a href="#/jabatan" data-close>Jabatan</a>.</p>' +
      '<div class="row" style="margin-bottom:8px"><label class="small">Tanggal acuan <input type="date" id="dT" value="' + esc(st.tgl) + '" style="width:auto"></label>' +
      (kats.length ? '<label class="check" style="padding:0"><input type="checkbox" id="dS"> semua akun (di luar kategori usulan)</label>' : '') +
      '<span class="spacer"></span><span class="small" id="dSum"></span></div><div class="picklist" id="dL" style="max-height:420px"></div>' +
      '<div class="notice" style="margin-top:6px">Volume bisa diubah per baris, mis. jumlah hari untuk insentif kehadiran. Bila satu orang memegang dua jabatan dengan akun yang sama, akun itu hanya dibayar sekali.</div>' +
      '<div class="actions"><button class="btn" data-close>Batal</button><button class="btn primary" id="dGo">Tambahkan</button></div>', { wide: true, noFocus: true });
    var el = m.el, cand = [];
    var bangun = function () {
      var seen = {};
      cand = [];
      sortBy(penugasanAktif(st.tgl), function (t) { var j = jabById(t.jabatan_id); return j ? Number(j.urut || 0) : 999; }).forEach(function (t) {
        var j = jabById(t.jabatan_id), p = S.idx.pen[t.penerima_id];
        if (!j || !p || p.aktif === false) return;
        akunJabatan(j).forEach(function (k) {
          var a = S.idx.akun[k];
          if (a.aktif === false || (!st.semua && !dalamKategoriList(a, kats))) return;
          var key = p.id + '|' + k;
          if (seen[key]) return; seen[key] = 1;
          var perHari = /hari|kehadiran/i.test(a.satuan || '');
          cand.push({ key: key, p: p, j: j, a: a, perHari: perHari });
        });
      });
      gambar();
    };
    var gambar = function () {
      $('#dL', el).innerHTML = cand.length ? cand.map(function (c) {
        var v = st.vol[c.key] !== undefined ? st.vol[c.key] : (c.perHari ? '' : 1);
        return '<label data-k="' + esc(c.key) + '"><input type="checkbox"' + (st.off[c.key] ? '' : ' checked') + '><span><b>' + esc(c.p.nama) + '</b> <span class="tag">' + esc(c.j.nama) + '</span><br><span class="tiny muted">' + esc(c.a.kode + ' · ' + c.a.uraian) + (c.a.satuan ? ' · ' + esc(c.a.satuan) : '') + '</span></span>' +
          '<span class="tiny"><b class="money">' + (c.a.tarif !== '' ? rp(c.a.tarif) : 'tarif bebas') + '</b></span><input class="dv" value="' + esc(v) + '" placeholder="' + (c.perHari ? 'hari' : '1') + '" style="width:64px;text-align:right;flex:none;padding:5px 7px" inputmode="decimal"></label>';
      }).join('') : '<div class="empty">Tidak ada pemegang jabatan aktif dengan akun pada kategori ini. ' + (isAdmin() ? 'Isi pemegang jabatan di menu Jabatan, atau centang "semua akun".' : '') + '</div>';
      $$('#dL label', el).forEach(function (lab) {
        var k = lab.getAttribute('data-k'), c = $('input[type=checkbox]', lab), v = $('.dv', lab);
        c.onchange = function () { if (c.checked) delete st.off[k]; else st.off[k] = 1; ringkas(); };
        v.onclick = function (e) { e.preventDefault(); e.stopPropagation(); v.focus(); };
        v.oninput = function () { st.vol[k] = v.value; ringkas(); };
      });
      ringkas();
    };
    var volOf = function (c) { var v = st.vol[c.key] !== undefined ? st.vol[c.key] : (c.perHari ? '' : 1); return v; };
    var ringkas = function () {
      var on = cand.filter(function (c) { return !st.off[c.key]; });
      $('#dSum', el).innerHTML = on.length + ' baris · <b class="money">' + rp(sum(on, function (c) { var v = parseNum(volOf(c)); return c.a.tarif !== '' && v > 0 ? c.a.tarif * v : 0; })) + '</b>';
    };
    $('#dT', el).onchange = function () { st.tgl = this.value || today(); bangun(); };
    if ($('#dS', el)) $('#dS', el).onchange = function () { st.semua = this.checked; bangun(); };
    $('#dGo', el).onclick = function () {
      var on = cand.filter(function (c) { return !st.off[c.key]; });
      if (!on.length) return toast('Tidak ada baris yang dipilih.', true);
      var kurang = on.filter(function (c) { return !(parseNum(volOf(c)) > 0); });
      if (kurang.length) return toast('Isi volume (mis. jumlah hari) untuk ' + kurang.slice(0, 3).map(function (c) { return namaPendek(c.p.nama); }).join(', ') + (kurang.length > 3 ? ', …' : ''), true);
      on.forEach(function (c) {
        var ur = c.a.uraian.toLowerCase().indexOf(c.j.nama.toLowerCase()) >= 0 ? c.a.uraian : c.a.uraian + ' — ' + c.j.nama;
        E.rows.push({ penerima_id: c.p.id, nama: c.p.nama, label: labelPen(c.p), akun_kode: c.a.kode, uraian: ur, satuan: c.a.satuan, volume: volOf(c), pengali: 1, tarif: c.a.tarif !== '' ? c.a.tarif : '', pajak_persen: '', ket: c.j.nama });
      });
      E.dirty = true; m.close(); drawRows();
      toast(on.length + ' baris dari jabatan struktural ditambahkan.');
    };
    bangun();
  }

  // ============================== MASTER ==============================
  ROUTES.master = function (parts) {
    var tabs = [['penerima', 'Penerima (dosen/pegawai)'], ['akun', 'Akun & tarif']];
    if (isAdmin()) tabs.push(['pengguna', 'Akun pengguna']);
    if (isAdmin() || isPejabat()) tabs.push(['pengaturan', 'Pengaturan']);
    if (isAdmin()) tabs.push(['log', 'Log aktivitas']);
    var t = parts[1] && tabs.some(function (x) { return x[0] === parts[1]; }) ? parts[1] : 'penerima';
    setApp('<div class="pagehead"><div><h1>Data Master</h1><p>Penerima pembayaran, nomenklatur akun & tarif, pengguna, dan pengaturan SIMKEU</p></div></div>' +
      '<div class="tabs">' + tabs.map(function (x) { return '<button data-t="' + x[0] + '"' + (x[0] === t ? ' class="on"' : '') + '>' + x[1] + '</button>'; }).join('') + '</div><div id="mBody"></div>');
    $$('.tabs button').forEach(function (b) { b.onclick = function () { location.hash = '#/master/' + b.getAttribute('data-t'); }; });
    ({ penerima: mPenerima, akun: mAkun, pengguna: mPengguna, pengaturan: mPengaturan, log: mLog })[t]();
  };

  function mPenerima() {
    var f = S.f.mp || (S.f.mp = { jenis: '', status: '', rek: '', aktif: '1', q: '' });
    var sp = S.data.simpeg || {};
    var nD = S.data.penerima.filter(function (p) { return p.sumber === 'SIMPEG' && p.aktif !== false && p.jenis === 'Dosen'; }).length;
    var nT = S.data.penerima.filter(function (p) { return p.sumber === 'SIMPEG' && p.aktif !== false && p.jenis === 'Tendik'; }).length;
    var info = !sp.terhubung ? '<div class="callout bad" style="margin-bottom:12px"><b>SIMPEG belum terhubung.</b> Nama dosen dan tendik FT diambil dari SIMPEG. ' + (isAdmin() || isDekan() ? 'Isi <a href="#/master/pengaturan">ID spreadsheet SIMPEG di Pengaturan</a>, lalu klik Sinkron SIMPEG.' : 'Hubungi admin keuangan.') + '</div>'
      : '<div class="callout ' + (sp.galat ? 'bad' : 'info') + '" style="margin-bottom:12px"><b>Dosen & tendik Fakultas Teknik diambil dari SIMPEG</b> — ' + nD + ' dosen, ' + nT + ' tendik aktif. Sinkron terakhir ' + fmtWaktu(sp.terakhir) + ' (otomatis setiap ' + 6 + ' jam saat SIMKEU dibuka). ' +
        'Nama, NPP, JAD, pendidikan, dan prodi diubah di SIMPEG; di SIMKEU cukup lengkapi <b>rekening, NPWP, dan persen PPh</b>. Dosen dari luar FT, mahasiswa, dan vendor ditambahkan manual.' + (sp.galat ? '<br><b>Sinkron otomatis gagal:</b> ' + esc(sp.galat) : '') + '</div>';
    $('#mBody').innerHTML = info + '<div class="filters"><select id="fJ"><option value="">Jenis: semua</option>' + S.data.opsi.jenisPenerima.map(function (j) { return opt(j, j, f.jenis); }).join('') + '</select>' +
      '<select id="fS"><option value="">Status dosen: semua</option>' + Object.keys(SDOSEN).map(function (k) { return opt(k, SDOSEN[k], f.status); }).join('') + '</select>' +
      '<select id="fR">' + opt('', 'Rekening: semua', f.rek) + opt('ada', 'Sudah ada rekening', f.rek) + opt('belum', 'Belum ada rekening', f.rek) + '</select>' +
      '<select id="fA">' + opt('1', 'Aktif', f.aktif) + opt('0', 'Nonaktif', f.aktif) + opt('', 'Semua', f.aktif) + '</select>' +
      '<input type="search" id="fQ" placeholder="Cari nama, NPP, NIDN, rekening…" value="' + esc(f.q) + '"><span class="count" id="fCount"></span>' +
      (isAdmin() ? '<button class="btn sm primary" id="sync" title="Ambil dosen & tendik FT dari SIMPEG">⟳ Sinkron SIMPEG</button><button class="btn sm" id="imp" title="Lengkapi rekening/NPWP/PPh dari Excel">⬆ Impor rekening</button><button class="btn sm" id="add">+ Penerima lain</button>' : '') + '<button class="btn sm" id="xls">⬇ Excel</button></div>' +
      '<div class="card" style="padding:0"><div class="tablewrap" style="border:0"><table class="t"><thead><tr><th>Nama</th><th>Jenis / status</th><th>JAD · Pend.</th><th>Prodi / unit</th><th>Rekening</th><th class="r">PPh %</th><th>Kontak</th></tr></thead><tbody id="tb"></tbody></table></div></div>';
    var rows = [];
    var draw = function () {
      var q = f.q.toLowerCase();
      rows = sortBy(S.data.penerima.filter(function (p) {
        return (!f.jenis || p.jenis === f.jenis) && (!f.status || p.status === f.status) && (!f.rek || (f.rek === 'ada' ? !!p.no_rek : !p.no_rek)) &&
          (f.aktif === '' || (f.aktif === '1' ? p.aktif !== false : p.aktif === false)) && (!q || (p.nama + ' ' + p.npp + ' ' + p.nidn + ' ' + p.no_rek + ' ' + p.bank).toLowerCase().indexOf(q) >= 0);
      }), function (p) { return p.nama.toLowerCase(); });
      $('#fCount').textContent = rows.length + ' penerima · ' + rows.filter(function (p) { return !p.no_rek; }).length + ' tanpa rekening';
      $('#tb').innerHTML = rows.length ? rows.map(function (p) {
        return '<tr class="' + (isAdmin() ? 'click' : '') + '" data-id="' + p.id + '"><td><div class="name">' + esc(p.nama) + '</div><div class="tiny">' + esc([p.npp ? 'NPP ' + p.npp : '', p.nidn ? 'NIDN ' + p.nidn : ''].filter(Boolean).join(' · ')) + ' <span class="tag ' + (p.sumber === 'SIMPEG' ? 'g' : '') + '">' + (p.sumber === 'SIMPEG' ? 'SIMPEG' : 'manual') + '</span>' + (p.aktif === false ? ' · <span class="warnline">nonaktif</span>' : '') +
          jabatanOrang(p.id).map(function (j) { return ' <span class="tag w">' + esc(j.nama) + '</span>'; }).join('') + '</div></td>' +
          '<td class="small">' + esc(p.jenis || '') + (p.status ? '<div class="tiny muted">' + esc(SDOSEN[p.status]) + '</div>' : (p.jenis === 'Dosen' ? '<div class="tiny warnline">status belum diisi</div>' : '')) + '</td>' +
          '<td>' + (p.jad ? '<span class="tag">' + esc(p.jad) + '</span> ' : '') + esc(p.pendidikan || '') + '</td><td class="small">' + esc([p.prodi, p.unit].filter(Boolean).join(' · ')) + (p.jabatan ? '<div class="tiny muted">' + esc(p.jabatan) + '</div>' : '') + '</td>' +
          '<td class="small">' + (p.no_rek ? esc(p.bank) + '<div class="tiny">' + esc(p.no_rek) + (p.atas_nama && p.atas_nama !== p.nama ? ' a.n. ' + esc(p.atas_nama) : '') + '</div>' : '<span class="warnline">belum ada</span>') + '</td>' +
          '<td class="r">' + (p.pajak_persen === '' || p.pajak_persen == null ? '<span class="muted">' + num(peng().pajak_default || 0) + ' (default)</span>' : num(p.pajak_persen)) + '</td><td class="tiny">' + esc([p.email, p.hp].filter(Boolean).join(' · ')) + '</td></tr>';
      }).join('') : '<tr><td colspan="7" class="empty">Belum ada penerima. ' + (isAdmin() ? 'Tambahkan manual, impor dari Excel, atau sinkron dari SIMPEG.' : '') + '</td></tr>';
      if (isAdmin()) $$('#tb tr[data-id]').forEach(function (tr) { tr.onclick = function () { formPenerima(S.idx.pen[tr.getAttribute('data-id')]); }; });
    };
    ['fJ', 'fS', 'fR', 'fA'].forEach(function (k, i) { $('#' + k).onchange = function () { f[['jenis', 'status', 'rek', 'aktif'][i]] = this.value; draw(); }; });
    $('#fQ').oninput = debounce(function () { f.q = $('#fQ').value; draw(); }, 200);
    if ($('#add')) {
      $('#add').onclick = function () { formPenerima(null); };
      $('#sync').onclick = function () {
        if (!sp.terhubung) return toast('Isi ID spreadsheet SIMPEG di Master → Pengaturan terlebih dahulu.', true);
        busy(this, api('sinkronSimpeg')).then(function (r) {
          toast('SIMPEG: ' + r.dosen + ' dosen & ' + r.tendik + ' tendik FT · ' + r.baru + ' baru, ' + r.ubah + ' berubah' + (r.nonaktif ? ', ' + r.nonaktif + ' dinonaktifkan' : ''));
          return refresh();
        }).catch(gagal);
      };
      $('#imp').onclick = imporPenerima;
    }
    $('#xls').onclick = function () {
      unduhExcel('Penerima_SIMKEU.xlsx', [{ name: 'Penerima', rows: [['nama', 'npp', 'nidn', 'jenis', 'status', 'jad', 'pendidikan', 'unit', 'prodi', 'jabatan', 'npwp', 'pajak_persen', 'bank', 'no_rek', 'atas_nama', 'email', 'hp', 'aktif']]
        .concat(rows.map(function (p) { return [p.nama, p.npp, p.nidn, p.jenis, p.status, p.jad, p.pendidikan, p.unit, p.prodi, p.jabatan, p.npwp, p.pajak_persen, p.bank, p.no_rek, p.atas_nama, p.email, p.hp, p.aktif === false ? 'TIDAK' : 'YA']; })) }]);
    };
    draw();
  }
  function formPenerima(p) {
    p = p || { jenis: 'Dosen luar FT', status: 'LUAR', aktif: true };
    var sim = p.sumber === 'SIMPEG', dis = sim ? ' disabled' : '';
    var jenisOpsi = sim ? [p.jenis] : ['Dosen luar FT', 'Mahasiswa', 'Pihak luar'];
    var stOpsi = sim ? Object.keys(SDOSEN) : ['NONFT', 'LUAR'];
    var m = modal('<h2>' + (p.id ? esc(p.nama) : 'Penerima lain (di luar SIMPEG FT)') + '</h2>' +
      (sim ? '<div class="callout info" style="margin-bottom:12px">Identitas dosen/tendik ini mengikuti <b>SIMPEG</b> (sinkron ' + fmtWaktu(p.simpeg_sinkron) + '). Perubahan nama, NPP, JAD, pendidikan, atau prodi dilakukan di SIMPEG. Di sini cukup lengkapi rekening, NPWP, dan PPh.</div>'
        : (p.id ? '' : '<p class="muted small">Dosen dan tendik Fakultas Teknik tidak perlu ditambah di sini — otomatis dari SIMPEG. Gunakan formulir ini untuk dosen dari luar FT (UJB non-FT atau luar UJB), mahasiswa, dan vendor/pihak luar.</p>')) +
      '<div class="form">' +
      '<label class="f full">Nama lengkap & gelar<input id="nN" value="' + esc(p.nama || '') + '"' + dis + '></label>' +
      '<label class="f">NPP / NIK<input id="nNpp" value="' + esc(p.npp || '') + '"' + dis + '></label><label class="f">NIDN<input id="nNidn" value="' + esc(p.nidn || '') + '"' + dis + '></label>' +
      '<label class="f">Jenis<select id="nJ"' + dis + '>' + jenisOpsi.map(function (j) { return opt(j, j, p.jenis); }).join('') + '</select></label>' +
      '<label class="f">Status dosen <span class="hint">menentukan tarif transport</span><select id="nS"' + dis + '>' + opt('', '–', p.status) + stOpsi.map(function (k) { return opt(k, SDOSEN[k], p.status); }).join('') + '</select>' + (sim && p.simpeg_status ? '<span class="hint">SIMPEG: ' + esc(p.simpeg_status) + '</span>' : '') + '</label>' +
      '<label class="f">Jabatan akademik<select id="nJad"' + dis + '>' + opt('', '–', p.jad) + Object.keys(JAD).map(function (k) { return opt(k, JAD[k], p.jad); }).join('') + '</select></label>' +
      '<label class="f">Pendidikan terakhir<select id="nP"' + dis + '>' + opt('', '–', p.pendidikan) + ['S1', 'S2', 'S3', 'D3', 'SMA'].map(function (k) { return opt(k, k, p.pendidikan); }).join('') + '</select></label>' +
      '<label class="f">Unit / instansi<input id="nU" value="' + esc(p.unit || '') + '"' + dis + ' placeholder="mis. FE UJB / UGM"></label><label class="f">Prodi / bagian<input id="nPr" value="' + esc(p.prodi || '') + '"' + dis + '></label>' +
      '<label class="f full">Jabatan / tugas<input id="nJb" value="' + esc(p.jabatan || '') + '"' + dis + '></label>' +
      '<label class="f">Bank<input id="nB" value="' + esc(p.bank || '') + '" list="dlBank"></label><label class="f">Nomor rekening<input id="nR" value="' + esc(p.no_rek || '') + '" inputmode="numeric"></label>' +
      '<label class="f full">Nama pemilik rekening<input id="nA" value="' + esc(p.atas_nama || '') + '" placeholder="kosong = sama dengan nama"></label>' +
      '<label class="f">NPWP<input id="nW" value="' + esc(p.npwp || '') + '"></label><label class="f">PPh % <span class="hint">kosong = default ' + num(peng().pajak_default || 0) + '%</span><input id="nT" value="' + esc(p.pajak_persen === '' || p.pajak_persen == null ? '' : p.pajak_persen) + '" inputmode="decimal"></label>' +
      '<label class="f">Email <span class="hint">untuk slip pembayaran</span><input id="nE" value="' + esc(p.email || '') + '"' + dis + '></label><label class="f">HP/WA<input id="nH" value="' + esc(p.hp || '') + '"' + dis + '></label>' +
      '<label class="f full">Catatan<input id="nC" value="' + esc(p.catatan || '') + '"></label>' +
      '<label class="check full"><input type="checkbox" id="nAk"' + (p.aktif !== false ? ' checked' : '') + dis + '> Aktif (tampil saat memilih penerima)' + (sim ? ' — mengikuti status di SIMPEG' : '') + '</label></div>' +
      '<datalist id="dlBank">' + ['BPD DIY', 'BNI', 'BRI', 'Mandiri', 'BSI', 'BCA', 'BTN', 'CIMB Niaga', 'Bank Muamalat'].map(function (b) { return '<option value="' + b + '">'; }).join('') + '</datalist>' +
      '<div class="actions">' + (p.id && !sim ? '<button class="btn danger" id="nDel">Hapus</button><span class="spacer"></span>' : '') + '<button class="btn" data-close>Batal</button><button class="btn primary" id="nGo">Simpan</button></div>', { wide: true });
    var el = m.el;
    $('#nGo', el).onclick = function () {
      var x = { id: p.id, nama: $('#nN', el).value, npp: $('#nNpp', el).value, nidn: $('#nNidn', el).value, jenis: $('#nJ', el).value, status: $('#nS', el).value, jad: $('#nJad', el).value, pendidikan: $('#nP', el).value,
        unit: $('#nU', el).value, prodi: $('#nPr', el).value, jabatan: $('#nJb', el).value, bank: $('#nB', el).value, no_rek: $('#nR', el).value, atas_nama: $('#nA', el).value, npwp: $('#nW', el).value,
        pajak_persen: $('#nT', el).value.trim() === '' ? '' : parseNum($('#nT', el).value), email: $('#nE', el).value, hp: $('#nH', el).value, catatan: $('#nC', el).value, aktif: $('#nAk', el).checked, simpeg_id: p.simpeg_id };
      busy(this, api('simpanPenerima', { penerima: x })).then(function () { m.close(); toast('Data penerima tersimpan.'); return refresh(); }).catch(gagal);
    };
    if ($('#nDel', el)) $('#nDel', el).onclick = function () {
      var b = this;
      konfirmasi('Hapus ' + esc(p.nama) + '?', 'Bila penerima sudah pernah dibayar, data hanya dinonaktifkan agar riwayat tetap utuh.', 'Hapus', true).then(function (y) {
        if (y) busy(b, api('hapusPenerima', { id: p.id })).then(function (r) { m.close(); toast(r.nonaktif ? 'Penerima dinonaktifkan (sudah ada transaksi).' : 'Penerima dihapus.'); return refresh(); }).catch(gagal);
      });
    };
  }
  function imporPenerima() {
    var m = modal('<h2>Impor rekening & penerima lain dari Excel</h2><p class="muted small"><b>Dosen/tendik FT</b> (dari SIMPEG) dicocokkan dengan <code>npp</code> atau <code>nama</code>; yang diperbarui hanya <code>bank, no_rek, atas_nama, npwp, pajak_persen, catatan</code>. Baris yang tidak cocok ditambahkan sebagai penerima lain bila <code>jenis</code> = Dosen luar FT / Mahasiswa / Pihak luar (status dosen: NONFT atau LUAR). Isian kosong tidak menimpa data lama. Unduh templat untuk mendapatkan daftar dosen & tendik FT saat ini.</p>' +
      '<div class="row"><button class="btn" id="iT">⬇ Templat</button><button class="btn primary" id="iF">Pilih file…</button></div><div id="iRes" style="margin-top:10px"></div><div class="actions"><button class="btn" data-close>Tutup</button></div>', { onClose: function () { render(); } });
    $('#iT', m.el).onclick = function () {
      var sim = sortBy(S.data.penerima.filter(function (p) { return p.sumber === 'SIMPEG' && p.aktif !== false; }), function (p) { return p.jenis + p.nama; });
      unduhExcel('Templat_rekening_penerima.xlsx', [
        { name: 'Rekening dosen-tendik FT', rows: [['npp', 'nama', 'jenis', 'bank', 'no_rek', 'atas_nama', 'npwp', 'pajak_persen', 'catatan']].concat(sim.map(function (p) { return [p.npp, p.nama, p.jenis, p.bank, p.no_rek, p.atas_nama, p.npwp, p.pajak_persen, p.catatan]; })) },
        { name: 'Penerima lain', rows: [['nama', 'npp', 'nidn', 'jenis', 'status', 'jad', 'pendidikan', 'unit', 'prodi', 'jabatan', 'npwp', 'pajak_persen', 'bank', 'no_rek', 'atas_nama', 'email', 'hp'],
          ['Contoh Dosen Tamu, Dr.', '', '', 'Dosen luar FT', 'LUAR', 'LK', 'S3', 'Universitas lain', 'MTS', 'Dosen tidak tetap', '', '', 'BNI', '0099887766', '', '', ''],
          ['CV Contoh Vendor', '', '', 'Pihak luar', '', '', '', '', '', '', '', 0, 'BRI', '0011223344', '', '', '']] }]);
    };
    $('#iF', m.el).onclick = function () {
      pilihFile().then(function (file) {
        if (!file) return;
        bacaExcel(file, true).then(function (rows) { return busy($('#iF', m.el), api('imporPenerima', { rows: rows })); }).then(function (r) {
          $('#iRes', m.el).innerHTML = '<div class="callout' + (r.galat.length ? ' bad' : ' info') + '">' + r.baru + ' baru, ' + r.ubah + ' diperbarui.' + (r.galat.length ? '<ul>' + r.galat.slice(0, 10).map(function (g) { return '<li>' + esc(g) + '</li>'; }).join('') + '</ul>' : '') + '</div>';
          return loadData(true).then(updateNav);
        }).catch(gagal);
      });
    };
  }

  function mAkun() {
    var f = S.f.ma || (S.f.ma = { jenis: 'Belanja', kel: '', q: '', aktif: '1' });
    var kels = function () { return uniq(S.data.akun.filter(function (a) { return a.jenis === f.jenis; }).map(function (a) { return a.kelompok; })); };
    $('#mBody').innerHTML = '<div class="filters"><div class="chipset">' + ['Belanja', 'Pendapatan'].map(function (j) { return '<button class="chip' + (f.jenis === j ? ' on' : '') + '" data-j="' + j + '">' + j + '</button>'; }).join('') + '</div>' +
      '<select id="fK"></select><select id="fA">' + opt('1', 'Aktif', f.aktif) + opt('0', 'Nonaktif', f.aktif) + opt('', 'Semua', f.aktif) + '</select><input type="search" id="fQ" placeholder="Cari kode / uraian…" value="' + esc(f.q) + '"><span class="count" id="fCount"></span>' +
      (isAdmin() ? '<button class="btn sm primary" id="add">+ Akun</button>' : '') + '<button class="btn sm" id="xls">⬇ Excel</button></div>' +
      '<div class="callout info" style="margin-bottom:12px">Data awal dari <b>Tarif Pendapatan dan Belanja FT 2026</b>. Atribut JAD/pendidikan/moda/status dosen dipakai untuk memilih tarif otomatis per penerima. Perubahan tarif tidak mengubah pengajuan yang sudah dibuat.</div>' +
      '<div class="card" style="padding:0"><div class="tablewrap" style="border:0"><table class="t"><thead><tr><th>Kode</th><th>Uraian</th><th class="r">Tarif</th><th>Satuan</th><th>Atribut</th><th>Keterangan</th></tr></thead><tbody id="tb"></tbody></table></div></div>';
    var rows = [];
    var draw = function () {
      $('#fK').innerHTML = '<option value="">Kelompok: semua</option>' + kels().map(function (k) { return opt(k, k.length > 60 ? k.slice(0, 59) + '…' : k, f.kel); }).join('');
      var q = f.q.toLowerCase();
      rows = S.data.akun.filter(function (a) { return a.jenis === f.jenis && (!f.kel || a.kelompok === f.kel) && (f.aktif === '' || (f.aktif === '1' ? a.aktif !== false : a.aktif === false)) && (!q || (a.kode + ' ' + a.uraian + ' ' + a.keterangan).toLowerCase().indexOf(q) >= 0); });
      $('#fCount').textContent = rows.length + ' akun';
      var lastK = null, out = '';
      rows.forEach(function (a) {
        if (a.kelompok !== lastK) { out += '<tr><td colspan="6" style="background:#f7f9fb"><b>' + esc(a.kelompok) + '</b>' + (a.bagian ? ' <span class="tiny muted">· ' + esc(a.bagian) + '</span>' : '') + '</td></tr>'; lastK = a.kelompok; }
        var attr = [a.jad && JAD[a.jad], a.pend, a.moda, a.sdosen && a.sdosen.split('|').map(function (s) { return SDOSEN[s] || s; }).join(' / '), a.prodi && (PRODI[a.prodi] || a.prodi)].filter(Boolean);
        out += '<tr class="' + (isAdmin() ? 'click' : '') + '" data-k="' + esc(a.kode) + '"><td style="white-space:nowrap"><b>' + esc(a.kode) + '</b>' + (a.aktif === false ? '<div class="tiny warnline">nonaktif</div>' : '') + '</td><td class="small">' + esc(a.uraian) + '</td><td class="r money">' + (a.tarif === '' ? '<span class="muted">bebas</span>' : rp(a.tarif)) + '</td><td class="tiny">' + esc(a.satuan || '') + '</td>' +
          '<td>' + attr.map(function (x) { return '<span class="tag">' + esc(x) + '</span>'; }).join(' ') + '</td><td class="tiny muted">' + esc(a.keterangan || '') + '</td></tr>';
      });
      $('#tb').innerHTML = out || '<tr><td colspan="6" class="empty">Tidak ada akun.</td></tr>';
      if (isAdmin()) $$('#tb tr[data-k]').forEach(function (tr) { tr.onclick = function () { formAkun(S.idx.akun[tr.getAttribute('data-k')]); }; });
    };
    $$('.chipset .chip', $('#mBody')).forEach(function (c) { c.onclick = function () { f.jenis = c.getAttribute('data-j'); f.kel = ''; $$('.chipset .chip', $('#mBody')).forEach(function (x) { x.classList.toggle('on', x === c); }); draw(); }; });
    $('#fK').onchange = function () { f.kel = this.value; draw(); }; $('#fA').onchange = function () { f.aktif = this.value; draw(); };
    $('#fQ').oninput = debounce(function () { f.q = $('#fQ').value; draw(); }, 200);
    if ($('#add')) $('#add').onclick = function () { formAkun(null); };
    $('#xls').onclick = function () {
      unduhExcel('Akun_Tarif_SIMKEU.xlsx', [{ name: 'Akun', rows: [['kode', 'jenis', 'bagian', 'kelompok', 'induk', 'uraian', 'tarif', 'satuan', 'keterangan', 'prodi', 'jad', 'pend', 'moda', 'sdosen', 'aktif']]
        .concat(S.data.akun.map(function (a) { return [a.kode, a.jenis, a.bagian, a.kelompok, a.induk, a.uraian, a.tarif, a.satuan, a.keterangan, a.prodi, a.jad, a.pend, a.moda, a.sdosen, a.aktif === false ? 'TIDAK' : 'YA']; })) }]);
    };
    draw();
  }
  function formAkun(a) {
    var baru = !a; a = a || { jenis: (S.f.ma || {}).jenis || 'Belanja', aktif: true };
    var kel = uniq(S.data.akun.map(function (x) { return x.kelompok; }));
    var m = modal('<h2>' + (baru ? 'Akun baru' : 'Akun ' + esc(a.kode)) + '</h2><datalist id="dlKel">' + kel.map(function (k) { return '<option value="' + esc(k) + '">'; }).join('') + '</datalist><div class="form">' +
      '<label class="f">Kode<input id="aK" value="' + esc(a.kode || '') + '"></label><label class="f">Jenis<select id="aJ">' + opt('Belanja', 'Belanja', a.jenis) + opt('Pendapatan', 'Pendapatan', a.jenis) + '</select></label>' +
      '<label class="f full">Kelompok<input id="aKel" list="dlKel" value="' + esc(a.kelompok || '') + '"></label><label class="f full">Uraian<input id="aU" value="' + esc(a.uraian || '') + '"></label>' +
      '<label class="f">Tarif (Rp) <span class="hint">kosong = ditentukan saat transaksi</span><input id="aT" value="' + esc(a.tarif === '' || a.tarif == null ? '' : num(a.tarif, 0)) + '"></label><label class="f">Satuan<input id="aS" value="' + esc(a.satuan || '') + '"></label>' +
      '<label class="f full">Keterangan<input id="aKet" value="' + esc(a.keterangan || '') + '"></label>' +
      '<fieldset class="full"><legend>Atribut tarif otomatis (opsional)</legend><div class="form"><label class="f">Induk (kelompok tarif)<input id="aI" value="' + esc(a.induk || '') + '"></label>' +
      '<label class="f">JAD<select id="aJad">' + opt('', '–', a.jad) + Object.keys(JAD).map(function (k) { return opt(k, JAD[k], a.jad); }).join('') + '</select></label>' +
      '<label class="f">Pendidikan<select id="aP">' + opt('', '–', a.pend) + ['S1', 'S2', 'S3'].map(function (k) { return opt(k, k, a.pend); }).join('') + '</select></label>' +
      '<label class="f">Moda<select id="aM">' + opt('', '–', a.moda) + opt('offline', 'offline', a.moda) + opt('online', 'online', a.moda) + '</select></label>' +
      '<label class="f">Status dosen<select id="aSd">' + opt('', '–', a.sdosen) + ['FT', 'NONFT', 'LUAR', 'FT|NONFT'].map(function (k) { return opt(k, k.split('|').map(function (s) { return SDOSEN[s]; }).join(' / '), a.sdosen); }).join('') + '</select></label>' +
      '<label class="f">Prodi<select id="aPr">' + opt('', '–', a.prodi) + Object.keys(PRODI).map(function (k) { return opt(k, PRODI[k], a.prodi); }).join('') + '</select></label></div></fieldset>' +
      '<label class="check full"><input type="checkbox" id="aAk"' + (a.aktif !== false ? ' checked' : '') + '> Aktif</label></div>' +
      '<div class="actions">' + (!baru ? '<button class="btn danger" id="aDel">Hapus</button><span class="spacer"></span>' : '') + '<button class="btn" data-close>Batal</button><button class="btn primary" id="aGo">Simpan</button></div>', { wide: true });
    var el = m.el;
    $('#aGo', el).onclick = function () {
      var t = $('#aT', el).value.trim();
      var x = { kode_lama: baru ? '' : a.kode, kode: $('#aK', el).value.trim(), jenis: $('#aJ', el).value, kelompok: $('#aKel', el).value, bagian: a.bagian || '', uraian: $('#aU', el).value, tarif: t === '' ? '' : parseRp(t),
        satuan: $('#aS', el).value, keterangan: $('#aKet', el).value, induk: $('#aI', el).value.trim() || $('#aK', el).value.trim(), jad: $('#aJad', el).value, pend: $('#aP', el).value, moda: $('#aM', el).value, sdosen: $('#aSd', el).value, prodi: $('#aPr', el).value, aktif: $('#aAk', el).checked };
      busy(this, api('simpanAkun', { akun: x })).then(function () { m.close(); toast('Akun tersimpan.'); return refresh(); }).catch(gagal);
    };
    if ($('#aDel', el)) $('#aDel', el).onclick = function () {
      var b = this; konfirmasi('Hapus akun ' + esc(a.kode) + '?', 'Akun yang sudah dipakai transaksi hanya dinonaktifkan.', 'Hapus', true).then(function (y) {
        if (y) busy(b, api('hapusAkun', { kode: a.kode })).then(function (r) { m.close(); toast(r.nonaktif ? 'Akun dinonaktifkan.' : 'Akun dihapus.'); return refresh(); }).catch(gagal);
      });
    };
  }

  function mPengguna() {
    $('#mBody').innerHTML = '<div class="boot">Memuat…</div>';
    api('daftarUser').then(function (users) {
      var roleLbl = { admin: 'Admin keuangan', pejabat: 'Pejabat', pemantau: 'Pemantau' };
      $('#mBody').innerHTML = '<div class="callout info" style="margin-bottom:12px">Akun utama: <b>pejabat</b> (Dekan & Wakil Dekan II — jabatan menentukan urutan persetujuan) dan <b>admin keuangan</b>. Peran <b>pemantau</b> hanya melihat (mis. Tim Audit Keuangan); nomor rekening disamarkan.</div>' +
        '<div class="row" style="margin-bottom:10px"><button class="btn primary" id="add">+ Akun pengguna</button></div><div class="card" style="padding:0"><div class="tablewrap" style="border:0"><table class="t"><thead><tr><th>Nama</th><th>Username</th><th>Peran / jabatan</th><th>Email</th><th>Login terakhir</th><th>Status</th></tr></thead><tbody>' +
        users.map(function (u) { return '<tr class="click" data-id="' + u.id + '"><td class="name">' + esc(u.nama) + '</td><td>' + esc(u.username) + '</td><td>' + esc(roleLbl[u.peran] || u.peran) + (u.jabatan ? '<div class="tiny muted">' + esc(u.jabatan) + (u.tingkat ? ' → ' + (u.tingkat === 'dekan' ? 'persetujuan akhir' : 'verifikasi') : '') + '</div>' : '') + '</td><td class="small">' + esc(u.email || '–') + '</td><td class="small">' + fmtWaktu(u.login_terakhir) + '</td><td>' + (u.aktif ? '<span class="st st-ok">Aktif</span>' : '<span class="st st-bad">Nonaktif</span>') + (u.harus_ganti ? '<div class="tiny muted">belum ganti password awal</div>' : '') + '</td></tr>'; }).join('') + '</tbody></table></div></div>';
      $('#add').onclick = function () { formUser(null); };
      $$('tr[data-id]').forEach(function (tr) { tr.onclick = function () { formUser(users.find(function (u) { return u.id === tr.getAttribute('data-id'); })); }; });
    }).catch(gagal);
  }
  function formUser(u) {
    var baru = !u; u = u || { peran: 'pejabat', aktif: true };
    var m = modal('<h2>' + (baru ? 'Akun pengguna baru' : esc(u.nama)) + '</h2><div class="form">' +
      '<label class="f">Nama & gelar<input id="uN" value="' + esc(u.nama || '') + '"></label><label class="f">Username<input id="uU" value="' + esc(u.username || '') + '"></label>' +
      '<label class="f">Peran<select id="uP">' + opt('pejabat', 'Pejabat (menyetujui)', u.peran) + opt('admin', 'Admin keuangan', u.peran) + opt('pemantau', 'Pemantau (lihat saja)', u.peran) + '</select></label>' +
      '<label class="f">Jabatan<input id="uJ" list="dlJab" value="' + esc(u.jabatan || '') + '" placeholder="Dekan / Wakil Dekan II / Bendahara"></label>' +
      '<label class="f">NPP<input id="uNpp" value="' + esc(u.npp || '') + '"></label><label class="f">Email <span class="hint">untuk notifikasi persetujuan</span><input id="uE" value="' + esc(u.email || '') + '"></label>' +
      (baru ? '<label class="f full">Password awal <span class="hint">kosong = dibuat otomatis</span><input id="uPw"></label>' : '') +
      '<label class="check full"><input type="checkbox" id="uA"' + (u.aktif !== false ? ' checked' : '') + '> Aktif</label></div><datalist id="dlJab"><option value="Dekan"><option value="Wakil Dekan II"><option value="Bendahara Pengeluaran / Pemegang Kas"><option value="Bendahara Penerimaan"><option value="Tim Audit Keuangan"></datalist>' +
      '<div class="actions">' + (!baru ? '<button class="btn" id="uR">Reset password</button><span class="spacer"></span>' : '') + '<button class="btn" data-close>Batal</button><button class="btn primary" id="uGo">Simpan</button></div>');
    var el = m.el;
    var tampilPw = function (judul, user, pw) { modal('<h2>' + esc(judul) + '</h2><p>Sampaikan kepada <b>' + esc(user.nama) + '</b>:</p><div class="callout"><div>Username: <b>' + esc(user.username) + '</b></div><div>Password: <b style="font-family:monospace;font-size:16px">' + esc(pw) + '</b></div></div><p class="small muted">Pengguna wajib mengganti password saat masuk pertama kali.</p><div class="actions"><button class="btn primary" data-close>Selesai</button></div>'); };
    $('#uGo', el).onclick = function () {
      var x = { id: u.id, nama: $('#uN', el).value, username: $('#uU', el).value, peran: $('#uP', el).value, jabatan: $('#uJ', el).value, npp: $('#uNpp', el).value, email: $('#uE', el).value, aktif: $('#uA', el).checked, password: baru ? $('#uPw', el).value : '' };
      busy(this, api('simpanUser', { user: x })).then(function (r) { m.close(); toast('Akun tersimpan.'); if (r.password) tampilPw('Akun dibuat', r.user, r.password); mPengguna(); loadData(true); }).catch(gagal);
    };
    if ($('#uR', el)) $('#uR', el).onclick = function () {
      var b = this; konfirmasi('Reset password ' + esc(u.username) + '?', 'Password baru dibuat otomatis dan sesi pengguna ini berakhir.', 'Reset').then(function (y) {
        if (y) busy(b, api('resetPasswordUser', { id: u.id })).then(function (r) { m.close(); tampilPw('Password direset', u, r.password); }).catch(gagal);
      });
    };
  }

  function mPengaturan() {
    var g = peng(), boleh = isAdmin() || isDekan();
    var f = function (k, label, hint, attrs) { return '<label class="f">' + esc(label) + (hint ? ' <span class="hint">' + esc(hint) + '</span>' : '') + '<input data-k="' + k + '" value="' + esc(g[k] == null ? '' : g[k]) + '"' + (attrs || '') + (boleh ? '' : ' disabled') + '></label>'; };
    $('#mBody').innerHTML = '<div class="card"><fieldset><legend>Identitas</legend><div class="form">' + f('fakultas', 'Fakultas') + f('instansi', 'Universitas') + f('singkatan', 'Singkatan') + f('kota', 'Kota (tanda tangan)') + '<label class="f full">Alamat<input data-k="alamat" value="' + esc(g.alamat || '') + '"' + (boleh ? '' : ' disabled') + '></label></div></fieldset>' +
      '<fieldset><legend>Alur persetujuan</legend><div class="form"><label class="f">Alur<select data-k="alur"' + (boleh ? '' : ' disabled') + '>' + opt('WD2-Dekan', 'WD II verifikasi → Dekan menyetujui', g.alur) + opt('WD2', 'Cukup Wakil Dekan II', g.alur) + opt('Dekan', 'Langsung Dekan', g.alur) + '</select></label>' +
      f('batas_dekan', 'Batas nominal cukup WD II (Rp)', 'untuk alur WD II → Dekan; 0 = semua ke Dekan', ' inputmode="numeric"') + '</div></fieldset>' +
      '<fieldset><legend>Pajak</legend><div class="form">' + f('pajak_default', 'PPh default (%)', 'dipakai bila penerima tidak punya persen sendiri', ' inputmode="decimal"') + '</div><p class="notice">Besaran PPh 21/23 mengikuti ketentuan perpajakan yang berlaku dan status masing-masing penerima; atur persen per penerima di Master → Penerima.</p></fieldset>' +
      '<fieldset><legend>Penandatangan</legend><div class="form">' + f('nama_dekan', 'Nama Dekan') + f('npp_dekan', 'NPP Dekan') + f('nama_wd2', 'Nama Wakil Dekan II') + f('npp_wd2', 'NPP Wakil Dekan II') + f('nama_admin', 'Nama admin keuangan (pembuat daftar)') + '</div></fieldset>' +
      '<fieldset><legend>Rekening & bendahara</legend><div class="form">' + f('tampungan_bank', 'Bank Rek. Tampungan') + f('tampungan_rek', 'No. Rek. Tampungan', 'penerimaan VA mahasiswa') + f('tampungan_an', 'Atas nama') +
        f('nama_bendahara_penerimaan', 'Bendahara penerimaan', 'pemegang Rek. Tampungan') +
        f('operasional_bank', 'Bank Rek. Operasional') + f('operasional_rek', 'No. Rek. Operasional', 'sumber BNI Direct') + f('operasional_an', 'Atas nama') +
        f('nama_pemegang_kas', 'Pemegang kas / bendahara pengeluaran', 'penanda tangan laporan') + '</div></fieldset>' +
      '<fieldset><legend>File BNI Direct</legend><div class="form">' + '<label class="f full">Urutan kolom <span class="hint">sesuaikan dengan template unggah BNI Direct. Pilihan: no, no_rek, nama_rek, nama, nominal, bank, kode_bank, jenis, berita, email, npp, ref, rek_sumber, mata_uang</span><input data-k="bni_kolom" value="' + esc(g.bni_kolom || '') + '"' + (boleh ? '' : ' disabled') + '></label>' +
        '<label class="f">Pemisah CSV<select data-k="bni_pemisah"' + (boleh ? '' : ' disabled') + '>' + opt(',', 'Koma (,)', g.bni_pemisah) + opt(';', 'Titik koma (;)', g.bni_pemisah) + opt('tab', 'Tab', g.bni_pemisah) + '</select></label>' +
        '<label class="f">Baris judul kolom<select data-k="bni_header"' + (boleh ? '' : ' disabled') + '>' + opt('TRUE', 'Ada', String(g.bni_header).toUpperCase() === 'FALSE' ? 'FALSE' : 'TRUE') + opt('FALSE', 'Tanpa judul', String(g.bni_header).toUpperCase() === 'FALSE' ? 'FALSE' : 'TRUE') + '</select></label></div></fieldset>' +
      '<fieldset><legend>Laporan</legend><div class="form">' + f('dasar_pagu', 'Dasar penyusunan pagu', 'mis. Pemasukan TA 2025/2026') + '</div></fieldset>' +
      '<fieldset><legend>Integrasi & notifikasi</legend><div class="form">' + f('url_website', 'Alamat website SIMKEU', 'untuk tautan di email', ' placeholder="https://…github.io/simkeu/"') + f('simpeg_sheet_id', 'ID spreadsheet SIMPEG', 'sumber nama dosen & tendik FT; bagian URL di antara /d/ dan /edit') +
      '<label class="check"><input type="checkbox" data-k="email_notif"' + (g.email_notif ? ' checked' : '') + (boleh ? '' : ' disabled') + '> Kirim email notifikasi persetujuan</label></div></fieldset>' +
      (boleh ? '<div class="row"><button class="btn primary" id="sGo">Simpan pengaturan</button></div>' : '<p class="notice">Hanya admin keuangan dan Dekan yang dapat mengubah pengaturan.</p>') + '</div>';
    if (boleh) $('#sGo').onclick = function () {
      var x = {};
      $$('[data-k]', $('#mBody')).forEach(function (i) { x[i.getAttribute('data-k')] = i.type === 'checkbox' ? i.checked : i.value; });
      x.batas_dekan = String(parseRp(x.batas_dekan) || 0);
      busy(this, api('simpanPengaturan', { pengaturan: x })).then(function (p) { S.data.pengaturan = p; toast('Pengaturan tersimpan.'); updateNav(); }).catch(gagal);
    };
  }

  function mLog() {
    $('#mBody').innerHTML = '<div class="boot">Memuat log…</div>';
    api('lihatLog').then(function (rows) {
      $('#mBody').innerHTML = '<div class="card" style="padding:0"><div class="tablewrap" style="border:0"><table class="t"><thead><tr><th>Waktu</th><th>Pengguna</th><th>Aksi</th><th>Rincian</th></tr></thead><tbody>' +
        rows.map(function (r) { return '<tr><td class="small" style="white-space:nowrap">' + fmtWaktu(r.waktu) + '</td><td>' + esc(r.user) + '</td><td>' + esc(r.aksi) + '</td><td class="small">' + esc(r.detail) + '</td></tr>'; }).join('') + '</tbody></table></div></div><p class="notice">500 aktivitas terakhir. Log lengkap ada di sheet "Log".</p>';
    }).catch(gagal);
  }

  // ============================== MULAI ==============================
  render();
})();
