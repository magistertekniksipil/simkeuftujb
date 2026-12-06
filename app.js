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
  function psBadge(st) { return '<span class="' + psClass(st) + '">' + esc(st || 'Draf') + '</span>'; }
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
    if (p.status === 'Diajukan') return alur === 'Dekan' ? 'menunggu Dekan' : 'menunggu WD II';
    if (p.status === 'Diverifikasi') return 'menunggu Dekan';
    if (p.status === 'Disetujui') return 'siap dibayar';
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
  function bacaExcel(file, semuaSheet) {
    return loadXlsx().then(function (X) {
      return file.arrayBuffer().then(function (buf) {
        var wb = X.read(buf, { cellDates: true });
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
    items.push(['#/penerimaan', 'Penerimaan'], ['#/kas', 'Kas'], ['#/anggaran', 'Anggaran'], ['#/laporan', 'Laporan'], ['#/master', 'Master']);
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
  function posTidakTumpang(list) {
    // ambil pos yang tidak berada di dalam pos lain (hindari hitung ganda)
    return list.filter(function (a) { return !list.some(function (b) { return b !== a && a.akun_kode !== b.akun_kode && cocok(a.akun_kode, b.akun_kode); }); });
  }
  function pgDashboard() {
    var d = S.data, th = S.tahun;
    var pen = penerimaanSah(), paid = rincianDibayar();
    var pj = d.pengajuan;
    var tunggu = pj.filter(function (p) { return MENUNGGU[p.status]; });
    var siap = pj.filter(function (p) { return SIAP_BAYAR[p.status]; });
    var bulanIni = new Date().getMonth() + 1;
    var isThisYear = String(new Date().getFullYear()) === th;
    var penM = [], belM = [];
    for (var m = 1; m <= 12; m++) {
      penM.push(sum(pen.filter(function (r) { return bulanDari(r.tanggal) === m; }), function (r) { return r.jumlah; }));
      belM.push(sum(paid.filter(function (r) { return bulanDari(r.tgl_bayar) === m; }), function (r) { return r.bruto; }));
    }
    var totPen = sum(pen, function (r) { return r.jumlah; }), totBel = sum(paid, function (r) { return r.bruto; }), totNet = sum(paid, function (r) { return r.netto; });
    var agB = posTidakTumpang(d.anggaran.filter(function (a) { return a.akun_kode.charAt(0) !== 'P'; }));
    var paguB = sum(agB, function (a) { return a.pagu; });
    var tiles = [
      { cls: 'accent', v: rpS(d.saldo.sekarang), l: 'Saldo kas saat ini', dd: 'awal TA ' + th + ': ' + rpS(d.saldo.awalTahun), href: '#/kas' },
      { cls: 'good', v: rpS(totPen), l: 'Penerimaan TA ' + th, dd: isThisYear ? 'bulan ini ' + rpS(penM[bulanIni - 1]) : pen.length + ' transaksi', href: '#/penerimaan' },
      { cls: 'blue', v: rpS(totBel), l: 'Belanja dibayar (bruto)', dd: 'kas keluar netto ' + rpS(totNet), href: '#/laporan' },
      { cls: 'warn', v: tunggu.length + '<small>' + rpS(sum(tunggu, function (p) { return p.bruto; })) + '</small>', l: 'Menunggu persetujuan', dd: tunggu.filter(function (p) { return p.status === 'Diverifikasi'; }).length + ' sudah diverifikasi WD II', href: isPejabat() ? '#/persetujuan' : '#/pengajuan/s/menunggu' },
      { cls: 'blue', v: siap.length + '<small>' + rpS(sum(siap, function (p) { return p.netto - (p.dibayar || 0); })) + '</small>', l: 'Disetujui, belum dibayar', dd: 'nilai netto yang harus ditransfer', href: isAdmin() ? '#/pembayaran' : '#/pengajuan/s/siap' },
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
    html += '<div class="card"><h2>Penerimaan dan belanja per bulan · ' + th + '</h2><div class="sub">Penerimaan menurut tanggal setor; belanja menurut tanggal dibayar (bruto, termasuk PPh dipotong)</div>' +
      chartCols(BLN, [{ name: 'Penerimaan', color: '#0a8a1f', values: penM }, { name: 'Belanja dibayar', color: '#2370cd', values: belM }]) + '</div>';
    var belK = groupBy(paid, function (r) { var a = S.idx.akun[r.akun_kode]; return a ? String(a.kelompok).split(' ')[0] : '?'; });
    var penK = groupBy(pen, function (r) { var a = S.idx.akun[r.akun_kode]; return a ? String(a.kelompok).split(' ')[0] : '?'; });
    var rank = function (g, fn) { return sortBy(Object.keys(g).map(function (k) { return { label: k + ' ' + namaPos(k), value: sum(g[k], fn), sub: g[k].length + ' baris' }; }), function (x) { return x.value; }, true).slice(0, 8); };
    html += '<div class="grid g2"><div class="card"><h2>Belanja terbesar per kelompok akun</h2><div class="sub">Bruto dibayar TA ' + th + '</div>' + chartRank(rank(belK, function (r) { return r.bruto; })) + '</div>' +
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
  var GRUP = { '': 'Semua', draf: 'Draf & revisi', menunggu: 'Menunggu persetujuan', siap: 'Siap dibayar', dibayar: 'Dibayar', tolak: 'Ditolak' };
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
    var desk = mode === 'pembayaran' ? 'Pengajuan yang sudah disetujui pejabat dan siap ditransfer/dibayarkan' : 'Honor mengajar, pembimbingan, ujian, tugas, tunjangan, dan belanja lain';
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
        if (f.kategori && p.kategori !== f.kategori) return false;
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
          '<td class="small">' + esc(p.kategori) + '</td><td class="r">' + p.jml_baris + '</td><td class="r money">' + rp(p.bruto) + '</td><td class="r money muted">' + rp(p.pajak) + '</td><td class="r money"><b>' + rp(p.netto) + '</b></td>' +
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
        .concat(rows.map(function (p) { return [p.nomor, p.tanggal, p.judul, p.periode, p.kategori, p.sumber_dana, p.prodi, p.jml_baris, p.bruto, p.pajak, p.netto, p.dibayar || 0, p.status, p.verif_oleh, p.setuju_oleh, p.bayar_tgl]; })) }]);
    };
    draw();
  }

  function pgPersetujuan() {
    var pj = S.data.pengajuan;
    var my = sortBy(pj.filter(menungguSaya), function (p) { return p.diajukan_tgl; });
    var lain = isDekan() ? pj.filter(function (p) { return p.status === 'Diajukan' && !menungguSaya(p); }) : pj.filter(function (p) { return p.status === 'Diverifikasi'; });
    var riw = sortBy(pj.filter(function (p) { return (p.riwayat || []).some(function (h) { return h.u === S.user.nama && /Disetujui|Diverifikasi|Ditolak|revisi/.test(h.a); }); }), function (p) { return p.diperbarui; }, true).slice(0, 15);
    var alurTxt = { 'WD2-Dekan': 'Wakil Dekan II memverifikasi, lalu Dekan menyetujui' + (peng().batas_dekan ? ' (nominal ≤ ' + rp(peng().batas_dekan) + ' cukup disetujui WD II)' : ''), WD2: 'Cukup disetujui Wakil Dekan II', Dekan: 'Langsung disetujui Dekan' }[peng().alur || 'WD2-Dekan'];
    var tbl = function (list, aksi) {
      if (!list.length) return '<div class="empty">Tidak ada.</div>';
      return '<div class="tablewrap"><table class="t"><thead><tr><th>Nomor</th><th>Judul</th><th>Diajukan</th><th class="r">Baris</th><th class="r">Bruto</th><th class="r">Netto</th><th>Status</th>' + (aksi ? '<th></th>' : '') + '</tr></thead><tbody>' +
        list.map(function (p) {
          return '<tr class="click" data-id="' + p.id + '"><td><b>' + esc(p.nomor) + '</b></td><td><div class="name">' + esc(p.judul) + '</div><div class="tiny">' + esc([p.kategori, p.periode].filter(Boolean).join(' · ')) + '</div></td><td class="small">' + fmtWaktu(p.diajukan_tgl) + '</td>' +
            '<td class="r">' + p.jml_baris + '</td><td class="r money">' + rp(p.bruto) + '</td><td class="r money"><b>' + rp(p.netto) + '</b></td><td>' + psBadge(p.status) + '</td>' +
            (aksi ? '<td class="r" style="white-space:nowrap"><button class="btn sm" data-lihat="' + p.id + '">Periksa</button> <button class="btn sm primary" data-ok="' + p.id + '">' + (tingkat() === 'wd2' && p.status === 'Diajukan' ? 'Verifikasi' : 'Setujui') + '</button></td>' : '') + '</tr>';
        }).join('') + '</tbody></table></div>';
    };
    setApp('<div class="pagehead"><div><h1>Persetujuan</h1><p>' + esc(S.user.jabatan || '') + ' · Alur: ' + esc(alurTxt) + '</p></div></div>' +
      '<div class="card"><h2>Menunggu keputusan Anda <span class="badge">' + my.length + '</span></h2><div class="sub">Klik baris untuk memeriksa rincian penerima sebelum memutuskan</div>' + tbl(my, true) + '</div>' +
      (lain.length ? '<div class="card"><h2>' + (isDekan() ? 'Masih di Wakil Dekan II' : 'Menunggu Dekan') + '</h2><div class="sub">' + (isDekan() ? 'Dekan tetap dapat langsung memutuskan dari halaman rincian.' : 'Sudah Anda verifikasi.') + '</div>' + tbl(lain, false) + '</div>' : '') +
      '<div class="card"><h2>Riwayat keputusan Anda</h2>' + tbl(riw, false) + '</div>');
    $$('tr[data-id]').forEach(function (tr) { tr.onclick = function (e) { if (e.target.closest('button')) return; location.hash = '#/pengajuan/' + tr.getAttribute('data-id'); }; });
    $$('[data-lihat]').forEach(function (b) { b.onclick = function () { location.hash = '#/pengajuan/' + b.getAttribute('data-lihat'); }; });
    $$('[data-ok]').forEach(function (b) {
      b.onclick = function () {
        var p = S.idx.pj[b.getAttribute('data-ok')];
        konfirmasi((tingkat() === 'wd2' ? 'Verifikasi ' : 'Setujui ') + p.nomor + '?', '<p><b>' + esc(p.judul) + '</b><br>' + p.jml_baris + ' baris · bruto ' + rp(p.bruto) + ' · netto ' + rp(p.netto) + '</p><p class="muted small">Disarankan memeriksa rincian penerima terlebih dahulu.</p>', tingkat() === 'wd2' ? 'Verifikasi' : 'Setujui').then(function (y) {
          if (!y) return;
          busy(b, api('prosesPengajuan', { id: p.id, aksi: 'setujui' })).then(function (r) { toast(p.nomor + ' → ' + r.status); return refresh(); }).catch(gagal);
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
    if (alur !== 'Dekan') steps.push({ k: 'wd', b: 'Verifikasi WD II', t: p.verif_tgl ? fmtTgl(p.verif_tgl) : '' });
    if (alur !== 'WD2') steps.push({ k: 'dk', b: 'Persetujuan Dekan', t: p.setuju_tgl && (alur === 'Dekan' || p.setuju_oleh !== p.verif_oleh) ? fmtTgl(p.setuju_tgl) : '' });
    steps.push({ k: 'bayar', b: 'Dibayar', t: p.bayar_tgl ? fmtTgl(p.bayar_tgl) : '' });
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
    var bisaBayar = isAdmin() && (p.status === 'Disetujui' || p.status === 'Dibayar sebagian' || p.status === 'Dibayar');
    var dibayar = rin.filter(function (r) { return r.status_bayar === 'Dibayar'; });
    var tanpaRek = rin.filter(function (r) { return !r.no_rek && r.status_bayar !== 'Dibayar'; });
    var html = '<div class="pagehead"><div><div class="small"><a href="#/pengajuan">← Pengajuan</a></div><h1>' + esc(p.judul) + '</h1>' +
      '<p>' + esc(p.nomor) + ' · ' + fmtTglPanjang(p.tanggal) + ' · ' + esc(p.kategori) + (p.periode ? ' · ' + esc(p.periode) : '') + ' · Dana ' + esc(p.sumber_dana || 'Fakultas') + (p.prodi ? ' · ' + esc(PRODI[p.prodi] || p.prodi) : '') + '</p></div>' +
      '<div class="row">' + psBadge(p.status) +
      (bisaUbah ? '<a class="btn" href="#/pengajuan/' + p.id + '/ubah">✎ Ubah</a><button class="btn primary" id="ajukan">Ajukan ke pejabat</button>' : '') +
      (isAdmin() ? '<button class="btn" id="salin">⧉ Salin</button>' : '') +
      (isAdmin() && ['Draf', 'Revisi', 'Ditolak'].indexOf(p.status) >= 0 ? '<button class="btn danger" id="hapus">Hapus</button>' : '') +
      '<button class="btn" id="cetak">🖨 Daftar pembayaran</button>' + (dibayar.length ? '<button class="btn" id="slip">🖨 Slip</button>' : '') + '<button class="btn" id="xls">⬇ Excel</button></div></div>';
    html += '<div class="card">' + stepper(p) + '</div>';
    if (p.status === 'Revisi' || p.status === 'Ditolak') {
      var last = (p.riwayat || []).filter(function (h) { return /revisi|Ditolak/.test(h.a); }).pop();
      if (last) html += '<div class="callout ' + (p.status === 'Ditolak' ? 'bad' : '') + '" style="margin-top:16px"><b>' + esc(last.a) + ' oleh ' + esc(last.u) + '</b> (' + fmtWaktu(last.w) + '): ' + esc(last.c) + '</div>';
    }
    if (bisaMemutus(p)) {
      var lbl = tingkat() === 'wd2' && p.status === 'Diajukan' ? 'Verifikasi' : 'Setujui';
      var lompat = isDekan() && p.status === 'Diajukan' && (peng().alur || 'WD2-Dekan') !== 'Dekan';
      html += '<div class="card decide"><h2>Keputusan ' + esc(S.user.jabatan || 'pejabat') + '</h2>' +
        (lompat ? '<p class="small">Pengajuan ini belum diverifikasi Wakil Dekan II. Bila Anda menyetujui sekarang, verifikasi WD II dilewati dan tercatat di riwayat.</p>' : '') +
        '<label class="f">Catatan (wajib bila dikembalikan/ditolak)<textarea id="cat" placeholder="mis. volume SKS sudah sesuai jadwal"></textarea></label>' +
        '<div class="row" style="margin-top:10px"><button class="btn primary" id="okBtn">✓ ' + lbl + '</button><button class="btn" id="revBtn">↩ Kembalikan untuk revisi</button><button class="btn danger" id="tolakBtn">✕ Tolak</button>' +
        '<span class="spacer"></span><span class="small muted">Total dibayarkan: <b class="money">' + rp(p.netto) + '</b> kepada ' + jmlPenerima(rin) + ' penerima</span></div></div>';
    }
    html += '<div class="tiles" style="margin-top:16px">' +
      '<div class="tile"><div class="v money">' + rp(p.bruto) + '</div><div class="l">Jumlah bruto</div><div class="d">' + p.jml_baris + ' baris · ' + jmlPenerima(rin) + ' penerima</div></div>' +
      '<div class="tile"><div class="v money">' + rp(p.pajak) + '</div><div class="l">Potongan PPh</div><div class="d">disetor ke kas negara</div></div>' +
      '<div class="tile accent"><div class="v money">' + rp(p.netto) + '</div><div class="l">Dibayarkan (netto)</div><div class="d">' + esc(terbilang(p.netto)) + '</div></div>' +
      '<div class="tile ' + (p.status === 'Dibayar' ? 'good' : '') + '"><div class="v money">' + rp(p.dibayar || 0) + '</div><div class="l">Sudah dibayar</div><div class="d">' + dibayar.length + ' dari ' + rin.length + ' baris' + (p.bayar_tgl ? ' · ' + fmtTgl(p.bayar_tgl) : '') + '</div></div></div>';
    if (bisaBayar && p.status !== 'Dibayar') {
      html += '<div class="card" style="border-left:4px solid var(--good)"><h2>Proses pembayaran</h2><div class="sub">Unduh file transfer massal untuk internet banking/CMS bank, lakukan transfer di bank, lalu tandai baris yang sudah dibayar.</div>' +
        (tanpaRek.length ? '<div class="callout bad" style="margin-bottom:10px">' + tanpaRek.length + ' baris belum memiliki nomor rekening: ' + esc(uniq(tanpaRek.map(function (r) { return namaPendek(r.nama); })).join(', ')) + '. Lengkapi di Master → Penerima atau bayar tunai.</div>' : '') +
        '<div class="row"><button class="btn" id="trf">⬇ File transfer (Excel)</button><button class="btn" id="trfCsv">⬇ File transfer (CSV)</button><button class="btn primary" id="bayar">✓ Tandai dibayar…</button></div></div>';
    } else if (bisaBayar) {
      html += '<div class="card"><div class="row"><span class="muted small">Pembayaran selesai. Koreksi status per baris (mis. transfer dikembalikan bank) tetap bisa dilakukan.</span><span class="spacer"></span><button class="btn sm" id="bayar">Koreksi pembayaran…</button></div></div>';
    }
    // tabel rincian
    var byPen = groupBy(rin, function (r) { return r.penerima_id || r.nama; });
    html += '<div class="card"><h2>Rincian pembayaran <span class="row"><label class="check small" style="padding:0"><input type="checkbox" id="grpPen"> kelompokkan per penerima</label></span></h2><div class="tablewrap"><table class="t"><thead><tr><th>No</th><th>Penerima</th><th>Akun / uraian</th><th class="r">Volume</th><th class="r">Tarif</th><th class="r">Bruto</th><th class="r">PPh</th><th class="r">Netto</th><th>Rekening</th><th>Bayar</th></tr></thead><tbody id="rinTb"></tbody>' +
      '<tfoot><tr><td colspan="5" class="r"><b>Jumlah</b></td><td class="r money"><b>' + rp(p.bruto) + '</b></td><td class="r money">' + rp(p.pajak) + '</td><td class="r money"><b>' + rp(p.netto) + '</b></td><td colspan="2"></td></tr></tfoot></table></div></div>';
    html += '<div class="grid g2"><div class="card"><h2>Riwayat</h2><ul class="timeline">' + (p.riwayat || []).slice().reverse().map(function (h) {
      return '<li><b>' + esc(h.a) + '</b> · ' + esc(h.u) + (h.j ? ' <span class="tiny muted">(' + esc(h.j) + ')</span>' : '') + '<div class="w">' + fmtWaktu(h.w) + '</div>' + (h.c ? '<div class="c">' + esc(h.c) + '</div>' : '') + '</li>';
    }).join('') + '</ul></div><div class="card"><h2>Keterangan</h2><dl class="kv">' +
      '<dt>Dibuat oleh</dt><dd>' + esc(p.dibuat_oleh) + ' · ' + fmtWaktu(p.dibuat_tgl) + '</dd>' +
      '<dt>Diverifikasi</dt><dd>' + (p.verif_oleh ? esc(p.verif_oleh) + ' · ' + fmtWaktu(p.verif_tgl) : '–') + '</dd>' +
      '<dt>Disetujui</dt><dd>' + (p.setuju_oleh ? esc(p.setuju_oleh) + ' · ' + fmtWaktu(p.setuju_tgl) : '–') + '</dd>' +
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
      konfirmasi('Ajukan ' + p.nomor + '?', '<p>Pengajuan akan dikirim ke pejabat untuk ' + ((peng().alur || 'WD2-Dekan') === 'Dekan' ? 'disetujui Dekan' : 'diverifikasi Wakil Dekan II') + '. Setelah diajukan, rincian tidak dapat diubah kecuali dikembalikan.</p><p><b>' + rp(p.netto) + '</b> netto kepada ' + jmlPenerima(rin) + ' penerima.</p>', 'Ajukan').then(function (y) {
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
      var go = function () { busy(btn, api('prosesPengajuan', { id: p.id, aksi: aksi, catatan: cat })).then(function (r) { toast(p.nomor + ' → ' + r.status); return refresh(); }).catch(gagal); };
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
  function fileTransfer(p, rin, fmt) {
    var g = grupTransfer(rin);
    var ok = g.filter(function (x) { return x.rek; }), tanpa = g.filter(function (x) { return !x.rek; });
    var berita = (p.nomor + ' ' + p.judul).replace(/[^\w .\/-]/g, '').slice(0, 60);
    var head = ['No', 'Nama Penerima', 'Bank Tujuan', 'No Rekening', 'Nama Pemilik Rekening', 'Jumlah (Rp)', 'Berita', 'Email', 'NPP'];
    var rows = ok.map(function (x, i) { return [i + 1, x.nama, x.bank, x.rek, x.an, x.jumlah, berita, x.email || '', x.npp || '']; });
    var nama = 'Transfer_' + p.nomor;
    if (fmt === 'csv') {
      var csv = [head].concat(rows).map(function (r) { return r.map(function (c) { c = String(c == null ? '' : c); return /[",;\n]/.test(c) ? '"' + c.replace(/"/g, '""') + '"' : c; }).join(';'); }).join('\r\n');
      unduhTeks(nama + '.csv', '﻿' + csv);
    } else {
      var sheets = [{ name: 'Transfer', rows: [head].concat(rows).concat([[], ['', 'JUMLAH', '', '', '', sum(ok, function (x) { return x.jumlah; })], ['', ok.length + ' transfer dari ' + (peng().bank_sumber || '(bank sumber)') + ' ' + (peng().rek_sumber || '') + ' a.n. ' + (peng().an_sumber || '')]]) }];
      if (tanpa.length) sheets.push({ name: 'Tanpa rekening', rows: [['Nama', 'NPP', 'Jumlah (Rp)', 'Keterangan']].concat(tanpa.map(function (x) { return [x.nama, x.npp || '', x.jumlah, 'Lengkapi rekening atau bayar tunai']; })) });
      unduhExcel(nama + '.xlsx', sheets);
    }
    toast(ok.length + ' transfer · ' + rp(sum(ok, function (x) { return x.jumlah; })) + (tanpa.length ? ' · ' + tanpa.length + ' penerima tanpa rekening' : ''), !!tanpa.length);
  }
  function formBayar(p, rin) {
    var belum = rin.filter(function (r) { return r.status_bayar !== 'Dibayar'; });
    var html = '<h2>Tandai pembayaran · ' + esc(p.nomor) + '</h2><p class="muted small">Centang baris yang sudah benar-benar ditransfer/dibayarkan. Baris yang ditolak bank dapat ditandai <b>Gagal</b> agar dibayar ulang setelah rekening diperbaiki.</p>' +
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
    var body = kop() + '<h2 style="text-align:center">DAFTAR PEMBAYARAN ' + esc(String(p.kategori).toUpperCase()) + '</h2><div style="text-align:center;margin-bottom:8px">' + esc(p.judul) + (p.periode ? ' — ' + esc(p.periode) : '') + '</div>' +
      '<table class="nb" style="width:auto;margin-bottom:8px"><tr><td>Nomor</td><td>: ' + esc(p.nomor) + '</td><td style="padding-left:30px">Status</td><td>: ' + esc(p.status) + '</td></tr><tr><td>Tanggal</td><td>: ' + fmtTglPanjang(p.tanggal) + '</td><td style="padding-left:30px">Sumber dana</td><td>: ' + esc(p.sumber_dana || 'Fakultas') + '</td></tr></table>' +
      '<table><thead><tr><th>No</th><th>Nama</th><th>Uraian</th><th class="r">Vol</th><th class="r">Tarif</th><th class="r">Bruto</th><th class="r">PPh</th><th class="r">Diterima</th><th>Rekening</th><th style="width:70px">Tanda tangan</th></tr></thead><tbody>' +
      rin.map(function (r, i) { return '<tr><td>' + (i + 1) + '</td><td>' + esc(r.nama) + (r.npp ? '<br><span class="muted">' + esc(r.npp) + '</span>' : '') + '</td><td>' + esc(r.uraian) + '<br><span class="muted">' + esc(r.akun_kode) + '</span></td><td class="r">' + num(r.volume) + (r.pengali !== 1 ? '×' + num(r.pengali) : '') + '</td><td class="r">' + num(r.tarif, 0) + '</td><td class="r">' + num(r.bruto, 0) + '</td><td class="r">' + num(r.pajak, 0) + '</td><td class="r"><b>' + num(r.netto, 0) + '</b></td><td>' + esc(r.bank || '') + ' ' + esc(r.no_rek || '') + '</td><td>' + (i % 2 ? '' : (i + 1) + '.') + '</td></tr>'; }).join('') +
      '<tr><th colspan="5" class="r">JUMLAH</th><th class="r">' + num(p.bruto, 0) + '</th><th class="r">' + num(p.pajak, 0) + '</th><th class="r">' + num(p.netto, 0) + '</th><th colspan="2"></th></tr></tbody></table>' +
      '<p><b>Terbilang:</b> <i>' + esc(terbilang(p.netto)) + '</i></p>' +
      '<div class="ttd"><div>Dibuat oleh,<br>Admin Keuangan<div class="sp"></div><b>' + esc(g.nama_admin || p.dibuat_oleh) + '</b></div>' +
      ((g.alur || 'WD2-Dekan') !== 'Dekan' ? '<div>Diverifikasi,<br>Wakil Dekan II<div class="sp">' + (p.verif_tgl ? '<br><span class="muted">disetujui elektronik<br>' + fmtWaktu(p.verif_tgl) + '</span>' : '') + '</div><b>' + esc(p.verif_oleh || g.nama_wd2 || wd.nama || '') + '</b>' + (g.npp_wd2 || wd.npp ? '<br>NPP ' + esc(g.npp_wd2 || wd.npp) : '') + '</div>' : '') +
      ((g.alur || 'WD2-Dekan') !== 'WD2' ? '<div>' + esc(g.kota || 'Yogyakarta') + ', ' + fmtTglPanjang(p.setuju_tgl || p.tanggal) + '<br>Disetujui, Dekan<div class="sp">' + (p.setuju_tgl && p.setuju_oleh !== p.verif_oleh ? '<br><span class="muted">disetujui elektronik<br>' + fmtWaktu(p.setuju_tgl) + '</span>' : '') + '</div><b>' + esc((p.setuju_oleh && p.setuju_oleh !== p.verif_oleh ? p.setuju_oleh : '') || g.nama_dekan || dk.nama || '') + '</b>' + (g.npp_dekan ? '<br>NPP ' + esc(g.npp_dekan) : '') + '</div>' : '') + '</div>';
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
      E = { p: p, dirty: false, rows: rin.map(function (r) {
        var pn = S.idx.pen[r.penerima_id];
        return { penerima_id: r.penerima_id || '', nama: r.nama, label: pn ? labelPen(pn) : r.nama, akun_kode: r.akun_kode, uraian: r.uraian, volume: r.volume, pengali: r.pengali,
          satuan: r.satuan, tarif: r.tarif, pajak_persen: r.pajak_persen, bank: r.bank, no_rek: r.no_rek, atas_nama: r.atas_nama, ket: r.ket };
      }) };
      drawEditor();
    };
    if (!id) return mulai({ tanggal: today(), kategori: 'Honor Mengajar', sumber_dana: 'Fakultas', judul: '', periode: '', prodi: '', catatan: '' }, []);
    setApp('<div class="boot">Memuat pengajuan…</div>');
    api('detailPengajuan', { id: id }).then(function (r) {
      if (['Draf', 'Revisi'].indexOf(r.pengajuan.status) < 0) { toast('Pengajuan berstatus ' + r.pengajuan.status + ' tidak dapat diubah.', true); location.hash = '#/pengajuan/' + id; return; }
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
  function drawEditor() {
    var p = E.p;
    var html = '<div class="pagehead"><div><div class="small"><a href="' + (p.id ? '#/pengajuan/' + p.id : '#/pengajuan') + '" id="back">← Batal</a></div><h1>' + (p.id ? 'Ubah ' + esc(p.nomor) : 'Pengajuan pembayaran baru') + '</h1>' +
      '<p>Tarif terisi otomatis dari akun; untuk honor mengajar/transport gunakan <b>+ Banyak penerima</b> agar tarif dipilih sesuai JAD, pendidikan, dan status dosen.</p></div></div>';
    html += '<div class="card"><div class="form">' +
      '<label class="f full">Judul<input id="hJudul" value="' + esc(p.judul) + '" placeholder="mis. Honor Mengajar Kelas B bulan Oktober 2026"></label>' +
      '<label class="f">Kategori<select id="hKat">' + S.data.opsi.kategori.map(function (k) { return opt(k, k, p.kategori); }).join('') + '</select></label>' +
      '<label class="f">Tanggal pengajuan<input type="date" id="hTgl" value="' + esc(p.tanggal) + '"></label>' +
      '<label class="f">Periode<input id="hPer" value="' + esc(p.periode || '') + '" placeholder="mis. Oktober 2026 / Gasal 2026/2027"></label>' +
      '<label class="f">Sumber dana<select id="hDana">' + ['Fakultas', 'Universitas', 'Hibah/Kerja sama', 'Lainnya'].map(function (k) { return opt(k, k, p.sumber_dana); }).join('') + '</select></label>' +
      '<label class="f">Program studi<select id="hProdi">' + opt('', 'Fakultas (umum)', p.prodi) + Object.keys(PRODI).map(function (k) { return opt(k, PRODI[k], p.prodi); }).join('') + '</select></label>' +
      '<label class="f full">Catatan untuk pejabat<input id="hCat" value="' + esc(p.catatan || '') + '" placeholder="opsional, mis. dasar SK Dekan No. …"></label></div></div>';
    html += '<div class="card"><h2>Rincian penerima <span class="row"><button class="btn sm" id="addRow">+ Baris</button><button class="btn sm primary" id="addBatch">+ Banyak penerima (tarif otomatis)</button><button class="btn sm" id="imp">⬆ Impor Excel</button><button class="btn sm ghost" id="tpl">⬇ Templat</button></span></h2>' +
      '<div class="tablewrap"><table class="t ed"><thead><tr><th>#</th><th>Penerima</th><th>Akun & uraian</th><th class="r">Volume</th><th class="r">×</th><th class="r">Tarif</th><th class="r">Bruto</th><th class="r">PPh %</th><th class="r">Netto</th><th></th></tr></thead><tbody id="edTb"></tbody></table></div>' +
      '<div class="notice" style="margin-top:8px">Volume × pengali × tarif = bruto. Pengali dipakai mis. untuk jumlah bulan. PPh % kosong = mengikuti data penerima/pengaturan (' + num(peng().pajak_default || 0) + '%).</div></div>';
    html += '<div class="sumbar"><div><div class="k">Baris</div><div class="v" id="sN">0</div></div><div><div class="k">Penerima</div><div class="v" id="sP">0</div></div><div><div class="k">Bruto</div><div class="v" id="sB">0</div></div><div><div class="k">PPh</div><div class="v" id="sT">0</div></div><div><div class="k">Netto</div><div class="v" id="sNet">0</div></div>' +
      '<span class="spacer"></span><button class="btn" id="save">Simpan draf</button><button class="btn amber" id="saveAju">Simpan & ajukan</button></div>';
    setApp(html);
    ['hJudul', 'hKat', 'hTgl', 'hPer', 'hDana', 'hProdi', 'hCat'].forEach(function (k) { $('#' + k).addEventListener('input', function () { E.dirty = true; }); });
    $('#back').onclick = function (e) { if (E.dirty && !confirm('Perubahan belum disimpan. Tinggalkan halaman?')) e.preventDefault(); else E.dirty = false; };
    $('#addRow').onclick = function () { E.rows.push({ volume: 1, pengali: 1, tarif: '', pajak_persen: '' }); E.dirty = true; drawRows(); var ins = $$('#edTb input.pen'); if (ins.length) ins[ins.length - 1].focus(); };
    $('#addBatch').onclick = formBatch;
    $('#imp').onclick = imporRincian;
    $('#tpl').onclick = templatRincian;
    $('#save').onclick = function () { simpanEditor(false, this); };
    $('#saveAju').onclick = function () { simpanEditor(true, this); };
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
    if (!E.rows.length) { tb.innerHTML = '<tr><td colspan="10" class="empty">Belum ada rincian. Tambahkan baris, banyak penerima sekaligus, atau impor dari Excel.</td></tr>'; totalEditor(); return; }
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
    totalEditor();
  }
  function totalEditor() {
    var b = 0, t = 0, n = 0, pen = {};
    E.rows.forEach(function (r) { var h = hitungRow(r); b += h.bruto; t += h.pajak; n += h.netto; if (r.nama) pen[r.penerima_id || r.nama] = 1; });
    $('#sN').textContent = E.rows.length; $('#sP').textContent = Object.keys(pen).length;
    $('#sB').textContent = rp(b); $('#sT').textContent = rp(t); $('#sNet').textContent = rp(n);
  }
  function formRekening(r) {
    var m = modal('<h2>Rekening ' + esc(r.nama) + '</h2><p class="muted small">Untuk penerima di luar data master (mis. vendor). Penerima tetap sebaiknya didaftarkan di Master → Penerima.</p><div class="form"><label class="f">Bank<input id="rB" value="' + esc(r.bank || '') + '"></label><label class="f">Nomor rekening<input id="rN" value="' + esc(r.no_rek || '') + '"></label><label class="f full">Atas nama<input id="rA" value="' + esc(r.atas_nama || r.nama) + '"></label></div><div class="actions"><button class="btn" data-close>Batal</button><button class="btn primary" id="rGo">Simpan</button></div>');
    $('#rGo', m.el).onclick = function () { r.bank = $('#rB', m.el).value.trim(); r.no_rek = $('#rN', m.el).value.replace(/[\s.-]/g, ''); r.atas_nama = $('#rA', m.el).value.trim(); E.dirty = true; m.close(); drawRows(); };
  }
  function simpanEditor(ajukan, btn) {
    var p = E.p;
    var head = { id: p.id, judul: $('#hJudul').value.trim(), kategori: $('#hKat').value, tanggal: $('#hTgl').value, periode: $('#hPer').value.trim(), sumber_dana: $('#hDana').value, prodi: $('#hProdi').value, catatan: $('#hCat').value.trim() };
    if (!head.judul) { $('#hJudul').focus(); return toast('Judul wajib diisi.', true); }
    if (!E.rows.length) return toast('Tambahkan minimal satu baris rincian.', true);
    var salah = E.rows.map(function (r, i) { var w = cekRow(r).filter(function (x) { return x !== r.warn; }); return w.length ? 'Baris ' + (i + 1) + ': ' + w.join(', ') : ''; }).filter(Boolean);
    if (salah.length) return toast(salah.slice(0, 3).join(' · ') + (salah.length > 3 ? ' · …' : ''), true);
    var rin = E.rows.map(function (r) {
      return { penerima_id: r.penerima_id || '', nama: r.nama, akun_kode: r.akun_kode, uraian: r.uraian, volume: parseNum(r.volume), pengali: parseNum(r.pengali === '' || r.pengali == null ? 1 : r.pengali),
        satuan: r.satuan || (S.idx.akun[r.akun_kode] || {}).satuan || '', tarif: parseRp(r.tarif), pajak_persen: r.pajak_persen === '' || r.pajak_persen == null ? '' : parseNum(r.pajak_persen),
        bank: r.bank, no_rek: r.no_rek, atas_nama: r.atas_nama, ket: r.ket };
    });
    busy(btn, api('simpanPengajuan', { pengajuan: head, rincian: rin }).then(function (res) {
      E.dirty = false;
      if (!ajukan) return res;
      return api('ajukanPengajuan', { id: res.pengajuan.id }).then(function () { return res; });
    })).then(function (res) {
      toast(ajukan ? res.pengajuan.nomor + ' disimpan dan diajukan ke pejabat.' : res.pengajuan.nomor + ' disimpan sebagai ' + res.pengajuan.status + '.');
      E = null;
      return loadData(true).then(function () { location.hash = '#/pengajuan/' + res.pengajuan.id; });
    }).catch(gagal);
  }

  function formBatch() {
    var grups = grupBertarifOtomatis();
    var f = { jenis: '@dosen', prodi: '', status: '', q: '' };
    var html = '<h2>Tambah banyak penerima</h2><p class="muted small">Pilih kelompok tarif lalu centang penerima. Untuk kelompok bertanda <b>otomatis</b>, tarif tiap orang dipilih dari JAD, pendidikan, dan status dosen di data penerima.</p>' +
      '<div class="formgrid2"><label class="f">Kelompok tarif / akun<select id="gK"><optgroup label="Tarif otomatis (sesuai atribut penerima)">' +
      grups.map(function (g) { return '<option value="@' + esc(g.induk) + '">' + esc(g.induk + ' · ' + g.label) + ' (otomatis, ' + g.leaves.length + ' tarif)</option>'; }).join('') +
      '</optgroup><optgroup label="Lainnya"><option value="">Akun tertentu (tarif sama untuk semua)…</option></optgroup></select></label>' +
      '<label class="f" id="gAkW" hidden>Akun<input id="gAk" list="dlBelanja" placeholder="Kode atau nama akun"></label>' +
      '<label class="f" id="gModaW">Moda perkuliahan<select id="gModa"><option value="offline">Offline (luring)</option><option value="online">Online (daring)</option></select></label>' +
      '<label class="f">Volume <span class="hint" id="gSat"></span><input id="gVol" value="1" inputmode="decimal"></label>' +
      '<label class="f">Pengali (mis. jumlah bulan)<input id="gKal" value="1" inputmode="decimal"></label>' +
      '<label class="f">Keterangan tambahan pada uraian<input id="gKet" placeholder="opsional, mis. MK Struktur Beton II"></label></div>' +
      '<div class="filters" style="position:static;margin:12px 0 8px;box-shadow:none"><select id="pJ"><option value="">Jenis: semua</option>' + opt('@dosen', 'Semua dosen (FT + luar FT)', f.jenis) + S.data.opsi.jenisPenerima.map(function (j) { return opt(j, j, f.jenis); }).join('') + '</select>' +
      '<select id="pPr"><option value="">Prodi: semua</option>' + uniq(S.data.penerima.map(function (p) { return p.prodi; }).filter(Boolean)).sort().map(function (x) { return opt(x, x); }).join('') + '</select>' +
      '<select id="pSt"><option value="">Status dosen: semua</option>' + Object.keys(SDOSEN).map(function (k) { return opt(k, SDOSEN[k]); }).join('') + '</select>' +
      '<input type="search" id="pQ" placeholder="Cari nama/NPP"><label class="check" style="padding:0"><input type="checkbox" id="pAll"> pilih semua yang tampil</label><span class="count" id="pCnt"></span></div>' +
      '<div class="picklist" id="pList"></div><div class="notice" style="margin-top:6px">Dosen & tendik FT berasal dari SIMPEG. Dosen dari luar FT ditambahkan di Master → Penerima → <i>Penerima lain</i>.</div>' +
      '<div class="actions"><button class="btn" data-close>Batal</button><button class="btn primary" id="gGo">Tambahkan</button></div>';
    var m = modal(html, { wide: true, noFocus: true });
    var dipilih = {};
    var curGrup = function () { var v = $('#gK', m.el).value; return v.charAt(0) === '@' ? grups.find(function (g) { return g.induk === v.slice(1); }) : null; };
    var syncK = function () {
      var g = curGrup();
      $('#gAkW', m.el).hidden = !!g;
      $('#gModaW', m.el).hidden = !(g && g.leaves.some(function (a) { return a.moda; }));
      var sat = g ? (g.leaves[0].satuan || '') : ((S.idx.akun[kodeDariLabel($('#gAk', m.el).value)] || {}).satuan || '');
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
        var info = '';
        if (g) { var res = resolveTarif(g.induk, p, moda); info = res.akun && !res.pesan ? '<b class="money">' + rp(res.akun.tarif) + '</b>' : '<span class="warnline">' + esc(res.pesan) + '</span>'; }
        return '<label><input type="checkbox" value="' + p.id + '"' + (dipilih[p.id] ? ' checked' : '') + '><span><b>' + esc(p.nama) + '</b><br><span class="tiny muted">' + esc([p.npp, p.jenis, p.prodi, p.jad && JAD[p.jad], p.pendidikan, p.status && SDOSEN[p.status]].filter(Boolean).join(' · ')) + '</span></span><span class="tiny">' + info + '</span></label>';
      }).join('') || '<div class="empty">Tidak ada penerima. Tambahkan di Master → Penerima atau sinkron dari SIMPEG.</div>';
      $$('#pList input', m.el).forEach(function (c) { c.onchange = function () { if (c.checked) dipilih[c.value] = 1; else delete dipilih[c.value]; $('#pCnt', m.el).textContent = Object.keys(dipilih).length + ' dipilih · ' + list.length + ' tampil'; }; });
      $('#pAll', m.el).onchange = function () { var on = this.checked; list.forEach(function (p) { if (on) dipilih[p.id] = 1; else delete dipilih[p.id]; }); drawList(); };
    };
    $('#gK', m.el).onchange = syncK; $('#gAk', m.el).onchange = syncK; $('#gModa', m.el).onchange = drawList;
    $('#pJ', m.el).onchange = function () { f.jenis = this.value; drawList(); };
    $('#pPr', m.el).onchange = function () { f.prodi = this.value; drawList(); };
    $('#pSt', m.el).onchange = function () { f.status = this.value; drawList(); };
    $('#pQ', m.el).oninput = debounce(function () { f.q = $('#pQ', m.el).value; drawList(); }, 150);
    $('#gGo', m.el).onclick = function () {
      var ids = Object.keys(dipilih);
      if (!ids.length) return toast('Pilih minimal satu penerima.', true);
      var g = curGrup(), moda = $('#gModa', m.el).value, ket = $('#gKet', m.el).value.trim();
      var ak = g ? null : S.idx.akun[kodeDariLabel($('#gAk', m.el).value)];
      if (!g && !ak) return toast('Pilih akun belanja.', true);
      var vol = $('#gVol', m.el).value || 1, kal = $('#gKal', m.el).value || 1, gagalN = 0;
      sortBy(ids.map(function (id) { return S.idx.pen[id]; }), function (p) { return p.nama.toLowerCase(); }).forEach(function (p) {
        var a = ak, warn = '';
        if (g) { var res = resolveTarif(g.induk, p, moda); a = res.akun; warn = res.pesan || ''; if (!a) gagalN++; }
        E.rows.push({ penerima_id: p.id, nama: p.nama, label: labelPen(p), akun_kode: a ? a.kode : '', uraian: a ? a.uraian + (ket ? ' — ' + ket : '') : (ket || ''), satuan: a ? a.satuan : '',
          volume: vol, pengali: kal, tarif: a && a.tarif !== '' ? a.tarif : '', pajak_persen: '', warn: warn });
      });
      E.dirty = true; m.close(); drawRows();
      toast(ids.length + ' baris ditambahkan' + (gagalN ? ' · ' + gagalN + ' tanpa tarif cocok (baris kuning)' : ''), !!gagalN);
    };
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
    var html = '<div class="pagehead"><div><h1>Penerimaan</h1><p>Pencatatan pendapatan fakultas sesuai kode akun pendapatan · TA ' + S.tahun + '</p></div><div class="row">' +
      (isAdmin() ? '<button class="btn primary" id="add">+ Catat penerimaan</button><button class="btn" id="imp">⬆ Impor Excel</button>' : '') + '<button class="btn" id="xls">⬇ Excel</button></div></div>' +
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
    if ($('#add')) { $('#add').onclick = function () { formPenerimaan(null); }; $('#imp').onclick = imporPenerimaan; }
    $('#xls').onclick = function () {
      unduhExcel('Penerimaan_' + S.tahun + '.xlsx', [{ name: 'Penerimaan', rows: [['Nomor', 'Tanggal', 'Kode akun', 'Uraian', 'Kelompok', 'Prodi', 'Pembayar', 'NIM', 'Volume', 'Tarif', 'Jumlah', 'Metode', 'Referensi', 'Catatan', 'Status', 'Dicatat oleh']]
        .concat(rows.map(function (r) { var a = S.idx.akun[r.akun_kode] || {}; return [r.nomor, r.tanggal, r.akun_kode, r.uraian, a.kelompok || '', r.prodi, r.pembayar, r.nim, r.volume, r.tarif, r.jumlah, r.metode, r.ref, r.catatan, r.status, r.dibuat_oleh]; })) }]);
    };
    draw();
  }
  function formPenerimaan(r) {
    r = r || { tanggal: today(), volume: 1, metode: 'Transfer' };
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
      var data = { id: r.id, akun_kode: kode, tanggal: $('#pT', el).value, volume: parseNum($('#pV', el).value), tarif: $('#pTr', el).value === '' ? '' : parseRp($('#pTr', el).value), jumlah: parseRp($('#pJ', el).value),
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

  // ============================== KAS ==============================
  ROUTES.kas = pgKas;
  function bkuRows() {
    var d = S.data, ev = [];
    var pen = groupBy(penerimaanSah(), function (r) { return r.tanggal; });
    Object.keys(pen).forEach(function (t) { ev.push({ tgl: t, jenis: 'Penerimaan', uraian: pen[t].length + ' transaksi penerimaan', masuk: sum(pen[t], function (r) { return r.jumlah; }), keluar: 0, link: '#/penerimaan' }); });
    var bayar = groupBy(rincianDibayar(), function (r) { return r.pengajuan_id + '|' + r.tgl_bayar; });
    Object.keys(bayar).forEach(function (k) {
      var rs = bayar[k], p = S.idx.pj[rs[0].pengajuan_id] || {};
      ev.push({ tgl: rs[0].tgl_bayar, jenis: 'Pembayaran', uraian: (p.nomor || '') + ' ' + (p.judul || '') + ' (' + rs.length + ' baris, PPh dipotong ' + rp(sum(rs, function (r) { return r.pajak; })) + ')', masuk: 0, keluar: sum(rs, function (r) { return r.netto; }), link: '#/pengajuan/' + p.id });
    });
    d.kas.forEach(function (k) {
      var masuk = k.jenis === 'Saldo awal' || k.jenis === 'Masuk';
      ev.push({ tgl: k.tanggal, jenis: k.jenis, uraian: k.uraian + (k.ref ? ' · ' + k.ref : ''), masuk: masuk ? k.jumlah : 0, keluar: masuk ? 0 : k.jumlah, kas: k });
    });
    ev = sortBy(ev, function (e) { return e.tgl + (e.jenis === 'Saldo awal' ? '0' : '1'); });
    var s = d.saldo.awalTahun;
    ev.forEach(function (e) { s += e.masuk - e.keluar; e.saldo = s; });
    return ev;
  }
  function pgKas() {
    var d = S.data, ev = bkuRows();
    var f = S.f.kas || (S.f.kas = { bulan: String(new Date().getFullYear()) === S.tahun ? String(new Date().getMonth() + 1) : '' });
    var masuk = sum(ev, function (e) { return e.masuk; }), keluar = sum(ev, function (e) { return e.keluar; });
    var html = '<div class="pagehead"><div><h1>Buku Kas Umum</h1><p>Mutasi kas fakultas TA ' + S.tahun + ': penerimaan, pembayaran (netto yang ditransfer), dan mutasi lain</p></div><div class="row">' +
      (isAdmin() ? '<button class="btn primary" id="add">+ Mutasi kas</button>' : '') + '<button class="btn" id="xls">⬇ Excel</button></div></div>' +
      '<div class="tiles"><div class="tile"><div class="v money">' + rpS(d.saldo.awalTahun) + '</div><div class="l">Saldo awal TA ' + S.tahun + '</div></div>' +
      '<div class="tile good"><div class="v money">' + rpS(masuk) + '</div><div class="l">Kas masuk</div></div><div class="tile blue"><div class="v money">' + rpS(keluar) + '</div><div class="l">Kas keluar</div></div>' +
      '<div class="tile accent"><div class="v money">' + rpS(d.saldo.awalTahun + masuk - keluar) + '</div><div class="l">Saldo akhir TA ' + S.tahun + '</div><div class="d">saldo saat ini ' + rp(d.saldo.sekarang) + '</div></div>' +
      '<div class="tile ' + (d.saldo.utangPajak > 0 ? 'bad' : '') + '"><div class="v money">' + rpS(d.saldo.utangPajak) + '</div><div class="l">PPh dipotong belum disetor</div><div class="d">catat penyetoran sebagai mutasi "Setor pajak"</div></div></div>' +
      '<div class="filters" style="margin-top:16px"><select id="fB"><option value="">Bulan: semua</option>' + BULAN.map(function (b, i) { return opt(i + 1, b, f.bulan); }).join('') + '</select><span class="count">Saldo awal kas dicatat sebagai mutasi "Saldo awal" pada tanggal sebelum TA berjalan</span></div>' +
      '<div class="card" style="padding:0"><div class="tablewrap" style="border:0"><table class="t"><thead><tr><th>Tanggal</th><th>Jenis</th><th>Uraian</th><th class="r">Masuk</th><th class="r">Keluar</th><th class="r">Saldo</th>' + (isAdmin() ? '<th></th>' : '') + '</tr></thead><tbody id="tb"></tbody></table></div></div>';
    setApp(html);
    var draw = function () {
      var list = ev.filter(function (e) { return !f.bulan || bulanDari(e.tgl) === Number(f.bulan); });
      $('#tb').innerHTML = '<tr><td></td><td colspan="4"><b>Saldo awal tahun</b></td><td class="r money"><b>' + rp(d.saldo.awalTahun) + '</b></td>' + (isAdmin() ? '<td></td>' : '') + '</tr>' +
        (list.length ? list.map(function (e, i) {
          return '<tr><td style="white-space:nowrap">' + fmtTgl(e.tgl) + '</td><td><span class="tag ' + (e.masuk ? 'g' : (e.jenis === 'Setor pajak' ? 'w' : '')) + '">' + esc(e.jenis) + '</span></td><td class="small">' + (e.link ? '<a href="' + e.link + '">' + esc(e.uraian) + '</a>' : esc(e.uraian)) + '</td>' +
            '<td class="r money">' + (e.masuk ? rp(e.masuk) : '') + '</td><td class="r money">' + (e.keluar ? rp(e.keluar) : '') + '</td><td class="r money"><b>' + rp(e.saldo) + '</b></td>' +
            (isAdmin() ? '<td class="r">' + (e.kas ? '<button class="btn sm" data-k="' + e.kas.id + '">Ubah</button>' : '') + '</td>' : '') + '</tr>';
        }).join('') : '<tr><td colspan="7" class="empty">Belum ada mutasi.</td></tr>');
      $$('[data-k]').forEach(function (b) { b.onclick = function () { formKas(d.kas.find(function (k) { return k.id === b.getAttribute('data-k'); })); }; });
    };
    $('#fB').onchange = function () { f.bulan = this.value; draw(); };
    if ($('#add')) $('#add').onclick = function () { formKas(null); };
    $('#xls').onclick = function () {
      unduhExcel('Buku_Kas_' + S.tahun + '.xlsx', [{ name: 'BKU ' + S.tahun, rows: [['Tanggal', 'Jenis', 'Uraian', 'Masuk', 'Keluar', 'Saldo'], ['', '', 'Saldo awal tahun', '', '', d.saldo.awalTahun]].concat(ev.map(function (e) { return [e.tgl, e.jenis, e.uraian, e.masuk || '', e.keluar || '', e.saldo]; })) }]);
    };
    draw();
  }
  function formKas(k) {
    k = k || { tanggal: today(), jenis: 'Keluar' };
    var m = modal('<h2>' + (k.id ? 'Ubah mutasi ' + esc(k.nomor) : 'Mutasi kas') + '</h2><p class="muted small">Untuk mutasi di luar pengajuan dan penerimaan: saldo awal rekening, setoran PPh ke kas negara, biaya administrasi bank, bunga, setoran ke universitas, dsb.</p><div class="form">' +
      '<label class="f">Jenis<select id="kJ">' + S.data.opsi.jenisKas.map(function (j) { return opt(j, j, k.jenis); }).join('') + '</select></label><label class="f">Tanggal<input type="date" id="kT" value="' + esc(k.tanggal) + '"></label>' +
      '<label class="f">Jumlah (Rp)<input id="kN" value="' + esc(k.jumlah ? num(k.jumlah, 0) : '') + '" inputmode="numeric"></label><label class="f">Referensi<input id="kR" value="' + esc(k.ref || '') + '"></label>' +
      '<label class="f full">Uraian<input id="kU" value="' + esc(k.uraian || '') + '" placeholder="mis. Setor PPh 21 masa November 2026"></label></div>' +
      '<div class="actions">' + (k.id ? '<button class="btn danger" id="kDel">Hapus</button><span class="spacer"></span>' : '') + '<button class="btn" data-close>Batal</button><button class="btn primary" id="kGo">Simpan</button></div>');
    $('#kGo', m.el).onclick = function () {
      busy(this, api('simpanKas', { kas: { id: k.id, jenis: $('#kJ', m.el).value, tanggal: $('#kT', m.el).value, jumlah: parseRp($('#kN', m.el).value), ref: $('#kR', m.el).value, uraian: $('#kU', m.el).value } }))
        .then(function () { m.close(); toast('Mutasi kas tersimpan.'); return refresh(); }).catch(gagal);
    };
    if ($('#kDel', m.el)) $('#kDel', m.el).onclick = function () {
      var b = this; konfirmasi('Hapus mutasi?', esc(k.uraian) + ' · ' + rp(k.jumlah), 'Hapus', true).then(function (y) { if (y) busy(b, api('hapusKas', { id: k.id })).then(function () { m.close(); toast('Mutasi dihapus.'); return refresh(); }).catch(gagal); });
    };
  }

  // ============================== ANGGARAN ==============================
  ROUTES.anggaran = pgAnggaran;
  function realisasiPos(a) {
    var kode = a.akun_kode, pend = kode.charAt(0) === 'P';
    var real = 0, terikat = 0;
    if (pend) real = sum(penerimaanSah().filter(function (r) { return cocok(r.akun_kode, kode); }), function (r) { return r.jumlah; });
    else {
      real = sum(rincianDibayar().filter(function (r) { return cocok(r.akun_kode, kode); }), function (r) { return r.bruto; });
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
      (bisaAnggaran() ? '<button class="btn primary" id="add">+ Pos anggaran</button>' : '') + '<button class="btn" id="xls">⬇ Excel</button></div></div>' +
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
  function pgLaporan() {
    var f = S.f.lap || (S.f.lap = { tab: 'bulanan', dari: 1, sampai: 12, jenis: '' });
    var tabs = { bulanan: 'Ringkasan bulanan', belanja: 'Belanja per akun', penerimaan: 'Penerimaan per akun', penerima: 'Rekap per penerima (PPh)', kategori: 'Per kategori pengajuan' };
    setApp('<div class="pagehead"><div><h1>Laporan</h1><p>TA ' + S.tahun + ' · belanja dihitung saat dibayar, penerimaan saat diterima</p></div><div class="row">' +
      '<select id="lD" style="width:auto">' + BULAN.map(function (b, i) { return opt(i + 1, 'Dari ' + b, f.dari); }).join('') + '</select><select id="lS" style="width:auto">' + BULAN.map(function (b, i) { return opt(i + 1, 's.d. ' + b, f.sampai); }).join('') + '</select>' +
      '<button class="btn primary" id="xls">⬇ Unduh Excel</button></div></div><div class="tabs" id="tabs">' + Object.keys(tabs).map(function (k) { return '<button data-t="' + k + '"' + (f.tab === k ? ' class="on"' : '') + '>' + tabs[k] + '</button>'; }).join('') + '</div><div id="lapBody"></div>');
    var cur = null;
    var draw = function () {
      var inR = function (s) { var b = bulanDari(s); return b >= f.dari && b <= f.sampai; };
      var paid = rincianDibayar().filter(function (r) { return inR(r.tgl_bayar); });
      var pen = penerimaanSah().filter(function (r) { return inR(r.tanggal); });
      var head, rows, foot;
      if (f.tab === 'bulanan') {
        head = ['Bulan', 'Penerimaan', 'Belanja bruto', 'PPh dipotong', 'Kas keluar (netto)', 'Mutasi kas lain (+/−)', 'Selisih kas'];
        rows = [];
        for (var m = f.dari; m <= f.sampai; m++) {
          var pm = sum(pen.filter(function (r) { return bulanDari(r.tanggal) === m; }), function (r) { return r.jumlah; });
          var bm = paid.filter(function (r) { return bulanDari(r.tgl_bayar) === m; });
          var km = sum(S.data.kas.filter(function (k) { return bulanDari(k.tanggal) === m && k.jenis !== 'Saldo awal'; }), function (k) { return k.jenis === 'Masuk' ? k.jumlah : -k.jumlah; });
          var net = sum(bm, function (r) { return r.netto; });
          rows.push([BULAN[m - 1], pm, sum(bm, function (r) { return r.bruto; }), sum(bm, function (r) { return r.pajak; }), net, km, pm - net + km]);
        }
      } else if (f.tab === 'belanja') {
        head = ['Kode', 'Uraian', 'Kelompok', 'Baris', 'Bruto', 'PPh', 'Netto'];
        var g = groupBy(paid, function (r) { return r.akun_kode; });
        rows = Object.keys(g).sort(function (a, b) { return a.localeCompare(b, 'id', { numeric: true }); }).map(function (k) { var a = S.idx.akun[k] || {}; return [k, a.uraian || '', a.kelompok || '', g[k].length, sum(g[k], function (r) { return r.bruto; }), sum(g[k], function (r) { return r.pajak; }), sum(g[k], function (r) { return r.netto; })]; });
      } else if (f.tab === 'penerimaan') {
        head = ['Kode', 'Uraian', 'Kelompok', 'Prodi', 'Transaksi', 'Jumlah'];
        var g2 = groupBy(pen, function (r) { return r.akun_kode; });
        rows = Object.keys(g2).sort(function (a, b) { return a.localeCompare(b, 'id', { numeric: true }); }).map(function (k) { var a = S.idx.akun[k] || {}; return [k, a.uraian || '', a.kelompok || '', a.prodi || '', g2[k].length, sum(g2[k], function (r) { return r.jumlah; })]; });
      } else if (f.tab === 'penerima') {
        head = ['Nama', 'NPP', 'NPWP', 'Jenis', 'Status', 'Transaksi', 'Bruto', 'PPh dipotong', 'Netto diterima'];
        var g3 = groupBy(paid, function (r) { return r.penerima_id || r.nama; });
        rows = sortBy(Object.keys(g3).map(function (k) { var rs = g3[k], pn = S.idx.pen[rs[0].penerima_id] || {}; return [rs[0].nama, rs[0].npp || pn.npp || '', pn.npwp || '', pn.jenis || 'Non-master', pn.status ? SDOSEN[pn.status] : '', rs.length, sum(rs, function (r) { return r.bruto; }), sum(rs, function (r) { return r.pajak; }), sum(rs, function (r) { return r.netto; })]; }), function (r) { return String(r[0]).toLowerCase(); });
      } else {
        head = ['Kategori', 'Pengajuan', 'Bruto disetujui', 'Dibayar (netto)', 'Menunggu persetujuan (bruto)'];
        var g4 = groupBy(S.data.pengajuan.filter(function (p) { return String(p.tanggal).slice(0, 4) === S.tahun && inR(p.tanggal); }), function (p) { return p.kategori; });
        rows = Object.keys(g4).sort().map(function (k) { var ps = g4[k]; return [k, ps.length, sum(ps.filter(function (p) { return TERIKAT[p.status]; }), function (p) { return p.bruto; }), sum(ps, function (p) { return p.dibayar || 0; }), sum(ps.filter(function (p) { return MENUNGGU[p.status]; }), function (p) { return p.bruto; })]; });
      }
      var isNum = head.map(function (h, i) { return rows.length && rows.every(function (r) { return typeof r[i] === 'number'; }); });
      foot = head.map(function (h, i) { return i === 0 ? 'JUMLAH' : (isNum[i] ? sum(rows, function (r) { return r[i]; }) : ''); });
      cur = { head: head, rows: rows, foot: foot, nama: tabs[f.tab] };
      $('#lapBody').innerHTML = '<div class="card" style="padding:0"><div class="tablewrap" style="border:0"><table class="t"><thead><tr>' + head.map(function (h, i) { return '<th' + (isNum[i] ? ' class="r"' : '') + '>' + esc(h) + '</th>'; }).join('') + '</tr></thead><tbody>' +
        (rows.length ? rows.map(function (r) { return '<tr>' + r.map(function (c, i) { return isNum[i] ? '<td class="r money">' + (/Transaksi|Baris|Pengajuan/.test(head[i]) ? num(c, 0) : rp(c)) + '</td>' : '<td' + (i === 1 ? ' class="small"' : '') + '>' + esc(c) + '</td>'; }).join('') + '</tr>'; }).join('') : '<tr><td colspan="' + head.length + '" class="empty">Tidak ada data pada periode ini.</td></tr>') +
        '</tbody>' + (rows.length > 1 ? '<tfoot><tr>' + foot.map(function (c, i) { return isNum[i] ? '<td class="r money"><b>' + (/Transaksi|Baris|Pengajuan/.test(head[i]) ? num(c, 0) : rp(c)) + '</b></td>' : '<td><b>' + esc(c) + '</b></td>'; }).join('') + '</tr></tfoot>' : '') + '</table></div></div>' +
        (f.tab === 'penerima' ? '<p class="notice">Rekap ini membantu penyusunan bukti potong PPh. Kolom PPh berasal dari persen yang diterapkan pada tiap baris pembayaran.</p>' : '');
    };
    $$('#tabs button').forEach(function (b) { b.onclick = function () { f.tab = b.getAttribute('data-t'); $$('#tabs button').forEach(function (x) { x.classList.toggle('on', x === b); }); draw(); }; });
    $('#lD').onchange = function () { f.dari = Number(this.value); if (f.sampai < f.dari) { f.sampai = f.dari; $('#lS').value = f.dari; } draw(); };
    $('#lS').onchange = function () { f.sampai = Number(this.value); if (f.sampai < f.dari) { f.dari = f.sampai; $('#lD').value = f.sampai; } draw(); };
    $('#xls').onclick = function () {
      var per = BULAN[f.dari - 1] + (f.sampai !== f.dari ? '–' + BULAN[f.sampai - 1] : '') + ' ' + S.tahun;
      unduhExcel('Laporan_' + cur.nama.replace(/[^\w]+/g, '_') + '_' + S.tahun + '.xlsx', [{ name: cur.nama, rows: [[(peng().fakultas || 'Fakultas Teknik') + ' ' + (peng().instansi || '')], [cur.nama + ' · ' + per], []].concat([cur.head]).concat(cur.rows).concat([cur.foot]) }]);
    };
    draw();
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
        return '<tr class="' + (isAdmin() ? 'click' : '') + '" data-id="' + p.id + '"><td><div class="name">' + esc(p.nama) + '</div><div class="tiny">' + esc([p.npp ? 'NPP ' + p.npp : '', p.nidn ? 'NIDN ' + p.nidn : ''].filter(Boolean).join(' · ')) + ' <span class="tag ' + (p.sumber === 'SIMPEG' ? 'g' : '') + '">' + (p.sumber === 'SIMPEG' ? 'SIMPEG' : 'manual') + '</span>' + (p.aktif === false ? ' · <span class="warnline">nonaktif</span>' : '') + '</div></td>' +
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
      '<label class="f">Jabatan<input id="uJ" list="dlJab" value="' + esc(u.jabatan || '') + '" placeholder="Dekan / Wakil Dekan II / Admin Keuangan"></label>' +
      '<label class="f">NPP<input id="uNpp" value="' + esc(u.npp || '') + '"></label><label class="f">Email <span class="hint">untuk notifikasi persetujuan</span><input id="uE" value="' + esc(u.email || '') + '"></label>' +
      (baru ? '<label class="f full">Password awal <span class="hint">kosong = dibuat otomatis</span><input id="uPw"></label>' : '') +
      '<label class="check full"><input type="checkbox" id="uA"' + (u.aktif !== false ? ' checked' : '') + '> Aktif</label></div><datalist id="dlJab"><option value="Dekan"><option value="Wakil Dekan II"><option value="Admin Keuangan"><option value="Tim Audit Keuangan"></datalist>' +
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
      '<fieldset><legend>Rekening sumber pembayaran</legend><div class="form">' + f('bank_sumber', 'Bank') + f('rek_sumber', 'Nomor rekening') + f('an_sumber', 'Atas nama') + '</div></fieldset>' +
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
