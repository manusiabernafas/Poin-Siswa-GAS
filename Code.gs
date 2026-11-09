/**
 * SiPoin — poin pelanggaran & prestasi siswa (tata tertib / BK sekolah).
 * Google Apps Script + Google Sheets. Dibuat oleh Papicode (papicode.id).
 *
 *   <url web app>               halaman wali murid: cek poin anak, tata tertib, statistik sekolah
 *   <url web app>?page=guru     panel guru/petugas (kode + PIN): catat pelanggaran & prestasi
 *   <url web app>?page=admin    panel BK / kesiswaan (password): rekap, pembinaan, surat panggilan, CSV
 */

var SH = { cfg: 'Pengaturan', siswa: 'Siswa', aturan: 'Aturan', catatan: 'Catatan', petugas: 'Petugas' };
var KOL_SISWA = ['NIS', 'Nama', 'Kelas', 'Tanggal Lahir', 'WA Orang Tua', 'Status'];
var KOL_ATURAN = ['Kode', 'Jenis', 'Nama', 'Kategori', 'Poin', 'Aktif'];
var KOL_CATATAN = ['ID', 'Waktu', 'NIS', 'Kode', 'Jenis', 'Poin', 'Keterangan', 'Petugas', 'Status', 'Tindak Lanjut'];
var KOL_PETUGAS = ['Kode', 'Nama', 'Jabatan', 'PIN Hash', 'Wali Kelas', 'Aktif'];
var JENIS = ['Pelanggaran', 'Prestasi'];
var KATEGORI = ['Kedisiplinan', 'Kerapian', 'Perilaku', 'Akademik', 'Ibadah', 'Kebersihan', 'Organisasi', 'Lainnya'];
var TZ = 'Asia/Jakarta';
var HURUF = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';

function doGet(e) {
  var p = (e && e.parameter) || {};
  var page = p.page === 'admin' ? 'Admin' : p.page === 'guru' ? 'Guru' : 'Index';
  var t = HtmlService.createTemplateFromFile(page);
  t.urlApp = ScriptApp.getService().getUrl();
  t.nisAwal = String(p.nis || '').replace(/[^0-9A-Za-z.\-]/g, '').slice(0, 20);
  var cfg = bacaPengaturan_();
  return t.evaluate()
    .setTitle((page === 'Admin' ? 'Kesiswaan · ' : page === 'Guru' ? 'Panel Guru · ' : 'Cek Poin · ') + (cfg.nama_sekolah || 'SiPoin'))
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(nama) { return HtmlService.createHtmlOutputFromFile(nama).getContent(); }

// ========================= Setup =========================

function setup() {
  var ss = SpreadsheetApp.getActive();
  var cfg = ss.getSheetByName(SH.cfg) || ss.insertSheet(SH.cfg);
  if (cfg.getLastRow() === 0) {
    var isi = [
      ['Kunci', 'Nilai', 'Keterangan'],
      ['nama_sekolah', 'SMA Negeri 2 Harapan', 'Nama sekolah'],
      ['alamat', 'Jl. Pendidikan No. 45, Yogyakarta', 'Alamat sekolah'],
      ['tahun_ajaran', '2026/2027', 'Tahun ajaran berjalan'],
      ['semester', 'Ganjil', 'Ganjil / Genap'],
      ['kepala_sekolah', 'Dra. Hj. Siti Maryam, M.Pd.', 'Nama kepala sekolah (surat panggilan)'],
      ['guru_bk', 'Agus Riyanto, S.Pd.', 'Koordinator BK (surat panggilan)'],
      ['wa_sekolah', '6281234567890', 'Nomor WA sekolah (format 62...)'],
      ['batas_1', '25', 'Poin minimal untuk tingkat 1'],
      ['batas_2', '50', 'Poin minimal untuk tingkat 2'],
      ['batas_3', '75', 'Poin minimal untuk tingkat 3'],
      ['batas_4', '100', 'Poin minimal untuk tingkat 4'],
      ['sanksi_1', 'Pembinaan wali kelas & teguran lisan', 'Tindakan di tingkat 1'],
      ['sanksi_2', 'Panggilan orang tua ke sekolah (tahap I)', 'Tindakan di tingkat 2'],
      ['sanksi_3', 'Panggilan orang tua tahap II + surat pernyataan', 'Tindakan di tingkat 3'],
      ['sanksi_4', 'Sidang kasus bersama kepala sekolah', 'Tindakan di tingkat 4'],
      ['password_admin', 'admin123', 'WAJIB DIGANTI. Untuk ?page=admin'],
    ];
    cfg.getRange(1, 1, isi.length, 3).setNumberFormat('@').setValues(isi);
    cfg.getRange('A1:C1').setFontWeight('bold').setBackground('#7b2230').setFontColor('#f6f1e4');
    cfg.setFrozenRows(1);
  }
  [[SH.siswa, KOL_SISWA], [SH.aturan, KOL_ATURAN], [SH.catatan, KOL_CATATAN], [SH.petugas, KOL_PETUGAS]].forEach(function (h) {
    var sh = ss.getSheetByName(h[0]) || ss.insertSheet(h[0]);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, h[1].length).setValues([h[1]]).setFontWeight('bold').setBackground('#7b2230').setFontColor('#f6f1e4');
      sh.setFrozenRows(1);
    }
  });
  ss.getSheetByName(SH.siswa).getRange('A:F').setNumberFormat('@');
  ss.getSheetByName(SH.aturan).getRange('A:D').setNumberFormat('@');
  ss.getSheetByName(SH.aturan).getRange('F:F').setNumberFormat('@');
  ss.getSheetByName(SH.catatan).getRange('A:E').setNumberFormat('@');
  ss.getSheetByName(SH.catatan).getRange('G:J').setNumberFormat('@');
  ss.getSheetByName(SH.petugas).getRange('A:F').setNumberFormat('@');
  rahasia_();
  return 'Setup selesai. Isi Pengaturan, Siswa, Aturan, dan Petugas, lalu Deploy sebagai Web app.';
}

// ========================= Baca data =========================

function bacaPengaturan_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.cfg), cfg = {};
  if (!sh || sh.getLastRow() < 2) return cfg;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) { if (r[0]) cfg[String(r[0]).trim()] = teks_(r[1]); });
  return cfg;
}

function teks_(v) {
  if (v instanceof Date) return v.getFullYear() < 1901 ? Utilities.formatDate(v, TZ, 'HH:mm') : Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  return String(v == null ? '' : v).trim();
}

function baca_(nama, kol) {
  var sh = SpreadsheetApp.getActive().getSheetByName(nama);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, kol.length).getValues();
}

function bacaSiswa_() {
  return baca_(SH.siswa, KOL_SISWA).map(function (r, i) {
    return { baris: i + 2, nis: teks_(r[0]), nama: teks_(r[1]), kelas: teks_(r[2]).toUpperCase(), lahir: teks_(r[3]), wa: teks_(r[4]).replace(/\D/g, ''), status: teks_(r[5]) || 'Aktif' };
  }).filter(function (s) { return s.nis && s.nama; });
}

function bacaAturan_(semua) {
  return baca_(SH.aturan, KOL_ATURAN).map(function (r, i) {
    return { baris: i + 2, kode: teks_(r[0]).toUpperCase(), jenis: JENIS.indexOf(teks_(r[1])) >= 0 ? teks_(r[1]) : 'Pelanggaran', nama: teks_(r[2]),
      kategori: KATEGORI.indexOf(teks_(r[3])) >= 0 ? teks_(r[3]) : 'Lainnya', poin: Math.abs(Math.round(Number(r[4]) || 0)), aktif: String(r[5]).toUpperCase() !== 'TIDAK' };
  }).filter(function (a) { return a.kode && a.nama && a.poin > 0 && (semua || a.aktif); });
}

function bacaCatatan_() {
  return baca_(SH.catatan, KOL_CATATAN).map(function (r, i) {
    return { baris: i + 2, id: teks_(r[0]), waktu: teks_(r[1]), nis: teks_(r[2]), kode: teks_(r[3]).toUpperCase(), jenis: teks_(r[4]), poin: Math.round(Number(r[5]) || 0),
      keterangan: teks_(r[6]), petugas: teks_(r[7]), status: teks_(r[8]) || 'Aktif', tindak: teks_(r[9]) };
  }).filter(function (c) { return c.id && c.nis; });
}

function bacaPetugas_() {
  return baca_(SH.petugas, KOL_PETUGAS).map(function (r, i) {
    return { baris: i + 2, kode: teks_(r[0]).toUpperCase(), nama: teks_(r[1]), jabatan: teks_(r[2]) || 'Guru', pin: teks_(r[3]), wali: teks_(r[4]).toUpperCase(), aktif: String(r[5]).toUpperCase() !== 'TIDAK' };
  }).filter(function (p) { return p.kode && p.nama; });
}

function hariIni_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function kini_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'); }
function tambahHari_(tgl, n) { return Utilities.formatDate(new Date(new Date(tgl + 'T12:00:00+07:00').getTime() + n * 86400000), TZ, 'yyyy-MM-dd'); }
function bersih_(v, maks) { return String(v == null ? '' : v).replace(/[\u0000-\u001f<>]/g, ' ').replace(/[ \t]+/g, ' ').trim().slice(0, maks); }
function acakKode_(n) { var s = ''; for (var i = 0; i < n; i++) s += HURUF.charAt(Math.floor(Math.random() * HURUF.length)); return s; }
function hp_(v) { var d = String(v || '').replace(/\D/g, ''); return d.indexOf('0') === 0 ? '62' + d.slice(1) : d; }

/** Poin siswa: pelanggaran menambah, prestasi mengurangi (minimal 0). Catatan arsip tidak dihitung. */
function hitungPoin_(nis, catatan) {
  var p = 0, q = 0, n = 0;
  catatan.forEach(function (c) {
    if (c.nis !== nis || c.status !== 'Aktif') return;
    n++;
    if (c.jenis === 'Prestasi') q += c.poin; else p += c.poin;
  });
  return { pelanggaran: p, prestasi: q, total: Math.max(0, p - q), jumlah: n };
}

/** Tingkat pembinaan berdasarkan batas poin di Pengaturan. */
function tingkat_(cfg, total) {
  var b = [1, 2, 3, 4].map(function (i) { return Math.max(1, Number(cfg['batas_' + i]) || i * 25); });
  for (var i = 4; i >= 1; i--) {
    if (total >= b[i - 1]) return { level: i, batas: b[i - 1], sanksi: cfg['sanksi_' + i] || 'Pembinaan', berikut: i < 4 ? b[i] : null };
  }
  return { level: 0, batas: 0, sanksi: 'Belum ada tindakan khusus. Pertahankan!', berikut: b[0] };
}

function labelTingkat_(level) {
  return ['Aman', 'Tingkat 1 · Pembinaan', 'Tingkat 2 · Panggilan I', 'Tingkat 3 · Panggilan II', 'Tingkat 4 · Sidang kasus'][level] || 'Aman';
}

// ========================= Halaman wali murid =========================

/** Data publik: identitas sekolah, daftar tata tertib, dan statistik yang tidak menyebut nama siswa. */
function getPublik() {
  var cfg = bacaPengaturan_(), siswa = bacaSiswa_().filter(function (s) { return s.status === 'Aktif'; }), catatan = bacaCatatan_();
  var bulan = hariIni_().slice(0, 7), aktif = catatan.filter(function (c) { return c.status === 'Aktif'; });
  var kena = {};
  aktif.forEach(function (c) { if (c.jenis !== 'Prestasi') kena[c.nis] = 1; });
  var bersih = siswa.filter(function (s) { return !kena[s.nis]; }).length;
  var aturan = bacaAturan_();
  return {
    sekolah: cfg.nama_sekolah || 'SiPoin', alamat: cfg.alamat || '', tahun: cfg.tahun_ajaran || '', semester: cfg.semester || '',
    wa: String(cfg.wa_sekolah || '').replace(/\D/g, ''), kategori: KATEGORI,
    batas: [1, 2, 3, 4].map(function (i) { return { level: i, nama: labelTingkat_(i), batas: Math.max(1, Number(cfg['batas_' + i]) || i * 25), sanksi: cfg['sanksi_' + i] || '' }; }),
    aturan: aturan.map(function (a) { return { kode: a.kode, jenis: a.jenis, nama: a.nama, kategori: a.kategori, poin: a.poin }; }),
    angka: {
      siswa: siswa.length, kelas: siswa.map(function (s) { return s.kelas; }).filter(function (k, i, a) { return k && a.indexOf(k) === i; }).length,
      bersih: siswa.length ? Math.round(bersih / siswa.length * 100) : 100,
      pelanggaranBulan: aktif.filter(function (c) { return c.jenis !== 'Prestasi' && c.waktu.slice(0, 7) === bulan; }).length,
      prestasiBulan: aktif.filter(function (c) { return c.jenis === 'Prestasi' && c.waktu.slice(0, 7) === bulan; }).length,
    },
  };
}

/**
 * Cek poin oleh wali murid: NIS + tanggal lahir siswa.
 * Hanya mengirim data anak yang cocok; nomor WA dan data siswa lain tidak ikut.
 */
function cekPoin(nis, lahir) {
  nis = String(nis || '').trim();
  lahir = String(lahir || '').trim();
  var cache = CacheService.getScriptCache(), kc = 'cek_' + nis.slice(0, 20), n = Number(cache.get(kc) || 0);
  if (n >= 6) throw new Error('Terlalu banyak percobaan. Coba lagi 15 menit lagi.');
  var s = bacaSiswa_().filter(function (x) { return x.nis === nis; })[0];
  if (!s || !/^\d{4}-\d{2}-\d{2}$/.test(lahir) || s.lahir !== lahir) { cache.put(kc, String(n + 1), 900); throw new Error('NIS atau tanggal lahir tidak cocok dengan data sekolah.'); }
  cache.remove(kc);
  var cfg = bacaPengaturan_(), catatan = bacaCatatan_(), aturan = {}, petugas = {};
  bacaAturan_(true).forEach(function (a) { aturan[a.kode] = a; });
  bacaPetugas_().forEach(function (p) { petugas[p.kode] = p.nama; });
  var poin = hitungPoin_(s.nis, catatan), tk = tingkat_(cfg, poin.total);
  return {
    nis: s.nis, nama: s.nama, kelas: s.kelas, status: s.status, tahun: cfg.tahun_ajaran || '', semester: cfg.semester || '',
    poin: poin, tingkat: tk.level, labelTingkat: labelTingkat_(tk.level), sanksi: tk.sanksi, berikut: tk.berikut,
    riwayat: catatan.filter(function (c) { return c.nis === s.nis && c.status !== 'Dibatalkan'; }).sort(function (a, b) { return a.waktu < b.waktu ? 1 : -1; }).slice(0, 60).map(function (c) {
      return { waktu: c.waktu, jenis: c.jenis, poin: c.poin, nama: (aturan[c.kode] || {}).nama || c.kode, kategori: (aturan[c.kode] || {}).kategori || '-',
        keterangan: c.keterangan, petugas: petugas[c.petugas] || c.petugas, arsip: c.status === 'Arsip', tindak: c.tindak };
    }),
  };
}

// ========================= Token =========================

function rahasia_() {
  var props = PropertiesService.getScriptProperties(), r = props.getProperty('RAHASIA');
  if (!r) { r = Utilities.getUuid() + Utilities.getUuid(); props.setProperty('RAHASIA', r); }
  return r;
}
function tanda_(isi, extra) { return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(isi + '|' + extra, rahasia_())); }
function hashPin_(kode, pin) { return tanda_('pin.' + kode, String(pin)); }

function masukAdmin(password) {
  var cache = CacheService.getScriptCache(), gagal = Number(cache.get('gagal_admin') || 0);
  if (gagal >= 8) throw new Error('Terlalu banyak percobaan. Tunggu 15 menit.');
  if (String(password || '') !== String(bacaPengaturan_().password_admin || '')) { cache.put('gagal_admin', String(gagal + 1), 900); throw new Error('Password salah.'); }
  cache.remove('gagal_admin');
  var isi = 'admin.' + (Date.now() + 12 * 3600000);
  return isi + '.' + tanda_(isi, bacaPengaturan_().password_admin);
}

/** Password ikut ditandatangani: mengganti password di sheet langsung membatalkan sesi lama. */
function cekAdmin_(token) {
  var b = String(token || '').split('.');
  if (b.length !== 3 || b[0] !== 'admin' || tanda_(b[0] + '.' + b[1], bacaPengaturan_().password_admin) !== b[2]) throw new Error('Sesi tidak valid. Silakan masuk lagi.');
  if (Number(b[1]) < Date.now()) throw new Error('Sesi berakhir. Silakan masuk lagi.');
}

function masukPetugas(kode, pin) {
  kode = String(kode || '').trim().toUpperCase();
  var cache = CacheService.getScriptCache(), kc = 'gagal_' + kode.slice(0, 20), gagal = Number(cache.get(kc) || 0);
  if (gagal >= 6) throw new Error('Terlalu banyak percobaan. Tunggu 15 menit.');
  var p = bacaPetugas_().filter(function (x) { return x.kode === kode; })[0];
  if (!p || !p.pin || hashPin_(p.kode, pin) !== p.pin) { cache.put(kc, String(gagal + 1), 900); throw new Error('Kode guru atau PIN salah.'); }
  if (!p.aktif) throw new Error('Akun ini sedang dinonaktifkan. Hubungi bagian kesiswaan.');
  cache.remove(kc);
  var isi = 'guru.' + p.kode + '.' + (Date.now() + 12 * 3600000);
  return isi + '.' + tanda_(isi, p.pin);
}

/** PIN ikut ditandatangani: ganti atau reset PIN membatalkan sesi lama. */
function cekPetugas_(token) {
  var b = String(token || '').split('.');
  var p = b.length === 4 && b[0] === 'guru' ? bacaPetugas_().filter(function (x) { return x.kode === b[1]; })[0] : null;
  if (!p || tanda_(b[0] + '.' + b[1] + '.' + b[2], p.pin) !== b[3]) throw new Error('Sesi tidak valid. Silakan masuk lagi.');
  if (Number(b[2]) < Date.now()) throw new Error('Sesi berakhir. Silakan masuk lagi.');
  if (!p.aktif) throw new Error('Akun ini sedang dinonaktifkan. Hubungi bagian kesiswaan.');
  return p;
}

// ========================= Panel guru =========================

function getPanelGuru(token) {
  var g = cekPetugas_(token), cfg = bacaPengaturan_(), catatan = bacaCatatan_(), siswa = bacaSiswa_().filter(function (s) { return s.status === 'Aktif'; });
  var hari = hariIni_(), milik = catatan.filter(function (c) { return c.petugas === g.kode; });
  var walianya = g.wali ? siswa.filter(function (s) { return s.kelas === g.wali; }) : [];
  return {
    sekolah: cfg.nama_sekolah || 'SiPoin', tahun: cfg.tahun_ajaran || '', semester: cfg.semester || '', hariIni: hari,
    guru: { kode: g.kode, nama: g.nama, jabatan: g.jabatan, wali: g.wali },
    aturan: bacaAturan_().map(function (a) { return { kode: a.kode, jenis: a.jenis, nama: a.nama, kategori: a.kategori, poin: a.poin }; }),
    kelas: siswa.map(function (s) { return s.kelas; }).filter(function (k, i, a) { return k && a.indexOf(k) === i; }).sort(),
    angka: { hariIni: milik.filter(function (c) { return c.status === 'Aktif' && c.waktu.slice(0, 10) === hari; }).length, total: milik.filter(function (c) { return c.status === 'Aktif'; }).length,
      siswa: siswa.length, wali: walianya.length },
    terakhir: milik.sort(function (a, b) { return a.waktu < b.waktu ? 1 : -1; }).slice(0, 25).map(function (c) {
      var s = siswa.filter(function (x) { return x.nis === c.nis; })[0];
      return { id: c.id, waktu: c.waktu, nis: c.nis, nama: s ? s.nama : c.nis, kelas: s ? s.kelas : '-', jenis: c.jenis, poin: c.poin, keterangan: c.keterangan, status: c.status,
        bisaBatal: c.status === 'Aktif' && umurJam_(c.waktu) < 24 };
    }),
    // Anak wali kelas yang poinnya sudah masuk tingkat pembinaan
    binaan: walianya.map(function (s) { var p = hitungPoin_(s.nis, catatan); return { nis: s.nis, nama: s.nama, kelas: s.kelas, poin: p.total, tingkat: tingkat_(cfg, p.total).level }; })
      .filter(function (s) { return s.tingkat > 0; }).sort(function (a, b) { return b.poin - a.poin; }).slice(0, 12),
  };
}

function umurJam_(waktu) {
  var t = Date.parse(String(waktu).replace(' ', 'T') + ':00+07:00');
  return isNaN(t) ? 999 : (Date.now() - t) / 3600000;
}

/** Cari siswa untuk staf: hanya nama, kelas, poin, dan tingkat (tanpa nomor WA orang tua). */
function cariSiswa(token, q) {
  cekPetugas_(token);
  q = String(q || '').toLowerCase().trim();
  if (q.length < 2) return [];
  var cfg = bacaPengaturan_(), catatan = bacaCatatan_();
  return bacaSiswa_().filter(function (s) {
    return s.status === 'Aktif' && (s.nis.toLowerCase().indexOf(q) >= 0 || s.nama.toLowerCase().indexOf(q) >= 0 || s.kelas.toLowerCase() === q);
  }).slice(0, 25).map(function (s) {
    var p = hitungPoin_(s.nis, catatan);
    return { nis: s.nis, nama: s.nama, kelas: s.kelas, poin: p.total, prestasi: p.prestasi, tingkat: tingkat_(cfg, p.total).level };
  }).sort(function (a, b) { return b.poin - a.poin; });
}

/** Catat pelanggaran atau prestasi. Poin selalu diambil dari sheet Aturan, bukan dari browser. */
function catat(token, nis, kode, keterangan) {
  var g = cekPetugas_(token);
  var s = bacaSiswa_().filter(function (x) { return x.nis === String(nis || '').trim(); })[0];
  if (!s) throw new Error('Siswa tidak ditemukan.');
  if (s.status !== 'Aktif') throw new Error(s.nama + ' berstatus ' + s.status + ', tidak bisa dicatat.');
  var a = bacaAturan_().filter(function (x) { return x.kode === String(kode || '').toUpperCase(); })[0];
  if (!a) throw new Error('Jenis pelanggaran/prestasi tidak ditemukan atau sudah tidak aktif.');
  var ket = bersih_(keterangan, 200);
  var cache = CacheService.getScriptCache(), kc = 'catat_' + g.kode, n = Number(cache.get(kc) || 0);
  if (n >= 40) throw new Error('Terlalu banyak pencatatan dalam 1 jam. Istirahat sebentar ya.');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var catatan = bacaCatatan_();
    // Cegah dobel: aturan sama untuk siswa sama oleh guru sama dalam 10 menit terakhir
    var dobel = catatan.filter(function (c) { return c.nis === s.nis && c.kode === a.kode && c.petugas === g.kode && c.status === 'Aktif' && umurJam_(c.waktu) < 0.17; })[0];
    if (dobel) throw new Error('Catatan yang sama baru saja dibuat (' + dobel.id + '). Cek dulu daftar catatan terakhir.');
    var ada = {}, id;
    catatan.forEach(function (c) { ada[c.id] = 1; });
    do { id = 'CT-' + acakKode_(5); } while (ada[id]);
    var sh = SpreadsheetApp.getActive().getSheetByName(SH.catatan);
    sh.getRange(sh.getLastRow() + 1, 1, 1, KOL_CATATAN.length).setNumberFormat('@')
      .setValues([[id, kini_(), s.nis, a.kode, a.jenis, String(a.poin), ket, g.kode, 'Aktif', '']]);
    SpreadsheetApp.flush();
    cache.put(kc, String(n + 1), 3600);
    var poin = hitungPoin_(s.nis, bacaCatatan_()), cfg = bacaPengaturan_(), tk = tingkat_(cfg, poin.total);
    return { id: id, nis: s.nis, nama: s.nama, kelas: s.kelas, jenis: a.jenis, aturan: a.nama, poin: a.poin, total: poin.total,
      tingkat: tk.level, labelTingkat: labelTingkat_(tk.level), sanksi: tk.level ? tk.sanksi : '' };
  } finally {
    lock.releaseLock();
  }
}

/** Guru hanya boleh membatalkan catatannya sendiri, maksimal 24 jam setelah dibuat (salah input). */
function batalCatatan(token, id) {
  var g = cekPetugas_(token);
  var c = bacaCatatan_().filter(function (x) { return x.id === String(id || '').toUpperCase(); })[0];
  if (!c) throw new Error('Catatan tidak ditemukan.');
  if (c.petugas !== g.kode) throw new Error('Catatan ini dibuat guru lain. Minta bantuan bagian kesiswaan.');
  if (c.status !== 'Aktif') throw new Error('Catatan ini sudah ' + c.status.toLowerCase() + '.');
  if (umurJam_(c.waktu) >= 24) throw new Error('Catatan lebih dari 24 jam hanya bisa dibatalkan bagian kesiswaan.');
  SpreadsheetApp.getActive().getSheetByName(SH.catatan).getRange(c.baris, 9).setValue('Dibatalkan');
  SpreadsheetApp.flush();
  return { id: c.id, status: 'Dibatalkan' };
}

function gantiPin(token, lama, baru) {
  var g = cekPetugas_(token);
  if (hashPin_(g.kode, lama) !== g.pin) throw new Error('PIN lama salah.');
  baru = String(baru || '');
  if (!/^\d{6}$/.test(baru) || /^(\d)\1{5}$/.test(baru) || baru === '123456' || baru === '654321') throw new Error('PIN baru harus 6 angka dan tidak mudah ditebak.');
  SpreadsheetApp.getActive().getSheetByName(SH.petugas).getRange(g.baris, 4).setValue(hashPin_(g.kode, baru));
  SpreadsheetApp.flush();
  return masukPetugas(g.kode, baru);
}

// ========================= Panel kesiswaan / BK =========================

function getAdmin(token) {
  cekAdmin_(token);
  var cfg = bacaPengaturan_(), siswa = bacaSiswa_(), catatan = bacaCatatan_(), aturan = {}, petugas = {};
  bacaAturan_(true).forEach(function (a) { aturan[a.kode] = a; });
  bacaPetugas_().forEach(function (p) { petugas[p.kode] = p.nama; });
  var aktif = siswa.filter(function (s) { return s.status === 'Aktif'; }), hari = hariIni_(), bulan = hari.slice(0, 7);
  var skor = aktif.map(function (s) {
    var p = hitungPoin_(s.nis, catatan), tk = tingkat_(cfg, p.total);
    return { nis: s.nis, nama: s.nama, kelas: s.kelas, wa: s.wa, poin: p.total, pelanggaran: p.pelanggaran, prestasi: p.prestasi, tingkat: tk.level, sanksi: tk.sanksi, jumlah: p.jumlah };
  });
  var perKelas = {};
  skor.forEach(function (s) {
    var k = perKelas[s.kelas] || (perKelas[s.kelas] = { kelas: s.kelas, siswa: 0, poin: 0, prestasi: 0, binaan: 0 });
    k.siswa++; k.poin += s.poin; k.prestasi += s.prestasi; if (s.tingkat > 0) k.binaan++;
  });
  var perHari = [], t = tambahHari_(hari, -29);
  while (t <= hari) {
    var tt = t;
    perHari.push({ tanggal: t, pelanggaran: catatan.filter(function (c) { return c.status === 'Aktif' && c.jenis !== 'Prestasi' && c.waktu.slice(0, 10) === tt; }).length,
      prestasi: catatan.filter(function (c) { return c.status === 'Aktif' && c.jenis === 'Prestasi' && c.waktu.slice(0, 10) === tt; }).length });
    t = tambahHari_(t, 1);
  }
  var seringKode = {};
  catatan.forEach(function (c) { if (c.status === 'Aktif' && c.jenis !== 'Prestasi') seringKode[c.kode] = (seringKode[c.kode] || 0) + 1; });
  return {
    sekolah: cfg.nama_sekolah || 'SiPoin', tahun: cfg.tahun_ajaran || '', semester: cfg.semester || '', hariIni: hari,
    angka: {
      siswa: aktif.length, kelas: Object.keys(perKelas).length,
      binaan: skor.filter(function (s) { return s.tingkat > 0; }).length,
      pelanggaranBulan: catatan.filter(function (c) { return c.status === 'Aktif' && c.jenis !== 'Prestasi' && c.waktu.slice(0, 7) === bulan; }).length,
      prestasiBulan: catatan.filter(function (c) { return c.status === 'Aktif' && c.jenis === 'Prestasi' && c.waktu.slice(0, 7) === bulan; }).length,
      hariIni: catatan.filter(function (c) { return c.status === 'Aktif' && c.waktu.slice(0, 10) === hari; }).length,
      belumDitindak: skor.filter(function (s) { return s.tingkat > 0; }).length - catatanDitindak_(catatan, cfg, skor),
    },
    perHari: perHari,
    perKelas: Object.keys(perKelas).map(function (k) { return perKelas[k]; }).sort(function (a, b) { return b.binaan - a.binaan || b.poin - a.poin; }),
    binaan: skor.filter(function (s) { return s.tingkat > 0; }).sort(function (a, b) { return b.poin - a.poin; }).slice(0, 40),
    prestasi: skor.filter(function (s) { return s.prestasi > 0; }).sort(function (a, b) { return b.prestasi - a.prestasi; }).slice(0, 10),
    sering: Object.keys(seringKode).map(function (k) { return { kode: k, nama: (aturan[k] || {}).nama || k, kategori: (aturan[k] || {}).kategori || '-', poin: (aturan[k] || {}).poin || 0, jumlah: seringKode[k] }; })
      .sort(function (a, b) { return b.jumlah - a.jumlah; }).slice(0, 8),
    terakhir: catatan.filter(function (c) { return c.status !== 'Arsip'; }).sort(function (a, b) { return a.waktu < b.waktu ? 1 : -1; }).slice(0, 60).map(function (c) {
      var s = siswa.filter(function (x) { return x.nis === c.nis; })[0];
      return { id: c.id, waktu: c.waktu, nis: c.nis, nama: s ? s.nama : c.nis, kelas: s ? s.kelas : '-', jenis: c.jenis, poin: c.poin,
        aturan: (aturan[c.kode] || {}).nama || c.kode, keterangan: c.keterangan, petugas: petugas[c.petugas] || c.petugas, status: c.status, tindak: c.tindak };
    }),
    aturan: bacaAturan_(true).map(function (a) { return { kode: a.kode, jenis: a.jenis, nama: a.nama, kategori: a.kategori, poin: a.poin, aktif: a.aktif, dipakai: seringKode[a.kode] || 0 }; }),
    petugas: bacaPetugas_().map(function (p) { return { kode: p.kode, nama: p.nama, jabatan: p.jabatan, wali: p.wali, aktif: p.aktif,
      catatan: catatan.filter(function (c) { return c.petugas === p.kode && c.status === 'Aktif'; }).length }; }),
    kategori: KATEGORI, jenis: JENIS,
  };
}

function catatanDitindak_(catatan, cfg, skor) {
  var sudah = {};
  catatan.forEach(function (c) { if (c.tindak) sudah[c.nis] = 1; });
  return skor.filter(function (s) { return s.tingkat > 0 && sudah[s.nis]; }).length;
}

/** Detail satu siswa untuk kesiswaan: lengkap termasuk WA orang tua dan riwayat. */
function getSiswa(token, nis) {
  cekAdmin_(token);
  var s = bacaSiswa_().filter(function (x) { return x.nis === String(nis || '').trim(); })[0];
  if (!s) throw new Error('Siswa tidak ditemukan.');
  var cfg = bacaPengaturan_(), catatan = bacaCatatan_(), aturan = {}, petugas = {};
  bacaAturan_(true).forEach(function (a) { aturan[a.kode] = a; });
  bacaPetugas_().forEach(function (p) { petugas[p.kode] = p.nama; });
  var poin = hitungPoin_(s.nis, catatan), tk = tingkat_(cfg, poin.total);
  return {
    nis: s.nis, nama: s.nama, kelas: s.kelas, lahir: s.lahir, wa: s.wa, status: s.status,
    poin: poin, tingkat: tk.level, labelTingkat: labelTingkat_(tk.level), sanksi: tk.sanksi,
    sekolah: cfg.nama_sekolah || '', alamat: cfg.alamat || '', kepala: cfg.kepala_sekolah || '', bk: cfg.guru_bk || '', tahun: cfg.tahun_ajaran || '', semester: cfg.semester || '',
    riwayat: catatan.filter(function (c) { return c.nis === s.nis; }).sort(function (a, b) { return a.waktu < b.waktu ? 1 : -1; }).map(function (c) {
      return { id: c.id, waktu: c.waktu, jenis: c.jenis, poin: c.poin, aturan: (aturan[c.kode] || {}).nama || c.kode, kategori: (aturan[c.kode] || {}).kategori || '-',
        keterangan: c.keterangan, petugas: petugas[c.petugas] || c.petugas, status: c.status, tindak: c.tindak };
    }),
  };
}

/** aksi: batal (anulir catatan) | tindak (isi tindak lanjut pembinaan) */
function setCatatan(token, id, aksi, teks) {
  cekAdmin_(token);
  var c = bacaCatatan_().filter(function (x) { return x.id === String(id || '').toUpperCase(); })[0];
  if (!c) throw new Error('Catatan tidak ditemukan.');
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.catatan);
  if (aksi === 'batal') {
    if (c.status !== 'Aktif') throw new Error('Catatan ini sudah ' + c.status.toLowerCase() + '.');
    sh.getRange(c.baris, 9).setValue('Dibatalkan');
  } else if (aksi === 'tindak') {
    var t = bersih_(teks, 200);
    if (t.length < 3) throw new Error('Tulis tindak lanjut pembinaannya.');
    sh.getRange(c.baris, 10).setValue(hariIni_() + ' · ' + t);
  } else throw new Error('Aksi tidak valid.');
  SpreadsheetApp.flush();
  var b = bacaCatatan_().filter(function (x) { return x.id === c.id; })[0];
  return { id: c.id, status: b.status, tindak: b.tindak };
}

function simpanSiswa(token, data) {
  cekAdmin_(token);
  data = data || {};
  var nis = bersih_(data.nis, 20), nama = bersih_(data.nama, 60), kelas = bersih_(data.kelas, 15).toUpperCase(), lahir = String(data.lahir || '').trim(), wa = hp_(data.wa);
  if (!/^[0-9A-Za-z.\-]{3,20}$/.test(nis)) throw new Error('NIS hanya huruf, angka, titik, atau strip (3-20 karakter).');
  if (nama.length < 3) throw new Error('Isi nama siswa.');
  if (!kelas) throw new Error('Isi kelas, misal X-IPA-1.');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(lahir)) throw new Error('Tanggal lahir harus format YYYY-MM-DD.');
  if (wa && !/^62\d{8,13}$/.test(wa)) throw new Error('Nomor WA orang tua tidak valid.');
  var status = ['Aktif', 'Lulus', 'Pindah'].indexOf(data.status) >= 0 ? data.status : 'Aktif';
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.siswa), lama = bacaSiswa_().filter(function (x) { return x.nis === nis; })[0];
  var baris = [nis, nama, kelas, lahir, wa, status];
  if (lama) sh.getRange(lama.baris, 1, 1, KOL_SISWA.length).setNumberFormat('@').setValues([baris]);
  else sh.getRange(sh.getLastRow() + 1, 1, 1, KOL_SISWA.length).setNumberFormat('@').setValues([baris]);
  SpreadsheetApp.flush();
  return { nis: nis, baru: !lama };
}

function simpanAturan(token, data) {
  cekAdmin_(token);
  data = data || {};
  var kode = bersih_(data.kode, 10).toUpperCase(), nama = bersih_(data.nama, 100), poin = Math.round(Number(data.poin));
  var jenis = JENIS.indexOf(data.jenis) >= 0 ? data.jenis : 'Pelanggaran';
  var kategori = KATEGORI.indexOf(data.kategori) >= 0 ? data.kategori : 'Lainnya';
  if (!/^[A-Z0-9\-]{2,10}$/.test(kode)) throw new Error('Kode hanya huruf besar, angka, atau strip (2-10 karakter).');
  if (nama.length < 3) throw new Error('Isi nama pelanggaran/prestasi.');
  if (!(poin >= 1 && poin <= 500)) throw new Error('Poin harus 1 - 500.');
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.aturan), lama = bacaAturan_(true).filter(function (x) { return x.kode === kode; })[0];
  var baris = [kode, jenis, nama, kategori, String(poin), data.aktif === false ? 'TIDAK' : 'YA'];
  if (lama) sh.getRange(lama.baris, 1, 1, KOL_ATURAN.length).setNumberFormat('@').setValues([baris]);
  else sh.getRange(sh.getLastRow() + 1, 1, 1, KOL_ATURAN.length).setNumberFormat('@').setValues([baris]);
  SpreadsheetApp.flush();
  return { kode: kode, baru: !lama };
}

function simpanPetugas(token, data) {
  cekAdmin_(token);
  data = data || {};
  var kode = bersih_(data.kode, 10).toUpperCase(), nama = bersih_(data.nama, 60), jabatan = bersih_(data.jabatan, 30) || 'Guru', wali = bersih_(data.wali, 15).toUpperCase();
  if (!/^[A-Z0-9\-]{2,10}$/.test(kode)) throw new Error('Kode guru hanya huruf besar, angka, atau strip (2-10 karakter).');
  if (nama.length < 3) throw new Error('Isi nama guru.');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = SpreadsheetApp.getActive().getSheetByName(SH.petugas), lama = bacaPetugas_().filter(function (x) { return x.kode === kode; })[0];
    if (lama) {
      sh.getRange(lama.baris, 1, 1, 3).setValues([[kode, nama, jabatan]]);
      sh.getRange(lama.baris, 5, 1, 2).setValues([[wali, data.aktif === false ? 'TIDAK' : 'YA']]);
      SpreadsheetApp.flush();
      return { kode: kode, baru: false };
    }
    var pin = pinAcak_();
    sh.getRange(sh.getLastRow() + 1, 1, 1, KOL_PETUGAS.length).setNumberFormat('@').setValues([[kode, nama, jabatan, hashPin_(kode, pin), wali, 'YA']]);
    SpreadsheetApp.flush();
    return { kode: kode, baru: true, pin: pin };
  } finally {
    lock.releaseLock();
  }
}

function pinAcak_() {
  var pin;
  do { pin = String(100000 + Math.floor(Math.random() * 900000)); } while (/^(\d)\1{5}$/.test(pin) || pin === '123456' || pin === '654321');
  return pin;
}

function resetPin(token, kode) {
  cekAdmin_(token);
  var p = bacaPetugas_().filter(function (x) { return x.kode === String(kode || '').toUpperCase(); })[0];
  if (!p) throw new Error('Guru tidak ditemukan.');
  var pin = pinAcak_();
  SpreadsheetApp.getActive().getSheetByName(SH.petugas).getRange(p.baris, 4).setValue(hashPin_(p.kode, pin));
  SpreadsheetApp.flush();
  return { kode: p.kode, nama: p.nama, pin: pin };
}

/** Data surat panggilan orang tua (dicetak dari browser). */
function suratPanggilan(token, nis, tanggal, jam) {
  cekAdmin_(token);
  var d = getSiswa(token, nis);
  if (d.tingkat < 1) throw new Error('Poin ' + d.nama + ' belum mencapai tingkat pembinaan.');
  if (!d.wa) d.wa = '';
  var tgl = /^\d{4}-\d{2}-\d{2}$/.test(String(tanggal || '')) ? tanggal : tambahHari_(hariIni_(), 2);
  if (tgl < hariIni_()) throw new Error('Tanggal menghadap tidak boleh di masa lalu.');
  d.menghadap = tgl;
  d.jam = /^\d{2}:\d{2}$/.test(String(jam || '')) ? jam : '09:00';
  d.nomorSurat = '421.3/' + (Math.floor(Math.random() * 900) + 100) + '/BK/' + new Date().getFullYear();
  d.pelanggaranUtama = d.riwayat.filter(function (c) { return c.status === 'Aktif' && c.jenis !== 'Prestasi'; }).slice(0, 8);
  return d;
}

function eksporCatatan(token) {
  cekAdmin_(token);
  var sel = function (v) { var s = String(v == null ? '' : v); if (/^[=+\-@\t\r]/.test(s)) s = "'" + s; return '"' + s.replace(/"/g, '""') + '"'; };
  var siswa = {}, aturan = {}, petugas = {};
  bacaSiswa_().forEach(function (s) { siswa[s.nis] = s; });
  bacaAturan_(true).forEach(function (a) { aturan[a.kode] = a; });
  bacaPetugas_().forEach(function (p) { petugas[p.kode] = p.nama; });
  var out = [['ID', 'Waktu', 'NIS', 'Nama', 'Kelas', 'Jenis', 'Kategori', 'Aturan', 'Poin', 'Keterangan', 'Petugas', 'Status', 'Tindak Lanjut'].map(sel).join(';')];
  bacaCatatan_().forEach(function (c) {
    var s = siswa[c.nis] || {}, a = aturan[c.kode] || {};
    out.push([c.id, c.waktu, c.nis, s.nama || '', s.kelas || '', c.jenis, a.kategori || '', a.nama || c.kode, c.poin, c.keterangan, petugas[c.petugas] || c.petugas, c.status, c.tindak].map(sel).join(';'));
  });
  return out.join('\r\n');
}

/**
 * Mulai semester baru: catatan aktif diarsipkan (poin kembali 0) tetapi riwayatnya tetap tersimpan.
 * Nama semester & tahun ajaran di Pengaturan ikut diperbarui.
 */
function mulaiSemesterBaru(token, tahun, semester) {
  cekAdmin_(token);
  tahun = bersih_(tahun, 12); semester = semester === 'Genap' ? 'Genap' : 'Ganjil';
  if (!/^\d{4}\/\d{4}$/.test(tahun)) throw new Error('Tahun ajaran harus format 2026/2027.');
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var sh = SpreadsheetApp.getActive().getSheetByName(SH.catatan), catatan = bacaCatatan_(), n = 0;
    catatan.forEach(function (c) { if (c.status === 'Aktif') { sh.getRange(c.baris, 9).setValue('Arsip'); n++; } });
    var cfg = SpreadsheetApp.getActive().getSheetByName(SH.cfg), isi = cfg.getRange(2, 1, cfg.getLastRow() - 1, 2).getValues();
    isi.forEach(function (r, i) {
      if (String(r[0]).trim() === 'tahun_ajaran') cfg.getRange(i + 2, 2).setValue(tahun);
      if (String(r[0]).trim() === 'semester') cfg.getRange(i + 2, 2).setValue(semester);
    });
    SpreadsheetApp.flush();
    return { arsip: n, tahun: tahun, semester: semester };
  } finally {
    lock.releaseLock();
  }
}

// ========================= Data contoh =========================

function buatDataContoh() {
  setup();
  var ss = SpreadsheetApp.getActive(), s = 21;
  var rnd = function (n) { s = (Math.imul(s, 1103515245) + 12345) >>> 0; return (s >>> 8) % n; };
  var shS = ss.getSheetByName(SH.siswa), shA = ss.getSheetByName(SH.aturan), shC = ss.getSheetByName(SH.catatan), shP = ss.getSheetByName(SH.petugas);
  if (shS.getLastRow() >= 2) return 'Data contoh sudah ada.';

  var aturan = [
    ['P01', 'Pelanggaran', 'Terlambat masuk sekolah', 'Kedisiplinan', 5], ['P02', 'Pelanggaran', 'Tidak memakai atribut lengkap', 'Kerapian', 5],
    ['P03', 'Pelanggaran', 'Rambut tidak sesuai ketentuan', 'Kerapian', 10], ['P04', 'Pelanggaran', 'Membolos jam pelajaran', 'Kedisiplinan', 20],
    ['P05', 'Pelanggaran', 'Tidak mengerjakan tugas berulang', 'Akademik', 10], ['P06', 'Pelanggaran', 'Membuang sampah sembarangan', 'Kebersihan', 5],
    ['P07', 'Pelanggaran', 'Bermain HP saat pelajaran', 'Kedisiplinan', 10], ['P08', 'Pelanggaran', 'Tidak ikut salat berjamaah', 'Ibadah', 10],
    ['P09', 'Pelanggaran', 'Berkata kasar kepada teman', 'Perilaku', 15], ['P10', 'Pelanggaran', 'Berkelahi di lingkungan sekolah', 'Perilaku', 50],
    ['P11', 'Pelanggaran', 'Mencontek saat ulangan', 'Akademik', 25], ['P12', 'Pelanggaran', 'Merokok di lingkungan sekolah', 'Perilaku', 75],
    ['R01', 'Prestasi', 'Juara lomba tingkat kabupaten', 'Organisasi', 30], ['R02', 'Prestasi', 'Juara lomba tingkat provinsi', 'Organisasi', 50],
    ['R03', 'Prestasi', 'Pengurus OSIS aktif', 'Organisasi', 20], ['R04', 'Prestasi', 'Peringkat 3 besar di kelas', 'Akademik', 20],
    ['R05', 'Prestasi', 'Membantu kegiatan sekolah', 'Organisasi', 10], ['R06', 'Prestasi', 'Hadir penuh satu bulan', 'Kedisiplinan', 10],
    ['R07', 'Prestasi', 'Menemukan & mengembalikan barang', 'Perilaku', 15],
  ];
  shA.getRange(2, 1, aturan.length, KOL_ATURAN.length).setNumberFormat('@').setValues(aturan.map(function (a) { return [a[0], a[1], a[2], a[3], String(a[4]), 'YA']; }));

  var guru = [
    ['BK1', 'Agus Riyanto, S.Pd.', 'Guru BK', ''], ['BK2', 'Retno Palupi, S.Psi.', 'Guru BK', ''],
    ['G01', 'Sularso, S.Pd.', 'Wali Kelas', 'X-IPA-1'], ['G02', 'Dwi Astuti, M.Pd.', 'Wali Kelas', 'X-IPA-2'],
    ['G03', 'Haryanto, S.Pd.', 'Wali Kelas', 'XI-IPA-1'], ['G04', 'Nurul Hidayah, S.Pd.', 'Wali Kelas', 'XI-IPS-1'],
    ['G05', 'Bambang Setyo, S.Kom.', 'Guru Mapel', ''], ['G06', 'Lilis Suryani, S.Pd.', 'Guru Mapel', ''],
    ['PK1', 'Joko Supriyadi, S.Pd.', 'Kesiswaan', ''],
  ];
  shP.getRange(2, 1, guru.length, KOL_PETUGAS.length).setNumberFormat('@').setValues(guru.map(function (g) { return [g[0], g[1], g[2], hashPin_(g[0], '246810'), g[3], 'YA']; }));

  var depan = ['Adit', 'Bagas', 'Candra', 'Dimas', 'Eka', 'Fajar', 'Gilang', 'Hendra', 'Ilham', 'Joko', 'Krisna', 'Lutfi', 'Maulana', 'Nanda', 'Oki', 'Panji', 'Rizky', 'Satria', 'Tegar', 'Umar',
    'Ayu', 'Bella', 'Citra', 'Dinda', 'Elma', 'Fitri', 'Gita', 'Hanum', 'Intan', 'Jihan', 'Kirana', 'Laras', 'Maya', 'Nabila', 'Olivia', 'Putri', 'Rani', 'Salsa', 'Tiara', 'Utami'];
  var belakang = ['Pratama', 'Wijaya', 'Nugroho', 'Saputra', 'Ramadhan', 'Setiawan', 'Firmansyah', 'Maulida', 'Anggraini', 'Lestari', 'Wulandari', 'Permata', 'Safitri', 'Kusuma', 'Hidayat', 'Santoso'];
  var kelas = ['X-IPA-1', 'X-IPA-2', 'X-IPS-1', 'XI-IPA-1', 'XI-IPS-1', 'XII-IPA-1'];
  var rowsS = [];
  kelas.forEach(function (k, ki) {
    for (var i = 0; i < 24; i++) {
      var idx = (ki * 24 + i) % depan.length;
      var nama = depan[idx] + ' ' + belakang[(ki * 7 + i) % belakang.length];
      var th = 2008 + (ki < 3 ? 2 : ki < 5 ? 1 : 0);
      rowsS.push([String(14230 + ki * 100 + i), nama, k, th + '-' + ('0' + (1 + (i % 12))).slice(-2) + '-' + ('0' + (1 + (i * 2) % 28)).slice(-2), '62812' + (33000000 + ki * 7919 + i * 131), 'Aktif']);
    }
  });
  shS.getRange(2, 1, rowsS.length, KOL_SISWA.length).setNumberFormat('@').setValues(rowsS);

  var ket = ['', '', 'Sudah ditegur langsung', '', 'Terlambat 20 menit tanpa keterangan', '', 'Diingatkan wali kelas', '', '', 'Orang tua sudah dihubungi'];
  var rowsC = [], hari = hariIni_();
  for (var d = 110; d >= 0; d--) {
    var tgl = tambahHari_(hari, -d), dow = new Date(tgl + 'T12:00:00+07:00').getDay();
    if (dow === 0) continue;
    var n = 1 + rnd(5);
    for (var j = 0; j < n; j++) {
      var si = rnd(rowsS.length), sw = rowsS[si];
      var pres = rnd(6) === 0;
      var pool = aturan.filter(function (a) { return pres ? a[1] === 'Prestasi' : a[1] === 'Pelanggaran'; });
      // pelanggaran berat lebih jarang
      var a = pool[rnd(pool.length)];
      if (!pres && a[4] >= 50 && rnd(4) !== 0) a = pool[rnd(6)];
      var g = guru[rnd(guru.length)];
      var jam = ('0' + (7 + rnd(8))).slice(-2) + ':' + ('0' + rnd(60)).slice(-2);
      rowsC.push(['CT-' + acakKode_(5), tgl + ' ' + jam, sw[0], a[0], a[1], String(a[4]), ket[rnd(ket.length)], g[0], 'Aktif', '']);
    }
  }
  // beberapa catatan dibatalkan & beberapa sudah ditindaklanjuti
  for (var x = 0; x < 6; x++) rowsC[rnd(rowsC.length)][8] = 'Dibatalkan';
  for (var y = 0; y < 10; y++) { var r = rowsC[rnd(rowsC.length)]; if (r[8] === 'Aktif' && r[4] === 'Pelanggaran') r[9] = tambahHari_(hari, -rnd(20)) + ' · Pembinaan wali kelas, siswa membuat surat pernyataan'; }
  shC.getRange(2, 1, rowsC.length, KOL_CATATAN.length).setNumberFormat('@').setValues(rowsC);
  SpreadsheetApp.flush();
  return rowsS.length + ' siswa, ' + aturan.length + ' aturan, ' + guru.length + ' guru, dan ' + rowsC.length + ' catatan contoh dibuat. PIN semua guru contoh: 246810.';
}
