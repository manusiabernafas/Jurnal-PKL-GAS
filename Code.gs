/**
 * JurnalPKL — jurnal harian & monitoring Praktik Kerja Lapangan (PKL/Prakerin) SMK.
 * Google Apps Script + Google Sheets. Dibuat oleh Papicode (papicode.id).
 *
 *   <url web app>                  halaman siswa: info program, daftar DUDI, login NIS + PIN, isi jurnal harian
 *   <url web app>?page=pembimbing  panel pembimbing sekolah & industri: verifikasi jurnal, nilai, monitoring
 *   <url web app>?page=admin       panel pokja PKL: penempatan DUDI, rekap nilai, sertifikat, CSV
 */

var SH = { cfg: 'Pengaturan', dudi: 'DUDI', bimb: 'Pembimbing', siswa: 'Siswa', jurnal: 'Jurnal', nilai: 'Nilai' };
var KOL_DUDI = ['Kode', 'Nama', 'Bidang', 'Alamat', 'Kota', 'Kuota', 'Aktif'];
var KOL_BIMB = ['Kode', 'Nama', 'Jenis', 'PIN Hash', 'DUDI', 'WA', 'Aktif'];
var KOL_SISWA = ['NIS', 'Nama', 'Kelas', 'PIN Hash', 'DUDI', 'Pembimbing Sekolah', 'Pembimbing Industri', 'WA', 'Status'];
var KOL_JURNAL = ['ID', 'Tanggal', 'NIS', 'Kehadiran', 'Jam Masuk', 'Jam Pulang', 'Kegiatan', 'Kendala', 'Status', 'Catatan Pembimbing', 'Verifikator', 'Diverifikasi'];
var KOL_NILAI = ['NIS', 'Kedisiplinan', 'Kerja Sama', 'Inisiatif', 'Hasil Kerja', 'Catatan', 'Penilai', 'Waktu'];
var HADIR = ['Hadir', 'Izin', 'Sakit', 'Alfa'];
var STATUS_J = ['Menunggu', 'Diverifikasi', 'Revisi'];
var JENIS_B = ['Sekolah', 'Industri'];
var ASPEK = [['kedisiplinan', 'Kedisiplinan'], ['kerjasama', 'Kerja Sama'], ['inisiatif', 'Inisiatif'], ['hasil', 'Hasil Kerja']];
var TZ = 'Asia/Jakarta';
var HURUF = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';

function doGet(e) {
  var p = (e && e.parameter) || {};
  var page = p.page === 'admin' ? 'Admin' : p.page === 'pembimbing' ? 'Pembimbing' : 'Index';
  var t = HtmlService.createTemplateFromFile(page);
  t.urlApp = ScriptApp.getService().getUrl();
  var cfg = bacaPengaturan_();
  return t.evaluate()
    .setTitle((page === 'Admin' ? 'Pokja PKL · ' : page === 'Pembimbing' ? 'Pembimbing · ' : 'Jurnal PKL · ') + (cfg.nama_sekolah || 'JurnalPKL'))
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
      ['nama_sekolah', 'SMK Negeri 1 Wirakarya', 'Nama sekolah'],
      ['alamat', 'Jl. Industri Raya No. 7, Semarang', 'Alamat sekolah'],
      ['program', 'PKL Gelombang I Tahun Pelajaran 2026/2027', 'Nama program PKL'],
      ['mulai', '2026-09-01', 'Tanggal mulai PKL (YYYY-MM-DD)'],
      ['selesai', '2026-11-30', 'Tanggal selesai PKL (YYYY-MM-DD)'],
      ['hari_kerja', '1,2,3,4,5', 'Hari kerja: 1=Senin ... 7=Minggu'],
      ['jam_standar', '08:00 - 16:00', 'Jam kerja standar (teks)'],
      ['ketua_pokja', 'Drs. Hartono, M.Pd.', 'Ketua Pokja PKL (tanda tangan sertifikat)'],
      ['kepala_sekolah', 'Dra. Sri Wahyuni, M.M.', 'Kepala sekolah'],
      ['wa_sekolah', '6281234567890', 'Nomor WA pokja PKL (format 62...)'],
      ['batas_revisi_hari', '7', 'Jurnal hanya bisa diisi/direvisi maksimal sekian hari ke belakang'],
      ['kkm', '75', 'Nilai minimal dinyatakan kompeten'],
      ['password_admin', 'admin123', 'WAJIB DIGANTI. Untuk ?page=admin'],
    ];
    cfg.getRange(1, 1, isi.length, 3).setNumberFormat('@').setValues(isi);
    cfg.getRange('A1:C1').setFontWeight('bold').setBackground('#141414').setFontColor('#ffc400');
    cfg.setFrozenRows(1);
  }
  [[SH.dudi, KOL_DUDI], [SH.bimb, KOL_BIMB], [SH.siswa, KOL_SISWA], [SH.jurnal, KOL_JURNAL], [SH.nilai, KOL_NILAI]].forEach(function (h) {
    var sh = ss.getSheetByName(h[0]) || ss.insertSheet(h[0]);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, h[1].length).setValues([h[1]]).setFontWeight('bold').setBackground('#141414').setFontColor('#ffc400');
      sh.setFrozenRows(1);
    }
  });
  ss.getSheetByName(SH.dudi).getRange('A:E').setNumberFormat('@');
  ss.getSheetByName(SH.dudi).getRange('G:G').setNumberFormat('@');
  ss.getSheetByName(SH.bimb).getRange('A:G').setNumberFormat('@');
  ss.getSheetByName(SH.siswa).getRange('A:I').setNumberFormat('@');
  ss.getSheetByName(SH.jurnal).getRange('A:L').setNumberFormat('@');
  ss.getSheetByName(SH.nilai).getRange('A:A').setNumberFormat('@');
  ss.getSheetByName(SH.nilai).getRange('F:H').setNumberFormat('@');
  rahasia_();
  return 'Setup selesai. Isi Pengaturan, DUDI, Pembimbing, dan Siswa, lalu Deploy sebagai Web app.';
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

function bacaDudi_(semua) {
  return baca_(SH.dudi, KOL_DUDI).map(function (r, i) {
    return { baris: i + 2, kode: teks_(r[0]).toUpperCase(), nama: teks_(r[1]), bidang: teks_(r[2]), alamat: teks_(r[3]), kota: teks_(r[4]),
      kuota: Math.max(0, Math.floor(Number(r[5]) || 0)), aktif: String(r[6]).toUpperCase() !== 'TIDAK' };
  }).filter(function (d) { return d.kode && d.nama && (semua || d.aktif); });
}

function bacaBimbingan_() {
  return baca_(SH.bimb, KOL_BIMB).map(function (r, i) {
    return { baris: i + 2, kode: teks_(r[0]).toUpperCase(), nama: teks_(r[1]), jenis: JENIS_B.indexOf(teks_(r[2])) >= 0 ? teks_(r[2]) : 'Sekolah',
      pin: teks_(r[3]), dudi: teks_(r[4]).toUpperCase(), wa: teks_(r[5]).replace(/\D/g, ''), aktif: String(r[6]).toUpperCase() !== 'TIDAK' };
  }).filter(function (b) { return b.kode && b.nama; });
}

function bacaSiswa_() {
  return baca_(SH.siswa, KOL_SISWA).map(function (r, i) {
    return { baris: i + 2, nis: teks_(r[0]), nama: teks_(r[1]), kelas: teks_(r[2]).toUpperCase(), pin: teks_(r[3]), dudi: teks_(r[4]).toUpperCase(),
      bs: teks_(r[5]).toUpperCase(), bi: teks_(r[6]).toUpperCase(), wa: teks_(r[7]).replace(/\D/g, ''), status: teks_(r[8]) || 'Aktif' };
  }).filter(function (s) { return s.nis && s.nama; });
}

function bacaJurnal_() {
  return baca_(SH.jurnal, KOL_JURNAL).map(function (r, i) {
    return { baris: i + 2, id: teks_(r[0]), tanggal: teks_(r[1]), nis: teks_(r[2]), hadir: teks_(r[3]) || 'Hadir', masuk: teks_(r[4]), pulang: teks_(r[5]),
      kegiatan: teks_(r[6]), kendala: teks_(r[7]), status: teks_(r[8]) || 'Menunggu', catatan: teks_(r[9]), verifikator: teks_(r[10]), waktuVerif: teks_(r[11]) };
  }).filter(function (j) { return j.id && j.nis && j.tanggal; });
}

function bacaNilai_() {
  return baca_(SH.nilai, KOL_NILAI).map(function (r, i) {
    return { baris: i + 2, nis: teks_(r[0]), kedisiplinan: Number(r[1]) || 0, kerjasama: Number(r[2]) || 0, inisiatif: Number(r[3]) || 0, hasil: Number(r[4]) || 0,
      catatan: teks_(r[5]), penilai: teks_(r[6]), waktu: teks_(r[7]) };
  }).filter(function (n) { return n.nis; });
}

function hariIni_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function kini_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'); }
function tambahHari_(tgl, n) { return Utilities.formatDate(new Date(new Date(tgl + 'T12:00:00+07:00').getTime() + n * 86400000), TZ, 'yyyy-MM-dd'); }
function dow_(tgl) { var d = new Date(tgl + 'T12:00:00+07:00').getDay(); return d === 0 ? 7 : d; } // 1=Senin, 7=Minggu
function bersih_(v, maks) { return String(v == null ? '' : v).replace(/[\u0000-\u001f<>]/g, ' ').replace(/[ \t]+/g, ' ').trim().slice(0, maks); }
function acakKode_(n) { var s = ''; for (var i = 0; i < n; i++) s += HURUF.charAt(Math.floor(Math.random() * HURUF.length)); return s; }
function hp_(v) { var d = String(v || '').replace(/\D/g, ''); return d.indexOf('0') === 0 ? '62' + d.slice(1) : d; }
function jamValid_(v) { return /^([01]\d|2[0-3]):[0-5]\d$/.test(String(v || '')); }

function hariKerja_(cfg) {
  var h = String(cfg.hari_kerja || '1,2,3,4,5').split(',').map(function (x) { return parseInt(x, 10); }).filter(function (x) { return x >= 1 && x <= 7; });
  return h.length ? h : [1, 2, 3, 4, 5];
}

/** Daftar tanggal hari kerja dari mulai sampai batas (hari ini atau selesai, mana yang lebih dulu). */
function tanggalKerja_(cfg, sampai) {
  var mulai = /^\d{4}-\d{2}-\d{2}$/.test(cfg.mulai || '') ? cfg.mulai : hariIni_();
  var akhir = sampai || (hariIni_() < (cfg.selesai || '') ? hariIni_() : (cfg.selesai || hariIni_()));
  var hk = hariKerja_(cfg), out = [], t = mulai, n = 0;
  while (t <= akhir && n < 400) { if (hk.indexOf(dow_(t)) >= 0) out.push(t); t = tambahHari_(t, 1); n++; }
  return out;
}

/** Rekap kehadiran satu siswa: hadir/izin/sakit + hari kerja yang terlewat tanpa jurnal. */
function rekap_(cfg, nis, jurnal, kerja) {
  var milik = {}, r = { hadir: 0, izin: 0, sakit: 0, alfa: 0, kosong: 0, jurnal: 0, verifikasi: 0, menunggu: 0, revisi: 0 };
  jurnal.forEach(function (j) { if (j.nis === nis) milik[j.tanggal] = j; });
  kerja.forEach(function (t) {
    var j = milik[t];
    if (!j) { r.kosong++; return; }
    r.jurnal++;
    if (j.hadir === 'Izin') r.izin++; else if (j.hadir === 'Sakit') r.sakit++; else if (j.hadir === 'Alfa') r.alfa++; else r.hadir++;
    if (j.status === 'Diverifikasi') r.verifikasi++; else if (j.status === 'Revisi') r.revisi++; else r.menunggu++;
  });
  r.hariKerja = kerja.length;
  r.persen = kerja.length ? Math.round(r.hadir / kerja.length * 100) : 0;
  return r;
}

function nilaiAkhir_(n) {
  if (!n) return null;
  var total = ASPEK.reduce(function (a, k) { return a + (Number(n[k[0]]) || 0); }, 0);
  var rata = Math.round(total / ASPEK.length * 10) / 10;
  return { rata: rata, predikat: rata >= 90 ? 'A' : rata >= 80 ? 'B' : rata >= 70 ? 'C' : rata > 0 ? 'D' : '-' };
}

// ========================= Halaman siswa =========================

/** Info program PKL untuk halaman depan. Tidak memuat data pribadi siswa. */
function getProgram() {
  var cfg = bacaPengaturan_(), siswa = bacaSiswa_().filter(function (s) { return s.status === 'Aktif'; }), jurnal = bacaJurnal_();
  var dudi = bacaDudi_(), kerja = tanggalKerja_(cfg), hari = hariIni_();
  var isi = {};
  siswa.forEach(function (s) { isi[s.dudi] = (isi[s.dudi] || 0) + 1; });
  var verif = jurnal.filter(function (j) { return j.status === 'Diverifikasi'; }).length;
  return {
    sekolah: cfg.nama_sekolah || 'JurnalPKL', alamat: cfg.alamat || '', program: cfg.program || '', mulai: cfg.mulai || '', selesai: cfg.selesai || '',
    jam: cfg.jam_standar || '', wa: String(cfg.wa_sekolah || '').replace(/\D/g, ''), hariIni: hari,
    hariKerja: kerja.length, totalHariKerja: tanggalKerja_(cfg, cfg.selesai || hari).length,
    dudi: dudi.map(function (d) { return { kode: d.kode, nama: d.nama, bidang: d.bidang, kota: d.kota, kuota: d.kuota, terisi: isi[d.kode] || 0 }; }),
    angka: { siswa: siswa.length, dudi: dudi.length, jurnal: jurnal.length, verifikasi: verif,
      persenVerif: jurnal.length ? Math.round(verif / jurnal.length * 100) : 0 },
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
function pinAcak_() {
  var pin;
  do { pin = String(100000 + Math.floor(Math.random() * 900000)); } while (/^(\d)\1{5}$/.test(pin) || pin === '123456' || pin === '654321');
  return pin;
}

function masukSiswa(nis, pin) {
  nis = String(nis || '').trim();
  var cache = CacheService.getScriptCache(), kc = 'gs_' + nis.slice(0, 20), gagal = Number(cache.get(kc) || 0);
  if (gagal >= 6) throw new Error('Terlalu banyak percobaan. Tunggu 15 menit.');
  var s = bacaSiswa_().filter(function (x) { return x.nis === nis; })[0];
  if (!s || !s.pin || hashPin_(s.nis, pin) !== s.pin) { cache.put(kc, String(gagal + 1), 900); throw new Error('NIS atau PIN salah.'); }
  if (s.status !== 'Aktif') throw new Error('Status peserta: ' + s.status + '. Hubungi pokja PKL.');
  cache.remove(kc);
  var isi = 'siswa.' + s.nis + '.' + (Date.now() + 12 * 3600000);
  return isi + '.' + tanda_(isi, s.pin);
}

function cekSiswa_(token) {
  var b = String(token || '').split('.');
  var s = b.length === 4 && b[0] === 'siswa' ? bacaSiswa_().filter(function (x) { return x.nis === b[1]; })[0] : null;
  if (!s || tanda_(b[0] + '.' + b[1] + '.' + b[2], s.pin) !== b[3]) throw new Error('Sesi tidak valid. Silakan masuk lagi.');
  if (Number(b[2]) < Date.now()) throw new Error('Sesi berakhir. Silakan masuk lagi.');
  if (s.status !== 'Aktif') throw new Error('Status peserta: ' + s.status + '. Hubungi pokja PKL.');
  return s;
}

function masukPembimbing(kode, pin) {
  kode = String(kode || '').trim().toUpperCase();
  var cache = CacheService.getScriptCache(), kc = 'gb_' + kode.slice(0, 20), gagal = Number(cache.get(kc) || 0);
  if (gagal >= 6) throw new Error('Terlalu banyak percobaan. Tunggu 15 menit.');
  var p = bacaBimbingan_().filter(function (x) { return x.kode === kode; })[0];
  if (!p || !p.pin || hashPin_(p.kode, pin) !== p.pin) { cache.put(kc, String(gagal + 1), 900); throw new Error('Kode pembimbing atau PIN salah.'); }
  if (!p.aktif) throw new Error('Akun pembimbing dinonaktifkan. Hubungi pokja PKL.');
  cache.remove(kc);
  var isi = 'bimb.' + p.kode + '.' + (Date.now() + 12 * 3600000);
  return isi + '.' + tanda_(isi, p.pin);
}

function cekBimbingan_(token) {
  var b = String(token || '').split('.');
  var p = b.length === 4 && b[0] === 'bimb' ? bacaBimbingan_().filter(function (x) { return x.kode === b[1]; })[0] : null;
  if (!p || tanda_(b[0] + '.' + b[1] + '.' + b[2], p.pin) !== b[3]) throw new Error('Sesi tidak valid. Silakan masuk lagi.');
  if (Number(b[2]) < Date.now()) throw new Error('Sesi berakhir. Silakan masuk lagi.');
  if (!p.aktif) throw new Error('Akun pembimbing dinonaktifkan. Hubungi pokja PKL.');
  return p;
}

function masukAdmin(password) {
  var cache = CacheService.getScriptCache(), gagal = Number(cache.get('gagal_admin') || 0);
  if (gagal >= 8) throw new Error('Terlalu banyak percobaan. Tunggu 15 menit.');
  if (String(password || '') !== String(bacaPengaturan_().password_admin || '')) { cache.put('gagal_admin', String(gagal + 1), 900); throw new Error('Password salah.'); }
  cache.remove('gagal_admin');
  var isi = 'admin.' + (Date.now() + 12 * 3600000);
  return isi + '.' + tanda_(isi, bacaPengaturan_().password_admin);
}

function cekAdmin_(token) {
  var b = String(token || '').split('.');
  if (b.length !== 3 || b[0] !== 'admin' || tanda_(b[0] + '.' + b[1], bacaPengaturan_().password_admin) !== b[2]) throw new Error('Sesi tidak valid. Silakan masuk lagi.');
  if (Number(b[1]) < Date.now()) throw new Error('Sesi berakhir. Silakan masuk lagi.');
}

function gantiPin(token, lama, baru) {
  var siswa = String(token || '').indexOf('siswa.') === 0;
  var o = siswa ? cekSiswa_(token) : cekBimbingan_(token);
  var kunci = siswa ? o.nis : o.kode;
  if (hashPin_(kunci, lama) !== o.pin) throw new Error('PIN lama salah.');
  baru = String(baru || '');
  if (!/^\d{6}$/.test(baru) || /^(\d)\1{5}$/.test(baru) || baru === '123456' || baru === '654321') throw new Error('PIN baru harus 6 angka dan tidak mudah ditebak.');
  var sh = SpreadsheetApp.getActive().getSheetByName(siswa ? SH.siswa : SH.bimb);
  sh.getRange(o.baris, 4).setValue(hashPin_(kunci, baru));
  SpreadsheetApp.flush();
  return siswa ? masukSiswa(o.nis, baru) : masukPembimbing(o.kode, baru);
}

// ========================= Panel siswa =========================

function getPanelSiswa(token) {
  var s = cekSiswa_(token), cfg = bacaPengaturan_(), jurnal = bacaJurnal_(), kerja = tanggalKerja_(cfg);
  var dudi = bacaDudi_(true).filter(function (d) { return d.kode === s.dudi; })[0];
  var bimb = {};
  bacaBimbingan_().forEach(function (b) { bimb[b.kode] = b; });
  var milik = jurnal.filter(function (j) { return j.nis === s.nis; }).sort(function (a, b) { return a.tanggal < b.tanggal ? 1 : -1; });
  var r = rekap_(cfg, s.nis, jurnal, kerja);
  var nilai = bacaNilai_().filter(function (n) { return n.nis === s.nis; })[0];
  var belum = kerja.filter(function (t) { return !milik.some(function (j) { return j.tanggal === t; }); }).slice(-10).reverse();
  return {
    sekolah: cfg.nama_sekolah || '', program: cfg.program || '', mulai: cfg.mulai || '', selesai: cfg.selesai || '', jam: cfg.jam_standar || '',
    hariIni: hariIni_(), hariKerja: hariKerja_(cfg), batasHari: Math.max(1, Number(cfg.batas_revisi_hari) || 7),
    siswa: { nis: s.nis, nama: s.nama, kelas: s.kelas },
    dudi: dudi ? { kode: dudi.kode, nama: dudi.nama, bidang: dudi.bidang, alamat: dudi.alamat, kota: dudi.kota } : null,
    pembimbing: { sekolah: (bimb[s.bs] || {}).nama || '-', industri: (bimb[s.bi] || {}).nama || '-' },
    rekap: r, belumDiisi: belum,
    nilai: nilai ? { aspek: ASPEK.map(function (k) { return { kunci: k[0], nama: k[1], nilai: nilai[k[0]] }; }), catatan: nilai.catatan, akhir: nilaiAkhir_(nilai), kkm: Number(cfg.kkm) || 75 } : null,
    jurnal: milik.slice(0, 120).map(function (j) {
      return { id: j.id, tanggal: j.tanggal, hadir: j.hadir, masuk: j.masuk, pulang: j.pulang, kegiatan: j.kegiatan, kendala: j.kendala,
        status: j.status, catatan: j.catatan, verifikator: (bimb[j.verifikator] || {}).nama || j.verifikator, bisaUbah: j.status !== 'Diverifikasi' };
    }),
  };
}

/**
 * Isi atau perbaiki jurnal satu hari. Satu siswa hanya boleh punya satu jurnal per tanggal.
 * Jurnal yang sudah diverifikasi pembimbing tidak bisa diubah lagi.
 */
function simpanJurnal(token, data) {
  var s = cekSiswa_(token), cfg = bacaPengaturan_();
  data = data || {};
  var tgl = String(data.tanggal || '').trim(), hari = hariIni_();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(tgl)) throw new Error('Tanggal tidak valid.');
  if (tgl > hari) throw new Error('Jurnal tidak bisa diisi untuk tanggal yang belum terjadi.');
  if (cfg.mulai && tgl < cfg.mulai) throw new Error('Tanggal di luar periode PKL (mulai ' + cfg.mulai + ').');
  if (cfg.selesai && tgl > cfg.selesai) throw new Error('Tanggal di luar periode PKL (selesai ' + cfg.selesai + ').');
  var batas = Math.max(1, Number(cfg.batas_revisi_hari) || 7);
  if (tgl < tambahHari_(hari, -batas)) throw new Error('Jurnal hanya bisa diisi maksimal ' + batas + ' hari ke belakang. Hubungi pembimbing sekolah.');
  if (hariKerja_(cfg).indexOf(dow_(tgl)) < 0) throw new Error('Tanggal tersebut bukan hari kerja PKL.');
  var hadir = HADIR.indexOf(data.hadir) >= 0 ? data.hadir : 'Hadir';
  var kegiatan = bersih_(data.kegiatan, 600), kendala = bersih_(data.kendala, 300), masuk = String(data.masuk || ''), pulang = String(data.pulang || '');
  if (hadir === 'Hadir') {
    if (!jamValid_(masuk) || !jamValid_(pulang)) throw new Error('Isi jam masuk dan jam pulang (format 08:00).');
    if (pulang <= masuk) throw new Error('Jam pulang harus setelah jam masuk.');
    if (kegiatan.length < 10) throw new Error('Tulis kegiatan hari itu minimal 10 karakter.');
  } else {
    masuk = ''; pulang = '';
    if (kegiatan.length < 3) kegiatan = 'Tidak masuk: ' + hadir;
  }
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = SpreadsheetApp.getActive().getSheetByName(SH.jurnal);
    var lama = bacaJurnal_().filter(function (j) { return j.nis === s.nis && j.tanggal === tgl; })[0];
    if (lama) {
      if (lama.status === 'Diverifikasi') throw new Error('Jurnal tanggal ini sudah diverifikasi pembimbing dan tidak bisa diubah.');
      sh.getRange(lama.baris, 4, 1, 6).setValues([[hadir, masuk, pulang, kegiatan, kendala, 'Menunggu']]);
      sh.getRange(lama.baris, 10, 1, 3).setValues([['', '', '']]);
      SpreadsheetApp.flush();
      return { id: lama.id, tanggal: tgl, status: 'Menunggu', baru: false };
    }
    var ada = {}, id;
    bacaJurnal_().forEach(function (j) { ada[j.id] = 1; });
    do { id = 'JP-' + acakKode_(5); } while (ada[id]);
    sh.getRange(sh.getLastRow() + 1, 1, 1, KOL_JURNAL.length).setNumberFormat('@')
      .setValues([[id, tgl, s.nis, hadir, masuk, pulang, kegiatan, kendala, 'Menunggu', '', '', '']]);
    SpreadsheetApp.flush();
    return { id: id, tanggal: tgl, status: 'Menunggu', baru: true };
  } finally {
    lock.releaseLock();
  }
}

// ========================= Panel pembimbing =========================

function getPanelPembimbing(token) {
  var p = cekBimbingan_(token), cfg = bacaPengaturan_(), jurnal = bacaJurnal_(), kerja = tanggalKerja_(cfg), nilai = {};
  bacaNilai_().forEach(function (n) { nilai[n.nis] = n; });
  var dudi = {};
  bacaDudi_(true).forEach(function (d) { dudi[d.kode] = d; });
  var asuh = bacaSiswa_().filter(function (s) { return s.status === 'Aktif' && (p.jenis === 'Industri' ? s.bi === p.kode : s.bs === p.kode); });
  var nis = {};
  asuh.forEach(function (s) { nis[s.nis] = s; });
  var antri = jurnal.filter(function (j) { return nis[j.nis] && j.status === 'Menunggu'; }).sort(function (a, b) { return a.tanggal < b.tanggal ? 1 : -1; });
  return {
    sekolah: cfg.nama_sekolah || '', program: cfg.program || '', hariIni: hariIni_(), kkm: Number(cfg.kkm) || 75, aspek: ASPEK.map(function (a) { return { kunci: a[0], nama: a[1] }; }),
    pembimbing: { kode: p.kode, nama: p.nama, jenis: p.jenis, dudi: (dudi[p.dudi] || {}).nama || '' },
    angka: { siswa: asuh.length, antri: antri.length, hariKerja: kerja.length,
      jurnal: jurnal.filter(function (j) { return nis[j.nis]; }).length,
      belumNilai: p.jenis === 'Industri' ? asuh.filter(function (s) { return !nilai[s.nis]; }).length : 0 },
    siswa: asuh.map(function (s) {
      var r = rekap_(cfg, s.nis, jurnal, kerja), n = nilai[s.nis];
      return { nis: s.nis, nama: s.nama, kelas: s.kelas, wa: s.wa, dudi: (dudi[s.dudi] || {}).nama || s.dudi, rekap: r,
        nilai: n ? ASPEK.reduce(function (o, k) { o[k[0]] = n[k[0]]; return o; }, { catatan: n.catatan, penilai: n.penilai }) : null, akhir: nilaiAkhir_(n) };
    }).sort(function (a, b) { return b.rekap.menunggu - a.rekap.menunggu || a.nama.localeCompare(b.nama); }),
    antri: antri.slice(0, 60).map(function (j) {
      return { id: j.id, tanggal: j.tanggal, nis: j.nis, nama: nis[j.nis].nama, kelas: nis[j.nis].kelas, hadir: j.hadir, masuk: j.masuk, pulang: j.pulang, kegiatan: j.kegiatan, kendala: j.kendala };
    }),
  };
}

/** Jurnal satu siswa (untuk pembimbing yang membimbingnya). */
function getJurnalSiswa(token, nis) {
  var p = cekBimbingan_(token);
  var s = bacaSiswa_().filter(function (x) { return x.nis === String(nis || '').trim(); })[0];
  if (!s || (p.jenis === 'Industri' ? s.bi !== p.kode : s.bs !== p.kode)) throw new Error('Siswa ini bukan bimbingan Anda.');
  var cfg = bacaPengaturan_(), jurnal = bacaJurnal_(), bimb = {};
  bacaBimbingan_().forEach(function (b) { bimb[b.kode] = b.nama; });
  return {
    nis: s.nis, nama: s.nama, kelas: s.kelas, wa: s.wa,
    rekap: rekap_(cfg, s.nis, jurnal, tanggalKerja_(cfg)),
    jurnal: jurnal.filter(function (j) { return j.nis === s.nis; }).sort(function (a, b) { return a.tanggal < b.tanggal ? 1 : -1; }).slice(0, 120).map(function (j) {
      return { id: j.id, tanggal: j.tanggal, hadir: j.hadir, masuk: j.masuk, pulang: j.pulang, kegiatan: j.kegiatan, kendala: j.kendala,
        status: j.status, catatan: j.catatan, verifikator: bimb[j.verifikator] || j.verifikator };
    }),
  };
}

/** aksi: verifikasi | revisi (dengan catatan perbaikan). */
function verifikasiJurnal(token, id, aksi, catatan) {
  var p = cekBimbingan_(token);
  var j = bacaJurnal_().filter(function (x) { return x.id === String(id || '').toUpperCase(); })[0];
  if (!j) throw new Error('Jurnal tidak ditemukan.');
  var s = bacaSiswa_().filter(function (x) { return x.nis === j.nis; })[0];
  if (!s || (p.jenis === 'Industri' ? s.bi !== p.kode : s.bs !== p.kode)) throw new Error('Jurnal ini bukan bimbingan Anda.');
  if (j.status === 'Diverifikasi') throw new Error('Jurnal ini sudah diverifikasi.');
  var ket = bersih_(catatan, 300);
  if (aksi === 'revisi' && ket.length < 5) throw new Error('Tulis catatan perbaikan untuk siswa.');
  if (aksi !== 'verifikasi' && aksi !== 'revisi') throw new Error('Aksi tidak valid.');
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.jurnal);
  sh.getRange(j.baris, 9, 1, 4).setValues([[aksi === 'revisi' ? 'Revisi' : 'Diverifikasi', ket, p.kode, kini_()]]);
  SpreadsheetApp.flush();
  return { id: j.id, nis: j.nis, status: aksi === 'revisi' ? 'Revisi' : 'Diverifikasi' };
}

/** Verifikasi banyak jurnal sekaligus (maksimal 50 agar tidak melebihi batas waktu eksekusi). */
function verifikasiBanyak(token, ids) {
  var p = cekBimbingan_(token);
  ids = (Array.isArray(ids) ? ids : []).slice(0, 50);
  if (!ids.length) throw new Error('Pilih jurnal yang akan diverifikasi.');
  var punya = {};
  bacaSiswa_().forEach(function (s) { if (p.jenis === 'Industri' ? s.bi === p.kode : s.bs === p.kode) punya[s.nis] = 1; });
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.jurnal), n = 0;
  bacaJurnal_().forEach(function (j) {
    if (ids.indexOf(j.id) < 0 || !punya[j.nis] || j.status === 'Diverifikasi') return;
    sh.getRange(j.baris, 9, 1, 4).setValues([['Diverifikasi', '', p.kode, kini_()]]);
    n++;
  });
  SpreadsheetApp.flush();
  return { jumlah: n };
}

/** Nilai akhir dari pembimbing industri (4 aspek, 0-100). */
function simpanNilai(token, nis, data) {
  var p = cekBimbingan_(token);
  if (p.jenis !== 'Industri') throw new Error('Nilai akhir diisi oleh pembimbing industri (DUDI).');
  var s = bacaSiswa_().filter(function (x) { return x.nis === String(nis || '').trim(); })[0];
  if (!s || s.bi !== p.kode) throw new Error('Siswa ini bukan bimbingan Anda.');
  data = data || {};
  var nilai = ASPEK.map(function (k) {
    var v = Math.round(Number(data[k[0]]));
    if (!(v >= 0 && v <= 100)) throw new Error('Nilai ' + k[1] + ' harus 0 - 100.');
    return v;
  });
  var catatan = bersih_(data.catatan, 400);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = SpreadsheetApp.getActive().getSheetByName(SH.nilai), lama = bacaNilai_().filter(function (n) { return n.nis === s.nis; })[0];
    var baris = [s.nis].concat(nilai).concat([catatan, p.kode, kini_()]);
    if (lama) sh.getRange(lama.baris, 1, 1, KOL_NILAI.length).setNumberFormat('@').setValues([baris]);
    else sh.getRange(sh.getLastRow() + 1, 1, 1, KOL_NILAI.length).setNumberFormat('@').setValues([baris]);
    SpreadsheetApp.flush();
    return { nis: s.nis, akhir: nilaiAkhir_(bacaNilai_().filter(function (n) { return n.nis === s.nis; })[0]) };
  } finally {
    lock.releaseLock();
  }
}

// ========================= Panel pokja PKL =========================

function getAdmin(token) {
  cekAdmin_(token);
  var cfg = bacaPengaturan_(), siswa = bacaSiswa_(), jurnal = bacaJurnal_(), kerja = tanggalKerja_(cfg), hari = hariIni_();
  var dudi = bacaDudi_(true), bimb = bacaBimbingan_(), nilai = {};
  bacaNilai_().forEach(function (n) { nilai[n.nis] = n; });
  var nama = {};
  bimb.forEach(function (b) { nama[b.kode] = b.nama; });
  var aktif = siswa.filter(function (s) { return s.status === 'Aktif'; });
  var baris = aktif.map(function (s) {
    var r = rekap_(cfg, s.nis, jurnal, kerja), n = nilai[s.nis], d = dudi.filter(function (x) { return x.kode === s.dudi; })[0];
    return { nis: s.nis, nama: s.nama, kelas: s.kelas, wa: s.wa, dudi: s.dudi, dudiNama: d ? d.nama : (s.dudi || '-'),
      bs: nama[s.bs] || '-', bi: nama[s.bi] || '-', rekap: r, akhir: nilaiAkhir_(n), nilai: n ? ASPEK.reduce(function (o, k) { o[k[0]] = n[k[0]]; return o; }, {}) : null };
  });
  var isi = {};
  aktif.forEach(function (s) { isi[s.dudi] = (isi[s.dudi] || 0) + 1; });
  var perHari = [], t = kerja.slice(-14);
  t.forEach(function (tg) {
    perHari.push({ tanggal: tg, jurnal: jurnal.filter(function (j) { return j.tanggal === tg; }).length,
      verif: jurnal.filter(function (j) { return j.tanggal === tg && j.status === 'Diverifikasi'; }).length });
  });
  return {
    sekolah: cfg.nama_sekolah || '', alamat: cfg.alamat || '', program: cfg.program || '', mulai: cfg.mulai || '', selesai: cfg.selesai || '',
    hariIni: hari, kkm: Number(cfg.kkm) || 75, kepala: cfg.kepala_sekolah || '', pokja: cfg.ketua_pokja || '', aspek: ASPEK.map(function (a) { return { kunci: a[0], nama: a[1] }; }),
    angka: {
      siswa: aktif.length, dudi: dudi.filter(function (d) { return d.aktif; }).length, hariKerja: kerja.length,
      totalHariKerja: tanggalKerja_(cfg, cfg.selesai || hari).length,
      jurnalHariIni: jurnal.filter(function (j) { return j.tanggal === hari; }).length,
      menunggu: jurnal.filter(function (j) { return j.status === 'Menunggu'; }).length,
      revisi: jurnal.filter(function (j) { return j.status === 'Revisi'; }).length,
      belumPenempatan: aktif.filter(function (s) { return !s.dudi; }).length,
      sudahNilai: baris.filter(function (b) { return b.akhir && b.akhir.rata > 0; }).length,
      rataHadir: baris.length ? Math.round(baris.reduce(function (a, b) { return a + b.rekap.persen; }, 0) / baris.length) : 0,
    },
    perHari: perHari,
    siswa: baris.sort(function (a, b) { return a.kelas.localeCompare(b.kelas) || a.nama.localeCompare(b.nama); }),
    dudi: dudi.map(function (d) {
      var di = aktif.filter(function (s) { return s.dudi === d.kode; });
      return { kode: d.kode, nama: d.nama, bidang: d.bidang, alamat: d.alamat, kota: d.kota, kuota: d.kuota, aktif: d.aktif, terisi: isi[d.kode] || 0,
        hadir: di.length ? Math.round(di.reduce(function (a, s) { return a + rekap_(cfg, s.nis, jurnal, kerja).persen; }, 0) / di.length) : 0 };
    }),
    pembimbing: bimb.map(function (b) {
      var as = aktif.filter(function (s) { return b.jenis === 'Industri' ? s.bi === b.kode : s.bs === b.kode; });
      return { kode: b.kode, nama: b.nama, jenis: b.jenis, dudi: b.dudi, wa: b.wa, aktif: b.aktif, siswa: as.length,
        antri: jurnal.filter(function (j) { return as.some(function (s) { return s.nis === j.nis; }) && j.status === 'Menunggu'; }).length };
    }),
  };
}

function simpanDudi(token, data) {
  cekAdmin_(token);
  data = data || {};
  var kode = bersih_(data.kode, 10).toUpperCase(), nama = bersih_(data.nama, 80), kuota = Math.round(Number(data.kuota));
  if (!/^[A-Z0-9\-]{2,10}$/.test(kode)) throw new Error('Kode DUDI hanya huruf besar, angka, atau strip (2-10 karakter).');
  if (nama.length < 3) throw new Error('Isi nama perusahaan / instansi.');
  if (!(kuota >= 1 && kuota <= 500)) throw new Error('Kuota 1 - 500 siswa.');
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.dudi), lama = bacaDudi_(true).filter(function (d) { return d.kode === kode; })[0];
  if (lama) {
    var terisi = bacaSiswa_().filter(function (s) { return s.status === 'Aktif' && s.dudi === kode; }).length;
    if (kuota < terisi) throw new Error('Sudah ada ' + terisi + ' siswa ditempatkan, kuota tidak boleh lebih kecil.');
  }
  var baris = [kode, nama, bersih_(data.bidang, 60), bersih_(data.alamat, 150), bersih_(data.kota, 40), String(kuota), data.aktif === false ? 'TIDAK' : 'YA'];
  if (lama) sh.getRange(lama.baris, 1, 1, KOL_DUDI.length).setNumberFormat('@').setValues([baris]);
  else sh.getRange(sh.getLastRow() + 1, 1, 1, KOL_DUDI.length).setNumberFormat('@').setValues([baris]);
  SpreadsheetApp.flush();
  return { kode: kode, baru: !lama };
}

function simpanPembimbing(token, data) {
  cekAdmin_(token);
  data = data || {};
  var kode = bersih_(data.kode, 10).toUpperCase(), nama = bersih_(data.nama, 60), jenis = JENIS_B.indexOf(data.jenis) >= 0 ? data.jenis : 'Sekolah';
  var dudi = bersih_(data.dudi, 10).toUpperCase(), wa = hp_(data.wa);
  if (!/^[A-Z0-9\-]{2,10}$/.test(kode)) throw new Error('Kode pembimbing hanya huruf besar, angka, atau strip (2-10 karakter).');
  if (nama.length < 3) throw new Error('Isi nama pembimbing.');
  if (wa && !/^62\d{8,13}$/.test(wa)) throw new Error('Nomor WhatsApp tidak valid.');
  if (jenis === 'Industri') {
    if (!dudi) throw new Error('Pembimbing industri harus terhubung ke satu DUDI.');
    if (!bacaDudi_(true).some(function (d) { return d.kode === dudi; })) throw new Error('Kode DUDI tidak ditemukan.');
  } else dudi = '';
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = SpreadsheetApp.getActive().getSheetByName(SH.bimb), lama = bacaBimbingan_().filter(function (b) { return b.kode === kode; })[0];
    if (lama) {
      sh.getRange(lama.baris, 1, 1, 3).setValues([[kode, nama, jenis]]);
      sh.getRange(lama.baris, 5, 1, 3).setValues([[dudi, wa, data.aktif === false ? 'TIDAK' : 'YA']]);
      SpreadsheetApp.flush();
      return { kode: kode, baru: false };
    }
    var pin = pinAcak_();
    sh.getRange(sh.getLastRow() + 1, 1, 1, KOL_BIMB.length).setNumberFormat('@').setValues([[kode, nama, jenis, hashPin_(kode, pin), dudi, wa, 'YA']]);
    SpreadsheetApp.flush();
    return { kode: kode, baru: true, pin: pin };
  } finally {
    lock.releaseLock();
  }
}

/** Tambah/ubah siswa sekaligus penempatan DUDI. Kuota DUDI dicek di dalam LockService. */
function simpanSiswa(token, data) {
  cekAdmin_(token);
  data = data || {};
  var nis = bersih_(data.nis, 20), nama = bersih_(data.nama, 60), kelas = bersih_(data.kelas, 20).toUpperCase();
  var dudi = bersih_(data.dudi, 10).toUpperCase(), bs = bersih_(data.bs, 10).toUpperCase(), bi = bersih_(data.bi, 10).toUpperCase(), wa = hp_(data.wa);
  var status = ['Aktif', 'Selesai', 'Batal'].indexOf(data.status) >= 0 ? data.status : 'Aktif';
  if (!/^[0-9A-Za-z.\-]{3,20}$/.test(nis)) throw new Error('NIS hanya huruf, angka, titik, atau strip (3-20 karakter).');
  if (nama.length < 3) throw new Error('Isi nama siswa.');
  if (!kelas) throw new Error('Isi kelas, misal XII-TKJ-1.');
  if (wa && !/^62\d{8,13}$/.test(wa)) throw new Error('Nomor WhatsApp tidak valid.');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var semua = bacaSiswa_(), lama = semua.filter(function (s) { return s.nis === nis; })[0];
    if (dudi) {
      var d = bacaDudi_(true).filter(function (x) { return x.kode === dudi; })[0];
      if (!d) throw new Error('Kode DUDI tidak ditemukan.');
      if (!d.aktif) throw new Error('DUDI ' + d.nama + ' sedang tidak aktif.');
      var terisi = semua.filter(function (s) { return s.status === 'Aktif' && s.dudi === dudi && s.nis !== nis; }).length;
      if (status === 'Aktif' && terisi >= d.kuota) throw new Error('Kuota ' + d.nama + ' sudah penuh (' + d.kuota + ' siswa).');
    }
    if (bi) {
      var pi = bacaBimbingan_().filter(function (b) { return b.kode === bi; })[0];
      if (!pi || pi.jenis !== 'Industri') throw new Error('Pembimbing industri tidak ditemukan.');
      if (dudi && pi.dudi !== dudi) throw new Error('Pembimbing industri tidak terdaftar di DUDI tersebut.');
    }
    if (bs && !bacaBimbingan_().some(function (b) { return b.kode === bs && b.jenis === 'Sekolah'; })) throw new Error('Pembimbing sekolah tidak ditemukan.');
    var sh = SpreadsheetApp.getActive().getSheetByName(SH.siswa);
    if (lama) {
      sh.getRange(lama.baris, 1, 1, 3).setValues([[nis, nama, kelas]]);
      sh.getRange(lama.baris, 5, 1, 5).setValues([[dudi, bs, bi, wa, status]]);
      SpreadsheetApp.flush();
      return { nis: nis, baru: false };
    }
    var pin = pinAcak_();
    sh.getRange(sh.getLastRow() + 1, 1, 1, KOL_SISWA.length).setNumberFormat('@').setValues([[nis, nama, kelas, hashPin_(nis, pin), dudi, bs, bi, wa, status]]);
    SpreadsheetApp.flush();
    return { nis: nis, baru: true, pin: pin };
  } finally {
    lock.releaseLock();
  }
}

/** Reset PIN siswa atau pembimbing; PIN baru ditampilkan sekali. */
function resetPin(token, jenis, kode) {
  cekAdmin_(token);
  var siswa = jenis === 'siswa';
  var kunci = String(kode || '').trim();
  var o = siswa ? bacaSiswa_().filter(function (x) { return x.nis === kunci; })[0]
    : bacaBimbingan_().filter(function (x) { return x.kode === kunci.toUpperCase(); })[0];
  if (!o) throw new Error('Akun tidak ditemukan.');
  var pin = pinAcak_();
  SpreadsheetApp.getActive().getSheetByName(siswa ? SH.siswa : SH.bimb).getRange(o.baris, 4).setValue(hashPin_(siswa ? o.nis : o.kode, pin));
  SpreadsheetApp.flush();
  return { kode: siswa ? o.nis : o.kode, nama: o.nama, pin: pin, wa: o.wa };
}

/** Data sertifikat / rekap nilai PKL satu siswa (dicetak dari browser). */
function sertifikat(token, nis) {
  cekAdmin_(token);
  var cfg = bacaPengaturan_(), s = bacaSiswa_().filter(function (x) { return x.nis === String(nis || '').trim(); })[0];
  if (!s) throw new Error('Siswa tidak ditemukan.');
  var n = bacaNilai_().filter(function (x) { return x.nis === s.nis; })[0];
  if (!n) throw new Error('Nilai dari pembimbing industri belum masuk.');
  // hari kerja yang sudah berjalan (sama seperti panel lain) agar persentasenya konsisten
  var jurnal = bacaJurnal_(), kerja = tanggalKerja_(cfg);
  var d = bacaDudi_(true).filter(function (x) { return x.kode === s.dudi; })[0] || {};
  var bimb = {};
  bacaBimbingan_().forEach(function (b) { bimb[b.kode] = b.nama; });
  var akhir = nilaiAkhir_(n), kkm = Number(cfg.kkm) || 75;
  return {
    sekolah: cfg.nama_sekolah || '', alamat: cfg.alamat || '', program: cfg.program || '', mulai: cfg.mulai || '', selesai: cfg.selesai || '',
    kepala: cfg.kepala_sekolah || '', pokja: cfg.ketua_pokja || '', hariIni: hariIni_(), kkm: kkm,
    nis: s.nis, nama: s.nama, kelas: s.kelas, dudi: d.nama || s.dudi, bidang: d.bidang || '', kota: d.kota || '',
    pembimbing: { sekolah: bimb[s.bs] || '-', industri: bimb[s.bi] || '-' },
    rekap: rekap_(cfg, s.nis, jurnal, kerja),
    aspek: ASPEK.map(function (k) { return { nama: k[1], nilai: n[k[0]] }; }),
    catatan: n.catatan, akhir: akhir, lulus: akhir.rata >= kkm,
    nomor: '423/' + (Math.floor(Math.random() * 900) + 100) + '/PKL/' + new Date().getFullYear(),
  };
}

function eksporJurnal(token) {
  cekAdmin_(token);
  var sel = function (v) { var s = String(v == null ? '' : v); if (/^[=+\-@\t\r]/.test(s)) s = "'" + s; return '"' + s.replace(/"/g, '""') + '"'; };
  var siswa = {}, dudi = {}, bimb = {};
  bacaSiswa_().forEach(function (s) { siswa[s.nis] = s; });
  bacaDudi_(true).forEach(function (d) { dudi[d.kode] = d.nama; });
  bacaBimbingan_().forEach(function (b) { bimb[b.kode] = b.nama; });
  var out = [['ID', 'Tanggal', 'NIS', 'Nama', 'Kelas', 'DUDI', 'Kehadiran', 'Jam Masuk', 'Jam Pulang', 'Kegiatan', 'Kendala', 'Status', 'Catatan Pembimbing', 'Verifikator'].map(sel).join(';')];
  bacaJurnal_().forEach(function (j) {
    var s = siswa[j.nis] || {};
    out.push([j.id, j.tanggal, j.nis, s.nama || '', s.kelas || '', dudi[s.dudi] || s.dudi || '', j.hadir, j.masuk, j.pulang, j.kegiatan, j.kendala, j.status, j.catatan, bimb[j.verifikator] || j.verifikator].map(sel).join(';'));
  });
  return out.join('\r\n');
}

// ========================= Data contoh =========================

function buatDataContoh() {
  setup();
  var ss = SpreadsheetApp.getActive(), s = 17;
  var rnd = function (n) { s = (Math.imul(s, 1103515245) + 12345) >>> 0; return (s >>> 8) % n; };
  var shD = ss.getSheetByName(SH.dudi), shB = ss.getSheetByName(SH.bimb), shS = ss.getSheetByName(SH.siswa), shJ = ss.getSheetByName(SH.jurnal), shN = ss.getSheetByName(SH.nilai);
  if (shS.getLastRow() >= 2) return 'Data contoh sudah ada.';
  var cfg = bacaPengaturan_();

  var dudi = [
    ['DU01', 'PT Sinar Digital Nusantara', 'Software House', 'Jl. Pemuda No. 112', 'Semarang', 6],
    ['DU02', 'CV Karya Teknik Mandiri', 'Bengkel & Manufaktur', 'Jl. Raya Kaligawe Km 5', 'Semarang', 5],
    ['DU03', 'Hotel Grand Mataram', 'Perhotelan', 'Jl. Pandanaran No. 20', 'Semarang', 4],
    ['DU04', 'Dinas Komunikasi & Informatika', 'Instansi Pemerintah', 'Jl. Pemuda No. 148', 'Semarang', 5],
    ['DU05', 'PT Jaya Elektrindo', 'Kelistrikan Industri', 'Kawasan Industri Terboyo', 'Semarang', 4],
    ['DU06', 'Studio Kreatif Warna', 'Desain Grafis & Percetakan', 'Jl. Sultan Agung No. 33', 'Semarang', 4],
    ['DU07', 'Klinik Sehat Bersama', 'Layanan Kesehatan', 'Jl. Majapahit No. 88', 'Semarang', 3],
    ['DU08', 'Toko Komputer Mitra Jaya', 'Retail & Servis Komputer', 'Jl. MT Haryono No. 45', 'Semarang', 4],
  ];
  shD.getRange(2, 1, dudi.length, KOL_DUDI.length).setNumberFormat('@').setValues(dudi.map(function (d) { return [d[0], d[1], d[2], d[3], d[4], String(d[5]), 'YA']; }));

  var bimb = [
    ['BS1', 'Sulistyo Hadi, S.Kom.', 'Sekolah', '', '6281234110001'], ['BS2', 'Rina Marlina, S.Pd.', 'Sekolah', '', '6281234110002'],
    ['BS3', 'Agung Prasetya, M.T.', 'Sekolah', '', '6281234110003'], ['BS4', 'Dewi Kusuma, S.Pd.', 'Sekolah', '', '6281234110004'],
    ['BI1', 'Rahmat Hidayat', 'Industri', 'DU01', '6281234220001'], ['BI2', 'Slamet Riyadi', 'Industri', 'DU02', '6281234220002'],
    ['BI3', 'Nur Aisyah', 'Industri', 'DU03', '6281234220003'], ['BI4', 'Budi Santoso', 'Industri', 'DU04', '6281234220004'],
    ['BI5', 'Eko Wijanarko', 'Industri', 'DU05', '6281234220005'], ['BI6', 'Lia Permatasari', 'Industri', 'DU06', '6281234220006'],
    ['BI7', 'dr. Anita Larasati', 'Industri', 'DU07', '6281234220007'], ['BI8', 'Hendra Gunawan', 'Industri', 'DU08', '6281234220008'],
  ];
  shB.getRange(2, 1, bimb.length, KOL_BIMB.length).setNumberFormat('@').setValues(bimb.map(function (b) { return [b[0], b[1], b[2], hashPin_(b[0], '246810'), b[3], b[4], 'YA']; }));

  var depan = ['Agus', 'Bayu', 'Candra', 'Dimas', 'Eko', 'Fajar', 'Galih', 'Hafid', 'Ilham', 'Johan', 'Krisna', 'Lukman', 'Maulana', 'Nanda', 'Oki', 'Putra', 'Rizal', 'Satria',
    'Anisa', 'Bunga', 'Cahya', 'Dinda', 'Elsa', 'Fira', 'Gina', 'Hesti', 'Intan', 'Jihan', 'Kiki', 'Lina', 'Mira', 'Nadia', 'Okta', 'Prita', 'Rara', 'Sinta'];
  var belakang = ['Pratama', 'Wibowo', 'Saputra', 'Ramadhan', 'Nugroho', 'Kurniawan', 'Maulida', 'Anggraini', 'Lestari', 'Safitri', 'Wulandari', 'Hidayat'];
  var kelas = ['XII-RPL-1', 'XII-TKJ-1', 'XII-TKR-1', 'XII-AKL-1'];
  var rowsS = [];
  for (var i = 0; i < 36; i++) {
    var d = dudi[i % dudi.length], bi = bimb.filter(function (b) { return b[3] === d[0]; })[0];
    var bs = bimb[i % 4];
    rowsS.push([String(2601 + i), depan[i % depan.length] + ' ' + belakang[(i * 5) % belakang.length], kelas[i % kelas.length],
      hashPin_(String(2601 + i), '135790'), d[0], bs[0], bi[0], '62813' + (41000000 + i * 7919), 'Aktif']);
  }
  // batasi sesuai kuota DUDI
  var hitung = {};
  rowsS = rowsS.filter(function (r) {
    var k = r[4], kuota = dudi.filter(function (d) { return d[0] === k; })[0][5];
    hitung[k] = (hitung[k] || 0) + 1;
    return hitung[k] <= kuota;
  });
  shS.getRange(2, 1, rowsS.length, KOL_SISWA.length).setNumberFormat('@').setValues(rowsS);

  var kegiatan = {
    'Software House': ['Membuat halaman login dengan Laravel dan Bootstrap', 'Memperbaiki bug validasi form pendaftaran', 'Belajar struktur database relasional bersama pembimbing', 'Membuat API sederhana untuk data produk', 'Mengikuti daily standup lalu mengerjakan tiket CSS responsif', 'Testing fitur keranjang belanja dan mencatat hasilnya'],
    'Bengkel & Manufaktur': ['Membantu bongkar pasang kepala silinder motor', 'Belajar membaca jangka sorong dan mikrometer', 'Merapikan dan mengelompokkan perkakas bengkel', 'Membantu proses pembubutan poros sesuai gambar kerja', 'Mengganti kampas rem dan menyetel ulang', 'Mencatat kebutuhan sparepart yang menipis'],
    'Perhotelan': ['Membantu menyiapkan kamar sesuai standar housekeeping', 'Belajar prosedur check-in tamu di front office', 'Melipat towel art dan merapikan linen', 'Membantu set-up ruang meeting untuk 30 orang', 'Mendampingi senior melayani telepon reservasi', 'Mengecek kelengkapan amenities tiap kamar'],
    'Instansi Pemerintah': ['Menginput surat masuk ke buku agenda digital', 'Membantu scanning arsip tahun lalu', 'Mendampingi staf mengelola media sosial dinas', 'Membuat desain poster layanan publik', 'Merekap data pengunjung layanan informasi', 'Membantu menyiapkan bahan rapat koordinasi'],
    'Kelistrikan Industri': ['Belajar membaca wiring diagram panel kontrol', 'Membantu merakit panel distribusi 3 fasa', 'Mengukur tegangan dan arus pada motor induksi', 'Merapikan kabel sesuai standar keselamatan', 'Mendampingi teknisi maintenance rutin', 'Mencatat hasil pemeriksaan grounding'],
    'Desain Grafis & Percetakan': ['Membuat desain feed Instagram untuk klien', 'Belajar setting file siap cetak (CMYK & bleed)', 'Membantu proses laminasi dan finishing', 'Revisi desain banner sesuai masukan klien', 'Memotret produk untuk katalog', 'Mengatur layout brosur 3 lipat'],
    'Layanan Kesehatan': ['Membantu registrasi pasien di bagian pendaftaran', 'Merapikan rekam medis sesuai nomor urut', 'Belajar prosedur cuci tangan dan APD', 'Mendampingi perawat menyiapkan alat tindakan', 'Menginput data kunjungan harian', 'Membantu menjelaskan alur layanan ke pasien'],
    'Retail & Servis Komputer': ['Membantu instalasi ulang sistem operasi pelanggan', 'Membersihkan dan mengganti thermal paste laptop', 'Menginput stok barang masuk', 'Melayani pelanggan konsultasi spesifikasi PC', 'Merakit PC rakitan sesuai pesanan', 'Mengecek jaringan dan konfigurasi router'],
  };
  var kendala = ['', '', '', 'Masih bingung dengan istilah teknis, dibantu pembimbing', '', 'Peralatan terbatas sehingga bergantian dengan siswa lain', '', 'Koneksi internet sempat terputus', ''];
  var catatanVerif = ['Bagus, pertahankan.', 'Tulis kegiatan lebih rinci ya.', 'Sudah sesuai arahan.', '', 'Lanjutkan, jangan lupa catat hasil belajarnya.', ''];

  var kerja = tanggalKerja_(cfg, hariIni_()), rowsJ = [], rowsN = [];
  rowsS.forEach(function (r, idx) {
    var d = dudi.filter(function (x) { return x[0] === r[4]; })[0], pool = kegiatan[d[2]] || kegiatan['Software House'];
    var rajin = idx % 7 !== 0; // satu dari tujuh siswa agak jarang mengisi
    kerja.forEach(function (tgl, ti) {
      if (!rajin && rnd(3) === 0) return;
      if (tgl === hariIni_() && rnd(3) === 0) return; // hari ini sebagian belum mengisi
      var h = rnd(22) === 0 ? 'Sakit' : rnd(28) === 0 ? 'Izin' : 'Hadir';
      var masuk = h === 'Hadir' ? ('0' + (7 + rnd(2))).slice(-2) + ':' + ['00', '15', '30', '45'][rnd(4)] : '';
      var pulang = h === 'Hadir' ? (15 + rnd(2)) + ':' + ['00', '30'][rnd(2)] : '';
      var umur = kerja.length - ti;
      var st = umur > 3 ? (rnd(14) === 0 ? 'Revisi' : 'Diverifikasi') : umur > 1 ? (rnd(3) ? 'Diverifikasi' : 'Menunggu') : 'Menunggu';
      var ket = st === 'Diverifikasi' ? catatanVerif[rnd(catatanVerif.length)] : st === 'Revisi' ? 'Kegiatan kurang rinci, mohon ditulis ulang.' : '';
      rowsJ.push(['JP-' + acakKode_(5), tgl, r[0], h, masuk, pulang, h === 'Hadir' ? pool[rnd(pool.length)] : 'Tidak masuk: ' + h,
        h === 'Hadir' ? kendala[rnd(kendala.length)] : '', st, ket, st === 'Menunggu' ? '' : r[6], st === 'Menunggu' ? '' : tgl + ' 16:30']);
    });
    // sebagian siswa sudah dinilai pembimbing industri
    if (idx % 3 !== 2) {
      var dasar = 78 + rnd(18);
      rowsN.push([r[0], String(Math.min(100, dasar + rnd(5))), String(Math.min(100, dasar + rnd(6) - 2)), String(Math.min(100, dasar + rnd(7) - 3)), String(Math.min(100, dasar + rnd(5))),
        ['Siswa disiplin dan cepat belajar.', 'Perlu meningkatkan inisiatif bertanya.', 'Kerja sama tim baik, hasil kerja rapi.', 'Sangat membantu tim selama PKL.'][rnd(4)], r[6], tambahHari_(hariIni_(), -1) + ' 15:00']);
    }
  });
  shJ.getRange(2, 1, rowsJ.length, KOL_JURNAL.length).setNumberFormat('@').setValues(rowsJ);
  if (rowsN.length) shN.getRange(2, 1, rowsN.length, KOL_NILAI.length).setNumberFormat('@').setValues(rowsN);
  SpreadsheetApp.flush();
  return rowsS.length + ' siswa, ' + dudi.length + ' DUDI, ' + bimb.length + ' pembimbing, dan ' + rowsJ.length + ' jurnal contoh dibuat. PIN siswa 135790, PIN pembimbing 246810.';
}
