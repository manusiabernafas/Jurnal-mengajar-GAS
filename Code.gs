/**
 * Jurnal Mengajar — jadwal guru, jurnal harian, absensi siswa per jam, nilai, rekap, dan dashboard kepala sekolah.
 * Google Apps Script + Google Sheets. Dibuat oleh Papicode (papicode.id).
 *
 *   <url web app>             aplikasi guru (NIP + PIN)
 *   <url web app>?page=admin  dashboard kepala sekolah / operator (password)
 */

var SH = { cfg: 'Pengaturan', guru: 'Guru', siswa: 'Siswa', jadwal: 'Jadwal', jurnal: 'Jurnal', absen: 'Absensi', nilai: 'Nilai' };
var KOL_GURU = ['NIP', 'Nama', 'Mapel', 'No HP', 'PIN', 'Aktif'];
var KOL_SISWA = ['NIS', 'Nama', 'Kelas', 'L/P', 'Aktif'];
var KOL_JADWAL = ['Hari', 'Jam Ke', 'Kelas', 'Mapel', 'NIP'];
var KOL_JURNAL = ['ID', 'Tanggal', 'NIP', 'Kelas', 'Mapel', 'Jam Ke', 'Materi', 'Kegiatan', 'Catatan', 'Hadir', 'Dibuat'];
var KOL_ABSEN = ['ID Jurnal', 'Tanggal', 'Kelas', 'Mapel', 'NIS', 'Status'];
var KOL_NILAI = ['ID', 'Tanggal', 'NIP', 'Kelas', 'Mapel', 'Jenis', 'Judul', 'NIS', 'Nilai'];
var STATUS_ABSEN = ['H', 'S', 'I', 'A'];
var JENIS = ['Tugas', 'UH', 'PTS', 'PAS'];
var HARI = ['', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu', 'Minggu'];
var TZ = 'Asia/Jakarta';
var HURUF = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';

function doGet(e) {
  var p = (e && e.parameter) || {};
  var page = p.page === 'admin' ? 'Admin' : 'Index';
  var t = HtmlService.createTemplateFromFile(page);
  t.urlApp = ScriptApp.getService().getUrl();
  var cfg = bacaPengaturan_();
  return t.evaluate()
    .setTitle((page === 'Admin' ? 'Dashboard · ' : 'Jurnal Guru · ') + (cfg.nama_sekolah || 'Sekolah'))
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
      ['nama_sekolah', 'SMP Negeri 2 Wonosobo', 'Tampil di aplikasi dan rekap'],
      ['tahun_ajaran', '2026/2027', ''],
      ['semester', 'Ganjil', 'Ganjil / Genap'],
      ['jam_pelajaran', '07:00-07:40,07:40-08:20,08:20-09:00,09:15-09:55,09:55-10:35,10:35-11:15,11:30-12:10,12:10-12:50', 'Jam ke-1, ke-2, dst. Pisahkan koma'],
      ['kkm', '75', 'Kriteria ketuntasan minimal'],
      ['bobot_nilai', 'Tugas:30,UH:30,PTS:20,PAS:20', 'Bobot nilai akhir (%)'],
      ['batas_isi_hari', '3', 'Jurnal boleh diisi sampai sekian hari setelah jam mengajar'],
      ['password_admin', 'admin123', 'WAJIB DIGANTI. Untuk ?page=admin'],
    ];
    cfg.getRange(1, 1, isi.length, 3).setNumberFormat('@').setValues(isi);
    cfg.getRange('A1:C1').setFontWeight('bold').setBackground('#2f5597').setFontColor('#ffffff');
    cfg.setFrozenRows(1);
  }
  [[SH.guru, KOL_GURU], [SH.siswa, KOL_SISWA], [SH.jadwal, KOL_JADWAL], [SH.jurnal, KOL_JURNAL], [SH.absen, KOL_ABSEN], [SH.nilai, KOL_NILAI]].forEach(function (h) {
    var sh = ss.getSheetByName(h[0]) || ss.insertSheet(h[0]);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, h[1].length).setValues([h[1]]).setFontWeight('bold').setBackground('#2f5597').setFontColor('#ffffff');
      sh.setFrozenRows(1);
    }
  });
  ss.getSheetByName(SH.guru).getRange('A:F').setNumberFormat('@');
  ss.getSheetByName(SH.siswa).getRange('A:E').setNumberFormat('@');
  ss.getSheetByName(SH.jadwal).getRange('B:E').setNumberFormat('@');
  ss.getSheetByName(SH.jurnal).getRange('A:I').setNumberFormat('@');
  ss.getSheetByName(SH.jurnal).getRange('K:K').setNumberFormat('@');
  ss.getSheetByName(SH.absen).getRange('A:F').setNumberFormat('@');
  ss.getSheetByName(SH.nilai).getRange('A:H').setNumberFormat('@');
  rahasia_();
  return 'Setup selesai. Isi Guru, Siswa, dan Jadwal, lalu Deploy sebagai Web app.';
}

// ========================= Data =========================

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
  return sh.getRange(2, 1, sh.getLastRow() - 1, kol.length).getValues().map(function (r, i) { var o = { baris: i + 2 }; r.forEach(function (v, j) { o[j] = v; }); return o; });
}

function bacaGuru_() { return baca_(SH.guru, KOL_GURU).map(function (r) { return { baris: r.baris, nip: teks_(r[0]), nama: teks_(r[1]), mapel: teks_(r[2]), hp: teks_(r[3]), pin: teks_(r[4]), aktif: String(r[5]).toUpperCase() !== 'TIDAK' }; }).filter(function (g) { return g.nip && g.nama; }); }
function bacaSiswa_() { return baca_(SH.siswa, KOL_SISWA).map(function (r) { return { nis: teks_(r[0]), nama: teks_(r[1]), kelas: teks_(r[2]), jk: teks_(r[3]), aktif: String(r[4]).toUpperCase() !== 'TIDAK' }; }).filter(function (s) { return s.nis && s.nama && s.aktif; }); }
function bacaJadwal_() { return baca_(SH.jadwal, KOL_JADWAL).map(function (r) { return { hari: Number(r[0]) || 0, jam: teks_(r[1]), kelas: teks_(r[2]), mapel: teks_(r[3]), nip: teks_(r[4]) }; }).filter(function (j) { return j.hari >= 1 && j.hari <= 7 && j.jam && j.kelas; }); }
function bacaJurnal_() {
  return baca_(SH.jurnal, KOL_JURNAL).map(function (r) {
    return { baris: r.baris, id: teks_(r[0]), tanggal: teks_(r[1]), nip: teks_(r[2]), kelas: teks_(r[3]), mapel: teks_(r[4]), jam: teks_(r[5]), materi: teks_(r[6]), kegiatan: teks_(r[7]), catatan: teks_(r[8]), hadir: Number(r[9]) || 0, dibuat: teks_(r[10]) };
  }).filter(function (j) { return j.id; });
}
function bacaAbsen_() { return baca_(SH.absen, KOL_ABSEN).map(function (r) { return { baris: r.baris, jurnal: teks_(r[0]), tanggal: teks_(r[1]), kelas: teks_(r[2]), mapel: teks_(r[3]), nis: teks_(r[4]), status: teks_(r[5]) }; }).filter(function (a) { return a.jurnal; }); }
function bacaNilai_() { return baca_(SH.nilai, KOL_NILAI).map(function (r) { return { baris: r.baris, id: teks_(r[0]), tanggal: teks_(r[1]), nip: teks_(r[2]), kelas: teks_(r[3]), mapel: teks_(r[4]), jenis: teks_(r[5]), judul: teks_(r[6]), nis: teks_(r[7]), nilai: r[8] === '' ? null : Number(r[8]) }; }).filter(function (n) { return n.id; }); }

function hariIni_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function tambahHari_(tgl, n) { return Utilities.formatDate(new Date(new Date(tgl + 'T12:00:00+07:00').getTime() + n * 86400000), TZ, 'yyyy-MM-dd'); }
function hariKe_(tgl) { return Number(Utilities.formatDate(new Date(tgl + 'T12:00:00+07:00'), TZ, 'u')); }
function tglValid_(t) { return /^\d{4}-\d{2}-\d{2}$/.test(String(t)) && tambahHari_(String(t), 0) === String(t); }
function bersih_(v, maks) { return String(v == null ? '' : v).replace(/[\u0000-\u0009\u000b-\u001f<>]/g, '').replace(/[ \t]+/g, ' ').trim().slice(0, maks); }
function acakKode_(n) { var s = ''; for (var i = 0; i < n; i++) s += HURUF.charAt(Math.floor(Math.random() * HURUF.length)); return s; }

function jamList_(cfg) { return String(cfg.jam_pelajaran || '').split(',').map(function (s) { return s.trim(); }).filter(String); }
/** "3-4" -> "08:20 - 09:55" berdasarkan daftar jam pelajaran. */
function waktuJam_(jamKe, cfg) {
  var l = jamList_(cfg), p = String(jamKe).split('-').map(Number), a = l[p[0] - 1], b = l[(p[1] || p[0]) - 1];
  return a && b ? a.split('-')[0] + ' - ' + b.split('-')[1] : '';
}
function bobot_(cfg) {
  var o = {}; String(cfg.bobot_nilai || '').split(',').forEach(function (x) { var p = x.split(':'); if (JENIS.indexOf(p[0].trim()) >= 0) o[p[0].trim()] = Number(p[1]) || 0; });
  if (!Object.keys(o).length) o = { Tugas: 30, UH: 30, PTS: 20, PAS: 20 };
  return o;
}

/** Nilai akhir berbobot; jenis yang belum ada nilainya tidak ikut dihitung (bobot dinormalkan). */
function nilaiAkhir_(perJenis, bobot) {
  var tot = 0, w = 0;
  Object.keys(bobot).forEach(function (j) { var v = perJenis[j]; if (v && v.length) { tot += bobot[j] * v.reduce(function (a, b) { return a + b; }, 0) / v.length; w += bobot[j]; } });
  return w ? Math.round(tot / w * 10) / 10 : null;
}

// ========================= Token =========================

function rahasia_() {
  var props = PropertiesService.getScriptProperties(), r = props.getProperty('RAHASIA');
  if (!r) { r = Utilities.getUuid() + Utilities.getUuid(); props.setProperty('RAHASIA', r); }
  return r;
}
function tanda_(isi, extra) { return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(isi + '|' + extra, rahasia_())); }
function hashPin_(nip, pin) { return 'h:' + tanda_('pin', nip + ':' + pin); }

/** Guru masuk dengan NIP + PIN. Token ikut menandatangani hash PIN: ganti PIN = sesi lama batal. */
function masukGuru(nip, pin) {
  nip = String(nip || '').replace(/\s/g, ''); pin = String(pin || '').trim();
  var cache = CacheService.getScriptCache(), kc = 'gagal_g_' + nip.slice(0, 24), n = Number(cache.get(kc) || 0);
  if (n >= 5) throw new Error('Terlalu banyak percobaan. Coba lagi 15 menit lagi.');
  var g = bacaGuru_().filter(function (x) { return x.nip === nip && x.aktif; })[0];
  if (!g || !g.pin || g.pin !== hashPin_(nip, pin)) { cache.put(kc, String(n + 1), 900); throw new Error('NIP atau PIN salah.'); }
  cache.remove(kc);
  var isi = 'guru.' + nip + '.' + (Date.now() + 10 * 3600000);
  return isi + '.' + tanda_(isi, g.pin);
}

function cekGuru_(token) {
  var b = String(token || '').split('.');
  if (b.length !== 4 || b[0] !== 'guru') throw new Error('Sesi tidak valid. Silakan masuk lagi.');
  var g = bacaGuru_().filter(function (x) { return x.nip === b[1] && x.aktif; })[0];
  if (!g || tanda_(b[0] + '.' + b[1] + '.' + b[2], g.pin) !== b[3]) throw new Error('Sesi tidak valid. Silakan masuk lagi.');
  if (Number(b[2]) < Date.now()) throw new Error('Sesi berakhir. Silakan masuk lagi.');
  return g;
}

function gantiPin(token, lama, baru) {
  var g = cekGuru_(token);
  if (g.pin !== hashPin_(g.nip, String(lama || ''))) throw new Error('PIN lama salah.');
  if (!/^\d{4,6}$/.test(String(baru || ''))) throw new Error('PIN baru harus 4-6 angka.');
  SpreadsheetApp.getActive().getSheetByName(SH.guru).getRange(g.baris, 5).setValue(hashPin_(g.nip, String(baru)));
  return masukGuru(g.nip, baru);
}

// ========================= Guru =========================

/** Kelas + mapel yang diajar guru ini (dari jadwal). Dipakai untuk membatasi akses. */
function ajar_(nip) {
  var o = {};
  bacaJadwal_().forEach(function (j) { if (j.nip === nip) o[j.kelas + '|' + j.mapel] = { kelas: j.kelas, mapel: j.mapel }; });
  return Object.keys(o).sort().map(function (k) { return o[k]; });
}

function getBeranda(token, tanggal) {
  var g = cekGuru_(token), cfg = bacaPengaturan_(), hari = hariIni_();
  tanggal = tglValid_(tanggal) && tanggal <= hari ? tanggal : hari;
  var hk = hariKe_(tanggal), jurnal = bacaJurnal_().filter(function (j) { return j.nip === g.nip; }), siswa = bacaSiswa_();
  var slot = bacaJadwal_().filter(function (j) { return j.nip === g.nip && j.hari === hk; }).sort(function (a, b) { return parseInt(a.jam) - parseInt(b.jam); }).map(function (j) {
    var sudah = jurnal.filter(function (x) { return x.tanggal === tanggal && x.kelas === j.kelas && x.jam === j.jam; })[0];
    return { jam: j.jam, waktu: waktuJam_(j.jam, cfg), kelas: j.kelas, mapel: j.mapel, siswa: siswa.filter(function (s) { return s.kelas === j.kelas; }).length, jurnal: sudah ? { id: sudah.id, materi: sudah.materi, hadir: sudah.hadir } : null };
  });
  // Jadwal minggu ini yang belum diisi (sampai batas hari)
  var batas = Math.max(0, Number(cfg.batas_isi_hari) || 3), belum = [];
  for (var i = 1; i <= batas; i++) {
    var t = tambahHari_(hari, -i), h = hariKe_(t);
    bacaJadwal_().filter(function (j) { return j.nip === g.nip && j.hari === h; }).forEach(function (j) {
      if (!jurnal.some(function (x) { return x.tanggal === t && x.kelas === j.kelas && x.jam === j.jam; })) belum.push({ tanggal: t, jam: j.jam, kelas: j.kelas, mapel: j.mapel });
    });
  }
  var minggu = tambahHari_(hari, -(hariKe_(hari) - 1));
  return {
    guru: { nip: g.nip, nama: g.nama, mapel: g.mapel }, sekolah: cfg.nama_sekolah || 'Sekolah', ta: cfg.tahun_ajaran || '', semester: cfg.semester || '',
    hariIni: hari, tanggal: tanggal, hariNama: HARI[hk], slot: slot, belum: belum, ajar: ajar_(g.nip), jenis: JENIS, kkm: Number(cfg.kkm) || 75,
    angka: {
      jurnalMinggu: jurnal.filter(function (j) { return j.tanggal >= minggu; }).length,
      jurnalTotal: jurnal.length,
      jamMinggu: bacaJadwal_().filter(function (j) { return j.nip === g.nip; }).length,
    },
    riwayat: jurnal.sort(function (a, b) { return a.tanggal === b.tanggal ? parseInt(b.jam) - parseInt(a.jam) : (a.tanggal < b.tanggal ? 1 : -1); }).slice(0, 15)
      .map(function (j) { return { id: j.id, tanggal: j.tanggal, jam: j.jam, kelas: j.kelas, mapel: j.mapel, materi: j.materi, hadir: j.hadir }; }),
  };
}

/** Data untuk form jurnal: daftar siswa + absen yang sudah tersimpan (jika mengedit). */
function getFormJurnal(token, tanggal, kelas, jam) {
  var g = cekGuru_(token);
  var j = cekSlot_(g, tanggal, kelas, jam);
  var ada = bacaJurnal_().filter(function (x) { return x.tanggal === tanggal && x.kelas === kelas && x.jam === jam; })[0];
  var abs = {}; if (ada) bacaAbsen_().forEach(function (a) { if (a.jurnal === ada.id) abs[a.nis] = a.status; });
  // Status siswa di jam sebelumnya hari ini (membantu: yang sakit pagi biasanya masih sakit)
  var pagi = {};
  bacaAbsen_().forEach(function (a) { if (a.tanggal === tanggal && a.kelas === kelas && a.status !== 'H' && (!ada || a.jurnal !== ada.id)) pagi[a.nis] = a.status; });
  return {
    tanggal: tanggal, kelas: kelas, jam: jam, mapel: j.mapel, waktu: waktuJam_(jam, bacaPengaturan_()),
    jurnal: ada ? { id: ada.id, materi: ada.materi, kegiatan: ada.kegiatan, catatan: ada.catatan } : null,
    siswa: bacaSiswa_().filter(function (s) { return s.kelas === kelas; }).sort(function (a, b) { return a.nama.localeCompare(b.nama); })
      .map(function (s) { return { nis: s.nis, nama: s.nama, jk: s.jk, status: abs[s.nis] || pagi[s.nis] || 'H', dariJamLain: !abs[s.nis] && !!pagi[s.nis] }; }),
  };
}

function cekSlot_(g, tanggal, kelas, jam) {
  var cfg = bacaPengaturan_(), hari = hariIni_(), batas = Math.max(0, Number(cfg.batas_isi_hari) || 3);
  if (!tglValid_(tanggal)) throw new Error('Tanggal tidak valid.');
  if (tanggal > hari) throw new Error('Jurnal belum bisa diisi untuk tanggal yang akan datang.');
  if (tanggal < tambahHari_(hari, -batas)) throw new Error('Jurnal hanya bisa diisi paling lambat ' + batas + ' hari setelah mengajar. Hubungi operator.');
  var j = bacaJadwal_().filter(function (x) { return x.nip === g.nip && x.hari === hariKe_(tanggal) && x.kelas === kelas && x.jam === jam; })[0];
  if (!j) throw new Error('Tidak ada jadwal mengajar ' + kelas + ' jam ke-' + bersih_(jam, 6) + ' pada ' + HARI[hariKe_(tanggal)] + '.');
  return j;
}

function simpanJurnal(token, data) {
  var g = cekGuru_(token);
  data = data || {};
  var tanggal = String(data.tanggal || ''), kelas = String(data.kelas || ''), jam = String(data.jam || '');
  var j = cekSlot_(g, tanggal, kelas, jam);
  var materi = bersih_(data.materi, 200), keg = bersih_(data.kegiatan, 600), cat = bersih_(data.catatan, 400);
  if (materi.length < 3) throw new Error('Isi materi yang diajarkan.');
  var siswa = bacaSiswa_().filter(function (s) { return s.kelas === kelas; }), absen = data.absen || {};
  var rows = siswa.map(function (s) { var st = String(absen[s.nis] || 'H').toUpperCase(); return STATUS_ABSEN.indexOf(st) >= 0 ? st : 'H'; });
  var hadir = rows.filter(function (s) { return s === 'H'; }).length;
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var ss = SpreadsheetApp.getActive(), shJ = ss.getSheetByName(SH.jurnal), shA = ss.getSheetByName(SH.absen), kini = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm');
    var ada = bacaJurnal_().filter(function (x) { return x.tanggal === tanggal && x.kelas === kelas && x.jam === jam; })[0], id;
    if (ada) {
      if (ada.nip !== g.nip) throw new Error('Jurnal jam ini sudah diisi guru lain.');
      id = ada.id;
      shJ.getRange(ada.baris, 7, 1, 5).setValues([[materi, keg, cat, String(hadir), kini]]);
      // Hapus absen lama jurnal ini (dari bawah agar nomor baris tidak bergeser)
      bacaAbsen_().filter(function (a) { return a.jurnal === id; }).sort(function (a, b) { return b.baris - a.baris; }).forEach(function (a) { shA.deleteRow(a.baris); });
    } else {
      id = 'JR-' + acakKode_(6);
      shJ.getRange(shJ.getLastRow() + 1, 1, 1, KOL_JURNAL.length).setNumberFormat('@').setValues([[id, tanggal, g.nip, kelas, j.mapel, jam, materi, keg, cat, String(hadir), kini]]);
    }
    if (siswa.length) shA.getRange(shA.getLastRow() + 1, 1, siswa.length, KOL_ABSEN.length).setNumberFormat('@').setValues(siswa.map(function (s, i) { return [id, tanggal, kelas, j.mapel, s.nis, rows[i]]; }));
    SpreadsheetApp.flush();
    return { id: id, hadir: hadir, total: siswa.length, sakit: rows.filter(function (s) { return s === 'S'; }).length, izin: rows.filter(function (s) { return s === 'I'; }).length, alpa: rows.filter(function (s) { return s === 'A'; }).length, edit: !!ada };
  } finally {
    lock.releaseLock();
  }
}

function boleh_(g, kelas, mapel) {
  if (!ajar_(g.nip).some(function (a) { return a.kelas === kelas && a.mapel === mapel; })) throw new Error('Kamu tidak mengajar ' + mapel + ' di kelas ' + kelas + '.');
}

/** Lembar nilai: satu penilaian (jenis + judul) untuk satu kelas-mapel. */
function getLembarNilai(token, kelas, mapel, jenis, judul) {
  var g = cekGuru_(token); boleh_(g, kelas, mapel);
  var ada = {}; bacaNilai_().forEach(function (n) { if (n.kelas === kelas && n.mapel === mapel && n.jenis === jenis && n.judul === judul) ada[n.nis] = n.nilai; });
  var daftar = {};
  bacaNilai_().forEach(function (n) { if (n.kelas === kelas && n.mapel === mapel) daftar[n.jenis + '|' + n.judul] = { jenis: n.jenis, judul: n.judul, tanggal: n.tanggal }; });
  return {
    kelas: kelas, mapel: mapel, jenis: jenis, judul: judul,
    penilaian: Object.keys(daftar).map(function (k) { return daftar[k]; }).sort(function (a, b) { return a.tanggal < b.tanggal ? 1 : -1; }),
    siswa: bacaSiswa_().filter(function (s) { return s.kelas === kelas; }).sort(function (a, b) { return a.nama.localeCompare(b.nama); }).map(function (s) { return { nis: s.nis, nama: s.nama, nilai: ada[s.nis] == null ? '' : ada[s.nis] }; }),
  };
}

function simpanNilai(token, data) {
  var g = cekGuru_(token);
  data = data || {};
  var kelas = String(data.kelas || ''), mapel = String(data.mapel || ''), jenis = String(data.jenis || ''), judul = bersih_(data.judul, 60);
  boleh_(g, kelas, mapel);
  if (JENIS.indexOf(jenis) < 0) throw new Error('Jenis penilaian tidak valid.');
  if (judul.length < 2) throw new Error('Isi judul penilaian, misal "Tugas 1: Teks Deskripsi".');
  var siswa = bacaSiswa_().filter(function (s) { return s.kelas === kelas; }), nilai = data.nilai || {}, rows = [];
  siswa.forEach(function (s) {
    var v = nilai[s.nis];
    if (v === '' || v == null) return;
    v = Number(String(v).replace(',', '.'));
    if (!(v >= 0 && v <= 100)) throw new Error('Nilai ' + s.nama + ' harus 0 - 100.');
    rows.push([s.nis, Math.round(v * 10) / 10]);
  });
  if (!rows.length) throw new Error('Isi minimal satu nilai.');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = SpreadsheetApp.getActive().getSheetByName(SH.nilai), hari = hariIni_();
    var lama = bacaNilai_().filter(function (n) { return n.kelas === kelas && n.mapel === mapel && n.jenis === jenis && n.judul === judul; });
    if (lama.some(function (n) { return n.nip !== g.nip; })) throw new Error('Penilaian dengan judul ini milik guru lain. Pakai judul berbeda.');
    lama.sort(function (a, b) { return b.baris - a.baris; }).forEach(function (n) { sh.deleteRow(n.baris); });
    var tgl = lama.length ? lama[0].tanggal : hari;
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, KOL_NILAI.length).setNumberFormat('@').setValues(rows.map(function (r) { return ['NL-' + acakKode_(6), tgl, g.nip, kelas, mapel, jenis, judul, r[0], r[1]]; }));
    SpreadsheetApp.flush();
    var arr = rows.map(function (r) { return r[1]; }), kkm = Number(bacaPengaturan_().kkm) || 75;
    return { jumlah: rows.length, rata: Math.round(arr.reduce(function (a, b) { return a + b; }, 0) / arr.length * 10) / 10, tuntas: arr.filter(function (v) { return v >= kkm; }).length };
  } finally {
    lock.releaseLock();
  }
}

/** Rekap kelas-mapel: kehadiran tiap siswa + nilai per jenis + nilai akhir berbobot + ketuntasan. */
function rekapKelas_(kelas, mapel) {
  var cfg = bacaPengaturan_(), kkm = Number(cfg.kkm) || 75, bobot = bobot_(cfg);
  var abs = bacaAbsen_().filter(function (a) { return a.kelas === kelas && (!mapel || a.mapel === mapel); }), nil = bacaNilai_().filter(function (n) { return n.kelas === kelas && (!mapel || n.mapel === mapel); });
  var pert = {}; abs.forEach(function (a) { pert[a.jurnal] = 1; });
  var siswa = bacaSiswa_().filter(function (s) { return s.kelas === kelas; }).sort(function (a, b) { return a.nama.localeCompare(b.nama); }).map(function (s) {
    var a = abs.filter(function (x) { return x.nis === s.nis; }), c = { H: 0, S: 0, I: 0, A: 0 };
    a.forEach(function (x) { c[x.status] = (c[x.status] || 0) + 1; });
    var pj = {}; nil.filter(function (n) { return n.nis === s.nis && n.nilai != null; }).forEach(function (n) { (pj[n.jenis] = pj[n.jenis] || []).push(n.nilai); });
    var rataJ = {}; Object.keys(pj).forEach(function (j) { rataJ[j] = Math.round(pj[j].reduce(function (x, y) { return x + y; }, 0) / pj[j].length * 10) / 10; });
    var na = nilaiAkhir_(pj, bobot);
    return { nis: s.nis, nama: s.nama, jk: s.jk, hadir: c, persen: a.length ? Math.round(c.H / a.length * 100) : null, nilai: rataJ, akhir: na, tuntas: na == null ? null : na >= kkm };
  });
  return { kelas: kelas, mapel: mapel, kkm: kkm, bobot: bobot, pertemuan: Object.keys(pert).length, siswa: siswa };
}

function getRekap(token, kelas, mapel) {
  var g = cekGuru_(token); boleh_(g, kelas, mapel);
  return rekapKelas_(kelas, mapel);
}

// ========================= Admin =========================

function masukAdmin(password) {
  var cache = CacheService.getScriptCache(), gagal = Number(cache.get('gagal_admin') || 0);
  if (gagal >= 8) throw new Error('Terlalu banyak percobaan. Tunggu 15 menit.');
  if (String(password || '') !== String(bacaPengaturan_().password_admin || '')) { cache.put('gagal_admin', String(gagal + 1), 900); throw new Error('Password salah.'); }
  cache.remove('gagal_admin');
  var isi = 'admin.' + (Date.now() + 12 * 3600000);
  return isi + '.' + tanda_(isi, bacaPengaturan_().password_admin);
}

/** Password ikut ditandatangani: mengganti password di sheet langsung membatalkan sesi lama. */
function cek_(token) {
  var b = String(token || '').split('.');
  if (b.length !== 3 || b[0] !== 'admin' || tanda_(b[0] + '.' + b[1], bacaPengaturan_().password_admin) !== b[2]) throw new Error('Sesi tidak valid. Silakan masuk lagi.');
  if (Number(b[1]) < Date.now()) throw new Error('Sesi berakhir. Silakan masuk lagi.');
}

/** Dashboard: keterisian jurnal (jadwal vs jurnal) per guru dalam rentang tanggal, absensi harian per kelas. */
function getDashboard(token, dari, sampai) {
  cek_(token);
  var cfg = bacaPengaturan_(), hari = hariIni_();
  if (!tglValid_(sampai) || sampai > hari) sampai = hari;
  if (!tglValid_(dari) || dari > sampai) dari = tambahHari_(sampai, -(hariKe_(sampai) - 1));
  var jadwal = bacaJadwal_(), jurnal = bacaJurnal_(), guru = bacaGuru_(), siswa = bacaSiswa_(), absen = bacaAbsen_();
  var wajib = {}, isi = {}, tgl = dari, n = 0;
  while (tgl <= sampai && n++ < 120) {
    var hk = hariKe_(tgl), t = tgl;
    jadwal.filter(function (j) { return j.hari === hk; }).forEach(function (j) {
      wajib[j.nip] = (wajib[j.nip] || 0) + 1;
      if (jurnal.some(function (x) { return x.tanggal === t && x.kelas === j.kelas && x.jam === j.jam; })) isi[j.nip] = (isi[j.nip] || 0) + 1;
    });
    tgl = tambahHari_(tgl, 1);
  }
  var hk0 = hariKe_(hari), jamSkrg = Utilities.formatDate(new Date(), TZ, 'HH:mm'), jl = jamList_(cfg);
  var belumHariIni = jadwal.filter(function (j) {
    var akhir = (jl[(Number(String(j.jam).split('-').pop()) || 1) - 1] || '23:59').split('-').pop();
    return j.hari === hk0 && akhir <= jamSkrg && !jurnal.some(function (x) { return x.tanggal === hari && x.kelas === j.kelas && x.jam === j.jam; });
  }).map(function (j) { var g = guru.filter(function (x) { return x.nip === j.nip; })[0] || {}; return { nip: j.nip, nama: g.nama || j.nip, hp: g.hp || '', kelas: j.kelas, mapel: j.mapel, jam: j.jam, waktu: waktuJam_(j.jam, cfg) }; });
  var kelasList = siswa.map(function (s) { return s.kelas; }).filter(function (k, i, a) { return a.indexOf(k) === i; }).sort();
  var absHari = absen.filter(function (a) { return a.tanggal === hari; });
  var absPeriode = absen.filter(function (a) { return a.tanggal >= dari && a.tanggal <= sampai; });
  // Siswa dengan alpa terbanyak dalam periode
  var alpa = {}; absPeriode.forEach(function (a) { if (a.status === 'A') alpa[a.nis] = (alpa[a.nis] || 0) + 1; });
  var ns = {}; siswa.forEach(function (s) { ns[s.nis] = s; });
  return {
    sekolah: cfg.nama_sekolah || 'Sekolah', ta: cfg.tahun_ajaran || '', semester: cfg.semester || '', hariIni: hari, dari: dari, sampai: sampai,
    angka: {
      guru: guru.filter(function (g) { return g.aktif; }).length, siswa: siswa.length, kelas: kelasList.length,
      keterisian: Object.keys(wajib).length ? Math.round(Object.keys(isi).reduce(function (a, k) { return a + isi[k]; }, 0) / Object.keys(wajib).reduce(function (a, k) { return a + wajib[k]; }, 0) * 100) : 0,
      hadirHariIni: absHari.length ? Math.round(absHari.filter(function (a) { return a.status === 'H'; }).length / absHari.length * 100) : null,
      jurnalHariIni: jurnal.filter(function (j) { return j.tanggal === hari; }).length,
    },
    guru: guru.filter(function (g) { return g.aktif; }).map(function (g) {
      var terakhir = jurnal.filter(function (j) { return j.nip === g.nip; }).map(function (j) { return j.tanggal; }).sort().pop() || '';
      return { nip: g.nip, nama: g.nama, mapel: g.mapel, hp: g.hp, wajib: wajib[g.nip] || 0, isi: isi[g.nip] || 0, persen: wajib[g.nip] ? Math.round((isi[g.nip] || 0) / wajib[g.nip] * 100) : null, terakhir: terakhir, punyaPin: !!g.pin };
    }).sort(function (a, b) { return (a.persen == null ? 101 : a.persen) - (b.persen == null ? 101 : b.persen); }),
    belumHariIni: belumHariIni,
    kelas: kelasList.map(function (k) {
      var a = absPeriode.filter(function (x) { return x.kelas === k; }), h = absHari.filter(function (x) { return x.kelas === k; });
      var hariIniTidak = {}; h.forEach(function (x) { if (x.status !== 'H') hariIniTidak[x.nis] = x.status; });
      return { kelas: k, siswa: siswa.filter(function (s) { return s.kelas === k; }).length, persen: a.length ? Math.round(a.filter(function (x) { return x.status === 'H'; }).length / a.length * 100) : null,
        tidakHadir: Object.keys(hariIniTidak).map(function (nis) { return { nama: (ns[nis] || {}).nama || nis, status: hariIniTidak[nis] }; }) };
    }),
    alpa: Object.keys(alpa).filter(function (k) { return alpa[k] >= 2 && ns[k]; }).sort(function (a, b) { return alpa[b] - alpa[a]; }).slice(0, 10).map(function (k) { return { nis: k, nama: ns[k].nama, kelas: ns[k].kelas, alpa: alpa[k] }; }),
    jurnal: jurnal.filter(function (j) { return j.tanggal >= dari && j.tanggal <= sampai; }).sort(function (a, b) { return a.tanggal === b.tanggal ? (a.dibuat < b.dibuat ? 1 : -1) : (a.tanggal < b.tanggal ? 1 : -1); }).slice(0, 40).map(function (j) {
      var g = guru.filter(function (x) { return x.nip === j.nip; })[0] || {};
      return { tanggal: j.tanggal, jam: j.jam, kelas: j.kelas, mapel: j.mapel, guru: g.nama || j.nip, materi: j.materi, kegiatan: j.kegiatan, hadir: j.hadir };
    }),
    kelasMapel: jadwal.map(function (j) { return j.kelas + '|' + j.mapel; }).filter(function (k, i, a) { return a.indexOf(k) === i; }).sort(),
  };
}

function getRekapAdmin(token, kelas, mapel) { cek_(token); return rekapKelas_(kelas, mapel || ''); }

function aturPin(token, nip, pin) {
  cek_(token);
  if (!/^\d{4,6}$/.test(String(pin || ''))) throw new Error('PIN harus 4-6 angka.');
  var g = bacaGuru_().filter(function (x) { return x.nip === String(nip || '').trim(); })[0];
  if (!g) throw new Error('Guru tidak ditemukan.');
  SpreadsheetApp.getActive().getSheetByName(SH.guru).getRange(g.baris, 5).setValue(hashPin_(g.nip, String(pin)));
  return { nip: g.nip, nama: g.nama };
}

function eksporJurnal(token, dari, sampai) {
  cek_(token);
  var sel = function (v) { var s = String(v == null ? '' : v); if (/^[=+\-@]/.test(s)) s = "'" + s; return '"' + s.replace(/"/g, '""') + '"'; };
  var ng = {}; bacaGuru_().forEach(function (g) { ng[g.nip] = g.nama; });
  var cnt = {}; bacaAbsen_().forEach(function (a) { var c = cnt[a.jurnal] || (cnt[a.jurnal] = { H: 0, S: 0, I: 0, A: 0 }); c[a.status]++; });
  var out = [['Tanggal', 'Jam Ke', 'Kelas', 'Mapel', 'Guru', 'NIP', 'Materi', 'Kegiatan', 'Catatan', 'Hadir', 'Sakit', 'Izin', 'Alpa'].map(sel).join(';')];
  bacaJurnal_().filter(function (j) { return (!dari || j.tanggal >= dari) && (!sampai || j.tanggal <= sampai); }).sort(function (a, b) { return a.tanggal === b.tanggal ? parseInt(a.jam) - parseInt(b.jam) : (a.tanggal < b.tanggal ? -1 : 1); }).forEach(function (j) {
    var c = cnt[j.id] || {};
    out.push([j.tanggal, j.jam, j.kelas, j.mapel, ng[j.nip] || '', j.nip, j.materi, j.kegiatan, j.catatan, c.H || 0, c.S || 0, c.I || 0, c.A || 0].map(sel).join(';'));
  });
  return out.join('\r\n');
}

function eksporRekap(token, kelas, mapel) {
  cek_(token);
  var r = rekapKelas_(kelas, mapel || ''), sel = function (v) { var s = String(v == null ? '' : v); if (/^[=+\-@]/.test(s)) s = "'" + s; return '"' + s.replace(/"/g, '""') + '"'; };
  var out = [['NIS', 'Nama', 'Hadir', 'Sakit', 'Izin', 'Alpa', '% Hadir'].concat(JENIS).concat(['Nilai Akhir', 'Tuntas']).map(sel).join(';')];
  r.siswa.forEach(function (s) {
    out.push([s.nis, s.nama, s.hadir.H, s.hadir.S, s.hadir.I, s.hadir.A, s.persen == null ? '' : s.persen].concat(JENIS.map(function (j) { return s.nilai[j] == null ? '' : s.nilai[j]; })).concat([s.akhir == null ? '' : s.akhir, s.tuntas == null ? '' : (s.tuntas ? 'Ya' : 'Belum')]).map(sel).join(';'));
  });
  return out.join('\r\n');
}

// ========================= Data contoh =========================

function buatDataContoh() {
  setup();
  var ss = SpreadsheetApp.getActive(), hari = hariIni_(), s = 21;
  var rnd = function (n) { s = (Math.imul(s, 1103515245) + 12345) >>> 0; return (s >>> 8) % n; };
  var guru = [
    ['197804122005012003', 'Sri Rahayu, S.Pd.', 'Bahasa Indonesia', '6281327001001'], ['198102032006041007', 'Bambang Hermawan, S.Pd.', 'Matematika', '6281327001002'],
    ['198509172010012011', 'Dewi Kurniasih, S.Pd.', 'IPA', '6281327001003'], ['199003252015031002', 'Ahmad Fauzi, S.Pd.', 'IPS', '6281327001004'],
    ['198811082014022005', 'Ratna Sari, S.Pd.', 'Bahasa Inggris', '6281327001005'], ['199206142019031008', 'Yoga Prasetya, S.Pd.', 'PJOK', '6281327001006'],
  ];
  var shG = ss.getSheetByName(SH.guru), shS = ss.getSheetByName(SH.siswa), shJ = ss.getSheetByName(SH.jadwal);
  if (shG.getLastRow() < 2) shG.getRange(2, 1, guru.length, KOL_GURU.length).setNumberFormat('@').setValues(guru.map(function (g) { return [g[0], g[1], g[2], g[3], hashPin_(g[0], '1234'), 'YA']; }));
  var kelas = ['7A', '7B', '8A', '8B'];
  var depan = ['Adit', 'Bunga', 'Cahya', 'Dafa', 'Elsa', 'Fadil', 'Gita', 'Hana', 'Irfan', 'Jihan', 'Kevin', 'Laila', 'Mira', 'Nanda', 'Oki', 'Putri', 'Raka', 'Salma', 'Tegar', 'Umar', 'Vina', 'Wahyu', 'Yasmin', 'Zaki'];
  var belakang = ['Pratama', 'Lestari', 'Nugroho', 'Ramadhan', 'Safitri', 'Hidayat', 'Maharani', 'Saputra', 'Wulandari', 'Firmansyah', 'Anggraini', 'Kusuma'];
  if (shS.getLastRow() < 2) {
    var rs = [];
    kelas.forEach(function (k, ki) {
      for (var i = 0; i < 24; i++) { var d = depan[(i + ki * 5) % depan.length]; rs.push([String(2026100 + ki * 30 + i), d + ' ' + belakang[(i * 7 + ki) % belakang.length], k, ['Adit', 'Dafa', 'Fadil', 'Irfan', 'Kevin', 'Oki', 'Raka', 'Tegar', 'Umar', 'Wahyu', 'Zaki'].indexOf(d) >= 0 ? 'L' : 'P', 'YA']); }
    });
    shS.getRange(2, 1, rs.length, KOL_SISWA.length).setNumberFormat('@').setValues(rs);
  }
  // Jadwal Senin-Jumat: tiap kelas 4 blok 2 jam per hari
  var mapelGuru = guru.map(function (g) { return [g[2], g[0]]; }), rj = [];
  if (shJ.getLastRow() < 2) {
    for (var h = 1; h <= 5; h++) {
      kelas.forEach(function (k, ki) {
        ['1-2', '3-4', '5-6', '7-8'].forEach(function (jam, bi) {
          var m = mapelGuru[(h * 3 + ki + bi * 2) % mapelGuru.length];
          // Hindari guru mengajar dua kelas di jam yang sama
          var bentrok = rj.some(function (x) { return x[0] === h && x[1] === jam && x[4] === m[1]; });
          if (bentrok) m = mapelGuru.filter(function (mg) { return !rj.some(function (x) { return x[0] === h && x[1] === jam && x[4] === mg[1]; }); })[0] || m;
          rj.push([h, jam, k, m[0], m[1]]);
        });
      });
    }
    shJ.getRange(2, 1, rj.length, KOL_JADWAL.length).setNumberFormat('@').setValues(rj.map(function (r) { return [r[0], r[1], r[2], r[3], r[4]]; }));
  }
  var jadwal = bacaJadwal_(), siswa = bacaSiswa_(), cfg = bacaPengaturan_(), jl = jamList_(cfg), jamSkrg = Utilities.formatDate(new Date(), TZ, 'HH:mm');
  var materi = {
    'Bahasa Indonesia': ['Teks deskripsi: ciri dan struktur', 'Menulis teks deskripsi tempat wisata', 'Puisi rakyat: pantun dan syair', 'Teks prosedur', 'Membaca cepat 250 kata per menit'],
    'Matematika': ['Bilangan bulat dan operasinya', 'Pecahan dan desimal', 'Perbandingan senilai', 'Aljabar: bentuk dan operasi', 'Persamaan linear satu variabel'],
    'IPA': ['Klasifikasi makhluk hidup', 'Zat dan perubahannya', 'Suhu dan kalor', 'Sistem organisasi kehidupan', 'Praktikum mikroskop'],
    'IPS': ['Letak geografis Indonesia', 'Interaksi sosial', 'Kegiatan ekonomi masyarakat', 'Zaman praaksara', 'Peta dan atlas'],
    'Bahasa Inggris': ['Greetings and introductions', 'Describing people', 'Telling time', 'My daily activities', 'Simple present tense'],
    'PJOK': ['Permainan bola besar: sepak bola', 'Atletik: lari jarak pendek', 'Senam lantai', 'Kebugaran jasmani', 'Bola voli: passing bawah'],
  };
  var keg = ['Apersepsi, penjelasan materi, diskusi kelompok, presentasi', 'Tanya jawab, latihan soal, pembahasan bersama', 'Pengamatan, kerja kelompok, refleksi', 'Kuis singkat, penjelasan, tugas mandiri'];
  var shJr = ss.getSheetByName(SH.jurnal), shA = ss.getSheetByName(SH.absen), shN = ss.getSheetByName(SH.nilai), rJ = [], rA = [], rN = [], sakit = {};
  for (var d = -27; d <= 0; d++) {
    var tgl = tambahHari_(hari, d), hk = hariKe_(tgl);
    if (hk > 5) continue;
    var tidak = {}; // status per siswa sepanjang hari (konsisten antar jam)
    siswa.forEach(function (sw) { var r = rnd(100); if (r < 3) tidak[sw.nis] = 'S'; else if (r < 5) tidak[sw.nis] = 'I'; else if (r < 7) tidak[sw.nis] = 'A'; });
    jadwal.filter(function (j) { return j.hari === hk; }).forEach(function (j) {
      var akhir = (jl[(Number(j.jam.split('-')[1]) || 1) - 1] || '23:59').split('-')[1];
      if (d === 0 && akhir > jamSkrg) return;               // belum lewat jamnya
      if (rnd(100) < (j.nip === guru[3][0] ? 30 : 6)) return;  // sebagian belum diisi (realistis)
      var id = 'JR-' + acakKode_(6), m = materi[j.mapel] || ['Materi'], sw = siswa.filter(function (x) { return x.kelas === j.kelas; }), hadir = 0;
      sw.forEach(function (x) { var st = tidak[x.nis] || 'H'; if (st === 'H') hadir++; rA.push([id, tgl, j.kelas, j.mapel, x.nis, st]); });
      rJ.push([id, tgl, j.nip, j.kelas, j.mapel, j.jam, m[Math.floor((d + 27) / 6) % m.length], keg[rnd(keg.length)], rnd(6) === 0 ? 'Beberapa siswa belum membawa buku paket.' : '', String(hadir), tgl + ' ' + akhir]);
    });
  }
  if (rJ.length) shJr.getRange(shJr.getLastRow() + 1, 1, rJ.length, KOL_JURNAL.length).setNumberFormat('@').setValues(rJ);
  if (rA.length) shA.getRange(shA.getLastRow() + 1, 1, rA.length, KOL_ABSEN.length).setNumberFormat('@').setValues(rA);
  // Nilai: 2 tugas + 1 UH per kelas-mapel
  var km = {}; jadwal.forEach(function (j) { km[j.kelas + '|' + j.mapel] = j; });
  Object.keys(km).forEach(function (k) {
    var j = km[k], sw = siswa.filter(function (x) { return x.kelas === j.kelas; });
    [['Tugas', 'Tugas 1', -20], ['Tugas', 'Tugas 2', -9], ['UH', 'Ulangan Harian 1', -6]].forEach(function (p) {
      sw.forEach(function (x, i) { var base = 62 + ((i * 37 + x.nis.charCodeAt(6)) % 30); rN.push(['NL-' + acakKode_(6), tambahHari_(hari, p[2]), j.nip, j.kelas, j.mapel, p[0], p[1], x.nis, Math.min(100, base + rnd(12))]); });
    });
  });
  if (rN.length) shN.getRange(shN.getLastRow() + 1, 1, rN.length, KOL_NILAI.length).setNumberFormat('@').setValues(rN);
  SpreadsheetApp.flush();
  return guru.length + ' guru, ' + siswa.length + ' siswa, ' + jadwal.length + ' jadwal, dan ' + rJ.length + ' jurnal contoh dibuat.';
}
