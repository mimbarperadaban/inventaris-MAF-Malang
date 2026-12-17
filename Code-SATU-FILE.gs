/**
 * Web App Inventaris MAF PONCOKUSUMO — Google Apps Script (VERSI SATU FILE)
 * Tampilan, menu & animasi mengikuti app Inventaris MEDIAMAF.
 * Database: Google Sheet "Database Inventaris MAF Poncokusumo (Gabungan)".
 *
 * Cara pasang: hapus semua file lain di project Apps Script, tempel SELURUH isi file ini ke Code.gs,
 * simpan, jalankan fungsi setup() sekali (lihat PIN di Execution log), lalu Deploy > Web app.
 *
 * Struktur tab divisi (Media, Multimedia, Supporting, Pendidikan, Tarbiyah Jasadiyah, Kesehatan), kolom sama:
 *   Baris 1 judul, baris 2 link dokumentasi + ringkasan, baris 3 header, data mulai baris 4.
 *   A Kode Barang | B No | C Tgl. Perolehan | D Jenis Perolehan | E Nama Inventaris | F Kategori
 *   G Harga perolehan | H QTY | I Harga Total (rumus otomatis) | J Status barang | K Umur (rumus otomatis)
 *   Tab "Data App" : Kode, Lokasi, Kondisi, Kelengkapan, Foto, Catatan, (Nama otomatis)
 *   Tab "Riwayat"  : Waktu, Kode, Jenis, Kondisi, Dari, Ke, Kegiatan, Keterangan, Petugas, (Nama otomatis)
 *
 * Kolom I dan K diisi ARRAYFORMULA di baris header. Jangan mengetik apa pun di kolom I/K.
 * Divisi baru: tambahkan satu baris di CFG.TABLES (nama tab sama persis) dan di SITES.cabang.prefix.
 */

/** Database app Inventaris Media MAF Jatim: sumber data tab Media & Multimedia (hanya dibaca). */
var MEDIA_JATIM_ID = '1UnOFgUhvbeNdbyNqofbmf8590ym0EgN0utd4Qan2DPY';
var CFG = {
  TABLES: {
    // Media & Multimedia dibaca langsung dari database app Inventaris Media MAF Jatim, jadi barang baru di sana otomatis muncul di sini
    'Media':              { sheet: 'Media',              start: 1, headerRow: 3, firstRow: 4, prefix: 'M-MED-', short: 'MED', ssId: MEDIA_JATIM_ID, kunci: true },
    'Multimedia':         { sheet: 'Multimedia',         start: 1, headerRow: 3, firstRow: 4, prefix: 'M-MM-',  short: 'MM',  ssId: MEDIA_JATIM_ID, kunci: true },
    'Supporting':         { sheet: 'Supporting',         start: 1, headerRow: 3, firstRow: 4, prefix: 'M-SUP-', short: 'SUP' },
    'Pendidikan':         { sheet: 'Pendidikan',         start: 1, headerRow: 3, firstRow: 4, prefix: 'M-PEN-', short: 'PEN' },
    'Tarbiyah Jasadiyah': { sheet: 'Tarbiyah Jasadiyah', start: 1, headerRow: 3, firstRow: 4, prefix: 'M-TJ-',  short: 'TJ'  },
    'Kesehatan':          { sheet: 'Kesehatan',          start: 1, headerRow: 3, firstRow: 4, prefix: 'M-KES-', short: 'KES' },
    'Al-Quran':           { sheet: 'Al-Quran',           start: 1, headerRow: 3, firstRow: 4, prefix: 'M-QUR-', short: 'QUR' }
  },
  // tab yang digabung di tampilan app (kode & tab spreadsheet tetap terpisah)
  GABUNG: { 'Multimedia': 'Media', 'Tarbiyah Jasadiyah': 'Pendidikan' },
  APP_SHEET: 'Data App',
  APP_HEADERS: ['Kode', 'Lokasi', 'Kondisi', 'Kelengkapan', 'Foto', 'Catatan'],
  LOG_SHEET: 'Riwayat',
  LOG_HEADERS: ['Waktu', 'Kode', 'Jenis', 'Kondisi', 'Dari', 'Ke', 'Kegiatan', 'Keterangan', 'Petugas'],
  KONDISI: ['Belum dicek', 'Baik', 'Rusak ringan', 'Rusak berat', 'Servis', 'Hilang'],
  STATUS: ['Wakaf', 'Tidak Wakaf'],
  USER_SHEET: 'Pengguna',
  USER_HEADERS: ['Email', 'Nama', 'Peran', 'Keterangan'],
  TOKEN_HARI: 60,
  FOTO_LAMA_JAM: 6,
  NOTIF_MAKS: 30,
  PISAH_MAKS: 100,
  MAX_FOTO_BYTES: 8 * 1024 * 1024,
  KONDISI_PERHATIAN: ['Rusak ringan', 'Rusak berat', 'Servis', 'Hilang'],
  TUGAS_HARIAN: ['SERVER', 'SHAF SHALAT', 'MIHRAB', 'KELAS', 'ZONA IKHWAN', 'ZONA AKHWAT'],
  TUGAS_HEADERS: ['Timestamp', 'TAHUN', 'BULAN', 'TANGGAL', 'TUGAS HARIAN', 'NAMA PETUGAS', 'KETERANGAN PEKERJAAN'],
  TUGAS_PEKANAN: 'Input Pekanan',
  PINJAM_SHEET: 'Peminjaman',
  PINJAM_HEADERS: ['ID', 'Dibuat', 'Peminjam', 'Kontak', 'Keperluan', 'Tgl Pinjam', 'Tgl Kembali', 'Status', 'Kode Barang', 'Nama Barang', 'Sudah Kembali', 'Tgl Dikembalikan', 'Catatan', 'Petugas', 'Petugas Kembali', 'Dikembalikan Oleh', 'Bidang', 'Persetujuan'],
  PINJAM_MAKS: 200,
  BULAN_EN: ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December']
};

var C = { KODE: 0, NO: 1, TGL: 2, JENIS: 3, NAMA: 4, KATEGORI: 5, HARGA: 6, QTY: 7, TOTAL: 8, STATUS: 9, UMUR: 10 };
var TABLE_WIDTH = 11;

/* =========================================================================
 *  SETUP & TRIGGER
 * ========================================================================= */

/** Jalankan SEKALI dari editor. Aman dijalankan ulang. */
function setup() {
  mintaIzinKirim_();
  var p = PropertiesService.getScriptProperties();
  if (!p.getProperty('TOKEN_SECRET')) p.setProperty('TOKEN_SECRET', Utilities.getUuid() + Utilities.getUuid());
  var triggers = ScriptApp.getProjectTriggers();
  Logger.log('SETUP SELESAI');
  SITE_ORDER.forEach(function (key) {
    setSite_(key);
    var ss = getSS_();
    Object.keys(CFG.TABLES).forEach(function (g) {
      if (!tableSheet_(g)) throw new Error(SITE.nama + ': tab "' + CFG.TABLES[g].sheet + '" tidak ditemukan.');
    });
    ensureSheet_(ss, CFG.APP_SHEET, CFG.APP_HEADERS);
    ensureSheet_(ss, CFG.LOG_SHEET, CFG.LOG_HEADERS);
    ensureSheet_(ss, CFG.USER_SHEET, CFG.USER_HEADERS);
    ensureSheet_(ss, CFG.PINJAM_SHEET, CFG.PINJAM_HEADERS);

    var lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try { ensureCodes_(); } finally { lock.releaseLock(); }

    if (!p.getProperty(P_('PIN_ADMIN'))) p.setProperty(P_('PIN_ADMIN'), randomPin_());
    if (!p.getProperty(P_('PIN_PETUGAS'))) p.setProperty(P_('PIN_PETUGAS'), randomPin_());
    var folder = getFolder_();

    var has = triggers.some(function (tr) { return tr.getHandlerFunction() === 'onChangeInstalled' && (!tr.getTriggerSourceId || tr.getTriggerSourceId() === ss.getId()); });
    if (!has) ScriptApp.newTrigger('onChangeInstalled').forSpreadsheet(ss).onChange().create();

    Logger.log('== ' + SITE.nama + ' ==');
    Logger.log('PIN ADMIN   : ' + p.getProperty(P_('PIN_ADMIN')));
    Logger.log('PIN PETUGAS : ' + p.getProperty(P_('PIN_PETUGAS')));
    Logger.log('Folder foto : ' + folder.getUrl());
  });
  try {
    vapid_();
    if (!triggers.some(function (tr) { return tr.getHandlerFunction() === 'cekTerjadwal'; })) ScriptApp.newTrigger('cekTerjadwal').timeBased().everyHours(1).create();
    p.setProperty('TRIGGER_JAM', '1');
    Logger.log('Notifikasi: cek peminjaman terlambat tiap jam aktif.');
  } catch (e) { Logger.log('Cek terjadwal belum aktif: ' + e); }
  Logger.log('PIN bisa diganti di Project Settings > Script Properties (PIN_ADMIN, PIN_PETUGAS).');
  setSite_(SITE_ORDER[0]);
}

function onEdit(e) {
  try {
    if (!e || !e.range) return;
    if (e.source && e.source.getId) setSite_(siteBySpreadsheet_(e.source.getId()));
    var name = e.range.getSheet().getName();
    var t = tableBySheet_(name);
    if (!t) { var sh = e.range.getSheet(); if (sh.getName() === CFG.TUGAS_PEKANAN || isTugasSheet_(sh)) clearTugasCache_(); return; }
    clearRingkasan_();
    if (e.range.getLastRow() < t.firstRow) return;
    if (e.range.getColumn() > t.start + C.STATUS) return;
    var lock = LockService.getScriptLock();
    if (!lock.tryLock(5000)) return;
    try { ensureCodes_(); } finally { lock.releaseLock(); }
  } catch (err) { console.warn('onEdit: ' + err); }
}

function onChangeInstalled(e) {
  if (e && e.source && e.source.getId) setSite_(siteBySpreadsheet_(e.source.getId()));
  clearTugasCache_(); clearRingkasan_();
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return;
  try { ensureCodes_(); } finally { lock.releaseLock(); }
}

function gab_(g) { return (CFG.GABUNG && CFG.GABUNG[g]) || g; }
function grupTampil_() { var o = []; Object.keys(CFG.TABLES).forEach(function (g) { var k = gab_(g); if (o.indexOf(k) < 0) o.push(k); }); return o; }
function tableSheet_(grup) {
  var t = CFG.TABLES[grup]; if (!t) return null;
  if (!t.ssId) return getSS_().getSheetByName(t.sheet);
  tableSheet_.c = tableSheet_.c || {};
  if (!tableSheet_.c[t.ssId]) tableSheet_.c[t.ssId] = SpreadsheetApp.openById(t.ssId);
  return tableSheet_.c[t.ssId].getSheetByName(t.sheet);
}
var KUNCI_MSG = 'Barang Media & Multimedia ditambah, diubah, dan dihapus lewat app Inventaris Media MAF Jatim. Perubahannya otomatis ikut muncul di sini.';
function cekKunci_(grup) { if (CFG.TABLES[grup] && CFG.TABLES[grup].kunci) throw new Error(KUNCI_MSG); }
function tableBySheet_(name) {
  var g = Object.keys(CFG.TABLES).filter(function (k) { return CFG.TABLES[k].sheet === name; })[0];
  return g ? CFG.TABLES[g] : null;
}

/* =========================================================================
 *  WEB APP
 * ========================================================================= */
function doGet(e) {
  if (e && e.parameter && e.parameter.push) {
    var out; try { out = pushAmbil_(String(e.parameter.push)); } catch (err) { console.warn('pushAmbil: ' + err); out = { items: [], err: true }; }
    return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
  }
  var t = HtmlService.createTemplate(HALAMAN_());
  var kode = (e && e.parameter && (e.parameter.kode || e.parameter.k)) || '';
  var nk = normKode_(String(kode).toUpperCase().replace(/[^A-Z0-9-]/g, '').slice(0, 20));
  t.bootJson = JSON.stringify({
    kode: nk.kode, site: nk.site,
    buka: String((e && e.parameter && e.parameter.buka) || '').replace(/[^a-zA-Z]/g, '').slice(0, 20),
    sites: SITE_ORDER.map(function (k) { return { key: k, nama: SITES[k].nama, prefix: SITES[k].prefix, lama: SITES[k].lama || {} }; }),
    grup: grupTampil_().map(function (g) { return { key: g, short: CFG.TABLES[g] ? CFG.TABLES[g].short : g }; }),
    gabung: CFG.GABUNG,
    kunci: Object.keys(CFG.TABLES).filter(function (g) { return CFG.TABLES[g].kunci; }),
    appUrl: getAppUrl_()
  }).replace(/</g, '\\u003c');
  return t.evaluate()
    .setTitle('Inventaris Al-Fatih Poncokusumo')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ----------------------------- API: auth ----------------------------- */
function login(a) {
  var u = auth_(a, false);
  return { role: u.role, nama: u.nama, email: u.email || '', appUrl: getAppUrl_(), site: siteInfo_() };
}

/* ----------------------------- halaman depan: total aset (tanpa login) ----------------------------- */
var RINGKASAN_CACHE = 'ringkasan_v3';
function clearRingkasan_() { try { cacheDel_(RINGKASAN_CACHE); } catch (e) {} }
function getSites() {
  var hit = cacheGet_(RINGKASAN_CACHE);
  if (hit) return hit;
  var res = { sites: [], total: 0, jumlah: 0, unit: 0, waktu: new Date().toISOString() };
  SITE_ORDER.forEach(function (k) {
    setSite_(k);
    var r = { key: k, nama: SITE.nama, ok: true, total: 0, jumlah: 0, unit: 0, grup: {} };
    grupTampil_().forEach(function (g) { r.grup[g] = { total: 0, jumlah: 0 }; });
    try {
      Object.keys(CFG.TABLES).forEach(function (g) {
        readTable_(g).forEach(function (x) {
          var v = x.v, qty = num_(v[C.QTY]);
          var t = typeof v[C.TOTAL] === 'number' && v[C.TOTAL] > 0 ? v[C.TOTAL] : num_(v[C.HARGA]) * qty;
          r.total += t; r.jumlah++; r.unit += qty;
          r.grup[gab_(g)].total += t; r.grup[gab_(g)].jumlah++;
        });
      });
    } catch (e) { r.ok = false; console.warn('getSites ' + k + ': ' + e); }
    res.sites.push(r); res.total += r.total; res.jumlah += r.jumlah; res.unit += r.unit;
  });
  setSite_(SITE_ORDER[0]);
  cachePut_(RINGKASAN_CACHE, res, 900);
  return res;
}

/* ----------------------------- login lewat email terdaftar ----------------------------- */
function readPengguna_() {
  var key = 'peng_' + SITE.key, c = CacheService.getScriptCache(), hit = c.get(key);
  if (hit) return JSON.parse(hit);
  var sh = getSS_().getSheetByName(CFG.USER_SHEET), list = [];
  if (sh && sh.getLastRow() >= 2) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues().forEach(function (r) {
      var email = String(r[0]).trim().toLowerCase();
      if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) return;
      list.push({ email: email, nama: String(r[1]).trim(), role: String(r[2]).trim().toLowerCase() === 'admin' ? 'admin' : 'petugas' });
    });
  }
  c.put(key, JSON.stringify(list), 600);
  return list;
}
function findPengguna_(email) {
  email = String(email || '').trim().toLowerCase();
  return readPengguna_().filter(function (u) { return u.email === email; })[0] || null;
}
function emailValid_(e) { e = String(e || '').trim().toLowerCase(); if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(e)) throw new Error('Format email tidak valid.'); return e; }
function requestOtp(a, d) {
  d = d || {}; setSite_(d.site);
  var email = emailValid_(d.email);
  if (!findPengguna_(email)) throw new Error('Email ini belum terdaftar di ' + SITE.nama + '. Minta admin menambahkannya di tab "Pengguna" pada spreadsheet.');
  var c = CacheService.getScriptCache(), k = 'otp_' + SITE.key + '_' + email;
  if (c.get(k + '_tunggu')) throw new Error('Kode baru saja dikirim. Tunggu 1 menit sebelum minta lagi.');
  var kode = String(Math.floor(100000 + Math.random() * 900000));
  c.put(k, JSON.stringify({ kode: kode, coba: 0 }), 600);
  c.put(k + '_tunggu', '1', 60);
  MailApp.sendEmail({
    to: email, name: 'Inventaris ' + SITE.nama,
    subject: 'Kode masuk Inventaris ' + SITE.nama + ': ' + kode,
    body: 'Kode masuk app Inventaris ' + SITE.nama + ': ' + kode + '\n\nBerlaku 10 menit. Jangan berikan kode ini ke orang lain. Abaikan email ini kalau kamu tidak sedang masuk.',
    htmlBody: '<div style="font-family:Arial,sans-serif;font-size:15px;color:#0A1726">Kode masuk app <b>Inventaris ' + SITE.nama + '</b>:' +
      '<div style="font-size:32px;font-weight:bold;letter-spacing:6px;margin:14px 0;color:#041B34">' + kode + '</div>' +
      'Berlaku 10 menit. Jangan berikan kode ini ke orang lain.<br>Abaikan email ini kalau kamu tidak sedang masuk.</div>'
  });
  return { ok: true, email: email };
}
function verifyOtp(a, d) {
  d = d || {}; setSite_(d.site);
  var email = emailValid_(d.email);
  var c = CacheService.getScriptCache(), k = 'otp_' + SITE.key + '_' + email, v = JSON.parse(c.get(k) || 'null');
  if (!v) throw new Error('Kode sudah kedaluwarsa. Minta kode baru.');
  if (v.coba >= 5) { c.remove(k); throw new Error('Terlalu banyak percobaan. Minta kode baru.'); }
  if (String(d.kode || '').replace(/\D/g, '') !== v.kode) { v.coba++; c.put(k, JSON.stringify(v), 600); throw new Error('Kode salah. Sisa ' + (5 - v.coba) + ' kali percobaan.'); }
  c.remove(k);
  var u = findPengguna_(email);
  if (!u) throw new Error('Email ini sudah tidak terdaftar di ' + SITE.nama + '.');
  return { token: makeToken_(email), email: email, nama: u.nama || email.split('@')[0], role: u.role, site: siteInfo_() };
}
function tokenSecret_() {
  var p = PropertiesService.getScriptProperties(), s = p.getProperty('TOKEN_SECRET');
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); p.setProperty('TOKEN_SECRET', s); }
  return s;
}
function sign_(payload) { return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(payload, tokenSecret_())).replace(/=+$/, ''); }
function makeToken_(email) {
  var payload = SITE.key + '|' + email + '|' + (Date.now() + CFG.TOKEN_HARI * 864e5);
  return Utilities.base64EncodeWebSafe(payload).replace(/=+$/, '') + '.' + sign_(payload);
}
function verifyToken_(token) {
  var parts = String(token || '').split('.');
  if (parts.length !== 2) throw new Error('Sesi tidak valid. Silakan masuk lagi.');
  var b64 = parts[0]; while (b64.length % 4) b64 += '=';
  var payload = Utilities.newBlob(Utilities.base64DecodeWebSafe(b64)).getDataAsString();
  if (sign_(payload) !== parts[1]) throw new Error('Sesi tidak valid. Silakan masuk lagi.');
  var f = payload.split('|');
  if (f[0] !== SITE.key) throw new Error('Sesi ini untuk tempat lain. Silakan masuk lagi.');
  if (Number(f[2]) < Date.now()) throw new Error('Sesi sudah berakhir. Silakan masuk lagi lewat email.');
  var u = findPengguna_(f[1]);
  if (!u) throw new Error('Email ini sudah tidak terdaftar di ' + SITE.nama + '. Silakan masuk lagi.');
  return { role: u.role, nama: u.nama || f[1].split('@')[0], email: f[1] };
}

/* ----------------------------- API: baca ----------------------------- */
function getData(a) {
  var t0 = Date.now();
  var u = auth_(a, false);
  var res = readAllItems_();
  if (res.missing) {
    var lock = LockService.getScriptLock();
    if (lock.tryLock(15000)) { try { ensureCodes_(); } finally { lock.releaseLock(); } }
    res = readAllItems_();
  }
  var items = res.items;
  var log = readLog_();
  var lastCek = {}, fotos = {}, masalah = {}, recent = [];
  log.forEach(function (r) {
    if (r.jenis === 'Hapus') { delete lastCek[r.kode]; delete fotos[r.kode]; delete masalah[r.kode]; return; }
    if (r.jenis === 'Cek' && (!lastCek[r.kode] || r.waktu > lastCek[r.kode])) lastCek[r.kode] = r.waktu;
    var f = fotoDariLog_(r);
    if (f.length) fotos[r.kode] = (fotos[r.kode] || []).concat(f);
    if (r.jenis === 'Cek' || r.jenis === 'Lapor' || (r.jenis === 'Edit' && /Kondisi:/.test(r.keterangan))) masalah[r.kode] = r;
  });
  var lama = fotoLamaMap_();
  items.forEach(function (it) {
    it.lastCek = lastCek[it.kode] || '';
    if (lama[it.kode]) it.fotoLama = lama[it.kode];
    if (fotos[it.kode]) it.fotos = fotos[it.kode];
    var m = masalah[it.kode];
    if (m && CFG.KONDISI_PERHATIAN.indexOf(it.kondisi) >= 0) it.masalah = { waktu: m.waktu, jenis: m.jenis, petugas: m.petugas, ket: ketTanpaFoto_(m.keterangan) };
  });
  recent = log.slice(-25).reverse();
  var pjList = readPinjam_();
  try { cekTelat_(pjList); } catch (e) { console.warn('cekTelat: ' + e); }
  return { items: items, recent: recent, appUrl: getAppUrl_(), kondisiList: CFG.KONDISI, now: new Date().toISOString(), ver: SERVER_VER, notif: readNotif_(), site: siteInfo_(),
    me: { role: u.role, nama: u.nama, email: u.email || '' }, fotoLamaBasi: FOTO_BASI_, pinjam: pinjamAktif_(pjList), push: pushKunci_(), ms: Date.now() - t0 };
}

/* ----------------------------- peminjaman ----------------------------- */
function pinjamSheet_() {
  var sh = ensureSheet_(getSS_(), CFG.PINJAM_SHEET, CFG.PINJAM_HEADERS), n = CFG.PINJAM_HEADERS.length;
  if (sh.getMaxColumns() < n) sh.insertColumnsAfter(sh.getMaxColumns(), n - sh.getMaxColumns());
  var h = sh.getRange(1, n);
  if (!String(h.getValue()).trim()) h.setValue(CFG.PINJAM_HEADERS[n - 1]).setFontWeight('bold').setBackground('#d9ead3');
  return sh;
}
/** Nomor WhatsApp Indonesia jadi bentuk 08xxxxxxxxxx; kosong kalau tidak valid. */
function waNorm_(v) { var x = String(v == null ? '' : v).replace(/[\s\-().']/g, ''); if (/^\+?62/.test(x)) x = '0' + x.replace(/^\+?62/, ''); return /^08\d{7,12}$/.test(x) ? x : ''; }
function kontakTeks_(v) { v = str_(v, 60).replace(/^'+/, ''); return v ? "'" + v : ''; }
function kontakTampil_(v) { v = String(v == null ? '' : v).trim(); if (v === '#ERROR!') return ''; return /^8\d{7,12}$/.test(v) ? '0' + v : v; }
function gabungNama_(lama, baru) {
  var out = []; String(lama || '').split(',').concat([baru]).forEach(function (x) { x = String(x || '').trim(); if (x && out.map(function (y) { return y.toLowerCase(); }).indexOf(x.toLowerCase()) < 0) out.push(x); });
  return out.join(', ');
}
function isoTgl_(v) { var d = isDate_(v) ? v : parseDate_(v); return d ? fmtIso_(d) : ''; }
function splitKode_(v) { return String(v || '').split(/[,\s]+/).map(function (k) { return k.trim().toUpperCase(); }).filter(String); }
function readPinjam_() {
  var sh = getSS_().getSheetByName(CFG.PINJAM_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  var today = fmtIso_(new Date()), out = [], lebar = Math.min(CFG.PINJAM_HEADERS.length, sh.getMaxColumns());
  sh.getRange(2, 1, sh.getLastRow() - 1, lebar).getValues().forEach(function (r, i) {
    var id = String(r[0]).trim(); if (!id) return;
    var kode = splitKode_(r[8]), balik = splitKode_(r[10]), status = String(r[7]).trim() || 'Dipinjam';
    var sisa = (status === 'Selesai' || status === 'Dibatalkan') ? [] : kode.filter(function (k) { return balik.indexOf(k) < 0; });
    var kembali = isoTgl_(r[6]), telat = sisa.length > 0 && kembali && kembali < today;
    var dibuat = isDate_(r[1]) ? r[1] : parseDate_(r[1]), dikembalikan = isDate_(r[11]) ? r[11] : parseDate_(r[11]);
    out.push({
      row: i + 2, id: id, dibuat: dibuat ? dibuat.toISOString() : '', peminjam: String(r[2]), kontak: kontakTampil_(r[3]), keperluan: String(r[4]),
      pinjam: isoTgl_(r[5]), kembali: kembali, status: status, kode: kode, nama: String(r[9]).split(';').map(function (x) { return x.trim(); }),
      balik: balik, sisa: sisa, tglBalik: dikembalikan ? dikembalikan.toISOString() : '', catatan: String(r[12]), petugas: String(r[13]), petugasBalik: String(r[14] == null ? '' : r[14]), pengembali: String(r[15] == null ? '' : r[15]), bidang: String(r[16] == null ? '' : r[16]).trim(), persetujuan: String(r[17] == null ? '' : r[17]).trim(),
      telat: !!telat, hariTelat: telat ? Math.round((new Date(today) - new Date(kembali)) / 864e5) : 0
    });
  });
  return out.reverse();
}
function pinjamAktif_(list) {
  var map = {};
  (list || readPinjam_()).forEach(function (pj) {
    pj.sisa.forEach(function (k) { if (!map[k]) map[k] = { id: pj.id, peminjam: pj.peminjam, petugas: pj.petugas, kembali: pj.kembali, telat: pj.telat }; });
  });
  return map;
}
function cekTelat_(list) {
  var p = PropertiesService.getScriptProperties(), sudah = [];
  try { sudah = JSON.parse(p.getProperty(P_('PINJAM_TELAT')) || '[]'); } catch (e) {}
  var baru = list.filter(function (pj) { return pj.telat && sudah.indexOf(pj.id) < 0; });
  baru.forEach(function (pj) {
    notif_('telat', 'Terlambat: ' + pj.peminjam + ' (' + pj.id + ')', pj.sisa.length + ' barang belum kembali · seharusnya ' + fmtDate_(new Date(pj.kembali + 'T00:00:00')) + ' (' + pj.hariTelat + ' hari)', 'Sistem', '', pj.id);
    sudah.push(pj.id);
  });
  if (baru.length) p.setProperty(P_('PINJAM_TELAT'), JSON.stringify(sudah.slice(-300)));
  return baru.length;
}
function getPinjam(a) {
  auth_(a, false);
  var list = readPinjam_();
  try { cekTelat_(list); } catch (e) {}
  return { list: list.slice(0, 300), aktif: pinjamAktif_(list), today: fmtIso_(new Date()) };
}
function buatPinjam(a, d) {
  var u = auth_(a, false);
  var peminjam = req_(d.peminjam, 'Nama peminjam');
  var petugas = str_(d.petugas, 60) || u.nama;
  var persetujuan = req_(d.persetujuan, 'Persetujuan (nama yang menyetujui)');
  var wa = waNorm_(d.kontak);
  if (!wa) throw new Error('Nomor WhatsApp peminjam wajib diisi dengan benar, mis. 081234567890.');
  var tp = parseDate_(d.tglPinjam) || new Date(), tk = parseDate_(d.tglKembali);
  if (!tk) throw new Error('Tanggal kembali wajib diisi.');
  if (fmtIso_(tk) < fmtIso_(tp)) throw new Error('Tanggal kembali tidak boleh sebelum tanggal pinjam.');
  var kode = []; (d.kode || []).forEach(function (k) { k = cleanKode_(k); k = kodeBaru_(k) || k; if (k && kode.indexOf(k) < 0) kode.push(k); });
  if (!kode.length) throw new Error('Pilih minimal satu barang.');
  if (kode.length > CFG.PINJAM_MAKS) throw new Error('Maksimal ' + CFG.PINJAM_MAKS + ' barang dalam satu peminjaman.');
  return withLock_(function () {
    var items = {}; readAllItems_().items.forEach(function (it) { items[it.kode] = it; });
    var semua = readPinjam_(), aktif = pinjamAktif_(semua);
    kode.forEach(function (k) {
      if (!items[k]) throw new Error('Barang ' + k + ' tidak ditemukan.');
      if (aktif[k]) throw new Error(k + ' (' + items[k].nama + ') masih dipinjam ' + aktif[k].peminjam + ' (' + aktif[k].id + ').');
    });
    // nomor PJ melanjutkan nomor terbesar yang sudah ada di tab Peminjaman
    // satu peminjaman = satu bidang, supaya data peminjaman tiap bidang tidak tercampur
    var bidang = []; kode.forEach(function (k) { var gk = gab_(items[k].grup); if (bidang.indexOf(gk) < 0) bidang.push(gk); });
    if (bidang.length > 1) throw new Error('Satu peminjaman hanya untuk satu jenis inventaris. Barang yang dipilih dari: ' + bidang.join(', ') + '. Pisahkan jadi beberapa peminjaman.');
    bidang = bidang[0];
    // nomor PJ per bidang, mis. PJ-KES-0001, melanjutkan nomor terbesar yang sudah ada
    var short = CFG.TABLES[bidang].short, p = PropertiesService.getScriptProperties(), seqKey = P_('PINJAM_SEQ_' + short), seq = Number(p.getProperty(seqKey) || 0);
    var re = new RegExp('^PJ-' + short + '-(\\d+)$');
    semua.forEach(function (x) { var m = re.exec(x.id); if (m && Number(m[1]) > seq) seq = Number(m[1]); });
    seq++;
    p.setProperty(seqKey, String(seq));
    var id = 'PJ-' + short + '-' + ('000' + seq).slice(-4);
    var nama = kode.map(function (k) { return items[k].nama; });
    var sh = pinjamSheet_();
    var catatan = petugas.toLowerCase() !== String(u.nama).toLowerCase() ? '[' + fmtDate_(new Date()) + '] Dicatat oleh ' + u.nama : '';
    sh.appendRow([id, new Date(), peminjam, kontakTeks_(wa), str_(d.keperluan, 200), tp, tk, 'Dipinjam', kode.join(', '), nama.join('; '), '', '', catatan, petugas, '', '', bidang, persetujuan]);
    kode.forEach(function (k) { log_(k, 'Pinjam', '', '', '', str_(d.keperluan, 200), 'Dipinjam ' + peminjam + ' (' + id + ') sampai ' + fmtDate_(tk) + '. Diserahkan oleh ' + petugas + ', disetujui ' + persetujuan, u.nama); });
    notif_('pinjam', 'Dipinjam: ' + peminjam + ' (' + id + ')', kode.length + ' barang · kembali ' + fmtDate_(tk) + ' · diserahkan ' + petugas + (d.keperluan ? ' · ' + str_(d.keperluan, 60) : ''), u.nama, '', id);
    var list = readPinjam_();
    return { ok: true, pinjam: list.filter(function (x) { return x.id === id; })[0], aktif: pinjamAktif_(list) };
  });
}
function cariPinjam_(id) {
  var pj = readPinjam_().filter(function (x) { return x.id === String(id || '').trim(); })[0];
  if (!pj) throw new Error('Peminjaman ' + id + ' tidak ditemukan.');
  return pj;
}
function kembalikanPinjam(a, d) {
  var u = auth_(a, false);
  return withLock_(function () {
    var pj = cariPinjam_(d.id);
    if (pj.status === 'Selesai' || pj.status === 'Dibatalkan') throw new Error('Peminjaman ' + pj.id + ' sudah ' + pj.status.toLowerCase() + '.');
    var kembali = []; (d.kode || []).forEach(function (k) { k = cleanKode_(k); k = kodeBaru_(k) || k; if (pj.sisa.indexOf(k) >= 0 && kembali.indexOf(k) < 0) kembali.push(k); });
    if (!kembali.length) throw new Error('Centang minimal satu barang yang dikembalikan.');
    var balik = pj.balik.concat(kembali), sisa = pj.kode.filter(function (k) { return balik.indexOf(k) < 0; });
    var status = sisa.length ? 'Kembali sebagian' : 'Selesai';
    var catatan = str_(d.catatan, 300), now = new Date();
    var pengembali = str_(d.pengembali, 60) || pj.peminjam, penerima = str_(d.penerima, 60) || u.nama;
    var cat = pj.catatan + (catatan ? (pj.catatan ? '\n' : '') + '[' + fmtDate_(now) + '] ' + catatan : '');
    var sh = pinjamSheet_();
    sh.getRange(pj.row, 8).setValue(status);
    sh.getRange(pj.row, 11, 1, 6).setValues([[balik.join(', '), now, cat, pj.petugas, gabungNama_(pj.petugasBalik, penerima), gabungNama_(pj.pengembali, pengembali)]]);
    kembali.forEach(function (k) { log_(k, 'Kembali', '', '', '', '', 'Dikembalikan oleh ' + pengembali + (pengembali.toLowerCase() !== pj.peminjam.toLowerCase() ? ' (peminjam: ' + pj.peminjam + ')' : '') + ', diterima ' + penerima + ' (' + pj.id + ')' + (catatan ? '. ' + catatan : ''), u.nama); });
    notif_('kembali', (sisa.length ? 'Kembali sebagian: ' : 'Dikembalikan: ') + pj.peminjam + ' (' + pj.id + ')',
      kembali.length + ' barang kembali · dibawa ' + pengembali + ', diterima ' + penerima + (sisa.length ? ' · ' + sisa.length + ' belum kembali' : ' · lengkap'), u.nama, '', pj.id);
    var list = readPinjam_();
    return { ok: true, pinjam: list.filter(function (x) { return x.id === pj.id; })[0], kurang: sisa, aktif: pinjamAktif_(list) };
  });
}
function batalPinjam(a, d) {
  var u = auth_(a, true);
  return withLock_(function () {
    var pj = cariPinjam_(d.id);
    if (pj.status === 'Selesai' || pj.status === 'Dibatalkan') throw new Error('Peminjaman ' + pj.id + ' sudah ' + pj.status.toLowerCase() + '.');
    var sh = pinjamSheet_();
    sh.getRange(pj.row, 8).setValue('Dibatalkan');
    sh.getRange(pj.row, 13).setValue(pj.catatan + (pj.catatan ? '\n' : '') + '[' + fmtDate_(new Date()) + '] Dibatalkan oleh ' + u.nama + (str_(d.alasan, 200) ? ': ' + str_(d.alasan, 200) : ''));
    pj.sisa.forEach(function (k) { log_(k, 'Kembali', '', '', '', '', 'Peminjaman ' + pj.id + ' dibatalkan', u.nama); });
    var list = readPinjam_();
    return { ok: true, pinjam: list.filter(function (x) { return x.id === pj.id; })[0], aktif: pinjamAktif_(list) };
  });
}

/* ----------------------------- foto dokumentasi lama ----------------------------- */
/* Folder foto lama: dari SITES + folder hasil impor foto Kesehatan */
var FOTO_KES_SHEET_ID = '1jlBcvXtHV5v09j9OrJTGbhbLkI-uUIgfbNtkyYUUk4o';
function fotoFolders_() {
  var m = {}; Object.keys(SITE.fotoLama).forEach(function (g) { m[g] = SITE.fotoLama[g]; });
  var kes = PropertiesService.getScriptProperties().getProperty(P_('FOTO_KES_FOLDER'));
  if (kes && !m['Kesehatan']) m['Kesehatan'] = kes;
  return m;
}
/**
 * Jalankan SEKALI dari editor Apps Script (pilih fungsi imporFotoKesehatan → Run).
 * Menyalin foto di tab "Gambar" spreadsheet inventaris Kesehatan ke folder Drive
 * "Foto Kesehatan (impor app)", nama file = nomor barang (001.jpg -> M-KES-001).
 * Aman dijalankan ulang: nomor yang sudah ada dilewati.
 */
function imporFotoKesehatan() {
  setSite_('cabang');
  var sh = SpreadsheetApp.openById(FOTO_KES_SHEET_ID).getSheetByName('Gambar');
  if (!sh) throw new Error('Tab "Gambar" tidak ditemukan di spreadsheet Kesehatan.');
  var p = PropertiesService.getScriptProperties(), fid = p.getProperty(P_('FOTO_KES_FOLDER')), folder = null;
  try { if (fid) folder = DriveApp.getFolderById(fid); } catch (e) { folder = null; }
  if (!folder) {
    folder = DriveApp.createFolder('Foto Kesehatan (impor app)');
    p.setProperty(P_('FOTO_KES_FOLDER'), folder.getId());
  }
  try { folder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) { console.warn('sharing: ' + e); }
  var ada = {}, it = folder.getFiles();
  while (it.hasNext()) { var f0 = it.next(); ada[String(f0.getName()).replace(/\.\w+$/, '')] = 1; }
  var vals = sh.getDataRange().getValues(), nRow = vals.length, nCol = nRow ? vals[0].length : 0;
  var token = ScriptApp.getOAuthToken(), ok = 0, lewat = 0, kosong = [], gagal = [];
  var over = {};
  sh.getImages().forEach(function (im) { try { var c = im.getAnchorCell(); over[c.getRow() + ':' + c.getColumn()] = im; } catch (e) {} });
  for (var r = 0; r < nRow; r++) for (var c = 0; c < nCol; c++) {
    var v = vals[r][c];
    if (typeof v !== 'number' || v < 1 || v > 9999 || v % 1) continue;
    var no = ('00' + v).slice(-3);
    if (ada[no]) { lewat++; continue; }
    var blob = null;
    for (var d = 0; d <= 4 && !blob && r + d < nRow; d++) {
      var x = vals[r + d][c], o = over[(r + d + 1) + ':' + (c + 1)];
      try {
        if (x && typeof x === 'object' && typeof x.getContentUrl === 'function') {
          var url = x.getContentUrl();
          if (url) blob = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: false }).getBlob();
        } else if (o && o.getUrl && o.getUrl()) {
          blob = UrlFetchApp.fetch(o.getUrl()).getBlob();
        }
      } catch (e) { gagal.push(no + ': ' + e.message); break; }
    }
    if (!blob) { if (!gagal.length || gagal[gagal.length - 1].indexOf(no + ':') !== 0) kosong.push(no); continue; }
    var ext = /png/i.test(blob.getContentType()) ? 'png' : 'jpg';
    folder.createFile(blob.setName(no + '.' + ext));
    ada[no] = 1; ok++;
  }
  var n = syncFotoLama_();
  var pesan = 'Foto Kesehatan: ' + ok + ' disalin, ' + lewat + ' sudah ada' +
    (kosong.length ? ', ' + kosong.length + ' tanpa foto (' + kosong.join(', ') + ')' : '') +
    (gagal.length ? ', ' + gagal.length + ' gagal: ' + gagal.join(' | ') : '') +
    '. Folder: ' + folder.getUrl() + ' · total file foto lama terbaca: ' + n;
  console.log(pesan);
  return pesan;
}
var FOTO_BASI_ = false;
function fotoLamaMap_(paksa) {
  var p = PropertiesService.getScriptProperties();
  var t = Number(p.getProperty(P_('FOTO_LAMA_T')) || 0), umur = Date.now() - t;
  var adaFolder = Object.keys(fotoFolders_()).length > 0;
  if (adaFolder && p.getProperty(P_('FOTO_LAMA_CFG')) !== JSON.stringify(fotoFolders_())) t = 0;
  FOTO_BASI_ = adaFolder && !paksa && t > 0 && umur > CFG.FOTO_LAMA_JAM * 3600 * 1000;
  if (paksa || (adaFolder && !t)) {
    try { syncFotoLama_(); } catch (e) {
      console.warn('syncFotoLama: ' + e);
      p.setProperty(P_('FOTO_LAMA_T'), String(Date.now() - (CFG.FOTO_LAMA_JAM - 1) * 3600 * 1000));
      p.setProperty(P_('FOTO_LAMA_CFG'), JSON.stringify(fotoFolders_()));
    }
  }
  var map = {};
  Object.keys(fotoFolders_()).forEach(function (g) {
    var prefix = CFG.TABLES[g].prefix, list = [];
    try { list = JSON.parse(p.getProperty(P_('FOTO_LAMA_' + g)) || '[]'); } catch (e) {}
    list.forEach(function (r) { for (var n = r[0]; n <= r[1]; n++) { var k = makeKode_(prefix, n); if (!map[k]) map[k] = r[2]; else if (map[k] !== r[2] && [].concat(map[k]).indexOf(r[2]) < 0) map[k] = [].concat(map[k], r[2]); } });
  });
  return map;
}
function syncFotoLama_() {
  var p = PropertiesService.getScriptProperties(), total = 0;
  Object.keys(fotoFolders_()).forEach(function (g) {
    var it = DriveApp.getFolderById(fotoFolders_()[g]).getFiles(), list = [];
    while (it.hasNext()) {
      var f = it.next(), m = String(f.getName()).trim().match(/^(\d{1,5})(?:\s*-\s*(\d{1,5}))?(?:\.[A-Za-z0-9]+)?$/);
      if (!m) continue;
      var a = Number(m[1]), b = Number(m[2] || m[1]);
      if (b < a || b - a > 500) continue;
      list.push([a, b, f.getId()]);
    }
    list.sort(function (x, y) { return x[0] - y[0]; });
    p.setProperty(P_('FOTO_LAMA_' + g), JSON.stringify(list));
    total += list.length;
  });
  p.setProperty(P_('FOTO_LAMA_T'), String(Date.now()));
  p.setProperty(P_('FOTO_LAMA_CFG'), JSON.stringify(fotoFolders_()));
  return total;
}
function segarkanFotoLama(a) {
  auth_(a, false);
  return { map: fotoLamaMap_(true) };
}
function muatUlangFotoLama(a) {
  auth_(a, true);
  var n = syncFotoLama_();
  return { ok: true, file: n, map: fotoLamaMap_() };
}

/* ----------------------------- notifikasi ----------------------------- */
function readNotif_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty(P_('NOTIF')) || '[]'); } catch (e) { return []; }
}
function notif_(jenis, judul, isi, oleh, kode, pj) {
  try {
    var p = PropertiesService.getScriptProperties();
    var seq = Number(p.getProperty(P_('NOTIF_SEQ')) || 0) + 1;
    var list = readNotif_();
    list.unshift({ id: seq, t: new Date().toISOString(), j: jenis, judul: String(judul).slice(0, 90), isi: String(isi || '').slice(0, 140), oleh: String(oleh || '').slice(0, 60), kode: kode || '', pj: pj || '' });
    if (list.length > CFG.NOTIF_MAKS) list.length = CFG.NOTIF_MAKS;
    var str = JSON.stringify(list);
    while (str.length > 8500 && list.length > 1) { list.pop(); str = JSON.stringify(list); }
    p.setProperty(P_('NOTIF'), str); p.setProperty(P_('NOTIF_SEQ'), String(seq));
    if (PUSH_ANTRI_) PUSH_ANTRI_.push(list[0]);
    else { try { kirimPush_(list[0]); } catch (e2) { console.warn('push: ' + e2); } }
  } catch (e) { console.warn('notif: ' + e); }
}
function getNotif(a, setelah) {
  auth_(a, false);
  try {
    var p = PropertiesService.getScriptProperties();
    if (Date.now() - Number(p.getProperty(P_('PINJAM_CEK_T')) || 0) > 10 * 60 * 1000) { p.setProperty(P_('PINJAM_CEK_T'), String(Date.now())); cekTelat_(readPinjam_()); }
  } catch (e) { console.warn('cekTelat: ' + e); }
  var n = Number(setelah) || 0;
  return readNotif_().filter(function (x) { return x.id > n; });
}

/* ----------------------------- notifikasi HP (Web Push) ----------------------------- */
var PUSH_HOST = /^https:\/\/(fcm\.googleapis\.com|android\.googleapis\.com|updates\.push\.services\.mozilla\.com|[a-z0-9.-]+\.push\.apple\.com|[a-z0-9-]+\.notify\.windows\.com)\//i;
function cekTerjadwal() {
  SITE_ORDER.forEach(function (k) {
    setSite_(k);
    try { PropertiesService.getScriptProperties().setProperty(P_('PINJAM_CEK_T'), String(Date.now())); cekTelat_(readPinjam_()); }
    catch (e) { console.warn('cekTerjadwal ' + k + ': ' + e); }
  });
  setSite_(SITE_ORDER[0]);
}
function pushKunci_() {
  try {
    var p = PropertiesService.getScriptProperties();
    if (!p.getProperty('TRIGGER_JAM')) {
      p.setProperty('TRIGGER_JAM', '1');
      if (!ScriptApp.getProjectTriggers().some(function (tr) { return tr.getHandlerFunction() === 'cekTerjadwal'; })) ScriptApp.newTrigger('cekTerjadwal').timeBased().everyHours(1).create();
    }
    return vapid_().pub;
  } catch (e) { console.warn('pushKunci: ' + e); return ''; }
}
function daftarPush(a, d) {
  var u = auth_(a, false);
  var ep = String((d && d.endpoint) || '');
  if (ep.length > 1000 || !PUSH_HOST.test(ep)) throw new Error('Alamat notifikasi HP tidak dikenal.');
  var p = PropertiesService.getScriptProperties(), key = pushKey_(SITE.key, ep), lama = p.getProperty(key), rec = null;
  try { rec = lama && JSON.parse(lama); } catch (e) {}
  rec = { e: ep, n: u.nama, r: u.role, t: rec ? rec.t : Number(p.getProperty(P_('NOTIF_SEQ')) || 0), w: new Date().toISOString() };
  p.setProperty(key, JSON.stringify(rec));
  return { ok: true };
}
function hapusPush(a, d) {
  var ep = String((d && d.endpoint) || '');
  try { auth_(a, false); } catch (e) { if (a && a.site) setSite_(a.site); }
  if (ep) PropertiesService.getScriptProperties().deleteProperty(pushKey_(SITE.key, ep));
  return { ok: true };
}
function pushKey_(site, ep) { return 'PUSHD_' + site + '_' + b64u_(sha256_(ep)).slice(0, 22); }
function pushDevices_(site) {
  var all = PropertiesService.getScriptProperties().getProperties(), pre = 'PUSHD_' + site + '_', out = [];
  Object.keys(all).forEach(function (k) {
    if (k.indexOf(pre) !== 0) return;
    try { out.push({ key: k, d: JSON.parse(all[k]) }); } catch (e) {}
  });
  return out;
}
function namaDi_(nama, oleh) {
  nama = String(nama || '').trim().toLowerCase();
  return !!nama && String(oleh || '').split(',').some(function (x) { return x.trim().toLowerCase() === nama; });
}
function kirimPush_(item) {
  var devs = pushDevices_(SITE.key).filter(function (x) { return !namaDi_(x.d.n, item.oleh); });
  if (!devs.length) return 0;
  kirimKe_(devs);
  return devs.length;
}
function kirimKe_(devs) {
  if (!devs.length) return [];
  var v = vapid_(), jwt = {};
  var reqs = devs.map(function (x) {
    var aud = x.d.e.match(/^https:\/\/[^\/]+/)[0];
    jwt[aud] = jwt[aud] || vapidJwt_(aud);
    return { url: x.d.e, method: 'post', muteHttpExceptions: true,
      headers: { Authorization: 'vapid t=' + jwt[aud] + ', k=' + v.pub, TTL: '86400', Urgency: 'high', Topic: 'inv' + SITE.key } };
  });
  var res = UrlFetchApp.fetchAll(reqs), p = PropertiesService.getScriptProperties();
  return res.map(function (r, i) {
    var c = r.getResponseCode(), msg = String(r.getContentText() || '').slice(0, 200);
    if (c === 404 || c === 410) p.deleteProperty(devs[i].key);
    else if (c >= 300) console.warn('push ' + c + ': ' + msg);
    return { nama: devs[i].d.n, host: devs[i].d.e.split('/')[2], kode: c, pesan: c >= 300 ? msg : '' };
  });
}
function mintaIzinKirim_() {
  if (ScriptApp.requireScopes) ScriptApp.requireScopes(ScriptApp.AuthMode.FULL, ['https://www.googleapis.com/auth/script.external_request']);
}
function izinKurang_(e) { return /UrlFetchApp|external_request|izin|permission/i.test(String(e && e.message || e)); }
function tesPush(a) {
  var u = auth_(a, false), p = PropertiesService.getScriptProperties();
  var out = { bigint: typeof BigInt === 'function', kunci: '', trigger: false, semua: 0, hp: [] };
  try { out.kunci = vapid_().pub ? 'ok' : 'kosong'; } catch (e) { out.kunci = 'gagal: ' + e.message; return out; }
  try { out.trigger = ScriptApp.getProjectTriggers().some(function (tr) { return tr.getHandlerFunction() === 'cekTerjadwal'; }); } catch (e) {}
  var devs = pushDevices_(SITE.key);
  out.semua = devs.length;
  var milik = devs.filter(function (x) { return namaDi_(x.d.n, u.nama); });
  milik.forEach(function (x) { x.d.tes = new Date().toISOString(); p.setProperty(x.key, JSON.stringify(x.d)); });
  try { out.hp = kirimKe_(milik); } catch (e) { out.err = String(e.message || e); out.izin = !izinKurang_(e); }
  return out;
}
function cekNotifikasi() {
  mintaIzinKirim_();
  Logger.log('BigInt: ' + (typeof BigInt === 'function' ? 'ada' : 'TIDAK ADA (aktifkan runtime V8 di Project Settings)'));
  try { Logger.log('Kunci VAPID: ' + (vapid_().pub ? 'ok' : 'kosong')); } catch (e) { Logger.log('Kunci VAPID GAGAL: ' + e); return; }
  Logger.log('Trigger cek terlambat tiap jam: ' + (ScriptApp.getProjectTriggers().some(function (tr) { return tr.getHandlerFunction() === 'cekTerjadwal'; }) ? 'ada' : 'BELUM (jalankan setup)'));
  Logger.log('Alamat web app: ' + getAppUrl_());
  SITE_ORDER.forEach(function (k) {
    setSite_(k);
    var devs = pushDevices_(k), p = PropertiesService.getScriptProperties();
    Logger.log('== ' + SITE.nama + ': ' + devs.length + ' HP terdaftar');
    devs.forEach(function (x) { x.d.tes = new Date().toISOString(); p.setProperty(x.key, JSON.stringify(x.d)); });
    try {
      kirimKe_(devs).forEach(function (h) { Logger.log('  ' + h.nama + ' (' + h.host + '): kode ' + h.kode + (h.pesan ? ' ' + h.pesan : '')); });
    } catch (e) { Logger.log('  GAGAL mengirim: ' + e); }
  });
  setSite_(SITE_ORDER[0]);
}
function pushAmbil_(ep) {
  var p = PropertiesService.getScriptProperties(), items = [];
  SITE_ORDER.forEach(function (k) {
    var key = pushKey_(k, ep), raw = p.getProperty(key); if (!raw) return;
    var rec; try { rec = JSON.parse(raw); } catch (e) { return; }
    if (rec.e !== ep) return;
    setSite_(k);
    var list = readNotif_(), maks = rec.t || 0, pendek = SITE.nama;
    var ubah = false;
    if (rec.tes) {
      ubah = true;
      items.push({ site: k, id: 1e12, j: 'tes', tag: 'mm-tes-' + k, title: 'Notifikasi tes berhasil', body: 'Notifikasi HP sudah jalan · ' + pendek, kode: '', pj: '' });
      delete rec.tes;
    }
    list.filter(function (n) { return n.id > (rec.t || 0); }).forEach(function (n) {
      maks = Math.max(maks, n.id);
      if (namaDi_(rec.n, n.oleh)) return;
      items.push({ site: k, id: n.id, j: n.j, tag: 'mm-' + k + '-' + n.id, title: n.judul,
        body: (n.isi ? n.isi + ' · ' : '') + 'oleh ' + n.oleh + ' · ' + pendek, kode: n.kode || '', pj: n.pj || '' });
    });
    if (ubah || maks !== rec.t) { rec.t = maks; p.setProperty(key, JSON.stringify(rec)); }
  });
  setSite_(SITE_ORDER[0]);
  items.sort(function (a, b) { return b.id - a.id; });
  return { items: items.slice(0, 6) };
}
function pushSub_() { var u = getAppUrl_(); return /^https:\/\//.test(u) ? u.split('?')[0] : 'https://script.google.com'; }
function vapidJwt_(aud) {
  var c = CacheService.getScriptCache(), ck = 'vapid_jwt_' + aud, hit = c.get(ck);
  if (hit) return hit;
  var input = b64u_(JSON.stringify({ typ: 'JWT', alg: 'ES256' })) + '.' + b64u_(JSON.stringify({ aud: aud, exp: Math.floor(Date.now() / 1000) + 3600, sub: pushSub_() }));
  var jwt = input + '.' + es256_(input, vapid_().d);
  c.put(ck, jwt, 45 * 60);
  return jwt;
}
function vapid_() {
  var p = PropertiesService.getScriptProperties(), d = p.getProperty('VAPID_D'), pub = p.getProperty('VAPID_PUB');
  if (d && pub) return { d: d, pub: pub };
  var E = ec_(), seed = sha256_(Utilities.getUuid() + Utilities.getUuid() + Utilities.getUuid() + Utilities.getUuid() + Date.now() + Math.random());
  var k = ecMod_(bytesBig_(seed), E.n - E.one) + E.one;
  var Q = ecAffine_(ecMul_(k, E.G));
  d = b64u_(bigBytes_(k)); pub = b64u_([4].concat(bigBytes_(Q.x), bigBytes_(Q.y)));
  p.setProperty('VAPID_D', d); p.setProperty('VAPID_PUB', pub);
  return { d: d, pub: pub };
}
var EC__ = null;
function ec_() {
  if (EC__) return EC__;
  var B = BigInt;
  EC__ = { zero: B(0), one: B(1), two: B(2), three: B(3), four: B(4), eight: B(8),
    p: B('0xFFFFFFFF00000001000000000000000000000000FFFFFFFFFFFFFFFFFFFFFFFF'),
    n: B('0xFFFFFFFF00000000FFFFFFFFFFFFFFFFBCE6FAADA7179E84F3B9CAC2FC632551') };
  EC__.G = [B('0x6B17D1F2E12C4247F8BCE6E563A440F277037D812DEB33A0F4A13945D898C296'), B('0x4FE342E2FE1A7F9B8EE7EB4A7C0F9E162BCE33576B315ECECBB6406837BF51F5'), EC__.one];
  return EC__;
}
function ecMod_(a, m) { var r = a % m; return r < ec_().zero ? r + m : r; }
function ecInv_(a, m) {
  var E = ec_(), lm = E.one, hm = E.zero, low = ecMod_(a, m), high = m;
  while (low > E.one) { var r = high / low, nm = hm - lm * r, nw = high - low * r; hm = lm; high = low; lm = nm; low = nw; }
  return ecMod_(lm, m);
}
function ecDbl_(P) {
  var E = ec_(), p = E.p;
  if (P[2] === E.zero || P[1] === E.zero) return [E.zero, E.one, E.zero];
  var X = P[0], Y = P[1], Z = P[2];
  var dl = ecMod_(Z * Z, p), gm = ecMod_(Y * Y, p), bt = ecMod_(X * gm, p), al = ecMod_(E.three * (X - dl) * (X + dl), p);
  var X3 = ecMod_(al * al - E.eight * bt, p);
  var Z3 = ecMod_((Y + Z) * (Y + Z) - gm - dl, p);
  var Y3 = ecMod_(al * (E.four * bt - X3) - E.eight * gm * gm, p);
  return [X3, Y3, Z3];
}
function ecAdd_(P, Q) {
  var E = ec_(), p = E.p;
  if (P[2] === E.zero) return Q; if (Q[2] === E.zero) return P;
  var Z1Z1 = ecMod_(P[2] * P[2], p), Z2Z2 = ecMod_(Q[2] * Q[2], p);
  var U1 = ecMod_(P[0] * Z2Z2, p), U2 = ecMod_(Q[0] * Z1Z1, p);
  var S1 = ecMod_(P[1] * Q[2] * Z2Z2, p), S2 = ecMod_(Q[1] * P[2] * Z1Z1, p);
  var H = ecMod_(U2 - U1, p), r = ecMod_(E.two * (S2 - S1), p);
  if (H === E.zero) return r === E.zero ? ecDbl_(P) : [E.zero, E.one, E.zero];
  var I = ecMod_(E.four * H * H, p), J = ecMod_(H * I, p), V = ecMod_(U1 * I, p);
  var X3 = ecMod_(r * r - J - E.two * V, p);
  var Y3 = ecMod_(r * (V - X3) - E.two * S1 * J, p);
  var Z3 = ecMod_(((P[2] + Q[2]) * (P[2] + Q[2]) - Z1Z1 - Z2Z2) * H, p);
  return [X3, Y3, Z3];
}
function ecMul_(k, P) {
  var E = ec_(), R = [E.zero, E.one, E.zero], bits = k.toString(2);
  for (var i = 0; i < bits.length; i++) { R = ecDbl_(R); if (bits.charAt(i) === '1') R = ecAdd_(R, P); }
  return R;
}
function ecAffine_(P) {
  var E = ec_(), zi = ecInv_(P[2], E.p), zi2 = ecMod_(zi * zi, E.p);
  return { x: ecMod_(P[0] * zi2, E.p), y: ecMod_(P[1] * zi2 * zi, E.p) };
}
function es256_(input, dB64) {
  var E = ec_(), n = E.n, x = b64uBytes_(dB64), d = bytesBig_(x);
  var h = sha256_(input), z = bytesBig_(h), hb = bigBytes_(ecMod_(z, n));
  var V = [], K = []; for (var i = 0; i < 32; i++) { V.push(1); K.push(0); }
  K = hmac_(K, V.concat([0], x, hb)); V = hmac_(K, V);
  K = hmac_(K, V.concat([1], x, hb)); V = hmac_(K, V);
  for (var t = 0; t < 100; t++) {
    V = hmac_(K, V);
    var k = bytesBig_(V);
    if (k >= E.one && k < n) {
      var r = ecMod_(ecAffine_(ecMul_(k, E.G)).x, n);
      if (r !== E.zero) {
        var s = ecMod_(ecInv_(k, n) * (z + r * d), n);
        if (s !== E.zero) return b64u_(bigBytes_(r).concat(bigBytes_(s)));
      }
    }
    K = hmac_(K, V.concat([0])); V = hmac_(K, V);
  }
  throw new Error('ES256 gagal');
}
function u8_(b) { return Array.prototype.map.call(b, function (x) { return x & 255; }); }
function s8_(b) { return b.map(function (x) { return x > 127 ? x - 256 : x; }); }
function sha256_(v) { return u8_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, typeof v === 'string' ? v : s8_(v), Utilities.Charset.UTF_8)); }
function hmac_(key, data) { return u8_(Utilities.computeHmacSha256Signature(s8_(data), s8_(key))); }
function b64u_(v) { return Utilities.base64EncodeWebSafe(typeof v === 'string' ? v : s8_(v)).replace(/=+$/, ''); }
function b64uBytes_(s) { return u8_(Utilities.base64DecodeWebSafe(s + '===='.slice((s.length % 4) || 4))); }
function bytesBig_(b) { var h = ''; for (var i = 0; i < b.length; i++) h += (b[i] < 16 ? '0' : '') + b[i].toString(16); return BigInt('0x' + (h || '0')); }
function bigBytes_(x) { var h = x.toString(16); while (h.length < 64) h = '0' + h; var out = []; for (var i = 0; i < 64; i += 2) out.push(parseInt(h.substr(i, 2), 16)); return out; }

function fotoDariLog_(r) {
  var m = String(r.keterangan || '').match(/https:\/\/drive\.google\.com\/file\/d\/[\w-]+\/view/g) || [];
  return m.map(function (u) { return { url: u, waktu: r.waktu, jenis: r.jenis }; });
}
function ketTanpaFoto_(t) {
  return String(t || '').split('\n').filter(function (l) { return !/^Foto( utama)?( lama)?:/i.test(l.trim()); }).join('\n').trim().slice(0, 300);
}

function getRiwayat(a, kode) {
  auth_(a, false);
  kode = cleanKode_(kode);
  var seg = [], prev = [];
  readLog_().forEach(function (r) {
    if (r.kode !== kode) return;
    if (r.jenis === 'Hapus') { prev = seg.concat([r]); seg = []; } else seg.push(r);
  });
  return (seg.length || !prev.length ? seg : prev).reverse();
}
function itemLog_(kode) {
  var out = [];
  readLog_().forEach(function (r) {
    if (r.kode !== kode) return;
    if (r.jenis === 'Hapus') out = []; else out.push(r);
  });
  return out;
}

/* ----------------------------- API: petugas ----------------------------- */
function lapor(a, d) {
  var u = auth_(a, false);
  return withLock_(function () {
    var it = findItem_(d.kode);
    var kondisi = pickKondisi_(d.kondisi, true);
    var ket = kerusakanKet_(kondisi, d.kerusakan) + req_(d.keterangan, 'Keterangan kerusakan');
    var url = saveFoto_(it.kode, d.foto, 'lapor');
    if (url) ket += '\nFoto: ' + url;
    setApp_(it.kode, { kondisi: kondisi }, it);
    var entry = log_(it.kode, 'Lapor', kondisi, '', '', '', ket, u.nama);
    notif_('lapor', kondisi + ': ' + it.kode + ' ' + it.nama, str_(d.keterangan, 140), u.nama, it.kode);
    it.masalah = masalahDari_(it, entry);
    return { ok: true, item: it, entry: entry };
  });
}
function masalahDari_(it, entry) {
  if (CFG.KONDISI_PERHATIAN.indexOf(it.kondisi) < 0) return null;
  return { waktu: entry.waktu, jenis: entry.jenis, petugas: entry.petugas, ket: ketTanpaFoto_(entry.keterangan) };
}
function kerusakanKet_(kondisi, kerusakan) {
  if (kondisi !== 'Rusak ringan' && kondisi !== 'Rusak berat') return '';
  var j = String(kerusakan || '').split(',').map(function (x) { return x.replace(/[\r\n]+/g, ' ').trim().slice(0, 40); }).filter(String).slice(0, 8);
  return j.length ? 'Jenis kerusakan: ' + j.join(', ') + '\n' : '';
}
function cek(a, d) {
  var u = auth_(a, false);
  return withLock_(function () {
    var it = findItem_(d.kode);
    var kondisi = pickKondisi_(d.kondisi, true);
    var patch = { kondisi: kondisi };
    if (d.kelengkapan != null) patch.kelengkapan = str_(d.kelengkapan, 500);
    if (d.catatan != null && String(d.catatan).trim()) patch.catatan = str_(d.catatan, 1000);
    var url = saveFoto_(it.kode, d.foto, 'cek');
    var ket = (kerusakanKet_(kondisi, d.kerusakan) + str_(d.catatan, 1000)).replace(/\n+$/, '');
    if (url) {
      if (!it.foto) patch.foto = url; else ket += (ket ? '\n' : '') + 'Foto: ' + url;
    }
    setApp_(it.kode, patch, it);
    var entry = log_(it.kode, 'Cek', kondisi, '', '', str_(d.kegiatan, 200), ket || (d.kelengkapan ? 'Kelengkapan: ' + d.kelengkapan : ''), u.nama);
    it.lastCek = entry.waktu;
    it.masalah = masalahDari_(it, entry);
    return { ok: true, item: it, entry: entry };
  });
}
function pindah(a, d) {
  var u = auth_(a, false);
  return withLock_(function () {
    var it = findItem_(d.kode);
    var ke = req_(d.ke, 'Lokasi tujuan');
    var dari = it.lokasi;
    setApp_(it.kode, { lokasi: ke }, it);
    var entry = log_(it.kode, 'Pindah', it.kondisi, dari, ke, str_(d.kegiatan, 200), str_(d.keterangan, 1000), u.nama);
    return { ok: true, item: it, entry: entry };
  });
}

/* ----------------------------- API: admin ----------------------------- */
function addItem(a, d) {
  var u = auth_(a, true);
  return withLock_(function () {
    var grup = CFG.TABLES[d.grup] ? d.grup : Object.keys(CFG.TABLES)[0];
    cekKunci_(grup);
    var t = CFG.TABLES[grup];
    var sh = tableSheet_(grup);
    var nama = req_(d.nama, 'Nama inventaris');
    var tgl = parseDate_(d.tgl) || new Date();
    var harga = num_(d.harga), qty = num_(d.qty) || 1;
    var status = CFG.STATUS.indexOf(d.status) >= 0 ? d.status : 'Wakaf';

    ensureCodes_();
    var rows = readTable_(grup);
    var lastRow = rows.length ? rows[rows.length - 1].row : t.firstRow - 1;
    var r = lastRow + 1;
    var maxNo = 0, maxKode = 0;
    rows.forEach(function (x) {
      var n = Number(x.v[C.NO]); if (n > maxNo) maxNo = n;
      var k = kodeNum_(x.v[C.KODE], t.prefix); if (k > maxKode) maxKode = k;
    });
    var kode = makeKode_(t.prefix, maxKode + 1);

    if (r > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 50);
    var target = sh.getRange(r, t.start, 1, TABLE_WIDTH);
    if (target.getValues()[0].some(function (v, i) { return i !== C.TOTAL && i !== C.UMUR && v !== '' && v !== null; })) {
      throw new Error('Baris ' + r + ' di tab ' + t.sheet + ' tidak kosong. Cek sheet secara manual.');
    }
    sh.getRange(r, t.start, 1, C.QTY + 1).setValues([[kode, maxNo + 1, tgl,
      str_(d.jenis, 100) || ({ 'Media': 'Media MAF', 'Multimedia': 'Vendor' }[grup] || ''), nama, str_(d.kategori, 100), harga, qty]]);
    sh.getRange(r, t.start + C.STATUS).setValue(status);

    var foto = saveFoto_(kode, d.foto, 'foto');
    setApp_(kode, {
      lokasi: str_(d.lokasi, 200), kondisi: pickKondisi_(d.kondisi || 'Baik', false),
      kelengkapan: str_(d.kelengkapan, 500), foto: foto, catatan: str_(d.catatan, 1000)
    });
    var entry = log_(kode, 'Edit', d.kondisi || 'Baik', '', str_(d.lokasi, 200), '', 'Barang baru ditambahkan (' + grup + ', baris ' + r + ')', u.nama);
    clearRingkasan_();
    notif_('barang', 'Barang baru: ' + kode + ' ' + nama, grup + (str_(d.lokasi, 200) ? ' · ' + str_(d.lokasi, 200) : '') + (harga ? ' · Rp' + harga.toLocaleString('id-ID') : '') + (qty > 1 ? ' · ' + qty + ' unit' : ''), u.nama, kode);
    return { kode: kode, row: r, item: findItem_(kode), entry: entry };
  });
}

function editItem(a, d) {
  var u = auth_(a, true);
  return withLock_(function () {
    var it = findItem_(d.kode);
    var t = CFG.TABLES[it.grup];
    var sh = tableSheet_(it.grup);
    var changes = [];
    var cur = sh.getRange(it.row, t.start, 1, TABLE_WIDTH).getValues()[0];

    function setCell(off, val, label, oldShown) {
      cekKunci_(it.grup);
      sh.getRange(it.row, t.start + off).setValue(val);
      changes.push(label + ': ' + oldShown + ' → ' + (isDate_(val) ? fmtDate_(val) : val));
    }
    if (d.nama != null && str_(d.nama, 200) && str_(d.nama, 200) !== String(cur[C.NAMA])) setCell(C.NAMA, str_(d.nama, 200), 'Nama', cur[C.NAMA]);
    if (d.kategori != null && str_(d.kategori, 100) !== String(cur[C.KATEGORI])) setCell(C.KATEGORI, str_(d.kategori, 100), 'Kategori', cur[C.KATEGORI]);
    if (d.jenis != null && str_(d.jenis, 100) !== String(cur[C.JENIS])) setCell(C.JENIS, str_(d.jenis, 100), 'Jenis perolehan', cur[C.JENIS]);
    if (d.tgl) {
      var nd = parseDate_(d.tgl), od = parseDate_(cur[C.TGL]);
      if (nd && (!od || fmtDate_(nd) !== fmtDate_(od))) setCell(C.TGL, nd, 'Tgl', od ? fmtDate_(od) : cur[C.TGL]);
    }
    if (d.harga !== '' && d.harga != null && num_(d.harga) !== num_(cur[C.HARGA])) setCell(C.HARGA, num_(d.harga), 'Harga', cur[C.HARGA]);
    if (d.qty !== '' && d.qty != null && num_(d.qty) !== num_(cur[C.QTY])) setCell(C.QTY, num_(d.qty), 'QTY', cur[C.QTY]);
    if (d.status && CFG.STATUS.indexOf(d.status) >= 0 && d.status !== cur[C.STATUS]) setCell(C.STATUS, d.status, 'Status', cur[C.STATUS]);

    var patch = {};
    [['lokasi', 'Lokasi', 200], ['kelengkapan', 'Kelengkapan', 500], ['catatan', 'Catatan', 1000]].forEach(function (f) {
      if (d[f[0]] != null && str_(d[f[0]], f[2]) !== String(it[f[0]] || '')) {
        patch[f[0]] = str_(d[f[0]], f[2]); changes.push(f[1] + ': ' + (it[f[0]] || '-') + ' → ' + (patch[f[0]] || '-'));
      }
    });
    if (d.kondisi && d.kondisi !== it.kondisi) { patch.kondisi = pickKondisi_(d.kondisi, false); changes.push('Kondisi: ' + it.kondisi + ' → ' + patch.kondisi); }
    var url = saveFoto_(it.kode, d.foto, 'foto');
    if (url) { patch.foto = url; changes.push(it.foto ? 'Foto utama diganti\nFoto utama lama: ' + it.foto : 'Foto utama ditambahkan'); }
    var lokasiLama = it.lokasi, kondisiLama = it.kondisi;
    if (Object.keys(patch).length) setApp_(it.kode, patch, it);
    if (!changes.length) return { ok: true, changes: 0, item: it };
    clearRingkasan_();
    var entry = log_(it.kode, 'Edit', patch.kondisi || kondisiLama, patch.lokasi != null ? lokasiLama : '', patch.lokasi != null ? patch.lokasi : '', '', changes.join('\n'), u.nama);
    var baru = findItem_(it.kode);
    return { ok: true, changes: changes.length, item: baru, entry: entry };
  });
}

/* ----------------------------- API: tugas petugas ----------------------------- */
function getTugas(a) {
  auth_(a, false);
  var hit = cacheGet_(tugasCacheKey_());
  if (hit) return hit;
  var res = readTugas_();
  cachePut_(tugasCacheKey_(), res, 600);
  return res;
}
var TUGAS_CACHE = 'tugas_v1';
function tugasCacheKey_() { return TUGAS_CACHE + '_' + SITE.key; }
function clearTugasCache_() { try { cacheDel_(tugasCacheKey_()); } catch (e) {} }

var BUKAN_TUGAS = ['Rekap', 'Data App', 'Riwayat', 'Pengguna', 'Peminjaman', 'Input Pekanan', 'Database Pekanan', 'REKAPAN HARIAN', 'Kalibrasi Kesehatan', 'SRC Kesehatan', 'SRC Pendidikan', 'SRC Supporting'];
function isTugasSheet_(sh) {
  if (!sh) return false;
  if (CFG.TUGAS_HARIAN.indexOf(sh.getName()) >= 0) return true;
  if (BUKAN_TUGAS.indexOf(sh.getName()) >= 0 || CFG.TABLES[sh.getName()]) return false;
  if (sh.getLastColumn() < 6) return false;
  var h = sh.getRange(1, 1, 1, 6).getValues()[0];
  return String(h[0]).trim().toLowerCase() === 'timestamp' && /TUGAS/i.test(String(h[4])) && /NAMA/i.test(String(h[5]));
}
function tugasAreas_() { return getSS_().getSheets().filter(isTugasSheet_).map(function (sh) { return sh.getName(); }); }
function addArea(a, d) {
  auth_(a, true);
  var nama = str_(d && d.nama, 40).toUpperCase().replace(/[\[\]*?:\/\\']/g, '').trim();
  if (!nama) throw new Error('Nama area wajib diisi.');
  return withLock_(function () {
    var ss = getSS_();
    if (ss.getSheetByName(nama)) throw new Error('Tab "' + nama + '" sudah ada di spreadsheet.');
    var areas = tugasAreas_(), pek = ss.getSheetByName(CFG.TUGAS_PEKANAN);
    var idx = pek ? pek.getIndex() - 1 : ss.getSheets().length;
    var sh = ss.insertSheet(nama, idx);
    sh.getRange(1, 1, 1, CFG.TUGAS_HEADERS.length).setValues([CFG.TUGAS_HEADERS]).setFontWeight('bold');
    if (areas.length) {
      var tpl = ss.getSheetByName(areas[0]);
      try { tpl.getRange(1, 1, 1, CFG.TUGAS_HEADERS.length).copyTo(sh.getRange(1, 1, 1, CFG.TUGAS_HEADERS.length), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false); } catch (e) {}
    }
    sh.setFrozenRows(1);
    clearTugasCache_();
    return { ok: true, area: nama };
  });
}
function readTugas_() {
  var ss = getSS_(), names = {}, ketSet = {};
  var areas = tugasAreas_().map(function (area) {
    var sh = ss.getSheetByName(area), entries = [], freq = {};
    if (sh && sh.getLastRow() >= 2) {
      sh.getRange(2, 1, sh.getLastRow() - 1, 7).getValues().forEach(function (r, i) {
        if (!r[0] && !r[4]) return;
        var e = tugasRow_(area, i + 2, r);
        entries.push(e);
        if (e.tugas) freq[e.tugas] = (freq[e.tugas] || 0) + 1;
        String(e.nama).split(',').forEach(function (n) { n = n.trim(); if (n) names[n] = (names[n] || 0) + 1; });
        if (e.ket) ketSet[e.ket] = 1;
      });
    }
    var tasks = Object.keys(freq).sort(function (x, y) { return freq[y] - freq[x]; });
    entries.sort(function (x, y) { return y.ms - x.ms; });
    return { area: area, ada: !!sh, tasks: tasks, total: entries.length, entries: entries.slice(0, 80) };
  });
  var pek = ss.getSheetByName(CFG.TUGAS_PEKANAN), pekanan = { ada: !!pek, headers: [], entries: [] };
  if (pek) {
    var w = Math.max(3, pek.getLastColumn());
    pekanan.headers = pek.getRange(1, 1, 1, w).getValues()[0].map(String).filter(function (h, i) { return h || i < 3; });
    if (pek.getLastRow() >= 2) {
      pek.getRange(2, 1, pek.getLastRow() - 1, pekanan.headers.length).getValues().forEach(function (r, i) {
        if (!r[0] && !r[1]) return;
        var t = isDate_(r[0]) ? r[0] : parseDate_(r[0]);
        pekanan.entries.push({ row: i + 2, ms: t ? t.getTime() : 0, waktu: t ? t.toISOString() : '', nilai: r.map(function (v) { return isDate_(v) ? v.toISOString() : String(v); }) });
      });
      pekanan.entries.sort(function (x, y) { return y.ms - x.ms; });
    }
  }
  return {
    areas: areas, pekanan: pekanan, bulanList: CFG.BULAN_EN,
    names: Object.keys(names).sort(function (x, y) { return names[y] - names[x]; }),
    ketList: Object.keys(ketSet).length ? Object.keys(ketSet) : ['Sudah Dikerjakan']
  };
}
function addTugasHarian(a, d) {
  var u = auth_(a, false);
  var tugas = (d.tugas || []).map(function (t) { return str_(t, 300); }).filter(String);
  if (!tugas.length) throw new Error('Pilih atau ketik minimal satu tugas.');
  var tgl = parseDate_(d.tanggal) || new Date();
  var nama = str_(d.nama, 200) || u.nama, ket = str_(d.keterangan, 200) || 'Sudah Dikerjakan';
  return withLock_(function () {
    var sh = getSS_().getSheetByName(d.area);
    if (!isTugasSheet_(sh)) throw new Error('Area tugas "' + d.area + '" tidak ada di spreadsheet.');
    var out = [];
    tugas.forEach(function (t) {
      var now = new Date();
      var row = [now, tgl.getFullYear(), CFG.BULAN_EN[tgl.getMonth()], tgl, t, nama, ket];
      sh.appendRow(row);
      out.push(tugasRow_(d.area, sh.getLastRow(), row));
    });
    clearTugasCache_();
    notif_('tugas', 'Tugas ' + d.area + ' dicatat (' + tugas.length + ')', tugas.join(', '), nama, '');
    return { ok: true, entries: out };
  });
}
function addTugasPekanan(a, d) {
  var u = auth_(a, false);
  return withLock_(function () {
    var sh = getSS_().getSheetByName(CFG.TUGAS_PEKANAN);
    if (!sh) throw new Error('Tab "' + CFG.TUGAS_PEKANAN + '" tidak ada di spreadsheet.');
    var headers = sh.getRange(1, 1, 1, Math.max(3, sh.getLastColumn())).getValues()[0];
    var n = headers.filter(String).length;
    var row = [new Date(), req_(d.bulan, 'Bulan'), req_(d.rentang, 'Rentang pekan')];
    for (var i = 3; i < n; i++) row.push(str_((d.jawaban || [])[i - 3], 200));
    sh.appendRow(row);
    clearTugasCache_();
    notif_('tugas', 'Laporan pekanan ' + row[1], row[2], u.nama, '');
    return { ok: true, entry: { row: sh.getLastRow(), ms: row[0].getTime(), waktu: row[0].toISOString(), nilai: row.map(function (v) { return isDate_(v) ? v.toISOString() : String(v); }) } };
  });
}
function deleteTugas(a, d) {
  var u = auth_(a, false);
  var tab = d.area === 'PEKANAN' ? CFG.TUGAS_PEKANAN : d.area;
  return withLock_(function () {
    var sh = getSS_().getSheetByName(tab);
    if (d.area !== 'PEKANAN' && !isTugasSheet_(sh)) throw new Error('Area tugas tidak dikenal.');
    if (!sh || sh.getLastRow() < 2) throw new Error('Entri tidak ditemukan.');
    var ms = new Date(d.waktu).getTime(), target = 0, namaCol = '';
    var vals = sh.getRange(2, 1, sh.getLastRow() - 1, Math.min(7, sh.getLastColumn())).getValues();
    vals.forEach(function (r, i) {
      var t = isDate_(r[0]) ? r[0] : parseDate_(r[0]);
      if (t && Math.abs(t.getTime() - ms) < 1500) { target = i + 2; namaCol = d.area === 'PEKANAN' ? '' : String(r[5]); }
    });
    if (!target) throw new Error('Entri tidak ditemukan. Mungkin sudah dihapus; muat ulang.');
    if (u.role !== 'admin') {
      var milik = namaCol.split(',').some(function (n) { return n.trim().toLowerCase() === u.nama.toLowerCase(); });
      if (d.area === 'PEKANAN' || !milik) throw new Error('Petugas hanya boleh menghapus tugas atas namanya sendiri.');
      if (Date.now() - ms > 24 * 3600 * 1000) throw new Error('Entri lebih dari 24 jam hanya bisa dihapus admin.');
    }
    sh.deleteRow(target);
    clearTugasCache_();
    return { ok: true };
  });
}
function tugasRow_(area, row, r) {
  var t = isDate_(r[0]) ? r[0] : parseDate_(r[0]), tg = isDate_(r[3]) ? r[3] : parseDate_(r[3]);
  return { area: area, row: row, ms: t ? t.getTime() : 0, waktu: t ? t.toISOString() : '',
    tahun: String(r[1]), bulan: String(r[2]), tanggal: tg ? fmtIso_(tg) : String(r[3]),
    tugas: String(r[4]).trim(), nama: String(r[5]).trim(), ket: String(r[6]).trim() };
}

/* ----------------------------- API: pisah unit & hapus ----------------------------- */
function pisahUnit(a, d) {
  var u = auth_(a, true);
  return withLock_(function () {
    var it = findItem_(d.kode);
    var n = Math.round(num_(it.qty));
    if (n < 2) throw new Error('QTY ' + it.kode + ' hanya 1, tidak perlu dipisah.');
    if (n > CFG.PISAH_MAKS) throw new Error('QTY ' + n + ' terlalu banyak untuk dipisah (maks ' + CFG.PISAH_MAKS + '). Barang habis pakai seperti kabel meteran sebaiknya tetap satu baris.');
    cekKunci_(it.grup);
    var t = CFG.TABLES[it.grup], sh = tableSheet_(it.grup), row = it.row;
    var cur = sh.getRange(row, t.start, 1, TABLE_WIDTH).getValues()[0];
    if (String(cur[C.KODE]).trim().toUpperCase() !== it.kode) throw new Error('Posisi barang di sheet berubah. Muat ulang data lalu coba lagi.');
    var max = 0;
    readTable_(it.grup).forEach(function (x) { var k = kodeNum_(x.v[C.KODE], t.prefix); if (k > max) max = k; });
    var baru = kodeUnitBaru_(t.prefix, max, n - 1, fotoLamaMap_());

    sh.insertRowsAfter(row, n - 1);
    var pakaiNo = cur[C.NO] !== '' && cur[C.NO] !== null;
    sh.getRange(row + 1, t.start, n - 1, C.QTY + 1).setValues(baru.map(function (k) {
      return [k, '', cur[C.TGL], cur[C.JENIS], cur[C.NAMA], cur[C.KATEGORI], cur[C.HARGA], 1];
    }));
    sh.getRange(row + 1, t.start + C.STATUS, n - 1, 1).setValues(baru.map(function () { return [cur[C.STATUS]]; }));
    sh.getRange(row, t.start + C.QTY).setValue(1);
    if (pakaiNo) renumber_(it.grup);

    var lama = fotoLamaMap_()[it.kode];
    var foto = it.foto || (lama ? 'https://drive.google.com/file/d/' + [].concat(lama)[0] + '/view' : '');
    var app = ensureSheet_(getSS_(), CFG.APP_SHEET, CFG.APP_HEADERS);
    app.getRange(app.getLastRow() + 1, 1, baru.length, 6).setValues(baru.map(function (k) {
      return [k, it.lokasi || '', it.kondisi || 'Belum dicek', it.kelengkapan || '', foto, it.catatan || ''];
    }));

    var semua = [it.kode].concat(baru);
    log_(it.kode, 'Edit', it.kondisi, '', '', '', 'Dipisah per unit: QTY ' + n + ' menjadi ' + n + ' baris (QTY 1).\nKode unit: ' + semua.join(', '), u.nama);
    baru.forEach(function (k, i) { log_(k, 'Edit', it.kondisi, '', it.lokasi || '', '', 'Unit ' + (i + 2) + '/' + n + ' hasil pemisahan ' + it.kode + ' (' + it.nama + ')', u.nama); });
    clearRingkasan_();
    notif_('barang', 'Dipisah per unit: ' + it.kode + ' ' + it.nama, n + ' unit: ' + semua[0] + ' s.d. ' + semua[semua.length - 1], u.nama, it.kode);
    return { ok: true, kode: it.kode, unit: semua };
  });
}
function kodeUnitBaru_(prefix, max, n, lama) {
  var out = [];
  while (out.length < n) { var k = makeKode_(prefix, ++max); if (!(lama && lama[k])) out.push(k); }
  return out;
}

function deleteItem(a, d) {
  var u = auth_(a, true);
  return withLock_(function () {
    var it = findItem_(d.kode);
    var konf = cleanKode_(d.konfirmasi); if ((kodeBaru_(konf) || konf) !== it.kode) throw new Error('Kode konfirmasi tidak cocok. Ketik ' + it.kode + ' untuk menghapus.');
    var alasan = req_(d.alasan, 'Alasan penghapusan');
    cekKunci_(it.grup);
    var t = CFG.TABLES[it.grup], sh = tableSheet_(it.grup);
    var kodeDiSheet = String(sh.getRange(it.row, t.start + C.KODE).getValue()).trim().toUpperCase();
    if (kodeDiSheet !== it.kode) throw new Error('Posisi barang di sheet berubah. Muat ulang data lalu coba lagi.');

    var salinan = [it.grup, 'No ' + it.no, it.tgl ? fmtDate_(parseDate_(it.tgl)) : (it.tglRaw || '-'), it.jenis, it.nama, it.kategori,
      'Harga ' + it.harga, 'QTY ' + it.qty, it.status, 'Lokasi ' + (it.lokasi || '-'), 'Kondisi ' + it.kondisi].join(' | ');
    var ket = 'Barang dihapus. Alasan: ' + alasan + (str_(d.keterangan, 500) ? ' (' + str_(d.keterangan, 500) + ')' : '') +
      '\nData terakhir: ' + salinan + (it.foto ? '\nFoto: ' + it.foto : '');

    sh.deleteRow(it.row);
    renumber_(it.grup);
    var app = getSS_().getSheetByName(CFG.APP_SHEET);
    if (app && it._appRow) app.deleteRow(it._appRow);
    log_(it.kode, 'Hapus', it.kondisi, it.lokasi, '', '', ket, u.nama);
    clearRingkasan_();
    notif_('hapus', 'Barang dihapus: ' + it.kode + ' ' + it.nama, 'Alasan: ' + alasan, u.nama, '');
    return { ok: true, kode: it.kode, nama: it.nama };
  });
}

function deleteLog(a, d) {
  var u = auth_(a, false);
  return withLock_(function () {
    var kode = cleanKode_(d.kode);
    var all = itemLog_(kode);
    var target = null;
    if (d.batalCekTerakhir) {
      all.forEach(function (r) { if (r.jenis === 'Cek' && (!target || r.ms >= target.ms)) target = r; });
    } else {
      var ms = new Date(d.waktu).getTime();
      all.forEach(function (r) { if (Math.abs(r.ms - ms) < 1500 && (!d.jenis || r.jenis === d.jenis)) target = r; });
    }
    if (!target && !d.batalCekTerakhir && readLog_().some(function (r) { return r.kode === kode && r.jenis === 'Hapus' && Math.abs(r.ms - new Date(d.waktu).getTime()) < 1500; }))
      throw new Error('Catatan penghapusan barang tidak bisa dihapus dari app.');
    if (!target) throw new Error('Catatan tidak ditemukan. Mungkin sudah dihapus; muat ulang data.');
    if (u.role !== 'admin') {
      if (target.petugas.trim().toLowerCase() !== u.nama.toLowerCase()) throw new Error('Petugas hanya boleh menghapus catatannya sendiri.');
      if (Date.now() - target.ms > 24 * 3600 * 1000) throw new Error('Catatan lebih dari 24 jam hanya bisa dihapus admin.');
    }
    var sisa = all.filter(function (r) { return r !== target; });
    var latest = function (list, jenis) { var x = null; list.forEach(function (r) { if (jenis.indexOf(r.jenis) >= 0 && (!x || r.ms >= x.ms)) x = r; }); return x; };
    var patch = {}, info = [];
    if (['Cek', 'Lapor'].indexOf(target.jenis) >= 0 && latest(all, ['Cek', 'Lapor']) === target) {
      var prev = latest(sisa, ['Cek', 'Lapor']);
      patch.kondisi = prev && CFG.KONDISI.indexOf(prev.kondisi) >= 0 ? prev.kondisi : 'Belum dicek';
      info.push('kondisi kembali ke ' + patch.kondisi);
    }
    if (target.jenis === 'Pindah' && latest(all, ['Pindah']) === target) {
      patch.lokasi = target.dari;
      info.push('lokasi kembali ke ' + (target.dari || '(kosong)'));
    }
    var sh = getSS_().getSheetByName(CFG.LOG_SHEET);
    var cekBaris = sh.getRange(target.row, 1, 1, 3).getValues()[0];
    if (String(cekBaris[1]).trim() !== kode || String(cekBaris[2]) !== target.jenis) throw new Error('Riwayat baru saja berubah. Muat ulang lalu coba lagi.');
    sh.deleteRow(target.row);
    if (Object.keys(patch).length) setApp_(kode, patch);
    var cekSisa = latest(sisa, ['Cek']);
    return { ok: true, jenis: target.jenis, info: info.join(', '), kode: kode, waktu: target.waktu,
      kondisi: patch.kondisi, lokasi: patch.lokasi, lastCek: cekSisa ? cekSisa.waktu : '' };
  });
}

function renumber_(grup) {
  if (CFG.TABLES[grup] && CFG.TABLES[grup].kunci) return;
  var t = CFG.TABLES[grup], sh = tableSheet_(grup), rows = readTable_(grup);
  if (!rows.length) return;
  var first = rows[0].row, last = rows[rows.length - 1].row;
  var col = sh.getRange(first, t.start + C.NO, last - first + 1, 1), cur = col.getValues(), changed = false;
  rows.forEach(function (x, i) { if (Number(cur[x.row - first][0]) !== i + 1) { cur[x.row - first][0] = i + 1; changed = true; } });
  if (changed) col.setValues(cur);
}

/* =========================================================================
 *  CORE: tempat, baca tabel, kode, Data App, Riwayat
 * ========================================================================= */
// ID Google Sheet "Database Inventaris MAF Poncokusumo (Gabungan)".
var DB_ID = '12tEn1suPj8KZFpbdG2SmMc1sB63F_VOjMFHTyZgKRNE';

var SITES = {
  cabang: {
    key: 'cabang', nama: 'Al-Fatih Poncokusumo', id: DB_ID,
    prefix: { 'Media': 'M-MED-', 'Multimedia': 'M-MM-', 'Supporting': 'M-SUP-', 'Pendidikan': 'M-PEN-', 'Tarbiyah Jasadiyah': 'M-TJ-', 'Kesehatan': 'M-KES-', 'Al-Quran': 'M-QUR-' },
    lama: { 'Media': ['MED-'], 'Multimedia': ['MM-'] },
    folder: 'Foto Inventaris MAF Poncokusumo (App)',
    // Folder foto dokumentasi lama (nama file = nomor barang, mis. 12.png -> M-MED-012). Kosongkan {} kalau tidak dipakai.
    fotoLama: { 'Media': '13jtBC1Fvk20Gou6VTOF0iiq0AgrEUDyW', 'Multimedia': '1X5jVc1E3FqUZcEHH_-kLdPdhShci3GNX',
      'Supporting': '1_AgHFGGtEEMySoahlz2QLYFeYi9UIeyK', 'Pendidikan': '1UHe4sVnuobmbnE11ctnFLACFhtMYGOsm', 'Tarbiyah Jasadiyah': '19onpXOyMhEr75KkMIk1ZipYDyUwELL7m' }
  }
};
var SITE_ORDER = ['cabang'];
var SITE = SITES.cabang;
function setSite_(key) {
  var s = SITES[key] || SITES[SITE_ORDER[0]];
  SITE = s;
  Object.keys(s.prefix).forEach(function (g) { if (CFG.TABLES[g]) CFG.TABLES[g].prefix = s.prefix[g]; });
  TZ_.v = null;
  return s;
}
function P_(k) { return SITE.key === SITE_ORDER[0] ? k : k + '__' + SITE.key; }
function normKode_(kode) {
  kode = String(kode || '').toUpperCase().trim();
  for (var i = 0; i < SITE_ORDER.length; i++) {
    var s = SITES[SITE_ORDER[i]];
    for (var g in s.prefix) {
      var m = kode.match(new RegExp('^' + s.prefix[g].replace(/[-]/g, '\\-') + '(\\d+)$'));
      if (m) return { site: s.key, kode: kode };
      var lama = (s.lama && s.lama[g]) || [];
      for (var j = 0; j < lama.length; j++) {
        m = kode.match(new RegExp('^' + lama[j].replace(/[-]/g, '\\-') + '(\\d+)$'));
        if (m) return { site: s.key, kode: s.prefix[g] + m[1] };
      }
    }
  }
  return { site: '', kode: kode };
}
function siteByKode_(kode) { return normKode_(kode).site; }
function kodeBaru_(k, g) {
  k = String(k || '').toUpperCase().trim();
  var groups = g ? [g] : Object.keys(SITE.prefix);
  for (var i = 0; i < groups.length; i++) {
    var lama = (SITE.lama && SITE.lama[groups[i]]) || [];
    for (var j = 0; j < lama.length; j++) {
      var m = k.match(new RegExp('^' + lama[j].replace(/[-]/g, '\\-') + '(\\d+)$'));
      if (m) return SITE.prefix[groups[i]] + m[1];
    }
  }
  return '';
}
function siteBySpreadsheet_(id) {
  for (var i = 0; i < SITE_ORDER.length; i++) if (SITES[SITE_ORDER[i]].id === id) return SITE_ORDER[i];
  return SITE_ORDER[0];
}
function siteInfo_() { return { key: SITE.key, nama: SITE.nama, prefix: SITE.prefix, lama: SITE.lama || {} }; }
var SERVER_VER = '17-12-2026 (v10: pintasan ikon app)';

function getSS_() {
  getSS_.c = getSS_.c || {};
  if (getSS_.c[SITE.key]) return getSS_.c[SITE.key];
  var id = (SITE.key === SITE_ORDER[0] && PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID')) || SITE.id;
  return (getSS_.c[SITE.key] = SpreadsheetApp.openById(id));
}

function hasData_(v) {
  return [C.NO, C.TGL, C.NAMA, C.KATEGORI, C.HARGA].some(function (i) {
    return v[i] !== '' && v[i] !== null && String(v[i]).trim() !== '';
  });
}
function readTable_(grup) {
  var t = CFG.TABLES[grup], sh = tableSheet_(grup);
  if (!sh) throw new Error('Tab "' + t.sheet + '" tidak ditemukan.');
  var last = sh.getLastRow();
  if (last < t.firstRow) return [];
  var vals = sh.getRange(t.firstRow, t.start, last - t.firstRow + 1, TABLE_WIDTH).getValues(), out = [];
  for (var i = 0; i < vals.length; i++) if (hasData_(vals[i])) out.push({ row: t.firstRow + i, v: vals[i] });
  return out;
}

function ensureCodes_() {
  var ss = getSS_();
  var allCodes = [], ganti = 0;
  Object.keys(CFG.TABLES).forEach(function (g) {
    var t = CFG.TABLES[g], sh = tableSheet_(g);
    var rows = readTable_(g);
    if (!rows.length) return;
    var max = 0, seen = {};
    rows.forEach(function (x) { var n = kodeNum_(x.v[C.KODE], t.prefix) || kodeNum_(kodeBaru_(x.v[C.KODE], g), t.prefix); if (n > max) max = n; });
    var first = rows[0].row, last = rows[rows.length - 1].row;
    var col = sh.getRange(first, t.start + C.KODE, last - first + 1, 1);
    var cur = col.getValues(), changed = false;
    rows.forEach(function (x) {
      var i = x.row - first;
      var k = String(cur[i][0] || '').trim().toUpperCase();
      var nb = kodeBaru_(k, g);
      if (nb && !seen[nb]) { k = nb; cur[i][0] = k; changed = true; ganti++; }
      else if (!kodeNum_(k, t.prefix) || seen[k]) { k = makeKode_(t.prefix, ++max); cur[i][0] = k; changed = true; }
      seen[k] = true;
      allCodes.push(k);
    });
    if (changed && !t.kunci) col.setValues(cur);
  });
  var p = PropertiesService.getScriptProperties(), cekPenuh = ganti > 0 || p.getProperty(P_('KODE_V2')) !== '1';
  var app = ensureSheet_(ss, CFG.APP_SHEET, CFG.APP_HEADERS);
  var n = app.getLastRow() - 1, rows2 = n > 0 ? app.getRange(2, 1, n, 6).getValues() : [];
  var have = {};
  if (cekPenuh) {
    var urut = [], pilih = {}, skor = function (r) { return (r[1] ? 1 : 0) + (r[3] ? 1 : 0) + (r[4] ? 2 : 0) + (r[5] ? 1 : 0) + (r[2] && r[2] !== 'Belum dicek' ? 1 : 0); };
    var berubah = false;
    rows2.forEach(function (r) {
      var k = String(r[0]).trim().toUpperCase(), nb = kodeBaru_(k);
      if (nb) { k = nb; berubah = true; }
      if (!k) { if (r.some(String)) berubah = true; return; }
      var row = [k, r[1], r[2], r[3], r[4], r[5]];
      if (!pilih[k]) { pilih[k] = row; urut.push(k); }
      else { berubah = true; if (skor(row) > skor(pilih[k])) pilih[k] = row; }
    });
    if (berubah) {
      var bersih = urut.map(function (k) { return pilih[k]; });
      while (bersih.length < rows2.length) bersih.push(['', '', '', '', '', '']);
      if (bersih.length) app.getRange(2, 1, bersih.length, 6).setValues(bersih);
    }
    urut.forEach(function (k) { have[k] = true; });
    var log = ss.getSheetByName(CFG.LOG_SHEET);
    if (log && log.getLastRow() >= 2) {
      var lc = log.getRange(2, 2, log.getLastRow() - 1, 1), lv = lc.getValues(), lu = false;
      lv.forEach(function (r) { var nb = kodeBaru_(r[0]); if (nb) { r[0] = nb; lu = true; } });
      if (lu) lc.setValues(lv);
    }
    p.setProperty(P_('KODE_V2'), '1');
  } else rows2.forEach(function (r) { have[String(r[0]).trim()] = true; });
  var add = allCodes.filter(function (k) { return !have[k]; }).map(function (k) { return [k, '', 'Belum dicek', '', '', '']; });
  if (add.length) app.getRange(app.getLastRow() + 1, 1, add.length, 6).setValues(add);
}

/* Foto, lokasi, kelengkapan & catatan barang Media/Multimedia yang diisi lewat app MAF Jatim
   (tersimpan di tab "Data App" database Jatim) dipakai kalau di app ini masih kosong. */
function jatimAppMap_() {
  if (jatimAppMap_.c) return jatimAppMap_.c;
  var map = {};
  try {
    var app = SpreadsheetApp.openById(MEDIA_JATIM_ID).getSheetByName(CFG.APP_SHEET);
    if (app && app.getLastRow() > 1) app.getRange(2, 1, app.getLastRow() - 1, 6).getValues().forEach(function (r) {
      var k = String(r[0]).trim().toUpperCase();
      if (k && !map[k]) map[k] = { lokasi: String(r[1]), kondisi: String(r[2] || ''), kelengkapan: String(r[3]), foto: String(r[4]), catatan: String(r[5]) };
    });
  } catch (e) { console.warn('Data App Jatim: ' + e); }
  return (jatimAppMap_.c = map);
}
function kodeKunci_(kode) {
  return Object.keys(CFG.TABLES).some(function (g) { var t = CFG.TABLES[g]; return t.kunci && String(kode).indexOf(t.prefix) === 0; });
}
function lengkapiJatim_(kode, ap) {
  if (!kodeKunci_(kode)) return ap;
  var j = jatimAppMap_()[String(kode).trim().toUpperCase()];
  if (!j) return ap;
  if (!ap) return { row: 0, lokasi: j.lokasi, kondisi: j.kondisi || 'Belum dicek', kelengkapan: j.kelengkapan, foto: j.foto, catatan: j.catatan };
  ['lokasi', 'kelengkapan', 'foto', 'catatan'].forEach(function (f) { if (!String(ap[f] || '').trim() && j[f]) ap[f] = j[f]; });
  if ((!ap.kondisi || ap.kondisi === 'Belum dicek') && j.kondisi) ap.kondisi = j.kondisi;
  return ap;
}
function readAppMap_() {
  var app = getSS_().getSheetByName(CFG.APP_SHEET), map = {};
  if (!app || app.getLastRow() < 2) { Object.keys(jatimAppMap_()).forEach(function (k) { if (kodeKunci_(k)) map[k] = lengkapiJatim_(k, null); }); return map; }
  app.getRange(2, 1, app.getLastRow() - 1, 6).getValues().forEach(function (r, i) {
    var k = String(r[0]).trim();
    if (k && !map[k]) map[k] = { row: i + 2, lokasi: String(r[1]), kondisi: String(r[2] || 'Belum dicek'), kelengkapan: String(r[3]), foto: String(r[4]), catatan: String(r[5]) };
  });
  var jm = jatimAppMap_();
  Object.keys(jm).forEach(function (k) { if (kodeKunci_(k)) map[k] = lengkapiJatim_(k, map[k]); });
  return map;
}
function readAllItems_() {
  var appMap = readAppMap_(), items = [], missing = false;
  Object.keys(CFG.TABLES).forEach(function (g) {
    readTable_(g).forEach(function (x) {
      var kode = String(x.v[C.KODE] || '').trim();
      if (!kode || !kodeNum_(kode, CFG.TABLES[g].prefix)) { missing = true; if (!kode) return; }
      items.push(buildItem_(g, x.row, x.v, appMap[kode]));
    });
  });
  return { items: items, missing: missing };
}
function buildItem_(g, row, v, ap) {
  var tgl = parseDate_(v[C.TGL]);
  var harga = num_(v[C.HARGA]), qty = num_(v[C.QTY]);
  var total = typeof v[C.TOTAL] === 'number' && v[C.TOTAL] > 0 ? v[C.TOTAL] : harga * qty;
  ap = ap || {};
  return {
    kode: String(v[C.KODE]).trim(), grup: g, row: row, no: v[C.NO] === '' ? '' : String(v[C.NO]),
    tgl: tgl ? fmtIso_(tgl) : '', tglRaw: tgl ? '' : String(v[C.TGL]),
    jenis: String(v[C.JENIS]).trim(), nama: String(v[C.NAMA]).trim(), kategori: String(v[C.KATEGORI]).trim(),
    harga: harga, qty: qty, total: total, status: String(v[C.STATUS]).trim(), umurSheet: String(v[C.UMUR]).trim(),
    lokasi: ap.lokasi || '', kondisi: ap.kondisi || 'Belum dicek', kelengkapan: ap.kelengkapan || '',
    foto: ap.foto || '', catatan: ap.catatan || '', _appRow: ap.row || 0
  };
}
function findItem_(kode) {
  kode = cleanKode_(kode);
  var nb = kodeBaru_(kode); if (nb) kode = nb;
  var found = null;
  Object.keys(CFG.TABLES).some(function (g) {
    var t = CFG.TABLES[g], sh = tableSheet_(g), last = sh.getLastRow();
    if (last < t.firstRow) return false;
    var col = sh.getRange(t.firstRow, t.start + C.KODE, last - t.firstRow + 1, 1).getValues();
    for (var i = 0; i < col.length; i++) {
      if (String(col[i][0]).trim().toUpperCase() === kode) {
        var row = t.firstRow + i;
        found = { g: g, row: row, v: sh.getRange(row, t.start, 1, TABLE_WIDTH).getValues()[0] };
        return true;
      }
    }
    return false;
  });
  if (!found) throw new Error('Barang ' + kode + ' tidak ditemukan.');
  return buildItem_(found.g, found.row, found.v, appEntry_(kode));
}
function appEntry_(kode) { return lengkapiJatim_(kode, appEntrySendiri_(kode)); }
function appEntrySendiri_(kode) {
  var app = getSS_().getSheetByName(CFG.APP_SHEET);
  if (!app || app.getLastRow() < 2) return null;
  var col = app.getRange(2, 1, app.getLastRow() - 1, 1).getValues();
  for (var i = 0; i < col.length; i++) {
    if (String(col[i][0]).trim() === kode) {
      var r = app.getRange(i + 2, 1, 1, 6).getValues()[0];
      return { row: i + 2, lokasi: String(r[1]), kondisi: String(r[2] || 'Belum dicek'), kelengkapan: String(r[3]), foto: String(r[4]), catatan: String(r[5]) };
    }
  }
  return null;
}
function setApp_(kode, patch, it) {
  var app = ensureSheet_(getSS_(), CFG.APP_SHEET, CFG.APP_HEADERS);
  var m = it && it._appRow ? { row: it._appRow, lokasi: it.lokasi, kondisi: it.kondisi, kelengkapan: it.kelengkapan, foto: it.foto, catatan: it.catatan } : appEntry_(kode);
  var row = m && m.row ? m.row : app.getLastRow() + 1;
  var cur = m ? [kode, m.lokasi, m.kondisi, m.kelengkapan, m.foto, m.catatan] : [kode, '', 'Belum dicek', '', '', ''];
  var idx = { lokasi: 1, kondisi: 2, kelengkapan: 3, foto: 4, catatan: 5 };
  Object.keys(patch).forEach(function (k) { if (idx[k] != null && patch[k] != null) cur[idx[k]] = patch[k]; });
  app.getRange(row, 1, 1, 6).setValues([cur]);
  if (it) { Object.keys(idx).forEach(function (k) { it[k] = cur[idx[k]]; }); it._appRow = row; }
}
function log_(kode, jenis, kondisi, dari, ke, kegiatan, ket, petugas) {
  var sh = ensureSheet_(getSS_(), CFG.LOG_SHEET, CFG.LOG_HEADERS), now = new Date();
  var row = [now, kode, jenis, kondisi || '', dari || '', ke || '', kegiatan || '', ket || '', petugas || ''];
  sh.getRange(sh.getLastRow() + 1, 1, 1, 9).setValues([row]);
  return { waktu: now.toISOString(), kode: kode, jenis: jenis, kondisi: row[3], dari: row[4], ke: row[5], kegiatan: row[6], keterangan: row[7], petugas: row[8] };
}
function readLog_() {
  var sh = getSS_().getSheetByName(CFG.LOG_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 9).getValues().map(function (r, i) {
    var w = isDate_(r[0]) ? r[0] : parseDate_(r[0]);
    return { row: i + 2, ms: w ? w.getTime() : 0, waktu: w ? w.toISOString() : '', kode: String(r[1]).trim(), jenis: String(r[2]), kondisi: String(r[3]),
      dari: String(r[4]), ke: String(r[5]), kegiatan: String(r[6]), keterangan: String(r[7]), petugas: String(r[8]) };
  }).filter(function (r) { return r.kode; });
}

/* =========================================================================
 *  HELPERS
 * ========================================================================= */
function auth_(a, needAdmin) {
  a = a || {};
  setSite_(a.site);
  var role = null, nama = str_(a.nama, 60), email = '';
  if (a.token) {
    var t = verifyToken_(a.token);
    role = t.role; nama = str_(t.nama, 60) || nama; email = t.email;
  } else {
    var p = PropertiesService.getScriptProperties();
    var pin = String(a.pin || '').trim();
    if (pin && pin === p.getProperty(P_('PIN_ADMIN'))) role = 'admin';
    else if (pin && pin === p.getProperty(P_('PIN_PETUGAS'))) role = 'petugas';
    if (!role) throw new Error('PIN salah untuk ' + SITE.nama + '. Silakan masuk ulang.');
  }
  if (needAdmin && role !== 'admin') throw new Error('Hanya admin yang boleh melakukan ini.');
  if (!nama) throw new Error('Nama petugas wajib diisi.');
  return { role: role, nama: nama, email: email };
}
function cacheGet_(key) {
  try {
    var c = CacheService.getScriptCache(), n = Number(c.get(key + ':n'));
    if (!n) return null;
    var keys = []; for (var i = 0; i < n; i++) keys.push(key + ':' + i);
    var parts = c.getAll(keys), str = '';
    for (var j = 0; j < n; j++) { if (parts[keys[j]] == null) return null; str += parts[keys[j]]; }
    return JSON.parse(str);
  } catch (e) { return null; }
}
function cachePut_(key, obj, sec) {
  try {
    var str = JSON.stringify(obj), size = 90000, map = {}, n = Math.ceil(str.length / size) || 1;
    if (n > 40) return;
    for (var i = 0; i < n; i++) map[key + ':' + i] = str.substr(i * size, size);
    var c = CacheService.getScriptCache();
    c.putAll(map, sec); c.put(key + ':n', String(n), sec);
  } catch (e) {}
}
function cacheDel_(key) { CacheService.getScriptCache().remove(key + ':n'); }

var PUSH_ANTRI_ = null;
function withLock_(fn) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('Server sedang sibuk, coba lagi sebentar.');
  var luar = PUSH_ANTRI_ === null;
  if (luar) PUSH_ANTRI_ = [];
  try { return fn(); } finally {
    lock.releaseLock();
    if (luar) {
      var q = PUSH_ANTRI_; PUSH_ANTRI_ = null;
      q.forEach(function (it) { try { kirimPush_(it); } catch (e) { console.warn('push: ' + e); } });
    }
  }
}
function ensureSheet_(ss, name, headers) {
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#d9ead3');
    sh.setFrozenRows(1);
  }
  return sh;
}
function getFolder_() {
  var p = PropertiesService.getScriptProperties();
  var id = p.getProperty(P_('FOLDER_ID'));
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) { /* buat baru */ } }
  var f = DriveApp.createFolder(SITE.folder);
  p.setProperty(P_('FOLDER_ID'), f.getId());
  return f;
}
function saveFoto_(kode, foto, tag) {
  if (!foto || !foto.data) return '';
  var mime = String(foto.mime || 'image/jpeg');
  if (!/^image\/(jpeg|png|webp|heic|heif|gif)$/.test(mime)) throw new Error('File foto harus berupa gambar.');
  var bytes = Utilities.base64Decode(foto.data);
  if (bytes.length > CFG.MAX_FOTO_BYTES) throw new Error('Foto terlalu besar (maks 8 MB).');
  var name = kode + '_' + tag + '_' + Utilities.formatDate(new Date(), TZ_(), 'yyyyMMdd-HHmmss') + '.' + mime.split('/')[1];
  var file = getFolder_().createFile(Utilities.newBlob(bytes, mime, name));
  try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) { console.warn('setSharing: ' + e); }
  return 'https://drive.google.com/file/d/' + file.getId() + '/view';
}
function getAppUrl_() {
  return PropertiesService.getScriptProperties().getProperty('APP_URL') || ScriptApp.getService().getUrl() || '';
}
function kodeNum_(k, prefix) {
  var m = String(k || '').trim().toUpperCase().match(new RegExp('^' + prefix.replace(/[-]/g, '\\-') + '(\\d+)$'));
  return m ? parseInt(m[1], 10) : 0;
}
function makeKode_(prefix, n) { var s = String(n); while (s.length < 3) s = '0' + s; return prefix + s; }
function cleanKode_(k) { return String(k || '').toUpperCase().replace(/[^A-Z0-9-]/g, ''); }
function pickKondisi_(k, required) {
  if (CFG.KONDISI.indexOf(k) >= 0) return k;
  if (required) throw new Error('Kondisi tidak valid.');
  return 'Belum dicek';
}
function req_(v, label) { var s = str_(v, 1000); if (!s) throw new Error(label + ' wajib diisi.'); return s; }
function str_(v, max) { return v == null ? '' : String(v).trim().slice(0, max || 500); }
function num_(v) {
  if (typeof v === 'number') return isFinite(v) ? v : 0;
  var s = String(v == null ? '' : v).replace(/[^0-9,.-]/g, '');
  if (/,\d{1,2}$/.test(s)) s = s.replace(/\./g, '').replace(',', '.'); else s = s.replace(/[.,]/g, '');
  var n = parseFloat(s); return isFinite(n) ? n : 0;
}
function isDate_(v) { return Object.prototype.toString.call(v) === '[object Date]'; }
function parseDate_(v) {
  if (isDate_(v)) return isNaN(v.getTime()) ? null : v;
  var s = String(v == null ? '' : v).trim();
  if (!s) return null;
  var m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) return new Date(+m[1], +m[2] - 1, +m[3]);
  m = s.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{2,4})$/);
  if (m) {
    var a = +m[1], b = +m[2], y = +m[3]; if (y < 100) y += 2000;
    var d = a, mo = b;
    if (b > 12 && a <= 12) { d = b; mo = a; }
    if (mo < 1 || mo > 12 || d < 1 || d > 31) return null;
    return new Date(y, mo - 1, d);
  }
  return null;
}
function TZ_() {
  if (!TZ_.v) { try { TZ_.v = getSS_().getSpreadsheetTimeZone(); } catch (e) {} TZ_.v = TZ_.v || Session.getScriptTimeZone(); }
  return TZ_.v;
}
function fmtIso_(d) { return Utilities.formatDate(d, TZ_(), 'yyyy-MM-dd'); }
function fmtDate_(d) { return Utilities.formatDate(d, TZ_(), 'dd/MM/yyyy'); }
function randomPin_() { return String(Math.floor(100000 + Math.random() * 900000)); }

/* =========================================================================
 *  HALAMAN APP (HTML + CSS + JavaScript). Jangan diubah kecuali tahu caranya.
 * ========================================================================= */
function HALAMAN_() {
  return String.raw`<!DOCTYPE html>
<html lang="id">
<head>
<base target="_top">
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">
<meta name="theme-color" content="#15120E">
<title>Inventaris Al-Fatih Poncokusumo</title>
<link rel="preconnect" href="https://fonts.googleapis.com">
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=Poppins:ital,wght@0,300;0,400;0,500;0,600;0,700;1,500;1,600&family=Oswald:wght@600;700&family=Cinzel:wght@600;700&display=swap">
<style>
/* Layout: navy brand bar & splash (gaya app MEDIAMAF), kanvas abu kebiruan, kartu putih; huruf tegak-ramping ala logo untuk judul & angka */
:root{
  color-scheme:light;
  --navy:#15120E; --navy-2:#2A241B; --navy-3:#8C6A2E; --tint:#F1E9D8;
  --bg:#F4F1EA; --card:#FFFFFF; --ink:#1C1915; --muted:#6E665A; --line:#E4DCCD; --onnavy:#FFFFFF; --onnavy-dim:rgba(255,255,255,.72);
  --ok:#1E7D4A; --ok-bg:#E1F2E8; --warn:#9A5B00; --warn-bg:#FCEFD6; --bad:#B3261E; --bad-bg:#FBE4E2; --info:#8C6A2E; --info-bg:#F3EAD3; --grey:#6E7A87; --grey-bg:#EFEBE4;
  --display:'Oswald','Arial Narrow','Roboto Condensed',sans-serif;
  --text:'Inter',system-ui,-apple-system,'Segoe UI',Roboto,sans-serif;
  --r:14px; --ease:cubic-bezier(.2,.8,.2,1); --spring:cubic-bezier(.34,1.4,.64,1);
  --shadow:0 1px 2px rgba(21,18,14,.06),0 4px 14px rgba(21,18,14,.06);
}
*{box-sizing:border-box}
html,body{margin:0;background:var(--bg);color:var(--ink);font:15px/1.5 var(--text);-webkit-text-size-adjust:100%}
button,input,select,textarea{font:inherit;color:inherit}
a{color:var(--navy-3)}
.hidden{display:none!important}
:focus-visible{outline:2px solid var(--navy-3);outline-offset:2px}

/* ---------- splash ---------- */
#splash{position:fixed;inset:0;z-index:100;background:var(--navy);color:var(--onnavy);display:flex;flex-direction:column;align-items:center;justify-content:center;gap:26px;transition:transform .7s var(--ease),opacity .7s var(--ease)}
#splash.out{transform:translateY(-100%);opacity:.6;pointer-events:none}
#splash:before{content:"";position:absolute;width:150vmax;height:150vmax;border-radius:50%;background:radial-gradient(circle,rgba(255,255,255,.07) 0,rgba(255,255,255,0) 55%);animation:pulse 3.2s ease-in-out infinite}
.sp-logo{position:relative;display:flex;align-items:center;gap:3.2%;width:min(84vw,470px)}
.sp-emb{height:auto;width:12.5%;opacity:0;transform:translateY(-30px) scale(.6) rotate(-8deg);animation:embIn .8s var(--spring) .15s forwards}
.sp-word{flex:1;display:flex;flex-direction:column;min-width:0}
.sp-let{width:100%;clip-path:inset(0 100% 0 0);animation:wipe .75s var(--ease) .45s forwards}
.sp-line{height:2px;background:var(--onnavy);width:80%;margin-top:6%;transform:scaleX(0);transform-origin:left;animation:grow .6s var(--ease) 1s forwards}
.sp-sub{font:500 12px/1 var(--display);letter-spacing:.32em;text-transform:uppercase;color:var(--onnavy-dim);opacity:0;animation:fadeUp .6s var(--ease) 1.5s forwards}
.sp-bar{width:120px;height:3px;border-radius:3px;background:rgba(255,255,255,.15);overflow:hidden;opacity:0;animation:fadeUp .4s ease 1.6s forwards}
.sp-bar i{display:block;height:100%;width:40%;background:var(--onnavy);border-radius:3px;animation:slide 1.1s ease-in-out infinite}

/* ---------- header & nav ---------- */
header.top{position:sticky;top:0;z-index:20;background:var(--navy);color:var(--onnavy);display:flex;align-items:center;gap:10px;padding:10px max(16px,env(safe-area-inset-right,0px)) 10px max(16px,env(safe-area-inset-left,0px));padding-top:max(10px,env(safe-area-inset-top,0px))}
.brand{display:flex;align-items:center;gap:7px;height:26px;flex:1;min-width:0;background:none;border:0;padding:0;cursor:pointer}
.brand img{height:100%;width:auto;display:block}
.brand .bt{font:700 16px/1 'Oswald','Arial Narrow',sans-serif;letter-spacing:.05em;color:#fff;white-space:nowrap}
.ib{background:rgba(255,255,255,.1);border:0;color:var(--onnavy);border-radius:10px;min-width:38px;height:38px;padding:0 10px;cursor:pointer;display:inline-flex;align-items:center;justify-content:center;transition:background .2s}
.ib:hover{background:rgba(255,255,255,.18)}
.ib svg{width:20px;height:20px}
.ib.spin svg{animation:rot .8s linear infinite}
.ib{position:relative}
.ib .nb{position:absolute;top:-4px;right:-4px;min-width:18px;height:18px;padding:0 4px;border-radius:99px;background:#E5484D;color:#fff;font:700 10.5px/18px var(--text);text-align:center;box-shadow:0 0 0 2px var(--navy)}
.ib.ring svg{animation:ring .9s var(--ease) 2}
@keyframes ring{0%,100%{transform:rotate(0)}20%{transform:rotate(16deg)}40%{transform:rotate(-14deg)}60%{transform:rotate(8deg)}80%{transform:rotate(-4deg)}}
.duo{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,320px),1fr));gap:12px;margin-bottom:12px}
.duo>.card{margin:0}
.nlist{margin:0 -4px}
.nrow{display:flex;gap:12px;padding:11px 6px;border-bottom:1px solid var(--line);border-radius:10px;cursor:pointer;align-items:flex-start}
.nrow:last-child{border-bottom:0}
.nrow:hover{background:#FAF7F1}
.nrow.baru{background:var(--tint)}
.nrow .ni{flex:none;width:36px;height:36px;border-radius:50%;display:flex;align-items:center;justify-content:center;color:#fff}
.nrow .ni svg{width:18px;height:18px}
.nrow .nt{font-weight:600;font-size:14px;line-height:1.3}
.nrow .nd{font-size:13px;color:var(--ink);margin-top:2px;word-break:break-word}
.nrow .nm2{font-size:12px;color:var(--muted);margin-top:3px}
.nperm{background:var(--tint);border-radius:12px;padding:10px 12px;margin-bottom:12px;font-size:13.5px;display:flex;gap:10px;align-items:center;flex-wrap:wrap}
.who{font-size:12px;line-height:1.25;text-align:right;color:var(--onnavy-dim);background:none;border:0;cursor:pointer;padding:0}
.who b{display:block;color:var(--onnavy);font-weight:600;max-width:110px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
#busy{position:fixed;left:0;right:0;top:0;height:3px;z-index:90;overflow:hidden;pointer-events:none;opacity:0;transition:opacity .2s}
#busy.on{opacity:1}
#busy{height:4px}
#busy i{position:absolute;height:100%;width:35%;background:linear-gradient(90deg,transparent,#C9A45C,transparent);animation:slide 1s ease-in-out infinite}
.spin-ic{display:inline-block;flex:none;width:18px;height:18px;border:2.5px solid currentColor;border-right-color:transparent;border-radius:50%;animation:rot .7s linear infinite;vertical-align:-3px}
#busyPill{position:fixed;left:50%;top:calc(72px + env(safe-area-inset-top,0px));z-index:95;display:flex;align-items:center;gap:10px;padding:10px 16px;border-radius:99px;background:var(--card);color:var(--navy);border:1px solid var(--line);font-weight:600;font-size:14px;box-shadow:0 8px 24px rgba(21,18,14,.28);pointer-events:none;opacity:0;transform:translate(-50%,-14px);transition:opacity .2s,transform .25s var(--ease)}
#busyPill.on{opacity:1;transform:translate(-50%,0)}
.sheet-bg.saving form{pointer-events:none}
.sheet-bg.saving form>*:not(.row):not(.savemsg){opacity:.55;transition:opacity .2s}
.sheet-bg.saving [data-x]{opacity:.4}
.sheet-bg.saving button[type=submit]{opacity:1!important;cursor:wait}
.savemsg{display:flex;align-items:center;gap:10px;margin:12px 0 0;padding:10px 12px;border-radius:12px;background:var(--tint);font-size:13.5px;color:var(--ink)}
.savemsg .bar{position:relative;flex:1;height:4px;border-radius:4px;background:rgba(21,18,14,.1);overflow:hidden;margin-top:6px}
.savemsg .bar i{position:absolute;inset:0 auto 0 0;width:35%;border-radius:4px;background:var(--navy);animation:slide 1.1s ease-in-out infinite}
.savemsg .tx{flex:1;min-width:0}
.savemsg small{display:block;color:var(--muted);margin-top:4px}
/* tombol berubah bentuk jadi lingkaran loading */
.btn.mtr{transition:width .42s cubic-bezier(.2,.8,.2,1),border-radius .42s cubic-bezier(.2,.8,.2,1),padding .42s,background .3s,border-color .3s,box-shadow .3s,opacity .3s}
.btn.morph{padding:0!important;border-radius:50%!important;gap:0;margin-left:auto;margin-right:auto;box-shadow:0 8px 22px rgba(21,18,14,.28);opacity:1!important;cursor:wait}
.btn.morph .spin-ic{width:22px;height:22px;border-width:3px}
.btn.okm{background:var(--ok)!important;border-color:var(--ok)!important;color:#fff!important}
.btn.okm svg{width:24px;height:24px;stroke-dasharray:30;stroke-dashoffset:30;animation:draw .35s ease .05s forwards}
.mrow{justify-content:center}
.mrow .btn.gone{flex:0 0 0!important;min-width:0;max-width:0;padding-left:0!important;padding-right:0!important;border-width:0;opacity:0;margin:0;overflow:hidden;transition:all .32s cubic-bezier(.2,.8,.2,1)}
/* kartu tempat berubah jadi loading saat dibuka */
.lsites.picking .lsite:not(.opening){opacity:.35;transform:scale(.97);pointer-events:none;transition:opacity .35s,transform .35s}
.lsite.opening{pointer-events:none}
.lsite.opening > span:not(.nm):not(.ld){opacity:0;transition:opacity .25s}
.lsite .ld{display:none}
.lsite.opening .ld{display:flex;position:absolute!important;left:16px;right:16px;top:50%;transform:translateY(-50%);justify-content:center;align-items:center;gap:10px;font-weight:600;font-size:15px;text-align:center;animation:fade .3s ease both}
.lsite.opening .ld .spin-ic{width:20px;height:20px}
.lsite.opening{position:relative;overflow:hidden}
.lsite > .lb{display:none}
.lsite.opening > .lb{display:block;position:absolute!important;left:0;right:0;bottom:0;height:4px;overflow:hidden;background:rgba(201,164,92,.25)}
.lsite.opening > .lb i{position:absolute;inset:0 auto 0 0;width:35%;background:#C9A45C;animation:slide 1.1s ease-in-out infinite}
.lsite:not(.foto) .ld{color:var(--navy)}
/* shared element (View Transitions) */
::view-transition-group(*){animation-duration:.48s;animation-timing-function:cubic-bezier(.2,.8,.2,1)}
::view-transition-old(root),::view-transition-new(root){animation-duration:.3s}
::view-transition-old(vt-hero),::view-transition-new(vt-hero){height:100%;width:100%;object-fit:cover;overflow:clip}
.hero .photo.pre{opacity:1;transform:none;filter:blur(8px) saturate(1.05)}
.hero .photo.loaded{filter:none;transition:opacity .6s,transform 1.2s var(--ease),filter .5s}
main{max-width:880px;margin:0 auto;padding-block:16px 104px;padding-left:max(16px,env(safe-area-inset-left,0px));padding-right:max(16px,env(safe-area-inset-right,0px))}
nav.bot{position:fixed;bottom:0;left:0;right:0;z-index:20;background:var(--card);border-top:1px solid var(--line);display:flex;padding:0 max(6px,env(safe-area-inset-right,0px)) env(safe-area-inset-bottom,0px) max(6px,env(safe-area-inset-left,0px));box-shadow:0 -4px 16px rgba(21,18,14,.06)}
nav.bot .ind{position:absolute;top:6px;height:34px;border-radius:12px;background:var(--tint);transition:transform .45s var(--spring),width .3s var(--ease);z-index:0}
nav.bot button{position:relative;z-index:1;flex:1;background:none;border:0;padding:9px 2px 8px;font:500 11.5px/1 var(--text);color:var(--muted);display:flex;flex-direction:column;align-items:center;gap:6px;cursor:pointer;transition:color .25s}
nav.bot button svg{width:22px;height:22px;transition:transform .35s var(--spring)}
nav.bot button.on{color:var(--navy);font-weight:700}
nav.bot button.on svg{transform:translateY(-1px) scale(1.12)}

/* ---------- page head ---------- */
.ph{margin:2px 0 14px;display:flex;align-items:flex-end;gap:12px}
.ph h1{font:700 26px/1.05 var(--display);text-transform:uppercase;letter-spacing:.01em;margin:0;color:var(--navy);text-wrap:balance}
.ph .sub{font-size:13px;color:var(--muted);margin-top:4px}
.ph .bar{display:block;width:42px;height:3px;background:var(--navy);margin-top:8px;transform-origin:left;animation:grow .6s var(--ease) .1s both}
.eyebrow{font:600 11px/1 var(--display);letter-spacing:.18em;text-transform:uppercase;color:var(--muted)}

/* ---------- surfaces ---------- */
.card{background:var(--card);border-radius:var(--r);box-shadow:var(--shadow);padding:16px;margin-bottom:12px}
.row{display:flex;gap:8px;align-items:center}
.wrap{flex-wrap:wrap}
.grow{flex:1;min-width:0}
.muted{color:var(--muted)}
.small{font-size:12.5px}
h2{font:600 17px/1.2 var(--display);text-transform:uppercase;letter-spacing:.03em;margin:0 0 12px;color:var(--navy)}
.btn{border:1px solid var(--line);background:var(--card);border-radius:11px;padding:10px 14px;cursor:pointer;font-weight:600;display:inline-flex;align-items:center;justify-content:center;gap:7px;min-height:44px;transition:transform .15s var(--ease),background .2s,box-shadow .2s,border-color .2s;-webkit-tap-highlight-color:transparent}
.btn:active{transform:scale(.97)}
.btn:hover{border-color:#CDBFA6}
.btn.pri{background:var(--navy);border-color:var(--navy);color:var(--onnavy)}
.btn.pri:hover{background:var(--navy-2)}
.btn.bad{background:var(--bad);border-color:var(--bad);color:#fff}
.btn.ghost{background:transparent;border-color:transparent}
.btn.danger{background:transparent;color:var(--bad);border-color:#F0C9C5}
.btn.danger:hover{background:var(--bad-bg);border-color:var(--bad)}
.icon-btn{border:0;background:transparent;color:var(--muted);width:32px;height:32px;border-radius:8px;display:inline-flex;align-items:center;justify-content:center;cursor:pointer;flex:none;margin:-6px -6px -6px 0;transition:background .2s,color .2s}
.icon-btn:hover{background:var(--bad-bg);color:var(--bad)}
.icon-btn svg{width:16px;height:16px}
.tl .e.out{animation:outRow .35s var(--ease) forwards}
.warnbox{overflow-wrap:anywhere;background:var(--bad-bg);color:var(--bad);border-radius:10px;padding:10px 12px;font-size:13.5px;margin:0 0 12px}
.btn.sm{padding:6px 11px;min-height:36px;font-size:13px}
.btn.block{width:100%}
.btn:disabled{opacity:.5;cursor:default;transform:none}
.btn svg{width:18px;height:18px;flex:none}
input[type=text],input[type=tel],input[type=search],input[type=number],input[type=date],input[type=password],select,textarea{width:100%;border:1px solid #DCD3C2;border-radius:11px;padding:10px 12px;background:var(--card);min-height:44px;transition:border-color .2s,box-shadow .2s}
input:focus,select:focus,textarea:focus{outline:none;border-color:var(--navy-3);box-shadow:0 0 0 3px rgba(140,106,46,.15)}
textarea{min-height:84px;resize:vertical}
label.f{display:block;margin:0 0 12px}
label.f>span{display:block;font-size:13px;font-weight:600;margin-bottom:5px}
div.f{display:block;margin:0 0 12px}
div.f>span{display:block;font-size:13px;font-weight:600;margin-bottom:5px}
.fpbtn{display:grid;grid-template-columns:1fr 1fr;gap:8px}
.fpprev{display:flex;align-items:center;gap:10px;margin-top:8px;padding:6px;border:1px solid var(--line);border-radius:11px;background:var(--card)}
.fpprev i{flex:none;width:52px;height:52px;border-radius:8px;background:#F0EADF center/cover no-repeat}
.fpprev span{flex:1;min-width:0;font-size:13px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.search{position:relative}
.search svg{position:absolute;left:12px;top:50%;width:18px;height:18px;transform:translateY(-50%);color:var(--muted)}
.search input{padding-left:38px}
.filters{display:grid;grid-template-columns:repeat(auto-fill,minmax(140px,1fr));gap:8px;margin-top:10px}
.filters select{min-height:40px;padding:6px 10px;font-size:14px}
.gsearch{position:relative;margin:0 0 16px}
.gsearch input{width:100%;height:50px;border-radius:999px;border:1px solid var(--line);background:var(--card);padding:0 46px 0 48px;font-size:16px;color:var(--ink);box-shadow:0 2px 10px rgba(21,18,14,.08);transition:box-shadow .2s,border-color .2s}
.gsearch input:focus{outline:none;border-color:var(--navy);box-shadow:0 4px 18px rgba(21,18,14,.16)}
.gsearch input::-webkit-search-cancel-button{display:none}
.gsearch > svg{position:absolute;left:17px;top:50%;transform:translateY(-50%);width:20px;height:20px;color:var(--muted);pointer-events:none}
.gsearch .x{position:absolute;right:7px;top:50%;transform:translateY(-50%);width:36px;height:36px;border-radius:50%;border:0;background:transparent;color:var(--muted);cursor:pointer;font-size:18px;line-height:36px}
.gsearch .x:hover{background:var(--grey-bg)}
.gpick{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:12px;margin-bottom:18px}
.gpk{position:relative;overflow:hidden;text-align:left;border:0;border-radius:18px;padding:16px 14px 14px;cursor:pointer;font:inherit;color:var(--onnavy);background:var(--navy);box-shadow:0 8px 22px rgba(21,18,14,.22);display:flex;flex-direction:column;gap:4px;min-height:150px;transition:transform .15s var(--ease)}
.gpk:active{transform:scale(.97)}
.gpk.mm{background:linear-gradient(135deg,#2E2619,#15120E)}
.gpk .wm{position:absolute;right:-18px;bottom:-18px;width:92px;opacity:.09;pointer-events:none}
.gpk .t{font:700 22px/1.05 var(--display);text-transform:uppercase;letter-spacing:.02em}
.gpk .n{font-size:13px;color:var(--onnavy-dim)}
.gpk .v{font:700 17px/1.1 var(--display);font-variant-numeric:tabular-nums;margin-top:2px}
.gpk .th{display:flex;margin-top:auto;padding-top:10px}
.gpk .th i{width:34px;height:34px;border-radius:10px;background:rgba(255,255,255,.14) center/cover no-repeat;border:2px solid var(--navy);margin-left:-8px;flex:none}
.gpk .th i:first-child{margin-left:0}
.gpk .go{position:absolute;right:12px;top:14px;font-size:20px;opacity:.75}
.lhead{display:flex;align-items:center;gap:8px;flex-wrap:wrap;margin:0 2px 10px}
.lhead h2{margin:0;flex:1 1 auto}
.fbadge{display:inline-block;min-width:18px;height:18px;border-radius:99px;background:var(--navy);color:var(--onnavy);font:700 11px/18px var(--text);text-align:center;padding:0 5px;margin-left:2px}
.seg{display:inline-flex;background:var(--tint);border-radius:12px;padding:3px;gap:2px;flex-wrap:wrap;max-width:100%}
.seg button{border:0;background:transparent;border-radius:9px;padding:8px 14px;font-weight:600;font-size:13.5px;color:var(--muted);cursor:pointer;transition:background .25s,color .25s,box-shadow .25s}
.seg button[aria-pressed=true]{background:var(--card);color:var(--navy);box-shadow:0 1px 4px rgba(21,18,14,.14)}
.chips{display:flex;gap:8px;overflow-x:auto;padding:2px 2px 6px;margin:0 -2px 6px;scrollbar-width:none}
.chips::-webkit-scrollbar{display:none}
.chip{flex:none;border:1px solid var(--line);background:var(--card);color:var(--ink);border-radius:99px;padding:8px 14px;font-weight:600;font-size:13.5px;cursor:pointer;display:inline-flex;gap:7px;align-items:center;transition:background .2s,color .2s,border-color .2s}
.chip small{font-weight:600;font-size:11.5px;color:var(--muted)}
.chip[aria-pressed=true]{background:var(--navy);border-color:var(--navy);color:var(--onnavy)}
.chip[aria-pressed=true] small{color:var(--onnavy-dim)}
.task{display:flex;gap:12px;align-items:center;padding:11px 12px;border:1px solid var(--line);border-radius:12px;margin-bottom:8px;cursor:pointer;transition:background .2s,border-color .2s}
.task input{width:20px;height:20px;accent-color:var(--navy);flex:none}
.task.on{background:var(--tint);border-color:#D6C08F}
.task .done{font-size:11.5px;color:var(--ok);font-weight:600}
.b-pinjam{background:var(--info-bg);color:var(--info)}
.b-telat{background:var(--bad-bg);color:var(--bad)}
.okbox{background:var(--ok-bg);color:var(--ok);border-radius:10px;padding:10px 12px;font-size:13.5px;margin:0 0 12px}
.pjc{padding:14px 2px;border-bottom:1px solid var(--line)}
.pjc:last-child{border-bottom:0}
.pjc .top{display:flex;gap:8px;align-items:center;flex-wrap:wrap}
.pjwho{color:var(--ink)}
.pjc .pjwho{font-weight:700;font-size:15.5px;margin-top:6px}
.pjc .sub{font-size:13px;color:var(--muted);margin-top:2px}
.pjc .tg{font-size:13px;margin-top:6px}
.pjc .bar{display:flex;flex-wrap:wrap;gap:5px;margin-top:8px}
.pjc .bar span{font-size:12px;background:var(--grey-bg);border-radius:8px;padding:3px 8px;max-width:100%;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.pjc .bar span.ok{background:var(--ok-bg);color:var(--ok);text-decoration:line-through}
.pjc .acts{display:flex;gap:6px;margin-top:10px;flex-wrap:wrap}
.ppl{display:grid;grid-template-columns:auto 1fr;gap:3px 10px;margin-top:8px;font-size:13px;background:var(--grey-bg);border-radius:10px;padding:8px 10px}
.ppl dt{color:var(--muted)}
.ppl dd{margin:0;font-weight:600;overflow-wrap:anywhere}
.pjq{margin-bottom:12px}
.pjq input{width:100%}
.pjc mark{background:#FFE9A8;color:inherit;border-radius:3px;padding:0 1px}
.pjban{border-radius:14px;padding:12px 14px;margin-bottom:12px;display:flex;gap:10px;align-items:center;flex-wrap:wrap;background:var(--info-bg);color:var(--info)}
.pjban.telat{background:var(--bad-bg);color:var(--bad)}
.pjban b{color:inherit}
.crow{display:flex;gap:10px;align-items:center;padding:9px 2px;border-bottom:1px solid var(--line)}
.crow:last-child{border-bottom:0}
.crow .grow{min-width:0}
.crow .nm{font-weight:600;font-size:14px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.crow .mt{font-size:12px;color:var(--muted)}
.crow.done{opacity:.55}
.crow.done .nm{text-decoration:line-through}
.crow input[type=checkbox]{width:22px;height:22px;accent-color:var(--navy);flex:none}
.sres{border:1px solid var(--line);border-radius:12px;margin:-4px 0 12px;max-height:300px;overflow:auto}
.sres .crow{padding:8px 10px}
.qd{display:flex;gap:6px;flex-wrap:wrap;margin:-6px 0 12px}
.choice{display:grid;gap:10px}
.choice button{display:flex;gap:12px;align-items:center;text-align:left;border:2px solid var(--line);background:var(--card);border-radius:16px;padding:14px;cursor:pointer;font:inherit;color:var(--ink)}
.choice button:hover{border-color:var(--navy)}
.choice button b{display:block;font:700 17px/1.15 var(--display);text-transform:uppercase;color:var(--navy)}
.choice button small{display:block;color:var(--muted);margin-top:3px}
.choice button i{flex:none;width:42px;height:42px;border-radius:12px;background:var(--navy);color:#fff;display:flex;align-items:center;justify-content:center}
.choice button i svg{width:22px;height:22px}
.choice button.pj i{background:var(--info)}
.choice button.kb i{background:var(--ok)}
.dayhead{font:600 12px/1 var(--display);letter-spacing:.12em;text-transform:uppercase;color:var(--muted);margin:16px 0 6px}
.dayhead:first-child{margin-top:0}
.trow{display:flex;gap:10px;align-items:flex-start;padding:9px 0;border-bottom:1px solid var(--line)}
.trow:last-child{border-bottom:0}
.trow .tick{width:22px;height:22px;border-radius:50%;background:var(--ok-bg);color:var(--ok);display:flex;align-items:center;justify-content:center;flex:none;margin-top:1px}
.trow .tick svg{width:13px;height:13px}
.trow.out{animation:outRow .35s var(--ease) forwards}

.badge{display:inline-block;font-size:11.5px;font-weight:600;padding:2px 9px;border-radius:99px;background:var(--grey-bg);color:var(--grey);white-space:nowrap}
.k-Baik{background:var(--ok-bg);color:var(--ok)}
.k-Rusak-ringan{background:var(--warn-bg);color:var(--warn)}
.k-Rusak-berat,.k-Hilang{background:var(--bad-bg);color:var(--bad)}
.k-Servis{background:var(--info-bg);color:var(--info)}
.k-Belum-dicek{background:var(--grey-bg);color:var(--grey)}
.b-wakaf{background:var(--tint);color:var(--navy)}
.code{font:600 12px/1 var(--display);letter-spacing:.06em;color:var(--navy);background:var(--tint);padding:3px 7px;border-radius:6px}

.list .it{display:flex;gap:12px;align-items:center;padding:11px 6px;border-bottom:1px solid var(--line);cursor:pointer;border-radius:10px;transition:background .2s,transform .2s var(--ease)}
.list .it:last-child{border-bottom:0}
.list .it:hover{background:#FAF7F1}
.list .it:active{transform:scale(.99)}
.thumb{width:50px;height:50px;border-radius:12px;background:var(--navy) center/cover no-repeat;flex:none;display:flex;align-items:center;justify-content:center;color:var(--onnavy);font:600 12px/1 var(--display);letter-spacing:.06em}
.thumb.img{background-color:var(--tint)}
.it .nm{font-weight:600;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.it .meta{font-size:12.5px;color:var(--muted);white-space:nowrap;overflow:hidden;text-overflow:ellipsis;margin-top:2px}
.chk{width:22px;height:22px;flex:none;accent-color:var(--navy)}
.it.out{animation:outRow .35s var(--ease) forwards}

/* detail */
.hero{position:relative;border-radius:var(--r);overflow:hidden;background:var(--navy);margin-bottom:12px;box-shadow:var(--shadow)}
.hero .photo{aspect-ratio:4/3;background:center/cover no-repeat;opacity:0;transition:opacity .6s,transform 1.2s var(--ease);transform:scale(1.04)}
.hero .photo.loaded{opacity:1;transform:none}
.hero .nophoto{aspect-ratio:16/9;display:flex;align-items:center;justify-content:center}
.hero .nophoto img{width:22%;opacity:.25}
.hero .cap{position:absolute;left:0;right:0;bottom:0;padding:40px 16px 14px;background:linear-gradient(transparent,rgba(21,18,14,.92));color:var(--onnavy)}
.hero .cap h2{color:var(--onnavy);font-size:22px;margin:6px 0 0;text-transform:none;letter-spacing:0}
.hero .cap .badge{box-shadow:0 0 0 1px rgba(255,255,255,.15)}
.hero .cap .code{background:rgba(255,255,255,.15);color:var(--onnavy)}
.actions{display:grid;grid-template-columns:repeat(auto-fit,minmax(130px,1fr));gap:8px}
.kv{display:grid;grid-template-columns:minmax(110px,35%) 1fr;gap:8px 12px;font-size:14px;margin:0}
.kv dt{color:var(--muted)}
.kv dd{margin:0;word-break:break-word;font-weight:500}
.qrbox{display:flex;gap:16px;align-items:center;flex-wrap:wrap}
.qrbox .q{width:132px;height:132px;flex:none;padding:6px;background:#fff;border-radius:12px;border:1px solid var(--line)}
.qrbox .q svg{width:100%;height:100%;display:block}
.qrbox .q.draw svg{animation:qrIn .7s var(--ease) both}
.bcbox{margin:10px 0 4px;height:52px;max-width:260px;background:#fff;padding:5px 6px;border-radius:6px;border:1px solid var(--line);box-sizing:border-box;overflow:hidden}
.bcbox svg{width:100%;height:100%;display:block}
.tl{border-left:2px solid var(--line);margin-left:6px;padding-left:16px}
.tl .e{position:relative;padding-bottom:14px}
.tl .e:before{content:"";position:absolute;left:-22px;top:5px;width:10px;height:10px;border-radius:50%;background:var(--card);border:2px solid var(--navy)}
.tl .e pre{white-space:pre-wrap;font:inherit;margin:2px 0 0}

/* dashboard */
.dhero{position:relative;overflow:hidden;background:var(--navy);color:var(--onnavy);border-radius:18px;padding:20px 18px 18px;margin-bottom:12px;box-shadow:0 10px 30px rgba(21,18,14,.25)}
.dhero .wm{position:absolute;right:-24px;top:-10px;height:150%;opacity:.07;transform:rotate(-8deg);pointer-events:none}
.dhero .eyebrow{color:var(--onnavy-dim)}
.dhero .big{font:700 clamp(30px,9vw,44px)/1.05 var(--display);margin:8px 0 4px;font-variant-numeric:tabular-nums;letter-spacing:.01em}
.dhero .split{display:flex;height:10px;border-radius:99px;overflow:hidden;background:rgba(255,255,255,.12);margin:14px 0 8px}
.dhero .split i{display:block;height:100%;width:0;transition:width 1.2s var(--ease) .3s}
.dhero .lg{display:flex;gap:16px;flex-wrap:wrap;font-size:12.5px;color:var(--onnavy-dim)}
.dhero .lg b{color:var(--onnavy);font-variant-numeric:tabular-nums}
.dhero .lg2{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:12px;font-size:12.5px;color:var(--onnavy-dim)}
.dhero .lgi{display:flex;gap:4px;align-items:flex-start}
.dhero .lgi .dot{margin-top:4px;flex:none}
.dhero .lgi b{display:block;color:var(--onnavy);font:700 17px/1.2 var(--display);font-variant-numeric:tabular-nums;margin:2px 0}
.dhero .lgi small{display:block;font-size:12px;font-variant-numeric:tabular-nums}
.dot{display:inline-block;width:9px;height:9px;border-radius:50%;margin-right:6px;vertical-align:middle}
.kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:10px;margin-bottom:12px}
.kpi{background:var(--card);border-radius:var(--r);box-shadow:var(--shadow);padding:13px 14px}
.kpi .l{font-size:12.5px;color:var(--muted)}
.kpi .v{font:700 24px/1.15 var(--display);margin-top:3px;font-variant-numeric:tabular-nums;color:var(--navy)}
.kpi .s{font-size:12px;color:var(--muted)}
.kpi.alert .v{color:var(--bad)}
.kpi.go{cursor:pointer;transition:transform .2s var(--ease),box-shadow .2s}
.kpi.go:active{transform:scale(.97)}
.kpi.go .s:after{content:" \203A";font-weight:700;color:var(--navy)}
.bars .b[data-bf]{cursor:pointer;border-radius:8px;padding:3px 4px;margin:4px -4px}
.bars .b[data-bf]:hover{background:#FAF7F1}
.chips{display:flex;flex-wrap:wrap;gap:6px}
.chip{border:1px solid var(--line);background:var(--card);border-radius:99px;padding:8px 12px;font:600 13px/1 var(--text);color:var(--ink);cursor:pointer;display:inline-flex;gap:4px;align-items:center;min-height:36px}
.chip b{font-variant-numeric:tabular-nums;margin-left:2px}
.chip[aria-pressed=true]{background:var(--navy);border-color:var(--navy);color:var(--onnavy)}
.pit{display:flex;gap:12px;padding:12px 2px;border-bottom:1px solid var(--line)}
.pit:last-child{border-bottom:0}
.pit .thumb{cursor:pointer}
.pit .col{flex:1;min-width:0}
.pit .body{cursor:pointer}
.pit .nm{font-weight:600;line-height:1.3}
.pit .meta{font-size:12.5px;color:var(--muted);margin-top:3px}
.pit .why{font-size:13px;margin-top:7px;background:var(--grey-bg);border-radius:10px;padding:8px 10px;white-space:pre-line;word-break:break-word}
.pit .why small{display:block;color:var(--muted);margin-top:4px;white-space:normal}
.pit .acts{display:flex;gap:6px;margin-top:8px;flex-wrap:wrap}
.pit .harga{font-size:13px;margin-top:4px;font-variant-numeric:tabular-nums}
.pit .harga b{color:var(--navy)}
.jtags{display:flex;flex-wrap:wrap;gap:5px;margin-top:6px}
.jtag{font-size:11.5px;font-weight:600;padding:2px 9px;border-radius:99px;background:var(--warn-bg);color:var(--warn)}
.jtag.b{background:var(--bad-bg);color:var(--bad)}
.jrow{margin-top:8px;padding-top:10px;border-top:1px dashed var(--line)}
.chip.sm{min-height:32px;padding:6px 11px;font-size:12.5px}
.card.nilai .big{font:700 28px/1.1 var(--display);color:var(--navy);margin:8px 0 4px;font-variant-numeric:tabular-nums}
.nk{margin-top:12px;border-top:1px solid var(--line)}
.nkr{display:flex;align-items:center;gap:10px;width:100%;border:0;background:none;padding:10px 2px;border-bottom:1px solid var(--line);font:inherit;font-size:13.5px;color:var(--ink);cursor:pointer;text-align:left}
.nkr:last-child{border-bottom:0}
.nkr small{color:var(--muted);margin-left:4px}
.nkr b{font-variant-numeric:tabular-nums}
.krsk .kchips{display:flex;flex-wrap:wrap;gap:6px}
.kchip{border:1px solid var(--line);background:var(--card);border-radius:99px;padding:7px 12px;font:600 13px/1 var(--text);color:var(--ink);cursor:pointer;min-height:34px;transition:background .2s,color .2s,border-color .2s,transform .15s}
.kchip:active{transform:scale(.96)}
.kchip[aria-pressed=true]{background:var(--navy);border-color:var(--navy);color:var(--onnavy)}
.pit.out{animation:outRow .35s var(--ease) forwards}
.okbig{text-align:center;padding:22px 10px}
.okbig svg{width:54px;height:54px;color:var(--ok)}
.okbig h2{margin:8px 0 4px}
.gal{display:grid;grid-template-columns:repeat(auto-fill,minmax(148px,1fr));gap:10px}
.gcard{background:var(--card);border:1px solid var(--line);border-radius:14px;overflow:hidden;cursor:pointer;display:flex;flex-direction:column;transition:transform .2s var(--ease)}
.gcard:active{transform:scale(.97)}
.gcard .ph0{position:relative;aspect-ratio:1;background:var(--navy);display:flex;align-items:center;justify-content:center}
.gcard .ph0 img{width:100%;height:100%;object-fit:cover;display:block}
.gcard .ph0 .none{color:var(--onnavy);font:700 15px/1 var(--display);letter-spacing:.05em;opacity:.75}
.gcard .cnt{position:absolute;right:6px;bottom:6px;background:rgba(21,18,14,.8);color:#fff;font-size:11.5px;font-weight:600;border-radius:99px;padding:3px 8px;display:flex;gap:4px;align-items:center}
.gcard .cnt svg{width:13px;height:13px}
.gcard .tx{padding:8px 10px 10px}
.gcard .nm{font-weight:600;font-size:13.5px;line-height:1.25;display:-webkit-box;-webkit-line-clamp:2;-webkit-box-orient:vertical;overflow:hidden;min-height:2.5em}
.gcard .mt{display:flex;gap:6px;align-items:center;justify-content:space-between;margin-top:6px;flex-wrap:wrap}
.fotos{display:grid;grid-template-columns:repeat(auto-fill,minmax(98px,1fr));gap:8px}
.fotos button{border:0;padding:0;background:var(--grey-bg);aspect-ratio:1;border-radius:12px;cursor:pointer;position:relative;overflow:hidden}
.fotos button img{width:100%;height:100%;object-fit:cover;display:block}
.fotos button span{position:absolute;left:0;right:0;bottom:0;background:linear-gradient(transparent,rgba(21,18,14,.88));color:#fff;font-size:10.5px;padding:16px 6px 5px;text-align:left;line-height:1.25}
.lbox{text-align:center}
.lbox img{max-width:100%;max-height:60vh;min-height:120px;border-radius:12px;background:var(--grey-bg);display:block;margin:0 auto}
.addpick{display:grid;grid-template-columns:1fr 1fr;gap:10px}
.addpick button{border:2px solid var(--line);background:var(--card);border-radius:16px;padding:16px 12px;text-align:left;cursor:pointer;font:inherit;color:var(--ink);transition:border-color .2s,transform .15s}
.addpick button:hover{border-color:var(--navy)}
.addpick button:active{transform:scale(.97)}
.addpick b{display:block;font:700 21px/1.1 var(--display);color:var(--navy);text-transform:uppercase}
.addpick small{display:block;color:var(--muted);margin-top:5px;line-height:1.35}
.addpick .code{display:inline-block;margin-top:10px}
.grupban{display:flex;gap:10px;align-items:center;background:var(--navy);color:var(--onnavy);border-radius:14px;padding:12px 14px;margin-bottom:14px}
.grupban b{font:700 19px/1 var(--display);text-transform:uppercase;letter-spacing:.02em}
.grupban small{display:block;opacity:.8;margin-top:5px;font-size:12px}
.grupban .code{background:rgba(255,255,255,.16);color:var(--onnavy)}
.grupban .btn{color:var(--navy);flex:none}
nav.bot button .nb{position:absolute;top:3px;left:calc(50% + 5px);min-width:17px;height:17px;padding:0 4px;border-radius:99px;background:var(--bad);color:#fff;font:700 10.5px/17px var(--text);text-align:center}
.bars .b{display:grid;grid-template-columns:minmax(90px,38%) 1fr auto;gap:10px;align-items:center;font-size:13.5px;margin:7px 0}
.bars .track{height:10px;background:var(--grey-bg);border-radius:99px;overflow:hidden}
.bars .fill{height:100%;width:0;background:var(--navy);border-radius:99px;transition:width 1s var(--ease)}
.bars .n{font-variant-numeric:tabular-nums;color:var(--muted);min-width:28px;text-align:right}
.prog{height:12px;background:var(--grey-bg);border-radius:99px;overflow:hidden;margin:10px 0}
.prog>div{height:100%;width:0;background:linear-gradient(90deg,var(--navy-3),var(--navy));border-radius:99px;transition:width 1s var(--ease)}

/* modal */
.sheet-bg{position:fixed;inset:0;background:rgba(21,18,14,.5);z-index:40;display:flex;align-items:flex-end;justify-content:center;animation:fade .25s ease both}
.sheet{background:var(--card);width:100%;max-width:560px;max-height:92vh;overflow:auto;border-radius:20px 20px 0 0;padding:10px 18px calc(18px + env(safe-area-inset-bottom,0px));animation:sheetUp .42s var(--spring) both}
.sheet:before{content:"";display:block;width:40px;height:4px;border-radius:4px;background:var(--line);margin:0 auto 12px}
.sheet-bg.closing{animation:fadeOut .22s ease forwards}
.sheet-bg.closing .sheet{animation:sheetDown .22s ease-in forwards}
@media(min-width:600px){.sheet-bg{align-items:center}.sheet{border-radius:20px}.sheet:before{display:none}}

.toast{position:fixed;left:50%;bottom:calc(92px + env(safe-area-inset-bottom,0px));transform:translateX(-50%);background:var(--navy);color:var(--onnavy);padding:11px 16px;border-radius:12px;z-index:60;max-width:min(92vw,460px);font-size:14px;display:flex;gap:10px;align-items:center;box-shadow:0 8px 24px rgba(21,18,14,.3);animation:toastIn .45s var(--spring) both}
.toast.err{background:var(--bad)}
.toast.bye{animation:toastOut .3s ease forwards}
.toast .ic{width:22px;height:22px;border-radius:50%;background:rgba(255,255,255,.18);display:flex;align-items:center;justify-content:center;flex:none;font-weight:700}
.toast .ic svg{width:14px;height:14px}
.toast .ic path{stroke-dasharray:24;stroke-dashoffset:24;animation:draw .4s ease .2s forwards}

/* scan */
.video-wrap{position:relative;background:#000;border-radius:var(--r);overflow:hidden;aspect-ratio:3/4;max-height:62vh;margin:0 auto;max-width:100%}
.video-wrap video{width:100%;height:100%;object-fit:cover}
.aim{position:absolute;inset:20%;border-radius:18px}
.aim i{position:absolute;width:34px;height:34px;border:4px solid #fff;animation:breathe 1.6s ease-in-out infinite}
.aim i:nth-child(1){left:0;top:0;border-right:0;border-bottom:0;border-radius:16px 0 0 0}
.aim i:nth-child(2){right:0;top:0;border-left:0;border-bottom:0;border-radius:0 16px 0 0}
.aim i:nth-child(3){left:0;bottom:0;border-right:0;border-top:0;border-radius:0 0 0 16px}
.aim i:nth-child(4){right:0;bottom:0;border-left:0;border-top:0;border-radius:0 0 16px 0}
.aim b{position:absolute;left:6%;right:6%;height:2px;background:linear-gradient(90deg,transparent,#E3C57A,transparent);box-shadow:0 0 12px #E3C57A;animation:scanline 2s ease-in-out infinite}
.video-wrap.hit{animation:hit .5s ease}

/* login */
.login{max-width:400px;margin:4vh auto 0;overflow:hidden;padding:0}
.login .top{background:var(--navy);padding:26px 22px 22px;display:flex;justify-content:center;align-items:center;gap:12px;color:#fff}
.login .top img{height:44px;width:auto;flex:none}.login .top .lt2{font:700 clamp(22px,7vw,28px)/1 'Oswald','Arial Narrow',sans-serif;letter-spacing:.05em;white-space:nowrap}
.login .body{padding:20px}
.land{max-width:760px;margin:0 auto}
.lhero{position:relative;overflow:hidden;background:var(--navy);color:var(--onnavy);border-radius:20px;padding:22px 20px 20px;margin:6px 0 12px;box-shadow:0 10px 30px rgba(21,18,14,.25)}
.lhero .wm{position:absolute;right:-30px;top:-14px;height:150%;opacity:.07;transform:rotate(-8deg);pointer-events:none}
.lhero .logo{display:flex;align-items:center;gap:8px;margin-bottom:16px;font:700 20px/1 'Oswald','Arial Narrow',sans-serif;letter-spacing:.06em;color:#fff}.lhero .logo img{height:24px;width:auto}
.lhero .eyebrow{color:var(--onnavy-dim)}
.lhero .big{font:700 clamp(32px,10vw,50px)/1.05 var(--display);margin:8px 0 6px;font-variant-numeric:tabular-nums;letter-spacing:.01em}
.lhero .sub{font-size:13px;color:var(--onnavy-dim)}
.lhero .split{display:flex;height:10px;border-radius:99px;overflow:hidden;background:rgba(255,255,255,.12);margin:14px 0 8px}
.lhero .split i{display:block;height:100%;width:0;transition:width 1.2s var(--ease) .3s}
.lhero .lg{display:flex;gap:16px;flex-wrap:wrap;font-size:12.5px;color:var(--onnavy-dim)}
.lhero .lg b{color:var(--onnavy);font-variant-numeric:tabular-nums}
.lsites{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,250px),1fr));gap:12px}
.lsite{text-align:left;background:var(--card);border:2px solid var(--line);border-radius:18px;padding:16px;cursor:pointer;font:inherit;color:var(--ink);display:flex;flex-direction:column;gap:6px;transition:border-color .2s,transform .15s;box-shadow:var(--shadow)}
.lsite:hover{border-color:var(--navy)}
.lsite:active{transform:scale(.98)}
.lsite .nm{font:700 22px/1.1 var(--display);text-transform:uppercase;color:var(--navy);display:flex;align-items:center;gap:8px}
.lsite .nm i{width:12px;height:12px;border-radius:50%;flex:none}
.lsite .v{font:700 24px/1.1 var(--display);font-variant-numeric:tabular-nums}
.lsite .mini{font-size:12.5px;color:var(--muted);line-height:1.5}
.lsite .go{margin-top:6px;font-weight:700;color:var(--navy);font-size:14px}
.lsite .saved{font-size:12px;color:var(--ok);font-weight:600}
.lsite.foto{border:0;color:#fff;min-height:200px;justify-content:flex-end;background-color:var(--navy);background-size:cover;background-position:center;position:relative;overflow:hidden}
.lsite.foto:before{content:"";position:absolute;inset:0;background:linear-gradient(180deg,rgba(21,18,14,.38) 0%,rgba(21,18,14,.55) 45%,rgba(21,18,14,.92) 100%);pointer-events:none}
.lsite.foto > *{position:relative}
.lsite.foto > span{text-shadow:0 1px 6px rgba(0,0,0,.45)}
.lsite.foto .nm{color:#fff;text-shadow:0 1px 8px rgba(0,0,0,.35)}
.lsite.foto .v{color:#fff}
.lsite.foto .mini{color:rgba(255,255,255,.85)}
.lsite.foto .go{color:#fff}
.lsite.foto .saved{color:#9FE3BE}
.lsite.foto:hover{box-shadow:0 10px 28px rgba(21,18,14,.3)}
.back-link{background:none;border:0;color:var(--navy);font-weight:600;cursor:pointer;padding:6px 0;margin-bottom:6px;font-size:14px}

/* labels */
.lab-grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(250px,1fr));gap:12px}
.lab{border:1px solid var(--line);border-radius:12px;padding:10px;background:var(--bg);display:flex;flex-direction:column;gap:8px;animation:rise .45s var(--ease) both}
.lab .paper{background:#fff;border-radius:6px;box-shadow:0 1px 3px rgba(0,0,0,.15);display:flex;align-items:center;justify-content:center;overflow:hidden}
.lab .paper img{display:block;width:100%;height:auto;image-rendering:pixelated}
.qbar{display:flex;align-items:center;gap:8px;font-size:12.5px}
.qbar i{display:block;width:10px;height:10px;border-radius:50%}
.steps{margin:0;padding-left:20px}
.steps li{margin:4px 0}
#printArea{display:none}
@media print{
  @page{size:A4;margin:0}
  html,body{background:#fff}
  #app,#splash,.toast,#busy,#busyPill,.sheet-bg{display:none!important}
  #printArea{display:block}
  .page{page-break-after:always;break-after:page}
  .page:last-child{page-break-after:auto;break-after:auto}
}
.page{width:210mm;height:297mm;position:relative;overflow:hidden;background:#fff}
.lbl{position:absolute;display:flex;align-items:center;gap:1.5mm;padding:1.5mm;overflow:hidden;font-family:Arial,Helvetica,sans-serif;color:#000}
.lbl .q{flex:none;height:100%;aspect-ratio:1}
.lbl .q svg{width:100%;height:100%;display:block}
.lbl .t{min-width:0;line-height:1.15}
.lbl .t b{display:block;font-family:var(--display)}
.lbl .t span{display:-webkit-box;-webkit-line-clamp:2;-webkit-box-orient:vertical;overflow:hidden}
.lbl .t img{display:block;height:1.6em;width:auto;margin-top:.6mm}
.lbl.guide{outline:0.2mm dashed #bbb;outline-offset:-0.1mm}
.lbl.bc{flex-direction:column;align-items:stretch;gap:.8mm;padding:1.5mm 2mm}
.lbl.bc .b{flex:1 1 auto;min-height:0}
.lbl.bc .b svg{width:100%;height:100%;display:block}
.lbl.bc .t{display:flex;align-items:baseline;gap:1.5mm;line-height:1.1}
.lbl.bc .t b{flex:none}
.lbl.bc .t span{flex:1;min-width:0;display:block;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;-webkit-line-clamp:unset}
.lbl.bc .t img{flex:none;height:1.3em;margin:0}
.preview{overflow:auto;background:var(--grey-bg);padding:10px;border-radius:var(--r)}
.preview .page{transform-origin:top left;box-shadow:0 2px 8px rgba(0,0,0,.2);margin-bottom:10px}

/* motion */
.rise{animation:rise .5s var(--ease) both}
@keyframes rise{from{opacity:0;transform:translateY(14px)}to{opacity:1;transform:none}}
@keyframes fade{from{opacity:0}}
@keyframes fadeOut{to{opacity:0}}
@keyframes fadeUp{to{opacity:1;transform:none}}
@keyframes wipe{to{clip-path:inset(0 0 0 0)}}
@keyframes grow{from{transform:scaleX(0)}to{transform:scaleX(1)}}
@keyframes embIn{to{opacity:1;transform:none}}
@keyframes slide{from{transform:translateX(-120%)}to{transform:translateX(320%)}}
@keyframes pulse{0%,100%{transform:scale(.85);opacity:.6}50%{transform:scale(1);opacity:1}}
@keyframes rot{to{transform:rotate(360deg)}}
@keyframes sheetUp{from{transform:translateY(100%)}}
@keyframes sheetDown{to{transform:translateY(100%)}}
@keyframes toastIn{from{opacity:0;transform:translate(-50%,20px) scale(.95)}}
@keyframes toastOut{to{opacity:0;transform:translate(-50%,12px)}}
@keyframes draw{to{stroke-dashoffset:0}}
@keyframes breathe{0%,100%{opacity:1}50%{opacity:.55}}
@keyframes scanline{0%{top:8%}50%{top:90%}100%{top:8%}}
@keyframes hit{0%{box-shadow:0 0 0 0 rgba(30,125,74,.9)}100%{box-shadow:0 0 0 22px rgba(30,125,74,0)}}
@keyframes qrIn{from{opacity:0;transform:scale(.85) rotate(-4deg)}}
@keyframes outRow{to{opacity:0;transform:translateX(40px);height:0;padding-top:0;padding-bottom:0;margin:0}}
@keyframes pop{0%{transform:scale(.6);opacity:0}100%{transform:none;opacity:1}}
.fab{position:fixed;right:max(16px,env(safe-area-inset-right,0px));bottom:calc(86px + env(safe-area-inset-bottom,0px));z-index:15;border-radius:99px;box-shadow:0 8px 22px rgba(21,18,14,.35);animation:pop .5s var(--spring) .2s both;padding:12px 18px}

/* =====================================================================
 * TEMA v2: warna biru MEDIAMAF tetap, gaya baru: kartu kaca, menu "pil", angka besar tipis.
 * Semua di bawah ini menimpa gaya lama; nama class & struktur tidak diubah.
 * ===================================================================== */
:root{
  --navy:#15120E; --navy-2:#2A241B; --navy-3:#8C6A2E; --tint:#F1E9D8;
  --biru:#E9D6A6; --biru-2:#C9A45C;
  --bg:#F4F1EA; --ink:#1C1915; --muted:#6E665A; --line:#E4DCCD; --onnavy:#FFFFFF; --onnavy-dim:rgba(255,255,255,.7);
  --info:#8C6A2E; --info-bg:#F3EAD3;
  --display:'Inter',system-ui,-apple-system,'Segoe UI',Roboto,sans-serif;
  --serif:'Instrument Serif',Georgia,'Times New Roman',serif;
  --r:22px;
  --glass:rgba(255,255,255,.72);
  --shadow:0 1px 2px rgba(21,18,14,.04),0 10px 30px rgba(21,18,14,.07);
}
html{background:var(--bg)}
body{background:
  radial-gradient(55% 40% at 0% 0%,rgba(222,196,140,.28),transparent 70%),
  radial-gradient(45% 38% at 100% 22%,rgba(240,228,204,.7),transparent 70%),
  radial-gradient(60% 45% at 20% 100%,rgba(226,210,178,.42),transparent 70%),
  var(--bg);background-attachment:fixed;min-height:100vh}
a{color:var(--navy-3)}
:focus-visible{outline-color:var(--navy-3)}

/* pembuka: biru tua, lalu app terbuka lewat lingkaran */
#splash{background:radial-gradient(circle at 50% 46%,#3B3122 0%,#15120E 45%,#0A0907 100%)}
#splash.out{transform:none;opacity:0;transition:opacity .35s ease .75s}
.sp-sub{font:500 11.5px/1 var(--text);letter-spacing:.3em}
#app.reveal{position:relative;z-index:101;min-height:100vh;background:inherit;animation:reveal .95s cubic-bezier(.7,0,.2,1) both}
@keyframes reveal{from{clip-path:circle(0% at 10% 8%)}to{clip-path:circle(150% at 10% 8%)}}

/* kepala: kaca terang, logo di dalam pil biru tua */
header.top{background:rgba(244,241,234,.74);-webkit-backdrop-filter:blur(18px) saturate(150%);backdrop-filter:blur(18px) saturate(150%);color:var(--ink);border-bottom:1px solid rgba(255,255,255,.7)}
.brand{flex:0 0 auto;background:var(--navy);border-radius:14px;padding:8px 12px;height:40px;box-shadow:0 6px 16px rgba(21,18,14,.22)}
.who{margin-left:auto;color:var(--muted)}
.who b{color:var(--ink)}
.ib{background:rgba(255,255,255,.8);color:var(--navy);border:1px solid rgba(255,255,255,.95);border-radius:50%;width:40px;min-width:40px;height:40px;padding:0;box-shadow:0 2px 10px rgba(21,18,14,.07)}
.ib:hover{background:#fff}
.ib .nb{box-shadow:0 0 0 2px #fff}
#busy i{background:linear-gradient(90deg,transparent,var(--biru-2),transparent)}

/* menu bawah: pil biru tua mengambang, yang aktif dalam kapsul biru muda */
main{padding-bottom:124px}
nav.bot{left:max(10px,env(safe-area-inset-left,0px));right:max(10px,env(safe-area-inset-right,0px));bottom:calc(10px + env(safe-area-inset-bottom,0px));padding:6px;border:0;border-radius:28px;background:var(--navy);box-shadow:0 14px 34px rgba(21,18,14,.35)}
nav.bot .ind{top:6px;bottom:6px;height:auto;border-radius:22px;background:var(--biru)}
nav.bot .ind.v{top:0;bottom:auto;left:8px;right:8px;width:auto!important}
nav.bot button{padding:8px 0 7px;font:500 10.5px/1 var(--text);color:rgba(255,255,255,.62);gap:5px}
nav.bot button:hover{color:#fff}
nav.bot button.on{color:var(--navy);font-weight:600}
nav.bot button .nb{box-shadow:0 0 0 2px var(--navy)}
.toast{bottom:calc(98px + env(safe-area-inset-bottom,0px));border-radius:999px;padding:11px 18px;background:var(--navy);box-shadow:0 12px 30px rgba(21,18,14,.35)}
.fab{bottom:calc(94px + env(safe-area-inset-bottom,0px));box-shadow:0 10px 26px rgba(21,18,14,.35)}
@media(min-width:980px){
  nav.bot{top:50%;bottom:auto;left:18px;right:auto;transform:translateY(-50%);flex-direction:column;width:78px;padding:12px 6px;border-radius:34px}
  nav.bot button{flex:none;padding:11px 0 10px}
  main{max-width:1000px;padding-left:120px;padding-bottom:40px}
  .toast{bottom:28px}
  .fab{bottom:28px}
}

/* judul & huruf: Inter tegak, tanpa huruf kapital semua; aksen serif miring */
.ph{margin:6px 0 16px}
.ph h1{font:600 28px/1.1 var(--text);text-transform:none;letter-spacing:-.03em;color:var(--ink)}
.ph .sub{font-size:13.5px;margin-top:6px}
.ph .bar{display:none}
.eyebrow{font:500 12.5px/1.2 var(--text);letter-spacing:0;text-transform:none}
h2{font:600 16px/1.25 var(--text);text-transform:none;letter-spacing:-.015em;color:var(--ink)}
.dayhead{font:600 12px/1 var(--text);letter-spacing:.04em}
.hi{font:500 21px/1.2 var(--text);letter-spacing:-.025em;margin:0 0 16px;max-width:22ch}
.hi em{font:italic 400 1.22em/1 var(--serif);letter-spacing:0;color:#E3C57A;white-space:nowrap}
.who{white-space:nowrap}
header.top:has(#btnBack:not(.hidden)) .brand .bt{display:none}
@media(max-width:400px){header.top .brand .bt{font-size:13.5px;letter-spacing:.02em}}@media(max-width:340px){header.top .brand .bt{display:none}}

/* permukaan: kaca putih membulat */
.card,.kpi{background:var(--glass);-webkit-backdrop-filter:blur(14px) saturate(140%);backdrop-filter:blur(14px) saturate(140%);border:1px solid rgba(255,255,255,.85);border-radius:var(--r);box-shadow:var(--shadow)}
.card{padding:18px}
.btn{border-radius:999px;border-color:rgba(21,18,14,.1);background:rgba(255,255,255,.85);padding:10px 16px}
.btn:hover{border-color:rgba(21,18,14,.22)}
.btn.pri{background:var(--navy);border-color:var(--navy);color:#fff}
.btn.pri:hover{background:var(--navy-2)}
.btn.acc{background:var(--navy-3);border-color:var(--navy-3);color:#fff}
.btn.ghost{background:transparent;border-color:transparent}
.btn.danger{background:rgba(255,255,255,.85)}
input[type=text],input[type=tel],input[type=search],input[type=number],input[type=date],input[type=password],select,textarea{border-color:#E0D8C8;border-radius:14px;background:#fff}
input:focus,select:focus,textarea:focus{border-color:var(--navy-3);box-shadow:0 0 0 3px rgba(140,106,46,.15)}
.gsearch input{background:rgba(255,255,255,.82);-webkit-backdrop-filter:blur(14px);backdrop-filter:blur(14px);border-color:rgba(255,255,255,.95);box-shadow:0 6px 22px rgba(21,18,14,.08)}
.gsearch input:focus{border-color:var(--navy-3);box-shadow:0 8px 26px rgba(21,18,14,.14)}
.seg{background:rgba(21,18,14,.07);border-radius:22px;padding:4px}
.seg button{border-radius:999px}
.seg button[aria-pressed=true]{background:var(--navy);color:#fff;box-shadow:0 4px 12px rgba(21,18,14,.25)}
.chip{background:rgba(255,255,255,.82);border-color:rgba(21,18,14,.08)}
.chip[aria-pressed=true]{background:var(--navy);border-color:var(--navy);color:#fff}
.fbadge{background:var(--navy);color:#fff}
.code{font:600 11.5px/1 var(--text);letter-spacing:.02em;color:var(--navy);background:var(--tint);padding:4px 8px;border-radius:999px}
.b-wakaf{background:var(--tint);color:var(--navy)}
.nperm,.nrow.baru{background:var(--tint)}
.nrow:hover,.list .it:hover,.bars .b[data-bf]:hover{background:rgba(255,255,255,.65)}
.task.on{background:var(--tint);border-color:var(--biru-2)}
.task{background:rgba(255,255,255,.6);border-color:rgba(21,18,14,.08);border-radius:16px}

/* ubin Media / Multimedia */
.gpk{color:#fff;background:var(--navy);border:0;border-radius:24px;box-shadow:0 10px 26px rgba(21,18,14,.09)}
.gpk.mm{background:linear-gradient(135deg,#2E2619,#15120E)}
.gpk .wm{opacity:.09}
.gpk .t{font:600 20px/1.1 var(--text);text-transform:none;letter-spacing:-.02em}
.gpk .n{color:var(--onnavy-dim)}
.gpk .v{font:300 25px/1.1 var(--text);letter-spacing:-.03em}
.gpk .th i{border-color:var(--navy);background-color:rgba(255,255,255,.14)}
.gpk .go{color:#fff;opacity:.75}
.thumb{background-color:var(--navy);color:#fff;border-radius:14px;font:600 11.5px/1 var(--text);letter-spacing:.02em}
.thumb.img{background-color:var(--tint)}
.gcard{background:var(--glass);border:1px solid rgba(255,255,255,.85);border-radius:22px;box-shadow:var(--shadow)}
.gcard .ph0{background:var(--navy)}
.gcard .ph0 .none{color:#fff;font:600 15px/1 var(--text)}
.gcard .cnt{background:rgba(21,18,14,.8)}
.fotos button{border-radius:16px}
.fotos button span{background:linear-gradient(transparent,rgba(21,18,14,.88))}

/* detail barang */
.hero{border-radius:26px;background:var(--navy)}
.hero .cap{background:linear-gradient(transparent,rgba(21,18,14,.92))}
.hero .cap h2{font:600 22px/1.2 var(--text);letter-spacing:-.02em;color:#fff}
.tl .e:before{border-color:var(--navy-3)}
.qrbox .q,.bcbox{border-color:var(--line)}

/* dasbor */
.dhero,.lhero{background:radial-gradient(120% 150% at 100% 0%,#3B3122 0%,var(--navy) 55%,#0A0907 100%);border-radius:26px;box-shadow:0 16px 36px rgba(21,18,14,.28);padding:22px 20px 20px}
.dhero .wm,.lhero .wm{opacity:.06}
.dhero .big,.lhero .big{font:300 clamp(34px,10vw,54px)/1.05 var(--text);letter-spacing:-.04em}
.dhero .lgi b{font:500 19px/1.2 var(--text);letter-spacing:-.02em}
.kpi{padding:15px 16px}
.kpi .l{font-weight:500;color:var(--ink)}
.kpi .v{font:300 30px/1.1 var(--text);letter-spacing:-.04em;color:var(--ink)}
.kpi.go .s:after{color:var(--navy-3)}
.bars .track{height:12px;background:rgba(21,18,14,.07)}
.bars .fill{background:linear-gradient(90deg,var(--biru-2),var(--navy-3))}
.prog{height:14px;background:rgba(21,18,14,.07)}
.prog>div{background:repeating-linear-gradient(90deg,var(--navy-3) 0 4px,rgba(140,106,46,.3) 4px 7px)}
.okbox{background:var(--ok-bg)}
.pjban{background:var(--info-bg)}
.grupban{background:var(--navy);border-radius:22px;box-shadow:0 12px 28px rgba(21,18,14,.22)}
.grupban b{font:600 19px/1.1 var(--text);text-transform:none;letter-spacing:-.02em}
.choice button,.addpick button{border:1px solid rgba(21,18,14,.1);background:rgba(255,255,255,.85);border-radius:22px}
.choice button:hover,.addpick button:hover{border-color:var(--navy-3)}
.choice button b,.addpick b{font:600 17px/1.2 var(--text);text-transform:none;letter-spacing:-.02em;color:var(--ink)}
.choice button i{background:var(--navy);border-radius:50%}
.choice button.pj i{background:var(--info)}
.choice button.kb i{background:var(--ok)}

/* jendela */
.sheet-bg{background:rgba(21,18,14,.38);-webkit-backdrop-filter:blur(3px);backdrop-filter:blur(3px)}
.sheet{background:rgba(255,255,255,.94);-webkit-backdrop-filter:blur(20px);backdrop-filter:blur(20px);border-radius:28px 28px 0 0}
@media(min-width:600px){.sheet{border-radius:28px}}

/* halaman depan & masuk */
.lhero .sub{color:var(--onnavy-dim)}
.lsite{background:var(--glass);border:1px solid rgba(255,255,255,.85);border-radius:26px}
.lsite:hover{border-color:var(--navy-3)}
.lsite .nm{font:600 20px/1.15 var(--text);text-transform:none;letter-spacing:-.02em;color:var(--ink)}
.lsite .v{font:300 28px/1.1 var(--text);letter-spacing:-.04em}
.lsite .go{color:var(--navy-3)}
.lsite.foto:before{background:linear-gradient(180deg,rgba(21,18,14,.38) 0%,rgba(21,18,14,.55) 45%,rgba(21,18,14,.92) 100%)}
.lsite.foto .go{display:inline-flex;align-self:flex-start;background:var(--biru);color:var(--navy);border-radius:999px;padding:8px 14px}
.lsite.foto .saved{color:#9FE3BE}
.login{border-radius:26px}
.login .top{background:var(--navy)}
.back-link{color:var(--navy-3)}
.lab{background:rgba(255,255,255,.55);border-color:rgba(21,18,14,.08);border-radius:18px}
.preview{background:rgba(21,18,14,.06);border-radius:var(--r)}
/* angka: lebar digit sama (tidak goyang saat animasi hitung) & tidak turun baris */
.kpi .v,.dhero .big,.lhero .big,.dhero .lgi b,.gpk .v,.lsite .v{font-variant-numeric:tabular-nums}
.kpi .v{font-size:clamp(22px,6.6vw,30px);white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.gpk .v{font-size:clamp(20px,6vw,25px);white-space:nowrap}
.dhero .big,.lhero .big{white-space:nowrap;font-size:clamp(28px,9vw,54px)}
.dhero .lgi small{font-size:11.5px}
/* label cetak tetap memakai huruf ramping Oswald */
.lbl .t b{font-family:'Oswald','Arial Narrow',sans-serif}
@media (prefers-reduced-motion:reduce){
  *,*:before,*:after{animation-duration:.01ms!important;animation-delay:0s!important;animation-iteration-count:1!important;transition-duration:.01ms!important}
  .sp-let{clip-path:none}
}

/* ubin 6 divisi + Kategori Kerusakan */
.gpk.g1{background:linear-gradient(135deg,#3A2E1C,#15110B)}
.gpk.g2{background:linear-gradient(135deg,#1F2E27,#0B120E)}
.gpk.g3{background:linear-gradient(135deg,#3A1F22,#140B0C)}
.gpk.g4{background:linear-gradient(135deg,#232838,#0C0E16)}
.gpk.g5{background:linear-gradient(135deg,#4A3A22,#1A140B)}
.sp-txt{font:700 clamp(24px,7vw,44px)/1 'Oswald','Arial Narrow',sans-serif;letter-spacing:.04em;color:#fff;white-space:nowrap}
.gpick{grid-template-columns:repeat(3,minmax(0,1fr))}
.gpk.kr{background:linear-gradient(135deg,#8C6A2E,#4A3818)}
.gpk .kbr{display:flex;flex-wrap:wrap;gap:5px;margin-top:auto;padding-top:10px}
.gpk .kbr i{font-style:normal;font-size:11.5px;font-weight:600;background:rgba(255,255,255,.16);border-radius:99px;padding:3px 8px;white-space:nowrap}
@media (max-width:560px){
  .gpick{gap:8px}
  .gpk{min-height:138px;padding:13px 10px 11px;border-radius:18px}
  .gpk .t{font-size:15px;line-height:1.15;word-break:break-word;padding-right:12px}
  .gpk .n{font-size:11.5px}
  .gpk .v{font-size:18px}
  .gpk .go{right:8px;top:10px;font-size:17px}
  .gpk .th i{width:26px;height:26px;margin-left:-9px;border-radius:8px}
  .gpk .kbr i{font-size:10.5px;padding:2px 7px}
}
.kpat ol{margin:10px 0 0;padding-left:20px;display:grid;gap:8px;font-size:14px}
.kpat li b{display:block}
.kgrp{background:var(--glass,var(--card));border-radius:var(--r);box-shadow:var(--shadow);margin-bottom:12px;overflow:hidden;border:1px solid rgba(255,255,255,.85)}
.kgrp .khd{display:flex;gap:12px;align-items:flex-start;padding:14px 14px 12px;border-bottom:1px solid var(--line)}
.kgrp .khd h2{margin:0 0 3px;font-size:17px}
.kgrp .khd p{margin:0;font-size:13px;color:var(--muted);line-height:1.4}
.kgrp .kdot{flex:none;width:12px;height:12px;border-radius:50%;margin-top:5px;background:var(--warn)}
.kgrp.b .kdot{background:var(--bad)}
.kj{display:flex;gap:10px;align-items:center;width:100%;border:0;border-bottom:1px solid var(--line);background:none;padding:11px 14px;font:inherit;color:var(--ink);text-align:left;cursor:pointer;transition:background .15s}
.kj:last-child{border-bottom:0}
.kj:active{background:var(--tint)}
.kj b{display:block;font-size:14.5px}
.kj small{display:block;font-size:12.5px;color:var(--muted);line-height:1.4;margin-top:2px}
.kj .kn{flex:none;font-size:12px;font-weight:600;border-radius:99px;padding:3px 9px;background:var(--warn-bg);color:var(--warn);white-space:nowrap}
.kgrp.b .kj .kn{background:var(--bad-bg);color:var(--bad)}
.kj .kpick{flex:none;font-size:12.5px;font-weight:600;border-radius:99px;padding:6px 12px;background:var(--navy);color:#fff}
.kj mark{background:#FFE9A8;color:inherit;border-radius:3px;padding:0 1px}
.kempty{text-align:center;padding:18px 12px}
.kempty p{font-size:13.5px;color:var(--muted);margin:6px 0 0}
.klink{display:flex;align-items:center;gap:8px;width:100%;border:1px dashed var(--line);background:var(--tint);border-radius:12px;padding:9px 12px;margin:-4px 0 14px;font:600 13px/1.3 var(--text);color:var(--navy);cursor:pointer;text-align:left}
.klink svg{width:17px;height:17px;flex:none}
.ksheet .gsearch{margin-bottom:12px}
.ksheet .kgrp{box-shadow:none;border:1px solid var(--line)}
.kbelum{display:flex;gap:10px;align-items:center;flex-wrap:wrap}
/* ===== logo Al-Fatih & tampilan elegan ===== */
.lgw{display:flex;flex-direction:column;line-height:1;font-family:'Cinzel',Georgia,serif;gap:.18em;white-space:nowrap}
.lgw b{font-weight:700;letter-spacing:.06em}
.lgw small{font-size:.4em;font-weight:600;letter-spacing:.26em;color:#E3C57A}
.sp-txt{font:700 clamp(30px,9vw,52px)/1 'Cinzel',Georgia,serif}
.sp-emb{width:17%}
.sp-sub{color:#E3C57A}
.brand{height:46px;padding:6px 14px 6px 8px;gap:9px}
.brand .bt{display:flex;flex-direction:column;line-height:1;gap:3px;font-family:'Cinzel',Georgia,serif}
.brand .bt b{font-size:15px;font-weight:700;letter-spacing:.07em}
.brand .bt small{font-size:8.5px;font-weight:600;letter-spacing:.24em;color:#E3C57A}
.lhero .logo{font-size:26px;gap:12px}
.lhero .logo img{height:58px}
.login .top img{height:70px}
.login .top .lt2{font-size:28px}
.login .top .lt2,.lhero .logo{font-family:'Cinzel',Georgia,serif}
.hi em{color:#E3C57A}
.lsites{grid-template-columns:repeat(2,minmax(0,1fr))}
.lsite.bd{border:0;color:#fff;min-height:150px;justify-content:flex-start;position:relative;overflow:hidden;background:linear-gradient(140deg,#2A241B,#0F0D0A);box-shadow:0 10px 26px rgba(21,18,14,.22)}
.lsite.bd:before{content:"";position:absolute;inset:0;border-radius:inherit;border:1px solid rgba(227,197,122,.28);pointer-events:none}
.lsite.bd .eb{font-size:11px;letter-spacing:.2em;text-transform:uppercase;color:#E3C57A;font-weight:600}
.lsite.bd .nm{color:#fff;font-family:'Cinzel',Georgia,serif;font-size:19px;letter-spacing:.02em}
.lsite.bd .v{color:#fff;font-size:24px}
.lsite.bd .mini{color:rgba(255,255,255,.7)}
.lsite.bd .go{margin-top:auto;color:#E3C57A}
.lsite.bd .saved{color:#B9E6C9}
.lsite.bd .ld{color:#fff!important}
.gpick .gpk:first-child:nth-last-child(2){grid-column:1/-1}
.who{min-width:0;overflow:hidden;text-overflow:ellipsis}
.lsite.bd.opening > span:not(.ld):not(.lb){opacity:0}
.lsite.bd.all{grid-column:1/-1;background:linear-gradient(130deg,#B8924A,#7A5A22 55%,#3E2D10)}
.lsite.bd.all .eb,.lsite.bd.all .go{color:#FFF3D6}
.lsite.bd.b1{background:linear-gradient(140deg,#3A2E1C,#15110B)}
.lsite.bd.b2{background:linear-gradient(140deg,#1F2E27,#0B120E)}
.lsite.bd.b3{background:linear-gradient(140deg,#3A1F22,#140B0C)}
.lsite.bd.b4{background:linear-gradient(140deg,#232838,#0C0E16)}
.lsite.bd.b5{background:linear-gradient(140deg,#4A3A22,#1A140B)}
@media (max-width:420px){.lsite.bd{min-height:132px;padding:14px}.lsite.bd .nm{font-size:16px}.lsite.bd .v{font-size:20px}}
.gpk{box-shadow:0 10px 26px rgba(21,18,14,.18)}
.gpk:before{content:"";position:absolute;inset:0;border-radius:inherit;border:1px solid rgba(227,197,122,.22);pointer-events:none}
.gpk .v{color:#F3E3B8}
.btn.pri{background:linear-gradient(135deg,#2A241B,#15120E);border-color:#15120E}
nav.bot .ind{background:linear-gradient(135deg,#F1DFAE,#D9B867)}
nav.bot button.on{color:#15120E}
.code{background:#F3EAD3;color:#6B4F1D}
.seg button[aria-pressed=true]{background:#15120E;color:#F3E3B8}
.gpk.kr{grid-column:1/-1;min-height:120px}
@media (max-width:560px){.gpick{grid-template-columns:repeat(2,minmax(0,1fr))}.gpk .t{font-size:16px;word-break:normal;overflow-wrap:normal}}
/* ===== v4 ===== */
html,body{max-width:100%;overflow-x:clip}
header.top .who{flex:1 1 0;min-width:0;overflow:hidden;text-overflow:ellipsis}
header.top .who b{max-width:100%}
#splash{background:radial-gradient(circle at 50% 45%,#3B3122 0%,#15120E 50%,#0A0907 100%)}
.sp-sub{color:#E3C57A}
.sp-bar i{background:#E3C57A}
/* morph kartu -> lingkaran loading */
.lsite.bd{clip-path:inset(0 round 26px);transition:clip-path .55s cubic-bezier(.7,0,.2,1),opacity .35s,transform .35s}
.lsite.bd.orbing{clip-path:inset(calc(50% - 32px) calc(50% - 32px) round 32px);transform:none!important;opacity:1!important}
.lsite .orb{display:none}
.lsite.orbing .orb{display:block;position:absolute;left:50%;top:50%;width:64px;height:64px;margin:-32px 0 0 -32px;border-radius:50%;background:radial-gradient(circle at 35% 30%,#3B3122,#15120E 70%);box-shadow:inset 0 0 0 1px rgba(227,197,122,.35)}
.lsite.orbing .orb:after{content:"";position:absolute;inset:17px;border-radius:50%;border:3px solid rgba(227,197,122,.22);border-top-color:#E3C57A;animation:rot .8s linear infinite,fade .3s ease .4s both}
.lsites.picking .lsite:not(.opening){opacity:.25;transform:scale(.94)}
/* animasi layout (View Transitions) */
::view-transition-group(*){animation-duration:.45s;animation-timing-function:cubic-bezier(.2,.8,.2,1)}
::view-transition-old(root){animation:vtOut .2s ease both}
::view-transition-new(root){animation:vtIn .38s cubic-bezier(.2,.8,.2,1) both}
::view-transition-group(vt-hero){animation-duration:.6s}
@keyframes vtOut{to{opacity:0}}
@keyframes vtIn{from{opacity:0;transform:translateY(12px)}}
/* menu bawah: kapsul emas pas di belakang ikon */
nav.bot .ind{top:0!important;left:0!important;right:auto!important;bottom:auto!important;width:48px!important;height:30px!important;border-radius:15px;background:linear-gradient(135deg,#F1DFAE,#D9B867);box-shadow:0 4px 14px rgba(217,184,103,.35);transition:transform .5s var(--spring),opacity .2s}
nav.bot button{gap:7px;padding:7px 0 6px}
nav.bot button svg{transition:color .25s,transform .35s var(--spring)}
nav.bot button.on{color:#F3E3B8;font-weight:600}
nav.bot button.on svg{color:#15120E;transform:none}
@media(min-width:980px){nav.bot button{padding:10px 0 9px}}
/* v5: Poppins di seluruh app */
:root{--display:'Poppins',system-ui,-apple-system,'Segoe UI',Roboto,sans-serif;--text:'Poppins',system-ui,-apple-system,'Segoe UI',Roboto,sans-serif;--serif:'Poppins',system-ui,sans-serif}
body,button,input,select,textarea{font-family:var(--text)}
.hi em,.lhero .hi em,.dhero .hi em{font-family:'Poppins',sans-serif;font-style:italic;font-weight:600;letter-spacing:-.01em}
.lsite.bd .nm{font-family:'Poppins',sans-serif;font-weight:600;font-size:20px;letter-spacing:-.01em;text-transform:none}
nav.bot button{font-size:10px;letter-spacing:-.01em}
/* logo lebih besar & halus */
.brand img,.login .top img,.lhero .logo img,.sp-emb{image-rendering:auto}
.brand{height:58px;padding:7px 18px 7px 9px;gap:11px;border-radius:16px}
.brand .bt b{font-size:18px}
.brand .bt small{font-size:9.5px}
@media(max-width:420px){.brand{height:52px;padding:6px 13px 6px 8px;gap:9px}.brand .bt b{font-size:15.5px}.brand .bt small{font-size:8.5px}}
.lhero .logo img{height:66px}
/* landing: kartu bidang disorot seperti kartu rekap */
.lsite.bd .wm{position:absolute;right:-22px;bottom:-26px;width:118px;opacity:.13;transform:rotate(-8deg);pointer-events:none;transition:opacity .3s}
.lsite.bd .wm{mix-blend-mode:screen;opacity:.3}
.lsite.bd.all .wm{width:150px;right:-10px;bottom:-40px;opacity:.35}
.lsite.bd:after{content:"";position:absolute;inset:0;border-radius:inherit;background:radial-gradient(130% 90% at 100% 0%,rgba(227,197,122,.2),rgba(227,197,122,0) 60%);pointer-events:none}
.lsite.bd > span:not(.ld):not(.lb){position:relative;z-index:1}
.lsite.bd .v{color:#F3E3B8;font-weight:500}
.lsite.bd.all .v{color:#fff}
.lsite.bd.orbing .wm,.lsite.bd.opening .wm{opacity:0}
/* dasbor: harga tidak terpotong */
.kpis .kpi .v{font-size:clamp(19px,6vw,27px);overflow:visible;text-overflow:clip;letter-spacing:-.03em}
.dhero .lgi b{white-space:nowrap}
/* peminjaman: link WhatsApp */
a.wa{color:#1E8E4E;font-weight:600;text-decoration:none}
/* tab Kerusakan */
.rhero{margin-bottom:12px}
.rsec .khd{display:flex;gap:10px;align-items:flex-start}
.rsec .khd h2{margin:0 0 2px}
.rsec .rdesc{margin:6px 0 0;font-size:12.5px;color:var(--muted);line-height:1.45}
.rsec .kdot{width:12px;height:12px;border-radius:50%;margin-top:6px;flex:none}
.rsec.b .kdot{background:var(--bad)}
.rsec.r .kdot{background:var(--warn)}
.rtot{text-align:right;flex:none}
.rtot b{display:block;font-size:17px;white-space:nowrap}
.rtot small{font-size:11.5px;color:var(--muted);white-space:nowrap}
.rj{display:grid;grid-template-columns:repeat(auto-fill,minmax(140px,1fr));gap:7px}
.rjb{text-align:left;border:1px solid var(--line);background:var(--card);border-radius:12px;padding:8px 10px;font:inherit;color:var(--ink);cursor:pointer;display:flex;flex-direction:column;gap:2px;transition:transform .15s,background .2s}
.rjb:active{transform:scale(.97)}
.rjb span{font-weight:600;font-size:13px}
.rjb small{font-size:11px;color:var(--muted)}
.rjb.nol{opacity:.5}
.rsec.b .rjb[aria-pressed=true]{background:#7A2E26;border-color:#7A2E26;color:#fff}
.rsec.r .rjb[aria-pressed=true]{background:#8C6A2E;border-color:#8C6A2E;color:#fff}
.rjb[aria-pressed=true] small{color:rgba(255,255,255,.8)}
.rlist{margin-top:12px;border-top:1px solid var(--line)}
.rrow{display:flex;gap:10px;align-items:flex-start;width:100%;text-align:left;background:none;border:0;border-bottom:1px solid var(--line);padding:11px 2px;font:inherit;color:var(--ink);cursor:pointer}
.rrow b{display:block;font-size:14px;font-weight:600}
.rrow small{display:block;font-size:12px;color:var(--muted);margin-top:2px}
.rrow .jtags{display:flex;flex-wrap:wrap;gap:4px;margin-top:5px}
.rrow .rh{text-align:right;flex:none;max-width:48%}
.rrow .rh b{font-size:14.5px;white-space:nowrap}
.rrow .rh small{white-space:nowrap}
.rfoot{display:flex;align-items:center;gap:10px;padding:12px 2px 2px;font-weight:600}
.rfoot b{font-size:17px;white-space:nowrap}
  .lsite.bd:not(.all) .nm{margin-top:2px}
  .lsites > .lsite.bd:not(.all):last-child:nth-child(even){grid-column:1/-1}
.lgw i.inv,.brand .bt i.inv{font:600 .34em/1 'Oswald','Arial Narrow',sans-serif;font-style:normal;letter-spacing:.42em;color:#E3C57A;display:flex;align-items:center;gap:.6em;margin-bottom:.12em}
.lgw i.inv:after{content:'';flex:1;height:1px;background:linear-gradient(90deg,rgba(227,197,122,.7),transparent)}
.brand .bt i.inv{font-size:8.5px;letter-spacing:.34em;margin:0}
@media(max-width:420px){.brand .bt i.inv{font-size:7.5px}}
</style>
</head>
<body>
<div id="splash" aria-hidden="true">
  <div class="sp-logo">
    <img class="sp-emb" src="data:image/svg+xml;base64,PHN2ZyB4bWxucz0naHR0cDovL3d3dy53My5vcmcvMjAwMC9zdmcnIHdpZHRoPScxNDQnIGhlaWdodD0nMjQwJyB2aWV3Qm94PScwIDAgMTQ0IDI0MCc+PGRlZnM+PGNsaXBQYXRoIGlkPSdjJz48cGF0aCBkPSdNMCAwSDE0NFYyMTJIMTA4TDcyIDI0MEwzNiAyMTJIMFonLz48L2NsaXBQYXRoPjwvZGVmcz48aW1hZ2Ugd2lkdGg9JzE0NCcgaGVpZ2h0PScyNDAnIGNsaXAtcGF0aD0ndXJsKCNjKScgaHJlZj0nZGF0YTppbWFnZS9qcGVnO2Jhc2U2NCwvOWovNEFBUVNrWkpSZ0FCQVFBQVNBQklBQUQvNFFCQVJYaHBaZ0FBVFUwQUtnQUFBQWdBQVlkcEFBUUFBQUFCQUFBQUdnQUFBQUFBQXFBQ0FBUUFBQUFCQUFBQklLQURBQVFBQUFBQkFBQUI0QUFBQUFELzdRQTRVR2h2ZEc5emFHOXdJRE11TUFBNFFrbE5CQVFBQUFBQUFBQTRRa2xOQkNVQUFBQUFBQkRVSFl6Wmp3Q3lCT21BQ1pqcytFSisvK0lCN0VsRFExOVFVazlHU1V4RkFBRUJBQUFCM0dGd2NHd0VNQUFBYlc1MGNsSkhRaUJZV1ZvZ0Irb0FEQUFRQUJRQUN3QXhZV056Y0VGUVVFd0FBQUFBUVZCUVRBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFQYldBQUVBQUFBQTB5MWhjSEJzQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBSlpHVnpZd0FBQVBBQUFBQWtZM0J5ZEFBQUFSUUFBQUJRZDNSd2RBQUFBV1FBQUFBVWNsaFpXZ0FBQVhnQUFBQVVaMWhaV2dBQUFZd0FBQUFVWWxoWldnQUFBYUFBQUFBVWNsUlNRd0FBQWJRQUFBQW9ZbFJTUXdBQUFiUUFBQUFvWjFSU1F3QUFBYlFBQUFBb2JXeDFZd0FBQUFBQUFBQUJBQUFBREdWdVZWTUFBQUFJQUFBQUhBQnpBRklBUndCQ2JXeDFZd0FBQUFBQUFBQUJBQUFBREdWdVZWTUFBQUEwQUFBQUhBQkRBRzhBY0FCNUFISUFhUUJuQUdnQWRBQWdBRUVBY0FCd0FHd0FaUUFnQUVrQWJnQmpBQzRBTEFBZ0FESUFNQUF5QURaWVdWb2dBQUFBQUFBQTl0WUFBUUFBQUFEVExWaFpXaUFBQUFBQUFBQnZvZ0FBT1BVQUFBT1FXRmxhSUFBQUFBQUFBR0taQUFDM2hRQUFHTnBZV1ZvZ0FBQUFBQUFBSktBQUFBK0VBQUMyejNCaGNtRUFBQUFBQUFRQUFBQUNabVlBQVBLbkFBQU5XUUFBRTlBQUFBcGJBQUFBQUFBQUFBRC93QUFSQ0FIZ0FTQURBU0lBQWhFQkF4RUIvOFFBSHdBQUFRVUJBUUVCQVFFQUFBQUFBQUFBQUFFQ0F3UUZCZ2NJQ1FvTC84UUF0UkFBQWdFREF3SUVBd1VGQkFRQUFBRjlBUUlEQUFRUkJSSWhNVUVHRTFGaEJ5SnhGREtCa2FFSUkwS3h3UlZTMGZBa00ySnlnZ2tLRmhjWUdSb2xKaWNvS1NvME5UWTNPRGs2UTBSRlJrZElTVXBUVkZWV1YxaFpXbU5rWldabmFHbHFjM1IxZG5kNGVYcURoSVdHaDRpSmlwS1RsSldXbDVpWm1xS2pwS1dtcDZpcHFyS3p0TFcydDdpNXVzTER4TVhHeDhqSnl0TFQxTlhXMTlqWjJ1SGk0K1RsNXVmbzZlcng4dlAwOWZiMytQbjYvOFFBSHdFQUF3RUJBUUVCQVFFQkFRQUFBQUFBQUFFQ0F3UUZCZ2NJQ1FvTC84UUF0UkVBQWdFQ0JBUURCQWNGQkFRQUFRSjNBQUVDQXhFRUJTRXhCaEpCVVFkaGNSTWlNb0VJRkVLUm9iSEJDU016VXZBVlluTFJDaFlrTk9FbDhSY1lHUm9tSnlncEtqVTJOemc1T2tORVJVWkhTRWxLVTFSVlZsZFlXVnBqWkdWbVoyaHBhbk4wZFhaM2VIbDZnb09FaFlhSGlJbUtrcE9VbFphWG1KbWFvcU9rcGFhbnFLbXFzck8wdGJhM3VMbTZ3c1BFeGNiSHlNbkswdFBVMWRiWDJObmE0dVBrNWVibjZPbnE4dlAwOWZiMytQbjYvOXNBUXdBQkFRRUJBUUVDQVFFQ0F3SUNBZ01FQXdNREF3UUZCQVFFQkFRRkJnVUZCUVVGQlFZR0JnWUdCZ1lHQndjSEJ3Y0hDUWtKQ1FrS0Nnb0tDZ29LQ2dvSy85c0FRd0VCQWdJQ0FnSUVBZ0lFQ2djR0J3b0tDZ29LQ2dvS0Nnb0tDZ29LQ2dvS0Nnb0tDZ29LQ2dvS0Nnb0tDZ29LQ2dvS0Nnb0tDZ29LQ2dvS0Nnb0tDZ29LLzkwQUJBQVMvOW9BREFNQkFBSVJBeEVBUHdEOFRmOEFnc3Avd1UyLzRLSWZDZjhBNEttL0hiNGNmRFA0MitOTkIwRFJ2RnQ5YldPbjJPdFhjRnRiUW9SdGppaVNRS2lMMkFHSy9NLy9BSWU4ZjhGU3YramcvSC8vQUlQNzcvNDdYcGYvQUFYVi93Q1V3UDdSSC9ZNmFoLzZFSy9KNmczV3graTMvRDNqL2dxVi93QkhCK1AvQVB3ZjMzL3gyai9oN3gvd1ZLLzZPRDhmL3dEZy92di9BSTdYNTAwVURQMFcvd0NIdkgvQlVyL280UHgvL3dDRCsrLytPMGY4UGVQK0NwWC9BRWNINC84QS9CL2ZmL0hhL09taWdEOUZ2K0h2SC9CVXIvbzRQeC8vQU9EKysvOEFqdEgvQUE5NC93Q0NwWC9Sd2ZqL0FQOEFCL2ZmL0hhL09taWdEOUZ2K0h2SC9CVXIvbzRQeC84QStEKysvd0RqdEgvRDNqL2dxVi8wY0g0Ly93REIvZmYvQUIydnpwb29BL1JiL2g3eC93QUZTdjhBbzRQeC93RCtEKysvK08wZjhQZVArQ3BYL1J3ZmovOEE4SDk5L3dESGEvT21pZ0Q5RnY4QWg3eC93VksvNk9EOGYvOEFnL3Z2L2p0SC9EM2ovZ3FWL3dCSEIrUC9BUHdmMzMveDJ2enBvb0EvUmIvaDd4L3dWSy82T0Q4Zi93RGcvdnYvQUk3Ui93QVBlUDhBZ3FWLzBjSDQvd0QvQUFmMzMveDJ2enBvb0EvUmIvaDd4L3dWSy82T0Q4Zi9BUGcvdnY4QTQ3Ui93OTQvNEtsZjlIQitQLzhBd2YzMy93QWRyODZhS0FQMFcvNGU4ZjhBQlVyL0FLT0Q4ZjhBL2cvdnYvanRIL0Qzai9ncVYvMGNINC8vQVBCL2ZmOEF4MnZ6cG9vQS9SYi9BSWU4ZjhGU3YramcvSC8vQUlQNzcvNDdSL3c5NC80S2xmOEFSd2ZqL3dEOEg5OS84ZHI4NmFLQVAwVy80ZThmOEZTditqZy9ILzhBNFA3Ny93Q08wZjhBRDNqL0FJS2xmOUhCK1A4QS93QUg5OS84ZHI4NmFLQVAwVy80ZThmOEZTditqZy9IL3dENFA3Ny9BT08wZjhQZVArQ3BYL1J3ZmovL0FNSDk5LzhBSGEvT21pZ0Q5RnYrSHZIL0FBVksvd0NqZy9IL0FQNFA3Ny80N1Ivdzk0LzRLbGY5SEIrUC93RHdmMzMvQU1kcjg2YUtBUDBXL3dDSHZIL0JVci9vNFB4Ly93Q0QrKy8rTzBmOFBlUCtDcFgvQUVjSDQvOEEvQi9mZi9IYS9PbWlnRDlGditIdkgvQlVyL280UHgvL0FPRCsrLzhBanRIL0FBOTQvd0NDcFgvUndmai9BUDhBQi9mZi9IYS9PbWlnRDlGditIdkgvQlVyL280UHgvOEErRCsrL3dEanRIL0Qzai9ncVYvMGNINC8vd0RCL2ZmL0FCMnZ6cG9vQS9SYi9oN3gvd0FGU3Y4QW80UHgvd0QrRCsrLytPMSttSC9CR3Y4QTRLYS84RkVQaXovd1ZPK0JQdzQrSm54dDhhYTlvR3NlTGJLMnY5T3Z0YXU1N2E1aGNuZEhMRThoVjBQY0VFVi9Oelg2eC84QUJDai9BSlRCZnM4ZjlqbllmemFnVDJQLzBQNWFQK0M2di9LWUg5b2ovc2ROUS84QVFoWDVQVitzUC9CZFgvbE1EKzBSL3dCanBxSC9BS0VLL0o2ZzNDaWlpZ1lVVVVVQUZGRkZBQlJSUlFBVVVVVUFGRkZGQUJSUlJRQVVVVVVBRkZGRkFCUlJSUUFVVVVVQUZGRkZBQlJSUlFBVVVVVUFGRkZGQUJSUlJRQVYrc2YvQUFRby93Q1V3WDdQSC9ZNTJIODJyOG5LL1dQL0FJSVVmOHBndjJlUCt4enNQNXRRSjdILzBmNWFQK0M2di9LWUg5b2ovc2ROUS84QVFoWDVQVitzUC9CZFgvbE1EKzBSL3dCanBxSC9BS0VLL0o2ZzNXd1VVVVVEQ2lpaWdBb29vb0FLS3U2YnAxN3ErbzIrazZiR1pyaTZrU0dKRjZzN2tLcWozSklGZjBJL3R2OEEvQnRmKzNyK3lMNExqK0p2Z2lHMitLR2dSMmtWeGZmMkZISXVvV2JQR0dsV1N4Zk1raVJzU044SmZnYmlGNXg0bUt6TEFZR3JUbzR5cW9PZCtXN3RlMy9EblRUbzFLcWJweHZZL25ob3FXZUNlMW5lMXVVYU9XSmlyb3dJWldVNElJUElJUEJCcUt2Yk9jS0tLVVVDRW9yOVl2aE4vd0FFYy8ycy9pLyt5anFIN1QzaCt5V0tSRkZ6cGVnU3FWdjlTc1ZCTXR4RU9pbm9ZbzJHNlVaSzQrWGQrVWR6YlhGbmNTV2Q1RzBVMFRGSFJ3VlpXVTRLc0R5Q0R3UWE4UENabmwrUHFWYVdDcktjcWJ0Skozcy9QK3Z5T2lkS3JUU2RTTnI3RU5GRkZlNGM0VVVVVUFGRkZGQUJSUlJRQVVVVmFzYkc5MU85aDAzVG9YdUxpNGRZNG9vbEx1N3NjS3FxTWxtSjRBSEpwWFMxWUZXaXY2VC9BTmg3L2cxMy93Q0NoUDdXL2dLNCtLWHhCRmw4TE5HYXhtdXRQZzF4WGZVNzEwalpvVUZraERRSks0Qzc1MlFnSGNGYmdIK2NEVk5Qdk5KdjV0TDFHSXczTnRJOFVzYmRVZEdLc3A5d1FSWEZSeE9IeEYvcTgxSzNiVTBsQ2NIYWFzWjlGRkZkeG1GRkZGQUJSUlJRQVYrc2YvQkNqL2xNRit6eC93QmpuWWZ6YXZ5Y3I5WS8rQ0ZIL0tZTDluai9BTEhPdy9tMUFuc2YvOUwrV2ovZ3VyL3ltQi9hSS83SFRVUC9BRUlWK1QxZnJEL3dYVi81VEEvdEVmOEFZNmFoL3dDaEN2eWVvTjBGRkZGQXdvb29vQUtLS0tBUHJIOWd6d3BiK08vMjRQZzk0TnV4bUhVL0dtaFc3ZzlDcjM4SUkvRVYvc2dmRXFhM3RuYU4zV015eUZJd1dBTE55UXErcHdEd1BTdjhjci9nbjk0bHRQQnY3ZFB3YzhXWDUydzZkNHowTzRjK2dqdm9UWDkwUC9CelA4YnRZOFdmOEU5SWRZOEdYMCtuNmhvbmpIU3I5Ym0wbGFLV0xDM01Lc2p4a01wRFNyZ2dpdjVaNDl3VWMxemZMOHJjK1hudWsrMTJ0VDduS2FqdzlDdGlMWHNjbi93VjIvNEl1L0JUOXNLejFENHIvQ0cwdFBCM3hPUVBNYnVGQkZhYXErUDlYZklnd0pHUFM0VWJnZnY3aDAvZ1ArSi93citJUHdZOGU2bjhNZmlmcGMyajY1cEVwaHViV2RjTXJEb1Flakt3NVZsSkRBZ2pJcitsUC9nbWwvd1gxK0kybGFycC93QUEvd0J1clZXMXpRcnNyYjJQaXE0eTE3Wk9lRVM5WWY2K0VuQU1wL2VKMVlzTTQrL2YrQ3RYL0JQYnczKzJMOE5wZmlmOE00WXYrRTgwSzFNMm56dzQvd0NKamJLQy93QmxkZ2NOdUJMUXR6aGpqb1RYejJVNTFtM0JPWjArSCtKNTgxQ2VsT3B1bDVYZlR1bnJIMFBYeE9FdzJhWVo0ekFhVFc4ZjYvcG44T1hseWVsZnF0L3dTQytEWDdOUHhvL2FsdE5FL2FDMUdNWE5zRm4wVFI3bFF0cnFkMnBKOHVTUW5CS1lETENSKzlQSE9DcC9LKzdodUxTNGV6dWthS1dGaWpvNEtzcktjRUVIa0VIZ2cxSnBsOWU2VnFFT3FhWk05dmMyenJMRkxFeFIwa1E3bFpXR0NHVWpJSTVCcitzTWZocFl6QlZNTlRxT0RrcmN5M1g5ZjB6ODJoSlU2aW0xZXgvcWZlRmRHbnRyYUtKVjJLaWhWQ2pBQUhRQURvQml2NUNmK0RoejREZnNqL0RiNGxhVDQvOEFoN3FNZW0vRTN4QzVtMXZRckpGYUdhQmd4Ri9QdElGdk03WUdNSHpSODJBUVdQclB3TS80T0YvaWg0UC9BR0ZOYnNmR3ZoRzU4US9FM1FHdDlMMDd4Q1lTMmx5cGNLL2wzT29zTUJibUlKeEdNQ2M4NUdHei9NTjhSdmlQNDQrTDNqalZQaVg4U3RUbjFqWGRadUh1cnk4dVdMeVN5dWNra25vQjBWUmdBWUFBQXIrVmVET0I4MHlqUGFtWlltdHlSamVOb3Y0NzkvN3V0OWRibjJXUHpDald3cW94amR2WDBPSm9vb3Ird1Q0WUtLS0tBQ2lpaWdBb29yZDhMK0dkZThhZUpMRHdoNFd0WHZ0VDFTNGp0YlczaUdYbG1sWUlpS1BWbUlGUktVWVJjNU95UTBtM1pIcXY3T2Y3T1B4Zy9hdStMV21mQlA0RzZQSnJPdjZveENScmhZNG8xKy9OUElmbGlpakhMTzNIWVpKQXIvUTIvd0NDVkgvQkdIOW5iOWdpMjA3eHI0bHRyZnhwOFQyVlpKdGR1WWcwVms1SHpSNmRFK1JFcThqemlQTWJybFI4bzRyL0FJSm0vc1hmQkgvZ2w3K3pWYzZ4NHh1N05mRjk5Wi8yajR1MTJabEVjS3hKNWpXMFVoQTIyMXNNOVB2dGxqMVVEK2JQL2dwNy93QUY1dmpaKzAzNGcxVDRTL3NzNm5lZUN2aHhHWHQydWJWakJxV3JwME1rMHFrUEJDdys3Q2hCS241eVNkby96Z3pYUHVMUEZQaUtmRDNDTXZZNWZSZjd5cnF2YWVWMXEwL3N4VzYxazB0Ris0VU1EZ01nd2F4ZVpMbXJTWHV4N2YxMWZUb2Y2aFh3SDhUK0cvRjBUeitITlN0dFVTMW5OcmNQYXpKTUk1a3h2aWN4a2hYVUVibFBJeU05YS94aHYyL2ZDTnQ0Qi9ibytNdmdpeVhiQnBYamZYN2FOZU9FajFDY0tPUFFWL29zZjhHanRnM2h6L2dtQlphbHFibnpOZThXNnhmZ3ZrbGxCaHQ4a25ya3dubXY4N0wvQUlLR2VKN1R4ciszdjhhL0Z0Z1EwR28rT3ZFRThaSFFvK296bFQrVmYyand0Z3FXVzRXcGwxT2ZON044dC9RL0w4eG5LdFZWZHEzTXJueDVSUlJYNmlmUEJSUlJRQVVVVVVBRmZySC9BTUVLUCtVd1g3UEgvWTUySDgycjhuSy9XUDhBNElVZjhwZ3YyZVAreHpzUDV0UUo3SC8vMC81YVArQzZ2L0tZSDlvai9zZE5RLzhBUWhYNVBWK3NQL0JkWC9sTUQrMFIvd0JqcHFIL0FLRUsvSjZnM1d3VVVVVURDaWlpZ0Fvb29vQTZId2o0aXV2Qi9pdlRQRmxqL3I5THU0YnVQL2Zna1dSZjFXdjd1LzhBZ29CNFpQN1ZmL0JPYnhSZmVEbk40TlYwQzI4UTZlQnlaUElWTDFRQi9lWkZaY2V2RmZ3UjEvYlIvd0FFUlAyaE5MK1AzN0dhL0NQWGlzdXIvRDl6cFZ4RTV5WmRPdU56MnprZjNkcGVJLzdudlg4eWVKVkN0aHFHQzRpdzZ1OFBVVGZvMnYxU1h6UHVNbG5HYzZ1RG45dGZpZnhQcHlneC9ubXY2OS8rQ0pIN1krcC9GLzRJM243UG5qcThlNTF2d0txR3hsa2JjOHVseW5iR3BKNUp0My9kK3lsUFN2NTEvd0J2MzlsL1YvMlEvd0JxUHhKOEtibUp4cFVrN1gyalRGU0Zsc0xoaThPQ2VwajVqYkg4U212Ui93RGdsWDhXYjM0VC90dCtFWklwZkx0UEVEeTZOZHIwRFIzYVlUUHVzcW93K2xmVzhYWmZnK0tPRTZsYWhaKzc3U0Q4MHIvaXJwK3B3WmZWcVlESHFNdS9LejZDL3dDQzFmN0xOcDhHZjJoWWZqTjRRdFZ0OUI4ZWlTNGtTTUFKRnFVV1B0Q2dEZ0NVRlpRUFV0WHdsK3gvK3lMOFJQMnZ2aWRINEs4SGo3SnAxb1VsMVRVNUJtS3pnWTR5Ui9GSTJDSTBISlBvQVRYOU9mOEF3V0MrRzhYeFEvWXYxblY0RkRYZmhPNnQ5WGk0eWRpdDVNd0gvYk9Vc2Y4QWRyK1d6OWx6OXFING1mc28vRTYzK0ludzZ1QzBaeEhmMkVoUDJlOXQ4L05GSXZyM1J3TXFlUjNGZlBjSFp0bW1iOEUvN0hKUEVVMDRKeTJ1bDdyZi9iclhsZmZxZFdZNGFqaHN6dFZYdVBYVCt1NS9kSCt6Yit4Lyt6aDRIK0I3L3N3dytIcmUrOEszOXUwR29RM1NLOGw2N2diNTVuQUJNcFB6S3d3VUlHM0dCWDhxUC9CVmovZ2t6OFJ2K0NmUGpHTHh0NGFFMnRmQzd4RGNGTkoxWWpjOXJLMldGamVFREN6S29KUjhCWlZHUmdobEg5SW43UGYvQUFVRi9aeThVL0FpNC9hWXZ0YmkwelE5SmozYW5ET1I5cHRKOGY4QUhzMFk1ZVJ6eEVGenZ5Q08rUDVlditDbVAvQlQzNHRmOEZCL2lERmIzTHphTjRBMEdWeG9laEsveXJuajdWYzdlSkxseDFKeUVIeXJ4a3QrZGVIdFBpdU9iNGg0eTZoZCswNTcvRjVmM3Z3dDhqcXpPV0U5aEhsMzZXN2Y1SDVjc05wd2FTbkhjVGswbUNPdGYyb2ZCQ1VVVVVBRkZGRkFCWDdrZjhFVWZnMXBFdnhUMUQ5cGp4Wkdra1BoVS9aZEpWeGtmYjVreTh3OTRZajhwL3ZPRDFGZmh2WDlZWC9CUFQ0ZFFlQXYyVVBDMXZFdUxqVjRuMVM0UGN2ZE1TdjVSaEIrRmZqUEhtT2xoT0g2bEdtN09yN255ZS80YWZNK3N5YWo3WEd4bTFwSFgvSTh0LzRMYi90eGVJSi9CZWwvc3MrRkxwb2wxcFYxTFdtVnp1YTJSaUxlM1A4QXN1Nm1SaDMycjJOZnpKeEJtYmFvTE0zQUE2a25waXZxMzl1WHh2Y2VQdjJydkd1c3pPV2p0OVFheGhCT1FzZG9CQUFQYktFL1UxOUJmOEVzZjJTYno5cHI5cFBUTlcxeTMzK0ZmQ2MwV282azdENUpYamJkQmJlNWtkY3NQN2dPZW9xY2t3Mlc4R2NJeHF6U2pHRWVlWG5KcS8zN1JYeVFZeXJpTTB6TnFPcmJzdlJmMWMvdXkvWVY4ZDZmL3dBRTNQOEFnazdwOTU0a0t4dDRCOEdYT3MzcWZkM1g4c1QzYlI1SGRwNVJHRDE2Vi9tWTYvcldvK0pkY3ZmRWVzU0dhODFDZVM1bmM5V2ttWXU1UDFZazEvWUQvd0FGOHYydzRmaDkremhvL3dDeVA0U3UxWFYvRzBpWDJycEdmbWkwdTBiTWFNQWZsKzBUcU1EdXNaN0d2NDU2K004TGxtV0t5bkVaN21meFlpbzVSWGFOM2I3M2Y1V08vUG5ScDRpT0ZvZllTVDlRb29vcittejRRS0tLS0FDaWlpZ0FyOVkvK0NGSC9LWUw5bmovQUxIT3cvbTFmazVYNngvOEVLUCtVd1g3UEgvWTUySDgyb0U5ai8vVS9sby80THEvOHBnZjJpUCt4MDFEL3dCQ0ZmazlYNncvOEYxZitVd1A3UkgvQUdPbW9mOEFvUXI4bnFEZGJCUlJSUU1LS0tLQUNpaWlnQXI5QVA4QWdteCsyZGYvQUxFWDdUV2xmRXE5TWsvaHJVY2FkcjlxaFA3eXlsWVprQzlDOERZbFQxd1YvaU5mbi9SWG1ZM0I0Zk1NSlV3T0tqZUUwMDE1TTNwVlowYWlxMDNaby92Ny93Q0NrbjdCL2dQL0FJS0pmczg2YjRsK0hWMWF2NGlzYllhajRaMWhHQmd1SVoxRW5rUElNNWduR0NEenNmQjZiZ2Y0cC9BWGcveC8rei8rMWg0WjhLL0VYVEo5RjF6UVBFV25pNXRybGRqb1Z1WStjOUNyTHlyQWtFY2drVit5di9CR1QvZ3JKWmZBb1czN0pIN1N0OXQ4RlgweEdpYXRNY2pTWjVXNWdtUGEwa1k1M2Y4QUxKam43cE9QSWY4QWdxdnA2NnovQU1GY3RMMDJ5WlpVdTV2RGFvNm5jckk1and3SXlDQ3B5Q09vcitZT0ZzUG5QRG1ZWW5oUE1mZncvSk9kT1QvbDZxL3oxWFI2clJuM2VQbmhjYlJoajZPazdwU1huL1d4KzYzN1VOcEQ0cy9aejhmYUJjZk10M29WK01lNGdkaCtvcitGQ0lrSEpyKzVqNHQ2d2grRi9pc013QUdrYWdNWi93Q25lU3Y0YXR5R1BwZzF6K0VpbERCWTJrOWxLUDRwL3dDUmZFS1RxVTVlVE5KTCs1aXM1Tk9pbmRiZVpsZDRneENNeVpDc3k1d1N1NDRKSEdUaXYzOS80SkwvQVBCTHo0T2Z0VGZDclZ2alArMFJEZVhXbjNkMUpZYVJhMmx5MXJnUUFlYmNzeWNzZDUySUQ4dnlra0d2NThZWVpybVpMZTNVdkpJUXFxT3BKT0FCOVRYOTB2N1Azam40SWY4QUJQOEEvWmsrSEh3MStOWGlHejhOdlBhdzI0YTVMQVMzMHlpYTRQeXFjS3NraERPMkZIR1NLKzg4UWMyeCtYWlhUd3VUdHF2VmxaY3F2SzBWZVZyYTlsNkhqNVJRcFZxMHFtSXR5eFhYYlUvR2o5dkQvZ2hUOFJQZ2I0Y3ZmaTUreTdlM1BqTHc1WW9acnpTNWxIOXFXc2E4czhmbGdMY29vNU8xUTRIOEo1TmZ6NXpaeU1qQnIvVVc4RmVJYkhWYktIVWRMdUk3aTNuUlpJcG9tRHBJakRLc3JLU0dCSFFqaXY0MVArQzcvd0N3bG9QN04veGwwMzlvRDRXV0tXWGhUNGdQS2JpMmhHMkswMVdQNTVsUlJ3cVRxZk5VRGdOdkE0d0srRDRCNDZ4ZVo0bit3ODhkNmx2ZGxzM2JlTXZQcyt2WFU5TE5jdHAwb3ZFNGJicXY4ajhEYUtLSy9ybytBQ3BZWUpyaVZZTGRHa2R5RlZWQkpKUEFBQTZrbnBVVmZzWit4WCt6YkI4TXYyWVBHUDhBd1VJK0pGb2txNk5aM0VYaFMzblhLdGVnK1NMd2c4SHk1bVZJcy94QmoyRmVMajhkU3dGRDJ0VGR0UlM3eWJzbC9YVFU2Nk5HVmFmTEhwcS9KSS9IdTlzN3JUN21XeHZvMmhtaFpra2pjWVpXVTRLa0hrRUhnZzEvYkQ4QzlBZzBuNFFlRU5PdFVDTERvMWdvQTZmOGU2R3Y0bnJxNnVidTZsdmJxUXlUU3N6dTdISlptSkxFbnVTVHpYOTNmd2lzeHFYd3k4TDZxU0NialNyR1U3UmdmUGJ4c2NlM05mem40bjFYVHdXRVRlbk5LLzNJKzk0Y2lwVmFyOGtmeURmRDM0QWVLZjJydjJ1OVkrRitnM2NWbFBmNnBxTnpjWE0rU3NjTVV6dks0QTVac0g1Vjdudlg5VXZoSlAyZi93RGdtbit6VFBxcEgyWFI5RVhlek50KzE2bmZPUGxHZU44c3JEQUhSRkhaUlg4K1A3T254TitIdjdMSC9CUlR4dDR1K0t0MjFqcE9qejYvRmxVTHlPN3l0NVVVYURxejVBR1NCM0pBcjV1L2JPL2JQOGYvQUxZWGo4YXhyQU9uZUhkT1psMHJTa2JLUUllREpJZU44emdEYzNib09PdmRudVI1bnhabW1Hd0U1Y3VCakNNcFcwNW0raTd1M3lpbjNPYkNZdWhsOUdwV2lyMVcybDVJOGwvYUsrUG5qajlwMzR4NjM4YXZpUk1KTlMxaWJlSTFQN3VDRlJ0aGdqSFpJMEFVZXZVOGsxNFVjQWtDaHV0Slg5SFVLRkxEVVk0ZWhHMFlwSkpiSkxaSHdzNVNuTnptN3RoUlJSWFVaQlJSUlFBVVVVVUFGZnJIL3dBRUtQOEFsTUYrengvMk9kaC9OcS9KeXYxai93Q0NGSC9LWUw5bmovc2M3RCtiVUNleC85WCtXai9ndXIveW1CL2FJLzdIVFVQL0FFSVYrVDFmckQvd1hWLzVUQS90RWY4QVk2YWgvd0NoQ3Z5ZW9Od29vb29HRkZGRkFCUlJSUUFVVVVVQUZmYXY3RWtIaUw0cGZ0Zy9EeXgxeTZ1TlJhd3ZJbVJwM2FVeDI5Z2pUS2dMRWtJZ1Q1UjBBNEFyNHFyOW92OEFnaWQ4SzVmRmZ4ejhWL0V5YUxmQjRXME4wUnNaQ3ozMGdqVG4xOHRaSytLNGp4VU1Ga1dMeFV1a0pXOVdyTDhXZXJnYWJxNHVuVFhkZmhxZnNWKzBYNG5HaC9BcnhycWprSUlkR3ZUbi9laFlEK2RmeHBLY2l2Nmp2K0NpZmpkZkIvN01QaWVCaVZrMVR5ZE9qK3MwaTd2L0FDR3JWL0xqZ0ROZmpuaGZoWFN5aXZpR3ZpbitTWCtaOUxuMCthdlRoMlI5MWY4QUJPVDRJUmZIUDlyRHczbytxd21iU2RHbC90ZS80eXZsV2hESWpkc1NTN0V3ZW9KcjZPLzRMSmZHbHZpWisxTkg0Q3M1dDlsNE1zSTdQYURrZmFiajk5T2V1TWdGRVA4QXUxOXdmOEUydmgzbzM3TEg3TE92ZnRGL0VNQzJ1dGF0VzFSdk1HQ2xoYXF6Vzhmcm1WaVh3T3U1ZTlmenUrUFBHbXNmRW54M3JQai9BTVJTR1crMXE4bXZaMlBQenpPWEkrZ3pnZTFmUlpiVVdlY1lZak1JNjBzTkgyY1gzbkw0MnZTMWptcjAzaE10aFFscEtiNW42ZFA4ejk4LytDSi8vQlNHNytGdmphdy9aSytNdW9GL0RXc3ppTFFieWR1TEM4a1BGc3pNZUxlWmpoZXlPZlJqajl1ditDM3Z3MnRQaVYvd1RjOFdhcXk1dVBDZDNZYXpBZTRLM0MyOGc5djNjN0UvU3Y0S1J2aGtXYUZpanFReXNEZ2dqb1FleEZmMVdhVC9BTUZBTFA4QWFwLzRJcGZGVHc3OFFMNVc4Y2VFTk1zOUwxSU8zN3k4aW12SUk3UzdBNmt1QnRrSS9qVWs5Ulh4M0UvREx3dkVlQjRreXVOcjFZS29sNXlTNXZucy92N25UZ3NiN1RDVk1KWC9BSlhiN3R2OGorVWVpZ0RIRkZmMU9mQ25aL0Rud1ByWHhOK0lHaC9Ebnc1R1piL1g5UXR0T3RrSFV5M1VxeElQellWL1duL3dXMzhMNkIrekgvd1Q0OEovcysrQlVGdHB3djhBVHRIUll4Z05GWXd2TTdIMTh5UkE3SHFXT1QxcjhSZitDTEhnTzMrSVAvQlM3NFkyRjRvZUxUYnlmVkNDTTgyTnRMTW41T3FtdjNPLzRPWWJhZUw0SWZENlJmOEFWdjRodU4zcGtXclkvclg4NmNRWXoyM0cyVTVTMzdxdk4rdXR2dTVmeFB1TURTNWNxeE9KNjdmMTk1L0hJZVJpdjd1ZjJNOVVqOGFmc24vRG54T2pGL1AwQ3lWajErYUdNUk4vNDhoQnIrRWV2N0x2K0NKSGppVDRnL3NTVzNocVZ0OC9oVFZidlRzSHRGSVJkUjUvNyt0K1ZlUjRzVUpTNGVwNHlQMkpxL3BKTmZuWTdPR3AyeHNxWGRma2Z6dy84RlVmaHpkZkRmOEFiaDhaUVNSK1hCckRRYXJCMkJTNmlVc1I5SkE0L0N2end5UjByK2tUL2c0QStDVjdZNnA0RytQMWpDVGJUUlM2RmVPQjkyU01tNHQ4bi9hVnBRUDkydjV1cS9WT0RNeWptdkRPRHhjWHJ5cUw5WSs2L3dBajV2TktMdytZVmFkdXQvdjFDaWlpdjA0K2ZDaWlpZ0Fvb29vQUtLS0tBQ3Yxai80SVVmOEFLWUw5bmovc2M3RCtiVitUbGZySC93QUVLUDhBbE1GK3p4LzJPZGgvTnFCUFkvL1cvbG8vNExxLzhwZ2YyaVAreDAxRC93QkNGZms5WDZ3LzhGMWYrVXdQN1JIL0FHT21vZjhBb1FyOG5xRGRiQlJSUlFNS0tLS0FDaWlpZ0Fvb29vQVVESnIrMnY4QTRJOS9zcHlmQnovZ25KYi9BQlExeTA4aldQaVpkemF0dmRjT0xDSE52WmovQUhXQ3lTcjZoODEvSloreHYrelQ0cS9iQy9hZjhGZnMyK0RzcmRlSzlUaHRaSmNFaUMyQjMzTTdZN1JRcTduNlk3MS9weGZISHdoNFk4QitBZEwrSEhneUVXK2s2RFlRYWRaUktCaExlMWlXR0pjRGpoRkFyK1ZmRkhOSlVzRFJ5aWk5YWo1cGY0WTdMNXY4ajcvSUtITldsaUgwMFhxLytCK1ovRFIvd1dSOFdycE5qNGMrR2F0bVc3dXB0UWtYMGpoWHlrUDRzN2ZsWDUwL3NUZnMxWFg3UVh4VGdtMXFKaDRaMGFSTGpVcFNQbGt3Y3BicWU1a0l3M291VDZWOW5mdGVmRHJ4eCszQiszcDRrMEx3Q2hYdzk0VWVQU2JqVW1HYmVCYmZQbkVNT0dkcFdjS2dPVGpQVG12MEY4TmVFdmh2K3k5OEozc05MQzJXa2FKYnZjWE03WTN5bFJsNVpEL0ZJNUdBUG9CeGl1YWViLzZ1OEw0Zko4RHJpYWtkbHZGejF1L1BXeVh6T3RZZFkzTVo0bXQvRGkvdnQrbmMrWGYrQ3FQeDhpOE5mREhTZjJmZkRUSkUrc2hiaTdTUEMrWFpXNXhGR0FPZ2R4MDlFcjhBMGJhYzE2eDhiUGlqclh4dCtKdXEvRWpXaVZhK2xQa3hFbGhEQW5FVVkvM1Z4bjN5YThrcjl6NFl5YU9SWk5Td1QrUGVUN3llci95K1I4bG1XTCt1NHFWWmJiTDBSYTg1ZlEvNS9HdExUL0VXc2FWWTMybDZiZFRRVzJweExEZHhJNUNUUm82eXFzZ0dBd1YxVmdEM0FOWWRGZmYyVDNQRDYzSGtwamdjMHludkc4YmJaRktuMFBIWG4rVk1waVAyKy80TjVmc1gvRHpudzE5c3p1L3NmV2ZLeDAzL0FHTit2dHQzVis1bi9CeWI0RG4xbjlqSFJQR05zaFlhSDRvdG5rSS9oUzVnbml5ZmJkdEgxcitkYi9naC93Q01ZZkJuL0JUdjRZejNMYlUxRzV1OU9QT01tNnRKbzFINHNRSy90RC80SzIvQjJYNHovd0RCUFQ0bytGN1dFelhkbnBMYXRBb0dTWk5OZGJ2ajMyeHQrZGZ4VHhqaXY3TjhSc3N4azlJdFFYeWNwUmY1bjZwbGxOMThqcjBvNzZ2OEV6L05icitpci9nM3ErTVg5a2ZHWHhqOEE5U2t4QjRqMDlOVXRFSi81ZWJCaXNnWDNhR1VrLzdudFg4NnVjODE5Ti9zZS9IZTgvWm8vYWE4Ri9HMjBjK1hvV3BSU1hTalB6MmttWXJsRGpzMFRzSy9wYmlyS25uWER1THkxTDNwUmZML0FJbHJIOFVqNFRMc1I5VngxS3U5azlmVHFmM0Evd0RCUmY4QVpwZjlwbjlqenhoOE9kUGlENnRiMjM5cDZYeHo5cnN2M3FLUCt1aWhvOC83VmY1OHp4dkd4U1JTcktjRUhxRDZHdjhBVWUwK1hUZFpzN2ZWOUlrVzR0THFKSm9aVUlaSkk1QUdSZ1JrRU1wQkJIV3Y0RGYrQ3RIN0xwL1phL2JROFNhRm8xcWJidzk0a2IrM05Jd01SaUc3WW1TTmZhS1lPbU93eDdWL0duZ2x4RmVwaStHY1U3U1h2eFg0VFg1TzNxZnAvRldDdXFlUGd0Tm4rYVB6UW9vb3IvUXMvRndvb29vQUtLS0tBQ2lpaWdBcjlZLytDRkgvQUNtQy9aNC83SE93L20xZms1WDZ4LzhBQkNqL0FKVEJmczhmOWpuWWZ6YWdUMlAvMS81YVArQzZ2L0tZSDlvai9zZE5RLzhBUWhYNVBWK3NQL0JkWC9sTUQrMFIvd0JqcHFIL0FLRUsvSjZnM1FVVVVVRENpaWlnQW9vb29BS0srbmYyWmYyTmYybGYyd2ZGbi9DSWZzOStFN3pYcFkyQXVMbEY4dXp0Z1Q5NmU1ZkVVWTlpMlQyQnIrci9BUFl2L3dDRFpQNFdlRkJhK0wvMjJQRXIrS0wwS3J0b0dpTTl0WW8vWGJOZGtDZVlEMGpXTWU1SFg1VE1NN3kzTEZiRlZQZTdMVi9kL25ZOUtoaE1SaVA0Y2RPL1FxLzhHdDM3RVo4TzZGNG0vd0NDZ1BqNnlDelhpUzZCNFc4MWVmS0JCdjdwQWY3eEN3STN0SUsvb0svYUo4Uy9hUFBoQndDR0dSd1JrZXRlMzZCNFo4QS9BNzRXYVg4TVBoZnBzR2llSGREdGhhV0ZoYkFpS0dGZWlya2tua2tra2tra2trbXZ6NCtPZmpObk15QnZtSklOZnczeEpqWG1tUHFaaFByb2wyUzIvd0EzNW42MWdhS3cxQlVsOC9VL01EV3ZoMzRNK0dta0h3cDREc1k3Q3hWNUptV01aYVNhUWxwSlpHUHpQSTdFbG1ia244Sy9uYi80S1A4QTdURVhpVFdtK0JQZ2k1RWxqcDhvYlZaWXp4SmNMOTJBSHVzUjViL2E0L2hyNzIvNEtTL3QyMnZ3c3RybjRTZkRHNldYeFRkb1V1WjQyQkduUnQ2NC93Q1c3RDdxL3dBSStZODR6L05aTE5OUEkwMDdGM2NsbVpqa2tua2tudVRYN0h3UHczV3FWUDhBV0RNMDI5NEo3djhBdlA4QVQ3K3g4em0yT2pGZlZLSHo4dkljSmNBakZRMFVWL1ZoK2RQVUtLS0tCSDJSYWZDUzQrTHY3SVdvL0cvdzkrKzFiNFphaGJhYnJrS3I4NTBqVWQzMkM3T09TSWJoWkxkeWVpdEVNNEZmRzlmdDMvd1FidC9EbnhDL2F3OFMvc3YrT1ZXWFFQaXQ0UDFiUXJ1SnVRekxHdHhFNEhRdkdZMlpUMlBTdnlTK05Qd3E4Uy9BejR1K0p2ZzM0eFRacW5oZlVyblRMbnJobnRwR2ozTG4rRndBeSt4RmZLWVhHcDVuaU1zcVBXS2pOZjRaWFg0U1QrVFI2TlNpMVFoaUZzN3I1ci9nTTN2MmJQaWhkL0JQOW9Ud1I4WDdKdHIrR3Rkc05SUHVsdmNJN3FmWmxCQjlqWCtxWGZ4YUY0eDBCaElFdWRNMWUyT1FjRlpMZTRUOGlHUnYxci9KSXIvU1YvNEpKZnRGTiswbi93QUUvd0Q0ZmVNZFFuRTJxYVRaL3dCZzZpYzViN1JwbjdnTTN2SkVJM1ArOVg4bStOT0Frc0RnODVwZllrNHQrdXEvRlA3ejlJNFZxeGRhcGhaZFZmN3R6L1B3L2F6K0NXby9zNGZ0TCtPUGdmcVVaaVBodldMcTBoRFp5MXVITFc3ODlROExJd1BjR3ZudFNvT1dyK216L2c1VC9aam04Si9IRHd4KzFUb2NBRmg0dXRmN0sxRmxHTnQvWXIrNlpzZDViY2dEL3JtYS9tUnIrbitGODRobjJRNFhOSU83bEZYL0FNUzBrdnZUUGdNeHdzc0hqYW1IZlI2ZW5RL3Uvd0QrQ0h2N1VVZjdSZjdHRmg0SjF1ZmZyL3c1ZGRGdVF6WmVTMHdXc3BjZGNlV0RFZmRQZXNUL0FJTGlmc2JQKzBaK3luSjhVUENWcTAvaWo0ZEdUVVlWakdYbTA5Z1B0c1dPU2RxcUpsQS91SDFyK2E3L0FJSTlmdGN4ZnNtL3RpYVJQNGl1VEI0WThYZ2FIcTM5eEJPNCt6enNQK21VMjBrOWxMVi9vQlN3VzkxRTluZElzMFVxbEhSc0ZYUmhnZzlpQ09EWCtaL0hPRnhmaDc0aTBzL3krTnFkU1h0STluZitKRDhYOG1qOTF5bXBUenJKWGc2ejFpdVYvd0R0ci9yc2Y1VlZGZnB2L3dBRlh2Mkk3ejlpajlxWFVkQzBPMmtUd2Q0bUw2cG9FekQ1UkRJMlpiYmQvZXRuT3pIWGJzUGV2eklyL1ZITE14d3ViNWZSelBCU3ZDb2xKUDEvVmJQelA1OXhHSHE0V3RLaFdXcWRnb29vcjNUaUNpaWlnQW9vb29BSy9XUC9BSUlVZjhwZ3YyZVAreHpzUDV0WDVPVitzZjhBd1FvLzVUQmZzOGY5am5ZZnphZ1QyUC9RL2xvLzRMcS84cGdmMmlQK3gwMUQvd0JDRmZrOVg2dy84RjFmK1V3UDdSSC9BR09tb2Y4QW9RcjhucURkYkJSUlJRTUtLSytqdjJZdjJXUGkzKzFsOFJvZmgzOEtiTVN1TVNYbDdObGJXemhKeDVrOGdCd1A3cWpMTWVBRFhOV3JVc1BTbFhyeVNpdFczc2pXRUoxSktFRmRzOFQ4SmVFUEZQajN4SlorRC9CV24zR3E2cnFFZ2h0clMxamFXYVYyNktpS0NTYS9xRy9ZRy80SUM2Zk1MUDRsL3R5M0xGV0N5eGVGYkdYYVFlb0Y5ZFJuSTQ2eFFuUHEvVVYra3Y3RHY3REh3TS9ZbDhNb1BCOXFOVThWWE1ZRi9yOTBpbTVrSkhNY0E1OGlIUFJGNVA4QUVTYS9SclQvQUJKdndTNUJGZnlmbjNIdFN2S1dGeVo4c09zdXI5T3k4OS9RL1M4SGtzWVJWVEY2dnQvbWU1L0N6d3A4UGZoRjRTcy9Bbnd0MGF5OE82TlpLRWdzdFBpV0NGQVA5bEFNc2U3SEpQYzE3QmIrSTF4alA2MTh3Mk91dGhjdGtkalhVSjRpOHVMZHV5YS9DSjVndVp6cVN1M3UyZldxbTRxMWpXK0xQeEEwL1NORG52dFN1bzdXMmdqYVNTV1p3a2NhS01zek94QVVBY2tuaXY1Qy93RGdvbi93V0IwTTNOOThNZjJXYnBkUXZHM1JYSGlCY05CRG5JWmJRSC9XT1A4QW5xZmxIOE9UeVBUL0FQZzRDL2JLa3R0RjB2OEFaRjhHWGUyNDFIWnFldkdOdVZ0MVArald6WS81Nk1ES3c5RlhQQnIrVTBIWS9QYXY2SzRVNFd3K1BvMDg1ek9OMDlZeDZXNk45NzlGdGJ2YytHekxNWjBwdkRVSGEyNy9BRU5IVTlSdjlSdnBkUzFLWjdtNXVYYVNXV1ZpN3U3SExNekVra2s4a21zMHRuc0tWMjNHbVYvVXkwVmtmbmpiYnVGRmQxOFBQaGw0L3dEaXY0aWo4S2ZEblNMbldMK1VqRVZ1aGJhRC9FN2ZkUmZWbUlIdlg5QW43SFAvQUFSZThMTmQyM2kzOXJMVVRlRUZYVFE5TmxLeGV1MjV1UmhtOTFpeC92bXZpTTU0aXlqSWFYdE14cXBQcEZheWZvdjFkbDVucTRYQTRuR1M1YUVmbjBQNXdhSytyZjI1L0RYaGZ3YisxOThRL0NuZ213aDB6U05PMW1lM3RMUzNVSkZERW1BcUlvNkFDdmxLdnE4UFdqaWNQVHhFRnBKSi9lcm5uVGc2YzNCOU5EOU8vd0Rnakw0Z3V2RFgvQlR2NFFYMW9UbWJWNUxWd082WEZyTkUzNk5uOEsrbi93RGc0aCtEVnA4TXYrQ2gxLzR6MHVMeXJYeHpwRmxyRFlHQWJsUTFyT1I5V2hEbjNhdm1UL2dqTDRadXZFLy9BQVV0K0ZpVzRPM1Q3K2UvbEk3SmJXczBuOHdCK05mclAvd2MvYVpiU2VQZmhING53UE5tMDdWTFZpT3BXS2FGeCtSa05mZ09QekJZYnhNd09FaS80bENhYTlHNUwvMGxuMkZHbHo1RlZtK2tsWS9sWnIrb24vZzJzL2FkVHcxOFIvR1A3S1hpRzgyUWVJNEYxclNZblB5L2E3UWJMbEUvMnBJU3JFZHhIWDh1MWU1L3N6L0hMeEYrelQ4ZmZDZngxOEw1YTc4TTZsRGVtTUhIblJLMkpvaWZTU01zaCt0ZnBIRmVTeDRoNGZ4V1V2ZWNmZDhwTFdQNHBmSThiTGNXOERqcWVKNko2K25VL3dCQ3YvZ3BoK3k5QisxLyt4dDR3K0UxcmJpZldvcmYrMDlGT1BtWFVMUE1rU3IvQU5kUnVpUHM5ZjV0RnpiejJkekphWFViUlN4TVVkR0dHVmxPQ0NPeEI0TmY2cGZnVHgvNGYrSnZnYlIvaU40U2xFMm1hN1pRYWhhU0QrS0c1aldSQ2ZmYXd6NzEvQmwvd1cxL1pMWDltWDlzM1V2RWZoMkF4ZUcvSDZ2cmxqaGRxUnp5UGk4Z0dPUGxtK2NZNks2L1d2NG44RStJNVVjWGl1RWNibzd1Y0UrNjBuSDhML0puNjd4ZGdGT25ETTZYby9Ub3o4ZkZaa1lPaElJNUJIQkJyL1FRL3dDQ1F2N1g0L2E0L1pEMGk5OFJYbjJueFo0UzI2TnJPNC92SkdoVWZaN2hoMzg2SEdUM2RXci9BRDdhL1hQL0FJSXcvdGhqOWxUOXIzVHRJOFQzUWc4S2VPdkwwWFU5NXhIRkpJLytpWEJQYnk1VGhqMlJtelg5RytLSEMvOEFyTnd2VlZDTjYxSDM0ZDNaZTlIL0FMZVg0cEh3UER1WWZVTXhqenYzWmFQOUg4ait0Ny9ncVYreEJaL3R4ZnNwNm40UzBhMldUeGo0ZEQ2cDRjbDRERzVSZjNsc1QvZHVVR3pCT04ydzlxL3p1dFIwKyswbS9uMHJWSVh0N20ya2FLYUtRRlhTUkNWWldCNUJCQkJCci9WenNjcnowUHRYOFVYL0FBY0Ivc0gvQVBDalBqakQrMVQ4TzdKWXZDdnhBbWIrMEk0VndscHJBRzZYSUF3cTNTanpWLzJ3L1RpdjVtOEV1TEhTbExoVEhTMGxlVk8vUi9hajg5MTUzN24zdkZlV2N5V1pVbHJ0TDlHZnp1MFVVVi9wTWZnNFVVVVVBRkZGRkFCWDZ4LzhFS1ArVXdYN1BIL1k1Mkg4MnI4bksvV1AvZ2hSL3dBcGd2MmVQK3h6c1A1dFFKN0gvOUgrV2ovZ3VyL3ltQi9hSS83SFRVUC9BRUlWK1QxZnJEL3dYVi81VEEvdEVmOEFZNmFoL3dDaEN2eWVvTjFzRkZGZFY0SDhHZUpmaU40dzB6d0g0TnRIdnRWMWk0anRMV0NNRXM4c3JCVkhIYnVUMkhOUktVWVJjNXV5UlNUYnNqMmo5bG45bUg0aWZ0WGZGSzIrRy9nS0x5MHdKYjYva1ZqQlpXNFB6U1NFZHowUmVyTndPNUg5bWY3TzN3UStGLzdLM3cwdGZobDhMTGJ5SUV3OTFjdmczRjVQakRUVHVPckhzT2lqZ0RGZVFmc3Bmc3grRnYyT3ZnM2FmRHpReWx4ckZ3RnVOWnZ3TUc1dWlPY0hyNWNlZGthK25QVW12YU5YOFUyT21XazJwNnBQSGJXdHNqU1N6U01FUkVYbG1aamdBQWRTYS9nN2l2aW10bnVLZUR3VC9jeGVpL21mZi9KZnFmdW1WNVZIQlV2YTF2amUvbDVmNW51a0hpQm5jSXpIbm9EWDVvZnRqLzhBQlhENFUvc3p4M1hnVDRaaUx4ZDR6alhhWWtrelkyYi9BUFR4S2h5emovbmtuUDhBZUsxK1MzN2NmL0JVdnhENDlrdmZoTit6bmR5NmRvUTNRM2VycGxMaThIUmtoUFdLSC9hR0diMkhCK0xmMkFmMmJibjlxRDlwWFJ2Q1dvSVgwUFRuR3BhdzdjcjlsaFlFeG4zbWZFZjRrOXErcnluZ3loZzhITE8rSm5hRVZ6Y25rdGZlL1JMNTlqdzhabXpxMVZoTXZWMjlMLzVmNW45ZW4vQk9pOCtOMnQvQlJmanIrMFBxMHVvK0tmSHJMcUl0MkhsMjloWWMvWmJhQ0VmTEdwVStZM2NsaHVKSXpYMlQ4WGZqWDRZK0RYd3kxejRxZU41aGI2Vm9ObkplVHRua2lNZktpK3JPMkZVZHlSWEw2WGNRMjBNZHRhS0lvWXdGUkU0VlZVWUFBSFlEZ0N2NTkvOEFndXorMUxOYmFkb2Y3S1hobTVBTjJxYXRyWVU4aEZKRnBDZnFRMGhIc3RmelZsU3I4WWNXUndkS0hMQ1VydExSUmd1aStWa3ZPeDlOaVpSeS9BdWMzZHBmZS82MVA1OXZqeDhZL0ZYN1FQeGY4UWZHUHhwSVgxRFhyeVM1WWZ3eG94eEhFdm9zYUJVWDJGZVIxcWFkcEdwYTFxRVdrNk5ieTNkMWNNRWloaFJwSkhZOUFxTGxpZllDdjJSL1pkLzRJMGZHTDRuTGIrS3ZqemNONE8wYVFMSUxNS0gxS1ZUemdvY3BCa2YzOHQvczEvcFZtZWM1THcxZ28xTXhxcW5CS3lYVjI2UlMxZnlSK01VTUpqTWZWYW94Y24xLzRMUHg4OEsrRWZGUGpuWElQRFhnM1RyblZkUXVUaUszdFltbWxZK3lvQ2ZxYS9aejluVC9BSUkrK0t0VlNEeFQrMGxlTnBOc1FzZzBpeVlOY3NEenRubTVTUDNDYmo3aXY2QVBnWit5bjhGUDJjZEJHaGZDVFFZTk1NaWdUWFJIbVhVK084c3pmTzMweUY5QUs5YXZkR3dqRUQ4T3VhL2hIaVh4a3hlS2s4SncvRDJjSHB6dldiOUZ0SDhYNW8vVmNIdzFUcFduakh6UHN0ditDZkl2dzErRUh3NytET2hMNFcrRytrVytrV1NnYmxnWERTRWNicEhPWGR2ZGlUWHVtZytJVFl5S0diQUZWOVgwenlTektPQjJyNVIvYU8rUHZoSDltLzRkWGZqL0FNVlNxWFFGTEsxeUJKZFhCSHlSb091TTh1ZWlqSnIrZnNKVXgrYzQyTkpOMUtzM2JWdHR0LzE4ajdLZnNzTFN1OUVqK1pyOXZTVjUvd0JzbjRqVHZnbVRXcDI0T2VHd1IrbGZKRmRINHY4QUZHcmVOL0ZlcGVNdGVrTXQ3cXQxTGR6dWVjeVRPWGI5VHhYT1Yvc2pncU1zUGc2V0hsdkdLWDNKSS9taXJMMmxXVTExYlovUVAvd2JzZkMrNzhRZnRhNi84VzVJODJuaFhSSklReEhIMmpVSEVhQUgxOHRKRDFyNk0vNE9aZGRndS9GbndqMEpXQm1oc3RWbllkd3Nrc0NqOVVOZmZuL0JHSDluS2Y4QVoxL1pXc0wvQUZ5THl0ZDhaeWpXcnhXR0dqamRRdHRFMmVjckVOeEhZdWEvQ3IvZ3ZuOFpMVDRsL3R6TjRNMHlUZmIrQ2RJdGRNZkhUN1RMdXVwaCtIbW9wOXdhL2hySzhlK0pQR1dwaThLNzA4UENVYjlORnl2NzVTWitnMVlQQzVFcU12aWswL3YxL0pINGkwbzYwbEZmM3VmbXgvYkwvd0FHK1g3VlkrSzM3TUdvZnM3ZUk3dnpOWStIay84QW9xdWNzMmwzak04V005UkZMdlRIWUZhK24vOEFnc3AreVIvdzFWK3hycXR4b1Z2NS9pYndRVzF6UzlveTdwRXYrbFc0NHorOGhCSUhkbFd2NUhQK0NVWDdUOG43Sy83YXZoVHhicUZ3SU5EMXliK3hOWDNIQ2ZaYjBoQkllMzdxWFpKay93QjAxL29lU3NycjVUS0dVakI3Z2p1RDJJSXIvSkR4SXdlSTRHOFE2UEV1WEswYWpWVmR1YTlxa2ZudS9LUi9VZkQxU25uT1J6d0dKMWNWeXYwK3kvNjdIK1ZPSXdlK0tWUzBMaVdOOE1weUNEZ2dqMHI5SlA4QWdxeit5Uy83SXY3WWV2OEFoWFNMWVFlR3ZFQk9zNkp0KzR0dGNzUzhJOURCS0hqeDZCVDNyODFhL3dCVXNyekhDNXZsOUhNOEc3d3FSVWw2TlgvRFpuODFZbkQxTUppSjRlcnZGMlA5RFA4QTRKQS90bEwrMkYreUZwT3ArSWJwWi9GbmhQWm8ydHJuOTR6eEtQSXVXSHBQRUFjOUM0ZjByN2kvYWwvWnY4Ri90Yi9zOStKdjJmdkhvVVdtdjJwU0M0SzdtdGJwUG50N2hQOEFhaWtBYmpxTWp2WDhMSC9CR2I5c3ovaGtiOXJ6VHJYeFBkQ0R3ajQyOHZSdFg4eHNSeE5JL3dEbzF5ZXc4bVU4bnNqTlgraEJCY0t5THNQVWNFZDYvd0FtdkVESWNSd2J4ajlleTMzYWMzN1NtMXNuZTdpdjhMNmRtaitsY2t4bFBOY3E5amlOWlJYTEwwNlA1by95di9qUjhJL0czd0crSy9pRDROL0VhMk5wcmZoeTlsc2JxTTV3WGpiQWRjZ1pSMXc2SHVwQnJ6R3Y2L3YrRGpEOWh2OEE0U0R3OXB2N2Nudyt0dDExcGF4YVY0bGpqWEphM0xiYlc3YkgvUE5qNUxrL3dsUFN2NUFpTWRhLzA4NFU0Z284VFpIUXpXbHUxYVM3U1c2L1ZlVFIvUE9aWUdlWDR1ZUhuMDI5T2dsRkZGZm94NFFVVVVVQUZmckgvd0FFS1A4QWxNRit6eC8yT2RoL05xL0p5djFqL3dDQ0ZIL0tZTDluai9zYzdEK2JVQ2V4LzlMK1dqL2d1ci95bUIvYUkvN0hUVVAvQUVJVitUMWZyRC93WFYvNVRBL3RFZjhBWTZhaC93Q2hDdnllb053citpei9BSUlxL3N1V2xscDJwZnRjK01yZjk4R2swM3crSkJ3T050MWNqMVBQa29mOSt2NTh2Q3ZoelV2R1BpZlR2Q1dqTHZ1OVR1WXJXRmZXU1p3aS9xYS91QitIbmh6US9nMzhLZkQvQU1JL0RKQnMvRDlqRlpxVkdON0l2N3lRajFkeXpuM05menY0alp2VXdPVXh5L0RPMHF6cy93REN0L3YwWHBjL1JlSE1Fc1JpbmlKclNINTlQOHp0UEVXck5OY01xbmdubjYxL05GL3dVay9iYnY4QTRsK0liejREZkRHOEtlSE5ObDh2VVo0bS93Q1A2NGpQS0FqckRHd3hqb3pEUFFDdjExL2JsK05HcGZDSDltL3hKNHMwQi9MMUdXSVdWckozU1c2WVI3eDdxcFlqM0ZmeUtNek14WmprbmtrOVNhK0g4T3NpbzExTE9jU3I4cnRGZWZWLzVIdWNSNDZkTnJCMG52cS84aEFNR3Y2NS93RGdreCt6T3Z3UCtBVUhqTHhGYmVWci9qTXBmWEc0WWVPMEFQMldJOXg4cE1oSHEyTzFmengvc0lmczVYSDdTMzdSR2tlRXJ1RXlhSnB6RFVOV2Zvb3RvU0Q1ZWNkWlh3Z0hvU2UxZjIyZUZkSFZJNDdlM2pFYUtGVlVVWUNxdkFBQTZERlQ0cTU3N0hDUXlLaExXWHZUOUZzdm05ZmtqeXVIc0p6VGxpNUxiUmV2VTJkYjF6U1BCUGhQVVBHbXZueTdIU3JTVzh1R0F5UkhDaGRzRHVTQmdEMXIrWTd3Zi93VFgvYXUvd0NDZ2Z4cDF2OEFhUDhBalpHL2dQUWZFZDQxNUc5K2hhOWUyWTRoaWd0VHRLcWtRVlEwdTBjWkFPYS9yYTBudzVGY1FCSm93Nm5BSVlBZ2ozQnJpUGo3OGMvZ2Yreko0UFBqdjQ2K0liWFFiRTVFUW1ZTlBjTW96c2doWE1rcmV5cWNkeUsvanpoemlQTk1qbFhvWkJRNXNSV3RGU3R6TlI3UmozYjFiZDFvdEQ3M0Y0U2hpbkdlTGxhRWRiYkw1cytUdjJiUDJDdjJkdjJWTk1SZmhmb0t5YXVZeEhOcTk3aWU5bDlmM2pERVlKNTJ4aFJWL3dDT0g3Vm43Ty83T2wvYmFIOFVmRU1jT3NYOGlSMitsV2FOZDZoSzBqQlZDMjBJYVFiandDd0FKNlYrRFA3WVAvQmIzNHJmRnE1bDhBZnNtV0UzaExTTGhqQU5Sa0FrMWE1M0hhdmxCZHlXKzdPQUUzUHo5NEd2MEQvNEpjZjhFb3RmOEFYOXIrMWYrMWpISnFIamU4eGRhYnAxNHhua3NmTUdSY1hUT1dMWFJCeXFrbnkrL3dBLzNmdU15NFV4R0N3Y3VKZkVQRnk1NWZEVFVyMUp2b3I2cUtYV3lkbDJka1pZZk1ZMUtpd09UVTFaYnkreWwrcCt4TVdpK1picEx0WWIxRFlaY01NODRJN0VkeFZDL3dCQlh5aVN1Y2UySzkvR2dIT1BLSXpYNHUvOEZOZitDb1BnWDlrUFQ3bjRTL0NsNE5jK0k4eWJYak9KTGJTUXd5SkxuQncwMkRsSWZ4ZkF3RC9NbVM1SG1mRWVZeHk3S3FibEovZEZkMitpWC9EYW4ydUx4ZERCMFhYeERzdno5REgvQUc2djJ6dmhaK3lOb0p0ZFhaZFU4VTNzZTZ5MGlKd0hZSGdTenNNK1ZFUFU4dDBVSGtqK1MzNDRmSDM0bC90RGVOSmZHM3hMdjJ1WmpsWUlGK1dDMmpKeUk0WStpcU81Nm5xU1RYQStPUEhYaS80bGVMTDd4ejQ5MUdmVnRXMUtWcHJtNnVITHlTT3h5U1NlZ0hRQWNBY0RpdVRyL1hqZzNnZkxlRXNLbkQzNjdYdlRmNVI3TDhYMTdIODQ1bm10Yk1LalcwZWkvd0F4emZNM0Zmb3Ivd0FFMWYyVHBmMmwvanphNmg0a3R5M2hYd3k4ZDdxSlpjcE82bk1Ocm5wbVJobHY5Z0gxRmZFZnd6K0cvaTM0dCtPZE8rSHZnZTJOMXFXcFNpT0pmNFZIVm5jL3dvaTVaajJBcit5NzlqZjRBK0YvMmRQaGxwL3czOE1xR2VJZWJlM09NUGMzTEFlWkkzdDJVZGxBRmNIaUR4UXNneW1XSHcwdjMxVk5SL3VyckwvTHo5Q3Nxd1AxdXR6elh1eC9IeVAwSXZmaUw0WStEdnczMW40b2VNSlZ0OUs4UFdNdDdjSDdvQ1FJVzJqM1lnS285U0JYK2V4OFkvaWY0ZytOUHhXOFJmRnZ4UWM2aDRqMUM0MUNjQThLMDdsd2cvMlVCQ2oyRmYwRC93REJiTDlzU0t5OFAyWDdIWGdTN0RTem1MVVBFVHhObmFxL05iV2pZN2s0bGNmN2xmelhWOEo0U2NNenluS3F1ZFl1TnFtSXRhKzZndHYvQUFKNitsanN6dkZxdFhWQ0QwaitmL0FDaWlpdjY2UGh4UVNEbFRnaXY5RWIvZ2xmKzAvRCsxUit4WjRUOGE2aGNOUHJla1EvMkpyQmM1YjdYWktxQnozL0FIc1d5VEo3c2EvenVLL292LzROM2YybDVmQS94NzE3OW1qWExrTHAzamExTjdZbzVBQTFHeFVzUXVlOGtCZkk3bEJYOHErTVBEMzl1Y0lWTVZTamVwaDM3UmY0ZnRyN3Rma2ZwL0NXWWZVczFqVG0vZG43cjllbitYelAxdC80THUvc294L0h2OWttVDR0ZUdyTTNIaUw0Y08yb0kwYTVrZlRaTUxlUitwQ0FMTjdiRDYxL0RIanZYK3A3ck9sYVhyMmtYV2g2M0N0elpYMEwyOXhFd3lza1VxbEhVajBaU1JYK2JiKzIzK3puZmZzby90UmVML2dkYzdtdHRKdldhd2tZRUdTeG5BbHRuOXo1VEtEN2cxK1UrQlBFanhXVzErR2NUTDNxWHZ3L3dTM1h5bHIvQU52SDAzRzJYK3p4TU14cExTV2o5VnQ5Ni9JK1dvczdXMjlhL3dCQ1gvZ2pwKzEvL3dBTlovc2E2TGRlSUxrVGVLUEIyM1E5WUJiTWptQkFMYTRidisraEFKUGQxYXY4OVlNUUNCM3I5bnYrQ0dmN1Z4L1oxL2JLc3ZBdXZUbVB3OThSVVhScmtFNFJMdkpheWxPZVA5YWZMUHRKWDd6NG04T0xpRGhpcktsRzlXajc4Zmw4UytjYi9OSStFNGV4L3dCU3pHS2svZGxvL3dCSDk1L2VENDU4SWVGZmlkNEoxYjRiK09MUmI3UnRjdEpiRzl0MzZTUVRLVWRlaDV3ZUQyUE5mNXAvN2JuN0szaXo5alQ5cFB4SjhDZkZDU05EcDA1bDAyNmtYQXU5UGxKYTJuVTlEdVRoc2RIRER0WCtsNnQwVlB6NUdLL24wLzRPQ2YyUVkvakorenhaL3ROZUViVnBOZjhBaDZkbDdzR1dsMGlkdjNoSUhKK3p5a1NBOWxMbXY0dThKZUtIbEdkcktzUkw5MVhzdlNmMlg4L2hmcXV4K3I4VDRCWXZDL1dhYTk2R3Z5Nm44VGxGRkZmNnNIODNCUlJSUUFWK3NmOEF3UW8vNVRCZnM4ZjlqbllmemF2eWNyOVkvd0RnaFIveW1DL1o0LzdIT3cvbTFBbnNmLy9UL2xvLzRMcS84cGdmMmlQK3gwMUQvd0JDRmZrOVg2dy84RjFmK1V3UDdSSC9BR09tb2Y4QW9RcjhucURkYkgzUi93QUU1dkJ0dDRyL0FHcU5EMUMvVU5Cb1NUYW1RUnh2aFhFV2ZwSXluOEsvcHFuOFNOSk5nU2pKOTYvbm4vNEpnMjZ3L0VYeExyZWZtaDA2S0ZSai9uckxuUDhBNURyOXRMYlZHa0kzVi9GL0gvTlh6bFJsdEdLWDM2L3FmdS9EcWpETDc5VzMva2FYeGorR1BoYjQ5ZkR1L3dEaHI0Mk1nc3IvQUdueklTQkpGSWgzSkloSUl5ckRvUnpYNXQrSGYrQ1FQZy8rMmpjZUlQR2w1Y2FjR0pXRzN0RWltSXp3R2xhUjEvRUlLL1VYVHJ0bVZhOUYwajUyVXIySDVjMStONGJpWE9NbG95dzJYMW5HTDZXVDE4cnJUNUh1NHJBWVRGVFZXdkM3UmQvWm4vWjcrRjM3UC9oa2VFdmhmcGkyVVVoMzNFN0hmUGNPT2pUU25saU93NEE3QVYraHZnclNXbGtYSE9jVjg1K0JyWXZLcW5vZXY2VnhmL0JSSDlvay9zcWZzWStKZkd1aXkrVnJ1c291aWFVeW5ESmMzaXNHbEhPZjNVUWR3Ui9FQlg1akdHTzRoeldHSGNuS3BWa2xkNjc5ZmwrUVZKVXNKUWNvcXlpajVRL2J6LzRMWWVCUGdCY1gvd0FJUDJYSXJmeFI0dnRXYUc2MVdZYjlNc1pCd3lvQVFibVZEd2NFUnFlcGJrVi9LaDhWdmk5OFovMmsvaUcvakw0cDZ4ZmVLUEVHcFNpTkdsTFNPV2tiQ3hRUkw4cUxrNFdPTlFQUVY1eG9HaDY3NHMxNjE4TytITFNmVWRTMUNaWUxhM3QwYVdhYWFSdHFvaUtDek96SEFBQkpOZjNlZjhFY2YrQ0lPbi9zcDZaWS90Si90UDJjTi84QUV1NlJaZFAwNXYza09oSTY5eDkxNzBnNFp4eEY5MWNuTFYvZWRTaHd2NGFaVDdlblR2VmFzbnB6emZyMGozdG92Tm40NzdURzV6aUZGdTBmd1grYlBuTC9BSUpHL3dEQkZ4ZmdaYTZmKzB0KzFMcHkzSGphUlZ1TkowZVhEeDZTckxsWloxNURYblBDOUl2OS9rZjBSRHcwN0g3clpZL21hK2ladkRhN01EZytncitUbi9nczUvd1dtc1BodTJxL3NtZnNjYXFseHJwRDJtditKTFpneTJXUnRlMHNwRk9ET09WbG1CeEg5MWZteVYvaDJlRjRoOFIrSUx5ZDVQcjlpbkg5RitMZm1mcTFPdGdzbXdkb3F5WDN0a3YvQUFWcC93Q0N3ZWpmcy9pLy9ady9aWnY0Nzd4c3dhRFZOWWlLeXdhVGtFTkZDdytWN3dkenlzWHUzQS9qYzFmVnRVMTdWTGpXOWJ1SmJ5OHU1R21ubm1jdkpMSTV5enU3WkxNeE9TVHlhcHp6ejNVNzNOeTdTU1NNV2QySkxNeE9TU1R5U1R5VFVWZjZTOExjSzVad3BsNndXQWplVCtLYitLVDgvTHN0bDk3UHhYSDVqaU14ck9yVjI2THNGU1F3elhNeTI5dWhra2tJVlZVWkxNZUFBQjFKTlIxKzRYL0JKMzlpU2J4emZmOEFEVWZ4RXRQK0pScFVyUjZKRElPTG03VGhyakI2cENlRlBkK2Y0YStuemZOTU5rMkFuajhTOUZzdTc2SmVwNStIb1R4TlZVb2RUNjgvNEo5ZnNkUi9zK2VCMThaZU1yY2Y4SmZya2F0Y2JzRTJsdTJHVzNYMGJ2SWZYam9LKzBmMmxmMmwvRDM3STN3UDFENG42aHNsMVdUTnJwRm8zUDJpOGRUc3lNL2NRWmVRK2d4MUlyM0M2c3JYVG9aTCsra1NDQ0JUSkxKSzIxVlJSbG1aandBQU1rbXY1S2YyK3YycnIzOXFMNHh5M21rU3VQQytoYjdQU0lTZUdRSDU3Z2orOU1SbjFDaFIycitLTW95ckU4YThReXgyWjYwMDd6N1crekJmMXRmcWZwdUpyMDh0d2FwVU4rbitaOGMrTC9GbmlIeDU0cDFIeHI0dHVudmRVMVc0a3VycWVRNWFTV1Zpek1meFBBNkFjVnpsTDcwbGYzeEdLaEZRaXJKSDVPNzN1d29vb3JRa0s5UitDWHhWOFEvQTc0dmVHdmpCNFZrTWVvZUc5UnQ3K0xhY2J2SmNNeUgyZGNxUjNCcnk2aXNLdEtuWHB5bzFWZU1rMDEzVDNScEdUaEpUaTlVZjZqWGdUeDU0ZStKWGdMUmZpTDRUbUZ4cG11MlZ2ZjJzZy9paXVJeEl1UjJJQndSMk5mek9mOEhHUDdOclgraytFUDJyOUF0Y3Zhc2RBMWVSQi95emZkTFp5UDhBUnZNano3cUsreWYrQ0RuN1F6L0Z6OWpCZmhwcXNvYlV2aDdmUHAyQ2ZtTmxQbWUxUC9BY3lSL1JSWDZQZnRpZkEzVFAybHYyWi9HZndTdjBEU2EzcHN5MmprWjh1OGpIbVd6ai9kbFZmd3pYK01tVlRxZUh2aVA3T2J0Q25VY0plZE9YWC93RnFYcWordmNUR09mY1A4NldzbzNYK0pmOEhRL3pZYXY2YnFGL3BGN0RxK2x5dEJjMnNpVFF5b1NySkloREt5a2NncVFDQ0tUVWRPdmRKMUc0MHJVSXpGY1dzand5b3c1VjBKVmdmY0VFVkJHMnhTVFgrei91eWozVFA0LzFpei9SL3dEMkJmMnBySDlybjlsVHdwOFpVbFZ0U3VMVVdtcklPc2VvV29FZHdDTzI5aDVpL3dDeXdyNnM4UWFYbzNpM3cvZitFL0VzQzNXbmFuYnkybDFDL3dCMlNHZENraUgyWldJcitSSC9BSU41UDJsN2p3MThVL0UzN0xldHpqN0Q0bXQvN1cwMVdQM2IyMFhFeXIvMTFoK1lqL3BuWDliaTNLcjE2MS9pengxa1UrR09MTVJoY1BwQnZuaC9obHF2dWQxOGorck1weGl4K1d3cXkzdForcS96UDg0djl0YjltelZQMlMvMm0vRmZ3TjFVdTl2cFYyWDArZGhqejdHY2VaYlNlNU1iQU5qamNEWHlvMk04ZEsvcmQvNE9GdjJaQjR1K0cvaDM5cTN3M0FEZWVHM1hTTlhLajVtczdoeTF2SWNkb3BpVk9mOEFub0sva2hyL0FGVjRMNGdqeEx3NWg4eWsvZnR5ei94UjBmMzcralA1enpYQi9VY2RQRHJiZGVqL0FLc0ZGRkZmcWg4OEZmckgvd0FFS1A4QWxNRit6eC8yT2RoL05xL0p5djFqL3dDQ0ZIL0tZTDluai9zYzdEK2JVQ2V4LzlUK1dqL2d1ci95bUIvYUkvN0hUVVAvQUVJVitUMWZyRC93WFYvNVRBL3RFZjhBWTZhaC93Q2hDdnllb056OVBmOEFnbWU3RHhGNHNSQmsvWnJROGVnZVFmMXI5a2RMaHVXWmVHNTlxL0R6L2duSDhUL2g1OE12aXRybDU4VDlUaDBuUzdqUjVENTl3U0Y4eUdSSENLQUNXZGhuYW9CSnIyUDlvei9ncGRxR3NOUDRTL1o1dFcweXl5VU9yWENnM1VnOVlZemtSQTlpMlcvM1RYOHhjUlpIbVdiNS9LbGhhZnV0UnZKNlJXbHQrcjhrZnJHVzVuaHNKbHlqVmVxYjA2bjZUL0dIOXBYNFVmczg2YUovSFYrSHZtVXREcDl2aVM1a3gvczV3Zy8ybklIcG12a0Q5bUg5ckg0eGZ0Wi90WWFUb051ZjdFOEs2VEhjYWhOWVd6Wk1xeEx0aiswUzREUG1SMCtVWVgyTmZpRHFPcDZscjE5TnJHdFhFbDNkWERGNUpwbkx5T3g2bG1Za2tuMU5mdXQvd1E4K0dUYTc0azhkK1AzajNMYXdXZW5vU09NeXMwcmdmaEd0Y1diOE5aVHd2dzFpOHhxTDJsWGxzcFBaT1h1KzZ1bHI3N25IU3pQRlpsanFkRlBsaGZaZVd1clA2SHZoM2J2OXFqUmxKNUZmaVovd1h1OGMrSVBGbmp6NFkvc3hlRG9aYjI1YUtYVkRaMjZ0SkpQZFhjZ3RyWkZSUVN6WVJ3b0EvaXIraW40ZitDSFJsd0FNOU9LN1A0TS9zR2VCNS8yeU5XL2JPOGRwSHJIaUVXbHJwZmgrSjEzUjZYYlFSYlpaVUREbTRsa1ovbi9nUTRISkpyK1QrRGN4d3VWNXE4MXhDNXVTTXVWZDVQUmVtN2QvTHZZK3R6U0U2Mkg5akhxOWZRK2Evd0RnaUIvd1JWMEQ5a1BRclA4QWFOL2FHc29yL3dDS2wvRHZ0YmR3Skl0Q2ljRUdPTThxMTB5bkVrZys1OXhEOTRuK2s4K0cxWWJRTTkrOWIvZ0hRM0ZvdVY1SXg2MS9LNS93Y0VmOEZ3WXZnSGFhcit3OSt5QnFxdDQ0dVkydHZFK3UyajUvc2VOeGhyTzJkZjhBbDhkVGlSd2YzSU9CODUrWDdINmpuSEdtY2M5UjNsTHI5bUVmMFMrOXZ6Wjg2cTlEQVVyUjJYM3MrZVArQzdYL0FBV3hnOEJYR3Jmc1Qvc2NhcUJyYWg3VHhQNGt0SC80OU04U1dGaklwLzFwSHl6ekQ3bktMODJTdjhUMHBacFdaaVdKT1NUeVNUM05Fc3NzMHJYRXpGNUhKWm1ZNUpKT1NTVHlTVFRDU1RrMS9lMlFaRGdPSGNDc0Znby80cGRaUHUvMFhRL09zVmlxMkxxZTBxdjA4aEtLS0srelBPUHJYOWlQOWxIeForMlgrMFBvdndYOE5ib2JhWmpkYXBkZ0VyYTJFSkRUeW4zeDhxRHU3QVYvZERGOEt2QzN3MjhINmQ4Ty9BMWt0anBHajIwZHBhd1JqaElveHRVZTVPTXNlcEpKUE5mUEgvQkJmOWc1dmdOK3gydngxOFgyZ2o4VGZFOFI2Z3BaY1BCcFNaRnBGazgvdmN0TzNzeStsZnJKNDU4R2FQb1dnYWo0dThTeUxaNmJwVnZOZVhjejhMSEJBaGtrY25qQUNxVFg4TGNjWnhWelhOZnFPSGQ2ZE4yWG5McS8wWC9CUDFESzZFYUZEMnN2aWY0SS9sTi80TEIvdEtyOEtQaHhCK3ozNFV1Tm10K0xZdk12eXVROEduQmlDdnNaMkJYL0FIUTNyWDh3VWlCQ0FLK2p2MnN2MmdOWC9hYy9hSThUL0diVmZraTFXOGY3RkR6aUN6aU95MmlBUDkyTUxuMVlrOTYrYzVpQ1JpdjZ2NGJ5aUdTNVZUd3FYdlBXWCtKNy9kc2ZDWXpFUEUxM1BwMDlDR2lpbkkyeHcrQWNFSEJHUng2aXZ1anlqOXNQK0NUMy9CS0x4SCsyZDRraCtNSHhkaG0wejRZNlhQOEFNM0tTNnZMR2N0Ylc1NmlJZEpaUjArNnZ6WksvWVgvQlhiL2dqcFllQWJHNy9hWi9aQzBueXRGdDR6SnJmaDIyQmI3S3FLTTNkb3ZKTVhHWll4OTM3eThaQS9WYi9na2wvd0FGSXZoUCsxbDhKTk8rQzB0blkrRmZISGhXeGpnazBhMVJZTFc1dG9GQ0M0c1l4d0Y3eXhEbEdPZVZPYStxUDI3djIzdmhKK3c1OEk1UEhueERrRjdxdCtza09qNlBHUjUxOU9GNUhmWkNtUVpKQ01BY0RMRUEvd0NjMmFjWDhjMGVQWTRlbFJhcytXTkg3TW9ONzM2dHJYbjZlaWFQMzNEWlRrODhsZFNVMWExM1Bxbi9BTURhM1UvemphSzduNG1lTjVmaVY4UXRhK0lOeHA5cHBVbXRYczE2MXBZUmlHMmhNemwvTGlqSENvdWNBVncxZjZLd2NuQk9hcyszWS9CWkpLVFVYZEg3bGY4QUJBbjQzM0h3NS9iSm0rRjEzY2JMRHgzcGsxcDVaUEJ2TFFmYUlEanB1MnJLby8zcS90Vk53VmZJNmprR3Y4MFA5bjc0bmFsOEYvamQ0UitMR2xPWTV2RDJyMmw3dUJ4bElwVk1pL1JrM0tmWTEvcE8ydXFXdXEya09wMlRob2JtTkpveU9jcElvWlRuNkd2OHh2Ry9KbFJ6ekRadkJhVllXZjhBaWcvOG12dVA2UjRNeGpuZ2FtRmIxaTdyMGY4QXdVeitDei9nclA4QUJXMStCZjdkL2pYUmRLZ0Z2cDJ1ekpydG1pakNoTlFIbVNiZllUQ1FmaGl2elpuNml2NmZQK0RpMzRYd21UNGNmRzJ6Z0FmL0FFdlJMcVVEbGdOdHhiaGo3Wmx4WDh3VTNiNlYvY25BMmFQT09FOEZqWnU4dVZSZnJIM1g5OXJuNHJuZUdXRXpTdFNXMTdyMGVwN1AremQ4WmRZL1o3K1BIaFQ0MDZHekxONGQxS0c3WUwxZUlOdG1qK2p4RmxQMXIvUjUwYnhQcFhpVFJiTHhOb1U0bnNkUnQ0cnEza1hvOFV5QjBZZXhVaXY4eG12N3RQOEFna3o4WVI4WHYyRWZCVjFQS1piencvRkxvZDF1T1NHc25LeDUrc0RSbXY1Mzhhc21qWHdPRnptQzk2RGNINlMxWDNOUDd6N1RoUEV1TmFwaFc5MWRlcVB2SDQ0L0Rmdzk4ZFBoQjRsK0RuaWxCTFllSk5QbnNaTS93TkloOHVRSHNZMzJ1RDZpdjg0THh2NFMxbndENHoxYndONGlpTUYvbzE1TlpYRWJEQldXQnpHNHdmZGEvd0JLZDdnYmNBMS9FNS93V3ArRVAvQ3Mvd0J1SFZ2RWxuRDVkbDR4czdmV0kyQXdwbFlHRzR4NytaRVdQKzk3MThoNEw1bkxENDdFNUpOKzdOYzYvd0FVZEg5NmErNDlMaXZEODlLbmk0cloyZnAvWDVuNUowVVVWL29nZmg0VitzZi9BQVFvL3dDVXdYN1BIL1k1Mkg4MnI4bksvV1AvQUlJVWY4cGd2MmVQK3h6c1A1dFFKN0gvMWY1YVArQzZ2L0tZSDlvai9zZE5RLzhBUWhYNVBWK3NQL0JkWC9sTUQrMFIvd0JqcHFIL0FLRUsvSjZnM1FVVVVVREpVa0tqYml2NjlmOEFnZ2w4UElJZjJTOWM4WHZIbVhWL0VrNjVQZExhQ0ZCK0dXTmZ5RERnNXIrNXovZ2g5NE04UWVHZjJBL0QwbmlDMWUxT3E2bGZhaGJCeGd5VzBzb1dPUUQrNjIwa1o2akI3aXY1aDhYTVI3RGhDVUUvaW5CZXU3L1ErMnlDUE5qMUxzbWZzZDRIOEtvQ2piQXYwcjduK0d2aCtPSm84cmc1Ny9Xdm16d2JiZnZWWUE0R0srWVArQ292L0JVRHdiL3dUUi9aN092NmY1T28vRVR4SkhKYitHdExjZzRrQzRhOXVFNi9ab0NlUi9HK0VIVWtmd3Z3M2c4VG1XS3A0UEN4dktUdC93QUgwWFUvUnNmVmpSZzVUWjVKL3dBRjN2OEFndFJwMzdBbncwbC9aZjhBMmE3K09YNHcrSkxYL1NMcU1oLytFZnNwaHhPdzZDOG1VLzZPcCs0UDNoSDNRZjhBT0oxTFZOUzFpL24xWFZyaVM2dXJtUnBwcHBuTHlTU09kek83TVNXWmlTU1NjazEwM3hIK0kzamo0djhBajNWL2loOFM5VG4xblg5ZXVwTDIvdmJsdDBzODhyYm5aajllQUJ3QmdBQURGY1ZYK3FXUjVMaHNqd1N3OUZYay9pZmQvd0NYWS9ENjlhVmFwek1LS0tLKzBPTUsreXYrQ2ZIN0xtcWZ0bWZ0bC9ENzluT3dpYVMzOFFhdEVOUVpjL3U5UGd6UGVPU09tSUVmQjljVjhhMS9YZjhBOEdqSDdQOEFaK0xQMmsvaVgrMGZyRUcrUHdkb2NHbFdVakRLcmM2dEt6U0VISDNoRGJzUG8xZlBadGluZ3N1clltTzZXbnE5RitKdlNqelZJeFA3WXJiNGVhVG9tbFd1Z2FOYkpaMkZqQkhiVzF1Z0NwSERFb1NORlVjQlZVQUFDdndLL3dDRGpINDkydjdPbi9CUExVL0FlaXplVHJYeEp2b2RCaENIREMwR2JpOWJqbmFZNHhHZlh6Sy9wRTFkNG9rWWppdjRGLzhBZzY1K05UK0pmMmwvaHo4Q3JhWE1YaG5RSmRVblFIZ1Q2bk9WWEk5Ukhiajg2L2l6aHZBckc4UzBJeVdrYnlmeTEvT3graVlpbzZlQmxKZGRQdlA1U0ZibmRTc2NuTk5vcis5RDgwQ2lpdnVqOWdqL0FJSjhmSDcvQUlLSGZGNWZoZDhGYlJJcmExQ3k2cHJGMEdGbHA4Qk9OOHJLQ1dkdVJIRXZ6T2VtQUNSeTFxMUxEMHBWcThyUlc3WnBDRXFrbENDdXo1UCtIM2o3eGo4TFBGMm1mRVg0ZmFsTnBHdGFQT2x6WjNkdTJ5U0tTTTVCQjdnOUNEd1JrRUVFMTZMKzBaKzB4OFkvMnNmaWZjL0ZqNDM2czJxNnRjS3NTNEFqaGdpUVlXT0NKZmxqUWRjS09TU1Rrbk5mNkF2N0xuL0JDMzlpSDlqZlFyWFVOVTBLUHgvNHNqUWVkck92UkxNb2tISk52WnR1Z2hYUFE0WjhmeDAvOXFqOWdMOWovd0RhTDA2VFIvaVg0RzB6emlwV0src0lWc3IyRTQ0S1RRQlNjZjNXM0w2aXY1cHpIeEV5SEE1bEN0UEN5bGE4ZmFXWE1rOTdKNjIrYTlEOUN3K1JZMnRoM0dOUksvMmRiZjE4ai9OOWZHZUtaWDY4L3dEQlJmOEE0SlBmRVA4QVl4YVg0aytBN3FUeFI4UHBKZG4yd3BpNnNDNXdxWGlMOHUwazRXWmZsSjRJVTRCL0lhdjZDeTNOTUJuT0VqanN1cUtjSDFYNU5icCtUUGlNVGhxMkVxdWpYalpva0VoQ0ZNZGEvd0JCdi9nbno4U3IzNG0vc1UvRFR4aGZTbVc1azBPM3Rwbkp5V2t0QWJaaVQ2bnk4bjNyL1BncisyWC9BSUl2ZUtuMVg5Z0x3elpFNU9uWDJwV3BIcGk1YVFmK095Q3Y1Zzhac0pHdHc1UXhMV3NLaSs1eGwrcVIra2NJVm5UekNjT2pqK1RSdmY4QUJhL3dIRjQ5L1lFMS9WQW02NDhOWDFqcWtUWTVBV1h5Sk1lbVVtYjhxL2lCbC9oejF4WCtnNyszSjRlWHhwK3hqOFR2RDdLQ1pmRGwvSXVSa0JvWWpNRCtCVE5mNTd4TzQ1cS9CcXRPWERkYkRTK3hVZHZScFA4QU1PTG9SV1lRcXJySDhtSlg5V0gvQUFiditNcE5WK0dIeEYrR3p5Wk9tNmxaNmhHaFBSYnFKb21JN2RZUlg4cDlmMFBmOEc0WGlGMC9hdThZK0FkeEM2eDRaYVlEc1h0THFFamoxMnlOK0dhL1d1UGNBc3g0VnhWRHFrcEwvdDFwL2tmSjVKVzlobWRLZnkvQS9yREdreUhuYng5Sy9uSS80T0gvQUlYdko4T3ZoMzhWMGg1c0wrNzBtU1RIUmJtTVR4ZysyNkY4ZTVyK3JxMzhINHhnWnI4anYrQzdId2hYeEYvd1RkOFc2d0lkMHZoNiswM1UwYkhLN2JoWUhQOEEzeE0yYS9oL2dqQjFjdTRud21KV2l2WitrazErcCt4WnZValh5K3JUZmEvM2FuOEJsRkZGZjZnSDg1Qlg2eC84RUtQK1V3WDdQSC9ZNTJIODJyOG5LL1dQL2doUi93QXBndjJlUCt4enNQNXRRSjdILzliK1dqL2d1ci95bUIvYUkvN0hUVVAvQUVJVitUMWZyRC93WFYvNVRBL3RFZjhBWTZhaC93Q2hDdnllb04wRkZGRkF6NlQvQUdRdjJlZGIvYXAvYU84S2ZBdlJjb05idlZXNm1BSjhtMGkvZVhNdkg5MkpXeDZuQTcxL28vZUNmQmVpK0RQRDJuZUR2RFZ1dHJwdWxXOFZuYXdvTUxIREFvUkZHUFJRQlg4eW4vQnQ3K3pmYTNzbmpqOXFQWGJRdTl1VThQYVZLd3dGTGhaN3hrOVNWOHBNanBrajFyK3NyVE5MTE1ISU9hL3k4OFg4K2xtSEVNY21vdjNLQzEveHkxZjNLeSs4L2JlSDhHcVdEZUpudkw4a2Q5NEgwd1BMSEdlcnNCWCthZjhBOEZRdmpuOFFmajMrM2Q4U2ZGSHhCMU45U2ZUTmN2ZElzRlBFZHRZMk03d3dRUkwwVlZWZWVPV0pZNUpKci9UbThFNmVJWjRwamtiV0J6K05mNWJ2L0JRanczTjRSL2JyK01IaDJkUExhMThZYXd1M3BqTjNJdy9RMSttZURsS0gxbkZUa3ZlVVZiNzlmMFBEeitUOW5DM2MrUGFLS0svdmMvTGdvb29vQUsvdjMvNE5JdEl0ZEcvWTIrSi9pbmJpWFV2RjBjQmJIVkxheGpJSDRHVmorTmZ3RVYvZkgvd2E0YTBkTi9ZSDhYd0E0M2VNcmtuL0FNQXJXdnlQamV2OVg0ZnFWUE9LL0U5N0xhWHRzWEdCL1VGNGoxOURsUWVLL3dBMGIvZzRPOFdYWGlyL0FJS2wrT2x1R3l1bTJtbFdVWS91ckhaUk5qL3ZweWZ4ci9STDFmWGZPWnZtNjU2OFYvbkNmOEYxclNlUC9ncDk4UlpyakFOei9aMHluMVZyR0hIOHEvbjd3NXJ4cjhRMVgvMDdmL3BVVDdiT3FQc3NGRkx2K2pQeURvcFdHMDRwSy90MC9LelYwTFJOVjhUYTNaK0hOQ2hhNHZkUW5qdHJlSmVXa2xsWUlpajNMRUN2OVhiL0FJSlhmc0RlRHYyRi93Qmwvd0FQL0JqdzdiUlBxNWlTODErK1JmbXZkVGxVR2R5eEFKU00vdTRoMlJSM0pyL09hLzRJK2ZEelMvaWwvd0FGTi9neDRPMW1OWmJaL0VVVjI2UDkxdnNNY2wyQWZZbUVDdjhBWFgrRmZoenpJeTBnd0ZYUDFOZmtYRWthdU14TkRMNC9EOFQ4K2krN1UrbndFbzBhYzY3MzJQdy8vd0NDeHY3ZXZnWC9BSUp4ZnM5UDhRTlVoajFIeFRycnRaZUhkS1luRnhkQmR6eXlrWUt3UXFRMGhHQ2NxbzVhdndGLzRKZC84Rlp2RVg3WTA5LzhHUGo4MXRENDd0RWt2TEs3dDBFRVdvMndZczZDSWNMTkFEMFhoazU2cWMvTlAvQjNUNDQ4VmFqL0FNRkhmRGZ3MjFKblhSdkQvZzZ6bnNJejkweVgxemNOY1NBZXBNYUllL3lmU3Y1OS93QmkzeFByWGd2OXJmNGIrSWZEck10MG5pR3dpQVU4c2s4eXhTS2ZZbzdBajByNVBNT0M4dHh1UVY0VklMMnJUa3BkbXRsNmQvWHlWdlhvNXZpS1dPaEtEMDJhNy84QUJQNysvR21tZUgvR2ZoM1VQQjNpNjBqMURTOVRna3RydTJtWGNrc1VpbFhSaDZFR3Y0RHYyMnYyY2JuOWxmOEFhUzhSZkNOZDdhZEJLTG5USlhPV2tzYmo1NENUM0tqNUcvMmxOZjNvYW5xTWlTU0F2bkJQU3Y1WS93RGd2TG8xckY4WWZBbmlpTVludnRJdUxlVStxMjg0Wk0rdit0SXIrZFBDbk1NUmhjK25sbC9jcXhidC9lanFuOTEwZmRjUzBJVk1Fc1I5cUxYM00vQnl2N0N2K0NIYzkxYmZzVEVYSitSdkVXb3RIN0xzdHgvNkVHcitQV3Y3UGY4QWdrMzRlbjhIL3NQZUVJTGhTajZrOTVxQkhjaWU0ZmFmKytGRmZ2Zml4T1ArcXlwUGVWU052bGRueG5ERjFtTGt1a1graCtrL3huZ3Q5VitCUGpheXVzbU9mdy9xaU1BY0hEV2tvTmY1elE2Q3Y5Q1Q5cER4VkY0Wi9aZytJdmlDWnZMVzA4TmFvNGZPTUUyc2lxYyt1U01WL251OXE4SHdpcE9sbFdLYjZ5WDVIbzhWVDU4UlM5SCtZbGZ2Ri93YmtTTzMvQlN6UzlNUVpXKzhQNnZDdzlRSTBrSDZxSy9CMnY2RS93RGcyUDBCOWQvNEtsNlE0VWxMTHc1ck03RURvREVrWS9WOFYvUzJiVTFXeXl2U2ZXTC9BQ1B6bkNUNU1UQ2ZabitnZHAzZ1ptMjRqSFBwL3dEcXI0US80SzhmREFhai93QUV4UGpjanhiL0FMTjRZdWJvWUdjRzJaSmdmdzJWKzF2aC93QUpyS0ZDSUFwUHBtdmkzL2dyeDRidGRJLzRKWC90QmFsS05pUitCdFdHN0J4dWFFcW8vRWtWK0E1ZGtVWVlpbFdpdG1uK0o5eGlNZnpVNVFiM1IvajVVVWdPUlMxL1Q1K2JoWDZ4L3dEQkNqL2xNRit6eC8yT2RoL05xL0p5djFqL0FPQ0ZIL0tZTDluai9zYzdEK2JVQ2V4Ly85ZitXai9ndXIveW1CL2FJLzdIVFVQL0FFSVYrVDFmckQvd1hWLzVUQS90RWY4QVk2YWgvd0NoQ3Z5ZW9Od29vcjA3NEtlQnBQaWQ4WXZDbnczaVV1ZGYxZXkwL2FPcEZ6T2taL1JxeHFUalNweXF6MlN2OXhjWXVUVVYxUDhBUXY4QStDVVB3SFg0R2ZzR2ZEandmYzIvMmU4dmRNWFdMMVNNTWJqVWo5cE83dmtLNkw5QUJYdG54US9haTBiNFlmdGxmQ0w5bCs2TVltK0kxdHJNems0M0o5aWhWN2JIcDVraXlLUFg4Syt2UERtalcrajZiYjZUYUlxUldzYVFvcWpBVlkxQ0tBUFFBVi9FZC93V0svYTI4VWZETC9nczFwSHhKOFBTczdmQ1U2SkhieForVWlNQzh1SStPZ2w4OWtiMk5mNU5jSzVQTGpYaVhHNGpGTDRvMVo2L3pTdW8vYzVKL0kvb2JIMTFsbUNwUWgwY1Y4bHYrUi9mSjRhdERHZ1hPYzEvblEvOEhEUHdWbCtEdi9CVWp4eHFFVVpTeThaUVdQaUczT01LZnRVQ3h6NDlmMzhVbWZldjlGejRaZUx2RC94QjhGYVY4UVBDa3kzR202NVoyOS9hU3FjaDRMbU5aWXlNZXFzSy9tcC80T21mMlA3ajRrZkFId24rMkQ0UHNubnYvQVZ3Mmw2eThTa24rekw1Z1lwWHgvRERjamJuc0plZWxmcWZoempsbFBFTWNIV2RsVVRnL3dERjAvRlcrWjgzbkZEMitEZFNtdHRma2Z3ZjBVVVYvb3dmallVVVVVQUZmMjQvOEd4WGl4SlAyVFBpQjRZVnZuc3ZGS1NrZWkzRm5IZy9pWXpYOFIxZjFRZjhHeVh4UGpzZkYzeFYrRU54S0ZON1o2ZnJFS0U5ZnMwa2tFcEE5aE1tYS9HUEVDaktyd3JpWlIrenl2OEE4bVI5ZGtVbEhNNmFmVzYvQS9yL0FML1ZHenkxZncwZjhIRy93M3VQRFA3Yk9qZkV0RUF0ZkZuaDYyWU1PODlqSTl2SUNmVUo1ZGYyd1gxM0YwcitlUDhBNE9GL2dOTDhTdjJXdEgrTmVqeGI3endGcVg3L0FBTXQ5aHY4UlNINkpNc1JQc1NlMWZ4eDRmWmtzSHhQUjlvOUtpY1B2Mi9GSS9XTTh3cnJaZE54V3NkZnUzL0EvaTBZN2pta29vci9BRXVQNTZQdW4vZ21UOGFkTy9aNS93Q0NnWHdqK01Hc3lDS3gwbnhKWnJkdVRnTGJYTGZacG1KOUJIS3hOZjdPSHdmdDRSWU0yVllCR0lJT2MvU3Y4S2NFZzVCd1JYK29aL3diN2Y4QUJYUFNQMndmMlI3SDRiK09kUlEvRWY0ZTJjT202dkRMSVBPdkxXSlJIYmFndWNGaElnQ1NudElEbjd3cjVUSHdqU3F3eHNsb3RHZWxSazNUZEZkVDgvZitEdWo5aDNXUGlwNFE4TmZ0cWZEMjBOMWZlQlkzMHZYNDRseTUwdWFUekliZzRISzI4ek1IOUZrejBVMS9MZC93UjcvWmoxWDR4ZnRLV3Z4YzFXQmw4TytBMkY1Skt5L0pMZmtIN05DcDZaVS92VzlBbzlSWCtrZCswZjR3MG54anBsN29tdHh4WGRuZXhQRFBCTUE2U1J5QXE2T3JaQlZnU0NDTUVWK0l2aEw0TS9DMzRDK0ZvL2h6OEhkSGcwUFJMZVdhWkxhREpIbVRNV2RtWmlXWWs4QWtuQUFBNEFyK2FPSmVOL3FlV1lqTGNNdmZsb3Bkb3ZmNXBiZXZrZm91QXlaMWEwTVRVZWkxYTgxc1E2aGZnbCs1elg4cy93RHdXNjhmYWY0aytQOEE0WjhEMnJLNzZCbzVlWUE1S3lYa3BiYWYrQUlweDcxL1JwOGUvaS80TCtBZncwMWI0citQYmdRYWRwY1pjZ0VCNXBEeEhER0QxZVJ2bFVmajBCcitNWFZORStQbjdhM3hwMXp4NzRXMEM4MWpVdGN2WHVKUEpRbUNCR09JMGVac1Jvc2FBS0N6RGdWOEQ0WVpiYk1LdWZZaDh0S21tdVo2SnllK3I3TGYxUjdYRVdJdlFXQ3BxOHBhMjhsL3dUeC80Vi9EVHhEOFh2aVBvM3d5OEp3R2UvMXE2anRvd296dERINTNiMFZGeXpIMEZmM1NmRGZ3MW92dzY4R2FQNEI4T3FFc2RFczRiS0FmN0VDQkFUN25HVDdtdnkyL1lRL1lTMHI5bG15ZngvNDRtaTFIeHJmUmVVWGk1aHNZbTVlS0VuN3p0L0hKZ2NjRGpKUDZZMldxL3ZRU3hKcmo4UWVJcU9lNDZuZzhDNzBxZDlla3BQZHJ5V3krWjBaSGwwOEZSbFdycTBwZE95UG0zL2dxcDhXclg0ZGZzSWVLYk5wUWwxNG5hMzBhM1h1L255YjVmeWlqYzEvRjNYN0cvd0RCWUQ5cVMzK0xYeFUwNzRJZUZyaFp0SDhGZVo5cGREbFpkUm00a0hwKzVRQ1AvZUxWK09WZjFQd0hsYzhzNGRwKzJWcFQ5NXIxMi9EWDVuNW5uZUtXSngwdVY2TFFLL3JWL3dDRFJYNFVYUGlEOXNINGpmR0tTRW0yOE4rRjAwOVpDRHQ4L1VydU5ndWVtZkx0blAwcitTcXY5RXYvQUlOWnZnRmUvQm45aHpVUGk5cnNYazNueEsxbVMraERmZU5oWWo3TEFUeDBlUVRNdnNRZTlmb21hVm8wY0krYnJvZUJobzgxVkg5ZzNoRzB0M1ZNR3Z5dy93Q0Rqbnh0cG53dS93Q0NMWHhxMUNXVlk1TlkwK3kwZUhKd1hlL3ZyZUlxQjNKUXNmb0svVEh3aHFzVWNhK24xOWEvbFQvNFBMLzJqdjhBaEdQMkpQaHAremRwc3dXNDhiZUpuMU81ano4eldtajI3WTQ2NE05ekdjK3ExellCd2tsWXF2ekoyWi9tOFVVVVY5VWVjRmZySC93UW8vNVRCZnM4ZjlqbllmemF2eWNyOVkvK0NGSC9BQ21DL1o0LzdIT3cvbTFBbnNmLzBQNWFQK0M2di9LWUg5b2ovc2ROUS84QVFoWDVQVitzUC9CZFgvbE1EKzBSL3dCanBxSC9BS0VLL0o2ZzNXd1YralAvQUFTUDhGdytQZjhBZ3BGOEl0RHVGM0pEcmkzNUJ6ai9BRUNLUzdHY2Y3VVFyODVxL1hmL0FJSVVSckovd1ZBK0hJWVp3TlRJK28wKzRyNC9pR3BLamtPTnF4M1ZPZjhBNlN6MHNHazhYU1Q3cjh6L0FFVnRNdC9rSmIxci9OMS80TFJpNlgvZ3AvOEFGOWJycU5XajIvN24yV0haL3dDTzRyL1Nnc2JZcW0zdVRYK2ZkL3djVC9ESzg4QmY4Rkt0YThSeVFsTGZ4Ym8rbTZyRStNSzVFWDJXVEI3a1BBYzEvR1hoTFNoaDgwcUwrYW0vd2FQMGZpQ281MGt1elA2R1ArRGFqOXVLeCtOWDdNTnoreVg0d3ZDM2lmNGFrdllpUnN0UG90dzVNZTNQWDdOS1dqSTdJWTYvcEorSVBnUHdoOFYvaDNyWHd1K0lOa21vNkg0Z3NwdFB2N2FUN3NzRTZGSFUrK0R3ZXh3UlgrVGoreHArMWo4Ui93QmlqOW96dzMrMFQ4TDVEOXUwT2NmYUxWbUt4WHRuSmhiaTFseC9CS25ISU8xc01PUUsvd0JTYjlsMzlxSDRVZnRmZkFyUlBqNzhHcjViM1J0YmhEYk1qemJXZFJpVzJuVWZjbGliS3NEOVJrRUd1SHhJeUt0aytaZjIxaEZhblVkN3I3TTkzNlgzWHo3SHBaRmlvNHVsOVdxYngvRkgrYTEvd1ZBLzRKMC9FZjhBNEp6L0FMUlY3OE90Y2ltdlBDV3F5U1hQaHJXR0dVdTdQZHhHN0FCUmNRNUNTcHh6aGdOckN2elpQSEZmNjB2N1dQN01Id1MvYkgrRVYvOEFCVDQ5YU1tcmFSZUF0RXd3bHhhVGdZUzR0cGNFeHlwbmdqZ2poZ1ZKRmZ3YWZ0Ly9BUEJCZjlxdjlrblV0UThaL0NHMG0rSkhnTkdhU083MDZNdnFOcEYxQXZMTk10OHZReVJCbFBVN2VsZnVYQnZpRmwrZFVJWUhOSnFHSVdtdWluNXA3SjkxOTNsOHhtdVJWOExKMXNNdWFIbHVqOEphS211YmU0czdoN083amFLV0ppcm80S3NyRGdnZzhnajBOUTEvVFBvZm5nVitydjhBd1JYK09WcjhEdjhBZ29KNFJsMVdYeWJEeFNzM2grZGljS0d2VnhBVC93QnQxakh0bXZ5aXJYOFA2NXF2aGZYYkx4TG9jcGd2ZE9uanViZVJlcVN3c0hSaDlHQU5lSm1XQ2htT1gxc0JVMm5GeCs5Vy9BN01QV2VIcndycjdMVCs0LzFLOVFuMmc4MTRyOFd2QXZobjR2OEF3NzF6NFYrTm9CYzZSNGdzNXJHNmo5WTVrS2tqMFpTZHluc1FEWG0vN01YN1Fta2Z0TmZzNmVFdmpmcEJWZjdlMCtPVzRqVTU4cTZUOTNjeGY4QWxWZ1BiRmVyWHVvcWlzdnJ4WCtSVlNsaU11eGtxVW00enB5dDZOUDhBelA2MWk2ZGVpcHJXTWwrRFA4NGI5bzM0RmVMdjJhdmpYNGgrQ3ZqYU1yZTZGZHZDc244TTBCTzZHWmZWWll5ckQ2NDZpdkVxL3N4LzRLdi9BUEJQTzkvYkEwRFRQaVA4SW9iZVB4M28yTFpoTTZ3cGUyVEVueTNrUEFlRmlXakxkaXkrbGZtdjhHLytDRUhqSzdrajFEOW9MeGZiYVhDUUNiUFJrTnpNZlVOTktFalQ4RmF2OUc4cTQ4eVN2azlMRzVoWFVLbHJTanJmbVc5a3RiUGRIODlZcklNZERHU280ZURjZWo2VzlUK2ZsSTNkeEdnSlpqZ0Fja2s5aFg3ei93REJJLzhBWWgvYlIwYjQ3ZUgvQU5wYnc1cWMzd3kwblNwQTczbDNIdXVMKzFmSG0yeVdUNDh5S1ZlR2FYYW80WmNzQlg3UC9BajlnLzhBWlMvWnNTSzUrSC9ocUs1MVdMNXY3VTFJQzd2Tnc3cTdqYkgvQU5zMVd2cXFYV1h0OHNqSG5pdnkzT3ZFeU5hRXNObEZIUjZjMC8wai9uOXg5Vmd1R0pRYXE0dWVxNkwvQURQdEh4VjhUMzFZdVhmSU9lK2V0ZUE2ek1MdVV1dkFyODIvMm9QK0NqUHdLL1pUc0piUHhIZmYyMzRrS0h5TkZzV0RUNzhmS1oyenRnVFBkdm14MFUxK04vaFgvZ3ZCKzBCcDNpUzZ2UEdYaFBSZFYwdWFVdERhd05MYlN3eGs4SUo4eWJpQi9FeWMxK0UwdUVPS2VJNkx4MkhvMmowNW55ODNwZmYxMFhtZlZWc3p5N0ExRlJxVDE4dGJlcC9TL3dDS3RCMGJXN1NTeDEyMGd2b01odkt1STBsVEk2SGE0SXlPM0ZlVVhlbjJHandDeTBpM2l0TGNEaUtGRmpUci9kVUFmcFg1WjZYL0FNRjB2MmU5WXNsYnhONFIxM1RyZ2o1bGhhM3VVejdNWGpKSDFBcmd2R3YvQUFXbStCSnRKRzhLZUY5YXZaOGZJdHdZSUVKN2JtRHlFRDZBMW5RNEo0dGkvcThzSkszcXJmZmV3UE44cXR6cXF2dWQvd0FqOVROUXZmTGJIZXZ5cy9iZi93Q0NnMmlmQnZSN3o0YS9DUzhTOThXM1NORkxQRVEwV25CaGdzVDBNK1B1ci9DZVQyQi9NdjQ3L3dEQlRENCsvR08wbTBIdytZZkNlbHovQUN1bW5zeHVIVS93dGNOaHNldXdMbXZ6MmsvZXNYbFlzeEpKSk9TU2VwSjlhL3BIaHZ3N2VHcXh4bWVOTnJWUVdxK2I2K2krOCtEekhQNDFJdWxncjY5ZjhpQzR1Ymk4dUh1N3Qya2xsWXU3c1N6TXhPU1NUeVNUeVRVTk9jQU1RS2ZERE5jVEpCYm8wa2pzRlZWQkpaaWNBQURra25vSy9xMnlXeCtWbnVYN012d0E4WS90UmZIYnd6OEN2QTBUUGZlSWIxTGRwRlhjSUlBZDA4Nzlna1VZWnlUNlYvcXUvczErRVBDZndZK0dmaDM0VCtCNFJiNlI0YnNMZlRyUk8vazI4WWpCYkhWbXhsajNKSnIrWHovZ2lyK3dXUDJXZkJjdnh2OEFpdGFyRjQ1OFV3S3NVTGpMYWRZTmh4Q1FmdXpTbkRTK2dBWHFHcitsL3dBRGE1R2hqQ05tdjVQNGg0bHA0M00xaGNMSzlPbnBmdkxxL1JiSDNlQ3drcWRMbXFMVm42UGVFL0VETnRqSGZBci9BRFV2K0RtNzlzdGYycS8rQ2xlcStCL0Q5K0x6dzU4S2JOUERObUkyM3hHOFJqTHFNaWtjYnZ0RGVVMy9BRnlGZjJZLzhGSHYrQ2czaC84QVlEL1k0OFNmR3RwbzM4UlhFTGFaNGN0V1licDlVdUVZUW5ibkpTRG1hVEg4SzQ3aXY4c0hYZFkxVHhCck4zNGcxeWQ3cTl2NTVMaTRta09Ya2xsWXU3c2U1WmlTYS9ZZUdaVHhGQjRtVzJ5UEZ4NmpCcUNNdWlpaXYxSStlQ3Yxai80SVVmOEFLWUw5bmovc2M3RCtiVitUbGZySC93QUVLUDhBbE1GK3p4LzJPZGgvTnFCUFkvL1IvbG8vNExxLzhwZ2YyaVAreDAxRC93QkNGZms5WDZ3LzhGMWYrVXdQN1JIL0FHT21vZjhBb1FyOG5xRGNLL1VmL2dpeDRydC9DSC9CVC80Ulh0MndXTzkxV1hUems0RzY5dFpyZEIrTHV0Zmx4WHRmN05ueEovNFU1KzBONEcrTEpiWXZoclh0TzFKbTlFdHJsSkcvOGRVMTRlYVlaNHpMY1JoRXZqaEpmZW1qcm9UOW5XaFBzMGY2MnVuNkZKSXVkb3g2MS9MSi93QUhUZjdLOS9yM3dPOEJmdFZhSGJHUi9DZDlKb21wdW95VXROUS9lVzd0L3NyT2hYMk1nOWEvcis4SWFmWmE3WndhbllNcjI5ekVrOFREa01zZ0RLUmpqQkJyelA4QWF6L1pNOEYvdGFmczNlTVAyYy9IT0YwL3hicHMxbDV3WExXOHhHNkM0WFBHNkdaVWtIKzdYK2RYQ2VQL0FMSnh0REZ6Mmk3UDBlalAwek1JZTJVcWE2N0grT1FLL1ZQL0FJSmEvd0RCVTM0c2Y4RTJmaWxMZmFha211ZUJOZWtqWFh0Qlo4TElGNEZ6YkVuYkhkUnJ3cDZPUGxmakJYNEcrUEh3VStJUDdPUHhrOFMvQXY0cDJUMkhpRHd0ZnphZmV3c0NQbmliQWRjOVVrWERvM1JsWUVjR3ZKYS8wVnhtRHdXYjRHV0Z4VVZPbk5iZEduczErYWFQeldqVnE0V3NxdE4ya2ovV00vWngvYXQrQm43WVB3dnMvakI4QWRlaDFyU2JwQjVpZ2hibTBsL2lodW9TZDBNcTkxYmc5VkpHRFhyMTNkTkMyOEhuMUZmNVRQN04zN1ZYeCsvWkg4ZngvRXI5bjN4TGRlSHRUQUNUQ0Z0MEZ6R0RueTdpQnN4eW9mUjFPTzJEelg5WEg3SlgvQnkzOE5QR0ZyYStGZjJ5ZkRzdmhyVUFvVjliMFpHdWJHUnY3MHRxU1pvY24rNFpCN0FWL25oeE40VjV4bDFXV0p5SmUycGIyKzNIeXQ5cjVhK1IrKzVaeEpnOFFsU3hudVM3OUgvbDgvdlAyNi9hSy9ZRS9ZeS9hY25sMVA0MmZEelNOV3Y1UVZOL0hGOWt2Znh1Yll4eUgvZ1RHdnlLK0kvL0FBYmlmc1ErSTdtYSs4QzY5NG04TWh6bFlFdVlMeUZQWmZQaTh6SDFrSjk2L1lENFVmdHEvc3FmdEMyUXZmZzU0LzBQV3kyTXd4WGNhWEM1SFJyZVVwTXA5aWxlMjNkMFNtNk1iZ1JrRWNqbXZ5WEM4UmNXNUMvcTBjUlVwMit6Sy84QTZUTC9BQ1B1NVpibE9QWHRKUWpMelgrYVA1YzliLzROcWZobEN4YlIvaXBxU0tEd0p0T2hjNDl5c3EveXJsaC93YnFmQ2pUR0g5ci9BQlAxU2M5eERZUUorUmFScS9wODFTNWNRdVNEelh6ejR2MUtlQlpHT2NEc0srN29lSVBHRlgzWGkzLzRESC9JOHVYRG1UeC81Yy9pL3dETStMLzJRLzJZZkMvN0QvdzN2ZmhWNEo4UzZucm1tM2QyYjBMcVhsWWdsWlFzbmtpSlZ3cjdRU0NUeU0rdGZRbDc0MmpKYkw4LzU5NitlL2lMOFd2REhocEh1UEVPcjJkZ2k1TzY0bmppQXg3dXdyNWo4TGZ0Vi9CMzRpZUtwZkJ2Z1h4VnAycmFuR3JTbTN0cDFkaXFuQktrY05qdUFTUjNyR3BoY3p6U3JVekhFeGxKdldVdVhUMWRsWTdvUENZV0VjTkJwZEVybjMvTjRzRTNCYjh4V1hOcllremh4aysxZlBOdjRua2R2bWJLa1Z0Mit1RjJ3ckVWNGtzUHl1eDZQS3VoNGQrMEovd1VJL1pyL1oybW0wbnhscnEzK3N3QWc2WHBvKzBYS3NQNFpNRUpFZloyQjlxL0JQOEFhVy80SzMvSGo0d3d6ZUh2aGVuL0FBaGVqT3pMdnQzMzM4cUhqRFQ0SGw4ZFJHQWY5bzErei83VHY3RXZ3Ry9haXRYMUx4Tlovd0JsK0lkbTJMV0xKUWsvSFFUTDkyWmY5L25IUmhYNEVmSGovZ21qKzBkOEhMaWU4MEN4L3dDRXQwWk1zdDFwaWxwUW8vNTZXM01xa2Q5b1llOWYxTndYUjRMYWhPdC9IWC9QeTFyL0FOMzdQcGZVL0lNOWVlS1RqU1g3dis3ZS93QStwK2ZkemQzVi9kUGUzMGp6enlzV2VTUWxtWmoxSlk4a24zcXUvd0I0MWJ2YkMvMHE4YXkxT0NTM21qT0dqbFVvNEk3Rld3UlZSeUdZa1YvWWlhdFpINGk3Mzk0YlJSUmoxcGlDaXV1OEkrQWZHL2o3VUYwdndWcE4zcXR3M0FTMWhlVS9qdEJBSHVUaXYwTitEZjhBd1RDK0xQakNWTlErS2wzRjRZc3NnbUVZdUx0MVBYQ3FmTFEvN3pFKzFmUDQ3TmN1eTZEbmpLcWo1WDErN2M5TEQ0UEZZcVhMUWczK1gzbjV3ZUhQRFBpSHhocmR2NGI4SzJVK28zOTI0amh0N2RESkk3SG9BcWdrMS9TMy93QUU2ZjhBZ212by93QUdOUnNmalY4ZVlZZFE4VlFrUzJHbTVEd1dEZFJJNTZTVGp0ajVVUFRKNUh1djdQZjdOM3dkL1o2MDQyL3c3MHBJN3lSQWsxL1BpUzdseDF6SWZ1Zy8zVndQYXZzclROWWRBb0I2Vi9MWEVuR1dKekdqTEI1V25DRDNsOXByOUYrTFAwekJaQ3FMVlRFdTh1M1JmNW4yWjRlOFdMRHRZbmo5UWZldlliajQ1K0Z2aDE0VXZmRy9qVFVZZE0wclNZSHVicTZuWUxIRkZHTXN4UDZBZFNlQnpYNXNlTGZqTjROK0UvaFc2OGNmRUhWSWRLMHV5WGRMUE0rQVBSVkhWbmJvcXFDVDJyK1lMOXYvQVA0S1ArTlAydHI4K0FQQ0RUYVI0RHNwdDBWcVR0bHZuVW5iUGM0N0Rxa1hSZXB5M0kvT09HdUhNZG5XSlhKN3ROZkZMOUYzZjVkVHF6REVVTUZEWFdYUkRQOEFncVYvd1VSOFUvOEFCUUw0OURYN2Q1cmJ3VjRjMzJuaDZ3aytVaUppUE11WlZHZjMwNUFKL3VxRlhzYS9OaVd3dW83T0svbWhkWUptZElwQ0NGZG85dThLZWhLN2huMHlLaTByVE5RMXZWTGJSdEloYTR1N3VWSVlZa0dXZVNSZ3FxQjZra0FWK2huL0FBVUMrRTFqK3p6RjhMZmdFaksrbzZMNForMjZvNmpBYSsxRzZsa201NzdkZ1FFL3dxSy91cW5QQjVkTEQ1VFIwYlRzdktLMWIrYld2ZG41TEwydGZueEV1bHIvQURQem9sVlZJMmpGUlZQUDFGUVY5RWNBVitzZi9CQ2ovbE1GK3p4LzJPZGgvTnEvSnl2MWovNElVZjhBS1lMOW5qL3NjN0QrYlVDZXgvL1MvbG8vNExxLzhwZ2YyaVAreDAxRC93QkNGZms5WDZ3LzhGMWYrVXdQN1JIL0FHT21vZjhBb1FyOG5xRGRiQlIxNG9vb0dmNnRYL0JCZjlxR3gvYXYvd0NDYXZ3KzhWWGQwTG5XdkM5cVBER3JnbkxyY2FXRmlqTDkvd0I1YitWSUNldWEvYUc1aWhXMjNESEg2MS9uRmY4QUJyYiszeGFmczgvdFdhbit5YjQ2dWxnOFBmRllSaXdrbGJha0d0Mm9Qa0QwSDJtSXRGN3VJeFgraGhybmlmN0pwN3ZJMkd4NjEvbTV4YmcvN0J6eXZobXJSbStlSHBMVnI1TzZQMVRBWHhsR0UxdXRHZnlNL3dEQnpML3dTeWY0NGVIVy9iditBdGg1M2l2d3phQ0h4UFl3REwzK21RQTdMdEZBK2FhMVg1WDd0RmorNXovQkVJMlBJRmY2NnZ4WCtJMFVNVTZ5dUNDQ0NEeUNDT2hIZk5md2dmOEFCVzMvQUlKbFd2Z2p4WnFuN1NuN01WZ0c4TzNqdmRhdm9sc3BMV0VqSEx6MjZBYzJ6SGxrSE1aNmZKOTM5ZDhQK002YlVjaHpTVnYrZmNudC9oZi9BTGI5M1kyemZJNm5zdnIyR1YvNWwrditmM244OUJSbEdTS0ZiYm4zcWRqdVFLdk5SZVhKNlYvWTUrU2o0cmlTQjFsZ0pSMU9WWlRnajZFVjdINFgvYVMvYUc4RWhWOEgrTy9FR21LbjNWdHRTdW8xSC9BVmtBL1N2RmFLNXFsR2xWWExWaW12TlhOWTFKeGQ0U3NmVmt2N2RYN1o4dzJ5L0ZUeFN3OTlVdWYvQUl1dk9QRUg3Ulh4L3dERmJ1L2lieHhyMStaT0c4L1VibHdSOURKajlLOGFvcmpoZ2NGVGZOVG94VDhvci9JM2xpTVJKV2xVYitiTHQ3cVdvNmxKNTJvenlYRGVzamxqK1pKcWJSZGExZnc1cXR2cm1nWFV0bmVXcmlTR2VGeWtpTU9oVmh5RFdaUlhwY3NlWGx0b2MzTks5NzZuN21mc3JmOEFCVWJUN2hMZndYKzBqbUNZWVNQVzRVK1J1dysweEtQbFBySWd4NmdkYS9hand0NHEwUHhUbzBIaUh3emV3NmpZM0tob3A3ZVJaSTJCOUdVa1YvRVhYcS93ditOL3hYK0RXcERWUGhycjEzcExnNVpJcENZWDluaWJNYkE5OHJYOC93Q2Q4QTRMSFRlSXkyWHM1UHA5bC81ZkxUeVAxRExlSjYrSGlxV05qenJ2MS80Si9hT2w2NXFyTGZneUFudDM5eFg0QS9Dei9ncng0eDAxRXNQakQ0ZWgxUlFNRzcwNS9zOHZIOTZKOTBiZmdWcjdYOEgvQVBCU3o5bDN4Z0ZXOTFhNDBPWnYrV2QvYnVvSC9iU0x6RS9NMS9QR0w0T3o3QlNibFFjbDNqcitXdjRINnBRenpLOFF2ZHFwZXVuNW42RjYzOEsvaEI4VVltdHZpVDRaMHpXMWJnbTh0bzVYL0J5dTRmZ2E4aTFUL2dsMyt3YjRuVnJwL0NEMkRNU1NMTzl1WWdDZlJUSXdBK2d4V1Y0Vi9haytCR3NLcytsZU10SW1CT09idUpUejJ3ekEvcFh2R25mR3p3TGNRbHJiWE5Qa0dPTnQxRVIvNkZYd1ZTZkUrQjl6Q1Zhc1BKT1MvQTlaMHNweFB2Vll3ZnJZK1lyei9nazUrd3hha3l4YUpxRGJUOTF0Um14K1BTcjJsZnNOZnNnZUFpTG5RL0ExakxJbnpDUzhNbDJSajJuWndQd0ZlNmF2OGRQaDNwOEx5YWo0aDAyRkZ5Q1h1NFZBK3VYcndqeGIrMTcrenBvZnk2dDQxMGxCZ2tySGNMSzJQcEh1TmV0aHNYeGhpdjNWU3RXbDVYa2NkVERaTFJYTW9RWDNIcGY5bGFONGV0ZjdQOFAyY0ZoQU9CRmJ4ckVnSHBoQUJWWHpoRzNKNXI0UDhiZjhGS2YyWXRFZDEwcSt2ZGFjRWpGcGFzcTUvd0IrYnl4K1dhK092aUYvd1ZYMXU3UjdiNFllR1k3WFBTNDFHVXl0K0VjVzFSK0xHdnZjSHdybitMYWxLZzFmckxUODlUd2ErYzViUVg4UlB5V3Y1SDdpTHJGdlpRUGNYTWl4UklDek81Q3FvSFVrbkFBK3ByNGIrTzMvQUFVMStEM3dtZ2swcjRmc1BGbXRJR1hiYnVSYVJ0MC9lVDR3M1A4QURIbjZpdndYK0tuN1IveHArTXN6SHg3cnR4YzJ6SGkwalBsV3lqMEVTWVUvVTVQdlhpS3R0NHhrVis1NWR3SmhxZHA1blBtZlphTDc5MytCK2Q0dmlPcFV2RENSdDV2YytnUGp4KzBqOFhmMmovRUM2NzhUTlVhZElpZnM5bkYrN3RiY0h0SEdDUm4xWTVZOXpYZ2hod0NjMUxrams5Sy9TajloTDloTFdmMmhQRU50NCsrSTBFbGw0THRaQTJEbEpOUVpUL3E0dittZVJoNVB3SFBJL1dzWGlzdXlQQU92V3RDbkJhSmZrbDFiUGhhVkxFNWppT1NGNVNmOVhaOVQvd0RCSS84QVl5dU5hMTZIOXFYNGlXeFd4c0daZEJnbFgvWFRqS3RkWVA4QURGeUkvVnVSOTBaK012OEFncUg4UUlmSC93QzJyNHFhQ1FTeGFOOW4wcEdCeU0yMFlFZ0gwa0xBKythL3FNK0lIanZ3aCt6L0FQQkRXUEhseEZGWTZUNFkwOW5oZ2lVSWc4dGRzTUtLTUFibjJvb0hyWDhRWGlMeERxWGl2eExmK0t0YmtNdDNxVnpMZFR1ZVMwa3psM1A0a212d0hndkdZemlUUHNaeEhpVmFFVjdPQzZKWHUvblpLL216N1RONkZMTHNKU3dGUFZ2VnZ2MC9yME1tZnFLZ3FXVmxZamFjMUZYOVNINXNGZnJIL3dBRUtQOEFsTUYrengvMk9kaC9OcS9KeXYxai93Q0NGSC9LWUw5bmovc2M3RCtiVUNleC85UCtXai9ndXIveW1CL2FJLzdIVFVQL0FFSVYrVDFmckQvd1hWLzVUQS90RWY4QVk2YWgvd0NoQ3Z5ZW9OMXNGRkZGQXpWMFBXOVg4TTYxWitJOUF1WkxPLzArZU81dHJpSmlza1UwVEIwa1Fqa01yQUVIMUZmNlpIL0JNWC9ncDFvWC9CUW45a20wOFdheGRSeGVQdkRjY1ZoNG9zZ2RyQzRWY0pkeHFUL3Fib0F1TWNLKzVlMWY1a1ZmV2Y3Ri93QzJIOFUvMkpQalpaZkdINFpURjFBK3o2bHB6dVZnMUN6Y2p6SUpjZlRjall5akFFZHhYNGZ4NXdtdUtzbzluaDNhdlQxZy9QckZ2dEw4SFpuMXVUNWhITDhVcDFWZUQwZitmeVA5Q3Y0Mi9FTnJlU2N2THdjMStjbmlYNGpHYlVaTnpqQnlNSG5nK3Vjam1zaTIvYW0rSDM3VHZ3dXRQaTU4THJ6N1JwMThuNzJCMi9mMnM0R1pJSmw3T2gvQmhnamdpdmovQUYveFhNTDl0N1l5Zld2NGZ5ZktLOFZLampJT000dXpUM1RQNmc5dFQ5bkdyU2QwOW4zUGczOXMvd0Q0SjBlSFBIdHpkZkUzOW5TS0hUZFdrTFMzV2o1RWR2Y0hxV3QrMFVoUFZQdUU5TnZmOEo5YzBQVy9ET3JYSGgveEhhVFdOOWFzVW1nblF4eUl3NmdxY0VWL1dIcHZpYWN2dDNaQjk2ODIrTlg3T0h3ay9hUjByeVBIVm41ZXBScHR0OVN0c0pkUmVnM1l3NmorNjRJOU1kYS9xL0pPS3ErWHhXRXpPODRMYVhWZXZkZmo2bjVWbW5EOUxHU2VJd1h1eTdkSC9sK1IvTEhSWDIzKzBSK3doOFovZ1EwMnUyMXUzaUh3OHB5dW9XU0ZtalgvQUtid2pMeDQ3bmxmOXF2aVhIZXY2UHdtTXd1T3BlM3dkUlNqM1g5YUg0cGlNTlh3dFIwc1JGcCtZbEZGRmVrY1FVVVVVQUZGRkZBQlJSUlFBSG1rd0tXaWdQTUR6UU1lbEZGTzQ5OXdvb3E1WWFkcUdxM2FXR2x3U1hNOG5DeHhJWGMvUlZCSnFXMGxkaHEzWkZPck5uWjNlbzNTV1ZoRTg4MHAycEhHcFptSjdBRGttdnFud1greUQ4UzlaV1BVZkdNWTBPeWJuRTNOd1I3UkE1WFArM2o2Vjl3L0M3NFdlQlBoaHRmdzlhaDd6N3JYYzJIbVAwT1BsSHN1Sy9POHk0bXkvQXhjYVQ1NWRrOVBtejZuQ1pSaWNTMDVybFhuL2tjSit5Myt3dEZxbDdiZUwvamtoOGxDc2tPa3FlWHh6L3BMRG9QK21hOCtwSFN2Mys4QUpwOWphd2FkcGlKQmJXNnJIRkZHQXFJaWpBVlZIQUE5Qlh3bDRLMUNhU1FCdWhQYjFxRDlwLzhBYTgwdjltWDRmdGJhREpIY2VMdFRqWmRQZ0p5SVFlRGN5ais2aCs2RDk1dllHdjVRemF0bTNGT09oaG82dHZSZEkrZitiUDJIRFVjSGxHR2RWNlczZlZuemwvd1Y1L2FzaTFtNHRQMldmQmR5R3Q5UGtTODF5Uk9qWEFHWWJiUGZ5d2Q3ais4UU9xbXZ3cXJTMWpWOVQxL1ZiblhOYW5lNnZMeVZwcDVwV0xQSkk1TE16RThra25Kck5yK3hzaXlpaGtlV1U4dXcvd0JuZDk1UGQvUDh0RDhNeDJMcVk3RXl4TSt2NExvRkZGRmZYSGpoWDZ4LzhFS1ArVXdYN1BIL0FHT2RoL05xL0p5djFqLzRJVWY4cGd2MmVQOEFzYzdEK2JVQ2V4Ly8xUDVhUCtDNnYvS1lIOW9qL3NkTlEvOEFRaFg1UFYrc1AvQmRYL2xNRCswUi93QmpwcUgvQUtFSy9KNmczUVVVVVVEQ2lpaWdENkovWnovYVUrSWY3T0hpMDYvNFJtTTFqYzdVdjlQa0o4bTZqSFkvM1hHVHNjY2ozR1JYN2tlQVBqWjRDK092aDVQRnZnZTQrY0JmdFZuSVI1OXM1NnE2OXhuT0hIQi9TdjVzbzVObWVNNXJyZkJmanZ4WjRBOFF3K0p2Qmw3SnA5N0QwZU04TU82dUR3eW51cEJGZm4yYzhQNGJNLzM5UDNhbmZ2NVAvUGMreXl6T0syQi9kVDFoMjdlaC9UTFkzdTFnTThpdlNkSDFVREJCK29yOHNmZ2YrMjM0UzhiK1I0ZitJL2w2THF4d29uemkxbWIxeWY4QVZzZlJ1UGZ0WDZCYVJxaXE2dXJobFlBZ2c1QkI5Q00xL01PWjVkaXNCTjBzVEN6NzlINk0vY2NGamFHTGh6NGVWLzA5VWZWR2s2bDVtRWZCVWpIMUh2NjE4amZIYi9nbkw4QmZqd1p0YzhQUi93RENKYS9KbGpjMktEN05LM3JMYjhMejNaQ3ArdGUwNkhyUUlBeWNWN0RvdXI0SzRhdnp5R094K1YxdnJHWDFYRitYWDFXeitaOUhVdzJGeDFQMkdKZ3BMei9Uc2Z5NC90RC9BTEQzeCsvWnZlVFV2RmVsblVORERZVFZiRE0xdGp0NW1BR2lKOUpBUFltdmtHdjdwOU0xQ0c1Z2UwblZaSXBWS3VqZ01qS2VDQ3A0SVBvUlg1MS90TWY4RXEvZ244YVV1ZkZId25NZmd6eEZMbDlrSzUwK1p6ejg4SS8xUkovaWo0OVZOZnVXUytKdUhsS09GejZISS81MXF2bXQxOHIvQUNQeW5NZUQ2aVRyWlhMbVg4cjMrVDYvZ2Z5MlVWN3Q4ZVAyYmZqQit6ZDRtLzRSbjRyNlRKWW1RdDludWsvZVd0eXFuNzBNdytWaDN3Y01PNEZlRTEvVTFDdlJ4TktOZkR6VW92WnAzVFB4YXJTcVVadWxXaTAxMFlVVVVWMUdBVVVVVUFGRkZlOWZCMzluSDRuZkdxNEUzaG16OGpUbGJiSmYzSHlRTGpxRlBWMjlsQjk4VngxOFJSd3RKMXNSSlJpdXJPaWxTcTE1cW5SamR2c2VEWUpyMy80VS9zeGZHYjR4RkovQ2VrU0paTWNmYkxyOXpiajNETnkyUDlrR3YxVitEdjdHWHdxK0dma2FuclVJMS9WRXd4bXVsSGxJNC81NXhjcVBZdHVOZmRHbHhCWVZTSUJFWGhWQXdBUFlEcFg0aG1YRzFLbmVubHNPWi96UGI1TGY3N0g2amd1R0p5U25qWlc4bC9tZm5YOEx2K0NadmdqU0dqMUQ0cmF2TnJFb0dUYTJlWUlNK2hjNWtZRDIyMTl1Nkw4Ti9oZjhKdEliVHZBZWpXbWtnamw0b3g1amY3MHJaZHZ4YXZYWXZsQlpqd0s4bThhNnZ2M0pIL0Q2MStMWXJPTXp6S1grMVZXMTIyWDNJL1JxT1hZSEJ4L2NVMWZ2dS92UEFQSEYrSkpTaUhyMHJpdE1nRXR3aEl5U2FrOFZhcGEyd2x2dFRtU0NHSWJta2RncUtCM0pQU3ZoL3dDS1A3V1NhY2t1aGZDdzc1U05yYWd5OEw2K1NwNm4vYUkrZzcxNk9BeXJHNWxVVkxDeDA2dDdMK3Z2UEl4ZUx3K0VYUFdldlJkV2ZZbnhlL2FaOE5mQVhTMnNyUlUxRHhCS21ZTFRkeEhucEpNUjBVZFF2VnZwelg0MWVOUEduaVg0ZytKYnZ4YjR1dTN2Yis4ZmZKSS82QURvRkE0QUhBRllGOWYzdXFYY3VvYWxNOXhjVE1Ya2trWXN6TWVwSlBKcXJYOVBaUmtlRnllbS9aSzgzdkx2NmRrZmpPT3pHcmo1Ky9wRmJMK3VvVVVVVjlxZlBCUlJSUUlLL1dQL0FJSVVmOHBndjJlUCt4enNQNXRYNU9WK3NmOEF3UW8vNVRCZnM4ZjlqbllmemFnVDJQL1YvbG8vNExxLzhwZ2YyaVAreDAxRC93QkNGZms5WDZ3LzhGMWYrVXdQN1JIL0FHT21vZjhBb1FyOG5xRGRiQlJSUlFNS0tLS0FDbnhrQndUVEtLQUhzNFlZd0JYMFg4SHYyby9pajhIWkk3UFRibiswTkxVak5sZEV1Z0gvQUV6YjcwZi9BQUhqMnI1eG9yaXhHR29ZcW02V0pncEo5R2RWR3RWb1RWU2pLelAzcytDLzdiWHdoK0lKaXNOVnVqNGYxRTRIazNyQVJzZlJKdUZQUFpzR3YwTTBQWElwbzBtaWNPckFFRlNDQ1BVRVpCQnIrUWV2YnZoaiswWDhaZmhITkYvd2hXdlhFRnRFYy9aWlQ1dHVSL2Q4dDhxQWY5bkJyOEZ6YmdLamlFNTViVTVYMmVxK1QzWDRuNmZnT0tLbEswTVhDNjdyZjdqK3V6UTlaR1FRZUQrbGVwV2VyNWpDNTRGZnp5ZkN2L2dxcExZTkhaL0Zqdzd2QndHdXROZkgxSmhrUDhuL0FBcjlMdmd2KzJsOEJ2alBlUjZONE8xeFUxRi91MmQ0cHQ1bVBvZ2ZDdWZaV0pyK1dNNTRRenpMK2FyWG9OeFhWYXI4TnZtZnN1Qnp6THNWN3RPcXI5bm96N0wrSVhnM3dMOFYvQ3R6NEsrSW1tUWF2cGQwcER3VGdNQWY3eW5xampxR1VnanRYODNIN2FYL0FBVG44Uy9BZGJuNGpmQ3RwZGE4SWc3cFV4dXVyQUgvQUo2Z2ZmaUI0RWdISEc0ZDYvb3cvdEZzWnlhY0x5QzZqZTF1UUpJNVZLT2pnRldVakJCQjRJSTZnMXg4TjhTWmx3NWlPYkR5NXFiZnZRZXo5T3o4L3ZPak5zb3dtYlVyVkZhUzJsMVgrYThqK0lxaXYxci9BT0NobjdDOFh3cWttK09Qd2d0VC93QUl6Y3kvOFRDeWpVa2FmTEllSFhyKzRkdVA5aGpqb1JYNUtWL292bFdhNFRPY0ZESDRLVjR2NzArcWZtaitVTWRncStBeE1zTmlGWnI4VjNRVStPT1NhUllvbExNNUNxQU1razlBQlRRTThDdjNSLzRKNS9zUUxwdmgrMC9hSitLOW9HdUx0UE4wU3ltVUVSeG43dDI2bitKditXUVBRZk4xSXh6WjFuT0V5VEJQR1lwK1NYVnZvbCt2WkY0REExc3d4S3c5SDV2c2p4SDltTC9nbjVQcUZwYmZFSDQ2d3RGRElCSmI2UWNxN0RxR3VTTUZRZW9qSE9PcEhTdjFJVFJkTzBpeGkwclNiZU8ydHJkZHNVVVNoRVJSMlZSd0JYdEdxMm0xanVIV3VBMUMzQ2ZNZXdKUDByK0w4d3ozR1p6WDlyaVphZElyWmZMOWR6K2s4RmwyRnkrbDdLZ3RlcmU3T0dhSGErYTZ2U1Z6SG4vUFN2anY0ai90amZBZjRlMzB1bXphb2RUdTRTUThOZ2htd3cvaE1tUkdEL3dJNHI0MzhkZjhGSy9GOXpFOWg4TWREZzB4RGtMYzNqZWZMOVJHTnFLZnJ1cjZmQjhPWnpqa3BRcFdUNnkwL3dDRCtCNW1Kem5MOE0zejFMdnN0VDloZkZYaURUUERXa1MzK3IzRWRyQkd1WGxsWVJvbzkySnhYNWZmR2Y4QWJXOEE2Sk5McFhndmRybDB1UUpFK1cyRGU3OVgvd0NBakh2WDVqZVB2aTc4Uy9pamVHODhlNjFkYWtkMjRSeXVmS1UvN01Zd2kvZ0JYQkprSURYN1RsdkJlR29XbmpwODc3TFJmNXY4RDgyeHZFdFd0ZUdGanlydTlXZWgvRUw0citOdmlSZEdUeExlRm9RY3BieC9MQ3ZwaFIxUHVjbXZNNmMvTEUwMnYyU2xScFVJS2xSaWtsMFIrWlZLazYwM1VxU3V3b29vcm9Nd29vb29BS0tLS0FDdjFqLzRJVWY4cGd2MmVQOEFzYzdEK2JWK1RsZnJIL3dRby81VEJmczhmOWpuWWZ6YWdUMlAvOWIrV2ovZ3VyL3ltQi9hSS83SFRVUC9BRUlWK1QxZnJEL3dYVi81VEEvdEVmOEFZNmFoL3dDaEN2eWVvTndvb29vR0ZGRkZBQlJSUlFBVVVVVUFGRkZGQUJWaTF1cm14dW83MnlrYUdhRmc2T2hLc3JLY2dxUnlDRDBJcXZSUnZveDN0cWorbXY4QVlrK1Blc2ZHcjRGMmVyK0paRE5xMmx6UHA5NUt4NWxhTUt5U0gzWkdHZmNFOTYreG9kVlVFRUU1cjhCdjJIUDJwZmhSOERmQW1xK0YvaUJjWEZ0Y1htb2ZhWTJpaGFWTm5sSW5KWGtISVBhdjAwOEhmdGVmczllTVowdGRMOFZXY2NybkNwZE1iY2srbjcwS1Axci9BRCs0bDRjeHVIemZFVk1KaHBleWJ1bW90clZYNmRMbjlRNVJtMkdxWUdsR3ZWWFBhenU5VDlIZEEwWFEvR1doM25obnhOYXgzMm5hakMxdmRXOG95a3NVZ0tzakQwSU5meVdmdHIvc3hhdCt5aDhlTlMrRzAyK1hTNWdMM1NibHYrVzFuS1RzeWY3MFpCamYzR2U5ZjF2L0FBanVyYlZZb2JxeGtTZUtUQkR4c0dVajJZY0d2bG4vQUlMTS9zM0w4VGYyVEl2akpwRnFIMVh3SGNMTzhnQTNuVDdraU9kYzlTRWZ5NU1kc0UrdGVOd1B4RlBKZUpZNVppSGFuV2ZLMCtrdnN2NzlINm1YRW1BampjdWVKaDhVTlY2ZGY4eitmLzhBNEo0ZnNzbjlxZjhBYUZzL0R1c29XOFBhSWcxTFZtQTRhS05nRWd6NnpQaGY5M2NlMWYxeitJdkRkdEJhSkJhUkNPTkZDS3FqQ3FGR0FBQjBBSEFGZkZuL0FBUmcvWjgvNFZ2K3lXbnhLMUczQ2FsNDZ1M3Z0eEh6ZllvTXcyNHo2RWlSd1A4QWF6WDZuZUs5R2hnMHlTOHV5cVJ4akxPNUNxQjdrOEN2RThRT0phbVpjVFN3ZEovdTZMNUV1OHZ0UDc5UFJIbDVEZzQ0WEFxcTE3MDlYNmREODgvRW1sbUtRZ0RIcFg1RmY4RkpQakZydmdEd2Jwdnc4OE56RzNuOFJlYTF6SWhJY1cwV0ZLS1IwOHhtdzNzQ085ZnByOFpmMnIvMlhQaDVleldQaUx4cHBodVk4aG9iV1VYVWdQb1ZnRDRQc2EvbjcvYisvYUIrR0h4ODhYYUJxSHd2dVpycTMweTFtaG1lYUZvUVdlUU11ME55Ump2Z1YrbzhENVZqSythVWNUaThQSlUwbTd0Tks5dE4vTVdlNWhSaGdKMHFOUmN6MHNucjVuNS9VVVVWL2NoL1BEQ2lpaWdRVVVVVUFGRkZGQUJSUlJRQVVVVVVBRmZySC93UW8vNVRCZnM4ZjlqbllmemF2eWNyOVkvK0NGSC9BQ21DL1o0LzdIT3cvbTFBbnNmLzEvNWFQK0M2di9LWUg5b2ovc2ROUS84QVFoWDVQVitzUC9CZFgvbE1EKzBSL3dCanBxSC9BS0VLL0o2ZzNXd1VVVVVEQ2lpaWdBb29vb0FLS0tLQUNpaWlnQW9vb29BS0tLS0FQZnZnYiswNzhidjJkZkVVWGlMNFY2N1BaZVd3TDJqbnpiU1VBL2RrZ2JLRUgyQUk3RVYvYWIrenQ4U05PLzRLRy84QUJQYlZkZWF4V3p1dkVtajZucE43YURMUngzcVJQR2RoNjdDeFYxenlBUUR5TTEvQnAwNXIvUU4vNEk2ZkJWL2hWL3dUNjhCdzNzUlM3MTJDYldwdDNCLzA2VnBJK08zN255Ni9pZnhvaGwyWDVSaHM1aEJSeENxeDVaTFJ0Sk51L2UxbDZmZWZySEM5WEVWSzlUQ3lrM1Q1WGRIai93QzBOOFk3VC9nbkIrd0o0ZDF5MzB0TlQxSFJkTTB6UkxPMGNsSWpldkNGTFNFY2hFS3U3QWNuR09NNXIrUUw5b1A5dEg5cGI5cC9VM3YvQUl0ZUticTZ0TWt4YWRic2JleGlCN0pieGtLY2YzbTNON212N012K0N6ZndjbCtLSC9CUDd4cTluRjVsMTRjTnZyY1FBNUMya284NC9oQzduNkN2NEk0czhqMnIwUENQRDVYbUdWVjg2blNVc1E2a3VhVDFhdlpxM2JmcHVjZkVOU3ZTcnd3MFpOUVVWWkVQV2dESEZGRmYyUWZtZm1GRkZGQXdvb29vRUZGRkZBQlJSUlFBVVVVVUFGRkZGQUJYNngvOEVLUCtVd1g3UEgvWTUySDgycjhuSy9XUC9naFIvd0FwZ3YyZVAreHpzUDV0UUo3SC85RCtXai9ndXIveW1CL2FJLzdIVFVQL0FFSVYrVDFmckQvd1hWLzVUQS90RWY4QVk2YWgvd0NoQ3Z5ZW9OMXNGRkZGQXdvb29vQUtLS0tBQ2lpaWdBb29vb0FLS0tLQUNpaWlnRHAvQlBoUFZ2SHZqTFNQQTJneG1hKzFtOWdzYmRGNnRMY1NMRWdIMVpoWCttdDhROVYwTDlrUDlsSFZ2RkNSbzFsOFBQREx2RWpEQ09kUHRkc2FuMmQwVWZqWDhKUC9BQVJpK0RzL3hxLzRLUS9EYlJEQVpyWFJyMlRYTHJqSVdQVG9tblV0N0dVSXYxSXIrdGIvQUlPQS9pbmNmQ2ovQUlKdzYvb21uT0k3cnhwcWRqb21laDhsbk56UGo2ckJ0UHNUWCtkUGk3TCszZU44ZzRPaTlKUzVwTHlsSkovZEdNbjh6OWQ0ZmYxVExzVm1IVkt5K1N2K2JQc1BRRzBMOXJmOWxDMDFwNGtXeitJL2haWE1ZT1VUKzByVDVsQjlFZHlQd3IvTTkxM1F0UjhMK0l0UThNYXhFME4zcHM4dHJQRzR3eVNRdVVkU1BVTUNEWCtnRi93UVcrSnNueFovNEp2ZUZ0UHZ6dnUvQjkvZmFFeHprbU9LVDdSRG42UnpoUjdDdjVDZitDdWZ3Z2wrQ2Y4QXdVVytLSGhieWpEYjMrcG5XTGJqQWFMVWtXNnl2cU4wakErNE5mVCtGYi9zYmluTytGcGJSbGVQcEdUWDR4bEYvSXl6NVBFNEREWmd1cTErYS80RFB6Vm9vb3IrN3o4bkNpaWlnQW9vb29BS0tLS0FDaWlpZ0Fvb29vQUtLS0tBQ3Yxai93Q0NGSC9LWUw5bmovc2M3RCtiVitUbGZySC9BTUVLUCtVd1g3UEgvWTUySDgyb0U5ai8wZjVhUCtDNnYvS1lIOW9qL3NkTlEvOEFRaFg1UFYvczEvR3YvZ2diL3dBRWx2MmlmaXo0ZytPWHhrK0VOcHJYaW54VGVTYWhxbDgrbzZuRzA5eEw5OXlrVjJrYTV4MFZRUGF2TC84QWlHbS80SWwvOUVOc3YvQnBxLzhBOG0wR25Nai9BQjVLSy8yRy93RGlHbS80SWwvOUVOc3YvQnBxL3dEOG0wZjhRMC8vQUFSTC93Q2lIV1gvQUlOTlgvOEFrMmdmTWovSGtvci9BR0cvK0lhZi9naVdldndPc3Y4QXdhYXYvd0RKdEgvRU5OL3dSTC82SWJaZitEVFYvd0Q1Tm9EbVIvanlVVi9zTi84QUVOTi93UkwvQU9pRzJYL2cwMWYvQU9UYVArSWFiL2dpWC8wUTJ5LzhHbXIvQVB5YlNEbVIvanlVVi9zTmovZzJuLzRJbC84QVJEYkwvd0FHbXIvL0FDYlg4dTMvQUFXdS93Q0RUM3hOOEtZOVQvYVgvd0NDWDFqYzY3NGJqQm4xTHdLenZjYWhacU1sNU5Na2NsN3FFZFRidVRNdjhCa0h5cXgzUi9EYlJWcTlzcjNUTDJiVGRSaGUzdUxkMmpsaWtVbzZPaHd5c3B3UXdJd1FlUWFxMEZCUlJSUUFVVVVVQWYxQWY4R3RuaC93aHFIN1ZIeEQxelViaU1hNVplR0Zqc0xkdnZ2RE5kUi9hWkUvM05rWU9PY05YM0QvQU1IVW10emFaOEN2aEw0U2piYW1vNjdxRjI0eHdUYTIwYURKL3dDMjVyK1pUL2dtUisxTEwreHorMjU0RStOOTFjdGI2UGIzNldPczdlamFaZS91Ym5jT2NoRmJ6QVBWQWV0ZjF0ZjhIT2Y3Ti94SCtNLzdMM3cvK0xQd3IwcTYxKzI4SDZ0Y3ZmSllSTmNPbG5xVUVleTUyeGhtTVllRlF6WXdBd0o0ci9QL0FJaHltV0I4YjhxejNIVC9BSFZhTFViN0tVWVNqeS9lNHYxa2ZxV0RxKzI0ZHI0ZW12ZWkvd0FHMDcvbjl4NDkvd0FHczJ0VDZuK3pmOFVmQzBoeW1uK0k3UzVRZWh1clRhMlArL05mblgvd2MvOEFoN3dicG43WlBndldkSG5qT3MzM2hXTmRSdDErOUdrTjFNTFoyLzMxTEFleTErd1gvQnROK3puOFF2Z1greUY0MitLbnhkMHk1OFBXL2kvV0k3dTBGL0cwRGZZTEMzS201S3lBRVJzenZoaU9RdVJ4ZzEvSDcvd1VaL2FndVAyeFAyMFBIdng1U1o1ZE8xTFVYdDlLVnlmazA2MS9jV3FnSDd1WTBEa2YzbVBmTmZmY1A1WjlZOFRzenpuRFM5eUtzMnRtM0ZLMzNwdjFSZU5yS2x3N1F3MVQ0cFBic2wxL0ZmZWZFbEZGRmYyRWZsUVVVVVVBRkZGVzdDd3Y5VnY0TkwwdUNTNXVibVJZb1lZbEx5U1NPUXFvaXFDV1ppUUFBTWswQVZLSy91aC80SXAvOEduV3YvRXVEVHYybGY4QWdxTFkzR2phQktvbjAzd0lrandYMTBwNVdYVkpJeXIyMFo2aTNSaEtmNDJqKzYzOVBYL0VOTi93UkwvNkliWmYrRFRWL3dENU5vSnVrZjQ4bEZmN0RmOEF4RFRmOEVTLytpRzJYL2cwMWY4QStUYVgvaUduL3dDQ0pnNmZBNnkvOEdtci93RHliUUxtUi9qeDBWL3NOLzhBRU5OL3dSTC9BT2lHMlgvZzAxZi9BT1RhUCtJYWIvZ2lYLzBRMnkvOEdtci9BUHliUUhNai9Ia29yL1liL3dDSWFiL2dpWC8wUTJ5LzhHbXIvd0R5YlIveERUZjhFUy8raUcyWC9nMDFmLzVOb0RtUi9qeVYrc2YvQUFRby93Q1V3WDdQSC9ZNTJIODJyL1M0L3dDSWFiL2dpWC8wUTJ5LzhHbXIvd0R5YlhxUHdVLzRJRy84RWx2MmRmaTE0ZjhBam44Ry9oRGE2TDRwOExYaWFocGQ4bW82bkkwRnhGOXh3a3QyOGJZejBaU1BhZ09aSC8vUy92NG9vb29BS0tLS0FDaWlpZ0Fvb29vQUtLS0tBUDVrL3dEZ3ROL3diYWZzN2Y4QUJTYTAxTDQ1ZkFqN0o4UFBqTnNNaHY0bzltbTYwNDUyYWxER01pVnVndTR4djZieElBQVA4d3I5cXY4QVpJL2FHL1ltK011cGZBVDlwcnd4ZCtGdkV1bU44MEZ5djd1ZUlraExpMmxHWTU0Sk1aU1NNbFQ2NUJGZjdzTmZBSC9CUTMvZ21kK3liL3dVMytEY3Z3aC9hZDBCYng0VmR0SzFtMXhGcWVsenNQOEFXMnR4Z2tjNDN4dUdqY2NNcDRvTFRQOEFFT29yOXNmK0N1bi9BQVF5L2F4LzRKUGVONU5SOFdXeitMUGhsZjNCVFNmRjFoQzMyY2hqOGtGOGczZlpMbkg4TEVvNXo1Yk55QitKMUJxRkZGRkFFcURLTVBXdjlSdi9BSUlEZnRGSDl0bi9BSUp3K0ZOWDFpY1hQaVR3U3plRmRZeVN6czlrcS9aWlhIWE0xcTBaSlBWZzFmNWMwSXlEWDlZdi9CbzcrMmJiL0EzOXZQVnYyV1BHRi81R2hmRjdUakRaeHlIOTJOYjA0Tk5hNDdCcFlEUEdQN3piUjF4WDVoeFZ3OWcrSWNER25pbzNkTjh5ZmJvL3ZYNUk5M0w4YlZ3VmJucHZmUm45SWY4QXdjSi90RFRmc1cvOEUzdkUxM3BOd0xieEo0L2tYd3JwUE8xd0xwV041S2cvNloycXVBUjBabDlxL3dBdkFEMHIrcm4vQUlPNGYyMHJUNCtmdC82ZCt6SDROdlBQOFA4QXdjMDM3RmNMRzJZenJWL3RudkR4d1RGR0lJaWV6S3c5YS9sSEJ4WHA4TzVKaE1qd0hzTU12aWQzK2dzZmphbU5yS2RSN2FJU2lpaXZ2RHd3b29yOXZ2OEFna04vd1FvL2F2OEErQ3NIak9MV3ZEa0QrRVBoZlkzQWoxWHhiZnd0NUpDbjk1QnA4WjIvYTduSEdGSVJEanpHSEFJQithZjdLSDdJbjdSSDdidnhtMDM0Qi9zeWVHTHZ4UjRrMU5oaUczWEVWdkVDQTl4Y3pIQ1FRUjV5OGprQWRPU1FLLzFBZitDTGYvQnQ3K3puL3dBRTBySFQvalo4YWhhL0VQNHpGQkovYVUwVzdUOUhjL3dhWkRJTStZdlEzVGp6RHpzRVlKQi9XYi9nbnovd1RXL1pPLzRKbS9CdUw0UC9BTE1IaDVMSHpWUnRVMWU1Mnk2bnFrNmovWFhkeGdGdSsyTlFzYURoVkZmZTlCazNjS0tLS0NBb29vb0FLS0tLQUNpaWlnQW9vb29BLzlQKy9paWlpZ0Fvb29vQUtLS0tBQ2lpaWdBb29vb0FLS0tLQU9QK0lIdys4RGZGZndWcW53MytKZWtXbXZhQnJWdTlwZjZmZlJMUGIzRU1ndzBja2JncXdQdVBmclgrZHgvd1cxLzROU3ZHUHdYL0FMYS9hai80Sm8ybHg0aThJcDVsNXFYZ25MVGFqcHFENW5mVFdPWHU3ZGVUNUp6TWc0WHpSMC8wZDZLQnAyUDhCYTZ0Ym14dVpMSzlqYUdhRmlra2JncXlNcHdWWUhrRUhnZzFCWCtyVC93V3EvNE5wZjJmL3dEZ292YmFuOGV2MmIxcy9oNThaV1ZwNWJoSTltbDY1SUJ3dW9SUmo5M00yTUM2alhkL3owV1Rnai9NWS9hZS9aVy9hQS9ZMStNR3AvQWY5cGJ3eGVlRlBFK2xOaVcxdTB3c2taKzVOQklNeHpRdU9VbGpabGJzZXRCc25jK2Zza2RLOUsrRFB4WjhaZkFmNHVlR2ZqWjhQYmo3TnJ2aExWTFhWckNVNXd0eFp5ck5IdUFJSlVzdUdHZVJrVjVwUlNhVFZtTTlJK01IeFc4WS9ITDRxK0pmakw4UVovdFd1ZUs5VHV0V3Y1UmtCcmk4bGFhUWdIT0YzTVFvendPSzgzb29vdGJSQUZXTE96dTlRdTRyQ3dpZWVlZDFqampqVXM3dXh3cXFveVNTZUFCeVRYMEYreTEreWQrMEwrMmw4WWROK0EvN00zaGU4OFYrSnRUYjVMZTFUNUlZeDkrZTRsYkVjRUtEbDVKR0NqMXpnVi9wM2Y4QUJGZi9BSU5yZjJlditDY0ZycHZ4Mi9hREZuOFEvak1GV2FPOGtqMzZib2NoWGxOT2lrSHp6TGtnM1VnMy93RFBOWXhuTEUzWS9CRC9BSUlsZjhHbzNpejR0LzJMKzFIL0FNRk5MT2ZRZkM3K1hlYWI0R3kwVi9xQ1kzSStxTUNHdFlHNFAyZFNKbkhEbU1jTi9vZCtCUEFmZ3I0WCtEZE0rSG53NTBxMTBQUXRHdDB0YkhUN0dKWUxlM2hqR0ZqampRQlZVRHNCWFdVVUdMZHdvb29vRUZGRkZBQlJSUlFBVVVVVUFGRkZGQUJSUlJRQi85VCsvaWlpaWdBb29vb0FLS0tLQUNpaWlnQW9vb29BS0tLS0FDaWlpZ0FyODgvK0NpMy9BQVRCL1pLLzRLZmZCNlQ0VWZ0TWFFczl6YnF4MG5YYk1MRnFtbHpOL3dBdExhNEtrN1NmdnhPR2pjZmVYT0NQME1vb0EveHNQK0N0Zi9CRDM5cmIvZ2s3NDRlNThlV2g4VWZEaS9uOHZTZkYrbnhOOWtrM1oyUVhhY20xdWNEbEhPMXVzYk1NNC9GNnY5N240a2ZEWDRmL0FCaDhDNnA4TVBpcG8xbjRoOE82M2J2YTMrblg4S3oyMXhDNHd5U1J1Q3BIY2R3ZVJ5QlgrYy8vQU1GdGYrRFZIeDMrejRtcmZ0T2Y4RTI3Uzg4VmVDSXcxMXFYaERMWEdxYVdneXp5V0pPWHZMWlJ6NVp6TWcvNTZESlVOVSs1L0ZOWDdULzhFa2YrQ0hIN1d2OEF3Vmg4YngzdmdlMVBoYjRiV00vbDZ0NHYxQ0p2c3FiQ044Rm1uQnVybkI0UkNGWHJJNjhaL2NML0FJSWxmOEdwdmpYNDhSNlIrMDkvd1Vyczd2d3o0TmxDM1dtZURRelcrcDZtaHd5U2Fnd3c5cGJNT2ZLR0ozSFh5eGpkL29xZkR2NGMrQXZoSDRJMHo0YS9DL1JyUHcvNGYwV0JMV3cwNndoU0MydDRVR0ZTT05BRlVEMkhKNVBOQU45ajR0LzRKMi84RXlmMlR2OEFnbUo4R292aEYrek5vUzIwczZxMnE2M2RoWmRVMVNjZFpicTRDZ2tBL2NpVUxHZzRWUnlUK2d0RkZCa0ZGRkZBQlJSUlFBVVVVVUFGRkZGQUJSUlJRQVVVVVVBRkZGRkFILy9aJy8+PC9zdmc+" alt="">
    <div class="sp-word"><div class="sp-let sp-txt"><span class="lgw"><i class="inv">INVENTARIS</i><small>PONDOK PESANTREN</small><b>AL-FATIH</b><small>PONCOKUSUMO</small></span></div><div class="sp-line"></div></div>
  </div>
  <div class="sp-sub">Aset &amp; Peminjaman</div>
  <div class="sp-bar"><i></i></div>
</div>
<div id="busy"><i></i></div>
<div id="busyPill" role="status" aria-live="polite"><i class="spin-ic"></i><span>Memuat…</span></div>
<div id="app">
  <header class="top">
    <button class="ib hidden" id="btnBack" aria-label="Kembali"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"><path d="M15 18l-6-6 6-6"/></svg></button>
    <button class="brand" id="brand" aria-label="Al-Fatih Poncokusumo — ke daftar barang"><img src="data:image/svg+xml;base64,PHN2ZyB4bWxucz0naHR0cDovL3d3dy53My5vcmcvMjAwMC9zdmcnIHdpZHRoPScxNDQnIGhlaWdodD0nMjQwJyB2aWV3Qm94PScwIDAgMTQ0IDI0MCc+PGRlZnM+PGNsaXBQYXRoIGlkPSdjJz48cGF0aCBkPSdNMCAwSDE0NFYyMTJIMTA4TDcyIDI0MEwzNiAyMTJIMFonLz48L2NsaXBQYXRoPjwvZGVmcz48aW1hZ2Ugd2lkdGg9JzE0NCcgaGVpZ2h0PScyNDAnIGNsaXAtcGF0aD0ndXJsKCNjKScgaHJlZj0nZGF0YTppbWFnZS9qcGVnO2Jhc2U2NCwvOWovNEFBUVNrWkpSZ0FCQVFBQVNBQklBQUQvNFFCQVJYaHBaZ0FBVFUwQUtnQUFBQWdBQVlkcEFBUUFBQUFCQUFBQUdnQUFBQUFBQXFBQ0FBUUFBQUFCQUFBQklLQURBQVFBQUFBQkFBQUI0QUFBQUFELzdRQTRVR2h2ZEc5emFHOXdJRE11TUFBNFFrbE5CQVFBQUFBQUFBQTRRa2xOQkNVQUFBQUFBQkRVSFl6Wmp3Q3lCT21BQ1pqcytFSisvK0lCN0VsRFExOVFVazlHU1V4RkFBRUJBQUFCM0dGd2NHd0VNQUFBYlc1MGNsSkhRaUJZV1ZvZ0Irb0FEQUFRQUJRQUN3QXhZV056Y0VGUVVFd0FBQUFBUVZCUVRBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFQYldBQUVBQUFBQTB5MWhjSEJzQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBSlpHVnpZd0FBQVBBQUFBQWtZM0J5ZEFBQUFSUUFBQUJRZDNSd2RBQUFBV1FBQUFBVWNsaFpXZ0FBQVhnQUFBQVVaMWhaV2dBQUFZd0FBQUFVWWxoWldnQUFBYUFBQUFBVWNsUlNRd0FBQWJRQUFBQW9ZbFJTUXdBQUFiUUFBQUFvWjFSU1F3QUFBYlFBQUFBb2JXeDFZd0FBQUFBQUFBQUJBQUFBREdWdVZWTUFBQUFJQUFBQUhBQnpBRklBUndCQ2JXeDFZd0FBQUFBQUFBQUJBQUFBREdWdVZWTUFBQUEwQUFBQUhBQkRBRzhBY0FCNUFISUFhUUJuQUdnQWRBQWdBRUVBY0FCd0FHd0FaUUFnQUVrQWJnQmpBQzRBTEFBZ0FESUFNQUF5QURaWVdWb2dBQUFBQUFBQTl0WUFBUUFBQUFEVExWaFpXaUFBQUFBQUFBQnZvZ0FBT1BVQUFBT1FXRmxhSUFBQUFBQUFBR0taQUFDM2hRQUFHTnBZV1ZvZ0FBQUFBQUFBSktBQUFBK0VBQUMyejNCaGNtRUFBQUFBQUFRQUFBQUNabVlBQVBLbkFBQU5XUUFBRTlBQUFBcGJBQUFBQUFBQUFBRC93QUFSQ0FIZ0FTQURBU0lBQWhFQkF4RUIvOFFBSHdBQUFRVUJBUUVCQVFFQUFBQUFBQUFBQUFFQ0F3UUZCZ2NJQ1FvTC84UUF0UkFBQWdFREF3SUVBd1VGQkFRQUFBRjlBUUlEQUFRUkJSSWhNVUVHRTFGaEJ5SnhGREtCa2FFSUkwS3h3UlZTMGZBa00ySnlnZ2tLRmhjWUdSb2xKaWNvS1NvME5UWTNPRGs2UTBSRlJrZElTVXBUVkZWV1YxaFpXbU5rWldabmFHbHFjM1IxZG5kNGVYcURoSVdHaDRpSmlwS1RsSldXbDVpWm1xS2pwS1dtcDZpcHFyS3p0TFcydDdpNXVzTER4TVhHeDhqSnl0TFQxTlhXMTlqWjJ1SGk0K1RsNXVmbzZlcng4dlAwOWZiMytQbjYvOFFBSHdFQUF3RUJBUUVCQVFFQkFRQUFBQUFBQUFFQ0F3UUZCZ2NJQ1FvTC84UUF0UkVBQWdFQ0JBUURCQWNGQkFRQUFRSjNBQUVDQXhFRUJTRXhCaEpCVVFkaGNSTWlNb0VJRkVLUm9iSEJDU016VXZBVlluTFJDaFlrTk9FbDhSY1lHUm9tSnlncEtqVTJOemc1T2tORVJVWkhTRWxLVTFSVlZsZFlXVnBqWkdWbVoyaHBhbk4wZFhaM2VIbDZnb09FaFlhSGlJbUtrcE9VbFphWG1KbWFvcU9rcGFhbnFLbXFzck8wdGJhM3VMbTZ3c1BFeGNiSHlNbkswdFBVMWRiWDJObmE0dVBrNWVibjZPbnE4dlAwOWZiMytQbjYvOXNBUXdBQkFRRUJBUUVDQVFFQ0F3SUNBZ01FQXdNREF3UUZCQVFFQkFRRkJnVUZCUVVGQlFZR0JnWUdCZ1lHQndjSEJ3Y0hDUWtKQ1FrS0Nnb0tDZ29LQ2dvSy85c0FRd0VCQWdJQ0FnSUVBZ0lFQ2djR0J3b0tDZ29LQ2dvS0Nnb0tDZ29LQ2dvS0Nnb0tDZ29LQ2dvS0Nnb0tDZ29LQ2dvS0Nnb0tDZ29LQ2dvS0Nnb0tDZ29LLzkwQUJBQVMvOW9BREFNQkFBSVJBeEVBUHdEOFRmOEFnc3Avd1UyLzRLSWZDZjhBNEttL0hiNGNmRFA0MitOTkIwRFJ2RnQ5YldPbjJPdFhjRnRiUW9SdGppaVNRS2lMMkFHSy9NLy9BSWU4ZjhGU3YramcvSC8vQUlQNzcvNDdYcGYvQUFYVi93Q1V3UDdSSC9ZNmFoLzZFSy9KNmczV3graTMvRDNqL2dxVi93QkhCK1AvQVB3ZjMzL3gyai9oN3gvd1ZLLzZPRDhmL3dEZy92di9BSTdYNTAwVURQMFcvd0NIdkgvQlVyL280UHgvL3dDRCsrLytPMGY4UGVQK0NwWC9BRWNINC84QS9CL2ZmL0hhL09taWdEOUZ2K0h2SC9CVXIvbzRQeC8vQU9EKysvOEFqdEgvQUE5NC93Q0NwWC9Sd2ZqL0FQOEFCL2ZmL0hhL09taWdEOUZ2K0h2SC9CVXIvbzRQeC84QStEKysvd0RqdEgvRDNqL2dxVi8wY0g0Ly93REIvZmYvQUIydnpwb29BL1JiL2g3eC93QUZTdjhBbzRQeC93RCtEKysvK08wZjhQZVArQ3BYL1J3ZmovOEE4SDk5L3dESGEvT21pZ0Q5RnY4QWg3eC93VksvNk9EOGYvOEFnL3Z2L2p0SC9EM2ovZ3FWL3dCSEIrUC9BUHdmMzMveDJ2enBvb0EvUmIvaDd4L3dWSy82T0Q4Zi93RGcvdnYvQUk3Ui93QVBlUDhBZ3FWLzBjSDQvd0QvQUFmMzMveDJ2enBvb0EvUmIvaDd4L3dWSy82T0Q4Zi9BUGcvdnY4QTQ3Ui93OTQvNEtsZjlIQitQLzhBd2YzMy93QWRyODZhS0FQMFcvNGU4ZjhBQlVyL0FLT0Q4ZjhBL2cvdnYvanRIL0Qzai9ncVYvMGNINC8vQVBCL2ZmOEF4MnZ6cG9vQS9SYi9BSWU4ZjhGU3YramcvSC8vQUlQNzcvNDdSL3c5NC80S2xmOEFSd2ZqL3dEOEg5OS84ZHI4NmFLQVAwVy80ZThmOEZTditqZy9ILzhBNFA3Ny93Q08wZjhBRDNqL0FJS2xmOUhCK1A4QS93QUg5OS84ZHI4NmFLQVAwVy80ZThmOEZTditqZy9IL3dENFA3Ny9BT08wZjhQZVArQ3BYL1J3ZmovL0FNSDk5LzhBSGEvT21pZ0Q5RnYrSHZIL0FBVksvd0NqZy9IL0FQNFA3Ny80N1Ivdzk0LzRLbGY5SEIrUC93RHdmMzMvQU1kcjg2YUtBUDBXL3dDSHZIL0JVci9vNFB4Ly93Q0QrKy8rTzBmOFBlUCtDcFgvQUVjSDQvOEEvQi9mZi9IYS9PbWlnRDlGditIdkgvQlVyL280UHgvL0FPRCsrLzhBanRIL0FBOTQvd0NDcFgvUndmai9BUDhBQi9mZi9IYS9PbWlnRDlGditIdkgvQlVyL280UHgvOEErRCsrL3dEanRIL0Qzai9ncVYvMGNINC8vd0RCL2ZmL0FCMnZ6cG9vQS9SYi9oN3gvd0FGU3Y4QW80UHgvd0QrRCsrLytPMSttSC9CR3Y4QTRLYS84RkVQaXovd1ZPK0JQdzQrSm54dDhhYTlvR3NlTGJLMnY5T3Z0YXU1N2E1aGNuZEhMRThoVjBQY0VFVi9Oelg2eC84QUJDai9BSlRCZnM4ZjlqbllmemFnVDJQLzBQNWFQK0M2di9LWUg5b2ovc2ROUS84QVFoWDVQVitzUC9CZFgvbE1EKzBSL3dCanBxSC9BS0VLL0o2ZzNDaWlpZ1lVVVVVQUZGRkZBQlJSUlFBVVVVVUFGRkZGQUJSUlJRQVVVVVVBRkZGRkFCUlJSUUFVVVVVQUZGRkZBQlJSUlFBVVVVVUFGRkZGQUJSUlJRQVYrc2YvQUFRby93Q1V3WDdQSC9ZNTJIODJyOG5LL1dQL0FJSVVmOHBndjJlUCt4enNQNXRRSjdILzBmNWFQK0M2di9LWUg5b2ovc2ROUS84QVFoWDVQVitzUC9CZFgvbE1EKzBSL3dCanBxSC9BS0VLL0o2ZzNXd1VVVVVEQ2lpaWdBb29vb0FLS3U2YnAxN3ErbzIrazZiR1pyaTZrU0dKRjZzN2tLcWozSklGZjBJL3R2OEEvQnRmKzNyK3lMNExqK0p2Z2lHMitLR2dSMmtWeGZmMkZISXVvV2JQR0dsV1N4Zk1raVJzU044SmZnYmlGNXg0bUt6TEFZR3JUbzR5cW9PZCtXN3RlMy9EblRUbzFLcWJweHZZL25ob3FXZUNlMW5lMXVVYU9XSmlyb3dJWldVNElJUElJUEJCcUt2Yk9jS0tLVVVDRW9yOVl2aE4vd0FFYy8ycy9pLyt5anFIN1QzaCt5V0tSRkZ6cGVnU3FWdjlTc1ZCTXR4RU9pbm9ZbzJHNlVaSzQrWGQrVWR6YlhGbmNTV2Q1RzBVMFRGSFJ3VlpXVTRLc0R5Q0R3UWE4UENabmwrUHFWYVdDcktjcWJ0Skozcy9QK3Z5T2lkS3JUU2RTTnI3RU5GRkZlNGM0VVVVVUFGRkZGQUJSUlJRQVVVVmFzYkc5MU85aDAzVG9YdUxpNGRZNG9vbEx1N3NjS3FxTWxtSjRBSEpwWFMxWUZXaXY2VC9BTmg3L2cxMy93Q0NoUDdXL2dLNCtLWHhCRmw4TE5HYXhtdXRQZzF4WGZVNzEwalpvVUZraERRSks0Qzc1MlFnSGNGYmdIK2NEVk5Qdk5KdjV0TDFHSXczTnRJOFVzYmRVZEdLc3A5d1FSWEZSeE9IeEYvcTgxSzNiVTBsQ2NIYWFzWjlGRkZkeG1GRkZGQUJSUlJRQVYrc2YvQkNqL2xNRit6eC93QmpuWWZ6YXZ5Y3I5WS8rQ0ZIL0tZTDluai9BTEhPdy9tMUFuc2YvOUwrV2ovZ3VyL3ltQi9hSS83SFRVUC9BRUlWK1QxZnJEL3dYVi81VEEvdEVmOEFZNmFoL3dDaEN2eWVvTjBGRkZGQXdvb29vQUtLS0tBUHJIOWd6d3BiK08vMjRQZzk0TnV4bUhVL0dtaFc3ZzlDcjM4SUkvRVYvc2dmRXFhM3RuYU4zV015eUZJd1dBTE55UXErcHdEd1BTdjhjci9nbjk0bHRQQnY3ZFB3YzhXWDUydzZkNHowTzRjK2dqdm9UWDkwUC9CelA4YnRZOFdmOEU5SWRZOEdYMCtuNmhvbmpIU3I5Ym0wbGFLV0xDM01Lc2p4a01wRFNyZ2dpdjVaNDl3VWMxemZMOHJjK1hudWsrMTJ0VDduS2FqdzlDdGlMWHNjbi93VjIvNEl1L0JUOXNLejFENHIvQ0cwdFBCM3hPUVBNYnVGQkZhYXErUDlYZklnd0pHUFM0VWJnZnY3aDAvZ1ArSi93citJUHdZOGU2bjhNZmlmcGMyajY1cEVwaHViV2RjTXJEb1Flakt3NVZsSkRBZ2pJcitsUC9nbWwvd1gxK0kybGFycC93QUEvd0J1clZXMXpRcnNyYjJQaXE0eTE3Wk9lRVM5WWY2K0VuQU1wL2VKMVlzTTQrL2YrQ3RYL0JQYnczKzJMOE5wZmlmOE00WXYrRTgwSzFNMm56dzQvd0NKamJLQy93QmxkZ2NOdUJMUXR6aGpqb1RYejJVNTFtM0JPWjArSCtKNTgxQ2VsT3B1bDVYZlR1bnJIMFBYeE9FdzJhWVo0ekFhVFc4ZjYvcG44T1hseWVsZnF0L3dTQytEWDdOUHhvL2FsdE5FL2FDMUdNWE5zRm4wVFI3bFF0cnFkMnBKOHVTUW5CS1lETENSKzlQSE9DcC9LKzdodUxTNGV6dWthS1dGaWpvNEtzcktjRUVIa0VIZ2cxSnBsOWU2VnFFT3FhWk05dmMyenJMRkxFeFIwa1E3bFpXR0NHVWpJSTVCcitzTWZocFl6QlZNTlRxT0RrcmN5M1g5ZjB6ODJoSlU2aW0xZXgvcWZlRmRHbnRyYUtKVjJLaWhWQ2pBQUhRQURvQml2NUNmK0RoejREZnNqL0RiNGxhVDQvOEFoN3FNZW0vRTN4QzVtMXZRckpGYUdhQmd4Ri9QdElGdk03WUdNSHpSODJBUVdQclB3TS80T0YvaWg0UC9BR0ZOYnNmR3ZoRzU4US9FM1FHdDlMMDd4Q1lTMmx5cGNLL2wzT29zTUJibUlKeEdNQ2M4NUdHei9NTjhSdmlQNDQrTDNqalZQaVg4U3RUbjFqWGRadUh1cnk4dVdMeVN5dWNra25vQjBWUmdBWUFBQXIrVmVET0I4MHlqUGFtWlltdHlSamVOb3Y0NzkvN3V0OWRibjJXUHpDald3cW94amR2WDBPSm9vb3Ird1Q0WUtLS0tBQ2lpaWdBb29yZDhMK0dkZThhZUpMRHdoNFd0WHZ0VDFTNGp0YlczaUdYbG1sWUlpS1BWbUlGUktVWVJjNU95UTBtM1pIcXY3T2Y3T1B4Zy9hdStMV21mQlA0RzZQSnJPdjZveENScmhZNG8xKy9OUElmbGlpakhMTzNIWVpKQXIvUTIvd0NDVkgvQkdIOW5iOWdpMjA3eHI0bHRyZnhwOFQyVlpKdGR1WWcwVms1SHpSNmRFK1JFcThqemlQTWJybFI4bzRyL0FJSm0vc1hmQkgvZ2w3K3pWYzZ4NHh1N05mRjk5Wi8yajR1MTJabEVjS3hKNWpXMFVoQTIyMXNNOVB2dGxqMVVEK2JQL2dwNy93QUY1dmpaKzAzNGcxVDRTL3NzNm5lZUN2aHhHWHQydWJWakJxV3JwME1rMHFrUEJDdys3Q2hCS241eVNkby96Z3pYUHVMUEZQaUtmRDNDTXZZNWZSZjd5cnF2YWVWMXEwL3N4VzYxazB0Ris0VU1EZ01nd2F4ZVpMbXJTWHV4N2YxMWZUb2Y2aFh3SDhUK0cvRjBUeitITlN0dFVTMW5OcmNQYXpKTUk1a3h2aWN4a2hYVUVibFBJeU05YS94aHYyL2ZDTnQ0Qi9ibytNdmdpeVhiQnBYamZYN2FOZU9FajFDY0tPUFFWL29zZjhHanRnM2h6L2dtQlphbHFibnpOZThXNnhmZ3ZrbGxCaHQ4a25ya3dubXY4N0wvQUlLR2VKN1R4ciszdjhhL0Z0Z1EwR28rT3ZFRThaSFFvK296bFQrVmYyand0Z3FXVzRXcGwxT2ZON044dC9RL0w4eG5LdFZWZHEzTXJueDVSUlJYNmlmUEJSUlJRQVVVVVVBRmZySC9BTUVLUCtVd1g3UEgvWTUySDgycjhuSy9XUDhBNElVZjhwZ3YyZVAreHpzUDV0UUo3SC8vMC81YVArQzZ2L0tZSDlvai9zZE5RLzhBUWhYNVBWK3NQL0JkWC9sTUQrMFIvd0JqcHFIL0FLRUsvSjZnM1d3VVVVVURDaWlpZ0Fvb29vQTZId2o0aXV2Qi9pdlRQRmxqL3I5THU0YnVQL2Zna1dSZjFXdjd1LzhBZ29CNFpQN1ZmL0JPYnhSZmVEbk40TlYwQzI4UTZlQnlaUElWTDFRQi9lWkZaY2V2RmZ3UjEvYlIvd0FFUlAyaE5MK1AzN0dhL0NQWGlzdXIvRDl6cFZ4RTV5WmRPdU56MnprZjNkcGVJLzdudlg4eWVKVkN0aHFHQzRpdzZ1OFBVVGZvMnYxU1h6UHVNbG5HYzZ1RG45dGZpZnhQcHlneC9ubXY2OS8rQ0pIN1krcC9GLzRJM243UG5qcThlNTF2d0txR3hsa2JjOHVseW5iR3BKNUp0My9kK3lsUFN2NTEvd0J2MzlsL1YvMlEvd0JxUHhKOEtibUp4cFVrN1gyalRGU0Zsc0xoaThPQ2VwajVqYkg4U212Ui93RGdsWDhXYjM0VC90dCtFWklwZkx0UEVEeTZOZHIwRFIzYVlUUHVzcW93K2xmVzhYWmZnK0tPRTZsYWhaKzc3U0Q4MHIvaXJwK3B3WmZWcVlESHFNdS9LejZDL3dDQzFmN0xOcDhHZjJoWWZqTjRRdFZ0OUI4ZWlTNGtTTUFKRnFVV1B0Q2dEZ0NVRlpRUFV0WHdsK3gvK3lMOFJQMnZ2aWRINEs4SGo3SnAxb1VsMVRVNUJtS3pnWTR5Ui9GSTJDSTBISlBvQVRYOU9mOEF3V0MrRzhYeFEvWXYxblY0RkRYZmhPNnQ5WGk0eWRpdDVNd0gvYk9Vc2Y4QWRyK1d6OWx6OXFING1mc28vRTYzK0ludzZ1QzBaeEhmMkVoUDJlOXQ4L05GSXZyM1J3TXFlUjNGZlBjSFp0bW1iOEUvN0hKUEVVMDRKeTJ1bDdyZi9iclhsZmZxZFdZNGFqaHN6dFZYdVBYVCt1NS9kSCt6Yit4Lyt6aDRIK0I3L3N3dytIcmUrOEszOXUwR29RM1NLOGw2N2diNTVuQUJNcFB6S3d3VUlHM0dCWDhxUC9CVmovZ2t6OFJ2K0NmUGpHTHh0NGFFMnRmQzd4RGNGTkoxWWpjOXJLMldGamVFREN6S29KUjhCWlZHUmdobEg5SW43UGYvQUFVRi9aeThVL0FpNC9hWXZ0YmkwelE5SmozYW5ET1I5cHRKOGY4QUhzMFk1ZVJ6eEVGenZ5Q08rUDVlditDbVAvQlQzNHRmOEZCL2lERmIzTHphTjRBMEdWeG9laEsveXJuajdWYzdlSkxseDFKeUVIeXJ4a3QrZGVIdFBpdU9iNGg0eTZoZCswNTcvRjVmM3Z3dDhqcXpPV0U5aEhsMzZXN2Y1SDVjc05wd2FTbkhjVGswbUNPdGYyb2ZCQ1VVVVVBRkZGRkFCWDdrZjhFVWZnMXBFdnhUMUQ5cGp4Wkdra1BoVS9aZEpWeGtmYjVreTh3OTRZajhwL3ZPRDFGZmh2WDlZWC9CUFQ0ZFFlQXYyVVBDMXZFdUxqVjRuMVM0UGN2ZE1TdjVSaEIrRmZqUEhtT2xoT0g2bEdtN09yN255ZS80YWZNK3N5YWo3WEd4bTFwSFgvSTh0LzRMYi90eGVJSi9CZWwvc3MrRkxwb2wxcFYxTFdtVnp1YTJSaUxlM1A4QXN1Nm1SaDMycjJOZnpKeEJtYmFvTE0zQUE2a25waXZxMzl1WHh2Y2VQdjJydkd1c3pPV2p0OVFheGhCT1FzZG9CQUFQYktFL1UxOUJmOEVzZjJTYno5cHI5cFBUTlcxeTMzK0ZmQ2MwV282azdENUpYamJkQmJlNWtkY3NQN2dPZW9xY2t3Mlc4R2NJeHF6U2pHRWVlWG5KcS8zN1JYeVFZeXJpTTB6TnFPcmJzdlJmMWMvdXkvWVY4ZDZmL3dBRTNQOEFnazdwOTU0a0t4dDRCOEdYT3MzcWZkM1g4c1QzYlI1SGRwNVJHRDE2Vi9tWTYvcldvK0pkY3ZmRWVzU0dhODFDZVM1bmM5V2ttWXU1UDFZazEvWUQvd0FGOHYydzRmaDkremhvL3dDeVA0U3UxWFYvRzBpWDJycEdmbWkwdTBiTWFNQWZsKzBUcU1EdXNaN0d2NDU2K004TGxtV0t5bkVaN21meFlpbzVSWGFOM2I3M2Y1V08vUG5ScDRpT0ZvZllTVDlRb29vcittejRRS0tLS0FDaWlpZ0FyOVkvK0NGSC9LWUw5bmovQUxIT3cvbTFmazVYNngvOEVLUCtVd1g3UEgvWTUySDgyb0U5ai8vVS9sby80THEvOHBnZjJpUCt4MDFEL3dCQ0ZmazlYNncvOEYxZitVd1A3UkgvQUdPbW9mOEFvUXI4bnFEZGJCUlJSUU1LS0tLQUNpaWlnQXI5QVA4QWdteCsyZGYvQUxFWDdUV2xmRXE5TWsvaHJVY2FkcjlxaFA3eXlsWVprQzlDOERZbFQxd1YvaU5mbi9SWG1ZM0I0Zk1NSlV3T0tqZUUwMDE1TTNwVlowYWlxMDNaby92Ny93Q0NrbjdCL2dQL0FJS0pmczg2YjRsK0hWMWF2NGlzYllhajRaMWhHQmd1SVoxRW5rUElNNWduR0NEenNmQjZiZ2Y0cC9BWGcveC8rei8rMWg0WjhLL0VYVEo5RjF6UVBFV25pNXRybGRqb1Z1WStjOUNyTHlyQWtFY2drVit5di9CR1QvZ3JKWmZBb1czN0pIN1N0OXQ4RlgweEdpYXRNY2pTWjVXNWdtUGEwa1k1M2Y4QUxKam43cE9QSWY4QWdxdnA2NnovQU1GY3RMMDJ5WlpVdTV2RGFvNm5jckk1and3SXlDQ3B5Q09vcitZT0ZzUG5QRG1ZWW5oUE1mZncvSk9kT1QvbDZxL3oxWFI2clJuM2VQbmhjYlJoajZPazdwU1huL1d4KzYzN1VOcEQ0cy9aejhmYUJjZk10M29WK01lNGdkaCtvcitGQ0lrSEpyKzVqNHQ2d2grRi9pc013QUdrYWdNWi93Q25lU3Y0YXR5R1BwZzF6K0VpbERCWTJrOWxLUDRwL3dDUmZFS1RxVTVlVE5KTCs1aXM1Tk9pbmRiZVpsZDRneENNeVpDc3k1d1N1NDRKSEdUaXYzOS80SkwvQVBCTHo0T2Z0VGZDclZ2alArMFJEZVhXbjNkMUpZYVJhMmx5MXJnUUFlYmNzeWNzZDUySUQ4dnlra0d2NThZWVpybVpMZTNVdkpJUXFxT3BKT0FCOVRYOTB2N1Azam40SWY4QUJQOEEvWmsrSEh3MStOWGlHejhOdlBhdzI0YTVMQVMzMHlpYTRQeXFjS3NraERPMkZIR1NLKzg4UWMyeCtYWlhUd3VUdHF2VmxaY3F2SzBWZVZyYTlsNkhqNVJRcFZxMHFtSXR5eFhYYlUvR2o5dkQvZ2hUOFJQZ2I0Y3ZmaTUreTdlM1BqTHc1WW9acnpTNWxIOXFXc2E4czhmbGdMY29vNU8xUTRIOEo1TmZ6NXpaeU1qQnIvVVc4RmVJYkhWYktIVWRMdUk3aTNuUlpJcG9tRHBJakRLc3JLU0dCSFFqaXY0MVArQzcvd0N3bG9QN04veGwwMzlvRDRXV0tXWGhUNGdQS2JpMmhHMkswMVdQNTVsUlJ3cVRxZk5VRGdOdkE0d0srRDRCNDZ4ZVo0bit3ODhkNmx2ZGxzM2JlTXZQcyt2WFU5TE5jdHAwb3ZFNGJicXY4ajhEYUtLSy9ybytBQ3BZWUpyaVZZTGRHa2R5RlZWQkpKUEFBQTZrbnBVVmZzWit4WCt6YkI4TXYyWVBHUDhBd1VJK0pGb2txNk5aM0VYaFMzblhLdGVnK1NMd2c4SHk1bVZJcy94QmoyRmVMajhkU3dGRDJ0VGR0UlM3eWJzbC9YVFU2Nk5HVmFmTEhwcS9KSS9IdTlzN3JUN21XeHZvMmhtaFpra2pjWVpXVTRLa0hrRUhnZzEvYkQ4QzlBZzBuNFFlRU5PdFVDTERvMWdvQTZmOGU2R3Y0bnJxNnVidTZsdmJxUXlUU3N6dTdISlptSkxFbnVTVHpYOTNmd2lzeHFYd3k4TDZxU0NialNyR1U3UmdmUGJ4c2NlM05mem40bjFYVHdXRVRlbk5LLzNJKzk0Y2lwVmFyOGtmeURmRDM0QWVLZjJydjJ1OVkrRitnM2NWbFBmNnBxTnpjWE0rU3NjTVV6dks0QTVac0g1Vjdudlg5VXZoSlAyZi93RGdtbit6VFBxcEgyWFI5RVhlek50KzE2bmZPUGxHZU44c3JEQUhSRkhaUlg4K1A3T254TitIdjdMSC9CUlR4dDR1K0t0MjFqcE9qejYvRmxVTHlPN3l0NVVVYURxejVBR1NCM0pBcjV1L2JPL2JQOGYvQUxZWGo4YXhyQU9uZUhkT1psMHJTa2JLUUllREpJZU44emdEYzNib09PdmRudVI1bnhabW1Hd0U1Y3VCakNNcFcwNW0raTd1M3lpbjNPYkNZdWhsOUdwV2lyMVcybDVJOGwvYUsrUG5qajlwMzR4NjM4YXZpUk1KTlMxaWJlSTFQN3VDRlJ0aGdqSFpJMEFVZXZVOGsxNFVjQWtDaHV0Slg5SFVLRkxEVVk0ZWhHMFlwSkpiSkxaSHdzNVNuTnptN3RoUlJSWFVaQlJSUlFBVVVVVUFGZnJIL3dBRUtQOEFsTUYrengvMk9kaC9OcS9KeXYxai93Q0NGSC9LWUw5bmovc2M3RCtiVUNleC85WCtXai9ndXIveW1CL2FJLzdIVFVQL0FFSVYrVDFmckQvd1hWLzVUQS90RWY4QVk2YWgvd0NoQ3Z5ZW9Od29vb29HRkZGRkFCUlJSUUFVVVVVQUZmYXY3RWtIaUw0cGZ0Zy9EeXgxeTZ1TlJhd3ZJbVJwM2FVeDI5Z2pUS2dMRWtJZ1Q1UjBBNEFyNHFyOW92OEFnaWQ4SzVmRmZ4ejhWL0V5YUxmQjRXME4wUnNaQ3ozMGdqVG4xOHRaSytLNGp4VU1Ga1dMeFV1a0pXOVdyTDhXZXJnYWJxNHVuVFhkZmhxZnNWKzBYNG5HaC9BcnhycWprSUlkR3ZUbi9laFlEK2RmeHBLY2l2Nmp2K0NpZmpkZkIvN01QaWVCaVZrMVR5ZE9qK3MwaTd2L0FDR3JWL0xqZ0ROZmpuaGZoWFN5aXZpR3ZpbitTWCtaOUxuMCthdlRoMlI5MWY4QUJPVDRJUmZIUDlyRHczbytxd21iU2RHbC90ZS80eXZsV2hESWpkc1NTN0V3ZW9KcjZPLzRMSmZHbHZpWisxTkg0Q3M1dDlsNE1zSTdQYURrZmFiajk5T2V1TWdGRVA4QXUxOXdmOEUydmgzbzM3TEg3TE92ZnRGL0VNQzJ1dGF0VzFSdk1HQ2xoYXF6Vzhmcm1WaVh3T3U1ZTlmenUrUFBHbXNmRW54M3JQai9BTVJTR1crMXE4bXZaMlBQenpPWEkrZ3pnZTFmUlpiVVdlY1lZak1JNjBzTkgyY1gzbkw0MnZTMWptcjAzaE10aFFscEtiNW42ZFA4ejk4LytDSi8vQlNHNytGdmphdy9aSytNdW9GL0RXc3ppTFFieWR1TEM4a1BGc3pNZUxlWmpoZXlPZlJqajl1ditDM3Z3MnRQaVYvd1RjOFdhcXk1dVBDZDNZYXpBZTRLM0MyOGc5djNjN0UvU3Y0S1J2aGtXYUZpanFReXNEZ2dqb1FleEZmMVdhVC9BTUZBTFA4QWFwLzRJcGZGVHc3OFFMNVc4Y2VFTk1zOUwxSU8zN3k4aW12SUk3UzdBNmt1QnRrSS9qVWs5Ulh4M0UvREx3dkVlQjRreXVOcjFZS29sNXlTNXZucy92N25UZ3NiN1RDVk1KWC9BSlhiN3R2OGorVWVpZ0RIRkZmMU9mQ25aL0Rud1ByWHhOK0lHaC9Ebnc1R1piL1g5UXR0T3RrSFV5M1VxeElQellWL1duL3dXMzhMNkIrekgvd1Q0OEovcysrQlVGdHB3djhBVHRIUll4Z05GWXd2TTdIMTh5UkE3SHFXT1QxcjhSZitDTEhnTzMrSVAvQlM3NFkyRjRvZUxUYnlmVkNDTTgyTnRMTW41T3FtdjNPLzRPWWJhZUw0SWZENlJmOEFWdjRodU4zcGtXclkvclg4NmNRWXoyM0cyVTVTMzdxdk4rdXR2dTVmeFB1TURTNWNxeE9KNjdmMTk1L0hJZVJpdjd1ZjJNOVVqOGFmc24vRG54T2pGL1AwQ3lWajErYUdNUk4vNDhoQnIrRWV2N0x2K0NKSGppVDRnL3NTVzNocVZ0OC9oVFZidlRzSHRGSVJkUjUvNyt0K1ZlUjRzVUpTNGVwNHlQMkpxL3BKTmZuWTdPR3AyeHNxWGRma2Z6dy84RlVmaHpkZkRmOEFiaDhaUVNSK1hCckRRYXJCMkJTNmlVc1I5SkE0L0N2end5UjByK2tUL2c0QStDVjdZNnA0RytQMWpDVGJUUlM2RmVPQjkyU01tNHQ4bi9hVnBRUDkydjV1cS9WT0RNeWptdkRPRHhjWHJ5cUw5WSs2L3dBajV2TktMdytZVmFkdXQvdjFDaWlpdjA0K2ZDaWlpZ0Fvb29vQUtLS0tBQ3Yxai80SVVmOEFLWUw5bmovc2M3RCtiVitUbGZySC93QUVLUDhBbE1GK3p4LzJPZGgvTnFCUFkvL1cvbG8vNExxLzhwZ2YyaVAreDAxRC93QkNGZms5WDZ3LzhGMWYrVXdQN1JIL0FHT21vZjhBb1FyOG5xRGRiQlJSUlFNS0tLS0FDaWlpZ0Fvb29vQVVESnIrMnY4QTRJOS9zcHlmQnovZ25KYi9BQlExeTA4aldQaVpkemF0dmRjT0xDSE52WmovQUhXQ3lTcjZoODEvSloreHYrelQ0cS9iQy9hZjhGZnMyK0RzcmRlSzlUaHRaSmNFaUMyQjMzTTdZN1JRcTduNlk3MS9weGZISHdoNFk4QitBZEwrSEhneUVXK2s2RFlRYWRaUktCaExlMWlXR0pjRGpoRkFyK1ZmRkhOSlVzRFJ5aWk5YWo1cGY0WTdMNXY4ajcvSUtITldsaUgwMFhxLytCK1ovRFIvd1dSOFdycE5qNGMrR2F0bVc3dXB0UWtYMGpoWHlrUDRzN2ZsWDUwL3NUZnMxWFg3UVh4VGdtMXFKaDRaMGFSTGpVcFNQbGt3Y3BicWU1a0l3M291VDZWOW5mdGVmRHJ4eCszQiszcDRrMEx3Q2hYdzk0VWVQU2JqVW1HYmVCYmZQbkVNT0dkcFdjS2dPVGpQVG12MEY4TmVFdmh2K3k5OEozc05MQzJXa2FKYnZjWE03WTN5bFJsNVpEL0ZJNUdBUG9CeGl1YWViLzZ1OEw0Zko4RHJpYWtkbHZGejF1L1BXeVh6T3RZZFkzTVo0bXQvRGkvdnQrbmMrWGYrQ3FQeDhpOE5mREhTZjJmZkRUSkUrc2hiaTdTUEMrWFpXNXhGR0FPZ2R4MDlFcjhBMGJhYzE2eDhiUGlqclh4dCtKdXEvRWpXaVZhK2xQa3hFbGhEQW5FVVkvM1Z4bjN5YThrcjl6NFl5YU9SWk5Td1QrUGVUN3llci95K1I4bG1XTCt1NHFWWmJiTDBSYTg1ZlEvNS9HdExUL0VXc2FWWTMybDZiZFRRVzJweExEZHhJNUNUUm82eXFzZ0dBd1YxVmdEM0FOWWRGZmYyVDNQRDYzSGtwamdjMHludkc4YmJaRktuMFBIWG4rVk1waVAyKy80TjVmc1gvRHpudzE5c3p1L3NmV2ZLeDAzL0FHTit2dHQzVis1bi9CeWI0RG4xbjlqSFJQR05zaFlhSDRvdG5rSS9oUzVnbml5ZmJkdEgxcitkYi9naC93Q01ZZkJuL0JUdjRZejNMYlUxRzV1OU9QT01tNnRKbzFINHNRSy90RC80SzIvQjJYNHovd0RCUFQ0bytGN1dFelhkbnBMYXRBb0dTWk5OZGJ2ajMyeHQrZGZ4VHhqaXY3TjhSc3N4azlJdFFYeWNwUmY1bjZwbGxOMThqcjBvNzZ2OEV6L05icitpci9nM3ErTVg5a2ZHWHhqOEE5U2t4QjRqMDlOVXRFSi81ZWJCaXNnWDNhR1VrLzdudFg4NnVjODE5Ti9zZS9IZTgvWm8vYWE4Ri9HMjBjK1hvV3BSU1hTalB6MmttWXJsRGpzMFRzSy9wYmlyS25uWER1THkxTDNwUmZML0FJbHJIOFVqNFRMc1I5VngxS3U5azlmVHFmM0Evd0RCUmY4QVpwZjlwbjlqenhoOE9kUGlENnRiMjM5cDZYeHo5cnN2M3FLUCt1aWhvOC83VmY1OHp4dkd4U1JTcktjRUhxRDZHdjhBVWUwK1hUZFpzN2ZWOUlrVzR0THFKSm9aVUlaSkk1QUdSZ1JrRU1wQkJIV3Y0RGYrQ3RIN0xwL1phL2JROFNhRm8xcWJidzk0a2IrM05Jd01SaUc3WW1TTmZhS1lPbU93eDdWL0duZ2x4RmVwaStHY1U3U1h2eFg0VFg1TzNxZnAvRldDdXFlUGd0Tm4rYVB6UW9vb3IvUXMvRndvb29vQUtLS0tBQ2lpaWdBcjlZLytDRkgvQUNtQy9aNC83SE93L20xZms1WDZ4LzhBQkNqL0FKVEJmczhmOWpuWWZ6YWdUMlAvMS81YVArQzZ2L0tZSDlvai9zZE5RLzhBUWhYNVBWK3NQL0JkWC9sTUQrMFIvd0JqcHFIL0FLRUsvSjZnM1FVVVVVRENpaWlnQW9vb29BS0srbmYyWmYyTmYybGYyd2ZGbi9DSWZzOStFN3pYcFkyQXVMbEY4dXp0Z1Q5NmU1ZkVVWTlpMlQyQnIrci9BUFl2L3dDRFpQNFdlRkJhK0wvMjJQRXIrS0wwS3J0b0dpTTl0WW8vWGJOZGtDZVlEMGpXTWU1SFg1VE1NN3kzTEZiRlZQZTdMVi9kL25ZOUtoaE1SaVA0Y2RPL1FxLzhHdDM3RVo4TzZGNG0vd0NDZ1BqNnlDelhpUzZCNFc4MWVmS0JCdjdwQWY3eEN3STN0SUsvb0svYUo4Uy9hUFBoQndDR0dSd1JrZXRlMzZCNFo4QS9BNzRXYVg4TVBoZnBzR2llSGREdGhhV0ZoYkFpS0dGZWlya2tua2tra2tra2trbXZ6NCtPZmpObk15QnZtSklOZnczeEpqWG1tUHFaaFByb2wyUzIvd0EzNW42MWdhS3cxQlVsOC9VL01EV3ZoMzRNK0dta0h3cDREc1k3Q3hWNUptV01aYVNhUWxwSlpHUHpQSTdFbG1ia244Sy9uYi80S1A4QTdURVhpVFdtK0JQZ2k1RWxqcDhvYlZaWXp4SmNMOTJBSHVzUjViL2E0L2hyNzIvNEtTL3QyMnZ3c3RybjRTZkRHNldYeFRkb1V1WjQyQkduUnQ2NC93Q1c3RDdxL3dBSStZODR6L05aTE5OUEkwMDdGM2NsbVpqa2tua2tudVRYN0h3UHczV3FWUDhBV0RNMDI5NEo3djhBdlA4QVQ3K3g4em0yT2pGZlZLSHo4dkljSmNBakZRMFVWL1ZoK2RQVUtLS0tCSDJSYWZDUzQrTHY3SVdvL0cvdzkrKzFiNFphaGJhYnJrS3I4NTBqVWQzMkM3T09TSWJoWkxkeWVpdEVNNEZmRzlmdDMvd1FidC9EbnhDL2F3OFMvc3YrT1ZXWFFQaXQ0UDFiUXJ1SnVRekxHdHhFNEhRdkdZMlpUMlBTdnlTK05Qd3E4Uy9BejR1K0p2ZzM0eFRacW5oZlVyblRMbnJobnRwR2ozTG4rRndBeSt4RmZLWVhHcDVuaU1zcVBXS2pOZjRaWFg0U1QrVFI2TlNpMVFoaUZzN3I1ci9nTTN2MmJQaWhkL0JQOW9Ud1I4WDdKdHIrR3Rkc05SUHVsdmNJN3FmWmxCQjlqWCtxWGZ4YUY0eDBCaElFdWRNMWUyT1FjRlpMZTRUOGlHUnYxci9KSXIvU1YvNEpKZnRGTiswbi93QUUvd0Q0ZmVNZFFuRTJxYVRaL3dCZzZpYzViN1JwbjdnTTN2SkVJM1ArOVg4bStOT0Frc0RnODVwZllrNHQrdXEvRlA3ejlJNFZxeGRhcGhaZFZmN3R6L1B3L2F6K0NXby9zNGZ0TCtPUGdmcVVaaVBodldMcTBoRFp5MXVITFc3ODlROExJd1BjR3ZudFNvT1dyK216L2c1VC9aam04Si9IRHd4KzFUb2NBRmg0dXRmN0sxRmxHTnQvWXIrNlpzZDViY2dEL3JtYS9tUnIrbitGODRobjJRNFhOSU83bEZYL0FNUzBrdnZUUGdNeHdzc0hqYW1IZlI2ZW5RL3Uvd0QrQ0h2N1VVZjdSZjdHRmg0SjF1ZmZyL3c1ZGRGdVF6WmVTMHdXc3BjZGNlV0RFZmRQZXNUL0FJTGlmc2JQKzBaK3luSjhVUENWcTAvaWo0ZEdUVVlWakdYbTA5Z1B0c1dPU2RxcUpsQS91SDFyK2E3L0FJSTlmdGN4ZnNtL3RpYVJQNGl1VEI0WThYZ2FIcTM5eEJPNCt6enNQK21VMjBrOWxMVi9vQlN3VzkxRTluZElzMFVxbEhSc0ZYUmhnZzlpQ09EWCtaL0hPRnhmaDc0aTBzL3krTnFkU1h0STluZitKRDhYOG1qOTF5bXBUenJKWGc2ejFpdVYvd0R0ci9yc2Y1VlZGZnB2L3dBRlh2Mkk3ejlpajlxWFVkQzBPMmtUd2Q0bUw2cG9FekQ1UkRJMlpiYmQvZXRuT3pIWGJzUGV2eklyL1ZITE14d3ViNWZSelBCU3ZDb2xKUDEvVmJQelA1OXhHSHE0V3RLaFdXcWRnb29vcjNUaUNpaWlnQW9vb29BSy9XUC9BSUlVZjhwZ3YyZVAreHpzUDV0WDVPVitzZjhBd1FvLzVUQmZzOGY5am5ZZnphZ1QyUC9RL2xvLzRMcS84cGdmMmlQK3gwMUQvd0JDRmZrOVg2dy84RjFmK1V3UDdSSC9BR09tb2Y4QW9RcjhucURkYkJSUlJRTUtLSytqdjJZdjJXUGkzKzFsOFJvZmgzOEtiTVN1TVNYbDdObGJXemhKeDVrOGdCd1A3cWpMTWVBRFhOV3JVc1BTbFhyeVNpdFczc2pXRUoxSktFRmRzOFQ4SmVFUEZQajN4SlorRC9CV24zR3E2cnFFZ2h0clMxamFXYVYyNktpS0NTYS9xRy9ZRy80SUM2Zk1MUDRsL3R5M0xGV0N5eGVGYkdYYVFlb0Y5ZFJuSTQ2eFFuUHEvVVYra3Y3RHY3REh3TS9ZbDhNb1BCOXFOVThWWE1ZRi9yOTBpbTVrSkhNY0E1OGlIUFJGNVA4QUVTYS9SclQvQUJKdndTNUJGZnlmbjNIdFN2S1dGeVo4c09zdXI5T3k4OS9RL1M4SGtzWVJWVEY2dnQvbWU1L0N6d3A4UGZoRjRTcy9Bbnd0MGF5OE82TlpLRWdzdFBpV0NGQVA5bEFNc2U3SEpQYzE3QmIrSTF4alA2MTh3Mk91dGhjdGtkalhVSjRpOHVMZHV5YS9DSjVndVp6cVN1M3UyZldxbTRxMWpXK0xQeEEwL1NORG52dFN1bzdXMmdqYVNTV1p3a2NhS01zek94QVVBY2tuaXY1Qy93RGdvbi93V0IwTTNOOThNZjJXYnBkUXZHM1JYSGlCY05CRG5JWmJRSC9XT1A4QW5xZmxIOE9UeVBUL0FQZzRDL2JLa3R0RjB2OEFaRjhHWGUyNDFIWnFldkdOdVZ0MVArald6WS81Nk1ES3c5RlhQQnIrVTBIWS9QYXY2SzRVNFd3K1BvMDg1ek9OMDlZeDZXNk45NzlGdGJ2YytHekxNWjBwdkRVSGEyNy9BRU5IVTlSdjlSdnBkUzFLWjdtNXVYYVNXV1ZpN3U3SExNekVra2s4a21zMHRuc0tWMjNHbVYvVXkwVmtmbmpiYnVGRmQxOFBQaGw0L3dEaXY0aWo4S2ZEblNMbldMK1VqRVZ1aGJhRC9FN2ZkUmZWbUlIdlg5QW43SFAvQUFSZThMTmQyM2kzOXJMVVRlRUZYVFE5TmxLeGV1MjV1UmhtOTFpeC92bXZpTTU0aXlqSWFYdE14cXBQcEZheWZvdjFkbDVucTRYQTRuR1M1YUVmbjBQNXdhSytyZjI1L0RYaGZ3YisxOThRL0NuZ213aDB6U05PMW1lM3RMUzNVSkZERW1BcUlvNkFDdmxLdnE4UFdqaWNQVHhFRnBKSi9lcm5uVGc2YzNCOU5EOU8vd0Rnakw0Z3V2RFgvQlR2NFFYMW9UbWJWNUxWd082WEZyTkUzNk5uOEsrbi93RGc0aCtEVnA4TXYrQ2gxLzR6MHVMeXJYeHpwRmxyRFlHQWJsUTFyT1I5V2hEbjNhdm1UL2dqTDRadXZFLy9BQVV0K0ZpVzRPM1Q3K2UvbEk3SmJXczBuOHdCK05mclAvd2MvYVpiU2VQZmhING53UE5tMDdWTFZpT3BXS2FGeCtSa05mZ09QekJZYnhNd09FaS80bENhYTlHNUwvMGxuMkZHbHo1RlZtK2tsWS9sWnIrb24vZzJzL2FkVHcxOFIvR1A3S1hpRzgyUWVJNEYxclNZblB5L2E3UWJMbEUvMnBJU3JFZHhIWDh1MWU1L3N6L0hMeEYrelQ4ZmZDZngxOEw1YTc4TTZsRGVtTUhIblJLMkpvaWZTU01zaCt0ZnBIRmVTeDRoNGZ4V1V2ZWNmZDhwTFdQNHBmSThiTGNXOERqcWVKNko2K25VL3dCQ3YvZ3BoK3k5QisxLyt4dDR3K0UxcmJpZldvcmYrMDlGT1BtWFVMUE1rU3IvQU5kUnVpUHM5ZjV0RnpiejJkekphWFViUlN4TVVkR0dHVmxPQ0NPeEI0TmY2cGZnVHgvNGYrSnZnYlIvaU40U2xFMm1hN1pRYWhhU0QrS0c1aldSQ2ZmYXd6NzEvQmwvd1cxL1pMWDltWDlzM1V2RWZoMkF4ZUcvSDZ2cmxqaGRxUnp5UGk4Z0dPUGxtK2NZNks2L1d2NG44RStJNVVjWGl1RWNibzd1Y0UrNjBuSDhML0puNjd4ZGdGT25ETTZYby9Ub3o4ZkZaa1lPaElJNUJIQkJyL1FRL3dDQ1F2N1g0L2E0L1pEMGk5OFJYbjJueFo0UzI2TnJPNC92SkdoVWZaN2hoMzg2SEdUM2RXci9BRDdhL1hQL0FJSXcvdGhqOWxUOXIzVHRJOFQzUWc4S2VPdkwwWFU5NXhIRkpJLytpWEJQYnk1VGhqMlJtelg5RytLSEMvOEFyTnd2VlZDTjYxSDM0ZDNaZTlIL0FMZVg0cEh3UER1WWZVTXhqenYzWmFQOUg4ait0Ny9ncVYreEJaL3R4ZnNwNm40UzBhMldUeGo0ZEQ2cDRjbDRERzVSZjNsc1QvZHVVR3pCT04ydzlxL3p1dFIwKyswbS9uMHJWSVh0N20ya2FLYUtRRlhTUkNWWldCNUJCQkJCci9WenNjcnowUHRYOFVYL0FBY0Ivc0gvQVBDalBqakQrMVQ4TzdKWXZDdnhBbWIrMEk0VndscHJBRzZYSUF3cTNTanpWLzJ3L1RpdjVtOEV1TEhTbExoVEhTMGxlVk8vUi9hajg5MTUzN24zdkZlV2N5V1pVbHJ0TDlHZnp1MFVVVi9wTWZnNFVVVVVBRkZGRkFCWDZ4LzhFS1ArVXdYN1BIL1k1Mkg4MnI4bksvV1AvZ2hSL3dBcGd2MmVQK3h6c1A1dFFKN0gvOUgrV2ovZ3VyL3ltQi9hSS83SFRVUC9BRUlWK1QxZnJEL3dYVi81VEEvdEVmOEFZNmFoL3dDaEN2eWVvTjFzRkZGZFY0SDhHZUpmaU40dzB6d0g0TnRIdnRWMWk0anRMV0NNRXM4c3JCVkhIYnVUMkhOUktVWVJjNXV5UlNUYnNqMmo5bG45bUg0aWZ0WGZGSzIrRy9nS0x5MHdKYjYva1ZqQlpXNFB6U1NFZHowUmVyTndPNUg5bWY3TzN3UStGLzdLM3cwdGZobDhMTGJ5SUV3OTFjdmczRjVQakRUVHVPckhzT2lqZ0RGZVFmc3Bmc3grRnYyT3ZnM2FmRHpReWx4ckZ3RnVOWnZ3TUc1dWlPY0hyNWNlZGthK25QVW12YU5YOFUyT21XazJwNnBQSGJXdHNqU1N6U01FUkVYbG1aamdBQWRTYS9nN2l2aW10bnVLZUR3VC9jeGVpL21mZi9KZnFmdW1WNVZIQlV2YTF2amUvbDVmNW51a0hpQm5jSXpIbm9EWDVvZnRqLzhBQlhENFUvc3p4M1hnVDRaaUx4ZDR6alhhWWtrelkyYi9BUFR4S2h5emovbmtuUDhBZUsxK1MzN2NmL0JVdnhENDlrdmZoTit6bmR5NmRvUTNRM2VycGxMaThIUmtoUFdLSC9hR0diMkhCK0xmMkFmMmJibjlxRDlwWFJ2Q1dvSVgwUFRuR3BhdzdjcjlsaFlFeG4zbWZFZjRrOXErcnluZ3loZzhITE8rSm5hRVZ6Y25rdGZlL1JMNTlqdzhabXpxMVZoTXZWMjlMLzVmNW45ZW4vQk9pOCtOMnQvQlJmanIrMFBxMHVvK0tmSHJMcUl0MkhsMjloWWMvWmJhQ0VmTEdwVStZM2NsaHVKSXpYMlQ4WGZqWDRZK0RYd3kxejRxZU41aGI2Vm9ObkplVHRua2lNZktpK3JPMkZVZHlSWEw2WGNRMjBNZHRhS0lvWXdGUkU0VlZVWUFBSFlEZ0N2NTkvOEFndXorMUxOYmFkb2Y3S1hobTVBTjJxYXRyWVU4aEZKRnBDZnFRMGhIc3RmelZsU3I4WWNXUndkS0hMQ1VydExSUmd1aStWa3ZPeDlOaVpSeS9BdWMzZHBmZS82MVA1OXZqeDhZL0ZYN1FQeGY4UWZHUHhwSVgxRFhyeVM1WWZ3eG94eEhFdm9zYUJVWDJGZVIxcWFkcEdwYTFxRVdrNk5ieTNkMWNNRWloaFJwSkhZOUFxTGxpZllDdjJSL1pkLzRJMGZHTDRuTGIrS3ZqemNONE8wYVFMSUxNS0gxS1ZUemdvY3BCa2YzOHQvczEvcFZtZWM1THcxZ28xTXhxcW5CS3lYVjI2UlMxZnlSK01VTUpqTWZWYW94Y24xLzRMUHg4OEsrRWZGUGpuWElQRFhnM1RyblZkUXVUaUszdFltbWxZK3lvQ2ZxYS9aejluVC9BSUkrK0t0VlNEeFQrMGxlTnBOc1FzZzBpeVlOY3NEenRubTVTUDNDYmo3aXY2QVBnWit5bjhGUDJjZEJHaGZDVFFZTk1NaWdUWFJIbVhVK084c3pmTzMweUY5QUs5YXZkR3dqRUQ4T3VhL2hIaVh4a3hlS2s4SncvRDJjSHB6dldiOUZ0SDhYNW8vVmNIdzFUcFduakh6UHN0ditDZkl2dzErRUh3NytET2hMNFcrRytrVytrV1NnYmxnWERTRWNicEhPWGR2ZGlUWHVtZytJVFl5S0diQUZWOVgwenlTektPQjJyNVIvYU8rUHZoSDltLzRkWGZqL0FNVlNxWFFGTEsxeUJKZFhCSHlSb091TTh1ZWlqSnIrZnNKVXgrYzQyTkpOMUtzM2JWdHR0LzE4ajdLZnNzTFN1OUVqK1pyOXZTVjUvd0JzbjRqVHZnbVRXcDI0T2VHd1IrbGZKRmRINHY4QUZHcmVOL0ZlcGVNdGVrTXQ3cXQxTGR6dWVjeVRPWGI5VHhYT1Yvc2pncU1zUGc2V0hsdkdLWDNKSS9taXJMMmxXVTExYlovUVAvd2JzZkMrNzhRZnRhNi84VzVJODJuaFhSSklReEhIMmpVSEVhQUgxOHRKRDFyNk0vNE9aZGRndS9GbndqMEpXQm1oc3RWbllkd3Nrc0NqOVVOZmZuL0JHSDluS2Y4QVoxL1pXc0wvQUZ5THl0ZDhaeWpXcnhXR0dqamRRdHRFMmVjckVOeEhZdWEvQ3IvZ3ZuOFpMVDRsL3R6TjRNMHlUZmIrQ2RJdGRNZkhUN1RMdXVwaCtIbW9wOXdhL2hySzhlK0pQR1dwaThLNzA4UENVYjlORnl2NzVTWitnMVlQQzVFcU12aWswL3YxL0pINGkwbzYwbEZmM3VmbXgvYkwvd0FHK1g3VlkrSzM3TUdvZnM3ZUk3dnpOWStIay84QW9xdWNzMmwzak04V005UkZMdlRIWUZhK24vOEFnc3AreVIvdzFWK3hycXR4b1Z2NS9pYndRVzF6UzlveTdwRXYrbFc0NHorOGhCSUhkbFd2NUhQK0NVWDdUOG43Sy83YXZoVHhicUZ3SU5EMXliK3hOWDNIQ2ZaYjBoQkllMzdxWFpKay93QjAxL29lU3NycjVUS0dVakI3Z2p1RDJJSXIvSkR4SXdlSTRHOFE2UEV1WEswYWpWVmR1YTlxa2ZudS9LUi9VZkQxU25uT1J6d0dKMWNWeXYwK3kvNjdIK1ZPSXdlK0tWUzBMaVdOOE1weUNEZ2dqMHI5SlA4QWdxeit5Uy83SXY3WWV2OEFoWFNMWVFlR3ZFQk9zNkp0KzR0dGNzUzhJOURCS0hqeDZCVDNyODFhL3dCVXNyekhDNXZsOUhNOEc3d3FSVWw2TlgvRFpuODFZbkQxTUppSjRlcnZGMlA5RFA4QTRKQS90bEwrMkYreUZwT3ArSWJwWi9GbmhQWm8ydHJuOTR6eEtQSXVXSHBQRUFjOUM0ZjByN2kvYWwvWnY4Ri90Yi9zOStKdjJmdkhvVVdtdjJwU0M0SzdtdGJwUG50N2hQOEFhaWtBYmpxTWp2WDhMSC9CR2I5c3ovaGtiOXJ6VHJYeFBkQ0R3ajQyOHZSdFg4eHNSeE5JL3dEbzF5ZXc4bVU4bnNqTlgraEJCY0t5THNQVWNFZDYvd0FtdkVESWNSd2J4ajlleTMzYWMzN1NtMXNuZTdpdjhMNmRtaitsY2t4bFBOY3E5amlOWlJYTEwwNlA1by95di9qUjhJL0czd0crSy9pRDROL0VhMk5wcmZoeTlsc2JxTTV3WGpiQWRjZ1pSMXc2SHVwQnJ6R3Y2L3YrRGpEOWh2OEE0U0R3OXB2N2Nudyt0dDExcGF4YVY0bGpqWEphM0xiYlc3YkgvUE5qNUxrL3dsUFN2NUFpTWRhLzA4NFU0Z284VFpIUXpXbHUxYVM3U1c2L1ZlVFIvUE9aWUdlWDR1ZUhuMDI5T2dsRkZGZm94NFFVVVVVQUZmckgvd0FFS1A4QWxNRit6eC8yT2RoL05xL0p5djFqL3dDQ0ZIL0tZTDluai9zYzdEK2JVQ2V4LzlMK1dqL2d1ci95bUIvYUkvN0hUVVAvQUVJVitUMWZyRC93WFYvNVRBL3RFZjhBWTZhaC93Q2hDdnllb053citpei9BSUlxL3N1V2xscDJwZnRjK01yZjk4R2swM3crSkJ3T050MWNqMVBQa29mOSt2NTh2Q3ZoelV2R1BpZlR2Q1dqTHZ1OVR1WXJXRmZXU1p3aS9xYS91QitIbmh6US9nMzhLZkQvQU1JL0RKQnMvRDlqRlpxVkdON0l2N3lRajFkeXpuM05menY0alp2VXdPVXh5L0RPMHF6cy93REN0L3YwWHBjL1JlSE1Fc1JpbmlKclNINTlQOHp0UEVXck5OY01xbmdubjYxL05GL3dVay9iYnY4QTRsK0liejREZkRHOEtlSE5ObDh2VVo0bS93Q1A2NGpQS0FqckRHd3hqb3pEUFFDdjExL2JsK05HcGZDSDltL3hKNHMwQi9MMUdXSVdWckozU1c2WVI3eDdxcFlqM0ZmeUtNek14WmprbmtrOVNhK0g4T3NpbzExTE9jU3I4cnRGZWZWLzVIdWNSNDZkTnJCMG52cS84aEFNR3Y2NS93RGdreCt6T3Z3UCtBVUhqTHhGYmVWci9qTXBmWEc0WWVPMEFQMldJOXg4cE1oSHEyTzFmengvc0lmczVYSDdTMzdSR2tlRXJ1RXlhSnB6RFVOV2Zvb3RvU0Q1ZWNkWlh3Z0hvU2UxZjIyZUZkSFZJNDdlM2pFYUtGVlVVWUNxdkFBQTZERlQ0cTU3N0hDUXlLaExXWHZUOUZzdm05ZmtqeXVIc0p6VGxpNUxiUmV2VTJkYjF6U1BCUGhQVVBHbXZueTdIU3JTVzh1R0F5UkhDaGRzRHVTQmdEMXIrWTd3Zi93VFgvYXUvd0NDZ2Z4cDF2OEFhUDhBalpHL2dQUWZFZDQxNUc5K2hhOWUyWTRoaWd0VHRLcWtRVlEwdTBjWkFPYS9yYTBudzVGY1FCSm93Nm5BSVlBZ2ozQnJpUGo3OGMvZ2Yreko0UFBqdjQ2K0liWFFiRTVFUW1ZTlBjTW96c2doWE1rcmV5cWNkeUsvanpoemlQTk1qbFhvWkJRNXNSV3RGU3R6TlI3UmozYjFiZDFvdEQ3M0Y0U2hpbkdlTGxhRWRiYkw1cytUdjJiUDJDdjJkdjJWTk1SZmhmb0t5YXVZeEhOcTk3aWU5bDlmM2pERVlKNTJ4aFJWL3dDT0g3Vm43Ty83T2wvYmFIOFVmRU1jT3NYOGlSMitsV2FOZDZoSzBqQlZDMjBJYVFiandDd0FKNlYrRFA3WVAvQmIzNHJmRnE1bDhBZnNtV0UzaExTTGhqQU5Sa0FrMWE1M0hhdmxCZHlXKzdPQUUzUHo5NEd2MEQvNEpjZjhFb3RmOEFYOXIrMWYrMWpISnFIamU4eGRhYnAxNHhua3NmTUdSY1hUT1dMWFJCeXFrbnkrL3dBLzNmdU15NFV4R0N3Y3VKZkVQRnk1NWZEVFVyMUp2b3I2cUtYV3lkbDJka1pZZk1ZMUtpd09UVTFaYnkreWwrcCt4TVdpK1picEx0WWIxRFlaY01NODRJN0VkeFZDL3dCQlh5aVN1Y2UySzkvR2dIT1BLSXpYNHUvOEZOZitDb1BnWDlrUFQ3bjRTL0NsNE5jK0k4eWJYak9KTGJTUXd5SkxuQncwMkRsSWZ4ZkF3RC9NbVM1SG1mRWVZeHk3S3FibEovZEZkMitpWC9EYW4ydUx4ZERCMFhYeERzdno5REgvQUc2djJ6dmhaK3lOb0p0ZFhaZFU4VTNzZTZ5MGlKd0hZSGdTenNNK1ZFUFU4dDBVSGtqK1MzNDRmSDM0bC90RGVOSmZHM3hMdjJ1WmpsWUlGK1dDMmpKeUk0WStpcU81Nm5xU1RYQStPUEhYaS80bGVMTDd4ejQ5MUdmVnRXMUtWcHJtNnVITHlTT3h5U1NlZ0hRQWNBY0RpdVRyL1hqZzNnZkxlRXNLbkQzNjdYdlRmNVI3TDhYMTdIODQ1bm10Yk1LalcwZWkvd0F4emZNM0Zmb3Ivd0FFMWYyVHBmMmwvanphNmg0a3R5M2hYd3k4ZDdxSlpjcE82bk1Ocm5wbVJobHY5Z0gxRmZFZnd6K0cvaTM0dCtPZE8rSHZnZTJOMXFXcFNpT0pmNFZIVm5jL3dvaTVaajJBcit5NzlqZjRBK0YvMmRQaGxwL3czOE1xR2VJZWJlM09NUGMzTEFlWkkzdDJVZGxBRmNIaUR4UXNneW1XSHcwdjMxVk5SL3VyckwvTHo5Q3Nxd1AxdXR6elh1eC9IeVAwSXZmaUw0WStEdnczMW40b2VNSlZ0OUs4UFdNdDdjSDdvQ1FJVzJqM1lnS285U0JYK2V4OFkvaWY0ZytOUHhXOFJmRnZ4UWM2aDRqMUM0MUNjQThLMDdsd2cvMlVCQ2oyRmYwRC93REJiTDlzU0t5OFAyWDdIWGdTN0RTem1MVVBFVHhObmFxL05iV2pZN2s0bGNmN2xmelhWOEo0U2NNenluS3F1ZFl1TnFtSXRhKzZndHYvQUFKNitsanN6dkZxdFhWQ0QwaitmL0FDaWlpdjY2UGh4UVNEbFRnaXY5RWIvZ2xmKzAvRCsxUit4WjRUOGE2aGNOUHJla1EvMkpyQmM1YjdYWktxQnozL0FIc1d5VEo3c2EvenVLL292LzROM2YybDVmQS94NzE3OW1qWExrTHAzamExTjdZbzVBQTFHeFVzUXVlOGtCZkk3bEJYOHErTVBEMzl1Y0lWTVZTamVwaDM3UmY0ZnRyN3Rma2ZwL0NXWWZVczFqVG0vZG43cjllbitYelAxdC80THUvc294L0h2OWttVDR0ZUdyTTNIaUw0Y08yb0kwYTVrZlRaTUxlUitwQ0FMTjdiRDYxL0RIanZYK3A3ck9sYVhyMmtYV2g2M0N0elpYMEwyOXhFd3lza1VxbEhVajBaU1JYK2JiKzIzK3puZmZzby90UmVML2dkYzdtdHRKdldhd2tZRUdTeG5BbHRuOXo1VEtEN2cxK1UrQlBFanhXVzErR2NUTDNxWHZ3L3dTM1h5bHIvQU52SDAzRzJYK3p4TU14cExTV2o5VnQ5Ni9JK1dvczdXMjlhL3dCQ1gvZ2pwKzEvL3dBTlovc2E2TGRlSUxrVGVLUEIyM1E5WUJiTWptQkFMYTRidisraEFKUGQxYXY4OVlNUUNCM3I5bnYrQ0dmN1Z4L1oxL2JLc3ZBdXZUbVB3OThSVVhScmtFNFJMdkpheWxPZVA5YWZMUHRKWDd6NG04T0xpRGhpcktsRzlXajc4Zmw4UytjYi9OSStFNGV4L3dCU3pHS2svZGxvL3dCSDk1L2VENDU4SWVGZmlkNEoxYjRiK09MUmI3UnRjdEpiRzl0MzZTUVRLVWRlaDV3ZUQyUE5mNXAvN2JuN0szaXo5alQ5cFB4SjhDZkZDU05EcDA1bDAyNmtYQXU5UGxKYTJuVTlEdVRoc2RIRER0WCtsNnQwVlB6NUdLL24wLzRPQ2YyUVkvakorenhaL3ROZUViVnBOZjhBaDZkbDdzR1dsMGlkdjNoSUhKK3p5a1NBOWxMbXY0dThKZUtIbEdkcktzUkw5MVhzdlNmMlg4L2hmcXV4K3I4VDRCWXZDL1dhYTk2R3Z5Nm44VGxGRkZmNnNIODNCUlJSUUFWK3NmOEF3UW8vNVRCZnM4ZjlqbllmemF2eWNyOVkvd0RnaFIveW1DL1o0LzdIT3cvbTFBbnNmLy9UL2xvLzRMcS84cGdmMmlQK3gwMUQvd0JDRmZrOVg2dy84RjFmK1V3UDdSSC9BR09tb2Y4QW9RcjhucURkYkgzUi93QUU1dkJ0dDRyL0FHcU5EMUMvVU5Cb1NUYW1RUnh2aFhFV2ZwSXluOEsvcHFuOFNOSk5nU2pKOTYvbm4vNEpnMjZ3L0VYeExyZWZtaDA2S0ZSai9uckxuUDhBNURyOXRMYlZHa0kzVi9GL0gvTlh6bFJsdEdLWDM2L3FmdS9EcWpETDc5VzMva2FYeGorR1BoYjQ5ZkR1L3dEaHI0Mk1nc3IvQUdueklTQkpGSWgzSkloSUl5ckRvUnpYNXQrSGYrQ1FQZy8rMmpjZUlQR2w1Y2FjR0pXRzN0RWltSXp3R2xhUjEvRUlLL1VYVHJ0bVZhOUYwajUyVXIySDVjMStONGJpWE9NbG95dzJYMW5HTDZXVDE4cnJUNUh1NHJBWVRGVFZXdkM3UmQvWm4vWjcrRjM3UC9oa2VFdmhmcGkyVVVoMzNFN0hmUGNPT2pUU25saU93NEE3QVYraHZnclNXbGtYSE9jVjg1K0JyWXZLcW5vZXY2VnhmL0JSSDlvay9zcWZzWStKZkd1aXkrVnJ1c291aWFVeW5ESmMzaXNHbEhPZjNVUWR3Ui9FQlg1akdHTzRoeldHSGNuS3BWa2xkNjc5ZmwrUVZKVXNKUWNvcXlpajVRL2J6LzRMWWVCUGdCY1gvd0FJUDJYSXJmeFI0dnRXYUc2MVdZYjlNc1pCd3lvQVFibVZEd2NFUnFlcGJrVi9LaDhWdmk5OFovMmsvaUcvakw0cDZ4ZmVLUEVHcFNpTkdsTFNPV2tiQ3hRUkw4cUxrNFdPTlFQUVY1eG9HaDY3NHMxNjE4TytITFNmVWRTMUNaWUxhM3QwYVdhYWFSdHFvaUtDek96SEFBQkpOZjNlZjhFY2YrQ0lPbi9zcDZaWS90Si90UDJjTi84QUV1NlJaZFAwNXYza09oSTY5eDkxNzBnNFp4eEY5MWNuTFYvZWRTaHd2NGFaVDdlblR2VmFzbnB6emZyMGozdG92Tm40NzdURzV6aUZGdTBmd1grYlBuTC9BSUpHL3dEQkZ4ZmdaYTZmKzB0KzFMcHkzSGphUlZ1TkowZVhEeDZTckxsWloxNURYblBDOUl2OS9rZjBSRHcwN0g3clpZL21hK2ladkRhN01EZytncitUbi9nczUvd1dtc1BodTJxL3NtZnNjYXFseHJwRDJtditKTFpneTJXUnRlMHNwRk9ET09WbG1CeEg5MWZteVYvaDJlRjRoOFIrSUx5ZDVQcjlpbkg5RitMZm1mcTFPdGdzbXdkb3F5WDN0a3YvQUFWcC93Q0N3ZWpmcy9pLy9ady9aWnY0Nzd4c3dhRFZOWWlLeXdhVGtFTkZDdytWN3dkenlzWHUzQS9qYzFmVnRVMTdWTGpXOWJ1SmJ5OHU1R21ubm1jdkpMSTV5enU3WkxNeE9TVHlhcHp6ejNVNzNOeTdTU1NNV2QySkxNeE9TU1R5U1R5VFVWZjZTOExjSzVad3BsNndXQWplVCtLYitLVDgvTHN0bDk3UHhYSDVqaU14ck9yVjI2THNGU1F3elhNeTI5dWhra2tJVlZVWkxNZUFBQjFKTlIxKzRYL0JKMzlpU2J4emZmOEFEVWZ4RXRQK0pScFVyUjZKRElPTG03VGhyakI2cENlRlBkK2Y0YStuemZOTU5rMkFuajhTOUZzdTc2SmVwNStIb1R4TlZVb2RUNjgvNEo5ZnNkUi9zK2VCMThaZU1yY2Y4SmZya2F0Y2JzRTJsdTJHVzNYMGJ2SWZYam9LKzBmMmxmMmwvRDM3STN3UDFENG42aHNsMVdUTnJwRm8zUDJpOGRUc3lNL2NRWmVRK2d4MUlyM0M2c3JYVG9aTCsra1NDQ0JUSkxKSzIxVlJSbG1aandBQU1rbXY1S2YyK3YycnIzOXFMNHh5M21rU3VQQytoYjdQU0lTZUdRSDU3Z2orOU1SbjFDaFIycitLTW95ckU4YThReXgyWjYwMDd6N1crekJmMXRmcWZwdUpyMDh0d2FwVU4rbitaOGMrTC9GbmlIeDU0cDFIeHI0dHVudmRVMVc0a3VycWVRNWFTV1Zpek1meFBBNkFjVnpsTDcwbGYzeEdLaEZRaXJKSDVPNzN1d29vb3JRa0s5UitDWHhWOFEvQTc0dmVHdmpCNFZrTWVvZUc5UnQ3K0xhY2J2SmNNeUgyZGNxUjNCcnk2aXNLdEtuWHB5bzFWZU1rMDEzVDNScEdUaEpUaTlVZjZqWGdUeDU0ZStKWGdMUmZpTDRUbUZ4cG11MlZ2ZjJzZy9paXVJeEl1UjJJQndSMk5mek9mOEhHUDdOclgraytFUDJyOUF0Y3Zhc2RBMWVSQi95emZkTFp5UDhBUnZNano3cUsreWYrQ0RuN1F6L0Z6OWpCZmhwcXNvYlV2aDdmUHAyQ2ZtTmxQbWUxUC9BY3lSL1JSWDZQZnRpZkEzVFAybHYyWi9HZndTdjBEU2EzcHN5MmprWjh1OGpIbVd6ai9kbFZmd3pYK01tVlRxZUh2aVA3T2J0Q25VY0plZE9YWC93RnFYcWordmNUR09mY1A4NldzbzNYK0pmOEhRL3pZYXY2YnFGL3BGN0RxK2x5dEJjMnNpVFF5b1NySkloREt5a2NncVFDQ0tUVWRPdmRKMUc0MHJVSXpGY1dzand5b3c1VjBKVmdmY0VFVkJHMnhTVFgrei91eWozVFA0LzFpei9SL3dEMkJmMnBySDlybjlsVHdwOFpVbFZ0U3VMVVdtcklPc2VvV29FZHdDTzI5aDVpL3dDeXdyNnM4UWFYbzNpM3cvZitFL0VzQzNXbmFuYnkybDFDL3dCMlNHZENraUgyWldJcitSSC9BSU41UDJsN2p3MThVL0UzN0xldHpqN0Q0bXQvN1cwMVdQM2IyMFhFeXIvMTFoK1lqL3BuWDliaTNLcjE2MS9pengxa1UrR09MTVJoY1BwQnZuaC9obHF2dWQxOGorck1weGl4K1d3cXkzdForcS96UDg0djl0YjltelZQMlMvMm0vRmZ3TjFVdTl2cFYyWDArZGhqejdHY2VaYlNlNU1iQU5qamNEWHlvMk04ZEsvcmQvNE9GdjJaQjR1K0cvaDM5cTN3M0FEZWVHM1hTTlhLajVtczdoeTF2SWNkb3BpVk9mOEFub0sva2hyL0FGVjRMNGdqeEx3NWg4eWsvZnR5ei94UjBmMzcralA1enpYQi9VY2RQRHJiZGVqL0FLc0ZGRkZmcWg4OEZmckgvd0FFS1A4QWxNRit6eC8yT2RoL05xL0p5djFqL3dDQ0ZIL0tZTDluai9zYzdEK2JVQ2V4LzlUK1dqL2d1ci95bUIvYUkvN0hUVVAvQUVJVitUMWZyRC93WFYvNVRBL3RFZjhBWTZhaC93Q2hDdnllb056OVBmOEFnbWU3RHhGNHNSQmsvWnJROGVnZVFmMXI5a2RMaHVXWmVHNTlxL0R6L2duSDhUL2g1OE12aXRybDU4VDlUaDBuUzdqUjVENTl3U0Y4eUdSSENLQUNXZGhuYW9CSnIyUDlvei9ncGRxR3NOUDRTL1o1dFcweXl5VU9yWENnM1VnOVlZemtSQTlpMlcvM1RYOHhjUlpIbVdiNS9LbGhhZnV0UnZKNlJXbHQrcjhrZnJHVzVuaHNKbHlqVmVxYjA2bjZUL0dIOXBYNFVmczg2YUovSFYrSHZtVXREcDl2aVM1a3gvczV3Zy8ybklIcG12a0Q5bUg5ckg0eGZ0Wi90WWFUb051ZjdFOEs2VEhjYWhOWVd6Wk1xeEx0aiswUzREUG1SMCtVWVgyTmZpRHFPcDZscjE5TnJHdFhFbDNkWERGNUpwbkx5T3g2bG1Za2tuMU5mdXQvd1E4K0dUYTc0azhkK1AzajNMYXdXZW5vU09NeXMwcmdmaEd0Y1diOE5aVHd2dzFpOHhxTDJsWGxzcFBaT1h1KzZ1bHI3N25IU3pQRlpsanFkRlBsaGZaZVd1clA2SHZoM2J2OXFqUmxKNUZmaVovd1h1OGMrSVBGbmp6NFkvc3hlRG9aYjI1YUtYVkRaMjZ0SkpQZFhjZ3RyWkZSUVN6WVJ3b0EvaXIraW40ZitDSFJsd0FNOU9LN1A0TS9zR2VCNS8yeU5XL2JPOGRwSHJIaUVXbHJwZmgrSjEzUjZYYlFSYlpaVUREbTRsa1ovbi9nUTRISkpyK1QrRGN4d3VWNXE4MXhDNXVTTXVWZDVQUmVtN2QvTHZZK3R6U0U2Mkg5akhxOWZRK2Evd0RnaUIvd1JWMEQ5a1BRclA4QWFOL2FHc29yL3dDS2wvRHZ0YmR3Skl0Q2ljRUdPTThxMTB5bkVrZys1OXhEOTRuK2s4K0cxWWJRTTkrOWIvZ0hRM0ZvdVY1SXg2MS9LNS93Y0VmOEZ3WXZnSGFhcit3OSt5QnFxdDQ0dVkydHZFK3UyajUvc2VOeGhyTzJkZjhBbDhkVGlSd2YzSU9CODUrWDdINmpuSEdtY2M5UjNsTHI5bUVmMFMrOXZ6Wjg2cTlEQVVyUjJYM3MrZVArQzdYL0FBV3hnOEJYR3Jmc1Qvc2NhcUJyYWg3VHhQNGt0SC80OU04U1dGaklwLzFwSHl6ekQ3bktMODJTdjhUMHBacFdaaVdKT1NUeVNUM05Fc3NzMHJYRXpGNUhKWm1ZNUpKT1NTVHlTVFRDU1RrMS9lMlFaRGdPSGNDc0Znby80cGRaUHUvMFhRL09zVmlxMkxxZTBxdjA4aEtLS0srelBPUHJYOWlQOWxIeForMlgrMFBvdndYOE5ib2JhWmpkYXBkZ0VyYTJFSkRUeW4zeDhxRHU3QVYvZERGOEt2QzN3MjhINmQ4Ty9BMWt0anBHajIwZHBhd1JqaElveHRVZTVPTXNlcEpKUE5mUEgvQkJmOWc1dmdOK3gydngxOFgyZ2o4VGZFOFI2Z3BaY1BCcFNaRnBGazgvdmN0TzNzeStsZnJKNDU4R2FQb1dnYWo0dThTeUxaNmJwVnZOZVhjejhMSEJBaGtrY25qQUNxVFg4TGNjWnhWelhOZnFPSGQ2ZE4yWG5McS8wWC9CUDFESzZFYUZEMnN2aWY0SS9sTi80TEIvdEtyOEtQaHhCK3ozNFV1Tm10K0xZdk12eXVROEduQmlDdnNaMkJYL0FIUTNyWDh3VWlCQ0FLK2p2MnN2MmdOWC9hYy9hSThUL0diVmZraTFXOGY3RkR6aUN6aU95MmlBUDkyTUxuMVlrOTYrYzVpQ1JpdjZ2NGJ5aUdTNVZUd3FYdlBXWCtKNy9kc2ZDWXpFUEUxM1BwMDlDR2lpbkkyeHcrQWNFSEJHUng2aXZ1anlqOXNQK0NUMy9CS0x4SCsyZDRraCtNSHhkaG0wejRZNlhQOEFNM0tTNnZMR2N0Ylc1NmlJZEpaUjArNnZ6WksvWVgvQlhiL2dqcFllQWJHNy9hWi9aQzBueXRGdDR6SnJmaDIyQmI3S3FLTTNkb3ZKTVhHWll4OTM3eThaQS9WYi9na2wvd0FGSXZoUCsxbDhKTk8rQzB0blkrRmZISGhXeGpnazBhMVJZTFc1dG9GQ0M0c1l4d0Y3eXhEbEdPZVZPYStxUDI3djIzdmhKK3c1OEk1UEhueERrRjdxdCtza09qNlBHUjUxOU9GNUhmWkNtUVpKQ01BY0RMRUEvd0NjMmFjWDhjMGVQWTRlbFJhcytXTkg3TW9ONzM2dHJYbjZlaWFQMzNEWlRrODhsZFNVMWExM1Bxbi9BTURhM1UvemphSzduNG1lTjVmaVY4UXRhK0lOeHA5cHBVbXRYczE2MXBZUmlHMmhNemwvTGlqSENvdWNBVncxZjZLd2NuQk9hcyszWS9CWkpLVFVYZEg3bGY4QUJBbjQzM0h3NS9iSm0rRjEzY2JMRHgzcGsxcDVaUEJ2TFFmYUlEanB1MnJLby8zcS90Vk53VmZJNmprR3Y4MFA5bjc0bmFsOEYvamQ0UitMR2xPWTV2RDJyMmw3dUJ4bElwVk1pL1JrM0tmWTEvcE8ydXFXdXEya09wMlRob2JtTkpveU9jcElvWlRuNkd2OHh2Ry9KbFJ6ekRadkJhVllXZjhBaWcvOG12dVA2UjRNeGpuZ2FtRmIxaTdyMGY4QXdVeitDei9nclA4QUJXMStCZjdkL2pYUmRLZ0Z2cDJ1ekpydG1pakNoTlFIbVNiZllUQ1FmaGl2elpuNml2NmZQK0RpMzRYd21UNGNmRzJ6Z0FmL0FFdlJMcVVEbGdOdHhiaGo3Wmx4WDh3VTNiNlYvY25BMmFQT09FOEZqWnU4dVZSZnJIM1g5OXJuNHJuZUdXRXpTdFNXMTdyMGVwN1AremQ4WmRZL1o3K1BIaFQ0MDZHekxONGQxS0c3WUwxZUlOdG1qK2p4RmxQMXIvUjUwYnhQcFhpVFJiTHhOb1U0bnNkUnQ0cnEza1hvOFV5QjBZZXhVaXY4eG12N3RQOEFna3o4WVI4WHYyRWZCVjFQS1piencvRkxvZDF1T1NHc25LeDUrc0RSbXY1Mzhhc21qWHdPRnptQzk2RGNINlMxWDNOUDd6N1RoUEV1TmFwaFc5MWRlcVB2SDQ0L0Rmdzk4ZFBoQjRsK0RuaWxCTFllSk5QbnNaTS93TkloOHVRSHNZMzJ1RDZpdjg0THh2NFMxbndENHoxYndONGlpTUYvbzE1TlpYRWJEQldXQnpHNHdmZGEvd0JLZDdnYmNBMS9FNS93V3ArRVAvQ3Mvd0J1SFZ2RWxuRDVkbDR4czdmV0kyQXdwbFlHRzR4NytaRVdQKzk3MThoNEw1bkxENDdFNUpOKzdOYzYvd0FVZEg5NmErNDlMaXZEODlLbmk0cloyZnAvWDVuNUowVVVWL29nZmg0VitzZi9BQVFvL3dDVXdYN1BIL1k1Mkg4MnI4bksvV1AvQUlJVWY4cGd2MmVQK3h6c1A1dFFKN0gvMWY1YVArQzZ2L0tZSDlvai9zZE5RLzhBUWhYNVBWK3NQL0JkWC9sTUQrMFIvd0JqcHFIL0FLRUsvSjZnM1FVVVVVREpVa0tqYml2NjlmOEFnZ2w4UElJZjJTOWM4WHZIbVhWL0VrNjVQZExhQ0ZCK0dXTmZ5RERnNXIrNXovZ2g5NE04UWVHZjJBL0QwbmlDMWUxT3E2bGZhaGJCeGd5VzBzb1dPUUQrNjIwa1o2akI3aXY1aDhYTVI3RGhDVUUvaW5CZXU3L1ErMnlDUE5qMUxzbWZzZDRIOEtvQ2piQXYwcjduK0d2aCtPSm84cmc1Ny9Xdm16d2JiZnZWWUE0R0srWVArQ292L0JVRHdiL3dUUi9aN092NmY1T28vRVR4SkhKYitHdExjZzRrQzRhOXVFNi9ab0NlUi9HK0VIVWtmd3Z3M2c4VG1XS3A0UEN4dktUdC93QUgwWFUvUnNmVmpSZzVUWjVKL3dBRjN2OEFndFJwMzdBbncwbC9aZjhBMmE3K09YNHcrSkxYL1NMcU1oLytFZnNwaHhPdzZDOG1VLzZPcCs0UDNoSDNRZjhBT0oxTFZOUzFpL24xWFZyaVM2dXJtUnBwcHBuTHlTU09kek83TVNXWmlTU1NjazEwM3hIK0kzamo0djhBajNWL2loOFM5VG4xblg5ZXVwTDIvdmJsdDBzODhyYm5aajllQUJ3QmdBQURGY1ZYK3FXUjVMaHNqd1N3OUZYay9pZmQvd0NYWS9ENjlhVmFwek1LS0tLKzBPTUsreXYrQ2ZIN0xtcWZ0bWZ0bC9ENzluT3dpYVMzOFFhdEVOUVpjL3U5UGd6UGVPU09tSUVmQjljVjhhMS9YZjhBOEdqSDdQOEFaK0xQMmsvaVgrMGZyRUcrUHdkb2NHbFdVakRLcmM2dEt6U0VISDNoRGJzUG8xZlBadGluZ3N1clltTzZXbnE5RitKdlNqelZJeFA3WXJiNGVhVG9tbFd1Z2FOYkpaMkZqQkhiVzF1Z0NwSERFb1NORlVjQlZVQUFDdndLL3dDRGpINDkydjdPbi9CUExVL0FlaXplVHJYeEp2b2RCaENIREMwR2JpOWJqbmFZNHhHZlh6Sy9wRTFkNG9rWWppdjRGLzhBZzY1K05UK0pmMmwvaHo4Q3JhWE1YaG5RSmRVblFIZ1Q2bk9WWEk5Ukhiajg2L2l6aHZBckc4UzBJeVdrYnlmeTEvT3graVlpbzZlQmxKZGRQdlA1U0ZibmRTc2NuTk5vcis5RDgwQ2lpdnVqOWdqL0FJSjhmSDcvQUlLSGZGNWZoZDhGYlJJcmExQ3k2cHJGMEdGbHA4Qk9OOHJLQ1dkdVJIRXZ6T2VtQUNSeTFxMUxEMHBWcThyUlc3WnBDRXFrbENDdXo1UCtIM2o3eGo4TFBGMm1mRVg0ZmFsTnBHdGFQT2x6WjNkdTJ5U0tTTTVCQjdnOUNEd1JrRUVFMTZMKzBaKzB4OFkvMnNmaWZjL0ZqNDM2czJxNnRjS3NTNEFqaGdpUVlXT0NKZmxqUWRjS09TU1Rrbk5mNkF2N0xuL0JDMzlpSDlqZlFyWFVOVTBLUHgvNHNqUWVkck92UkxNb2tISk52WnR1Z2hYUFE0WjhmeDAvOXFqOWdMOWovd0RhTDA2VFIvaVg0RzB6emlwV0src0lWc3IyRTQ0S1RRQlNjZjNXM0w2aXY1cHpIeEV5SEE1bEN0UEN5bGE4ZmFXWE1rOTdKNjIrYTlEOUN3K1JZMnRoM0dOUksvMmRiZjE4ai9OOWZHZUtaWDY4L3dEQlJmOEE0SlBmRVA4QVl4YVg0aytBN3FUeFI4UHBKZG4yd3BpNnNDNXdxWGlMOHUwazRXWmZsSjRJVTRCL0lhdjZDeTNOTUJuT0VqanN1cUtjSDFYNU5icCtUUGlNVGhxMkVxdWpYalpva0VoQ0ZNZGEvd0JCdi9nbno4U3IzNG0vc1UvRFR4aGZTbVc1azBPM3Rwbkp5V2t0QWJaaVQ2bnk4bjNyL1BncisyWC9BSUl2ZUtuMVg5Z0x3elpFNU9uWDJwV3BIcGk1YVFmK095Q3Y1Zzhac0pHdHc1UXhMV3NLaSs1eGwrcVIra2NJVm5UekNjT2pqK1RSdmY4QUJhL3dIRjQ5L1lFMS9WQW02NDhOWDFqcWtUWTVBV1h5Sk1lbVVtYjhxL2lCbC9oejF4WCtnNyszSjRlWHhwK3hqOFR2RDdLQ1pmRGwvSXVSa0JvWWpNRCtCVE5mNTd4TzQ1cS9CcXRPWERkYkRTK3hVZHZScFA4QU1PTG9SV1lRcXJySDhtSlg5V0gvQUFiditNcE5WK0dIeEYrR3p5Wk9tNmxaNmhHaFBSYnFKb21JN2RZUlg4cDlmMFBmOEc0WGlGMC9hdThZK0FkeEM2eDRaYVlEc1h0THFFamoxMnlOK0dhL1d1UGNBc3g0VnhWRHFrcEwvdDFwL2tmSjVKVzlobWRLZnkvQS9yREdreUhuYng5Sy9uSS80T0gvQUlYdko4T3ZoMzhWMGg1c0wrNzBtU1RIUmJtTVR4ZysyNkY4ZTVyK3JxMzhINHhnWnI4anYrQzdId2hYeEYvd1RkOFc2d0lkMHZoNiswM1UwYkhLN2JoWUhQOEEzeE0yYS9oL2dqQjFjdTRud21KV2l2WitrazErcCt4WnZValh5K3JUZmEvM2FuOEJsRkZGZjZnSDg1Qlg2eC84RUtQK1V3WDdQSC9ZNTJIODJyOG5LL1dQL2doUi93QXBndjJlUCt4enNQNXRRSjdILzliK1dqL2d1ci95bUIvYUkvN0hUVVAvQUVJVitUMWZyRC93WFYvNVRBL3RFZjhBWTZhaC93Q2hDdnllb04wRkZGRkF6NlQvQUdRdjJlZGIvYXAvYU84S2ZBdlJjb05idlZXNm1BSjhtMGkvZVhNdkg5MkpXeDZuQTcxL28vZUNmQmVpK0RQRDJuZUR2RFZ1dHJwdWxXOFZuYXdvTUxIREFvUkZHUFJRQlg4eW4vQnQ3K3pmYTNzbmpqOXFQWGJRdTl1VThQYVZLd3dGTGhaN3hrOVNWOHBNanBrajFyK3NyVE5MTE1ISU9hL3k4OFg4K2xtSEVNY21vdjNLQzEveHkxZjNLeSs4L2JlSDhHcVdEZUpudkw4a2Q5NEgwd1BMSEdlcnNCWCthZjhBOEZRdmpuOFFmajMrM2Q4U2ZGSHhCMU45U2ZUTmN2ZElzRlBFZHRZMk03d3dRUkwwVlZWZWVPV0pZNUpKci9UbThFNmVJWjRwamtiV0J6K05mNWJ2L0JRanczTjRSL2JyK01IaDJkUExhMThZYXd1M3BqTjNJdy9RMSttZURsS0gxbkZUa3ZlVVZiNzlmMFBEeitUOW5DM2MrUGFLS0svdmMvTGdvb29vQUsvdjMvNE5JdEl0ZEcvWTIrSi9pbmJpWFV2RjBjQmJIVkxheGpJSDRHVmorTmZ3RVYvZkgvd2E0YTBkTi9ZSDhYd0E0M2VNcmtuL0FNQXJXdnlQamV2OVg0ZnFWUE9LL0U5N0xhWHRzWEdCL1VGNGoxOURsUWVLL3dBMGIvZzRPOFdYWGlyL0FJS2wrT2x1R3l1bTJtbFdVWS91ckhaUk5qL3ZweWZ4ci9STDFmWGZPWnZtNjU2OFYvbkNmOEYxclNlUC9ncDk4UlpyakFOei9aMHluMVZyR0hIOHEvbjd3NXJ4cjhRMVgvMDdmL3BVVDdiT3FQc3NGRkx2K2pQeURvcFdHMDRwSy90MC9LelYwTFJOVjhUYTNaK0hOQ2hhNHZkUW5qdHJlSmVXa2xsWUlpajNMRUN2OVhiL0FJSlhmc0RlRHYyRi93Qmwvd0FQL0JqdzdiUlBxNWlTODErK1JmbXZkVGxVR2R5eEFKU00vdTRoMlJSM0pyL09hLzRJK2ZEelMvaWwvd0FGTi9neDRPMW1OWmJaL0VVVjI2UDkxdnNNY2wyQWZZbUVDdjhBWFgrRmZoenpJeTBnd0ZYUDFOZmtYRWthdU14TkRMNC9EOFQ4K2krN1UrbndFbzBhYzY3MzJQdy8vd0NDeHY3ZXZnWC9BSUp4ZnM5UDhRTlVoajFIeFRycnRaZUhkS1luRnhkQmR6eXlrWUt3UXFRMGhHQ2NxbzVhdndGLzRKZC84Rlp2RVg3WTA5LzhHUGo4MXRENDd0RWt2TEs3dDBFRVdvMndZczZDSWNMTkFEMFhoazU2cWMvTlAvQjNUNDQ4VmFqL0FNRkhmRGZ3MjFKblhSdkQvZzZ6bnNJejkweVgxemNOY1NBZXBNYUllL3lmU3Y1OS93QmkzeFByWGd2OXJmNGIrSWZEck10MG5pR3dpQVU4c2s4eXhTS2ZZbzdBajByNVBNT0M4dHh1UVY0VklMMnJUa3BkbXRsNmQvWHlWdlhvNXZpS1dPaEtEMDJhNy84QUJQNysvR21tZUgvR2ZoM1VQQjNpNjBqMURTOVRna3RydTJtWGNrc1VpbFhSaDZFR3Y0RHYyMnYyY2JuOWxmOEFhUzhSZkNOZDdhZEJLTG5USlhPV2tzYmo1NENUM0tqNUcvMmxOZjNvYW5xTWlTU0F2bkJQU3Y1WS93RGd2TG8xckY4WWZBbmlpTVludnRJdUxlVStxMjg0Wk0rdit0SXIrZFBDbk1NUmhjK25sbC9jcXhidC9lanFuOTEwZmRjUzBJVk1Fc1I5cUxYM00vQnl2N0N2K0NIYzkxYmZzVEVYSitSdkVXb3RIN0xzdHgvNkVHcitQV3Y3UGY4QWdrMzRlbjhIL3NQZUVJTGhTajZrOTVxQkhjaWU0ZmFmKytGRmZ2Zml4T1ArcXlwUGVWU052bGRueG5ERjFtTGt1a1graCtrL3huZ3Q5VitCUGpheXVzbU9mdy9xaU1BY0hEV2tvTmY1elE2Q3Y5Q1Q5cER4VkY0Wi9aZytJdmlDWnZMVzA4TmFvNGZPTUUyc2lxYyt1U01WL251OXE4SHdpcE9sbFdLYjZ5WDVIbzhWVDU4UlM5SCtZbGZ2Ri93YmtTTzMvQlN6UzlNUVpXKzhQNnZDdzlRSTBrSDZxSy9CMnY2RS93RGcyUDBCOWQvNEtsNlE0VWxMTHc1ck03RURvREVrWS9WOFYvUzJiVTFXeXl2U2ZXTC9BQ1B6bkNUNU1UQ2ZabitnZHAzZ1ptMjRqSFBwL3dEcXI0US80SzhmREFhai93QUV4UGpjanhiL0FMTjRZdWJvWUdjRzJaSmdmdzJWKzF2aC93QUpyS0ZDSUFwUHBtdmkzL2dyeDRidGRJLzRKWC90QmFsS05pUitCdFdHN0J4dWFFcW8vRWtWK0E1ZGtVWVlpbFdpdG1uK0o5eGlNZnpVNVFiM1IvajVVVWdPUlMxL1Q1K2JoWDZ4L3dEQkNqL2xNRit6eC8yT2RoL05xL0p5djFqL0FPQ0ZIL0tZTDluai9zYzdEK2JVQ2V4Ly85ZitXai9ndXIveW1CL2FJLzdIVFVQL0FFSVYrVDFmckQvd1hWLzVUQS90RWY4QVk2YWgvd0NoQ3Z5ZW9Od29vcjA3NEtlQnBQaWQ4WXZDbnczaVV1ZGYxZXkwL2FPcEZ6T2taL1JxeHFUalNweXF6MlN2OXhjWXVUVVYxUDhBUXY4QStDVVB3SFg0R2ZzR2ZEandmYzIvMmU4dmRNWFdMMVNNTWJqVWo5cE83dmtLNkw5QUJYdG54US9haTBiNFlmdGxmQ0w5bCs2TVltK0kxdHJNems0M0o5aWhWN2JIcDVraXlLUFg4Syt2UERtalcrajZiYjZUYUlxUldzYVFvcWpBVlkxQ0tBUFFBVi9FZC93V0svYTI4VWZETC9nczFwSHhKOFBTczdmQ1U2SkhieForVWlNQzh1SStPZ2w4OWtiMk5mNU5jSzVQTGpYaVhHNGpGTDRvMVo2L3pTdW8vYzVKL0kvb2JIMTFsbUNwUWgwY1Y4bHYrUi9mSjRhdERHZ1hPYzEvblEvOEhEUHdWbCtEdi9CVWp4eHFFVVpTeThaUVdQaUczT01LZnRVQ3h6NDlmMzhVbWZldjlGejRaZUx2RC94QjhGYVY4UVBDa3kzR202NVoyOS9hU3FjaDRMbU5aWXlNZXFzSy9tcC80T21mMlA3ajRrZkFId24rMkQ0UHNubnYvQVZ3Mmw2eThTa24rekw1Z1lwWHgvRERjamJuc0plZWxmcWZoempsbFBFTWNIV2RsVVRnL3dERjAvRlcrWjgzbkZEMitEZFNtdHRma2Z3ZjBVVVYvb3dmallVVVVVQUZmMjQvOEd4WGl4SlAyVFBpQjRZVnZuc3ZGS1NrZWkzRm5IZy9pWXpYOFIxZjFRZjhHeVh4UGpzZkYzeFYrRU54S0ZON1o2ZnJFS0U5ZnMwa2tFcEE5aE1tYS9HUEVDaktyd3JpWlIrenl2OEE4bVI5ZGtVbEhNNmFmVzYvQS9yL0FML1ZHenkxZncwZjhIRy93M3VQRFA3Yk9qZkV0RUF0ZkZuaDYyWU1PODlqSTl2SUNmVUo1ZGYyd1gxM0YwcitlUDhBNE9GL2dOTDhTdjJXdEgrTmVqeGI3endGcVg3L0FBTXQ5aHY4UlNINkpNc1JQc1NlMWZ4eDRmWmtzSHhQUjlvOUtpY1B2Mi9GSS9XTTh3cnJaZE54V3NkZnUzL0EvaTBZN2pta29vci9BRXVQNTZQdW4vZ21UOGFkTy9aNS93Q0NnWHdqK01Hc3lDS3gwbnhKWnJkdVRnTGJYTGZacG1KOUJIS3hOZjdPSHdmdDRSWU0yVllCR0lJT2MvU3Y4S2NFZzVCd1JYK29aL3diN2Y4QUJYUFNQMndmMlI3SDRiK09kUlEvRWY0ZTJjT202dkRMSVBPdkxXSlJIYmFndWNGaElnQ1NudElEbjd3cjVUSHdqU3F3eHNsb3RHZWxSazNUZEZkVDgvZitEdWo5aDNXUGlwNFE4TmZ0cWZEMjBOMWZlQlkzMHZYNDRseTUwdWFUekliZzRISzI4ek1IOUZrejBVMS9MZC93UjcvWmoxWDR4ZnRLV3Z4YzFXQmw4TytBMkY1Skt5L0pMZmtIN05DcDZaVS92VzlBbzlSWCtrZCswZjR3MG54anBsN29tdHh4WGRuZXhQRFBCTUE2U1J5QXE2T3JaQlZnU0NDTUVWK0l2aEw0TS9DMzRDK0ZvL2h6OEhkSGcwUFJMZVdhWkxhREpIbVRNV2RtWmlXWWs4QWtuQUFBNEFyK2FPSmVOL3FlV1lqTGNNdmZsb3Bkb3ZmNXBiZXZrZm91QXlaMWEwTVRVZWkxYTgxc1E2aGZnbCs1elg4cy93RHdXNjhmYWY0aytQOEE0WjhEMnJLNzZCbzVlWUE1S3lYa3BiYWYrQUlweDcxL1JwOGUvaS80TCtBZncwMWI0citQYmdRYWRwY1pjZ0VCNXBEeEhER0QxZVJ2bFVmajBCcitNWFZORStQbjdhM3hwMXp4NzRXMEM4MWpVdGN2WHVKUEpRbUNCR09JMGVac1Jvc2FBS0N6RGdWOEQ0WVpiYk1LdWZZaDh0S21tdVo2SnllK3I3TGYxUjdYRVdJdlFXQ3BxOHBhMjhsL3dUeC80Vi9EVHhEOFh2aVBvM3d5OEp3R2UvMXE2anRvd296dERINTNiMFZGeXpIMEZmM1NmRGZ3MW92dzY4R2FQNEI4T3FFc2RFczRiS0FmN0VDQkFUN25HVDdtdnkyL1lRL1lTMHI5bG15ZngvNDRtaTFIeHJmUmVVWGk1aHNZbTVlS0VuN3p0L0hKZ2NjRGpKUDZZMldxL3ZRU3hKcmo4UWVJcU9lNDZuZzhDNzBxZDlla3BQZHJ5V3krWjBaSGwwOEZSbFdycTBwZE95UG0zL2dxcDhXclg0ZGZzSWVLYk5wUWwxNG5hMzBhM1h1L255YjVmeWlqYzEvRjNYN0cvd0RCWUQ5cVMzK0xYeFUwNzRJZUZyaFp0SDhGZVo5cGREbFpkUm00a0hwKzVRQ1AvZUxWK09WZjFQd0hsYzhzNGRwKzJWcFQ5NXIxMi9EWDVuNW5uZUtXSngwdVY2TFFLL3JWL3dDRFJYNFVYUGlEOXNINGpmR0tTRW0yOE4rRjAwOVpDRHQ4L1VydU5ndWVtZkx0blAwcitTcXY5RXYvQUlOWnZnRmUvQm45aHpVUGk5cnNYazNueEsxbVMraERmZU5oWWo3TEFUeDBlUVRNdnNRZTlmb21hVm8wY0krYnJvZUJobzgxVkg5ZzNoRzB0M1ZNR3Z5dy93Q0Rqbnh0cG53dS93Q0NMWHhxMUNXVlk1TlkwK3kwZUhKd1hlL3ZyZUlxQjNKUXNmb0svVEh3aHFzVWNhK24xOWEvbFQvNFBMLzJqdjhBaEdQMkpQaHAremRwc3dXNDhiZUpuMU81ano4eldtajI3WTQ2NE05ekdjK3ExellCd2tsWXF2ekoyWi9tOFVVVVY5VWVjRmZySC93UW8vNVRCZnM4ZjlqbllmemF2eWNyOVkvK0NGSC9BQ21DL1o0LzdIT3cvbTFBbnNmLzBQNWFQK0M2di9LWUg5b2ovc2ROUS84QVFoWDVQVitzUC9CZFgvbE1EKzBSL3dCanBxSC9BS0VLL0o2ZzNXd1YralAvQUFTUDhGdytQZjhBZ3BGOEl0RHVGM0pEcmkzNUJ6ai9BRUNLUzdHY2Y3VVFyODVxL1hmL0FJSVVSckovd1ZBK0hJWVp3TlRJK28wKzRyNC9pR3BLamtPTnF4M1ZPZjhBNlN6MHNHazhYU1Q3cjh6L0FFVnRNdC9rSmIxci9OMS80TFJpNlgvZ3AvOEFGOWJycU5XajIvN24yV0haL3dDTzRyL1Nnc2JZcW0zdVRYK2ZkL3djVC9ESzg4QmY4Rkt0YThSeVFsTGZ4Ym8rbTZyRStNSzVFWDJXVEI3a1BBYzEvR1hoTFNoaDgwcUwrYW0vd2FQMGZpQ281MGt1elA2R1ArRGFqOXVLeCtOWDdNTnoreVg0d3ZDM2lmNGFrdllpUnN0UG90dzVNZTNQWDdOS1dqSTdJWTYvcEorSVBnUHdoOFYvaDNyWHd1K0lOa21vNkg0Z3NwdFB2N2FUN3NzRTZGSFUrK0R3ZXh3UlgrVGoreHArMWo4Ui93QmlqOW96dzMrMFQ4TDVEOXUwT2NmYUxWbUt4WHRuSmhiaTFseC9CS25ISU8xc01PUUsvd0JTYjlsMzlxSDRVZnRmZkFyUlBqNzhHcjViM1J0YmhEYk1qemJXZFJpVzJuVWZjbGliS3NEOVJrRUd1SHhJeUt0aytaZjIxaEZhblVkN3I3TTkzNlgzWHo3SHBaRmlvNHVsOVdxYngvRkgrYTEvd1ZBLzRKMC9FZjhBNEp6L0FMUlY3OE90Y2ltdlBDV3F5U1hQaHJXR0dVdTdQZHhHN0FCUmNRNUNTcHh6aGdOckN2elpQSEZmNjB2N1dQN01Id1MvYkgrRVYvOEFCVDQ5YU1tcmFSZUF0RXd3bHhhVGdZUzR0cGNFeHlwbmdqZ2poZ1ZKRmZ3YWZ0Ly9BUEJCZjlxdjlrblV0UThaL0NHMG0rSkhnTkdhU083MDZNdnFOcEYxQXZMTk10OHZReVJCbFBVN2VsZnVYQnZpRmwrZFVJWUhOSnFHSVdtdWluNXA3SjkxOTNsOHhtdVJWOExKMXNNdWFIbHVqOEphS211YmU0czdoN083amFLV0ppcm80S3NyRGdnZzhnajBOUTEvVFBvZm5nVitydjhBd1JYK09WcjhEdjhBZ29KNFJsMVdYeWJEeFNzM2grZGljS0d2VnhBVC93QnQxakh0bXZ5aXJYOFA2NXF2aGZYYkx4TG9jcGd2ZE9uanViZVJlcVN3c0hSaDlHQU5lSm1XQ2htT1gxc0JVMm5GeCs5Vy9BN01QV2VIcndycjdMVCs0LzFLOVFuMmc4MTRyOFd2QXZobjR2OEF3NzF6NFYrTm9CYzZSNGdzNXJHNmo5WTVrS2tqMFpTZHluc1FEWG0vN01YN1Fta2Z0TmZzNmVFdmpmcEJWZjdlMCtPVzRqVTU4cTZUOTNjeGY4QWxWZ1BiRmVyWHVvcWlzdnJ4WCtSVlNsaU11eGtxVW00enB5dDZOUDhBelA2MWk2ZGVpcHJXTWwrRFA4NGI5bzM0RmVMdjJhdmpYNGgrQ3ZqYU1yZTZGZHZDc244TTBCTzZHWmZWWll5ckQ2NDZpdkVxL3N4LzRLdi9BUEJQTzkvYkEwRFRQaVA4SW9iZVB4M28yTFpoTTZ3cGUyVEVueTNrUEFlRmlXakxkaXkrbGZtdjhHLytDRUhqSzdrajFEOW9MeGZiYVhDUUNiUFJrTnpNZlVOTktFalQ4RmF2OUc4cTQ4eVN2azlMRzVoWFVLbHJTanJmbVc5a3RiUGRIODlZcklNZERHU280ZURjZWo2VzlUK2ZsSTNkeEdnSlpqZ0Fja2s5aFg3ei93REJJLzhBWWgvYlIwYjQ3ZUgvQU5wYnc1cWMzd3kwblNwQTczbDNIdXVMKzFmSG0yeVdUNDh5S1ZlR2FYYW80WmNzQlg3UC9BajlnLzhBWlMvWnNTSzUrSC9ocUs1MVdMNXY3VTFJQzd2Tnc3cTdqYkgvQU5zMVd2cXFYV1h0OHNqSG5pdnkzT3ZFeU5hRXNObEZIUjZjMC8wai9uOXg5Vmd1R0pRYXE0dWVxNkwvQURQdEh4VjhUMzFZdVhmSU9lK2V0ZUE2ek1MdVV1dkFyODIvMm9QK0NqUHdLL1pUc0piUHhIZmYyMzRrS0h5TkZzV0RUNzhmS1oyenRnVFBkdm14MFUxK04vaFgvZ3ZCKzBCcDNpUzZ2UEdYaFBSZFYwdWFVdERhd05MYlN3eGs4SUo4eWJpQi9FeWMxK0UwdUVPS2VJNkx4MkhvMmowNW55ODNwZmYxMFhtZlZWc3p5N0ExRlJxVDE4dGJlcC9TL3dDS3RCMGJXN1NTeDEyMGd2b01odkt1STBsVEk2SGE0SXlPM0ZlVVhlbjJHandDeTBpM2l0TGNEaUtGRmpUci9kVUFmcFg1WjZYL0FNRjB2MmU5WXNsYnhONFIxM1RyZ2o1bGhhM3VVejdNWGpKSDFBcmd2R3YvQUFXbStCSnRKRzhLZUY5YXZaOGZJdHdZSUVKN2JtRHlFRDZBMW5RNEo0dGkvcThzSkszcXJmZmV3UE44cXR6cXF2dWQvd0FqOVROUXZmTGJIZXZ5cy9iZi93Q0NnMmlmQnZSN3o0YS9DUzhTOThXM1NORkxQRVEwV25CaGdzVDBNK1B1ci9DZVQyQi9NdjQ3L3dEQlRENCsvR08wbTBIdytZZkNlbHovQUN1bW5zeHVIVS93dGNOaHNldXdMbXZ6MmsvZXNYbFlzeEpKSk9TU2VwSjlhL3BIaHZ3N2VHcXh4bWVOTnJWUVdxK2I2K2krOCtEekhQNDFJdWxncjY5ZjhpQzR1Ymk4dUh1N3Qya2xsWXU3c1N6TXhPU1NUeVNUeVRVTk9jQU1RS2ZERE5jVEpCYm8wa2pzRlZWQkpaaWNBQURra25vSy9xMnlXeCtWbnVYN012d0E4WS90UmZIYnd6OEN2QTBUUGZlSWIxTGRwRlhjSUlBZDA4Nzlna1VZWnlUNlYvcXUvczErRVBDZndZK0dmaDM0VCtCNFJiNlI0YnNMZlRyUk8vazI4WWpCYkhWbXhsajNKSnIrWHovZ2lyK3dXUDJXZkJjdnh2OEFpdGFyRjQ1OFV3S3NVTGpMYWRZTmh4Q1FmdXpTbkRTK2dBWHFHcitsL3dBRGE1R2hqQ05tdjVQNGg0bHA0M00xaGNMSzlPbnBmdkxxL1JiSDNlQ3drcWRMbXFMVm42UGVFL0VETnRqSGZBci9BRFV2K0RtNzlzdGYycS8rQ2xlcStCL0Q5K0x6dzU4S2JOUERObUkyM3hHOFJqTHFNaWtjYnZ0RGVVMy9BRnlGZjJZLzhGSHYrQ2czaC84QVlEL1k0OFNmR3RwbzM4UlhFTGFaNGN0V1licDlVdUVZUW5ibkpTRG1hVEg4SzQ3aXY4c0hYZFkxVHhCck4zNGcxeWQ3cTl2NTVMaTRta09Ya2xsWXU3c2U1WmlTYS9ZZUdaVHhGQjRtVzJ5UEZ4NmpCcUNNdWlpaXYxSStlQ3Yxai80SVVmOEFLWUw5bmovc2M3RCtiVitUbGZySC93QUVLUDhBbE1GK3p4LzJPZGgvTnFCUFkvL1IvbG8vNExxLzhwZ2YyaVAreDAxRC93QkNGZms5WDZ3LzhGMWYrVXdQN1JIL0FHT21vZjhBb1FyOG5xRGNLL1VmL2dpeDRydC9DSC9CVC80Ulh0MndXTzkxV1hUems0RzY5dFpyZEIrTHV0Zmx4WHRmN05ueEovNFU1KzBONEcrTEpiWXZoclh0TzFKbTlFdHJsSkcvOGRVMTRlYVlaNHpMY1JoRXZqaEpmZW1qcm9UOW5XaFBzMGY2MnVuNkZKSXVkb3g2MS9MSi93QUhUZjdLOS9yM3dPOEJmdFZhSGJHUi9DZDlKb21wdW95VXROUS9lVzd0L3NyT2hYMk1nOWEvcis4SWFmWmE3WndhbllNcjI5ekVrOFREa01zZ0RLUmpqQkJyelA4QWF6L1pNOEYvdGFmczNlTVAyYy9IT0YwL3hicHMxbDV3WExXOHhHNkM0WFBHNkdaVWtIKzdYK2RYQ2VQL0FMSnh0REZ6Mmk3UDBlalAwek1JZTJVcWE2N0grT1FLL1ZQL0FJSmEvd0RCVTM0c2Y4RTJmaWxMZmFha211ZUJOZWtqWFh0Qlo4TElGNEZ6YkVuYkhkUnJ3cDZPUGxmakJYNEcrUEh3VStJUDdPUHhrOFMvQXY0cDJUMkhpRHd0ZnphZmV3c0NQbmliQWRjOVVrWERvM1JsWUVjR3ZKYS8wVnhtRHdXYjRHV0Z4VVZPbk5iZEduczErYWFQeldqVnE0V3NxdE4ya2ovV00vWngvYXQrQm43WVB3dnMvakI4QWRlaDFyU2JwQjVpZ2hibTBsL2lodW9TZDBNcTkxYmc5VkpHRFhyMTNkTkMyOEhuMUZmNVRQN04zN1ZYeCsvWkg4ZngvRXI5bjN4TGRlSHRUQUNUQ0Z0MEZ6R0RueTdpQnN4eW9mUjFPTzJEelg5WEg3SlgvQnkzOE5QR0ZyYStGZjJ5ZkRzdmhyVUFvVjliMFpHdWJHUnY3MHRxU1pvY24rNFpCN0FWL25oeE40VjV4bDFXV0p5SmUycGIyKzNIeXQ5cjVhK1IrKzVaeEpnOFFsU3hudVM3OUgvbDgvdlAyNi9hSy9ZRS9ZeS9hY25sMVA0MmZEelNOV3Y1UVZOL0hGOWt2Znh1Yll4eUgvZ1RHdnlLK0kvL0FBYmlmc1ErSTdtYSs4QzY5NG04TWh6bFlFdVlMeUZQWmZQaTh6SDFrSjk2L1lENFVmdHEvc3FmdEMyUXZmZzU0LzBQV3kyTXd4WGNhWEM1SFJyZVVwTXA5aWxlMjNkMFNtNk1iZ1JrRWNqbXZ5WEM4UmNXNUMvcTBjUlVwMit6Sy84QTZUTC9BQ1B1NVpibE9QWHRKUWpMelgrYVA1YzliLzROcWZobEN4YlIvaXBxU0tEd0p0T2hjNDl5c3EveXJsaC93YnFmQ2pUR0g5ci9BQlAxU2M5eERZUUorUmFScS9wODFTNWNRdVNEelh6ejR2MUtlQlpHT2NEc0srN29lSVBHRlgzWGkzLzRESC9JOHVYRG1UeC81Yy9pL3dETStMLzJRLzJZZkMvN0QvdzN2ZmhWNEo4UzZucm1tM2QyYjBMcVhsWWdsWlFzbmtpSlZ3cjdRU0NUeU0rdGZRbDc0MmpKYkw4LzU5NitlL2lMOFd2REhocEh1UEVPcjJkZ2k1TzY0bmppQXg3dXdyNWo4TGZ0Vi9CMzRpZUtwZkJ2Z1h4VnAycmFuR3JTbTN0cDFkaXFuQktrY05qdUFTUjNyR3BoY3p6U3JVekhFeGxKdldVdVhUMWRsWTdvUENZV0VjTkJwZEVybjMvTjRzRTNCYjh4V1hOcllremh4aysxZlBOdjRua2R2bWJLa1Z0Mit1RjJ3ckVWNGtzUHl1eDZQS3VoNGQrMEovd1VJL1pyL1oybW0wbnhscnEzK3N3QWc2WHBvKzBYS3NQNFpNRUpFZloyQjlxL0JQOEFhVy80SzMvSGo0d3d6ZUh2aGVuL0FBaGVqT3pMdnQzMzM4cUhqRFQ0SGw4ZFJHQWY5bzErei83VHY3RXZ3Ry9haXRYMUx4Tlovd0JsK0lkbTJMV0xKUWsvSFFUTDkyWmY5L25IUmhYNEVmSGovZ21qKzBkOEhMaWU4MEN4L3dDRXQwWk1zdDFwaWxwUW8vNTZXM01xa2Q5b1llOWYxTndYUjRMYWhPdC9IWC9QeTFyL0FOMzdQcGZVL0lNOWVlS1RqU1g3dis3ZS93QStwK2ZkemQzVi9kUGUzMGp6enlzV2VTUWxtWmoxSlk4a24zcXUvd0I0MWJ2YkMvMHE4YXkxT0NTM21qT0dqbFVvNEk3Rld3UlZSeUdZa1YvWWlhdFpINGk3Mzk0YlJSUmoxcGlDaXV1OEkrQWZHL2o3VUYwdndWcE4zcXR3M0FTMWhlVS9qdEJBSHVUaXYwTitEZjhBd1RDK0xQakNWTlErS2wzRjRZc3NnbUVZdUx0MVBYQ3FmTFEvN3pFKzFmUDQ3TmN1eTZEbmpLcWo1WDErN2M5TEQ0UEZZcVhMUWczK1gzbjV3ZUhQRFBpSHhocmR2NGI4SzJVK28zOTI0amh0N2RESkk3SG9BcWdrMS9TMy93QUU2ZjhBZ212by93QUdOUnNmalY4ZVlZZFE4VlFrUzJHbTVEd1dEZFJJNTZTVGp0ajVVUFRKNUh1djdQZjdOM3dkL1o2MDQyL3c3MHBJN3lSQWsxL1BpUzdseDF6SWZ1Zy8zVndQYXZzclROWWRBb0I2Vi9MWEVuR1dKekdqTEI1V25DRDNsOXByOUYrTFAwekJaQ3FMVlRFdTh1M1JmNW4yWjRlOFdMRHRZbmo5UWZldlliajQ1K0Z2aDE0VXZmRy9qVFVZZE0wclNZSHVicTZuWUxIRkZHTXN4UDZBZFNlQnpYNXNlTGZqTjROK0UvaFc2OGNmRUhWSWRLMHV5WGRMUE0rQVBSVkhWbmJvcXFDVDJyK1lMOXYvQVA0S1ArTlAydHI4K0FQQ0RUYVI0RHNwdDBWcVR0bHZuVW5iUGM0N0Rxa1hSZXB5M0kvT09HdUhNZG5XSlhKN3ROZkZMOUYzZjVkVHF6REVVTUZEWFdYUkRQOEFncVYvd1VSOFUvOEFCUUw0OURYN2Q1cmJ3VjRjMzJuaDZ3aytVaUppUE11WlZHZjMwNUFKL3VxRlhzYS9OaVd3dW83T0svbWhkWUptZElwQ0NGZG85dThLZWhLN2huMHlLaTByVE5RMXZWTGJSdEloYTR1N3VWSVlZa0dXZVNSZ3FxQjZra0FWK2huL0FBVUMrRTFqK3p6RjhMZmdFaksrbzZMNForMjZvNmpBYSsxRzZsa201NzdkZ1FFL3dxSy91cW5QQjVkTEQ1VFIwYlRzdktLMWIrYld2ZG41TEwydGZueEV1bHIvQURQem9sVlZJMmpGUlZQUDFGUVY5RWNBVitzZi9CQ2ovbE1GK3p4LzJPZGgvTnEvSnl2MWovNElVZjhBS1lMOW5qL3NjN0QrYlVDZXgvL1MvbG8vNExxLzhwZ2YyaVAreDAxRC93QkNGZms5WDZ3LzhGMWYrVXdQN1JIL0FHT21vZjhBb1FyOG5xRGRiQlIxNG9vb0dmNnRYL0JCZjlxR3gvYXYvd0NDYXZ3KzhWWGQwTG5XdkM5cVBER3JnbkxyY2FXRmlqTDkvd0I1YitWSUNldWEvYUc1aWhXMjNESEg2MS9uRmY4QUJyYiszeGFmczgvdFdhbit5YjQ2dWxnOFBmRllSaXdrbGJha0d0Mm9Qa0QwSDJtSXRGN3VJeFgraGhybmlmN0pwN3ZJMkd4NjEvbTV4YmcvN0J6eXZobXJSbStlSHBMVnI1TzZQMVRBWHhsR0UxdXRHZnlNL3dEQnpML3dTeWY0NGVIVy9iditBdGg1M2l2d3phQ0h4UFl3REwzK21RQTdMdEZBK2FhMVg1WDd0RmorNXovQkVJMlBJRmY2NnZ4WCtJMFVNVTZ5dUNDQ0NEeUNDT2hIZk5md2dmOEFCVzMvQUlKbFd2Z2p4WnFuN1NuN01WZ0c4TzNqdmRhdm9sc3BMV0VqSEx6MjZBYzJ6SGxrSE1aNmZKOTM5ZDhQK002YlVjaHpTVnYrZmNudC9oZi9BTGI5M1kyemZJNm5zdnIyR1YvNWwrditmM244OUJSbEdTS0ZiYm4zcWRqdVFLdk5SZVhKNlYvWTUrU2o0cmlTQjFsZ0pSMU9WWlRnajZFVjdINFgvYVMvYUc4RWhWOEgrTy9FR21LbjNWdHRTdW8xSC9BVmtBL1N2RmFLNXFsR2xWWExWaW12TlhOWTFKeGQ0U3NmVmt2N2RYN1o4dzJ5L0ZUeFN3OTlVdWYvQUl1dk9QRUg3Ulh4L3dERmJ1L2lieHhyMStaT0c4L1VibHdSOURKajlLOGFvcmpoZ2NGVGZOVG94VDhvci9JM2xpTVJKV2xVYitiTHQ3cVdvNmxKNTJvenlYRGVzamxqK1pKcWJSZGExZnc1cXR2cm1nWFV0bmVXcmlTR2VGeWtpTU9oVmh5RFdaUlhwY3NlWGx0b2MzTks5NzZuN21mc3JmOEFCVWJUN2hMZndYKzBqbUNZWVNQVzRVK1J1dysweEtQbFBySWd4NmdkYS9hand0NHEwUHhUbzBIaUh3emV3NmpZM0tob3A3ZVJaSTJCOUdVa1YvRVhYcS93ditOL3hYK0RXcERWUGhycjEzcExnNVpJcENZWDluaWJNYkE5OHJYOC93Q2Q4QTRMSFRlSXkyWHM1UHA5bC81ZkxUeVAxRExlSjYrSGlxV05qenJ2MS80Si9hT2w2NXFyTGZneUFudDM5eFg0QS9Dei9ncng0eDAxRXNQakQ0ZWgxUlFNRzcwNS9zOHZIOTZKOTBiZmdWcjdYOEgvQVBCU3o5bDN4Z0ZXOTFhNDBPWnYrV2QvYnVvSC9iU0x6RS9NMS9QR0w0T3o3QlNibFFjbDNqcitXdjRINnBRenpLOFF2ZHFwZXVuNW42RjYzOEsvaEI4VVltdHZpVDRaMHpXMWJnbTh0bzVYL0J5dTRmZ2E4aTFUL2dsMyt3YjRuVnJwL0NEMkRNU1NMTzl1WWdDZlJUSXdBK2d4V1Y0Vi9haytCR3NLcytsZU10SW1CT09idUpUejJ3ekEvcFh2R25mR3p3TGNRbHJiWE5Qa0dPTnQxRVIvNkZYd1ZTZkUrQjl6Q1Zhc1BKT1MvQTlaMHNweFB2Vll3ZnJZK1lyei9nazUrd3hha3l4YUpxRGJUOTF0Um14K1BTcjJsZnNOZnNnZUFpTG5RL0ExakxJbnpDUzhNbDJSajJuWndQd0ZlNmF2OGRQaDNwOEx5YWo0aDAyRkZ5Q1h1NFZBK3VYcndqeGIrMTcrenBvZnk2dDQxMGxCZ2tySGNMSzJQcEh1TmV0aHNYeGhpdjNWU3RXbDVYa2NkVERaTFJYTW9RWDNIcGY5bGFONGV0ZjdQOFAyY0ZoQU9CRmJ4ckVnSHBoQUJWWHpoRzNKNXI0UDhiZjhGS2YyWXRFZDEwcSt2ZGFjRWpGcGFzcTUvd0IrYnl4K1dhK092aUYvd1ZYMXU3UjdiNFllR1k3WFBTNDFHVXl0K0VjVzFSK0xHdnZjSHdybitMYWxLZzFmckxUODlUd2ErYzViUVg4UlB5V3Y1SDdpTHJGdlpRUGNYTWl4UklDek81Q3FvSFVrbkFBK3ByNGIrTzMvQUFVMStEM3dtZ2swcjRmc1BGbXRJR1hiYnVSYVJ0MC9lVDR3M1A4QURIbjZpdndYK0tuN1IveHArTXN6SHg3cnR4YzJ6SGkwalBsV3lqMEVTWVUvVTVQdlhpS3R0NHhrVis1NWR3SmhxZHA1blBtZlphTDc5MytCK2Q0dmlPcFV2RENSdDV2YytnUGp4KzBqOFhmMmovRUM2NzhUTlVhZElpZnM5bkYrN3RiY0h0SEdDUm4xWTVZOXpYZ2hod0NjMUxrams5Sy9TajloTDloTFdmMmhQRU50NCsrSTBFbGw0THRaQTJEbEpOUVpUL3E0dittZVJoNVB3SFBJL1dzWGlzdXlQQU92V3RDbkJhSmZrbDFiUGhhVkxFNWppT1NGNVNmOVhaOVQvd0RCSS84QVl5dU5hMTZIOXFYNGlXeFd4c0daZEJnbFgvWFRqS3RkWVA4QURGeUkvVnVSOTBaK012OEFncUg4UUlmSC93QzJyNHFhQ1FTeGFOOW4wcEdCeU0yMFlFZ0gwa0xBKythL3FNK0lIanZ3aCt6L0FQQkRXUEhseEZGWTZUNFkwOW5oZ2lVSWc4dGRzTUtLTUFibjJvb0hyWDhRWGlMeERxWGl2eExmK0t0YmtNdDNxVnpMZFR1ZVMwa3psM1A0a212d0hndkdZemlUUHNaeEhpVmFFVjdPQzZKWHUvblpLL216N1RONkZMTHNKU3dGUFZ2VnZ2MC9yME1tZnFLZ3FXVmxZamFjMUZYOVNINXNGZnJIL3dBRUtQOEFsTUYrengvMk9kaC9OcS9KeXYxai93Q0NGSC9LWUw5bmovc2M3RCtiVUNleC85UCtXai9ndXIveW1CL2FJLzdIVFVQL0FFSVYrVDFmckQvd1hWLzVUQS90RWY4QVk2YWgvd0NoQ3Z5ZW9OMXNGRkZGQXpWMFBXOVg4TTYxWitJOUF1WkxPLzArZU81dHJpSmlza1UwVEIwa1Fqa01yQUVIMUZmNlpIL0JNWC9ncDFvWC9CUW45a20wOFdheGRSeGVQdkRjY1ZoNG9zZ2RyQzRWY0pkeHFUL3Fib0F1TWNLKzVlMWY1a1ZmV2Y3Ri93QzJIOFUvMkpQalpaZkdINFpURjFBK3o2bHB6dVZnMUN6Y2p6SUpjZlRjall5akFFZHhYNGZ4NXdtdUtzbzluaDNhdlQxZy9QckZ2dEw4SFpuMXVUNWhITDhVcDFWZUQwZitmeVA5Q3Y0Mi9FTnJlU2N2THdjMStjbmlYNGpHYlVaTnpqQnlNSG5nK3Vjam1zaTIvYW0rSDM3VHZ3dXRQaTU4THJ6N1JwMThuNzJCMi9mMnM0R1pJSmw3T2gvQmhnamdpdmovQUYveFhNTDl0N1l5Zld2NGZ5ZktLOFZLampJT000dXpUM1RQNmc5dFQ5bkdyU2QwOW4zUGczOXMvd0Q0SjBlSFBIdHpkZkUzOW5TS0hUZFdrTFMzV2o1RWR2Y0hxV3QrMFVoUFZQdUU5TnZmOEo5YzBQVy9ET3JYSGgveEhhVFdOOWFzVW1nblF4eUl3NmdxY0VWL1dIcHZpYWN2dDNaQjk2ODIrTlg3T0h3ay9hUjByeVBIVm41ZXBScHR0OVN0c0pkUmVnM1l3NmorNjRJOU1kYS9xL0pPS3ErWHhXRXpPODRMYVhWZXZkZmo2bjVWbW5EOUxHU2VJd1h1eTdkSC9sK1IvTEhSWDIzKzBSK3doOFovZ1EwMnUyMXUzaUh3OHB5dW9XU0ZtalgvQUtid2pMeDQ3bmxmOXF2aVhIZXY2UHdtTXd1T3BlM3dkUlNqM1g5YUg0cGlNTlh3dFIwc1JGcCtZbEZGRmVrY1FVVVVVQUZGRkZBQlJSUlFBSG1rd0tXaWdQTUR6UU1lbEZGTzQ5OXdvb3E1WWFkcUdxM2FXR2x3U1hNOG5DeHhJWGMvUlZCSnFXMGxkaHEzWkZPck5uWjNlbzNTV1ZoRTg4MHAycEhHcFptSjdBRGttdnFud1greUQ4UzlaV1BVZkdNWTBPeWJuRTNOd1I3UkE1WFArM2o2Vjl3L0M3NFdlQlBoaHRmdzlhaDd6N3JYYzJIbVAwT1BsSHN1Sy9POHk0bXkvQXhjYVQ1NWRrOVBtejZuQ1pSaWNTMDVybFhuL2tjSit5Myt3dEZxbDdiZUwvamtoOGxDc2tPa3FlWHh6L3BMRG9QK21hOCtwSFN2Mys4QUpwOWphd2FkcGlKQmJXNnJIRkZHQXFJaWpBVlZIQUE5Qlh3bDRLMUNhU1FCdWhQYjFxRDlwLzhBYTgwdjltWDRmdGJhREpIY2VMdFRqWmRQZ0p5SVFlRGN5ais2aCs2RDk1dllHdjVRemF0bTNGT09oaG82dHZSZEkrZitiUDJIRFVjSGxHR2RWNlczZlZuemwvd1Y1L2FzaTFtNHRQMldmQmR5R3Q5UGtTODF5Uk9qWEFHWWJiUGZ5d2Q3ais4UU9xbXZ3cXJTMWpWOVQxL1ZiblhOYW5lNnZMeVZwcDVwV0xQSkk1TE16RThra25Kck5yK3hzaXlpaGtlV1U4dXcvd0JuZDk1UGQvUDh0RDhNeDJMcVk3RXl4TSt2NExvRkZGRmZYSGpoWDZ4LzhFS1ArVXdYN1BIL0FHT2RoL05xL0p5djFqLzRJVWY4cGd2MmVQOEFzYzdEK2JVQ2V4Ly8xUDVhUCtDNnYvS1lIOW9qL3NkTlEvOEFRaFg1UFYrc1AvQmRYL2xNRCswUi93QmpwcUgvQUtFSy9KNmczUVVVVVVEQ2lpaWdENkovWnovYVUrSWY3T0hpMDYvNFJtTTFqYzdVdjlQa0o4bTZqSFkvM1hHVHNjY2ozR1JYN2tlQVBqWjRDK092aDVQRnZnZTQrY0JmdFZuSVI1OXM1NnE2OXhuT0hIQi9TdjVzbzVObWVNNXJyZkJmanZ4WjRBOFF3K0p2Qmw3SnA5N0QwZU04TU82dUR3eW51cEJGZm4yYzhQNGJNLzM5UDNhbmZ2NVAvUGMreXl6T0syQi9kVDFoMjdlaC9UTFkzdTFnTThpdlNkSDFVREJCK29yOHNmZ2YrMjM0UzhiK1I0ZitJL2w2THF4d29uemkxbWIxeWY4QVZzZlJ1UGZ0WDZCYVJxaXE2dXJobFlBZ2c1QkI5Q00xL01PWjVkaXNCTjBzVEN6NzlINk0vY2NGamFHTGh6NGVWLzA5VWZWR2s2bDVtRWZCVWpIMUh2NjE4amZIYi9nbkw4QmZqd1p0YzhQUi93RENKYS9KbGpjMktEN05LM3JMYjhMejNaQ3ArdGUwNkhyUUlBeWNWN0RvdXI0SzRhdnp5R094K1YxdnJHWDFYRitYWDFXeitaOUhVdzJGeDFQMkdKZ3BMei9Uc2Z5NC90RC9BTEQzeCsvWnZlVFV2RmVsblVORERZVFZiRE0xdGp0NW1BR2lKOUpBUFltdmtHdjdwOU0xQ0c1Z2UwblZaSXBWS3VqZ01qS2VDQ3A0SVBvUlg1MS90TWY4RXEvZ244YVV1ZkZId25NZmd6eEZMbDlrSzUwK1p6ejg4SS8xUkovaWo0OVZOZnVXUytKdUhsS09GejZISS81MXF2bXQxOHIvQUNQeW5NZUQ2aVRyWlhMbVg4cjMrVDYvZ2Z5MlVWN3Q4ZVAyYmZqQit6ZDRtLzRSbjRyNlRKWW1RdDludWsvZVd0eXFuNzBNdytWaDN3Y01PNEZlRTEvVTFDdlJ4TktOZkR6VW92WnAzVFB4YXJTcVVadWxXaTAxMFlVVVVWMUdBVVVVVUFGRkZlOWZCMzluSDRuZkdxNEUzaG16OGpUbGJiSmYzSHlRTGpxRlBWMjlsQjk4VngxOFJSd3RKMXNSSlJpdXJPaWxTcTE1cW5SamR2c2VEWUpyMy80VS9zeGZHYjR4RkovQ2VrU0paTWNmYkxyOXpiajNETnkyUDlrR3YxVitEdjdHWHdxK0dma2FuclVJMS9WRXd4bXVsSGxJNC81NXhjcVBZdHVOZmRHbHhCWVZTSUJFWGhWQXdBUFlEcFg0aG1YRzFLbmVubHNPWi96UGI1TGY3N0g2amd1R0p5U25qWlc4bC9tZm5YOEx2K0NadmdqU0dqMUQ0cmF2TnJFb0dUYTJlWUlNK2hjNWtZRDIyMTl1Nkw4Ti9oZjhKdEliVHZBZWpXbWtnamw0b3g1amY3MHJaZHZ4YXZYWXZsQlpqd0s4bThhNnZ2M0pIL0Q2MStMWXJPTXp6S1grMVZXMTIyWDNJL1JxT1hZSEJ4L2NVMWZ2dS92UEFQSEYrSkpTaUhyMHJpdE1nRXR3aEl5U2FrOFZhcGEyd2x2dFRtU0NHSWJta2RncUtCM0pQU3ZoL3dDS1A3V1NhY2t1aGZDdzc1U05yYWd5OEw2K1NwNm4vYUkrZzcxNk9BeXJHNWxVVkxDeDA2dDdMK3Z2UEl4ZUx3K0VYUFdldlJkV2ZZbnhlL2FaOE5mQVhTMnNyUlUxRHhCS21ZTFRkeEhucEpNUjBVZFF2VnZwelg0MWVOUEduaVg0ZytKYnZ4YjR1dTN2Yis4ZmZKSS82QURvRkE0QUhBRllGOWYzdXFYY3VvYWxNOXhjVE1Ya2trWXN6TWVwSlBKcXJYOVBaUmtlRnllbS9aSzgzdkx2NmRrZmpPT3pHcmo1Ky9wRmJMK3VvVVVVVjlxZlBCUlJSUUlLL1dQL0FJSVVmOHBndjJlUCt4enNQNXRYNU9WK3NmOEF3UW8vNVRCZnM4ZjlqbllmemFnVDJQL1YvbG8vNExxLzhwZ2YyaVAreDAxRC93QkNGZms5WDZ3LzhGMWYrVXdQN1JIL0FHT21vZjhBb1FyOG5xRGRiQlJSUlFNS0tLS0FDbnhrQndUVEtLQUhzNFlZd0JYMFg4SHYyby9pajhIWkk3UFRibiswTkxVak5sZEV1Z0gvQUV6YjcwZi9BQUhqMnI1eG9yaXhHR29ZcW02V0pncEo5R2RWR3RWb1RWU2pLelAzcytDLzdiWHdoK0lKaXNOVnVqNGYxRTRIazNyQVJzZlJKdUZQUFpzR3YwTTBQWElwbzBtaWNPckFFRlNDQ1BVRVpCQnIrUWV2YnZoaiswWDhaZmhITkYvd2hXdlhFRnRFYy9aWlQ1dHVSL2Q4dDhxQWY5bkJyOEZ6YmdLamlFNTViVTVYMmVxK1QzWDRuNmZnT0tLbEswTVhDNjdyZjdqK3V6UTlaR1FRZUQrbGVwV2VyNWpDNTRGZnp5ZkN2L2dxcExZTkhaL0Zqdzd2QndHdXROZkgxSmhrUDhuL0FBcjlMdmd2KzJsOEJ2alBlUjZONE8xeFUxRi91MmQ0cHQ1bVBvZ2ZDdWZaV0pyK1dNNTRRenpMK2FyWG9OeFhWYXI4TnZtZnN1Qnp6THNWN3RPcXI5bm96N0wrSVhnM3dMOFYvQ3R6NEsrSW1tUWF2cGQwcER3VGdNQWY3eW5xampxR1VnanRYODNIN2FYL0FBVG44Uy9BZGJuNGpmQ3RwZGE4SWc3cFV4dXVyQUgvQUo2Z2ZmaUI0RWdISEc0ZDYvb3cvdEZzWnlhY0x5QzZqZTF1UUpJNVZLT2pnRldVakJCQjRJSTZnMXg4TjhTWmx3NWlPYkR5NXFiZnZRZXo5T3o4L3ZPak5zb3dtYlVyVkZhUzJsMVgrYThqK0lxaXYxci9BT0NobjdDOFh3cWttK09Qd2d0VC93QUl6Y3kvOFRDeWpVa2FmTEllSFhyKzRkdVA5aGpqb1JYNUtWL292bFdhNFRPY0ZESDRLVjR2NzArcWZtaitVTWRncStBeE1zTmlGWnI4VjNRVStPT1NhUllvbExNNUNxQU1razlBQlRRTThDdjNSLzRKNS9zUUxwdmgrMC9hSitLOW9HdUx0UE4wU3ltVUVSeG43dDI2bitKditXUVBRZk4xSXh6WjFuT0V5VEJQR1lwK1NYVnZvbCt2WkY0REExc3d4S3c5SDV2c2p4SDltTC9nbjVQcUZwYmZFSDQ2d3RGRElCSmI2UWNxN0RxR3VTTUZRZW9qSE9PcEhTdjFJVFJkTzBpeGkwclNiZU8ydHJkZHNVVVNoRVJSMlZSd0JYdEdxMm0xanVIV3VBMUMzQ2ZNZXdKUDByK0w4d3ozR1p6WDlyaVphZElyWmZMOWR6K2s4RmwyRnkrbDdLZ3RlcmU3T0dhSGErYTZ2U1Z6SG4vUFN2anY0ai90amZBZjRlMzB1bXphb2RUdTRTUThOZ2htd3cvaE1tUkdEL3dJNHI0MzhkZjhGSy9GOXpFOWg4TWREZzB4RGtMYzNqZWZMOVJHTnFLZnJ1cjZmQjhPWnpqa3BRcFdUNnkwL3dDRCtCNW1Kem5MOE0zejFMdnN0VDloZkZYaURUUERXa1MzK3IzRWRyQkd1WGxsWVJvbzkySnhYNWZmR2Y4QWJXOEE2Sk5McFhndmRybDB1UUpFK1cyRGU3OVgvd0NBakh2WDVqZVB2aTc4Uy9pamVHODhlNjFkYWtkMjRSeXVmS1UvN01Zd2kvZ0JYQkprSURYN1RsdkJlR29XbmpwODc3TFJmNXY4RDgyeHZFdFd0ZUdGanlydTlXZWgvRUw0citOdmlSZEdUeExlRm9RY3BieC9MQ3ZwaFIxUHVjbXZNNmMvTEUwMnYyU2xScFVJS2xSaWtsMFIrWlZLazYwM1VxU3V3b29vcm9Nd29vb29BS0tLS0FDdjFqLzRJVWY4cGd2MmVQOEFzYzdEK2JWK1RsZnJIL3dRby81VEJmczhmOWpuWWZ6YWdUMlAvOWIrV2ovZ3VyL3ltQi9hSS83SFRVUC9BRUlWK1QxZnJEL3dYVi81VEEvdEVmOEFZNmFoL3dDaEN2eWVvTndvb29vR0ZGRkZBQlJSUlFBVVVVVUFGRkZGQUJWaTF1cm14dW83MnlrYUdhRmc2T2hLc3JLY2dxUnlDRDBJcXZSUnZveDN0cWorbXY4QVlrK1Blc2ZHcjRGMmVyK0paRE5xMmx6UHA5NUt4NWxhTUt5U0gzWkdHZmNFOTYreG9kVlVFRUU1cjhCdjJIUDJwZmhSOERmQW1xK0YvaUJjWEZ0Y1htb2ZhWTJpaGFWTm5sSW5KWGtISVBhdjAwOEhmdGVmczllTVowdGRMOFZXY2NybkNwZE1iY2srbjcwS1Axci9BRCs0bDRjeHVIemZFVk1KaHBleWJ1bW90clZYNmRMbjlRNVJtMkdxWUdsR3ZWWFBhenU5VDlIZEEwWFEvR1doM25obnhOYXgzMm5hakMxdmRXOG95a3NVZ0tzakQwSU5meVdmdHIvc3hhdCt5aDhlTlMrRzAyK1hTNWdMM1NibHYrVzFuS1RzeWY3MFpCamYzR2U5ZjF2L0FBanVyYlZZb2JxeGtTZUtUQkR4c0dVajJZY0d2bG4vQUlMTS9zM0w4VGYyVEl2akpwRnFIMVh3SGNMTzhnQTNuVDdraU9kYzlTRWZ5NU1kc0UrdGVOd1B4RlBKZUpZNVppSGFuV2ZLMCtrdnN2NzlINm1YRW1BampjdWVKaDhVTlY2ZGY4eitmLzhBNEo0ZnNzbjlxZjhBYUZzL0R1c29XOFBhSWcxTFZtQTRhS05nRWd6NnpQaGY5M2NlMWYxeitJdkRkdEJhSkJhUkNPTkZDS3FqQ3FGR0FBQjBBSEFGZkZuL0FBUmcvWjgvNFZ2K3lXbnhLMUczQ2FsNDZ1M3Z0eEh6ZllvTXcyNHo2RWlSd1A4QWF6WDZuZUs5R2hnMHlTOHV5cVJ4akxPNUNxQjdrOEN2RThRT0phbVpjVFN3ZEovdTZMNUV1OHZ0UDc5UFJIbDVEZzQ0WEFxcTE3MDlYNmREODgvRW1sbUtRZ0RIcFg1RmY4RkpQakZydmdEd2Jwdnc4OE56RzNuOFJlYTF6SWhJY1cwV0ZLS1IwOHhtdzNzQ085ZnByOFpmMnIvMlhQaDVleldQaUx4cHBodVk4aG9iV1VYVWdQb1ZnRDRQc2EvbjcvYisvYUIrR0h4ODhYYUJxSHd2dVpycTMweTFtaG1lYUZvUVdlUU11ME55Ump2Z1YrbzhENVZqSythVWNUaThQSlUwbTd0Tks5dE4vTVdlNWhSaGdKMHFOUmN6MHNucjVuNS9VVVVWL2NoL1BEQ2lpaWdRVVVVVUFGRkZGQUJSUlJRQVVVVVVBRmZySC93UW8vNVRCZnM4ZjlqbllmemF2eWNyOVkvK0NGSC9BQ21DL1o0LzdIT3cvbTFBbnNmLzEvNWFQK0M2di9LWUg5b2ovc2ROUS84QVFoWDVQVitzUC9CZFgvbE1EKzBSL3dCanBxSC9BS0VLL0o2ZzNXd1VVVVVEQ2lpaWdBb29vb0FLS0tLQUNpaWlnQW9vb29BS0tLS0FQZnZnYiswNzhidjJkZkVVWGlMNFY2N1BaZVd3TDJqbnpiU1VBL2RrZ2JLRUgyQUk3RVYvYWIrenQ4U05PLzRLRy84QUJQYlZkZWF4V3p1dkVtajZucE43YURMUngzcVJQR2RoNjdDeFYxenlBUUR5TTEvQnAwNXIvUU4vNEk2ZkJWL2hWL3dUNjhCdzNzUlM3MTJDYldwdDNCLzA2VnBJK08zN255Ni9pZnhvaGwyWDVSaHM1aEJSeENxeDVaTFJ0Sk51L2UxbDZmZWZySEM5WEVWSzlUQ3lrM1Q1WGRIai93QzBOOFk3VC9nbkIrd0o0ZDF5MzB0TlQxSFJkTTB6UkxPMGNsSWpldkNGTFNFY2hFS3U3QWNuR09NNXIrUUw5b1A5dEg5cGI5cC9VM3YvQUl0ZUticTZ0TWt4YWRic2JleGlCN0pieGtLY2YzbTNON212N012K0N6ZndjbCtLSC9CUDd4cTluRjVsMTRjTnZyY1FBNUMya284NC9oQzduNkN2NEk0czhqMnIwUENQRDVYbUdWVjg2blNVc1E2a3VhVDFhdlpxM2JmcHVjZkVOU3ZTcnd3MFpOUVVWWkVQV2dESEZGRmYyUWZtZm1GRkZGQXdvb29vRUZGRkZBQlJSUlFBVVVVVUFGRkZGQUJYNngvOEVLUCtVd1g3UEgvWTUySDgycjhuSy9XUC9naFIvd0FwZ3YyZVAreHpzUDV0UUo3SC85RCtXai9ndXIveW1CL2FJLzdIVFVQL0FFSVYrVDFmckQvd1hWLzVUQS90RWY4QVk2YWgvd0NoQ3Z5ZW9OMXNGRkZGQXdvb29vQUtLS0tBQ2lpaWdBb29vb0FLS0tLQUNpaWlnRHAvQlBoUFZ2SHZqTFNQQTJneG1hKzFtOWdzYmRGNnRMY1NMRWdIMVpoWCttdDhROVYwTDlrUDlsSFZ2RkNSbzFsOFBQREx2RWpEQ09kUHRkc2FuMmQwVWZqWDhKUC9BQVJpK0RzL3hxLzRLUS9EYlJEQVpyWFJyMlRYTHJqSVdQVG9tblV0N0dVSXYxSXIrdGIvQUlPQS9pbmNmQ2ovQUlKdzYvb21uT0k3cnhwcWRqb21laDhsbk56UGo2ckJ0UHNUWCtkUGk3TCszZU44ZzRPaTlKUzVwTHlsSkovZEdNbjh6OWQ0ZmYxVExzVm1IVkt5K1N2K2JQc1BRRzBMOXJmOWxDMDFwNGtXeitJL2haWE1ZT1VUKzByVDVsQjlFZHlQd3IvTTkxM1F0UjhMK0l0UThNYXhFME4zcHM4dHJQRzR3eVNRdVVkU1BVTUNEWCtnRi93UVcrSnNueFovNEp2ZUZ0UHZ6dnUvQjkvZmFFeHprbU9LVDdSRG42UnpoUjdDdjVDZitDdWZ3Z2wrQ2Y4QXdVVytLSGhieWpEYjMrcG5XTGJqQWFMVWtXNnl2cU4wakErNE5mVCtGYi9zYmluTytGcGJSbGVQcEdUWDR4bEYvSXl6NVBFNEREWmd1cTErYS80RFB6Vm9vb3IrN3o4bkNpaWlnQW9vb29BS0tLS0FDaWlpZ0Fvb29vQUtLS0tBQ3Yxai93Q0NGSC9LWUw5bmovc2M3RCtiVitUbGZySC9BTUVLUCtVd1g3UEgvWTUySDgyb0U5ai8wZjVhUCtDNnYvS1lIOW9qL3NkTlEvOEFRaFg1UFYvczEvR3YvZ2diL3dBRWx2MmlmaXo0ZytPWHhrK0VOcHJYaW54VGVTYWhxbDgrbzZuRzA5eEw5OXlrVjJrYTV4MFZRUGF2TC84QWlHbS80SWwvOUVOc3YvQnBxLzhBOG0wR25Nai9BQjVLSy8yRy93RGlHbS80SWwvOUVOc3YvQnBxL3dEOG0wZjhRMC8vQUFSTC93Q2lIV1gvQUlOTlgvOEFrMmdmTWovSGtvci9BR0cvK0lhZi9naVdldndPc3Y4QXdhYXYvd0RKdEgvRU5OL3dSTC82SWJaZitEVFYvd0Q1Tm9EbVIvanlVVi9zTi84QUVOTi93UkwvQU9pRzJYL2cwMWYvQU9UYVArSWFiL2dpWC8wUTJ5LzhHbXIvQVB5YlNEbVIvanlVVi9zTmovZzJuLzRJbC84QVJEYkwvd0FHbXIvL0FDYlg4dTMvQUFXdS93Q0RUM3hOOEtZOVQvYVgvd0NDWDFqYzY3NGJqQm4xTHdLenZjYWhacU1sNU5Na2NsN3FFZFRidVRNdjhCa0h5cXgzUi9EYlJWcTlzcjNUTDJiVGRSaGUzdUxkMmpsaWtVbzZPaHd5c3B3UXdJd1FlUWFxMEZCUlJSUUFVVVVVQWYxQWY4R3RuaC93aHFIN1ZIeEQxelViaU1hNVplR0Zqc0xkdnZ2RE5kUi9hWkUvM05rWU9PY05YM0QvQU1IVW10emFaOEN2aEw0U2piYW1vNjdxRjI0eHdUYTIwYURKL3dDMjVyK1pUL2dtUisxTEwreHorMjU0RStOOTFjdGI2UGIzNldPczdlamFaZS91Ym5jT2NoRmJ6QVBWQWV0ZjF0ZjhIT2Y3Ti94SCtNLzdMM3cvK0xQd3IwcTYxKzI4SDZ0Y3ZmSllSTmNPbG5xVUVleTUyeGhtTVllRlF6WXdBd0o0ci9QL0FJaHltV0I4YjhxejNIVC9BSFZhTFViN0tVWVNqeS9lNHYxa2ZxV0RxKzI0ZHI0ZW12ZWkvd0FHMDcvbjl4NDkvd0FHczJ0VDZuK3pmOFVmQzBoeW1uK0k3UzVRZWh1clRhMlArL05mblgvd2MvOEFoN3dicG43WlBndldkSG5qT3MzM2hXTmRSdDErOUdrTjFNTFoyLzMxTEFleTErd1gvQnROK3puOFF2Z1greUY0MitLbnhkMHk1OFBXL2kvV0k3dTBGL0cwRGZZTEMzS201S3lBRVJzenZoaU9RdVJ4ZzEvSDcvd1VaL2FndVAyeFAyMFBIdng1U1o1ZE8xTFVYdDlLVnlmazA2MS9jV3FnSDd1WTBEa2YzbVBmTmZmY1A1WjlZOFRzenpuRFM5eUtzMnRtM0ZLMzNwdjFSZU5yS2x3N1F3MVQ0cFBic2wxL0ZmZWZFbEZGRmYyRWZsUVVVVVVBRkZGVzdDd3Y5VnY0TkwwdUNTNXVibVJZb1lZbEx5U1NPUXFvaXFDV1ppUUFBTWswQVZLSy91aC80SXAvOEduV3YvRXVEVHYybGY4QWdxTFkzR2phQktvbjAzd0lrandYMTBwNVdYVkpJeXIyMFo2aTNSaEtmNDJqKzYzOVBYL0VOTi93UkwvNkliWmYrRFRWL3dENU5vSnVrZjQ4bEZmN0RmOEF4RFRmOEVTLytpRzJYL2cwMWY4QStUYVgvaUduL3dDQ0pnNmZBNnkvOEdtci93RHliUUxtUi9qeDBWL3NOLzhBRU5OL3dSTC9BT2lHMlgvZzAxZi9BT1RhUCtJYWIvZ2lYLzBRMnkvOEdtci9BUHliUUhNai9Ia29yL1liL3dDSWFiL2dpWC8wUTJ5LzhHbXIvd0R5YlIveERUZjhFUy8raUcyWC9nMDFmLzVOb0RtUi9qeVYrc2YvQUFRby93Q1V3WDdQSC9ZNTJIODJyL1M0L3dDSWFiL2dpWC8wUTJ5LzhHbXIvd0R5YlhxUHdVLzRJRy84RWx2MmRmaTE0ZjhBam44Ry9oRGE2TDRwOExYaWFocGQ4bW82bkkwRnhGOXh3a3QyOGJZejBaU1BhZ09aSC8vUy92NG9vb29BS0tLS0FDaWlpZ0Fvb29vQUtLS0tBUDVrL3dEZ3ROL3diYWZzN2Y4QUJTYTAxTDQ1ZkFqN0o4UFBqTnNNaHY0bzltbTYwNDUyYWxER01pVnVndTR4djZieElBQVA4d3I5cXY4QVpJL2FHL1ltK011cGZBVDlwcnd4ZCtGdkV1bU44MEZ5djd1ZUlraExpMmxHWTU0Sk1aU1NNbFQ2NUJGZjdzTmZBSC9CUTMvZ21kK3liL3dVMytEY3Z3aC9hZDBCYng0VmR0SzFtMXhGcWVsenNQOEFXMnR4Z2tjNDN4dUdqY2NNcDRvTFRQOEFFT29yOXNmK0N1bi9BQVF5L2F4LzRKUGVONU5SOFdXeitMUGhsZjNCVFNmRjFoQzMyY2hqOGtGOGczZlpMbkg4TEVvNXo1Yk55QitKMUJxRkZGRkFFcURLTVBXdjlSdi9BSUlEZnRGSDl0bi9BSUp3K0ZOWDFpY1hQaVR3U3plRmRZeVN6czlrcS9aWlhIWE0xcTBaSlBWZzFmNWMwSXlEWDlZdi9CbzcrMmJiL0EzOXZQVnYyV1BHRi81R2hmRjdUakRaeHlIOTJOYjA0Tk5hNDdCcFlEUEdQN3piUjF4WDVoeFZ3OWcrSWNER25pbzNkTjh5ZmJvL3ZYNUk5M0w4YlZ3VmJucHZmUm45SWY4QXdjSi90RFRmc1cvOEUzdkUxM3BOd0xieEo0L2tYd3JwUE8xd0xwV041S2cvNloycXVBUjBabDlxL3dBdkFEMHIrcm4vQUlPNGYyMHJUNCtmdC82ZCt6SDROdlBQOFA4QXdjMDM3RmNMRzJZenJWL3RudkR4d1RGR0lJaWV6S3c5YS9sSEJ4WHA4TzVKaE1qd0hzTU12aWQzK2dzZmphbU5yS2RSN2FJU2lpaXZ2RHd3b29yOXZ2OEFna04vd1FvL2F2OEErQ3NIak9MV3ZEa0QrRVBoZlkzQWoxWHhiZnd0NUpDbjk1QnA4WjIvYTduSEdGSVJEanpHSEFJQithZjdLSDdJbjdSSDdidnhtMDM0Qi9zeWVHTHZ4UjRrMU5oaUczWEVWdkVDQTl4Y3pIQ1FRUjV5OGprQWRPU1FLLzFBZitDTGYvQnQ3K3puL3dBRTBySFQvalo4YWhhL0VQNHpGQkovYVUwVzdUOUhjL3dhWkRJTStZdlEzVGp6RHpzRVlKQi9XYi9nbnovd1RXL1pPLzRKbS9CdUw0UC9BTE1IaDVMSHpWUnRVMWU1Mnk2bnFrNmovWFhkeGdGdSsyTlFzYURoVkZmZTlCazNjS0tLS0NBb29vb0FLS0tLQUNpaWlnQW9vb29BLzlQKy9paWlpZ0Fvb29vQUtLS0tBQ2lpaWdBb29vb0FLS0tLQU9QK0lIdys4RGZGZndWcW53MytKZWtXbXZhQnJWdTlwZjZmZlJMUGIzRU1ndzBja2JncXdQdVBmclgrZHgvd1cxLzROU3ZHUHdYL0FMYS9hai80Sm8ybHg0aThJcDVsNXFYZ25MVGFqcHFENW5mVFdPWHU3ZGVUNUp6TWc0WHpSMC8wZDZLQnAyUDhCYTZ0Ym14dVpMSzlqYUdhRmlra2JncXlNcHdWWUhrRUhnZzFCWCtyVC93V3EvNE5wZjJmL3dEZ292YmFuOGV2MmIxcy9oNThaV1ZwNWJoSTltbDY1SUJ3dW9SUmo5M00yTUM2alhkL3owV1Rnai9NWS9hZS9aVy9hQS9ZMStNR3AvQWY5cGJ3eGVlRlBFK2xOaVcxdTB3c2taKzVOQklNeHpRdU9VbGpabGJzZXRCc25jK2Zza2RLOUsrRFB4WjhaZkFmNHVlR2ZqWjhQYmo3TnJ2aExWTFhWckNVNXd0eFp5ck5IdUFJSlVzdUdHZVJrVjVwUlNhVFZtTTlJK01IeFc4WS9ITDRxK0pmakw4UVovdFd1ZUs5VHV0V3Y1UmtCcmk4bGFhUWdIT0YzTVFvendPSzgzb29vdGJSQUZXTE96dTlRdTRyQ3dpZWVlZDFqampqVXM3dXh3cXFveVNTZUFCeVRYMEYreTEreWQrMEwrMmw4WWROK0EvN00zaGU4OFYrSnRUYjVMZTFUNUlZeDkrZTRsYkVjRUtEbDVKR0NqMXpnVi9wM2Y4QUJGZi9BSU5yZjJlditDY0ZycHZ4Mi9hREZuOFEvak1GV2FPOGtqMzZib2NoWGxOT2lrSHp6TGtnM1VnMy93RFBOWXhuTEUzWS9CRC9BSUlsZjhHbzNpejR0LzJMKzFIL0FNRk5MT2ZRZkM3K1hlYWI0R3kwVi9xQ1kzSStxTUNHdFlHNFAyZFNKbkhEbU1jTi9vZCtCUEFmZ3I0WCtEZE0rSG53NTBxMTBQUXRHdDB0YkhUN0dKWUxlM2hqR0ZqampRQlZVRHNCWFdVVUdMZHdvb29vRUZGRkZBQlJSUlFBVVVVVUFGRkZGQUJSUlJRQi85VCsvaWlpaWdBb29vb0FLS0tLQUNpaWlnQW9vb29BS0tLS0FDaWlpZ0FyODgvK0NpMy9BQVRCL1pLLzRLZmZCNlQ0VWZ0TWFFczl6YnF4MG5YYk1MRnFtbHpOL3dBdExhNEtrN1NmdnhPR2pjZmVYT0NQME1vb0EveHNQK0N0Zi9CRDM5cmIvZ2s3NDRlNThlV2g4VWZEaS9uOHZTZkYrbnhOOWtrM1oyUVhhY20xdWNEbEhPMXVzYk1NNC9GNnY5N240a2ZEWDRmL0FCaDhDNnA4TVBpcG8xbjRoOE82M2J2YTMrblg4S3oyMXhDNHd5U1J1Q3BIY2R3ZVJ5QlgrYy8vQU1GdGYrRFZIeDMrejRtcmZ0T2Y4RTI3Uzg4VmVDSXcxMXFYaERMWEdxYVdneXp5V0pPWHZMWlJ6NVp6TWcvNTZESlVOVSs1L0ZOWDdULzhFa2YrQ0hIN1d2OEF3Vmg4YngzdmdlMVBoYjRiV00vbDZ0NHYxQ0p2c3FiQ044Rm1uQnVybkI0UkNGWHJJNjhaL2NML0FJSWxmOEdwdmpYNDhSNlIrMDkvd1Vyczd2d3o0TmxDM1dtZURRelcrcDZtaHd5U2Fnd3c5cGJNT2ZLR0ozSFh5eGpkL29xZkR2NGMrQXZoSDRJMHo0YS9DL1JyUHcvNGYwV0JMV3cwNndoU0MydDRVR0ZTT05BRlVEMkhKNVBOQU45ajR0LzRKMi84RXlmMlR2OEFnbUo4R292aEYrek5vUzIwczZxMnE2M2RoWmRVMVNjZFpicTRDZ2tBL2NpVUxHZzRWUnlUK2d0RkZCa0ZGRkZBQlJSUlFBVVVVVUFGRkZGQUJSUlJRQVVVVVVBRkZGRkFILy9aJy8+PC9zdmc+" alt=""><span class="bt"><i class="inv">INVENTARIS</i><b>AL-FATIH</b><small>PONCOKUSUMO</small></span></button>
    <button class="who" id="who"></button>
    <button class="ib hidden" id="btnNotif" aria-label="Notifikasi"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><path d="M6 16V11a6 6 0 0 1 12 0v5l1.5 2h-15z"/><path d="M10 20.5a2.2 2.2 0 0 0 4 0"/></svg><i class="nb" id="notifBadge" style="display:none"></i></button>
    <button class="ib hidden" id="btnRefresh" aria-label="Muat ulang data"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round"><path d="M21 12a9 9 0 1 1-2.64-6.36M21 4v5h-5"/></svg></button>
  </header>
  <main id="view"></main>
  <nav class="bot hidden" id="nav">
    <span class="ind" id="navInd"></span>
    <button data-v="list"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><path d="M8 6h13M8 12h13M8 18h13M3.5 6h.01M3.5 12h.01M3.5 18h.01"/></svg>Daftar</button>
    <button data-v="pinjam"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M3 8l9-5 9 5v8l-9 5-9-5z"/><path d="M3 8l9 5 9-5M12 13v8"/></svg><i class="nb" id="navPinjam" style="display:none"></i>Pinjam</button>
    <button data-v="scan"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><path d="M3 8V5a2 2 0 0 1 2-2h3M16 3h3a2 2 0 0 1 2 2v3M21 16v3a2 2 0 0 1-2 2h-3M8 21H5a2 2 0 0 1-2-2v-3M7 12h10"/></svg>Scan</button>
    <button data-v="perhatian"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 3.5L2.5 20h19z"/><path d="M12 10v4.5M12 17.5h.01"/></svg><i class="nb" id="navBadge" style="display:none"></i>Perhatian</button>
        <button data-v="dash"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><path d="M4 20V11M10 20V5M16 20v-6M22 20H2"/></svg>Dasbor</button>
    <button data-v="label"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="2" y="7" width="20" height="10" rx="2"/><path d="M6 11h.01M6 13h.01M10 10v4M13 10v4"/></svg>Label</button>
  </nav>
</div>
<div id="printArea"></div>

<script src="https://cdn.jsdelivr.net/npm/qrcode-generator@1.4.4/qrcode.js"></script>
<script>
var BOOT = <?!= bootJson ?>;
var ASSET = { emblemW:'data:image/svg+xml;base64,PHN2ZyB4bWxucz0naHR0cDovL3d3dy53My5vcmcvMjAwMC9zdmcnIHdpZHRoPScxNDQnIGhlaWdodD0nMjQwJyB2aWV3Qm94PScwIDAgMTQ0IDI0MCc+PGRlZnM+PGNsaXBQYXRoIGlkPSdjJz48cGF0aCBkPSdNMCAwSDE0NFYyMTJIMTA4TDcyIDI0MEwzNiAyMTJIMFonLz48L2NsaXBQYXRoPjwvZGVmcz48aW1hZ2Ugd2lkdGg9JzE0NCcgaGVpZ2h0PScyNDAnIGNsaXAtcGF0aD0ndXJsKCNjKScgaHJlZj0nZGF0YTppbWFnZS9qcGVnO2Jhc2U2NCwvOWovNEFBUVNrWkpSZ0FCQVFBQVNBQklBQUQvNFFCQVJYaHBaZ0FBVFUwQUtnQUFBQWdBQVlkcEFBUUFBQUFCQUFBQUdnQUFBQUFBQXFBQ0FBUUFBQUFCQUFBQklLQURBQVFBQUFBQkFBQUI0QUFBQUFELzdRQTRVR2h2ZEc5emFHOXdJRE11TUFBNFFrbE5CQVFBQUFBQUFBQTRRa2xOQkNVQUFBQUFBQkRVSFl6Wmp3Q3lCT21BQ1pqcytFSisvK0lCN0VsRFExOVFVazlHU1V4RkFBRUJBQUFCM0dGd2NHd0VNQUFBYlc1MGNsSkhRaUJZV1ZvZ0Irb0FEQUFRQUJRQUN3QXhZV056Y0VGUVVFd0FBQUFBUVZCUVRBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFQYldBQUVBQUFBQTB5MWhjSEJzQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBSlpHVnpZd0FBQVBBQUFBQWtZM0J5ZEFBQUFSUUFBQUJRZDNSd2RBQUFBV1FBQUFBVWNsaFpXZ0FBQVhnQUFBQVVaMWhaV2dBQUFZd0FBQUFVWWxoWldnQUFBYUFBQUFBVWNsUlNRd0FBQWJRQUFBQW9ZbFJTUXdBQUFiUUFBQUFvWjFSU1F3QUFBYlFBQUFBb2JXeDFZd0FBQUFBQUFBQUJBQUFBREdWdVZWTUFBQUFJQUFBQUhBQnpBRklBUndCQ2JXeDFZd0FBQUFBQUFBQUJBQUFBREdWdVZWTUFBQUEwQUFBQUhBQkRBRzhBY0FCNUFISUFhUUJuQUdnQWRBQWdBRUVBY0FCd0FHd0FaUUFnQUVrQWJnQmpBQzRBTEFBZ0FESUFNQUF5QURaWVdWb2dBQUFBQUFBQTl0WUFBUUFBQUFEVExWaFpXaUFBQUFBQUFBQnZvZ0FBT1BVQUFBT1FXRmxhSUFBQUFBQUFBR0taQUFDM2hRQUFHTnBZV1ZvZ0FBQUFBQUFBSktBQUFBK0VBQUMyejNCaGNtRUFBQUFBQUFRQUFBQUNabVlBQVBLbkFBQU5XUUFBRTlBQUFBcGJBQUFBQUFBQUFBRC93QUFSQ0FIZ0FTQURBU0lBQWhFQkF4RUIvOFFBSHdBQUFRVUJBUUVCQVFFQUFBQUFBQUFBQUFFQ0F3UUZCZ2NJQ1FvTC84UUF0UkFBQWdFREF3SUVBd1VGQkFRQUFBRjlBUUlEQUFRUkJSSWhNVUVHRTFGaEJ5SnhGREtCa2FFSUkwS3h3UlZTMGZBa00ySnlnZ2tLRmhjWUdSb2xKaWNvS1NvME5UWTNPRGs2UTBSRlJrZElTVXBUVkZWV1YxaFpXbU5rWldabmFHbHFjM1IxZG5kNGVYcURoSVdHaDRpSmlwS1RsSldXbDVpWm1xS2pwS1dtcDZpcHFyS3p0TFcydDdpNXVzTER4TVhHeDhqSnl0TFQxTlhXMTlqWjJ1SGk0K1RsNXVmbzZlcng4dlAwOWZiMytQbjYvOFFBSHdFQUF3RUJBUUVCQVFFQkFRQUFBQUFBQUFFQ0F3UUZCZ2NJQ1FvTC84UUF0UkVBQWdFQ0JBUURCQWNGQkFRQUFRSjNBQUVDQXhFRUJTRXhCaEpCVVFkaGNSTWlNb0VJRkVLUm9iSEJDU016VXZBVlluTFJDaFlrTk9FbDhSY1lHUm9tSnlncEtqVTJOemc1T2tORVJVWkhTRWxLVTFSVlZsZFlXVnBqWkdWbVoyaHBhbk4wZFhaM2VIbDZnb09FaFlhSGlJbUtrcE9VbFphWG1KbWFvcU9rcGFhbnFLbXFzck8wdGJhM3VMbTZ3c1BFeGNiSHlNbkswdFBVMWRiWDJObmE0dVBrNWVibjZPbnE4dlAwOWZiMytQbjYvOXNBUXdBQkFRRUJBUUVDQVFFQ0F3SUNBZ01FQXdNREF3UUZCQVFFQkFRRkJnVUZCUVVGQlFZR0JnWUdCZ1lHQndjSEJ3Y0hDUWtKQ1FrS0Nnb0tDZ29LQ2dvSy85c0FRd0VCQWdJQ0FnSUVBZ0lFQ2djR0J3b0tDZ29LQ2dvS0Nnb0tDZ29LQ2dvS0Nnb0tDZ29LQ2dvS0Nnb0tDZ29LQ2dvS0Nnb0tDZ29LQ2dvS0Nnb0tDZ29LLzkwQUJBQVMvOW9BREFNQkFBSVJBeEVBUHdEOFRmOEFnc3Avd1UyLzRLSWZDZjhBNEttL0hiNGNmRFA0MitOTkIwRFJ2RnQ5YldPbjJPdFhjRnRiUW9SdGppaVNRS2lMMkFHSy9NLy9BSWU4ZjhGU3YramcvSC8vQUlQNzcvNDdYcGYvQUFYVi93Q1V3UDdSSC9ZNmFoLzZFSy9KNmczV3graTMvRDNqL2dxVi93QkhCK1AvQVB3ZjMzL3gyai9oN3gvd1ZLLzZPRDhmL3dEZy92di9BSTdYNTAwVURQMFcvd0NIdkgvQlVyL280UHgvL3dDRCsrLytPMGY4UGVQK0NwWC9BRWNINC84QS9CL2ZmL0hhL09taWdEOUZ2K0h2SC9CVXIvbzRQeC8vQU9EKysvOEFqdEgvQUE5NC93Q0NwWC9Sd2ZqL0FQOEFCL2ZmL0hhL09taWdEOUZ2K0h2SC9CVXIvbzRQeC84QStEKysvd0RqdEgvRDNqL2dxVi8wY0g0Ly93REIvZmYvQUIydnpwb29BL1JiL2g3eC93QUZTdjhBbzRQeC93RCtEKysvK08wZjhQZVArQ3BYL1J3ZmovOEE4SDk5L3dESGEvT21pZ0Q5RnY4QWg3eC93VksvNk9EOGYvOEFnL3Z2L2p0SC9EM2ovZ3FWL3dCSEIrUC9BUHdmMzMveDJ2enBvb0EvUmIvaDd4L3dWSy82T0Q4Zi93RGcvdnYvQUk3Ui93QVBlUDhBZ3FWLzBjSDQvd0QvQUFmMzMveDJ2enBvb0EvUmIvaDd4L3dWSy82T0Q4Zi9BUGcvdnY4QTQ3Ui93OTQvNEtsZjlIQitQLzhBd2YzMy93QWRyODZhS0FQMFcvNGU4ZjhBQlVyL0FLT0Q4ZjhBL2cvdnYvanRIL0Qzai9ncVYvMGNINC8vQVBCL2ZmOEF4MnZ6cG9vQS9SYi9BSWU4ZjhGU3YramcvSC8vQUlQNzcvNDdSL3c5NC80S2xmOEFSd2ZqL3dEOEg5OS84ZHI4NmFLQVAwVy80ZThmOEZTditqZy9ILzhBNFA3Ny93Q08wZjhBRDNqL0FJS2xmOUhCK1A4QS93QUg5OS84ZHI4NmFLQVAwVy80ZThmOEZTditqZy9IL3dENFA3Ny9BT08wZjhQZVArQ3BYL1J3ZmovL0FNSDk5LzhBSGEvT21pZ0Q5RnYrSHZIL0FBVksvd0NqZy9IL0FQNFA3Ny80N1Ivdzk0LzRLbGY5SEIrUC93RHdmMzMvQU1kcjg2YUtBUDBXL3dDSHZIL0JVci9vNFB4Ly93Q0QrKy8rTzBmOFBlUCtDcFgvQUVjSDQvOEEvQi9mZi9IYS9PbWlnRDlGditIdkgvQlVyL280UHgvL0FPRCsrLzhBanRIL0FBOTQvd0NDcFgvUndmai9BUDhBQi9mZi9IYS9PbWlnRDlGditIdkgvQlVyL280UHgvOEErRCsrL3dEanRIL0Qzai9ncVYvMGNINC8vd0RCL2ZmL0FCMnZ6cG9vQS9SYi9oN3gvd0FGU3Y4QW80UHgvd0QrRCsrLytPMSttSC9CR3Y4QTRLYS84RkVQaXovd1ZPK0JQdzQrSm54dDhhYTlvR3NlTGJLMnY5T3Z0YXU1N2E1aGNuZEhMRThoVjBQY0VFVi9Oelg2eC84QUJDai9BSlRCZnM4ZjlqbllmemFnVDJQLzBQNWFQK0M2di9LWUg5b2ovc2ROUS84QVFoWDVQVitzUC9CZFgvbE1EKzBSL3dCanBxSC9BS0VLL0o2ZzNDaWlpZ1lVVVVVQUZGRkZBQlJSUlFBVVVVVUFGRkZGQUJSUlJRQVVVVVVBRkZGRkFCUlJSUUFVVVVVQUZGRkZBQlJSUlFBVVVVVUFGRkZGQUJSUlJRQVYrc2YvQUFRby93Q1V3WDdQSC9ZNTJIODJyOG5LL1dQL0FJSVVmOHBndjJlUCt4enNQNXRRSjdILzBmNWFQK0M2di9LWUg5b2ovc2ROUS84QVFoWDVQVitzUC9CZFgvbE1EKzBSL3dCanBxSC9BS0VLL0o2ZzNXd1VVVVVEQ2lpaWdBb29vb0FLS3U2YnAxN3ErbzIrazZiR1pyaTZrU0dKRjZzN2tLcWozSklGZjBJL3R2OEEvQnRmKzNyK3lMNExqK0p2Z2lHMitLR2dSMmtWeGZmMkZISXVvV2JQR0dsV1N4Zk1raVJzU044SmZnYmlGNXg0bUt6TEFZR3JUbzR5cW9PZCtXN3RlMy9EblRUbzFLcWJweHZZL25ob3FXZUNlMW5lMXVVYU9XSmlyb3dJWldVNElJUElJUEJCcUt2Yk9jS0tLVVVDRW9yOVl2aE4vd0FFYy8ycy9pLyt5anFIN1QzaCt5V0tSRkZ6cGVnU3FWdjlTc1ZCTXR4RU9pbm9ZbzJHNlVaSzQrWGQrVWR6YlhGbmNTV2Q1RzBVMFRGSFJ3VlpXVTRLc0R5Q0R3UWE4UENabmwrUHFWYVdDcktjcWJ0Skozcy9QK3Z5T2lkS3JUU2RTTnI3RU5GRkZlNGM0VVVVVUFGRkZGQUJSUlJRQVVVVmFzYkc5MU85aDAzVG9YdUxpNGRZNG9vbEx1N3NjS3FxTWxtSjRBSEpwWFMxWUZXaXY2VC9BTmg3L2cxMy93Q0NoUDdXL2dLNCtLWHhCRmw4TE5HYXhtdXRQZzF4WGZVNzEwalpvVUZraERRSks0Qzc1MlFnSGNGYmdIK2NEVk5Qdk5KdjV0TDFHSXczTnRJOFVzYmRVZEdLc3A5d1FSWEZSeE9IeEYvcTgxSzNiVTBsQ2NIYWFzWjlGRkZkeG1GRkZGQUJSUlJRQVYrc2YvQkNqL2xNRit6eC93QmpuWWZ6YXZ5Y3I5WS8rQ0ZIL0tZTDluai9BTEhPdy9tMUFuc2YvOUwrV2ovZ3VyL3ltQi9hSS83SFRVUC9BRUlWK1QxZnJEL3dYVi81VEEvdEVmOEFZNmFoL3dDaEN2eWVvTjBGRkZGQXdvb29vQUtLS0tBUHJIOWd6d3BiK08vMjRQZzk0TnV4bUhVL0dtaFc3ZzlDcjM4SUkvRVYvc2dmRXFhM3RuYU4zV015eUZJd1dBTE55UXErcHdEd1BTdjhjci9nbjk0bHRQQnY3ZFB3YzhXWDUydzZkNHowTzRjK2dqdm9UWDkwUC9CelA4YnRZOFdmOEU5SWRZOEdYMCtuNmhvbmpIU3I5Ym0wbGFLV0xDM01Lc2p4a01wRFNyZ2dpdjVaNDl3VWMxemZMOHJjK1hudWsrMTJ0VDduS2FqdzlDdGlMWHNjbi93VjIvNEl1L0JUOXNLejFENHIvQ0cwdFBCM3hPUVBNYnVGQkZhYXErUDlYZklnd0pHUFM0VWJnZnY3aDAvZ1ArSi93citJUHdZOGU2bjhNZmlmcGMyajY1cEVwaHViV2RjTXJEb1Flakt3NVZsSkRBZ2pJcitsUC9nbWwvd1gxK0kybGFycC93QUEvd0J1clZXMXpRcnNyYjJQaXE0eTE3Wk9lRVM5WWY2K0VuQU1wL2VKMVlzTTQrL2YrQ3RYL0JQYnczKzJMOE5wZmlmOE00WXYrRTgwSzFNMm56dzQvd0NKamJLQy93QmxkZ2NOdUJMUXR6aGpqb1RYejJVNTFtM0JPWjArSCtKNTgxQ2VsT3B1bDVYZlR1bnJIMFBYeE9FdzJhWVo0ekFhVFc4ZjYvcG44T1hseWVsZnF0L3dTQytEWDdOUHhvL2FsdE5FL2FDMUdNWE5zRm4wVFI3bFF0cnFkMnBKOHVTUW5CS1lETENSKzlQSE9DcC9LKzdodUxTNGV6dWthS1dGaWpvNEtzcktjRUVIa0VIZ2cxSnBsOWU2VnFFT3FhWk05dmMyenJMRkxFeFIwa1E3bFpXR0NHVWpJSTVCcitzTWZocFl6QlZNTlRxT0RrcmN5M1g5ZjB6ODJoSlU2aW0xZXgvcWZlRmRHbnRyYUtKVjJLaWhWQ2pBQUhRQURvQml2NUNmK0RoejREZnNqL0RiNGxhVDQvOEFoN3FNZW0vRTN4QzVtMXZRckpGYUdhQmd4Ri9QdElGdk03WUdNSHpSODJBUVdQclB3TS80T0YvaWg0UC9BR0ZOYnNmR3ZoRzU4US9FM1FHdDlMMDd4Q1lTMmx5cGNLL2wzT29zTUJibUlKeEdNQ2M4NUdHei9NTjhSdmlQNDQrTDNqalZQaVg4U3RUbjFqWGRadUh1cnk4dVdMeVN5dWNra25vQjBWUmdBWUFBQXIrVmVET0I4MHlqUGFtWlltdHlSamVOb3Y0NzkvN3V0OWRibjJXUHpDald3cW94amR2WDBPSm9vb3Ird1Q0WUtLS0tBQ2lpaWdBb29yZDhMK0dkZThhZUpMRHdoNFd0WHZ0VDFTNGp0YlczaUdYbG1sWUlpS1BWbUlGUktVWVJjNU95UTBtM1pIcXY3T2Y3T1B4Zy9hdStMV21mQlA0RzZQSnJPdjZveENScmhZNG8xKy9OUElmbGlpakhMTzNIWVpKQXIvUTIvd0NDVkgvQkdIOW5iOWdpMjA3eHI0bHRyZnhwOFQyVlpKdGR1WWcwVms1SHpSNmRFK1JFcThqemlQTWJybFI4bzRyL0FJSm0vc1hmQkgvZ2w3K3pWYzZ4NHh1N05mRjk5Wi8yajR1MTJabEVjS3hKNWpXMFVoQTIyMXNNOVB2dGxqMVVEK2JQL2dwNy93QUY1dmpaKzAzNGcxVDRTL3NzNm5lZUN2aHhHWHQydWJWakJxV3JwME1rMHFrUEJDdys3Q2hCS241eVNkby96Z3pYUHVMUEZQaUtmRDNDTXZZNWZSZjd5cnF2YWVWMXEwL3N4VzYxazB0Ris0VU1EZ01nd2F4ZVpMbXJTWHV4N2YxMWZUb2Y2aFh3SDhUK0cvRjBUeitITlN0dFVTMW5OcmNQYXpKTUk1a3h2aWN4a2hYVUVibFBJeU05YS94aHYyL2ZDTnQ0Qi9ibytNdmdpeVhiQnBYamZYN2FOZU9FajFDY0tPUFFWL29zZjhHanRnM2h6L2dtQlphbHFibnpOZThXNnhmZ3ZrbGxCaHQ4a25ya3dubXY4N0wvQUlLR2VKN1R4ciszdjhhL0Z0Z1EwR28rT3ZFRThaSFFvK296bFQrVmYyand0Z3FXVzRXcGwxT2ZON044dC9RL0w4eG5LdFZWZHEzTXJueDVSUlJYNmlmUEJSUlJRQVVVVVVBRmZySC9BTUVLUCtVd1g3UEgvWTUySDgycjhuSy9XUDhBNElVZjhwZ3YyZVAreHpzUDV0UUo3SC8vMC81YVArQzZ2L0tZSDlvai9zZE5RLzhBUWhYNVBWK3NQL0JkWC9sTUQrMFIvd0JqcHFIL0FLRUsvSjZnM1d3VVVVVURDaWlpZ0Fvb29vQTZId2o0aXV2Qi9pdlRQRmxqL3I5THU0YnVQL2Zna1dSZjFXdjd1LzhBZ29CNFpQN1ZmL0JPYnhSZmVEbk40TlYwQzI4UTZlQnlaUElWTDFRQi9lWkZaY2V2RmZ3UjEvYlIvd0FFUlAyaE5MK1AzN0dhL0NQWGlzdXIvRDl6cFZ4RTV5WmRPdU56MnprZjNkcGVJLzdudlg4eWVKVkN0aHFHQzRpdzZ1OFBVVGZvMnYxU1h6UHVNbG5HYzZ1RG45dGZpZnhQcHlneC9ubXY2OS8rQ0pIN1krcC9GLzRJM243UG5qcThlNTF2d0txR3hsa2JjOHVseW5iR3BKNUp0My9kK3lsUFN2NTEvd0J2MzlsL1YvMlEvd0JxUHhKOEtibUp4cFVrN1gyalRGU0Zsc0xoaThPQ2VwajVqYkg4U212Ui93RGdsWDhXYjM0VC90dCtFWklwZkx0UEVEeTZOZHIwRFIzYVlUUHVzcW93K2xmVzhYWmZnK0tPRTZsYWhaKzc3U0Q4MHIvaXJwK3B3WmZWcVlESHFNdS9LejZDL3dDQzFmN0xOcDhHZjJoWWZqTjRRdFZ0OUI4ZWlTNGtTTUFKRnFVV1B0Q2dEZ0NVRlpRUFV0WHdsK3gvK3lMOFJQMnZ2aWRINEs4SGo3SnAxb1VsMVRVNUJtS3pnWTR5Ui9GSTJDSTBISlBvQVRYOU9mOEF3V0MrRzhYeFEvWXYxblY0RkRYZmhPNnQ5WGk0eWRpdDVNd0gvYk9Vc2Y4QWRyK1d6OWx6OXFING1mc28vRTYzK0ludzZ1QzBaeEhmMkVoUDJlOXQ4L05GSXZyM1J3TXFlUjNGZlBjSFp0bW1iOEUvN0hKUEVVMDRKeTJ1bDdyZi9iclhsZmZxZFdZNGFqaHN6dFZYdVBYVCt1NS9kSCt6Yit4Lyt6aDRIK0I3L3N3dytIcmUrOEszOXUwR29RM1NLOGw2N2diNTVuQUJNcFB6S3d3VUlHM0dCWDhxUC9CVmovZ2t6OFJ2K0NmUGpHTHh0NGFFMnRmQzd4RGNGTkoxWWpjOXJLMldGamVFREN6S29KUjhCWlZHUmdobEg5SW43UGYvQUFVRi9aeThVL0FpNC9hWXZ0YmkwelE5SmozYW5ET1I5cHRKOGY4QUhzMFk1ZVJ6eEVGenZ5Q08rUDVlditDbVAvQlQzNHRmOEZCL2lERmIzTHphTjRBMEdWeG9laEsveXJuajdWYzdlSkxseDFKeUVIeXJ4a3QrZGVIdFBpdU9iNGg0eTZoZCswNTcvRjVmM3Z3dDhqcXpPV0U5aEhsMzZXN2Y1SDVjc05wd2FTbkhjVGswbUNPdGYyb2ZCQ1VVVVVBRkZGRkFCWDdrZjhFVWZnMXBFdnhUMUQ5cGp4Wkdra1BoVS9aZEpWeGtmYjVreTh3OTRZajhwL3ZPRDFGZmh2WDlZWC9CUFQ0ZFFlQXYyVVBDMXZFdUxqVjRuMVM0UGN2ZE1TdjVSaEIrRmZqUEhtT2xoT0g2bEdtN09yN255ZS80YWZNK3N5YWo3WEd4bTFwSFgvSTh0LzRMYi90eGVJSi9CZWwvc3MrRkxwb2wxcFYxTFdtVnp1YTJSaUxlM1A4QXN1Nm1SaDMycjJOZnpKeEJtYmFvTE0zQUE2a25waXZxMzl1WHh2Y2VQdjJydkd1c3pPV2p0OVFheGhCT1FzZG9CQUFQYktFL1UxOUJmOEVzZjJTYno5cHI5cFBUTlcxeTMzK0ZmQ2MwV282azdENUpYamJkQmJlNWtkY3NQN2dPZW9xY2t3Mlc4R2NJeHF6U2pHRWVlWG5KcS8zN1JYeVFZeXJpTTB6TnFPcmJzdlJmMWMvdXkvWVY4ZDZmL3dBRTNQOEFnazdwOTU0a0t4dDRCOEdYT3MzcWZkM1g4c1QzYlI1SGRwNVJHRDE2Vi9tWTYvcldvK0pkY3ZmRWVzU0dhODFDZVM1bmM5V2ttWXU1UDFZazEvWUQvd0FGOHYydzRmaDkremhvL3dDeVA0U3UxWFYvRzBpWDJycEdmbWkwdTBiTWFNQWZsKzBUcU1EdXNaN0d2NDU2K004TGxtV0t5bkVaN21meFlpbzVSWGFOM2I3M2Y1V08vUG5ScDRpT0ZvZllTVDlRb29vcittejRRS0tLS0FDaWlpZ0FyOVkvK0NGSC9LWUw5bmovQUxIT3cvbTFmazVYNngvOEVLUCtVd1g3UEgvWTUySDgyb0U5ai8vVS9sby80THEvOHBnZjJpUCt4MDFEL3dCQ0ZmazlYNncvOEYxZitVd1A3UkgvQUdPbW9mOEFvUXI4bnFEZGJCUlJSUU1LS0tLQUNpaWlnQXI5QVA4QWdteCsyZGYvQUxFWDdUV2xmRXE5TWsvaHJVY2FkcjlxaFA3eXlsWVprQzlDOERZbFQxd1YvaU5mbi9SWG1ZM0I0Zk1NSlV3T0tqZUUwMDE1TTNwVlowYWlxMDNaby92Ny93Q0NrbjdCL2dQL0FJS0pmczg2YjRsK0hWMWF2NGlzYllhajRaMWhHQmd1SVoxRW5rUElNNWduR0NEenNmQjZiZ2Y0cC9BWGcveC8rei8rMWg0WjhLL0VYVEo5RjF6UVBFV25pNXRybGRqb1Z1WStjOUNyTHlyQWtFY2drVit5di9CR1QvZ3JKWmZBb1czN0pIN1N0OXQ4RlgweEdpYXRNY2pTWjVXNWdtUGEwa1k1M2Y4QUxKam43cE9QSWY4QWdxdnA2NnovQU1GY3RMMDJ5WlpVdTV2RGFvNm5jckk1and3SXlDQ3B5Q09vcitZT0ZzUG5QRG1ZWW5oUE1mZncvSk9kT1QvbDZxL3oxWFI2clJuM2VQbmhjYlJoajZPazdwU1huL1d4KzYzN1VOcEQ0cy9aejhmYUJjZk10M29WK01lNGdkaCtvcitGQ0lrSEpyKzVqNHQ2d2grRi9pc013QUdrYWdNWi93Q25lU3Y0YXR5R1BwZzF6K0VpbERCWTJrOWxLUDRwL3dDUmZFS1RxVTVlVE5KTCs1aXM1Tk9pbmRiZVpsZDRneENNeVpDc3k1d1N1NDRKSEdUaXYzOS80SkwvQVBCTHo0T2Z0VGZDclZ2alArMFJEZVhXbjNkMUpZYVJhMmx5MXJnUUFlYmNzeWNzZDUySUQ4dnlra0d2NThZWVpybVpMZTNVdkpJUXFxT3BKT0FCOVRYOTB2N1Azam40SWY4QUJQOEEvWmsrSEh3MStOWGlHejhOdlBhdzI0YTVMQVMzMHlpYTRQeXFjS3NraERPMkZIR1NLKzg4UWMyeCtYWlhUd3VUdHF2VmxaY3F2SzBWZVZyYTlsNkhqNVJRcFZxMHFtSXR5eFhYYlUvR2o5dkQvZ2hUOFJQZ2I0Y3ZmaTUreTdlM1BqTHc1WW9acnpTNWxIOXFXc2E4czhmbGdMY29vNU8xUTRIOEo1TmZ6NXpaeU1qQnIvVVc4RmVJYkhWYktIVWRMdUk3aTNuUlpJcG9tRHBJakRLc3JLU0dCSFFqaXY0MVArQzcvd0N3bG9QN04veGwwMzlvRDRXV0tXWGhUNGdQS2JpMmhHMkswMVdQNTVsUlJ3cVRxZk5VRGdOdkE0d0srRDRCNDZ4ZVo0bit3ODhkNmx2ZGxzM2JlTXZQcyt2WFU5TE5jdHAwb3ZFNGJicXY4ajhEYUtLSy9ybytBQ3BZWUpyaVZZTGRHa2R5RlZWQkpKUEFBQTZrbnBVVmZzWit4WCt6YkI4TXYyWVBHUDhBd1VJK0pGb2txNk5aM0VYaFMzblhLdGVnK1NMd2c4SHk1bVZJcy94QmoyRmVMajhkU3dGRDJ0VGR0UlM3eWJzbC9YVFU2Nk5HVmFmTEhwcS9KSS9IdTlzN3JUN21XeHZvMmhtaFpra2pjWVpXVTRLa0hrRUhnZzEvYkQ4QzlBZzBuNFFlRU5PdFVDTERvMWdvQTZmOGU2R3Y0bnJxNnVidTZsdmJxUXlUU3N6dTdISlptSkxFbnVTVHpYOTNmd2lzeHFYd3k4TDZxU0NialNyR1U3UmdmUGJ4c2NlM05mem40bjFYVHdXRVRlbk5LLzNJKzk0Y2lwVmFyOGtmeURmRDM0QWVLZjJydjJ1OVkrRitnM2NWbFBmNnBxTnpjWE0rU3NjTVV6dks0QTVac0g1Vjdudlg5VXZoSlAyZi93RGdtbit6VFBxcEgyWFI5RVhlek50KzE2bmZPUGxHZU44c3JEQUhSRkhaUlg4K1A3T254TitIdjdMSC9CUlR4dDR1K0t0MjFqcE9qejYvRmxVTHlPN3l0NVVVYURxejVBR1NCM0pBcjV1L2JPL2JQOGYvQUxZWGo4YXhyQU9uZUhkT1psMHJTa2JLUUllREpJZU44emdEYzNib09PdmRudVI1bnhabW1Hd0U1Y3VCakNNcFcwNW0raTd1M3lpbjNPYkNZdWhsOUdwV2lyMVcybDVJOGwvYUsrUG5qajlwMzR4NjM4YXZpUk1KTlMxaWJlSTFQN3VDRlJ0aGdqSFpJMEFVZXZVOGsxNFVjQWtDaHV0Slg5SFVLRkxEVVk0ZWhHMFlwSkpiSkxaSHdzNVNuTnptN3RoUlJSWFVaQlJSUlFBVVVVVUFGZnJIL3dBRUtQOEFsTUYrengvMk9kaC9OcS9KeXYxai93Q0NGSC9LWUw5bmovc2M3RCtiVUNleC85WCtXai9ndXIveW1CL2FJLzdIVFVQL0FFSVYrVDFmckQvd1hWLzVUQS90RWY4QVk2YWgvd0NoQ3Z5ZW9Od29vb29HRkZGRkFCUlJSUUFVVVVVQUZmYXY3RWtIaUw0cGZ0Zy9EeXgxeTZ1TlJhd3ZJbVJwM2FVeDI5Z2pUS2dMRWtJZ1Q1UjBBNEFyNHFyOW92OEFnaWQ4SzVmRmZ4ejhWL0V5YUxmQjRXME4wUnNaQ3ozMGdqVG4xOHRaSytLNGp4VU1Ga1dMeFV1a0pXOVdyTDhXZXJnYWJxNHVuVFhkZmhxZnNWKzBYNG5HaC9BcnhycWprSUlkR3ZUbi9laFlEK2RmeHBLY2l2Nmp2K0NpZmpkZkIvN01QaWVCaVZrMVR5ZE9qK3MwaTd2L0FDR3JWL0xqZ0ROZmpuaGZoWFN5aXZpR3ZpbitTWCtaOUxuMCthdlRoMlI5MWY4QUJPVDRJUmZIUDlyRHczbytxd21iU2RHbC90ZS80eXZsV2hESWpkc1NTN0V3ZW9KcjZPLzRMSmZHbHZpWisxTkg0Q3M1dDlsNE1zSTdQYURrZmFiajk5T2V1TWdGRVA4QXUxOXdmOEUydmgzbzM3TEg3TE92ZnRGL0VNQzJ1dGF0VzFSdk1HQ2xoYXF6Vzhmcm1WaVh3T3U1ZTlmenUrUFBHbXNmRW54M3JQai9BTVJTR1crMXE4bXZaMlBQenpPWEkrZ3pnZTFmUlpiVVdlY1lZak1JNjBzTkgyY1gzbkw0MnZTMWptcjAzaE10aFFscEtiNW42ZFA4ejk4LytDSi8vQlNHNytGdmphdy9aSytNdW9GL0RXc3ppTFFieWR1TEM4a1BGc3pNZUxlWmpoZXlPZlJqajl1ditDM3Z3MnRQaVYvd1RjOFdhcXk1dVBDZDNZYXpBZTRLM0MyOGc5djNjN0UvU3Y0S1J2aGtXYUZpanFReXNEZ2dqb1FleEZmMVdhVC9BTUZBTFA4QWFwLzRJcGZGVHc3OFFMNVc4Y2VFTk1zOUwxSU8zN3k4aW12SUk3UzdBNmt1QnRrSS9qVWs5Ulh4M0UvREx3dkVlQjRreXVOcjFZS29sNXlTNXZucy92N25UZ3NiN1RDVk1KWC9BSlhiN3R2OGorVWVpZ0RIRkZmMU9mQ25aL0Rud1ByWHhOK0lHaC9Ebnc1R1piL1g5UXR0T3RrSFV5M1VxeElQellWL1duL3dXMzhMNkIrekgvd1Q0OEovcysrQlVGdHB3djhBVHRIUll4Z05GWXd2TTdIMTh5UkE3SHFXT1QxcjhSZitDTEhnTzMrSVAvQlM3NFkyRjRvZUxUYnlmVkNDTTgyTnRMTW41T3FtdjNPLzRPWWJhZUw0SWZENlJmOEFWdjRodU4zcGtXclkvclg4NmNRWXoyM0cyVTVTMzdxdk4rdXR2dTVmeFB1TURTNWNxeE9KNjdmMTk1L0hJZVJpdjd1ZjJNOVVqOGFmc24vRG54T2pGL1AwQ3lWajErYUdNUk4vNDhoQnIrRWV2N0x2K0NKSGppVDRnL3NTVzNocVZ0OC9oVFZidlRzSHRGSVJkUjUvNyt0K1ZlUjRzVUpTNGVwNHlQMkpxL3BKTmZuWTdPR3AyeHNxWGRma2Z6dy84RlVmaHpkZkRmOEFiaDhaUVNSK1hCckRRYXJCMkJTNmlVc1I5SkE0L0N2end5UjByK2tUL2c0QStDVjdZNnA0RytQMWpDVGJUUlM2RmVPQjkyU01tNHQ4bi9hVnBRUDkydjV1cS9WT0RNeWptdkRPRHhjWHJ5cUw5WSs2L3dBajV2TktMdytZVmFkdXQvdjFDaWlpdjA0K2ZDaWlpZ0Fvb29vQUtLS0tBQ3Yxai80SVVmOEFLWUw5bmovc2M3RCtiVitUbGZySC93QUVLUDhBbE1GK3p4LzJPZGgvTnFCUFkvL1cvbG8vNExxLzhwZ2YyaVAreDAxRC93QkNGZms5WDZ3LzhGMWYrVXdQN1JIL0FHT21vZjhBb1FyOG5xRGRiQlJSUlFNS0tLS0FDaWlpZ0Fvb29vQVVESnIrMnY4QTRJOS9zcHlmQnovZ25KYi9BQlExeTA4aldQaVpkemF0dmRjT0xDSE52WmovQUhXQ3lTcjZoODEvSloreHYrelQ0cS9iQy9hZjhGZnMyK0RzcmRlSzlUaHRaSmNFaUMyQjMzTTdZN1JRcTduNlk3MS9weGZISHdoNFk4QitBZEwrSEhneUVXK2s2RFlRYWRaUktCaExlMWlXR0pjRGpoRkFyK1ZmRkhOSlVzRFJ5aWk5YWo1cGY0WTdMNXY4ajcvSUtITldsaUgwMFhxLytCK1ovRFIvd1dSOFdycE5qNGMrR2F0bVc3dXB0UWtYMGpoWHlrUDRzN2ZsWDUwL3NUZnMxWFg3UVh4VGdtMXFKaDRaMGFSTGpVcFNQbGt3Y3BicWU1a0l3M291VDZWOW5mdGVmRHJ4eCszQiszcDRrMEx3Q2hYdzk0VWVQU2JqVW1HYmVCYmZQbkVNT0dkcFdjS2dPVGpQVG12MEY4TmVFdmh2K3k5OEozc05MQzJXa2FKYnZjWE03WTN5bFJsNVpEL0ZJNUdBUG9CeGl1YWViLzZ1OEw0Zko4RHJpYWtkbHZGejF1L1BXeVh6T3RZZFkzTVo0bXQvRGkvdnQrbmMrWGYrQ3FQeDhpOE5mREhTZjJmZkRUSkUrc2hiaTdTUEMrWFpXNXhGR0FPZ2R4MDlFcjhBMGJhYzE2eDhiUGlqclh4dCtKdXEvRWpXaVZhK2xQa3hFbGhEQW5FVVkvM1Z4bjN5YThrcjl6NFl5YU9SWk5Td1QrUGVUN3llci95K1I4bG1XTCt1NHFWWmJiTDBSYTg1ZlEvNS9HdExUL0VXc2FWWTMybDZiZFRRVzJweExEZHhJNUNUUm82eXFzZ0dBd1YxVmdEM0FOWWRGZmYyVDNQRDYzSGtwamdjMHludkc4YmJaRktuMFBIWG4rVk1waVAyKy80TjVmc1gvRHpudzE5c3p1L3NmV2ZLeDAzL0FHTit2dHQzVis1bi9CeWI0RG4xbjlqSFJQR05zaFlhSDRvdG5rSS9oUzVnbml5ZmJkdEgxcitkYi9naC93Q01ZZkJuL0JUdjRZejNMYlUxRzV1OU9QT01tNnRKbzFINHNRSy90RC80SzIvQjJYNHovd0RCUFQ0bytGN1dFelhkbnBMYXRBb0dTWk5OZGJ2ajMyeHQrZGZ4VHhqaXY3TjhSc3N4azlJdFFYeWNwUmY1bjZwbGxOMThqcjBvNzZ2OEV6L05icitpci9nM3ErTVg5a2ZHWHhqOEE5U2t4QjRqMDlOVXRFSi81ZWJCaXNnWDNhR1VrLzdudFg4NnVjODE5Ti9zZS9IZTgvWm8vYWE4Ri9HMjBjK1hvV3BSU1hTalB6MmttWXJsRGpzMFRzSy9wYmlyS25uWER1THkxTDNwUmZML0FJbHJIOFVqNFRMc1I5VngxS3U5azlmVHFmM0Evd0RCUmY4QVpwZjlwbjlqenhoOE9kUGlENnRiMjM5cDZYeHo5cnN2M3FLUCt1aWhvOC83VmY1OHp4dkd4U1JTcktjRUhxRDZHdjhBVWUwK1hUZFpzN2ZWOUlrVzR0THFKSm9aVUlaSkk1QUdSZ1JrRU1wQkJIV3Y0RGYrQ3RIN0xwL1phL2JROFNhRm8xcWJidzk0a2IrM05Jd01SaUc3WW1TTmZhS1lPbU93eDdWL0duZ2x4RmVwaStHY1U3U1h2eFg0VFg1TzNxZnAvRldDdXFlUGd0Tm4rYVB6UW9vb3IvUXMvRndvb29vQUtLS0tBQ2lpaWdBcjlZLytDRkgvQUNtQy9aNC83SE93L20xZms1WDZ4LzhBQkNqL0FKVEJmczhmOWpuWWZ6YWdUMlAvMS81YVArQzZ2L0tZSDlvai9zZE5RLzhBUWhYNVBWK3NQL0JkWC9sTUQrMFIvd0JqcHFIL0FLRUsvSjZnM1FVVVVVRENpaWlnQW9vb29BS0srbmYyWmYyTmYybGYyd2ZGbi9DSWZzOStFN3pYcFkyQXVMbEY4dXp0Z1Q5NmU1ZkVVWTlpMlQyQnIrci9BUFl2L3dDRFpQNFdlRkJhK0wvMjJQRXIrS0wwS3J0b0dpTTl0WW8vWGJOZGtDZVlEMGpXTWU1SFg1VE1NN3kzTEZiRlZQZTdMVi9kL25ZOUtoaE1SaVA0Y2RPL1FxLzhHdDM3RVo4TzZGNG0vd0NDZ1BqNnlDelhpUzZCNFc4MWVmS0JCdjdwQWY3eEN3STN0SUsvb0svYUo4Uy9hUFBoQndDR0dSd1JrZXRlMzZCNFo4QS9BNzRXYVg4TVBoZnBzR2llSGREdGhhV0ZoYkFpS0dGZWlya2tua2tra2tra2trbXZ6NCtPZmpObk15QnZtSklOZnczeEpqWG1tUHFaaFByb2wyUzIvd0EzNW42MWdhS3cxQlVsOC9VL01EV3ZoMzRNK0dta0h3cDREc1k3Q3hWNUptV01aYVNhUWxwSlpHUHpQSTdFbG1ia244Sy9uYi80S1A4QTdURVhpVFdtK0JQZ2k1RWxqcDhvYlZaWXp4SmNMOTJBSHVzUjViL2E0L2hyNzIvNEtTL3QyMnZ3c3RybjRTZkRHNldYeFRkb1V1WjQyQkduUnQ2NC93Q1c3RDdxL3dBSStZODR6L05aTE5OUEkwMDdGM2NsbVpqa2tua2tudVRYN0h3UHczV3FWUDhBV0RNMDI5NEo3djhBdlA4QVQ3K3g4em0yT2pGZlZLSHo4dkljSmNBakZRMFVWL1ZoK2RQVUtLS0tCSDJSYWZDUzQrTHY3SVdvL0cvdzkrKzFiNFphaGJhYnJrS3I4NTBqVWQzMkM3T09TSWJoWkxkeWVpdEVNNEZmRzlmdDMvd1FidC9EbnhDL2F3OFMvc3YrT1ZXWFFQaXQ0UDFiUXJ1SnVRekxHdHhFNEhRdkdZMlpUMlBTdnlTK05Qd3E4Uy9BejR1K0p2ZzM0eFRacW5oZlVyblRMbnJobnRwR2ozTG4rRndBeSt4RmZLWVhHcDVuaU1zcVBXS2pOZjRaWFg0U1QrVFI2TlNpMVFoaUZzN3I1ci9nTTN2MmJQaWhkL0JQOW9Ud1I4WDdKdHIrR3Rkc05SUHVsdmNJN3FmWmxCQjlqWCtxWGZ4YUY0eDBCaElFdWRNMWUyT1FjRlpMZTRUOGlHUnYxci9KSXIvU1YvNEpKZnRGTiswbi93QUUvd0Q0ZmVNZFFuRTJxYVRaL3dCZzZpYzViN1JwbjdnTTN2SkVJM1ArOVg4bStOT0Frc0RnODVwZllrNHQrdXEvRlA3ejlJNFZxeGRhcGhaZFZmN3R6L1B3L2F6K0NXby9zNGZ0TCtPUGdmcVVaaVBodldMcTBoRFp5MXVITFc3ODlROExJd1BjR3ZudFNvT1dyK216L2c1VC9aam04Si9IRHd4KzFUb2NBRmg0dXRmN0sxRmxHTnQvWXIrNlpzZDViY2dEL3JtYS9tUnIrbitGODRobjJRNFhOSU83bEZYL0FNUzBrdnZUUGdNeHdzc0hqYW1IZlI2ZW5RL3Uvd0QrQ0h2N1VVZjdSZjdHRmg0SjF1ZmZyL3c1ZGRGdVF6WmVTMHdXc3BjZGNlV0RFZmRQZXNUL0FJTGlmc2JQKzBaK3luSjhVUENWcTAvaWo0ZEdUVVlWakdYbTA5Z1B0c1dPU2RxcUpsQS91SDFyK2E3L0FJSTlmdGN4ZnNtL3RpYVJQNGl1VEI0WThYZ2FIcTM5eEJPNCt6enNQK21VMjBrOWxMVi9vQlN3VzkxRTluZElzMFVxbEhSc0ZYUmhnZzlpQ09EWCtaL0hPRnhmaDc0aTBzL3krTnFkU1h0STluZitKRDhYOG1qOTF5bXBUenJKWGc2ejFpdVYvd0R0ci9yc2Y1VlZGZnB2L3dBRlh2Mkk3ejlpajlxWFVkQzBPMmtUd2Q0bUw2cG9FekQ1UkRJMlpiYmQvZXRuT3pIWGJzUGV2eklyL1ZITE14d3ViNWZSelBCU3ZDb2xKUDEvVmJQelA1OXhHSHE0V3RLaFdXcWRnb29vcjNUaUNpaWlnQW9vb29BSy9XUC9BSUlVZjhwZ3YyZVAreHpzUDV0WDVPVitzZjhBd1FvLzVUQmZzOGY5am5ZZnphZ1QyUC9RL2xvLzRMcS84cGdmMmlQK3gwMUQvd0JDRmZrOVg2dy84RjFmK1V3UDdSSC9BR09tb2Y4QW9RcjhucURkYkJSUlJRTUtLSytqdjJZdjJXUGkzKzFsOFJvZmgzOEtiTVN1TVNYbDdObGJXemhKeDVrOGdCd1A3cWpMTWVBRFhOV3JVc1BTbFhyeVNpdFczc2pXRUoxSktFRmRzOFQ4SmVFUEZQajN4SlorRC9CV24zR3E2cnFFZ2h0clMxamFXYVYyNktpS0NTYS9xRy9ZRy80SUM2Zk1MUDRsL3R5M0xGV0N5eGVGYkdYYVFlb0Y5ZFJuSTQ2eFFuUHEvVVYra3Y3RHY3REh3TS9ZbDhNb1BCOXFOVThWWE1ZRi9yOTBpbTVrSkhNY0E1OGlIUFJGNVA4QUVTYS9SclQvQUJKdndTNUJGZnlmbjNIdFN2S1dGeVo4c09zdXI5T3k4OS9RL1M4SGtzWVJWVEY2dnQvbWU1L0N6d3A4UGZoRjRTcy9Bbnd0MGF5OE82TlpLRWdzdFBpV0NGQVA5bEFNc2U3SEpQYzE3QmIrSTF4alA2MTh3Mk91dGhjdGtkalhVSjRpOHVMZHV5YS9DSjVndVp6cVN1M3UyZldxbTRxMWpXK0xQeEEwL1NORG52dFN1bzdXMmdqYVNTV1p3a2NhS01zek94QVVBY2tuaXY1Qy93RGdvbi93V0IwTTNOOThNZjJXYnBkUXZHM1JYSGlCY05CRG5JWmJRSC9XT1A4QW5xZmxIOE9UeVBUL0FQZzRDL2JLa3R0RjB2OEFaRjhHWGUyNDFIWnFldkdOdVZ0MVArald6WS81Nk1ES3c5RlhQQnIrVTBIWS9QYXY2SzRVNFd3K1BvMDg1ek9OMDlZeDZXNk45NzlGdGJ2YytHekxNWjBwdkRVSGEyNy9BRU5IVTlSdjlSdnBkUzFLWjdtNXVYYVNXV1ZpN3U3SExNekVra2s4a21zMHRuc0tWMjNHbVYvVXkwVmtmbmpiYnVGRmQxOFBQaGw0L3dEaXY0aWo4S2ZEblNMbldMK1VqRVZ1aGJhRC9FN2ZkUmZWbUlIdlg5QW43SFAvQUFSZThMTmQyM2kzOXJMVVRlRUZYVFE5TmxLeGV1MjV1UmhtOTFpeC92bXZpTTU0aXlqSWFYdE14cXBQcEZheWZvdjFkbDVucTRYQTRuR1M1YUVmbjBQNXdhSytyZjI1L0RYaGZ3YisxOThRL0NuZ213aDB6U05PMW1lM3RMUzNVSkZERW1BcUlvNkFDdmxLdnE4UFdqaWNQVHhFRnBKSi9lcm5uVGc2YzNCOU5EOU8vd0Rnakw0Z3V2RFgvQlR2NFFYMW9UbWJWNUxWd082WEZyTkUzNk5uOEsrbi93RGc0aCtEVnA4TXYrQ2gxLzR6MHVMeXJYeHpwRmxyRFlHQWJsUTFyT1I5V2hEbjNhdm1UL2dqTDRadXZFLy9BQVV0K0ZpVzRPM1Q3K2UvbEk3SmJXczBuOHdCK05mclAvd2MvYVpiU2VQZmhING53UE5tMDdWTFZpT3BXS2FGeCtSa05mZ09QekJZYnhNd09FaS80bENhYTlHNUwvMGxuMkZHbHo1RlZtK2tsWS9sWnIrb24vZzJzL2FkVHcxOFIvR1A3S1hpRzgyUWVJNEYxclNZblB5L2E3UWJMbEUvMnBJU3JFZHhIWDh1MWU1L3N6L0hMeEYrelQ4ZmZDZngxOEw1YTc4TTZsRGVtTUhIblJLMkpvaWZTU01zaCt0ZnBIRmVTeDRoNGZ4V1V2ZWNmZDhwTFdQNHBmSThiTGNXOERqcWVKNko2K25VL3dCQ3YvZ3BoK3k5QisxLyt4dDR3K0UxcmJpZldvcmYrMDlGT1BtWFVMUE1rU3IvQU5kUnVpUHM5ZjV0RnpiejJkekphWFViUlN4TVVkR0dHVmxPQ0NPeEI0TmY2cGZnVHgvNGYrSnZnYlIvaU40U2xFMm1hN1pRYWhhU0QrS0c1aldSQ2ZmYXd6NzEvQmwvd1cxL1pMWDltWDlzM1V2RWZoMkF4ZUcvSDZ2cmxqaGRxUnp5UGk4Z0dPUGxtK2NZNks2L1d2NG44RStJNVVjWGl1RWNibzd1Y0UrNjBuSDhML0puNjd4ZGdGT25ETTZYby9Ub3o4ZkZaa1lPaElJNUJIQkJyL1FRL3dDQ1F2N1g0L2E0L1pEMGk5OFJYbjJueFo0UzI2TnJPNC92SkdoVWZaN2hoMzg2SEdUM2RXci9BRDdhL1hQL0FJSXcvdGhqOWxUOXIzVHRJOFQzUWc4S2VPdkwwWFU5NXhIRkpJLytpWEJQYnk1VGhqMlJtelg5RytLSEMvOEFyTnd2VlZDTjYxSDM0ZDNaZTlIL0FMZVg0cEh3UER1WWZVTXhqenYzWmFQOUg4ait0Ny9ncVYreEJaL3R4ZnNwNm40UzBhMldUeGo0ZEQ2cDRjbDRERzVSZjNsc1QvZHVVR3pCT04ydzlxL3p1dFIwKyswbS9uMHJWSVh0N20ya2FLYUtRRlhTUkNWWldCNUJCQkJCci9WenNjcnowUHRYOFVYL0FBY0Ivc0gvQVBDalBqakQrMVQ4TzdKWXZDdnhBbWIrMEk0VndscHJBRzZYSUF3cTNTanpWLzJ3L1RpdjVtOEV1TEhTbExoVEhTMGxlVk8vUi9hajg5MTUzN24zdkZlV2N5V1pVbHJ0TDlHZnp1MFVVVi9wTWZnNFVVVVVBRkZGRkFCWDZ4LzhFS1ArVXdYN1BIL1k1Mkg4MnI4bksvV1AvZ2hSL3dBcGd2MmVQK3h6c1A1dFFKN0gvOUgrV2ovZ3VyL3ltQi9hSS83SFRVUC9BRUlWK1QxZnJEL3dYVi81VEEvdEVmOEFZNmFoL3dDaEN2eWVvTjFzRkZGZFY0SDhHZUpmaU40dzB6d0g0TnRIdnRWMWk0anRMV0NNRXM4c3JCVkhIYnVUMkhOUktVWVJjNXV5UlNUYnNqMmo5bG45bUg0aWZ0WGZGSzIrRy9nS0x5MHdKYjYva1ZqQlpXNFB6U1NFZHowUmVyTndPNUg5bWY3TzN3UStGLzdLM3cwdGZobDhMTGJ5SUV3OTFjdmczRjVQakRUVHVPckhzT2lqZ0RGZVFmc3Bmc3grRnYyT3ZnM2FmRHpReWx4ckZ3RnVOWnZ3TUc1dWlPY0hyNWNlZGthK25QVW12YU5YOFUyT21XazJwNnBQSGJXdHNqU1N6U01FUkVYbG1aamdBQWRTYS9nN2l2aW10bnVLZUR3VC9jeGVpL21mZi9KZnFmdW1WNVZIQlV2YTF2amUvbDVmNW51a0hpQm5jSXpIbm9EWDVvZnRqLzhBQlhENFUvc3p4M1hnVDRaaUx4ZDR6alhhWWtrelkyYi9BUFR4S2h5emovbmtuUDhBZUsxK1MzN2NmL0JVdnhENDlrdmZoTit6bmR5NmRvUTNRM2VycGxMaThIUmtoUFdLSC9hR0diMkhCK0xmMkFmMmJibjlxRDlwWFJ2Q1dvSVgwUFRuR3BhdzdjcjlsaFlFeG4zbWZFZjRrOXErcnluZ3loZzhITE8rSm5hRVZ6Y25rdGZlL1JMNTlqdzhabXpxMVZoTXZWMjlMLzVmNW45ZW4vQk9pOCtOMnQvQlJmanIrMFBxMHVvK0tmSHJMcUl0MkhsMjloWWMvWmJhQ0VmTEdwVStZM2NsaHVKSXpYMlQ4WGZqWDRZK0RYd3kxejRxZU41aGI2Vm9ObkplVHRua2lNZktpK3JPMkZVZHlSWEw2WGNRMjBNZHRhS0lvWXdGUkU0VlZVWUFBSFlEZ0N2NTkvOEFndXorMUxOYmFkb2Y3S1hobTVBTjJxYXRyWVU4aEZKRnBDZnFRMGhIc3RmelZsU3I4WWNXUndkS0hMQ1VydExSUmd1aStWa3ZPeDlOaVpSeS9BdWMzZHBmZS82MVA1OXZqeDhZL0ZYN1FQeGY4UWZHUHhwSVgxRFhyeVM1WWZ3eG94eEhFdm9zYUJVWDJGZVIxcWFkcEdwYTFxRVdrNk5ieTNkMWNNRWloaFJwSkhZOUFxTGxpZllDdjJSL1pkLzRJMGZHTDRuTGIrS3ZqemNONE8wYVFMSUxNS0gxS1ZUemdvY3BCa2YzOHQvczEvcFZtZWM1THcxZ28xTXhxcW5CS3lYVjI2UlMxZnlSK01VTUpqTWZWYW94Y24xLzRMUHg4OEsrRWZGUGpuWElQRFhnM1RyblZkUXVUaUszdFltbWxZK3lvQ2ZxYS9aejluVC9BSUkrK0t0VlNEeFQrMGxlTnBOc1FzZzBpeVlOY3NEenRubTVTUDNDYmo3aXY2QVBnWit5bjhGUDJjZEJHaGZDVFFZTk1NaWdUWFJIbVhVK084c3pmTzMweUY5QUs5YXZkR3dqRUQ4T3VhL2hIaVh4a3hlS2s4SncvRDJjSHB6dldiOUZ0SDhYNW8vVmNIdzFUcFduakh6UHN0ditDZkl2dzErRUh3NytET2hMNFcrRytrVytrV1NnYmxnWERTRWNicEhPWGR2ZGlUWHVtZytJVFl5S0diQUZWOVgwenlTektPQjJyNVIvYU8rUHZoSDltLzRkWGZqL0FNVlNxWFFGTEsxeUJKZFhCSHlSb091TTh1ZWlqSnIrZnNKVXgrYzQyTkpOMUtzM2JWdHR0LzE4ajdLZnNzTFN1OUVqK1pyOXZTVjUvd0JzbjRqVHZnbVRXcDI0T2VHd1IrbGZKRmRINHY4QUZHcmVOL0ZlcGVNdGVrTXQ3cXQxTGR6dWVjeVRPWGI5VHhYT1Yvc2pncU1zUGc2V0hsdkdLWDNKSS9taXJMMmxXVTExYlovUVAvd2JzZkMrNzhRZnRhNi84VzVJODJuaFhSSklReEhIMmpVSEVhQUgxOHRKRDFyNk0vNE9aZGRndS9GbndqMEpXQm1oc3RWbllkd3Nrc0NqOVVOZmZuL0JHSDluS2Y4QVoxL1pXc0wvQUZ5THl0ZDhaeWpXcnhXR0dqamRRdHRFMmVjckVOeEhZdWEvQ3IvZ3ZuOFpMVDRsL3R6TjRNMHlUZmIrQ2RJdGRNZkhUN1RMdXVwaCtIbW9wOXdhL2hySzhlK0pQR1dwaThLNzA4UENVYjlORnl2NzVTWitnMVlQQzVFcU12aWswL3YxL0pINGkwbzYwbEZmM3VmbXgvYkwvd0FHK1g3VlkrSzM3TUdvZnM3ZUk3dnpOWStIay84QW9xdWNzMmwzak04V005UkZMdlRIWUZhK24vOEFnc3AreVIvdzFWK3hycXR4b1Z2NS9pYndRVzF6UzlveTdwRXYrbFc0NHorOGhCSUhkbFd2NUhQK0NVWDdUOG43Sy83YXZoVHhicUZ3SU5EMXliK3hOWDNIQ2ZaYjBoQkllMzdxWFpKay93QjAxL29lU3NycjVUS0dVakI3Z2p1RDJJSXIvSkR4SXdlSTRHOFE2UEV1WEswYWpWVmR1YTlxa2ZudS9LUi9VZkQxU25uT1J6d0dKMWNWeXYwK3kvNjdIK1ZPSXdlK0tWUzBMaVdOOE1weUNEZ2dqMHI5SlA4QWdxeit5Uy83SXY3WWV2OEFoWFNMWVFlR3ZFQk9zNkp0KzR0dGNzUzhJOURCS0hqeDZCVDNyODFhL3dCVXNyekhDNXZsOUhNOEc3d3FSVWw2TlgvRFpuODFZbkQxTUppSjRlcnZGMlA5RFA4QTRKQS90bEwrMkYreUZwT3ArSWJwWi9GbmhQWm8ydHJuOTR6eEtQSXVXSHBQRUFjOUM0ZjByN2kvYWwvWnY4Ri90Yi9zOStKdjJmdkhvVVdtdjJwU0M0SzdtdGJwUG50N2hQOEFhaWtBYmpxTWp2WDhMSC9CR2I5c3ovaGtiOXJ6VHJYeFBkQ0R3ajQyOHZSdFg4eHNSeE5JL3dEbzF5ZXc4bVU4bnNqTlgraEJCY0t5THNQVWNFZDYvd0FtdkVESWNSd2J4ajlleTMzYWMzN1NtMXNuZTdpdjhMNmRtaitsY2t4bFBOY3E5amlOWlJYTEwwNlA1by95di9qUjhJL0czd0crSy9pRDROL0VhMk5wcmZoeTlsc2JxTTV3WGpiQWRjZ1pSMXc2SHVwQnJ6R3Y2L3YrRGpEOWh2OEE0U0R3OXB2N2Nudyt0dDExcGF4YVY0bGpqWEphM0xiYlc3YkgvUE5qNUxrL3dsUFN2NUFpTWRhLzA4NFU0Z284VFpIUXpXbHUxYVM3U1c2L1ZlVFIvUE9aWUdlWDR1ZUhuMDI5T2dsRkZGZm94NFFVVVVVQUZmckgvd0FFS1A4QWxNRit6eC8yT2RoL05xL0p5djFqL3dDQ0ZIL0tZTDluai9zYzdEK2JVQ2V4LzlMK1dqL2d1ci95bUIvYUkvN0hUVVAvQUVJVitUMWZyRC93WFYvNVRBL3RFZjhBWTZhaC93Q2hDdnllb053citpei9BSUlxL3N1V2xscDJwZnRjK01yZjk4R2swM3crSkJ3T050MWNqMVBQa29mOSt2NTh2Q3ZoelV2R1BpZlR2Q1dqTHZ1OVR1WXJXRmZXU1p3aS9xYS91QitIbmh6US9nMzhLZkQvQU1JL0RKQnMvRDlqRlpxVkdON0l2N3lRajFkeXpuM05menY0alp2VXdPVXh5L0RPMHF6cy93REN0L3YwWHBjL1JlSE1Fc1JpbmlKclNINTlQOHp0UEVXck5OY01xbmdubjYxL05GL3dVay9iYnY4QTRsK0liejREZkRHOEtlSE5ObDh2VVo0bS93Q1A2NGpQS0FqckRHd3hqb3pEUFFDdjExL2JsK05HcGZDSDltL3hKNHMwQi9MMUdXSVdWckozU1c2WVI3eDdxcFlqM0ZmeUtNek14WmprbmtrOVNhK0g4T3NpbzExTE9jU3I4cnRGZWZWLzVIdWNSNDZkTnJCMG52cS84aEFNR3Y2NS93RGdreCt6T3Z3UCtBVUhqTHhGYmVWci9qTXBmWEc0WWVPMEFQMldJOXg4cE1oSHEyTzFmengvc0lmczVYSDdTMzdSR2tlRXJ1RXlhSnB6RFVOV2Zvb3RvU0Q1ZWNkWlh3Z0hvU2UxZjIyZUZkSFZJNDdlM2pFYUtGVlVVWUNxdkFBQTZERlQ0cTU3N0hDUXlLaExXWHZUOUZzdm05ZmtqeXVIc0p6VGxpNUxiUmV2VTJkYjF6U1BCUGhQVVBHbXZueTdIU3JTVzh1R0F5UkhDaGRzRHVTQmdEMXIrWTd3Zi93VFgvYXUvd0NDZ2Z4cDF2OEFhUDhBalpHL2dQUWZFZDQxNUc5K2hhOWUyWTRoaWd0VHRLcWtRVlEwdTBjWkFPYS9yYTBudzVGY1FCSm93Nm5BSVlBZ2ozQnJpUGo3OGMvZ2Yreko0UFBqdjQ2K0liWFFiRTVFUW1ZTlBjTW96c2doWE1rcmV5cWNkeUsvanpoemlQTk1qbFhvWkJRNXNSV3RGU3R6TlI3UmozYjFiZDFvdEQ3M0Y0U2hpbkdlTGxhRWRiYkw1cytUdjJiUDJDdjJkdjJWTk1SZmhmb0t5YXVZeEhOcTk3aWU5bDlmM2pERVlKNTJ4aFJWL3dDT0g3Vm43Ty83T2wvYmFIOFVmRU1jT3NYOGlSMitsV2FOZDZoSzBqQlZDMjBJYVFiandDd0FKNlYrRFA3WVAvQmIzNHJmRnE1bDhBZnNtV0UzaExTTGhqQU5Sa0FrMWE1M0hhdmxCZHlXKzdPQUUzUHo5NEd2MEQvNEpjZjhFb3RmOEFYOXIrMWYrMWpISnFIamU4eGRhYnAxNHhua3NmTUdSY1hUT1dMWFJCeXFrbnkrL3dBLzNmdU15NFV4R0N3Y3VKZkVQRnk1NWZEVFVyMUp2b3I2cUtYV3lkbDJka1pZZk1ZMUtpd09UVTFaYnkreWwrcCt4TVdpK1picEx0WWIxRFlaY01NODRJN0VkeFZDL3dCQlh5aVN1Y2UySzkvR2dIT1BLSXpYNHUvOEZOZitDb1BnWDlrUFQ3bjRTL0NsNE5jK0k4eWJYak9KTGJTUXd5SkxuQncwMkRsSWZ4ZkF3RC9NbVM1SG1mRWVZeHk3S3FibEovZEZkMitpWC9EYW4ydUx4ZERCMFhYeERzdno5REgvQUc2djJ6dmhaK3lOb0p0ZFhaZFU4VTNzZTZ5MGlKd0hZSGdTenNNK1ZFUFU4dDBVSGtqK1MzNDRmSDM0bC90RGVOSmZHM3hMdjJ1WmpsWUlGK1dDMmpKeUk0WStpcU81Nm5xU1RYQStPUEhYaS80bGVMTDd4ejQ5MUdmVnRXMUtWcHJtNnVITHlTT3h5U1NlZ0hRQWNBY0RpdVRyL1hqZzNnZkxlRXNLbkQzNjdYdlRmNVI3TDhYMTdIODQ1bm10Yk1LalcwZWkvd0F4emZNM0Zmb3Ivd0FFMWYyVHBmMmwvanphNmg0a3R5M2hYd3k4ZDdxSlpjcE82bk1Ocm5wbVJobHY5Z0gxRmZFZnd6K0cvaTM0dCtPZE8rSHZnZTJOMXFXcFNpT0pmNFZIVm5jL3dvaTVaajJBcit5NzlqZjRBK0YvMmRQaGxwL3czOE1xR2VJZWJlM09NUGMzTEFlWkkzdDJVZGxBRmNIaUR4UXNneW1XSHcwdjMxVk5SL3VyckwvTHo5Q3Nxd1AxdXR6elh1eC9IeVAwSXZmaUw0WStEdnczMW40b2VNSlZ0OUs4UFdNdDdjSDdvQ1FJVzJqM1lnS285U0JYK2V4OFkvaWY0ZytOUHhXOFJmRnZ4UWM2aDRqMUM0MUNjQThLMDdsd2cvMlVCQ2oyRmYwRC93REJiTDlzU0t5OFAyWDdIWGdTN0RTem1MVVBFVHhObmFxL05iV2pZN2s0bGNmN2xmelhWOEo0U2NNenluS3F1ZFl1TnFtSXRhKzZndHYvQUFKNitsanN6dkZxdFhWQ0QwaitmL0FDaWlpdjY2UGh4UVNEbFRnaXY5RWIvZ2xmKzAvRCsxUit4WjRUOGE2aGNOUHJla1EvMkpyQmM1YjdYWktxQnozL0FIc1d5VEo3c2EvenVLL292LzROM2YybDVmQS94NzE3OW1qWExrTHAzamExTjdZbzVBQTFHeFVzUXVlOGtCZkk3bEJYOHErTVBEMzl1Y0lWTVZTamVwaDM3UmY0ZnRyN3Rma2ZwL0NXWWZVczFqVG0vZG43cjllbitYelAxdC80THUvc294L0h2OWttVDR0ZUdyTTNIaUw0Y08yb0kwYTVrZlRaTUxlUitwQ0FMTjdiRDYxL0RIanZYK3A3ck9sYVhyMmtYV2g2M0N0elpYMEwyOXhFd3lza1VxbEhVajBaU1JYK2JiKzIzK3puZmZzby90UmVML2dkYzdtdHRKdldhd2tZRUdTeG5BbHRuOXo1VEtEN2cxK1UrQlBFanhXVzErR2NUTDNxWHZ3L3dTM1h5bHIvQU52SDAzRzJYK3p4TU14cExTV2o5VnQ5Ni9JK1dvczdXMjlhL3dCQ1gvZ2pwKzEvL3dBTlovc2E2TGRlSUxrVGVLUEIyM1E5WUJiTWptQkFMYTRidisraEFKUGQxYXY4OVlNUUNCM3I5bnYrQ0dmN1Z4L1oxL2JLc3ZBdXZUbVB3OThSVVhScmtFNFJMdkpheWxPZVA5YWZMUHRKWDd6NG04T0xpRGhpcktsRzlXajc4Zmw4UytjYi9OSStFNGV4L3dCU3pHS2svZGxvL3dCSDk1L2VENDU4SWVGZmlkNEoxYjRiK09MUmI3UnRjdEpiRzl0MzZTUVRLVWRlaDV3ZUQyUE5mNXAvN2JuN0szaXo5alQ5cFB4SjhDZkZDU05EcDA1bDAyNmtYQXU5UGxKYTJuVTlEdVRoc2RIRER0WCtsNnQwVlB6NUdLL24wLzRPQ2YyUVkvakorenhaL3ROZUViVnBOZjhBaDZkbDdzR1dsMGlkdjNoSUhKK3p5a1NBOWxMbXY0dThKZUtIbEdkcktzUkw5MVhzdlNmMlg4L2hmcXV4K3I4VDRCWXZDL1dhYTk2R3Z5Nm44VGxGRkZmNnNIODNCUlJSUUFWK3NmOEF3UW8vNVRCZnM4ZjlqbllmemF2eWNyOVkvd0RnaFIveW1DL1o0LzdIT3cvbTFBbnNmLy9UL2xvLzRMcS84cGdmMmlQK3gwMUQvd0JDRmZrOVg2dy84RjFmK1V3UDdSSC9BR09tb2Y4QW9RcjhucURkYkgzUi93QUU1dkJ0dDRyL0FHcU5EMUMvVU5Cb1NUYW1RUnh2aFhFV2ZwSXluOEsvcHFuOFNOSk5nU2pKOTYvbm4vNEpnMjZ3L0VYeExyZWZtaDA2S0ZSai9uckxuUDhBNURyOXRMYlZHa0kzVi9GL0gvTlh6bFJsdEdLWDM2L3FmdS9EcWpETDc5VzMva2FYeGorR1BoYjQ5ZkR1L3dEaHI0Mk1nc3IvQUdueklTQkpGSWgzSkloSUl5ckRvUnpYNXQrSGYrQ1FQZy8rMmpjZUlQR2w1Y2FjR0pXRzN0RWltSXp3R2xhUjEvRUlLL1VYVHJ0bVZhOUYwajUyVXIySDVjMStONGJpWE9NbG95dzJYMW5HTDZXVDE4cnJUNUh1NHJBWVRGVFZXdkM3UmQvWm4vWjcrRjM3UC9oa2VFdmhmcGkyVVVoMzNFN0hmUGNPT2pUU25saU93NEE3QVYraHZnclNXbGtYSE9jVjg1K0JyWXZLcW5vZXY2VnhmL0JSSDlvay9zcWZzWStKZkd1aXkrVnJ1c291aWFVeW5ESmMzaXNHbEhPZjNVUWR3Ui9FQlg1akdHTzRoeldHSGNuS3BWa2xkNjc5ZmwrUVZKVXNKUWNvcXlpajVRL2J6LzRMWWVCUGdCY1gvd0FJUDJYSXJmeFI0dnRXYUc2MVdZYjlNc1pCd3lvQVFibVZEd2NFUnFlcGJrVi9LaDhWdmk5OFovMmsvaUcvakw0cDZ4ZmVLUEVHcFNpTkdsTFNPV2tiQ3hRUkw4cUxrNFdPTlFQUVY1eG9HaDY3NHMxNjE4TytITFNmVWRTMUNaWUxhM3QwYVdhYWFSdHFvaUtDek96SEFBQkpOZjNlZjhFY2YrQ0lPbi9zcDZaWS90Si90UDJjTi84QUV1NlJaZFAwNXYza09oSTY5eDkxNzBnNFp4eEY5MWNuTFYvZWRTaHd2NGFaVDdlblR2VmFzbnB6emZyMGozdG92Tm40NzdURzV6aUZGdTBmd1grYlBuTC9BSUpHL3dEQkZ4ZmdaYTZmKzB0KzFMcHkzSGphUlZ1TkowZVhEeDZTckxsWloxNURYblBDOUl2OS9rZjBSRHcwN0g3clpZL21hK2ladkRhN01EZytncitUbi9nczUvd1dtc1BodTJxL3NtZnNjYXFseHJwRDJtditKTFpneTJXUnRlMHNwRk9ET09WbG1CeEg5MWZteVYvaDJlRjRoOFIrSUx5ZDVQcjlpbkg5RitMZm1mcTFPdGdzbXdkb3F5WDN0a3YvQUFWcC93Q0N3ZWpmcy9pLy9ady9aWnY0Nzd4c3dhRFZOWWlLeXdhVGtFTkZDdytWN3dkenlzWHUzQS9qYzFmVnRVMTdWTGpXOWJ1SmJ5OHU1R21ubm1jdkpMSTV5enU3WkxNeE9TVHlhcHp6ejNVNzNOeTdTU1NNV2QySkxNeE9TU1R5U1R5VFVWZjZTOExjSzVad3BsNndXQWplVCtLYitLVDgvTHN0bDk3UHhYSDVqaU14ck9yVjI2THNGU1F3elhNeTI5dWhra2tJVlZVWkxNZUFBQjFKTlIxKzRYL0JKMzlpU2J4emZmOEFEVWZ4RXRQK0pScFVyUjZKRElPTG03VGhyakI2cENlRlBkK2Y0YStuemZOTU5rMkFuajhTOUZzdTc2SmVwNStIb1R4TlZVb2RUNjgvNEo5ZnNkUi9zK2VCMThaZU1yY2Y4SmZya2F0Y2JzRTJsdTJHVzNYMGJ2SWZYam9LKzBmMmxmMmwvRDM3STN3UDFENG42aHNsMVdUTnJwRm8zUDJpOGRUc3lNL2NRWmVRK2d4MUlyM0M2c3JYVG9aTCsra1NDQ0JUSkxKSzIxVlJSbG1aandBQU1rbXY1S2YyK3YycnIzOXFMNHh5M21rU3VQQytoYjdQU0lTZUdRSDU3Z2orOU1SbjFDaFIycitLTW95ckU4YThReXgyWjYwMDd6N1crekJmMXRmcWZwdUpyMDh0d2FwVU4rbitaOGMrTC9GbmlIeDU0cDFIeHI0dHVudmRVMVc0a3VycWVRNWFTV1Zpek1meFBBNkFjVnpsTDcwbGYzeEdLaEZRaXJKSDVPNzN1d29vb3JRa0s5UitDWHhWOFEvQTc0dmVHdmpCNFZrTWVvZUc5UnQ3K0xhY2J2SmNNeUgyZGNxUjNCcnk2aXNLdEtuWHB5bzFWZU1rMDEzVDNScEdUaEpUaTlVZjZqWGdUeDU0ZStKWGdMUmZpTDRUbUZ4cG11MlZ2ZjJzZy9paXVJeEl1UjJJQndSMk5mek9mOEhHUDdOclgraytFUDJyOUF0Y3Zhc2RBMWVSQi95emZkTFp5UDhBUnZNano3cUsreWYrQ0RuN1F6L0Z6OWpCZmhwcXNvYlV2aDdmUHAyQ2ZtTmxQbWUxUC9BY3lSL1JSWDZQZnRpZkEzVFAybHYyWi9HZndTdjBEU2EzcHN5MmprWjh1OGpIbVd6ai9kbFZmd3pYK01tVlRxZUh2aVA3T2J0Q25VY0plZE9YWC93RnFYcWordmNUR09mY1A4NldzbzNYK0pmOEhRL3pZYXY2YnFGL3BGN0RxK2x5dEJjMnNpVFF5b1NySkloREt5a2NncVFDQ0tUVWRPdmRKMUc0MHJVSXpGY1dzand5b3c1VjBKVmdmY0VFVkJHMnhTVFgrei91eWozVFA0LzFpei9SL3dEMkJmMnBySDlybjlsVHdwOFpVbFZ0U3VMVVdtcklPc2VvV29FZHdDTzI5aDVpL3dDeXdyNnM4UWFYbzNpM3cvZitFL0VzQzNXbmFuYnkybDFDL3dCMlNHZENraUgyWldJcitSSC9BSU41UDJsN2p3MThVL0UzN0xldHpqN0Q0bXQvN1cwMVdQM2IyMFhFeXIvMTFoK1lqL3BuWDliaTNLcjE2MS9pengxa1UrR09MTVJoY1BwQnZuaC9obHF2dWQxOGorck1weGl4K1d3cXkzdForcS96UDg0djl0YjltelZQMlMvMm0vRmZ3TjFVdTl2cFYyWDArZGhqejdHY2VaYlNlNU1iQU5qamNEWHlvMk04ZEsvcmQvNE9GdjJaQjR1K0cvaDM5cTN3M0FEZWVHM1hTTlhLajVtczdoeTF2SWNkb3BpVk9mOEFub0sva2hyL0FGVjRMNGdqeEx3NWg4eWsvZnR5ei94UjBmMzcralA1enpYQi9VY2RQRHJiZGVqL0FLc0ZGRkZmcWg4OEZmckgvd0FFS1A4QWxNRit6eC8yT2RoL05xL0p5djFqL3dDQ0ZIL0tZTDluai9zYzdEK2JVQ2V4LzlUK1dqL2d1ci95bUIvYUkvN0hUVVAvQUVJVitUMWZyRC93WFYvNVRBL3RFZjhBWTZhaC93Q2hDdnllb056OVBmOEFnbWU3RHhGNHNSQmsvWnJROGVnZVFmMXI5a2RMaHVXWmVHNTlxL0R6L2duSDhUL2g1OE12aXRybDU4VDlUaDBuUzdqUjVENTl3U0Y4eUdSSENLQUNXZGhuYW9CSnIyUDlvei9ncGRxR3NOUDRTL1o1dFcweXl5VU9yWENnM1VnOVlZemtSQTlpMlcvM1RYOHhjUlpIbVdiNS9LbGhhZnV0UnZKNlJXbHQrcjhrZnJHVzVuaHNKbHlqVmVxYjA2bjZUL0dIOXBYNFVmczg2YUovSFYrSHZtVXREcDl2aVM1a3gvczV3Zy8ybklIcG12a0Q5bUg5ckg0eGZ0Wi90WWFUb051ZjdFOEs2VEhjYWhOWVd6Wk1xeEx0aiswUzREUG1SMCtVWVgyTmZpRHFPcDZscjE5TnJHdFhFbDNkWERGNUpwbkx5T3g2bG1Za2tuMU5mdXQvd1E4K0dUYTc0azhkK1AzajNMYXdXZW5vU09NeXMwcmdmaEd0Y1diOE5aVHd2dzFpOHhxTDJsWGxzcFBaT1h1KzZ1bHI3N25IU3pQRlpsanFkRlBsaGZaZVd1clA2SHZoM2J2OXFqUmxKNUZmaVovd1h1OGMrSVBGbmp6NFkvc3hlRG9aYjI1YUtYVkRaMjZ0SkpQZFhjZ3RyWkZSUVN6WVJ3b0EvaXIraW40ZitDSFJsd0FNOU9LN1A0TS9zR2VCNS8yeU5XL2JPOGRwSHJIaUVXbHJwZmgrSjEzUjZYYlFSYlpaVUREbTRsa1ovbi9nUTRISkpyK1QrRGN4d3VWNXE4MXhDNXVTTXVWZDVQUmVtN2QvTHZZK3R6U0U2Mkg5akhxOWZRK2Evd0RnaUIvd1JWMEQ5a1BRclA4QWFOL2FHc29yL3dDS2wvRHZ0YmR3Skl0Q2ljRUdPTThxMTB5bkVrZys1OXhEOTRuK2s4K0cxWWJRTTkrOWIvZ0hRM0ZvdVY1SXg2MS9LNS93Y0VmOEZ3WXZnSGFhcit3OSt5QnFxdDQ0dVkydHZFK3UyajUvc2VOeGhyTzJkZjhBbDhkVGlSd2YzSU9CODUrWDdINmpuSEdtY2M5UjNsTHI5bUVmMFMrOXZ6Wjg2cTlEQVVyUjJYM3MrZVArQzdYL0FBV3hnOEJYR3Jmc1Qvc2NhcUJyYWg3VHhQNGt0SC80OU04U1dGaklwLzFwSHl6ekQ3bktMODJTdjhUMHBacFdaaVdKT1NUeVNUM05Fc3NzMHJYRXpGNUhKWm1ZNUpKT1NTVHlTVFRDU1RrMS9lMlFaRGdPSGNDc0Znby80cGRaUHUvMFhRL09zVmlxMkxxZTBxdjA4aEtLS0srelBPUHJYOWlQOWxIeForMlgrMFBvdndYOE5ib2JhWmpkYXBkZ0VyYTJFSkRUeW4zeDhxRHU3QVYvZERGOEt2QzN3MjhINmQ4Ty9BMWt0anBHajIwZHBhd1JqaElveHRVZTVPTXNlcEpKUE5mUEgvQkJmOWc1dmdOK3gydngxOFgyZ2o4VGZFOFI2Z3BaY1BCcFNaRnBGazgvdmN0TzNzeStsZnJKNDU4R2FQb1dnYWo0dThTeUxaNmJwVnZOZVhjejhMSEJBaGtrY25qQUNxVFg4TGNjWnhWelhOZnFPSGQ2ZE4yWG5McS8wWC9CUDFESzZFYUZEMnN2aWY0SS9sTi80TEIvdEtyOEtQaHhCK3ozNFV1Tm10K0xZdk12eXVROEduQmlDdnNaMkJYL0FIUTNyWDh3VWlCQ0FLK2p2MnN2MmdOWC9hYy9hSThUL0diVmZraTFXOGY3RkR6aUN6aU95MmlBUDkyTUxuMVlrOTYrYzVpQ1JpdjZ2NGJ5aUdTNVZUd3FYdlBXWCtKNy9kc2ZDWXpFUEUxM1BwMDlDR2lpbkkyeHcrQWNFSEJHUng2aXZ1anlqOXNQK0NUMy9CS0x4SCsyZDRraCtNSHhkaG0wejRZNlhQOEFNM0tTNnZMR2N0Ylc1NmlJZEpaUjArNnZ6WksvWVgvQlhiL2dqcFllQWJHNy9hWi9aQzBueXRGdDR6SnJmaDIyQmI3S3FLTTNkb3ZKTVhHWll4OTM3eThaQS9WYi9na2wvd0FGSXZoUCsxbDhKTk8rQzB0blkrRmZISGhXeGpnazBhMVJZTFc1dG9GQ0M0c1l4d0Y3eXhEbEdPZVZPYStxUDI3djIzdmhKK3c1OEk1UEhueERrRjdxdCtza09qNlBHUjUxOU9GNUhmWkNtUVpKQ01BY0RMRUEvd0NjMmFjWDhjMGVQWTRlbFJhcytXTkg3TW9ONzM2dHJYbjZlaWFQMzNEWlRrODhsZFNVMWExM1Bxbi9BTURhM1UvemphSzduNG1lTjVmaVY4UXRhK0lOeHA5cHBVbXRYczE2MXBZUmlHMmhNemwvTGlqSENvdWNBVncxZjZLd2NuQk9hcyszWS9CWkpLVFVYZEg3bGY4QUJBbjQzM0h3NS9iSm0rRjEzY2JMRHgzcGsxcDVaUEJ2TFFmYUlEanB1MnJLby8zcS90Vk53VmZJNmprR3Y4MFA5bjc0bmFsOEYvamQ0UitMR2xPWTV2RDJyMmw3dUJ4bElwVk1pL1JrM0tmWTEvcE8ydXFXdXEya09wMlRob2JtTkpveU9jcElvWlRuNkd2OHh2Ry9KbFJ6ekRadkJhVllXZjhBaWcvOG12dVA2UjRNeGpuZ2FtRmIxaTdyMGY4QXdVeitDei9nclA4QUJXMStCZjdkL2pYUmRLZ0Z2cDJ1ekpydG1pakNoTlFIbVNiZllUQ1FmaGl2elpuNml2NmZQK0RpMzRYd21UNGNmRzJ6Z0FmL0FFdlJMcVVEbGdOdHhiaGo3Wmx4WDh3VTNiNlYvY25BMmFQT09FOEZqWnU4dVZSZnJIM1g5OXJuNHJuZUdXRXpTdFNXMTdyMGVwN1AremQ4WmRZL1o3K1BIaFQ0MDZHekxONGQxS0c3WUwxZUlOdG1qK2p4RmxQMXIvUjUwYnhQcFhpVFJiTHhOb1U0bnNkUnQ0cnEza1hvOFV5QjBZZXhVaXY4eG12N3RQOEFna3o4WVI4WHYyRWZCVjFQS1piencvRkxvZDF1T1NHc25LeDUrc0RSbXY1Mzhhc21qWHdPRnptQzk2RGNINlMxWDNOUDd6N1RoUEV1TmFwaFc5MWRlcVB2SDQ0L0Rmdzk4ZFBoQjRsK0RuaWxCTFllSk5QbnNaTS93TkloOHVRSHNZMzJ1RDZpdjg0THh2NFMxbndENHoxYndONGlpTUYvbzE1TlpYRWJEQldXQnpHNHdmZGEvd0JLZDdnYmNBMS9FNS93V3ArRVAvQ3Mvd0J1SFZ2RWxuRDVkbDR4czdmV0kyQXdwbFlHRzR4NytaRVdQKzk3MThoNEw1bkxENDdFNUpOKzdOYzYvd0FVZEg5NmErNDlMaXZEODlLbmk0cloyZnAvWDVuNUowVVVWL29nZmg0VitzZi9BQVFvL3dDVXdYN1BIL1k1Mkg4MnI4bksvV1AvQUlJVWY4cGd2MmVQK3h6c1A1dFFKN0gvMWY1YVArQzZ2L0tZSDlvai9zZE5RLzhBUWhYNVBWK3NQL0JkWC9sTUQrMFIvd0JqcHFIL0FLRUsvSjZnM1FVVVVVREpVa0tqYml2NjlmOEFnZ2w4UElJZjJTOWM4WHZIbVhWL0VrNjVQZExhQ0ZCK0dXTmZ5RERnNXIrNXovZ2g5NE04UWVHZjJBL0QwbmlDMWUxT3E2bGZhaGJCeGd5VzBzb1dPUUQrNjIwa1o2akI3aXY1aDhYTVI3RGhDVUUvaW5CZXU3L1ErMnlDUE5qMUxzbWZzZDRIOEtvQ2piQXYwcjduK0d2aCtPSm84cmc1Ny9Xdm16d2JiZnZWWUE0R0srWVArQ292L0JVRHdiL3dUUi9aN092NmY1T28vRVR4SkhKYitHdExjZzRrQzRhOXVFNi9ab0NlUi9HK0VIVWtmd3Z3M2c4VG1XS3A0UEN4dktUdC93QUgwWFUvUnNmVmpSZzVUWjVKL3dBRjN2OEFndFJwMzdBbncwbC9aZjhBMmE3K09YNHcrSkxYL1NMcU1oLytFZnNwaHhPdzZDOG1VLzZPcCs0UDNoSDNRZjhBT0oxTFZOUzFpL24xWFZyaVM2dXJtUnBwcHBuTHlTU09kek83TVNXWmlTU1NjazEwM3hIK0kzamo0djhBajNWL2loOFM5VG4xblg5ZXVwTDIvdmJsdDBzODhyYm5aajllQUJ3QmdBQURGY1ZYK3FXUjVMaHNqd1N3OUZYay9pZmQvd0NYWS9ENjlhVmFwek1LS0tLKzBPTUsreXYrQ2ZIN0xtcWZ0bWZ0bC9ENzluT3dpYVMzOFFhdEVOUVpjL3U5UGd6UGVPU09tSUVmQjljVjhhMS9YZjhBOEdqSDdQOEFaK0xQMmsvaVgrMGZyRUcrUHdkb2NHbFdVakRLcmM2dEt6U0VISDNoRGJzUG8xZlBadGluZ3N1clltTzZXbnE5RitKdlNqelZJeFA3WXJiNGVhVG9tbFd1Z2FOYkpaMkZqQkhiVzF1Z0NwSERFb1NORlVjQlZVQUFDdndLL3dDRGpINDkydjdPbi9CUExVL0FlaXplVHJYeEp2b2RCaENIREMwR2JpOWJqbmFZNHhHZlh6Sy9wRTFkNG9rWWppdjRGLzhBZzY1K05UK0pmMmwvaHo4Q3JhWE1YaG5RSmRVblFIZ1Q2bk9WWEk5Ukhiajg2L2l6aHZBckc4UzBJeVdrYnlmeTEvT3graVlpbzZlQmxKZGRQdlA1U0ZibmRTc2NuTk5vcis5RDgwQ2lpdnVqOWdqL0FJSjhmSDcvQUlLSGZGNWZoZDhGYlJJcmExQ3k2cHJGMEdGbHA4Qk9OOHJLQ1dkdVJIRXZ6T2VtQUNSeTFxMUxEMHBWcThyUlc3WnBDRXFrbENDdXo1UCtIM2o3eGo4TFBGMm1mRVg0ZmFsTnBHdGFQT2x6WjNkdTJ5U0tTTTVCQjdnOUNEd1JrRUVFMTZMKzBaKzB4OFkvMnNmaWZjL0ZqNDM2czJxNnRjS3NTNEFqaGdpUVlXT0NKZmxqUWRjS09TU1Rrbk5mNkF2N0xuL0JDMzlpSDlqZlFyWFVOVTBLUHgvNHNqUWVkck92UkxNb2tISk52WnR1Z2hYUFE0WjhmeDAvOXFqOWdMOWovd0RhTDA2VFIvaVg0RzB6emlwV0src0lWc3IyRTQ0S1RRQlNjZjNXM0w2aXY1cHpIeEV5SEE1bEN0UEN5bGE4ZmFXWE1rOTdKNjIrYTlEOUN3K1JZMnRoM0dOUksvMmRiZjE4ai9OOWZHZUtaWDY4L3dEQlJmOEE0SlBmRVA4QVl4YVg0aytBN3FUeFI4UHBKZG4yd3BpNnNDNXdxWGlMOHUwazRXWmZsSjRJVTRCL0lhdjZDeTNOTUJuT0VqanN1cUtjSDFYNU5icCtUUGlNVGhxMkVxdWpYalpva0VoQ0ZNZGEvd0JCdi9nbno4U3IzNG0vc1UvRFR4aGZTbVc1azBPM3Rwbkp5V2t0QWJaaVQ2bnk4bjNyL1BncisyWC9BSUl2ZUtuMVg5Z0x3elpFNU9uWDJwV3BIcGk1YVFmK095Q3Y1Zzhac0pHdHc1UXhMV3NLaSs1eGwrcVIra2NJVm5UekNjT2pqK1RSdmY4QUJhL3dIRjQ5L1lFMS9WQW02NDhOWDFqcWtUWTVBV1h5Sk1lbVVtYjhxL2lCbC9oejF4WCtnNyszSjRlWHhwK3hqOFR2RDdLQ1pmRGwvSXVSa0JvWWpNRCtCVE5mNTd4TzQ1cS9CcXRPWERkYkRTK3hVZHZScFA4QU1PTG9SV1lRcXJySDhtSlg5V0gvQUFiditNcE5WK0dIeEYrR3p5Wk9tNmxaNmhHaFBSYnFKb21JN2RZUlg4cDlmMFBmOEc0WGlGMC9hdThZK0FkeEM2eDRaYVlEc1h0THFFamoxMnlOK0dhL1d1UGNBc3g0VnhWRHFrcEwvdDFwL2tmSjVKVzlobWRLZnkvQS9yREdreUhuYng5Sy9uSS80T0gvQUlYdko4T3ZoMzhWMGg1c0wrNzBtU1RIUmJtTVR4ZysyNkY4ZTVyK3JxMzhINHhnWnI4anYrQzdId2hYeEYvd1RkOFc2d0lkMHZoNiswM1UwYkhLN2JoWUhQOEEzeE0yYS9oL2dqQjFjdTRud21KV2l2WitrazErcCt4WnZValh5K3JUZmEvM2FuOEJsRkZGZjZnSDg1Qlg2eC84RUtQK1V3WDdQSC9ZNTJIODJyOG5LL1dQL2doUi93QXBndjJlUCt4enNQNXRRSjdILzliK1dqL2d1ci95bUIvYUkvN0hUVVAvQUVJVitUMWZyRC93WFYvNVRBL3RFZjhBWTZhaC93Q2hDdnllb04wRkZGRkF6NlQvQUdRdjJlZGIvYXAvYU84S2ZBdlJjb05idlZXNm1BSjhtMGkvZVhNdkg5MkpXeDZuQTcxL28vZUNmQmVpK0RQRDJuZUR2RFZ1dHJwdWxXOFZuYXdvTUxIREFvUkZHUFJRQlg4eW4vQnQ3K3pmYTNzbmpqOXFQWGJRdTl1VThQYVZLd3dGTGhaN3hrOVNWOHBNanBrajFyK3NyVE5MTE1ISU9hL3k4OFg4K2xtSEVNY21vdjNLQzEveHkxZjNLeSs4L2JlSDhHcVdEZUpudkw4a2Q5NEgwd1BMSEdlcnNCWCthZjhBOEZRdmpuOFFmajMrM2Q4U2ZGSHhCMU45U2ZUTmN2ZElzRlBFZHRZMk03d3dRUkwwVlZWZWVPV0pZNUpKci9UbThFNmVJWjRwamtiV0J6K05mNWJ2L0JRanczTjRSL2JyK01IaDJkUExhMThZYXd1M3BqTjNJdy9RMSttZURsS0gxbkZUa3ZlVVZiNzlmMFBEeitUOW5DM2MrUGFLS0svdmMvTGdvb29vQUsvdjMvNE5JdEl0ZEcvWTIrSi9pbmJpWFV2RjBjQmJIVkxheGpJSDRHVmorTmZ3RVYvZkgvd2E0YTBkTi9ZSDhYd0E0M2VNcmtuL0FNQXJXdnlQamV2OVg0ZnFWUE9LL0U5N0xhWHRzWEdCL1VGNGoxOURsUWVLL3dBMGIvZzRPOFdYWGlyL0FJS2wrT2x1R3l1bTJtbFdVWS91ckhaUk5qL3ZweWZ4ci9STDFmWGZPWnZtNjU2OFYvbkNmOEYxclNlUC9ncDk4UlpyakFOei9aMHluMVZyR0hIOHEvbjd3NXJ4cjhRMVgvMDdmL3BVVDdiT3FQc3NGRkx2K2pQeURvcFdHMDRwSy90MC9LelYwTFJOVjhUYTNaK0hOQ2hhNHZkUW5qdHJlSmVXa2xsWUlpajNMRUN2OVhiL0FJSlhmc0RlRHYyRi93Qmwvd0FQL0JqdzdiUlBxNWlTODErK1JmbXZkVGxVR2R5eEFKU00vdTRoMlJSM0pyL09hLzRJK2ZEelMvaWwvd0FGTi9neDRPMW1OWmJaL0VVVjI2UDkxdnNNY2wyQWZZbUVDdjhBWFgrRmZoenpJeTBnd0ZYUDFOZmtYRWthdU14TkRMNC9EOFQ4K2krN1UrbndFbzBhYzY3MzJQdy8vd0NDeHY3ZXZnWC9BSUp4ZnM5UDhRTlVoajFIeFRycnRaZUhkS1luRnhkQmR6eXlrWUt3UXFRMGhHQ2NxbzVhdndGLzRKZC84Rlp2RVg3WTA5LzhHUGo4MXRENDd0RWt2TEs3dDBFRVdvMndZczZDSWNMTkFEMFhoazU2cWMvTlAvQjNUNDQ4VmFqL0FNRkhmRGZ3MjFKblhSdkQvZzZ6bnNJejkweVgxemNOY1NBZXBNYUllL3lmU3Y1OS93QmkzeFByWGd2OXJmNGIrSWZEck10MG5pR3dpQVU4c2s4eXhTS2ZZbzdBajByNVBNT0M4dHh1UVY0VklMMnJUa3BkbXRsNmQvWHlWdlhvNXZpS1dPaEtEMDJhNy84QUJQNysvR21tZUgvR2ZoM1VQQjNpNjBqMURTOVRna3RydTJtWGNrc1VpbFhSaDZFR3Y0RHYyMnYyY2JuOWxmOEFhUzhSZkNOZDdhZEJLTG5USlhPV2tzYmo1NENUM0tqNUcvMmxOZjNvYW5xTWlTU0F2bkJQU3Y1WS93RGd2TG8xckY4WWZBbmlpTVludnRJdUxlVStxMjg0Wk0rdit0SXIrZFBDbk1NUmhjK25sbC9jcXhidC9lanFuOTEwZmRjUzBJVk1Fc1I5cUxYM00vQnl2N0N2K0NIYzkxYmZzVEVYSitSdkVXb3RIN0xzdHgvNkVHcitQV3Y3UGY4QWdrMzRlbjhIL3NQZUVJTGhTajZrOTVxQkhjaWU0ZmFmKytGRmZ2Zml4T1ArcXlwUGVWU052bGRueG5ERjFtTGt1a1graCtrL3huZ3Q5VitCUGpheXVzbU9mdy9xaU1BY0hEV2tvTmY1elE2Q3Y5Q1Q5cER4VkY0Wi9aZytJdmlDWnZMVzA4TmFvNGZPTUUyc2lxYyt1U01WL251OXE4SHdpcE9sbFdLYjZ5WDVIbzhWVDU4UlM5SCtZbGZ2Ri93YmtTTzMvQlN6UzlNUVpXKzhQNnZDdzlRSTBrSDZxSy9CMnY2RS93RGcyUDBCOWQvNEtsNlE0VWxMTHc1ck03RURvREVrWS9WOFYvUzJiVTFXeXl2U2ZXTC9BQ1B6bkNUNU1UQ2ZabitnZHAzZ1ptMjRqSFBwL3dEcXI0US80SzhmREFhai93QUV4UGpjanhiL0FMTjRZdWJvWUdjRzJaSmdmdzJWKzF2aC93QUpyS0ZDSUFwUHBtdmkzL2dyeDRidGRJLzRKWC90QmFsS05pUitCdFdHN0J4dWFFcW8vRWtWK0E1ZGtVWVlpbFdpdG1uK0o5eGlNZnpVNVFiM1IvajVVVWdPUlMxL1Q1K2JoWDZ4L3dEQkNqL2xNRit6eC8yT2RoL05xL0p5djFqL0FPQ0ZIL0tZTDluai9zYzdEK2JVQ2V4Ly85ZitXai9ndXIveW1CL2FJLzdIVFVQL0FFSVYrVDFmckQvd1hWLzVUQS90RWY4QVk2YWgvd0NoQ3Z5ZW9Od29vcjA3NEtlQnBQaWQ4WXZDbnczaVV1ZGYxZXkwL2FPcEZ6T2taL1JxeHFUalNweXF6MlN2OXhjWXVUVVYxUDhBUXY4QStDVVB3SFg0R2ZzR2ZEandmYzIvMmU4dmRNWFdMMVNNTWJqVWo5cE83dmtLNkw5QUJYdG54US9haTBiNFlmdGxmQ0w5bCs2TVltK0kxdHJNems0M0o5aWhWN2JIcDVraXlLUFg4Syt2UERtalcrajZiYjZUYUlxUldzYVFvcWpBVlkxQ0tBUFFBVi9FZC93V0svYTI4VWZETC9nczFwSHhKOFBTczdmQ1U2SkhieForVWlNQzh1SStPZ2w4OWtiMk5mNU5jSzVQTGpYaVhHNGpGTDRvMVo2L3pTdW8vYzVKL0kvb2JIMTFsbUNwUWgwY1Y4bHYrUi9mSjRhdERHZ1hPYzEvblEvOEhEUHdWbCtEdi9CVWp4eHFFVVpTeThaUVdQaUczT01LZnRVQ3h6NDlmMzhVbWZldjlGejRaZUx2RC94QjhGYVY4UVBDa3kzR202NVoyOS9hU3FjaDRMbU5aWXlNZXFzSy9tcC80T21mMlA3ajRrZkFId24rMkQ0UHNubnYvQVZ3Mmw2eThTa24rekw1Z1lwWHgvRERjamJuc0plZWxmcWZoempsbFBFTWNIV2RsVVRnL3dERjAvRlcrWjgzbkZEMitEZFNtdHRma2Z3ZjBVVVYvb3dmallVVVVVQUZmMjQvOEd4WGl4SlAyVFBpQjRZVnZuc3ZGS1NrZWkzRm5IZy9pWXpYOFIxZjFRZjhHeVh4UGpzZkYzeFYrRU54S0ZON1o2ZnJFS0U5ZnMwa2tFcEE5aE1tYS9HUEVDaktyd3JpWlIrenl2OEE4bVI5ZGtVbEhNNmFmVzYvQS9yL0FML1ZHenkxZncwZjhIRy93M3VQRFA3Yk9qZkV0RUF0ZkZuaDYyWU1PODlqSTl2SUNmVUo1ZGYyd1gxM0YwcitlUDhBNE9GL2dOTDhTdjJXdEgrTmVqeGI3endGcVg3L0FBTXQ5aHY4UlNINkpNc1JQc1NlMWZ4eDRmWmtzSHhQUjlvOUtpY1B2Mi9GSS9XTTh3cnJaZE54V3NkZnUzL0EvaTBZN2pta29vci9BRXVQNTZQdW4vZ21UOGFkTy9aNS93Q0NnWHdqK01Hc3lDS3gwbnhKWnJkdVRnTGJYTGZacG1KOUJIS3hOZjdPSHdmdDRSWU0yVllCR0lJT2MvU3Y4S2NFZzVCd1JYK29aL3diN2Y4QUJYUFNQMndmMlI3SDRiK09kUlEvRWY0ZTJjT202dkRMSVBPdkxXSlJIYmFndWNGaElnQ1NudElEbjd3cjVUSHdqU3F3eHNsb3RHZWxSazNUZEZkVDgvZitEdWo5aDNXUGlwNFE4TmZ0cWZEMjBOMWZlQlkzMHZYNDRseTUwdWFUekliZzRISzI4ek1IOUZrejBVMS9MZC93UjcvWmoxWDR4ZnRLV3Z4YzFXQmw4TytBMkY1Skt5L0pMZmtIN05DcDZaVS92VzlBbzlSWCtrZCswZjR3MG54anBsN29tdHh4WGRuZXhQRFBCTUE2U1J5QXE2T3JaQlZnU0NDTUVWK0l2aEw0TS9DMzRDK0ZvL2h6OEhkSGcwUFJMZVdhWkxhREpIbVRNV2RtWmlXWWs4QWtuQUFBNEFyK2FPSmVOL3FlV1lqTGNNdmZsb3Bkb3ZmNXBiZXZrZm91QXlaMWEwTVRVZWkxYTgxc1E2aGZnbCs1elg4cy93RHdXNjhmYWY0aytQOEE0WjhEMnJLNzZCbzVlWUE1S3lYa3BiYWYrQUlweDcxL1JwOGUvaS80TCtBZncwMWI0citQYmdRYWRwY1pjZ0VCNXBEeEhER0QxZVJ2bFVmajBCcitNWFZORStQbjdhM3hwMXp4NzRXMEM4MWpVdGN2WHVKUEpRbUNCR09JMGVac1Jvc2FBS0N6RGdWOEQ0WVpiYk1LdWZZaDh0S21tdVo2SnllK3I3TGYxUjdYRVdJdlFXQ3BxOHBhMjhsL3dUeC80Vi9EVHhEOFh2aVBvM3d5OEp3R2UvMXE2anRvd296dERINTNiMFZGeXpIMEZmM1NmRGZ3MW92dzY4R2FQNEI4T3FFc2RFczRiS0FmN0VDQkFUN25HVDdtdnkyL1lRL1lTMHI5bG15ZngvNDRtaTFIeHJmUmVVWGk1aHNZbTVlS0VuN3p0L0hKZ2NjRGpKUDZZMldxL3ZRU3hKcmo4UWVJcU9lNDZuZzhDNzBxZDlla3BQZHJ5V3krWjBaSGwwOEZSbFdycTBwZE95UG0zL2dxcDhXclg0ZGZzSWVLYk5wUWwxNG5hMzBhM1h1L255YjVmeWlqYzEvRjNYN0cvd0RCWUQ5cVMzK0xYeFUwNzRJZUZyaFp0SDhGZVo5cGREbFpkUm00a0hwKzVRQ1AvZUxWK09WZjFQd0hsYzhzNGRwKzJWcFQ5NXIxMi9EWDVuNW5uZUtXSngwdVY2TFFLL3JWL3dDRFJYNFVYUGlEOXNINGpmR0tTRW0yOE4rRjAwOVpDRHQ4L1VydU5ndWVtZkx0blAwcitTcXY5RXYvQUlOWnZnRmUvQm45aHpVUGk5cnNYazNueEsxbVMraERmZU5oWWo3TEFUeDBlUVRNdnNRZTlmb21hVm8wY0krYnJvZUJobzgxVkg5ZzNoRzB0M1ZNR3Z5dy93Q0Rqbnh0cG53dS93Q0NMWHhxMUNXVlk1TlkwK3kwZUhKd1hlL3ZyZUlxQjNKUXNmb0svVEh3aHFzVWNhK24xOWEvbFQvNFBMLzJqdjhBaEdQMkpQaHAremRwc3dXNDhiZUpuMU81ano4eldtajI3WTQ2NE05ekdjK3ExellCd2tsWXF2ekoyWi9tOFVVVVY5VWVjRmZySC93UW8vNVRCZnM4ZjlqbllmemF2eWNyOVkvK0NGSC9BQ21DL1o0LzdIT3cvbTFBbnNmLzBQNWFQK0M2di9LWUg5b2ovc2ROUS84QVFoWDVQVitzUC9CZFgvbE1EKzBSL3dCanBxSC9BS0VLL0o2ZzNXd1YralAvQUFTUDhGdytQZjhBZ3BGOEl0RHVGM0pEcmkzNUJ6ai9BRUNLUzdHY2Y3VVFyODVxL1hmL0FJSVVSckovd1ZBK0hJWVp3TlRJK28wKzRyNC9pR3BLamtPTnF4M1ZPZjhBNlN6MHNHazhYU1Q3cjh6L0FFVnRNdC9rSmIxci9OMS80TFJpNlgvZ3AvOEFGOWJycU5XajIvN24yV0haL3dDTzRyL1Nnc2JZcW0zdVRYK2ZkL3djVC9ESzg4QmY4Rkt0YThSeVFsTGZ4Ym8rbTZyRStNSzVFWDJXVEI3a1BBYzEvR1hoTFNoaDgwcUwrYW0vd2FQMGZpQ281MGt1elA2R1ArRGFqOXVLeCtOWDdNTnoreVg0d3ZDM2lmNGFrdllpUnN0UG90dzVNZTNQWDdOS1dqSTdJWTYvcEorSVBnUHdoOFYvaDNyWHd1K0lOa21vNkg0Z3NwdFB2N2FUN3NzRTZGSFUrK0R3ZXh3UlgrVGoreHArMWo4Ui93QmlqOW96dzMrMFQ4TDVEOXUwT2NmYUxWbUt4WHRuSmhiaTFseC9CS25ISU8xc01PUUsvd0JTYjlsMzlxSDRVZnRmZkFyUlBqNzhHcjViM1J0YmhEYk1qemJXZFJpVzJuVWZjbGliS3NEOVJrRUd1SHhJeUt0aytaZjIxaEZhblVkN3I3TTkzNlgzWHo3SHBaRmlvNHVsOVdxYngvRkgrYTEvd1ZBLzRKMC9FZjhBNEp6L0FMUlY3OE90Y2ltdlBDV3F5U1hQaHJXR0dVdTdQZHhHN0FCUmNRNUNTcHh6aGdOckN2elpQSEZmNjB2N1dQN01Id1MvYkgrRVYvOEFCVDQ5YU1tcmFSZUF0RXd3bHhhVGdZUzR0cGNFeHlwbmdqZ2poZ1ZKRmZ3YWZ0Ly9BUEJCZjlxdjlrblV0UThaL0NHMG0rSkhnTkdhU083MDZNdnFOcEYxQXZMTk10OHZReVJCbFBVN2VsZnVYQnZpRmwrZFVJWUhOSnFHSVdtdWluNXA3SjkxOTNsOHhtdVJWOExKMXNNdWFIbHVqOEphS211YmU0czdoN083amFLV0ppcm80S3NyRGdnZzhnajBOUTEvVFBvZm5nVitydjhBd1JYK09WcjhEdjhBZ29KNFJsMVdYeWJEeFNzM2grZGljS0d2VnhBVC93QnQxakh0bXZ5aXJYOFA2NXF2aGZYYkx4TG9jcGd2ZE9uanViZVJlcVN3c0hSaDlHQU5lSm1XQ2htT1gxc0JVMm5GeCs5Vy9BN01QV2VIcndycjdMVCs0LzFLOVFuMmc4MTRyOFd2QXZobjR2OEF3NzF6NFYrTm9CYzZSNGdzNXJHNmo5WTVrS2tqMFpTZHluc1FEWG0vN01YN1Fta2Z0TmZzNmVFdmpmcEJWZjdlMCtPVzRqVTU4cTZUOTNjeGY4QWxWZ1BiRmVyWHVvcWlzdnJ4WCtSVlNsaU11eGtxVW00enB5dDZOUDhBelA2MWk2ZGVpcHJXTWwrRFA4NGI5bzM0RmVMdjJhdmpYNGgrQ3ZqYU1yZTZGZHZDc244TTBCTzZHWmZWWll5ckQ2NDZpdkVxL3N4LzRLdi9BUEJQTzkvYkEwRFRQaVA4SW9iZVB4M28yTFpoTTZ3cGUyVEVueTNrUEFlRmlXakxkaXkrbGZtdjhHLytDRUhqSzdrajFEOW9MeGZiYVhDUUNiUFJrTnpNZlVOTktFalQ4RmF2OUc4cTQ4eVN2azlMRzVoWFVLbHJTanJmbVc5a3RiUGRIODlZcklNZERHU280ZURjZWo2VzlUK2ZsSTNkeEdnSlpqZ0Fja2s5aFg3ei93REJJLzhBWWgvYlIwYjQ3ZUgvQU5wYnc1cWMzd3kwblNwQTczbDNIdXVMKzFmSG0yeVdUNDh5S1ZlR2FYYW80WmNzQlg3UC9BajlnLzhBWlMvWnNTSzUrSC9ocUs1MVdMNXY3VTFJQzd2Tnc3cTdqYkgvQU5zMVd2cXFYV1h0OHNqSG5pdnkzT3ZFeU5hRXNObEZIUjZjMC8wai9uOXg5Vmd1R0pRYXE0dWVxNkwvQURQdEh4VjhUMzFZdVhmSU9lK2V0ZUE2ek1MdVV1dkFyODIvMm9QK0NqUHdLL1pUc0piUHhIZmYyMzRrS0h5TkZzV0RUNzhmS1oyenRnVFBkdm14MFUxK04vaFgvZ3ZCKzBCcDNpUzZ2UEdYaFBSZFYwdWFVdERhd05MYlN3eGs4SUo4eWJpQi9FeWMxK0UwdUVPS2VJNkx4MkhvMmowNW55ODNwZmYxMFhtZlZWc3p5N0ExRlJxVDE4dGJlcC9TL3dDS3RCMGJXN1NTeDEyMGd2b01odkt1STBsVEk2SGE0SXlPM0ZlVVhlbjJHandDeTBpM2l0TGNEaUtGRmpUci9kVUFmcFg1WjZYL0FNRjB2MmU5WXNsYnhONFIxM1RyZ2o1bGhhM3VVejdNWGpKSDFBcmd2R3YvQUFXbStCSnRKRzhLZUY5YXZaOGZJdHdZSUVKN2JtRHlFRDZBMW5RNEo0dGkvcThzSkszcXJmZmV3UE44cXR6cXF2dWQvd0FqOVROUXZmTGJIZXZ5cy9iZi93Q0NnMmlmQnZSN3o0YS9DUzhTOThXM1NORkxQRVEwV25CaGdzVDBNK1B1ci9DZVQyQi9NdjQ3L3dEQlRENCsvR08wbTBIdytZZkNlbHovQUN1bW5zeHVIVS93dGNOaHNldXdMbXZ6MmsvZXNYbFlzeEpKSk9TU2VwSjlhL3BIaHZ3N2VHcXh4bWVOTnJWUVdxK2I2K2krOCtEekhQNDFJdWxncjY5ZjhpQzR1Ymk4dUh1N3Qya2xsWXU3c1N6TXhPU1NUeVNUeVRVTk9jQU1RS2ZERE5jVEpCYm8wa2pzRlZWQkpaaWNBQURra25vSy9xMnlXeCtWbnVYN012d0E4WS90UmZIYnd6OEN2QTBUUGZlSWIxTGRwRlhjSUlBZDA4Nzlna1VZWnlUNlYvcXUvczErRVBDZndZK0dmaDM0VCtCNFJiNlI0YnNMZlRyUk8vazI4WWpCYkhWbXhsajNKSnIrWHovZ2lyK3dXUDJXZkJjdnh2OEFpdGFyRjQ1OFV3S3NVTGpMYWRZTmh4Q1FmdXpTbkRTK2dBWHFHcitsL3dBRGE1R2hqQ05tdjVQNGg0bHA0M00xaGNMSzlPbnBmdkxxL1JiSDNlQ3drcWRMbXFMVm42UGVFL0VETnRqSGZBci9BRFV2K0RtNzlzdGYycS8rQ2xlcStCL0Q5K0x6dzU4S2JOUERObUkyM3hHOFJqTHFNaWtjYnZ0RGVVMy9BRnlGZjJZLzhGSHYrQ2czaC84QVlEL1k0OFNmR3RwbzM4UlhFTGFaNGN0V1licDlVdUVZUW5ibkpTRG1hVEg4SzQ3aXY4c0hYZFkxVHhCck4zNGcxeWQ3cTl2NTVMaTRta09Ya2xsWXU3c2U1WmlTYS9ZZUdaVHhGQjRtVzJ5UEZ4NmpCcUNNdWlpaXYxSStlQ3Yxai80SVVmOEFLWUw5bmovc2M3RCtiVitUbGZySC93QUVLUDhBbE1GK3p4LzJPZGgvTnFCUFkvL1IvbG8vNExxLzhwZ2YyaVAreDAxRC93QkNGZms5WDZ3LzhGMWYrVXdQN1JIL0FHT21vZjhBb1FyOG5xRGNLL1VmL2dpeDRydC9DSC9CVC80Ulh0MndXTzkxV1hUems0RzY5dFpyZEIrTHV0Zmx4WHRmN05ueEovNFU1KzBONEcrTEpiWXZoclh0TzFKbTlFdHJsSkcvOGRVMTRlYVlaNHpMY1JoRXZqaEpmZW1qcm9UOW5XaFBzMGY2MnVuNkZKSXVkb3g2MS9MSi93QUhUZjdLOS9yM3dPOEJmdFZhSGJHUi9DZDlKb21wdW95VXROUS9lVzd0L3NyT2hYMk1nOWEvcis4SWFmWmE3WndhbllNcjI5ekVrOFREa01zZ0RLUmpqQkJyelA4QWF6L1pNOEYvdGFmczNlTVAyYy9IT0YwL3hicHMxbDV3WExXOHhHNkM0WFBHNkdaVWtIKzdYK2RYQ2VQL0FMSnh0REZ6Mmk3UDBlalAwek1JZTJVcWE2N0grT1FLL1ZQL0FJSmEvd0RCVTM0c2Y4RTJmaWxMZmFha211ZUJOZWtqWFh0Qlo4TElGNEZ6YkVuYkhkUnJ3cDZPUGxmakJYNEcrUEh3VStJUDdPUHhrOFMvQXY0cDJUMkhpRHd0ZnphZmV3c0NQbmliQWRjOVVrWERvM1JsWUVjR3ZKYS8wVnhtRHdXYjRHV0Z4VVZPbk5iZEduczErYWFQeldqVnE0V3NxdE4ya2ovV00vWngvYXQrQm43WVB3dnMvakI4QWRlaDFyU2JwQjVpZ2hibTBsL2lodW9TZDBNcTkxYmc5VkpHRFhyMTNkTkMyOEhuMUZmNVRQN04zN1ZYeCsvWkg4ZngvRXI5bjN4TGRlSHRUQUNUQ0Z0MEZ6R0RueTdpQnN4eW9mUjFPTzJEelg5WEg3SlgvQnkzOE5QR0ZyYStGZjJ5ZkRzdmhyVUFvVjliMFpHdWJHUnY3MHRxU1pvY24rNFpCN0FWL25oeE40VjV4bDFXV0p5SmUycGIyKzNIeXQ5cjVhK1IrKzVaeEpnOFFsU3hudVM3OUgvbDgvdlAyNi9hSy9ZRS9ZeS9hY25sMVA0MmZEelNOV3Y1UVZOL0hGOWt2Znh1Yll4eUgvZ1RHdnlLK0kvL0FBYmlmc1ErSTdtYSs4QzY5NG04TWh6bFlFdVlMeUZQWmZQaTh6SDFrSjk2L1lENFVmdHEvc3FmdEMyUXZmZzU0LzBQV3kyTXd4WGNhWEM1SFJyZVVwTXA5aWxlMjNkMFNtNk1iZ1JrRWNqbXZ5WEM4UmNXNUMvcTBjUlVwMit6Sy84QTZUTC9BQ1B1NVpibE9QWHRKUWpMelgrYVA1YzliLzROcWZobEN4YlIvaXBxU0tEd0p0T2hjNDl5c3EveXJsaC93YnFmQ2pUR0g5ci9BQlAxU2M5eERZUUorUmFScS9wODFTNWNRdVNEelh6ejR2MUtlQlpHT2NEc0srN29lSVBHRlgzWGkzLzRESC9JOHVYRG1UeC81Yy9pL3dETStMLzJRLzJZZkMvN0QvdzN2ZmhWNEo4UzZucm1tM2QyYjBMcVhsWWdsWlFzbmtpSlZ3cjdRU0NUeU0rdGZRbDc0MmpKYkw4LzU5NitlL2lMOFd2REhocEh1UEVPcjJkZ2k1TzY0bmppQXg3dXdyNWo4TGZ0Vi9CMzRpZUtwZkJ2Z1h4VnAycmFuR3JTbTN0cDFkaXFuQktrY05qdUFTUjNyR3BoY3p6U3JVekhFeGxKdldVdVhUMWRsWTdvUENZV0VjTkJwZEVybjMvTjRzRTNCYjh4V1hOcllremh4aysxZlBOdjRua2R2bWJLa1Z0Mit1RjJ3ckVWNGtzUHl1eDZQS3VoNGQrMEovd1VJL1pyL1oybW0wbnhscnEzK3N3QWc2WHBvKzBYS3NQNFpNRUpFZloyQjlxL0JQOEFhVy80SzMvSGo0d3d6ZUh2aGVuL0FBaGVqT3pMdnQzMzM4cUhqRFQ0SGw4ZFJHQWY5bzErei83VHY3RXZ3Ry9haXRYMUx4Tlovd0JsK0lkbTJMV0xKUWsvSFFUTDkyWmY5L25IUmhYNEVmSGovZ21qKzBkOEhMaWU4MEN4L3dDRXQwWk1zdDFwaWxwUW8vNTZXM01xa2Q5b1llOWYxTndYUjRMYWhPdC9IWC9QeTFyL0FOMzdQcGZVL0lNOWVlS1RqU1g3dis3ZS93QStwK2ZkemQzVi9kUGUzMGp6enlzV2VTUWxtWmoxSlk4a24zcXUvd0I0MWJ2YkMvMHE4YXkxT0NTM21qT0dqbFVvNEk3Rld3UlZSeUdZa1YvWWlhdFpINGk3Mzk0YlJSUmoxcGlDaXV1OEkrQWZHL2o3VUYwdndWcE4zcXR3M0FTMWhlVS9qdEJBSHVUaXYwTitEZjhBd1RDK0xQakNWTlErS2wzRjRZc3NnbUVZdUx0MVBYQ3FmTFEvN3pFKzFmUDQ3TmN1eTZEbmpLcWo1WDErN2M5TEQ0UEZZcVhMUWczK1gzbjV3ZUhQRFBpSHhocmR2NGI4SzJVK28zOTI0amh0N2RESkk3SG9BcWdrMS9TMy93QUU2ZjhBZ212by93QUdOUnNmalY4ZVlZZFE4VlFrUzJHbTVEd1dEZFJJNTZTVGp0ajVVUFRKNUh1djdQZjdOM3dkL1o2MDQyL3c3MHBJN3lSQWsxL1BpUzdseDF6SWZ1Zy8zVndQYXZzclROWWRBb0I2Vi9MWEVuR1dKekdqTEI1V25DRDNsOXByOUYrTFAwekJaQ3FMVlRFdTh1M1JmNW4yWjRlOFdMRHRZbmo5UWZldlliajQ1K0Z2aDE0VXZmRy9qVFVZZE0wclNZSHVicTZuWUxIRkZHTXN4UDZBZFNlQnpYNXNlTGZqTjROK0UvaFc2OGNmRUhWSWRLMHV5WGRMUE0rQVBSVkhWbmJvcXFDVDJyK1lMOXYvQVA0S1ArTlAydHI4K0FQQ0RUYVI0RHNwdDBWcVR0bHZuVW5iUGM0N0Rxa1hSZXB5M0kvT09HdUhNZG5XSlhKN3ROZkZMOUYzZjVkVHF6REVVTUZEWFdYUkRQOEFncVYvd1VSOFUvOEFCUUw0OURYN2Q1cmJ3VjRjMzJuaDZ3aytVaUppUE11WlZHZjMwNUFKL3VxRlhzYS9OaVd3dW83T0svbWhkWUptZElwQ0NGZG85dThLZWhLN2huMHlLaTByVE5RMXZWTGJSdEloYTR1N3VWSVlZa0dXZVNSZ3FxQjZra0FWK2huL0FBVUMrRTFqK3p6RjhMZmdFaksrbzZMNForMjZvNmpBYSsxRzZsa201NzdkZ1FFL3dxSy91cW5QQjVkTEQ1VFIwYlRzdktLMWIrYld2ZG41TEwydGZueEV1bHIvQURQem9sVlZJMmpGUlZQUDFGUVY5RWNBVitzZi9CQ2ovbE1GK3p4LzJPZGgvTnEvSnl2MWovNElVZjhBS1lMOW5qL3NjN0QrYlVDZXgvL1MvbG8vNExxLzhwZ2YyaVAreDAxRC93QkNGZms5WDZ3LzhGMWYrVXdQN1JIL0FHT21vZjhBb1FyOG5xRGRiQlIxNG9vb0dmNnRYL0JCZjlxR3gvYXYvd0NDYXZ3KzhWWGQwTG5XdkM5cVBER3JnbkxyY2FXRmlqTDkvd0I1YitWSUNldWEvYUc1aWhXMjNESEg2MS9uRmY4QUJyYiszeGFmczgvdFdhbit5YjQ2dWxnOFBmRllSaXdrbGJha0d0Mm9Qa0QwSDJtSXRGN3VJeFgraGhybmlmN0pwN3ZJMkd4NjEvbTV4YmcvN0J6eXZobXJSbStlSHBMVnI1TzZQMVRBWHhsR0UxdXRHZnlNL3dEQnpML3dTeWY0NGVIVy9iditBdGg1M2l2d3phQ0h4UFl3REwzK21RQTdMdEZBK2FhMVg1WDd0RmorNXovQkVJMlBJRmY2NnZ4WCtJMFVNVTZ5dUNDQ0NEeUNDT2hIZk5md2dmOEFCVzMvQUlKbFd2Z2p4WnFuN1NuN01WZ0c4TzNqdmRhdm9sc3BMV0VqSEx6MjZBYzJ6SGxrSE1aNmZKOTM5ZDhQK002YlVjaHpTVnYrZmNudC9oZi9BTGI5M1kyemZJNm5zdnIyR1YvNWwrditmM244OUJSbEdTS0ZiYm4zcWRqdVFLdk5SZVhKNlYvWTUrU2o0cmlTQjFsZ0pSMU9WWlRnajZFVjdINFgvYVMvYUc4RWhWOEgrTy9FR21LbjNWdHRTdW8xSC9BVmtBL1N2RmFLNXFsR2xWWExWaW12TlhOWTFKeGQ0U3NmVmt2N2RYN1o4dzJ5L0ZUeFN3OTlVdWYvQUl1dk9QRUg3Ulh4L3dERmJ1L2lieHhyMStaT0c4L1VibHdSOURKajlLOGFvcmpoZ2NGVGZOVG94VDhvci9JM2xpTVJKV2xVYitiTHQ3cVdvNmxKNTJvenlYRGVzamxqK1pKcWJSZGExZnc1cXR2cm1nWFV0bmVXcmlTR2VGeWtpTU9oVmh5RFdaUlhwY3NlWGx0b2MzTks5NzZuN21mc3JmOEFCVWJUN2hMZndYKzBqbUNZWVNQVzRVK1J1dysweEtQbFBySWd4NmdkYS9hand0NHEwUHhUbzBIaUh3emV3NmpZM0tob3A3ZVJaSTJCOUdVa1YvRVhYcS93ditOL3hYK0RXcERWUGhycjEzcExnNVpJcENZWDluaWJNYkE5OHJYOC93Q2Q4QTRMSFRlSXkyWHM1UHA5bC81ZkxUeVAxRExlSjYrSGlxV05qenJ2MS80Si9hT2w2NXFyTGZneUFudDM5eFg0QS9Dei9ncng0eDAxRXNQakQ0ZWgxUlFNRzcwNS9zOHZIOTZKOTBiZmdWcjdYOEgvQVBCU3o5bDN4Z0ZXOTFhNDBPWnYrV2QvYnVvSC9iU0x6RS9NMS9QR0w0T3o3QlNibFFjbDNqcitXdjRINnBRenpLOFF2ZHFwZXVuNW42RjYzOEsvaEI4VVltdHZpVDRaMHpXMWJnbTh0bzVYL0J5dTRmZ2E4aTFUL2dsMyt3YjRuVnJwL0NEMkRNU1NMTzl1WWdDZlJUSXdBK2d4V1Y0Vi9haytCR3NLcytsZU10SW1CT09idUpUejJ3ekEvcFh2R25mR3p3TGNRbHJiWE5Qa0dPTnQxRVIvNkZYd1ZTZkUrQjl6Q1Zhc1BKT1MvQTlaMHNweFB2Vll3ZnJZK1lyei9nazUrd3hha3l4YUpxRGJUOTF0Um14K1BTcjJsZnNOZnNnZUFpTG5RL0ExakxJbnpDUzhNbDJSajJuWndQd0ZlNmF2OGRQaDNwOEx5YWo0aDAyRkZ5Q1h1NFZBK3VYcndqeGIrMTcrenBvZnk2dDQxMGxCZ2tySGNMSzJQcEh1TmV0aHNYeGhpdjNWU3RXbDVYa2NkVERaTFJYTW9RWDNIcGY5bGFONGV0ZjdQOFAyY0ZoQU9CRmJ4ckVnSHBoQUJWWHpoRzNKNXI0UDhiZjhGS2YyWXRFZDEwcSt2ZGFjRWpGcGFzcTUvd0IrYnl4K1dhK092aUYvd1ZYMXU3UjdiNFllR1k3WFBTNDFHVXl0K0VjVzFSK0xHdnZjSHdybitMYWxLZzFmckxUODlUd2ErYzViUVg4UlB5V3Y1SDdpTHJGdlpRUGNYTWl4UklDek81Q3FvSFVrbkFBK3ByNGIrTzMvQUFVMStEM3dtZ2swcjRmc1BGbXRJR1hiYnVSYVJ0MC9lVDR3M1A4QURIbjZpdndYK0tuN1IveHArTXN6SHg3cnR4YzJ6SGkwalBsV3lqMEVTWVUvVTVQdlhpS3R0NHhrVis1NWR3SmhxZHA1blBtZlphTDc5MytCK2Q0dmlPcFV2RENSdDV2YytnUGp4KzBqOFhmMmovRUM2NzhUTlVhZElpZnM5bkYrN3RiY0h0SEdDUm4xWTVZOXpYZ2hod0NjMUxrams5Sy9TajloTDloTFdmMmhQRU50NCsrSTBFbGw0THRaQTJEbEpOUVpUL3E0dittZVJoNVB3SFBJL1dzWGlzdXlQQU92V3RDbkJhSmZrbDFiUGhhVkxFNWppT1NGNVNmOVhaOVQvd0RCSS84QVl5dU5hMTZIOXFYNGlXeFd4c0daZEJnbFgvWFRqS3RkWVA4QURGeUkvVnVSOTBaK012OEFncUg4UUlmSC93QzJyNHFhQ1FTeGFOOW4wcEdCeU0yMFlFZ0gwa0xBKythL3FNK0lIanZ3aCt6L0FQQkRXUEhseEZGWTZUNFkwOW5oZ2lVSWc4dGRzTUtLTUFibjJvb0hyWDhRWGlMeERxWGl2eExmK0t0YmtNdDNxVnpMZFR1ZVMwa3psM1A0a212d0hndkdZemlUUHNaeEhpVmFFVjdPQzZKWHUvblpLL216N1RONkZMTHNKU3dGUFZ2VnZ2MC9yME1tZnFLZ3FXVmxZamFjMUZYOVNINXNGZnJIL3dBRUtQOEFsTUYrengvMk9kaC9OcS9KeXYxai93Q0NGSC9LWUw5bmovc2M3RCtiVUNleC85UCtXai9ndXIveW1CL2FJLzdIVFVQL0FFSVYrVDFmckQvd1hWLzVUQS90RWY4QVk2YWgvd0NoQ3Z5ZW9OMXNGRkZGQXpWMFBXOVg4TTYxWitJOUF1WkxPLzArZU81dHJpSmlza1UwVEIwa1Fqa01yQUVIMUZmNlpIL0JNWC9ncDFvWC9CUW45a20wOFdheGRSeGVQdkRjY1ZoNG9zZ2RyQzRWY0pkeHFUL3Fib0F1TWNLKzVlMWY1a1ZmV2Y3Ri93QzJIOFUvMkpQalpaZkdINFpURjFBK3o2bHB6dVZnMUN6Y2p6SUpjZlRjall5akFFZHhYNGZ4NXdtdUtzbzluaDNhdlQxZy9QckZ2dEw4SFpuMXVUNWhITDhVcDFWZUQwZitmeVA5Q3Y0Mi9FTnJlU2N2THdjMStjbmlYNGpHYlVaTnpqQnlNSG5nK3Vjam1zaTIvYW0rSDM3VHZ3dXRQaTU4THJ6N1JwMThuNzJCMi9mMnM0R1pJSmw3T2gvQmhnamdpdmovQUYveFhNTDl0N1l5Zld2NGZ5ZktLOFZLampJT000dXpUM1RQNmc5dFQ5bkdyU2QwOW4zUGczOXMvd0Q0SjBlSFBIdHpkZkUzOW5TS0hUZFdrTFMzV2o1RWR2Y0hxV3QrMFVoUFZQdUU5TnZmOEo5YzBQVy9ET3JYSGgveEhhVFdOOWFzVW1nblF4eUl3NmdxY0VWL1dIcHZpYWN2dDNaQjk2ODIrTlg3T0h3ay9hUjByeVBIVm41ZXBScHR0OVN0c0pkUmVnM1l3NmorNjRJOU1kYS9xL0pPS3ErWHhXRXpPODRMYVhWZXZkZmo2bjVWbW5EOUxHU2VJd1h1eTdkSC9sK1IvTEhSWDIzKzBSK3doOFovZ1EwMnUyMXUzaUh3OHB5dW9XU0ZtalgvQUtid2pMeDQ3bmxmOXF2aVhIZXY2UHdtTXd1T3BlM3dkUlNqM1g5YUg0cGlNTlh3dFIwc1JGcCtZbEZGRmVrY1FVVVVVQUZGRkZBQlJSUlFBSG1rd0tXaWdQTUR6UU1lbEZGTzQ5OXdvb3E1WWFkcUdxM2FXR2x3U1hNOG5DeHhJWGMvUlZCSnFXMGxkaHEzWkZPck5uWjNlbzNTV1ZoRTg4MHAycEhHcFptSjdBRGttdnFud1greUQ4UzlaV1BVZkdNWTBPeWJuRTNOd1I3UkE1WFArM2o2Vjl3L0M3NFdlQlBoaHRmdzlhaDd6N3JYYzJIbVAwT1BsSHN1Sy9POHk0bXkvQXhjYVQ1NWRrOVBtejZuQ1pSaWNTMDVybFhuL2tjSit5Myt3dEZxbDdiZUwvamtoOGxDc2tPa3FlWHh6L3BMRG9QK21hOCtwSFN2Mys4QUpwOWphd2FkcGlKQmJXNnJIRkZHQXFJaWpBVlZIQUE5Qlh3bDRLMUNhU1FCdWhQYjFxRDlwLzhBYTgwdjltWDRmdGJhREpIY2VMdFRqWmRQZ0p5SVFlRGN5ais2aCs2RDk1dllHdjVRemF0bTNGT09oaG82dHZSZEkrZitiUDJIRFVjSGxHR2RWNlczZlZuemwvd1Y1L2FzaTFtNHRQMldmQmR5R3Q5UGtTODF5Uk9qWEFHWWJiUGZ5d2Q3ais4UU9xbXZ3cXJTMWpWOVQxL1ZiblhOYW5lNnZMeVZwcDVwV0xQSkk1TE16RThra25Kck5yK3hzaXlpaGtlV1U4dXcvd0JuZDk1UGQvUDh0RDhNeDJMcVk3RXl4TSt2NExvRkZGRmZYSGpoWDZ4LzhFS1ArVXdYN1BIL0FHT2RoL05xL0p5djFqLzRJVWY4cGd2MmVQOEFzYzdEK2JVQ2V4Ly8xUDVhUCtDNnYvS1lIOW9qL3NkTlEvOEFRaFg1UFYrc1AvQmRYL2xNRCswUi93QmpwcUgvQUtFSy9KNmczUVVVVVVEQ2lpaWdENkovWnovYVUrSWY3T0hpMDYvNFJtTTFqYzdVdjlQa0o4bTZqSFkvM1hHVHNjY2ozR1JYN2tlQVBqWjRDK092aDVQRnZnZTQrY0JmdFZuSVI1OXM1NnE2OXhuT0hIQi9TdjVzbzVObWVNNXJyZkJmanZ4WjRBOFF3K0p2Qmw3SnA5N0QwZU04TU82dUR3eW51cEJGZm4yYzhQNGJNLzM5UDNhbmZ2NVAvUGMreXl6T0syQi9kVDFoMjdlaC9UTFkzdTFnTThpdlNkSDFVREJCK29yOHNmZ2YrMjM0UzhiK1I0ZitJL2w2THF4d29uemkxbWIxeWY4QVZzZlJ1UGZ0WDZCYVJxaXE2dXJobFlBZ2c1QkI5Q00xL01PWjVkaXNCTjBzVEN6NzlINk0vY2NGamFHTGh6NGVWLzA5VWZWR2s2bDVtRWZCVWpIMUh2NjE4amZIYi9nbkw4QmZqd1p0YzhQUi93RENKYS9KbGpjMktEN05LM3JMYjhMejNaQ3ArdGUwNkhyUUlBeWNWN0RvdXI0SzRhdnp5R094K1YxdnJHWDFYRitYWDFXeitaOUhVdzJGeDFQMkdKZ3BMei9Uc2Z5NC90RC9BTEQzeCsvWnZlVFV2RmVsblVORERZVFZiRE0xdGp0NW1BR2lKOUpBUFltdmtHdjdwOU0xQ0c1Z2UwblZaSXBWS3VqZ01qS2VDQ3A0SVBvUlg1MS90TWY4RXEvZ244YVV1ZkZId25NZmd6eEZMbDlrSzUwK1p6ejg4SS8xUkovaWo0OVZOZnVXUytKdUhsS09GejZISS81MXF2bXQxOHIvQUNQeW5NZUQ2aVRyWlhMbVg4cjMrVDYvZ2Z5MlVWN3Q4ZVAyYmZqQit6ZDRtLzRSbjRyNlRKWW1RdDludWsvZVd0eXFuNzBNdytWaDN3Y01PNEZlRTEvVTFDdlJ4TktOZkR6VW92WnAzVFB4YXJTcVVadWxXaTAxMFlVVVVWMUdBVVVVVUFGRkZlOWZCMzluSDRuZkdxNEUzaG16OGpUbGJiSmYzSHlRTGpxRlBWMjlsQjk4VngxOFJSd3RKMXNSSlJpdXJPaWxTcTE1cW5SamR2c2VEWUpyMy80VS9zeGZHYjR4RkovQ2VrU0paTWNmYkxyOXpiajNETnkyUDlrR3YxVitEdjdHWHdxK0dma2FuclVJMS9WRXd4bXVsSGxJNC81NXhjcVBZdHVOZmRHbHhCWVZTSUJFWGhWQXdBUFlEcFg0aG1YRzFLbmVubHNPWi96UGI1TGY3N0g2amd1R0p5U25qWlc4bC9tZm5YOEx2K0NadmdqU0dqMUQ0cmF2TnJFb0dUYTJlWUlNK2hjNWtZRDIyMTl1Nkw4Ti9oZjhKdEliVHZBZWpXbWtnamw0b3g1amY3MHJaZHZ4YXZYWXZsQlpqd0s4bThhNnZ2M0pIL0Q2MStMWXJPTXp6S1grMVZXMTIyWDNJL1JxT1hZSEJ4L2NVMWZ2dS92UEFQSEYrSkpTaUhyMHJpdE1nRXR3aEl5U2FrOFZhcGEyd2x2dFRtU0NHSWJta2RncUtCM0pQU3ZoL3dDS1A3V1NhY2t1aGZDdzc1U05yYWd5OEw2K1NwNm4vYUkrZzcxNk9BeXJHNWxVVkxDeDA2dDdMK3Z2UEl4ZUx3K0VYUFdldlJkV2ZZbnhlL2FaOE5mQVhTMnNyUlUxRHhCS21ZTFRkeEhucEpNUjBVZFF2VnZwelg0MWVOUEduaVg0ZytKYnZ4YjR1dTN2Yis4ZmZKSS82QURvRkE0QUhBRllGOWYzdXFYY3VvYWxNOXhjVE1Ya2trWXN6TWVwSlBKcXJYOVBaUmtlRnllbS9aSzgzdkx2NmRrZmpPT3pHcmo1Ky9wRmJMK3VvVVVVVjlxZlBCUlJSUUlLL1dQL0FJSVVmOHBndjJlUCt4enNQNXRYNU9WK3NmOEF3UW8vNVRCZnM4ZjlqbllmemFnVDJQL1YvbG8vNExxLzhwZ2YyaVAreDAxRC93QkNGZms5WDZ3LzhGMWYrVXdQN1JIL0FHT21vZjhBb1FyOG5xRGRiQlJSUlFNS0tLS0FDbnhrQndUVEtLQUhzNFlZd0JYMFg4SHYyby9pajhIWkk3UFRibiswTkxVak5sZEV1Z0gvQUV6YjcwZi9BQUhqMnI1eG9yaXhHR29ZcW02V0pncEo5R2RWR3RWb1RWU2pLelAzcytDLzdiWHdoK0lKaXNOVnVqNGYxRTRIazNyQVJzZlJKdUZQUFpzR3YwTTBQWElwbzBtaWNPckFFRlNDQ1BVRVpCQnIrUWV2YnZoaiswWDhaZmhITkYvd2hXdlhFRnRFYy9aWlQ1dHVSL2Q4dDhxQWY5bkJyOEZ6YmdLamlFNTViVTVYMmVxK1QzWDRuNmZnT0tLbEswTVhDNjdyZjdqK3V6UTlaR1FRZUQrbGVwV2VyNWpDNTRGZnp5ZkN2L2dxcExZTkhaL0Zqdzd2QndHdXROZkgxSmhrUDhuL0FBcjlMdmd2KzJsOEJ2alBlUjZONE8xeFUxRi91MmQ0cHQ1bVBvZ2ZDdWZaV0pyK1dNNTRRenpMK2FyWG9OeFhWYXI4TnZtZnN1Qnp6THNWN3RPcXI5bm96N0wrSVhnM3dMOFYvQ3R6NEsrSW1tUWF2cGQwcER3VGdNQWY3eW5xampxR1VnanRYODNIN2FYL0FBVG44Uy9BZGJuNGpmQ3RwZGE4SWc3cFV4dXVyQUgvQUo2Z2ZmaUI0RWdISEc0ZDYvb3cvdEZzWnlhY0x5QzZqZTF1UUpJNVZLT2pnRldVakJCQjRJSTZnMXg4TjhTWmx3NWlPYkR5NXFiZnZRZXo5T3o4L3ZPak5zb3dtYlVyVkZhUzJsMVgrYThqK0lxaXYxci9BT0NobjdDOFh3cWttK09Qd2d0VC93QUl6Y3kvOFRDeWpVa2FmTEllSFhyKzRkdVA5aGpqb1JYNUtWL292bFdhNFRPY0ZESDRLVjR2NzArcWZtaitVTWRncStBeE1zTmlGWnI4VjNRVStPT1NhUllvbExNNUNxQU1razlBQlRRTThDdjNSLzRKNS9zUUxwdmgrMC9hSitLOW9HdUx0UE4wU3ltVUVSeG43dDI2bitKditXUVBRZk4xSXh6WjFuT0V5VEJQR1lwK1NYVnZvbCt2WkY0REExc3d4S3c5SDV2c2p4SDltTC9nbjVQcUZwYmZFSDQ2d3RGRElCSmI2UWNxN0RxR3VTTUZRZW9qSE9PcEhTdjFJVFJkTzBpeGkwclNiZU8ydHJkZHNVVVNoRVJSMlZSd0JYdEdxMm0xanVIV3VBMUMzQ2ZNZXdKUDByK0w4d3ozR1p6WDlyaVphZElyWmZMOWR6K2s4RmwyRnkrbDdLZ3RlcmU3T0dhSGErYTZ2U1Z6SG4vUFN2anY0ai90amZBZjRlMzB1bXphb2RUdTRTUThOZ2htd3cvaE1tUkdEL3dJNHI0MzhkZjhGSy9GOXpFOWg4TWREZzB4RGtMYzNqZWZMOVJHTnFLZnJ1cjZmQjhPWnpqa3BRcFdUNnkwL3dDRCtCNW1Kem5MOE0zejFMdnN0VDloZkZYaURUUERXa1MzK3IzRWRyQkd1WGxsWVJvbzkySnhYNWZmR2Y4QWJXOEE2Sk5McFhndmRybDB1UUpFK1cyRGU3OVgvd0NBakh2WDVqZVB2aTc4Uy9pamVHODhlNjFkYWtkMjRSeXVmS1UvN01Zd2kvZ0JYQkprSURYN1RsdkJlR29XbmpwODc3TFJmNXY4RDgyeHZFdFd0ZUdGanlydTlXZWgvRUw0citOdmlSZEdUeExlRm9RY3BieC9MQ3ZwaFIxUHVjbXZNNmMvTEUwMnYyU2xScFVJS2xSaWtsMFIrWlZLazYwM1VxU3V3b29vcm9Nd29vb29BS0tLS0FDdjFqLzRJVWY4cGd2MmVQOEFzYzdEK2JWK1RsZnJIL3dRby81VEJmczhmOWpuWWZ6YWdUMlAvOWIrV2ovZ3VyL3ltQi9hSS83SFRVUC9BRUlWK1QxZnJEL3dYVi81VEEvdEVmOEFZNmFoL3dDaEN2eWVvTndvb29vR0ZGRkZBQlJSUlFBVVVVVUFGRkZGQUJWaTF1cm14dW83MnlrYUdhRmc2T2hLc3JLY2dxUnlDRDBJcXZSUnZveDN0cWorbXY4QVlrK1Blc2ZHcjRGMmVyK0paRE5xMmx6UHA5NUt4NWxhTUt5U0gzWkdHZmNFOTYreG9kVlVFRUU1cjhCdjJIUDJwZmhSOERmQW1xK0YvaUJjWEZ0Y1htb2ZhWTJpaGFWTm5sSW5KWGtISVBhdjAwOEhmdGVmczllTVowdGRMOFZXY2NybkNwZE1iY2srbjcwS1Axci9BRCs0bDRjeHVIemZFVk1KaHBleWJ1bW90clZYNmRMbjlRNVJtMkdxWUdsR3ZWWFBhenU5VDlIZEEwWFEvR1doM25obnhOYXgzMm5hakMxdmRXOG95a3NVZ0tzakQwSU5meVdmdHIvc3hhdCt5aDhlTlMrRzAyK1hTNWdMM1NibHYrVzFuS1RzeWY3MFpCamYzR2U5ZjF2L0FBanVyYlZZb2JxeGtTZUtUQkR4c0dVajJZY0d2bG4vQUlMTS9zM0w4VGYyVEl2akpwRnFIMVh3SGNMTzhnQTNuVDdraU9kYzlTRWZ5NU1kc0UrdGVOd1B4RlBKZUpZNVppSGFuV2ZLMCtrdnN2NzlINm1YRW1BampjdWVKaDhVTlY2ZGY4eitmLzhBNEo0ZnNzbjlxZjhBYUZzL0R1c29XOFBhSWcxTFZtQTRhS05nRWd6NnpQaGY5M2NlMWYxeitJdkRkdEJhSkJhUkNPTkZDS3FqQ3FGR0FBQjBBSEFGZkZuL0FBUmcvWjgvNFZ2K3lXbnhLMUczQ2FsNDZ1M3Z0eEh6ZllvTXcyNHo2RWlSd1A4QWF6WDZuZUs5R2hnMHlTOHV5cVJ4akxPNUNxQjdrOEN2RThRT0phbVpjVFN3ZEovdTZMNUV1OHZ0UDc5UFJIbDVEZzQ0WEFxcTE3MDlYNmREODgvRW1sbUtRZ0RIcFg1RmY4RkpQakZydmdEd2Jwdnc4OE56RzNuOFJlYTF6SWhJY1cwV0ZLS1IwOHhtdzNzQ085ZnByOFpmMnIvMlhQaDVleldQaUx4cHBodVk4aG9iV1VYVWdQb1ZnRDRQc2EvbjcvYisvYUIrR0h4ODhYYUJxSHd2dVpycTMweTFtaG1lYUZvUVdlUU11ME55Ump2Z1YrbzhENVZqSythVWNUaThQSlUwbTd0Tks5dE4vTVdlNWhSaGdKMHFOUmN6MHNucjVuNS9VVVVWL2NoL1BEQ2lpaWdRVVVVVUFGRkZGQUJSUlJRQVVVVVVBRmZySC93UW8vNVRCZnM4ZjlqbllmemF2eWNyOVkvK0NGSC9BQ21DL1o0LzdIT3cvbTFBbnNmLzEvNWFQK0M2di9LWUg5b2ovc2ROUS84QVFoWDVQVitzUC9CZFgvbE1EKzBSL3dCanBxSC9BS0VLL0o2ZzNXd1VVVVVEQ2lpaWdBb29vb0FLS0tLQUNpaWlnQW9vb29BS0tLS0FQZnZnYiswNzhidjJkZkVVWGlMNFY2N1BaZVd3TDJqbnpiU1VBL2RrZ2JLRUgyQUk3RVYvYWIrenQ4U05PLzRLRy84QUJQYlZkZWF4V3p1dkVtajZucE43YURMUngzcVJQR2RoNjdDeFYxenlBUUR5TTEvQnAwNXIvUU4vNEk2ZkJWL2hWL3dUNjhCdzNzUlM3MTJDYldwdDNCLzA2VnBJK08zN255Ni9pZnhvaGwyWDVSaHM1aEJSeENxeDVaTFJ0Sk51L2UxbDZmZWZySEM5WEVWSzlUQ3lrM1Q1WGRIai93QzBOOFk3VC9nbkIrd0o0ZDF5MzB0TlQxSFJkTTB6UkxPMGNsSWpldkNGTFNFY2hFS3U3QWNuR09NNXIrUUw5b1A5dEg5cGI5cC9VM3YvQUl0ZUticTZ0TWt4YWRic2JleGlCN0pieGtLY2YzbTNON212N012K0N6ZndjbCtLSC9CUDd4cTluRjVsMTRjTnZyY1FBNUMya284NC9oQzduNkN2NEk0czhqMnIwUENQRDVYbUdWVjg2blNVc1E2a3VhVDFhdlpxM2JmcHVjZkVOU3ZTcnd3MFpOUVVWWkVQV2dESEZGRmYyUWZtZm1GRkZGQXdvb29vRUZGRkZBQlJSUlFBVVVVVUFGRkZGQUJYNngvOEVLUCtVd1g3UEgvWTUySDgycjhuSy9XUC9naFIvd0FwZ3YyZVAreHpzUDV0UUo3SC85RCtXai9ndXIveW1CL2FJLzdIVFVQL0FFSVYrVDFmckQvd1hWLzVUQS90RWY4QVk2YWgvd0NoQ3Z5ZW9OMXNGRkZGQXdvb29vQUtLS0tBQ2lpaWdBb29vb0FLS0tLQUNpaWlnRHAvQlBoUFZ2SHZqTFNQQTJneG1hKzFtOWdzYmRGNnRMY1NMRWdIMVpoWCttdDhROVYwTDlrUDlsSFZ2RkNSbzFsOFBQREx2RWpEQ09kUHRkc2FuMmQwVWZqWDhKUC9BQVJpK0RzL3hxLzRLUS9EYlJEQVpyWFJyMlRYTHJqSVdQVG9tblV0N0dVSXYxSXIrdGIvQUlPQS9pbmNmQ2ovQUlKdzYvb21uT0k3cnhwcWRqb21laDhsbk56UGo2ckJ0UHNUWCtkUGk3TCszZU44ZzRPaTlKUzVwTHlsSkovZEdNbjh6OWQ0ZmYxVExzVm1IVkt5K1N2K2JQc1BRRzBMOXJmOWxDMDFwNGtXeitJL2haWE1ZT1VUKzByVDVsQjlFZHlQd3IvTTkxM1F0UjhMK0l0UThNYXhFME4zcHM4dHJQRzR3eVNRdVVkU1BVTUNEWCtnRi93UVcrSnNueFovNEp2ZUZ0UHZ6dnUvQjkvZmFFeHprbU9LVDdSRG42UnpoUjdDdjVDZitDdWZ3Z2wrQ2Y4QXdVVytLSGhieWpEYjMrcG5XTGJqQWFMVWtXNnl2cU4wakErNE5mVCtGYi9zYmluTytGcGJSbGVQcEdUWDR4bEYvSXl6NVBFNEREWmd1cTErYS80RFB6Vm9vb3IrN3o4bkNpaWlnQW9vb29BS0tLS0FDaWlpZ0Fvb29vQUtLS0tBQ3Yxai93Q0NGSC9LWUw5bmovc2M3RCtiVitUbGZySC9BTUVLUCtVd1g3UEgvWTUySDgyb0U5ai8wZjVhUCtDNnYvS1lIOW9qL3NkTlEvOEFRaFg1UFYvczEvR3YvZ2diL3dBRWx2MmlmaXo0ZytPWHhrK0VOcHJYaW54VGVTYWhxbDgrbzZuRzA5eEw5OXlrVjJrYTV4MFZRUGF2TC84QWlHbS80SWwvOUVOc3YvQnBxLzhBOG0wR25Nai9BQjVLSy8yRy93RGlHbS80SWwvOUVOc3YvQnBxL3dEOG0wZjhRMC8vQUFSTC93Q2lIV1gvQUlOTlgvOEFrMmdmTWovSGtvci9BR0cvK0lhZi9naVdldndPc3Y4QXdhYXYvd0RKdEgvRU5OL3dSTC82SWJaZitEVFYvd0Q1Tm9EbVIvanlVVi9zTi84QUVOTi93UkwvQU9pRzJYL2cwMWYvQU9UYVArSWFiL2dpWC8wUTJ5LzhHbXIvQVB5YlNEbVIvanlVVi9zTmovZzJuLzRJbC84QVJEYkwvd0FHbXIvL0FDYlg4dTMvQUFXdS93Q0RUM3hOOEtZOVQvYVgvd0NDWDFqYzY3NGJqQm4xTHdLenZjYWhacU1sNU5Na2NsN3FFZFRidVRNdjhCa0h5cXgzUi9EYlJWcTlzcjNUTDJiVGRSaGUzdUxkMmpsaWtVbzZPaHd5c3B3UXdJd1FlUWFxMEZCUlJSUUFVVVVVQWYxQWY4R3RuaC93aHFIN1ZIeEQxelViaU1hNVplR0Zqc0xkdnZ2RE5kUi9hWkUvM05rWU9PY05YM0QvQU1IVW10emFaOEN2aEw0U2piYW1vNjdxRjI0eHdUYTIwYURKL3dDMjVyK1pUL2dtUisxTEwreHorMjU0RStOOTFjdGI2UGIzNldPczdlamFaZS91Ym5jT2NoRmJ6QVBWQWV0ZjF0ZjhIT2Y3Ti94SCtNLzdMM3cvK0xQd3IwcTYxKzI4SDZ0Y3ZmSllSTmNPbG5xVUVleTUyeGhtTVllRlF6WXdBd0o0ci9QL0FJaHltV0I4YjhxejNIVC9BSFZhTFViN0tVWVNqeS9lNHYxa2ZxV0RxKzI0ZHI0ZW12ZWkvd0FHMDcvbjl4NDkvd0FHczJ0VDZuK3pmOFVmQzBoeW1uK0k3UzVRZWh1clRhMlArL05mblgvd2MvOEFoN3dicG43WlBndldkSG5qT3MzM2hXTmRSdDErOUdrTjFNTFoyLzMxTEFleTErd1gvQnROK3puOFF2Z1greUY0MitLbnhkMHk1OFBXL2kvV0k3dTBGL0cwRGZZTEMzS201S3lBRVJzenZoaU9RdVJ4ZzEvSDcvd1VaL2FndVAyeFAyMFBIdng1U1o1ZE8xTFVYdDlLVnlmazA2MS9jV3FnSDd1WTBEa2YzbVBmTmZmY1A1WjlZOFRzenpuRFM5eUtzMnRtM0ZLMzNwdjFSZU5yS2x3N1F3MVQ0cFBic2wxL0ZmZWZFbEZGRmYyRWZsUVVVVVVBRkZGVzdDd3Y5VnY0TkwwdUNTNXVibVJZb1lZbEx5U1NPUXFvaXFDV1ppUUFBTWswQVZLSy91aC80SXAvOEduV3YvRXVEVHYybGY4QWdxTFkzR2phQktvbjAzd0lrandYMTBwNVdYVkpJeXIyMFo2aTNSaEtmNDJqKzYzOVBYL0VOTi93UkwvNkliWmYrRFRWL3dENU5vSnVrZjQ4bEZmN0RmOEF4RFRmOEVTLytpRzJYL2cwMWY4QStUYVgvaUduL3dDQ0pnNmZBNnkvOEdtci93RHliUUxtUi9qeDBWL3NOLzhBRU5OL3dSTC9BT2lHMlgvZzAxZi9BT1RhUCtJYWIvZ2lYLzBRMnkvOEdtci9BUHliUUhNai9Ia29yL1liL3dDSWFiL2dpWC8wUTJ5LzhHbXIvd0R5YlIveERUZjhFUy8raUcyWC9nMDFmLzVOb0RtUi9qeVYrc2YvQUFRby93Q1V3WDdQSC9ZNTJIODJyL1M0L3dDSWFiL2dpWC8wUTJ5LzhHbXIvd0R5YlhxUHdVLzRJRy84RWx2MmRmaTE0ZjhBam44Ry9oRGE2TDRwOExYaWFocGQ4bW82bkkwRnhGOXh3a3QyOGJZejBaU1BhZ09aSC8vUy92NG9vb29BS0tLS0FDaWlpZ0Fvb29vQUtLS0tBUDVrL3dEZ3ROL3diYWZzN2Y4QUJTYTAxTDQ1ZkFqN0o4UFBqTnNNaHY0bzltbTYwNDUyYWxER01pVnVndTR4djZieElBQVA4d3I5cXY4QVpJL2FHL1ltK011cGZBVDlwcnd4ZCtGdkV1bU44MEZ5djd1ZUlraExpMmxHWTU0Sk1aU1NNbFQ2NUJGZjdzTmZBSC9CUTMvZ21kK3liL3dVMytEY3Z3aC9hZDBCYng0VmR0SzFtMXhGcWVsenNQOEFXMnR4Z2tjNDN4dUdqY2NNcDRvTFRQOEFFT29yOXNmK0N1bi9BQVF5L2F4LzRKUGVONU5SOFdXeitMUGhsZjNCVFNmRjFoQzMyY2hqOGtGOGczZlpMbkg4TEVvNXo1Yk55QitKMUJxRkZGRkFFcURLTVBXdjlSdi9BSUlEZnRGSDl0bi9BSUp3K0ZOWDFpY1hQaVR3U3plRmRZeVN6czlrcS9aWlhIWE0xcTBaSlBWZzFmNWMwSXlEWDlZdi9CbzcrMmJiL0EzOXZQVnYyV1BHRi81R2hmRjdUakRaeHlIOTJOYjA0Tk5hNDdCcFlEUEdQN3piUjF4WDVoeFZ3OWcrSWNER25pbzNkTjh5ZmJvL3ZYNUk5M0w4YlZ3VmJucHZmUm45SWY4QXdjSi90RFRmc1cvOEUzdkUxM3BOd0xieEo0L2tYd3JwUE8xd0xwV041S2cvNloycXVBUjBabDlxL3dBdkFEMHIrcm4vQUlPNGYyMHJUNCtmdC82ZCt6SDROdlBQOFA4QXdjMDM3RmNMRzJZenJWL3RudkR4d1RGR0lJaWV6S3c5YS9sSEJ4WHA4TzVKaE1qd0hzTU12aWQzK2dzZmphbU5yS2RSN2FJU2lpaXZ2RHd3b29yOXZ2OEFna04vd1FvL2F2OEErQ3NIak9MV3ZEa0QrRVBoZlkzQWoxWHhiZnd0NUpDbjk1QnA4WjIvYTduSEdGSVJEanpHSEFJQithZjdLSDdJbjdSSDdidnhtMDM0Qi9zeWVHTHZ4UjRrMU5oaUczWEVWdkVDQTl4Y3pIQ1FRUjV5OGprQWRPU1FLLzFBZitDTGYvQnQ3K3puL3dBRTBySFQvalo4YWhhL0VQNHpGQkovYVUwVzdUOUhjL3dhWkRJTStZdlEzVGp6RHpzRVlKQi9XYi9nbnovd1RXL1pPLzRKbS9CdUw0UC9BTE1IaDVMSHpWUnRVMWU1Mnk2bnFrNmovWFhkeGdGdSsyTlFzYURoVkZmZTlCazNjS0tLS0NBb29vb0FLS0tLQUNpaWlnQW9vb29BLzlQKy9paWlpZ0Fvb29vQUtLS0tBQ2lpaWdBb29vb0FLS0tLQU9QK0lIdys4RGZGZndWcW53MytKZWtXbXZhQnJWdTlwZjZmZlJMUGIzRU1ndzBja2JncXdQdVBmclgrZHgvd1cxLzROU3ZHUHdYL0FMYS9hai80Sm8ybHg0aThJcDVsNXFYZ25MVGFqcHFENW5mVFdPWHU3ZGVUNUp6TWc0WHpSMC8wZDZLQnAyUDhCYTZ0Ym14dVpMSzlqYUdhRmlra2JncXlNcHdWWUhrRUhnZzFCWCtyVC93V3EvNE5wZjJmL3dEZ292YmFuOGV2MmIxcy9oNThaV1ZwNWJoSTltbDY1SUJ3dW9SUmo5M00yTUM2alhkL3owV1Rnai9NWS9hZS9aVy9hQS9ZMStNR3AvQWY5cGJ3eGVlRlBFK2xOaVcxdTB3c2taKzVOQklNeHpRdU9VbGpabGJzZXRCc25jK2Zza2RLOUsrRFB4WjhaZkFmNHVlR2ZqWjhQYmo3TnJ2aExWTFhWckNVNXd0eFp5ck5IdUFJSlVzdUdHZVJrVjVwUlNhVFZtTTlJK01IeFc4WS9ITDRxK0pmakw4UVovdFd1ZUs5VHV0V3Y1UmtCcmk4bGFhUWdIT0YzTVFvendPSzgzb29vdGJSQUZXTE96dTlRdTRyQ3dpZWVlZDFqampqVXM3dXh3cXFveVNTZUFCeVRYMEYreTEreWQrMEwrMmw4WWROK0EvN00zaGU4OFYrSnRUYjVMZTFUNUlZeDkrZTRsYkVjRUtEbDVKR0NqMXpnVi9wM2Y4QUJGZi9BSU5yZjJlditDY0ZycHZ4Mi9hREZuOFEvak1GV2FPOGtqMzZib2NoWGxOT2lrSHp6TGtnM1VnMy93RFBOWXhuTEUzWS9CRC9BSUlsZjhHbzNpejR0LzJMKzFIL0FNRk5MT2ZRZkM3K1hlYWI0R3kwVi9xQ1kzSStxTUNHdFlHNFAyZFNKbkhEbU1jTi9vZCtCUEFmZ3I0WCtEZE0rSG53NTBxMTBQUXRHdDB0YkhUN0dKWUxlM2hqR0ZqampRQlZVRHNCWFdVVUdMZHdvb29vRUZGRkZBQlJSUlFBVVVVVUFGRkZGQUJSUlJRQi85VCsvaWlpaWdBb29vb0FLS0tLQUNpaWlnQW9vb29BS0tLS0FDaWlpZ0FyODgvK0NpMy9BQVRCL1pLLzRLZmZCNlQ0VWZ0TWFFczl6YnF4MG5YYk1MRnFtbHpOL3dBdExhNEtrN1NmdnhPR2pjZmVYT0NQME1vb0EveHNQK0N0Zi9CRDM5cmIvZ2s3NDRlNThlV2g4VWZEaS9uOHZTZkYrbnhOOWtrM1oyUVhhY20xdWNEbEhPMXVzYk1NNC9GNnY5N240a2ZEWDRmL0FCaDhDNnA4TVBpcG8xbjRoOE82M2J2YTMrblg4S3oyMXhDNHd5U1J1Q3BIY2R3ZVJ5QlgrYy8vQU1GdGYrRFZIeDMrejRtcmZ0T2Y4RTI3Uzg4VmVDSXcxMXFYaERMWEdxYVdneXp5V0pPWHZMWlJ6NVp6TWcvNTZESlVOVSs1L0ZOWDdULzhFa2YrQ0hIN1d2OEF3Vmg4YngzdmdlMVBoYjRiV00vbDZ0NHYxQ0p2c3FiQ044Rm1uQnVybkI0UkNGWHJJNjhaL2NML0FJSWxmOEdwdmpYNDhSNlIrMDkvd1Vyczd2d3o0TmxDM1dtZURRelcrcDZtaHd5U2Fnd3c5cGJNT2ZLR0ozSFh5eGpkL29xZkR2NGMrQXZoSDRJMHo0YS9DL1JyUHcvNGYwV0JMV3cwNndoU0MydDRVR0ZTT05BRlVEMkhKNVBOQU45ajR0LzRKMi84RXlmMlR2OEFnbUo4R292aEYrek5vUzIwczZxMnE2M2RoWmRVMVNjZFpicTRDZ2tBL2NpVUxHZzRWUnlUK2d0RkZCa0ZGRkZBQlJSUlFBVVVVVUFGRkZGQUJSUlJRQVVVVVVBRkZGRkFILy9aJy8+PC9zdmc+', fullK:'data:image/jpeg;base64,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NE2OGU8dGAYED/c6r41/bh/YF/Zb/wCCiPwZufgf+1N4ah1zTH3PZ3S4jvtPnIwJrWcAtFIO+MqwGHVl4oGmf4bNfW/7Cv7WPiv9iD9r74fftWeEUaW48F6xBfTW6HabqzJ2XNvk8YmgZ4+ePmzX6mf8Fjf+DfX9qT/glfr9z8QtGSbx38IbmcrZ+JrSE+ZZhz8kWoRLnyH7CTmKQ9CGOwfz+Umk1Zlpnvn7U/7QPi/9qz9o/wAcftI+PZGk1bxtrV5q0+87vLFzIWSMf7MabUUdlUCvA6K/pG/4Iv8A/BuX+0j/AMFONSsfjD8VRc/D74NI4d9Ymjxe6sqn5o9OicYYHBBuHHlr23sCtNdgPyZ/YM/4J3ftVf8ABSH4zQfBX9lzw5Lq12Nr3+oSgx6fptuxwZrqfBWNR2HLueEVjxX+pb/wR7/4IF/sq/8ABKfwzb+Mlii8bfFq6twl/wCKryEf6OXHzxafE2fs8XYtkyyD7zAHYP1A/ZB/Yw/Zs/YR+DVh8B/2XvDFt4Z0CyALiIbri7mAAae5mPzzStjl3J9BhQAPqOghsKKKKBBRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQB/9P+/iiiigAooooAKKKKACiiigAooooAKKKKAMXxH4b8PeMdAvfCni2wt9U0vUYXt7uzu4lmgnhkG10kjcFWVgcFSCCK/gP/AOC2H/Bp1d2Umq/tOf8ABLWwaeFme61P4f7i0iZyzPpbscsP+nVjuHSNjwg/0CqKBpn8IP8AwRN/4NPtI8IDSf2nv+ColjHqGqYju9M8A7g9vbnhlfU2UkSOP+fZTsHSQtyg/uw0vS9M0PTbfRdFtorOztI0hgggQRxRRoNqoiqAFVQAAAMAdKvUUA2FFFFAgooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKAP/9T+/iiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooA/9k=' };
var LOGO_TXT = '<span class="lgw"><i class="inv">INVENTARIS</i><small>PONDOK PESANTREN</small><b>AL-FATIH</b><small>PONCOKUSUMO</small></span>';
/** Daftar divisi (tab spreadsheet) dari server, urut seperti di spreadsheet. */
var GRUP_ALL = []; (BOOT.grup || []).forEach(function(g){ var k = (BOOT.gabung || { 'Multimedia': 'Media', 'Tarbiyah Jasadiyah': 'Pendidikan' })[g.key] || g.key; if (GRUP_ALL.indexOf(k) < 0) GRUP_ALL.push(k); }); if (!GRUP_ALL.length) GRUP_ALL = ['Media'];
/** GRUP = bidang yang sedang dibuka (satu bidang, atau semua). */
var GRUP = GRUP_ALL.slice();
var GSHORT = {}; (BOOT.grup || []).forEach(function(g){ GSHORT[g.key] = g.short; });
function gShort(g){ return GSHORT[g] || String(g || '').slice(0, 3).toUpperCase(); }
/* Tab spreadsheet yang digabung di tampilan app (kode barang & tab tetap terpisah) */
var GAB = BOOT.gabung || { 'Multimedia': 'Media', 'Tarbiyah Jasadiyah': 'Pendidikan' };
function gabG(g){ return GAB[g] || g; }
function gabItem(it){ if (!it) return it; if (!it.tabel) it.tabel = it.grup; it.grup = gabG(it.tabel); return it; }
function grupDariKode(k){ k = String(k || ''); for (var g in S.prefix) if (k.indexOf(S.prefix[g]) === 0) return gabG(g); return GRUP[0]; }
var KONDISI = ['Belum dicek','Baik','Rusak ringan','Rusak berat','Servis','Hilang'];
var RM = window.matchMedia && matchMedia('(prefers-reduced-motion: reduce)').matches;
var S = {
  auth: null, role: null, appUrl: BOOT.appUrl || '',
  items: [], byKode: {}, recent: [], loaded: false,
  view: 'list', kode: null, stack: [],
  filter: { q:'', grup:'', kategori:'', kondisi:'', lokasi:'', status:'' }, limit: 60,
  selectMode: false, selected: [],
  label: { mode:'niimbot', kind:'barcode', size:'40x12', w:40, h:12, qr:'auto', dpi:8, brand:true,
           layout:'3x8', start:1, copies:1, offTop:0, offLeft:0 },
  perh: { k: '', grup: '', j: '' },
  gal: { grup: '', q: '', kat: '', foto: false, mode: 'grid', limit: 48 },
  tugas: { data: null, mode: 'harian', area: 'SERVER', tanggal: '', pilih: {}, lain: [], nama: null, ket: '' }
};
S.site = ''; S.siteNama = ''; S.prefix = (BOOT.sites && BOOT.sites[0] && BOOT.sites[0].prefix) || {}; S.pickSite = BOOT.site || ''; S.loginMode = 'pin'; S.otp = null;
var SITE_COL = { cabang: '#C9A45C' };
/** Bidang yang dipilih di halaman awal ('' = semua bidang). Disimpan di HP. */
S.bidang = ''; try { S.bidang = gabG(localStorage.getItem('inv_bidang') || ''); } catch (e) {}
if (BOOT.kode) { var pfB = ((BOOT.sites || [])[0] || {}).prefix || {}; for (var gB in pfB) if (String(BOOT.kode).indexOf(pfB[gB]) === 0) S.bidang = gabG(gB); }
function simpanBidang(){ try { localStorage.setItem('inv_bidang', S.bidang || ''); } catch (e) {} }
/** Saring data sesuai bidang yang dipilih. S.semua = semua barang dari server. */
function terapkanBidang(){
  (S.semua || []).forEach(gabItem);
  if (S.bidang && GRUP_ALL.indexOf(S.bidang) < 0) S.bidang = '';
  GRUP = S.bidang ? [S.bidang] : GRUP_ALL.slice();
  var all = S.semua || [];
  S.items = S.bidang ? all.filter(function(i){ return i.grup === S.bidang; }) : all.slice();
  S.byKode = {}; S.items.forEach(function(it){ S.byKode[it.kode] = it; });
  S.semuaByKode = {}; all.forEach(function(it){ S.semuaByKode[it.kode] = it; });
}
function bidangLabel(){ return S.bidang || 'Semua data'; }
function recentB(){ return S.bidang ? (S.recent || []).filter(function(r){ return S.byKode[r.kode]; }) : (S.recent || []); }
/** Bidang sebuah peminjaman (dari kolom Bidang, atau dari awalan kode barangnya). */
function pjBidang(pj){ if (pj.bidang) { var ob = []; pj.bidang.split(/\s*,\s*/).forEach(function(x){ x = gabG(x); if (ob.indexOf(x) < 0) ob.push(x); }); return ob; } var o = []; (pj.kode || []).forEach(function(k){ var g = grupDariKode(k); if (o.indexOf(g) < 0) o.push(g); }); return o; }
function bidangCards(r, saved){
  return [''].concat(GRUP_ALL).map(function(g, n){
    var x = !r ? null : g ? (r.grup && r.grup[g]) : r, key = g || '*';
    return '<button class="lsite bd rise ' + (g ? 'b' + (GRUP_ALL.indexOf(g) % 6) : 'all') + '" data-site="cabang" data-bidang="' + esc(g) + '"><img class="wm" src="' + ASSET.emblemW + '" alt="">' +
      (g ? '' : '<span class="eb">Semua data</span>') + '<span class="nm">' + (g ? esc(g) : 'Semua Inventaris') + '</span>' +
      '<span class="v" data-bv="' + esc(key) + '">' + (x ? esc(rpShort(x.total)) : 'Rp …') + '</span>' +
      '<span class="mini" data-bm="' + esc(key) + '">' + (x ? (x.jumlah || 0).toLocaleString('id-ID') + ' barang' : 'Memuat…') + '</span>' +
      (!g && saved ? '<span class="saved">Sudah masuk sebagai ' + esc(saved.nama) + '</span>' : '') +
      '<span class="go">Masuk →</span></button>';
  }).join('');
}
try { var savedAuth = JSON.parse(localStorage.getItem('inv_auth') || 'null'); if (savedAuth && (savedAuth.pin || savedAuth.token)) { savedAuth.site = savedAuth.site || 'cabang'; S.auth = savedAuth; } } catch (e) {}
function getAuths(){ try { return JSON.parse(localStorage.getItem('inv_auths') || '{}') || {}; } catch (e) { return {}; } }
function saveAuth(){ try { localStorage.setItem('inv_auth', JSON.stringify(S.auth)); var m = getAuths(); m[S.auth.site] = S.auth; localStorage.setItem('inv_auths', JSON.stringify(m)); } catch (e) {} }
function forgetAuth(site){ try { localStorage.removeItem('inv_auth'); var m = getAuths(); delete m[site]; localStorage.setItem('inv_auths', JSON.stringify(m)); } catch (e) {} }
/** Kunci penyimpanan di HP per tempat (Cabang tetap memakai kunci lama). */
function lsKey(k){ var st = (S.auth && S.auth.site) || 'cabang'; return st === 'cabang' ? k : k + '_' + st; }
function siteNama(k){ var x = (BOOT.sites || []).filter(function(s){ return s.key === k; })[0]; return x ? x.nama : k; }
/** Kode dari label -> { site, kode } dengan awalan terbaru. Kode berawalan lama (MED-012, P-MED-012) ikut dikenali. */
function normKode(k){
  k = String(k || '').toUpperCase().trim();
  var sites = BOOT.sites || [];
  for (var i = 0; i < sites.length; i++) {
    var st = sites[i];
    for (var g in st.prefix) {
      var pf = st.prefix[g];
      if (k.indexOf(pf) === 0 && /^\d+$/.test(k.slice(pf.length))) return { site: st.key, kode: k };
      var lama = (st.lama && st.lama[g]) || [];
      for (var j = 0; j < lama.length; j++) if (k.indexOf(lama[j]) === 0 && /^\d+$/.test(k.slice(lama[j].length))) return { site: st.key, kode: pf + k.slice(lama[j].length) };
    }
  }
  return { site: '', kode: k };
}
/** Tempat pemilik sebuah kode barang (dari awalan kodenya). */
function kodeSite(k){ return normKode(k).site; }
var APP_VER = '16-12-2026 (MAF Poncokusumo, 6 divisi)';
try { var savedLabel = JSON.parse(localStorage.getItem('inv_label3') || 'null'); if (savedLabel) Object.assign(S.label, savedLabel); } catch (e) {}
try { var savedSel = JSON.parse(localStorage.getItem('inv_sel') || 'null'); if (Array.isArray(savedSel)) S.selected = savedSel; } catch (e) {}
if (window.__DEMO_AUTH) S.auth = window.__DEMO_AUTH;

/* ---------- util ---------- */
function $(s, r){ return (r||document).querySelector(s); }
function $$(s, r){ return Array.prototype.slice.call((r||document).querySelectorAll(s)); }
function esc(s){ return String(s == null ? '' : s).replace(/[&<>"']/g, function(c){ return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]; }); }
function rp(n){ return 'Rp ' + Math.round(Number(n)||0).toLocaleString('id-ID'); }
function rpShort(n){ n = Number(n)||0; if (n >= 1e9) return 'Rp ' + (n/1e9).toLocaleString('id-ID',{maximumFractionDigits:2}) + ' M'; if (n >= 1e6) return 'Rp ' + (n/1e6).toLocaleString('id-ID',{maximumFractionDigits:1}) + ' jt'; return rp(n); }
function rpKpi(n){ return rpShort(n).replace(/ (jt|M)$/, '$1'); }
function kcls(k){ return 'badge k-' + String(k||'Belum dicek').replace(/\s+/g,'-'); }
function pad2(n){ return String(n).padStart(2,'0'); }
function firstOfMonth(){ var d = new Date(); return d.getFullYear() + '-' + pad2(d.getMonth()+1) + '-01'; }
function today(){ var d = new Date(); return d.getFullYear() + '-' + pad2(d.getMonth()+1) + '-' + pad2(d.getDate()); }
function fmtTgl(iso){ if (!iso) return ''; var p = iso.slice(0,10).split('-'); return p[2] + '/' + p[1] + '/' + p[0]; }
function fmtWaktu(iso){ if (!iso) return ''; var d = new Date(iso); return d.toLocaleDateString('id-ID',{day:'2-digit',month:'short',year:'numeric'}) + ' ' + d.toLocaleTimeString('id-ID',{hour:'2-digit',minute:'2-digit'}); }
function umur(it){
  if (!it.tgl) return it.umurSheet || '-';
  var p = it.tgl.split('-').map(Number), now = new Date();
  var m = (now.getFullYear() - p[0]) * 12 + (now.getMonth() + 1 - p[1]) - (now.getDate() < p[2] ? 1 : 0);
  if (m < 0) m = 0;
  return Math.floor(m/12) + ' Tahun ' + (m % 12) + ' Bulan';
}
function driveId(url){ var m = String(url||'').match(/(?:\/d\/|id=)([\w-]{20,})/); return m ? m[1] : ''; }
function thumbUrl(url, w){ var id = driveId(url); return id ? 'https://drive.google.com/thumbnail?id=' + id + '&sz=w' + (w||400) : ''; }
function qrUrl(kode){ return (S.appUrl || '') + '?k=' + encodeURIComponent(kode); }
function uniq(arr){ var o = {}; arr.forEach(function(x){ x = String(x||'').trim(); if (x) o[x.toLowerCase()] = o[x.toLowerCase()] || x; }); return Object.keys(o).map(function(k){ return o[k]; }).sort(function(a,b){ return a.localeCompare(b,'id'); }); }
function isAdmin(){ return S.role === 'admin'; }
function linkify(s){ return esc(s).replace(/https?:\/\/[^\s<]+/g, function(u){ return '<a href="' + u + '" target="_blank" rel="noopener">' + (driveId(u) ? 'lihat foto' : u) + '</a>'; }); }
function ph(title, sub){ return '<div class="ph"><div class="grow"><h1>' + esc(title) + '</h1>' + (sub ? '<div class="sub">' + sub + '</div>' : '') + '<span class="bar"></span></div></div>'; }
function stagger(root, sel, step, max){ if (RM) return; $$(sel || ':scope > *', root).forEach(function(el, i){ el.classList.add('rise'); el.style.animationDelay = (Math.min(i, max || 10) * (step || 55)) + 'ms'; }); }
function countUp(el, to, fmt, dur){
  if (RM || !to) { el.textContent = fmt(to); return; }
  var t0 = performance.now(); dur = dur || 1100;
  (function f(t){ var p = Math.min(1, (t - t0) / dur), e = 1 - Math.pow(1 - p, 3); el.textContent = fmt(to * e); if (p < 1) requestAnimationFrame(f); })(t0);
}
function qrMatrix(text, ec){ var q = qrcode(0, ec || 'M'); q.addData(text); q.make(); return q; }
function qrSvg(text){
  var q = qrMatrix(text), n = q.getModuleCount(), d = '';
  for (var r = 0; r < n; r++) for (var c = 0; c < n; c++) if (q.isDark(r, c)) d += 'M' + c + ' ' + r + 'h1v1h-1z';
  return '<svg xmlns="http://www.w3.org/2000/svg" viewBox="-1 -1 ' + (n+2) + ' ' + (n+2) + '" shape-rendering="crispEdges"><rect x="-1" y="-1" width="' + (n+2) + '" height="' + (n+2) + '" fill="#fff"/><path d="' + d + '" fill="#000"/></svg>';
}

var busy = 0;
/* Tombol jadi lingkaran loading (morph). btn._ok() = centang hijau, btn._undo() = kembali seperti semula. */
function morphBtn(btn){
  if (!btn || btn._undo) return btn;
  var row = btn.parentNode, w = btn.offsetWidth, h = btn.offsetHeight || 44, html = btn.innerHTML;
  var sib = row && row.querySelector(':scope > button[data-x]');
  btn.disabled = true; btn.style.width = w + 'px'; btn.style.flex = 'none';
  btn.innerHTML = '<i class="spin-ic"></i>'; btn.setAttribute('aria-busy', 'true');
  if (sib) sib.classList.add('mtr', 'gone');
  if (row) row.classList.add('mrow');
  void btn.offsetWidth;
  btn.classList.add('mtr', 'morph'); btn.style.width = h + 'px';
  btn._ok = function(){ btn.classList.add('okm'); btn.innerHTML = ICON_OK; };
  btn._undo = function(){
    btn._undo = null; btn.classList.remove('morph', 'okm'); btn.style.width = w + 'px';
    btn.innerHTML = html; btn.disabled = false; btn.removeAttribute('aria-busy');
    if (sib) sib.classList.remove('gone');
    setTimeout(function(){ btn.classList.remove('mtr'); btn.style.width = ''; btn.style.flex = ''; if (sib) sib.classList.remove('mtr'); if (row) row.classList.remove('mrow'); }, RM ? 0 : 450);
  };
  return btn;
}
function unmorphAll(){ $$('.btn.morph').forEach(function(b){ if (b._undo) b._undo(); }); $$('.lsite.opening').forEach(function(c){ c.classList.remove('opening'); $$('.ld, .lb', c).forEach(function(x){ x.remove(); }); }); $$('.lsites.picking').forEach(function(x){ x.classList.remove('picking'); }); $$('.lsite.orbing').forEach(function(c){ c.classList.remove('orbing', 'opening'); c.style.height = ''; $$('.orb', c).forEach(function(x){ x.remove(); }); }); }

/* Shared element: elemen asal "terbang" ke elemen tujuan di halaman baru (View Transitions API).
   S.vt = { el: elemen asal, to: selector/fungsi tujuan }. Tanpa dukungan browser: langsung ganti halaman. */
/* Morph kartu bidang: kartu menyempit jadi lingkaran loading (posisinya tetap). */
function morphKartu(b){
  var box = b.closest('.lsites');
  $$('.lsite', box).forEach(function(c){ c.classList.remove('rise'); c.style.animation = 'none'; });
  b.style.height = b.offsetHeight + 'px';
  box.classList.add('picking'); b.classList.add('opening', 'orbing');
  b.insertAdjacentHTML('beforeend', '<b class="orb" aria-hidden="true"></b>');
  try { b.scrollIntoView({ block: 'nearest', behavior: RM ? 'auto' : 'smooth' }); } catch(e){}
  return $('.orb', b);
}
/* Animasi layout: elemen yang ada di tampilan lama & baru (kepala, menu, judul, kartu bidang,
   kotak divisi, baris barang) diberi nama yang sama, jadi bergeser/berubah ukuran dengan halus. */
var VT_ON = false, vtAksi = 0;
['pointerdown', 'keydown'].forEach(function(t){ document.addEventListener(t, function(){ vtAksi = Date.now(); }, true); });
function vtId(x){ return String(x).replace(/[^A-Za-z0-9_-]/g, '_'); }
function vtNama(){
  var used = {};
  $$('[data-vtn]').forEach(function(e){ e.style.viewTransitionName = ''; e.removeAttribute('data-vtn'); });
  function set(el, n){ if (!el || used[n] || el.style.viewTransitionName) return; used[n] = 1; el.style.viewTransitionName = n; el.setAttribute('data-vtn', ''); }
  set($('header.top'), 'vt-head'); set($('#nav'), 'vt-nav');
  set($('#view .ph'), 'vt-ph'); set($('#view .lhero'), 'vt-lhero'); set($('#view .card.login'), 'vt-login');
  $$('#view [data-bidang]').forEach(function(e){ set(e, 'vt-b-' + vtId(e.dataset.bidang || 'semua')); });
  $$('#view .gpk[data-grup]').forEach(function(e){ set(e, 'vt-g-' + vtId(e.dataset.grup)); });
  var n = 0, H = innerHeight;
  $$('#view [data-k]').forEach(function(e){ if (n >= 30) return; var r = e.getBoundingClientRect(); if (!r.height || r.bottom < 0 || r.top > H) return; n++; set(e, 'vt-k-' + vtId(e.dataset.k)); });
}
/* Jalankan perubahan tampilan dengan animasi. v = shared element { el: asal, to: tujuan }. */
function vtMulai(update, v){
  var ok = v || Date.now() - vtAksi < 1200;
  if (!ok || VT_ON || RM || !document.startViewTransition || document.hidden) { update(); return; }
  VT_ON = true; var dst = null; setTimeout(function(){ VT_ON = false; }, 1600);
  vtNama();
  if (v) v.el.style.viewTransitionName = 'vt-hero';
  try {
    var t = document.startViewTransition(function(){
      if (v) v.el.style.viewTransitionName = '';
      update();
      if (v) { dst = typeof v.to === 'function' ? v.to() : $(v.to); if (dst) { dst.classList.remove('rise'); dst.style.animation = 'none'; dst.style.viewTransitionName = 'vt-hero'; } }
      vtNama();
    });
    t.finished.catch(function(){}).then(function(){ VT_ON = false; if (dst) { dst.style.viewTransitionName = ''; dst.style.animation = ''; } });
  } catch (e) { VT_ON = false; if (v) v.el.style.viewTransitionName = ''; update(); }
}
function vtRun(update){
  var v = S.vt; S.vt = null;
  if (v && (!v.el || !document.body.contains(v.el))) v = null;
  vtMulai(update, v);
}
function thumbOf(kode){
  var r = $('#view [data-k="' + kode + '"]'); if (!r) return null;
  var t = $('.thumb, .ph0', r) || r, b = t.getBoundingClientRect();
  return b.bottom > 0 && b.top < innerHeight ? t : null;
}
var busyT = null;
function loading(on){
  busy = Math.max(0, busy + (on ? 1 : -1));
  $('#busy').classList.toggle('on', busy > 0); $('#btnRefresh').classList.toggle('spin', busy > 0);
  var pill = $('#busyPill');
  if (busy > 0 && !busyT && !pill.classList.contains('on')) busyT = setTimeout(function(){ busyT = null; if (busy > 0 && !$('.sheet-bg.saving, .btn.morph, .lsite.opening')) pill.classList.add('on'); }, 450);
  if (!busy) { clearTimeout(busyT); busyT = null; pill.classList.remove('on'); }
}
/* Pesan proses di form yang sedang disimpan */
function saveMsg(t){ var m = $('.sheet-bg.saving .savemsg .tx b'); if (m) m.textContent = t; }
var ICON_OK = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="3" stroke-linecap="round" stroke-linejoin="round"><path d="M5 12l5 5 9-10"/></svg>';
function toast(msg, err){
  $$('.toast').forEach(function(t){ t.remove(); });
  var t = document.createElement('div'); t.className = 'toast' + (err ? ' err' : ''); t.setAttribute('role', 'status');
  t.innerHTML = '<span class="ic">' + (err ? '!' : ICON_OK) + '</span><span>' + esc(msg) + '</span>';
  document.body.appendChild(t);
  setTimeout(function(){ t.classList.add('bye'); setTimeout(function(){ t.remove(); }, 320); }, err ? 4800 : 2600);
}

function api(fn){
  var args = Array.prototype.slice.call(arguments, 1);
  return new Promise(function(res, rej){
    var r = google.script.run.withSuccessHandler(res).withFailureHandler(function(e){
      var msg = (e && e.message) || String(e);
      if (/PIN salah|Sesi (tidak valid|sudah berakhir|ini untuk)|sudah tidak terdaftar/.test(msg)) { logout(true); }
      rej(new Error(msg));
    });
    r[fn].apply(r, [S.auth].concat(args));
  });
}
function run(promise, okMsg){
  loading(true);
  return promise.then(function(x){ loading(false); if (okMsg) toast(okMsg); return x; })
    .catch(function(e){ loading(false); toast(e.message, true); throw e; });
}
function compressImage(file){
  return new Promise(function(res, rej){
    if (!file) return res(null);
    var img = new Image(), url = URL.createObjectURL(file);
    img.onload = function(){
      var max = 1200, s = Math.min(1, max / Math.max(img.width, img.height));
      var c = document.createElement('canvas'); c.width = Math.round(img.width*s); c.height = Math.round(img.height*s);
      c.getContext('2d').drawImage(img, 0, 0, c.width, c.height);
      URL.revokeObjectURL(url);
      res({ data: c.toDataURL('image/jpeg', 0.7).split(',')[1], mime: 'image/jpeg' });
    };
    img.onerror = function(){ rej(new Error('Foto tidak bisa dibaca. Coba format JPG/PNG.')); };
    img.src = url;
  });
}

/* ---------- data ---------- */
function load(force){
  if (S.loaded && !force) return Promise.resolve();
  var t0 = Date.now();
  return run(api('getData')).then(function(d){ applyData(d, t0); });
}
function applyData(d, t0){
  S.semua = d.items; S.recent = d.recent; if (d.appUrl) S.appUrl = d.appUrl; S.serverVer = d.ver || '';
  if (d.site) { S.site = d.site.key; S.siteNama = bidangLabel(); S.prefix = d.site.prefix; }
  if (d.notif) setNotifList(d.notif);
  S.pinjamAktif = d.pinjam || {};
  S.pushKey = d.push || '';
  terapkanBidang();
  S.selected = S.selected.map(function(k){ return normKode(k).kode; }).filter(function(k, i, a){ return S.byKode[k] && a.indexOf(k) === i; });
  S.loaded = true;
  if (t0) S.waktuMuat = { total: Date.now() - t0, server: d.ms || 0 };
  if (d.fotoLamaBasi) segarkanFotoLamaDiam();
}
/** Daftar foto dokumentasi lama diperbarui dari folder Drive di latar (app tidak perlu menunggu). */
function segarkanFotoLamaDiam(){
  api('segarkanFotoLama').then(function(r){
    if (!r || !r.map) return;
    S.items.forEach(function(it){ if (r.map[it.kode]) it.fotoLama = r.map[it.kode]; else delete it.fotoLama; });
    var a = document.activeElement;
    if (['grup', 'list'].indexOf(S.view) >= 0 && !(a && /INPUT|TEXTAREA|SELECT/.test(a.tagName)) && !document.querySelector('.sheet-bg')) { var y = window.scrollY, rm = RM; RM = true; render(); RM = rm; window.scrollTo(0, y); }
  }).catch(function(){});
}
S.hist = {};
/** Ganti/tambah satu barang di data lokal dengan versi dari server. lastCek lama dipertahankan kalau server tidak mengirimnya. */
function applyItem(item){
  if (!item || !item.kode) return;
  gabItem(item);
  var old = S.byKode[item.kode];
  if (item.lastCek === undefined && old) item.lastCek = old.lastCek || '';
  if (old) { if (item.fotos === undefined) item.fotos = old.fotos; if (item.masalah === undefined) item.masalah = old.masalah; }
  if (old) S.items[S.items.indexOf(old)] = item; else S.items.push(item);
  S.byKode[item.kode] = item;
  if (S.semua) { var j = -1; S.semua.forEach(function(x, n){ if (x.kode === item.kode) j = n; }); if (j >= 0) S.semua[j] = item; else S.semua.push(item); }
}
/** Catatan riwayat baru: masuk ke cache riwayat barang & daftar aktivitas terbaru. */
function addEntry(entry){
  if (!entry) return;
  if (S.hist[entry.kode]) S.hist[entry.kode].unshift(entry);
  noteFotos(entry);
  S.recent.unshift(entry); if (S.recent.length > 25) S.recent.length = 25;
}
function removeEntry(kode, waktu){
  var same = function(r){ return r.kode === kode && Math.abs(new Date(r.waktu) - new Date(waktu)) < 1500; };
  if (S.hist[kode]) S.hist[kode] = S.hist[kode].filter(function(r){ return !same(r); });
  S.recent = S.recent.filter(function(r){ return !same(r); });
  var it = S.byKode[kode];
  if (it) {
    if (it.fotos) it.fotos = it.fotos.filter(function(f){ return !same({ kode: kode, waktu: f.waktu }); });
    if (it.masalah && same({ kode: kode, waktu: it.masalah.waktu })) it.masalah = null;
  }
}
/* ---------- notifikasi: barang baru, tugas petugas, laporan rusak, barang dihapus ---------- */
S.notif = { list: [], seen: 0, perm: '', timer: null };
function loadNotifSeen(){ try { S.notif.seen = Number(localStorage.getItem(lsKey('inv_notif_seen'))) || 0; } catch(e){ S.notif.seen = 0; } }
loadNotifSeen();
var NJ = {
  barang: ['var(--ok)', '<path d="M12 5v14M5 12h14"/>', 'Barang baru'],
  tugas:  ['var(--info)', '<path d="M5 12l5 5 9-10"/>', 'Tugas'],
  lapor:  ['var(--bad)', '<path d="M12 4L2.5 20h19z"/><path d="M12 10v4M12 17h.01"/>', 'Laporan rusak'],
  hapus:  ['var(--grey)', '<path d="M4 7h16M9 7V4h6v3M6 7l1 13h10l1-13"/>', 'Dihapus'],
  pinjam: ['var(--info)', '<path d="M3 8l9-5 9 5v8l-9 5-9-5z"/><path d="M3 8l9 5 9-5"/>', 'Peminjaman'],
  kembali: ['var(--ok)', '<path d="M9 14l-4-4 4-4"/><path d="M5 10h9a5 5 0 0 1 0 10h-3"/>', 'Pengembalian'],
  telat:  ['var(--bad)', '<circle cx="12" cy="12" r="9"/><path d="M12 7v5l3 2"/>', 'Terlambat']
};
function notifMine(n){ var me = myName().toLowerCase(); return !!me && String(n.oleh || '').split(',').some(function(x){ return x.trim().toLowerCase() === me; }); }
function notifUnread(){ return S.notif.list.filter(function(n){ return n.id > S.notif.seen && !notifMine(n); }); }
function setNotifList(list){ S.notif.list = (list || []).slice().sort(function(a, b){ return b.id - a.id; }).slice(0, 30); drawNotifBadge(); }
function drawNotifBadge(){
  var b = $('#notifBadge'); if (!b) return;
  var n = S.role ? notifUnread().length : 0;
  b.textContent = n > 9 ? '9+' : n; b.style.display = n ? '' : 'none';
}
function waktuRel(iso){
  var m = Math.round((Date.now() - new Date(iso).getTime()) / 60000);
  if (m < 1) return 'baru saja'; if (m < 60) return m + ' menit lalu';
  var h = Math.round(m / 60); if (h < 24) return h + ' jam lalu';
  return lamaHari(iso) + ' · ' + new Date(iso).toLocaleTimeString('id-ID', { hour: '2-digit', minute: '2-digit' });
}
function stopNotifPoll(){ if (S.notif.timer) clearInterval(S.notif.timer); S.notif.timer = null; }
function startNotifPoll(){ stopNotifPoll(); S.notif.timer = setInterval(pollNotif, 60000); }
document.addEventListener('visibilitychange', function(){ if (!document.hidden && S.role && S.loaded) pollNotif(); });
function pollNotif(){
  if (!S.role || S.notif.busy) return;
  var max = S.notif.list.reduce(function(m, n){ return Math.max(m, n.id); }, 0);
  S.notif.busy = true;
  api('getNotif', max).then(function(arr){
    S.notif.busy = false;
    if (!arr || !arr.length) return;
    var known = {}; S.notif.list.forEach(function(n){ known[n.id] = 1; });
    var baru = arr.filter(function(n){ return !known[n.id]; });
    if (!baru.length) return;
    setNotifList(baru.concat(S.notif.list));
    var lain = baru.filter(function(n){ return !notifMine(n); });
    if (!lain.length) return;
    var b = $('#btnNotif'); if (b) { b.classList.remove('ring'); void b.offsetWidth; b.classList.add('ring'); }
    toast(lain[0].judul + (lain.length > 1 ? ' (+' + (lain.length - 1) + ' lainnya)' : ''));
    toTop({ type: 'mm-notify', items: lain.slice(0, 3).map(function(n){ return { id: S.site + '-' + n.id, title: n.judul, body: (n.isi ? n.isi + ' · ' : '') + 'oleh ' + n.oleh }; }) });
    if (lain.some(function(n){ return n.j !== 'tugas'; })) segarkanDiam();
    if (lain.some(function(n){ return n.pj; })) { S.pj.list = null; if (S.view === 'pinjam') loadPinjam().then(function(){ if (S.view === 'pinjam') renderPinjam(); }); }
    if (lain.some(function(n){ return n.j === 'tugas'; }) && S.tugas.data) loadTugas(true, true).then(function(){ if (S.view === 'tugas' && !document.querySelector('.sheet-bg')) renderTugasKeep(); }).catch(function(){});
    var pn = $('#notifList'); if (pn) drawNotifList();
  }).catch(function(){ S.notif.busy = false; });
}
/** Ambil data barang terbaru tanpa layar loading (setelah ada barang baru / laporan dari petugas lain). */
function segarkanDiam(){
  api('getData').then(function(d){
    S.semua = d.items; S.recent = d.recent; terapkanBidang();
    var a = document.activeElement, sibuk = (a && /INPUT|TEXTAREA|SELECT/.test(a.tagName)) || document.querySelector('.sheet-bg');
    S.pinjamAktif = d.pinjam || S.pinjamAktif;
    if (!sibuk && ['list', 'dash', 'perhatian', 'grup'].indexOf(S.view) >= 0) { var y = window.scrollY, rm = RM; RM = true; render(); RM = rm; window.scrollTo(0, y); }
    else drawNotifBadge();
  }).catch(function(){});
}
function notifRow(n){
  var j = NJ[n.j] || NJ.barang, baru = n.id > S.notif.seen && !notifMine(n);
  return '<div class="nrow' + (baru ? ' baru' : '') + '" data-nid="' + n.id + '" role="button" tabindex="0">' +
    '<span class="ni" style="background:' + j[0] + '"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round">' + j[1] + '</svg></span>' +
    '<div class="grow"><div class="nt">' + esc(n.judul) + '</div>' + (n.isi ? '<div class="nd">' + esc(n.isi) + '</div>' : '') +
    '<div class="nm2">' + esc(j[2]) + ' · oleh ' + esc(n.oleh || '-') + ' · ' + esc(waktuRel(n.t)) + '</div></div></div>';
}
function permHtml(){
  var p = S.notif.perm;
  if (!S.wrapper) return '<div class="nperm">Notifikasi muncul di sini selama app terbuka. Supaya muncul juga di HP, buka app lewat link aplikasi (GitHub).</div>';
  var tes = '<button type="button" class="btn sm" id="pushTes">Kirim notifikasi tes</button>';
  if (p === 'granted' && S.pushOk) return '<div class="nperm"><span class="grow">Notifikasi HP aktif, tetap muncul walau app ditutup. Kegiatanmu sendiri tidak dikirim ke HP-mu.</span>' + tes + '</div><div id="pushHasil"></div>';
  if (p === 'granted' && S.pushGagal) return '<div class="nperm">Notifikasi HP aktif, tapi HP/browser ini hanya bisa menampilkannya saat app terbuka atau baru ditinggal' + (S.pushAlasan ? ' (' + esc(S.pushAlasan) + ')' : '') + '.' + (/iPhone|iPad/.test(navigator.userAgent) ? ' Di iPhone: tambahkan app ke Layar Utama (Bagikan → Tambah ke Layar Utama) lalu buka dari ikonnya.' : '') + '</div>';
  if (p === 'granted' && !S.pushKey) return '<div class="nperm">Notifikasi HP belum bisa dikirim saat app ditutup: server belum siap. Admin: di Apps Script jalankan <b>setup</b>, izinkan aksesnya, lalu Deploy versi baru.</div>';
  if (p === 'granted' && S.pushErr) return '<div class="nperm"><span class="grow">HP ini gagal didaftarkan untuk notifikasi: ' + esc(S.pushErr) + '</span><button type="button" class="btn sm" id="pushUlang">Coba lagi</button></div>';
  if (p === 'granted' && S.pushT && Date.now() - S.pushT > 8000) return '<div class="nperm"><span class="grow">Notifikasi HP belum bisa muncul saat app ditutup: halaman aplikasi di <b>GitHub belum diperbarui</b>. Ganti <b>index.html</b> dan <b>sw.js</b> di GitHub dengan versi terbaru, lalu buka app lagi.</span><button type="button" class="btn sm" id="pushUlang">Coba lagi</button></div>';
  if (p === 'granted') return '<div class="nperm"><span class="grow">Notifikasi HP aktif. Mendaftarkan HP ini…</span><button type="button" class="btn sm" id="pushUlang">Daftar ulang</button></div>';
  if (p === 'denied') return '<div class="nperm">Notifikasi HP diblokir. Izinkan lewat Chrome: ikon gembok / Setelan situs → Notifikasi.</div>';
  if (p === 'unsupported') return '<div class="nperm">HP/browser ini belum mendukung notifikasi.</div>';
  return '<div class="nperm"><span class="grow">Tampilkan juga di notifikasi HP?</span><button type="button" class="btn sm pri" id="permBtn">Nyalakan</button></div>';
}
/* Notifikasi HP walau app ditutup: wrapper GitHub berlangganan push, server menyimpan HP ini per tempat. */
S.pushSite = ''; S.pushEndpoint = ''; S.pushOk = false; S.pushGagal = false;
function pushDaftar(){
  if (!S.wrapper || !S.role || !S.pushKey || S.notif.perm !== 'granted' || S.pushSite === S.site) return;
  S.pushSite = S.site; S.pushT = Date.now();
  toTop({ type: 'mm-push-on', key: S.pushKey });
  setTimeout(function(){ var pb = $('#permBox'); if (pb && !S.pushOk) pb.innerHTML = permHtml(); }, 8500);
}
function pushTerdaftar(ep){
  S.pushEndpoint = ep; S.pushT = 0;
  if (!S.role) return;
  api('daftarPush', { endpoint: ep }).then(function(){ S.pushOk = true; S.pushGagal = false; S.pushErr = ''; var pb = $('#permBox'); if (pb) pb.innerHTML = permHtml(); })
    .catch(function(e){ S.pushSite = ''; S.pushErr = (e && e.message) || 'gagal'; var pb = $('#permBox'); if (pb) pb.innerHTML = permHtml(); });
}
/** Notifikasi bawaan aktif: sekali setelah masuk, tawarkan izin notifikasi (browser wajib minta izin pengguna). */
/** Kirim notifikasi tes ke HP sendiri lewat server, lalu tampilkan hasilnya (untuk mencari penyebab kalau tidak muncul). */
function tesNotifHP(btn){
  var box = $('#pushHasil'); btn.disabled = true; btn.textContent = 'Mengirim…';
  api('tesPush').then(function(r){
    btn.disabled = false; btn.textContent = 'Kirim notifikasi tes';
    var ok = (r.hp || []).filter(function(h){ return h.kode >= 200 && h.kode < 300; });
    var msg;
    if (r.kunci !== 'ok') msg = '<b>Server belum siap</b> (kunci notifikasi: ' + esc(r.kunci) + (r.bigint ? '' : ', runtime V8 mati') + '). Admin: jalankan <b>cekNotifikasi</b> di Apps Script dan kirim isi lognya.';
    else if (r.izin === false) msg = '<b>Server belum diizinkan mengirim notifikasi HP.</b> Admin: buka Apps Script, pilih fungsi <b>cekNotifikasi</b> → <b>Run</b> → <b>Review permissions</b>. Di jendela izin centang <b>semua</b> (termasuk <b>Terhubung ke layanan eksternal</b>) lalu <b>Allow</b>. Setelah itu tes lagi.';
    else if (r.err) msg = '<b>Server gagal mengirim:</b> ' + esc(r.err);
    else if (!(r.hp || []).length) msg = '<b>HP ini belum terdaftar di server</b> (' + r.semua + ' HP lain terdaftar). Pencet <b>Daftar ulang</b>, atau tutup app lalu buka lagi.' + (r.err ? ' ' + esc(r.err) : '');
    else if (ok.length) msg = '<b>Terkirim ke ' + ok.length + ' HP kamu.</b> Tutup app sekarang (kembali ke layar utama HP); notifikasi tes muncul dalam beberapa detik. Kalau tidak muncul: cek Setelan HP → Aplikasi → Chrome → Notifikasi, dan matikan mode hemat baterai untuk Chrome.';
    else msg = '<b>Server gagal mengirim.</b> ' + r.hp.map(function(h){ return esc(h.host) + ': kode ' + h.kode + ' ' + esc(h.pesan || ''); }).join('<br>');
    if (box) box.innerHTML = '<div class="' + (ok.length ? 'okbox' : 'warnbox') + '">' + msg + '</div>';
  }).catch(function(e){ btn.disabled = false; btn.textContent = 'Kirim notifikasi tes'; if (box) box.innerHTML = '<div class="warnbox">' + esc(e.message) + '</div>'; });
}
function tawarNotif(){
  if (!S.wrapper || !S.role || S.notif.perm !== 'default' || document.querySelector('.sheet-bg')) return;
  var last = 0; try { last = Number(localStorage.getItem('inv_notif_tanya')) || 0; } catch(e){}
  if (Date.now() - last < 3 * 864e5) return;
  try { localStorage.setItem('inv_notif_tanya', String(Date.now())); } catch(e){}
  var bg = modal('Nyalakan notifikasi', '<p style="margin-top:0">Supaya tidak ketinggalan kabar walau app sedang ditutup:</p>' +
    '<ul class="small" style="margin:0 0 14px;padding-left:18px;line-height:1.7"><li>Peminjaman baru & barang <b>terlambat dikembalikan</b></li><li>Barang baru & laporan rusak</li></ul>' +
    '<button type="button" class="btn pri block" id="nyalaNotif" style="min-height:50px">Nyalakan notifikasi</button>' +
    '<button type="button" class="btn ghost block" data-x style="margin-top:8px">Nanti saja</button>' +
    '<p class="small muted" style="margin:10px 0 0;text-align:center">Pilih <b>Izinkan</b> saat HP bertanya.</p>');
  $('#nyalaNotif', bg).onclick = function(){ toTop({ type: 'mm-notif-perm' }); bg._close(); };
}
function drawNotifList(){
  var el = $('#notifList'); if (!el) return;
  el.innerHTML = S.notif.list.length ? S.notif.list.map(notifRow).join('') : '<p class="muted" style="text-align:center;margin:18px 0">Belum ada notifikasi. Barang baru, peminjaman, laporan rusak, dan barang dihapus akan muncul di sini.</p>';
}
function openNotif(){
  var bg = modal('Notifikasi', '<div id="permBox">' + permHtml() + '</div><div class="nlist" id="notifList"></div>');
  drawNotifList();
  var max = S.notif.list.reduce(function(m, n){ return Math.max(m, n.id); }, 0);
  S.notif.seen = Math.max(S.notif.seen, max); try { localStorage.setItem(lsKey('inv_notif_seen'), String(S.notif.seen)); } catch(e){}
  setTimeout(drawNotifBadge, 0);
  bg.addEventListener('click', function(e){
    if (e.target.closest('#permBtn')) { toTop({ type: 'mm-notif-perm' }); return; }
    if (e.target.closest('#pushUlang')) { S.pushSite = ''; S.pushErr = ''; S.pushGagal = false; pushDaftar(); var pb = $('#permBox'); if (pb) pb.innerHTML = permHtml(); return; }
    if (e.target.closest('#pushTes')) { tesNotifHP(e.target.closest('#pushTes')); return; }
    var r = e.target.closest('[data-nid]'); if (!r) return;
    var n = S.notif.list.filter(function(x){ return String(x.id) === r.dataset.nid; })[0]; if (!n) return;
    bg._close();
    if (n.j === 'tugas') go('tugas');
    else if (n.pj) { S.pj.list = null; loadPinjam().then(function(){ var x = pjById(n.pj); if (x && x.sisa.length) go('pinjamKembali', n.pj); else go('pinjam'); }); }
    else if (n.kode && S.byKode[normKode(n.kode).kode]) go('item', normKode(n.kode).kode);
    else if (n.kode) load(true).then(function(){ if (S.byKode[n.kode]) go('item', n.kode); else toast('Barang ' + n.kode + ' sudah tidak ada', true); });
  });
  pollNotif();
}

/* ---------- foto barang: foto utama + foto lama dari riwayat jadi satu ---------- */
var PERHATIAN = ['Hilang', 'Rusak berat', 'Rusak ringan', 'Servis'];
var KCOL = { 'Baik':'var(--ok)', 'Rusak ringan':'var(--warn)', 'Rusak berat':'var(--bad)', 'Hilang':'var(--bad)', 'Servis':'var(--info)', 'Belum dicek':'#B5AC9E' };
var DRIVE_RE = /https:\/\/drive\.google\.com\/file\/d\/[\w-]+\/view/g;
var JENIS_FOTO = { Cek: 'Foto cek', Lapor: 'Foto lapor rusak', Edit: 'Foto utama lama', Pindah: 'Foto pindah' };
var ICON_CAM = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><path d="M4 8h3l2-3h6l2 3h3v11H4z"/><circle cx="12" cy="13" r="3.5"/></svg>';
/** Semua foto satu barang, terbaru dulu (foto utama paling depan). */
function fotosOf(it){
  var out = [], seen = {};
  var add = function(url, ket, waktu){ if (!url || seen[url]) return; seen[url] = 1; out.push({ url: url, ket: ket, waktu: waktu || '' }); };
  if (it.foto) add(it.foto, 'Foto utama', '');
  (it.fotos || []).slice().sort(function(a, b){ return a.waktu < b.waktu ? 1 : -1; }).forEach(function(f){ add(f.url, JENIS_FOTO[f.jenis] || 'Foto', f.waktu); });
  [].concat(it.fotoLama || []).forEach(function(id){ add(lamaUrl(id), 'Foto dokumentasi', ''); });
  return out;
}
function lamaUrl(id){ return 'https://drive.google.com/file/d/' + id + '/view'; }
function coverOf(it){ return it.foto || (it.fotos && it.fotos.length ? it.fotos[it.fotos.length - 1].url : '') || (it.fotoLama ? lamaUrl([].concat(it.fotoLama)[0]) : ''); }
function ketBersih(t){ return String(t || '').split('\n').filter(function(l){ return !/^Foto( utama)?( lama)?:/i.test(l.trim()); }).join('\n').trim(); }
function noteFotos(entry){
  var it = entry && S.byKode[entry.kode]; if (!it) return;
  var m = String(entry.keterangan || '').match(DRIVE_RE) || [];
  if (m.length) it.fotos = (it.fotos || []).concat(m.map(function(u){ return { url: u, waktu: entry.waktu, jenis: entry.jenis }; }));
  if (entry.jenis === 'Cek' || entry.jenis === 'Lapor' || (entry.jenis === 'Edit' && /Kondisi:/.test(entry.keterangan || '')))
    it.masalah = PERHATIAN.indexOf(it.kondisi) >= 0 ? { waktu: entry.waktu, jenis: entry.jenis, petugas: entry.petugas, ket: ketBersih(entry.keterangan) } : null;
}
/* Jenis kerusakan: disimpan di baris pertama keterangan Riwayat ("Jenis kerusakan: Pecah, Konslet") */
var KERUSAKAN = {
  'Rusak berat': ['Mati total', 'Pecah', 'Konslet', 'Terbakar', 'Kena air', 'Layar rusak', 'Patah', 'Baterai rusak', 'Suara rusak', 'Tidak terbaca'],
  'Rusak ringan': ['Retak', 'Copot', 'Berkarat', 'Longgar', 'Lecet / gores', 'Penyok', 'Tombol macet', 'Kabel terkelupas', 'Suara kresek', 'Aksesori kurang']
};
function jenisRusak(it){
  var m = it && it.masalah && /^Jenis kerusakan:\s*(.+)$/m.exec(it.masalah.ket || '');
  return m ? m[1].split(',').map(function(x){ return x.trim(); }).filter(String) : [];
}
function ketTanpaJenis(t){ return String(t || '').replace(/^Jenis kerusakan:.*(\n|$)/m, '').trim(); }
function kerusakanField(kondisi, pilih){
  pilih = pilih || [];
  return '<button type="button" class="klink" data-panduan>' + ICON_HELP + '<span class="grow">Bingung rusak berat atau ringan? Cari di panduan</span><span aria-hidden="true">›</span></button>' +
    '<div class="f krsk' + (KERUSAKAN[kondisi] ? '' : ' hidden') + '"><span>Jenis kerusakan <small class="muted">(boleh lebih dari satu)</small></span>' +
    '<input type="hidden" name="kerusakan" value="' + esc(pilih.join(', ')) + '"><div class="kchips">' + kchips(kondisi, pilih) + '</div></div>';
}
function kchips(kondisi, pilih){
  var list = (KERUSAKAN[kondisi] || []).slice();
  pilih.forEach(function(j){ if (list.indexOf(j) < 0 && KERUSAKAN[kondisi]) list.push(j); });
  return list.map(function(j){ return '<button type="button" class="kchip" data-kr="' + esc(j) + '" aria-pressed="' + (pilih.indexOf(j) >= 0) + '">' + esc(j) + '</button>'; }).join('');
}
/* Pasang perilaku pilihan jenis kerusakan pada form (ikut berganti saat kondisi diganti) */
function bindKerusakan(bg){
  var f = $('form', bg), box = $('.krsk', bg); if (!f || !box) return bg;
  var hid = f.elements.kerusakan, selK = f.elements.kondisi, prevK = selK.value, mem = {};
  var cur = function(){ return hid.value ? hid.value.split(',').map(function(x){ return x.trim(); }).filter(String) : []; };
  box.onclick = function(e){
    var b = e.target.closest('[data-kr]'); if (!b) return;
    var on = b.getAttribute('aria-pressed') !== 'true'; b.setAttribute('aria-pressed', String(on));
    hid.value = $$('[data-kr][aria-pressed=true]', box).map(function(x){ return x.dataset.kr; }).join(', ');
  };
  selK.addEventListener('change', function(){
    // pilihan tiap kondisi diingat, jadi ganti kondisi bolak-balik tidak menghapus pilihan
    if (KERUSAKAN[prevK]) mem[prevK] = cur();
    var k = selK.value, keep = KERUSAKAN[k] ? (mem[k] || []) : []; prevK = k;
    hid.value = keep.join(', '); $('.kchips', box).innerHTML = kchips(k, keep);
    box.classList.toggle('hidden', !KERUSAKAN[k]);
  });
  var pl = $('[data-panduan]', bg);
  if (pl) pl.onclick = function(){
    krskPicker(function(k, j){
      if (selK.value !== k) { selK.value = k; selK.dispatchEvent(new Event('change')); }
      var b = $$('[data-kr]', box).filter(function(x){ return x.dataset.kr === j; })[0];
      if (b && b.getAttribute('aria-pressed') !== 'true') b.click();
      toast('Dipilih: ' + k + ' · ' + j);
      box.classList.remove('hidden');
      var ket = $('textarea', f); if (ket && !ket.value && window.innerWidth > 600) ket.focus();
    });
  };
  return bg;
}
/* Panduan kategori kerusakan: penjelasan tiap jenis, dipakai di menu Kategori Kerusakan & form Lapor/Cek */
var KERUSAKAN_INFO = {
  'Mati total': 'Tidak menyala sama sekali, padahal listrik atau baterai normal. Mis. speaker, mixer, kamera tidak hidup.',
  'Pecah': 'Bodi atau bagian utama pecah sampai tidak berfungsi atau tidak aman. Mis. layar TV, lensa, casing pecah.',
  'Konslet': 'Korsleting: bau gosong, keluar percikan, atau bikin listrik/MCB turun saat dicolok.',
  'Terbakar': 'Ada bagian yang hangus, meleleh, atau berasap.',
  'Kena air': 'Terendam, kehujanan, atau kemasukan air lalu tidak normal lagi.',
  'Layar rusak': 'Layar bergaris, blank, bercak hitam/putih, atau layar sentuh tidak merespons.',
  'Patah': 'Bagian penting patah: stand, engsel, kaki tripod, konektor, gagang.',
  'Baterai rusak': 'Baterai menggembung, bocor, panas, atau tidak mau dicas.',
  'Suara rusak': 'Suara tidak keluar sama sekali, atau pecah parah sampai tidak bisa dipakai.',
  'Tidak terbaca': 'Tidak terdeteksi perangkat lain: kartu memori, flashdisk, kabel data, port HDMI/USB.',
  'Retak': 'Retak kecil di bodi, tapi barang masih berfungsi normal.',
  'Copot': 'Bagian kecil lepas: tutup, kenop, karet kaki, sekrup, penutup baterai.',
  'Berkarat': 'Karat di bodi, rangka, atau konektor. Barang masih bisa dipakai.',
  'Longgar': 'Konektor, jack, atau engsel goyang; kadang putus-nyambung.',
  'Lecet / gores': 'Cat mengelupas, goresan, atau bekas benturan di luar.',
  'Penyok': 'Bodi penyok, tapi barang masih bisa dipakai.',
  'Tombol macet': 'Tombol atau kenop seret, harus ditekan berkali-kali.',
  'Kabel terkelupas': 'Pelindung luar kabel sobek, kabel di dalamnya masih utuh dan tertutup.',
  'Suara kresek': 'Ada noise atau kresek, tapi suara masih keluar.',
  'Aksesori kurang': 'Kelengkapan hilang: remote, adaptor, tas, tutup lensa, dudukan.'
};
var KRSK_SIFAT = {
  'Rusak berat': 'Barang tidak bisa dipakai untuk fungsinya, atau berbahaya kalau dipakai. Perlu servis besar atau diganti.',
  'Rusak ringan': 'Barang masih bisa dipakai. Kerusakannya kecil atau hanya di luar, bisa dibenerin sendiri atau dengan biaya kecil.'
};
var ICON_HELP = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="9.5"/><path d="M9.3 9.2a2.8 2.8 0 0 1 5.4 1c0 1.9-2.7 2.4-2.7 4"/><path d="M12 17.6h.01"/></svg>';
function krskCari(q){
  var w = String(q || '').toLowerCase().trim().split(/\s+/).filter(String), out = [];
  ['Rusak berat', 'Rusak ringan'].forEach(function(k){
    KERUSAKAN[k].forEach(function(j){
      var hay = (j + ' ' + (KERUSAKAN_INFO[j] || '') + ' ' + k).toLowerCase();
      if (w.every(function(x){ return hay.indexOf(x) >= 0; })) out.push({ k: k, j: j, d: KERUSAKAN_INFO[j] || '' });
    });
  });
  return out;
}
function krskTandai(t, q){
  var h = esc(t), w = String(q || '').trim().split(/\s+/).filter(function(x){ return x.length > 1; });
  w.forEach(function(x){ h = h.replace(new RegExp('(' + esc(x).replace(/[.*+?^$(){}|[\]\\]/g, '\\$&') + ')', 'ig'), '<mark>$1</mark>'); });
  return h;
}
function krskHitung(){
  var c = {};
  perhatianItems().forEach(function(i){ if (!KERUSAKAN[i.kondisi]) return; jenisRusak(i).forEach(function(j){ var k = i.kondisi + '|' + j; c[k] = (c[k] || 0) + 1; }); });
  return c;
}
function krskList(q, cnt, pick){
  var res = krskCari(q);
  if (!res.length) return '<div class="card kempty"><b>"' + esc(q) + '" tidak ada di daftar</b><p>Pakai patokan: kalau barang masih bisa dipakai, pilih <b>rusak ringan</b>. Kalau tidak bisa dipakai atau berbahaya, pilih <b>rusak berat</b>. Lalu jelaskan di keterangan.</p></div>';
  return ['Rusak berat', 'Rusak ringan'].map(function(k){
    var rows = res.filter(function(r){ return r.k === k; }); if (!rows.length) return '';
    return '<section class="kgrp ' + (k === 'Rusak berat' ? 'b' : 'r') + '"><div class="khd"><span class="kdot"></span><div class="grow"><h2>' + k + '</h2><p>' + esc(KRSK_SIFAT[k]) + '</p></div></div>' +
      rows.map(function(r){
        var n = cnt ? (cnt[k + '|' + r.j] || 0) : 0;
        return '<button type="button" class="kj" data-kk="' + k + '" data-kj="' + esc(r.j) + '"><span class="grow"><b>' + krskTandai(r.j, q) + '</b><small>' + krskTandai(r.d, q) + '</small></span>' +
          (pick ? '<span class="kpick">Pilih</span>' : n ? '<span class="kn">' + n + ' barang</span>' : '') + '</button>';
      }).join('') + '</section>';
  }).join('');
}
function krskPatokan(){
  return '<div class="card kpat"><div class="eyebrow">Bingung rusak berat atau ringan? Pakai patokan ini</div><ol>' +
    '<li><b>Masih bisa dipakai untuk fungsinya?</b>Ya → rusak ringan. Tidak → rusak berat.</li>' +
    '<li><b>Ada bahaya?</b>Bau gosong, percikan, berasap, baterai menggembung, atau kabel dalam kelihatan → rusak berat. Cabut dan jangan dipakai dulu.</li>' +
    '<li><b>Masih ragu?</b>Pilih rusak berat dan ceritakan di keterangan. Admin bisa mengubahnya nanti.</li></ol></div>';
}
function renderKategori(){
  var cnt = krskHitung(), rusak = perhatianItems().filter(function(i){ return KERUSAKAN[i.kondisi]; });
  var nB = rusak.filter(function(i){ return i.kondisi === 'Rusak berat'; }).length, belum = rusak.filter(function(i){ return !jenisRusak(i).length; }).length;
  var Q = S.krskQ || '';
  $('#view').innerHTML = ph('Kategori Kerusakan', '20 jenis · ' + nB + ' rusak berat, ' + (rusak.length - nB) + ' rusak ringan saat ini') +
    '<div class="gsearch">' + ICON_SEARCH + '<input type="search" id="kq" placeholder="Cari kerusakan, mis. layar, kabel, air…" value="' + esc(Q) + '" aria-label="Cari jenis kerusakan" autocomplete="off"><button class="x' + (Q ? '' : ' hidden') + '" id="kqx" aria-label="Hapus pencarian">×</button></div>' +
    krskPatokan() +
    '<div id="kList">' + krskList(Q, cnt) + '</div>' +
    '<div class="card"><div class="eyebrow" style="margin-bottom:8px">Kondisi lain</div><p class="small" style="margin:0 0 6px"><b>Servis</b>: barang sedang dibawa ke tukang servis atau menunggu suku cadang.</p><p class="small" style="margin:0"><b>Hilang</b>: barang tidak ditemukan di lokasinya dan tidak sedang dipinjam.</p></div>' +
    (belum ? '<div class="card kbelum"><p class="small grow" style="margin:0"><b>' + belum + ' barang rusak</b> belum punya jenis kerusakan. Buka barangnya di Perhatian, lalu pilih <b>Update kondisi</b>.</p><button class="btn sm" id="kBelum">Buka Perhatian</button></div>' : '');
  stagger($('#view'), ':scope > *', 60);
  var t;
  $('#kq').oninput = function(e){ $('#kqx').classList.toggle('hidden', !e.target.value); clearTimeout(t); t = setTimeout(function(){ S.krskQ = e.target.value; $('#kList').innerHTML = krskList(S.krskQ, krskHitung()); }, 150); };
  $('#kqx').onclick = function(){ $('#kq').value = ''; this.classList.add('hidden'); S.krskQ = ''; $('#kList').innerHTML = krskList('', krskHitung()); $('#kq').focus(); };
  if ($('#kBelum')) $('#kBelum').onclick = function(){ S.perh = { k: '', grup: '', j: '' }; go('perhatian'); };
  $('#kList').onclick = function(e){
    var b = e.target.closest('[data-kj]'); if (!b) return;
    var k = b.dataset.kk, j = b.dataset.kj;
    if (!(krskHitung()[k + '|' + j])) { toast('Belum ada barang ' + k.toLowerCase() + ' dengan kerusakan "' + j + '".'); return; }
    S.perh = { k: k, grup: '', j: j }; go('perhatian');
  };
}
function openKategori(el){ if (el) S.vt = { el: el, to: '.ph' }; go('kategori'); }
/* Dari form Lapor/Cek: cari jenis kerusakan lalu pilih, kondisi & pilihan langsung terisi */
function krskPicker(onPick){
  var bg = modal('Cari jenis kerusakan', '<div class="ksheet"><div class="gsearch">' + ICON_SEARCH + '<input type="search" id="kpq" placeholder="Apa yang rusak? mis. layar, kabel, air…" aria-label="Cari jenis kerusakan" autocomplete="off"></div>' +
    '<div id="kpPat">' + krskPatokan() + '</div><div id="kpList">' + krskList('', null, true) + '</div></div>');
  var t, q = $('#kpq', bg);
  q.oninput = function(){ clearTimeout(t); t = setTimeout(function(){ $('#kpPat', bg).classList.toggle('hidden', !!q.value.trim()); $('#kpList', bg).innerHTML = krskList(q.value, null, true); }, 120); };
  $('#kpList', bg).onclick = function(e){ var b = e.target.closest('[data-kj]'); if (!b) return; onPick(b.dataset.kk, b.dataset.kj); bg._close(); };
  return bg;
}
function hargaBrg(it){ return Number(it.total) || (Number(it.harga) || 0) * (Number(it.qty) || 1); }
function perhatianItems(){ return (S.items || []).filter(function(i){ return PERHATIAN.indexOf(i.kondisi) >= 0; }); }
function tglW(iso){ return iso ? new Date(iso).toLocaleDateString('id-ID', { day: 'numeric', month: 'short', year: 'numeric' }) : ''; }
function lamaHari(iso){
  if (!iso) return ''; var d0 = new Date(iso), n = new Date(); d0.setHours(0,0,0,0); n.setHours(0,0,0,0);
  var h = Math.round((n - d0) / 864e5); return h <= 0 ? 'hari ini' : h === 1 ? 'kemarin' : h + ' hari lalu';
}
function lightbox(list, i){
  var bg = modal('Foto barang', '<div class="lbox"><img id="lbImg" alt=""><p class="small" id="lbCap" style="margin:10px 0 8px"></p>' +
    '<div class="row wrap" style="justify-content:center;gap:8px"><button type="button" class="btn sm" id="lbPrev">‹ Sebelumnya</button><a class="btn sm" id="lbDrive" target="_blank" rel="noopener">Buka di Drive</a><button type="button" class="btn sm" id="lbNext">Berikutnya ›</button></div></div>');
  function show(){
    var f = list[i];
    $('#lbImg', bg).src = thumbUrl(f.url, 1600);
    $('#lbCap', bg).textContent = (i + 1) + ' / ' + list.length + ' · ' + f.ket + (f.waktu ? ' · ' + fmtWaktu(f.waktu) : '');
    $('#lbDrive', bg).href = f.url; $('#lbPrev', bg).disabled = i === 0; $('#lbNext', bg).disabled = i === list.length - 1;
  }
  $('#lbPrev', bg).onclick = function(){ if (i > 0) { i--; show(); } };
  $('#lbNext', bg).onclick = function(){ if (i < list.length - 1) { i++; show(); } };
  show(); return bg;
}
function saveSel(){ try { localStorage.setItem('inv_sel', JSON.stringify(S.selected)); } catch(e){} }
function saveLabel(){ try { localStorage.setItem('inv_label3', JSON.stringify(S.label)); } catch(e){} }

/* ---------- splash ---------- */
var splashT0 = Date.now();
function hideSplash(){
  var sp = $('#splash'); if (!sp || sp.classList.contains('out')) return;
  var wait = RM ? 0 : Math.max(0, 1200 - (Date.now() - splashT0));
  setTimeout(function(){
    var app = $('#app'); if (!RM) app.classList.add('reveal');
    sp.classList.add('out');
    setTimeout(function(){ sp.remove(); app.classList.remove('reveal'); }, RM ? 0 : 1100);
  }, wait);
}

/* ---------- navigation ---------- */
var MAIN = ['list','scan','pinjam','perhatian','dash','label'];
function go(view, kode, replace){
  stopScan(); if (view !== 'scan') S.scanAuto = false;
  if (!replace && (S.view !== view || S.kode !== kode)) S.stack.push({ v: S.view, k: S.kode });
  if (S.stack.length > 30) S.stack.shift();
  if (view === 'item' && kode && !S.vt && S.view !== 'item') { var src = thumbOf(kode); if (src) S.vt = { el: src, to: '.hero' }; }
  S.view = view; S.kode = kode || null;
  try { google.script.history.replace(null, kode && view === 'item' ? { kode: kode } : {}); } catch(e){}
  vtRun(function(){ render(); window.scrollTo(0, 0); });
}
function back(){
  var p = S.stack.pop(); stopScan();
  if (!p) return go('list', null, true);
  var dari = S.view === 'item' ? S.kode : null, hero = dari && $('.hero');
  S.view = p.v; S.kode = p.k;
  if (hero) S.vt = { el: hero, to: function(){ return thumbOf(dari); } };
  vtRun(render);
}
function moveInd(){
  var nav = $('#nav'), on = $('#nav button.on'), ind = $('#navInd');
  if (!on || nav.classList.contains('hidden')) { ind.style.opacity = 0; return; }
  var ic = $('svg', on), a = nav.getBoundingClientRect(), r = ic.getBoundingClientRect();
  ind.classList.remove('v'); ind.style.width = ''; ind.style.height = '';
  var pos = 'translate(' + (r.left - a.left + r.width / 2 - ind.offsetWidth / 2) + 'px,' + (r.top - a.top + r.height / 2 - ind.offsetHeight / 2) + 'px)';
  if (!ind.style.transform) { ind.style.transition = 'none'; ind.style.transform = pos; void ind.offsetWidth; ind.style.transition = ''; }
  ind.style.opacity = 1; ind.style.transform = pos;
}

function render(){
  var logged = !!S.role;
  $('#who').innerHTML = S.role ? '<b>' + esc(S.auth.nama) + '</b>' + (isAdmin() ? 'Admin' : 'Petugas') + (S.siteNama ? ' · ' + esc(S.siteNama.replace(/^(MEDIA)?MAF /i, '')) : '') : '';
  $('#nav').classList.toggle('hidden', !logged);
  $('#btnRefresh').classList.toggle('hidden', !logged);
  $('#btnNotif').classList.toggle('hidden', !logged); drawNotifBadge();
  $('#btnBack').classList.toggle('hidden', !logged || MAIN.indexOf(S.view) >= 0);
  $$('#nav button').forEach(function(b){ b.classList.toggle('on', b.dataset.v === S.view); });
  var np = $('#navPinjam'); if (np) { var nT = logged ? pinjamTelat() : 0; np.textContent = nT > 99 ? '99+' : nT; np.style.display = nT ? '' : 'none'; }
  var nb = $('#navBadge'); if (nb) { var nP = logged ? perhatianItems().length : 0; nb.textContent = nP > 99 ? '99+' : nP; nb.style.display = nP ? '' : 'none'; }
  $('#view').onclick = null;
  if (S.view !== 'scan') S.scanTarget = '';
  if (!logged) renderLogin();
  else ({ list: renderList, item: renderItem, scan: renderScan, perhatian: renderPerhatian, kategori: renderKategori, grup: renderGrup, pinjam: renderPinjam, pinjamBaru: renderPinjamBaru, pinjamKembali: renderPinjamKembali, tugas: renderTugas, dash: renderDash, label: renderLabel }[S.view] || renderList)();
  requestAnimationFrame(moveInd);
}

/* ---------- halaman depan: total semua tempat + pilih tempat, lalu login PIN / email ---------- */
function renderLogin(){ if (S.pickSite) renderLoginForm(S.pickSite); else renderLanding(); }
function renderLanding(){
  var R = null; try { R = JSON.parse(localStorage.getItem('inv_ringkasan') || 'null'); } catch(e){}
  var sites = BOOT.sites || [{ key: 'cabang', nama: 'MAF PONCOKUSUMO' }], auths = getAuths();
  var siteR = function(k){ return R && R.sites ? R.sites.filter(function(x){ return x.key === k; })[0] : null; };
  $('#view').innerHTML = '<div class="land">' +
    '<div class="lhero rise"><img class="wm" src="' + ASSET.emblemW + '" alt=""><div class="logo"><img src="' + ASSET.emblemW + '" alt="">' + LOGO_TXT + '</div>' +
      '<div class="hi">Kerja selalu <em>lebih ringan</em> bersama</div><div class="eyebrow">Total aset Al-Fatih Poncokusumo</div>' +
      '<div class="big" id="lTot">' + (R ? esc(rp(R.total)) : 'Rp …') + '</div>' +
      '<div class="sub" id="lSub">' + (R ? esc(R.jumlah.toLocaleString('id-ID') + ' barang · ' + R.unit.toLocaleString('id-ID') + ' unit') : 'Memuat ringkasan…') + '</div>' +
      '<div class="split" id="lSplit">' + GRUP_ALL.map(function(g, n){ return '<i data-sp="b' + n + '" style="background:' + BCOL[n % 6] + '"></i>'; }).join('') + '</div>' +
      '<div class="lg">' + GRUP_ALL.map(function(g, n){ var r = siteR('cabang'), x = r && r.grup && r.grup[g]; return '<span><i class="dot" style="background:' + BCOL[n % 6] + '"></i>' + esc(g) + ' <b data-lg="b' + n + '">' + (x ? esc(rpShort(x.total)) : '…') + '</b></span>'; }).join('') + '</div></div>' +
    '<p class="small muted" style="margin:0 2px 8px">Pilih inventaris yang mau dibuka.</p>' +
    '<div class="lsites">' + bidangCards(siteR('cabang'), auths['cabang']) + '</div></div>';
  stagger($('.lsites'), ':scope > .lsite', 80);
  if (R) drawSplit(R);
  $('.lsites').onclick = function(e){
    var b = e.target.closest('[data-site]'); if (!b) return;
    S.bidang = b.dataset.bidang || ''; simpanBidang();
    var k = b.dataset.site, saved = (S.auth && S.auth.site === k && (S.auth.pin || S.auth.token)) ? S.auth : getAuths()[k];
    S.pickSite = k; S.loginMode = 'pin'; S.otp = null;
    var orb = morphKartu(b);
    if (saved && (saved.pin || saved.token)) { S.vt = { el: orb, to: '.ph' }; S.auth = saved; masuk(); }
    else setTimeout(function(){ S.vt = { el: orb, to: '.card.login' }; vtRun(render); }, RM ? 0 : 560);
  };
  api('getSites').then(function(res){
    try { localStorage.setItem('inv_ringkasan', JSON.stringify(res)); } catch(e){}
    if (S.role || S.pickSite || !$('#lTot')) return;
    countUp($('#lTot'), res.total, rp, 1100);
    $('#lSub').textContent = res.jumlah.toLocaleString('id-ID') + ' barang · ' + res.unit.toLocaleString('id-ID') + ' unit';
    res.sites.forEach(function(r){
      var v = $('[data-v="' + r.key + '"]'), m = $('[data-m="' + r.key + '"]'), l = $('[data-lg="' + r.key + '"]');
      if (v) v.textContent = r.ok ? rp(r.total) : 'Tidak bisa dibuka'; if (m) m.innerHTML = r.ok ? siteMini(r) : 'Spreadsheet tempat ini belum bisa dibaca app.'; if (l) l.textContent = rpShort(r.total);
    });
    drawSplit(res);
    var r0 = res.sites[0]; if (r0) $$('[data-bv]').forEach(function(e){ var g = e.dataset.bv, x = g === '*' ? r0 : (r0.grup || {})[g]; if (!x) return; e.textContent = rpShort(x.total); var m = $('[data-bm="' + g + '"]'); if (m) m.textContent = (x.jumlah || 0).toLocaleString('id-ID') + ' barang'; });
  }).catch(function(){ if ($('#lSub') && !R) $('#lSub').textContent = 'Ringkasan belum bisa dimuat. Tetap bisa masuk.'; });
}
function siteMini(r){
  return esc(r.jumlah.toLocaleString('id-ID')) + ' barang · ' + esc(r.unit.toLocaleString('id-ID')) + ' unit<br>' + Object.keys(r.grup || {}).map(function(g){ return [g, r.grup[g].total]; }).sort(function(a, b){ return b[1] - a[1]; }).slice(0, 3).map(function(x){ return esc(x[0]) + ' ' + esc(rpShort(x[1])); }).join(' · ');
}
var BCOL = ['#E3C57A', '#B8924A', '#9FBFA8', '#C98F86', '#9AA6C4', '#E8D9B5'];
function drawSplit(R){
  var r0 = (R.sites || [])[0] || {}, G = r0.grup || {}, tot = R.total || 0;
  setTimeout(function(){ GRUP_ALL.forEach(function(g, n){ var i = $('[data-sp="b' + n + '"]'), x = G[g], l = $('[data-lg="b' + n + '"]'); if (i) i.style.width = (tot && x ? x.total / tot * 100 : 0) + '%'; if (l && x) l.textContent = rpShort(x.total); }); }, 60);
}
function renderLoginForm(site){
  var pin = S.loginMode !== 'email', nama = siteNama(site), saved = getAuths()[site];
  var body = pin ?
      '<label class="f"><span>Nama</span><input type="text" id="lgNama" autocomplete="name" value="' + esc((saved && saved.nama) || (S.auth && S.auth.nama) || '') + '"></label>' +
      '<label class="f"><span>PIN ' + esc(nama) + '</span><input type="password" id="lgPin" inputmode="numeric" autocomplete="current-password"></label>' +
      '<button class="btn pri block" id="lgBtn">Masuk</button>'
    : (!S.otp ?
      '<label class="f"><span>Email terdaftar</span><input type="email" id="lgEmail" autocomplete="email" inputmode="email" placeholder="nama@gmail.com" value="' + esc((saved && saved.email) || '') + '"></label>' +
      '<p class="small muted" style="margin:-4px 0 12px">Kode 6 angka dikirim ke email ini. Email harus sudah didaftarkan admin di tab Pengguna.</p>' +
      '<button class="btn pri block" id="otpSend">Kirim kode</button>'
    :
      '<p class="small" style="margin-top:0">Kode dikirim ke <b>' + esc(S.otp.email) + '</b>. Cek kotak masuk (atau folder Spam).</p>' +
      '<label class="f"><span>Kode 6 angka</span><input type="text" id="lgOtp" inputmode="numeric" autocomplete="one-time-code" maxlength="6" placeholder="123456" style="font-size:22px;letter-spacing:6px;text-align:center"></label>' +
      '<button class="btn pri block" id="otpGo">Masuk</button>' +
      '<div class="row" style="justify-content:space-between;margin-top:10px"><button class="btn sm ghost" id="otpUlang">Kirim ulang</button><button class="btn sm ghost" id="otpGanti">Ganti email</button></div>');
  $('#view').innerHTML =
    '<div class="card login rise"><div class="top"><img src="' + ASSET.emblemW + '" alt=""><span class="lt2">' + LOGO_TXT + '</span></div><div class="body">' +
    '<button class="back-link" id="lgBack">← Pilih yang lain</button>' +
    '<h2 style="margin-top:0">Masuk ke ' + esc(bidangLabel()) + '</h2>' +
    '<div class="seg" style="margin-bottom:14px;width:100%"><button data-lm="pin" aria-pressed="' + pin + '" style="flex:1">PIN</button><button data-lm="email" aria-pressed="' + !pin + '" style="flex:1">Email</button></div>' +
    body + '</div></div>';
  $('#lgBack').onclick = function(){ S.pickSite = ''; S.otp = null; var c = $('.card.login'), k = site; S.vt = { el: c, to: function(){ return $('.lsite[data-site="' + k + '"]'); } }; vtRun(render); };
  $$('[data-lm]').forEach(function(b){ b.onclick = function(){ S.loginMode = b.dataset.lm; render(); }; });
  if (pin) { $('#lgBtn').onclick = doLogin; $('#lgPin').onkeydown = function(e){ if (e.key === 'Enter') doLogin(); }; }
  else if (!S.otp) { $('#otpSend').onclick = kirimOtp; $('#lgEmail').onkeydown = function(e){ if (e.key === 'Enter') kirimOtp(); }; }
  else {
    $('#otpGo').onclick = cekOtp; $('#lgOtp').oninput = function(e){ e.target.value = e.target.value.replace(/\D/g, '').slice(0, 6); if (e.target.value.length === 6) cekOtp(); };
    $('#otpUlang').onclick = function(){ kirimOtp(S.otp.email); };
    $('#otpGanti').onclick = function(){ S.otp = null; render(); };
    setTimeout(function(){ var i = $('#lgOtp'); if (i) i.focus(); }, 50);
  }
}
function doLogin(){
  var a = { site: S.pickSite, nama: $('#lgNama').value.trim(), pin: $('#lgPin').value.trim() };
  if (!a.nama || !a.pin) return toast('Nama dan PIN wajib diisi', true);
  if ($('#lgBtn')._undo) return;
  morphBtn($('#lgBtn')); S.vt = { el: $('.card.login'), to: '.ph' };
  S.auth = a; masuk(true);
}
function kirimOtp(ulang){
  var email = typeof ulang === 'string' ? ulang : ($('#lgEmail') ? $('#lgEmail').value.trim() : '');
  if (!email) return toast('Isi email dulu', true);
  run(api('requestOtp', { site: S.pickSite, email: email })).then(function(r){ S.otp = { email: r.email }; render(); toast('Kode dikirim ke ' + r.email); }).catch(function(){});
}
function cekOtp(){
  var k = ($('#lgOtp').value || '').replace(/\D/g, ''); if (k.length !== 6 || S.otpBusy) return;
  S.otpBusy = true;
  run(api('verifyOtp', { site: S.pickSite, email: S.otp.email, kode: k })).then(function(r){
    S.otpBusy = false; S.otp = null;
    S.auth = { site: S.pickSite, token: r.token, nama: r.nama, email: r.email };
    S.vt = { el: $('.card.login'), to: '.ph' }; masuk(true);
  }).catch(function(){ S.otpBusy = false; var i = $('#lgOtp'); if (i) { i.value = ''; i.focus(); } });
}
/** Masuk dengan S.auth (PIN atau token email). interaktif = dari form, false = login tersimpan. */
function masuk(interaktif){
  var t0 = Date.now();
  run(api('getData')).then(function(d){
    var me = d.me || {};
    S.role = me.role; S.auth.nama = me.nama || S.auth.nama; S.auth.site = d.site.key; if (me.email) S.auth.email = me.email;
    saveAuth(); loadNotifSeen(); S.tugas.data = null; resetPinjam();
    applyData(d, t0);
    S.pickSite = ''; startView(); hideSplash();
    pushDaftar(); setTimeout(tawarNotif, 1500);
  }).catch(function(){ S.role = null; S.vt = null; unmorphAll(); if (!interaktif) { S.pickSite = S.auth.site; render(); } hideSplash(); });
}
function logout(silent, gantiTempat){
  var st = S.auth && S.auth.site;
  try { localStorage.removeItem(lsKey('inv_tugas1')); } catch(e){}
  if (gantiTempat) { try { localStorage.removeItem('inv_auth'); } catch(e){} S.pickSite = ''; }
  else { if (st) forgetAuth(st); S.pickSite = st || ''; }
  stopNotifPoll();
  if (!silent && !gantiTempat && S.pushEndpoint && S.auth) { try { google.script.run.withFailureHandler(function(){}).hapusPush(S.auth, { endpoint: S.pushEndpoint }); } catch(e){} }
  S.pushSite = ''; S.pushOk = false;
  S.tugas.data = null; resetPinjam();
  S.role = null; S.loaded = false; S.items = []; S.byKode = {}; S.notif.list = [];
  if (!gantiTempat && S.auth) { S.auth.pin = ''; S.auth.token = ''; }
  if (!silent) render(); else setTimeout(render, 0);
}
function startView(){
  startNotifPoll();
  var bk = BOOT.buka; BOOT.buka = '';
  if (bk && !BOOT.kode && MAIN.indexOf(bk) >= 0) { go(bk, null, true); return; }
  if (BOOT.kode && S.byKode[BOOT.kode]) { var k = BOOT.kode; BOOT.kode = ''; go('list', null, true); pilihanScan(k); }
  else {
    if (BOOT.kode) { var ks = kodeSite(BOOT.kode); toast(ks && ks !== S.site ? BOOT.kode + ' adalah barang ' + siteNama(ks) + '. Ganti tempat lewat nama kamu di kanan atas.' : 'Kode ' + BOOT.kode + ' tidak ditemukan', true); BOOT.kode = ''; }
    go('list', null, true);
  }
}

/* ---------- list ---------- */
function filtered(){
  var f = S.filter, q = f.q.toLowerCase().trim(), words = q ? q.split(/\s+/) : [];
  return S.items.filter(function(it){
    if (f.grup && it.grup !== f.grup) return false;
    if (f.kategori && it.kategori.toLowerCase() !== f.kategori.toLowerCase()) return false;
    if (f.kondisi && it.kondisi !== f.kondisi) return false;
    if (f.lokasi === '(kosong)' ? it.lokasi : (f.lokasi && it.lokasi.toLowerCase() !== f.lokasi.toLowerCase())) return false;
    if (f.status && it.status.toLowerCase() !== f.status.toLowerCase()) return false;
    if (f.qty === 'multi' && !(it.qty > 1)) return false;
    if (words.length) {
      var hay = (it.kode + ' ' + it.nama + ' ' + it.kategori + ' ' + it.lokasi + ' ' + it.jenis + ' ' + it.catatan).toLowerCase();
      for (var i = 0; i < words.length; i++) if (hay.indexOf(words[i]) < 0) return false;
    }
    return true;
  });
}
function opts(list, cur, all){ return '<option value="">' + esc(all) + '</option>' + list.map(function(x){ return '<option' + (String(x).toLowerCase() === String(cur).toLowerCase() ? ' selected' : '') + '>' + esc(x) + '</option>'; }).join(''); }
function itemRow(it, withChk){
  var th = thumbUrl(coverOf(it), 120);
  return '<div class="it" data-k="' + esc(it.kode) + '">' +
    (withChk ? '<input type="checkbox" class="chk" data-chk="' + esc(it.kode) + '"' + (S.selected.indexOf(it.kode) >= 0 ? ' checked' : '') + ' aria-label="Pilih ' + esc(it.kode) + '">' : '') +
    '<div class="thumb' + (th ? ' img' : '') + '"' + (th ? ' style="background-image:url(\'' + th + '\')"' : '') + '>' + (th ? '' : gShort(it.grup)) + '</div>' +
    '<div class="grow"><div class="nm">' + esc(it.nama || '(tanpa nama)') + '</div>' +
    '<div class="meta"><span class="code">' + esc(it.kode) + '</span> ' + esc(it.kategori || '-') + (it.qty > 1 ? ' · <b>' + esc(it.qty) + ' unit</b>' : '') + (it.lokasi ? ' · ' + esc(it.lokasi) : '') + '</div></div>' +
    '<div style="text-align:right"><span class="' + kcls(it.kondisi) + '">' + esc(it.kondisi) + '</span>' +
    (S.pinjamAktif && S.pinjamAktif[it.kode] ? '<div style="margin-top:4px"><span class="badge ' + (S.pinjamAktif[it.kode].telat ? 'b-telat">Terlambat' : 'b-pinjam">Dipinjam') + '</span></div>' : '') +
    (/^wakaf$/i.test(it.status) ? '<div style="margin-top:4px"><span class="badge b-wakaf">Wakaf</span></div>' : '') + '</div></div>';
}
var ICON_TRASH = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M3 6h18M8 6V4h8v2M6 6l1 14h10l1-14M10 11v6M14 11v6"/></svg>';
var ICON_SEARCH = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round"><circle cx="11" cy="11" r="7"/><path d="M20 20l-3.5-3.5"/></svg>';
function renderList(){
  var f = S.filter;
  var kats = uniq(S.items.filter(function(i){ return !f.grup || i.grup === f.grup; }).map(function(i){ return i.kategori; }));
  var loks = uniq(S.items.map(function(i){ return i.lokasi; }));
  var aktif = ['grup', 'kategori', 'kondisi', 'lokasi', 'status', 'qty'].filter(function(k){ return f[k]; }).length;
  if (aktif) S.filterOpen = true;
  var gcard = function(g){
    var pool = S.items.filter(function(i){ return i.grup === g; });
    var tot = pool.reduce(function(s, i){ return s + (i.total || 0); }, 0);
    var seen = {}, th = pool.map(coverOf).filter(function(u){ if (!u || seen[u]) return false; seen[u] = 1; return true; }).slice(0, 4).map(function(u){ return '<i style="background-image:url(\'' + thumbUrl(u, 80) + '\')"></i>'; }).join('');
    return '<button class="gpk g' + (GRUP.indexOf(g) % 6) + '" data-grup="' + esc(g) + '" aria-label="Buka daftar ' + g + '"><img class="wm" src="' + ASSET.emblemW + '" alt="">' +
      '<span class="go" aria-hidden="true">›</span><span class="t">' + g + '</span><span class="n">' + pool.length.toLocaleString('id-ID') + ' barang</span>' +
      '<span class="v">' + esc(rpShort(tot)) + '</span><span class="th">' + th + '</span></button>';
  };
  var kcard = function(){
    var r = perhatianItems().filter(function(i){ return KERUSAKAN[i.kondisi]; }), b = r.filter(function(i){ return i.kondisi === 'Rusak berat'; }).length;
    return '<button class="gpk kr" id="kTile" aria-label="Buka panduan kategori kerusakan"><img class="wm" src="' + ASSET.emblemW + '" alt="">' +
      '<span class="go" aria-hidden="true">›</span><span class="t">Kategori Kerusakan</span><span class="n">20 jenis · panduan</span>' +
      '<span class="v">' + r.length.toLocaleString('id-ID') + ' rusak</span><span class="kbr"><i>Berat ' + b + '</i><i>Ringan ' + (r.length - b) + '</i></span></button>';
  };
  $('#view').innerHTML = ph('Daftar Barang', esc(S.siteNama || 'MAF Poncokusumo') + ' · ' + S.items.length + ' barang') +
    '<div class="gsearch">' + ICON_SEARCH + '<input type="search" id="q" placeholder="Cari nama, kode, kategori, lokasi…" value="' + esc(f.q) + '" aria-label="Cari barang" autocomplete="off"><button class="x' + (f.q ? '' : ' hidden') + '" id="qx" aria-label="Hapus pencarian">×</button></div>' +
    '<div class="gpick">' + GRUP.map(gcard).join('') + kcard() + '</div>' +
    '<div class="lhead"><h2>Semua barang</h2>' +
      '<button class="btn sm' + (S.filterOpen ? ' pri' : '') + '" id="fTog" aria-expanded="' + !!S.filterOpen + '">Filter' + (aktif ? ' <span class="fbadge">' + aktif + '</span>' : '') + '</button>' +
      '<button class="btn sm' + (S.selectMode ? ' pri' : '') + '" id="selMode">' + (S.selectMode ? 'Selesai pilih' : 'Pilih untuk label') + '</button></div>' +
    '<div class="card' + (S.filterOpen ? '' : ' hidden') + '" id="fBox"><div class="filters" style="margin-top:0">' +
      '<select data-f="grup" aria-label="Divisi">' + opts(GRUP, f.grup, 'Semua divisi') + '</select>' +
      '<select data-f="kategori" aria-label="Kategori">' + opts(kats, f.kategori, 'Semua kategori') + '</select>' +
      '<select data-f="kondisi" aria-label="Kondisi">' + opts(KONDISI, f.kondisi, 'Semua kondisi') + '</select>' +
      '<select data-f="lokasi" aria-label="Lokasi">' + opts(['(kosong)'].concat(loks), f.lokasi, 'Semua lokasi') + '</select>' +
      '<select data-f="status" aria-label="Status wakaf">' + opts(['Wakaf','Tidak Wakaf'], f.status, 'Wakaf & tidak') + '</select>' +
      '<select data-f="qty" aria-label="Jumlah unit"><option value="">Semua jumlah</option><option value="multi"' + (f.qty === 'multi' ? ' selected' : '') + '>QTY lebih dari 1</option></select>' +
    '</div><div class="row" style="margin-top:10px;justify-content:flex-end"><button class="btn sm ghost" id="reset">Reset filter</button></div></div>' +
    '<div class="card' + (S.selectMode ? '' : ' hidden') + '"><div class="row wrap"><span class="small grow"><b id="selN">' + S.selected.length + '</b> dipilih</span>' +
      '<button class="btn sm" id="selAll">Pilih semua hasil</button><button class="btn sm" id="selNone">Kosongkan</button>' +
      '<button class="btn sm pri" id="toLabel">Buat label →</button></div></div>' +
    '<p class="small muted" id="cnt" style="margin:0 4px 8px"></p>' +
    '<div class="card list" id="lst"></div>' +
    (isAdmin() ? '<button class="btn pri fab" id="add"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.6" stroke-linecap="round"><path d="M12 5v14M5 12h14"/></svg>Tambah barang</button>' : '');
  stagger($('#view'), ':scope > .gsearch, :scope > .gpick, :scope > .lhead, :scope > .card', 60);
  drawList(true);
  var t; $('#q').oninput = function(e){ $('#qx').classList.toggle('hidden', !e.target.value); clearTimeout(t); t = setTimeout(function(){ S.filter.q = e.target.value; S.limit = 60; drawList(true); }, 200); };
  $('#q').onkeydown = function(e){ if (e.key === 'Enter') { e.preventDefault(); e.target.blur(); var l = $('#lst'); if (l) l.scrollIntoView({ behavior: RM ? 'auto' : 'smooth', block: 'start' }); } };
  $('#qx').onclick = function(){ $('#q').value = ''; this.classList.add('hidden'); S.filter.q = ''; S.limit = 60; drawList(true); $('#q').focus(); };
  $$('[data-grup]').forEach(function(b){ b.onclick = function(){ openGrup(b.dataset.grup); }; });
  $('#kTile').onclick = function(){ openKategori(this); };
  $('#fTog').onclick = function(){ S.filterOpen = !S.filterOpen; renderList(); };
  $$('[data-f]').forEach(function(s){ s.onchange = function(){ S.filter[s.dataset.f] = s.value; S.limit = 60; renderList(); }; });
  $('#reset').onclick = function(){ S.filter = { q: S.filter.q, grup:'', kategori:'', kondisi:'', lokasi:'', status:'', qty:'' }; S.filterOpen = false; renderList(); };
  $('#selMode').onclick = function(){ S.selectMode = !S.selectMode; renderList(); };
  $('#selAll').onclick = function(){ filtered().forEach(function(it){ if (S.selected.indexOf(it.kode) < 0) S.selected.push(it.kode); }); saveSel(); drawList(); };
  $('#selNone').onclick = function(){ S.selected = []; saveSel(); drawList(); };
  $('#toLabel').onclick = function(){ go('label'); };
  if ($('#add')) $('#add').onclick = function(){ openForm('add', S.filter.grup ? { grup: S.filter.grup } : null); };
}
function drawList(anim){
  var res = filtered();
  $('#cnt').textContent = res.length + ' barang · ' + res.reduce(function(s,i){ return s + (i.qty||0); }, 0) + ' unit · ' + rpShort(res.reduce(function(s,i){ return s + (i.total||0); }, 0));
  if ($('#selN')) $('#selN').textContent = S.selected.length;
  var prev = $('#lst').children.length;
  var html = res.slice(0, S.limit).map(function(it){ return itemRow(it, S.selectMode); }).join('');
  if (!res.length) html = '<p class="muted" style="text-align:center;margin:18px 0">Tidak ada barang yang cocok dengan pencarian ini.</p>';
  if (res.length > S.limit) html += '<div style="text-align:center;padding-top:12px"><button class="btn" id="more">Tampilkan lagi (' + (res.length - S.limit) + ')</button></div>';
  var el = $('#lst'); el.innerHTML = html;
  if (anim) stagger(el, ':scope > .it', 28, 14);
  else if (prev) $$(':scope > .it', el).slice(prev - 1).forEach(function(x, i){ x.classList.add('rise'); x.style.animationDelay = Math.min(i, 14) * 25 + 'ms'; });
  el.onclick = function(e){
    if (e.target.id === 'more') { S.limit += 100; drawList(); return; }
    var c = e.target.closest('[data-chk]'), row = e.target.closest('.it'); if (!row) return;
    if (S.selectMode) {
      var k = row.dataset.k, i = S.selected.indexOf(k);
      if (c) { if (c.checked && i < 0) S.selected.push(k); if (!c.checked && i >= 0) S.selected.splice(i, 1); }
      else { if (i < 0) S.selected.push(k); else S.selected.splice(i, 1); var cb = row.querySelector('.chk'); if (cb) cb.checked = i < 0; }
      saveSel(); $('#selN').textContent = S.selected.length; return;
    }
    go('item', row.dataset.k);
  };
}

/* ---------- item detail ---------- */
function renderItem(){
  var it = S.byKode[S.kode];
  if (!it) { $('#view').innerHTML = '<div class="card">Barang tidak ditemukan.</div>'; return; }
  var photo = thumbUrl(coverOf(it), 1000), fl = fotosOf(it);
  var pa = S.pinjamAktif && S.pinjamAktif[it.kode];
  $('#view').innerHTML = (pa ? '<div class="pjban' + (pa.telat ? ' telat' : '') + '"><span class="grow">' + (pa.telat ? '<b>Terlambat dikembalikan.</b> ' : '') + 'Sedang dipinjam <b>' + esc(pa.peminjam) + '</b> (' + esc(pa.id) + ')' + (pa.petugas ? ' · diserahkan ' + esc(pa.petugas) : '') + ' · kembali ' + esc(tglW(pa.kembali + 'T00:00:00')) + '</span><button class="btn sm" id="pjGo">Pengembalian</button></div>' : '') +
    '<div class="hero">' + (photo ? '<div class="photo pre" id="ph" style="background-image:url(\'' + thumbUrl(coverOf(it), 120) + '\')"></div>' : '<div class="nophoto"><img src="' + ASSET.emblemW + '" alt=""></div>') +
      '<div class="cap"><div class="row wrap" style="gap:6px"><span class="code">' + esc(it.kode) + '</span><span class="badge b-wakaf">' + esc(it.grup) + '</span>' +
        '<span class="' + kcls(it.kondisi) + '">' + esc(it.kondisi) + '</span>' + (it.status ? '<span class="badge">' + esc(it.status) + '</span>' : '') + '</div>' +
        '<h2>' + esc(it.nama) + '</h2></div></div>' +
    '<div class="card"><div class="actions">' +
        '<button class="btn bad" data-a="lapor">Lapor rusak</button>' +
        '<button class="btn pri" data-a="cek">Cek kondisi</button>' +
        '<button class="btn" data-a="pindah">Pindah lokasi</button>' +
        (isAdmin() ? '<button class="btn" data-a="edit">Edit data</button>' : '') +
        (isAdmin() && it.qty > 1 ? '<button class="btn" data-a="pisah">Pisah per unit (' + it.qty + ')</button>' : '') +
        (S.pinjamAktif && S.pinjamAktif[it.kode] ? '<button class="btn" data-a="kembali">Pengembalian</button>' : '<button class="btn" data-a="pinjam">Pinjamkan</button>') +
      '</div></div>' +
    '<div class="card"><div class="row" style="margin-bottom:10px"><h2 class="grow" style="margin:0">Galeri foto</h2><span class="small muted">' + fl.length + ' foto</span></div>' +
      (fl.length ? '<div class="fotos" id="fotos">' + fl.map(function(f, i){
        return '<button type="button" data-fi="' + i + '" aria-label="Lihat foto ' + (i + 1) + '"><img loading="lazy" alt="" src="' + thumbUrl(f.url, 300) + '"><span>' + esc(f.ket) + (f.waktu ? '<br>' + esc(tglW(f.waktu)) : '') + '</span></button>';
      }).join('') + '</div>' : '<p class="muted small" style="margin:0">Belum ada foto. Foto bisa ditambah lewat Cek kondisi, Lapor rusak, atau Edit data.</p>') + '</div>' +
    '<div class="card"><h2>Data barang</h2><dl class="kv">' +
      kv('Lokasi', it.lokasi || '—') + kv('Kategori', it.kategori) + kv('Kelengkapan', it.kelengkapan || '—') + kv('Catatan', it.catatan || '—') +
      kv('Tgl perolehan', it.tgl ? fmtTgl(it.tgl) : (it.tglRaw || '—')) + kv('Jenis perolehan', it.jenis) +
      kv('Harga', it.harga ? rp(it.harga) : '—') + kv('QTY', it.qty) + kv('Harga total', it.total ? rp(it.total) : '—') +
      kv('Umur', umur(it)) + kv('Terakhir dicek', it.lastCek ? fmtWaktu(it.lastCek) : 'Belum pernah') +
      kv('Posisi di sheet', it.grup + ' · No ' + (it.no || '-') + ' · baris ' + it.row) +
    '</dl>' + (isAdmin() ? '<div style="margin-top:14px;text-align:right"><button class="btn sm danger" id="delItem">' + ICON_TRASH + 'Hapus barang</button></div>' : '') + '</div>' +
    '<div class="card"><h2>QR &amp; label</h2><div class="qrbox"><div class="q draw">' + qrSvg(qrUrl(it.kode)) + '</div><div class="grow" style="min-width:180px">' +
      '<span class="code">' + esc(it.kode) + '</span><div class="bcbox" aria-label="Barcode ' + esc(it.kode) + '">' + barcodeSvg(it.kode) + '</div>' +
      '<div class="small muted" style="word-break:break-all;margin:4px 0 12px">' + esc(qrUrl(it.kode)) + '</div>' +
      '<div class="row wrap"><button class="btn sm pri" id="nimOne">Label Niimbot</button><button class="btn sm" id="addSel">' + (S.selected.indexOf(it.kode) >= 0 ? 'Sudah di antrian' : '+ Antrian label') + '</button></div>' +
    '</div></div></div>' +
    '<div class="card"><h2>Riwayat</h2><div id="hist" class="muted small">Memuat riwayat…</div></div>';
  stagger($('#view'), ':scope > *', 70);
  if (photo) { var im = new Image(); im.onload = function(){ var p = $('#ph'); if (p) { p.style.backgroundImage = 'url(\'' + photo + '\')'; p.classList.add('loaded'); p.classList.remove('pre'); } }; im.src = photo; }
  $$('[data-a]').forEach(function(b){ b.onclick = function(){ openForm(b.dataset.a, it); }; });
  if ($('#pjGo')) $('#pjGo').onclick = function(){ bukaKembali(pa.id, it.kode); };
  if ($('#fotos')) $('#fotos').onclick = function(e){ var b = e.target.closest('[data-fi]'); if (b) lightbox(fl, Number(b.dataset.fi)); };
  $('#nimOne').onclick = function(){ openNiimbotOne(it.kode); };
  if ($('#delItem')) $('#delItem').onclick = function(){ openForm('hapus', it); };
  $('#addSel').onclick = function(){ if (S.selected.indexOf(it.kode) < 0) { S.selected.push(it.kode); saveSel(); toast(it.kode + ' masuk antrian label'); } this.textContent = 'Sudah di antrian'; };
  if (S.hist[it.kode]) drawHist(it, S.hist[it.kode], false);
  api('getRiwayat', it.kode).then(function(rows){
    S.hist[it.kode] = rows;
    if (S.view === 'item' && S.kode === it.kode) drawHist(it, rows, true);
  }).catch(function(e){ if (!S.hist[it.kode]) $('#hist').textContent = 'Gagal memuat riwayat: ' + e.message; });
}
function drawHist(it, rows, anim){
  var h = $('#hist'); if (!h) return;
  h.className = '';
  h.innerHTML = rows.length ? '<div class="tl">' + rows.map(function(r, i){
    return '<div class="e"><div class="row wrap" style="gap:6px"><b>' + esc(r.jenis) + '</b>' + (r.kondisi ? '<span class="' + kcls(r.kondisi) + '">' + esc(r.kondisi) + '</span>' : '') +
      '<span class="small muted grow" style="text-align:right">' + esc(fmtWaktu(r.waktu)) + '</span>' +
      (canDelLog(r) ? '<button class="icon-btn" data-dellog="' + i + '" title="Hapus catatan ini" aria-label="Hapus catatan ' + esc(r.jenis) + ' ' + esc(fmtWaktu(r.waktu)) + '">' + ICON_TRASH + '</button>' : '') + '</div>' +
      (r.dari || r.ke ? '<div class="small">Lokasi: ' + esc(r.dari || '—') + ' → <b>' + esc(r.ke || '—') + '</b></div>' : '') +
      (r.kegiatan ? '<div class="small">Kegiatan: ' + esc(r.kegiatan) + '</div>' : '') +
      (r.keterangan ? '<pre class="small">' + linkify(r.keterangan) + '</pre>' : '') +
      '<div class="small muted">oleh ' + esc(r.petugas || '-') + '</div></div>';
  }).join('') + '</div>' : '<span class="muted">Belum ada riwayat untuk barang ini.</span>';
  if (anim) stagger($('.tl', h), ':scope > .e', 60);
  h.onclick = function(e){
    var b = e.target.closest('[data-dellog]'); if (!b) return;
    var r = rows[Number(b.dataset.dellog)];
    confirmDelLog(it, r, function(){ var el = b.closest('.e'); if (el) el.classList.add('out'); });
  };
}
function kv(k, v){ return '<dt>' + esc(k) + '</dt><dd>' + esc(v) + '</dd>'; }
/** Admin boleh hapus semua catatan; petugas hanya catatannya sendiri < 24 jam. Catatan "Hapus" tidak bisa dihapus. */
function canDelLog(r){
  if (r.jenis === 'Hapus') return false;
  if (isAdmin()) return true;
  return String(r.petugas || '').trim().toLowerCase() === String(S.auth.nama || '').trim().toLowerCase() && (Date.now() - new Date(r.waktu).getTime()) < 24 * 3600 * 1000;
}
function applyDelLog(res){
  var x = S.byKode[res.kode];
  if (x) { if (res.kondisi) x.kondisi = res.kondisi; if (res.lokasi !== undefined && res.lokasi !== null) x.lokasi = res.lokasi; x.lastCek = res.lastCek || ''; }
  removeEntry(res.kode, res.waktu);
}
function revertNote(r, it){
  if (r.jenis === 'Cek' || r.jenis === 'Lapor') return 'Kalau ini catatan kondisi terakhir, kondisi barang kembali ke catatan sebelumnya.';
  if (r.jenis === 'Pindah') return 'Kalau ini perpindahan terakhir, lokasi barang kembali ke ' + (r.dari ? '"' + r.dari + '"' : 'kosong') + '.';
  return 'Data barang tidak berubah; hanya catatannya yang dihapus.';
}
function confirmDelLog(it, r, onGone){
  modal('Hapus catatan ' + r.jenis,
    '<p style="margin-top:0"><span class="code">' + esc(it.kode) + '</span> ' + esc(it.nama) + '</p>' +
    '<div class="warnbox">Catatan <b>' + esc(r.jenis) + '</b> tanggal ' + esc(fmtWaktu(r.waktu)) + ' oleh ' + esc(r.petugas || '-') + ' akan dihapus dari app dan dari tab Riwayat di spreadsheet.</div>' +
    '<p class="small muted">' + esc(revertNote(r, it)) + '</p>',
    function(){
      return run(api('deleteLog', { kode: it.kode, waktu: r.waktu, jenis: r.jenis })).then(function(res){
        if (onGone) onGone();
        toast('Catatan dihapus' + (res.info ? ': ' + res.info : ''));
        applyDelLog(res);
        setTimeout(function(){ if ((S.view === 'item' && S.kode === it.kode) || S.view === 'perhatian') render(); }, RM ? 0 : 300);
      });
    }, 'Hapus catatan', 'bad');
}

/* ---------- forms ---------- */
function modal(title, body, onSubmit, submitLabel, submitCls){
  var bg = document.createElement('div'); bg.className = 'sheet-bg';
  bg.innerHTML = '<div class="sheet" role="dialog" aria-modal="true" aria-label="' + esc(title) + '"><div class="row" style="margin-bottom:12px"><h2 class="grow" style="margin:0">' + esc(title) + '</h2><button type="button" class="btn sm ghost" data-x aria-label="Tutup">✕</button></div>' +
    (onSubmit ? '<form>' + body + '<div class="row" style="margin-top:6px"><button type="button" class="btn grow" data-x>Batal</button><button type="submit" class="btn grow ' + (submitCls || 'pri') + '">' + esc(submitLabel || 'Simpan') + '</button></div></form>' : body) + '</div>';
  document.body.appendChild(bg);
  function close(){ bg.classList.add('closing'); setTimeout(function(){ bg.remove(); }, RM ? 0 : 230); }
  bg._close = close;
  bg.onclick = function(e){ if (e.target === bg && !bg.classList.contains('saving')) close(); };
  $$('[data-x]', bg).forEach(function(b){ b.onclick = function(){ if (!bg.classList.contains('saving')) close(); }; });
  if (onSubmit) $('form', bg).onsubmit = function(e){
    e.preventDefault();
    var form = $('form', bg), btn = $('button[type=submit]', bg), t1, t2;
    if (btn._undo) return;
    morphBtn(btn);
    bg.classList.add('saving');
    var msg = document.createElement('div'); msg.className = 'savemsg'; msg.setAttribute('role', 'status');
    msg.innerHTML = '<div class="tx"><b>Menyimpan ke spreadsheet…</b><div class="bar"><i></i></div><small></small></div>';
    form.appendChild(msg);
    t1 = setTimeout(function(){ $('small', msg).textContent = 'Masih diproses, tunggu sebentar ya. Jangan tutup app.'; }, 6000);
    t2 = setTimeout(function(){ $('small', msg).textContent = 'Agak lama karena sinyal atau server Google sedang lambat. Data tetap tersimpan kalau ditunggu.'; }, 15000);
    function selesai(){ clearTimeout(t1); clearTimeout(t2); bg.classList.remove('saving'); msg.remove(); if (btn._undo) btn._undo(); }
    Promise.resolve().then(function(){ return onSubmit(form); }).then(function(ok){
      if (ok === false) return selesai();
      clearTimeout(t1); clearTimeout(t2); btn._ok(); $('.tx b', msg).textContent = 'Tersimpan'; $('.bar', msg).remove(); $('small', msg).textContent = '';
      setTimeout(function(){ bg.classList.remove('saving'); close(); }, RM ? 0 : 520);
    }).catch(function(e){ if (e && !e.message) console.warn(e); selesai(); });
  };
  var first = $('input:not([type=hidden]):not([readonly]),textarea,select', bg); if (first && first.type !== 'file' && window.innerWidth > 600) first.focus();
  return bg;
}
function field(label, html){ return '<label class="f"><span>' + esc(label) + '</span>' + html + '</label>'; }
function inp(name, val, extra){ return '<input type="text" name="' + name + '" value="' + esc(val || '') + '" ' + (extra || '') + '>'; }
function sel(name, list, cur){ return '<select name="' + name + '">' + list.map(function(x){ return '<option' + (x === cur ? ' selected' : '') + '>' + esc(x) + '</option>'; }).join('') + '</select>'; }
function dl(id, list){ return '<datalist id="' + id + '">' + list.map(function(x){ return '<option value="' + esc(x) + '">'; }).join('') + '</datalist>'; }
function fotoField(label){
  return '<div class="f"><span>' + esc(label) + '</span><div class="fotopick">' +
    '<div class="fpbtn"><label class="btn"><svg viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M23 19a2 2 0 0 1-2 2H3a2 2 0 0 1-2-2V8a2 2 0 0 1 2-2h4l2-3h6l2 3h4a2 2 0 0 1 2 2z"/><circle cx="12" cy="13" r="4"/></svg>Ambil foto<input type="file" data-foto accept="image/*" capture="environment" class="hidden"></label>' +
    '<label class="btn"><svg viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="17 8 12 3 7 8"/><line x1="12" y1="3" x2="12" y2="15"/></svg>Upload foto<input type="file" data-foto accept="image/*" class="hidden"></label></div>' +
    '<div class="fpprev hidden"><i></i><span></span><button type="button" class="btn ghost" data-fotohapus>Hapus</button></div>' +
    '</div></div>';
}
document.addEventListener('change', function(e){
  var el = e.target; if (!el.hasAttribute || !el.hasAttribute('data-foto')) return;
  var w = el.closest('.fotopick'), file = el.files && el.files[0]; if (!w || !file) return;
  if (!/^image\//.test(file.type || 'image/')) { toast('File harus berupa gambar (JPG/PNG).', true); el.value = ''; return; }
  w._file = file; el.value = '';
  w._prep = compressImage(file); w._prep.catch(function(){});
  var pv = $('.fpprev', w), ic = $('i', pv);
  if (w._url) URL.revokeObjectURL(w._url);
  w._url = URL.createObjectURL(file); ic.style.backgroundImage = 'url(' + w._url + ')';
  $('span', pv).textContent = file.name || 'Foto dari kamera';
  pv.classList.remove('hidden');
});
document.addEventListener('click', function(e){
  var b = e.target.closest && e.target.closest('[data-fotohapus]'); if (!b) return;
  var w = b.closest('.fotopick'); w._file = null; w._prep = null; if (w._url) { URL.revokeObjectURL(w._url); w._url = null; }
  $('.fpprev', w).classList.add('hidden');
});
function val(form, n){ var el = form.elements[n]; return el ? el.value.trim() : ''; }
function fotoOf(form){
  var w = form.querySelector('.fotopick'), f = w && w._file;
  if (!f) return Promise.resolve(null);
  saveMsg('Menyiapkan foto…');
  return (w._prep || compressImage(f)).then(function(x){ saveMsg('Mengunggah foto & menyimpan…'); return x; });
}

function nextKode(g){
  var p = S.prefix[g] || S.prefix[GRUP[0]] || 'M-', max = 0;
  S.items.forEach(function(i){ if (i.kode.indexOf(p) === 0) { var n = parseInt(i.kode.slice(p.length), 10); if (n > max) max = n; } });
  var s = String(max + 1); while (s.length < 3) s = '0' + s; return p + s;
}
function pickGrupAdd(){
  if (GRUP.length === 1) return openForm('add', { grup: GRUP[0] });
  var bg = modal('Tambah barang', '<p class="small muted" style="margin-top:0">Barang baru masuk ke divisi mana?</p><div class="addpick">' + GRUP.map(function(g){
    var pool = S.items.filter(function(i){ return i.grup === g; });
    var top = group(pool, function(i){ return i.kategori; }).filter(function(r){ return r[0] !== '(kosong)'; }).slice(0, 3).map(function(r){ return r[0]; });
    return '<button type="button" data-ag="' + g + '"><b>' + g + '</b><small>' + pool.length + ' barang' + (top.length ? ', mis. ' + esc(top.join(', ')) : '') + '</small><span class="code">' + nextKode(g) + '</span></button>';
  }).join('') + '</div>');
  $$('[data-ag]', bg).forEach(function(b){ b.onclick = function(){ bg._close(); setTimeout(function(){ openForm('add', { grup: b.dataset.ag }); }, RM ? 0 : 240); }; });
  return bg;
}
function bindGanti(bg){ var b = $('#gantiGrup', bg); if (b) b.onclick = function(){ bg._close(); setTimeout(pickGrupAdd, RM ? 0 : 240); }; return bg; }
var KUNCI = BOOT.kunci || [];
var KUNCI_MSG = 'Barang Media & Multimedia ditambah, diubah, dan dihapus lewat app Inventaris Media MAF Jatim. Perubahannya otomatis ikut muncul di sini.';
function openForm(kind, it){
  if (kind === 'add' && !(it && it.grup)) return pickGrupAdd();
  if (it && ((kind === 'add' && KUNCI.indexOf(it.grup) >= 0) || (kind === 'hapus' && KUNCI.indexOf(it.tabel || it.grup) >= 0))) return toast(KUNCI_MSG, true);
  var gF = (it && it.grup) || '', diGrup = function(i){ return !gF || i.grup === gF; };
  var loks = uniq(S.items.map(function(i){ return i.lokasi; }));
  var kats = uniq(S.items.filter(diGrup).map(function(i){ return i.kategori; }));
  var jens = uniq(S.items.filter(diGrup).map(function(i){ return i.jenis; }));
  var after = function(msg, kode){ return function(res){ applyItem(res && res.item); addEntry(res && res.entry); toast(msg); if (kode) go('item', kode, S.view === 'item'); else render(); }; };

  if (kind === 'pinjam') { mulaiPinjam([it.kode]); return; }
  if (kind === 'kembali') { var pa = S.pinjamAktif[it.kode]; if (pa) bukaKembali(pa.id, it.kode); return; }
  if (kind === 'pisah') {
    var nU = Math.round(it.qty), maks = 100;
    if (nU > maks) return modal('Pisah per unit', '<div class="warnbox">QTY ' + nU + ' terlalu banyak untuk dipisah (maks ' + maks + '). Barang habis pakai seperti kabel meteran sebaiknya tetap satu baris dengan satu label.</div>');
    var awal = nextKode(it.grup), pf = S.prefix[it.grup], no = parseInt(awal.slice(pf.length), 10);
    var kodeBaru = []; for (var iU = 0; iU < nU - 1; iU++) { var sN = String(no + iU); while (sN.length < 3) sN = '0' + sN; kodeBaru.push(pf + sN); }
    return modal('Pisah per unit',
      '<p style="margin-top:0"><span class="code">' + esc(it.kode) + '</span> ' + esc(it.nama) + ' · <b>QTY ' + nU + '</b></p>' +
      '<p class="small">Baris ini dipecah jadi <b>' + nU + ' baris</b> di tab ' + esc(it.grup) + ', masing-masing QTY 1 dengan kode & QR sendiri. Baris baru disisipkan tepat di bawahnya.</p>' +
      '<div class="card" style="box-shadow:none;border:1px solid var(--line);margin:0 0 12px;padding:12px"><div class="small muted" style="margin-bottom:6px">Kode unit</div>' +
        '<div class="row wrap" style="gap:6px"><span class="code">' + esc(it.kode) + '</span>' + kodeBaru.map(function(k){ return '<span class="code">' + esc(k) + '</span>'; }).join('') + '</div>' +
        '<p class="small muted" style="margin:8px 0 0">' + esc(it.kode) + ' tetap dipakai (label lama tetap berlaku). Nama, kategori, tanggal, harga per unit & status disalin, jadi total nilai aset tidak berubah. Lokasi, kondisi, kelengkapan & foto ikut disalin.</p></div>' +
      '<p class="small" style="margin:0 0 4px">Label semua unit langsung masuk antrian label.</p>',
      function(){
        return run(api('pisahUnit', { kode: it.kode })).then(function(r){
          r.unit.forEach(function(k){ if (S.selected.indexOf(k) < 0) S.selected.push(k); }); saveSel();
          return load(true).then(function(){ toast(it.kode + ' dipisah jadi ' + r.unit.length + ' unit, label masuk antrian'); go('item', it.kode, true); });
        });
      }, 'Pisah jadi ' + nU + ' unit');
  }
  if (kind === 'hapus') return modal('Hapus barang',
    '<p style="margin-top:0"><span class="code">' + esc(it.kode) + '</span> ' + esc(it.nama) + '</p>' +
    '<div class="warnbox">Baris barang ini akan <b>dihapus dari tab ' + esc(it.grup) + '</b> dan dari Data App di spreadsheet. No barang sesudahnya diurutkan ulang. Riwayatnya tetap disimpan, ditambah catatan penghapusan berisi salinan datanya.</div>' +
    field('Alasan *', sel('alasan', ['Rusak total / tidak bisa diperbaiki','Hilang','Dijual','Dihibahkan','Salah input / data dobel','Lainnya'], 'Rusak total / tidak bisa diperbaiki')) +
    field('Keterangan', '<textarea name="ket" placeholder="Opsional, mis. nomor berita acara"></textarea>') +
    field('Ketik ' + it.kode + ' untuk konfirmasi *', inp('konfirmasi', '', 'required autocomplete="off" autocapitalize="characters" placeholder="' + esc(it.kode) + '"')),
    function(f){
      if (normKode(val(f, 'konfirmasi')).kode !== it.kode) { toast('Ketik ' + it.kode + ' persis untuk konfirmasi', true); return false; }
      return run(api('deleteItem', { kode: it.kode, konfirmasi: val(f, 'konfirmasi'), alasan: val(f, 'alasan'), keterangan: val(f, 'ket') }))
        .then(function(){
          S.selected = S.selected.filter(function(k){ return k !== it.kode; }); saveSel();
          var x = S.byKode[it.kode]; if (x) S.items.splice(S.items.indexOf(x), 1); if (S.semua) S.semua = S.semua.filter(function(y){ return y.kode !== it.kode; }); delete S.byKode[it.kode]; delete S.hist[it.kode];
          toast(it.kode + ' dihapus'); S.stack = []; go('list', null, true);
        });
    }, 'Hapus permanen', 'bad');

  if (kind === 'lapor') return bindKerusakan(modal('Lapor kerusakan',
    '<p class="small muted" style="margin-top:0"><span class="code">' + esc(it.kode) + '</span> ' + esc(it.nama) + '</p>' +
    field('Kondisi sekarang', sel('kondisi', ['Rusak ringan','Rusak berat','Servis','Hilang','Baik'], 'Rusak ringan')) +
    kerusakanField('Rusak ringan', []) +
    field('Keterangan kerusakan *', '<textarea name="ket" required placeholder="Apa yang rusak, kapan, bagaimana kejadiannya"></textarea>') +
    fotoField('Foto kerusakan (opsional)'),
    function(f){
      return fotoOf(f).then(function(foto){ return run(api('lapor', { kode: it.kode, kondisi: val(f,'kondisi'), kerusakan: val(f,'kerusakan'), keterangan: val(f,'ket'), foto: foto })); })
        .then(after('Laporan terkirim', it.kode));
    }, 'Kirim laporan', 'bad'));

  var kAwal = it && it.kondisi === 'Belum dicek' ? 'Baik' : it && it.kondisi;
  if (kind === 'cek') return bindKerusakan(modal('Cek kondisi',
    '<p class="small muted" style="margin-top:0"><span class="code">' + esc(it.kode) + '</span> ' + esc(it.nama) + (it.lokasi ? ' · ' + esc(it.lokasi) : '') + '</p>' +
    field('Kondisi', sel('kondisi', KONDISI.slice(1), kAwal)) +
    kerusakanField(kAwal, jenisRusak(it)) +
    field('Kelengkapan', inp('kelengkapan', it.kelengkapan, 'placeholder="mis. charger, tas, remote"')) +
    field('Kegiatan (opsional)', inp('kegiatan', S.view === 'perhatian' ? 'Tindak lanjut' : '', 'placeholder="mis. Stock opname Nov 2026"')) +
    field('Catatan (opsional)', '<textarea name="catatan"></textarea>') +
    fotoField(it.foto ? 'Foto (opsional)' : 'Foto (opsional, jadi foto utama)'),
    function(f){
      return fotoOf(f).then(function(foto){ return run(api('cek', { kode: it.kode, kondisi: val(f,'kondisi'), kerusakan: val(f,'kerusakan'), kelengkapan: val(f,'kelengkapan'), kegiatan: val(f,'kegiatan'), catatan: val(f,'catatan'), foto: foto })); })
        .then(after('Hasil cek tersimpan', S.view === 'item' ? it.kode : null));
    }, 'Simpan cek'));

  if (kind === 'pindah') return modal('Pindah lokasi',
    '<p class="small muted" style="margin-top:0"><span class="code">' + esc(it.kode) + '</span> ' + esc(it.nama) + '</p>' +
    field('Dari', '<input type="text" value="' + esc(it.lokasi || '(belum ada lokasi)') + '" readonly>') +
    field('Ke *', inp('ke', '', 'list="dlLok" required autocomplete="off"')) + dl('dlLok', loks) +
    field('Nama kegiatan', inp('kegiatan', '', 'placeholder="mis. Kajian Akbar Ahad"')) +
    field('Keterangan', '<textarea name="ket"></textarea>'),
    function(f){
      return run(api('pindah', { kode: it.kode, ke: val(f,'ke'), kegiatan: val(f,'kegiatan'), keterangan: val(f,'ket') }))
        .then(after('Lokasi diperbarui', it.kode));
    }, 'Pindahkan');

  var isAdd = kind === 'add', x = it || {};
  if (kind === 'edit' || isAdd) return bindGanti(modal(isAdd ? 'Tambah barang ' + x.grup : 'Edit ' + x.kode,
    (isAdd ? '<div class="grupban"><div class="grow"><b>' + esc(x.grup) + '</b><small>Kode baru <span class="code">' + nextKode(x.grup) + '</span> · masuk ke tab ' + esc(x.grup) + '</small></div><button type="button" class="btn sm" id="gantiGrup">Ganti</button></div><input type="hidden" name="grup" value="' + esc(x.grup) + '">' :
      '<p class="small muted" style="margin-top:0">' + esc(x.grup) + ' · baris ' + x.row + '. Harga Total &amp; Umur mengikuti rumus di sheet.</p>') +
    field('Nama inventaris *', inp('nama', x.nama, 'required')) +
    field('Kategori', inp('kategori', x.kategori, 'list="dlKat" autocomplete="off"')) + dl('dlKat', kats) +
    '<div class="row"><div class="grow">' + field('Tgl perolehan', '<input type="date" name="tgl" value="' + esc(x.tgl || (isAdd ? today() : '')) + '">') + '</div>' +
      '<div class="grow">' + field('Jenis perolehan', inp('jenis', x.jenis || (isAdd ? (jens.length ? group(S.items.filter(diGrup), function(i){ return i.jenis; })[0][0] : '') : ''), 'list="dlJen" autocomplete="off" placeholder="Media MAF / Vendor"')) + dl('dlJen', jens) + '</div></div>' +
    '<div class="row"><div class="grow">' + field('Harga perolehan (Rp)', '<input type="text" name="harga" data-rupiah inputmode="numeric" autocomplete="off" placeholder="mis. 1.250.000" value="' + esc(fmtRibuan(typeof x.harga === 'number' ? Math.round(x.harga) : (x.harga || ''))) + '">') + '</div>' +
      '<div style="width:92px">' + field('QTY', '<input type="number" name="qty" min="1" step="1" value="' + esc(x.qty || 1) + '">') + '</div></div>' +
    '<div class="small" id="hargaHint" style="margin:-6px 0 12px;min-height:1.2em">' + hargaHintHtml(x.harga, x.qty) + '</div>' +
    field('Status', sel('status', ['Wakaf','Tidak Wakaf'], x.status || 'Wakaf')) +
    '<div class="eyebrow" style="margin:6px 0 10px">Data App</div>' +
    field('Lokasi', inp('lokasi', x.lokasi, 'list="dlLok2" autocomplete="off"')) + dl('dlLok2', loks) +
    field('Kondisi', sel('kondisi', isAdd ? KONDISI.slice(1) : KONDISI, x.kondisi || 'Baik')) +
    field('Kelengkapan', inp('kelengkapan', x.kelengkapan)) +
    field('Catatan', '<textarea name="catatan">' + esc(x.catatan || '') + '</textarea>') +
    fotoField(isAdd ? 'Foto utama' : 'Ganti foto utama (opsional)'),
    function(f){
      var d = { nama: val(f,'nama'), kategori: val(f,'kategori'), tgl: val(f,'tgl'), jenis: val(f,'jenis'), harga: val(f,'harga').replace(/\D/g, ''), qty: val(f,'qty'),
        status: val(f,'status'), lokasi: val(f,'lokasi'), kondisi: val(f,'kondisi'), kelengkapan: val(f,'kelengkapan'), catatan: val(f,'catatan') };
      if (isAdd) d.grup = val(f,'grup'); else d.kode = x.kode;
      return fotoOf(f).then(function(foto){ d.foto = foto; return run(api(isAdd ? 'addItem' : 'editItem', d)); })
        .then(function(r){
          applyItem(r.item); addEntry(r.entry);
          if (isAdd) { toast('Tersimpan sebagai ' + r.kode); if (S.selected.indexOf(r.kode) < 0) { S.selected.push(r.kode); saveSel(); } go('item', r.kode); }
          else { toast(r.changes ? 'Perubahan tersimpan' : 'Tidak ada yang berubah'); render(); }
        });
    }, isAdd ? 'Simpan & buat QR' : 'Simpan'));
}

/* ---------- input harga: titik ribuan otomatis ---------- */
function fmtRibuan(v){ return String(v == null ? '' : v).replace(/\D/g, '').replace(/^0+(?=\d)/, '').replace(/\B(?=(\d{3})+(?!\d))/g, '.'); }
function singkatRp(n){
  var u = [[1e12, 'triliun'], [1e9, 'miliar'], [1e6, 'juta'], [1e3, 'ribu']];
  for (var i = 0; i < u.length; i++) if (n >= u[i][0]) return (n / u[i][0]).toLocaleString('id-ID', { maximumFractionDigits: 3 }) + ' ' + u[i][1];
  return String(n);
}
function hargaHintHtml(harga, qty){
  var n = typeof harga === 'number' ? Math.round(harga) : (Number(String(harga == null ? '' : harga).replace(/\D/g, '')) || 0), q = Number(qty) || 1;
  if (!n) return '<span class="muted">Ketik angkanya saja, titik muncul sendiri.</span>';
  var h = '<span class="muted">' + esc(rp(n)) + ' = <b style="color:var(--ink)">' + esc(singkatRp(n)) + '</b>' + (q > 1 ? ' · total ' + q + ' barang: ' + esc(rp(n * q)) : '') + '</span>';
  if (n >= 100e6) h += '<br><b style="color:var(--warn)">Cek lagi, harganya ' + esc(singkatRp(n)) + ' rupiah. Sudah benar?</b>';
  return h;
}
document.addEventListener('input', function(e){
  var t = e.target, f = t && t.form; if (!f) return;
  var h = f.querySelector('input[data-rupiah]'); if (!h || (t !== h && t.name !== 'qty')) return;
  if (t === h) {
    var pos = t.selectionStart || 0, before = t.value.slice(0, pos).replace(/\D/g, '').length, v = fmtRibuan(t.value);
    if (v !== t.value) {
      t.value = v;
      var i = 0, c = 0; while (i < v.length && c < before) { if (v.charAt(i) !== '.') c++; i++; }
      try { t.setSelectionRange(i, i); } catch (er) {}
    }
  }
  var out = f.querySelector('#hargaHint'); if (out) out.innerHTML = hargaHintHtml(h.value.replace(/\D/g, ''), (f.querySelector('input[name=qty]') || {}).value);
});

/* ---------- scan ---------- */
var scan = { stream: null, timer: null };
function stopScan(){ if (scan.timer) clearInterval(scan.timer); scan.timer = null; if (scan.stream) scan.stream.getTracks().forEach(function(t){ t.stop(); }); scan.stream = null; }
function loadScript(src, globalName){
  if (window[globalName]) return Promise.resolve();
  return new Promise(function(res, rej){ var s = document.createElement('script'); s.src = src; s.onload = res; s.onerror = function(){ rej(new Error('Gagal memuat komponen, cek koneksi internet')); }; document.head.appendChild(s); });
}
function loadJsQR(){ return loadScript('https://cdn.jsdelivr.net/npm/jsqr@1.4.0/dist/jsQR.js', 'jsQR'); }
function kodeFromText(t){ var sh = Object.keys(GSHORT).map(function(g){ return GSHORT[g]; }).concat(['MED', 'MM']); var m = String(t||'').toUpperCase().match(new RegExp('\\b(?:[A-Z]-)?(?:' + sh.join('|') + ')-\\d{1,6}\\b')); return m ? m[0] : ''; }
function openKode(k, src){
  k = normKode(kodeFromText(k) || String(k||'').toUpperCase().trim()).kode;
  var ks = kodeSite(k);
  if (!S.byKode[k] && S.bidang && S.semuaByKode && S.semuaByKode[k]) {
    var gk = S.semuaByKode[k].grup;
    if (S.scanTarget || S.view === 'pinjamBaru' || S.view === 'pinjamKembali') { toast(k + ' milik ' + gk + ', bukan ' + S.bidang + '.', true); return false; }
    S.bidang = gk; simpanBidang(); terapkanBidang(); S.siteNama = gk; toast('Pindah ke ' + gk);
  }
  if (!S.byKode[k] && ks && ks !== S.site) { toast(k + ' adalah barang ' + siteNama(ks) + '. Ganti tempat lewat nama kamu di kanan atas.', true); return false; }
  if (S.byKode[k]) {
    stopScan();
    if (S.scanTarget) { var tg = S.scanTarget; S.scanTarget = ''; back(); setTimeout(function(){ if (tg === 'pinjamBaru') tambahKeranjang(k); else tandaiKembali(k); }, 60); return true; }
    if (S.view === 'pinjamBaru') { tambahKeranjang(k); return true; }
    if (S.view === 'pinjamKembali') { tandaiKembali(k); return true; }
    if (src === 'QR') { if (S.view === 'scan') go('list', null, true); pilihanScan(k); return true; }
    var vw = $('#vw'); if (vw) vw.classList.add('hit'); setTimeout(function(){ go('item', k); }, RM ? 0 : 280); return true;
  }
  toast((src || 'Kode') + ' tidak dikenali: ' + k, true); return false;
}
function renderScan(){
  if (S.wrapper) {
    $('#view').innerHTML = ph('Scan QR', 'Arahkan kamera ke label barang') +
      '<div class="card" style="text-align:center"><button class="btn pri block" id="camBtn" style="min-height:64px;font-size:17px">' +
        '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" style="width:24px;height:24px"><path d="M3 8V5a2 2 0 0 1 2-2h3M16 3h3a2 2 0 0 1 2 2v3M21 16v3a2 2 0 0 1-2 2h-3M8 21H5a2 2 0 0 1-2-2v-3M7 12h10"/></svg>Buka kamera</button>' +
        '<p class="small muted" style="margin:10px 0 0">Kamera terbuka layar penuh. Arahkan ke barcode atau QR di label, barang langsung terbuka.</p></div>' +
      '<div class="card"><div class="row"><input type="text" id="manual" placeholder="Atau ketik kode, mis. ' + esc(S.prefix.Media) + '012" autocapitalize="characters" aria-label="Kode barang"><button class="btn pri" id="go">Buka</button></div>' +
      '<p class="small muted" style="margin-bottom:0">Label dengan QR berisi link juga bisa di-scan langsung pakai kamera bawaan HP tanpa membuka app.</p></div>';
    stagger($('#view'), ':scope > *', 70);
    $('#camBtn').onclick = function(){ toTop({ type: 'mm-scan' }); };
    $('#go').onclick = function(){ openKode($('#manual').value); };
    $('#manual').onkeydown = function(e){ if (e.key === 'Enter') openKode($('#manual').value); };
    if (!S.scanAuto) { S.scanAuto = true; toTop({ type: 'mm-scan' }); }
    return;
  }
  $('#view').innerHTML = ph('Scan QR', 'Arahkan kamera ke label barang') +
    '<div class="card"><div class="video-wrap" id="vw"><video id="vid" playsinline muted></video><div class="aim"><i></i><i></i><i></i><i></i><b></b></div></div>' +
    '<p class="small muted" id="scMsg" style="text-align:center">Mengaktifkan kamera…</p>' +
    '<label class="btn block" style="margin-top:6px">Ambil foto QR (kalau kamera langsung tidak jalan)<input type="file" id="qrFile" accept="image/*" capture="environment" class="hidden"></label>' +
    '<div class="row" style="margin-top:12px"><input type="text" id="manual" placeholder="Atau ketik kode, mis. ' + esc(S.prefix.Media) + '012" autocapitalize="characters" aria-label="Kode barang"><button class="btn pri" id="go">Buka</button></div>' +
    '<p class="small muted" style="margin-bottom:0">Label dengan QR berisi link bisa juga di-scan langsung pakai kamera bawaan HP.</p></div>';
  stagger($('#view'), ':scope > *', 70);
  $('#go').onclick = function(){ openKode($('#manual').value); };
  $('#manual').onkeydown = function(e){ if (e.key === 'Enter') openKode($('#manual').value); };
  $('#qrFile').onchange = function(e){
    var file = e.target.files[0]; if (!file) return;
    loadJsQR().then(function(){
      var img = new Image(); img.onload = function(){
        var s = Math.min(1, 1200 / Math.max(img.width, img.height)), c = document.createElement('canvas');
        c.width = img.width*s; c.height = img.height*s; var g = c.getContext('2d'); g.drawImage(img, 0, 0, c.width, c.height);
        var r = jsQR(g.getImageData(0, 0, c.width, c.height).data, c.width, c.height);
        if (r) openKode(r.data, 'QR'); else toast('QR tidak terbaca. Coba foto lebih dekat dan lebih terang.', true);
      }; img.src = URL.createObjectURL(file);
    }).catch(function(e){ toast(e.message, true); });
  };
  if (!navigator.mediaDevices || !navigator.mediaDevices.getUserMedia) { $('#scMsg').textContent = 'Kamera langsung tidak didukung di sini. Pakai tombol foto di bawah.'; $('#vw').classList.add('hidden'); return; }
  Promise.all([loadJsQR(), navigator.mediaDevices.getUserMedia({ video: { facingMode: 'environment' }, audio: false })]).then(function(r){
    if (S.view !== 'scan') { r[1].getTracks().forEach(function(t){ t.stop(); }); return; }
    scan.stream = r[1]; var v = $('#vid'); v.srcObject = scan.stream; v.play();
    $('#scMsg').textContent = 'Arahkan kamera ke label QR';
    var c = document.createElement('canvas'), g = c.getContext('2d', { willReadFrequently: true });
    scan.timer = setInterval(function(){
      if (!v.videoWidth) return;
      var s = Math.min(1, 640 / v.videoWidth); c.width = v.videoWidth*s; c.height = v.videoHeight*s;
      g.drawImage(v, 0, 0, c.width, c.height);
      var q = jsQR(g.getImageData(0, 0, c.width, c.height).data, c.width, c.height, { inversionAttempts: 'dontInvert' });
      if (q && q.data) { var k = kodeFromText(q.data); if (k && S.byKode[normKode(k).kode]) { if (navigator.vibrate) navigator.vibrate(80); openKode(k, 'QR'); } else { $('#scMsg').textContent = 'QR terbaca, tapi bukan label inventaris: ' + q.data.slice(0, 60); } }
    }, 250);
  }).catch(function(e){
    $('#vw').classList.add('hidden');
    $('#scMsg').textContent = 'Kamera langsung tidak bisa dibuka (' + (e && e.name || e) + '). Pakai tombol "Ambil foto QR", atau scan dengan kamera bawaan HP.';
  });
}

/* ---------- peminjaman ---------- */
/** Data peminjaman milik satu tempat. Dikosongkan tiap ganti tempat supaya Bogor & Malang tidak tercampur. */
function resetPinjam(){ S.pinjamAktif = {}; S.pj = { list: null, site: '', tab: 'aktif', cart: [], form: {}, cek: {}, q: '' }; }
resetPinjam();
var ICON_BOX = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M3 8l9-5 9 5v8l-9 5-9-5z"/><path d="M3 8l9 5 9-5M12 13v8"/></svg>';
var ICON_EYE = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M2 12s3.5-7 10-7 10 7 10 7-3.5 7-10 7S2 12 2 12z"/><circle cx="12" cy="12" r="3"/></svg>';
var ICON_BACK = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M9 14l-4-4 4-4"/><path d="M5 10h9a5 5 0 0 1 0 10h-3"/></svg>';
function addDays(iso, n){ var d = new Date(iso + 'T00:00:00'); d.setDate(d.getDate() + n); return d.getFullYear() + '-' + pad2(d.getMonth() + 1) + '-' + pad2(d.getDate()); }
function tglPj(iso){ return iso ? new Date(iso + 'T00:00:00').toLocaleDateString('id-ID', { weekday: 'short', day: 'numeric', month: 'short', year: 'numeric' }) : '-'; }
function pinjamTelat(){ var ids = {}; Object.keys(S.pinjamAktif || {}).forEach(function(k){ var x = S.pinjamAktif[k]; if (x.telat) ids[x.id] = 1; }); return Object.keys(ids).length; }
function waNorm(v){ var x = String(v || '').replace(/[\s\-().]/g, ''); if (/^\+?62/.test(x)) x = '0' + x.replace(/^\+?62/, ''); return /^08\d{7,12}$/.test(x) ? x : ''; }
function waLink(v){ var x = String(v || '').replace(/\D/g, '').replace(/^0/, '62'); return 'https://wa.me/' + x; }
function setujuNames(){ return uniq((S.pj.list || []).map(function(x){ return x.persetujuan; }).filter(Boolean)); }
function ptgNames(){ var L = S.pj.list || []; return uniq([myName()].concat(L.map(function(x){ return x.petugas; }), L.map(function(x){ return x.petugasBalik; }).join(',').split(','))); }
/** Siapa saja yang terlibat: peminjam, yang menyerahkan, yang mengembalikan, yang menerima */
function pjOrang(pj, q){
  var t = function(v){ return q ? krskTandai(v, q) : esc(v); };
  var rows = [['Peminjam', pj.peminjam], ['Diserahkan oleh', pj.petugas], ['Persetujuan', pj.persetujuan]];
  if (pj.balik.length) { if (pj.pengembali) rows.push(['Dikembalikan oleh', pj.pengembali]); rows.push(['Diterima oleh', pj.petugasBalik || '-']); }
  return '<dl class="ppl">' + rows.map(function(r){ return '<dt>' + r[0] + '</dt><dd>' + (r[1] ? t(r[1]) : '<span class="muted">-</span>') + '</dd>'; }).join('') + '</dl>';
}
function pjCocok(pj, q){
  var w = String(q || '').toLowerCase().trim().split(/\s+/).filter(String); if (!w.length) return true;
  var h = [pj.id, pj.peminjam, pj.petugas, pj.persetujuan, pj.petugasBalik, pj.pengembali, pj.keperluan, pj.kontak, pj.kode.join(' '), pj.nama.join(' ')].join(' ').toLowerCase();
  return w.every(function(x){ return h.indexOf(x) >= 0; });
}
function pjById(id){ return (S.pj.list || []).filter(function(x){ return x.id === id; })[0]; }
function loadPinjam(force){
  var st = S.site;
  if (S.pj.list && S.pj.site === st && !force) return Promise.resolve();
  return run(api('getPinjam')).then(function(r){
    if (S.site !== st || !S.role) return;   // sudah pindah tempat saat memuat: jawaban tempat lama dibuang
    S.pj.list = r.list; S.pj.site = st; S.pinjamAktif = r.aktif; drawNavPinjam();
  });
}
function drawNavPinjam(){ var np = $('#navPinjam'); if (np) { var n = pinjamTelat(); np.textContent = n; np.style.display = n ? '' : 'none'; } }
function pjStatus(pj){
  if (pj.telat) return '<span class="badge b-telat">Terlambat ' + pj.hariTelat + ' hari</span>';
  var c = { 'Dipinjam': 'b-pinjam', 'Kembali sebagian': 'k-Rusak-ringan', 'Selesai': 'k-Baik', 'Dibatalkan': '' }[pj.status] || '';
  return '<span class="badge ' + c + '">' + esc(pj.status) + '</span>';
}
/** Setelah scan QR: pilih lihat data barang atau peminjaman. */
function pilihanScan(k){
  var it = S.byKode[k], pa = S.pinjamAktif[k];
  var bg = modal(it.nama, '<p class="small muted" style="margin-top:-6px"><span class="code">' + esc(k) + '</span> ' + esc(it.kategori || '') + (it.lokasi ? ' · ' + esc(it.lokasi) : '') + '</p><div class="choice">' +
    '<button type="button" data-c="lihat"><i>' + ICON_EYE + '</i><span><b>Lihat data barang</b><small>Detail, foto, riwayat, cek & lapor</small></span></button>' +
    (pa ? '<button type="button" class="kb" data-c="kembali"><i>' + ICON_BACK + '</i><span><b>Pengembalian</b><small>Dipinjam ' + esc(pa.peminjam) + ' (' + esc(pa.id) + ')' + (pa.telat ? ' · TERLAMBAT' : ' · kembali ' + esc(tglW(pa.kembali + 'T00:00:00'))) + '</small></span></button>'
        : '<button type="button" class="pj" data-c="pinjam"><i>' + ICON_BOX + '</i><span><b>Peminjaman</b><small>' + (S.pj.cart.length ? 'Tambahkan ke peminjaman yang sedang diisi (' + S.pj.cart.length + ' barang)' : 'Pinjamkan barang ini') + '</small></span></button>') +
    '</div>');
  bg.addEventListener('click', function(e){
    var b = e.target.closest('[data-c]'); if (!b) return;
    bg._close();
    setTimeout(function(){
      if (b.dataset.c === 'lihat') go('item', k);
      else if (b.dataset.c === 'kembali') bukaKembali(pa.id, k);
      else mulaiPinjam([k]);
    }, RM ? 0 : 200);
  });
}
function mulaiPinjam(kodes){
  (kodes || []).forEach(function(k){ if (S.pj.cart.indexOf(k) < 0 && !S.pinjamAktif[k]) S.pj.cart.push(k); });
  if (!S.pj.form.pinjam) S.pj.form.pinjam = today();
  if (S.view === 'pinjamBaru') renderPinjamBaru(); else go('pinjamBaru');
}
function bukaKembali(id, kode){
  S.pj.cek[id] = S.pj.cek[id] || {};
  if (kode) S.pj.cek[id][kode] = true;
  (S.pj.list && pjById(id) ? Promise.resolve() : loadPinjam(true)).then(function(){ go('pinjamKembali', id); });
}
function scanUntuk(target){
  if (S.wrapper) { toTop({ type: 'mm-scan' }); return; }
  S.scanTarget = target; go('scan');
}
function tambahKeranjang(k){
  var it = S.byKode[k]; if (!it) return;
  if (S.pinjamAktif[k]) { toast(k + ' masih dipinjam ' + S.pinjamAktif[k].peminjam, true); return; }
  if (S.pj.cart.indexOf(k) >= 0) { toast(it.nama + ' sudah ada di daftar'); return; }
  S.pj.cart.push(k); toast('+ ' + it.nama);
  if (S.view === 'pinjamBaru') drawCart();
}
function tandaiKembali(k){
  var pj = pjById(S.kode); if (!pj) return;
  var it = S.byKode[k], nm = it ? it.nama : k;
  if (pj.sisa.indexOf(k) >= 0) { S.pj.cek[pj.id][k] = true; toast('✓ ' + nm); drawCek(); }
  else if (pj.kode.indexOf(k) >= 0) toast(nm + ' sudah dikembalikan sebelumnya');
  else toast(k + ' bukan barang di peminjaman ' + pj.id, true);
}

function renderPinjam(){
  if (!S.pj.list) { $('#view').innerHTML = ph('Peminjaman', 'Memuat…') + '<div class="card muted">Memuat…</div>'; loadPinjam().then(function(){ if (S.view === 'pinjam') renderPinjam(); }); return; }
  var T = S.pj, bidPj = S.bidang || T.bid || '';
  var L = bidPj ? S.pj.list.filter(function(x){ return pjBidang(x).indexOf(bidPj) >= 0; }) : S.pj.list;
  var aktif = L.filter(function(x){ return x.sisa.length; }), telat = aktif.filter(function(x){ return x.telat; }), selesai = L.filter(function(x){ return !x.sisa.length; });
  var list = T.tab === 'telat' ? telat : T.tab === 'selesai' ? selesai : aktif;
  T.cari = T.cari || '';
  var tb = function(k, l, n){ return '<button data-pt="' + k + '" aria-pressed="' + (T.tab === k) + '">' + l + ' (' + n + ')</button>'; };
  $('#view').innerHTML = ph('Peminjaman' + (bidPj ? ' · ' + esc(bidPj) : ''), aktif.length + ' berjalan · ' + telat.length + ' terlambat') +
    (S.bidang ? '' : '<div class="seg" id="pjBid" style="margin-bottom:12px">' + [''].concat(GRUP_ALL).map(function(g){ return '<button data-pbd="' + esc(g) + '" aria-pressed="' + (bidPj === g) + '">' + (g ? esc(g) : 'Semua') + '</button>'; }).join('') + '</div>') +
    (telat.length ? '<div class="pjban telat"><span class="grow"><b>' + telat.length + ' peminjaman terlambat dikembalikan.</b></span><button class="btn sm" data-pt="telat">Lihat</button></div>' : '') +
    '<div class="row wrap" style="margin-bottom:12px;gap:8px"><button class="btn pri grow" id="pjBaru">+ Peminjaman baru' + (T.cart.length ? ' (lanjutkan, ' + T.cart.length + ' barang)' : '') + '</button><button class="btn" id="pjScan">Scan barang</button></div>' +
    '<div class="search pjq">' + ICON_SEARCH + '<input type="search" id="pjQ" placeholder="Cari nama peminjam, petugas, yang mengembalikan, barang…" value="' + esc(T.cari) + '" aria-label="Cari peminjaman" autocomplete="off"></div>' +
    '<div class="seg" id="pjSeg" style="margin-bottom:12px">' + tb('aktif', 'Berjalan', aktif.length) + tb('telat', 'Terlambat', telat.length) + tb('selesai', 'Selesai', selesai.length) + '</div>' +
    '<div class="card" id="pjList"></div>';
  var drawPj = function(){
    var q = T.cari.trim(), res = q ? L.filter(function(x){ return pjCocok(x, q); }) : list;
    $('#pjSeg').classList.toggle('hidden', !!q);
    $('#pjList').innerHTML = (q ? '<p class="small muted" style="margin:0 2px 4px">' + res.length + ' peminjaman cocok dengan "' + esc(q) + '" (semua status)</p>' : '') +
      (res.length ? res.map(function(x){ return pjCard(x, q); }).join('') : '<p class="muted" style="text-align:center;margin:18px 0">' + (q ? 'Tidak ada peminjaman yang cocok.' : T.tab === 'selesai' ? 'Belum ada peminjaman yang selesai.' : T.tab === 'telat' ? 'Tidak ada yang terlambat.' : 'Tidak ada barang yang sedang dipinjam.') + '</p>');
  };
  drawPj();
  var tq; $('#pjQ').oninput = function(e){ clearTimeout(tq); tq = setTimeout(function(){ T.cari = e.target.value; drawPj(); }, 150); };
  stagger($('#view'), ':scope > *', 60);
  $$('[data-pt]').forEach(function(b){ b.onclick = function(){ T.tab = b.dataset.pt; renderPinjam(); }; });
  $$('[data-pbd]').forEach(function(b){ b.onclick = function(){ T.bid = b.dataset.pbd; renderPinjam(); }; });
  $('#pjBaru').onclick = function(){ mulaiPinjam([]); };
  $('#pjScan').onclick = function(){ scanUntuk(''); if (!S.wrapper) S.scanTarget = ''; };
  $('#pjList').onclick = function(e){
    var b = e.target.closest('[data-pk]'), c = e.target.closest('[data-pb]');
    if (b) bukaKembali(b.dataset.pk);
    else if (c) {
      var pj = pjById(c.dataset.pb);
      modal('Batalkan peminjaman', '<p style="margin-top:0"><b>' + esc(pj.id) + '</b> · ' + esc(pj.peminjam) + ' · ' + pj.kode.length + ' barang</p>' + field('Alasan', inp('alasan', '', 'placeholder="mis. salah input"')) +
        '<div class="warnbox">Peminjaman ditandai Dibatalkan, barangnya tidak lagi tercatat dipinjam.</div>',
        function(f){ return run(api('batalPinjam', { id: pj.id, alasan: val(f, 'alasan') })).then(function(r){ S.pinjamAktif = r.aktif; S.pj.list = null; toast(pj.id + ' dibatalkan'); render(); }); }, 'Batalkan', 'bad');
    }
  };
}
function pjCard(pj, q){
  var nm = function(k, i){ var it = S.byKode[k]; return esc((it && it.nama) || pj.nama[i] || k); };
  return '<div class="pjc"><div class="top"><span class="code">' + esc(pj.id) + '</span>' + pjStatus(pj) + '<span class="small muted grow" style="text-align:right">' + pj.kode.length + ' barang' + (pj.sisa.length && pj.balik.length ? ' · ' + pj.sisa.length + ' belum kembali' : '') + '</span></div>' +
    '<div class="pjwho">' + (q ? krskTandai(pj.peminjam, q) : esc(pj.peminjam)) + '</div>' +
    (pj.keperluan || pj.kontak ? '<div class="sub">' + esc(pj.keperluan) + (pj.keperluan && pj.kontak ? ' · ' : '') + (pj.kontak ? '<a class="wa" href="' + esc(waLink(pj.kontak)) + '" target="_blank" rel="noopener">WhatsApp ' + esc(pj.kontak) + '</a>' : '') + '</div>' : '') +
    '<div class="tg">Pinjam <b>' + esc(tglPj(pj.pinjam)) + '</b> → kembali <b' + (pj.telat ? ' style="color:var(--bad)"' : '') + '>' + esc(tglPj(pj.kembali)) + '</b>' + (pj.tglBalik && !pj.sisa.length ? ' · dikembalikan ' + esc(tglW(pj.tglBalik)) : '') + '</div>' + pjOrang(pj, q) +
    '<div class="bar">' + pj.kode.slice(0, 8).map(function(k, i){ return '<span class="' + (pj.balik.indexOf(k) >= 0 ? 'ok' : '') + '" title="' + esc(k) + '">' + nm(k, i) + '</span>'; }).join('') + (pj.kode.length > 8 ? '<span>+' + (pj.kode.length - 8) + ' lagi</span>' : '') + '</div>' +
    (pj.sisa.length ? '<div class="acts"><button class="btn sm pri" data-pk="' + esc(pj.id) + '">Pengembalian</button>' + (isAdmin() && !pj.balik.length ? '<button class="btn sm danger" data-pb="' + esc(pj.id) + '">Batalkan</button>' : '') + '</div>' : '') + '</div>';
}

function renderPinjamBaru(){
  var F = S.pj.form; if (!F.pinjam) F.pinjam = today();
  var names = uniq((S.pj.list || []).map(function(x){ return x.peminjam; }));
  $('#view').innerHTML = ph('Peminjaman baru', 'Data peminjam & barang yang dibawa') +
    '<div class="card"><h2>Peminjam</h2>' +
      field('Nama peminjam *', '<input type="text" id="fPeminjam" list="dlPj" autocomplete="off" value="' + esc(F.peminjam || '') + '" placeholder="mis. Ust. Ahmad / Panitia Kajian">') + dl('dlPj', names) +
      field('Diserahkan oleh *', '<input type="text" id="fPetugas" list="dlPtg" autocomplete="off" value="' + esc(F.petugas != null ? F.petugas : myName()) + '" placeholder="Nama petugas yang menyerahkan barang">') + dl('dlPtg', ptgNames()) +
      field('Persetujuan *', '<input type="text" id="fSetuju" list="dlSetuju" autocomplete="off" value="' + esc(F.setuju || '') + '" placeholder="Nama yang menyetujui peminjaman">') + dl('dlSetuju', setujuNames()) +
      field('No WhatsApp peminjam *', '<input type="tel" id="fKontak" inputmode="tel" autocomplete="tel" value="' + esc(F.kontak || '') + '" placeholder="08xxxxxxxxxx">') +
      '<p class="small muted" style="margin:-6px 0 12px">Wajib nomor WhatsApp aktif (08… atau 62…), untuk menghubungi peminjam.</p>' +
      field('Keperluan / kegiatan', '<input type="text" id="fKeperluan" value="' + esc(F.keperluan || '') + '" placeholder="mis. Kajian Akbar Ahad">') +
      '<div class="row"><div class="grow">' + field('Tanggal pinjam', '<input type="date" id="fPinjam" value="' + esc(F.pinjam) + '">') + '</div>' +
        '<div class="grow">' + field('Tanggal kembali *', '<input type="date" id="fKembali" value="' + esc(F.kembali || '') + '" min="' + esc(F.pinjam) + '">') + '</div></div>' +
      '<div class="qd"><span class="small muted" style="align-self:center">Kembali:</span>' + [[0, 'Hari ini'], [1, 'Besok'], [3, '3 hari'], [7, '1 pekan']].map(function(x){ return '<button type="button" class="chip" data-qd="' + x[0] + '">' + x[1] + '</button>'; }).join('') + '</div>' +
    '</div>' +
    '<div class="card"><div class="row" style="margin-bottom:10px"><h2 class="grow" style="margin:0">Barang dipinjam</h2><button class="btn sm pri" id="cScan">Scan barang</button></div>' +
      '<div class="search">' + ICON_SEARCH + '<input type="search" id="cQ" placeholder="Cari nama / kode barang untuk ditambah…" autocomplete="off" value="' + esc(S.pj.q) + '"></div>' +
      '<div id="cRes"></div><div id="cart"></div></div>' +
    '<button class="btn pri block" id="pjSimpan" style="min-height:52px"></button>' +
    '<p class="small muted" style="text-align:center">Barang yang sedang dipinjam orang lain tidak bisa ditambahkan.</p>';
  stagger($('#view'), ':scope > .card', 60);
  var simpanF = function(){ F.petugas = $('#fPetugas').value; F.setuju = $('#fSetuju').value; F.peminjam = $('#fPeminjam').value; F.kontak = $('#fKontak').value; F.keperluan = $('#fKeperluan').value; F.pinjam = $('#fPinjam').value || today(); F.kembali = $('#fKembali').value; $('#fKembali').min = F.pinjam; };
  ['fPeminjam', 'fKontak', 'fKeperluan', 'fPetugas', 'fSetuju', 'fPinjam', 'fKembali'].forEach(function(id){ $('#' + id).oninput = simpanF; $('#' + id).onchange = simpanF; });
  $$('[data-qd]').forEach(function(b){ b.onclick = function(){ simpanF(); F.kembali = addDays(F.pinjam, Number(b.dataset.qd)); $('#fKembali').value = F.kembali; }; });
  $('#cScan').onclick = function(){ simpanF(); scanUntuk('pinjamBaru'); };
  var t; $('#cQ').oninput = function(e){ clearTimeout(t); t = setTimeout(function(){ S.pj.q = e.target.value; drawCartSearch(); }, 150); };
  $('#cRes').onclick = function(e){ var b = e.target.closest('[data-add]'); if (b) { tambahKeranjang(b.dataset.add); drawCartSearch(); } };
  $('#cart').onclick = function(e){ var b = e.target.closest('[data-rm]'); if (b) { S.pj.cart = S.pj.cart.filter(function(k){ return k !== b.dataset.rm; }); drawCart(); } };
  $('#pjSimpan').onclick = function(){
    simpanF();
    if (!F.peminjam.trim()) return toast('Isi nama peminjam', true);
    if (!F.petugas.trim()) return toast('Isi nama petugas yang menyerahkan', true);
    if (!(F.setuju || '').trim()) { $('#fSetuju').focus(); return toast('Isi nama yang menyetujui peminjaman', true); }
    var wa = waNorm(F.kontak); if (!wa) { $('#fKontak').focus(); return toast('Isi nomor WhatsApp peminjam yang benar, mis. 081234567890', true); }
    if (!F.kembali) return toast('Isi tanggal kembali', true);
    if (!S.pj.cart.length) return toast('Tambahkan minimal satu barang', true);
    var btn = this; btn.disabled = true;
    run(api('buatPinjam', { peminjam: F.peminjam, kontak: wa, persetujuan: F.setuju.trim(), keperluan: F.keperluan, tglPinjam: F.pinjam, tglKembali: F.kembali, kode: S.pj.cart, petugas: F.petugas.trim() })).then(function(r){
      S.pinjamAktif = r.aktif; S.pj.list = null; S.pj.cart = []; S.pj.form = {}; S.pj.q = ''; S.pj.tab = 'aktif';
      toast('Peminjaman ' + r.pinjam.id + ' tersimpan (' + r.pinjam.kode.length + ' barang)');
      S.stack = []; go('pinjam', null, true);
    }).catch(function(){ btn.disabled = false; });
  };
  drawCartSearch(); drawCart();
}
function cartRow(it, right){
  var th = thumbUrl(coverOf(it), 80);
  return '<div class="crow"><div class="thumb' + (th ? ' img' : '') + '" style="width:40px;height:40px' + (th ? ';background-image:url(\'' + th + '\')' : '') + '">' + (th ? '' : gShort(it.grup)) + '</div>' +
    '<div class="grow"><div class="nm">' + esc(it.nama) + '</div><div class="mt"><span class="code">' + esc(it.kode) + '</span> ' + esc(it.kategori || '') + (it.lokasi ? ' · ' + esc(it.lokasi) : '') + '</div></div>' + right + '</div>';
}
function drawCartSearch(){
  var box = $('#cRes'); if (!box) return;
  var q = S.pj.q.toLowerCase().trim(); if (!q) { box.innerHTML = ''; box.className = ''; return; }
  var words = q.split(/\s+/);
  var res = S.items.filter(function(it){ var h = (it.kode + ' ' + it.nama + ' ' + it.kategori).toLowerCase(); return words.every(function(w){ return h.indexOf(w) >= 0; }); }).slice(0, 12);
  box.className = 'sres';
  box.innerHTML = res.length ? res.map(function(it){
    var pa = S.pinjamAktif[it.kode], ada = S.pj.cart.indexOf(it.kode) >= 0;
    return cartRow(it, pa ? '<span class="badge b-pinjam" title="Dipinjam ' + esc(pa.peminjam) + '">Dipinjam</span>' : ada ? '<span class="badge k-Baik">Ditambah</span>' : '<button class="btn sm pri" data-add="' + esc(it.kode) + '">+ Tambah</button>');
  }).join('') : '<p class="muted small" style="padding:10px;margin:0">Tidak ada barang yang cocok.</p>';
}
function drawCart(){
  var box = $('#cart'); if (!box) return;
  var items = S.pj.cart.map(function(k){ return S.byKode[k]; }).filter(Boolean);
  box.innerHTML = items.length ? items.map(function(it){ return cartRow(it, '<button class="icon-btn" data-rm="' + esc(it.kode) + '" aria-label="Hapus ' + esc(it.kode) + ' dari daftar">✕</button>'); }).join('') +
      '<p class="small muted" style="margin:10px 0 0">' + items.length + ' barang · nilai ' + esc(rpShort(items.reduce(function(s, i){ return s + (i.harga || 0); }, 0))) + '</p>'
    : '<p class="muted small" style="margin:6px 0 0">Belum ada barang. Pencet <b>Scan barang</b> lalu arahkan ke label, atau cari di atas.</p>';
  var b = $('#pjSimpan'); if (b) b.textContent = 'Simpan peminjaman' + (items.length ? ' (' + items.length + ' barang)' : '');
}

function renderPinjamKembali(){
  var pj = pjById(S.kode);
  if (!pj) { $('#view').innerHTML = ph('Pengembalian', 'Memuat…') + '<div class="card muted">Memuat…</div>'; loadPinjam(true).then(function(){ if (S.view === 'pinjamKembali') { if (pjById(S.kode)) renderPinjamKembali(); else { toast('Peminjaman tidak ditemukan', true); go('pinjam', null, true); } } }); return; }
  var C = S.pj.cek[pj.id] = S.pj.cek[pj.id] || {};
  var K = (S.pj.ki = S.pj.ki || {})[pj.id] = (S.pj.ki || {})[pj.id] || {};
  $('#view').innerHTML = ph('Pengembalian', esc(pj.id) + ' · ' + esc(pj.peminjam)) +
    (pj.telat ? '<div class="pjban telat"><b>Terlambat ' + pj.hariTelat + ' hari.</b> Seharusnya kembali ' + esc(tglPj(pj.kembali)) + '.</div>' : '') +
    '<div class="card"><div class="top row wrap" style="gap:8px"><span class="code">' + esc(pj.id) + '</span>' + pjStatus(pj) + '</div>' +
      '<div class="pjwho" style="font-weight:700;font-size:17px;margin-top:8px">' + esc(pj.peminjam) + '</div>' +
      (pj.keperluan || pj.kontak ? '<div class="small muted">' + esc(pj.keperluan) + (pj.keperluan && pj.kontak ? ' · ' : '') + (pj.kontak ? '<a class="wa" href="' + esc(waLink(pj.kontak)) + '" target="_blank" rel="noopener">WhatsApp ' + esc(pj.kontak) + '</a>' : '') + '</div>' : '') +
      '<div class="small" style="margin-top:6px">Pinjam <b>' + esc(tglPj(pj.pinjam)) + '</b> → kembali <b>' + esc(tglPj(pj.kembali)) + '</b></div>' + pjOrang(pj) +
      (pj.catatan ? '<pre class="small muted" style="margin:8px 0 0">' + esc(pj.catatan) + '</pre>' : '') + '</div>' +
    '<div class="card"><div class="row wrap" style="margin-bottom:6px;gap:8px"><h2 class="grow" style="margin:0">Cek barang</h2><button class="btn sm pri" id="kScan">Scan barang kembali</button><button class="btn sm" id="kAll">Centang semua</button></div>' +
      '<div class="prog"><div id="kBar"></div></div><div id="kSum"></div><div id="kList"></div></div>' +
    '<div class="card"><h2>Yang mengembalikan</h2>' +
      field('Dikembalikan oleh *', '<input type="text" id="kOleh" list="dlKo" autocomplete="off" value="' + esc(K.oleh != null ? K.oleh : pj.peminjam) + '" placeholder="Nama orang yang membawa barang kembali">') + dl('dlKo', uniq([pj.peminjam].concat((S.pj.list || []).map(function(x){ return x.peminjam; })))) +
      field('Diterima oleh (petugas) *', '<input type="text" id="kTerima" list="dlPtg2" autocomplete="off" value="' + esc(K.terima != null ? K.terima : myName()) + '" placeholder="Nama petugas yang menerima">') + dl('dlPtg2', ptgNames()) +
      field('Catatan pengembalian (opsional)', '<textarea id="kCat" placeholder="mis. kabel kusut, 1 mic baterainya habis"></textarea>') +
      '<button class="btn pri block" id="kSimpan" style="min-height:52px">Simpan pengembalian</button></div>';
  stagger($('#view'), ':scope > *', 60);
  $('#kOleh').oninput = function(){ K.oleh = this.value; }; $('#kTerima').oninput = function(){ K.terima = this.value; }; $('#kCat').oninput = function(){ K.cat = this.value; };
  if (K.cat) $('#kCat').value = K.cat;
  $('#kScan').onclick = function(){ scanUntuk('pinjamKembali'); };
  $('#kAll').onclick = function(){ pj.sisa.forEach(function(k){ C[k] = true; }); drawCek(); };
  $('#kList').onchange = function(e){ var c = e.target.closest('[data-ck]'); if (c) { C[c.dataset.ck] = c.checked; drawCek(); } };
  $('#kSimpan').onclick = function(){
    var kembali = pj.sisa.filter(function(k){ return C[k]; }), kurang = pj.sisa.filter(function(k){ return !C[k]; });
    if (!kembali.length) return toast('Centang atau scan barang yang dikembalikan', true);
    var oleh = $('#kOleh').value.trim(), terima = $('#kTerima').value.trim();
    if (!oleh) { $('#kOleh').focus(); return toast('Isi siapa yang mengembalikan barang', true); }
    if (!terima) { $('#kTerima').focus(); return toast('Isi nama petugas yang menerima', true); }
    var kirim = function(){
      return run(api('kembalikanPinjam', { id: pj.id, kode: kembali, catatan: $('#kCat') ? $('#kCat').value : '', pengembali: oleh, penerima: terima })).then(function(r){
        S.pinjamAktif = r.aktif; delete S.pj.cek[pj.id]; delete S.pj.ki[pj.id]; S.pj.list = null;
        toast(r.kurang.length ? 'Tersimpan. ' + r.kurang.length + ' barang masih belum kembali' : 'Semua barang ' + pj.id + ' sudah kembali');
        S.stack = []; S.pj.tab = r.kurang.length ? 'aktif' : 'selesai'; go('pinjam', null, true);
      });
    };
    if (!kurang.length) { this.disabled = true; var btn = this; kirim().catch(function(){ btn.disabled = false; }); return; }
    modal('Ada barang yang kurang', '<div class="warnbox"><b>' + kurang.length + ' barang belum kembali:</b><br>' + kurang.map(function(k){ var it = S.byKode[k]; return esc(k + ' ' + (it ? it.nama : '')); }).join('<br>') + '</div>' +
      '<p class="small">Barang yang dicentang dicatat sudah kembali. Yang belum tetap tercatat dipinjam <b>' + esc(pj.peminjam) + '</b> (status <b>Kembali sebagian</b>) sampai dikembalikan.</p>', function(){ return kirim(); }, 'Simpan kembali sebagian');
  };
  drawCek();
}
function drawCek(){
  var pj = pjById(S.kode), box = $('#kList'); if (!pj || !box) return;
  var C = S.pj.cek[pj.id] || {};
  var ok = pj.sisa.filter(function(k){ return C[k]; }), kurang = pj.sisa.filter(function(k){ return !C[k]; });
  var total = pj.kode.length, sudah = pj.balik.length + ok.length;
  box.innerHTML = pj.kode.map(function(k, i){
    var it = S.byKode[k] || { kode: k, nama: pj.nama[i] || k, kategori: '', grup: grupDariKode(k) };
    if (pj.balik.indexOf(k) >= 0) return '<div class="crow done">' + cartRow(it, '<span class="badge k-Baik">Sudah kembali</span>').replace(/^<div class="crow">|<\/div>$/g, '') + '</div>';
    return '<label class="crow" style="cursor:pointer"><input type="checkbox" data-ck="' + esc(k) + '"' + (C[k] ? ' checked' : '') + '>' + cartRow(it, '').replace(/^<div class="crow">|<\/div>$/g, '') + '</label>';
  }).join('');
  $('#kBar').style.width = (sudah / total * 100) + '%';
  $('#kSum').innerHTML = kurang.length
    ? '<div class="warnbox" style="margin:0 0 8px"><b>Kembali ' + sudah + ' dari ' + total + '.</b> Kurang ' + kurang.length + ': ' + kurang.slice(0, 6).map(function(k){ var it = S.byKode[k]; return esc(it ? it.nama : k); }).join(', ') + (kurang.length > 6 ? ', …' : '') + '</div>'
    : '<div class="okbox" style="margin:0 0 8px"><b>Lengkap.</b> Semua ' + total + ' barang sudah kembali.</div>';
}

/* ---------- perlu perhatian (pengganti opname): hanya barang rusak / servis / hilang ---------- */
function renderPerhatian(){
  if (S.perh.grup === '#rusak') return renderRusak();
  var P = S.perh, all = perhatianItems().filter(function(i){ return !P.grup || i.grup === P.grup; });
  if (!KERUSAKAN[P.k]) P.j = '';
  var tgl = function(i){ return (i.masalah && i.masalah.waktu) || ''; };
  var byK = all.filter(function(i){ return !P.k || i.kondisi === P.k; });
  var list = byK.filter(function(i){ if (!P.j) return true; var j = jenisRusak(i); return P.j === '-' ? !j.length : j.indexOf(P.j) >= 0; }).sort(function(a, b){
    var d = PERHATIAN.indexOf(a.kondisi) - PERHATIAN.indexOf(b.kondisi); return d || (tgl(a) < tgl(b) ? 1 : -1);
  });
  var sum = function(arr){ return arr.reduce(function(t, i){ return t + hargaBrg(i); }, 0); };
  var ofK = function(k){ return all.filter(function(i){ return i.kondisi === k; }); };
  var gb = function(g, l){ return '<button data-pg="' + g + '" aria-pressed="' + (P.grup === g) + '">' + l + '</button>'; };
  // jenis kerusakan yang ada di kondisi terpilih (+ yang belum dikategorikan)
  var jHtml = '';
  if (KERUSAKAN[P.k]) {
    var jc = {}, belum = 0;
    byK.forEach(function(i){ var j = jenisRusak(i); if (!j.length) belum++; j.forEach(function(x){ jc[x] = (jc[x] || 0) + 1; }); });
    var urut = KERUSAKAN[P.k].filter(function(x){ return jc[x]; }).concat(Object.keys(jc).filter(function(x){ return KERUSAKAN[P.k].indexOf(x) < 0; }));
    jHtml = '<div class="jrow"><div class="eyebrow" style="margin:4px 0 8px">Jenis kerusakan · ' + esc(P.k.toLowerCase()) + '</div><div class="chips">' +
      '<button class="chip sm" data-pj="" aria-pressed="' + !P.j + '">Semua<b>' + byK.length + '</b></button>' +
      urut.map(function(x){ return '<button class="chip sm" data-pj="' + esc(x) + '" aria-pressed="' + (P.j === x) + '">' + esc(x) + '<b>' + jc[x] + '</b></button>'; }).join('') +
      (belum ? '<button class="chip sm" data-pj="-" aria-pressed="' + (P.j === '-') + '">Belum dikategorikan<b>' + belum + '</b></button>' : '') + '</div></div>';
  }
  var labelNilai = P.j ? (P.j === '-' ? P.k + ' (belum dikategorikan)' : P.k + ' · ' + P.j) : P.k ? P.k : 'semua barang bermasalah';
  $('#view').innerHTML = ph('Perlu Perhatian', all.length ? all.length + ' barang rusak, servis, atau hilang · ' + esc(rpShort(sum(all))) : 'Tidak ada barang bermasalah') +
    '<div class="card"><div class="seg" style="margin-bottom:12px">' + gb('', 'Semua') + GRUP.map(function(g){ return gb(g, g); }).join('') + gb('#rusak', 'Kerusakan') + '</div>' +
      '<div class="chips"><button class="chip" data-pk="" aria-pressed="' + !P.k + '">Semua<b>' + all.length + '</b></button>' +
      PERHATIAN.map(function(k){ return '<button class="chip" data-pk="' + k + '" aria-pressed="' + (P.k === k) + '"><i class="dot" style="background:' + KCOL[k] + ';margin-right:2px"></i>' + k + '<b>' + ofK(k).length + '</b></button>'; }).join('') + '</div>' +
      jHtml + '</div>' +
    (all.length ? '<div class="card nilai"><div class="eyebrow">Nilai barang · ' + esc(labelNilai) + '</div>' +
      '<div class="big">' + esc(rp(sum(list))) + '</div>' +
      '<div class="small muted">' + list.length + ' barang · ' + list.reduce(function(t, i){ return t + (Number(i.qty) || 1); }, 0) + ' unit · menurut harga perolehan yang terdaftar di inventaris</div>' +
      (!P.k ? '<div class="nk">' + PERHATIAN.map(function(k){ var a = ofK(k); return a.length ? '<button class="nkr" data-pk="' + k + '"><i class="dot" style="background:' + KCOL[k] + '"></i><span class="grow">' + k + ' <small>' + a.length + ' barang</small></span><b>' + esc(rp(sum(a))) + '</b></button>' : ''; }).join('') + '</div>' : '') +
    '</div>' : '') +
    '<div class="card" id="pList">' + (list.length ? list.map(perhRow).join('') :
      '<div class="okbig">' + ICON_CHECK + '<h2>Semua aman</h2><p class="muted small" style="margin:0">Tidak ada barang ' + (P.k ? P.k.toLowerCase() : 'rusak, servis, atau hilang') + (P.grup ? ' di ' + P.grup : '') + '.</p></div>') + '</div>';
  stagger($('#view'), ':scope > *', 70); stagger($('#pList'), ':scope > .pit', 35, 12);
  $$('[data-pg]').forEach(function(b){ b.onclick = function(){ P.grup = b.dataset.pg; renderPerhatian(); }; });
  $$('[data-pk]').forEach(function(b){ b.onclick = function(){ P.k = b.dataset.pk; P.j = ''; renderPerhatian(); }; });
  $$('[data-pj]').forEach(function(b){ b.onclick = function(){ P.j = b.dataset.pj; renderPerhatian(); }; });
  $('#pList').onclick = function(e){
    var row = e.target.closest('.pit'); if (!row) return;
    var it = S.byKode[row.dataset.k], ok = e.target.closest('[data-pok]');
    if (ok) {
      ok.disabled = true;
      run(api('cek', { kode: it.kode, kondisi: 'Baik', kelengkapan: it.kelengkapan, kegiatan: 'Tindak lanjut: ' + ok.textContent, catatan: '' }))
        .then(function(res){ applyItem(res.item); addEntry(res.entry); toast(it.kode + ': ' + ok.textContent.toLowerCase()); row.classList.add('out'); setTimeout(function(){ if (S.view === 'perhatian') render(); }, RM ? 0 : 340); })
        .catch(function(){ ok.disabled = false; });
    } else if (e.target.closest('[data-pup]')) openForm('cek', it);
    else if (e.target.closest('[data-open]')) go('item', it.kode);
  };
}
/* Tab Kerusakan: nilai barang rusak (harga per barang & total), dikelompokkan rusak berat / ringan dan jenisnya */
function renderRusak(){
  var P = S.perh, rf = P.rf || '';
  var rusak = perhatianItems().filter(function(i){ return KERUSAKAN[i.kondisi]; });
  var gb = function(g, l){ return '<button data-pg="' + g + '" aria-pressed="' + (P.grup === g) + '">' + l + '</button>'; };
  var sum = function(a){ return a.reduce(function(t, i){ return t + hargaBrg(i); }, 0); };
  var unit = function(a){ return a.reduce(function(t, i){ return t + (Number(i.qty) || 1); }, 0); };
  var LV = [['Rusak berat', 'Rusak berat', 'b'], ['Rusak ringan', 'Rusak ringan', 'r']];
  var tot = sum(rusak);
  var row = function(it){
    var q = Number(it.qty) || 1, h = hargaBrg(it), sat = Number(it.harga) || (q ? h / q : h), j = jenisRusak(it);
    return '<button class="rrow" data-k="' + esc(it.kode) + '"><span class="grow"><b>' + esc(it.nama || '(tanpa nama)') + '</b>' +
      '<small><span class="code">' + esc(it.kode) + '</span> ' + esc(it.grup) + (it.lokasi ? ' · ' + esc(it.lokasi) : '') + '</small>' +
      (j.length ? '<span class="jtags">' + j.map(function(x){ return '<span class="jtag ' + (it.kondisi === 'Rusak berat' ? 'b' : 'r') + '">' + esc(x) + '</span>'; }).join('') + '</span>' : '<small class="muted">Jenis kerusakan belum dipilih</small>') + '</span>' +
      '<span class="rh">' + (h ? '<small>' + esc(rp(sat)) + ' / item' + (q > 1 ? ' × ' + q : '') + '</small><b>' + esc(rp(h)) + '</b>' : '<small class="muted">Harga belum diisi</small>') + '</span></button>';
  };
  var sec = LV.map(function(L){
    var arr = rusak.filter(function(i){ return i.kondisi === L[0]; }), jc = {};
    arr.forEach(function(i){ var j = jenisRusak(i); (j.length ? j : ['Belum dikategorikan']).forEach(function(x){ (jc[x] = jc[x] || []).push(i); }); });
    var jen = KERUSAKAN[L[0]].concat(Object.keys(jc).filter(function(x){ return KERUSAKAN[L[0]].indexOf(x) < 0; }));
    var pilih = rf.indexOf(L[0] + '|') === 0 ? rf.slice(L[0].length + 1) : '';
    var show = pilih ? (jc[pilih] || []) : arr;
    show = show.slice().sort(function(a, b){ return hargaBrg(b) - hargaBrg(a); });
    return '<section class="card rsec ' + L[2] + '"><div class="khd"><span class="kdot"></span><div class="grow"><h2>' + L[1] + '</h2></div>' +
        '<div class="rtot"><b>' + esc(rp(sum(arr))) + '</b><small>' + arr.length + ' barang · ' + unit(arr) + ' unit</small></div></div><p class="rdesc">' + esc(KRSK_SIFAT[L[0]]) + '</p>' +
      '<div class="eyebrow" style="margin:10px 0 8px">Kategori kerusakan</div><div class="rj">' + jen.map(function(j){
        var a = jc[j] || [];
        return '<button class="rjb' + (a.length ? '' : ' nol') + '" data-rf="' + esc(L[0] + '|' + j) + '" aria-pressed="' + (pilih === j) + '"><span>' + esc(j) + '</span><small>' + a.length + ' barang' + (a.length ? ' · ' + esc(rpShort(sum(a))) : '') + '</small></button>';
      }).join('') + '</div>' +
      (show.length ? '<div class="rlist">' + show.map(row).join('') + '</div><div class="rfoot"><span class="grow">Total ' + (pilih ? esc(L[1].toLowerCase()) + ' · ' + esc(pilih) : esc(L[1].toLowerCase())) + '</span><b>' + esc(rp(sum(show))) + '</b></div>'
        : '<p class="muted small" style="margin:12px 0 0">Tidak ada barang ' + (pilih ? esc(L[1].toLowerCase()) + ' dengan kerusakan ' + esc(pilih.toLowerCase()) : esc(L[1].toLowerCase())) + '.</p>') +
      '</section>';
  }).join('');
  var nB = sum(rusak.filter(function(i){ return i.kondisi === 'Rusak berat'; }));
  $('#view').innerHTML = ph('Perlu Perhatian', 'Kerusakan · ' + rusak.length + ' barang rusak · ' + esc(rpShort(tot))) +
    '<div class="card"><div class="seg">' + gb('', 'Semua') + GRUP.map(function(g){ return gb(g, g); }).join('') + gb('#rusak', 'Kerusakan') + '</div></div>' +
    '<div class="dhero rhero"><img class="wm" src="' + ASSET.emblemW + '" alt=""><div class="eyebrow">Total nilai barang rusak</div><div class="big">' + esc(rp(tot)) + '</div>' +
      '<div class="small" style="color:var(--onnavy-dim)">' + rusak.length + ' barang · ' + unit(rusak) + ' unit · menurut harga yang terdaftar di inventaris</div>' +
      '<div class="split"><i style="width:' + (tot ? nB / tot * 100 : 0) + '%;background:#E08A7E"></i><i style="width:' + (tot ? (tot - nB) / tot * 100 : 0) + '%;background:#E3C57A"></i></div>' +
      '<div class="lg2">' + [['Rusak berat', '#E08A7E', nB], ['Rusak ringan', '#E3C57A', tot - nB]].map(function(x){ return '<div class="lgi"><i class="dot" style="background:' + x[1] + '"></i><div><span>' + x[0] + '</span><b>' + esc(rpKpi(x[2])) + '</b></div></div>'; }).join('') + '</div></div>' +
    sec;
  stagger($('#view'), ':scope > *', 70);
  $$('[data-pg]').forEach(function(b){ b.onclick = function(){ P.grup = b.dataset.pg; P.rf = ''; renderPerhatian(); }; });
  $$('[data-rf]').forEach(function(b){ b.onclick = function(){ P.rf = P.rf === b.dataset.rf ? '' : b.dataset.rf; renderPerhatian(); }; });
  $$('.rrow').forEach(function(b){ b.onclick = function(){ go('item', b.dataset.k); }; });
}
function perhRow(it){
  var th = thumbUrl(coverOf(it), 120), m = it.masalah, n = fotosOf(it).length;
  var okLbl = it.kondisi === 'Hilang' ? 'Sudah ketemu' : it.kondisi === 'Servis' ? 'Selesai servis' : 'Sudah baik';
  return '<div class="pit" data-k="' + esc(it.kode) + '">' +
    '<div class="thumb' + (th ? ' img' : '') + '" data-open' + (th ? ' style="background-image:url(\'' + th + '\')"' : '') + '>' + (th ? '' : gShort(it.grup)) + '</div>' +
    '<div class="col"><div class="body" data-open><div class="row" style="gap:8px;align-items:flex-start"><div class="nm grow">' + esc(it.nama || '(tanpa nama)') + '</div><span class="' + kcls(it.kondisi) + '">' + esc(it.kondisi) + '</span></div>' +
      '<div class="meta"><span class="code">' + esc(it.kode) + '</span> ' + esc(it.lokasi || 'tanpa lokasi') + (n ? ' · ' + n + ' foto' : '') + '</div>' +
      '<div class="harga">' + (hargaBrg(it) ? (Number(it.qty) > 1 ? esc(rp(it.harga)) + ' × ' + esc(it.qty) + ' = <b>' + esc(rp(hargaBrg(it))) + '</b>' : 'Harga <b>' + esc(rp(hargaBrg(it))) + '</b>') : '<span class="muted">Harga belum diisi</span>') + '</div>' +
      (jenisRusak(it).length ? '<div class="jtags">' + jenisRusak(it).map(function(j){ return '<span class="jtag ' + (it.kondisi === 'Rusak berat' ? 'b' : 'r') + '">' + esc(j) + '</span>'; }).join('') + '</div>' : '') +
      (m ? '<div class="why">' + (ketTanpaJenis(m.ket) ? esc(ketTanpaJenis(m.ket)) : '<span class="muted">Tanpa keterangan</span>') + '<small>' + (m.jenis === 'Lapor' ? 'Dilaporkan' : m.jenis === 'Cek' ? 'Dicek' : 'Diubah') + ' oleh ' + esc(m.petugas || '-') + ' · ' + esc(tglW(m.waktu)) + ' (' + esc(lamaHari(m.waktu)) + ')</small></div>' : '') +
    '</div><div class="acts"><button class="btn sm pri" data-pok>' + okLbl + '</button><button class="btn sm" data-pup>Update kondisi</button></div></div></div>';
}

/* ---------- halaman per divisi: daftar + galeri foto ---------- */
function openGrup(g){ go('grup', GRUP.indexOf(g) >= 0 ? g : GRUP[0]); }
function grupFiltered(){
  var G = S.gal, words = G.q.toLowerCase().trim().split(/\s+/).filter(String);
  return S.items.filter(function(it){
    if (it.grup !== G.grup) return false;
    if (G.kat && String(it.kategori).toLowerCase() !== G.kat.toLowerCase()) return false;
    if (G.foto && !fotosOf(it).length) return false;
    if (words.length) { var hay = (it.kode + ' ' + it.nama + ' ' + it.kategori + ' ' + it.lokasi).toLowerCase(); for (var i = 0; i < words.length; i++) if (hay.indexOf(words[i]) < 0) return false; }
    return true;
  });
}
function renderGrup(){
  var g = GRUP.indexOf(S.kode) >= 0 ? S.kode : GRUP[0], G = S.gal;
  if (G.grup !== g) G = S.gal = { grup: g, q: '', kat: '', foto: false, mode: G.mode || 'grid', limit: 48 };
  var pool = S.items.filter(function(i){ return i.grup === g; });
  var kats = uniq(pool.map(function(i){ return i.kategori; }));
  var nFotoBrg = 0, nFoto = 0; pool.forEach(function(i){ var n = fotosOf(i).length; if (n) { nFotoBrg++; nFoto += n; } });
  var mb = function(m, l){ return '<button data-gm="' + m + '" aria-pressed="' + (G.mode === m) + '">' + l + '</button>'; };
  $('#view').innerHTML = ph(g, pool.length + ' barang · ' + rpShort(pool.reduce(function(s, i){ return s + (i.total || 0); }, 0))) +
    '<div class="card"><div class="search">' + ICON_SEARCH + '<input type="search" id="gq" placeholder="Cari di ' + g + '…" value="' + esc(G.q) + '" aria-label="Cari barang ' + g + '"></div>' +
      '<div class="filters"><select id="gKat" aria-label="Kategori">' + opts(kats, G.kat, 'Semua kategori') + '</select></div>' +
      '<div class="row wrap" style="margin-top:12px;gap:10px"><label class="row small grow" style="gap:8px;cursor:pointer"><input type="checkbox" class="chk" id="gFoto"' + (G.foto ? ' checked' : '') + '>Hanya yang ada foto</label>' +
        '<div class="seg">' + mb('grid', 'Galeri') + mb('list', 'Daftar') + '</div></div>' +
      '<p class="small muted" style="margin:10px 0 0">' + ICON_CAM.replace('<svg ', '<svg style="width:14px;height:14px;vertical-align:-2px;margin-right:4px" ') + nFotoBrg + ' dari ' + pool.length + ' barang punya foto · ' + nFoto + ' foto</p></div>' +
    '<div class="card" id="gBox"></div>' +
    (isAdmin() ? '<button class="btn pri fab" id="gAdd"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.6" stroke-linecap="round"><path d="M12 5v14M5 12h14"/></svg>Tambah ' + g + '</button>' : '');
  stagger($('#view'), ':scope > .card', 70);
  drawGrup(true);
  var t; $('#gq').oninput = function(e){ clearTimeout(t); t = setTimeout(function(){ G.q = e.target.value; G.limit = 48; drawGrup(true); }, 200); };
  $('#gKat').onchange = function(e){ G.kat = e.target.value; G.limit = 48; drawGrup(true); };
  $('#gFoto').onchange = function(e){ G.foto = e.target.checked; G.limit = 48; drawGrup(true); };
  $$('[data-gm]').forEach(function(b){ b.onclick = function(){ G.mode = b.dataset.gm; $$('[data-gm]').forEach(function(x){ x.setAttribute('aria-pressed', String(x === b)); }); drawGrup(true); }; });
  if ($('#gAdd')) $('#gAdd').onclick = function(){ openForm('add', { grup: g }); };
}
function gcard(it){
  var th = thumbUrl(coverOf(it), 400), n = fotosOf(it).length;
  return '<div class="gcard" data-k="' + esc(it.kode) + '"><div class="ph0">' + (th ? '<img loading="lazy" alt="" src="' + th + '">' : '<span class="none">' + esc(it.kode) + '</span>') +
    (n ? '<span class="cnt">' + ICON_CAM + n + '</span>' : '') + '</div>' +
    '<div class="tx"><div class="nm">' + esc(it.nama || '(tanpa nama)') + '</div><div class="mt"><span class="code">' + esc(it.kode) + '</span><span class="' + kcls(it.kondisi) + '">' + esc(it.kondisi) + '</span></div></div></div>';
}
function drawGrup(anim){
  var G = S.gal, res = grupFiltered(), box = $('#gBox'); if (!box) return;
  var shown = res.slice(0, G.limit), more = res.length > G.limit ? '<div style="text-align:center;padding-top:12px"><button class="btn" id="gMore">Tampilkan lagi (' + (res.length - G.limit) + ')</button></div>' : '';
  if (!res.length) { box.className = 'card'; box.innerHTML = '<p class="muted" style="text-align:center;margin:18px 0">Tidak ada barang yang cocok.</p>'; }
  else if (G.mode === 'list') { box.className = 'card list'; box.innerHTML = shown.map(function(it){ return itemRow(it, false); }).join('') + more; if (anim) stagger(box, ':scope > .it', 25, 14); }
  else { box.className = 'card'; box.innerHTML = '<div class="gal">' + shown.map(gcard).join('') + '</div>' + more; if (anim) stagger($('.gal', box), ':scope > .gcard', 30, 12); }
  box.onclick = function(e){
    if (e.target.id === 'gMore') { G.limit += 48; drawGrup(); return; }
    var c = e.target.closest('[data-k]'); if (c) go('item', c.dataset.k);
  };
}

/* ---------- tugas petugas (pengganti Google Form harian & pekanan) ---------- */
var ICON_CHECK = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="3" stroke-linecap="round" stroke-linejoin="round"><path d="M5 12l5 5 9-10"/></svg>';
var TUGAS_LS = 'inv_tugas1';
function setTugasData(d){ var T = S.tugas; T.data = d; if (!T.ket) T.ket = (d.ketList[0] || 'Sudah Dikerjakan'); }
function saveTugasCache(){ try { if (S.tugas.data) localStorage.setItem(lsKey('inv_tugas1'), JSON.stringify(S.tugas.data)); } catch(e){} }
/** quiet = muat di latar (tanpa layar loading / pesan error). */
function loadTugas(force, quiet){
  var T = S.tugas;
  if (T.data && !force) return Promise.resolve();
  if (!T.loading) T.loading = api('getTugas').then(function(d){ T.loading = null; setTugasData(d); saveTugasCache(); }, function(e){ T.loading = null; throw e; });
  return quiet ? T.loading : run(T.loading);
}
/** Dipanggil setelah login: data tugas terakhir dari HP langsung tampil, lalu disegarkan dari server di latar. */
function prefetchTugas(){
  var T = S.tugas;
  if (!T.data) { try { var c = JSON.parse(localStorage.getItem(lsKey('inv_tugas1')) || 'null'); if (c && c.areas) setTugasData(c); } catch(e){} }
  setTimeout(function(){
    loadTugas(true, true).then(function(){
      var a = document.activeElement;
      if (S.view === 'tugas' && !(a && /INPUT|TEXTAREA|SELECT/.test(a.tagName)) && !document.querySelector('.sheet-bg')) renderTugasKeep();
    }).catch(function(){});
  }, 400);
}
function tugasArea(){ var T = S.tugas; return T.data.areas.filter(function(a){ return a.area === T.area; })[0] || T.data.areas[0] || null; }
function tambahArea(){
  var bg = modal('Tambah area tugas', field('Nama area', '<input type="text" name="nama" required placeholder="mis. AULA, GUDANG, STUDIO" autocapitalize="characters">') +
    '<p class="small muted" style="margin-top:-4px">Jadi tab baru di spreadsheet ' + esc(S.siteNama) + ' dengan kolom yang sama seperti area lain.</p>',
    function(f){
      return run(api('addArea', { nama: val(f, 'nama') })).then(function(r){
        toast('Area ' + r.area + ' ditambahkan'); S.tugas.area = r.area; S.tugas.pilih = {}; S.tugas.lain = [];
        return loadTugas(true).then(function(){ if (S.view === 'tugas') renderTugas(); });
      });
    }, 'Tambah');
  return bg;
}
function myName(){ return String((S.auth && S.auth.nama) || '').trim(); }
function canDelTugas(e, isPek){
  if (isAdmin()) return true;
  if (isPek) return false;
  var mine = String(e.nama || '').split(',').some(function(n){ return n.trim().toLowerCase() === myName().toLowerCase(); });
  return mine && (Date.now() - e.ms) < 24 * 3600 * 1000;
}
function fmtTglPanjang(iso){
  if (!iso) return '-'; var p = iso.split('-').map(Number), d = new Date(p[0], p[1] - 1, p[2]);
  return d.toLocaleDateString('id-ID', { weekday: 'long', day: 'numeric', month: 'long', year: 'numeric' });
}
function renderTugas(){
  var T = S.tugas;
  if (!T.tanggal) T.tanggal = today();
  clearTimeout(T._st); T._st = setTimeout(saveTugasCache, 1200);
  if (!T.data) {
    $('#view').innerHTML = ph('Tugas Petugas', 'Memuat data tugas…') + '<div class="card muted">Memuat…</div>';
    loadTugas().then(function(){ if (S.view === 'tugas') renderTugas(); }).catch(function(e){ $('#view .card').textContent = 'Gagal memuat: ' + e.message; });
    return;
  }
  if (T.nama === null) T.nama = myName() ? [myName()] : [];
  var harian = T.mode !== 'pekanan';
  var head = ph('Tugas Petugas', harian ? 'Catat pekerjaan harian per area' : 'Catat pekerjaan pekanan') +
    '<div class="seg" style="margin-bottom:12px"><button data-tm="harian" aria-pressed="' + harian + '">Harian</button><button data-tm="pekanan" aria-pressed="' + !harian + '">Pekanan</button></div>';
  $('#view').innerHTML = head + (harian ? tugasHarianHtml() : tugasPekananHtml());
  stagger($('#view'), ':scope > *', 60);
  $$('[data-tm]').forEach(function(b){ b.onclick = function(){ T.mode = b.dataset.tm; renderTugas(); }; });
  if ($('#addArea')) $('#addArea').onclick = tambahArea;
  if (harian) { if (tugasArea()) bindTugasHarian(); } else bindTugasPekanan();
}
function tugasHarianHtml(){
  var T = S.tugas, A = tugasArea(), d = T.data;
  if (!A) return '<div class="card" style="text-align:center"><h2>Belum ada area tugas</h2><p class="muted small">Area tugas (mis. SERVER, AULA, STUDIO) di ' + esc(S.siteNama || 'tempat ini') + ' belum dibuat.</p>' +
    (isAdmin() ? '<button class="btn pri" id="addArea">+ Tambah area tugas</button>' : '<p class="small muted">Minta admin menambahkan area lewat menu ini.</p>') + '</div>';
  var sudah = {}; A.entries.forEach(function(e){ if (e.tanggal === T.tanggal) sudah[e.tugas] = (sudah[e.tugas] || 0) + 1; });
  var tasks = A.tasks.concat(T.lain.filter(function(x){ return A.tasks.indexOf(x) < 0; }));
  var names = d.names.slice(); if (myName() && names.map(function(n){ return n.toLowerCase(); }).indexOf(myName().toLowerCase()) < 0) names.unshift(myName());
  T.nama.forEach(function(n){ if (names.indexOf(n) < 0) names.push(n); });
  var nPilih = tasks.filter(function(t){ return T.pilih[t]; }).length;
  var bulanIni = A.entries.filter(function(e){ return e.tanggal.slice(0, 7) === today().slice(0, 7); }).length;
  // riwayat dikelompokkan per tanggal
  var groups = [], gi = {};
  A.entries.slice(0, 60).forEach(function(e){ if (gi[e.tanggal] == null) { gi[e.tanggal] = groups.length; groups.push({ t: e.tanggal, list: [] }); } groups[gi[e.tanggal]].list.push(e); });
  return '<div class="chips" role="group" aria-label="Area">' + d.areas.map(function(a){
      var n = a.entries.filter(function(e){ return e.tanggal === T.tanggal; }).length;
      return '<button class="chip" data-area="' + esc(a.area) + '" aria-pressed="' + (a.area === A.area) + '">' + esc(a.area) + (n ? ' <small>' + n + '</small>' : '') + '</button>';
    }).join('') + (isAdmin() ? '<button class="chip" id="addArea" aria-label="Tambah area tugas">+ Area</button>' : '') + '</div>' +
    '<div class="card"><h2>Catat tugas · ' + esc(A.area) + '</h2>' +
      field('Tanggal', '<input type="date" id="tTgl" value="' + esc(T.tanggal) + '" max="' + today() + '">') +
      '<div class="small muted" style="margin:-6px 0 10px">' + esc(fmtTglPanjang(T.tanggal)) + '</div>' +
      '<label class="f" style="margin-bottom:6px"><span>Tugas yang dikerjakan</span></label>' +
      (tasks.length ? tasks.map(function(t, i){
        return '<label class="task' + (T.pilih[t] ? ' on' : '') + '"><input type="checkbox" data-task="' + i + '"' + (T.pilih[t] ? ' checked' : '') + '><span class="grow">' + esc(t) +
          (sudah[t] ? '<br><span class="done">✓ sudah dicatat ' + (sudah[t] > 1 ? sudah[t] + '× ' : '') + 'di tanggal ini</span>' : '') + '</span></label>';
      }).join('') : '<p class="small muted">Belum ada tugas untuk area ini. Ketik tugas di bawah.</p>') +
      '<div class="row" style="margin:4px 0 14px"><input type="text" id="tLain" placeholder="Tugas lain (ketik lalu tekan Tambah)"><button class="btn" id="tLainBtn">Tambah</button></div>' +
      '<label class="f" style="margin-bottom:6px"><span>Nama petugas</span></label>' +
      '<div class="chips" style="flex-wrap:wrap" id="tNama">' + names.map(function(n){ return '<button class="chip" data-nama="' + esc(n) + '" aria-pressed="' + (T.nama.indexOf(n) >= 0) + '">' + esc(n) + '</button>'; }).join('') + '</div>' +
      field('Keterangan pekerjaan', '<input type="text" id="tKet" list="dlKet" value="' + esc(T.ket) + '">' + dl('dlKet', d.ketList.concat(d.ketList.indexOf('Belum Dikerjakan') < 0 ? ['Belum Dikerjakan'] : []))) +
      '<button class="btn pri block" id="tSimpan"' + (nPilih && T.nama.length ? '' : ' disabled') + '>' + (nPilih ? 'Simpan ' + nPilih + ' tugas' : 'Pilih tugas dulu') + '</button>' +
      (T.nama.length ? '' : '<p class="small" style="color:var(--bad);margin:8px 0 0">Pilih minimal satu nama petugas.</p>') +
    '</div>' +
    '<div class="card"><div class="row wrap" style="margin-bottom:8px"><h2 class="grow" style="margin:0">Riwayat ' + esc(A.area) + '</h2><span class="small muted">' + A.total + ' entri · ' + bulanIni + ' bulan ini</span></div>' +
      (groups.length ? groups.map(function(g){
        return '<div class="dayhead">' + esc(fmtTglPanjang(g.t)) + '</div>' + g.list.map(function(e){
          return '<div class="trow"><span class="tick">' + ICON_CHECK + '</span><div class="grow"><div>' + esc(e.tugas) + '</div><div class="small muted">' + esc(e.nama) + ' · ' + esc(e.ket) + '</div></div>' +
            (canDelTugas(e) ? '<button class="icon-btn" data-deltugas="' + esc(e.waktu) + '" aria-label="Hapus entri ' + esc(e.tugas) + '">' + ICON_TRASH + '</button>' : '') + '</div>';
        }).join('');
      }).join('') + (A.total > 60 ? '<p class="small muted">Menampilkan 60 entri terbaru. Semua data ada di tab ' + esc(A.area) + ' di spreadsheet.</p>' : '')
      : '<p class="muted">Belum ada tugas tercatat di area ini.</p>') +
    '</div>';
}
function bindTugasHarian(){
  var T = S.tugas, A = tugasArea();
  var tasks = A.tasks.concat(T.lain.filter(function(x){ return A.tasks.indexOf(x) < 0; }));
  $$('[data-area]').forEach(function(b){ b.onclick = function(){ T.area = b.dataset.area; T.pilih = {}; T.lain = []; renderTugas(); }; });
  $('#tTgl').onchange = function(e){ T.tanggal = e.target.value || today(); renderTugas(); };
  $$('[data-task]').forEach(function(c){ c.onchange = function(){ var t = tasks[Number(c.dataset.task)]; T.pilih[t] = c.checked; renderTugasKeep(); }; });
  var addLain = function(){ var v = $('#tLain').value.trim(); if (!v) return; if (tasks.indexOf(v) < 0) T.lain.push(v); T.pilih[v] = true; renderTugasKeep(); };
  $('#tLainBtn').onclick = addLain; $('#tLain').onkeydown = function(e){ if (e.key === 'Enter') { e.preventDefault(); addLain(); } };
  $$('[data-nama]').forEach(function(b){ b.onclick = function(){ var n = b.dataset.nama, i = T.nama.indexOf(n); if (i >= 0) T.nama.splice(i, 1); else T.nama.push(n); renderTugasKeep(); }; });
  $('#tKet').onchange = function(e){ T.ket = e.target.value.trim(); };
  $('#tSimpan').onclick = function(){
    var pilih = tasks.filter(function(t){ return T.pilih[t]; }); if (!pilih.length) return;
    var btn = this; btn.disabled = true;
    run(api('addTugasHarian', { area: A.area, tanggal: T.tanggal, tugas: pilih, nama: T.nama.join(', '), keterangan: $('#tKet').value.trim() || T.ket }))
      .then(function(res){
        res.entries.forEach(function(e){ A.entries.unshift(e); A.total++; if (A.tasks.indexOf(e.tugas) < 0) A.tasks.push(e.tugas); });
        A.entries.sort(function(x, y){ return y.ms - x.ms; });
        T.pilih = {}; T.lain = [];
        toast(res.entries.length + ' tugas ' + A.area + ' tercatat'); renderTugas();
      }).catch(function(){ btn.disabled = false; });
  };
  $('#view').onclick = function(e){
    var b = e.target.closest('[data-deltugas]'); if (!b) return;
    var en = A.entries.filter(function(x){ return x.waktu === b.dataset.deltugas; })[0]; if (!en) return;
    modal('Hapus entri tugas', '<div class="warnbox"><b>' + esc(en.tugas) + '</b><br>' + esc(fmtTglPanjang(en.tanggal)) + ' · ' + esc(en.nama) + '<br>Baris ini dihapus dari tab ' + esc(A.area) + ' di spreadsheet.</div>',
      function(){
        return run(api('deleteTugas', { area: A.area, waktu: en.waktu })).then(function(){
          A.entries = A.entries.filter(function(x){ return x !== en; }); A.total--;
          var row = b.closest('.trow'); if (row) row.classList.add('out');
          toast('Entri dihapus'); setTimeout(renderTugas, RM ? 0 : 340);
        });
      }, 'Hapus', 'bad');
  };
}
/** Render ulang tanpa animasi masuk & pertahankan posisi scroll (untuk centang/pilih nama). */
function renderTugasKeep(){ var y = window.scrollY; var rm = RM; RM = true; renderTugas(); RM = rm; window.scrollTo(0, y); }
function tugasPekananHtml(){
  var P = S.tugas.data.pekanan, d = S.tugas.data;
  if (!P.ada) return '<div class="card">Tab "Input Pekanan" belum ada di spreadsheet.</div>';
  var h = P.headers, now = new Date();
  var jaw = d.ketList.concat(d.ketList.indexOf('Belum Dikerjakan') < 0 ? ['Belum Dikerjakan'] : []);
  return '<div class="card"><h2>Catat tugas pekanan</h2>' +
      field(h[1] || 'Bulan', '<select id="pBulan">' + d.bulanList.map(function(b, i){ return '<option' + (i === now.getMonth() ? ' selected' : '') + '>' + esc(b) + '</option>'; }).join('') + '</select>') +
      field(String(h[2] || 'Rentang Pekan').split('\n')[0], '<input type="text" id="pRentang" placeholder="' + esc(String(h[2] || '').split('\n')[1] || 'Pekan 1, Tanggal 01-07') + '">') +
      h.slice(3).map(function(q, i){ return field(q, '<select data-jaw="' + i + '">' + jaw.map(function(j){ return '<option>' + esc(j) + '</option>'; }).join('') + '</select>'); }).join('') +
      '<button class="btn pri block" id="pSimpan">Simpan laporan pekanan</button></div>' +
    '<div class="card"><h2>Riwayat pekanan</h2>' + (P.entries.length ? P.entries.map(function(e){
      return '<div class="trow"><span class="tick">' + ICON_CHECK + '</span><div class="grow"><div><b>' + esc(e.nilai[1]) + '</b> · ' + esc(e.nilai[2]) + '</div>' +
        h.slice(3).map(function(q, i){ return '<div class="small muted">' + esc(q) + ': <b style="color:var(--ink)">' + esc(e.nilai[i + 3] || '-') + '</b></div>'; }).join('') +
        '<div class="small muted">' + esc(fmtWaktu(e.waktu)) + '</div></div>' +
        (canDelTugas(e, true) ? '<button class="icon-btn" data-delpek="' + esc(e.waktu) + '" aria-label="Hapus laporan pekanan">' + ICON_TRASH + '</button>' : '') + '</div>';
    }).join('') : '<p class="muted">Belum ada laporan pekanan.</p>') + '</div>';
}
function bindTugasPekanan(){
  var P = S.tugas.data.pekanan; if (!P.ada) return;
  $('#pSimpan').onclick = function(){
    var rentang = $('#pRentang').value.trim(); if (!rentang) { toast('Isi rentang pekan dulu', true); return; }
    var btn = this; btn.disabled = true;
    run(api('addTugasPekanan', { bulan: $('#pBulan').value, rentang: rentang, jawaban: $$('[data-jaw]').map(function(s){ return s.value; }) }))
      .then(function(res){ P.entries.unshift(res.entry); toast('Laporan pekanan tersimpan'); renderTugas(); })
      .catch(function(){ btn.disabled = false; });
  };
  $('#view').onclick = function(e){
    var b = e.target.closest('[data-delpek]'); if (!b) return;
    var en = P.entries.filter(function(x){ return x.waktu === b.dataset.delpek; })[0]; if (!en) return;
    modal('Hapus laporan pekanan', '<div class="warnbox"><b>' + esc(en.nilai[1]) + ' · ' + esc(en.nilai[2]) + '</b><br>Baris ini dihapus dari tab Input Pekanan di spreadsheet.</div>',
      function(){ return run(api('deleteTugas', { area: 'PEKANAN', waktu: en.waktu })).then(function(){ P.entries = P.entries.filter(function(x){ return x !== en; }); toast('Laporan dihapus'); renderTugas(); }); }, 'Hapus', 'bad');
  };
}

/* ---------- dashboard ---------- */
function bars(rows, fmt, key, grup){
  var max = Math.max.apply(null, rows.map(function(r){ return r[1]; }).concat([1]));
  return '<div class="bars">' + rows.map(function(r){
    var klik = key && (r[0] !== '(kosong)' || key === 'lokasi');
    return '<div class="b"' + (klik ? ' data-bf="' + key + '" data-bv="' + esc(r[0]) + '"' + (grup ? ' data-bg="' + grup + '"' : '') + ' role="button" tabindex="0"' : '') + '><span style="overflow:hidden;text-overflow:ellipsis;white-space:nowrap" title="' + esc(r[0]) + '">' + esc(r[0]) + '</span><div class="track"><div class="fill" data-w="' + (r[1]/max*100).toFixed(1) + '"' + (r[2] ? ' style="background:' + r[2] + '"' : '') + '></div></div><span class="n">' + esc(fmt ? fmt(r[1]) : r[1]) + '</span></div>';
  }).join('') + '</div>';
}
function group(items, keyFn, valFn){ var o = {}, lbl = {}; items.forEach(function(i){ var k0 = String(keyFn(i) || '(kosong)').trim(), k = k0.toLowerCase(); lbl[k] = lbl[k] || k0; o[k] = (o[k] || 0) + (valFn ? valFn(i) : 1); }); return Object.keys(o).map(function(k){ return [lbl[k], o[k]]; }).sort(function(a,b){ return b[1] - a[1]; }); }
function renderDash(){
  var I = S.items, sum = function(a, f){ return a.reduce(function(s,i){ return s + (f(i)||0); }, 0); };
  var tot = function(i){ return i.total; };
  var wak = I.filter(function(i){ return /^wakaf$/i.test(i.status); }), tw = I.filter(function(i){ return /tidak/i.test(i.status); });
  var byG = GRUP.map(function(g){ return I.filter(function(i){ return i.grup === g; }); });
  var perhatian = I.filter(function(i){ return ['Rusak ringan','Rusak berat','Servis','Hilang'].indexOf(i.kondisi) >= 0; });
  var rusakAll = perhatian.filter(function(i){ return KERUSAKAN[i.kondisi]; }).length, rusakB = perhatian.filter(function(i){ return i.kondisi === 'Rusak berat'; }).length;
  var since = firstOfMonth(), cekBulan = I.filter(function(i){ return i.lastCek && i.lastCek.slice(0,10) >= since; }).length;
  var colK = { 'Baik':'var(--ok)', 'Rusak ringan':'var(--warn)', 'Rusak berat':'var(--bad)', 'Hilang':'var(--bad)', 'Servis':'var(--info)', 'Belum dicek':'#B5AC9E' };
  var noPrice = I.filter(function(i){ return !i.total; }).length;
  var totAll = sum(I, tot), totW = sum(wak, tot), totT = sum(tw, tot);
  $('#view').innerHTML = ph('Dasbor Aset', 'Ringkasan nilai &amp; kondisi barang') +
    '<div class="dhero"><img class="wm" src="' + ASSET.emblemW + '" alt=""><div class="hi">Amanah terjaga, kerja <em>lebih ringan</em> bersama</div><div class="eyebrow">Total nilai aset</div>' +
      '<div class="big" id="dTot">Rp 0</div><div class="small" style="color:var(--onnavy-dim)">' + I.length.toLocaleString('id-ID') + ' barang · ' + sum(I, function(i){ return i.qty; }).toLocaleString('id-ID') + ' unit</div>' +
      '<div class="split"><i id="sW" style="background:#FFFFFF"></i><i id="sT" style="background:#C9A45C"></i></div>' +
      '<div class="lg2">' + [['Wakaf', '#fff', wak, totW], ['Tidak wakaf', '#C9A45C', tw, totT]].map(function(x){
        return '<div class="lgi"><i class="dot" style="background:' + x[1] + '"></i><div><span>' + x[0] + '</span><b>' + rpKpi(x[3]) + '</b>' +
          '<small>' + x[2].length.toLocaleString('id-ID') + ' barang · ' + sum(x[2], function(i){ return i.qty; }).toLocaleString('id-ID') + ' unit</small></div></div>';
      }).join('') + '</div></div>' +
    '<div class="kpis">' +
      GRUP.map(function(g, n){ return kpi(esc(g), 'kG' + n, byG[n].length + ' barang · lihat foto', '', 'grup:' + g); }).join('') +
      kpi('Kategori kerusakan', 'kK', 'berat ' + rusakB + ' · ringan ' + (rusakAll - rusakB) + ' · panduan', '', 'kategori') +
      kpi('Perlu perhatian', 'kP', 'rusak / servis / hilang', perhatian.length ? 'alert' : '', 'perhatian') + kpi('Dicek bulan ini', 'kC', 'dari ' + I.length + ' barang') +
    '</div>' +
    (perhatian.length ? '<div class="card"><div class="row" style="margin-bottom:6px"><h2 class="grow" style="margin:0">Perlu perhatian</h2><button class="btn sm" data-goto="perhatian">Lihat semua (' + perhatian.length + ')</button></div><div class="list">' + perhatian.slice(0, 5).map(function(it){ return itemRow(it, false); }).join('') + '</div></div>' : '') +
    '<div class="duo">' + GRUP.map(function(g, n){ return [g, byG[n]]; }).filter(function(x){ return x[1].length; }).map(function(x){
      return '<div class="card"><div class="row" style="margin-bottom:4px"><h2 class="grow" style="margin:0">Nilai per kategori · ' + x[0] + '</h2><button class="btn sm" data-goto="grup:' + x[0] + '">Lihat</button></div>' +
        '<p class="small muted" style="margin:0 0 6px">' + rpShort(sum(x[1], tot)) + ' · ' + x[1].length + ' barang</p>' +
        bars(group(x[1], function(i){ return i.kategori; }, tot).slice(0, 10), rpShort, 'kategori', x[0]) + '</div>';
    }).join('') + '</div>' +
    '<div class="card"><h2>Barang per lokasi</h2>' + bars(group(I, function(i){ return i.lokasi; }).slice(0, 12), null, 'lokasi') + '</div>' +
    (noPrice ? '<p class="small muted">' + noPrice + ' barang belum punya harga di sheet, jadi tidak ikut dihitung di nilai aset.</p>' : '');
  stagger($('#view'), ':scope > *', 70, 8);
  countUp($('#dTot'), totAll, rp, 1300);
  GRUP.forEach(function(g, n){ countUp($('#kG' + n), sum(byG[n], tot), rpKpi); });
  countUp($('#kK'), rusakAll, function(v){ return Math.round(v); }); countUp($('#kP'), perhatian.length, function(v){ return Math.round(v); }); countUp($('#kC'), cekBulan, function(v){ return Math.round(v); });
  setTimeout(function(){
    $('#sW').style.width = (totAll ? totW / totAll * 100 : 0) + '%'; $('#sT').style.width = (totAll ? totT / totAll * 100 : 0) + '%';
    $$('.fill[data-w]').forEach(function(f, i){ f.style.transitionDelay = (RM ? 0 : 200 + i * 30) + 'ms'; f.style.width = f.dataset.w + '%'; });
  }, 60);
  $('#view').onclick = function(e){
    var a = e.target.closest('[data-go]'); if (a) { e.preventDefault(); go('item', a.dataset.go); return; }
    var gt = e.target.closest('[data-goto]');
    if (gt) { var d = gt.dataset.goto; if (d.indexOf('grup:') === 0) openGrup(d.slice(5)); else go(d); return; }
    var bf = e.target.closest('[data-bf]');
    if (bf) { S.filter = { q: '', grup: '', kategori: '', kondisi: '', lokasi: '', status: '' }; S.filter[bf.dataset.bf] = bf.dataset.bv; S.filter.grup = bf.dataset.bg || ''; S.limit = 60; S.selectMode = false; go('list'); return; }
    var row = e.target.closest('.it'); if (row && S.view === 'dash') go('item', row.dataset.k);
  };
}
function kpi(l, id, s, cls, to){ return '<div class="kpi ' + (cls || '') + (to ? ' go" data-goto="' + to + '" role="button" tabindex="0"' : '"') + '><div class="l">' + esc(l) + '</div><div class="v" id="' + id + '">0</div><div class="s">' + esc(s) + '</div></div>'; }

/* ---------- labels: Niimbot (stiker panjang, gambar PNG) ---------- */
var NIIM = [
  ['40x12', 'Niimbot D11 / D110 — 40 × 12 mm'],
  ['30x12', 'Niimbot D11 / D110 — 30 × 12 mm'],
  ['22x12', 'Niimbot D11 / D110 — 22 × 12 mm'],
  ['40x14', 'Niimbot D11 / D110 — 40 × 14 mm'],
  ['30x14', 'Niimbot D11 / D110 — 30 × 14 mm'],
  ['50x15', 'Niimbot D11 / D110 — 50 × 15 mm'],
  ['30x15', 'Niimbot D11 / D110 — 30 × 15 mm'],
  ['50x20', 'Niimbot B21 / B1 — 50 × 20 mm'],
  ['50x30', 'Niimbot B21 / B1 — 50 × 30 mm'],
  ['custom', 'Ukuran lain…']
];
var fontsReady = null;
function ensureFonts(){
  if (!fontsReady) fontsReady = (document.fonts && document.fonts.load ? Promise.all([document.fonts.load('700 40px Oswald'), document.fonts.load('600 20px Poppins')]).catch(function(){}) : Promise.resolve());
  return fontsReady;
}
var brandImg = null;
function getBrand(){ if (brandImg) return Promise.resolve(brandImg); return new Promise(function(res){ var im = new Image(); im.onload = function(){ brandImg = im; res(im); }; im.onerror = function(){ res(null); }; im.src = ASSET.fullK; }); }
function labelSpec(){
  var L = S.label, w = Number(L.w) || 40, h = Number(L.h) || 12;
  return { w: Math.max(w, h), h: Math.min(w, h), dpmm: Number(L.dpi) || 8 };
}
/** Tentukan isi QR. 'auto': link kalau modulnya masih cukup besar dicetak, kalau tidak pakai kode saja. */
function qrPlan(kode, spec){
  var d = spec.dpmm, areaPx = Math.round(spec.h * d) - 2 * Math.round(0.8 * d);
  // ukuran 1 kotak QR = bilangan bulat titik printer (supaya tajam di printer thermal)
  function plan(txt, ec){ var q = qrMatrix(txt, ec), n = q.getModuleCount(), m = Math.max(1, Math.floor(areaPx / n)); return { q: q, n: n, txt: txt, px: m, mod: m / d }; }
  var link = plan(qrUrl(kode), 'L'), code = plan(kode, 'M'), mode = S.label.qr;
  var p = mode === 'link' ? link : mode === 'kode' ? code : (link.mod >= 0.37 ? link : code);
  p.isLink = p === link; return p;
}
function fitText(g, txt, font, maxW, sizePx, minPx){
  var s = sizePx; g.font = font.replace('{s}', s);
  while (s > minPx && g.measureText(txt).width > maxW) { s -= 1; g.font = font.replace('{s}', s); }
  return s;
}
function wrap2(g, txt, maxW, lines){
  var words = String(txt).split(/\s+/), out = [], cur = '';
  for (var i = 0; i < words.length; i++) {
    var t = cur ? cur + ' ' + words[i] : words[i];
    if (g.measureText(t).width <= maxW) cur = t;
    else { if (cur) out.push(cur); cur = words[i]; if (out.length === lines) break; }
  }
  if (out.length < lines && cur) out.push(cur);
  out = out.slice(0, lines);
  var used = out.join(' ').length;
  if (used < String(txt).length && out.length) { var last = out[out.length - 1]; while (last && g.measureText(last + '…').width > maxW) last = last.slice(0, -1); out[out.length - 1] = last + '…'; }
  return out;
}
/* ---------- barcode Code 128 (set B) ---------- */
var C128 = ['212222','222122','222221','121223','121322','131222','122213','122312','132212','221213','221312','231212','112232','122132','122231','113222',
  '123122','123221','223211','221132','221231','213212','223112','312131','311222','321122','321221','312212','322112','322211','212123','212321','232121',
  '111323','131123','131321','112313','132113','132311','211313','231113','231311','112133','112331','132131','113123','113321','133121','313121','211331',
  '231131','213113','213311','213131','311123','311321','331121','312113','312311','332111','314111','221411','431111','111224','111422','121124','121421',
  '141122','141221','112214','112412','122114','122411','142112','142211','241211','221114','413111','241112','134111','111242','121142','121241','114212',
  '124112','124211','411212','421112','421211','212141','214121','412121','111143','111341','131141','114113','114311','411113','411311','113141','114131',
  '311141','411131','211412','211214','211232','2331112'];
/** Lebar modul bergantian batang/spasi (dimulai batang) untuk teks ASCII 32..126. */
function code128(text){
  var vals = [104], sum = 104;
  String(text).split('').forEach(function(ch, i){ var v = ch.charCodeAt(0) - 32; if (v < 0 || v > 94) v = 0; vals.push(v); sum += v * (i + 1); });
  vals.push(sum % 103); vals.push(106);
  var w = []; vals.forEach(function(v){ C128[v].split('').forEach(function(x){ w.push(+x); }); });
  return w;
}
function barcodeSvg(text){
  var w = code128(text), q = 10, total = w.reduce(function(a, b){ return a + b; }, 0) + 2 * q, x = q, d = '';
  w.forEach(function(n, i){ if (i % 2 === 0) d += 'M' + x + ' 0h' + n + 'v40h-' + n + 'z'; x += n; });
  return '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ' + total + ' 40" preserveAspectRatio="none" shape-rendering="crispEdges"><rect width="' + total + '" height="40" fill="#fff"/><path d="' + d + '" fill="#000"/></svg>';
}
/** Label memanjang: barcode di atas, kode (+ nama kalau muat) di bawah. */
function drawBarcodeLabel(kode, W, H, d){
  var it = S.byKode[kode], c = document.createElement('canvas'); c.width = W; c.height = H;
  var g = c.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, W, H); g.fillStyle = '#000';
  var pad = Math.round(0.8 * d), w = code128(kode), mods = w.reduce(function(a, b){ return a + b; }, 0), quiet = 10;
  var m = Math.max(1, Math.floor((W - 2 * pad) / (mods + 2 * quiet)));       // lebar 1 modul = bilangan bulat titik printer
  var bw = m * mods, x = Math.round((W - bw) / 2);
  var fs = Math.max(Math.round(1.9 * d), Math.round(H * 0.22));              // tinggi tulisan kode
  var barH = H - 2 * pad - Math.round(fs * 1.1);
  w.forEach(function(n, i){ if (i % 2 === 0) g.fillRect(x, pad, n * m, barH); x += n * m; });
  g.textBaseline = 'alphabetic';
  var y = H - pad - Math.round(fs * 0.12);
  var kf = '700 ' + fs + 'px Oswald, "Arial Narrow", sans-serif'; g.font = kf;
  var kw = g.measureText(kode).width, nama = it ? it.nama : '';
  var nf = '600 ' + Math.round(fs * 0.72) + 'px Poppins, Arial, sans-serif';
  g.font = nf; var sisa = W - 2 * pad - kw - Math.round(1.5 * d), nm = nama;
  while (nm && g.measureText(nm + '…').width > sisa) nm = nm.slice(0, -1);
  if (nm !== nama && nm) nm += '…';
  var showNama = nm && sisa > 6 * d;
  var total = kw + (showNama ? Math.round(1.5 * d) + g.measureText(nm).width : 0), tx = Math.round((W - total) / 2);
  g.font = kf; g.fillText(kode, tx, y);
  if (showNama) { g.font = nf; g.fillText(nm, tx + kw + Math.round(1.5 * d), y); }
  return { canvas: c, m: m };
}
function drawNiimbot(kode){
  var it = S.byKode[kode], spec = labelSpec(), d = spec.dpmm;
  var W = Math.round(spec.w * d), H = Math.round(spec.h * d);
  return Promise.all([ensureFonts(), getBrand()]).then(function(r){
    if (S.label.kind === 'barcode') {
      var bc = drawBarcodeLabel(kode, W, H, d);
      bwOnly(bc.canvas);
      return { canvas: bc.canvas, kind: 'barcode', m: bc.m, dpmm: d, url: bc.canvas.toDataURL('image/png') };
    }
    var brand = r[1], c = document.createElement('canvas'); c.width = W; c.height = H;
    var g = c.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, W, H); g.fillStyle = '#000';
    var pad = Math.round(0.8 * d), plan = qrPlan(kode, spec);
    var area = H - 2 * pad, m = plan.px, qs = m * plan.n;
    var qx = pad + Math.round((area - qs) / 2), qy = Math.round((H - qs) / 2);
    for (var y = 0; y < plan.n; y++) for (var x = 0; x < plan.n; x++) if (plan.q.isDark(y, x)) g.fillRect(qx + x * m, qy + y * m, m, m);
    var tx = pad + area + Math.round(1.0 * d), tw = W - tx - pad;
    if (tw > 4 * d) {
      var showBrand = S.label.brand && brand && tw >= 14 * d && H >= 11 * d;
      var bh = showBrand ? Math.round(H * 0.17) : 0, bw = showBrand ? Math.min(tw, Math.round(bh * brand.width / brand.height)) : 0;
      if (showBrand) bh = Math.round(bw * brand.height / brand.width);
      var ks = fitText(g, kode, '700 {s}px Oswald, "Arial Narrow", sans-serif', tw, Math.round(H * 0.32), Math.round(H * 0.16));
      var ns = Math.max(Math.round(H * 0.15), Math.min(Math.round(H * 0.19), Math.round(ks * 0.62)));
      g.font = '600 ' + ns + 'px Poppins, Arial, sans-serif';
      var free = H - 2 * pad - bh - (showBrand ? Math.round(0.6 * d) : 0) - ks * 1.05;
      var nLines = Math.max(0, Math.min(2, Math.floor(free / (ns * 1.12))));
      var lines = nLines ? wrap2(g, it ? it.nama : '', tw, nLines) : [];
      var block = (showBrand ? bh + Math.round(0.6 * d) : 0) + ks * 1.05 + lines.length * ns * 1.12;
      var y0 = Math.round((H - block) / 2);
      if (showBrand) { g.drawImage(brand, tx, y0, bw, bh); y0 += bh + Math.round(0.6 * d); }
      g.textBaseline = 'top'; g.font = '700 ' + ks + 'px Oswald, "Arial Narrow", sans-serif'; g.fillText(kode, tx, y0); y0 += ks * 1.05;
      g.font = '600 ' + ns + 'px Poppins, Arial, sans-serif';
      lines.forEach(function(l){ g.fillText(l, tx, y0); y0 += ns * 1.12; });
    }
    bwOnly(c);
    return { canvas: c, kind: 'qr', plan: plan, url: c.toDataURL('image/png') };
  });
}
/** Jadikan hitam-putih murni (printer thermal). */
function bwOnly(c){
  var g = c.getContext('2d'), img = g.getImageData(0, 0, c.width, c.height), px = img.data;
  for (var i = 0; i < px.length; i += 4) { var v = (px[i] * 0.3 + px[i+1] * 0.59 + px[i+2] * 0.11) < 150 ? 0 : 255; px[i] = px[i+1] = px[i+2] = v; px[i+3] = 255; }
  g.putImageData(img, 0, 0);
}
/** Keterangan mutu kode di label: [warna, teks]. */
function codeQuality(r){
  if (r.kind !== 'barcode') { var q = qrQuality(r.plan); return [q[0], q[1] + ' · isi QR: ' + (r.plan.isLink ? 'link app' : 'kode saja')]; }
  var mm = r.m / r.dpmm;
  if (r.m >= 3 || mm >= 0.33) return ['var(--ok)', 'Barcode mudah terbaca · garis ' + mm.toFixed(2) + ' mm'];
  if (r.m >= 2) return ['var(--warn)', 'Barcode cukup rapat, umumnya terbaca dari jarak dekat'];
  return ['var(--bad)', 'Stiker terlalu pendek untuk barcode, pakai yang lebih panjang (≥ 40 mm)'];
}
function qrQuality(plan){
  var mm = plan.mod;
  if (mm >= 0.45) return ['var(--ok)', 'QR mudah terbaca'];
  if (mm >= 0.37) return ['var(--warn)', 'QR cukup rapat, umumnya masih terbaca'];
  return ['var(--bad)', 'QR terlalu rapat untuk ukuran ini, pilih "Kode saja" atau stiker lebih lebar'];
}
function fileName(kode){ var s = labelSpec(); return kode + '_' + s.w + 'x' + s.h + 'mm.png'; }
function saveBlob(blob, name){
  if (S.wrapper) {
    var fr = new FileReader();
    fr.onload = function(){ toTop({ type: 'mm-download', name: name, dataUrl: fr.result }); };
    fr.readAsDataURL(blob); return;
  }
  var a = document.createElement('a'), u = URL.createObjectURL(blob);
  a.href = u; a.download = name; document.body.appendChild(a); a.click(); a.remove();
  setTimeout(function(){ URL.revokeObjectURL(u); }, 4000);
}
function canvasBlob(c){ return new Promise(function(res){ c.toBlob(res, 'image/png'); }); }
function shareFiles(files){
  if (!navigator.canShare || !navigator.canShare({ files: files })) return Promise.reject(new Error('no-share'));
  return navigator.share({ files: files, title: 'Label inventaris' });
}
function saveOne(kode){
  return drawNiimbot(kode).then(function(r){ return canvasBlob(r.canvas); }).then(function(b){ saveBlob(b, fileName(kode)); toast('Gambar label ' + kode + ' disimpan'); });
}
function shareOne(kode){
  return drawNiimbot(kode).then(function(r){ return canvasBlob(r.canvas); }).then(function(b){
    return shareFiles([new File([b], fileName(kode), { type: 'image/png' })]);
  }).catch(function(e){ if (e && e.name === 'AbortError') return; toast('Tidak bisa membuka menu bagikan di sini. Pakai tombol Simpan, atau tekan lama gambar.', true); });
}
function saveZip(kodes){
  if (!kodes.length) return;
  loading(true);
  return loadScript('https://cdnjs.cloudflare.com/ajax/libs/jszip/3.10.1/jszip.min.js', 'JSZip').then(function(){
    var zip = new JSZip(), chain = Promise.resolve();
    kodes.forEach(function(k){ chain = chain.then(function(){ return drawNiimbot(k).then(function(r){ return canvasBlob(r.canvas); }).then(function(b){ zip.file(fileName(k), b); }); }); });
    return chain.then(function(){ return zip.generateAsync({ type: 'blob' }); });
  }).then(function(z){ loading(false); var s = labelSpec(); saveBlob(z, 'label-niimbot-' + s.w + 'x' + s.h + 'mm-' + kodes.length + '.zip'); toast(kodes.length + ' gambar label disimpan (ZIP)'); })
    .catch(function(e){ loading(false); toast(e.message, true); });
}
function openNiimbotOne(kode){
  var s = labelSpec();
  var bg = modal('Label Niimbot ' + kode,
    '<p class="small muted" style="margin-top:0">Ukuran ' + s.w + ' × ' + s.h + ' mm. Ganti ukuran di menu Label.</p>' +
    '<div class="lab" style="animation:none"><div class="paper" id="nimPrev" style="aspect-ratio:' + s.w + '/' + s.h + '"></div><div class="qbar" id="nimQ"></div></div>' +
    '<div class="row wrap" style="margin-top:12px"><button class="btn pri grow" id="nimSave">Simpan gambar</button><button class="btn grow hidden" id="nimShare">Bagikan ke app Niimbot</button></div>' +
    '<p class="small muted">Kalau tombol Simpan tidak jalan, tekan lama gambarnya lalu pilih <i>Simpan/Download gambar</i>. Setelah itu buka app Niimbot → buat label baru → tambah <i>Gambar</i> → pilih file ini → cetak.</p>');
  drawNiimbot(kode).then(function(r){
    $('#nimPrev', bg).innerHTML = '<img alt="Label ' + esc(kode) + '" src="' + r.url + '">';
    var q = codeQuality(r); $('#nimQ', bg).innerHTML = '<i style="background:' + q[0] + '"></i>' + esc(q[1]);
  });
  $('#nimSave', bg).onclick = function(){ saveOne(kode); };
  if (navigator.canShare) { $('#nimShare', bg).classList.remove('hidden'); $('#nimShare', bg).onclick = function(){ shareOne(kode); }; }
}

/* ---------- labels: kertas A4 ---------- */
var LAYOUTS = {
  '3x8':  { name:'3 × 8 — 24 label (70 × 37 mm)', cols:3, rows:8, w:70, h:37, top:0.5, left:0, gx:0, gy:0, fs:3.2 },
  '4x10': { name:'4 × 10 — 40 label (52,5 × 29,7 mm)', cols:4, rows:10, w:52.5, h:29.7, top:0, left:0, gx:0, gy:0, fs:2.7 },
  '5x13': { name:'5 × 13 — 65 label (38,1 × 21,2 mm)', cols:5, rows:13, w:38.1, h:21.2, top:10.7, left:4.75, gx:2.5, gy:0, fs:2.1 },
  '2x7':  { name:'2 × 7 — 14 label (99,1 × 38,1 mm)', cols:2, rows:7, w:99.1, h:38.1, top:15.15, left:4.65, gx:2.5, gy:0, fs:3.8 }
};
function buildPages(kodes, o, guide){
  var L = LAYOUTS[o.layout] || LAYOUTS['3x8'], per = L.cols * L.rows;
  var seq = []; for (var i = 1; i < (Number(o.start)||1); i++) seq.push(null);
  kodes.forEach(function(k){ for (var c = 0; c < Math.max(1, Number(o.copies)||1); c++) seq.push(k); });
  var pages = [], qrCache = {};
  for (var p = 0; p < seq.length; p += per) {
    var html = '';
    seq.slice(p, p + per).forEach(function(k, idx){
      var r = Math.floor(idx / L.cols), c = idx % L.cols;
      var top = L.top + (Number(o.offTop)||0) + r * (L.h + L.gy), left = L.left + (Number(o.offLeft)||0) + c * (L.w + L.gx);
      var style = 'top:' + top + 'mm;left:' + left + 'mm;width:' + L.w + 'mm;height:' + L.h + 'mm;font-size:' + L.fs + 'mm';
      if (!k) { html += '<div class="lbl' + (guide ? ' guide' : '') + '" style="' + style + '"></div>'; return; }
      var it = S.byKode[k]; if (!it) return;
      if (o.kind !== 'qr') {
        qrCache[k] = qrCache[k] || barcodeSvg(k);
        html += '<div class="lbl bc' + (guide ? ' guide' : '') + '" style="' + style + '"><div class="b">' + qrCache[k] + '</div><div class="t"><b style="font-size:1.35em">' + esc(k) + '</b><span>' + esc(it.nama) + '</span><img src="' + ASSET.fullK + '" alt="MAF Poncokusumo"></div></div>';
        return;
      }
      qrCache[k] = qrCache[k] || qrSvg(qrUrl(k));
      html += '<div class="lbl' + (guide ? ' guide' : '') + '" style="' + style + '"><div class="q">' + qrCache[k] + '</div><div class="t"><b style="font-size:1.35em">' + esc(k) + '</b><span>' + esc(it.nama) + '</span><img src="' + ASSET.fullK + '" alt="MAF Poncokusumo"></div></div>';
    });
    pages.push('<div class="page">' + html + '</div>');
  }
  return pages;
}
function printA4(kodes, o){
  if (!kodes.length) return toast('Belum ada barang dipilih', true);
  $('#printArea').innerHTML = buildPages(kodes, o, false).join('');
  setTimeout(function(){ window.print(); }, 150);
}

/* ---------- labels: halaman ---------- */
function renderLabel(){
  var o = S.label, items = S.selected.map(function(k){ return S.byKode[k]; }).filter(Boolean);
  var kodes = items.map(function(i){ return i.kode; });
  var nim = o.mode !== 'a4';
  var picked = '<div class="card"><div class="row wrap" style="margin-bottom:6px"><h2 class="grow" style="margin:0">Barang dipilih (' + items.length + ')</h2>' +
      '<button class="btn sm" id="lbPick">+ Pilih dari daftar</button><button class="btn sm ghost" id="lbNone"' + (items.length ? '' : ' disabled') + '>Kosongkan</button></div>' +
      (items.length ? '' : '<p class="muted small" style="margin:6px 0 0">Buka <b>Daftar</b> lalu tekan <b>Pilih untuk label</b>, atau tekan <b>+ Antrian label</b> di halaman detail barang.</p>') + '</div>';
  var head = ph('Label', nim ? 'Stiker panjang untuk printer Niimbot' : 'Lembar stiker A4') +
    '<div class="seg" style="margin-bottom:12px"><button data-mode="niimbot" aria-pressed="' + nim + '">Niimbot (stiker panjang)</button><button data-mode="a4" aria-pressed="' + !nim + '">Kertas A4</button></div>';
  if (nim) {
    var isCustom = !NIIM.some(function(p){ return p[0] === o.size; }) || o.size === 'custom';
    $('#view').innerHTML = head +
      '<div class="card"><h2>Ukuran stiker</h2>' +
        field('Ukuran (panjang × lebar)', '<select id="nSize">' + NIIM.map(function(p){ return '<option value="' + p[0] + '"' + ((isCustom ? 'custom' : o.size) === p[0] ? ' selected' : '') + '>' + esc(p[1]) + '</option>'; }).join('') + '</select>') +
        '<div class="row' + (isCustom ? '' : ' hidden') + '" id="nCustom"><div class="grow">' + field('Panjang (mm)', '<input type="number" id="nW" min="15" max="120" step="1" value="' + esc(o.w) + '">') + '</div><div class="grow">' + field('Lebar (mm)', '<input type="number" id="nH" min="8" max="60" step="1" value="' + esc(o.h) + '">') + '</div></div>' +
        field('Jenis kode', '<select id="nKind"><option value="barcode"' + (o.kind !== 'qr' ? ' selected' : '') + '>Barcode memanjang (disarankan untuk Niimbot)</option><option value="qr"' + (o.kind === 'qr' ? ' selected' : '') + '>QR kotak</option></select>') +
        '<div class="row wrap"><div class="grow' + (o.kind === 'qr' ? '' : ' hidden') + '" style="min-width:200px">' + field('Isi QR', '<select id="nQr"><option value="auto"' + (o.qr === 'auto' ? ' selected' : '') + '>Otomatis (disarankan)</option><option value="link"' + (o.qr === 'link' ? ' selected' : '') + '>Link app (bisa scan pakai kamera HP biasa)</option><option value="kode"' + (o.qr === 'kode' ? ' selected' : '') + '>Kode saja (QR lebih besar, scan lewat app)</option></select>') + '</div>' +
          '<div style="min-width:150px">' + field('Resolusi printer', '<select id="nDpi"><option value="8"' + (Number(o.dpi) !== 12 ? ' selected' : '') + '>203 dpi (D11, D110, B21, B1)</option><option value="12"' + (Number(o.dpi) === 12 ? ' selected' : '') + '>300 dpi (seri Pro)</option></select>') + '</div></div>' +
        (o.kind === 'qr' ? '<label class="row small" style="gap:8px;cursor:pointer"><input type="checkbox" id="nBrand" class="chk"' + (o.brand ? ' checked' : '') + '> Tampilkan logo MAF Poncokusumo (kalau muat)</label>' : '<p class="small muted">Barcode berisi kode barang (mis. MED-003). Scan lewat menu <b>Scan</b> di app.</p>') +
        '<p class="small muted" style="margin-bottom:0">Lupa ukuran? Lihat di kotak/roll stikernya, atau pasang roll lalu buka app Niimbot. Biasanya ukurannya terdeteksi otomatis.</p></div>' +
      picked +
      (items.length ? '<div class="card"><div class="row wrap" style="margin-bottom:12px"><h2 class="grow" style="margin:0">Pratinjau</h2><button class="btn sm pri" id="nZip">Simpan semua (' + items.length + ') · ZIP</button></div><div class="lab-grid" id="nGrid"></div></div>' : '') +
      '<div class="card"><h2>Cara cetak di Niimbot</h2><ol class="steps small">' +
        '<li>Tekan <b>Simpan</b> di label (atau <b>Simpan semua</b> untuk banyak label sekaligus, lalu ekstrak ZIP-nya). Gambar tersimpan di HP.</li>' +
        '<li>Buka app <b>Niimbot</b>, sambungkan printer, pilih ukuran stiker yang sama.</li>' +
        '<li>Buat label baru → tambah elemen <b>Gambar</b> → pilih gambar label → tarik sampai memenuhi stiker.</li>' +
        '<li>Cetak. Untuk label berikutnya cukup ganti gambarnya.</li></ol>' +
        '<p class="small muted" style="margin-bottom:0">Printer Niimbot hanya bisa dikirimi cetakan lewat app Niimbot (Bluetooth), jadi app inventaris ini menyiapkan gambarnya dan pencetakannya lewat app Niimbot.</p></div>';
    stagger($('#view'), ':scope > *', 60);
    $('#nSize').onchange = function(e){
      o.size = e.target.value;
      if (o.size !== 'custom') { var p = o.size.split('x'); o.w = +p[0]; o.h = +p[1]; }
      saveLabel(); renderLabel();
    };
    if ($('#nW')) { $('#nW').onchange = $('#nH').onchange = function(){ o.size = 'custom'; o.w = Number($('#nW').value) || 40; o.h = Number($('#nH').value) || 12; saveLabel(); drawGrid(); }; }
    $('#nQr').onchange = function(e){ o.qr = e.target.value; saveLabel(); drawGrid(); };
    $('#nKind').onchange = function(e){ o.kind = e.target.value; saveLabel(); renderLabel(); };
    $('#nDpi').onchange = function(e){ o.dpi = Number(e.target.value); saveLabel(); drawGrid(); };
    if ($('#nBrand')) $('#nBrand').onchange = function(e){ o.brand = e.target.checked; saveLabel(); drawGrid(); };
    if ($('#nZip')) $('#nZip').onclick = function(){ saveZip(kodes); };
    drawGrid();
  } else {
    var L = LAYOUTS[o.layout] || LAYOUTS['3x8'];
    $('#view').innerHTML = head + picked +
      '<div class="card"><h2>Kertas A4</h2>' +
        field('Jenis kode', '<select id="aKind"><option value="barcode"' + (o.kind !== 'qr' ? ' selected' : '') + '>Barcode memanjang</option><option value="qr"' + (o.kind === 'qr' ? ' selected' : '') + '>QR kotak</option></select>') +
        field('Ukuran stiker', '<select id="lbLayout">' + Object.keys(LAYOUTS).map(function(k){ return '<option value="' + k + '"' + (k === o.layout ? ' selected' : '') + '>' + esc(LAYOUTS[k].name) + '</option>'; }).join('') + '</select>') +
        '<div class="row"><div class="grow">' + field('Mulai dari stiker ke-', '<input type="number" id="lbStart" min="1" max="' + (L.cols*L.rows) + '" value="' + esc(o.start) + '">') + '</div>' +
          '<div class="grow">' + field('Salinan per barang', '<input type="number" id="lbCopies" min="1" max="20" value="' + esc(o.copies) + '">') + '</div></div>' +
        '<div class="row"><div class="grow">' + field('Geser atas (mm)', '<input type="number" id="lbTop" step="0.5" value="' + esc(o.offTop) + '">') + '</div>' +
          '<div class="grow">' + field('Geser kiri (mm)', '<input type="number" id="lbLeft" step="0.5" value="' + esc(o.offLeft) + '">') + '</div></div>' +
        '<p class="small muted">Saat mencetak pilih kertas A4, skala 100% (Actual size), margin None.</p>' +
        '<button class="btn pri block" id="lbPrint"' + (items.length ? '' : ' disabled') + '>Cetak ' + items.length + ' label</button></div>' +
      '<div class="card"><h2>Pratinjau</h2><div class="preview" id="lbPrev"></div></div>';
    stagger($('#view'), ':scope > *', 60);
    var prev = function(){
      var box = $('#lbPrev'), pages = items.length ? buildPages(kodes, o, true).slice(0, 3) : [];
      box.innerHTML = pages.join('') || '<p class="muted small">Belum ada label.</p>';
      var scale = Math.min(1, (box.clientWidth - 20) / (210 * 3.7795));
      $$('.page', box).forEach(function(p){ p.style.transform = 'scale(' + scale + ')'; p.style.marginBottom = (-(297 * 3.7795) * (1 - scale) + 10) + 'px'; });
    };
    [['lbLayout','layout'],['lbStart','start'],['lbCopies','copies'],['lbTop','offTop'],['lbLeft','offLeft']].forEach(function(p){
      $('#' + p[0]).onchange = function(e){ o[p[1]] = p[1] === 'layout' ? e.target.value : Number(e.target.value) || (p[1] === 'start' || p[1] === 'copies' ? 1 : 0); saveLabel(); if (p[1] === 'layout') renderLabel(); else prev(); };
    });
    $('#aKind').onchange = function(e){ o.kind = e.target.value; saveLabel(); prev(); };
    $('#lbPrint').onclick = function(){ printA4(kodes, o); };
    prev();
  }
  $('#view').insertAdjacentHTML('beforeend', '<p class="small muted" style="text-align:center">Versi app ' + APP_VER + '<br>Versi server ' + (S.serverVer ? esc(S.serverVer) : '<b style="color:var(--bad)">LAMA, Code.gs belum diganti</b>') +
    (S.waktuMuat ? '<br>Waktu muat data: ' + (S.waktuMuat.total / 1000).toLocaleString('id-ID', { maximumFractionDigits: 1 }) + ' dtk (server ' + (S.waktuMuat.server / 1000).toLocaleString('id-ID', { maximumFractionDigits: 1 }) + ' dtk)' : '') + '</p>');
  $$('[data-mode]').forEach(function(b){ b.onclick = function(){ o.mode = b.dataset.mode; saveLabel(); renderLabel(); }; });
  $('#lbPick').onclick = function(){ S.selectMode = true; go('list'); };
  $('#lbNone').onclick = function(){ S.selected = []; saveSel(); renderLabel(); };

  function drawGrid(){
    var grid = $('#nGrid'); if (!grid) return;
    var s = labelSpec(), list = kodes.slice(0, 60);
    grid.innerHTML = list.map(function(k){
      return '<div class="lab"><div class="paper" style="aspect-ratio:' + s.w + '/' + s.h + '" data-p="' + esc(k) + '"></div><div class="qbar" data-q="' + esc(k) + '"></div>' +
        '<div class="row"><button class="btn sm pri grow" data-save="' + esc(k) + '">Simpan</button>' + (navigator.canShare ? '<button class="btn sm grow" data-share="' + esc(k) + '">Bagikan</button>' : '') + '<button class="btn sm ghost" data-rm="' + esc(k) + '" aria-label="Hapus ' + esc(k) + ' dari pilihan">✕</button></div></div>';
    }).join('') + (kodes.length > 60 ? '<p class="small muted">Pratinjau menampilkan 60 label pertama. "Simpan semua" tetap menyimpan ' + kodes.length + ' label.</p>' : '');
    $$('.lab', grid).forEach(function(el, i){ el.style.animationDelay = (RM ? 0 : Math.min(i, 12) * 45) + 'ms'; });
    var chain = Promise.resolve();
    list.forEach(function(k){ chain = chain.then(function(){ return drawNiimbot(k).then(function(r){
      var p = $('[data-p="' + k + '"]', grid); if (!p) return;
      p.innerHTML = '<img alt="Label ' + esc(k) + '" src="' + r.url + '">';
      var q = codeQuality(r); $('[data-q="' + k + '"]', grid).innerHTML = '<i style="background:' + q[0] + '"></i>' + esc(q[1]);
    }); }); });
    grid.onclick = function(e){
      var sv = e.target.closest('[data-save]'), sh = e.target.closest('[data-share]'), rm = e.target.closest('[data-rm]');
      if (sv) saveOne(sv.dataset.save); else if (sh) shareOne(sh.dataset.share);
      else if (rm) { S.selected.splice(S.selected.indexOf(rm.dataset.rm), 1); saveSel(); renderLabel(); }
    };
  }
}

/* ---------- jembatan ke halaman aplikasi (kamera & unduhan dibuka di sana) ---------- */
S.wrapper = false;
function toTop(msg){ try { if (window.top !== window) window.top.postMessage(msg, '*'); } catch (e) {} }
window.addEventListener('message', function(e){
  if (e.source !== window.top) return;
  var d = e.data || {};
  if (d.type === 'mm-wrapper') { if (!S.wrapper) { S.wrapper = true; if (S.view === 'scan') render(); } }
  else if (d.type === 'mm-kode') {
    var k = kodeFromText(d.kode);
    if (!k) return toast('QR terbaca, tapi bukan label inventaris', true);
    if (S.role && S.loaded) openKode(k, 'QR'); else BOOT.kode = k;
  }
  else if (d.type === 'mm-saved') toast('Gambar disimpan: ' + d.name);
  else if (d.type === 'mm-notif-state') { S.notif.perm = d.perm || ''; var pb = $('#permBox'); if (pb) pb.innerHTML = permHtml(); if (d.perm === 'granted' && d.baru) toast('Notifikasi HP dinyalakan'); pushDaftar(); }
  else if (d.type === 'mm-push-sub' && d.endpoint) pushTerdaftar(String(d.endpoint));
  else if (d.type === 'mm-push-fail') { S.pushGagal = true; S.pushAlasan = String(d.alasan || '').slice(0, 120); var pb2 = $('#permBox'); if (pb2) pb2.innerHTML = permHtml(); }
  else if (d.type === 'mm-push') { if (S.role && S.loaded) pollNotif(); }
  else if (d.type === 'mm-back') toTop({ type: handleBack() ? 'mm-back-ok' : 'mm-back-home' });
});
toTop({ type: 'mm-hello' });

/* Tombol Kembali HP (diteruskan oleh halaman aplikasi): tutup jendela -> halaman sebelumnya -> halaman utama -> keluar. */
var HOME = 'list';
function handleBack(){
  var sheets = $$('.sheet-bg').filter(function(x){ return !x.classList.contains('closing'); });
  if (sheets.length) { var t = sheets[sheets.length - 1]; if (t._close) t._close(); else t.remove(); return true; }
  if (!S.role) return false;
  if (MAIN.indexOf(S.view) < 0) { back(); window.scrollTo(0, 0); return true; }
  if (S.view !== HOME) { S.stack = []; go(HOME, null, true); return true; }
  if (S.selectMode) { S.selectMode = false; renderList(); return true; }
  toast('Tekan Kembali sekali lagi untuk keluar');
  return false;
}
/* Beri tahu halaman aplikasi setiap kali layar disentuh, supaya tombol Kembali bisa ditahan di dalam app. */
var lastAct = 0;
document.addEventListener('pointerdown', function(){ var n = Date.now(); if (n - lastAct > 1500) { lastAct = n; toTop({ type: 'mm-act' }); } }, true);

/* ---------- boot ---------- */
$$('#nav button').forEach(function(b){ b.onclick = function(){ go(b.dataset.v); }; });
$('#btnBack').onclick = back;
$('#brand').onclick = function(){ if (S.role) go('list'); };
$('#btnNotif').onclick = function(){ openNotif(); };
$('#btnRefresh').onclick = function(){ S.tugas.data = null; load(true).then(function(){ toast('Data diperbarui'); render(); }); };
$('#who').onclick = function(){
  if (!S.role) return;
  modal('Akun', '<p style="margin-top:0">Masuk ke <b>' + esc(S.siteNama || 'MAF Poncokusumo') + '</b> sebagai <b>' + esc(S.auth.nama) + '</b> (' + (isAdmin() ? 'Admin' : 'Petugas') + ')' + (S.auth.email ? '<br><span class="small muted">' + esc(S.auth.email) + '</span>' : '') + '.</p>' +
    '<button class="btn pri block" id="doSwitch" style="margin-bottom:8px">Ganti</button>' +
    '<p class="small muted" style="margin:0 0 12px">Login di tempat ini tetap tersimpan, jadi nanti bisa langsung masuk lagi.</p>' +
    '<button class="btn bad block" id="doOut">Keluar dari ' + esc(S.siteNama || 'app') + '</button>');
  var tutup = function(){ $$('.sheet-bg').forEach(function(b){ b._close && b._close(); }); };
  $('#doSwitch').onclick = function(){ tutup(); logout(false, true); };
  $('#doOut').onclick = function(){ tutup(); logout(); };
};
window.addEventListener('resize', moveInd);
['render', 'renderPinjam', 'renderPerhatian', 'renderDash', 'renderTugas', 'renderLabel', 'renderGrup', 'renderKategori', 'renderList', 'drawList', 'drawPj', 'drawGrup'].forEach(function(nm){
  var f = window[nm]; if (typeof f !== 'function') return;
  window[nm] = function(){ var a = arguments, ae = document.activeElement;
    if (ae && /^(INPUT|TEXTAREA|SELECT)$/.test(ae.tagName) && nm !== 'render') return f.apply(this, a);
    vtMulai(function(){ f.apply(null, a); }); };
});
window.addEventListener('afterprint', function(){ $('#printArea').innerHTML = ''; });
// QR barang tempat lain: pakai login tersimpan tempat itu kalau ada
if (BOOT.site && S.auth && S.auth.site !== BOOT.site) { var sv = getAuths()[BOOT.site]; S.auth = sv || null; }
// Buka app biasa: selalu mulai dari halaman depan (total aset semua tempat), lalu pilih tempat.
// Dibuka dari QR label: langsung masuk ke tempat barang itu (pakai login tersimpan kalau ada).
if ((BOOT.kode || (BOOT.buka && S.bidang)) && S.auth && (S.auth.pin || S.auth.token)) masuk(false);
else { if (!BOOT.kode && !(BOOT.buka && S.bidang)) S.pickSite = ''; render(); hideSplash(); }
</script>
</body>
</html>
`;
}
