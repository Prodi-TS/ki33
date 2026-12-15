/**
 * Validasi Kunjungan Industri - Kelas XI Angkatan 34
 * Backend Google Apps Script (Sheets + Drive).
 * Jalankan setup() sekali, lalu Deploy > Web app (Execute as: Me, Access: Anyone).
 */

var SHEET_SISWA = 'Siswa';          // NIS | Nama | Kelas | PasswordHash (kosong = password awal = NIS)
var SHEET_GURU = 'Guru';            // Kelas | Guru Pendamping 1 | Guru Pendamping 2
var SHEET_KUMPUL = 'Pengumpulan';   // NIS | PDF_ID | FotoKampus_ID | FotoPerusahaan_ID | Waktu | Validasi | TglValidasi | UploadKe | Kode
var SHEET_RIWAYAT = 'Riwayat';      // Waktu | NIS | Nama | Jenis | NamaFile | FileID | UploadKe
// Folder DOKUMEN > Custom Website (semua upload web custom disimpan di sini, tanpa subfolder)
var DEFAULT_FOLDER_ID = '1qL8tMX2n2qpD60SdCZXE2TJRzghelo2R';
var MAX_PDF = 5 * 1024 * 1024;
var MAX_IMG = 3 * 1024 * 1024;
var KINDS = { pdf: 1, kampus: 2, perusahaan: 3 }; // indeks kolom ID (0-based, NIS = 0)

/* ---------- SETUP (jalankan sekali dari editor) ---------- */
function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var s = ss.getSheetByName(SHEET_SISWA) || ss.insertSheet(SHEET_SISWA);
  if (s.getLastRow() === 0) {
    s.appendRow(['NIS', 'Nama', 'Kelas', 'PasswordHash']);
    s.getRange('A:A').setNumberFormat('@');
    var contoh = [
      ['2400001', 'Contoh Siswa Satu', 'XI TJKT 1'], ['2400002', 'Contoh Siswa Dua', 'XI TJKT 1'],
      ['2400003', 'Contoh Siswa Tiga', 'XI TJKT 1'], ['2400004', 'Contoh Siswa Empat', 'XI PPLG 1'],
      ['2400005', 'Contoh Siswa Lima', 'XI PPLG 1'], ['2400006', 'Contoh Siswa Enam', 'XI DKV 1']
    ];
    s.getRange(2, 1, contoh.length, 3).setNumberFormat('@').setValues(contoh);
  }
  var g = ss.getSheetByName(SHEET_GURU) || ss.insertSheet(SHEET_GURU);
  if (g.getLastRow() === 0) {
    g.appendRow(['Kelas', 'Guru Pendamping 1', 'Guru Pendamping 2']);
    g.getRange(2, 1, 3, 3).setValues([['XI TJKT 1', '', ''], ['XI PPLG 1', '', ''], ['XI DKV 1', '', '']]);
  }
  var k = ss.getSheetByName(SHEET_KUMPUL) || ss.insertSheet(SHEET_KUMPUL);
  if (k.getLastRow() === 0) {
    k.appendRow(['NIS', 'PDF_ID', 'FotoKampus_ID', 'FotoPerusahaan_ID', 'Waktu', 'Validasi', 'TglValidasi', 'UploadKe', 'Kode']);
    k.getRange('A:A').setNumberFormat('@');
  }
  if (!k.getRange(1, 9).getValue()) k.getRange(1, 9).setValue('Kode'); // untuk sheet versi lama
  var h = ss.getSheetByName(SHEET_RIWAYAT) || ss.insertSheet(SHEET_RIWAYAT);
  if (h.getLastRow() === 0) {
    h.appendRow(['Waktu', 'NIS', 'Nama', 'Jenis', 'NamaFile', 'FileID', 'UploadKe']);
    h.getRange('B:B').setNumberFormat('@');
  }
  var props = PropertiesService.getScriptProperties();
  // Tidak membuat folder baru: upload masuk ke DOKUMEN / Custom Website yang sudah ada.
  if (!props.getProperty('FOLDER_ID')) props.setProperty('FOLDER_ID', DEFAULT_FOLDER_ID);
  DriveApp.getFolderById(props.getProperty('FOLDER_ID')); // gagal jika tidak punya akses
  if (!props.getProperty('ADMIN_PASSWORD')) props.setProperty('ADMIN_PASSWORD', 'GANTI-INI');
  Logger.log('Selesai. Ubah ADMIN_PASSWORD di Project Settings > Script properties.');
}

/* ---------- ENTRY POINT ---------- */
function doGet() { return out({ ok: true, pesan: 'API Validasi Kunjungan Industri aktif' }); }

function doPost(e) {
  try {
    var req = JSON.parse(e.postData.contents);
    var fn = ACTIONS[req.action];
    if (!fn) return out({ ok: false, error: 'Aksi tidak dikenal' });
    return out({ ok: true, data: fn(req) });
  } catch (err) {
    return out({ ok: false, error: String(err.message || err) });
  }
}
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

var ACTIONS = {
  login: aLogin, me: aMe, upload: aUpload,
  adminLogin: aAdminLogin, adminKelas: aAdminKelas, adminList: aAdminList,
  setGuru: aSetGuru, setValidasi: aSetValidasi, adminLembar: aAdminLembar,
  buka: aBuka
};

/* ---------- Tautan pendek (dipakai QR) ---------- */
function newKode() {
  var abc = 'abcdefghjkmnpqrstuvwxyz23456789', pakai = {};
  sheet(SHEET_KUMPUL).getDataRange().getDisplayValues().forEach(function (r) { if (r[8]) pakai[r[8]] = 1; });
  for (var n = 0; n < 50; n++) {
    var k = ''; for (var i = 0; i < 6; i++) k += abc.charAt(Math.floor(Math.random() * abc.length));
    if (!pakai[k]) return k;
  }
  throw new Error('Gagal membuat kode tautan');
}
function ensureKode(row) {
  var cell = sheet(SHEET_KUMPUL).getRange(row, 9), cur = String(cell.getDisplayValue() || '');
  if (cur) return cur; // sudah dibuat proses lain
  var kode = newKode(); cell.setValue(kode); return kode;
}
function aBuka(req) { // publik: kode -> link PDF terbaru siswa
  var kode = String(req.kode || '').trim().toLowerCase();
  if (!/^[a-z0-9]{6}$/.test(kode)) throw new Error('Tautan tidak valid');
  var r = sheet(SHEET_KUMPUL).getDataRange().getDisplayValues();
  for (var i = 1; i < r.length; i++) if (r[i][8] === kode && r[i][1]) return { url: fileUrl(r[i][1]) };
  throw new Error('Tautan tidak ditemukan');
}

/* ---------- Util ---------- */
function sheet(n) { return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(n); }
function rows(n) { var v = sheet(n).getDataRange().getDisplayValues(); v.shift(); return v; }
function hash(s) {
  var salt = PropertiesService.getScriptProperties().getProperty('FOLDER_ID') || '';
  var b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + s);
  return b.map(function (x) { return ('0' + (x & 0xff).toString(16)).slice(-2); }).join('');
}
function newToken(sess) {
  var t = Utilities.getUuid() + Utilities.getUuid();
  CacheService.getScriptCache().put('t_' + t, JSON.stringify(sess), 21600);
  return t;
}
function session(req, role) {
  var raw = CacheService.getScriptCache().get('t_' + req.token);
  if (!raw) throw new Error('Sesi habis, silakan login ulang');
  var s = JSON.parse(raw);
  if (role && s.role !== role) throw new Error('Tidak diizinkan');
  return s;
}
function throttle(key) {
  var c = CacheService.getScriptCache(), k = 'a_' + key, n = Number(c.get(k) || 0);
  if (n >= 10) throw new Error('Terlalu banyak percobaan, coba lagi 10 menit lagi');
  c.put(k, String(n + 1), 600);
}
function findSiswa(nis) {
  var r = rows(SHEET_SISWA);
  for (var i = 0; i < r.length; i++) if (String(r[i][0]).trim() === String(nis).trim()) return { nis: r[i][0], nama: r[i][1], kelas: r[i][2], pw: r[i][3] };
  return null;
}
function guruKelas(kelas) { // -> [guru1, guru2]
  var r = rows(SHEET_GURU);
  for (var i = 0; i < r.length; i++) if (r[i][0] === kelas) return [r[i][1] || '', r[i][2] || ''];
  return ['', ''];
}
function kumpulRow(nis) { // -> {row, vals} atau null
  var r = sheet(SHEET_KUMPUL).getDataRange().getDisplayValues();
  for (var i = 1; i < r.length; i++) if (r[i][0] === String(nis)) return { row: i + 1, vals: r[i] };
  return null;
}
function fileUrl(id) { return id ? 'https://drive.google.com/file/d/' + id + '/view' : ''; }
function thumbUrl(id) { return id ? 'https://drive.google.com/thumbnail?id=' + id + '&sz=w800' : ''; }
function lembar(s) {
  var k = kumpulRow(s.nis), v = k ? k.vals : [], g = guruKelas(s.kelas);
  if (k && v[1] && !v[8]) v[8] = ensureKode(k.row); // unggahan lama yang belum punya kode
  return {
    nis: s.nis, nama: s.nama, kelas: s.kelas, guru1: g[0], guru2: g[1], uploadKe: Number(v[7] || 0), kode: v[8] || '',
    pdfUrl: fileUrl(v[1]), kampusUrl: thumbUrl(v[2]), perusahaanUrl: thumbUrl(v[3]),
    ada: { pdf: !!v[1], kampus: !!v[2], perusahaan: !!v[3] },
    waktu: v[4] || '', validasi: v[5] === 'Valid', tglValidasi: v[6] || ''
  };
}

/* ---------- Siswa ---------- */
function aLogin(req) {
  var nis = String(req.nis || '').trim(), pw = String(req.password || '');
  throttle('s_' + nis);
  var s = findSiswa(nis);
  var ok = s && (s.pw ? s.pw === hash(pw) : pw === String(s.nis));
  if (!ok) throw new Error('NIS atau password salah');
  return { token: newToken({ role: 'siswa', nis: s.nis }), siswa: lembar(s) };
}
function aMe(req) {
  var s = findSiswa(session(req, 'siswa').nis);
  if (!s) throw new Error('Akun tidak ditemukan');
  return lembar(s);
}
function aUpload(req) {
  var sess = session(req, 'siswa'), s = findSiswa(sess.nis);
  var kind = req.kind; if (!KINDS[kind]) throw new Error('Jenis berkas tidak valid');
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var cur = kumpulRow(s.nis);
    if (cur && cur.vals[5] === 'Valid') throw new Error('Laporan sudah divalidasi, tidak bisa diubah');
    var bytes = Utilities.base64Decode(req.data);
    var isPdf = kind === 'pdf';
    if (bytes.length > (isPdf ? MAX_PDF : MAX_IMG)) throw new Error('Ukuran berkas terlalu besar (maks ' + (isPdf ? '5' : '3') + ' MB)');
    var b = bytes.slice(0, 4).map(function (x) { return x & 0xff; });
    var mime;
    if (isPdf) { if (!(b[0] === 0x25 && b[1] === 0x50 && b[2] === 0x44 && b[3] === 0x46)) throw new Error('Berkas harus PDF'); mime = 'application/pdf'; }
    else if (b[0] === 0xff && b[1] === 0xd8) mime = 'image/jpeg';
    else if (b[0] === 0x89 && b[1] === 0x50) mime = 'image/png';
    else throw new Error('Foto harus JPG atau PNG');
    var ext = isPdf ? 'pdf' : (mime === 'image/png' ? 'png' : 'jpg');
    var nama = 'KI34_' + s.nis + '_' + s.nama.replace(/[^A-Za-z0-9]+/g, '_') + '_' + kind + '.' + ext;
    var folder = DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('FOLDER_ID'));
    var file = folder.createFile(Utilities.newBlob(bytes, mime, nama));
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    var sh = sheet(SHEET_KUMPUL), now = new Date().toISOString(), ids, ke;
    if (!cur) {
      ids = ['', '', '']; ids[KINDS[kind] - 1] = file.getId(); ke = 0;
      sh.appendRow([s.nis, ids[0], ids[1], ids[2], now, '', '', 0, newKode()]);
      var last = sh.getLastRow(); sh.getRange(last, 1).setNumberFormat('@').setValue(s.nis);
      cur = { row: last };
    } else {
      var old = cur.vals[KINDS[kind]];
      if (old) { try { DriveApp.getFileById(old).setTrashed(true); } catch (e) {} }
      ids = [cur.vals[1], cur.vals[2], cur.vals[3]]; ids[KINDS[kind] - 1] = file.getId();
      ke = Number(cur.vals[7] || 0);
      sh.getRange(cur.row, KINDS[kind] + 1).setValue(file.getId());
      sh.getRange(cur.row, 5).setValue(now);
    }
    // Unggahan ke-N: bertambah setiap ada berkas yang diunggah/diganti setelah ketiga berkas lengkap
    if (ids[0] && ids[1] && ids[2]) ke += 1;
    sh.getRange(cur.row, 8).setValue(ke);
    if (cur.vals && !cur.vals[8]) sh.getRange(cur.row, 9).setValue(newKode()); // baris lama belum punya kode
    sheet(SHEET_RIWAYAT).appendRow([now, s.nis, s.nama, kind, nama, file.getId(), ke]);
    return lembar(s);
  } finally { lock.releaseLock(); }
}

/* ---------- Panitia ---------- */
function aAdminLogin(req) {
  throttle('admin');
  var pw = PropertiesService.getScriptProperties().getProperty('ADMIN_PASSWORD');
  if (!pw || pw === 'GANTI-INI') throw new Error('ADMIN_PASSWORD belum diatur di Script properties');
  if (String(req.password) !== pw) throw new Error('Password salah');
  return { token: newToken({ role: 'admin' }) };
}
function aAdminKelas(req) {
  session(req, 'admin');
  return rows(SHEET_GURU).map(function (r) { return { kelas: r[0], guru1: r[1] || '', guru2: r[2] || '' }; });
}
function aAdminList(req) {
  session(req, 'admin');
  return rows(SHEET_SISWA).filter(function (r) { return r[2] === req.kelas; })
    .map(function (r) { var l = lembar({ nis: r[0], nama: r[1], kelas: r[2] }); return { nis: l.nis, nama: l.nama, ada: l.ada, validasi: l.validasi, waktu: l.waktu, uploadKe: l.uploadKe, pdfUrl: l.pdfUrl }; });
}
function aSetGuru(req) {
  session(req, 'admin');
  var sh = sheet(SHEET_GURU), r = sh.getDataRange().getDisplayValues();
  for (var i = 1; i < r.length; i++) if (r[i][0] === req.kelas) { sh.getRange(i + 1, 2, 1, 2).setValues([[String(req.guru1 || '').slice(0, 100), String(req.guru2 || '').slice(0, 100)]]); return true; }
  throw new Error('Kelas tidak ditemukan');
}
function aSetValidasi(req) {
  session(req, 'admin');
  var k = kumpulRow(req.nis); if (!k) throw new Error('Siswa belum mengumpulkan');
  var sh = sheet(SHEET_KUMPUL);
  if (req.valid) {
    if (!(k.vals[1] && k.vals[2] && k.vals[3])) throw new Error('Berkas siswa belum lengkap');
    sh.getRange(k.row, 6, 1, 2).setValues([['Valid', new Date().toISOString()]]);
  } else sh.getRange(k.row, 6, 1, 2).setValues([['', '']]);
  return true;
}
function aAdminLembar(req) {
  session(req, 'admin');
  return rows(SHEET_SISWA).filter(function (r) { return r[2] === req.kelas; })
    .map(function (r) { return lembar({ nis: r[0], nama: r[1], kelas: r[2] }); })
    .filter(function (l) { return l.ada.pdf && l.ada.kampus && l.ada.perusahaan; });
}
