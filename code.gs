// ============================================================
//  SIAP-ORTO – Google Apps Script Backend
//  File: code.gs
// ============================================================

function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('SIAP-ORTO – Sistem Peminjaman Alat dan Pendaftaran Ujian Departemen Ortodonti')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// ── DAFTAR NAMA LENGKAP DOSEN (SUMBER: PENDAFTARAN UJIAN) ────
var DOSEN_ORTO_LIST_ = [
  'Prof. Dr. drg. Krisnawati, Sp.Ort., Subsp. D.Dkf.D.K.',
  'Prof. Dr. drg. Retno Widayati, Sp.Ort., Subsp. D.Dkf.T.K.',
  'Prof. Dr. drg. Haru Setyo Anggani, Sp.Ort.,Subsp. D. Dkf.D.K',
  'Prof. Dr. drg. Miesje Karmiati Purwanegara, SU, Sp. Ort., Subsp. D.Dkf.T.K.',
  'Dr. drg. Nia Ayu Ismaniati, MDSc, Sp.Ort., Subsp. D.Dkf.T.K.',
  'Dr. drg. Fadli Jazaldi, Sp.Ort.,Subsp. D. Dkf.D.K',
  'Dr. drg. Nada Ismah, Sp.Ort.,Subsp. D. Dkf.D.K',
  'Dr. drg. Sariesendy, Sp.Ort.,Subsp. D. Dkf.D.K',
  'Dr. drg. Dwita Pratiwi, Sp.Ort., Subsp. D.Dkf.T.K.',
  'drg. Widya Kusumadewy, Sp.Ort.,Subsp. D. Dkf.D.K',
  'drg. Yuri Deswita, Sp.Ort., Subsp. D.Dkf.T.K.',
  'drg. Muhammad Sulaiman K.A., MM,Sp.Ort.,Subsp. D. Dkf.D.K',
  'Dr. Drg. Ivan Anthony Halim, DMD, MPH, MS, Sp.Ort'
];

var DOSEN_STOPWORDS_ = {
  prof: 1, dr: 1, drg: 1, sp: 1, ort: 1, subsp: 1,
  d: 1, dkf: 1, ddkf: 1, dk: 1, tk: 1, su: 1, mdsc: 1,
  mm: 1, dmd: 1, mph: 1, ms: 1, k: 1, a: 1, ka: 1
};

function coreDosenTokens_(s) {
  return String(s || '').toLowerCase()
    .replace(/[^a-z0-9\s]/g, ' ')
    .split(/\s+/)
    .filter(function (w) { return w.length >= 3 && !DOSEN_STOPWORDS_[w]; });
}

function resolveFullDosenName_(rawName, username) {
  var raw = String(rawName || '').trim();
  var rawLow = raw.toLowerCase();

  // 1. Sudah sama persis dengan daftar lengkap
  if (raw) {
    for (var i = 0; i < DOSEN_ORTO_LIST_.length; i++) {
      if (DOSEN_ORTO_LIST_[i].toLowerCase() === rawLow) return DOSEN_ORTO_LIST_[i];
    }
  }

  // 2. Cocokkan kata inti nama dosen (mengatasi nama tanpa gelar / kurang lengkap)
  var rawTokens = coreDosenTokens_(raw);
  if (rawTokens.length > 0 && !/^dosen\s*\d+$/i.test(raw)) {
    var bestScore = 0;
    var bestIdx = -1;
    var tie = false;
    for (var j = 0; j < DOSEN_ORTO_LIST_.length; j++) {
      var fullTokens = coreDosenTokens_(DOSEN_ORTO_LIST_[j]);
      var score = 0;
      for (var t = 0; t < rawTokens.length; t++) {
        if (fullTokens.indexOf(rawTokens[t]) >= 0) score++;
      }
      if (score > bestScore) {
        bestScore = score;
        bestIdx = j;
        tie = false;
      } else if (score > 0 && score === bestScore) {
        tie = true;
      }
    }
    if (bestIdx >= 0 && !tie) return DOSEN_ORTO_LIST_[bestIdx];
  }

  // 3. Jika nama masih generik ("Dosen 01".."Dosen 13") atau kosong, petakan dari username dosenXX
  var u = String(username || '').toLowerCase().trim();
  var m = /^dosen(\d+)$/i.exec(u);
  if (m && (!raw || /^dosen\s*\d+$/i.test(raw))) {
    var idx = Number(m[1]) - 1;
    if (idx >= 0 && idx < DOSEN_ORTO_LIST_.length) {
      return DOSEN_ORTO_LIST_[idx];
    }
  }

  return raw || u;
}

// Jalankan fungsi ini SEKALI (opsional) dari editor Apps Script untuk menyinkronkan
// kolom Nama di sheet Users & LaporanIjazah menjadi nama lengkap sesuai menu Pendaftaran Ujian.
function syncNamaDosenLengkap() {
  var db = getDB();
  var uRows = db.users.getDataRange().getValues();
  var updatedUsers = 0;
  for (var i = 1; i < uRows.length; i++) {
    if (!uRows[i][0]) continue;
    var role = String(uRows[i][2] || '').toLowerCase().trim();
    if (role !== 'dosen') continue;
    var uname = String(uRows[i][0]).toLowerCase().trim();
    var oldName = String(uRows[i][3] || '');
    var fullName = resolveFullDosenName_(oldName, uname);
    if (fullName && fullName !== oldName) {
      db.users.getRange(i + 1, 4).setValue(fullName);
      updatedUsers++;
    }
  }

  var shIj = ensureIjazahSheet_(db.ss);
  var iRows = shIj.getDataRange().getValues();
  var updatedIjazah = 0;
  for (var k = 1; k < iRows.length; k++) {
    if (!iRows[k][0]) continue;
    var dUser = String(iRows[k][17] || '').toLowerCase().trim();
    var dOld = String(iRows[k][18] || '');
    var dFull = resolveFullDosenName_(dOld, dUser);
    if (dFull && dFull !== dOld) {
      shIj.getRange(k + 1, 19).setValue(dFull);
      updatedIjazah++;
    }
  }
  SpreadsheetApp.flush();
  Logger.log('✅ Nama dosen disinkronkan. Users: ' + updatedUsers + ', LaporanIjazah: ' + updatedIjazah);
}

// ── HELPERS ──────────────────────────────────────────────────
function pad2_(n) {
  return (n < 10 ? '0' : '') + n;
}

function defaultUsersRows_() {
  var rows = [
    ['admin', 'admin123', 'admin', 'Administrator', 'A']
  ];
  for (var i = 1; i <= 14; i++) {
    var d = pad2_(i);
    var namaDosen = (i - 1 < DOSEN_ORTO_LIST_.length) ? DOSEN_ORTO_LIST_[i - 1] : ('Dosen ' + d);
    rows.push(['dosen' + d, 'dsn' + d + '#orto', 'dosen', namaDosen, 'D']);
  }
  for (var j = 1; j <= 30; j++) {
    var m = pad2_(j);
    rows.push(['mhs' + m, 'mhs' + m + '#orto', 'mahasiswa', 'Mahasiswa ' + m, 'M']);
  }
  return rows;
}

function ensureUsersSheet_(ss) {
  var sh = ss.getSheetByName('Users');
  if (!sh) {
    sh = ss.insertSheet('Users');
    sh.getRange(1, 1, 1, 5).setValues([['Username', 'Password', 'Role', 'Nama', 'Avatar']])
      .setBackground('#0F3186').setFontColor('#FFFFFF').setFontWeight('bold');
    sh.setFrozenRows(1);
    var rows = defaultUsersRows_();
    sh.getRange(2, 1, rows.length, 5).setValues(rows);
    sh.autoResizeColumns(1, 5);
    SpreadsheetApp.flush();
  }
  return sh;
}

function ensurePinjamSheet_(ss) {
  var sh = ss.getSheetByName('Peminjaman');
  if (!sh) {
    sh = ss.insertSheet('Peminjaman');
    sh.getRange(1, 1, 1, 20).setValues([[
      'ID', 'Nama', 'NPM/NIP', 'Prodi/Jabatan', 'Telepon',
      'ID Alat', 'Nama Alat', 'Emoji', 'Jumlah',
      'Tgl Pinjam', 'Tgl Kembali Rencana', 'Keterangan',
      'Status', 'Tgl Kembali Aktual', 'Dibuat Oleh', 'Dibuat Pada',
      'Kondisi Kembali', 'Jumlah Kembali Baik', 'Catatan Cek', 'Dicek Oleh'
    ]]).setBackground('#264235').setFontColor('#FFFFFF').setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.autoResizeColumns(1, 20);
    SpreadsheetApp.flush();
  } else if (sh.getLastColumn() < 20) {
    var extraHeaders = ['Kondisi Kembali', 'Jumlah Kembali Baik', 'Catatan Cek', 'Dicek Oleh'];
    for (var c = 0; c < extraHeaders.length; c++) {
      var col = 17 + c;
      if (!sh.getRange(1, col).getValue()) {
        sh.getRange(1, col).setValue(extraHeaders[c])
          .setBackground('#264235').setFontColor('#FFFFFF').setFontWeight('bold');
      }
    }
    SpreadsheetApp.flush();
  }
  return sh;
}

function ensureUjianSheet_(ss) {
  var sh = ss.getSheetByName('Ujian');
  if (!sh) {
    sh = ss.insertSheet('Ujian');
    sh.getRange(1, 1, 1, 17).setValues([[
      'ID', 'Jenis Ujian', 'Nama Mahasiswa', 'NPM', 'Judul Penelitian',
      'Ketua Penguji', 'Anggota Penguji 1', 'Anggota Penguji 2', 'Penguji Opsional',
      'Pembimbing 1', 'Pembimbing 2', 'Pembimbing 3 Opsional',
      'Status', 'Dibuat Oleh', 'Dibuat Pada', 'Tanggal Ujian', 'Jam Ujian'
    ]]).setBackground('#0F3186').setFontColor('#FFFFFF').setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.autoResizeColumns(1, 17);
    SpreadsheetApp.flush();
  } else if (sh.getLastColumn() < 17) {
    sh.getRange(1, 16, 1, 2).setValues([['Tanggal Ujian', 'Jam Ujian']])
      .setBackground('#0F3186').setFontColor('#FFFFFF').setFontWeight('bold');
    SpreadsheetApp.flush();
  }
  return sh;
}

// ── SHEET AUTO-CREATION: BUKU & MODEL KASUS STUDI ────────────
var BUKU_SHEET_ = 'DaftarBuku';
var PINJAM_BUKU_SHEET_ = 'PeminjamanBuku';
var JENIS_BUKU_LIST_ = ['Buku Skripsi', 'Buku Tesis', 'Buku Laporan Kasus', 'Buku Sari Pustaka'];

var MODEL_SHEET_ = 'DaftarModelKasus';
var PINJAM_MODEL_SHEET_ = 'PeminjamanModelKasus';

function ensureBukuSheet_(ss) {
  var sh = ss.getSheetByName(BUKU_SHEET_);
  if (!sh) {
    sh = ss.insertSheet(BUKU_SHEET_);
    sh.getRange(1, 1, 1, 10).setValues([[
      'ID', 'Jenis Buku', 'Judul Buku', 'Penulis', 'Tahun',
      'Stok Tersedia', 'Stok Awal', 'Keterangan', 'Dibuat Oleh', 'Dibuat Pada'
    ]]).setBackground('#355848').setFontColor('#FFFFFF').setFontWeight('bold');
    sh.setFrozenRows(1);
    [5, 10].forEach(function (c) { sh.getRange(1, c, sh.getMaxRows(), 1).setNumberFormat('@'); });
    sh.autoResizeColumns(1, 10);
    SpreadsheetApp.flush();
  }
  return sh;
}

function ensurePinjamBukuSheet_(ss) {
  var sh = ss.getSheetByName(PINJAM_BUKU_SHEET_);
  if (!sh) {
    sh = ss.insertSheet(PINJAM_BUKU_SHEET_);
    sh.getRange(1, 1, 1, 11).setValues([[
      'ID', 'Nama Peminjam', 'ID Buku', 'Jenis Buku', 'Judul Buku',
      'Tgl Pinjam', 'Tgl Kembali Rencana', 'Status', 'Tgl Kembali Aktual',
      'Dibuat Oleh', 'Dibuat Pada'
    ]]).setBackground('#264235').setFontColor('#FFFFFF').setFontWeight('bold');
    sh.setFrozenRows(1);
    [6, 7, 9, 11].forEach(function (c) { sh.getRange(1, c, sh.getMaxRows(), 1).setNumberFormat('@'); });
    sh.autoResizeColumns(1, 11);
    SpreadsheetApp.flush();
  }
  return sh;
}

function ensureModelSheet_(ss) {
  var sh = ss.getSheetByName(MODEL_SHEET_);
  if (!sh) {
    sh = ss.insertSheet(MODEL_SHEET_);
    sh.getRange(1, 1, 1, 11).setValues([[
      'ID', 'Kode Model', 'Detail Model Kasus', 'Kategori',
      'Stok Tersedia', 'Stok Awal', 'Keterangan', 'Dibuat Oleh', 'Dibuat Pada',
      'Jenjang', 'Nama Pemilik'
    ]]).setBackground('#355848').setFontColor('#FFFFFF').setFontWeight('bold');
    sh.setFrozenRows(1);
    [2, 9].forEach(function (c) { sh.getRange(1, c, sh.getMaxRows(), 1).setNumberFormat('@'); });
    sh.autoResizeColumns(1, 11);
    SpreadsheetApp.flush();
  }
  var changed = false;
  if (sh.getRange(1, 10).getValue() !== 'Jenjang') {
    sh.getRange(1, 10).setValue('Jenjang').setBackground('#355848').setFontColor('#FFFFFF').setFontWeight('bold');
    changed = true;
  }
  if (sh.getRange(1, 11).getValue() !== 'Nama Pemilik') {
    sh.getRange(1, 11).setValue('Nama Pemilik').setBackground('#355848').setFontColor('#FFFFFF').setFontWeight('bold');
    changed = true;
  }
  if (changed) SpreadsheetApp.flush();
  return sh;
}

function ensurePinjamModelSheet_(ss) {
  var sh = ss.getSheetByName(PINJAM_MODEL_SHEET_);
  if (!sh) {
    sh = ss.insertSheet(PINJAM_MODEL_SHEET_);
    sh.getRange(1, 1, 1, 12).setValues([[
      'ID', 'Nama Peminjam', 'ID Model', 'Detail Model Kasus', 'Keperluan',
      'Tgl Pinjam', 'Tgl Kembali Rencana', 'Status', 'Tgl Kembali Aktual',
      'Dibuat Oleh', 'Dibuat Pada', 'Nama Pemilik'
    ]]).setBackground('#264235').setFontColor('#FFFFFF').setFontWeight('bold');
    sh.setFrozenRows(1);
    [6, 7, 9, 11].forEach(function (c) { sh.getRange(1, c, sh.getMaxRows(), 1).setNumberFormat('@'); });
    sh.autoResizeColumns(1, 12);
    SpreadsheetApp.flush();
  } else if (sh.getRange(1, 12).getValue() !== 'Nama Pemilik') {
    sh.getRange(1, 12).setValue('Nama Pemilik').setBackground('#264235').setFontColor('#FFFFFF').setFontWeight('bold');
    SpreadsheetApp.flush();
  }
  return sh;
}

function getDB() {
  var id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (!id) throw new Error('Setup belum dijalankan! Jalankan fungsi setup() terlebih dahulu.');
  var ss = SpreadsheetApp.openById(id);
  return {
    ss: ss,
    alat: ss.getSheetByName('Alat'),
    pinjam: ensurePinjamSheet_(ss),
    users: ensureUsersSheet_(ss),
    ujian: ensureUjianSheet_(ss),
    buku: ensureBukuSheet_(ss),
    pinjamBuku: ensurePinjamBukuSheet_(ss),
    model: ensureModelSheet_(ss),
    pinjamModel: ensurePinjamModelSheet_(ss)
  };
}

function formatSheetDate_(val, tz) {
  if (!val) return '';
  if (val instanceof Date) {
    return Utilities.formatDate(val, tz, 'yyyy-MM-dd');
  }
  var s = String(val).trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.slice(0, 10);
  var d = new Date(s);
  if (!isNaN(d.getTime())) return Utilities.formatDate(d, tz, 'yyyy-MM-dd');
  return s;
}

function syncStokFromSheet_(db, pinjamRows, alatRows) {
  pinjamRows = pinjamRows || db.pinjam.getDataRange().getValues();
  var borrowedMap = {};
  for (var i = 1; i < pinjamRows.length; i++) {
    var pr = pinjamRows[i];
    if (!pr[0]) continue;
    var aid = String(pr[5]).trim();
    var jml = Number(pr[8]) || 0;
    var status = String(pr[12] || '').trim();
    var kondisi = String(pr[16] || '').trim();

    if (status === 'dipinjam' || status === 'menunggu_cek') {
      borrowedMap[aid] = (borrowedMap[aid] || 0) + jml;
    } else if (kondisi === 'ada_kekurangan' && pr[17] !== '' && pr[17] !== null && pr[17] !== undefined) {
      var jmlBaik = Number(pr[17]);
      if (!isNaN(jmlBaik)) {
        var kurang = Math.max(0, jml - Math.max(0, jmlBaik));
        if (kurang > 0) borrowedMap[aid] = (borrowedMap[aid] || 0) + kurang;
      }
    }
  }

  alatRows = alatRows || db.alat.getDataRange().getValues();
  var changed = false;
  for (var j = 1; j < alatRows.length; j++) {
    var ar = alatRows[j];
    if (!ar[0]) continue;
    var key = String(ar[0]).trim();
    var stokAwal = Number(ar[5]);
    if (isNaN(stokAwal) || stokAwal < 0) stokAwal = Number(ar[4]) || 0;
    var expected = Math.max(0, stokAwal - (borrowedMap[key] || 0));
    if (Number(ar[4]) !== expected) {
      ar[4] = expected;
      db.alat.getRange(j + 1, 5).setValue(expected);
      changed = true;
    }
  }
  if (changed) SpreadsheetApp.flush();
}

function syncStokBukuFromSheet_(db, pinjamRows, bukuRows) {
  pinjamRows = pinjamRows || db.pinjamBuku.getDataRange().getValues();
  var borrowedMap = {};
  for (var i = 1; i < pinjamRows.length; i++) {
    var pr = pinjamRows[i];
    if (!pr[0]) continue;
    if (String(pr[7]).trim() === 'dipinjam') {
      var bid = String(pr[2]).trim();
      borrowedMap[bid] = (borrowedMap[bid] || 0) + 1;
    }
  }

  bukuRows = bukuRows || db.buku.getDataRange().getValues();
  var changed = false;
  for (var j = 1; j < bukuRows.length; j++) {
    var br = bukuRows[j];
    if (!br[0]) continue;
    var key = String(br[0]).trim();
    var stokAwal = Number(br[6]);
    if (isNaN(stokAwal) || stokAwal < 0) stokAwal = Number(br[5]) || 0;
    var expected = Math.max(0, stokAwal - (borrowedMap[key] || 0));
    if (Number(br[5]) !== expected) {
      br[5] = expected;
      db.buku.getRange(j + 1, 6).setValue(expected);
      changed = true;
    }
  }
  if (changed) SpreadsheetApp.flush();
}

function syncStokModelFromSheet_(db, pinjamRows, modelRows) {
  pinjamRows = pinjamRows || db.pinjamModel.getDataRange().getValues();
  var borrowedMap = {};
  for (var i = 1; i < pinjamRows.length; i++) {
    var pr = pinjamRows[i];
    if (!pr[0]) continue;
    if (String(pr[7]).trim() === 'dipinjam') {
      var mid = String(pr[2]).trim();
      borrowedMap[mid] = (borrowedMap[mid] || 0) + 1;
    }
  }

  modelRows = modelRows || db.model.getDataRange().getValues();
  var changed = false;
  for (var j = 1; j < modelRows.length; j++) {
    var mr = modelRows[j];
    if (!mr[0]) continue;
    var key = String(mr[0]).trim();
    var stokAwal = Number(mr[5]);
    if (isNaN(stokAwal) || stokAwal < 0) stokAwal = Number(mr[4]) || 0;
    var expected = Math.max(0, stokAwal - (borrowedMap[key] || 0));
    if (Number(mr[4]) !== expected) {
      mr[4] = expected;
      db.model.getRange(j + 1, 5).setValue(expected);
      changed = true;
    }
  }
  if (changed) SpreadsheetApp.flush();
}

// ── AUTH & USER MANAGEMENT ───────────────────────────────────
function login(username, password, expectedRole) {
  var db = getDB();
  var key = username ? String(username).toLowerCase().trim() : '';
  var pass = password !== undefined && password !== null ? String(password) : '';
  var wantRole = expectedRole ? String(expectedRole).toLowerCase().trim() : '';
  var rows = db.users.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    var r = rows[i];
    if (!r[0]) continue;
    if (String(r[0]).toLowerCase().trim() === key && String(r[1]) === pass) {
      var role = String(r[2] || 'mahasiswa').toLowerCase().trim();
      if (wantRole && role !== wantRole) {
        return {
          ok: false,
          msg: 'Akun ini terdaftar sebagai ' + role.toUpperCase() + ', bukan ' + wantRole.toUpperCase() + '!'
        };
      }
      var name = String(r[3] || key);
      if (role === 'dosen') name = resolveFullDosenName_(name, key);
      var avatar = String(r[4] || role.charAt(0).toUpperCase());
      return { ok: true, user: { username: key, role: role, name: name, avatar: avatar } };
    }
  }
  return { ok: false, msg: 'Username atau password salah!' };
}

function getSessionUser(username) {
  var db = getDB();
  var key = username ? String(username).toLowerCase().trim() : '';
  if (!key) return { ok: false };
  var rows = db.users.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    var r = rows[i];
    if (!r[0]) continue;
    if (String(r[0]).toLowerCase().trim() === key) {
      var role = String(r[2] || 'mahasiswa').toLowerCase().trim();
      var name = String(r[3] || key);
      if (role === 'dosen') name = resolveFullDosenName_(name, key);
      var avatar = String(r[4] || role.charAt(0).toUpperCase());
      return { ok: true, user: { username: key, role: role, name: name, avatar: avatar } };
    }
  }
  return { ok: false };
}

function getUsers() {
  var db = getDB();
  var rows = db.users.getDataRange().getValues();
  var list = [];
  for (var i = 1; i < rows.length; i++) {
    var r = rows[i];
    if (!r[0]) continue;
    var role = String(r[2] || 'mahasiswa').toLowerCase().trim();
    list.push({
      username: String(r[0]).toLowerCase().trim(),
      pass: String(r[1] || ''),
      role: role,
      name: String(r[3] || ''),
      avatar: String(r[4] || role.charAt(0).toUpperCase())
    });
  }
  return list;
}

function saveUser(data) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var db = getDB();
    var uname = String(data.username || '').toLowerCase().trim();
    var pass = String(data.pass || '');
    var role = String(data.role || 'mahasiswa').toLowerCase().trim();
    var name = String(data.name || uname).trim();
    if (role === 'dosen') name = resolveFullDosenName_(name, uname);
    var avatar = role.charAt(0).toUpperCase();
    if (!uname || !pass) return { ok: false, msg: 'Username dan password wajib diisi' };

    var rows = db.users.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][0]).toLowerCase().trim() === uname) {
        db.users.getRange(i + 1, 1, 1, 5).setValues([[uname, pass, role, name, avatar]]);
        SpreadsheetApp.flush();
        return { ok: true };
      }
    }
    db.users.appendRow([uname, pass, role, name, avatar]);
    SpreadsheetApp.flush();
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

function deleteUser(username) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var db = getDB();
    var key = String(username || '').toLowerCase().trim();
    var rows = db.users.getDataRange().getValues();
    var adminCount = 0;
    var targetRow = -1;
    var targetRole = '';
    for (var i = 1; i < rows.length; i++) {
      if (!rows[i][0]) continue;
      var u = String(rows[i][0]).toLowerCase().trim();
      var r = String(rows[i][2]).toLowerCase().trim();
      if (r === 'admin') adminCount++;
      if (u === key) {
        targetRow = i + 1;
        targetRole = r;
      }
    }
    if (targetRow < 0) return { ok: false, msg: 'Akun tidak ditemukan' };
    if (targetRole === 'admin' && adminCount <= 1) {
      return { ok: false, msg: 'Tidak bisa menghapus satu-satunya Admin' };
    }
    db.users.deleteRow(targetRow);
    SpreadsheetApp.flush();
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

function bulkUpdatePasswords(payload) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var db = getDB();
    var target = String(payload.target || '');
    var mode = String(payload.mode || 'same');
    var rawPass = String(payload.pass || '').trim();
    if (!rawPass) return { ok: false, msg: 'Password baru tidak boleh kosong' };

    var rows = db.users.getDataRange().getValues();
    var indices = [];
    for (var i = 1; i < rows.length; i++) {
      if (!rows[i][0]) continue;
      var role = String(rows[i][2]).toLowerCase().trim();
      if ((target === 'semua_non_admin' && role !== 'admin') || role === target) {
        indices.push({ row: i + 1, uname: String(rows[i][0]).toLowerCase().trim() });
      }
    }
    indices.sort(function (a, b) { return a.uname < b.uname ? -1 : a.uname > b.uname ? 1 : 0; });
    for (var k = 0; k < indices.length; k++) {
      var newPass = mode === 'numbered' ? rawPass + pad2_(k + 1) : rawPass;
      db.users.getRange(indices[k].row, 2).setValue(newPass);
    }
    SpreadsheetApp.flush();
    return { ok: true, count: indices.length };
  } finally {
    lock.releaseLock();
  }
}

function importUsersBatch(items) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var db = getDB();
    var rows = db.users.getDataRange().getValues();
    var existingMap = {};
    for (var i = 1; i < rows.length; i++) {
      if (!rows[i][0]) continue;
      existingMap[String(rows[i][0]).toLowerCase().trim()] = {
        row: i + 1,
        role: String(rows[i][2] || 'mahasiswa').toLowerCase().trim(),
        name: String(rows[i][3] || '')
      };
    }

    var count = 0;
    var toAppend = [];
    for (var j = 0; j < items.length; j++) {
      var item = items[j];
      var uname = String(item.username || '').toLowerCase().trim();
      var pass = String(item.pass || '');
      if (!uname || !pass) continue;
      var ex = existingMap[uname];
      var role = String(item.role || (ex ? ex.role : 'mahasiswa')).toLowerCase().trim();
      var name = String(item.name || (ex ? ex.name : uname.toUpperCase())).trim();
      if (role === 'dosen') name = resolveFullDosenName_(name, uname);
      var avatar = role.charAt(0).toUpperCase();
      if (ex) {
        db.users.getRange(ex.row, 1, 1, 5).setValues([[uname, pass, role, name, avatar]]);
      } else {
        toAppend.push([uname, pass, role, name, avatar]);
      }
      count++;
    }
    if (toAppend.length > 0) {
      db.users.getRange(db.users.getLastRow() + 1, 1, toAppend.length, 5).setValues(toAppend);
    }
    SpreadsheetApp.flush();
    return { ok: true, count: count };
  } finally {
    lock.releaseLock();
  }
}

// ── ALAT ─────────────────────────────────────────────────────
function getAlat() {
  var db = getDB();
  syncStokFromSheet_(db);
  var rows = db.alat.getDataRange().getValues();
  var result = [];
  for (var i = 1; i < rows.length; i++) {
    var r = rows[i];
    if (!r[0]) continue;
    result.push({
      id:       String(r[0]),
      nama:     String(r[1]),
      kategori: String(r[2]),
      emoji:    String(r[3] || '🔧'),
      stok:     Number(r[4]),
      stokAwal: Number(r[5]),
      desc:     String(r[6] || '')
    });
  }
  return result;
}

function tambahAlat(data) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var db = getDB();
    var id = 'ALT-' + new Date().getTime();
    db.alat.appendRow([
      id,
      data.nama,
      data.kategori,
      data.emoji || '🔧',
      Number(data.stok),
      Number(data.stok),
      data.desc || ''
    ]);
    SpreadsheetApp.flush();
    return { ok: true, id: id };
  } finally {
    lock.releaseLock();
  }
}

function hapusAlat(id) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var db = getDB();
    var rows = db.alat.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === String(id)) {
        db.alat.deleteRow(i + 1);
        SpreadsheetApp.flush();
        return { ok: true };
      }
    }
    return { ok: false };
  } finally {
    lock.releaseLock();
  }
}

// ── PEMINJAMAN ALAT ──────────────────────────────────────────
function mapPinjamRow_(r, tz) {
  var jmlBaikRaw = r[17];
  var jmlBaik = (jmlBaikRaw !== '' && jmlBaikRaw !== null && jmlBaikRaw !== undefined) ? Number(jmlBaikRaw) : null;
  return {
    id:               String(r[0]),
    nama:             String(r[1]),
    npm:              String(r[2]),
    prodi:            String(r[3] || ''),
    telp:             String(r[4] || ''),
    alatId:           String(r[5]),
    alatNama:         String(r[6]),
    alatEmoji:        String(r[7] || '🔧'),
    jumlah:           Number(r[8]),
    tglPinjam:        formatSheetDate_(r[9], tz),
    tglKembali:       formatSheetDate_(r[10], tz),
    keterangan:       String(r[11] || ''),
    status:           String(r[12]),
    tglKembaliAktual: formatSheetDate_(r[13], tz),
    createdBy:        String(r[14] || ''),
    createdAt:        String(r[15] || ''),
    kondisiKembali:   String(r[16] || ''),
    jumlahKembali:    (jmlBaik !== null && !isNaN(jmlBaik)) ? jmlBaik : null,
    catatanCek:       String(r[18] || ''),
    dicekOleh:        String(r[19] || '')
  };
}

function getPeminjaman() {
  var db = getDB();
  var tz = Session.getScriptTimeZone();
  var rows = db.pinjam.getDataRange().getValues();
  var result = [];
  for (var i = 1; i < rows.length; i++) {
    var r = rows[i];
    if (!r[0]) continue;
    result.push(mapPinjamRow_(r, tz));
  }
  return result;
}

function ajukanPeminjaman(data) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var db = getDB();
    syncStokFromSheet_(db);
    var alatRows = db.alat.getDataRange().getValues();
    var found = -1;
    for (var i = 1; i < alatRows.length; i++) {
      if (String(alatRows[i][0]) === String(data.alatId)) { found = i; break; }
    }
    if (found < 0) return { ok: false, msg: 'Alat tidak ditemukan' };
    var stokSaat = Number(alatRows[found][4]);
    var jml = Number(data.jumlah);
    if (isNaN(jml) || jml < 1) return { ok: false, msg: 'Jumlah tidak valid' };
    if (stokSaat < jml) return { ok: false, msg: 'Stok tidak mencukupi (tersisa ' + stokSaat + ')' };

    var id = 'PO-' + new Date().getTime();
    var now = new Date().toISOString();
    db.pinjam.appendRow([
      id,
      data.nama,
      data.npm,
      data.prodi || '',
      data.telp || '',
      String(data.alatId),
      data.alatNama,
      data.alatEmoji || '🔧',
      jml,
      data.tglPinjam,
      data.tglKembali,
      data.keterangan || '',
      'dipinjam',
      '',
      data.createdBy || '',
      now,
      '', '', '', ''
    ]);
    syncStokFromSheet_(db);
    SpreadsheetApp.flush();
    return { ok: true, id: id };
  } finally {
    lock.releaseLock();
  }
}

function getUserRoleByUsername_(db, username) {
  var key = String(username || '').toLowerCase().trim();
  if (!key) return '';
  var uRows = db.users.getDataRange().getValues();
  for (var i = 1; i < uRows.length; i++) {
    if (String(uRows[i][0]).toLowerCase().trim() === key) {
      return String(uRows[i][2] || 'mahasiswa').toLowerCase().trim();
    }
  }
  return '';
}

// Non-admin mengajukan pengembalian -> status menjadi 'menunggu_cek' sampai Admin mengecek alat.
function prosesKembali(id, actorUsername) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var db = getDB();
    var tz = Session.getScriptTimeZone();
    var actorKey = String(actorUsername || '').toLowerCase().trim();
    var actorRole = getUserRoleByUsername_(db, actorKey);
    if (actorRole === 'admin') {
      return { ok: false, msg: 'Admin harus mengecek kondisi alat (Sesuai / Ada Kekurangan) melalui tombol Cek & Kembalikan.' };
    }
    var rows = db.pinjam.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) !== String(id)) continue;
      var ownerKey = String(rows[i][14] || '').toLowerCase().trim();
      if (!actorKey || ownerKey !== actorKey) {
        return { ok: false, msg: 'Anda tidak berhak mengajukan pengembalian peminjaman milik pengguna lain!' };
      }
      var curStatus = String(rows[i][12]).trim();
      if (curStatus === 'menunggu_cek') {
        return { ok: false, msg: 'Pengembalian alat ini sudah diajukan dan sedang menunggu pengecekan Admin.' };
      }
      if (curStatus !== 'dipinjam') {
        return { ok: false, msg: 'Peminjaman ini sudah dikembalikan sebelumnya.' };
      }
      var today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
      db.pinjam.getRange(i + 1, 13).setValue('menunggu_cek');
      db.pinjam.getRange(i + 1, 14).setValue(today);
      db.pinjam.getRange(i + 1, 17).setValue('menunggu_cek');
      syncStokFromSheet_(db);
      SpreadsheetApp.flush();
      return { ok: true, status: 'menunggu_cek' };
    }
    return { ok: false, msg: 'Data peminjaman tidak ditemukan' };
  } finally {
    lock.releaseLock();
  }
}

// Khusus Admin: verifikasi alat yang dikembalikan (Sesuai atau Ada Kekurangan).
function verifikasiKembali(id, payload, actorUsername) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var db = getDB();
    var tz = Session.getScriptTimeZone();
    var actorKey = String(actorUsername || '').toLowerCase().trim();
    var actorRole = getUserRoleByUsername_(db, actorKey);
    if (actorRole !== 'admin') {
      return { ok: false, msg: 'Hanya Admin yang dapat mengecek dan memverifikasi pengembalian alat!' };
    }

    payload = payload || {};
    var kondisi = String(payload.kondisi || '').toLowerCase().trim();
    if (kondisi !== 'sesuai' && kondisi !== 'ada_kekurangan') {
      return { ok: false, msg: 'Pilih hasil pengecekan: Sesuai atau Ada Kekurangan.' };
    }
    var catatan = String(payload.catatan || '').trim();
    if (kondisi === 'ada_kekurangan' && !catatan) {
      return { ok: false, msg: 'Catatan kekurangan / kerusakan wajib diisi!' };
    }

    var rows = db.pinjam.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) !== String(id)) continue;
      var curStatus = String(rows[i][12]).trim();
      if (curStatus !== 'dipinjam' && curStatus !== 'menunggu_cek') {
        return { ok: false, msg: 'Peminjaman ini sudah selesai diverifikasi sebelumnya.' };
      }

      var jmlPinjam = Number(rows[i][8]) || 0;
      var jmlBaik = (kondisi === 'sesuai') ? jmlPinjam : Number(payload.jumlahKembali);
      if (isNaN(jmlBaik) || jmlBaik < 0 || jmlBaik > jmlPinjam) {
        return { ok: false, msg: 'Jumlah alat kembali (baik) harus antara 0 dan ' + jmlPinjam + '.' };
      }

      var today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
      var rencana = formatSheetDate_(rows[i][10], tz);
      var status = (rencana && rencana < today) ? 'terlambat' : 'dikembalikan';

      db.pinjam.getRange(i + 1, 13, 1, 2).setValues([[status, today]]);
      db.pinjam.getRange(i + 1, 17, 1, 4).setValues([[kondisi, jmlBaik, catatan, actorKey]]);
      syncStokFromSheet_(db);
      SpreadsheetApp.flush();
      return { ok: true, status: status, kondisi: kondisi, jumlahKembali: jmlBaik };
    }
    return { ok: false, msg: 'Data peminjaman tidak ditemukan' };
  } finally {
    lock.releaseLock();
  }
}

function hapusPeminjaman(id) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var db = getDB();
    var rows = db.pinjam.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === String(id)) {
        db.pinjam.deleteRow(i + 1);
        syncStokFromSheet_(db);
        SpreadsheetApp.flush();
        return { ok: true };
      }
    }
    return { ok: false };
  } finally {
    lock.releaseLock();
  }
}

// ── BUKU: SKRIPSI, TESIS, LAPORAN KASUS, SARI PUSTAKA ────────
function saveBuku(data, actorUsername) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var db = getDB();
    var actorRole = getUserRoleByUsername_(db, actorUsername);
    if (actorRole !== 'admin') {
      return { ok: false, msg: 'Hanya Admin yang dapat menambahkan atau mengubah daftar buku!' };
    }
    var jenis = String(data.jenis || '').trim();
    var judul = String(data.judul || '').trim();
    var penulis = String(data.penulis || '').trim();
    var tahun = String(data.tahun || '').trim();
    var stokAwal = Number(data.stokAwal);
    var ket = String(data.keterangan || '').trim();
    var editId = String(data.id || '').trim();

    if (JENIS_BUKU_LIST_.indexOf(jenis) < 0) {
      return { ok: false, msg: 'Pilih jenis buku: Buku Skripsi, Buku Tesis, Buku Laporan Kasus, atau Buku Sari Pustaka.' };
    }
    if (!judul) return { ok: false, msg: 'Judul buku wajib diisi!' };
    if (isNaN(stokAwal) || stokAwal < 1) return { ok: false, msg: 'Jumlah stok minimal 1.' };

    if (editId) {
      var rows = db.buku.getDataRange().getValues();
      for (var i = 1; i < rows.length; i++) {
        if (String(rows[i][0]) === editId) {
          db.buku.getRange(i + 1, 2, 1, 7).setValues([[
            jenis, judul, penulis, tahun, stokAwal, stokAwal, ket
          ]]);
          syncStokBukuFromSheet_(db);
          SpreadsheetApp.flush();
          return { ok: true, id: editId };
        }
      }
      return { ok: false, msg: 'Data buku tidak ditemukan.' };
    }

    var id = 'BK-' + new Date().getTime();
    db.buku.appendRow([
      id, jenis, judul, penulis, tahun, stokAwal, stokAwal, ket,
      String(actorUsername || '').toLowerCase().trim(), new Date().toISOString()
    ]);
    SpreadsheetApp.flush();
    return { ok: true, id: id };
  } finally {
    lock.releaseLock();
  }
}

function hapusBuku(id, actorUsername) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var db = getDB();
    var actorRole = getUserRoleByUsername_(db, actorUsername);
    if (actorRole !== 'admin') {
      return { ok: false, msg: 'Hanya Admin yang dapat menghapus buku!' };
    }
    var rows = db.buku.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === String(id)) {
        db.buku.deleteRow(i + 1);
        SpreadsheetApp.flush();
        return { ok: true };
      }
    }
    return { ok: false, msg: 'Buku tidak ditemukan.' };
  } finally {
    lock.releaseLock();
  }
}

function ajukanPeminjamanBuku(data) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var db = getDB();
    syncStokBukuFromSheet_(db);
    var namaPeminjam = String(data.namaPeminjam || '').trim();
    var bukuId = String(data.bukuId || '').trim();
    var tglPinjam = String(data.tglPinjam || '').trim();
    var tglKembali = String(data.tglKembali || '').trim();

    if (!namaPeminjam || !bukuId || !tglPinjam || !tglKembali) {
      return { ok: false, msg: 'Nama peminjam, buku, tanggal peminjaman, dan tanggal pengembalian wajib diisi!' };
    }
    if (tglKembali < tglPinjam) {
      return { ok: false, msg: 'Tanggal pengembalian tidak boleh sebelum tanggal peminjaman!' };
    }

    var bukuRows = db.buku.getDataRange().getValues();
    var found = -1;
    for (var i = 1; i < bukuRows.length; i++) {
      if (String(bukuRows[i][0]) === bukuId) { found = i; break; }
    }
    if (found < 0) return { ok: false, msg: 'Buku tidak ditemukan di daftar.' };
    var stokSaat = Number(bukuRows[found][5]);
    if (stokSaat < 1) return { ok: false, msg: 'Stok buku ini sedang habis / semua dipinjam.' };

    var id = 'PB-' + new Date().getTime();
    db.pinjamBuku.appendRow([
      id,
      namaPeminjam,
      bukuId,
      String(bukuRows[found][1] || ''),
      String(bukuRows[found][2] || ''),
      tglPinjam,
      tglKembali,
      'dipinjam',
      '',
      String(data.createdBy || '').toLowerCase().trim(),
      new Date().toISOString()
    ]);
    syncStokBukuFromSheet_(db);
    SpreadsheetApp.flush();
    return { ok: true, id: id };
  } finally {
    lock.releaseLock();
  }
}

function prosesKembaliBuku(id, actorUsername) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var db = getDB();
    var tz = Session.getScriptTimeZone();
    var actorKey = String(actorUsername || '').toLowerCase().trim();
    var actorRole = getUserRoleByUsername_(db, actorKey);
    var rows = db.pinjamBuku.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) !== String(id)) continue;
      var ownerKey = String(rows[i][9] || '').toLowerCase().trim();
      if (actorRole !== 'admin' && (!actorKey || ownerKey !== actorKey)) {
        return { ok: false, msg: 'Anda tidak berhak mengembalikan peminjaman buku milik pengguna lain!' };
      }
      if (String(rows[i][7]).trim() !== 'dipinjam') {
        return { ok: false, msg: 'Buku ini sudah dikembalikan sebelumnya.' };
      }
      var today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
      var rencana = formatSheetDate_(rows[i][6], tz);
      var status = (rencana && rencana < today) ? 'terlambat' : 'dikembalikan';
      db.pinjamBuku.getRange(i + 1, 8).setValue(status);
      db.pinjamBuku.getRange(i + 1, 9).setValue(today);
      syncStokBukuFromSheet_(db);
      SpreadsheetApp.flush();
      return { ok: true, status: status };
    }
    return { ok: false, msg: 'Data peminjaman buku tidak ditemukan.' };
  } finally {
    lock.releaseLock();
  }
}

function hapusPeminjamanBuku(id, actorUsername) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var db = getDB();
    var actorRole = getUserRoleByUsername_(db, actorUsername);
    if (actorRole !== 'admin') {
      return { ok: false, msg: 'Hanya Admin yang dapat menghapus data peminjaman buku!' };
    }
    var rows = db.pinjamBuku.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === String(id)) {
        db.pinjamBuku.deleteRow(i + 1);
        syncStokBukuFromSheet_(db);
        SpreadsheetApp.flush();
        return { ok: true };
      }
    }
    return { ok: false, msg: 'Data tidak ditemukan.' };
  } finally {
    lock.releaseLock();
  }
}

// ── MODEL KASUS STUDI ────────────────────────────────────────
function saveModelKasus(data, actorUsername) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var db = getDB();
    var actorRole = getUserRoleByUsername_(db, actorUsername);
    if (actorRole !== 'admin') {
      return { ok: false, msg: 'Hanya Admin yang dapat menambahkan atau mengubah daftar model kasus studi!' };
    }
    var kode = String(data.kode || '').trim();
    var detail = String(data.detail || '').trim();
    var kategori = String(data.kategori || '').trim();
    var stokAwal = Number(data.stokAwal);
    var ket = String(data.keterangan || '').trim();
    var editId = String(data.id || '').trim();
    var jenjang = String(data.jenjang || '').trim();
    var pemilik = String(data.pemilik || '').trim();

    if (jenjang !== 'S1' && jenjang !== 'Spesialis') return { ok: false, msg: 'Pilih kategori kasus: S1 atau Spesialis.' };
    if (!pemilik) return { ok: false, msg: 'Nama pemilik model kasus studi wajib diisi!' };
    if (!detail) return { ok: false, msg: 'Detail model kasus wajib diisi!' };
    if (isNaN(stokAwal) || stokAwal < 1) return { ok: false, msg: 'Jumlah stok minimal 1.' };

    if (editId) {
      var rows = db.model.getDataRange().getValues();
      for (var i = 1; i < rows.length; i++) {
        if (String(rows[i][0]) === editId) {
          db.model.getRange(i + 1, 2, 1, 6).setValues([[
            kode, detail, kategori, stokAwal, stokAwal, ket
          ]]);
          db.model.getRange(i + 1, 10, 1, 2).setValues([[jenjang, pemilik]]);
          syncStokModelFromSheet_(db);
          SpreadsheetApp.flush();
          return { ok: true, id: editId };
        }
      }
      return { ok: false, msg: 'Data model kasus tidak ditemukan.' };
    }

    var id = 'MD-' + new Date().getTime();
    db.model.appendRow([
      id, kode || id, detail, kategori, stokAwal, stokAwal, ket,
      String(actorUsername || '').toLowerCase().trim(), new Date().toISOString(), jenjang, pemilik
    ]);
    SpreadsheetApp.flush();
    return { ok: true, id: id };
  } finally {
    lock.releaseLock();
  }
}

function hapusModelKasus(id, actorUsername) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var db = getDB();
    var actorRole = getUserRoleByUsername_(db, actorUsername);
    if (actorRole !== 'admin') {
      return { ok: false, msg: 'Hanya Admin yang dapat menghapus model kasus studi!' };
    }
    var rows = db.model.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === String(id)) {
        db.model.deleteRow(i + 1);
        SpreadsheetApp.flush();
        return { ok: true };
      }
    }
    return { ok: false, msg: 'Model kasus tidak ditemukan.' };
  } finally {
    lock.releaseLock();
  }
}

function ajukanPeminjamanModel(data) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var db = getDB();
    syncStokModelFromSheet_(db);
    var namaPeminjam = String(data.namaPeminjam || '').trim();
    var modelId = String(data.modelId || '').trim();
    var keperluan = String(data.keperluan || '').trim();
    var tglPinjam = String(data.tglPinjam || '').trim();
    var tglKembali = String(data.tglKembali || '').trim();

    if (!namaPeminjam || !modelId || !keperluan || !tglPinjam || !tglKembali) {
      return { ok: false, msg: 'Nama peminjam, detail model kasus, keperluan, tanggal peminjaman, dan tanggal pengembalian wajib diisi!' };
    }
    if (tglKembali < tglPinjam) {
      return { ok: false, msg: 'Tanggal pengembalian tidak boleh sebelum tanggal peminjaman!' };
    }

    var modelRows = db.model.getDataRange().getValues();
    var found = -1;
    for (var i = 1; i < modelRows.length; i++) {
      if (String(modelRows[i][0]) === modelId) { found = i; break; }
    }
    if (found < 0) return { ok: false, msg: 'Model kasus studi tidak ditemukan di daftar.' };
    var stokSaat = Number(modelRows[found][4]);
    if (stokSaat < 1) return { ok: false, msg: 'Stok model kasus studi ini sedang habis / semua dipinjam.' };

    var kode = String(modelRows[found][1] || '').trim();
    var detail = String(modelRows[found][2] || '').trim();
    var labelDetail = (kode && kode !== modelId) ? '[' + kode + '] ' + detail : detail;
    var jenjang = String(modelRows[found][9] || '').trim();
    if (jenjang) labelDetail = jenjang + ' - ' + labelDetail;
    var pemilik = String(modelRows[found][10] || '').trim();

    var id = 'PM-' + new Date().getTime();
    db.pinjamModel.appendRow([
      id,
      namaPeminjam,
      modelId,
      labelDetail,
      keperluan,
      tglPinjam,
      tglKembali,
      'dipinjam',
      '',
      String(data.createdBy || '').toLowerCase().trim(),
      new Date().toISOString(),
      pemilik
    ]);
    syncStokModelFromSheet_(db);
    SpreadsheetApp.flush();
    return { ok: true, id: id };
  } finally {
    lock.releaseLock();
  }
}

function prosesKembaliModel(id, actorUsername) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var db = getDB();
    var tz = Session.getScriptTimeZone();
    var actorKey = String(actorUsername || '').toLowerCase().trim();
    var actorRole = getUserRoleByUsername_(db, actorKey);
    var rows = db.pinjamModel.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) !== String(id)) continue;
      var ownerKey = String(rows[i][9] || '').toLowerCase().trim();
      if (actorRole !== 'admin' && (!actorKey || ownerKey !== actorKey)) {
        return { ok: false, msg: 'Anda tidak berhak mengembalikan peminjaman model kasus milik pengguna lain!' };
      }
      if (String(rows[i][7]).trim() !== 'dipinjam') {
        return { ok: false, msg: 'Model kasus ini sudah dikembalikan sebelumnya.' };
      }
      var today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
      var rencana = formatSheetDate_(rows[i][6], tz);
      var status = (rencana && rencana < today) ? 'terlambat' : 'dikembalikan';
      db.pinjamModel.getRange(i + 1, 8).setValue(status);
      db.pinjamModel.getRange(i + 1, 9).setValue(today);
      syncStokModelFromSheet_(db);
      SpreadsheetApp.flush();
      return { ok: true, status: status };
    }
    return { ok: false, msg: 'Data peminjaman model kasus tidak ditemukan.' };
  } finally {
    lock.releaseLock();
  }
}

function hapusPeminjamanModel(id, actorUsername) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var db = getDB();
    var actorRole = getUserRoleByUsername_(db, actorUsername);
    if (actorRole !== 'admin') {
      return { ok: false, msg: 'Hanya Admin yang dapat menghapus data peminjaman model kasus!' };
    }
    var rows = db.pinjamModel.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === String(id)) {
        db.pinjamModel.deleteRow(i + 1);
        syncStokModelFromSheet_(db);
        SpreadsheetApp.flush();
        return { ok: true };
      }
    }
    return { ok: false, msg: 'Data tidak ditemukan.' };
  } finally {
    lock.releaseLock();
  }
}

// ── PENDAFTARAN UJIAN ────────────────────────────────────────
function getUjian() {
  var db = getDB();
  var tz = Session.getScriptTimeZone();
  var rows = db.ujian.getDataRange().getValues();
  var result = [];
  for (var i = 1; i < rows.length; i++) {
    var r = rows[i];
    if (!r[0]) continue;
    result.push({
      id:                  String(r[0]),
      jenisUjian:          String(r[1] || ''),
      namaMahasiswa:       String(r[2] || ''),
      npm:                 String(r[3] || ''),
      judulPenelitian:     String(r[4] || ''),
      ketuaPenguji:        String(r[5] || ''),
      anggotaPenguji1:     String(r[6] || ''),
      anggotaPenguji2:     String(r[7] || ''),
      pengujiOpsional:     String(r[8] || ''),
      pembimbing1:         String(r[9] || ''),
      pembimbing2:         String(r[10] || ''),
      pembimbing3Opsional: String(r[11] || ''),
      status:              String(r[12] || 'terdaftar'),
      createdBy:           String(r[13] || ''),
      createdAt:           formatSheetDate_(r[14], tz) || String(r[14] || ''),
      tglUjian:            formatSheetDate_(r[15], tz),
      jamUjian:            String(r[16] || '')
    });
  }
  return result;
}

function ajukanUjian(data) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var db = getDB();
    if (!data.jenisUjian || !data.namaMahasiswa || !data.npm || !data.judulPenelitian) {
      return { ok: false, msg: 'Jenis ujian, nama mahasiswa, NPM, dan judul penelitian wajib diisi!' };
    }
    var id = 'UJ-' + new Date().getTime();
    var now = new Date().toISOString();
    db.ujian.appendRow([
      id,
      String(data.jenisUjian),
      String(data.namaMahasiswa),
      String(data.npm),
      String(data.judulPenelitian),
      String(data.ketuaPenguji || ''),
      String(data.anggotaPenguji1 || ''),
      String(data.anggotaPenguji2 || ''),
      String(data.pengujiOpsional || ''),
      String(data.pembimbing1 || ''),
      String(data.pembimbing2 || ''),
      String(data.pembimbing3Opsional || ''),
      'terdaftar',
      String(data.createdBy || ''),
      now,
      String(data.tglUjian || ''),
      String(data.jamUjian || '')
    ]);
    SpreadsheetApp.flush();
    return { ok: true, id: id };
  } finally {
    lock.releaseLock();
  }
}

function updateStatusUjian(id, status) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var db = getDB();
    var rows = db.ujian.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === String(id)) {
        db.ujian.getRange(i + 1, 13).setValue(String(status));
        SpreadsheetApp.flush();
        return { ok: true };
      }
    }
    return { ok: false, msg: 'Data ujian tidak ditemukan' };
  } finally {
    lock.releaseLock();
  }
}

function hapusUjian(id) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var db = getDB();
    var rows = db.ujian.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === String(id)) {
        db.ujian.deleteRow(i + 1);
        SpreadsheetApp.flush();
        return { ok: true };
      }
    }
    return { ok: false };
  } finally {
    lock.releaseLock();
  }
}


// ── COMBINED INITIAL FETCH (1x openById, zero duplicate reads) ─
function buildInitialPayload_(db) {
  var tz = Session.getScriptTimeZone();
  var alatRows = db.alat.getDataRange().getValues();
  var pRows = db.pinjam.getDataRange().getValues();
  syncStokFromSheet_(db, pRows, alatRows);

  var alat = [];
  for (var i = 1; i < alatRows.length; i++) {
    var r = alatRows[i];
    if (!r[0]) continue;
    alat.push({
      id: String(r[0]), nama: String(r[1]), kategori: String(r[2]),
      emoji: String(r[3] || '🔧'), stok: Number(r[4]), stokAwal: Number(r[5]), desc: String(r[6] || '')
    });
  }

  var peminjaman = [];
  for (var j = 1; j < pRows.length; j++) {
    var pr = pRows[j];
    if (!pr[0]) continue;
    peminjaman.push(mapPinjamRow_(pr, tz));
  }

  var uRows = db.ujian.getDataRange().getValues();
  var ujian = [];
  for (var k = 1; k < uRows.length; k++) {
    var ur = uRows[k];
    if (!ur[0]) continue;
    ujian.push({
      id: String(ur[0]), jenisUjian: String(ur[1] || ''), namaMahasiswa: String(ur[2] || ''),
      npm: String(ur[3] || ''), judulPenelitian: String(ur[4] || ''),
      ketuaPenguji: String(ur[5] || ''), anggotaPenguji1: String(ur[6] || ''),
      anggotaPenguji2: String(ur[7] || ''), pengujiOpsional: String(ur[8] || ''),
      pembimbing1: String(ur[9] || ''), pembimbing2: String(ur[10] || ''),
      pembimbing3Opsional: String(ur[11] || ''), status: String(ur[12] || 'terdaftar'),
      createdBy: String(ur[13] || ''), createdAt: formatSheetDate_(ur[14], tz) || String(ur[14] || ''),
      tglUjian: formatSheetDate_(ur[15], tz), jamUjian: String(ur[16] || '')
    });
  }

  var bukuRows = db.buku.getDataRange().getValues();
  var pbRows = db.pinjamBuku.getDataRange().getValues();
  syncStokBukuFromSheet_(db, pbRows, bukuRows);

  var buku = [];
  for (var b = 1; b < bukuRows.length; b++) {
    var br = bukuRows[b];
    if (!br[0]) continue;
    buku.push({
      id: String(br[0]),
      jenis: String(br[1] || ''),
      judul: String(br[2] || ''),
      penulis: String(br[3] || ''),
      tahun: String(br[4] || ''),
      stok: Number(br[5]),
      stokAwal: Number(br[6]),
      keterangan: String(br[7] || '')
    });
  }

  var pinjamBuku = [];
  for (var pb = 1; pb < pbRows.length; pb++) {
    var pbr = pbRows[pb];
    if (!pbr[0]) continue;
    pinjamBuku.push({
      id: String(pbr[0]),
      namaPeminjam: String(pbr[1] || ''),
      bukuId: String(pbr[2] || ''),
      jenisBuku: String(pbr[3] || ''),
      judulBuku: String(pbr[4] || ''),
      tglPinjam: formatSheetDate_(pbr[5], tz),
      tglKembali: formatSheetDate_(pbr[6], tz),
      status: String(pbr[7] || 'dipinjam'),
      tglKembaliAktual: formatSheetDate_(pbr[8], tz),
      createdBy: String(pbr[9] || ''),
      createdAt: formatSheetDate_(pbr[10], tz)
    });
  }

  var modelRows = db.model.getDataRange().getValues();
  var pmRows = db.pinjamModel.getDataRange().getValues();
  syncStokModelFromSheet_(db, pmRows, modelRows);

  var modelKasus = [];
  for (var m = 1; m < modelRows.length; m++) {
    var mr = modelRows[m];
    if (!mr[0]) continue;
    modelKasus.push({
      id: String(mr[0]),
      kode: String(mr[1] || ''),
      detail: String(mr[2] || ''),
      kategori: String(mr[3] || ''),
      stok: Number(mr[4]),
      stokAwal: Number(mr[5]),
      keterangan: String(mr[6] || ''),
      jenjang: String(mr[9] || ''),
      pemilik: String(mr[10] || '')
    });
  }

  var pinjamModel = [];
  for (var pm = 1; pm < pmRows.length; pm++) {
    var pmr = pmRows[pm];
    if (!pmr[0]) continue;
    pinjamModel.push({
      id: String(pmr[0]),
      namaPeminjam: String(pmr[1] || ''),
      modelId: String(pmr[2] || ''),
      detailModel: String(pmr[3] || ''),
      keperluan: String(pmr[4] || ''),
      tglPinjam: formatSheetDate_(pmr[5], tz),
      tglKembali: formatSheetDate_(pmr[6], tz),
      status: String(pmr[7] || 'dipinjam'),
      tglKembaliAktual: formatSheetDate_(pmr[8], tz),
      createdBy: String(pmr[9] || ''),
      createdAt: formatSheetDate_(pmr[10], tz),
      pemilik: String(pmr[11] || '')
    });
  }

  return {
    alat: alat,
    peminjaman: peminjaman,
    ujian: ujian,
    buku: buku,
    pinjamBuku: pinjamBuku,
    modelKasus: modelKasus,
    pinjamModel: pinjamModel
  };
}

function getInitialData() {
  return buildInitialPayload_(getDB());
}

function loginAndLoad(username, password, expectedRole) {
  var db = getDB();
  var key = username ? String(username).toLowerCase().trim() : '';
  var pass = password !== undefined && password !== null ? String(password) : '';
  var wantRole = expectedRole ? String(expectedRole).toLowerCase().trim() : '';
  var rows = db.users.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    var r = rows[i];
    if (!r[0]) continue;
    if (String(r[0]).toLowerCase().trim() === key && String(r[1]) === pass) {
      var role = String(r[2] || 'mahasiswa').toLowerCase().trim();
      if (wantRole && role !== wantRole) {
        return {
          ok: false,
          msg: 'Akun ini terdaftar sebagai ' + role.toUpperCase() + ', bukan ' + wantRole.toUpperCase() + '!'
        };
      }
      var name = String(r[3] || key);
      if (role === 'dosen') name = resolveFullDosenName_(name, key);
      var user = {
        username: key,
        role: role,
        name: name,
        avatar: String(r[4] || role.charAt(0).toUpperCase())
      };
      return { ok: true, user: user, data: buildInitialPayload_(db) };
    }
  }
  return { ok: false, msg: 'Username atau password salah!' };
}

function restoreAndLoad(username) {
  var db = getDB();
  var key = username ? String(username).toLowerCase().trim() : '';
  if (!key) return { ok: false };
  var rows = db.users.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    var r = rows[i];
    if (!r[0]) continue;
    if (String(r[0]).toLowerCase().trim() === key) {
      var role = String(r[2] || 'mahasiswa').toLowerCase().trim();
      var name = String(r[3] || key);
      if (role === 'dosen') name = resolveFullDosenName_(name, key);
      var user = {
        username: key,
        role: role,
        name: name,
        avatar: String(r[4] || role.charAt(0).toUpperCase())
      };
      return { ok: true, user: user, data: buildInitialPayload_(db) };
    }
  }
  return { ok: false };
}


// ============================================================
//  FITUR BARU 1: LAPORAN PENGAMBILAN IJAZAH (bukti publikasi jurnal + persetujuan dosen)
// ============================================================
var IJAZAH_SHEET_ = 'LaporanIjazah';
var IJAZAH_HEADERS_ = [
  'ID', 'Nama Mahasiswa', 'NPM', 'Program Studi', 'Telepon',
  'Judul Artikel', 'Nama Jurnal', 'Jenis Jurnal', 'Peringkat', 'Hasil Review',
  'Bukti Submit Artikel', 'Bukti Submit Diterima/Direvisi', 'Bukti Tanggapan Reviewer 1 & 2',
  'Bukti Perbaikan Reviewer 1 & 2', 'Bukti Artikel Diterima',
  'Rencana Pengambilan Ijazah', 'Catatan Mahasiswa',
  'Username Dosen', 'Nama Dosen', 'Status', 'Catatan Dosen', 'Tgl Keputusan',
  'Dibuat Oleh', 'Dibuat Pada'
];
var JENIS_JURNAL_ = {
  'Internasional': ['Q1', 'Q2', 'Q3'],
  'Nasional': ['Sinta 1', 'Sinta 2', 'Sinta 3']
};

function ensureIjazahSheet_(ss) {
  var sh = ss.getSheetByName(IJAZAH_SHEET_);
  if (!sh) {
    sh = ss.insertSheet(IJAZAH_SHEET_);
    sh.getRange(1, 1, 1, IJAZAH_HEADERS_.length).setValues([IJAZAH_HEADERS_])
      .setBackground('#0F3186').setFontColor('#FFFFFF').setFontWeight('bold');
    sh.setFrozenRows(1);
    [3, 5, 16, 22, 24].forEach(function (c) { sh.getRange(1, c, sh.getMaxRows(), 1).setNumberFormat('@'); });
    sh.autoResizeColumns(1, IJAZAH_HEADERS_.length);
    SpreadsheetApp.flush();
  }
  return sh;
}

function getUserInfo_(db, username) {
  var key = String(username || '').toLowerCase().trim();
  if (!key) return null;
  var rows = db.users.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).toLowerCase().trim() === key) {
      var role = String(rows[i][2] || 'mahasiswa').toLowerCase().trim();
      var name = String(rows[i][3] || key);
      if (role === 'dosen') name = resolveFullDosenName_(name, key);
      return {
        username: key,
        role: role,
        name: name
      };
    }
  }
  return null;
}

function getDaftarDosen() {
  var db = getDB();
  var rows = db.users.getDataRange().getValues();
  var list = [];
  for (var i = 1; i < rows.length; i++) {
    if (!rows[i][0]) continue;
    if (String(rows[i][2] || '').toLowerCase().trim() !== 'dosen') continue;
    var uname = String(rows[i][0]).toLowerCase().trim();
    var fullName = resolveFullDosenName_(rows[i][3], uname);
    list.push({
      username: uname,
      name: fullName
    });
  }
  list.sort(function (a, b) { return a.name < b.name ? -1 : a.name > b.name ? 1 : 0; });
  return list;
}

function getIjazah(actorUsername) {
  var db = getDB();
  var actor = getUserInfo_(db, actorUsername);
  if (!actor) return [];
  var tz = Session.getScriptTimeZone();
  var sh = ensureIjazahSheet_(db.ss);
  var rows = sh.getDataRange().getValues();
  var result = [];
  for (var i = 1; i < rows.length; i++) {
    var r = rows[i];
    if (!r[0]) continue;
    var dosenUser = String(r[17] || '').toLowerCase().trim();
    var owner = String(r[22] || '').toLowerCase().trim();
    if (actor.role === 'dosen' && dosenUser !== actor.username) continue;
    if (actor.role === 'mahasiswa' && owner !== actor.username) continue;
    result.push({
      id:             String(r[0]),
      namaMahasiswa:  String(r[1] || ''),
      npm:            String(r[2] || ''),
      prodi:          String(r[3] || ''),
      telp:           String(r[4] || ''),
      judul:          String(r[5] || ''),
      namaJurnal:     String(r[6] || ''),
      jenisJurnal:    String(r[7] || ''),
      peringkat:      String(r[8] || ''),
      hasilReview:    String(r[9] || ''),
      buktiSubmit:    String(r[10] || ''),
      buktiRespons:   String(r[11] || ''),
      buktiReviewer:  String(r[12] || ''),
      buktiPerbaikan: String(r[13] || ''),
      buktiDiterima:  String(r[14] || ''),
      tglAmbil:       formatSheetDate_(r[15], tz),
      catatanMhs:     String(r[16] || ''),
      dosenUsername:  dosenUser,
      dosenNama:      resolveFullDosenName_(r[18], dosenUser),
      status:         String(r[19] || 'menunggu'),
      catatanDosen:   String(r[20] || ''),
      tglKeputusan:   formatSheetDate_(r[21], tz),
      createdBy:      owner,
      createdAt:      formatSheetDate_(r[23], tz)
    });
  }
  return result;
}

function validasiIjazah_(data) {
  function t(k) { return String(data[k] === undefined || data[k] === null ? '' : data[k]).trim(); }
  var d = {
    namaMahasiswa: t('namaMahasiswa'), npm: t('npm'), prodi: t('prodi'), telp: t('telp'),
    judul: t('judul'), namaJurnal: t('namaJurnal'), jenisJurnal: t('jenisJurnal'),
    peringkat: t('peringkat'), hasilReview: t('hasilReview'),
    buktiSubmit: t('buktiSubmit'), buktiRespons: t('buktiRespons'), buktiReviewer: t('buktiReviewer'),
    buktiPerbaikan: t('buktiPerbaikan'), buktiDiterima: t('buktiDiterima'),
    tglAmbil: t('tglAmbil'), catatanMhs: t('catatanMhs'), dosenUsername: t('dosenUsername')
  };
  if (!d.namaMahasiswa || !d.npm || !d.prodi || !d.judul || !d.namaJurnal || !d.tglAmbil || !d.dosenUsername) {
    return { ok: false, msg: 'Nama, NPM, program studi, judul artikel, nama jurnal, rencana pengambilan, dan dosen wajib diisi!' };
  }
  if (!JENIS_JURNAL_[d.jenisJurnal] || JENIS_JURNAL_[d.jenisJurnal].indexOf(d.peringkat) < 0) {
    return { ok: false, msg: 'Jenis jurnal dan peringkat tidak sesuai (Internasional: Q1-Q3, Nasional: Sinta 1-3).' };
  }
  if (d.hasilReview !== 'Diterima' && d.hasilReview !== 'Direvisi') {
    return { ok: false, msg: 'Hasil review harus Diterima atau Direvisi.' };
  }
  if (!d.buktiSubmit || !d.buktiRespons || !d.buktiReviewer || !d.buktiDiterima) {
    return { ok: false, msg: 'Bukti submit, bukti diterima/direvisi, bukti tanggapan reviewer, dan bukti artikel diterima wajib diisi!' };
  }
  if (d.hasilReview === 'Direvisi' && !d.buktiPerbaikan) {
    return { ok: false, msg: 'Karena artikel direvisi, bukti perbaikan reviewer 1 dan 2 wajib diisi.' };
  }
  var linkKeys = ['buktiSubmit', 'buktiRespons', 'buktiReviewer', 'buktiPerbaikan', 'buktiDiterima'];
  for (var i = 0; i < linkKeys.length; i++) {
    var v = d[linkKeys[i]];
    if (v && !/^https?:\/\//i.test(v)) {
      return { ok: false, msg: 'Semua link bukti harus diawali http:// atau https://' };
    }
  }
  return { ok: true, d: d };
}

function ajukanIjazah(data) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var db = getDB();
    var actor = getUserInfo_(db, data.createdBy);
    if (!actor || (actor.role !== 'mahasiswa' && actor.role !== 'admin')) {
      return { ok: false, msg: 'Hanya mahasiswa yang dapat mengajukan laporan ijazah.' };
    }
    var v = validasiIjazah_(data);
    if (!v.ok) return v;
    var d = v.d;
    var dosen = getUserInfo_(db, d.dosenUsername);
    if (!dosen || dosen.role !== 'dosen') {
      return { ok: false, msg: 'Dosen yang dipilih tidak valid.' };
    }
    var sh = ensureIjazahSheet_(db.ss);
    var id = 'IJ-' + new Date().getTime();
    sh.appendRow([
      id, d.namaMahasiswa, d.npm, d.prodi, d.telp,
      d.judul, d.namaJurnal, d.jenisJurnal, d.peringkat, d.hasilReview,
      d.buktiSubmit, d.buktiRespons, d.buktiReviewer, d.buktiPerbaikan, d.buktiDiterima,
      d.tglAmbil, d.catatanMhs,
      dosen.username, resolveFullDosenName_(dosen.name, dosen.username), 'menunggu', '', '',
      actor.username, new Date().toISOString()
    ]);
    SpreadsheetApp.flush();
    return { ok: true, id: id };
  } finally {
    lock.releaseLock();
  }
}

function perbaruiIjazah(id, data, actorUsername) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var db = getDB();
    var actor = getUserInfo_(db, actorUsername);
    if (!actor) return { ok: false, msg: 'Akun tidak dikenal.' };
    var v = validasiIjazah_(data);
    if (!v.ok) return v;
    var d = v.d;
    var dosen = getUserInfo_(db, d.dosenUsername);
    if (!dosen || dosen.role !== 'dosen') {
      return { ok: false, msg: 'Dosen yang dipilih tidak valid.' };
    }
    var sh = ensureIjazahSheet_(db.ss);
    var rows = sh.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) !== String(id)) continue;
      var owner = String(rows[i][22] || '').toLowerCase().trim();
      var status = String(rows[i][19]).trim();
      if (owner !== actor.username) return { ok: false, msg: 'Anda tidak berhak mengubah laporan ini.' };
      if (status === 'disetujui') return { ok: false, msg: 'Laporan yang sudah disetujui tidak dapat diubah.' };
      sh.getRange(i + 1, 2, 1, 21).setValues([[
        d.namaMahasiswa, d.npm, d.prodi, d.telp,
        d.judul, d.namaJurnal, d.jenisJurnal, d.peringkat, d.hasilReview,
        d.buktiSubmit, d.buktiRespons, d.buktiReviewer, d.buktiPerbaikan, d.buktiDiterima,
        d.tglAmbil, d.catatanMhs,
        dosen.username, resolveFullDosenName_(dosen.name, dosen.username), 'menunggu', '', ''
      ]]);
      SpreadsheetApp.flush();
      return { ok: true };
    }
    return { ok: false, msg: 'Data laporan tidak ditemukan.' };
  } finally {
    lock.releaseLock();
  }
}

function putuskanIjazah(id, keputusan, catatan, actorUsername) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var db = getDB();
    var actor = getUserInfo_(db, actorUsername);
    if (!actor || actor.role !== 'dosen') {
      return { ok: false, msg: 'Hanya dosen yang dapat memberi keputusan.' };
    }
    keputusan = String(keputusan || '').toLowerCase().trim();
    if (keputusan !== 'disetujui' && keputusan !== 'ditolak') {
      return { ok: false, msg: 'Keputusan tidak valid.' };
    }
    catatan = String(catatan || '').trim();
    if (keputusan === 'ditolak' && !catatan) {
      return { ok: false, msg: 'Alasan penolakan wajib diisi.' };
    }
    var tz = Session.getScriptTimeZone();
    var sh = ensureIjazahSheet_(db.ss);
    var rows = sh.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) !== String(id)) continue;
      if (String(rows[i][17]).toLowerCase().trim() !== actor.username) {
        return { ok: false, msg: 'Laporan ini bukan ditujukan ke akun Anda.' };
      }
      if (String(rows[i][19]).trim() !== 'menunggu') {
        return { ok: false, msg: 'Laporan ini sudah diputuskan sebelumnya.' };
      }
      sh.getRange(i + 1, 20, 1, 3).setValues([[
        keputusan, catatan, Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd')
      ]]);
      SpreadsheetApp.flush();
      return { ok: true, status: keputusan };
    }
    return { ok: false, msg: 'Data laporan tidak ditemukan.' };
  } finally {
    lock.releaseLock();
  }
}

function hapusIjazah(id, actorUsername) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var db = getDB();
    var actor = getUserInfo_(db, actorUsername);
    if (!actor) return { ok: false, msg: 'Akun tidak dikenal.' };
    var sh = ensureIjazahSheet_(db.ss);
    var rows = sh.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) !== String(id)) continue;
      var owner = String(rows[i][22] || '').toLowerCase().trim();
      var status = String(rows[i][19]).trim();
      var boleh = actor.role === 'admin' ||
        (actor.role === 'mahasiswa' && owner === actor.username && (status === 'menunggu' || status === 'ditolak'));
      if (!boleh) return { ok: false, msg: 'Anda tidak berhak menghapus laporan ini.' };
      sh.deleteRow(i + 1);
      SpreadsheetApp.flush();
      return { ok: true };
    }
    return { ok: false, msg: 'Data laporan tidak ditemukan.' };
  } finally {
    lock.releaseLock();
  }
}


// ============================================================
//  FITUR BARU 2: CETAK FORMULIR UJIAN KE WORD (Form-BAP-3)
// ============================================================
var KETUA_PRODI_NAMA_ = 'Prof. Dr. drg. Krisnawati, Sp.Ort., Subsp. D.Dkf.D.K.';
var PROGRAM_STUDI_FORM_ = 'Spesialis Ortodonti';
var KOTA_FORM_ = 'Jakarta';
var JENIS_UJIAN_LIST_ = [
  'Ujian Skripsi', 'Ujian Proposal Tesis', 'Ujian Tesis', 'Ujian Komprehensif',
  'Ujian Laporan Kasus 1', 'Ujian Laporan Kasus 2', 'Ujian Sari Pustaka'
];
var HARI_ID_ = ['Minggu', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'];
var BULAN_ID_ = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];

function tglIndo_(s, withDay) {
  var m = /^(\d{4})-(\d{2})-(\d{2})/.exec(String(s || ''));
  if (!m) return String(s || '');
  var d = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  var txt = Number(m[3]) + ' ' + BULAN_ID_[d.getMonth()] + ' ' + m[1];
  return withDay ? HARI_ID_[d.getDay()] + ', ' + txt : txt;
}

function jamIndo_(s) {
  var t = String(s || '').trim();
  if (!t) return '';
  return t.replace(/:/g, '.').replace(/\s*-\s*/, ' – ') + ' WIB';
}

function imageBlobFromProp_(key) {
  var id = PropertiesService.getScriptProperties().getProperty(key);
  if (!id) return null;
  try { return DriveApp.getFileById(id).getBlob(); } catch (e) { return null; }
}

function putImageInCell_(cell, blob, tinggi) {
  var img = cell.getChild(0).asParagraph().appendInlineImage(blob);
  var w = img.getWidth(), h = img.getHeight();
  if (h > 0) { img.setHeight(tinggi).setWidth(Math.round(w * tinggi / h)); }
}

function styleTable_(table, widths) {
  table.setBorderWidth(0);
  for (var r = 0; r < table.getNumRows(); r++) {
    for (var c = 0; c < table.getRow(r).getNumCells(); c++) {
      var cell = table.getCell(r, c);
      cell.setFontFamily('Calibri').setFontSize(10);
      cell.setPaddingTop(1).setPaddingBottom(1).setPaddingLeft(2).setPaddingRight(2);
      if (widths && widths[c]) cell.setWidth(widths[c]);
    }
  }
}

function addPara_(body, text, o) {
  o = o || {};
  var p = body.appendParagraph(text);
  p.setFontFamily('Calibri').setFontSize(o.size || 10).setBold(!!o.bold);
  p.setSpacingBefore(o.before || 0).setSpacingAfter(o.after || 0);
  if (o.align) p.setAlignment(o.align);
  if (o.underline) p.setUnderline(true);
  return p;
}

function buildFormBap3_(body, u, tz) {
  var kanan = DocumentApp.HorizontalAlignment.RIGHT;
  var tengah = DocumentApp.HorizontalAlignment.CENTER;

  var kop = body.appendTable([['', 'Form-BAP-3']]);
  styleTable_(kop, [380, 107]);
  var logo = imageBlobFromProp_('LOGO_FILE_ID');
  if (logo) {
    putImageInCell_(kop.getCell(0, 0), logo, 60);
  } else {
    kop.getCell(0, 0).setText('UNIVERSITAS INDONESIA\nFAKULTAS KEDOKTERAN GIGI').setBold(true);
  }
  kop.getCell(0, 1).setBold(true).getChild(0).asParagraph().setAlignment(kanan);

  addPara_(body, 'Yth. Manajer Pendidikan', { before: 14 });
  addPara_(body, 'Fakultas Kedokteran Gigi');
  addPara_(body, 'Universitas Indonesia', { after: 12 });
  addPara_(body, 'FORMULIR PERMOHONAN MAJU UJIAN', { bold: true, align: tengah, underline: true, after: 10, size: 11 });

  var jenisCek = JENIS_UJIAN_LIST_.map(function (j) {
    return (j === u.jenisUjian ? '☑ ' : '☐ ') + j.replace(/^Ujian /, '');
  }).join('     ');
  var idt = body.appendTable([
    ['Nama', ':', u.namaMahasiswa],
    ['NPM', ':', u.npm],
    ['Program', ':', '☑ ' + PROGRAM_STUDI_FORM_]
  ]);
  styleTable_(idt, [60, 12, 415]);

  addPara_(body, 'Mengajukan permohonan ujian:', { bold: true, before: 10, after: 2 });
  var uj = body.appendTable([
    ['Ujian', ':', jenisCek],
    ['Hari/Tanggal', ':', tglIndo_(u.tglUjian, true)],
    ['Waktu', ':', jamIndo_(u.jamUjian)]
  ]);
  styleTable_(uj, [70, 12, 405]);

  addPara_(body, 'Nama Pembimbing/Promotor/Ko-Promotor', { bold: true, before: 12, after: 2 });
  var pemb = [['1. ' + u.pembimbing1, 'Pembimbing I'], ['2. ' + u.pembimbing2, 'Pembimbing II']];
  if (u.pembimbing3Opsional) pemb.push(['3. ' + u.pembimbing3Opsional, 'Pembimbing III']);
  var tPemb = body.appendTable(pemb);
  styleTable_(tPemb, [380, 107]);

  addPara_(body, 'Nama-Nama Penguji:', { bold: true, before: 12, after: 2 });
  var peng = [
    ['1. ' + u.ketuaPenguji, 'Ketua Penguji'],
    ['2. ' + u.anggotaPenguji1, 'Anggota Penguji'],
    ['3. ' + u.anggotaPenguji2, 'Anggota Penguji']
  ];
  if (u.pengujiOpsional) peng.push(['4. ' + u.pengujiOpsional, 'Anggota Penguji']);
  var tPeng = body.appendTable(peng);
  styleTable_(tPeng, [380, 107]);

  addPara_(body, 'Judul Tesis/Disertasi', { bold: true, before: 12, after: 2 });
  addPara_(body, u.judulPenelitian, { after: 14 });

  var tglSurat = tglIndo_(u.createdAt || Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd'), false);
  addPara_(body, KOTA_FORM_ + ', ' + tglSurat, { align: kanan, after: 6 });
  var ttd = body.appendTable([
    ['Ketua Program Studi', 'Mahasiswa'],
    ['\n\n\n\n', ''],
    [KETUA_PRODI_NAMA_, u.namaMahasiswa]
  ]);
  styleTable_(ttd, [300, 187]);
  ttd.getCell(0, 0).setBold(true);
  ttd.getCell(0, 1).setBold(true);
  var ttdImg = imageBlobFromProp_('TTD_FILE_ID');
  if (ttdImg) {
    ttd.getCell(1, 0).setText('');
    putImageInCell_(ttd.getCell(1, 0), ttdImg, 55);
  }
}

function cetakUjianWord(id, actorUsername) {
  var db = getDB();
  var tz = Session.getScriptTimeZone();
  var actor = getUserInfo_(db, actorUsername);
  if (!actor) return { ok: false, msg: 'Akun tidak dikenal.' };

  var rows = db.ujian.getDataRange().getValues();
  var r = null;
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(id)) { r = rows[i]; break; }
  }
  if (!r) return { ok: false, msg: 'Data ujian tidak ditemukan.' };

  var owner = String(r[13] || '').toLowerCase().trim();
  var status = String(r[12] || 'terdaftar');
  var boleh = actor.role === 'admin' ||
    (owner === actor.username && (status === 'disetujui' || status === 'selesai'));
  if (!boleh) {
    return { ok: false, msg: 'Formulir dapat dicetak setelah pendaftaran disetujui admin.' };
  }

  var u = {
    jenisUjian: String(r[1] || ''), namaMahasiswa: String(r[2] || ''), npm: String(r[3] || ''),
    judulPenelitian: String(r[4] || ''), ketuaPenguji: String(r[5] || ''),
    anggotaPenguji1: String(r[6] || ''), anggotaPenguji2: String(r[7] || ''),
    pengujiOpsional: String(r[8] || ''), pembimbing1: String(r[9] || ''),
    pembimbing2: String(r[10] || ''), pembimbing3Opsional: String(r[11] || ''),
    createdAt: formatSheetDate_(r[14], tz), tglUjian: formatSheetDate_(r[15], tz),
    jamUjian: String(r[16] || '')
  };

  var doc = DocumentApp.create('Form-BAP-3 ' + u.npm);
  var docId = doc.getId();
  try {
    var body = doc.getBody();
    body.setPageWidth(595.28).setPageHeight(841.89);
    body.setMarginTop(40).setMarginBottom(40).setMarginLeft(54).setMarginRight(54);
    buildFormBap3_(body, u, tz);
    var first = body.getChild(0);
    if (first.getType() === DocumentApp.ElementType.PARAGRAPH && first.asParagraph().getText() === '' && body.getNumChildren() > 1) {
      first.removeFromParent();
    }
    doc.saveAndClose();

    var resp = UrlFetchApp.fetch(
      'https://docs.google.com/document/d/' + docId + '/export?format=docx',
      { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true }
    );
    if (resp.getResponseCode() !== 200) {
      return { ok: false, msg: 'Gagal membuat file Word (kode ' + resp.getResponseCode() + ').' };
    }
    var safe = (u.npm + '_' + u.jenisUjian).replace(/[^A-Za-z0-9_\-]+/g, '_');
    return {
      ok: true,
      filename: 'Form-BAP-3_' + safe + '.docx',
      base64: Utilities.base64Encode(resp.getBlob().getBytes())
    };
  } finally {
    try { DriveApp.getFileById(docId).setTrashed(true); } catch (e) {}
  }
}

function otorisasiFitur() {
  var doc = DocumentApp.create('tes-otorisasi');
  var id = doc.getId();
  UrlFetchApp.fetch('https://docs.google.com/document/d/' + id + '/export?format=docx', {
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
    muteHttpExceptions: true
  });
  DriveApp.getFileById(id).setTrashed(true);
  Logger.log('✅ Izin sudah diberikan. Sekarang deploy versi baru.');
}
