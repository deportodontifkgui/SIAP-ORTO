// ============================================================
//  SIAP-ORTO – Setup Script (apps-script)
//  File: setup.gs
//  Jalankan fungsi setup() SEKALI dari menu Apps Script
//  untuk membuat Spreadsheet + data awal otomatis.
//  Catatan: Jika spreadsheet sudah ada, fungsi di code.gs akan
//  otomatis membuat/menambah sheet & kolom baru tanpa menghapus data lama.
// ============================================================

var DOSEN_ORTO_SETUP_LIST_ = [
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

function pad2Setup_(n) {
  return (n < 10 ? '0' : '') + n;
}

function getDefaultUsersRows_() {
  var rows = [
    ['admin', 'admin123', 'admin', 'Administrator', 'A']
  ];
  for (var i = 1; i <= 14; i++) {
    var d = pad2Setup_(i);
    var namaDosen = (i - 1 < DOSEN_ORTO_SETUP_LIST_.length) ? DOSEN_ORTO_SETUP_LIST_[i - 1] : ('Dosen ' + d);
    rows.push(['dosen' + d, 'dsn' + d + '#orto', 'dosen', namaDosen, 'D']);
  }
  for (var j = 1; j <= 30; j++) {
    var m = pad2Setup_(j);
    rows.push(['mhs' + m, 'mhs' + m + '#orto', 'mahasiswa', 'Mahasiswa ' + m, 'M']);
  }
  return rows;
}

function setup() {
  var props = PropertiesService.getScriptProperties();
  var existingId = props.getProperty('SPREADSHEET_ID');
  if (existingId) {
    try {
      SpreadsheetApp.openById(existingId);
      Logger.log('✅ Sudah di-setup sebelumnya. ID: ' + existingId);
      Logger.log('Jika ingin setup ulang, panggil resetSetup() dulu.');
      return;
    } catch (e) {}
  }

  // 1. Buat Spreadsheet baru
  var ss = SpreadsheetApp.create('SIAP-ORTO – Database');
  var ssId = ss.getId();
  props.setProperty('SPREADSHEET_ID', ssId);
  Logger.log('✅ Spreadsheet ID: ' + ssId);
  Logger.log('🔗 URL: ' + ss.getUrl());

  // 2. Buat sheet ALAT
  var shAlat = ss.getActiveSheet();
  shAlat.setName('Alat');
  shAlat.getRange(1, 1, 1, 7).setValues([['ID', 'Nama Alat', 'Kategori', 'Emoji', 'Stok Tersedia', 'Stok Awal', 'Deskripsi']])
    .setBackground('#355848').setFontColor('#FFFFFF').setFontWeight('bold');
  shAlat.setFrozenRows(1);

  var alatDefault = [
    ['ALT-001', 'Laptop ASUS',   'Elektronik',     '💻', 5, 5, 'Laptop untuk presentasi & tugas'],
    ['ALT-002', 'Proyektor',     'Multimedia',     '📽️', 3, 3, 'Proyektor LCD 3000 lumens'],
    ['ALT-003', 'Kamera DSLR',   'Multimedia',     '📷', 2, 2, 'Canon EOS 1500D'],
    ['ALT-004', 'Tripod',        'Multimedia',     '🎬', 4, 4, 'Tripod aluminium 160cm'],
    ['ALT-005', 'Multimeter',    'Alat Ukur',      '🔧', 6, 6, 'Multimeter digital'],
    ['ALT-006', 'Oscilloscope',  'Alat Ukur',      '📊', 2, 2, 'Oscilloscope 100MHz'],
    ['ALT-007', 'Solder Kit',    'Peralatan Lab',  '🔩', 8, 8, 'Solder + timah + flux'],
    ['ALT-008', 'Raspberry Pi',  'Elektronik',     '🖥️', 4, 4, 'Raspberry Pi 4 Model B'],
    ['ALT-009', 'Arduino Kit',   'Elektronik',     '⚡', 10, 10, 'Arduino Uno + komponen'],
    ['ALT-010', 'Mic Wireless',  'Multimedia',     '🎙️', 3, 3, 'Microphone wireless handheld']
  ];
  shAlat.getRange(2, 1, alatDefault.length, 7).setValues(alatDefault);
  shAlat.autoResizeColumns(1, 7);

  // 3. Buat sheet PEMINJAMAN ALAT (termasuk kolom verifikasi admin)
  var shPeminjaman = ss.insertSheet('Peminjaman');
  shPeminjaman.getRange(1, 1, 1, 20).setValues([[
    'ID', 'Nama', 'NPM/NIP', 'Prodi/Jabatan', 'Telepon',
    'ID Alat', 'Nama Alat', 'Emoji', 'Jumlah',
    'Tgl Pinjam', 'Tgl Kembali Rencana', 'Keterangan',
    'Status', 'Tgl Kembali Aktual', 'Dibuat Oleh', 'Dibuat Pada',
    'Kondisi Kembali', 'Jumlah Kembali Baik', 'Catatan Cek', 'Dicek Oleh'
  ]]).setBackground('#264235').setFontColor('#FFFFFF').setFontWeight('bold');
  shPeminjaman.setFrozenRows(1);
  shPeminjaman.autoResizeColumns(1, 20);

  // 4. Buat sheet USERS (1 Admin, 14 Dosen dengan nama lengkap, 30 Mahasiswa)
  var shUsers = ss.insertSheet('Users');
  shUsers.getRange(1, 1, 1, 5).setValues([['Username', 'Password', 'Role', 'Nama', 'Avatar']])
    .setBackground('#264235').setFontColor('#FFFFFF').setFontWeight('bold');
  shUsers.setFrozenRows(1);
  var defaultUsers = getDefaultUsersRows_();
  shUsers.getRange(2, 1, defaultUsers.length, 5).setValues(defaultUsers);
  shUsers.autoResizeColumns(1, 5);

  // 5. Buat sheet DAFTAR BUKU (Skripsi, Tesis, Laporan Kasus, Sari Pustaka)
  var shBuku = ss.insertSheet('DaftarBuku');
  shBuku.getRange(1, 1, 1, 10).setValues([[
    'ID', 'Jenis Buku', 'Judul Buku', 'Penulis', 'Tahun',
    'Stok Tersedia', 'Stok Awal', 'Keterangan', 'Dibuat Oleh', 'Dibuat Pada'
  ]]).setBackground('#355848').setFontColor('#FFFFFF').setFontWeight('bold');
  shBuku.setFrozenRows(1);
  shBuku.autoResizeColumns(1, 10);

  // 6. Buat sheet PEMINJAMAN BUKU
  var shPinjamBuku = ss.insertSheet('PeminjamanBuku');
  shPinjamBuku.getRange(1, 1, 1, 11).setValues([[
    'ID', 'Nama Peminjam', 'ID Buku', 'Jenis Buku', 'Judul Buku',
    'Tgl Pinjam', 'Tgl Kembali Rencana', 'Status', 'Tgl Kembali Aktual',
    'Dibuat Oleh', 'Dibuat Pada'
  ]]).setBackground('#264235').setFontColor('#FFFFFF').setFontWeight('bold');
  shPinjamBuku.setFrozenRows(1);
  shPinjamBuku.autoResizeColumns(1, 11);

  // 7. Buat sheet DAFTAR MODEL KASUS STUDI (termasuk Jenjang & Nama Pemilik)
  var shModel = ss.insertSheet('DaftarModelKasus');
  shModel.getRange(1, 1, 1, 11).setValues([[
    'ID', 'Kode Model', 'Detail Model Kasus', 'Kategori',
    'Stok Tersedia', 'Stok Awal', 'Keterangan', 'Dibuat Oleh', 'Dibuat Pada',
    'Jenjang', 'Nama Pemilik'
  ]]).setBackground('#355848').setFontColor('#FFFFFF').setFontWeight('bold');
  shModel.setFrozenRows(1);
  shModel.autoResizeColumns(1, 11);

  // 8. Buat sheet PEMINJAMAN MODEL KASUS STUDI (termasuk Nama Pemilik)
  var shPinjamModel = ss.insertSheet('PeminjamanModelKasus');
  shPinjamModel.getRange(1, 1, 1, 12).setValues([[
    'ID', 'Nama Peminjam', 'ID Model', 'Detail Model Kasus', 'Keperluan',
    'Tgl Pinjam', 'Tgl Kembali Rencana', 'Status', 'Tgl Kembali Aktual',
    'Dibuat Oleh', 'Dibuat Pada', 'Nama Pemilik'
  ]]).setBackground('#264235').setFontColor('#FFFFFF').setFontWeight('bold');
  shPinjamModel.setFrozenRows(1);
  shPinjamModel.autoResizeColumns(1, 12);

  Logger.log('✅ Setup SIAP-ORTO berhasil! Semua sheet siap digunakan.');
}

function resetSetup() {
  PropertiesService.getScriptProperties().deleteProperty('SPREADSHEET_ID');
  Logger.log('✅ Reset selesai. Silakan jalankan setup() lagi.');
}

function resetPeminjaman() {
  var ssId = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (!ssId) { Logger.log('❌ Belum di-setup!'); return; }
  var ss = SpreadsheetApp.openById(ssId);
  var sh = ss.getSheetByName('Peminjaman');
  var lastRow = sh.getLastRow();
  if (lastRow > 1) sh.deleteRows(2, lastRow - 1);
  Logger.log('✅ Data peminjaman berhasil direset');
}

function cekKoneksi() {
  var ssId = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (!ssId) {
    Logger.log('❌ Belum di-setup! Jalankan fungsi setup() dulu.');
    return;
  }
  try {
    var ss = SpreadsheetApp.openById(ssId);
    Logger.log('✅ Terhubung ke Spreadsheet: ' + ss.getName());
    Logger.log('🔗 URL: ' + ss.getUrl());
    ['Alat', 'Peminjaman', 'Users', 'Ujian', 'LaporanIjazah', 'DaftarBuku', 'PeminjamanBuku', 'DaftarModelKasus', 'PeminjamanModelKasus'].forEach(function (name) {
      Logger.log('Sheet ' + name + ': ' + (ss.getSheetByName(name) ? 'ADA' : 'TIDAK ADA (akan dibuat otomatis)'));
    });
  } catch (e) {
    Logger.log('❌ Error: ' + e.message);
  }
}
