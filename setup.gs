/**
 * ============================================================================
 * SISTEM OPERASIONAL & PRESENSI KARYAWAN PT. PETIR
 * File: setup.gs
 * Fungsi: Inisialisasi Database Non-Destruktif (Safe Migrate)
 * Author: PT. Petir Enterprise
 * ============================================================================
 */

function setupDatabase() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  // Definisi struktur skema 10 tabel (Headers)
  var schemas = {
    'USERS': [
      'ID_User', 'Username', 'Password', 'Nama', 'Role', 'Jabatan', 'Sisa_Cuti', 'Status_Akun'
    ],
    'LOKASI_ABSENSI': [
      'ID_Lokasi', 'Nama_Lokasi', 'Latitude', 'Longitude', 'Radius_Meter'
    ],
    'ABSENSI': [
      'ID_Absensi', 'ID_User', 'Nama', 'Role', 'Waktu_Masuk', 'Waktu_Keluar',
      'Foto_Masuk', 'Foto_Keluar', 'Lat_Masuk', 'Long_Masuk', 'Status_Radius', 'Status_Hadir'
    ],
    'PERIZINAN': [
      'ID_Izin', 'ID_User', 'Nama', 'Tipe_Izin', 'Tanggal_Mulai', 'Tanggal_Selesai',
      'Alasan', 'Status_Approval', 'File_Lampiran'
    ],
    'SPJ': [
      'ID_SPJ', 'ID_User', 'Nama', 'Kota_Asal', 'Kota_Tujuan', 'Jarak_KM',
      'Tanggal_Jalan', 'Keperluan', 'Status_Approval'
    ],
    // MASTER DATA SHIFT KERJA DINAMIS
    'SHIFTS': [
      'ID_Shift', 'Nama_Shift', 'Role_Target', 'Jam_Masuk', 'Jam_Keluar', 'Toleransi_Menit'
    ],
    // KLAIM BIAYA PERJALANAN DINAS SPJ DRIVER
    'KLAIM_SPJ': [
      'ID_Klaim', 'ID_SPJ', 'ID_User', 'Nama', 'Kategori', 'Nominal', 'Foto_Struk', 'Keterangan', 'Status_Approval'
    ],
    // SURAT PERINTAH LEMBUR (SPL) STAFF
    'LEMBUR': [
      'ID_Lembur', 'ID_User', 'Nama', 'Tanggal', 'Jam_Mulai', 'Jam_Selesai', 'Estimasi_Jam', 'Uraian_Tugas', 'Status_Approval'
    ],
    // BUKU TAMU DIGITAL SECURITY
    'BUKU_TAMU': [
      'ID_Tamu', 'Nama_Tamu', 'Instansi', 'Bertemu_Dengan', 'No_Polisi', 'Jam_Masuk', 'Jam_Keluar', 'Foto_Tamu', 'Status_Kunjungan'
    ],
    // BROADCAST PENGUMUMAN PERUSAHAAN ADMIN
    'PENGUMUMAN': [
      'ID_Pengumuman', 'Judul', 'Isi_Pesan', 'Tanggal_Posting', 'Status_Aktif'
    ]
  };

  // Safe Migrate: Buat Sheet jika belum ada & sinkronkan baris header
  for (var sheetName in schemas) {
    var sheet = ss.getSheetByName(sheetName);
    var expectedHeaders = schemas[sheetName];

    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
      sheet.appendRow(expectedHeaders);
      styleHeaderRow(sheet, expectedHeaders.length);
    } else {
      var lastCol = Math.max(sheet.getLastColumn(), expectedHeaders.length);
      var currentHeaders = sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0];
      var headersMatch = true;

      for (var h = 0; h < expectedHeaders.length; h++) {
        if (currentHeaders[h] !== expectedHeaders[h]) {
          headersMatch = false;
          break;
        }
      }

      if (!headersMatch) {
        sheet.getRange(1, 1, 1, expectedHeaders.length).setValues([expectedHeaders]);
        styleHeaderRow(sheet, expectedHeaders.length);
      }
    }
  }

  // Seed Data 1: Pengguna Awal
  var sheetUsers = ss.getSheetByName('USERS');
  if (sheetUsers.getLastRow() <= 1) {
    var dummyUsers = [
      ['USR-0001', 'admin', 'Zt#Admin9821!', 'Budi Santoso', 'Super Admin', 'Head of HR', '12', 'Aktif'],
      ['USR-0002', 'driver1', 'Zt#Drv2026@Ops', 'Jamaludin', 'Driver', 'Operasional Logistik', '12', 'Aktif'],
      ['USR-0003', 'security1', 'Zt#Sec9910*Jkt', 'Agus Salim', 'Security', 'Komandan Regu', '12', 'Aktif'],
      ['USR-0004', 'staff1', 'Zt#Stf8820#Log', 'Rina Permata', 'Staff', 'Finance & Ops Staff', '12', 'Aktif']
    ];
    sheetUsers.getRange(2, 1, dummyUsers.length, 8).setValues(dummyUsers);
  }

  // Seed Data 2: Titik Lokasi Kantor Multi-Cabang PT. Petir
  var sheetLokasi = ss.getSheetByName('LOKASI_ABSENSI');
  if (sheetLokasi.getLastRow() <= 1) {
    var dummyLokasi = [
      ['LOK-0001', 'Kantor Pusat Jakarta', '-6.2088', '106.8456', '150'],
      ['LOK-0002', 'Kantor Cabang Bandung', '-6.9175', '107.6191', '200'],
      ['LOK-0003', 'Gudang Logistik Cakung', '-6.1834', '106.9452', '250'],
      ['LOK-0004', 'Pos Operasional Karawang', '-6.3082', '107.2885', '150']
    ];
    sheetLokasi.getRange(2, 1, dummyLokasi.length, 5).setValues(dummyLokasi);
  }

  // Seed Data 3: Jadwal Shift Dinamis Multi-Role
  var sheetShifts = ss.getSheetByName('SHIFTS');
  if (sheetShifts.getLastRow() <= 1) {
    var dummyShifts = [
      ['SHF-001', 'Security Shift Pagi', 'Security', '07:00', '15:00', '15'],
      ['SHF-002', 'Security Shift Siang', 'Security', '15:00', '23:00', '15'],
      ['SHF-003', 'Security Shift Malam', 'Security', '23:00', '07:00', '15'],
      ['SHF-004', 'Staff Office Reguler', 'Staff', '08:30', '17:00', '15'],
      ['SHF-005', 'Driver Operasional Dinas', 'Driver', '08:00', '17:00', '30'],
      ['SHF-006', 'Management Office', 'Super Admin', '08:30', '17:00', '30']
    ];
    sheetShifts.getRange(2, 1, dummyShifts.length, 6).setValues(dummyShifts);
  }

  // Seed Data 4: Broadcast Pengumuman Awal
  var sheetPengumuman = ss.getSheetByName('PENGUMUMAN');
  if (sheetPengumuman.getLastRow() <= 1) {
    var todayStr = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'dd/MM/yyyy');
    var dummyPengumuman = [
      ['PGM-001', 'SOP Operasional & Presensi PT. Petir', 'Seluruh personil diwajibkan melakukan absen selfie di titik cabang yang telah ditentukan. Gunakan modul Klaim SPJ, Buku Tamu, dan SPL sesuai SOP.', todayStr, 'Aktif']
    ];
    sheetPengumuman.getRange(2, 1, dummyPengumuman.length, 5).setValues(dummyPengumuman);
  }

  SpreadsheetApp.flush();
}

function styleHeaderRow(sheet, numCols) {
  var headerRange = sheet.getRange(1, 1, 1, numCols);
  headerRange.setBackground('#0d6b88');
  headerRange.setFontColor('#ffffff');
  headerRange.setFontWeight('bold');
  headerRange.setFontFamily('Arial');
  headerRange.setHorizontalAlignment('center');
  sheet.setFrozenRows(1);
}
