/**
 * ============================================================================
 * SISTEM OPERASIONAL & PRESENSI KARYAWAN PT. PETIR
 * File: setup.gs
 * Fungsi: Inisialisasi Database Non-Destruktif (Safe Migrate) & Sinkronisasi Maps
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
      'Foto_Masuk', 'Foto_Keluar', 'Lat_Masuk', 'Long_Masuk', 'Lokasi_Wilayah', 'Status_Radius', 'Status_Hadir'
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
      // Migrasi aman khusus sheet ABSENSI: sisipkan kolom Lokasi_Wilayah sebelum Status_Radius
      if (sheetName === 'ABSENSI' && sheet.getLastColumn() >= 11) {
        var col11Header = sheet.getRange(1, 11).getDisplayValue();
        if (col11Header === 'Status_Radius') {
          sheet.insertColumnBefore(11);
          var existingRowsCount = sheet.getLastRow();
          if (existingRowsCount > 1) {
            var defaultFill = [];
            for (var rIdx = 2; rIdx <= existingRowsCount; rIdx++) {
              defaultFill.push(['-']);
            }
            sheet.getRange(2, 11, existingRowsCount - 1, 1).setValues(defaultFill);
          }
        }
      }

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

  // Seed Data 2: Titik Lokasi Kantor Multi-Cabang PT. Petir (Prefix ' agar desimal aman)
  var sheetLokasi = ss.getSheetByName('LOKASI_ABSENSI');
  if (sheetLokasi.getLastRow() <= 1) {
    var dummyLokasi = [
      ['LOK-0001', 'Kantor Pusat Jakarta', "'-6.2088", "'106.8456", '150'],
      ['LOK-0002', 'Kantor Cabang Bandung', "'-6.9175", "'107.6191", '200'],
      ['LOK-0003', 'Gudang Logistik Cakung', "'-6.1834", "'106.9452", '250'],
      ['LOK-0004', 'Pos Operasional Karawang', "'-6.3082", "'107.2885", '150']
    ];
    sheetLokasi.getRange(2, 1, dummyLokasi.length, 5).setValues(dummyLokasi);
  } else {
    // Perbaiki format angka koordinat pada LOKASI_ABSENSI yang terubah oleh format ribuan Sheets
    var locLastRow = sheetLokasi.getLastRow();
    var locValues = sheetLokasi.getRange(2, 1, locLastRow - 1, 5).getDisplayValues();
    for (var lx = 0; lx < locValues.length; lx++) {
      var fixedLocLat = normalizeCoordinateSetup(locValues[lx][2], false);
      var fixedLocLon = normalizeCoordinateSetup(locValues[lx][3], true);
      if (fixedLocLat !== 0 && fixedLocLon !== 0) {
        sheetLokasi.getRange(lx + 2, 3).setValue("'" + fixedLocLat.toString());
        sheetLokasi.getRange(lx + 2, 4).setValue("'" + fixedLocLon.toString());
      }
    }
  }

  // Perbaiki & Sinkronkan Kolom I, J, K, L, M pada data ABSENSI yang sudah ada
  var sheetAbsensi = ss.getSheetByName('ABSENSI');
  if (sheetAbsensi && sheetAbsensi.getLastRow() > 1) {
    var absLastRow = sheetAbsensi.getLastRow();
    var absData = sheetAbsensi.getRange(2, 1, absLastRow - 1, 13).getDisplayValues();
    var officeList = sheetLokasi.getRange(2, 1, Math.max(1, sheetLokasi.getLastRow() - 1), 5).getDisplayValues();

    for (var ax = 0; ax < absData.length; ax++) {
      var rowNum = ax + 2;
      var rawLat = absData[ax][8];
      var rawLon = absData[ax][9];
      var colK = absData[ax][10]; // Lokasi_Wilayah
      var colL = absData[ax][11]; // Status_Radius
      var colM = absData[ax][12]; // Status_Hadir

      var normLat = normalizeCoordinateSetup(rawLat, false);
      var normLon = normalizeCoordinateSetup(rawLon, true);

      if (normLat !== 0 && normLon !== 0) {
        sheetAbsensi.getRange(rowNum, 9).setValue("'" + normLat.toString());
        sheetAbsensi.getRange(rowNum, 10).setValue("'" + normLon.toString());
      }

      // Jika kolom K berisi Status_Radius karena versi deploy sebelumnya, geser ke L dan M
      if (colK && (colK.indexOf('Luar Area') === 0 || colK.indexOf('Dalam Radius') === 0)) {
        if (!colM || colM.trim() === '') {
          sheetAbsensi.getRange(rowNum, 13).setValue(colL);
        }
        colK = '-';
      }

      // Deteksi wilayah Google Maps dari Kolom I & J jika Kolom K masih kosong / '-' / tidak terdeteksi
      if (!colK || colK === '-' || colK === 'Lokasi Tidak Terdeteksi') {
        var detectedWilayah = lookupWilayahMapsSetup(normLat, normLon);
        sheetAbsensi.getRange(rowNum, 11).setValue(detectedWilayah);
      }

      // Hitung ulang Status_Radius di Kolom L menggunakan koordinat yang sudah dinormalisasi
      if (normLat !== 0 && normLon !== 0 && officeList.length > 0) {
        var minD = 99999999;
        var nearOff = null;
        for (var o = 0; o < officeList.length; o++) {
          if (!officeList[o][0]) continue;
          var oLat = normalizeCoordinateSetup(officeList[o][2], false);
          var oLon = normalizeCoordinateSetup(officeList[o][3], true);
          var oRad = parseFloat(officeList[o][4]) || 150;
          var dist = calcHaversineSetup(normLat, normLon, oLat, oLon);
          if (dist < minD) {
            minD = dist;
            nearOff = { nama: officeList[o][1], radius: oRad, distance: dist };
          }
        }
        if (nearOff) {
          var newRadStatus = (nearOff.distance <= nearOff.radius)
            ? 'Dalam Radius (' + nearOff.nama + ' - ' + nearOff.distance + 'm)'
            : 'Luar Area (' + nearOff.nama + ' - ' + nearOff.distance + 'm)';
          sheetAbsensi.getRange(rowNum, 12).setValue(newRadStatus);
        }
      }
    }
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

function normalizeCoordinateSetup(val, isLongitude) {
  if (val === null || val === undefined || val === '') return 0;
  var str = val.toString().trim().replace(/^'/, '');
  var dotCount = (str.match(/\./g) || []).length;
  var parsed = parseFloat(str.replace(/,/g, '.'));

  var needsRecovery = false;
  if (dotCount > 1) {
    needsRecovery = true;
  } else if (!isNaN(parsed)) {
    if (!isLongitude && (parsed < -12 || parsed > 7)) needsRecovery = true;
    if (isLongitude && (parsed > 180 || (parsed > 0 && parsed < 90))) needsRecovery = true;
  }

  if (needsRecovery) {
    var isNeg = (str.charAt(0) === '-');
    var digits = str.replace(/[^0-9]/g, '');
    if (!digits) return 0;
    var splitPos = isLongitude
      ? (digits.charAt(0) === '1' ? 3 : 2)
      : ((digits.indexOf('10') === 0 || digits.indexOf('11') === 0) ? 2 : 1);
    if (digits.length > splitPos) {
      var fixedStr = (isNeg ? '-' : '') + digits.slice(0, splitPos) + '.' + digits.slice(splitPos);
      return parseFloat(fixedStr) || 0;
    }
  }
  return isNaN(parsed) ? 0 : parsed;
}

function lookupWilayahMapsSetup(lat, long) {
  try {
    if (!lat || !long || (lat === 0 && long === 0)) return 'Lokasi Tidak Terdeteksi';
    var response = Maps.newGeocoder().setLanguage('id').reverseGeocode(lat, long);
    if (!response || response.status !== 'OK' || !response.results || response.results.length === 0) {
      return 'Lokasi Tidak Terdeteksi';
    }
    var areaName = '';
    var cityName = '';
    var maxCheck = Math.min(response.results.length, 3);
    for (var r = 0; r < maxCheck; r++) {
      var components = response.results[r].address_components || [];
      for (var c = 0; c < components.length; c++) {
        var types = components[c].types || [];
        var longName = components[c].long_name || '';
        if (!areaName && (types.indexOf('sublocality_level_1') !== -1 ||
            types.indexOf('administrative_area_level_3') !== -1 ||
            types.indexOf('sublocality_level_2') !== -1 ||
            types.indexOf('administrative_area_level_4') !== -1 ||
            types.indexOf('sublocality') !== -1 ||
            types.indexOf('neighborhood') !== -1)) {
          areaName = longName;
        }
        if (!cityName && (types.indexOf('administrative_area_level_2') !== -1 ||
            types.indexOf('locality') !== -1)) {
          cityName = longName;
        }
      }
      if (areaName && cityName) break;
    }
    areaName = areaName.replace(/^(Kecamatan|Kec\.|Kelurahan|Kel\.)\s+/i, '').trim();
    cityName = cityName.replace(/^(Kota Administrasi|Kota|Kabupaten|Kab\.)\s+/i, '').trim();

    if (areaName && cityName && areaName.toLowerCase() !== cityName.toLowerCase()) {
      return '(' + areaName + ' - ' + cityName + ')';
    } else if (cityName) {
      return '(' + cityName + ')';
    } else if (areaName) {
      return '(' + areaName + ')';
    }
    return 'Lokasi Terdeteksi';
  } catch (e) {
    return 'Lokasi Tidak Terdeteksi';
  }
}

function calcHaversineSetup(lat1, lon1, lat2, lon2) {
  var R = 6371000;
  var dLat = (lat2 - lat1) * Math.PI / 180;
  var dLon = (lon2 - lon1) * Math.PI / 180;
  var a = Math.sin(dLat / 2) * Math.sin(dLat / 2) +
          Math.cos(lat1 * Math.PI / 180) * Math.cos(lat2 * Math.PI / 180) *
          Math.sin(dLon / 2) * Math.sin(dLon / 2);
  var c = 2 * Math.atan2(Math.sqrt(a), Math.sqrt(1 - a));
  return Math.round(R * c);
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
