/**
 * ============================================================================
 * SISTEM OPERASIONAL & PRESENSI KARYAWAN PT. PETIR
 * File: setup.gs
 * Fungsi: Inisialisasi Database Non-Destruktif (Safe Migrate), Link Google Maps,
 *         Roster Shift Bulanan, KPI Penilaian, Profil Lengkap & Tracking SPJ
 * Author: PT. Petir Enterprise
 * ============================================================================
 */

function setupDatabase() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('Spreadsheet aktif tidak ditemukan. Buka Apps Script melalui menu Ekstensi > Apps Script dari Google Sheets.');
  }

  // Definisi struktur skema 17 tabel (Headers)
  var schemas = {
    'USERS': [
      'ID_User', 'Username', 'Password', 'Nama', 'Role', 'Jabatan', 'Sisa_Cuti', 'Status_Akun',
      'No_HP', 'NIK_KTP', 'NPWP', 'Nama_Bank', 'No_Rekening', 'Alamat', 'Kontak_Darurat', 'Penempatan_Klien'
    ],
    'LOKASI_ABSENSI': [
      'ID_Lokasi', 'Nama_Lokasi', 'Latitude', 'Longitude', 'Radius_Meter'
    ],
    'ABSENSI': [
      'ID_Absensi', 'ID_User', 'Nama', 'Role', 'Waktu_Masuk', 'Waktu_Keluar',
      'Foto_Masuk', 'Foto_Keluar', 'Lokasi_Masuk_Maps', 'Lokasi_Keluar_Maps', 'Lokasi_Wilayah', 'Status_Radius', 'Status_Hadir'
    ],
    'PERIZINAN': [
      'ID_Izin', 'ID_User', 'Nama', 'Tipe_Izin', 'Tanggal_Mulai', 'Tanggal_Selesai',
      'Alasan', 'Status_Approval', 'File_Lampiran'
    ],
    'SPJ': [
      'ID_SPJ', 'ID_User', 'Nama', 'Kota_Asal', 'Kota_Tujuan', 'Jarak_KM',
      'Tanggal_Jalan', 'Keperluan', 'Status_Approval'
    ],
    // LIVE TRACKING STATUS PENGIRIMAN & KENDALA JALAN DRIVER
    'TRACKING_SPJ': [
      'ID_Tracking', 'ID_SPJ', 'ID_User', 'Nama_Driver', 'Tujuan_Klien', 'Waktu_Update',
      'Status_Perjalanan', 'Kendala_Detail', 'Estimasi_ETA', 'Lokasi_Maps', 'Lokasi_Wilayah', 'Foto_Bukti'
    ],
    // MASTER DATA SHIFT KERJA DINAMIS
    'SHIFTS': [
      'ID_Shift', 'Nama_Shift', 'Role_Target', 'Jam_Masuk', 'Jam_Keluar', 'Toleransi_Menit'
    ],
    // JADWAL ROSTER SHIFT BULANAN KARYAWAN
    'ROSTER_SHIFT': [
      'ID_Roster', 'Periode_Bulan', 'Periode_Tahun', 'Tanggal', 'ID_User', 'Nama', 'Role',
      'ID_Shift', 'Nama_Shift', 'Jam_Kerja', 'Updated_At'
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
    ],
    // TITIK CHECKPOINT PATROLI SECURITY & RUTE PERJALANAN DRIVER
    'CHECKPOINT': [
      'ID_Checkpoint', 'ID_User', 'Nama', 'Role', 'Waktu_Check', 'Lat', 'Long', 'Lokasi_Wilayah', 'Foto_Bukti', 'Catatan'
    ],
    // PENGAJUAN KOREKSI PRESENSI (LUPA CHECKOUT / KENDALA SINYAL LAPANGAN)
    'KOREKSI_ABSENSI': [
      'ID_Koreksi', 'ID_Absensi', 'ID_User', 'Nama', 'Role', 'Tanggal_Absen',
      'Jenis_Koreksi', 'Jam_Baru', 'Alasan', 'Foto_Bukti', 'Status_Approval'
    ],
    // E-SLIP GAJI BULANAN KARYAWAN (PAYROLL HRD / FINANCE)
    'SLIP_GAJI': [
      'ID_Slip', 'Periode_Bulan', 'Periode_Tahun', 'ID_User', 'Nama', 'Role', 'Jabatan',
      'Gaji_Pokok', 'Tunjangan_Jabatan', 'Tunjangan_Operasional', 'Upah_Lembur', 'Reimburse_SPJ', 'Bonus_Lainnya',
      'Potongan_PPh21', 'Potongan_BPJS_Kes', 'Potongan_BPJS_TK', 'Potongan_Telat_Alpa', 'Potongan_Lainnya',
      'Total_Penerimaan', 'Total_Potongan', 'Take_Home_Pay', 'Catatan_HRD', 'Status_Slip', 'Updated_At'
    ],
    // TUKAR / GANTI SHIFT SECURITY (3-PIHAK: PEMOHON -> REKAN PENGGANTI -> APPROVAL HRD)
    'TUKAR_SHIFT': [
      'ID_Tukar', 'Tanggal_Diajukan', 'Jenis_Pengajuan', 'ID_Pemohon', 'Nama_Pemohon',
      'ID_Pengganti', 'Nama_Pengganti', 'Tanggal_Shift', 'Shift_Pemohon', 'Shift_Pengganti',
      'Alasan', 'Status_Rekan', 'Status_HRD', 'Updated_At'
    ],
    // KPI & PENILAIAN KINERJA BULANAN KARYAWAN
    'KPI_PENILAIAN': [
      'ID_KPI', 'Periode_Bulan', 'Periode_Tahun', 'ID_User', 'Nama', 'Role', 'Jabatan',
      'Skor_Otomatis', 'Skor_Kualitas', 'Skor_Sikap', 'Skor_Akhir', 'Predikat', 'Catatan_Evaluasi', 'Dinilai_Oleh', 'Updated_At'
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
      // Migrasi aman khusus sheet ABSENSI: sisipkan kolom Lokasi_Wilayah sebelum Status_Radius jika skema lama 12 kolom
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

  // Seed Data 1: Pengguna Awal & Migrasi Aman Kolom Penempatan_Klien
  var sheetUsers = ss.getSheetByName('USERS');
  if (sheetUsers.getLastRow() <= 1) {
    var dummyUsers = [
      ['USR-0001', 'admin', 'Zt#Admin9821!', 'Budi Santoso', 'Super Admin', 'Head of HR', '12', 'Aktif', '081200000001', '-', '-', 'BCA', '-', 'Jakarta Selatan', '-', 'Internal PT. Petir'],
      ['USR-0002', 'driver1', 'Zt#Drv2026@Ops', 'Jamaludin', 'Driver', 'Operasional Logistik', '12', 'Aktif', '081200000002', '-', '-', 'BRI', '-', 'Jakarta Timur', '-', 'Internal PT. Petir'],
      ['USR-0003', 'security1', 'Zt#Sec9910*Jkt', 'Agus Salim', 'Security', 'Komandan Regu', '12', 'Aktif', '081200000003', '-', '-', 'Mandiri', '-', 'Bekasi', '-', 'Internal PT. Petir'],
      ['USR-0004', 'staff1', 'Zt#Stf8820#Log', 'Rina Permata', 'Staff', 'Finance & Ops Staff', '12', 'Aktif', '081200000004', '-', '-', 'BCA', '-', 'Depok', '-', 'Internal PT. Petir']
    ];
    sheetUsers.getRange(2, 1, dummyUsers.length, 16).setValues(dummyUsers);
  } else {
    var uLastRow = sheetUsers.getLastRow();
    var uRows = sheetUsers.getRange(2, 1, uLastRow - 1, 16).getDisplayValues();
    for (var ux = 0; ux < uRows.length; ux++) {
      if (uRows[ux][0] && (!uRows[ux][15] || uRows[ux][15].trim() === '' || uRows[ux][15].trim() === '-')) {
        sheetUsers.getRange(ux + 2, 16).setValue('Internal PT. Petir');
      }
    }
  }

  // Seed Data 2: Titik Lokasi Kantor Multi-Cabang PT. Petir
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

  // Migrasi Aman Kolom I & J ABSENSI: Gabung Lat_Masuk & Long_Masuk Lama Menjadi Link Google Maps (Lokasi_Masuk_Maps & Lokasi_Keluar_Maps)
  try {
    var sheetAbsensi = ss.getSheetByName('ABSENSI');
    if (sheetAbsensi && sheetAbsensi.getLastRow() > 1) {
      var absLastRow = sheetAbsensi.getLastRow();
      var absData = sheetAbsensi.getRange(2, 1, absLastRow - 1, 13).getDisplayValues();
      var officeList = sheetLokasi.getRange(2, 1, Math.max(1, sheetLokasi.getLastRow() - 1), 5).getDisplayValues();

      for (var ax = 0; ax < absData.length; ax++) {
        var rowNum = ax + 2;
        var colI = (absData[ax][8] || '').trim();
        var colJ = (absData[ax][9] || '').trim();
        var colK = absData[ax][10];
        var colL = absData[ax][11];
        var colM = absData[ax][12];

        var normLat = 0;
        var normLon = 0;

        if (colI.indexOf('http') === 0) {
          var qMatch = colI.match(/[?&]q=([-0-9.]+),([-0-9.]+)/);
          if (qMatch) {
            normLat = parseFloat(qMatch[1]) || 0;
            normLon = parseFloat(qMatch[2]) || 0;
          }
        } else {
          normLat = normalizeCoordinateSetup(colI, false);
          normLon = normalizeCoordinateSetup(colJ, true);
          var mapsInUrl = (normLat !== 0 && normLon !== 0)
            ? ('https://www.google.com/maps?q=' + normLat + ',' + normLon)
            : '-';
          sheetAbsensi.getRange(rowNum, 9).setValue(mapsInUrl);
          sheetAbsensi.getRange(rowNum, 10).setValue('-');
        }

        if (colK && (colK.indexOf('Luar Area') === 0 || colK.indexOf('Dalam Radius') === 0)) {
          if (!colM || colM.trim() === '') {
            sheetAbsensi.getRange(rowNum, 13).setValue(colL);
          }
          colK = '-';
        }

        if ((!colK || colK === '-' || colK === 'Lokasi Tidak Terdeteksi') && normLat !== 0 && normLon !== 0) {
          var detectedWilayah = lookupWilayahMapsSetup(normLat, normLon);
          sheetAbsensi.getRange(rowNum, 11).setValue(detectedWilayah);
          Utilities.sleep(120);
        }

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
  } catch (syncErr) {
    Logger.log('Catatan sinkronisasi ABSENSI: ' + syncErr.message);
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

  // Seed Data 4: Pengumuman Perusahaan Awal
  var sheetPengumuman = ss.getSheetByName('PENGUMUMAN');
  if (sheetPengumuman && sheetPengumuman.getLastRow() <= 1) {
    var todayFmt = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'dd/MM/yyyy HH:mm');
    sheetPengumuman.appendRow([
      'PGM-0001',
      'Selamat Datang di Portal HRIS & Operasional PT. Petir',
      'Seluruh karyawan wajib melakukan presensi selfie GPS tepat waktu sesuai jadwal roster shift masing-masing dan melengkapi data profil rekening/NPWP pada menu Profil.',
      todayFmt,
      'Aktif'
    ]);
  }

  SpreadsheetApp.flush();
  Logger.log('Sukses: 17 Tabel Database PT. Petir (termasuk TRACKING_SPJ, Penempatan_Klien, ROSTER_SHIFT, KPI_PENILAIAN & PENGUMUMAN) telah siap digunakan.');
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
