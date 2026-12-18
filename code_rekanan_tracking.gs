/**
 * ============================================================================
 * MODUL BACKEND (8/8): SURAT JALAN DRIVER (TUGAS BARU & TUGAS LANJUTAN),
 *                     PORTAL MONITORING AKUN REKANAN (CLIENT VIEW),
 *                     EVALUASI KEPUASAN LAYANAN BULANAN & LIVE TRACKING
 * File: code_rekanan_tracking.gs
 * ============================================================================
 */

function formatIndonesianLicensePlateServer_(raw) {
  var clean = (raw || '').toString().toUpperCase().replace(/[^A-Z0-9]/g, '');
  if (!clean) return '-';
  var m = clean.match(/^([A-Z]{1,2})([0-9]{1,4})([A-Z]{0,3})(.*)$/);
  if (m) {
    var parts = [m[1], m[2]];
    if (m[3]) parts.push(m[3]);
    if (m[4]) parts.push(m[4]);
    return parts.join(' ');
  }
  return clean;
}

function ensureSuratJalanSheet(ss) {
  var sheet = ss.getSheetByName('SURAT_JALAN');
  var fullHeaders = [
    'ID_Surat_Jalan', 'Tanggal_Dibuat', 'ID_Driver', 'Nama_Driver',
    'Asal_Berangkat', 'Tujuan_Pengiriman', 'Tanggal_Jalan', 'No_Polisi', 'Muatan_Instruksi',
    'Status_Terkini', 'Waktu_Update_Terakhir', 'Kendala_Terakhir', 'Estimasi_ETA',
    'Lokasi_Maps_Terakhir', 'Foto_Bukti_Terakhir', 'Dibuat_Oleh',
    'Is_Tugas_Lanjutan', 'ID_Surat_Jalan_Induk', 'Rute_Ke'
  ];

  if (!sheet) {
    sheet = ss.insertSheet('SURAT_JALAN');
    sheet.appendRow(fullHeaders);
    styleHeaderRow(sheet, fullHeaders.length);
    SpreadsheetApp.flush();
    return sheet;
  }

  // Migrasi non-destruktif jika sheet lama masih 16 kolom
  if (sheet.getLastColumn() < fullHeaders.length) {
    sheet.getRange(1, 17, 1, 3).setValues([['Is_Tugas_Lanjutan', 'ID_Surat_Jalan_Induk', 'Rute_Ke']]);
    styleHeaderRow(sheet, fullHeaders.length);
    SpreadsheetApp.flush();
  }
  return sheet;
}

function ensureTrackingSPJSheet(ss) {
  var sheet = ss.getSheetByName('TRACKING_SPJ');
  if (!sheet) {
    var headers = [
      'ID_Tracking', 'ID_SPJ', 'ID_User', 'Nama_Driver', 'Tujuan_Klien', 'Waktu_Update',
      'Status_Perjalanan', 'Kendala_Detail', 'Estimasi_ETA', 'Lokasi_Maps', 'Lokasi_Wilayah', 'Foto_Bukti'
    ];
    sheet = ss.insertSheet('TRACKING_SPJ');
    sheet.appendRow(headers);
    styleHeaderRow(sheet, headers.length);
    SpreadsheetApp.flush();
  }
  return sheet;
}

function ensureClientFeedbackSheet_(ss) {
  var sheet = ss.getSheetByName('CLIENT_FEEDBACK');
  if (!sheet) {
    var headers = [
      'ID_Feedback', 'Periode_Bulan', 'Periode_Tahun', 'Penempatan_Klien',
      'ID_User', 'Nama_PIC', 'Rating', 'Catatan', 'Waktu_Submit'
    ];
    sheet = ss.insertSheet('CLIENT_FEEDBACK');
    sheet.appendRow(headers);
    styleHeaderRow(sheet, headers.length);
    SpreadsheetApp.flush();
  }
  return sheet;
}

/**
 * 1. Penerbitan Surat Jalan / Perintah Perjalanan (Baru maupun Tugas Lanjutan)
 */
function createSuratJalanDriver(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetSJ = ensureSuratJalanSheet(ss);
    var sheetUsers = ss.getSheetByName('USERS');

    var idDriver = (payload.idDriver || '').toString().trim();
    var asalBerangkat = (payload.asalBerangkat || '').toString().trim();
    var tujuanPengiriman = (payload.tujuanPengiriman || '').toString().trim();
    var tanggalJalan = convertIsoDateToIndo(payload.tanggalJalan);
    var rawNopol = (payload.noPolisi || '').toString().trim();
    var noPolisi = rawNopol ? formatIndonesianLicensePlateServer_(rawNopol) : '-';
    var muatanInstruksi = (payload.muatanInstruksi || '').toString().trim();
    var dibuatOleh = (payload.dibuatOleh || 'Manajemen').toString().trim();

    var isTugasLanjutan = !!payload.isTugasLanjutan;
    var idSuratJalanInduk = isTugasLanjutan ? (payload.idSuratJalanInduk || '').toString().trim() : '';
    var ruteKe = isTugasLanjutan ? (parseInt(payload.ruteKe, 10) || 2) : 1;

    if (!idDriver || !asalBerangkat || !tujuanPengiriman || !tanggalJalan || !muatanInstruksi) {
      return { success: false, message: 'Driver, asal keberangkatan, tujuan pengiriman, tanggal jalan, dan muatan/instruksi wajib diisi.' };
    }

    if (isTugasLanjutan) {
      if (!idSuratJalanInduk) {
        return { success: false, message: 'Pilih Surat Jalan sebelumnya yang ingin disambung sebagai Tugas Lanjutan.' };
      }
      var existingSjRows = sheetSJ.getDataRange().getDisplayValues();
      var foundParent = false;
      for (var p = 1; p < existingSjRows.length; p++) {
        if (existingSjRows[p][0] === idSuratJalanInduk) {
          foundParent = true;
          var parentRute = parseInt(existingSjRows[p][18], 10) || 1;
          if (!payload.ruteKe) {
            ruteKe = parentRute + 1;
          }
          break;
        }
      }
      if (!foundParent) {
        return { success: false, message: 'Surat Jalan induk (' + idSuratJalanInduk + ') tidak ditemukan.' };
      }
    }

    var namaDriver = payload.namaDriver || '';
    if (sheetUsers) {
      var uRows = sheetUsers.getDataRange().getDisplayValues();
      for (var u = 1; u < uRows.length; u++) {
        if (uRows[u][0] === idDriver) {
          namaDriver = uRows[u][3];
          break;
        }
      }
    }

    var now = new Date();
    var dateCompact = Utilities.formatDate(now, 'Asia/Jakarta', 'yyyyMMdd');
    var nowStr = Utilities.formatDate(now, 'Asia/Jakarta', 'dd/MM/yyyy HH:mm');
    var newId = getNextSequentialId(sheetSJ, 'SJ-' + dateCompact + '-', 0);

    var initialNote = isTugasLanjutan
      ? ('Tugas Lanjutan (Rute ke-' + ruteKe + ' sambungan dari ' + idSuratJalanInduk + ') diterbitkan oleh ' + dibuatOleh)
      : ('Perintah perjalanan baru diterbitkan oleh ' + dibuatOleh);

    sheetSJ.appendRow([
      newId,
      nowStr,
      idDriver,
      namaDriver,
      asalBerangkat,
      tujuanPengiriman,
      tanggalJalan,
      noPolisi,
      muatanInstruksi,
      'Menunggu Respon Driver',
      nowStr,
      initialNote,
      'Sesuai Jadwal',
      '-',
      '-',
      dibuatOleh,
      isTugasLanjutan ? 'Ya' : 'Tidak',
      isTugasLanjutan ? idSuratJalanInduk : '-',
      ruteKe.toString()
    ]);
    SpreadsheetApp.flush();

    return {
      success: true,
      message: isTugasLanjutan
        ? ('Surat Jalan Tugas Lanjutan ' + newId + ' (Rute ke-' + ruteKe + ') berhasil dikirim ke ' + namaDriver + '!')
        : ('Surat Jalan ' + newId + ' berhasil dikirim ke ' + namaDriver + '!')
    };
  } catch (err) {
    return { success: false, message: 'Gagal menerbitkan Surat Jalan: ' + err.message };
  }
}

/**
 * 2. Ambil Daftar Surat Jalan (Termasuk Metadata Tugas Lanjutan)
 */
function getSuratJalanList(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetSJ = ensureSuratJalanSheet(ss);
    var sheetUsers = ss.getSheetByName('USERS');
    var sheetLokasi = ss.getSheetByName('LOKASI_ABSENSI');

    var userId = (payload && payload.userId) ? payload.userId.toString().trim() : '';
    var role = (payload && payload.role) ? payload.role.toString().trim() : 'Driver';
    var canViewAll = hasManagementAccessServer_(role);

    var sjRows = sheetSJ.getDataRange().getDisplayValues();
    var list = [];
    for (var i = sjRows.length - 1; i >= 1; i--) {
      if (!sjRows[i][0]) continue;
      if (canViewAll || !userId || sjRows[i][2] === userId) {
        var isLanjutanFlag = (sjRows[i][16] === 'Ya' || sjRows[i][16] === 'true');
        var parentIdVal = (sjRows[i][17] && sjRows[i][17] !== '-') ? sjRows[i][17].trim() : '';
        var ruteKeVal = parseInt(sjRows[i][18], 10) || (isLanjutanFlag ? 2 : 1);

        list.push({
          idSuratJalan: sjRows[i][0],
          tanggalDibuat: sjRows[i][1],
          idDriver: sjRows[i][2],
          namaDriver: sjRows[i][3],
          asalBerangkat: sjRows[i][4],
          tujuanPengiriman: sjRows[i][5],
          tanggalJalan: sjRows[i][6],
          noPolisi: sjRows[i][7],
          muatanInstruksi: sjRows[i][8],
          statusTerkini: sjRows[i][9],
          waktuUpdateTerakhir: sjRows[i][10],
          kendalaTerakhir: sjRows[i][11],
          estimasiETA: sjRows[i][12],
          lokasiMapsTerakhir: sjRows[i][13],
          fotoBuktiTerakhir: sjRows[i][14],
          dibuatOleh: sjRows[i][15],
          isTugasLanjutan: isLanjutanFlag,
          idSuratJalanInduk: parentIdVal,
          ruteKe: ruteKeVal
        });
      }
    }

    var drivers = [];
    if (canViewAll && sheetUsers) {
      var uRows = sheetUsers.getDataRange().getDisplayValues();
      for (var u = 1; u < uRows.length; u++) {
        if (uRows[u][0] && uRows[u][4] === 'Driver' && uRows[u][7] === 'Aktif') {
          drivers.push({
            idUser: uRows[u][0],
            nama: uRows[u][3],
            jabatan: uRows[u][5],
            penempatanKlien: (uRows[u][15] && uRows[u][15] !== '-') ? uRows[u][15] : 'Internal PT. Petir'
          });
        }
      }
    }

    var locations = [];
    if (canViewAll && sheetLokasi) {
      var lRows = sheetLokasi.getDataRange().getDisplayValues();
      for (var l = 1; l < lRows.length; l++) {
        if (lRows[l][1]) locations.push(lRows[l][1]);
      }
    }

    return {
      success: true,
      data: list,
      drivers: drivers,
      locations: locations
    };
  } catch (err) {
    return { success: false, message: 'Gagal memuat daftar Surat Jalan: ' + err.message, data: [] };
  }
}

function deleteSuratJalanDriver(idSuratJalan) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetSJ = ensureSuratJalanSheet(ss);
    var rows = sheetSJ.getDataRange().getDisplayValues();
    for (var i = 1; i < rows.length; i++) {
      if (rows[i][0] === idSuratJalan) {
        sheetSJ.deleteRow(i + 1);
        SpreadsheetApp.flush();
        return { success: true, message: 'Surat Jalan ' + idSuratJalan + ' berhasil dihapus.' };
      }
    }
    return { success: false, message: 'ID Surat Jalan tidak ditemukan.' };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

/**
 * 3. Ambil Daftar SPJ Driver, Tujuan Klien & Riwayat Update Perjalanan
 */
function getDriverTripWorkspaceData(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetTracking = ensureTrackingSPJSheet(ss);
    var sheetSPJ = ss.getSheetByName('SPJ');
    var sheetLokasi = ss.getSheetByName('LOKASI_ABSENSI');

    var userId = (payload && payload.userId) ? payload.userId.toString().trim() : '';
    var role = (payload && payload.role) ? payload.role.toString().trim() : 'Driver';
    var filterRefId = (payload && payload.filterRefId) ? payload.filterRefId.toString().trim() : '';
    var canViewAll = hasManagementAccessServer_(role);

    var spjList = [];
    if (sheetSPJ) {
      var sRows = sheetSPJ.getDataRange().getDisplayValues();
      for (var s = sRows.length - 1; s >= 1; s--) {
        if (!sRows[s][0]) continue;
        if (canViewAll || sRows[s][1] === userId) {
          spjList.push({
            idSPJ: sRows[s][0],
            idUser: sRows[s][1],
            nama: sRows[s][2],
            kotaAsal: sRows[s][3],
            kotaTujuan: sRows[s][4],
            jarakKM: sRows[s][5],
            tanggalJalan: sRows[s][6],
            keperluan: sRows[s][7],
            statusApproval: sRows[s][8]
          });
        }
      }
    }

    var clientLocations = [];
    if (sheetLokasi) {
      var lRows = sheetLokasi.getDataRange().getDisplayValues();
      for (var l = 1; l < lRows.length; l++) {
        if (lRows[l][1]) {
          clientLocations.push(lRows[l][1]);
        }
      }
    }

    var tRows = sheetTracking.getDataRange().getDisplayValues();
    var logs = [];
    for (var i = tRows.length - 1; i >= 1; i--) {
      if (!tRows[i][0]) continue;
      if (filterRefId && tRows[i][1] !== filterRefId) continue;
      if (canViewAll || !userId || tRows[i][2] === userId) {
        logs.push({
          idTracking: tRows[i][0],
          idSPJ: tRows[i][1],
          idUser: tRows[i][2],
          namaDriver: tRows[i][3],
          tujuanKlien: tRows[i][4],
          waktuUpdate: tRows[i][5],
          statusPerjalanan: tRows[i][6],
          kendalaDetail: tRows[i][7],
          estimasiETA: tRows[i][8],
          lokasiMaps: tRows[i][9],
          lokasiWilayah: tRows[i][10],
          fotoBukti: tRows[i][11]
        });
      }
    }

    return {
      success: true,
      spjList: spjList,
      clientLocations: clientLocations,
      logs: logs
    };
  } catch (err) {
    return { success: false, message: 'Gagal memuat data perjalanan Driver: ' + err.message };
  }
}

/**
 * 4. Simpan Update Status Pengiriman & Laporan Kendala Jalan Driver
 */
function submitDriverTripUpdate(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ensureTrackingSPJSheet(ss);
    var sheetSJ = ensureSuratJalanSheet(ss);

    var userId = (payload.userId || '').toString().trim();
    var namaDriver = (payload.namaDriver || '').toString().trim();
    var idSPJ = (payload.idSPJ || 'REGULER').toString().trim() || 'REGULER';
    var tujuanKlien = (payload.tujuanKlien || 'Internal PT. Petir').toString().trim() || 'Internal PT. Petir';
    var statusPerjalanan = (payload.statusPerjalanan || '').toString().trim();
    var kendalaDetail = (payload.kendalaDetail || '-').toString().trim() || '-';
    var estimasiETA = (payload.estimasiETA || '-').toString().trim() || '-';

    if (!userId || !statusPerjalanan) {
      return { success: false, message: 'Status perjalanan wajib dipilih.' };
    }

    var now = new Date();
    var fullTimeStr = Utilities.formatDate(now, 'Asia/Jakarta', 'dd/MM/yyyy HH:mm:ss');
    var dateCompact = Utilities.formatDate(now, 'Asia/Jakarta', 'yyyyMMdd');

    var cleanLat = normalizeCoordinate(payload.latitude, false);
    var cleanLong = normalizeCoordinate(payload.longitude, true);
    var mapsUrl = (cleanLat !== 0 && cleanLong !== 0)
      ? ('https://www.google.com/maps?q=' + cleanLat + ',' + cleanLong)
      : '-';
    var lokasiWilayah = getWilayahFromGoogleMaps(cleanLat, cleanLong);

    var newId = getNextSequentialId(sheet, 'TRK-' + dateCompact + '-', 0);
    sheet.appendRow([
      newId, idSPJ, userId, namaDriver, tujuanKlien, fullTimeStr,
      statusPerjalanan, kendalaDetail, estimasiETA, mapsUrl, lokasiWilayah, '-'
    ]);
    var insertedRow = sheet.getLastRow();

    var matchedSJRow = -1;
    if (idSPJ && idSPJ.indexOf('SJ-') === 0) {
      var sjRows = sheetSJ.getDataRange().getDisplayValues();
      for (var s = 1; s < sjRows.length; s++) {
        if (sjRows[s][0] === idSPJ) {
          matchedSJRow = s + 1;
          var summaryNote = kendalaDetail + (lokasiWilayah && lokasiWilayah !== 'Lokasi Tidak Terdeteksi' ? ' ' + lokasiWilayah : '');
          sheetSJ.getRange(matchedSJRow, 10, 1, 5).setValues([[
            statusPerjalanan,
            fullTimeStr,
            summaryNote,
            estimasiETA,
            mapsUrl
          ]]);
          break;
        }
      }
    }
    SpreadsheetApp.flush();

    var photoUrl = uploadBase64ImageFast(
      'Petir_Driver_Tracking',
      'TRK_' + userId + '_' + dateCompact + '.jpg',
      payload.photoBase64
    );
    if (photoUrl && photoUrl !== '-') {
      sheet.getRange(insertedRow, 12).setValue(photoUrl);
      if (matchedSJRow !== -1) {
        sheetSJ.getRange(matchedSJRow, 15).setValue(photoUrl);
      }
      SpreadsheetApp.flush();
    }

    return {
      success: true,
      message: 'Status perjalanan "' + statusPerjalanan + '" berhasil diperbarui (' + newId + ')!'
    };
  } catch (err) {
    return { success: false, message: 'Gagal menyimpan update perjalanan: ' + err.message };
  }
}

/**
 * 5. Simpan Evaluasi Kepuasan Layanan Bulanan dari Portal Rekanan (Client Feedback -> KPI)
 */
function submitClientServiceFeedback(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ensureClientFeedbackSheet_(ss);

    var userId = (payload.userId || '').toString().trim();
    var namaPic = (payload.namaPic || 'PIC Klien').toString().trim();
    var penempatanKlien = (payload.penempatanKlien || '').toString().trim();
    var month = ('0' + (payload.month || '01')).slice(-2);
    var year = (payload.year || '2026').toString().trim();
    var rating = Math.max(1, Math.min(5, parseInt(payload.rating, 10) || 5));
    var catatan = (payload.catatan || '').toString().trim();

    if (!penempatanKlien || !catatan) {
      return { success: false, message: 'Lokasi perusahaan klien dan catatan evaluasi wajib diisi.' };
    }

    var nowStr = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'dd/MM/yyyy HH:mm');
    var rows = sheet.getDataRange().getDisplayValues();
    for (var i = 1; i < rows.length; i++) {
      var rM = ('0' + rows[i][1]).slice(-2);
      var rY = rows[i][2].toString().trim();
      var rSite = (rows[i][3] || '').toString().trim().toLowerCase();
      if (rM === month && rY === year && rSite === penempatanKlien.toLowerCase()) {
        sheet.getRange(i + 1, 5, 1, 5).setValues([[userId, namaPic, rating.toString(), catatan, nowStr]]);
        SpreadsheetApp.flush();
        return {
          success: true,
          message: 'Evaluasi layanan periode ' + month + '/' + year + ' berhasil diperbarui! Masukan Anda otomatis terhubung ke KPI tim.'
        };
      }
    }

    var newId = getNextSequentialId(sheet, 'FBK-' + year + month + '-', 0);
    sheet.appendRow([
      newId, "'" + month, year, penempatanKlien, userId, namaPic, rating.toString(), catatan, nowStr
    ]);
    SpreadsheetApp.flush();

    return {
      success: true,
      message: 'Evaluasi kepuasan layanan bulanan berhasil dikirim (' + newId + ')! Terima kasih atas penilaian Anda.'
    };
  } catch (err) {
    return { success: false, message: 'Gagal menyimpan evaluasi layanan: ' + err.message };
  }
}

/**
 * 6. Portal Monitoring Terbatas Akun Rekanan (Client View)
 */
function getClientMonitoringDashboard(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetUsers = ss.getSheetByName('USERS');
    var sheetAbsensi = ss.getSheetByName('ABSENSI');
    var sheetTukar = ss.getSheetByName('TUKAR_SHIFT');
    var sheetIzin = ss.getSheetByName('PERIZINAN');
    var sheetCheckpoint = ss.getSheetByName('CHECKPOINT');
    var sheetTracking = ensureTrackingSPJSheet(ss);
    var sheetRoster = ss.getSheetByName('ROSTER_SHIFT');
    var sheetFeedback = ensureClientFeedbackSheet_(ss);

    if (!sheetUsers) {
      return { success: false, message: 'Database USERS tidak ditemukan.' };
    }

    var reqUserId = (payload && payload.userId) ? payload.userId.toString().trim() : '';
    var reqRole = (payload && payload.role) ? payload.role.toString().trim() : 'Rekanan';
    var filterDateIso = (payload && payload.filterDate) ? payload.filterDate.toString().trim() : '';
    var targetDateIndo = filterDateIso
      ? convertIsoDateToIndo(filterDateIso)
      : Utilities.formatDate(new Date(), 'Asia/Jakarta', 'dd/MM/yyyy');

    var uRows = sheetUsers.getDataRange().getDisplayValues();
    var verifiedClientPlacement = '';

    for (var v = 1; v < uRows.length; v++) {
      if (uRows[v][0] === reqUserId) {
        verifiedClientPlacement = (uRows[v][15] && uRows[v][15] !== '-') ? uRows[v][15].trim() : 'Internal PT. Petir';
        break;
      }
    }

    if ((isSystemMasterRoleServer_(reqRole) || isExecutiveManagerRoleServer_(reqRole)) && payload && payload.overrideClientName) {
      verifiedClientPlacement = payload.overrideClientName.trim();
    }

    if (!verifiedClientPlacement) {
      return { success: false, message: 'Lokasi penempatan klien tidak ditemukan pada akun Anda.' };
    }

    var assignedPersonnel = [];
    var assignedUserIds = {};
    for (var i = 1; i < uRows.length; i++) {
      var uId = uRows[i][0];
      var uRole = uRows[i][4];
      var uStatus = uRows[i][7];
      var uPlace = (uRows[i][15] && uRows[i][15] !== '-') ? uRows[i][15].trim() : 'Internal PT. Petir';

      if (uId && uStatus === 'Aktif' && uRole !== 'Rekanan' && !isSystemMasterRoleServer_(uRole)) {
        if (uPlace.toLowerCase() === verifiedClientPlacement.toLowerCase()) {
          assignedUserIds[uId] = true;
          assignedPersonnel.push({
            idUser: uId,
            nama: uRows[i][3],
            role: uRole,
            jabatan: uRows[i][5],
            noHp: (uRows[i][8] && uRows[i][8] !== '-') ? uRows[i][8] : '-'
          });
        }
      }
    }

    var todayRosterByUser = {};
    if (sheetRoster) {
      var rRows = sheetRoster.getDataRange().getDisplayValues();
      for (var r = 1; r < rRows.length; r++) {
        if (assignedUserIds[rRows[r][4]] && convertIsoDateToIndo(rRows[r][3]) === targetDateIndo) {
          todayRosterByUser[rRows[r][4]] = rRows[r][8] + ' (' + rRows[r][9] + ')';
        }
      }
    }

    var absensiByUser = {};
    if (sheetAbsensi) {
      var aRows = sheetAbsensi.getDataRange().getDisplayValues();
      for (var a = 1; a < aRows.length; a++) {
        var aUid = aRows[a][1];
        if (!assignedUserIds[aUid]) continue;
        var wIn = aRows[a][4] || '';
        var wOut = aRows[a][5] || '';
        if (wIn.indexOf(targetDateIndo) !== -1 || wOut.indexOf(targetDateIndo) !== -1) {
          absensiByUser[aUid] = {
            waktuMasuk: wIn,
            waktuKeluar: wOut,
            fotoMasuk: aRows[a][6],
            lokasiMasukMaps: aRows[a][8],
            lokasiWilayah: aRows[a][10],
            statusRadius: aRows[a][11],
            statusHadir: aRows[a][12]
          };
        }
      }
    }

    var leaveList = [];
    var leaveByUserToday = {};
    if (sheetIzin) {
      var iRows = sheetIzin.getDataRange().getDisplayValues();
      for (var iz = iRows.length - 1; iz >= 1; iz--) {
        var izUid = iRows[iz][1];
        if (!assignedUserIds[izUid]) continue;
        var stIzin = iRows[iz][7];
        if (stIzin === 'Rejected') continue;

        var mulaiIndo = convertIsoDateToIndo(iRows[iz][4]);
        var selesaiIndo = convertIsoDateToIndo(iRows[iz][5]);
        if (mulaiIndo === targetDateIndo || selesaiIndo === targetDateIndo) {
          leaveByUserToday[izUid] = iRows[iz][3] + ' (' + stIzin + ')';
        }

        if (leaveList.length < 15) {
          leaveList.push({
            idIzin: iRows[iz][0],
            nama: iRows[iz][2],
            tipeIzin: iRows[iz][3],
            tanggalMulai: mulaiIndo,
            tanggalSelesai: selesaiIndo,
            alasan: iRows[iz][6],
            statusApproval: stIzin
          });
        }
      }
    }

    var personnelStatusList = [];
    var countHadir = 0;
    var countTelat = 0;
    var countBelumAbsen = 0;

    for (var p = 0; p < assignedPersonnel.length; p++) {
      var emp = assignedPersonnel[p];
      var abs = absensiByUser[emp.idUser];
      var izInfo = leaveByUserToday[emp.idUser];
      var rosterInfo = todayRosterByUser[emp.idUser] || 'Jadwal Reguler';

      var statusBadge = 'Belum Absen';
      var isLate = false;
      if (abs) {
        countHadir++;
        isLate = (abs.statusHadir && abs.statusHadir.indexOf('Terlambat') !== -1);
        if (isLate) countTelat++;
        statusBadge = isLate ? 'Terlambat' : 'Hadir Tepat Waktu';
      } else if (izInfo) {
        statusBadge = izInfo;
      } else {
        countBelumAbsen++;
      }

      personnelStatusList.push({
        idUser: emp.idUser,
        nama: emp.nama,
        role: emp.role,
        jabatan: emp.jabatan,
        noHp: emp.noHp,
        jadwalRoster: rosterInfo,
        statusKehadiran: statusBadge,
        isLate: isLate,
        waktuMasuk: abs ? abs.waktuMasuk : '-',
        waktuKeluar: abs ? (abs.waktuKeluar || 'Masih Bertugas') : '-',
        statusHadirDetail: abs ? abs.statusHadir : (izInfo || 'Belum melakukan presensi'),
        statusRadius: abs ? abs.statusRadius : '-',
        lokasiWilayah: abs ? abs.lokasiWilayah : '-',
        lokasiMasukMaps: abs ? abs.lokasiMasukMaps : '-',
        fotoMasuk: abs ? abs.fotoMasuk : '-'
      });
    }

    var shiftSwaps = [];
    if (sheetTukar) {
      var tRows = sheetTukar.getDataRange().getDisplayValues();
      for (var t = tRows.length - 1; t >= 1; t--) {
        if (!tRows[t][0]) continue;
        if (assignedUserIds[tRows[t][3]] || assignedUserIds[tRows[t][5]]) {
          shiftSwaps.push({
            idTukar: tRows[t][0],
            jenisPengajuan: tRows[t][2],
            namaPemohon: tRows[t][4],
            namaPengganti: tRows[t][6],
            tanggalShift: convertIsoDateToIndo(tRows[t][7]),
            shiftPemohon: tRows[t][8],
            shiftPengganti: tRows[t][9],
            alasan: tRows[t][10],
            statusRekan: tRows[t][11],
            statusHRD: tRows[t][12]
          });
          if (shiftSwaps.length >= 15) break;
        }
      }
    }

    var checkpoints = [];
    if (sheetCheckpoint) {
      var cRows = sheetCheckpoint.getDataRange().getDisplayValues();
      for (var c = cRows.length - 1; c >= 1; c--) {
        if (assignedUserIds[cRows[c][1]]) {
          checkpoints.push({
            idCheckpoint: cRows[c][0],
            nama: cRows[c][2],
            role: cRows[c][3],
            waktuCheck: cRows[c][4],
            lokasiWilayah: cRows[c][7],
            fotoBukti: cRows[c][8],
            catatan: cRows[c][9]
          });
          if (checkpoints.length >= 15) break;
        }
      }
    }

    var driverTrips = [];
    if (sheetTracking) {
      var trRows = sheetTracking.getDataRange().getDisplayValues();
      for (var tr = trRows.length - 1; tr >= 1; tr--) {
        if (!trRows[tr][0]) continue;
        var isAssignedDrv = !!assignedUserIds[trRows[tr][2]];
        var isDestClient = (trRows[tr][4] || '').trim().toLowerCase() === verifiedClientPlacement.toLowerCase();
        if (isAssignedDrv || isDestClient) {
          driverTrips.push({
            idTracking: trRows[tr][0],
            idSPJ: trRows[tr][1],
            namaDriver: trRows[tr][3],
            tujuanKlien: trRows[tr][4],
            waktuUpdate: trRows[tr][5],
            statusPerjalanan: trRows[tr][6],
            kendalaDetail: trRows[tr][7],
            estimasiETA: trRows[tr][8],
            lokasiMaps: trRows[tr][9],
            lokasiWilayah: trRows[tr][10],
            fotoBukti: trRows[tr][11]
          });
          if (driverTrips.length >= 20) break;
        }
      }
    }

    var monthNames = {
      '01': 'Januari', '02': 'Februari', '03': 'Maret', '04': 'April',
      '05': 'Mei', '06': 'Juni', '07': 'Juli', '08': 'Agustus',
      '09': 'September', '10': 'Oktober', '11': 'November', '12': 'Desember'
    };
    var clientFeedbacks = [];
    if (sheetFeedback) {
      var fbRows = sheetFeedback.getDataRange().getDisplayValues();
      for (var fb = fbRows.length - 1; fb >= 1; fb--) {
        if (!fbRows[fb][0]) continue;
        var fbSite = (fbRows[fb][3] || '').trim();
        if (fbSite.toLowerCase() === verifiedClientPlacement.toLowerCase()) {
          var fbM = ('0' + fbRows[fb][1]).slice(-2);
          var fbY = fbRows[fb][2].toString().trim();
          clientFeedbacks.push({
            idFeedback: fbRows[fb][0],
            periodeBulan: fbM,
            periodeTahun: fbY,
            periodeLabel: (monthNames[fbM] || fbM) + ' ' + fbY,
            penempatanKlien: fbSite,
            namaPic: fbRows[fb][5],
            rating: parseInt(fbRows[fb][6], 10) || 5,
            catatan: fbRows[fb][7],
            waktuSubmit: fbRows[fb][8]
          });
        }
      }
    }

    return {
      success: true,
      penempatanKlien: verifiedClientPlacement,
      targetDateIndo: targetDateIndo,
      summary: {
        totalPersonel: assignedPersonnel.length,
        hadir: countHadir,
        terlambat: countTelat,
        belumAbsen: countBelumAbsen
      },
      personnelStatus: personnelStatusList,
      shiftSwaps: shiftSwaps,
      leaveList: leaveList,
      checkpoints: checkpoints,
      driverTrips: driverTrips,
      clientFeedbacks: clientFeedbacks
    };
  } catch (err) {
    return { success: false, message: 'Gagal memuat dashboard monitoring rekanan: ' + err.message };
  }
}
