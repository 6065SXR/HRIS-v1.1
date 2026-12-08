/**
 * ============================================================================
 * MODUL BACKEND (8/8): PORTAL MONITORING AKUN REKANAN (CLIENT VIEW)
 *                     & LIVE TRACKING STATUS / KENDALA PERJALANAN DRIVER
 * File: code_rekanan_tracking.gs
 * ============================================================================
 */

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

/**
 * 1. Ambil Daftar SPJ Driver, Tujuan Klien & Riwayat Update Perjalanan
 */
function getDriverTripWorkspaceData(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetTracking = ensureTrackingSPJSheet(ss);
    var sheetSPJ = ss.getSheetByName('SPJ');
    var sheetLokasi = ss.getSheetByName('LOKASI_ABSENSI');

    var userId = (payload && payload.userId) ? payload.userId.toString().trim() : '';
    var role = (payload && payload.role) ? payload.role.toString().trim() : 'Driver';

    var spjList = [];
    if (sheetSPJ) {
      var sRows = sheetSPJ.getDataRange().getDisplayValues();
      for (var s = sRows.length - 1; s >= 1; s--) {
        if (!sRows[s][0]) continue;
        if (role === 'Super Admin' || sRows[s][1] === userId) {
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
      if (role === 'Super Admin' || !userId || tRows[i][2] === userId) {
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
 * 2. Simpan Update Status Pengiriman & Laporan Kendala Jalan Driver (Database-First Write)
 */
function submitDriverTripUpdate(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ensureTrackingSPJSheet(ss);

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

    // Langkah 1: Simpan laporan ke Google Sheets terlebih dahulu agar tidak hilang saat sinyal lemah
    var newId = getNextSequentialId(sheet, 'TRK-' + dateCompact + '-', 0);
    sheet.appendRow([
      newId, idSPJ, userId, namaDriver, tujuanKlien, fullTimeStr,
      statusPerjalanan, kendalaDetail, estimasiETA, mapsUrl, lokasiWilayah, '-'
    ]);
    var insertedRow = sheet.getLastRow();
    SpreadsheetApp.flush();

    // Langkah 2: Unggah foto bukti ke Google Drive lalu perbarui kolom Foto_Bukti
    var photoUrl = uploadBase64ImageFast(
      'Petir_Driver_Tracking',
      'TRK_' + userId + '_' + dateCompact + '.jpg',
      payload.photoBase64
    );
    if (photoUrl && photoUrl !== '-') {
      sheet.getRange(insertedRow, 12).setValue(photoUrl);
      SpreadsheetApp.flush();
    }

    return {
      success: true,
      message: 'Update perjalanan "' + statusPerjalanan + '" berhasil dikirim (' + newId + ')!'
    };
  } catch (err) {
    return { success: false, message: 'Gagal menyimpan update perjalanan: ' + err.message };
  }
}

/**
 * 3. Portal Monitoring Terbatas Akun Rekanan (Client View)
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

    if (reqRole === 'Super Admin' && payload && payload.overrideClientName) {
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

      if (uId && uStatus === 'Aktif' && (uRole === 'Security' || uRole === 'Driver')) {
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
      driverTrips: driverTrips
    };
  } catch (err) {
    return { success: false, message: 'Gagal memuat dashboard monitoring rekanan: ' + err.message };
  }
}
