/**
 * ============================================================================
 * MODUL BACKEND (1/8): PRESENSI (DATABASE-FIRST), EVALUASI SHIFT,
 *                     DASHBOARD & KOREKSI ABSENSI
 * File: code_presensi.gs
 * ============================================================================
 */

function formatLateDuration(totalMinutes) {
  var mins = Math.max(0, Math.round(totalMinutes || 0));
  if (mins <= 0) return '0 Menit';
  var hours = Math.floor(mins / 60);
  var remMins = mins % 60;
  if (hours > 0 && remMins > 0) {
    return hours + ' Jam ' + remMins + ' Menit';
  } else if (hours > 0) {
    return hours + ' Jam';
  } else {
    return remMins + ' Menit';
  }
}

function parseLateMinutesFromStatus(statusStr) {
  if (!statusStr) return 0;
  var str = statusStr.toString();
  if (str.indexOf('Terlambat') === -1) return 0;

  var hMatch = str.match(/(\d+)\s*Jam/i);
  var mMatch = str.match(/(\d+)\s*Menit/i);
  if (hMatch || mMatch) {
    var h = hMatch ? parseInt(hMatch[1], 10) : 0;
    var m = mMatch ? parseInt(mMatch[1], 10) : 0;
    return (h * 60) + m;
  }

  var legacyMatch = str.match(/\+(\d+)m/i);
  if (legacyMatch) {
    return parseInt(legacyMatch[1], 10) || 0;
  }
  return 0;
}

function buildGoogleMapsPointUrl(lat, long) {
  var cleanLat = normalizeCoordinate(lat, false);
  var cleanLong = normalizeCoordinate(long, true);
  if (cleanLat !== 0 && cleanLong !== 0) {
    return 'https://www.google.com/maps?q=' + cleanLat + ',' + cleanLong;
  }
  return '-';
}

/**
 * Logika Evaluasi Shift Kerja Dinamis
 * Urutan Prioritas:
 * 1. Tukar / Ganti Shift Approved (TUKAR_SHIFT)
 * 2. Jadwal Roster Shift Bulanan (ROSTER_SHIFT)
 * 3. Master Shift Dinamis Terdekat (SHIFTS)
 */
function findMatchingShift(userRole, checkInDate, userId) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('SHIFTS');
  var defaultShift = {
    namaShift: 'Standar Office',
    jamMasuk: '08:30',
    jamKeluar: '17:00',
    toleransiMenit: 15,
    isLate: false,
    diffMinutes: 0
  };

  if (!sheet) return defaultShift;

  var rows = sheet.getDataRange().getDisplayValues();
  var candidateShifts = [];
  var allShiftsByName = {};
  var allShiftsById = {};

  for (var i = 1; i < rows.length; i++) {
    var sObj = {
      idShift: rows[i][0],
      namaShift: rows[i][1],
      roleTarget: rows[i][2],
      jamMasuk: rows[i][3],
      jamKeluar: rows[i][4],
      toleransiMenit: parseInt(rows[i][5], 10) || 15
    };
    if (sObj.idShift) {
      allShiftsById[sObj.idShift.toUpperCase()] = sObj;
    }
    if (sObj.namaShift) {
      allShiftsByName[sObj.namaShift.toLowerCase()] = sObj;
    }
    if (sObj.roleTarget === userRole || sObj.roleTarget === 'All' || userRole === 'Super Admin') {
      candidateShifts.push(sObj);
    }
  }

  var curH = checkInDate.getHours();
  var curM = checkInDate.getMinutes();
  var curTotalMinutes = curH * 60 + curM;
  var todayIndo = Utilities.formatDate(checkInDate, 'Asia/Jakarta', 'dd/MM/yyyy');

  var forcedShift = null;
  var forcedLabelTag = '';

  // Prioritas 1: Cek Tukar / Ganti Shift Approved pada tanggal check-in
  if (userId) {
    var sheetTukar = ss.getSheetByName('TUKAR_SHIFT');
    if (sheetTukar) {
      var tRows = sheetTukar.getDataRange().getDisplayValues();
      for (var t = tRows.length - 1; t >= 1; t--) {
        if (tRows[t][12] === 'Approved') {
          var tDateIndo = convertIsoDateToIndo(tRows[t][7]);
          if (tDateIndo === todayIndo) {
            var jenis = tRows[t][2] || '';
            var pemohonId = tRows[t][3];
            var penggantiId = tRows[t][5];
            var shiftPemohonName = (tRows[t][8] || '').trim().toLowerCase();
            var shiftPenggantiName = (tRows[t][9] || '').trim().toLowerCase();

            if (penggantiId === userId && allShiftsByName[shiftPemohonName]) {
              forcedShift = allShiftsByName[shiftPemohonName];
              forcedLabelTag = ' [Ganti Shift]';
              break;
            } else if (pemohonId === userId && jenis.indexOf('Tukar') !== -1 && allShiftsByName[shiftPenggantiName]) {
              forcedShift = allShiftsByName[shiftPenggantiName];
              forcedLabelTag = ' [Tukar Shift]';
              break;
            }
          }
        }
      }
    }
  }

  // Prioritas 2: Cek Jadwal Roster Shift Bulanan (ROSTER_SHIFT) jika tidak ada Tukar Shift
  if (!forcedShift && userId) {
    var sheetRoster = ss.getSheetByName('ROSTER_SHIFT');
    if (sheetRoster) {
      var rRows = sheetRoster.getDataRange().getDisplayValues();
      for (var r = rRows.length - 1; r >= 1; r--) {
        if (rRows[r][4] === userId) {
          var rDateIndo = convertIsoDateToIndo(rRows[r][3]);
          if (rDateIndo === todayIndo) {
            var rShiftId = (rRows[r][7] || '').trim().toUpperCase();
            var rShiftName = (rRows[r][8] || '').trim();
            if (rShiftId === 'OFF' || rShiftName.toLowerCase().indexOf('libur') !== -1 || rShiftName.toLowerCase() === 'off') {
              return {
                namaShift: 'Jadwal Libur / Off Duty (Roster)',
                jamMasuk: '00:00',
                jamKeluar: '23:59',
                toleransiMenit: 999,
                isLate: false,
                diffMinutes: 0
              };
            }
            if (allShiftsById[rShiftId]) {
              forcedShift = allShiftsById[rShiftId];
              forcedLabelTag = ' [Roster]';
            } else if (allShiftsByName[rShiftName.toLowerCase()]) {
              forcedShift = allShiftsByName[rShiftName.toLowerCase()];
              forcedLabelTag = ' [Roster]';
            }
            break;
          }
        }
      }
    }
  }

  // Prioritas 3: Cari Shift Terdekat dari Master SHIFTS
  var bestShift = forcedShift || (candidateShifts.length > 0 ? candidateShifts[0] : defaultShift);
  if (!forcedShift && candidateShifts.length > 0) {
    var smallestDiff = 999999;
    for (var c = 0; c < candidateShifts.length; c++) {
      var s = candidateShifts[c];
      var parts = s.jamMasuk.split(':');
      var sMinutes = parseInt(parts[0], 10) * 60 + parseInt(parts[1], 10);

      var diff = Math.abs(curTotalMinutes - sMinutes);
      if (diff > 720) {
        diff = 1440 - diff;
      }
      if (diff < smallestDiff) {
        smallestDiff = diff;
        bestShift = s;
      }
    }
  }

  var shiftInParts = bestShift.jamMasuk.split(':');
  var shiftTargetMinutes = parseInt(shiftInParts[0], 10) * 60 + parseInt(shiftInParts[1], 10);
  var diffFromShift = curTotalMinutes - shiftTargetMinutes;

  if (diffFromShift < -720) diffFromShift += 1440;
  if (diffFromShift > 720) diffFromShift -= 1440;

  var isLate = diffFromShift > bestShift.toleransiMenit;
  return {
    namaShift: bestShift.namaShift + forcedLabelTag,
    jamMasuk: bestShift.jamMasuk,
    jamKeluar: bestShift.jamKeluar,
    toleransiMenit: bestShift.toleransiMenit,
    isLate: isLate,
    diffMinutes: diffFromShift
  };
}

/**
 * Presensi Selfie Kamera & Watermark GPS Multi-Cabang (Database-First Write)
 * Menulis log absensi ke Google Sheets terlebih dahulu agar 100% tercatat,
 * lalu memperbarui tautan foto setelah file tersimpan di Google Drive.
 */
function submitPresensi(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetAbsensi = ss.getSheetByName('ABSENSI');
    var sheetLokasi = ss.getSheetByName('LOKASI_ABSENSI');

    var now = new Date();
    var todayStr = Utilities.formatDate(now, 'Asia/Jakarta', 'dd/MM/yyyy');
    var fullTimeStr = Utilities.formatDate(now, 'Asia/Jakarta', 'dd/MM/yyyy HH:mm:ss');
    var dateCompact = Utilities.formatDate(now, 'Asia/Jakarta', 'yyyyMMdd');
    var isSuperAdmin = (payload.role === 'Super Admin');
    var minWorkMs = 9 * 60 * 60 * 1000;

    var dataAbsensi = sheetAbsensi.getDataRange().getDisplayValues();

    if (payload.type === 'IN' && !isSuperAdmin) {
      for (var cIn = dataAbsensi.length - 1; cIn >= 1; cIn--) {
        if (dataAbsensi[cIn][1] === payload.userId && dataAbsensi[cIn][4].indexOf(todayStr) !== -1) {
          return {
            success: false,
            message: 'Anda sudah melakukan Absen Masuk hari ini pada ' + dataAbsensi[cIn][4] + '.'
          };
        }
      }
    }

    var foundRow = -1;
    if (payload.type === 'OUT') {
      for (var r = dataAbsensi.length - 1; r >= 1; r--) {
        if (dataAbsensi[r][1] === payload.userId && dataAbsensi[r][4]) {
          var isSameDate = (dataAbsensi[r][4].indexOf(todayStr) !== -1);
          var isOpenOvernight = false;
          if (!isSameDate && !dataAbsensi[r][5]) {
            var parsedIn = parseIndoDateTimeServer(dataAbsensi[r][4]);
            if (parsedIn) {
              var elapsedMs = now.getTime() - parsedIn.getTime();
              if (elapsedMs >= 0 && elapsedMs <= (18 * 60 * 60 * 1000)) {
                isOpenOvernight = true;
              }
            }
          }
          if (isSameDate || isOpenOvernight) {
            foundRow = r + 1;
            break;
          }
        }
      }

      if (!isSuperAdmin) {
        if (foundRow === -1) {
          return {
            success: false,
            message: 'Anda belum melakukan Absen Masuk hari ini. Silakan Absen Masuk terlebih dahulu.'
          };
        }
        if (dataAbsensi[foundRow - 1][5] && dataAbsensi[foundRow - 1][5].trim() !== '') {
          return {
            success: false,
            message: 'Anda sudah melakukan Absen Pulang hari ini pada ' + dataAbsensi[foundRow - 1][5] + '.'
          };
        }

        var checkInDate = parseIndoDateTimeServer(dataAbsensi[foundRow - 1][4]);
        if (checkInDate) {
          var minCheckoutDate = new Date(checkInDate.getTime() + minWorkMs);
          if (now.getTime() < minCheckoutDate.getTime()) {
            var remMs = minCheckoutDate.getTime() - now.getTime();
            var remTotalMinutes = Math.ceil(remMs / 60000);
            var remHours = Math.floor(remTotalMinutes / 60);
            var remMins = remTotalMinutes % 60;
            var minOutFormatted = Utilities.formatDate(minCheckoutDate, 'Asia/Jakarta', 'HH:mm');
            var sisaText = (remHours > 0 ? remHours + ' jam ' : '') + remMins + ' menit';

            return {
              success: false,
              message: 'Terikat kerja 9 jam! Anda baru dapat Absen Pulang mulai pukul ' + minOutFormatted + ' WIB (sisa ' + sisaText + ').'
            };
          }
        }
      }
    }

    var cleanLat = normalizeCoordinate(payload.latitude, false);
    var cleanLong = normalizeCoordinate(payload.longitude, true);
    var mapsPointLink = buildGoogleMapsPointUrl(cleanLat, cleanLong);
    var lokasiWilayah = getWilayahFromGoogleMaps(cleanLat, cleanLong);

    var nearestOffice = null;
    var minDistance = 99999999;
    var isInside = false;

    if (sheetLokasi && cleanLat !== 0 && cleanLong !== 0) {
      var locRows = sheetLokasi.getDataRange().getDisplayValues();
      for (var l = 1; l < locRows.length; l++) {
        var lat = normalizeCoordinate(locRows[l][2], false);
        var lon = normalizeCoordinate(locRows[l][3], true);
        var rad = parseFloat(locRows[l][4]) || 150;
        var d = haversineDistance(cleanLat, cleanLong, lat, lon);
        if (d < minDistance) {
          minDistance = d;
          nearestOffice = { nama: locRows[l][1], radius: rad, distance: d };
        }
      }
    }

    var statusRadius = 'Luar Area (GPS Tidak Terkunci)';
    if (nearestOffice) {
      isInside = (nearestOffice.distance <= nearestOffice.radius);
      statusRadius = isInside
        ? 'Dalam Radius (' + nearestOffice.nama + ' - ' + nearestOffice.distance + 'm)'
        : 'Luar Area (' + nearestOffice.nama + ' - ' + nearestOffice.distance + 'm)';
    }

    var photoFileName = 'ABS_' + payload.userId + '_' + dateCompact + '_' + payload.type + '.jpg';

    if (payload.type === 'IN') {
      var shiftEval = findMatchingShift(payload.role, now, payload.userId);
      var lateFormatted = formatLateDuration(shiftEval.diffMinutes);
      var statusHadir = shiftEval.isLate
        ? 'Terlambat (' + lateFormatted + ' - ' + shiftEval.namaShift + ')'
        : 'Hadir Tepat Waktu (' + shiftEval.namaShift + ')';

      // Langkah 1: Tulis ke Google Sheets terlebih dahulu agar dijamin tercatat
      var newId = getNextSequentialId(sheetAbsensi, 'ABS-' + dateCompact + '-', 0);
      sheetAbsensi.appendRow([
        newId, payload.userId, payload.nama, payload.role, fullTimeStr, '',
        '-', '', mapsPointLink, '',
        lokasiWilayah, statusRadius, statusHadir
      ]);
      var insertedRowIn = sheetAbsensi.getLastRow();
      SpreadsheetApp.flush();

      // Langkah 2: Unggah foto ke Google Drive lalu perbarui kolom Foto_Masuk
      var photoUrlIn = uploadBase64ImageFast('Petir_Presensi_Photos', photoFileName, payload.photoBase64);
      if (photoUrlIn && photoUrlIn !== '-') {
        sheetAbsensi.getRange(insertedRowIn, 7).setValue(photoUrlIn);
        SpreadsheetApp.flush();
      }

      return {
        success: true,
        message: shiftEval.isLate
          ? 'Absen Masuk dicatat [' + shiftEval.namaShift + '] • Telat ' + lateFormatted
          : 'Absen Masuk berhasil dicatat [' + shiftEval.namaShift + ']!'
      };
    } else {
      if (foundRow !== -1) {
        // Langkah 1: Tulis waktu & titik GPS keluar terlebih dahulu
        sheetAbsensi.getRange(foundRow, 6).setValue(fullTimeStr);
        sheetAbsensi.getRange(foundRow, 10).setValue(mapsPointLink);
        SpreadsheetApp.flush();

        // Langkah 2: Unggah foto ke Google Drive lalu perbarui kolom Foto_Keluar
        var photoUrlOut = uploadBase64ImageFast('Petir_Presensi_Photos', photoFileName, payload.photoBase64);
        if (photoUrlOut && photoUrlOut !== '-') {
          sheetAbsensi.getRange(foundRow, 8).setValue(photoUrlOut);
          SpreadsheetApp.flush();
        }
        return { success: true, message: 'Absen Pulang berhasil dicatat!' };
      } else {
        var outId = getNextSequentialId(sheetAbsensi, 'ABS-' + dateCompact + '-', 0);
        sheetAbsensi.appendRow([
          outId, payload.userId, payload.nama, payload.role, '', fullTimeStr,
          '', '-', '-', mapsPointLink,
          lokasiWilayah, statusRadius, 'Pulang Langsung'
        ]);
        var insertedRowOut = sheetAbsensi.getLastRow();
        SpreadsheetApp.flush();

        var photoUrlDirectOut = uploadBase64ImageFast('Petir_Presensi_Photos', photoFileName, payload.photoBase64);
        if (photoUrlDirectOut && photoUrlDirectOut !== '-') {
          sheetAbsensi.getRange(insertedRowOut, 8).setValue(photoUrlDirectOut);
          SpreadsheetApp.flush();
        }
        return { success: true, message: 'Absen Pulang berhasil dicatat!' };
      }
    }
  } catch (err) {
    return { success: false, message: 'Gagal mencatat presensi: ' + err.message };
  }
}

/**
 * Statistik Dashboard Utama PT. Petir
 */
function getDashboardStats(userId, userRole) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetAbsensi = ss.getSheetByName('ABSENSI');
    var sheetUsers = ss.getSheetByName('USERS');
    var sheetIzin = ss.getSheetByName('PERIZINAN');

    var now = new Date();
    var todayStr = Utilities.formatDate(now, 'Asia/Jakarta', 'dd/MM/yyyy');
    var stats = {
      masuk: '--:--',
      keluar: '--:--',
      terlambat: '0 Kali',
      totalKehadiran: '0 Hari',
      sisaCuti: 12,
      waktuMasukFull: '',
      waktuKeluarFull: '',
      izinDisetujui: 0
    };

    if (sheetUsers) {
      var uRows = sheetUsers.getDataRange().getDisplayValues();
      for (var u = 1; u < uRows.length; u++) {
        if (uRows[u][0] === userId) {
          stats.sisaCuti = parseInt(uRows[u][6], 10) || 0;
          break;
        }
      }
    }

    var approvedLeaveDays = 0;
    if (sheetIzin) {
      var iRows = sheetIzin.getDataRange().getDisplayValues();
      for (var iz = 1; iz < iRows.length; iz++) {
        if (iRows[iz][1] === userId && iRows[iz][7] === 'Approved') {
          approvedLeaveDays += calculateWorkingDays(iRows[iz][4], iRows[iz][5]);
        }
      }
    }
    stats.izinDisetujui = approvedLeaveDays;

    if (sheetAbsensi) {
      var aRows = sheetAbsensi.getDataRange().getDisplayValues();
      var attendCount = 0;
      var lateCount = 0;

      for (var a = 1; a < aRows.length; a++) {
        var rUser = aRows[a][1];
        var rIn = aRows[a][4];
        var rOut = aRows[a][5];
        var rStatus = aRows[a][12];

        if (rUser === userId) {
          attendCount++;
          if (rStatus && rStatus.indexOf('Terlambat') !== -1) {
            lateCount++;
          }

          var isTodayIn = (rIn && rIn.indexOf(todayStr) !== -1);
          var isOvernightOpen = false;
          if (!isTodayIn && rIn && !rOut) {
            var parsedIn = parseIndoDateTimeServer(rIn);
            if (parsedIn) {
              var diffMs = now.getTime() - parsedIn.getTime();
              if (diffMs >= 0 && diffMs <= (18 * 60 * 60 * 1000)) {
                isOvernightOpen = true;
              }
            }
          }

          if (isTodayIn || isOvernightOpen) {
            var inParts = rIn.split(' ');
            stats.masuk = (inParts.length > 1) ? inParts[1].substring(0, 5) : rIn;
            stats.waktuMasukFull = rIn;
            stats.waktuKeluarFull = rOut || '';
          }
          if (rOut && rOut.indexOf(todayStr) !== -1) {
            var outParts = rOut.split(' ');
            stats.keluar = (outParts.length > 1) ? outParts[1].substring(0, 5) : rOut;
            stats.waktuKeluarFull = rOut;
          }
        }
      }
      stats.totalKehadiran = attendCount + ' Hari' + (approvedLeaveDays > 0 ? ' (+' + approvedLeaveDays + ' Izin)' : '');
      stats.terlambat = lateCount + ' Kali';
    }

    return { success: true, stats: stats };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

/**
 * Riwayat Presensi Kalender dengan Proteksi Hak Akses (RBAC) & Filter per Karyawan
 */
function getAttendanceMonitoring(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('ABSENSI');
    if (!sheet) return { success: true, data: [] };

    var rows = sheet.getDataRange().getDisplayValues();
    var requestingRole = (payload && payload.requestingRole) ? payload.requestingRole : 'Super Admin';
    var filterRole = (payload && payload.filterRole) ? payload.filterRole : 'All';
    var filterUserId = (payload && payload.filterUserId) ? payload.filterUserId : '';
    var filterDate = (payload && payload.filterDate) ? payload.filterDate : 'ALL';
    var filterDateIndo = (filterDate && filterDate !== 'ALL') ? convertIsoDateToIndo(filterDate) : '';

    if (requestingRole !== 'Super Admin') {
      filterRole = requestingRole;
    }

    var list = [];
    for (var i = rows.length - 1; i >= 1; i--) {
      var rUserId = rows[i][1];
      var rRole = rows[i][3];
      var rIn = rows[i][4] || '';
      var rOut = rows[i][5] || '';

      if (filterRole !== 'All' && rRole !== filterRole) continue;
      if (filterUserId && rUserId !== filterUserId) continue;
      if (filterDateIndo && rIn.indexOf(filterDateIndo) === -1 && rOut.indexOf(filterDateIndo) === -1) continue;

      list.push({
        idAbsensi: rows[i][0],
        idUser: rUserId,
        nama: rows[i][2],
        role: rRole,
        waktuMasuk: rIn,
        waktuKeluar: rOut,
        fotoMasuk: rows[i][6],
        fotoKeluar: rows[i][7],
        lokasiMasukMaps: rows[i][8],
        lokasiKeluarMaps: rows[i][9],
        lokasiWilayah: rows[i][10],
        statusRadius: rows[i][11],
        statusHadir: rows[i][12]
      });
    }
    return { success: true, data: list };
  } catch (err) {
    return { success: false, message: err.message, data: [] };
  }
}

/**
 * Modul Koreksi Presensi
 */
function getMaxKoreksiLimitByRole(role) {
  if (role === 'Driver' || role === 'Security') return 3;
  if (role === 'Staff') return 7;
  return 99;
}

function getUserMonthlyKoreksiStats(sheet, userId, role, refDateIndo) {
  var maxLimit = getMaxKoreksiLimitByRole(role);
  if (!sheet || !userId) {
    return { usedCount: 0, approvedCount: 0, maxLimit: maxLimit, remaining: maxLimit, isLimitReached: false };
  }

  var targetMonthYear = '';
  if (refDateIndo && refDateIndo.indexOf('/') !== -1) {
    var parts = refDateIndo.split('/');
    if (parts.length === 3) {
      targetMonthYear = parts[1] + '/' + parts[2];
    }
  }
  if (!targetMonthYear) {
    targetMonthYear = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'MM/yyyy');
  }

  var rows = sheet.getDataRange().getDisplayValues();
  var usedCount = 0;
  var approvedCount = 0;

  for (var i = 1; i < rows.length; i++) {
    if (rows[i][2] === userId) {
      var rowStatus = rows[i][10];
      if (rowStatus !== 'Rejected') {
        var rowDateIndo = convertIsoDateToIndo(rows[i][5]);
        var rParts = rowDateIndo.split('/');
        var rowMonthYear = (rParts.length === 3) ? (rParts[1] + '/' + rParts[2]) : targetMonthYear;
        if (rowMonthYear === targetMonthYear) {
          usedCount++;
          if (rowStatus === 'Approved') {
            approvedCount++;
          }
        }
      }
    }
  }

  var isReached = (role !== 'Super Admin') && (usedCount >= maxLimit);
  return {
    usedCount: usedCount,
    approvedCount: approvedCount,
    maxLimit: maxLimit,
    remaining: Math.max(0, maxLimit - usedCount),
    isLimitReached: isReached
  };
}

function submitKoreksiAbsensi(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('KOREKSI_ABSENSI');
    if (!sheet) {
      return { success: false, message: 'Tabel KOREKSI_ABSENSI belum diinisialisasi. Jalankan setupDatabase() terlebih dahulu.' };
    }

    var now = new Date();
    var dateCompact = Utilities.formatDate(now, 'Asia/Jakarta', 'yyyyMMdd');
    var tanggalIndo = convertIsoDateToIndo(payload.tanggalAbsen);

    if (!tanggalIndo || !payload.jamBaru || !payload.alasan) {
      return { success: false, message: 'Tanggal absen, jam koreksi, dan alasan wajib diisi lengkap.' };
    }

    var quotaStats = getUserMonthlyKoreksiStats(sheet, payload.userId, payload.role, tanggalIndo);
    if (payload.role !== 'Super Admin' && quotaStats.isLimitReached) {
      return {
        success: false,
        message: 'Batas maksimal koreksi presensi (' + quotaStats.maxLimit + ' kali/bulan) untuk role ' + payload.role + ' sudah tercapai!'
      };
    }

    var photoUrl = uploadBase64ImageFast(
      'Petir_Koreksi_Absensi',
      'KOR_' + payload.userId + '_' + dateCompact + '.jpg',
      payload.photoBase64
    );

    var newId = getNextSequentialId(sheet, 'KOR-' + dateCompact + '-', 0);
    sheet.appendRow([
      newId,
      payload.idAbsensi || '-',
      payload.userId,
      payload.nama,
      payload.role,
      tanggalIndo,
      payload.jenisKoreksi || 'Check Out',
      payload.jamBaru,
      payload.alasan,
      photoUrl,
      'Pending'
    ]);
    SpreadsheetApp.flush();

    var sisaSetelahKirim = Math.max(0, quotaStats.maxLimit - (quotaStats.usedCount + 1));
    var infoSisa = (payload.role === 'Super Admin') ? '' : ' (Sisa kuota bulan ini: ' + sisaSetelahKirim + 'x)';
    return { success: true, message: 'Pengajuan koreksi presensi berhasil dikirim (' + newId + ')' + infoSisa + '!' };
  } catch (err) {
    return { success: false, message: 'Gagal mengajukan koreksi: ' + err.message };
  }
}

function getKoreksiAbsensiList(arg1, arg2) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('KOREKSI_ABSENSI');
    if (!sheet) return { success: true, data: [], quotaInfo: null };

    var userId = '';
    var role = 'Super Admin';
    if (arg1 && typeof arg1 === 'object') {
      userId = arg1.userId || '';
      role = arg1.role || 'Staff';
    } else if (typeof arg1 === 'string') {
      userId = arg1;
      role = arg2 || 'Staff';
    }

    var quotaInfo = userId ? getUserMonthlyKoreksiStats(sheet, userId, role, '') : null;
    var rows = sheet.getDataRange().getDisplayValues();
    var list = [];
    for (var i = rows.length - 1; i >= 1; i--) {
      if (role === 'Super Admin' || !userId || rows[i][2] === userId) {
        var rowUserId = rows[i][2];
        var rowRole = rows[i][4];
        var rowDateIndo = convertIsoDateToIndo(rows[i][5]);
        var rowQuota = getUserMonthlyKoreksiStats(sheet, rowUserId, rowRole, rowDateIndo);

        list.push({
          idKoreksi: rows[i][0],
          idAbsensi: rows[i][1],
          idUser: rowUserId,
          nama: rows[i][3],
          role: rowRole,
          tanggalAbsen: rows[i][5],
          jenisKoreksi: rows[i][6],
          jamBaru: rows[i][7],
          alasan: rows[i][8],
          fotoBukti: rows[i][9],
          statusApproval: rows[i][10],
          usedCount: rowQuota.usedCount,
          maxLimit: rowQuota.maxLimit
        });
      }
    }
    return { success: true, data: list, quotaInfo: quotaInfo };
  } catch (err) {
    return { success: false, message: err.message, data: [], quotaInfo: null };
  }
}

function updateKoreksiAbsensiStatus(idKoreksi, status) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetKoreksi = ss.getSheetByName('KOREKSI_ABSENSI');
    var sheetAbsensi = ss.getSheetByName('ABSENSI');
    if (!sheetKoreksi) return { success: false, message: 'Sheet KOREKSI_ABSENSI tidak ditemukan.' };

    var rows = sheetKoreksi.getDataRange().getDisplayValues();
    for (var i = 1; i < rows.length; i++) {
      if (rows[i][0] === idKoreksi) {
        var currentStatus = rows[i][10];
        var refIdAbsensi = rows[i][1];
        var targetUserId = rows[i][2];
        var targetNama = rows[i][3];
        var targetRole = rows[i][4];
        var tanggalAbsen = convertIsoDateToIndo(rows[i][5]);
        var jenisKoreksi = rows[i][6];
        var jamBaru = rows[i][7];
        var fotoBukti = rows[i][9];

        if (status === 'Approved' && currentStatus !== 'Approved') {
          var quotaCheck = getUserMonthlyKoreksiStats(sheetKoreksi, targetUserId, targetRole, tanggalAbsen);
          if (targetRole !== 'Super Admin' && quotaCheck.approvedCount >= quotaCheck.maxLimit) {
            return {
              success: false,
              message: 'Tidak dapat menyetujui: ' + targetNama + ' (' + targetRole + ') sudah mencapai batas maksimal ' + quotaCheck.maxLimit + 'x koreksi disetujui bulan ini.'
            };
          }
        }

        if (status === 'Approved' && currentStatus !== 'Approved' && sheetAbsensi) {
          var jamFormatted = (jamBaru.length === 5) ? (jamBaru + ':00') : jamBaru;
          var fullNewTimestamp = tanggalAbsen + ' ' + jamFormatted;

          var absRows = sheetAbsensi.getDataRange().getDisplayValues();
          var targetAbsRow = -1;

          if (refIdAbsensi && refIdAbsensi !== '-') {
            for (var a1 = absRows.length - 1; a1 >= 1; a1--) {
              if (absRows[a1][0] === refIdAbsensi) {
                targetAbsRow = a1 + 1;
                break;
              }
            }
          }

          if (targetAbsRow === -1) {
            for (var a2 = absRows.length - 1; a2 >= 1; a2--) {
              if (absRows[a2][1] === targetUserId &&
                  ((absRows[a2][4] && absRows[a2][4].indexOf(tanggalAbsen) !== -1) ||
                   (absRows[a2][5] && absRows[a2][5].indexOf(tanggalAbsen) !== -1))) {
                targetAbsRow = a2 + 1;
                break;
              }
            }
          }

          if (targetAbsRow !== -1) {
            if (jenisKoreksi === 'Check In') {
              sheetAbsensi.getRange(targetAbsRow, 5).setValue(fullNewTimestamp);
              if (fotoBukti && fotoBukti !== '-' && (!absRows[targetAbsRow - 1][6] || absRows[targetAbsRow - 1][6] === '-')) {
                sheetAbsensi.getRange(targetAbsRow, 7).setValue(fotoBukti);
              }
              var parsedNewIn = parseIndoDateTimeServer(fullNewTimestamp);
              if (parsedNewIn) {
                var shiftEval = findMatchingShift(targetRole, parsedNewIn, targetUserId);
                var lateFormattedKor = formatLateDuration(shiftEval.diffMinutes);
                var statusHadirUpdated = shiftEval.isLate
                  ? 'Terlambat (' + lateFormattedKor + ' - ' + shiftEval.namaShift + ') [Koreksi]'
                  : 'Hadir Tepat Waktu (' + shiftEval.namaShift + ') [Koreksi]';
                sheetAbsensi.getRange(targetAbsRow, 13).setValue(statusHadirUpdated);
              }
            } else {
              sheetAbsensi.getRange(targetAbsRow, 6).setValue(fullNewTimestamp);
              if (fotoBukti && fotoBukti !== '-' && (!absRows[targetAbsRow - 1][7] || absRows[targetAbsRow - 1][7] === '-')) {
                sheetAbsensi.getRange(targetAbsRow, 8).setValue(fotoBukti);
              }
            }
          } else {
            var dParts = tanggalAbsen.split('/');
            var compactFromDate = (dParts.length === 3) ? (dParts[2] + dParts[1] + dParts[0]) : Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyyMMdd');
            var newAbsId = getNextSequentialId(sheetAbsensi, 'ABS-' + compactFromDate + '-', 0);
            var inVal = (jenisKoreksi === 'Check In') ? fullNewTimestamp : '';
            var outVal = (jenisKoreksi === 'Check Out') ? fullNewTimestamp : '';
            var fotoInVal = (jenisKoreksi === 'Check In') ? fotoBukti : '';
            var fotoOutVal = (jenisKoreksi === 'Check Out') ? fotoBukti : '';

            sheetAbsensi.appendRow([
              newAbsId, targetUserId, targetNama, targetRole,
              inVal, outVal, fotoInVal, fotoOutVal,
              '-', '-', 'Koreksi Presensi Disetujui', 'Koreksi Lapangan', 'Hadir (Koreksi Disetujui)'
            ]);
          }
        }

        sheetKoreksi.getRange(i + 1, 11).setValue(status);
        SpreadsheetApp.flush();
        return {
          success: true,
          message: status === 'Approved'
            ? 'Koreksi disetujui & data ABSENSI karyawan otomatis diperbarui!'
            : 'Pengajuan koreksi presensi ditolak.'
        };
      }
    }
    return { success: false, message: 'ID Koreksi tidak ditemukan.' };
  } catch (err) {
    return { success: false, message: 'Gagal memproses koreksi: ' + err.message };
  }
}
