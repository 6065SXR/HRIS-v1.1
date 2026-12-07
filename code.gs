/**
 * ============================================================================
 * SISTEM OPERASIONAL & PRESENSI KARYAWAN PT. PETIR
 * File: code.gs
 * Fungsi: Backend API, Evaluasi Shift Dinamis, Validasi 9 Jam, Maps Geocoding,
 *         Potong Cuti Otomatis, Validasi SPJ Klaim, Checkpoint,
 *         Kelola Titik Lokasi Kantor, Koreksi Presensi (Batas Kuota Role),
 *         Manajemen Karyawan, Kelola Master Shift & Rekap E-Slip Bulanan
 * ============================================================================
 */

function doGet(e) {
  return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle('PT. Petir')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * Helper Normalisasi Koordinat GPS (Mencegah Distorsi Pemisah Ribuan Locale Indonesia)
 */
function normalizeCoordinate(val, isLongitude) {
  if (val === null || val === undefined || val === '') return 0;
  if (typeof val === 'number' && !isNaN(val)) {
    if (!isLongitude && val >= -12 && val <= 7) return val;
    if (isLongitude && val >= 90 && val <= 145) return val;
  }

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

/**
 * 1. Autentikasi Login Pengguna
 */
function loginUser(username, password) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('USERS');
    if (!sheet) return { success: false, message: 'Database USERS belum diinisialisasi.' };

    var data = sheet.getDataRange().getDisplayValues();
    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      if ((row[1] === username || row[0] === username) && row[2] === password) {
        if (row[7] !== 'Aktif') {
          return { success: false, message: 'Akun Anda telah dinonaktifkan. Hubungi Super Admin PT. Petir.' };
        }
        return {
          success: true,
          user: {
            id: row[0],
            username: row[1],
            nama: row[3],
            role: row[4],
            jabatan: row[5],
            sisaCuti: parseInt(row[6], 10) || 0
          }
        };
      }
    }
    return { success: false, message: 'Username atau kata sandi tidak valid.' };
  } catch (err) {
    return { success: false, message: 'Error Server: ' + err.message };
  }
}

/**
 * 2. Daftar & CRUD Titik Lokasi Kantor Multi-Cabang PT. Petir (Geofencing GPS)
 */
function getOfficeLocations() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('LOKASI_ABSENSI');
    if (!sheet) return { success: false, data: [] };

    var rows = sheet.getDataRange().getDisplayValues();
    var locations = [];
    for (var i = 1; i < rows.length; i++) {
      if (rows[i][0]) {
        locations.push({
          idLokasi: rows[i][0],
          namaLokasi: rows[i][1],
          latitude: normalizeCoordinate(rows[i][2], false),
          longitude: normalizeCoordinate(rows[i][3], true),
          radius: parseFloat(rows[i][4]) || 150
        });
      }
    }
    return { success: true, data: locations };
  } catch (err) {
    return { success: false, message: err.message, data: [] };
  }
}

function saveOfficeLocation(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('LOKASI_ABSENSI');
    if (!sheet) {
      return { success: false, message: 'Sheet LOKASI_ABSENSI belum diinisialisasi.' };
    }

    var nama = (payload.namaLokasi || '').toString().trim();
    var cleanLat = normalizeCoordinate(payload.latitude, false);
    var cleanLong = normalizeCoordinate(payload.longitude, true);
    var radius = parseInt(payload.radius, 10) || 150;

    if (!nama) {
      return { success: false, message: 'Nama lokasi kantor / cabang wajib diisi.' };
    }
    if (cleanLat === 0 || cleanLong === 0) {
      return { success: false, message: 'Koordinat Latitude dan Longitude tidak valid.' };
    }

    var latText = "'" + cleanLat.toString();
    var longText = "'" + cleanLong.toString();
    var radiusText = Math.max(10, radius).toString();

    if (payload.idLokasi && payload.idLokasi.trim() !== '') {
      var rows = sheet.getDataRange().getDisplayValues();
      for (var i = 1; i < rows.length; i++) {
        if (rows[i][0] === payload.idLokasi.trim()) {
          sheet.getRange(i + 1, 2, 1, 4).setValues([[nama, latText, longText, radiusText]]);
          SpreadsheetApp.flush();
          return { success: true, message: 'Titik lokasi "' + nama + '" berhasil diperbarui!' };
        }
      }
      return { success: false, message: 'ID Lokasi tidak ditemukan.' };
    } else {
      var newId = getNextSequentialId(sheet, 'LOK-', 0);
      sheet.appendRow([newId, nama, latText, longText, radiusText]);
      SpreadsheetApp.flush();
      return { success: true, message: 'Titik lokasi baru "' + nama + '" (' + newId + ') berhasil ditambahkan!' };
    }
  } catch (err) {
    return { success: false, message: 'Gagal menyimpan lokasi: ' + err.message };
  }
}

function deleteOfficeLocation(idLokasi) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('LOKASI_ABSENSI');
    if (!sheet) return { success: false, message: 'Sheet LOKASI_ABSENSI tidak ditemukan.' };

    var rows = sheet.getDataRange().getDisplayValues();
    if (rows.length <= 2) {
      return { success: false, message: 'Minimal harus tersisa 1 titik lokasi kantor aktif.' };
    }

    for (var i = 1; i < rows.length; i++) {
      if (rows[i][0] === idLokasi) {
        var deletedName = rows[i][1];
        sheet.deleteRow(i + 1);
        SpreadsheetApp.flush();
        return { success: true, message: 'Lokasi "' + deletedName + '" berhasil dihapus.' };
      }
    }
    return { success: false, message: 'ID Lokasi tidak ditemukan.' };
  } catch (err) {
    return { success: false, message: 'Gagal menghapus lokasi: ' + err.message };
  }
}

/**
 * 3. Logika Evaluasi Shift Kerja Dinamis
 */
function findMatchingShift(userRole, checkInDate) {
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
  for (var i = 1; i < rows.length; i++) {
    var rTarget = rows[i][2];
    if (rTarget === userRole || rTarget === 'All' || userRole === 'Super Admin') {
      candidateShifts.push({
        idShift: rows[i][0],
        namaShift: rows[i][1],
        roleTarget: rows[i][2],
        jamMasuk: rows[i][3],
        jamKeluar: rows[i][4],
        toleransiMenit: parseInt(rows[i][5], 10) || 15
      });
    }
  }

  if (candidateShifts.length === 0) return defaultShift;

  var curH = checkInDate.getHours();
  var curM = checkInDate.getMinutes();
  var curTotalMinutes = curH * 60 + curM;

  var bestShift = candidateShifts[0];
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

  var shiftInParts = bestShift.jamMasuk.split(':');
  var shiftTargetMinutes = parseInt(shiftInParts[0], 10) * 60 + parseInt(shiftInParts[1], 10);
  var diffFromShift = curTotalMinutes - shiftTargetMinutes;

  if (diffFromShift < -720) diffFromShift += 1440;
  if (diffFromShift > 720) diffFromShift -= 1440;

  var isLate = diffFromShift > bestShift.toleransiMenit;
  return {
    namaShift: bestShift.namaShift,
    jamMasuk: bestShift.jamMasuk,
    jamKeluar: bestShift.jamKeluar,
    toleransiMenit: bestShift.toleransiMenit,
    isLate: isLate,
    diffMinutes: diffFromShift
  };
}

/**
 * Helper Parsing Waktu Format 'dd/MM/yyyy HH:mm:ss' menjadi Date
 */
function parseIndoDateTimeServer(dateTimeStr) {
  if (!dateTimeStr) return null;
  var parts = dateTimeStr.toString().trim().split(' ');
  if (parts.length < 2) return null;
  var dParts = parts[0].split('/');
  var tParts = parts[1].split(':');
  if (dParts.length < 3 || tParts.length < 2) return null;

  var day = parseInt(dParts[0], 10);
  var month = parseInt(dParts[1], 10) - 1;
  var year = parseInt(dParts[2], 10);
  var hour = parseInt(tParts[0], 10);
  var minute = parseInt(tParts[1], 10);
  var second = tParts.length >= 3 ? parseInt(tParts[2], 10) : 0;

  return new Date(year, month, day, hour, minute, second);
}

/**
 * Helper Pemetaan Wilayah Otomatis via Google Maps Reverse Geocoding
 * Menghasilkan format contoh: "(Roxy - Jakarta Barat)" atau "(Margadana - Tegal)"
 */
function getWilayahFromGoogleMaps(lat, long) {
  try {
    var numLat = normalizeCoordinate(lat, false);
    var numLong = normalizeCoordinate(long, true);
    if (isNaN(numLat) || isNaN(numLong) || (numLat === 0 && numLong === 0)) {
      return 'Lokasi Tidak Terdeteksi';
    }

    var response = Maps.newGeocoder()
      .setLanguage('id')
      .reverseGeocode(numLat, numLong);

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

        if (!areaName) {
          if (types.indexOf('sublocality_level_1') !== -1 ||
              types.indexOf('administrative_area_level_3') !== -1 ||
              types.indexOf('sublocality_level_2') !== -1 ||
              types.indexOf('administrative_area_level_4') !== -1 ||
              types.indexOf('sublocality') !== -1 ||
              types.indexOf('neighborhood') !== -1) {
            areaName = longName;
          }
        }

        if (!cityName) {
          if (types.indexOf('administrative_area_level_2') !== -1 ||
              types.indexOf('locality') !== -1) {
            cityName = longName;
          }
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

    if (response.results[0].formatted_address) {
      var addrParts = response.results[0].formatted_address.split(',');
      if (addrParts.length >= 3) {
        var p1 = addrParts[1].replace(/^(Kec\.|Kecamatan|Kel\.|Kelurahan)\s+/i, '').trim();
        var p2 = addrParts[2].replace(/^(Kota|Kabupaten|Kab\.)\s+/i, '').replace(/[0-9]/g, '').trim();
        if (p1 && p2) return '(' + p1 + ' - ' + p2 + ')';
      }
    }

    return 'Lokasi Terdeteksi';
  } catch (err) {
    return 'Lokasi Tidak Terdeteksi';
  }
}

/**
 * 4. Presensi Selfie Kamera & Watermark GPS Multi-Cabang + Validasi Kerja 9 Jam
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
    var latTextToSave = (cleanLat !== 0) ? ("'" + cleanLat.toString()) : '0';
    var longTextToSave = (cleanLong !== 0) ? ("'" + cleanLong.toString()) : '0';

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

    var photoUrl = '-';
    if (payload.photoBase64 && payload.photoBase64.indexOf('base64,') !== -1) {
      var folder = getOrCreateFolder('Petir_Presensi_Photos');
      var base64Data = payload.photoBase64.split('base64,')[1];
      var blob = Utilities.newBlob(Utilities.base64Decode(base64Data), 'image/jpeg', 'ABS_' + payload.userId + '_' + dateCompact + '_' + payload.type + '.jpg');
      var file = folder.createFile(blob);
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      photoUrl = file.getUrl();
    }

    if (payload.type === 'IN') {
      var shiftEval = findMatchingShift(payload.role, now);
      var statusHadir = shiftEval.isLate 
        ? 'Terlambat (+' + shiftEval.diffMinutes + 'm - ' + shiftEval.namaShift + ')' 
        : 'Hadir Tepat Waktu (' + shiftEval.namaShift + ')';

      var newId = getNextSequentialId(sheetAbsensi, 'ABS-' + dateCompact + '-', 0);
      sheetAbsensi.appendRow([
        newId, payload.userId, payload.nama, payload.role, fullTimeStr, '',
        photoUrl, '', latTextToSave, longTextToSave,
        lokasiWilayah, statusRadius, statusHadir
      ]);
      SpreadsheetApp.flush();
      return { success: true, message: 'Absen Masuk berhasil dicatat [' + shiftEval.namaShift + ']!' };
    } else {
      if (foundRow !== -1) {
        sheetAbsensi.getRange(foundRow, 6).setValue(fullTimeStr);
        sheetAbsensi.getRange(foundRow, 8).setValue(photoUrl);
        SpreadsheetApp.flush();
        return { success: true, message: 'Absen Pulang berhasil dicatat!' };
      } else {
        var outId = getNextSequentialId(sheetAbsensi, 'ABS-' + dateCompact + '-', 0);
        sheetAbsensi.appendRow([
          outId, payload.userId, payload.nama, payload.role, '', fullTimeStr,
          '', photoUrl, latTextToSave, longTextToSave,
          lokasiWilayah, statusRadius, 'Pulang Langsung'
        ]);
        SpreadsheetApp.flush();
        return { success: true, message: 'Absen Pulang berhasil dicatat!' };
      }
    }
  } catch (err) {
    return { success: false, message: 'Gagal mencatat presensi: ' + err.message };
  }
}

/**
 * 5. Statistik Dashboard Utama PT. Petir (Sinkron dengan Cuti/Izin Approved)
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
 * 6. Riwayat Presensi Kalender dengan Proteksi Hak Akses (RBAC) & Filter per Karyawan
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
 * 6B. Modul Koreksi Presensi (Lupa Checkout / Kendala Lapangan) + Sinkronisasi ke Sheet ABSENSI
 *     Dilengkapi Batas Maksimum Koreksi per Bulan: Staff (7x), Security & Driver (3x)
 */
function convertIsoDateToIndo(isoDateStr) {
  if (!isoDateStr) return '';
  var str = isoDateStr.toString().trim();
  if (str.indexOf('/') !== -1) return str;
  var parts = str.split('-');
  if (parts.length === 3) {
    return parts[2] + '/' + parts[1] + '/' + parts[0];
  }
  return str;
}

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

    var photoUrl = '-';
    if (payload.photoBase64 && payload.photoBase64.indexOf('base64,') !== -1) {
      var folder = getOrCreateFolder('Petir_Koreksi_Absensi');
      var base64Data = payload.photoBase64.split('base64,')[1];
      var blob = Utilities.newBlob(Utilities.base64Decode(base64Data), 'image/jpeg', 'KOR_' + payload.userId + '_' + dateCompact + '.jpg');
      var file = folder.createFile(blob);
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      photoUrl = file.getUrl();
    }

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
                var shiftEval = findMatchingShift(targetRole, parsedNewIn);
                var statusHadirUpdated = shiftEval.isLate
                  ? 'Terlambat (+' + shiftEval.diffMinutes + 'm - ' + shiftEval.namaShift + ') [Koreksi]'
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
              '0', '0', 'Koreksi Presensi Disetujui', 'Koreksi Lapangan', 'Hadir (Koreksi Disetujui)'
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

/**
 * 7. Modul Klaim Biaya SPJ (Driver) - Validasi Silang SPJ Approved & Rekap Total
 */
function getApprovedSPJForDriver(userId) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('SPJ');
    if (!sheet) return { success: true, data: [] };

    var rows = sheet.getDataRange().getDisplayValues();
    var approvedList = [];
    for (var i = rows.length - 1; i >= 1; i--) {
      if (rows[i][1] === userId && rows[i][8] === 'Approved') {
        approvedList.push({
          idSPJ: rows[i][0],
          kotaAsal: rows[i][3],
          kotaTujuan: rows[i][4],
          jarakKM: rows[i][5],
          tanggalJalan: rows[i][6],
          keperluan: rows[i][7]
        });
      }
    }
    return { success: true, data: approvedList };
  } catch (err) {
    return { success: false, message: err.message, data: [] };
  }
}

function submitKlaimSPJ(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('KLAIM_SPJ');
    var sheetSPJ = ss.getSheetByName('SPJ');

    if (!sheetSPJ) {
      return { success: false, message: 'Database SPJ tidak ditemukan.' };
    }
    var spjRows = sheetSPJ.getDataRange().getDisplayValues();
    var validSPJ = false;
    for (var s = 1; s < spjRows.length; s++) {
      if (spjRows[s][0] === payload.spjId) {
        if (spjRows[s][1] !== payload.userId) {
          return { success: false, message: 'ID SPJ tersebut bukan milik akun Anda.' };
        }
        if (spjRows[s][8] !== 'Approved') {
          return { success: false, message: 'Klaim ditolak: SPJ ' + payload.spjId + ' belum disetujui Admin (Status: ' + spjRows[s][8] + ').' };
        }
        validSPJ = true;
        break;
      }
    }
    if (!validSPJ) {
      return { success: false, message: 'ID SPJ (' + payload.spjId + ') tidak valid atau belum disetujui.' };
    }

    var now = new Date();
    var dateCompact = Utilities.formatDate(now, 'Asia/Jakarta', 'yyyyMMdd');

    var photoUrl = '-';
    if (payload.strukBase64 && payload.strukBase64.indexOf('base64,') !== -1) {
      var folder = getOrCreateFolder('Petir_Struk_SPJ');
      var base64Data = payload.strukBase64.split('base64,')[1];
      var blob = Utilities.newBlob(Utilities.base64Decode(base64Data), 'image/jpeg', 'STRUK_' + dateCompact + '_' + payload.userId + '.jpg');
      var file = folder.createFile(blob);
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      photoUrl = file.getUrl();
    }

    var newId = getNextSequentialId(sheet, 'KLM-' + dateCompact + '-', 0);
    sheet.appendRow([
      newId, payload.spjId, payload.userId, payload.nama, payload.kategori,
      payload.nominal, photoUrl, payload.keterangan || '-', 'Pending'
    ]);
    SpreadsheetApp.flush();
    return { success: true, message: 'Klaim pengeluaran berhasil diajukan (' + newId + ')!' };
  } catch (err) {
    return { success: false, message: 'Gagal mengajukan klaim: ' + err.message };
  }
}

function getKlaimSPJList(arg1, arg2) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('KLAIM_SPJ');
    if (!sheet) return { success: true, data: [], summaryPerSPJ: {} };

    var userId = '';
    var role = 'Super Admin';
    if (arg1 && typeof arg1 === 'object') {
      userId = arg1.userId || '';
      role = arg1.role || 'Staff';
    } else if (typeof arg1 === 'string') {
      userId = arg1;
      role = arg2 || 'Staff';
    }

    var rows = sheet.getDataRange().getDisplayValues();
    var totalBySPJ = {};

    for (var t = 1; t < rows.length; t++) {
      var spjKey = rows[t][1];
      var nomVal = parseFloat(rows[t][5]) || 0;
      if (spjKey) {
        if (!totalBySPJ[spjKey]) totalBySPJ[spjKey] = 0;
        totalBySPJ[spjKey] += nomVal;
      }
    }

    var list = [];
    for (var i = rows.length - 1; i >= 1; i--) {
      if (role === 'Super Admin' || !userId || rows[i][2] === userId) {
        var spjIdItem = rows[i][1];
        list.push({
          idKlaim: rows[i][0],
          idSPJ: spjIdItem,
          idUser: rows[i][2],
          nama: rows[i][3],
          kategori: rows[i][4],
          nominal: rows[i][5],
          fotoStruk: rows[i][6],
          keterangan: rows[i][7],
          statusApproval: rows[i][8],
          totalNominalSPJ: totalBySPJ[spjIdItem] || 0
        });
      }
    }
    return { success: true, data: list, summaryPerSPJ: totalBySPJ };
  } catch (err) {
    return { success: false, message: err.message, data: [], summaryPerSPJ: {} };
  }
}

function updateKlaimSPJStatus(idKlaim, status) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('KLAIM_SPJ');
    var rows = sheet.getDataRange().getDisplayValues();
    for (var i = 1; i < rows.length; i++) {
      if (rows[i][0] === idKlaim) {
        sheet.getRange(i + 1, 9).setValue(status);
        SpreadsheetApp.flush();
        return { success: true, message: 'Status klaim diperbarui menjadi ' + status };
      }
    }
    return { success: false, message: 'ID Klaim tidak ditemukan.' };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

/**
 * 8. Modul Surat Perintah Lembur (SPL) Staff
 */
function submitLembur(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('LEMBUR');
    var now = new Date();
    var dateCompact = Utilities.formatDate(now, 'Asia/Jakarta', 'yyyyMMdd');

    var newId = getNextSequentialId(sheet, 'SPL-' + dateCompact + '-', 0);
    sheet.appendRow([
      newId, payload.userId, payload.nama, payload.tanggal, payload.jamMulai,
      payload.jamSelesai, payload.estimasiJam, payload.uraianTugas, 'Pending'
    ]);
    SpreadsheetApp.flush();
    return { success: true, message: 'Surat Lembur berhasil diajukan (' + newId + ')!' };
  } catch (err) {
    return { success: false, message: 'Gagal mengajukan lembur: ' + err.message };
  }
}

function getLemburList(arg1, arg2) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('LEMBUR');
    if (!sheet) return { success: true, data: [] };

    var userId = '';
    var role = 'Super Admin';
    if (arg1 && typeof arg1 === 'object') {
      userId = arg1.userId || '';
      role = arg1.role || 'Staff';
    } else if (typeof arg1 === 'string') {
      userId = arg1;
      role = arg2 || 'Staff';
    }

    var rows = sheet.getDataRange().getDisplayValues();
    var list = [];
    for (var i = rows.length - 1; i >= 1; i--) {
      if (role === 'Super Admin' || !userId || rows[i][1] === userId) {
        list.push({
          idLembur: rows[i][0],
          idUser: rows[i][1],
          nama: rows[i][2],
          tanggal: rows[i][3],
          jamMulai: rows[i][4],
          jamSelesai: rows[i][5],
          estimasiJam: rows[i][6],
          uraianTugas: rows[i][7],
          statusApproval: rows[i][8]
        });
      }
    }
    return { success: true, data: list };
  } catch (err) {
    return { success: false, message: err.message, data: [] };
  }
}

function updateLemburStatus(idLembur, status) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('LEMBUR');
    var rows = sheet.getDataRange().getDisplayValues();
    for (var i = 1; i < rows.length; i++) {
      if (rows[i][0] === idLembur) {
        sheet.getRange(i + 1, 9).setValue(status);
        SpreadsheetApp.flush();
        return { success: true, message: 'Status SPL lembur diperbarui menjadi ' + status };
      }
    }
    return { success: false, message: 'ID Lembur tidak ditemukan.' };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

/**
 * 9. Modul Buku Tamu Digital (Security)
 */
function submitBukuTamu(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('BUKU_TAMU');
    var now = new Date();
    var fullTimeStr = Utilities.formatDate(now, 'Asia/Jakarta', 'dd/MM/yyyy HH:mm:ss');
    var dateCompact = Utilities.formatDate(now, 'Asia/Jakarta', 'yyyyMMdd');

    var photoUrl = '-';
    if (payload.fotoBase64 && payload.fotoBase64.indexOf('base64,') !== -1) {
      var folder = getOrCreateFolder('Petir_Buku_Tamu');
      var base64Data = payload.fotoBase64.split('base64,')[1];
      var blob = Utilities.newBlob(Utilities.base64Decode(base64Data), 'image/jpeg', 'TAMU_' + dateCompact + '_' + payload.namaTamu.replace(/\s+/g, '_') + '.jpg');
      var file = folder.createFile(blob);
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      photoUrl = file.getUrl();
    }

    var newId = getNextSequentialId(sheet, 'TMU-' + dateCompact + '-', 0);
    sheet.appendRow([
      newId, payload.namaTamu, payload.instansi, payload.bertemuDengan,
      payload.noPolisi || '-', fullTimeStr, '', photoUrl, 'Aktif'
    ]);
    SpreadsheetApp.flush();
    return { success: true, message: 'Tamu berhasil dicatat masuk (' + newId + ')!' };
  } catch (err) {
    return { success: false, message: 'Gagal mencatat tamu: ' + err.message };
  }
}

function getActiveBukuTamuList() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('BUKU_TAMU');
    if (!sheet) return { success: true, data: [] };

    var rows = sheet.getDataRange().getDisplayValues();
    var list = [];
    for (var i = rows.length - 1; i >= 1; i--) {
      list.push({
        idTamu: rows[i][0],
        namaTamu: rows[i][1],
        instansi: rows[i][2],
        bertemuDengan: rows[i][3],
        noPolisi: rows[i][4],
        jamMasuk: rows[i][5],
        jamKeluar: rows[i][6],
        fotoTamu: rows[i][7],
        statusKunjungan: rows[i][8]
      });
    }
    return { success: true, data: list };
  } catch (err) {
    return { success: false, message: err.message, data: [] };
  }
}

function checkoutBukuTamu(idTamu) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('BUKU_TAMU');
    var rows = sheet.getDataRange().getDisplayValues();
    var nowStr = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'dd/MM/yyyy HH:mm:ss');

    for (var i = 1; i < rows.length; i++) {
      if (rows[i][0] === idTamu) {
        sheet.getRange(i + 1, 7).setValue(nowStr);
        sheet.getRange(i + 1, 9).setValue('Selesai');
        SpreadsheetApp.flush();
        return { success: true, message: 'Tamu berhasil di-checkout!' };
      }
    }
    return { success: false, message: 'Data tamu tidak ditemukan.' };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

/**
 * 10. Modul Titik Checkpoint (Patroli Security & Rute Perjalanan Driver)
 */
function submitCheckpoint(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('CHECKPOINT');
    if (!sheet) {
      return { success: false, message: 'Tabel CHECKPOINT belum diinisialisasi. Jalankan setupDatabase() terlebih dahulu.' };
    }

    var now = new Date();
    var fullTimeStr = Utilities.formatDate(now, 'Asia/Jakarta', 'dd/MM/yyyy HH:mm:ss');
    var dateCompact = Utilities.formatDate(now, 'Asia/Jakarta', 'yyyyMMdd');

    var cleanLat = normalizeCoordinate(payload.latitude, false);
    var cleanLong = normalizeCoordinate(payload.longitude, true);
    var latTextToSave = (cleanLat !== 0) ? ("'" + cleanLat.toString()) : '0';
    var longTextToSave = (cleanLong !== 0) ? ("'" + cleanLong.toString()) : '0';

    var lokasiWilayah = getWilayahFromGoogleMaps(cleanLat, cleanLong);

    var photoUrl = '-';
    if (payload.photoBase64 && payload.photoBase64.indexOf('base64,') !== -1) {
      var folder = getOrCreateFolder('Petir_Checkpoint_Photos');
      var base64Data = payload.photoBase64.split('base64,')[1];
      var blob = Utilities.newBlob(Utilities.base64Decode(base64Data), 'image/jpeg', 'CHK_' + payload.userId + '_' + dateCompact + '.jpg');
      var file = folder.createFile(blob);
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      photoUrl = file.getUrl();
    }

    var newId = getNextSequentialId(sheet, 'CHK-' + dateCompact + '-', 0);
    sheet.appendRow([
      newId, payload.userId, payload.nama, payload.role,
      fullTimeStr, latTextToSave, longTextToSave, lokasiWilayah,
      photoUrl, payload.catatan || '-'
    ]);
    SpreadsheetApp.flush();
    return { success: true, message: 'Titik Checkpoint berhasil dicatat di ' + lokasiWilayah + '!' };
  } catch (err) {
    return { success: false, message: 'Gagal mencatat checkpoint: ' + err.message };
  }
}

function getCheckpointList(arg1, arg2) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('CHECKPOINT');
    if (!sheet) return { success: true, data: [] };

    var userId = '';
    var role = 'Super Admin';
    if (arg1 && typeof arg1 === 'object') {
      userId = arg1.userId || '';
      role = arg1.role || 'Staff';
    } else if (typeof arg1 === 'string') {
      userId = arg1;
      role = arg2 || 'Staff';
    }

    var rows = sheet.getDataRange().getDisplayValues();
    var list = [];
    for (var i = rows.length - 1; i >= 1; i--) {
      if (role === 'Super Admin' || !userId || rows[i][1] === userId) {
        list.push({
          idCheckpoint: rows[i][0],
          idUser: rows[i][1],
          nama: rows[i][2],
          role: rows[i][3],
          waktuCheck: rows[i][4],
          lat: rows[i][5],
          long: rows[i][6],
          lokasiWilayah: rows[i][7],
          fotoBukti: rows[i][8],
          catatan: rows[i][9]
        });
      }
    }
    return { success: true, data: list };
  } catch (err) {
    return { success: false, message: err.message, data: [] };
  }
}

/**
 * 11. Pengajuan Cuti & Izin Umum + Pemotongan Kuota Cuti Otomatis
 */
function calculateWorkingDays(startDateStr, endDateStr) {
  try {
    if (!startDateStr || !endDateStr) return 1;
    var parseDateStr = function(str) {
      var s = str.toString().trim();
      if (s.indexOf('-') !== -1) {
        var p = s.split('-');
        return new Date(parseInt(p[0], 10), parseInt(p[1], 10) - 1, parseInt(p[2], 10));
      } else if (s.indexOf('/') !== -1) {
        var p2 = s.split('/');
        return new Date(parseInt(p2[2], 10), parseInt(p2[1], 10) - 1, parseInt(p2[0], 10));
      }
      return new Date(s);
    };

    var start = parseDateStr(startDateStr);
    var end = parseDateStr(endDateStr);
    if (isNaN(start.getTime()) || isNaN(end.getTime()) || end < start) return 1;

    var count = 0;
    var cur = new Date(start.getTime());
    while (cur <= end) {
      if (cur.getDay() !== 0) {
        count++;
      }
      cur.setDate(cur.getDate() + 1);
    }
    return Math.max(1, count);
  } catch (e) {
    return 1;
  }
}

function submitPerizinan(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('PERIZINAN');
    var now = new Date();
    var dateCompact = Utilities.formatDate(now, 'Asia/Jakarta', 'yyyyMMdd');

    var fileUrl = '-';
    if (payload.fileBase64 && payload.fileBase64.indexOf('base64,') !== -1) {
      var folder = getOrCreateFolder('Petir_Dokumen_Izin');
      var base64Data = payload.fileBase64.split('base64,')[1];
      var blob = Utilities.newBlob(Utilities.base64Decode(base64Data), 'application/octet-stream', payload.fileName || 'Lampiran.pdf');
      var file = folder.createFile(blob);
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      fileUrl = file.getUrl();
    }

    var newId = getNextSequentialId(sheet, 'IZN-' + dateCompact + '-', 0);
    sheet.appendRow([
      newId, payload.userId, payload.nama, payload.tipeIzin,
      payload.tanggalMulai, payload.tanggalSelesai, payload.alasan, 'Pending', fileUrl
    ]);
    SpreadsheetApp.flush();
    return { success: true, message: 'Permohonan berhasil dikirim (' + newId + ')!' };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function getPerizinanList(userId, role, page, limit, statusFilter) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('PERIZINAN');
    if (!sheet) return { success: true, data: [] };

    var rows = sheet.getDataRange().getDisplayValues();
    var list = [];
    for (var i = rows.length - 1; i >= 1; i--) {
      if (role === 'Super Admin' || rows[i][1] === userId) {
        list.push({
          idIzin: rows[i][0],
          idUser: rows[i][1],
          nama: rows[i][2],
          tipeIzin: rows[i][3],
          tanggalMulai: rows[i][4],
          tanggalSelesai: rows[i][5],
          alasan: rows[i][6],
          statusApproval: rows[i][7],
          fileLampiran: rows[i][8]
        });
      }
    }
    return { success: true, data: list };
  } catch (err) {
    return { success: false, message: err.message, data: [] };
  }
}

function updatePerizinanStatus(idIzin, status) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('PERIZINAN');
    var sheetUsers = ss.getSheetByName('USERS');
    var rows = sheet.getDataRange().getDisplayValues();

    for (var i = 1; i < rows.length; i++) {
      if (rows[i][0] === idIzin) {
        var currentStatus = rows[i][7];
        var targetUserId = rows[i][1];
        var tipeIzin = rows[i][3];
        var tglMulai = rows[i][4];
        var tglSelesai = rows[i][5];

        if (status === 'Approved' && currentStatus !== 'Approved' && tipeIzin === 'Cuti' && sheetUsers) {
          var daysNeeded = calculateWorkingDays(tglMulai, tglSelesai);
          var uRows = sheetUsers.getDataRange().getDisplayValues();
          for (var u = 1; u < uRows.length; u++) {
            if (uRows[u][0] === targetUserId) {
              var currentQuota = parseInt(uRows[u][6], 10) || 0;
              if (currentQuota < daysNeeded) {
                return {
                  success: false,
                  message: 'Gagal menyetujui: Sisa cuti ' + rows[i][2] + ' (' + currentQuota + ' hari) tidak mencukupi untuk ' + daysNeeded + ' hari kerja.'
                };
              }
              var updatedQuota = currentQuota - daysNeeded;
              sheetUsers.getRange(u + 1, 7).setValue(updatedQuota.toString());
              sheet.getRange(i + 1, 8).setValue(status);
              SpreadsheetApp.flush();
              return {
                success: true,
                message: 'Cuti disetujui! Kuota cuti dipotong ' + daysNeeded + ' hari (Sisa: ' + updatedQuota + ' hari).'
              };
            }
          }
        }

        sheet.getRange(i + 1, 8).setValue(status);
        SpreadsheetApp.flush();
        return { success: true, message: 'Status izin diperbarui menjadi ' + status };
      }
    }
    return { success: false, message: 'ID Izin tidak ditemukan.' };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

/**
 * 12. Pengajuan SPJ Dinas (>150 KM)
 */
function submitSPJ(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('SPJ');
    var now = new Date();
    var dateCompact = Utilities.formatDate(now, 'Asia/Jakarta', 'yyyyMMdd');

    var newId = getNextSequentialId(sheet, 'SPJ-' + dateCompact + '-', 0);
    sheet.appendRow([
      newId, payload.userId, payload.nama, payload.kotaAsal,
      payload.kotaTujuan, payload.jarakKM.toString(), payload.tanggalJalan,
      payload.keperluan, 'Pending'
    ]);
    SpreadsheetApp.flush();
    return { success: true, message: 'Tugas SPJ berhasil didaftarkan (' + newId + ')!' };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function getSPJList(userId, role, page, limit, statusFilter) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('SPJ');
    if (!sheet) return { success: true, data: [] };

    var rows = sheet.getDataRange().getDisplayValues();
    var list = [];
    for (var i = rows.length - 1; i >= 1; i--) {
      if (role === 'Super Admin' || rows[i][1] === userId) {
        list.push({
          idSPJ: rows[i][0],
          idUser: rows[i][1],
          nama: rows[i][2],
          kotaAsal: rows[i][3],
          kotaTujuan: rows[i][4],
          jarakKM: rows[i][5],
          tanggalJalan: rows[i][6],
          keperluan: rows[i][7],
          statusApproval: rows[i][8]
        });
      }
    }
    return { success: true, data: list };
  } catch (err) {
    return { success: false, message: err.message, data: [] };
  }
}

function updateSPJStatus(idSPJ, status) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('SPJ');
    var rows = sheet.getDataRange().getDisplayValues();
    for (var i = 1; i < rows.length; i++) {
      if (rows[i][0] === idSPJ) {
        sheet.getRange(i + 1, 9).setValue(status);
        SpreadsheetApp.flush();
        return { success: true, message: 'Status SPJ diperbarui menjadi ' + status };
      }
    }
    return { success: false, message: 'ID SPJ tidak ditemukan.' };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

/**
 * 13. Manajemen Pengguna PT. Petir (Tambah, Edit, Reset Sandi & Status Akun)
 */
function getUsersList(page, limit, search) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('USERS');
    if (!sheet) return { success: true, data: [] };

    var rows = sheet.getDataRange().getDisplayValues();
    var list = [];
    for (var i = 1; i < rows.length; i++) {
      if (rows[i][0]) {
        list.push({
          idUser: rows[i][0],
          username: rows[i][1],
          nama: rows[i][3],
          role: rows[i][4],
          jabatan: rows[i][5],
          sisaCuti: rows[i][6],
          statusAkun: rows[i][7]
        });
      }
    }
    return { success: true, data: list };
  } catch (err) {
    return { success: false, message: err.message, data: [] };
  }
}

function saveUserEmployee(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('USERS');
    if (!sheet) return { success: false, message: 'Database USERS tidak ditemukan.' };

    var editId = (payload.idUser || '').toString().trim();
    var nama = (payload.nama || '').toString().trim();
    var username = (payload.username || '').toString().trim();
    var password = (payload.password || '').toString().trim();
    var role = (payload.role || 'Staff').toString().trim();
    var jabatan = (payload.jabatan || '').toString().trim();
    var sisaCuti = Math.max(0, parseInt(payload.sisaCuti, 10) || 0);

    if (!nama || !username || !role || !jabatan) {
      return { success: false, message: 'Nama lengkap, username, divisi/role, dan jabatan wajib diisi.' };
    }

    var rows = sheet.getDataRange().getDisplayValues();
    for (var c = 1; c < rows.length; c++) {
      if (rows[c][1] && rows[c][1].toLowerCase() === username.toLowerCase()) {
        if (!editId || rows[c][0] !== editId) {
          return { success: false, message: 'Username "' + username + '" sudah digunakan oleh karyawan lain.' };
        }
      }
    }

    if (editId) {
      for (var i = 1; i < rows.length; i++) {
        if (rows[i][0] === editId) {
          sheet.getRange(i + 1, 2).setValue(username);
          sheet.getRange(i + 1, 4, 1, 4).setValues([[nama, role, jabatan, sisaCuti.toString()]]);
          SpreadsheetApp.flush();
          return { success: true, message: 'Data karyawan "' + nama + '" (' + editId + ') berhasil diperbarui!' };
        }
      }
      return { success: false, message: 'ID Karyawan tidak ditemukan.' };
    } else {
      if (password.length < 6) {
        return { success: false, message: 'Password awal minimal 6 karakter.' };
      }
      var newId = getNextSequentialId(sheet, 'USR-', 0);
      sheet.appendRow([newId, username, password, nama, role, jabatan, sisaCuti.toString(), 'Aktif']);
      SpreadsheetApp.flush();
      return { success: true, message: 'Akun karyawan baru "' + nama + '" (' + newId + ') berhasil ditambahkan!' };
    }
  } catch (err) {
    return { success: false, message: 'Gagal menyimpan data karyawan: ' + err.message };
  }
}

function resetUserPassword(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('USERS');
    if (!sheet) return { success: false, message: 'Database USERS tidak ditemukan.' };

    var idUser = (payload.idUser || '').toString().trim();
    var newPwd = (payload.newPassword || '').toString().trim();
    if (!idUser || newPwd.length < 6) {
      return { success: false, message: 'Password baru minimal 6 karakter.' };
    }

    var rows = sheet.getDataRange().getDisplayValues();
    for (var i = 1; i < rows.length; i++) {
      if (rows[i][0] === idUser) {
        sheet.getRange(i + 1, 3).setValue(newPwd);
        SpreadsheetApp.flush();
        return { success: true, message: 'Password untuk ' + rows[i][3] + ' berhasil direset!' };
      }
    }
    return { success: false, message: 'Karyawan tidak ditemukan.' };
  } catch (err) {
    return { success: false, message: 'Gagal mereset password: ' + err.message };
  }
}

function toggleUserStatus(idUser) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('USERS');
    var rows = sheet.getDataRange().getDisplayValues();
    for (var i = 1; i < rows.length; i++) {
      if (rows[i][0] === idUser) {
        var newStatus = (rows[i][7] === 'Aktif') ? 'Nonaktif' : 'Aktif';
        sheet.getRange(i + 1, 8).setValue(newStatus);
        SpreadsheetApp.flush();
        return { success: true, message: 'Status akun berhasil diubah menjadi ' + newStatus };
      }
    }
    return { success: false, message: 'Pengguna tidak ditemukan.' };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

/**
 * 14. Master Data Shift PT. Petir (Tambah, Edit & Hapus Jadwal Shift)
 */
function getShiftsList() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('SHIFTS');
    if (!sheet) return { success: true, data: [] };

    var rows = sheet.getDataRange().getDisplayValues();
    var list = [];
    for (var i = 1; i < rows.length; i++) {
      if (rows[i][0]) {
        list.push({
          idShift: rows[i][0],
          namaShift: rows[i][1],
          roleTarget: rows[i][2],
          jamMasuk: rows[i][3],
          jamKeluar: rows[i][4],
          toleransiMenit: rows[i][5]
        });
      }
    }
    return { success: true, data: list };
  } catch (err) {
    return { success: false, message: err.message, data: [] };
  }
}

function saveShiftConfig(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('SHIFTS');
    if (!sheet) return { success: false, message: 'Sheet SHIFTS tidak ditemukan.' };

    var editId = (payload.idShift || '').toString().trim();
    var namaShift = (payload.namaShift || '').toString().trim();
    var roleTarget = (payload.roleTarget || 'All').toString().trim();
    var jamMasuk = (payload.jamMasuk || '').toString().trim();
    var jamKeluar = (payload.jamKeluar || '').toString().trim();
    var toleransi = Math.max(0, parseInt(payload.toleransiMenit, 10) || 0).toString();

    if (!namaShift || !jamMasuk || !jamKeluar) {
      return { success: false, message: 'Nama shift, jam masuk, dan jam keluar wajib diisi.' };
    }

    var jamInText = "'" + jamMasuk;
    var jamOutText = "'" + jamKeluar;

    if (editId) {
      var rows = sheet.getDataRange().getDisplayValues();
      for (var i = 1; i < rows.length; i++) {
        if (rows[i][0] === editId) {
          sheet.getRange(i + 1, 2, 1, 5).setValues([[namaShift, roleTarget, jamInText, jamOutText, toleransi]]);
          SpreadsheetApp.flush();
          return { success: true, message: 'Jadwal shift "' + namaShift + '" berhasil diperbarui!' };
        }
      }
      return { success: false, message: 'ID Shift tidak ditemukan.' };
    } else {
      var rowsAll = sheet.getDataRange().getDisplayValues();
      var count = 0;
      for (var r = 1; r < rowsAll.length; r++) {
        if (rowsAll[r][0] && rowsAll[r][0].indexOf('SHF-') === 0) count++;
      }
      var newId = 'SHF-' + ('000' + (count + 1)).slice(-3);
      sheet.appendRow([newId, namaShift, roleTarget, jamInText, jamOutText, toleransi]);
      SpreadsheetApp.flush();
      return { success: true, message: 'Jadwal shift baru "' + namaShift + '" (' + newId + ') berhasil ditambahkan!' };
    }
  } catch (err) {
    return { success: false, message: 'Gagal menyimpan jadwal shift: ' + err.message };
  }
}

function deleteShiftConfig(idShift) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('SHIFTS');
    if (!sheet) return { success: false, message: 'Sheet SHIFTS tidak ditemukan.' };

    var rows = sheet.getDataRange().getDisplayValues();
    if (rows.length <= 2) {
      return { success: false, message: 'Minimal harus tersisa 1 jadwal shift aktif.' };
    }

    for (var i = 1; i < rows.length; i++) {
      if (rows[i][0] === idShift) {
        var delName = rows[i][1];
        sheet.deleteRow(i + 1);
        SpreadsheetApp.flush();
        return { success: true, message: 'Jadwal shift "' + delName + '" berhasil dihapus.' };
      }
    }
    return { success: false, message: 'ID Shift tidak ditemukan.' };
  } catch (err) {
    return { success: false, message: 'Gagal menghapus shift: ' + err.message };
  }
}

/**
 * 15. Rekap & E-Slip Bulanan (Integrasi Kehadiran, Izin, Lembur SPL & Klaim SPJ)
 */
function isDateInMonthYear(dateStr, targetMonth, targetYear) {
  if (!dateStr) return false;
  var s = dateStr.toString().trim().split(' ')[0];
  if (s.indexOf('/') !== -1) {
    var p = s.split('/');
    if (p.length === 3) {
      return (('0' + p[1]).slice(-2) === targetMonth && p[2] === targetYear);
    }
  } else if (s.indexOf('-') !== -1) {
    var p2 = s.split('-');
    if (p2.length === 3) {
      return (p2[0] === targetYear && ('0' + p2[1]).slice(-2) === targetMonth);
    }
  }
  return false;
}

function getMonthlyRecapReport(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var userId = (payload && payload.userId) ? payload.userId : '';
    var month = (payload && payload.month) ? ('0' + payload.month).slice(-2) : Utilities.formatDate(new Date(), 'Asia/Jakarta', 'MM');
    var year = (payload && payload.year) ? payload.year.toString() : Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy');

    var monthNames = {
      '01': 'Januari', '02': 'Februari', '03': 'Maret', '04': 'April',
      '05': 'Mei', '06': 'Juni', '07': 'Juli', '08': 'Agustus',
      '09': 'September', '10': 'Oktober', '11': 'November', '12': 'Desember'
    };

    var userProfile = {
      idUser: userId,
      nama: 'Karyawan',
      role: 'Staff',
      jabatan: 'Operasional',
      sisaCuti: 12
    };

    var sheetUsers = ss.getSheetByName('USERS');
    if (sheetUsers) {
      var uRows = sheetUsers.getDataRange().getDisplayValues();
      for (var u = 1; u < uRows.length; u++) {
        if (uRows[u][0] === userId) {
          userProfile.nama = uRows[u][3];
          userProfile.role = uRows[u][4];
          userProfile.jabatan = uRows[u][5];
          userProfile.sisaCuti = parseInt(uRows[u][6], 10) || 0;
          break;
        }
      }
    }

    // 1. Kehadiran & Keterlambatan (ABSENSI)
    var hariHadir = 0;
    var kaliTerlambat = 0;
    var sheetAbsensi = ss.getSheetByName('ABSENSI');
    if (sheetAbsensi) {
      var aRows = sheetAbsensi.getDataRange().getDisplayValues();
      for (var a = 1; a < aRows.length; a++) {
        if (aRows[a][1] === userId) {
          var baseTime = aRows[a][4] || aRows[a][5];
          if (isDateInMonthYear(baseTime, month, year)) {
            hariHadir++;
            if (aRows[a][12] && aRows[a][12].indexOf('Terlambat') !== -1) {
              kaliTerlambat++;
            }
          }
        }
      }
    }

    var details = [];

    // 2. Izin & Cuti Disetujui (PERIZINAN)
    var hariIzin = 0;
    var sheetIzin = ss.getSheetByName('PERIZINAN');
    if (sheetIzin) {
      var iRows = sheetIzin.getDataRange().getDisplayValues();
      for (var iz = 1; iz < iRows.length; iz++) {
        if (iRows[iz][1] === userId && iRows[iz][7] === 'Approved') {
          if (isDateInMonthYear(iRows[iz][4], month, year) || isDateInMonthYear(iRows[iz][5], month, year)) {
            var dCount = calculateWorkingDays(iRows[iz][4], iRows[iz][5]);
            hariIzin += dCount;
            details.push({
              judul: 'Izin / Cuti: ' + iRows[iz][3],
              nilai: dCount + ' Hari',
              keterangan: iRows[iz][4] + ' s/d ' + iRows[iz][5] + ' — ' + iRows[iz][6]
            });
          }
        }
      }
    }

    // 3. Lembur SPL Disetujui (LEMBUR)
    var totalJamLembur = 0;
    var jumlahSPL = 0;
    var sheetLembur = ss.getSheetByName('LEMBUR');
    if (sheetLembur) {
      var lRows = sheetLembur.getDataRange().getDisplayValues();
      for (var lm = 1; lm < lRows.length; lm++) {
        if (lRows[lm][1] === userId && lRows[lm][8] === 'Approved') {
          if (isDateInMonthYear(lRows[lm][3], month, year)) {
            var jamVal = parseFloat(lRows[lm][6]) || 0;
            totalJamLembur += jamVal;
            jumlahSPL++;
            details.push({
              judul: 'Lembur SPL (' + lRows[lm][0] + ')',
              nilai: jamVal + ' Jam',
              keterangan: 'Tgl ' + lRows[lm][3] + ' (' + lRows[lm][4] + ' - ' + lRows[lm][5] + ') — ' + lRows[lm][7]
            });
          }
        }
      }
    }

    // 4. Perjalanan Dinas SPJ Disetujui (SPJ)
    var totalJarakSPJ = 0;
    var jumlahSPJ = 0;
    var spjDateMap = {};
    var sheetSPJ = ss.getSheetByName('SPJ');
    if (sheetSPJ) {
      var sRows = sheetSPJ.getDataRange().getDisplayValues();
      for (var sp = 1; sp < sRows.length; sp++) {
        spjDateMap[sRows[sp][0]] = sRows[sp][6];
        if (sRows[sp][1] === userId && sRows[sp][8] === 'Approved') {
          if (isDateInMonthYear(sRows[sp][6], month, year)) {
            var kmVal = parseFloat(sRows[sp][5]) || 0;
            totalJarakSPJ += kmVal;
            jumlahSPJ++;
            details.push({
              judul: 'SPJ Dinas: ' + sRows[sp][3] + ' ➔ ' + sRows[sp][4],
              nilai: kmVal + ' KM',
              keterangan: 'Tgl ' + sRows[sp][6] + ' (' + sRows[sp][0] + ') — ' + sRows[sp][7]
            });
          }
        }
      }
    }

    // 5. Klaim Biaya SPJ Disetujui (KLAIM_SPJ)
    var totalNominalKlaim = 0;
    var jumlahKlaimApproved = 0;
    var sheetKlaim = ss.getSheetByName('KLAIM_SPJ');
    if (sheetKlaim) {
      var kRows = sheetKlaim.getDataRange().getDisplayValues();
      var compactPrefix = 'KLM-' + year + month;
      for (var kl = 1; kl < kRows.length; kl++) {
        if (kRows[kl][2] === userId && kRows[kl][8] === 'Approved') {
          var idKlaimStr = kRows[kl][0] || '';
          var linkedSpjDate = spjDateMap[kRows[kl][1]] || '';
          if (idKlaimStr.indexOf(compactPrefix) === 0 || isDateInMonthYear(linkedSpjDate, month, year)) {
            var nom = parseFloat(kRows[kl][5]) || 0;
            totalNominalKlaim += nom;
            jumlahKlaimApproved++;
            details.push({
              judul: 'Klaim SPJ: ' + kRows[kl][4],
              nilai: 'Rp ' + nom.toLocaleString('id-ID'),
              keterangan: 'Ref SPJ: ' + kRows[kl][1] + ' — ' + kRows[kl][7]
            });
          }
        }
      }
    }

    return {
      success: true,
      recap: {
        periodeLabel: (monthNames[month] || month) + ' ' + year,
        idUser: userProfile.idUser,
        nama: userProfile.nama,
        role: userProfile.role,
        jabatan: userProfile.jabatan,
        sisaCuti: userProfile.sisaCuti,
        hariHadir: hariHadir,
        kaliTerlambat: kaliTerlambat,
        hariIzin: hariIzin,
        totalJamLembur: Math.round(totalJamLembur * 10) / 10,
        jumlahSPL: jumlahSPL,
        totalJarakSPJ: totalJarakSPJ,
        jumlahSPJ: jumlahSPJ,
        totalNominalKlaim: totalNominalKlaim,
        jumlahKlaimApproved: jumlahKlaimApproved,
        details: details
      }
    };
  } catch (err) {
    return { success: false, message: 'Gagal menyusun rekap bulanan: ' + err.message };
  }
}

/**
 * HELPER UTILITIES: Sequential ID Generator, Haversine, Folder Drive
 */
function getNextSequentialId(sheet, prefix, colIdx) {
  var rows = sheet.getDataRange().getDisplayValues();
  var count = 0;
  for (var i = 1; i < rows.length; i++) {
    var val = rows[i][colIdx];
    if (val && val.indexOf(prefix) === 0) {
      count++;
    }
  }
  var nextNum = count + 1;
  var pad = ('0000' + nextNum).slice(-4);
  return prefix + pad;
}

function haversineDistance(lat1, lon1, lat2, lon2) {
  var R = 6371000;
  var dLat = (lat2 - lat1) * Math.PI / 180;
  var dLon = (lon2 - lon1) * Math.PI / 180;
  var a = Math.sin(dLat/2) * Math.sin(dLat/2) +
          Math.cos(lat1 * Math.PI / 180) * Math.cos(lat2 * Math.PI / 180) *
          Math.sin(dLon/2) * Math.sin(dLon/2);
  var c = 2 * Math.atan2(Math.sqrt(a), Math.sqrt(1-a));
  return Math.round(R * c);
}

function getOrCreateFolder(folderName) {
  var folders = DriveApp.getFoldersByName(folderName);
  if (folders.hasNext()) {
    return folders.next();
  }
  return DriveApp.createFolder(folderName);
}
