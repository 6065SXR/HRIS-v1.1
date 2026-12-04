/**
 * ============================================================================
 * SISTEM OPERASIONAL & PRESENSI KARYAWAN PT. PETIR
 * File: code.gs
 * Fungsi: Backend API, Evaluasi Shift Dinamis, Validasi 9 Jam, Maps Geocoding & CRUD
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
 * 2. Daftar Titik Lokasi Kantor Multi-Cabang PT. Petir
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
 * Mendeteksi titik koordinat Kolom I & J ke Google Maps -> Kolom K (Lokasi_Wilayah)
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

    // Telusuri hingga 3 hasil teratas untuk mendapatkan komponen Kecamatan/Area dan Kota/Kabupaten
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

    // Bersihkan awalan administratif agar ringkas sesuai format (Area - Kota)
    areaName = areaName.replace(/^(Kecamatan|Kec\.|Kelurahan|Kel\.)\s+/i, '').trim();
    cityName = cityName.replace(/^(Kota Administrasi|Kota|Kabupaten|Kab\.)\s+/i, '').trim();

    if (areaName && cityName && areaName.toLowerCase() !== cityName.toLowerCase()) {
      return '(' + areaName + ' - ' + cityName + ')';
    } else if (cityName) {
      return '(' + cityName + ')';
    } else if (areaName) {
      return '(' + areaName + ')';
    }

    // Fallback dari formatted_address jika komponen tidak lengkap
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
    var minWorkMs = 9 * 60 * 60 * 1000; // 9 Jam Kerja Wajib (Non-Super Admin)

    var dataAbsensi = sheetAbsensi.getDataRange().getDisplayValues();

    // Pengecekan awal aturan 9 jam sebelum upload foto ke Drive agar hemat kuota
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

      // Validasi Wajib 9 Jam Kerja untuk Semua Role kecuali Super Admin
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

    // Normalisasi koordinat Kolom I & J sebelum dideteksi ke Google Maps & dihitung radius
    var cleanLat = normalizeCoordinate(payload.latitude, false);
    var cleanLong = normalizeCoordinate(payload.longitude, true);
    var latTextToSave = (cleanLat !== 0) ? ("'" + cleanLat.toString()) : '0';
    var longTextToSave = (cleanLong !== 0) ? ("'" + cleanLong.toString()) : '0';

    // Deteksi titik Kolom I & J ke Google Maps untuk validasi tempat wilayah di Kolom K
    var lokasiWilayah = getWilayahFromGoogleMaps(cleanLat, cleanLong);

    // Validasi Geofencing Kantor Terdekat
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

    // Unggah Foto Ber-Watermark ke Google Drive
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
 * 5. Statistik Dashboard Utama PT. Petir
 */
function getDashboardStats(userId, userRole) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetAbsensi = ss.getSheetByName('ABSENSI');
    var sheetUsers = ss.getSheetByName('USERS');

    var now = new Date();
    var todayStr = Utilities.formatDate(now, 'Asia/Jakarta', 'dd/MM/yyyy');
    var stats = {
      masuk: '--:--',
      keluar: '--:--',
      terlambat: '0 Kali',
      totalKehadiran: '0 Hari',
      sisaCuti: 12,
      waktuMasukFull: '',
      waktuKeluarFull: ''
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

    if (sheetAbsensi) {
      var aRows = sheetAbsensi.getDataRange().getDisplayValues();
      var attendCount = 0;
      var lateCount = 0;

      for (var a = 1; a < aRows.length; a++) {
        var rUser = aRows[a][1];
        var rIn = aRows[a][4];
        var rOut = aRows[a][5];
        var rStatus = aRows[a][12]; // Kolom M: Status_Hadir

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
      stats.totalKehadiran = attendCount + ' Hari';
      stats.terlambat = lateCount + ' Kali';
    }

    return { success: true, stats: stats };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

/**
 * 6. Riwayat Presensi Kalender dengan Proteksi Hak Akses (RBAC)
 */
function getAttendanceMonitoring(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('ABSENSI');
    if (!sheet) return { success: true, data: [] };

    var rows = sheet.getDataRange().getDisplayValues();
    var requestingRole = (payload && payload.requestingRole) ? payload.requestingRole : 'Super Admin';
    var filterRole = (payload && payload.filterRole) ? payload.filterRole : 'All';

    if (requestingRole !== 'Super Admin') {
      filterRole = requestingRole;
    }

    var list = [];
    for (var i = rows.length - 1; i >= 1; i--) {
      var rRole = rows[i][3];
      if (filterRole === 'All' || rRole === filterRole) {
        list.push({
          idAbsensi: rows[i][0],
          idUser: rows[i][1],
          nama: rows[i][2],
          role: rows[i][3],
          waktuMasuk: rows[i][4],
          waktuKeluar: rows[i][5],
          fotoMasuk: rows[i][6],
          fotoKeluar: rows[i][7],
          lokasiWilayah: rows[i][10], // Kolom K: Lokasi_Wilayah
          statusRadius: rows[i][11],  // Kolom L: Status_Radius
          statusHadir: rows[i][12]    // Kolom M: Status_Hadir
        });
      }
    }
    return { success: true, data: list };
  } catch (err) {
    return { success: false, message: err.message, data: [] };
  }
}

/**
 * 7. Modul Klaim Biaya SPJ (Driver)
 */
function submitKlaimSPJ(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('KLAIM_SPJ');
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

function getKlaimSPJList(userId, role) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('KLAIM_SPJ');
    if (!sheet) return { success: true, data: [] };

    var rows = sheet.getDataRange().getDisplayValues();
    var list = [];
    for (var i = rows.length - 1; i >= 1; i--) {
      if (role === 'Super Admin' || rows[i][2] === userId) {
        list.push({
          idKlaim: rows[i][0],
          idSPJ: rows[i][1],
          idUser: rows[i][2],
          nama: rows[i][3],
          kategori: rows[i][4],
          nominal: rows[i][5],
          fotoStruk: rows[i][6],
          keterangan: rows[i][7],
          statusApproval: rows[i][8]
        });
      }
    }
    return { success: true, data: list };
  } catch (err) {
    return { success: false, message: err.message, data: [] };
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

function getLemburList(userId, role) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('LEMBUR');
    if (!sheet) return { success: true, data: [] };

    var rows = sheet.getDataRange().getDisplayValues();
    var list = [];
    for (var i = rows.length - 1; i >= 1; i--) {
      if (role === 'Super Admin' || rows[i][1] === userId) {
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
 * 10. Modul Broadcast Pengumuman Perusahaan (Admin)
 */
function getActivePengumuman() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('PENGUMUMAN');
    if (!sheet) return { success: true, data: null };

    var rows = sheet.getDataRange().getDisplayValues();
    for (var i = rows.length - 1; i >= 1; i--) {
      if (rows[i][4] === 'Aktif') {
        return {
          success: true,
          data: {
            idPengumuman: rows[i][0],
            judul: rows[i][1],
            isiPesan: rows[i][2],
            tanggalPosting: rows[i][3]
          }
        };
      }
    }
    return { success: true, data: null };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function submitPengumuman(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('PENGUMUMAN');
    var now = new Date();
    var todayStr = Utilities.formatDate(now, 'Asia/Jakarta', 'dd/MM/yyyy');
    var dateCompact = Utilities.formatDate(now, 'Asia/Jakarta', 'yyyyMMdd');

    var newId = getNextSequentialId(sheet, 'PGM-' + dateCompact + '-', 0);
    sheet.appendRow([newId, payload.judul, payload.isiPesan, todayStr, 'Aktif']);
    SpreadsheetApp.flush();
    return { success: true, message: 'Pengumuman resmi berhasil dipublikasikan!' };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

/**
 * 11. Pengajuan Cuti & Izin Umum
 */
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
    var rows = sheet.getDataRange().getDisplayValues();
    for (var i = 1; i < rows.length; i++) {
      if (rows[i][0] === idIzin) {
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
 * 13. Manajemen Pengguna PT. Petir (Super Admin)
 */
function getUsersList(page, limit, search) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('USERS');
    if (!sheet) return { success: true, data: [] };

    var rows = sheet.getDataRange().getDisplayValues();
    var list = [];
    for (var i = 1; i < rows.length; i++) {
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
    return { success: true, data: list };
  } catch (err) {
    return { success: false, message: err.message, data: [] };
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
 * 14. Master Data Shift PT. Petir (Super Admin)
 */
function getShiftsList() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('SHIFTS');
    if (!sheet) return { success: true, data: [] };

    var rows = sheet.getDataRange().getDisplayValues();
    var list = [];
    for (var i = 1; i < rows.length; i++) {
      list.push({
        idShift: rows[i][0],
        namaShift: rows[i][1],
        roleTarget: rows[i][2],
        jamMasuk: rows[i][3],
        jamKeluar: rows[i][4],
        toleransiMenit: rows[i][5]
      });
    }
    return { success: true, data: list };
  } catch (err) {
    return { success: false, message: err.message, data: [] };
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
