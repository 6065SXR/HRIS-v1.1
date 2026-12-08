/**
 * ============================================================================
 * SISTEM OPERASIONAL & PRESENSI KARYAWAN PT. PETIR
 * File: code.gs
 * Fungsi: Entry Point Web App, Autentikasi Login, Drive/Maps Cache & Shared Helpers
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
 * 1. Autentikasi Login Pengguna (Membawa Profil Lengkap & Penempatan Klien)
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
            sisaCuti: parseInt(row[6], 10) || 0,
            noHp: (row[8] && row[8] !== '-') ? row[8] : '',
            nikKtp: (row[9] && row[9] !== '-') ? row[9] : '',
            npwp: (row[10] && row[10] !== '-') ? row[10] : '',
            namaBank: (row[11] && row[11] !== '-') ? row[11] : '',
            noRekening: (row[12] && row[12] !== '-') ? row[12] : '',
            alamat: (row[13] && row[13] !== '-') ? row[13] : '',
            kontakDarurat: (row[14] && row[14] !== '-') ? row[14] : '',
            penempatanKlien: (row[15] && row[15] !== '-') ? row[15] : 'Internal PT. Petir'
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
 * Helper Konversi Tanggal ISO (yyyy-MM-dd) ke Format Indonesia (dd/MM/yyyy)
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

/**
 * Helper Pemetaan Wilayah Otomatis via Google Maps Reverse Geocoding + CacheService
 */
function getWilayahFromGoogleMaps(lat, long) {
  try {
    var numLat = normalizeCoordinate(lat, false);
    var numLong = normalizeCoordinate(long, true);
    if (isNaN(numLat) || isNaN(numLong) || (numLat === 0 && numLong === 0)) {
      return 'Lokasi Tidak Terdeteksi';
    }

    // Cek cache wilayah berdasarkan grid ~110m (3 desimal) selama 6 jam
    var cache = null;
    var cacheKey = 'GEO_' + numLat.toFixed(3) + '_' + numLong.toFixed(3);
    try {
      cache = CacheService.getScriptCache();
      var cachedArea = cache.get(cacheKey);
      if (cachedArea) return cachedArea;
    } catch (ce) {}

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

    var finalWilayah = 'Lokasi Terdeteksi';
    if (areaName && cityName && areaName.toLowerCase() !== cityName.toLowerCase()) {
      finalWilayah = '(' + areaName + ' - ' + cityName + ')';
    } else if (cityName) {
      finalWilayah = '(' + cityName + ')';
    } else if (areaName) {
      finalWilayah = '(' + areaName + ')';
    } else if (response.results[0].formatted_address) {
      var addrParts = response.results[0].formatted_address.split(',');
      if (addrParts.length >= 3) {
        var p1 = addrParts[1].replace(/^(Kec\.|Kecamatan|Kel\.|Kelurahan)\s+/i, '').trim();
        var p2 = addrParts[2].replace(/^(Kota|Kabupaten|Kab\.)\s+/i, '').replace(/[0-9]/g, '').trim();
        if (p1 && p2) finalWilayah = '(' + p1 + ' - ' + p2 + ')';
      }
    }

    if (cache && finalWilayah !== 'Lokasi Tidak Terdeteksi') {
      try {
        cache.put(cacheKey, finalWilayah, 21600);
      } catch (ce2) {}
    }

    return finalWilayah;
  } catch (err) {
    return 'Lokasi Tidak Terdeteksi';
  }
}

/**
 * HELPER UTILITIES: Sequential ID Generator, Haversine, Cached Folder & Fast Upload
 */
function getNextSequentialId(sheet, prefix, colIdx) {
  var rows = sheet.getDataRange().getDisplayValues();
  var maxSeq = 0;
  for (var i = 1; i < rows.length; i++) {
    var val = (rows[i][colIdx] || '').toString().trim();
    if (val && val.indexOf(prefix) === 0) {
      var suffix = val.slice(prefix.length);
      var parsedNum = parseInt(suffix, 10);
      if (!isNaN(parsedNum) && parsedNum > maxSeq) {
        maxSeq = parsedNum;
      } else {
        maxSeq++;
      }
    }
  }
  var nextNum = maxSeq + 1;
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

/**
 * Ambil Folder Google Drive dengan Cache ID pada PropertiesService (Tanpa Scan Berulang)
 */
function getOrCreateFolder(folderName) {
  var props = PropertiesService.getScriptProperties();
  var propKey = 'FOLDER_ID_' + folderName;
  var cachedId = props.getProperty(propKey);

  if (cachedId) {
    try {
      var cachedFolder = DriveApp.getFolderById(cachedId);
      if (cachedFolder && !cachedFolder.isTrashed()) {
        return cachedFolder;
      }
    } catch (e) {}
  }

  var folders = DriveApp.getFoldersByName(folderName);
  var folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(folderName);
  try {
    props.setProperty(propKey, folder.getId());
  } catch (e2) {}
  return folder;
}

/**
 * Helper Upload Foto Base64 Cepat & Aman ke Google Drive
 */
function uploadBase64ImageFast(folderName, fileName, base64Str) {
  try {
    if (!base64Str || base64Str.indexOf('base64,') === -1) return '-';
    var folder = getOrCreateFolder(folderName);
    var base64Data = base64Str.split('base64,')[1];
    var blob = Utilities.newBlob(Utilities.base64Decode(base64Data), 'image/jpeg', fileName);
    var file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return file.getUrl();
  } catch (err) {
    Logger.log('Catatan upload foto (' + fileName + '): ' + err.message);
    return '-';
  }
}
