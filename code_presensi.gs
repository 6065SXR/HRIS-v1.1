/**
 * ============================================================================
 * MODUL BACKEND (3/8): PRESENSI GEOFENCING GPS, ANTI-FAKE GPS, MODE TANPA FOTO,
 *                      JENDELA ABSEN MASUK H-1 JAM, REKAP HARIAN + JADWAL SHIFT,
 *                      MONITORING & KOREKSI ABSENSI
 * File: code_presensi.gs
 * ============================================================================
 */

var EARLY_CHECKIN_WINDOW_MINUTES_ = 60;
var MIN_WORK_HOURS_MS_ = 9 * 60 * 60 * 1000;
var MAX_OPEN_SHIFT_SESSION_MS_ = 18 * 60 * 60 * 1000;

/* ============================================================================
   0. HELPER ROLE SERVER (RBAC) — PENGAMAN AGAR TIDAK ERROR "NOT DEFINED"
   ============================================================================ */
function isSystemMasterRoleServer_(role) {
  var r = (role || '').toString().trim();
  return (r === 'Super Admin' || r === 'Admin');
}

function isExecutiveManagerRoleServer_(role) {
  var r = (role || '').toString().trim();
  return (
    r === 'Manager HR' ||
    r === 'Manager Finance' ||
    r === 'Manager Operasional' ||
    r === 'Manager Staff'
  );
}

function isOfficerLeaderRoleServer_(role) {
  var r = (role || '').toString().trim();
  return (
    r === 'Staff HR' ||
    r === 'Staff Finance' ||
    r === 'Supervisor' ||
    r === 'Komandan Regu' ||
    r === 'Supervisor Driver'
  );
}

function hasManagementAccessServer_(role) {
  return (
    isSystemMasterRoleServer_(role) ||
    isExecutiveManagerRoleServer_(role) ||
    isOfficerLeaderRoleServer_(role)
  );
}

/* ============================================================================
   1. HELPER FORMAT JARAK (M -> KM), DURASI TELAT, WAKTU JAKARTA & HAVERSINE
   ============================================================================ */

/**
 * Konversi otomatis jarak meter >= 1000m menjadi satuan Km
 * Contoh: 1000 -> "1 Km", 5343 -> "5,34 Km", 11078 -> "11,08 Km", 85 -> "85m"
 */
function formatDistanceMetersOrKmServer_(metersVal) {
  var m = Math.round(parseFloat(metersVal) || 0);
  if (m >= 1000) {
    var km = m / 1000;
    var formattedKm = (m % 1000 === 0)
      ? km.toString()
      : km.toFixed(2).replace(/\.?0+$/, '').replace('.', ',');
    return formattedKm + ' Km';
  }
  return m + 'm';
}

/**
 * Format durasi keterlambatan (menit) menjadi "X Jam Y Menit" / "Y Menit"
 */
function formatLateDuration(diffMinutes) {
  var mins = Math.max(0, Math.round(parseFloat(diffMinutes) || 0));
  if (mins <= 0) return '0 Menit';
  var h = Math.floor(mins / 60);
  var rem = mins % 60;
  if (h > 0 && rem > 0) return h + ' Jam ' + rem + ' Menit';
  if (h > 0) return h + ' Jam';
  return rem + ' Menit';
}

/**
 * Hitung jarak Haversine antara dua koordinat GPS (dalam meter)
 */
function calcHaversineDistanceMeters_(lat1, lon1, lat2, lon2) {
  var R = 6371000;
  var dLat = (lat2 - lat1) * Math.PI / 180;
  var dLon = (lon2 - lon1) * Math.PI / 180;
  var a = Math.sin(dLat / 2) * Math.sin(dLat / 2) +
          Math.cos(lat1 * Math.PI / 180) * Math.cos(lat2 * Math.PI / 180) *
          Math.sin(dLon / 2) * Math.sin(dLon / 2);
  var c = 2 * Math.atan2(Math.sqrt(a), Math.sqrt(1 - a));
  return Math.round(R * c);
}

/**
 * Parse format jam "HH:mm" atau "HH.mm" menjadi total menit (0 - 1439)
 */
function parseHHMMToMinutes_(timeStr) {
  if (!timeStr) return null;
  var m = timeStr.toString().trim().match(/(\d{1,2})[:.](\d{2})/);
  if (!m) return null;
  var h = parseInt(m[1], 10);
  var min = parseInt(m[2], 10);
  if (isNaN(h) || isNaN(min) || h < 0 || h > 23 || min < 0 || min > 59) return null;
  return (h * 60) + min;
}

/**
 * Format total menit menjadi string "HH:mm" (mendukung wrap 24 jam)
 */
function formatMinutesToHHMM_(totalMinutes) {
  var norm = ((Math.round(totalMinutes) % 1440) + 1440) % 1440;
  var h = Math.floor(norm / 60);
  var m = norm % 60;
  return ('0' + h).slice(-2) + ':' + ('0' + m).slice(-2);
}

/**
 * Informasi jam server aktual zona waktu Asia/Jakarta (WIB)
 */
function getJakartaClockInfo_(dateObj) {
  var dt = (dateObj instanceof Date && !isNaN(dateObj.getTime())) ? dateObj : new Date();
  var dateIndo = Utilities.formatDate(dt, 'Asia/Jakarta', 'dd/MM/yyyy');
  var timeStr = Utilities.formatDate(dt, 'Asia/Jakarta', 'HH:mm:ss');
  var hh = parseInt(Utilities.formatDate(dt, 'Asia/Jakarta', 'HH'), 10) || 0;
  var mm = parseInt(Utilities.formatDate(dt, 'Asia/Jakarta', 'mm'), 10) || 0;
  return {
    dateObj: dt,
    dateIndo: dateIndo,
    timeStr: timeStr,
    timeShort: timeStr.slice(0, 5),
    hour: hh,
    minute: mm,
    totalMinutes: (hh * 60) + mm,
    serverTimeMs: dt.getTime()
  };
}

/**
 * Parse timestamp Indonesia ("dd/MM/yyyy HH:mm:ss") atau ISO menjadi Date akurat (WIB -> UTC epoch)
 */
function parseIndoDateTimeServer(dateTimeStr) {
  if (!dateTimeStr) return null;
  var raw = dateTimeStr.toString().trim();
  if (!raw || raw === '-') return null;

  var parts = raw.split(/\s+/);
  var datePart = parts[0] || '';
  var timePart = parts[1] || '00:00:00';

  var d = 0, m = 0, y = 0;
  if (datePart.indexOf('/') !== -1) {
    var dp = datePart.split('/');
    if (dp.length !== 3) return null;
    d = parseInt(dp[0], 10);
    m = parseInt(dp[1], 10);
    y = parseInt(dp[2], 10);
  } else if (datePart.indexOf('-') !== -1) {
    var ip = datePart.split('-');
    if (ip.length !== 3) return null;
    if (ip[0].length === 4) {
      y = parseInt(ip[0], 10);
      m = parseInt(ip[1], 10);
      d = parseInt(ip[2], 10);
    } else {
      d = parseInt(ip[0], 10);
      m = parseInt(ip[1], 10);
      y = parseInt(ip[2], 10);
    }
  } else {
    return null;
  }

  var tp = timePart.split(':');
  var hh = tp.length >= 1 ? (parseInt(tp[0], 10) || 0) : 0;
  var mm = tp.length >= 2 ? (parseInt(tp[1], 10) || 0) : 0;
  var ss = tp.length >= 3 ? (parseInt(tp[2], 10) || 0) : 0;

  if (isNaN(d) || isNaN(m) || isNaN(y) || d < 1 || d > 31 || m < 1 || m > 12 || y < 1970) {
    return null;
  }

  // Konversi waktu WIB (UTC+7) ke timestamp UTC epoch yang konsisten di semua timezone project
  return new Date(Date.UTC(y, m - 1, d, hh - 7, mm, ss));
}

/**
 * Parse hanya bagian tanggal ("dd/MM/yyyy" atau "yyyy-MM-dd") menjadi midnight UTC ms
 */
function parseIndoDateOnlyToMidnightMs_(dateStr) {
  if (!dateStr) return null;
  var clean = dateStr.toString().trim().split(/\s+/)[0];
  if (!clean || clean === '-') return null;

  var indo = convertIsoDateToIndo(clean);
  var p = indo.split('/');
  if (p.length !== 3) return null;

  var d = parseInt(p[0], 10);
  var m = parseInt(p[1], 10);
  var y = parseInt(p[2], 10);
  if (isNaN(d) || isNaN(m) || isNaN(y) || d < 1 || d > 31 || m < 1 || m > 12) return null;

  return Date.UTC(y, m - 1, d, 0, 0, 0);
}

/**
 * Geser tanggal "dd/MM/yyyy" sebanyak deltaDays (mis. -1 untuk kemarin)
 */
function shiftDateIndoByDays_(dateIndo, deltaDays) {
  var midMs = parseIndoDateOnlyToMidnightMs_(dateIndo);
  if (midMs === null) return dateIndo;
  var shifted = new Date(midMs + (deltaDays * 24 * 60 * 60 * 1000));
  var dd = ('0' + shifted.getUTCDate()).slice(-2);
  var mm = ('0' + (shifted.getUTCMonth() + 1)).slice(-2);
  var yyyy = shifted.getUTCFullYear().toString();
  return dd + '/' + mm + '/' + yyyy;
}

/**
 * Normalisasi pencocokan tanggal pada timestamp log absensi (tahan format 1 digit tgl/bln)
 */
function timestampMatchesIndoDate_(timestampStr, targetDateIndo) {
  if (!timestampStr || !targetDateIndo) return false;
  var clean = timestampStr.toString().trim();
  if (!clean) return false;
  if (clean.indexOf(targetDateIndo) !== -1) return true;
  var dateOnly = clean.split(/\s+/)[0];
  if (!dateOnly) return false;
  return convertIsoDateToIndo(dateOnly) === targetDateIndo;
}

/* ============================================================================
   2. HELPER KATALOG SHIFT, PRIORITAS TUKAR/ROSTER/DEFAULT & JENDELA H-1 JAM
   ============================================================================ */

/**
 * Mapping role ke role target pada master SHIFTS
 */
function getEffectiveRoleTarget_(role) {
  if (role === 'Supervisor Driver') return 'Driver';
  if (role === 'Komandan Regu') return 'Security';
  if (
    role === 'Manager Staff' ||
    role === 'Manager HR' ||
    role === 'Manager Finance' ||
    role === 'Manager Operasional' ||
    role === 'Staff HR' ||
    role === 'Staff Finance' ||
    role === 'Admin Finance' ||
    role === 'Supervisor' ||
    role === 'Admin'
  ) {
    return 'Staff';
  }
  return role || 'Staff';
}

/**
 * Muat master SHIFTS satu kali ke dalam struktur lookup cepat
 */
function loadAllShiftsCatalog_(ss) {
  var list = [];
  var byId = {};
  var byName = {};
  var fallback = {
    idShift: 'REG',
    namaShift: 'Reguler',
    roleTarget: 'All',
    jamMasuk: '08:00',
    jamKeluar: '17:00',
    toleransiMenit: 15
  };

  var sheetShifts = ss ? ss.getSheetByName('SHIFTS') : null;
  if (sheetShifts && sheetShifts.getLastRow() > 1) {
    var sRows = sheetShifts.getDataRange().getDisplayValues();
    for (var s = 1; s < sRows.length; s++) {
      if (!sRows[s][0] && !sRows[s][1]) continue;
      var sObj = {
        idShift: (sRows[s][0] || '').toString().trim(),
        namaShift: (sRows[s][1] || '').toString().trim(),
        roleTarget: (sRows[s][2] || 'All').toString().trim(),
        jamMasuk: (sRows[s][3] || '08:00').toString().trim(),
        jamKeluar: (sRows[s][4] || '17:00').toString().trim(),
        toleransiMenit: parseInt(sRows[s][5], 10)
      };
      if (isNaN(sObj.toleransiMenit) || sObj.toleransiMenit < 0) sObj.toleransiMenit = 15;
      list.push(sObj);
      if (sObj.idShift) byId[sObj.idShift.toUpperCase()] = sObj;
      if (sObj.namaShift) byName[sObj.namaShift.toLowerCase()] = sObj;
    }
  }

  return { list: list, byId: byId, byName: byName, fallback: fallback };
}

/**
 * Tentukan default master shift berdasarkan role jika belum di-input di ROSTER_SHIFT
 */
function getDefaultMasterShiftForRole_(role, effectiveRoleTarget, allShiftsList, fallbackDefaultShift) {
  var list = allShiftsList || [];
  var rNorm = (role || '').toString().trim().toLowerCase();
  var effNorm = (effectiveRoleTarget || role || 'Staff').toString().trim().toLowerCase();

  var pickBestFromCandidates = function(cands, preferPagi) {
    if (!cands || cands.length === 0) return null;
    if (cands.length === 1) return cands[0];
    for (var c = 0; c < cands.length; c++) {
      var nLow = (cands[c].namaShift || '').toLowerCase();
      if (preferPagi && nLow.indexOf('pagi') !== -1) return cands[c];
      if (!preferPagi && (nLow.indexOf('reguler') !== -1 || nLow.indexOf('regular') !== -1 || nLow.indexOf('office') !== -1 || nLow.indexOf('operasional') !== -1)) {
        return cands[c];
      }
    }
    return cands[0];
  };

  var preferPagiFlag = (effNorm === 'security');

  // 1. Cocok exact roleTarget === role
  var exactMatches = [];
  for (var i = 0; i < list.length; i++) {
    if ((list[i].roleTarget || '').toLowerCase() === rNorm) {
      exactMatches.push(list[i]);
    }
  }
  if (exactMatches.length > 0) {
    return pickBestFromCandidates(exactMatches, preferPagiFlag);
  }

  // 2. Cocok effectiveRoleTarget
  var effMatches = [];
  for (var j = 0; j < list.length; j++) {
    if ((list[j].roleTarget || '').toLowerCase() === effNorm) {
      effMatches.push(list[j]);
    }
  }
  if (effMatches.length > 0) {
    return pickBestFromCandidates(effMatches, preferPagiFlag);
  }

  // 3. Prioritaskan Shift Reguler/Office untuk karyawan non-roster
  for (var k = 0; k < list.length; k++) {
    var nm = (list[k].namaShift || '').toLowerCase();
    if (nm.indexOf('reguler') !== -1 || nm.indexOf('regular') !== -1 || nm.indexOf('office') !== -1) {
      return list[k];
    }
  }

  // 4. Fallback standar Reguler 08:00 - 17:00
  return fallbackDefaultShift || {
    idShift: 'REG',
    namaShift: 'Reguler',
    roleTarget: 'All',
    jamMasuk: '08:00',
    jamKeluar: '17:00',
    toleransiMenit: 15
  };
}

/**
 * Resolve nama/kode shift dari sheet TUKAR_SHIFT atau ROSTER_SHIFT menjadi objek shift lengkap
 */
function resolveShiftFromString_(rawShiftStr, allShiftsById, allShiftsByName, allShiftsList) {
  if (!rawShiftStr) return null;
  var str = rawShiftStr.toString().trim();
  if (!str || str === '-') return null;

  var low = str.toLowerCase();
  if (low === 'off' || low.indexOf('off duty') !== -1 || low.indexOf('libur') !== -1 || low.indexOf('digantikan') !== -1) {
    return null;
  }

  var stripped = str.replace(/\s*\([^)]*\)\s*/g, '').trim();
  var stripLow = stripped.toLowerCase();

  if (allShiftsById && allShiftsById[str.toUpperCase()]) return allShiftsById[str.toUpperCase()];
  if (allShiftsById && allShiftsById[stripped.toUpperCase()]) return allShiftsById[stripped.toUpperCase()];
  if (allShiftsByName && allShiftsByName[low]) return allShiftsByName[low];
  if (allShiftsByName && allShiftsByName[stripLow]) return allShiftsByName[stripLow];

  var list = allShiftsList || [];
  // Pencocokan parsial nama shift (mis. "Security Shift Malam" vs "Shift Malam")
  for (var i = 0; i < list.length; i++) {
    var shLow = (list[i].namaShift || '').toLowerCase();
    if (!shLow) continue;
    if (low.indexOf(shLow) !== -1 || (stripLow && shLow.indexOf(stripLow) !== -1)) {
      return list[i];
    }
  }

  // Pencocokan kode singkat SP / SS / SM / REG
  var up = stripped.toUpperCase();
  var keywordTarget = '';
  if (up === 'SP' || stripLow.indexOf('pagi') !== -1) keywordTarget = 'pagi';
  else if (up === 'SS' || stripLow.indexOf('siang') !== -1) keywordTarget = 'siang';
  else if (up === 'SM' || stripLow.indexOf('malam') !== -1) keywordTarget = 'malam';
  else if (up === 'REG' || up === 'R' || stripLow.indexOf('reguler') !== -1 || stripLow.indexOf('regular') !== -1 || stripLow.indexOf('office') !== -1) keywordTarget = 'reguler';

  if (keywordTarget) {
    for (var j = 0; j < list.length; j++) {
      if ((list[j].namaShift || '').toLowerCase().indexOf(keywordTarget) !== -1) {
        return list[j];
      }
    }
    if (keywordTarget === 'pagi') return { idShift: 'SP', namaShift: 'Shift Pagi', jamMasuk: '07:00', jamKeluar: '15:00', toleransiMenit: 15 };
    if (keywordTarget === 'siang') return { idShift: 'SS', namaShift: 'Shift Siang', jamMasuk: '15:00', jamKeluar: '23:00', toleransiMenit: 15 };
    if (keywordTarget === 'malam') return { idShift: 'SM', namaShift: 'Shift Malam', jamMasuk: '23:00', jamKeluar: '07:00', toleransiMenit: 15 };
    if (keywordTarget === 'reguler') return { idShift: 'REG', namaShift: 'Reguler', jamMasuk: '08:00', jamKeluar: '17:00', toleransiMenit: 15 };
  }

  // Fallback jika terdapat format jam "(HH:mm - HH:mm)"
  var timeMatch = str.match(/(\d{1,2}[:.]\d{2})\s*[-–]\s*(\d{1,2}[:.]\d{2})/);
  if (timeMatch) {
    return {
      idShift: 'CUSTOM',
      namaShift: stripped || str,
      jamMasuk: timeMatch[1].replace('.', ':'),
      jamKeluar: timeMatch[2].replace('.', ':'),
      toleransiMenit: 15
    };
  }

  return null;
}

/**
 * Baca jadwal aktual seorang karyawan pada targetDateIndo dari TUKAR_SHIFT (Approved) dan ROSTER_SHIFT
 */
function readScheduledShiftForDate_(userId, targetDateIndo, tRows, rRows, allShiftsById, allShiftsByName, allShiftsList) {
  var result = {
    isReplacedOff: false,
    replacedByName: '',
    swappedShift: null,
    isBackupCover: false,
    hasApprovedBackupShift: false,
    backupShift: null,
    backupFromName: '',
    rosterShift: null,
    rosterIsOff: false
  };

  if (!userId || !targetDateIndo) return result;
  var uidTrim = userId.toString().trim();

  // Prioritas 1: TUKAR_SHIFT yang sudah Approved oleh HRD/Manajemen
  if (tRows && tRows.length > 1) {
    for (var t = 1; t < tRows.length; t++) {
      var stHrd = (tRows[t][12] || '').toString().trim();
      if (stHrd !== 'Approved') continue;

      var tDateIndo = convertIsoDateToIndo(tRows[t][7]);
      if (tDateIndo !== targetDateIndo) continue;

      var jenis = (tRows[t][2] || '').toString().trim();
      var pemohonId = (tRows[t][3] || '').toString().trim();
      var namaPemohon = (tRows[t][4] || '').toString().trim();
      var penggantiId = (tRows[t][5] || '').toString().trim();
      var namaPengganti = (tRows[t][6] || '').toString().trim();
      var shiftPemohonStr = (tRows[t][8] || '').toString().trim();
      var shiftPenggantiStr = (tRows[t][9] || '').toString().trim();

      var isSwap = (jenis.toLowerCase().indexOf('tukar') !== -1);

      if (pemohonId === uidTrim) {
        if (isSwap) {
          var newPemShift = resolveShiftFromString_(shiftPenggantiStr, allShiftsById, allShiftsByName, allShiftsList);
          if (newPemShift) {
            result.swappedShift = newPemShift;
            result.isReplacedOff = false;
          } else {
            result.isReplacedOff = true;
            result.replacedByName = namaPengganti || 'Rekan';
          }
        } else {
          result.isReplacedOff = true;
          result.replacedByName = namaPengganti || 'Rekan';
        }
      } else if (penggantiId === uidTrim) {
        var coverShift = resolveShiftFromString_(shiftPemohonStr, allShiftsById, allShiftsByName, allShiftsList);
        if (isSwap) {
          if (coverShift) {
            result.swappedShift = coverShift;
            result.isReplacedOff = false;
          }
        } else {
          if (coverShift) {
            result.isBackupCover = true;
            result.hasApprovedBackupShift = true;
            result.backupShift = coverShift;
            result.backupFromName = namaPemohon || 'Rekan';
          }
        }
      }
    }
  }

  // Prioritas 2: ROSTER_SHIFT bulanan
  if (rRows && rRows.length > 1) {
    for (var r = 1; r < rRows.length; r++) {
      var rUid = (rRows[r][4] || '').toString().trim();
      if (rUid !== uidTrim) continue;

      var rDateIndo = convertIsoDateToIndo(rRows[r][3]);
      if (rDateIndo !== targetDateIndo) continue;

      var rShiftId = (rRows[r][7] || '').toString().trim();
      var rShiftName = (rRows[r][8] || '').toString().trim();
      var rJamKerja = (rRows[r][9] || '').toString().trim();
      var rNameLow = rShiftName.toLowerCase();

      if (
        rShiftId.toUpperCase() === 'OFF' ||
        rNameLow === 'off' ||
        rNameLow.indexOf('libur') !== -1 ||
        rNameLow.indexOf('off duty') !== -1
      ) {
        result.rosterShift = null;
        result.rosterIsOff = true;
      } else {
        var matchedRoster = resolveShiftFromString_(rShiftId, allShiftsById, allShiftsByName, allShiftsList) ||
                            resolveShiftFromString_(rShiftName, allShiftsById, allShiftsByName, allShiftsList);

        if (!matchedRoster && rJamKerja && rJamKerja !== '-') {
          var jmRange = rJamKerja.match(/(\d{1,2}[:.]\d{2})\s*[-–]\s*(\d{1,2}[:.]\d{2})/);
          if (jmRange) {
            matchedRoster = {
              idShift: rShiftId || 'ROSTER',
              namaShift: rShiftName || 'Shift Roster',
              jamMasuk: jmRange[1].replace('.', ':'),
              jamKeluar: jmRange[2].replace('.', ':'),
              toleransiMenit: 15
            };
          }
        }

        if (matchedRoster) {
          result.rosterShift = matchedRoster;
          result.rosterIsOff = false;
        }
      }
    }
  }

  return result;
}

/**
 * Evaluasi apakah jendela Absen Masuk sedang terbuka (mulai 1 jam sebelum jam masuk)
 * Menangani Shift Malam lintas-hari dengan akurat agar jam 10:00 pagi ditolak untuk shift 23:00
 */
function evaluateShiftCheckInWindow_(shiftObj, nowMinutes, isFromPrevDay) {
  var startMin = parseHHMMToMinutes_(shiftObj && shiftObj.jamMasuk ? shiftObj.jamMasuk : '08:00');
  var endMin = parseHHMMToMinutes_(shiftObj && shiftObj.jamKeluar ? shiftObj.jamKeluar : '17:00');
  if (startMin === null) startMin = 8 * 60;
  if (endMin === null) endMin = 17 * 60;

  var isOvernight = (endMin <= startMin);
  var rawOpenMin = startMin - EARLY_CHECKIN_WINDOW_MINUTES_;
  var openTimeStr = formatMinutesToHHMM_(rawOpenMin);

  if (isFromPrevDay) {
    if (isOvernight && nowMinutes < endMin) {
      return {
        isOpen: true,
        isTooEarly: false,
        isExpired: false,
        openTimeStr: openTimeStr,
        startMin: startMin,
        endMin: endMin,
        isOvernight: true,
        diffFromStartMinutes: (nowMinutes + 1440) - startMin
      };
    }
    return {
      isOpen: false,
      isTooEarly: false,
      isExpired: true,
      openTimeStr: openTimeStr,
      startMin: startMin,
      endMin: endMin,
      isOvernight: isOvernight,
      diffFromStartMinutes: (nowMinutes + 1440) - startMin
    };
  }

  if (isOvernight) {
    if (rawOpenMin >= 0) {
      if (nowMinutes < rawOpenMin) {
        return {
          isOpen: false,
          isTooEarly: true,
          isExpired: false,
          openTimeStr: openTimeStr,
          startMin: startMin,
          endMin: endMin,
          isOvernight: true,
          diffFromStartMinutes: nowMinutes - startMin
        };
      }
      return {
        isOpen: true,
        isTooEarly: false,
        isExpired: false,
        openTimeStr: openTimeStr,
        startMin: startMin,
        endMin: endMin,
        isOvernight: true,
        diffFromStartMinutes: nowMinutes - startMin
      };
    } else {
      if (nowMinutes < endMin) {
        return {
          isOpen: true,
          isTooEarly: false,
          isExpired: false,
          openTimeStr: openTimeStr,
          startMin: startMin,
          endMin: endMin,
          isOvernight: true,
          diffFromStartMinutes: nowMinutes - startMin
        };
      }
      return {
        isOpen: false,
        isTooEarly: false,
        isExpired: true,
        openTimeStr: openTimeStr,
        startMin: startMin,
        endMin: endMin,
        isOvernight: true,
        diffFromStartMinutes: nowMinutes - startMin
      };
    }
  }

  // Shift reguler / satu hari (mis. 07:00-15:00, 08:00-17:00, 15:00-23:00)
  if (nowMinutes < rawOpenMin) {
    return {
      isOpen: false,
      isTooEarly: true,
      isExpired: false,
      openTimeStr: openTimeStr,
      startMin: startMin,
      endMin: endMin,
      isOvernight: false,
      diffFromStartMinutes: nowMinutes - startMin
    };
  }
  if (nowMinutes >= endMin) {
    return {
      isOpen: false,
      isTooEarly: false,
      isExpired: true,
      openTimeStr: openTimeStr,
      startMin: startMin,
      endMin: endMin,
      isOvernight: false,
      diffFromStartMinutes: nowMinutes - startMin
    };
  }
  return {
    isOpen: true,
    isTooEarly: false,
    isExpired: false,
    openTimeStr: openTimeStr,
    startMin: startMin,
    endMin: endMin,
    isOvernight: false,
    diffFromStartMinutes: nowMinutes - startMin
  };
}

/**
 * Penentu jadwal shift aktif + status buka/tutup jendela Absen Masuk (H-1 jam)
 * Digunakan bersama oleh getActiveShiftStatus, submitPresensi, dan findMatchingShift
 */
function resolveEmployeeScheduleAndWindow_(ss, userId, role, targetDateObj, isCheckingBackupSession) {
  var clock = getJakartaClockInfo_(targetDateObj);
  var catalog = loadAllShiftsCatalog_(ss);
  var sheetTukar = ss ? ss.getSheetByName('TUKAR_SHIFT') : null;
  var sheetRoster = ss ? ss.getSheetByName('ROSTER_SHIFT') : null;

  var tRows = (sheetTukar && sheetTukar.getLastRow() > 1) ? sheetTukar.getDataRange().getDisplayValues() : [];
  var rRows = (sheetRoster && sheetRoster.getLastRow() > 1) ? sheetRoster.getDataRange().getDisplayValues() : [];

  var effRole = getEffectiveRoleTarget_(role);
  var schedToday = readScheduledShiftForDate_(userId, clock.dateIndo, tRows, rRows, catalog.byId, catalog.byName, catalog.list);

  // Periksa Shift Malam kemarin yang masih berjalan pada dini hari (sebelum jam 12:00 siang)
  if (!isCheckingBackupSession && clock.hour < 12) {
    var yesterdayIndo = shiftDateIndoByDays_(clock.dateIndo, -1);
    var schedYesterday = readScheduledShiftForDate_(userId, yesterdayIndo, tRows, rRows, catalog.byId, catalog.byName, catalog.list);
    var yestShift = null;
    var yestSource = 'Roster';

    if (!schedYesterday.isReplacedOff) {
      if (schedYesterday.swappedShift) {
        yestShift = schedYesterday.swappedShift;
        yestSource = 'Tukar Shift';
      } else if (schedYesterday.isBackupCover && schedYesterday.backupShift) {
        yestShift = schedYesterday.backupShift;
        yestSource = 'Ganti Shift';
      } else if (schedYesterday.rosterShift) {
        yestShift = schedYesterday.rosterShift;
        yestSource = 'Roster';
      }
    }

    if (yestShift) {
      var yestEval = evaluateShiftCheckInWindow_(yestShift, clock.totalMinutes, true);
      if (yestEval.isOpen) {
        var yestTol = parseInt(yestShift.toleransiMenit, 10) || 15;
        return {
          namaShift: yestShift.namaShift,
          jamMasuk: yestShift.jamMasuk,
          jamKeluar: yestShift.jamKeluar,
          toleransiMenit: yestTol,
          sumberJadwal: yestSource,
          openTimeStr: yestEval.openTimeStr,
          isOpen: true,
          isTooEarly: false,
          isExpired: false,
          isReplacedOff: false,
          isOffDay: false,
          canCheckIn: true,
          blockReason: '',
          hasApprovedBackupShift: schedToday.hasApprovedBackupShift,
          diffMinutes: yestEval.diffFromStartMinutes,
          isLate: (yestEval.diffFromStartMinutes > yestTol),
          serverTimeMs: clock.serverTimeMs
        };
      }
    }
  }

  // Evaluasi jadwal hari ini sesuai urutan prioritas
  if (schedToday.isReplacedOff && !isCheckingBackupSession) {
    return {
      namaShift: 'Digantikan (' + (schedToday.replacedByName || 'Rekan') + ')',
      jamMasuk: '-',
      jamKeluar: '-',
      toleransiMenit: 15,
      sumberJadwal: 'Ganti Shift',
      openTimeStr: '',
      isOpen: false,
      isTooEarly: false,
      isExpired: false,
      isReplacedOff: true,
      isOffDay: false,
      canCheckIn: false,
      blockReason: 'Jadwal shift Anda hari ini telah digantikan oleh ' + (schedToday.replacedByName || 'Rekan') + ' (Approved).',
      hasApprovedBackupShift: false,
      diffMinutes: 0,
      isLate: false,
      serverTimeMs: clock.serverTimeMs
    };
  }

  var chosenShift = null;
  var sumberJadwal = 'Default';

  if (isCheckingBackupSession && schedToday.isBackupCover && schedToday.backupShift) {
    chosenShift = schedToday.backupShift;
    sumberJadwal = 'Ganti Shift';
  } else if (schedToday.swappedShift) {
    chosenShift = schedToday.swappedShift;
    sumberJadwal = 'Tukar Shift';
  } else if (schedToday.isBackupCover && schedToday.backupShift) {
    if (schedToday.rosterShift && !schedToday.rosterIsOff) {
      var rEval = evaluateShiftCheckInWindow_(schedToday.rosterShift, clock.totalMinutes, false);
      var bEval = evaluateShiftCheckInWindow_(schedToday.backupShift, clock.totalMinutes, false);
      if (rEval.isOpen) {
        chosenShift = schedToday.rosterShift;
        sumberJadwal = 'Roster';
      } else if (bEval.isOpen) {
        chosenShift = schedToday.backupShift;
        sumberJadwal = 'Ganti Shift';
      } else if (!bEval.isExpired && (rEval.isExpired || bEval.startMin < rEval.startMin)) {
        chosenShift = schedToday.backupShift;
        sumberJadwal = 'Ganti Shift';
      } else {
        chosenShift = schedToday.rosterShift;
        sumberJadwal = 'Roster';
      }
    } else {
      chosenShift = schedToday.backupShift;
      sumberJadwal = 'Ganti Shift';
    }
  } else if (schedToday.rosterShift) {
    chosenShift = schedToday.rosterShift;
    sumberJadwal = 'Roster';
  } else if (schedToday.rosterIsOff) {
    return {
      namaShift: 'OFF / Libur',
      jamMasuk: '-',
      jamKeluar: '-',
      toleransiMenit: 15,
      sumberJadwal: 'Roster',
      openTimeStr: '',
      isOpen: false,
      isTooEarly: false,
      isExpired: false,
      isReplacedOff: false,
      isOffDay: true,
      canCheckIn: false,
      blockReason: 'Anda dijadwalkan Libur (OFF) hari ini pada Roster Shift.',
      hasApprovedBackupShift: false,
      diffMinutes: 0,
      isLate: false,
      serverTimeMs: clock.serverTimeMs
    };
  } else {
    chosenShift = getDefaultMasterShiftForRole_(role, effRole, catalog.list, catalog.fallback);
    sumberJadwal = 'Default';
  }

  var evalWin = evaluateShiftCheckInWindow_(chosenShift, clock.totalMinutes, false);
  var tol = parseInt(chosenShift.toleransiMenit, 10);
  if (isNaN(tol) || tol < 0) tol = 15;

  var blockReason = '';
  if (!evalWin.isOpen) {
    if (evalWin.isTooEarly) {
      blockReason = 'Belum waktunya Absen Masuk! Jadwal ' + chosenShift.namaShift +
                    ' Anda mulai pukul ' + chosenShift.jamMasuk +
                    ' WIB. Absen Masuk baru dibuka pukul ' + evalWin.openTimeStr + ' WIB.';
    } else if (evalWin.isExpired) {
      blockReason = 'Waktu Absen Masuk telah berakhir! Jadwal ' + chosenShift.namaShift +
                    ' (' + chosenShift.jamMasuk + ' - ' + chosenShift.jamKeluar + ' WIB) sudah selesai.';
    }
  }

  var isLate = (evalWin.diffFromStartMinutes > tol);

  return {
    namaShift: chosenShift.namaShift,
    jamMasuk: chosenShift.jamMasuk,
    jamKeluar: chosenShift.jamKeluar,
    toleransiMenit: tol,
    sumberJadwal: sumberJadwal,
    openTimeStr: evalWin.openTimeStr,
    isOpen: evalWin.isOpen,
    isTooEarly: evalWin.isTooEarly,
    isExpired: evalWin.isExpired,
    isReplacedOff: false,
    isOffDay: false,
    canCheckIn: evalWin.isOpen,
    blockReason: blockReason,
    hasApprovedBackupShift: schedToday.hasApprovedBackupShift,
    diffMinutes: evalWin.diffFromStartMinutes,
    isLate: isLate,
    serverTimeMs: clock.serverTimeMs
  };
}

/**
 * Pencocokan shift untuk pencatatan absensi & koreksi absensi
 */
function findMatchingShift(role, checkInDate, userId) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var res = resolveEmployeeScheduleAndWindow_(ss, userId || '', role || 'Staff', checkInDate || new Date(), false);
  var sourceTag = (res.sumberJadwal && res.sumberJadwal !== 'Default') ? (' [' + res.sumberJadwal + ']') : '';
  return {
    namaShift: (res.namaShift || 'Reguler') + sourceTag,
    rawNamaShift: res.namaShift || 'Reguler',
    jamMasuk: res.jamMasuk || '08:00',
    jamKeluar: res.jamKeluar || '17:00',
    toleransiMenit: res.toleransiMenit || 15,
    sumberJadwal: res.sumberJadwal || 'Default',
    diffMinutes: Math.max(0, res.diffMinutes || 0),
    isLate: !!res.isLate
  };
}

/**
 * Endpoint untuk UI modal_presensi.html memeriksa status buka/tutup tombol Absen Masuk
 */
function getActiveShiftStatus(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var userId = (payload && payload.userId) ? payload.userId.toString().trim() : '';
    var role = (payload && payload.role) ? payload.role.toString().trim() : 'Staff';

    if (isSystemMasterRoleServer_(role)) {
      var nowClock = getJakartaClockInfo_(new Date());
      return {
        success: true,
        shift: {
          namaShift: 'Administrator Sistem',
          jamMasuk: '-',
          jamKeluar: '-',
          sumberJadwal: 'Default',
          openTimeStr: '',
          isOpen: true,
          isTooEarly: false,
          isExpired: false,
          isReplacedOff: false,
          isOffDay: false,
          canCheckIn: true,
          blockReason: '',
          hasApprovedBackupShift: false,
          serverTimeMs: nowClock.serverTimeMs
        }
      };
    }

    var sheetAbs = ss.getSheetByName('ABSENSI');
    var todayIndo = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'dd/MM/yyyy');
    var completedTodayCount = 0;
    var hasOpenSession = false;

    if (sheetAbs && sheetAbs.getLastRow() > 1 && userId) {
      var aRows = sheetAbs.getDataRange().getDisplayValues();
      var nowMs = new Date().getTime();
      for (var i = aRows.length - 1; i >= 1; i--) {
        if ((aRows[i][1] || '').trim() !== userId) continue;
        var wIn = (aRows[i][4] || '').trim();
        var wOut = (aRows[i][5] || '').trim();
        if (wIn && !wOut) {
          var inDt = parseIndoDateTimeServer(wIn);
          if (inDt && (nowMs - inDt.getTime()) <= MAX_OPEN_SHIFT_SESSION_MS_) {
            hasOpenSession = true;
            break;
          }
        }
        if (timestampMatchesIndoDate_(wIn, todayIndo) && wOut) {
          completedTodayCount++;
        }
      }
    }

    var checkBackupMode = (!hasOpenSession && completedTodayCount === 1);
    var shiftInfo = resolveEmployeeScheduleAndWindow_(ss, userId, role, new Date(), checkBackupMode);
    return { success: true, shift: shiftInfo };
  } catch (err) {
    return { success: false, message: 'Gagal memeriksa jadwal shift aktif: ' + err.message };
  }
}

/* ============================================================================
   3. DASHBOARD STATISTIK KARYAWAN & RINGKASAN EKSEKUTIF ADMIN
   ============================================================================ */

/**
 * Statistik Dashboard Harian & Bulanan Karyawan + Status Shift Aktif
 */
function getDashboardStats(userId) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetUsers = ss.getSheetByName('USERS');
    var sheetAbsensi = ss.getSheetByName('ABSENSI');

    var uid = (userId || '').toString().trim();
    var now = new Date();
    var todayIndo = Utilities.formatDate(now, 'Asia/Jakarta', 'dd/MM/yyyy');
    var curMonthYear = Utilities.formatDate(now, 'Asia/Jakarta', 'MM/yyyy');

    var userRole = 'Staff';
    var sisaCuti = 12;

    if (sheetUsers && sheetUsers.getLastRow() > 1 && uid) {
      var uRows = sheetUsers.getDataRange().getDisplayValues();
      for (var u = 1; u < uRows.length; u++) {
        if ((uRows[u][0] || '').trim() === uid) {
          userRole = (uRows[u][4] || 'Staff').trim();
          sisaCuti = Math.max(0, parseInt(uRows[u][6], 10) || 0);
          break;
        }
      }
    }

    var masukShort = '--:--';
    var keluarShort = '--:--';
    var waktuMasukFull = '';
    var waktuKeluarFull = '';
    var todaySessionCount = 0;
    var isBackupSession = false;
    var totalKehadiran = 0;
    var kaliTerlambat = 0;
    var attendedDatesSet = {};
    var openSessionFound = null;
    var todaySessions = [];

    if (sheetAbsensi && sheetAbsensi.getLastRow() > 1 && uid) {
      var aRows = sheetAbsensi.getDataRange().getDisplayValues();
      var nowMs = now.getTime();

      for (var a = aRows.length - 1; a >= 1; a--) {
        if ((aRows[a][1] || '').trim() !== uid) continue;
        var wIn = (aRows[a][4] || '').trim();
        var wOut = (aRows[a][5] || '').trim();
        var stHadir = (aRows[a][12] || '').trim();

        // Hitung statistik bulan berjalan
        var refTime = wIn || wOut;
        if (refTime) {
          var refDateIndo = convertIsoDateToIndo(refTime.split(/\s+/)[0]);
          var rp = refDateIndo.split('/');
          if (rp.length === 3 && (rp[1] + '/' + rp[2]) === curMonthYear) {
            if (!attendedDatesSet[refDateIndo]) {
              attendedDatesSet[refDateIndo] = true;
              totalKehadiran++;
            }
            if (stHadir.indexOf('Terlambat') !== -1) {
              kaliTerlambat++;
            }
          }
        }

        // Cek sesi yang masih terbuka (mendukung Shift Malam lintas-hari)
        if (!openSessionFound && wIn && !wOut) {
          var parsedIn = parseIndoDateTimeServer(wIn);
          if (parsedIn && (nowMs - parsedIn.getTime()) <= MAX_OPEN_SHIFT_SESSION_MS_) {
            openSessionFound = {
              waktuMasuk: wIn,
              waktuKeluar: '',
              isBackup: (stHadir.indexOf('[Backup Shift]') !== -1)
            };
          }
        }

        // Kumpulkan sesi hari ini
        if (timestampMatchesIndoDate_(wIn, todayIndo)) {
          todaySessions.push({
            waktuMasuk: wIn,
            waktuKeluar: wOut,
            isBackup: (stHadir.indexOf('[Backup Shift]') !== -1)
          });
        }
      }
    }

    todaySessionCount = todaySessions.length;

    var formatShortTime = function(fullTs) {
      if (!fullTs) return '--:--';
      var sp = fullTs.toString().trim().split(/\s+/);
      var tp = (sp.length > 1 ? sp[1] : sp[0]).split(':');
      if (tp.length >= 2) {
        return ('0' + parseInt(tp[0], 10)).slice(-2) + ':' + ('0' + parseInt(tp[1], 10)).slice(-2);
      }
      return '--:--';
    };

    if (openSessionFound) {
      waktuMasukFull = openSessionFound.waktuMasuk;
      waktuKeluarFull = '';
      masukShort = formatShortTime(waktuMasukFull);
      keluarShort = '--:--';
      isBackupSession = openSessionFound.isBackup;
    } else if (todaySessions.length > 0) {
      var latestToday = todaySessions[0];
      waktuMasukFull = latestToday.waktuMasuk;
      waktuKeluarFull = latestToday.waktuKeluar;
      masukShort = formatShortTime(waktuMasukFull);
      keluarShort = formatShortTime(waktuKeluarFull);
      isBackupSession = latestToday.isBackup;
    }

    var activeShift = null;
    if (!isSystemMasterRoleServer_(userRole)) {
      var isReadyBackup = (!openSessionFound && todaySessionCount === 1 && !!waktuKeluarFull);
      activeShift = resolveEmployeeScheduleAndWindow_(ss, uid, userRole, now, isReadyBackup);
    }

    return {
      success: true,
      stats: {
        masuk: masukShort,
        keluar: keluarShort,
        terlambat: kaliTerlambat + 'x',
        totalKehadiran: totalKehadiran + ' Hari',
        sisaCuti: sisaCuti,
        waktuMasukFull: waktuMasukFull,
        waktuKeluarFull: waktuKeluarFull,
        todaySessionCount: todaySessionCount,
        isBackupSession: isBackupSession,
        activeShift: activeShift
      }
    };
  } catch (err) {
    return { success: false, message: 'Gagal memuat statistik dashboard: ' + err.message };
  }
}

/**
 * Ringkasan Eksekutif Harian khusus Beranda Super Admin / Admin
 */
function getAdminExecutiveSummary() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var todayIndo = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'dd/MM/yyyy');

    var totalKaryawanAktif = 0;
    var sheetUsers = ss.getSheetByName('USERS');
    if (sheetUsers && sheetUsers.getLastRow() > 1) {
      var uRows = sheetUsers.getDataRange().getDisplayValues();
      for (var u = 1; u < uRows.length; u++) {
        var uid = (uRows[u][0] || '').trim();
        var uRole = (uRows[u][4] || '').trim();
        var uStatus = (uRows[u][7] || '').trim();
        if (uid && uStatus === 'Aktif' && uRole !== 'Rekanan' && !isSystemMasterRoleServer_(uRole)) {
          totalKaryawanAktif++;
        }
      }
    }

    var hadirHariIni = 0;
    var hadirSet = {};
    var sheetAbsensi = ss.getSheetByName('ABSENSI');
    if (sheetAbsensi && sheetAbsensi.getLastRow() > 1) {
      var aRows = sheetAbsensi.getDataRange().getDisplayValues();
      for (var a = 1; a < aRows.length; a++) {
        var aUid = (aRows[a][1] || '').trim();
        if (aUid && timestampMatchesIndoDate_(aRows[a][4], todayIndo) && !hadirSet[aUid]) {
          hadirSet[aUid] = true;
          hadirHariIni++;
        }
      }
    }

    var pendingApproval = 0;
    var countPendingInSheet = function(sheetName, colIdx, matchStatuses) {
      var sh = ss.getSheetByName(sheetName);
      if (!sh || sh.getLastRow() <= 1) return;
      var rows = sh.getDataRange().getDisplayValues();
      for (var i = 1; i < rows.length; i++) {
        var st = (rows[i][colIdx] || '').toString().trim();
        if (matchStatuses.indexOf(st) !== -1) pendingApproval++;
      }
    };

    countPendingInSheet('PERIZINAN', 7, ['Pending']);
    countPendingInSheet('SPJ', 8, ['Pending', 'Verified Line 1']);
    countPendingInSheet('KLAIM_SPJ', 8, ['Pending', 'Verified Line 1']);
    countPendingInSheet('LEMBUR', 8, ['Pending', 'Verified Line 1']);
    countPendingInSheet('KOREKSI_ABSENSI', 10, ['Pending']);
    countPendingInSheet('TUKAR_SHIFT', 12, ['Pending HRD']);

    var suratJalanAktif = 0;
    var sheetSJ = ss.getSheetByName('SURAT_JALAN');
    if (sheetSJ && sheetSJ.getLastRow() > 1) {
      var sjRows = sheetSJ.getDataRange().getDisplayValues();
      for (var s = 1; s < sjRows.length; s++) {
        if (!sjRows[s][0]) continue;
        var sjStatus = (sjRows[s][9] || '').toString().trim();
        if (sjStatus.indexOf('Selesai') === -1) {
          suratJalanAktif++;
        }
      }
    }

    return {
      success: true,
      summary: {
        totalKaryawanAktif: totalKaryawanAktif,
        hadirHariIni: hadirHariIni,
        pendingApproval: pendingApproval,
        suratJalanAktif: suratJalanAktif
      }
    };
  } catch (err) {
    return { success: false, message: 'Gagal memuat ringkasan eksekutif: ' + err.message };
  }
}

/* ============================================================================
   4. PENCATATAN ABSENSI (GPS STRICT SITE-LOCK, TANPA FOTO DUMMY, H-1 JAM & KM)
   ============================================================================ */

/**
 * Submit Absen Masuk (IN) & Absen Pulang (OUT)
 */
function submitPresensi(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetAbsensi = ss.getSheetByName('ABSENSI');
    var sheetUsers = ss.getSheetByName('USERS');
    var sheetLokasi = ss.getSheetByName('LOKASI_ABSENSI');

    if (!sheetAbsensi) {
      return { success: false, message: 'Tabel ABSENSI belum diinisialisasi. Jalankan setupDatabase() terlebih dahulu.' };
    }

    var userId = (payload && payload.userId) ? payload.userId.toString().trim() : '';
    var nama = (payload && payload.nama) ? payload.nama.toString().trim() : '';
    var role = (payload && payload.role) ? payload.role.toString().trim() : 'Staff';
    var type = (payload && payload.type) ? payload.type.toString().trim().toUpperCase() : 'IN';
    var penempatanPayload = (payload && payload.penempatanKlien) ? payload.penempatanKlien.toString().trim() : 'Internal PT. Petir';

    if (!userId) {
      return { success: false, message: 'Sesi akun tidak valid. Silakan login ulang.' };
    }

    // Validasi GPS wajib aktif & Anti-Fake GPS
    var cleanLat = normalizeCoordinate(payload.latitude, false);
    var cleanLong = normalizeCoordinate(payload.longitude, true);
    var accuracyVal = (payload.accuracy !== null && payload.accuracy !== undefined) ? parseFloat(payload.accuracy) : null;

    if (!cleanLat || !cleanLong || (cleanLat === 0 && cleanLong === 0)) {
      return { success: false, message: 'GPS tidak terbaca (0,0). Nyalakan Lokasi (GPS) HP Anda terlebih dahulu.' };
    }
    if (payload.isFakeSuspected) {
      return { success: false, message: 'Absensi ditolak: Terdeteksi indikasi Fake GPS / lokasi palsu.' };
    }
    if (accuracyVal !== null && !isNaN(accuracyVal) && (accuracyVal <= 0 || accuracyVal > 3000)) {
      return { success: false, message: 'Absensi ditolak: Akurasi sinyal GPS tidak wajar (±' + Math.round(accuracyVal) + 'm).' };
    }

    // Baca data terbaru user (Penempatan_Klien & Wajib_Foto_Absen)
    var wajibFotoAbsen = 'Ya';
    var penempatanKlien = penempatanPayload || 'Internal PT. Petir';
    if (sheetUsers && sheetUsers.getLastRow() > 1) {
      var uRows = sheetUsers.getDataRange().getDisplayValues();
      for (var u = 1; u < uRows.length; u++) {
        if ((uRows[u][0] || '').trim() === userId) {
          nama = uRows[u][3] || nama;
          role = uRows[u][4] || role;
          if (uRows[u][15] && uRows[u][15].trim() !== '' && uRows[u][15].trim() !== '-') {
            penempatanKlien = uRows[u][15].trim();
          }
          var rawFotoFlag = (uRows[u][16] || '').toString().trim();
          wajibFotoAbsen = (rawFotoFlag === 'Tidak') ? 'Tidak' : 'Ya';
          break;
        }
      }
    }

    var isMaster = isSystemMasterRoleServer_(role);
    var needPhoto = (wajibFotoAbsen !== 'Tidak');

    if (needPhoto && !isMaster && (!payload.photoBase64 || payload.photoBase64.indexOf('base64,') === -1)) {
      return { success: false, message: 'Foto selfie absensi wajib diambil terlebih dahulu!' };
    }

    // Hitung geofencing Strict Site-Lock & format jarak (>= 1000m menjadi Km)
    var statusRadius = 'Lokasi Tidak Terdaftar';
    if (sheetLokasi && sheetLokasi.getLastRow() > 1) {
      var lRows = sheetLokasi.getDataRange().getDisplayValues();
      var hasClientPlacement = (
        penempatanKlien &&
        penempatanKlien !== '-' &&
        penempatanKlien.toLowerCase() !== 'internal pt. petir'
      );

      var lockedSite = null;
      if (hasClientPlacement) {
        for (var ls = 1; ls < lRows.length; ls++) {
          var lNama = (lRows[ls][1] || '').toString().trim();
          if (lNama.toLowerCase() === penempatanKlien.toLowerCase()) {
            lockedSite = {
              namaLokasi: lNama,
              lat: normalizeCoordinate(lRows[ls][2], false),
              lon: normalizeCoordinate(lRows[ls][3], true),
              radius: parseFloat(lRows[ls][4]) || 150
            };
            break;
          }
        }
      }

      if (lockedSite) {
        var lockedDist = calcHaversineDistanceMeters_(cleanLat, cleanLong, lockedSite.lat, lockedSite.lon);
        var lockedDistText = formatDistanceMetersOrKmServer_(lockedDist);
        statusRadius = (lockedDist <= lockedSite.radius)
          ? ('Dalam Radius (' + lockedSite.namaLokasi + ' - ' + lockedDistText + ')')
          : ('Luar Area (' + lockedSite.namaLokasi + ' - ' + lockedDistText + ')');
      } else {
        var minDist = 999999999;
        var nearestLoc = null;
        for (var lIdx = 1; lIdx < lRows.length; lIdx++) {
          if (!lRows[lIdx][0]) continue;
          var locLat = normalizeCoordinate(lRows[lIdx][2], false);
          var locLon = normalizeCoordinate(lRows[lIdx][3], true);
          var locRad = parseFloat(lRows[lIdx][4]) || 150;
          if (locLat === 0 && locLon === 0) continue;
          var dist = calcHaversineDistanceMeters_(cleanLat, cleanLong, locLat, locLon);
          if (dist < minDist) {
            minDist = dist;
            nearestLoc = {
              namaLokasi: (lRows[lIdx][1] || 'Kantor').toString().trim(),
              radius: locRad
            };
          }
        }
        if (nearestLoc) {
          var nearDistText = formatDistanceMetersOrKmServer_(minDist);
          statusRadius = (minDist <= nearestLoc.radius)
            ? ('Dalam Radius (' + nearestLoc.namaLokasi + ' - ' + nearDistText + ')')
            : ('Luar Area (' + nearestLoc.namaLokasi + ' - ' + nearDistText + ')');
        }
      }
    }

    var now = new Date();
    var nowClock = getJakartaClockInfo_(now);
    var fullTimestamp = nowClock.dateIndo + ' ' + nowClock.timeStr;
    var dateCompact = Utilities.formatDate(now, 'Asia/Jakarta', 'yyyyMMdd');
    var mapsUrl = 'https://www.google.com/maps?q=' + cleanLat + ',' + cleanLong;
    var lokasiWilayah = getWilayahFromGoogleMaps(cleanLat, cleanLong);

    var absRows = (sheetAbsensi.getLastRow() > 1) ? sheetAbsensi.getDataRange().getDisplayValues() : [];

    // Anti-Fake GPS tambahan: deteksi perpindahan lokasi mustahil (> 80 Km dalam < 30 menit)
    if (!isMaster && absRows.length > 1) {
      for (var prev = absRows.length - 1; prev >= 1; prev--) {
        if ((absRows[prev][1] || '').trim() !== userId) continue;
        var prevTimeStr = (absRows[prev][5] || absRows[prev][4] || '').trim();
        var prevMaps = (absRows[prev][9] && absRows[prev][9].indexOf('http') === 0) ? absRows[prev][9] : absRows[prev][8];
        var prevDt = parseIndoDateTimeServer(prevTimeStr);
        if (prevDt && prevMaps && prevMaps.indexOf('q=') !== -1) {
          var elapsedMin = (now.getTime() - prevDt.getTime()) / (60 * 1000);
          if (elapsedMin >= 0 && elapsedMin < 30) {
            var qMatch = prevMaps.match(/q=([-0-9.]+),([-0-9.]+)/);
            if (qMatch) {
              var prevDistM = calcHaversineDistanceMeters_(parseFloat(qMatch[1]), parseFloat(qMatch[2]), cleanLat, cleanLong);
              if (prevDistM > 80000) {
                return {
                  success: false,
                  message: 'Absensi ditolak: Terdeteksi perpindahan lokasi tidak wajar (' + formatDistanceMetersOrKmServer_(prevDistM) + ' dalam ' + Math.round(elapsedMin) + ' menit).'
                };
              }
            }
          }
        }
        break;
      }
    }

    if (type === 'IN') {
      var openSessionRow = -1;
      var completedTodayCount = 0;

      for (var sIdx = absRows.length - 1; sIdx >= 1; sIdx--) {
        if ((absRows[sIdx][1] || '').trim() !== userId) continue;
        var rowIn = (absRows[sIdx][4] || '').trim();
        var rowOut = (absRows[sIdx][5] || '').trim();

        if (!isMaster && rowIn && !rowOut) {
          var parsedRowIn = parseIndoDateTimeServer(rowIn);
          if (parsedRowIn) {
            var elapsedOpenMs = now.getTime() - parsedRowIn.getTime();
            if (elapsedOpenMs >= 0 && elapsedOpenMs <= MAX_OPEN_SHIFT_SESSION_MS_) {
              openSessionRow = sIdx + 1;
              break;
            }
          }
        }

        if (timestampMatchesIndoDate_(rowIn, nowClock.dateIndo) && rowOut) {
          completedTodayCount++;
        }
      }

      if (!isMaster && openSessionRow !== -1) {
        return { success: false, message: 'Anda masih memiliki sesi Absen Masuk yang belum di-Absen Pulang.' };
      }

      if (!isMaster && completedTodayCount >= 2) {
        return { success: false, message: 'Batas maksimal absensi hari ini (2 shift / termasuk Backup Shift) sudah tercapai.' };
      }

      var isBackupSession = (!isMaster && completedTodayCount === 1);

      // Validasi Jendela Absen Masuk 1 Jam Lebih Awal (kecuali Super Admin / Admin)
      var shiftLabel = 'Administrator Sistem';
      var isLateIn = false;
      var diffMinIn = 0;

      if (!isMaster) {
        var shiftWin = resolveEmployeeScheduleAndWindow_(ss, userId, role, now, isBackupSession);
        var mustEnforceWindow = (!isBackupSession || shiftWin.hasApprovedBackupShift);

        if (mustEnforceWindow && !shiftWin.canCheckIn) {
          return {
            success: false,
            message: shiftWin.blockReason || 'Belum waktunya Absen Masuk sesuai jadwal shift Anda.'
          };
        }

        var sourceSuffix = (shiftWin.sumberJadwal && shiftWin.sumberJadwal !== 'Default') ? (' [' + shiftWin.sumberJadwal + ']') : '';
        shiftLabel = (shiftWin.namaShift || 'Reguler') + sourceSuffix;
        isLateIn = !!shiftWin.isLate;
        diffMinIn = Math.max(0, shiftWin.diffMinutes || 0);
      }

      var statusHadir = isLateIn
        ? ('Terlambat (' + formatLateDuration(diffMinIn) + ' - ' + shiftLabel + ')')
        : ('Hadir Tepat Waktu (' + shiftLabel + ')');
      if (isBackupSession) {
        statusHadir += ' [Backup Shift]';
      }

      // Efisiensi Database: jika Wajib_Foto_Absen === 'Tidak', lewati unggah foto ke Google Drive dan simpan '-'
      var fotoMasukUrl = '-';
      if (needPhoto && payload.photoBase64 && payload.photoBase64.indexOf('base64,') !== -1) {
        fotoMasukUrl = uploadBase64ImageFast(
          'Petir_Absensi_Photos',
          'ABS_IN_' + userId + '_' + dateCompact + '_' + nowClock.timeStr.replace(/:/g, '') + '.jpg',
          payload.photoBase64
        );
      }

      var newAbsId = getNextSequentialId(sheetAbsensi, 'ABS-' + dateCompact + '-', 0);
      sheetAbsensi.appendRow([
        newAbsId,
        userId,
        nama,
        role,
        fullTimestamp,
        '',
        fotoMasukUrl,
        '-',
        mapsUrl,
        '-',
        lokasiWilayah,
        statusRadius,
        statusHadir
      ]);
      SpreadsheetApp.flush();

      return {
        success: true,
        message: 'Absen Masuk berhasil (' + nowClock.timeShort + ' WIB) — ' + statusHadir + (needPhoto ? '' : ' [Tanpa Foto]')
      };
    }

    // PROSES ABSEN PULANG (OUT)
    var targetOutRow = -1;
    var checkInTimeForOut = '';

    for (var oIdx = absRows.length - 1; oIdx >= 1; oIdx--) {
      if ((absRows[oIdx][1] || '').trim() !== userId) continue;
      var oIn = (absRows[oIdx][4] || '').trim();
      var oOut = (absRows[oIdx][5] || '').trim();
      if (oIn && !oOut) {
        var parsedOIn = parseIndoDateTimeServer(oIn);
        if (parsedOIn && (isMaster || (now.getTime() - parsedOIn.getTime()) <= MAX_OPEN_SHIFT_SESSION_MS_)) {
          targetOutRow = oIdx + 1;
          checkInTimeForOut = oIn;
          break;
        }
      }
    }

    if (targetOutRow === -1) {
      return { success: false, message: 'Tidak ditemukan sesi Absen Masuk aktif untuk melakukan Absen Pulang.' };
    }

    if (!isMaster && checkInTimeForOut) {
      var checkInDt = parseIndoDateTimeServer(checkInTimeForOut);
      if (checkInDt && (now.getTime() - checkInDt.getTime()) < MIN_WORK_HOURS_MS_) {
        var minOutDt = new Date(checkInDt.getTime() + MIN_WORK_HOURS_MS_);
        var minOutLabel = Utilities.formatDate(minOutDt, 'Asia/Jakarta', 'HH:mm');
        return {
          success: false,
          message: 'Terikat aturan kerja 9 jam! Anda baru dapat Absen Pulang mulai pukul ' + minOutLabel + ' WIB.'
        };
      }
    }

    var fotoKeluarUrl = '-';
    if (needPhoto && payload.photoBase64 && payload.photoBase64.indexOf('base64,') !== -1) {
      fotoKeluarUrl = uploadBase64ImageFast(
        'Petir_Absensi_Photos',
        'ABS_OUT_' + userId + '_' + dateCompact + '_' + nowClock.timeStr.replace(/:/g, '') + '.jpg',
        payload.photoBase64
      );
    }

    sheetAbsensi.getRange(targetOutRow, 6).setValue(fullTimestamp);
    sheetAbsensi.getRange(targetOutRow, 8).setValue(fotoKeluarUrl);
    sheetAbsensi.getRange(targetOutRow, 10).setValue(mapsUrl);
    SpreadsheetApp.flush();

    return {
      success: true,
      message: 'Absen Pulang berhasil dicatat pukul ' + nowClock.timeShort + ' WIB!' + (needPhoto ? '' : ' [Tanpa Foto]')
    };
  } catch (err) {
    return { success: false, message: 'Gagal memproses presensi: ' + err.message };
  }
}

/* ============================================================================
   5. REKAP HARIAN 5 LAPISAN VALIDASI + INFO JADWAL SHIFT & BELUM WAKTUNYA
   ============================================================================ */

/**
 * Helper Metadata Jadwal Shift Harian Karyawan untuk Monitoring Absensi
 */
function resolveEmployeeDailyScheduleMeta_(emp, sched, allShiftsList, fallbackDefaultShift, isTargetToday, nowMinutes) {
  var effectiveRoleTarget = getEffectiveRoleTarget_(emp.role);

  var formatHours = function(shiftObj) {
    if (!shiftObj || !shiftObj.jamMasuk || shiftObj.jamMasuk === '-') return '-';
    return shiftObj.jamMasuk + ' - ' + shiftObj.jamKeluar + ' WIB';
  };

  if (sched.isReplacedOff) {
    return {
      jadwalShift: 'Digantikan (' + (sched.replacedByName || 'Rekan') + ')',
      jamKerja: '-',
      sumberJadwal: 'Ganti Shift',
      shiftObj: null,
      isOffSchedule: true
    };
  }

  if (sched.swappedShift) {
    return {
      jadwalShift: sched.swappedShift.namaShift,
      jamKerja: formatHours(sched.swappedShift),
      sumberJadwal: 'Tukar Shift',
      shiftObj: sched.swappedShift,
      isOffSchedule: false
    };
  }

  if (sched.isBackupCover && sched.backupShift) {
    if (sched.rosterShift && !sched.rosterIsOff) {
      var chosen = sched.rosterShift;
      if (isTargetToday) {
        var rEval = evaluateShiftCheckInWindow_(sched.rosterShift, nowMinutes, false);
        var bEval = evaluateShiftCheckInWindow_(sched.backupShift, nowMinutes, false);
        if (!rEval.isOpen && bEval.isOpen) {
          chosen = sched.backupShift;
        } else if (!rEval.isOpen && !bEval.isOpen && bEval.startMin < rEval.startMin && !bEval.isExpired) {
          chosen = sched.backupShift;
        }
      }
      var otherShift = (chosen === sched.rosterShift) ? sched.backupShift : sched.rosterShift;
      return {
        jadwalShift: chosen.namaShift + ' (+Backup ' + otherShift.namaShift + ')',
        jamKerja: formatHours(chosen),
        sumberJadwal: 'Ganti Shift',
        shiftObj: chosen,
        isOffSchedule: false
      };
    }
    return {
      jadwalShift: sched.backupShift.namaShift,
      jamKerja: formatHours(sched.backupShift),
      sumberJadwal: 'Ganti Shift',
      shiftObj: sched.backupShift,
      isOffSchedule: false
    };
  }

  if (sched.rosterShift) {
    return {
      jadwalShift: sched.rosterShift.namaShift,
      jamKerja: formatHours(sched.rosterShift),
      sumberJadwal: 'Roster',
      shiftObj: sched.rosterShift,
      isOffSchedule: false
    };
  }

  if (sched.rosterIsOff) {
    return {
      jadwalShift: 'OFF / Libur',
      jamKerja: '-',
      sumberJadwal: 'Roster',
      shiftObj: null,
      isOffSchedule: true
    };
  }

  var defShift = getDefaultMasterShiftForRole_(emp.role, effectiveRoleTarget, allShiftsList, fallbackDefaultShift);
  return {
    jadwalShift: defShift.namaShift,
    jamKerja: formatHours(defShift),
    sumberJadwal: 'Default',
    shiftObj: defShift,
    isOffSchedule: false
  };
}

/**
 * Rekap Status Kehadiran Harian dengan 5 Lapisan Validasi Pengecualian + Jadwal Shift:
 * 1. Aktual ABSENSI (Hadir Tepat Waktu / Terlambat)
 * 2. TUKAR_SHIFT Approved (Digantikan Shift / Tukar Shift / Pengganti)
 * 3. PERIZINAN Approved & Pending (Cuti / Sakit / Izin)
 * 4. ROSTER_SHIFT (Jadwal Libur / OFF)
 * 5. Belum Waktunya Shift vs Belum Absen (berdasarkan jendela H-1 jam jadwal aktif)
 */
function getDailyAttendanceRecapWithExceptions(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetUsers = ss.getSheetByName('USERS');
    var sheetAbsensi = ss.getSheetByName('ABSENSI');
    var sheetIzin = ss.getSheetByName('PERIZINAN');
    var sheetTukar = ss.getSheetByName('TUKAR_SHIFT');
    var sheetRoster = ss.getSheetByName('ROSTER_SHIFT');

    if (!sheetUsers) {
      return { success: false, message: 'Database USERS tidak ditemukan.', data: [] };
    }

    var targetDateRaw = (payload && payload.targetDate) ? payload.targetDate.toString().trim() : '';
    var targetDateIndo = targetDateRaw
      ? convertIsoDateToIndo(targetDateRaw)
      : Utilities.formatDate(new Date(), 'Asia/Jakarta', 'dd/MM/yyyy');
    var targetDateMs = parseIndoDateOnlyToMidnightMs_(targetDateIndo);

    var nowClock = getJakartaClockInfo_(new Date());
    var todayMidnightMs = parseIndoDateOnlyToMidnightMs_(nowClock.dateIndo);
    var isTargetToday = (targetDateIndo === nowClock.dateIndo);
    var isTargetFuture = (targetDateMs !== null && todayMidnightMs !== null && targetDateMs > todayMidnightMs);

    var catalog = loadAllShiftsCatalog_(ss);
    var allShiftsList = catalog.list;
    var allShiftsById = catalog.byId;
    var allShiftsByName = catalog.byName;
    var fallbackDefaultShift = catalog.fallback;

    // 1. Ambil seluruh karyawan aktif PT. Petir (kecuali Super Admin/Admin & Rekanan)
    var uRows = sheetUsers.getDataRange().getDisplayValues();
    var activeEmployees = [];
    var activeEmpMap = {};

    for (var u = 1; u < uRows.length; u++) {
      var uid = (uRows[u][0] || '').trim();
      var uNama = (uRows[u][3] || '').trim();
      var uRole = (uRows[u][4] || '').trim();
      var uJabatan = (uRows[u][5] || '').trim();
      var uStatus = (uRows[u][7] || '').trim();
      var uPlace = (uRows[u][15] && uRows[u][15] !== '-') ? uRows[u][15].trim() : 'Internal PT. Petir';

      if (!uid || uStatus !== 'Aktif' || uRole === 'Rekanan' || isSystemMasterRoleServer_(uRole)) continue;
      var empObj = {
        idUser: uid,
        nama: uNama,
        role: uRole,
        jabatan: uJabatan,
        penempatanKlien: uPlace
      };
      activeEmployees.push(empObj);
      activeEmpMap[uid] = empObj;
    }

    // Baca TUKAR_SHIFT dan ROSTER_SHIFT satu kali saja
    var tRows = (sheetTukar && sheetTukar.getLastRow() > 1) ? sheetTukar.getDataRange().getDisplayValues() : [];
    var rRows = (sheetRoster && sheetRoster.getLastRow() > 1) ? sheetRoster.getDataRange().getDisplayValues() : [];

    // 2. Lapisan 1: Log aktual ABSENSI pada targetDateIndo
    var absLogsByUser = {};
    if (sheetAbsensi && sheetAbsensi.getLastRow() > 1) {
      var aRows = sheetAbsensi.getDataRange().getDisplayValues();
      for (var a = aRows.length - 1; a >= 1; a--) {
        var aUid = (aRows[a][1] || '').trim();
        if (!activeEmpMap[aUid]) continue;
        var wIn = (aRows[a][4] || '').trim();
        var wOut = (aRows[a][5] || '').trim();
        if (timestampMatchesIndoDate_(wIn, targetDateIndo) || timestampMatchesIndoDate_(wOut, targetDateIndo)) {
          if (!absLogsByUser[aUid]) absLogsByUser[aUid] = [];
          absLogsByUser[aUid].push({
            idAbsensi: aRows[a][0],
            idUser: aUid,
            nama: aRows[a][2] || activeEmpMap[aUid].nama,
            role: aRows[a][3] || activeEmpMap[aUid].role,
            penempatanKlien: activeEmpMap[aUid].penempatanKlien,
            waktuMasuk: wIn,
            waktuKeluar: wOut,
            fotoMasuk: aRows[a][6],
            fotoKeluar: aRows[a][7],
            lokasiMasukMaps: aRows[a][8],
            lokasiKeluarMaps: aRows[a][9],
            lokasiWilayah: aRows[a][10] || '-',
            statusRadius: aRows[a][11] || '-',
            statusHadir: aRows[a][12] || 'Hadir',
            statusCategory: 'HADIR',
            isShiftNotStarted: false,
            openTimeStr: ''
          });
        }
      }
    }

    // 3. Lapisan 3: Cuti / Sakit / Izin pada rentang tanggal
    var leaveByUser = {};
    if (sheetIzin && sheetIzin.getLastRow() > 1 && targetDateMs !== null) {
      var iRows = sheetIzin.getDataRange().getDisplayValues();
      for (var iz = 1; iz < iRows.length; iz++) {
        var izUid = (iRows[iz][1] || '').trim();
        if (!activeEmpMap[izUid]) continue;
        var stIzin = (iRows[iz][7] || '').trim();
        if (stIzin !== 'Approved' && stIzin !== 'Pending') continue;

        var startMs = parseIndoDateOnlyToMidnightMs_(iRows[iz][4]);
        var endMs = parseIndoDateOnlyToMidnightMs_(iRows[iz][5]);
        if (startMs !== null && endMs !== null && targetDateMs >= startMs && targetDateMs <= endMs) {
          var tipeIzin = (iRows[iz][3] || 'Izin').trim();
          var alasanIzin = (iRows[iz][6] || '-').trim();
          if (!leaveByUser[izUid] || stIzin === 'Approved') {
            var badgeText = (stIzin === 'Approved')
              ? ((tipeIzin === 'Cuti') ? 'Sedang Cuti (Approved)' : (tipeIzin + ' (Approved)'))
              : ('Pengajuan ' + tipeIzin + ' (Pending)');
            leaveByUser[izUid] = {
              statusCategory: 'IZIN_CUTI',
              statusHadir: badgeText,
              keteranganDetail: alasanIzin
            };
          }
        }
      }
    }

    // 4. Gabungkan seluruh karyawan berdasarkan prioritas 5 lapisan + jadwal shift aktif
    var records = [];
    var sumHadir = 0;
    var sumIzinCuti = 0;
    var sumShiftOff = 0;
    var sumBelumAbsen = 0;
    var sumBelumWaktunya = 0;

    for (var e = 0; e < activeEmployees.length; e++) {
      var emp = activeEmployees[e];
      var uidKey = emp.idUser;
      var sched = readScheduledShiftForDate_(uidKey, targetDateIndo, tRows, rRows, allShiftsById, allShiftsByName, allShiftsList);
      var schedMeta = resolveEmployeeDailyScheduleMeta_(emp, sched, allShiftsList, fallbackDefaultShift, isTargetToday, nowClock.totalMinutes);

      if (absLogsByUser[uidKey] && absLogsByUser[uidKey].length > 0) {
        sumHadir++;
        for (var lIdx = 0; lIdx < absLogsByUser[uidKey].length; lIdx++) {
          var logRec = absLogsByUser[uidKey][lIdx];
          logRec.jadwalShift = schedMeta.jadwalShift;
          logRec.jamKerja = schedMeta.jamKerja;
          logRec.sumberJadwal = schedMeta.sumberJadwal;
          records.push(logRec);
        }
      } else if (sched.isReplacedOff) {
        sumShiftOff++;
        records.push({
          idAbsensi: '-',
          idUser: uidKey,
          nama: emp.nama,
          role: emp.role,
          penempatanKlien: emp.penempatanKlien,
          jadwalShift: schedMeta.jadwalShift,
          jamKerja: schedMeta.jamKerja,
          sumberJadwal: schedMeta.sumberJadwal,
          waktuMasuk: '',
          waktuKeluar: '',
          lokasiWilayah: emp.penempatanKlien,
          statusRadius: '-',
          statusHadir: 'Digantikan Shift (oleh ' + (sched.replacedByName || 'Rekan') + ')',
          statusCategory: 'SHIFT_OFF',
          isShiftNotStarted: false,
          openTimeStr: ''
        });
      } else if (leaveByUser[uidKey]) {
        sumIzinCuti++;
        records.push({
          idAbsensi: '-',
          idUser: uidKey,
          nama: emp.nama,
          role: emp.role,
          penempatanKlien: emp.penempatanKlien,
          jadwalShift: schedMeta.jadwalShift,
          jamKerja: schedMeta.jamKerja,
          sumberJadwal: schedMeta.sumberJadwal,
          waktuMasuk: '',
          waktuKeluar: '',
          lokasiWilayah: emp.penempatanKlien,
          statusRadius: '-',
          statusHadir: leaveByUser[uidKey].statusHadir,
          statusCategory: 'IZIN_CUTI',
          isShiftNotStarted: false,
          openTimeStr: ''
        });
      } else if (!sched.swappedShift && !sched.isBackupCover && sched.rosterIsOff) {
        sumShiftOff++;
        records.push({
          idAbsensi: '-',
          idUser: uidKey,
          nama: emp.nama,
          role: emp.role,
          penempatanKlien: emp.penempatanKlien,
          jadwalShift: schedMeta.jadwalShift,
          jamKerja: schedMeta.jamKerja,
          sumberJadwal: schedMeta.sumberJadwal,
          waktuMasuk: '',
          waktuKeluar: '',
          lokasiWilayah: emp.penempatanKlien,
          statusRadius: '-',
          statusHadir: 'Jadwal Libur (OFF)',
          statusCategory: 'SHIFT_OFF',
          isShiftNotStarted: false,
          openTimeStr: ''
        });
      } else {
        var isNotStartedYet = false;
        var openTimeLabel = '';
        if (schedMeta.shiftObj) {
          if (isTargetFuture) {
            isNotStartedYet = true;
            openTimeLabel = evaluateShiftCheckInWindow_(schedMeta.shiftObj, 0, false).openTimeStr || '';
          } else if (isTargetToday) {
            var todayWin = evaluateShiftCheckInWindow_(schedMeta.shiftObj, nowClock.totalMinutes, false);
            if (todayWin.isTooEarly) {
              isNotStartedYet = true;
              openTimeLabel = todayWin.openTimeStr || '';
            }
          }
        }

        var swapTagSuffix = '';
        if (sched.isBackupCover) {
          swapTagSuffix = 'Pengganti ' + (sched.backupFromName || 'Rekan');
        } else if (sched.swappedShift) {
          swapTagSuffix = 'Tukar Shift';
        }

        if (isNotStartedYet && schedMeta.shiftObj) {
          sumBelumWaktunya++;
          records.push({
            idAbsensi: '-',
            idUser: uidKey,
            nama: emp.nama,
            role: emp.role,
            penempatanKlien: emp.penempatanKlien,
            jadwalShift: schedMeta.jadwalShift,
            jamKerja: schedMeta.jamKerja,
            sumberJadwal: schedMeta.sumberJadwal,
            waktuMasuk: '',
            waktuKeluar: '',
            lokasiWilayah: emp.penempatanKlien,
            statusRadius: '-',
            statusHadir: 'Belum Waktunya (Masuk ' + schedMeta.shiftObj.jamMasuk + (swapTagSuffix ? ' • ' + swapTagSuffix : '') + ')',
            statusCategory: 'BELUM_WAKTUNYA',
            isShiftNotStarted: true,
            openTimeStr: openTimeLabel
          });
        } else {
          sumBelumAbsen++;
          records.push({
            idAbsensi: '-',
            idUser: uidKey,
            nama: emp.nama,
            role: emp.role,
            penempatanKlien: emp.penempatanKlien,
            jadwalShift: schedMeta.jadwalShift,
            jamKerja: schedMeta.jamKerja,
            sumberJadwal: schedMeta.sumberJadwal,
            waktuMasuk: '',
            waktuKeluar: '',
            lokasiWilayah: emp.penempatanKlien,
            statusRadius: '-',
            statusHadir: swapTagSuffix ? ('Belum Absen (' + swapTagSuffix + ')') : 'Belum Absen',
            statusCategory: 'BELUM_ABSEN',
            isShiftNotStarted: false,
            openTimeStr: ''
          });
        }
      }
    }

    var catOrder = { 'HADIR': 1, 'BELUM_ABSEN': 2, 'BELUM_WAKTUNYA': 3, 'IZIN_CUTI': 4, 'SHIFT_OFF': 5 };
    records.sort(function(a, b) {
      var oA = catOrder[a.statusCategory] || 9;
      var oB = catOrder[b.statusCategory] || 9;
      if (oA !== oB) return oA - oB;
      return (a.nama || '').localeCompare(b.nama || '');
    });

    return {
      success: true,
      targetDateIndo: targetDateIndo,
      summary: {
        totalKaryawan: activeEmployees.length,
        sudahHadir: sumHadir,
        izinCuti: sumIzinCuti,
        gantiShiftLibur: sumShiftOff,
        belumAbsen: sumBelumAbsen,
        belumWaktunya: sumBelumWaktunya
      },
      data: records
    };
  } catch (err) {
    return { success: false, message: 'Gagal memuat rekap absensi harian: ' + err.message, data: [] };
  }
}

/* ============================================================================
   6. RIWAYAT ABSENSI KALENDER (RBAC) & MODUL KOREKSI ABSENSI
   ============================================================================ */

/**
 * Riwayat Absensi Kalender dengan Proteksi Hak Akses (RBAC) & Filter per Karyawan
 */
function getAttendanceMonitoring(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('ABSENSI');
    if (!sheet || sheet.getLastRow() <= 1) return { success: true, data: [] };

    var rows = sheet.getDataRange().getDisplayValues();
    var requestingRole = (payload && payload.requestingRole) ? payload.requestingRole : 'Super Admin';
    var filterRole = (payload && payload.filterRole) ? payload.filterRole : 'All';
    var filterUserId = (payload && payload.filterUserId) ? payload.filterUserId : '';
    var filterDate = (payload && payload.filterDate) ? payload.filterDate : 'ALL';
    var filterDateIndo = (filterDate && filterDate !== 'ALL') ? convertIsoDateToIndo(filterDate) : '';

    if (!hasManagementAccessServer_(requestingRole)) {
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
      if (filterDateIndo && !timestampMatchesIndoDate_(rIn, filterDateIndo) && !timestampMatchesIndoDate_(rOut, filterDateIndo)) continue;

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

function getMaxKoreksiLimitByRole(role) {
  if (role === 'Driver' || role === 'Security' || role === 'Supervisor Driver' || role === 'Komandan Regu' || role === 'Supervisor') return 3;
  if (
    role === 'Staff' ||
    role === 'Admin Finance' ||
    role === 'Staff HR' ||
    role === 'Staff Finance' ||
    isExecutiveManagerRoleServer_(role)
  ) {
    return 7;
  }
  return 99;
}

function getUserMonthlyKoreksiStats(sheet, userId, role, refDateIndo) {
  var maxLimit = getMaxKoreksiLimitByRole(role);
  if (!sheet || !userId || sheet.getLastRow() <= 1) {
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

  var isReached = (!isSystemMasterRoleServer_(role)) && (usedCount >= maxLimit);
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
    if (!isSystemMasterRoleServer_(payload.role) && quotaStats.isLimitReached) {
      return {
        success: false,
        message: 'Batas maksimal koreksi absensi (' + quotaStats.maxLimit + ' kali/bulan) untuk role ' + payload.role + ' sudah tercapai!'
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
    var infoSisa = isSystemMasterRoleServer_(payload.role) ? '' : ' (Sisa kuota bulan ini: ' + sisaSetelahKirim + 'x)';
    return { success: true, message: 'Pengajuan koreksi absensi berhasil dikirim (' + newId + ')' + infoSisa + '!' };
  } catch (err) {
    return { success: false, message: 'Gagal mengajukan koreksi: ' + err.message };
  }
}

function getKoreksiAbsensiList(arg1, arg2) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('KOREKSI_ABSENSI');
    if (!sheet || sheet.getLastRow() <= 1) return { success: true, data: [], quotaInfo: null };

    var userId = '';
    var role = 'Super Admin';
    if (arg1 && typeof arg1 === 'object') {
      userId = arg1.userId || '';
      role = arg1.role || 'Staff';
    } else if (typeof arg1 === 'string') {
      userId = arg1;
      role = arg2 || 'Staff';
    }

    var canViewAll = hasManagementAccessServer_(role);
    var quotaInfo = userId ? getUserMonthlyKoreksiStats(sheet, userId, role, '') : null;
    var rows = sheet.getDataRange().getDisplayValues();
    var list = [];
    for (var i = rows.length - 1; i >= 1; i--) {
      if (canViewAll || !userId || rows[i][2] === userId) {
        var rowUserId = rows[i][2];
        var rowRole = rows[i][4];
        var rowDateIndo = convertIsoDateToIndo(rows[i][5]);
        var rowQuota = getUserMonthlyKoreksiStats(sheet, rowUserId, rowRole, rowDateIndo);
        var stKor = rows[i][10];
        var escInfo = (stKor === 'Pending' && typeof checkAutoEscalationForEmployee_ === 'function')
          ? checkAutoEscalationForEmployee_(ss, rowUserId)
          : { isAutoEscalated: false, escalationNote: '' };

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
          statusApproval: stKor,
          usedCount: rowQuota.usedCount,
          maxLimit: rowQuota.maxLimit,
          isAutoEscalated: escInfo.isAutoEscalated,
          escalationNote: escInfo.escalationNote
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
          if (!isSystemMasterRoleServer_(targetRole) && quotaCheck.approvedCount >= quotaCheck.maxLimit) {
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
                  (timestampMatchesIndoDate_(absRows[a2][4], tanggalAbsen) ||
                   timestampMatchesIndoDate_(absRows[a2][5], tanggalAbsen))) {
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
              '-', '-', 'Koreksi Absensi Disetujui', 'Koreksi Lapangan', 'Hadir (Koreksi Disetujui)'
            ]);
          }
        }

        sheetKoreksi.getRange(i + 1, 11).setValue(status);
        SpreadsheetApp.flush();
        return {
          success: true,
          message: status === 'Approved'
            ? 'Koreksi disetujui & data ABSENSI karyawan otomatis diperbarui!'
            : 'Pengajuan koreksi absensi ditolak.'
        };
      }
    }
    return { success: false, message: 'ID Koreksi tidak ditemukan.' };
  } catch (err) {
    return { success: false, message: 'Gagal memproses koreksi: ' + err.message };
  }
}
