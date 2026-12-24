/**
 * ============================================================================
 * MODUL BACKEND (7/8): PENGUMUMAN HRD, JADWAL ROSTER SHIFT BULANAN,
 *                     KPI & PENILAIAN KINERJA (+ INTEGRASI RATING KLIEN)
 *                     SERTA PROFIL MANDIRI KARYAWAN
 * File: code_hris_features.gs
 * ============================================================================
 */

/* ============================================================================
   1. PENGUMUMAN & PAPAN INFORMASI PERUSAHAAN (BROADCAST HRD)
   ============================================================================ */
function ensurePengumumanSheet(ss) {
  var sheet = ss.getSheetByName('PENGUMUMAN');
  if (!sheet) {
    var headers = ['ID_Pengumuman', 'Judul', 'Isi_Pesan', 'Tanggal_Posting', 'Status_Aktif'];
    sheet = ss.insertSheet('PENGUMUMAN');
    sheet.appendRow(headers);
    styleHeaderRow(sheet, headers.length);
    SpreadsheetApp.flush();
  }
  return sheet;
}

function getAnnouncementsList(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ensurePengumumanSheet(ss);
    var includeInactive = !!(payload && payload.includeInactive);

    var rows = sheet.getDataRange().getDisplayValues();
    var list = [];
    for (var i = rows.length - 1; i >= 1; i--) {
      if (!rows[i][0]) continue;
      var status = rows[i][4] || 'Aktif';
      if (!includeInactive && status !== 'Aktif') continue;
      list.push({
        idPengumuman: rows[i][0],
        judul: rows[i][1],
        isiPesan: rows[i][2],
        tanggalPosting: rows[i][3],
        statusAktif: status
      });
    }
    return { success: true, data: list };
  } catch (err) {
    return { success: false, message: err.message, data: [] };
  }
}

function saveAnnouncement(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ensurePengumumanSheet(ss);

    var editId = (payload.idPengumuman || '').toString().trim();
    var judul = (payload.judul || '').toString().trim();
    var isiPesan = (payload.isiPesan || '').toString().trim();
    var statusAktif = (payload.statusAktif === 'Nonaktif') ? 'Nonaktif' : 'Aktif';

    if (!judul || !isiPesan) {
      return { success: false, message: 'Judul dan isi pengumuman wajib diisi.' };
    }

    var nowStr = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'dd/MM/yyyy HH:mm');

    if (editId) {
      var rows = sheet.getDataRange().getDisplayValues();
      for (var i = 1; i < rows.length; i++) {
        if (rows[i][0] === editId) {
          sheet.getRange(i + 1, 2, 1, 4).setValues([[judul, isiPesan, nowStr, statusAktif]]);
          SpreadsheetApp.flush();
          return { success: true, message: 'Pengumuman berhasil diperbarui!' };
        }
      }
      return { success: false, message: 'ID Pengumuman tidak ditemukan.' };
    } else {
      var newId = getNextSequentialId(sheet, 'PGM-', 0);
      sheet.appendRow([newId, judul, isiPesan, nowStr, statusAktif]);
      SpreadsheetApp.flush();
      return { success: true, message: 'Pengumuman baru berhasil diterbitkan ke seluruh karyawan!' };
    }
  } catch (err) {
    return { success: false, message: 'Gagal menyimpan pengumuman: ' + err.message };
  }
}

function toggleAnnouncementStatus(idPengumuman) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ensurePengumumanSheet(ss);
    var rows = sheet.getDataRange().getDisplayValues();
    for (var i = 1; i < rows.length; i++) {
      if (rows[i][0] === idPengumuman) {
        var nextStatus = (rows[i][4] === 'Aktif') ? 'Nonaktif' : 'Aktif';
        sheet.getRange(i + 1, 5).setValue(nextStatus);
        SpreadsheetApp.flush();
        return { success: true, message: 'Status pengumuman diubah menjadi ' + nextStatus };
      }
    }
    return { success: false, message: 'Pengumuman tidak ditemukan.' };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function deleteAnnouncement(idPengumuman) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ensurePengumumanSheet(ss);
    var rows = sheet.getDataRange().getDisplayValues();
    for (var i = 1; i < rows.length; i++) {
      if (rows[i][0] === idPengumuman) {
        sheet.deleteRow(i + 1);
        SpreadsheetApp.flush();
        return { success: true, message: 'Pengumuman berhasil dihapus.' };
      }
    }
    return { success: false, message: 'Pengumuman tidak ditemukan.' };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

/* ============================================================================
   2. JADWAL ROSTER SHIFT BULANAN (KALENDER SHIFT SECURITY & OPERASIONAL)
   ============================================================================ */
function ensureRosterShiftSheet(ss) {
  var sheet = ss.getSheetByName('ROSTER_SHIFT');
  if (!sheet) {
    var headers = [
      'ID_Roster', 'Periode_Bulan', 'Periode_Tahun', 'Tanggal', 'ID_User', 'Nama', 'Role',
      'ID_Shift', 'Nama_Shift', 'Jam_Kerja', 'Updated_At'
    ];
    sheet = ss.insertSheet('ROSTER_SHIFT');
    sheet.appendRow(headers);
    styleHeaderRow(sheet, headers.length);
    SpreadsheetApp.flush();
  }
  return sheet;
}

function getMonthlyRosterData(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetRoster = ensureRosterShiftSheet(ss);
    var sheetUsers = ss.getSheetByName('USERS');
    var sheetShifts = ss.getSheetByName('SHIFTS');
    var sheetTukar = ss.getSheetByName('TUKAR_SHIFT');

    var month = (payload && payload.month) ? ('0' + payload.month).slice(-2) : Utilities.formatDate(new Date(), 'Asia/Jakarta', 'MM');
    var year = (payload && payload.year) ? payload.year.toString().trim() : Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy');
    var filterRole = (payload && payload.filterRole) ? payload.filterRole : 'All';
    var targetUserId = (payload && payload.userId) ? payload.userId.toString().trim() : '';

    var mInt = parseInt(month, 10);
    var yInt = parseInt(year, 10);
    var daysInMonth = new Date(yInt, mInt, 0).getDate();

    var shifts = [];
    var shiftByName = {};
    if (sheetShifts) {
      var sRows = sheetShifts.getDataRange().getDisplayValues();
      for (var s = 1; s < sRows.length; s++) {
        if (sRows[s][0]) {
          var sItem = {
            idShift: sRows[s][0],
            namaShift: sRows[s][1],
            roleTarget: sRows[s][2],
            jamMasuk: sRows[s][3],
            jamKeluar: sRows[s][4]
          };
          shifts.push(sItem);
          shiftByName[sItem.namaShift.toLowerCase()] = sItem;
        }
      }
    }

    var employees = [];
    if (sheetUsers) {
      var uRows = sheetUsers.getDataRange().getDisplayValues();
      for (var u = 1; u < uRows.length; u++) {
        if (!uRows[u][0] || uRows[u][7] !== 'Aktif') continue;
        if (uRows[u][4] === 'Rekanan') continue;
        if (targetUserId && uRows[u][0] !== targetUserId) continue;
        if (!targetUserId && filterRole !== 'All' && uRows[u][4] !== filterRole) continue;
        employees.push({
          idUser: uRows[u][0],
          nama: uRows[u][3],
          role: uRows[u][4],
          jabatan: uRows[u][5]
        });
      }
    }

    var rosterMap = {};
    var rRows = sheetRoster.getDataRange().getDisplayValues();
    for (var r = 1; r < rRows.length; r++) {
      var rMonth = ('0' + rRows[r][1]).slice(-2);
      var rYear = rRows[r][2].toString().trim();
      var rUid = rRows[r][4].toString().trim();
      if (rMonth === month && rYear === year && rUid) {
        var tglIndo = convertIsoDateToIndo(rRows[r][3]);
        var dParts = tglIndo.split('/');
        var dayNum = (dParts.length === 3) ? parseInt(dParts[0], 10) : 0;
        if (dayNum >= 1 && dayNum <= 31) {
          if (!rosterMap[rUid]) rosterMap[rUid] = {};
          rosterMap[rUid][dayNum] = {
            idRoster: rRows[r][0],
            idShift: rRows[r][7],
            namaShift: rRows[r][8],
            jamKerja: rRows[r][9],
            isSwapped: false
          };
        }
      }
    }

    if (sheetTukar) {
      var tRows = sheetTukar.getDataRange().getDisplayValues();
      for (var t = 1; t < tRows.length; t++) {
        if (tRows[t][12] === 'Approved') {
          var tDateIndo = convertIsoDateToIndo(tRows[t][7]);
          var tdParts = tDateIndo.split('/');
          if (tdParts.length === 3 && tdParts[1] === month && tdParts[2] === year) {
            var dKey = parseInt(tdParts[0], 10);
            var jenis = tRows[t][2] || '';
            var pemohonId = tRows[t][3];
            var penggantiId = tRows[t][5];
            var shiftPemohon = tRows[t][8];
            var shiftPengganti = tRows[t][9];

            var sPemObj = shiftByName[(shiftPemohon || '').toLowerCase()];
            var sPengObj = shiftByName[(shiftPengganti || '').toLowerCase()];

            if (!rosterMap[penggantiId]) rosterMap[penggantiId] = {};
            rosterMap[penggantiId][dKey] = {
              idRoster: tRows[t][0],
              idShift: sPemObj ? sPemObj.idShift : 'SWAP',
              namaShift: shiftPemohon + ' (Ganti Jaga)',
              jamKerja: sPemObj ? (sPemObj.jamMasuk + '-' + sPemObj.jamKeluar) : '-',
              isSwapped: true
            };

            if (!rosterMap[pemohonId]) rosterMap[pemohonId] = {};
            if (jenis.indexOf('Tukar') !== -1) {
              rosterMap[pemohonId][dKey] = {
                idRoster: tRows[t][0],
                idShift: sPengObj ? sPengObj.idShift : 'SWAP',
                namaShift: shiftPengganti + ' (Tukar Shift)',
                jamKerja: sPengObj ? (sPengObj.jamMasuk + '-' + sPengObj.jamKeluar) : '-',
                isSwapped: true
              };
            } else {
              rosterMap[pemohonId][dKey] = {
                idRoster: tRows[t][0],
                idShift: 'OFF',
                namaShift: 'Libur / Digantikan',
                jamKerja: '-',
                isSwapped: true
              };
            }
          }
        }
      }
    }

    return {
      success: true,
      month: month,
      year: year,
      daysInMonth: daysInMonth,
      employees: employees,
      shifts: shifts,
      rosterMap: rosterMap
    };
  } catch (err) {
    return { success: false, message: 'Gagal memuat roster shift: ' + err.message };
  }
}

function saveBulkRosterBatch(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetRoster = ensureRosterShiftSheet(ss);
    var sheetUsers = ss.getSheetByName('USERS');
    var sheetShifts = ss.getSheetByName('SHIFTS');

    var month = ('0' + (payload.month || '01')).slice(-2);
    var year = (payload.year || '2026').toString().trim();
    var entries = payload.entries || [];

    if (!entries || entries.length === 0) {
      return { success: false, message: 'Tidak ada perubahan jadwal roster yang dikirim.' };
    }

    var userMap = {};
    var userByName = {};
    if (sheetUsers) {
      var uRows = sheetUsers.getDataRange().getDisplayValues();
      for (var u = 1; u < uRows.length; u++) {
        if (uRows[u][0]) {
          var uObj = { idUser: uRows[u][0].trim(), nama: uRows[u][3].trim(), role: uRows[u][4].trim() };
          userMap[uObj.idUser.toUpperCase()] = uObj;
          userByName[uObj.nama.toLowerCase()] = uObj;
        }
      }
    }

    var shiftMap = {};
    var pagiShift = { idShift: 'SHF-001', namaShift: 'Shift Pagi', jamKerja: '07:00 - 15:00' };
    var siangShift = { idShift: 'SHF-002', namaShift: 'Shift Siang', jamKerja: '15:00 - 23:00' };
    var malamShift = { idShift: 'SHF-003', namaShift: 'Shift Malam', jamKerja: '23:00 - 07:00' };
    var regulerShift = { idShift: 'SHF-004', namaShift: 'Reguler', jamKerja: '08:00 - 17:00' };

    if (sheetShifts) {
      var sRows = sheetShifts.getDataRange().getDisplayValues();
      for (var s = 1; s < sRows.length; s++) {
        if (sRows[s][0]) {
          var sEntry = {
            idShift: sRows[s][0].trim(),
            namaShift: sRows[s][1].trim(),
            jamKerja: sRows[s][3].trim() + ' - ' + sRows[s][4].trim()
          };
          shiftMap[sEntry.idShift.toUpperCase()] = sEntry;
          shiftMap[sEntry.namaShift.toLowerCase()] = sEntry;

          var lowName = sEntry.namaShift.toLowerCase();
          if (lowName.indexOf('pagi') !== -1) pagiShift = sEntry;
          else if (lowName.indexOf('siang') !== -1) siangShift = sEntry;
          else if (lowName.indexOf('malam') !== -1) malamShift = sEntry;
          else if (
            lowName.indexOf('reguler') !== -1 ||
            lowName.indexOf('regular') !== -1 ||
            lowName.indexOf('management office') !== -1 ||
            lowName.indexOf('staff office') !== -1
          ) {
            regulerShift = {
              idShift: sEntry.idShift,
              namaShift: 'Reguler',
              jamKerja: '08:00 - 17:00'
            };
          }
        }
      }
    }

    shiftMap['SP'] = pagiShift;
    shiftMap['PAGI'] = pagiShift;
    shiftMap['SS'] = siangShift;
    shiftMap['SIANG'] = siangShift;
    shiftMap['SM'] = malamShift;
    shiftMap['MALAM'] = malamShift;
    shiftMap['REG'] = regulerShift;
    shiftMap['R'] = regulerShift;
    shiftMap['REGULER'] = regulerShift;
    shiftMap['REGULAR'] = regulerShift;

    var existingRows = sheetRoster.getDataRange().getDisplayValues();
    var existingIndex = {};
    for (var r = 1; r < existingRows.length; r++) {
      var rM = ('0' + existingRows[r][1]).slice(-2);
      var rY = existingRows[r][2].toString().trim();
      var rTgl = convertIsoDateToIndo(existingRows[r][3]);
      var rUid = existingRows[r][4].toString().trim().toUpperCase();
      if (rM === month && rY === year && rUid && rTgl) {
        existingIndex[rUid + '_' + rTgl] = r + 1;
      }
    }

    var nowStr = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'dd/MM/yyyy HH:mm:ss');
    var rowsToAppend = [];
    var savedCount = 0;

    for (var i = 0; i < entries.length; i++) {
      var item = entries[i];
      var rawUid = (item.idUser || '').toString().trim();
      var rawNama = (item.nama || '').toString().trim();
      var matchedUser = (rawUid ? userMap[rawUid.toUpperCase()] : null) || (rawNama ? userByName[rawNama.toLowerCase()] : null);
      if (!matchedUser) continue;

      var uid = matchedUser.idUser;
      var dayNum = parseInt(item.day, 10);
      var rawShiftKey = (item.idShift || '').toString().trim();
      if (!uid || isNaN(dayNum) || dayNum < 1 || dayNum > 31) continue;

      var tglIndo = ('0' + dayNum).slice(-2) + '/' + month + '/' + year;

      var finalIdShift = 'OFF';
      var finalNamaShift = 'Libur / Off Duty';
      var finalJamKerja = '-';

      if (rawShiftKey && rawShiftKey.toUpperCase() !== 'OFF' && rawShiftKey.toLowerCase() !== 'libur' && rawShiftKey.toUpperCase() !== 'L') {
        var foundShift = shiftMap[rawShiftKey.toUpperCase()] || shiftMap[rawShiftKey.toLowerCase()];
        if (foundShift) {
          finalIdShift = foundShift.idShift;
          finalNamaShift = foundShift.namaShift;
          finalJamKerja = foundShift.jamKerja;
        } else {
          finalIdShift = rawShiftKey;
          finalNamaShift = item.namaShift || rawShiftKey;
          finalJamKerja = item.jamKerja || '-';
        }
      }

      var lookupKey = uid.toUpperCase() + '_' + tglIndo;
      if (existingIndex[lookupKey]) {
        var rowIdx = existingIndex[lookupKey];
        sheetRoster.getRange(rowIdx, 8, 1, 4).setValues([[finalIdShift, finalNamaShift, finalJamKerja, nowStr]]);
      } else {
        var newId = 'RST-' + year + month + '-' + ('0000' + (existingRows.length + rowsToAppend.length)).slice(-4);
        rowsToAppend.push([
          newId, "'" + month, year, tglIndo, uid, matchedUser.nama, matchedUser.role,
          finalIdShift, finalNamaShift, finalJamKerja, nowStr
        ]);
      }
      savedCount++;
    }

    if (rowsToAppend.length > 0) {
      var startRow = sheetRoster.getLastRow() + 1;
      sheetRoster.getRange(startRow, 1, rowsToAppend.length, 11).setValues(rowsToAppend);
    }

    SpreadsheetApp.flush();
    return {
      success: true,
      message: 'Jadwal Roster Shift (' + savedCount + ' entri) periode ' + month + '/' + year + ' berhasil disimpan!'
    };
  } catch (err) {
    return { success: false, message: 'Gagal menyimpan roster shift: ' + err.message };
  }
}

/* ============================================================================
   3. KPI & PENILAIAN KINERJA BULANAN (+ INTEGRASI RATING KEPUASAN KLIEN)
   ============================================================================ */
function ensureKPISheet(ss) {
  var sheet = ss.getSheetByName('KPI_PENILAIAN');
  if (!sheet) {
    var headers = [
      'ID_KPI', 'Periode_Bulan', 'Periode_Tahun', 'ID_User', 'Nama', 'Role', 'Jabatan',
      'Skor_Otomatis', 'Skor_Kualitas', 'Skor_Sikap', 'Skor_Akhir', 'Predikat', 'Catatan_Evaluasi', 'Dinilai_Oleh', 'Updated_At'
    ];
    sheet = ss.insertSheet('KPI_PENILAIAN');
    sheet.appendRow(headers);
    styleHeaderRow(sheet, headers.length);
    SpreadsheetApp.flush();
  }
  return sheet;
}

function getKPIPredicateLabel(finalScore) {
  if (finalScore >= 90) return 'A - Sangat Baik';
  if (finalScore >= 78) return 'B - Baik';
  if (finalScore >= 65) return 'C - Cukup';
  return 'D - Perlu Pembinaan';
}

function getMonthlyKPIData(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetKPI = ensureKPISheet(ss);
    var sheetUsers = ss.getSheetByName('USERS');
    var sheetAbsensi = ss.getSheetByName('ABSENSI');
    var sheetSPJ = ss.getSheetByName('SPJ');
    var sheetCheckpoint = ss.getSheetByName('CHECKPOINT');
    var sheetLembur = ss.getSheetByName('LEMBUR');
    var sheetFeedback = ss.getSheetByName('CLIENT_FEEDBACK');

    var month = (payload && payload.month) ? ('0' + payload.month).slice(-2) : Utilities.formatDate(new Date(), 'Asia/Jakarta', 'MM');
    var year = (payload && payload.year) ? payload.year.toString().trim() : Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy');
    var requestingRole = (payload && payload.requestingRole) ? payload.requestingRole : 'Super Admin';
    var targetUserId = (payload && payload.userId) ? payload.userId.toString().trim() : '';

    var monthNames = {
      '01': 'Januari', '02': 'Februari', '03': 'Maret', '04': 'April',
      '05': 'Mei', '06': 'Juni', '07': 'Juli', '08': 'Agustus',
      '09': 'September', '10': 'Oktober', '11': 'November', '12': 'Desember'
    };

    if (!sheetUsers) {
      return { success: false, message: 'Database USERS tidak ditemukan.' };
    }

    // Peta Rating Kepuasan Klien per lokasi penempatan pada bulan & tahun terpilih
    var feedbackBySite = {};
    if (sheetFeedback && sheetFeedback.getLastRow() > 1) {
      var fbRows = sheetFeedback.getDataRange().getDisplayValues();
      for (var fb = 1; fb < fbRows.length; fb++) {
        var fM = ('0' + fbRows[fb][1]).slice(-2);
        var fY = fbRows[fb][2].toString().trim();
        var fSite = (fbRows[fb][3] || '').toString().trim().toLowerCase();
        if (fM === month && fY === year && fSite) {
          feedbackBySite[fSite] = {
            rating: parseInt(fbRows[fb][6], 10) || 5,
            catatan: fbRows[fb][7] || ''
          };
        }
      }
    }

    var uRows = sheetUsers.getDataRange().getDisplayValues();
    var empMap = {};
    var empList = [];

    for (var u = 1; u < uRows.length; u++) {
      if (!uRows[u][0] || uRows[u][7] !== 'Aktif' || uRows[u][4] === 'Rekanan') continue;
      if (requestingRole !== 'Super Admin' && targetUserId && uRows[u][0] !== targetUserId) continue;

      var placeName = (uRows[u][15] && uRows[u][15] !== '-') ? uRows[u][15].trim() : 'Internal PT. Petir';
      var siteFeedback = (placeName.toLowerCase() !== 'internal pt. petir') ? (feedbackBySite[placeName.toLowerCase()] || null) : null;

      var obj = {
        idUser: uRows[u][0],
        nama: uRows[u][3],
        role: uRows[u][4],
        jabatan: uRows[u][5],
        penempatanKlien: placeName,
        ratingKlien: siteFeedback ? siteFeedback.rating : 0,
        catatanKlien: siteFeedback ? siteFeedback.catatan : '',
        hariHadir: 0,
        kaliTerlambat: 0,
        aktivitasOps: 0,
        skorOtomatis: 70,
        skorKualitas: 0,
        skorSikap: 0,
        skorAkhir: 0,
        predikat: 'Belum Dinilai',
        catatanEvaluasi: '-',
        dinilaiOleh: '-',
        isEvaluated: false
      };
      empMap[obj.idUser] = obj;
      empList.push(obj);
    }

    if (sheetAbsensi) {
      var aRows = sheetAbsensi.getDataRange().getDisplayValues();
      for (var a = 1; a < aRows.length; a++) {
        var uid = aRows[a][1];
        if (!empMap[uid]) continue;
        var baseT = aRows[a][4] || aRows[a][5];
        if (isDateInMonthYear(baseT, month, year)) {
          empMap[uid].hariHadir++;
          if (aRows[a][12] && aRows[a][12].indexOf('Terlambat') !== -1) {
            empMap[uid].kaliTerlambat++;
          }
        }
      }
    }

    if (sheetSPJ) {
      var sRows = sheetSPJ.getDataRange().getDisplayValues();
      for (var s = 1; s < sRows.length; s++) {
        if (empMap[sRows[s][1]] && sRows[s][8] === 'Approved' && isDateInMonthYear(sRows[s][6], month, year)) {
          empMap[sRows[s][1]].aktivitasOps++;
        }
      }
    }
    if (sheetCheckpoint) {
      var cRows = sheetCheckpoint.getDataRange().getDisplayValues();
      for (var c = 1; c < cRows.length; c++) {
        if (empMap[cRows[c][1]] && isDateInMonthYear(cRows[c][4], month, year)) {
          empMap[cRows[c][1]].aktivitasOps++;
        }
      }
    }
    if (sheetLembur) {
      var lRows = sheetLembur.getDataRange().getDisplayValues();
      for (var l = 1; l < lRows.length; l++) {
        if (empMap[lRows[l][1]] && lRows[l][8] === 'Approved' && isDateInMonthYear(lRows[l][3], month, year)) {
          empMap[lRows[l][1]].aktivitasOps++;
        }
      }
    }

    for (var e = 0; e < empList.length; e++) {
      var em = empList[e];
      var baseAttendScore = Math.min(85, Math.round((em.hariHadir / 22) * 85));
      if (em.hariHadir === 0) baseAttendScore = 60;
      var opsBonus = Math.min(15, em.aktivitasOps * 3);
      var latePenalty = em.kaliTerlambat * 4;
      var clientAdj = 0;
      if (em.ratingKlien >= 5) clientAdj = 5;
      else if (em.ratingKlien === 4) clientAdj = 2;
      else if (em.ratingKlien > 0 && em.ratingKlien <= 2) clientAdj = -5;

      em.skorOtomatis = Math.max(40, Math.min(100, baseAttendScore + opsBonus - latePenalty + clientAdj));
    }

    var kRows = sheetKPI.getDataRange().getDisplayValues();
    for (var k = 1; k < kRows.length; k++) {
      var kMonth = ('0' + kRows[k][1]).slice(-2);
      var kYear = kRows[k][2].toString().trim();
      var kUid = kRows[k][3].toString().trim();
      if (kMonth === month && kYear === year && empMap[kUid]) {
        var targetEmp = empMap[kUid];
        targetEmp.skorKualitas = parseFloat(kRows[k][8]) || 0;
        targetEmp.skorSikap = parseFloat(kRows[k][9]) || 0;
        targetEmp.skorAkhir = parseFloat(kRows[k][10]) || 0;
        targetEmp.predikat = kRows[k][11] || getKPIPredicateLabel(targetEmp.skorAkhir);
        targetEmp.catatanEvaluasi = kRows[k][12] || '-';
        targetEmp.dinilaiOleh = kRows[k][13] || 'Super Admin';
        targetEmp.isEvaluated = true;
      }
    }

    return {
      success: true,
      periodeLabel: (monthNames[month] || month) + ' ' + year,
      month: month,
      year: year,
      records: empList
    };
  } catch (err) {
    return { success: false, message: 'Gagal memuat data KPI: ' + err.message };
  }
}

function saveEmployeeKPIEvaluation(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetKPI = ensureKPISheet(ss);
    var sheetUsers = ss.getSheetByName('USERS');

    var userId = (payload.userId || '').toString().trim();
    var month = ('0' + (payload.month || '01')).slice(-2);
    var year = (payload.year || '2026').toString().trim();
    var skorOtomatis = Math.max(0, Math.min(100, parseFloat(payload.skorOtomatis) || 0));
    var skorKualitas = Math.max(0, Math.min(100, parseFloat(payload.skorKualitas) || 0));
    var skorSikap = Math.max(0, Math.min(100, parseFloat(payload.skorSikap) || 0));
    var catatan = (payload.catatanEvaluasi || '-').toString().trim() || '-';
    var evaluator = (payload.dinilaiOleh || 'Super Admin').toString().trim();

    if (!userId) {
      return { success: false, message: 'Karyawan wajib dipilih.' };
    }

    var skorAtasanAvg = (skorKualitas + skorSikap) / 2;
    var skorAkhir = Math.round(((skorOtomatis * 0.5) + (skorAtasanAvg * 0.5)) * 10) / 10;
    var predikat = getKPIPredicateLabel(skorAkhir);

    var nama = payload.nama || '';
    var role = payload.role || '';
    var jabatan = payload.jabatan || '';
    if (sheetUsers) {
      var uRows = sheetUsers.getDataRange().getDisplayValues();
      for (var u = 1; u < uRows.length; u++) {
        if (uRows[u][0] === userId) {
          nama = uRows[u][3];
          role = uRows[u][4];
          jabatan = uRows[u][5];
          break;
        }
      }
    }

    var nowStr = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'dd/MM/yyyy HH:mm:ss');
    var kRows = sheetKPI.getDataRange().getDisplayValues();
    for (var i = 1; i < kRows.length; i++) {
      var rM = ('0' + kRows[i][1]).slice(-2);
      var rY = kRows[i][2].toString().trim();
      var rU = kRows[i][3].toString().trim();
      if (rU === userId && rM === month && rY === year) {
        sheetKPI.getRange(i + 1, 8, 1, 8).setValues([[
          skorOtomatis.toString(), skorKualitas.toString(), skorSikap.toString(),
          skorAkhir.toString(), predikat, catatan, evaluator, nowStr
        ]]);
        SpreadsheetApp.flush();
        return {
          success: true,
          message: 'Penilaian KPI ' + nama + ' diperbarui! Nilai Akhir: ' + skorAkhir + ' (' + predikat + ')'
        };
      }
    }

    var newId = getNextSequentialId(sheetKPI, 'KPI-' + year + month + '-', 0);
    sheetKPI.appendRow([
      newId, "'" + month, year, userId, nama, role, jabatan,
      skorOtomatis.toString(), skorKualitas.toString(), skorSikap.toString(),
      skorAkhir.toString(), predikat, catatan, evaluator, nowStr
    ]);
    SpreadsheetApp.flush();
    return {
      success: true,
      message: 'Penilaian KPI ' + nama + ' disimpan! Nilai Akhir: ' + skorAkhir + ' (' + predikat + ')'
    };
  } catch (err) {
    return { success: false, message: 'Gagal menyimpan penilaian KPI: ' + err.message };
  }
}

/* ============================================================================
   4. MANAJEMEN PROFIL LENGKAP & GANTI PASSWORD MANDIRI KARYAWAN
   ============================================================================ */
function getUserFullProfile(userId) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('USERS');
    if (!sheet) return { success: false, message: 'Database USERS tidak ditemukan.' };

    var rows = sheet.getDataRange().getDisplayValues();
    for (var i = 1; i < rows.length; i++) {
      if (rows[i][0] === userId) {
        var rawPhotoReq = (rows[i][16] || '').toString().trim();
        var wajibFoto = (rawPhotoReq === 'Tidak') ? 'Tidak' : 'Ya';
        return {
          success: true,
          profile: {
            id: rows[i][0],
            username: rows[i][1],
            nama: rows[i][3],
            role: rows[i][4],
            jabatan: rows[i][5],
            sisaCuti: parseInt(rows[i][6], 10) || 0,
            noHp: (rows[i][8] && rows[i][8] !== '-') ? rows[i][8] : '',
            nikKtp: (rows[i][9] && rows[i][9] !== '-') ? rows[i][9] : '',
            npwp: (rows[i][10] && rows[i][10] !== '-') ? rows[i][10] : '',
            namaBank: (rows[i][11] && rows[i][11] !== '-') ? rows[i][11] : '',
            noRekening: (rows[i][12] && rows[i][12] !== '-') ? rows[i][12] : '',
            alamat: (rows[i][13] && rows[i][13] !== '-') ? rows[i][13] : '',
            kontakDarurat: (rows[i][14] && rows[i][14] !== '-') ? rows[i][14] : '',
            penempatanKlien: (rows[i][15] && rows[i][15] !== '-') ? rows[i][15] : 'Internal PT. Petir',
            wajibFotoAbsen: wajibFoto
          }
        };
      }
    }
    return { success: false, message: 'Data profil pengguna tidak ditemukan.' };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function updateUserSelfProfile(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('USERS');
    if (!sheet) return { success: false, message: 'Database USERS tidak ditemukan.' };

    var userId = (payload.userId || '').toString().trim();
    if (!userId) return { success: false, message: 'ID Pengguna tidak valid.' };

    var cleanText = function(val, prefixApostrophe) {
      var s = (val || '').toString().trim();
      if (!s) return '-';
      return prefixApostrophe ? ("'" + s.replace(/^'/, '')) : s;
    };

    var noHp = cleanText(payload.noHp, true);
    var nikKtp = cleanText(payload.nikKtp, true);
    var npwp = cleanText(payload.npwp, true);
    var namaBank = cleanText(payload.namaBank, false);
    var noRekening = cleanText(payload.noRekening, true);
    var alamat = cleanText(payload.alamat, false);
    var kontakDarurat = cleanText(payload.kontakDarurat, false);

    var rows = sheet.getDataRange().getDisplayValues();
    for (var i = 1; i < rows.length; i++) {
      if (rows[i][0] === userId) {
        sheet.getRange(i + 1, 9, 1, 7).setValues([[
          noHp, nikKtp, npwp, namaBank, noRekening, alamat, kontakDarurat
        ]]);
        SpreadsheetApp.flush();
        return {
          success: true,
          message: 'Data profil kepegawaian Anda berhasil diperbarui!',
          updatedFields: {
            noHp: (noHp === '-') ? '' : noHp.replace(/^'/, ''),
            nikKtp: (nikKtp === '-') ? '' : nikKtp.replace(/^'/, ''),
            npwp: (npwp === '-') ? '' : npwp.replace(/^'/, ''),
            namaBank: (namaBank === '-') ? '' : namaBank,
            noRekening: (noRekening === '-') ? '' : noRekening.replace(/^'/, ''),
            alamat: (alamat === '-') ? '' : alamat,
            kontakDarurat: (kontakDarurat === '-') ? '' : kontakDarurat
          }
        };
      }
    }
    return { success: false, message: 'Akun pengguna tidak ditemukan.' };
  } catch (err) {
    return { success: false, message: 'Gagal menyimpan profil: ' + err.message };
  }
}

function changeUserSelfPassword(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('USERS');
    if (!sheet) return { success: false, message: 'Database USERS tidak ditemukan.' };

    var userId = (payload.userId || '').toString().trim();
    var oldPassword = (payload.oldPassword || '').toString().trim();
    var newPassword = (payload.newPassword || '').toString().trim();

    if (!userId || !oldPassword || !newPassword) {
      return { success: false, message: 'Password lama dan password baru wajib diisi.' };
    }
    if (newPassword.length < 6) {
      return { success: false, message: 'Password baru minimal 6 karakter.' };
    }
    if (oldPassword === newPassword) {
      return { success: false, message: 'Password baru tidak boleh sama dengan password lama.' };
    }

    var rows = sheet.getDataRange().getDisplayValues();
    for (var i = 1; i < rows.length; i++) {
      if (rows[i][0] === userId) {
        if (rows[i][2] !== oldPassword) {
          return { success: false, message: 'Password lama yang Anda masukkan salah.' };
        }
        sheet.getRange(i + 1, 3).setValue(newPassword);
        SpreadsheetApp.flush();
        return { success: true, message: 'Password akun Anda berhasil diubah! Gunakan password baru saat login berikutnya.' };
      }
    }
    return { success: false, message: 'Akun pengguna tidak ditemukan.' };
  } catch (err) {
    return { success: false, message: 'Gagal mengubah password: ' + err.message };
  }
}
