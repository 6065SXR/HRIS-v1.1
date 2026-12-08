/**
 * ============================================================================
 * MODUL BACKEND (3/4): PENGAJUAN CUTI/IZIN & REKAP E-SLIP BULANAN
 * File: perizinan_rekap.gs
 * ============================================================================
 */

/**
 * 1. Pengajuan Cuti & Izin Umum + Pemotongan Kuota Cuti Otomatis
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
 * 2. Rekap & E-Slip Bulanan (Integrasi Kehadiran, Izin, Lembur SPL & Klaim SPJ)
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
