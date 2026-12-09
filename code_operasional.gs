/**
 * ============================================================================
 * MODUL BACKEND (2/8): OPERASIONAL & APPROVAL (CUTI/IZIN + TRACK RECORD 1 TAHUN,
 *                     SPJ, KLAIM, SPL, BUKU TAMU, CHECKPOINT & TUKAR SHIFT)
 * File: code_operasional.gs
 * ============================================================================
 */

function normalizePerizinanDate_(rawDate) {
  if (!rawDate) return '';
  var str = rawDate.toString().trim().split(' ')[0];
  if (!str) return '';

  // Format ISO yyyy-MM-dd
  if (str.indexOf('-') !== -1) {
    var isoP = str.split('-');
    if (isoP.length === 3) {
      if (isoP[0].length === 4) {
        return ('0' + isoP[2]).slice(-2) + '/' + ('0' + isoP[1]).slice(-2) + '/' + isoP[0].trim();
      } else {
        return ('0' + isoP[0]).slice(-2) + '/' + ('0' + isoP[1]).slice(-2) + '/' + isoP[2].trim();
      }
    }
  }

  // Format dd/MM/yyyy atau d/M/yyyy
  if (str.indexOf('/') !== -1) {
    var slashP = str.split('/');
    if (slashP.length === 3) {
      return ('0' + slashP[0]).slice(-2) + '/' + ('0' + slashP[1]).slice(-2) + '/' + slashP[2].trim();
    }
  }

  return convertIsoDateToIndo(str);
}

function calculateWorkingDays(startDateStr, endDateStr) {
  var sIndo = normalizePerizinanDate_(startDateStr);
  var eIndo = normalizePerizinanDate_(endDateStr);
  var sParts = sIndo.split('/');
  var eParts = eIndo.split('/');
  if (sParts.length !== 3 || eParts.length !== 3) return 1;

  var d1 = new Date(parseInt(sParts[2], 10), parseInt(sParts[1], 10) - 1, parseInt(sParts[0], 10));
  var d2 = new Date(parseInt(eParts[2], 10), parseInt(eParts[1], 10) - 1, parseInt(eParts[0], 10));
  if (isNaN(d1.getTime()) || isNaN(d2.getTime())) return 1;

  var diffDays = Math.round((d2.getTime() - d1.getTime()) / (24 * 60 * 60 * 1000)) + 1;
  return Math.max(1, diffDays);
}

function isDateInMonthYear(dateStr, month, year) {
  if (!dateStr) return false;
  var clean = normalizePerizinanDate_(dateStr);
  var parts = clean.split('/');
  if (parts.length !== 3) return false;
  var mTarget = ('0' + month).slice(-2);
  var yTarget = year.toString().trim();
  return (('0' + parts[1]).slice(-2) === mTarget && parts[2].trim() === yTarget);
}

/**
 * 0. Modul Cuti & Perizinan Karyawan
 */
function ensurePerizinanSheet_(ss) {
  var sheet = ss.getSheetByName('PERIZINAN');
  if (!sheet) {
    var headers = [
      'ID_Izin', 'ID_User', 'Nama', 'Tipe_Izin', 'Tanggal_Mulai', 'Tanggal_Selesai',
      'Alasan', 'Status_Approval', 'File_Lampiran'
    ];
    sheet = ss.insertSheet('PERIZINAN');
    sheet.appendRow(headers);
    if (typeof styleHeaderRow === 'function') {
      styleHeaderRow(sheet, headers.length);
    }
    SpreadsheetApp.flush();
  }
  return sheet;
}

function submitPerizinan(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ensurePerizinanSheet_(ss);
    var sheetUsers = ss.getSheetByName('USERS');
    if (!sheet) return { success: false, message: 'Sheet PERIZINAN tidak ditemukan.' };

    var userId = (payload.userId || '').toString().trim();
    var tipeIzin = (payload.tipeIzin || 'Izin Khusus').toString().trim();
    var mulaiIndo = normalizePerizinanDate_(payload.tanggalMulai);
    var selesaiIndo = normalizePerizinanDate_(payload.tanggalSelesai);
    var requestedDays = calculateWorkingDays(mulaiIndo, selesaiIndo);

    // Validasi Kuota Cuti Tahunan di Server
    if (tipeIzin === 'Cuti' && sheetUsers && userId) {
      var uRows = sheetUsers.getDataRange().getDisplayValues();
      for (var u = 1; u < uRows.length; u++) {
        if ((uRows[u][0] || '').toString().trim() === userId) {
          var curSisaCuti = Math.max(0, parseInt(uRows[u][6], 10) || 0);
          if (curSisaCuti <= 0) {
            return {
              success: false,
              message: 'Pengajuan ditolak: Kuota Cuti Tahunan Anda sudah habis (0 Hari).'
            };
          }
          if (requestedDays > curSisaCuti) {
            return {
              success: false,
              message: 'Pengajuan ditolak: Durasi cuti (' + requestedDays + ' hari) melebihi sisa kuota cuti Anda (' + curSisaCuti + ' hari).'
            };
          }
          break;
        }
      }
    }

    var now = new Date();
    var dateCompact = Utilities.formatDate(now, 'Asia/Jakarta', 'yyyyMMdd');

    var newId = getNextSequentialId(sheet, 'IZN-' + dateCompact + '-', 0);
    sheet.appendRow([
      newId,
      userId,
      (payload.nama || '').toString().trim(),
      tipeIzin,
      mulaiIndo,
      selesaiIndo,
      (payload.alasan || '-').toString().trim() || '-',
      'Pending',
      '-'
    ]);
    var insertedRow = sheet.getLastRow();
    SpreadsheetApp.flush();

    if (payload.fileBase64 && payload.fileBase64.indexOf('base64,') !== -1) {
      try {
        var folder = getOrCreateFolder('Petir_Lampiran_Izin');
        var mimeMatch = payload.fileBase64.match(/^data:([^;]+);base64,/);
        var mimeType = mimeMatch ? mimeMatch[1] : 'image/jpeg';
        var b64Data = payload.fileBase64.split('base64,')[1];
        var ext = (mimeType.indexOf('pdf') !== -1) ? '.pdf' : '.jpg';
        var fName = 'IZN_' + dateCompact + '_' + userId + ext;
        var blob = Utilities.newBlob(Utilities.base64Decode(b64Data), mimeType, fName);
        var file = folder.createFile(blob);
        file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
        sheet.getRange(insertedRow, 9).setValue(file.getUrl());
        SpreadsheetApp.flush();
      } catch (upErr) {
        Logger.log('Catatan lampiran izin: ' + upErr.message);
      }
    }

    return { success: true, message: 'Pengajuan ' + tipeIzin + ' (' + requestedDays + ' Hari) berhasil dikirim (' + newId + ')!' };
  } catch (err) {
    return { success: false, message: 'Gagal mengajukan izin: ' + err.message };
  }
}

/**
 * Endpoint Khusus Panel Approval Cuti & Izin Super Admin (Anti-Collision)
 */
function getAdminAllPerizinanData(payload) {
  return getPerizinanList({
    userId: (payload && payload.userId) ? payload.userId.toString().trim() : '',
    role: 'Super Admin'
  });
}

function getPerizinanList(arg1, arg2) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ensurePerizinanSheet_(ss);
    var sheetUsers = ss.getSheetByName('USERS');

    var userId = '';
    var role = 'Super Admin';
    if (arg1 && typeof arg1 === 'object') {
      userId = (arg1.userId || '').toString().trim();
      role = (arg1.role || 'Super Admin').toString().trim();
    } else if (typeof arg1 === 'string') {
      userId = arg1.trim();
      role = (arg2 || 'Staff').toString().trim();
    }

    var roleLower = role.toLowerCase();
    var isSuperAdmin = (roleLower === 'super admin' || roleLower === 'admin' || roleLower === 'hrd');

    // Peta Sisa Cuti per User dari sheet USERS
    var userCutiMap = {};
    if (sheetUsers) {
      var uRows = sheetUsers.getDataRange().getDisplayValues();
      for (var u = 1; u < uRows.length; u++) {
        var uid = (uRows[u][0] || '').toString().trim();
        if (uid) {
          userCutiMap[uid] = Math.max(0, parseInt(uRows[u][6], 10) || 0);
        }
      }
    }

    var requesterSisaCuti = (userId && userCutiMap[userId] !== undefined) ? userCutiMap[userId] : null;
    if (!sheet || sheet.getLastRow() <= 1) {
      return { success: true, data: [], sisaCuti: requesterSisaCuti };
    }

    var rows = sheet.getDataRange().getDisplayValues();
    var allParsed = [];
    // Kumpulkan track record cuti yang sudah Approved per user & tahun
    var approvedCutiByUserYear = {};

    for (var i = 1; i < rows.length; i++) {
      var idIzin = (rows[i][0] || '').toString().trim();
      var rowUserId = (rows[i][1] || '').toString().trim();
      var rowNama = (rows[i][2] || '').toString().trim();
      if (!idIzin && !rowUserId && !rowNama) continue;

      var tipe = (rows[i][3] || 'Izin Khusus').toString().trim();
      var mulai = normalizePerizinanDate_(rows[i][4]);
      var selesai = normalizePerizinanDate_(rows[i][5]);
      var alasan = (rows[i][6] || '-').toString().trim();
      var statusApp = (rows[i][7] || 'Pending').toString().trim() || 'Pending';
      var lampiran = (rows[i][8] || '-').toString().trim() || '-';
      var jmlHari = calculateWorkingDays(mulai, selesai);

      var yr = '';
      if (mulai && mulai.indexOf('/') !== -1) {
        var mParts = mulai.split('/');
        if (mParts.length === 3) yr = mParts[2].trim();
      }
      if (!yr) yr = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy');

      var itemObj = {
        idIzin: idIzin || ('IZN-ROW-' + (i + 1)),
        idUser: rowUserId,
        nama: rowNama || '-',
        tipeIzin: tipe,
        tanggalMulai: mulai,
        tanggalSelesai: selesai,
        jumlahHari: jmlHari,
        tahun: yr,
        alasan: alasan,
        statusApproval: statusApp,
        fileLampiran: lampiran,
        sisaCutiUser: (userCutiMap[rowUserId] !== undefined) ? userCutiMap[rowUserId] : 0
      };
      allParsed.push(itemObj);

      if (statusApp.toLowerCase() === 'approved' && tipe === 'Cuti') {
        var key = rowUserId + '_' + yr;
        if (!approvedCutiByUserYear[key]) approvedCutiByUserYear[key] = [];
        approvedCutiByUserYear[key].push({
          idIzin: itemObj.idIzin,
          tipeIzin: itemObj.tipeIzin,
          tanggalMulai: itemObj.tanggalMulai,
          tanggalSelesai: itemObj.tanggalSelesai,
          jumlahHari: itemObj.jumlahHari,
          alasan: itemObj.alasan
        });
      }
    }

    var list = [];
    for (var j = allParsed.length - 1; j >= 0; j--) {
      var rec = allParsed[j];
      if (isSuperAdmin || !userId || rec.idUser === userId) {
        rec.trackRecordCutiTahunIni = approvedCutiByUserYear[rec.idUser + '_' + rec.tahun] || [];
        list.push(rec);
      }
    }

    return {
      success: true,
      data: list,
      sisaCuti: requesterSisaCuti
    };
  } catch (err) {
    return { success: false, message: err.message, data: [] };
  }
}

function updatePerizinanStatus(idIzin, status) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('PERIZINAN');
    var sheetUsers = ss.getSheetByName('USERS');
    if (!sheet) return { success: false, message: 'Sheet PERIZINAN tidak ditemukan.' };

    var targetId = (idIzin || '').toString().trim();
    var rows = sheet.getDataRange().getDisplayValues();
    for (var i = 1; i < rows.length; i++) {
      var rowId = (rows[i][0] || '').toString().trim() || ('IZN-ROW-' + (i + 1));
      if (rowId === targetId) {
        var prevStatus = (rows[i][7] || '').toString().trim();
        var targetUserId = (rows[i][1] || '').toString().trim();
        var tipeIzin = (rows[i][3] || '').toString().trim();
        var daysCount = calculateWorkingDays(rows[i][4], rows[i][5]);

        if (status === 'Approved' && prevStatus !== 'Approved' && tipeIzin === 'Cuti' && sheetUsers) {
          var uRows = sheetUsers.getDataRange().getDisplayValues();
          for (var u = 1; u < uRows.length; u++) {
            if ((uRows[u][0] || '').toString().trim() === targetUserId) {
              var curCuti = Math.max(0, parseInt(uRows[u][6], 10) || 0);
              if (curCuti < daysCount) {
                return {
                  success: false,
                  message: 'Gagal menyetujui: Sisa kuota cuti ' + (uRows[u][3] || 'karyawan') + ' tinggal ' + curCuti + ' hari (pengajuan ' + daysCount + ' hari).'
                };
              }
              var nextCuti = Math.max(0, curCuti - daysCount);
              sheetUsers.getRange(u + 1, 7).setValue(nextCuti.toString());
              break;
            }
          }
        }

        sheet.getRange(i + 1, 8).setValue(status);
        SpreadsheetApp.flush();
        return { success: true, message: 'Status pengajuan izin diperbarui menjadi ' + status };
      }
    }
    return { success: false, message: 'ID Perizinan tidak ditemukan.' };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

/**
 * 1. Modul SPJ Perjalanan Dinas (> 150 KM)
 */
function submitSPJ(payload) {
  try {
    var jarak = parseFloat(payload.jarakKM) || 0;
    if (jarak < 150) {
      return { success: false, message: 'Validasi Gagal: Jarak perjalanan SPJ minimal 150 KM.' };
    }

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('SPJ');
    if (!sheet) return { success: false, message: 'Sheet SPJ tidak ditemukan.' };

    var now = new Date();
    var dateCompact = Utilities.formatDate(now, 'Asia/Jakarta', 'yyyyMMdd');
    var tglJalanIndo = convertIsoDateToIndo(payload.tanggalJalan);

    var newId = getNextSequentialId(sheet, 'SPJ-' + dateCompact + '-', 0);
    sheet.appendRow([
      newId, payload.userId, payload.nama, payload.kotaAsal,
      payload.kotaTujuan, jarak.toString(), tglJalanIndo, payload.keperluan, 'Pending'
    ]);
    SpreadsheetApp.flush();

    return { success: true, message: 'SPJ Perjalanan Dinas berhasil diajukan (' + newId + ')!' };
  } catch (err) {
    return { success: false, message: 'Gagal mengajukan SPJ: ' + err.message };
  }
}

function getSPJList(arg1, arg2, page, limit, statusFilter) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('SPJ');
    if (!sheet) return { success: true, data: [] };

    var userId = '';
    var role = 'Super Admin';
    if (arg1 && typeof arg1 === 'object') {
      userId = arg1.userId || '';
      role = arg1.role || 'Super Admin';
    } else if (typeof arg1 === 'string') {
      userId = arg1;
      role = arg2 || 'Driver';
    }

    var rows = sheet.getDataRange().getDisplayValues();
    var list = [];
    for (var i = rows.length - 1; i >= 1; i--) {
      if (!rows[i][0]) continue;
      if (role === 'Super Admin' || !userId || rows[i][1] === userId) {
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
 * 2. Modul Klaim Biaya SPJ (Driver) - Mendukung Surat Jalan Admin & SPJ Approved
 */
function getApprovedSPJForDriver(userId) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var eligibleTasks = [];

    var sheetSJ = ss.getSheetByName('SURAT_JALAN');
    if (sheetSJ) {
      var sjRows = sheetSJ.getDataRange().getDisplayValues();
      for (var j = sjRows.length - 1; j >= 1; j--) {
        if (sjRows[j][0] && sjRows[j][2] === userId) {
          eligibleTasks.push({
            idSPJ: sjRows[j][0],
            jenisTugas: 'Surat Jalan',
            kotaAsal: sjRows[j][4],
            kotaTujuan: sjRows[j][5],
            jarakKM: sjRows[j][7] || '-',
            tanggalJalan: sjRows[j][6],
            keperluan: sjRows[j][8]
          });
        }
      }
    }

    var sheetSPJ = ss.getSheetByName('SPJ');
    if (sheetSPJ) {
      var rows = sheetSPJ.getDataRange().getDisplayValues();
      for (var i = rows.length - 1; i >= 1; i--) {
        if (rows[i][0] && rows[i][1] === userId && rows[i][8] === 'Approved') {
          eligibleTasks.push({
            idSPJ: rows[i][0],
            jenisTugas: 'SPJ Approved',
            kotaAsal: rows[i][3],
            kotaTujuan: rows[i][4],
            jarakKM: rows[i][5],
            tanggalJalan: rows[i][6],
            keperluan: rows[i][7]
          });
        }
      }
    }

    return { success: true, data: eligibleTasks };
  } catch (err) {
    return { success: false, message: err.message, data: [] };
  }
}

function submitKlaimSPJ(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('KLAIM_SPJ');
    var sheetSPJ = ss.getSheetByName('SPJ');
    var sheetSJ = ss.getSheetByName('SURAT_JALAN');

    var taskId = (payload.spjId || '').toString().trim();
    var validTask = false;

    if (taskId.indexOf('SJ-') === 0) {
      if (!sheetSJ) {
        return { success: false, message: 'Database SURAT_JALAN tidak ditemukan.' };
      }
      var sjRows = sheetSJ.getDataRange().getDisplayValues();
      for (var j = 1; j < sjRows.length; j++) {
        if (sjRows[j][0] === taskId) {
          if (sjRows[j][2] !== payload.userId) {
            return { success: false, message: 'ID Surat Jalan tersebut bukan ditugaskan untuk akun Anda.' };
          }
          validTask = true;
          break;
        }
      }
    } else {
      if (!sheetSPJ) {
        return { success: false, message: 'Database SPJ tidak ditemukan.' };
      }
      var spjRows = sheetSPJ.getDataRange().getDisplayValues();
      for (var s = 1; s < spjRows.length; s++) {
        if (spjRows[s][0] === taskId) {
          if (spjRows[s][1] !== payload.userId) {
            return { success: false, message: 'ID SPJ tersebut bukan milik akun Anda.' };
          }
          if (spjRows[s][8] !== 'Approved') {
            return { success: false, message: 'Klaim ditolak: SPJ ' + taskId + ' belum disetujui Admin (Status: ' + spjRows[s][8] + ').' };
          }
          validTask = true;
          break;
        }
      }
    }

    if (!validTask) {
      return { success: false, message: 'ID Surat Jalan / SPJ (' + taskId + ') tidak valid atau belum disetujui.' };
    }

    var now = new Date();
    var dateCompact = Utilities.formatDate(now, 'Asia/Jakarta', 'yyyyMMdd');

    var newId = getNextSequentialId(sheet, 'KLM-' + dateCompact + '-', 0);
    sheet.appendRow([
      newId, taskId, payload.userId, payload.nama, payload.kategori,
      payload.nominal, '-', payload.keterangan || '-', 'Pending'
    ]);
    var insertedRow = sheet.getLastRow();
    SpreadsheetApp.flush();

    var photoUrl = uploadBase64ImageFast(
      'Petir_Struk_SPJ',
      'STRUK_' + dateCompact + '_' + payload.userId + '.jpg',
      payload.strukBase64
    );
    if (photoUrl && photoUrl !== '-') {
      sheet.getRange(insertedRow, 7).setValue(photoUrl);
      SpreadsheetApp.flush();
    }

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
 * 3. Modul Surat Perintah Lembur (SPL) Staff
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
 * 4. Modul Buku Tamu Digital (Security) - Database-First Write
 */
function submitBukuTamu(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('BUKU_TAMU');
    var now = new Date();
    var fullTimeStr = Utilities.formatDate(now, 'Asia/Jakarta', 'dd/MM/yyyy HH:mm:ss');
    var dateCompact = Utilities.formatDate(now, 'Asia/Jakarta', 'yyyyMMdd');

    var newId = getNextSequentialId(sheet, 'TMU-' + dateCompact + '-', 0);
    sheet.appendRow([
      newId, payload.namaTamu, payload.instansi, payload.bertemuDengan,
      payload.noPolisi || '-', fullTimeStr, '', '-', 'Aktif'
    ]);
    var insertedRow = sheet.getLastRow();
    SpreadsheetApp.flush();

    var photoUrl = uploadBase64ImageFast(
      'Petir_Buku_Tamu',
      'TAMU_' + dateCompact + '_' + payload.namaTamu.replace(/\s+/g, '_') + '.jpg',
      payload.fotoBase64
    );
    if (photoUrl && photoUrl !== '-') {
      sheet.getRange(insertedRow, 8).setValue(photoUrl);
      SpreadsheetApp.flush();
    }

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
 * 5. Modul Titik Checkpoint (Patroli Security & Rute Perjalanan Driver) - Database-First Write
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

    var newId = getNextSequentialId(sheet, 'CHK-' + dateCompact + '-', 0);
    sheet.appendRow([
      newId, payload.userId, payload.nama, payload.role,
      fullTimeStr, latTextToSave, longTextToSave, lokasiWilayah,
      '-', payload.catatan || '-'
    ]);
    var insertedRow = sheet.getLastRow();
    SpreadsheetApp.flush();

    var photoUrl = uploadBase64ImageFast(
      'Petir_Checkpoint_Photos',
      'CHK_' + payload.userId + '_' + dateCompact + '.jpg',
      payload.photoBase64
    );
    if (photoUrl && photoUrl !== '-') {
      sheet.getRange(insertedRow, 9).setValue(photoUrl);
      SpreadsheetApp.flush();
    }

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
 * 6. Modul Tukar / Ganti Shift Security (3-Pihak: Pemohon -> Rekan Pengganti -> Approval HRD)
 */
function ensureTukarShiftSheet(ss) {
  var sheet = ss.getSheetByName('TUKAR_SHIFT');
  if (!sheet) {
    var headers = [
      'ID_Tukar', 'Tanggal_Diajukan', 'Jenis_Pengajuan', 'ID_Pemohon', 'Nama_Pemohon',
      'ID_Pengganti', 'Nama_Pengganti', 'Tanggal_Shift', 'Shift_Pemohon', 'Shift_Pengganti',
      'Alasan', 'Status_Rekan', 'Status_HRD', 'Updated_At'
    ];
    sheet = ss.insertSheet('TUKAR_SHIFT');
    sheet.appendRow(headers);
    var headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange.setBackground('#0d6b88');
    headerRange.setFontColor('#ffffff');
    headerRange.setFontWeight('bold');
    headerRange.setFontFamily('Arial');
    headerRange.setHorizontalAlignment('center');
    sheet.setFrozenRows(1);
    SpreadsheetApp.flush();
  }
  return sheet;
}

function getSecurityPeersList(excludeUserId) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetUsers = ss.getSheetByName('USERS');
    var sheetShifts = ss.getSheetByName('SHIFTS');
    if (!sheetUsers) return { success: true, peers: [], shifts: [] };

    var uRows = sheetUsers.getDataRange().getDisplayValues();
    var peers = [];
    for (var i = 1; i < uRows.length; i++) {
      if (uRows[i][0] && uRows[i][4] === 'Security' && uRows[i][7] === 'Aktif') {
        if (!excludeUserId || uRows[i][0] !== excludeUserId) {
          peers.push({
            idUser: uRows[i][0],
            nama: uRows[i][3],
            jabatan: uRows[i][5]
          });
        }
      }
    }

    var shifts = [];
    if (sheetShifts) {
      var sRows = sheetShifts.getDataRange().getDisplayValues();
      for (var s = 1; s < sRows.length; s++) {
        if (sRows[s][0] && (sRows[s][2] === 'Security' || sRows[s][2] === 'All')) {
          shifts.push({
            idShift: sRows[s][0],
            namaShift: sRows[s][1],
            jamMasuk: sRows[s][3],
            jamKeluar: sRows[s][4]
          });
        }
      }
    }

    return { success: true, peers: peers, shifts: shifts };
  } catch (err) {
    return { success: false, message: err.message, peers: [], shifts: [] };
  }
}

function submitTukarShift(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ensureTukarShiftSheet(ss);
    var sheetUsers = ss.getSheetByName('USERS');

    var pemohonId = (payload.userId || '').toString().trim();
    var penggantiId = (payload.penggantiId || '').toString().trim();
    var jenis = (payload.jenisPengajuan || 'Tukar Shift (Swap)').toString().trim();
    var tanggalShiftIndo = convertIsoDateToIndo(payload.tanggalShift);
    var shiftPemohon = (payload.shiftPemohon || '').toString().trim();
    var shiftPengganti = (payload.shiftPengganti || 'Off Duty / Libur').toString().trim();
    var alasan = (payload.alasan || '').toString().trim();

    if (!pemohonId || !penggantiId || !tanggalShiftIndo || !shiftPemohon || !alasan) {
      return { success: false, message: 'Rekan pengganti, tanggal shift, jadwal shift, dan alasan wajib diisi lengkap.' };
    }
    if (pemohonId === penggantiId) {
      return { success: false, message: 'Rekan pengganti tidak boleh sama dengan akun Anda sendiri.' };
    }

    var namaPemohon = payload.namaPemohon || '';
    var namaPengganti = '';
    if (sheetUsers) {
      var uRows = sheetUsers.getDataRange().getDisplayValues();
      for (var u = 1; u < uRows.length; u++) {
        if (uRows[u][0] === pemohonId) namaPemohon = uRows[u][3];
        if (uRows[u][0] === penggantiId) namaPengganti = uRows[u][3];
      }
    }

    var now = new Date();
    var dateCompact = Utilities.formatDate(now, 'Asia/Jakarta', 'yyyyMMdd');
    var nowStr = Utilities.formatDate(now, 'Asia/Jakarta', 'dd/MM/yyyy HH:mm:ss');
    var newId = getNextSequentialId(sheet, 'TSF-' + dateCompact + '-', 0);

    sheet.appendRow([
      newId, nowStr, jenis, pemohonId, namaPemohon,
      penggantiId, namaPengganti, tanggalShiftIndo, shiftPemohon, shiftPengganti,
      alasan, 'Menunggu Rekan', 'Menunggu Rekan', nowStr
    ]);
    SpreadsheetApp.flush();

    return {
      success: true,
      message: 'Pengajuan berhasil dikirim (' + newId + ')! Menunggu konfirmasi dari ' + (namaPengganti || 'rekan Security') + '.'
    };
  } catch (err) {
    return { success: false, message: 'Gagal mengajukan tukar shift: ' + err.message };
  }
}

function respondTukarShiftPeer(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ensureTukarShiftSheet(ss);

    var idTukar = (payload.idTukar || '').toString().trim();
    var userId = (payload.userId || '').toString().trim();
    var action = (payload.action || '').toString().trim();

    var rows = sheet.getDataRange().getDisplayValues();
    var nowStr = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'dd/MM/yyyy HH:mm:ss');

    for (var i = 1; i < rows.length; i++) {
      if (rows[i][0] === idTukar) {
        if (rows[i][5] !== userId) {
          return { success: false, message: 'Anda tidak berwenang merespons pengajuan ini.' };
        }
        if (rows[i][11] !== 'Menunggu Rekan') {
          return { success: false, message: 'Permintaan ini sudah Anda respons sebelumnya.' };
        }

        if (action === 'Setuju') {
          sheet.getRange(i + 1, 12).setValue('Disetujui Rekan');
          sheet.getRange(i + 1, 13).setValue('Pending HRD');
          sheet.getRange(i + 1, 14).setValue(nowStr);
          SpreadsheetApp.flush();
          return { success: true, message: 'Konfirmasi diterima! Pengajuan diteruskan ke HRD untuk approval final.' };
        } else {
          sheet.getRange(i + 1, 12).setValue('Ditolak Rekan');
          sheet.getRange(i + 1, 13).setValue('Rejected');
          sheet.getRange(i + 1, 14).setValue(nowStr);
          SpreadsheetApp.flush();
          return { success: true, message: 'Permintaan tukar/ganti shift telah ditolak.' };
        }
      }
    }
    return { success: false, message: 'ID Pengajuan tidak ditemukan.' };
  } catch (err) {
    return { success: false, message: 'Gagal memproses konfirmasi rekan: ' + err.message };
  }
}

function getTukarShiftList(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ensureTukarShiftSheet(ss);

    var userId = (payload && payload.userId) ? payload.userId.toString().trim() : '';
    var role = (payload && payload.role) ? payload.role.toString().trim() : 'Security';

    var rows = sheet.getDataRange().getDisplayValues();
    var list = [];
    for (var i = rows.length - 1; i >= 1; i--) {
      if (!rows[i][0]) continue;
      if (role === 'Super Admin' || rows[i][3] === userId || rows[i][5] === userId) {
        list.push({
          idTukar: rows[i][0],
          tanggalDiajukan: rows[i][1],
          jenisPengajuan: rows[i][2],
          idPemohon: rows[i][3],
          namaPemohon: rows[i][4],
          idPengganti: rows[i][5],
          namaPengganti: rows[i][6],
          tanggalShift: rows[i][7],
          shiftPemohon: rows[i][8],
          shiftPengganti: rows[i][9],
          alasan: rows[i][10],
          statusRekan: rows[i][11],
          statusHRD: rows[i][12],
          updatedAt: rows[i][13]
        });
      }
    }
    return { success: true, data: list };
  } catch (err) {
    return { success: false, message: err.message, data: [] };
  }
}

function updateTukarShiftHRDStatus(idTukar, status) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ensureTukarShiftSheet(ss);
    var rows = sheet.getDataRange().getDisplayValues();
    var nowStr = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'dd/MM/yyyy HH:mm:ss');

    for (var i = 1; i < rows.length; i++) {
      if (rows[i][0] === idTukar) {
        sheet.getRange(i + 1, 13).setValue(status);
        sheet.getRange(i + 1, 14).setValue(nowStr);
        SpreadsheetApp.flush();
        return {
          success: true,
          message: status === 'Approved'
            ? 'Tukar / Ganti Shift disetujui HRD! Sistem presensi otomatis menyesuaikan jadwal pengganti.'
            : 'Pengajuan Tukar / Ganti Shift ditolak HRD.'
        };
      }
    }
    return { success: false, message: 'ID Tukar Shift tidak ditemukan.' };
  } catch (err) {
    return { success: false, message: 'Gagal memperbarui status HRD: ' + err.message };
  }
}

/**
 * 7. Tabel Rekap & Reimbursement Bulanan Seluruh Karyawan Internal PT. Petir
 *    (Mengecualikan Akun Rekanan / Client View)
 */
function getAllEmployeesMonthlyRecap(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetUsers = ss.getSheetByName('USERS');
    var sheetAbsensi = ss.getSheetByName('ABSENSI');
    var sheetIzin = ss.getSheetByName('PERIZINAN');
    var sheetLembur = ss.getSheetByName('LEMBUR');
    var sheetSPJ = ss.getSheetByName('SPJ');
    var sheetKlaim = ss.getSheetByName('KLAIM_SPJ');

    if (!sheetUsers) {
      return { success: false, message: 'Database USERS tidak ditemukan.' };
    }

    var month = (payload && payload.month) ? ('0' + payload.month).slice(-2) : Utilities.formatDate(new Date(), 'Asia/Jakarta', 'MM');
    var year = (payload && payload.year) ? payload.year.toString().trim() : Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy');

    var monthNames = {
      '01': 'Januari', '02': 'Februari', '03': 'Maret', '04': 'April',
      '05': 'Mei', '06': 'Juni', '07': 'Juli', '08': 'Agustus',
      '09': 'September', '10': 'Oktober', '11': 'November', '12': 'Desember'
    };

    var uRows = sheetUsers.getDataRange().getDisplayValues();
    var empMap = {};
    var records = [];

    for (var u = 1; u < uRows.length; u++) {
      var uid = (uRows[u][0] || '').trim();
      var uRole = (uRows[u][4] || '').trim();
      var uStatus = (uRows[u][7] || '').trim();

      if (!uid || uStatus !== 'Aktif' || uRole === 'Rekanan') continue;

      var rec = {
        idUser: uid,
        nama: uRows[u][3] || '-',
        role: uRole || 'Staff',
        jabatan: uRows[u][5] || '-',
        sisaCuti: parseInt(uRows[u][6], 10) || 0,
        hariHadir: 0,
        kaliTerlambat: 0,
        hariIzin: 0,
        totalJamLembur: 0,
        jumlahSPL: 0,
        totalJarakSPJ: 0,
        jumlahSPJ: 0,
        totalNominalKlaim: 0,
        jumlahKlaimApproved: 0,
        details: []
      };
      empMap[uid] = rec;
      records.push(rec);
    }

    // 1. Hitung Kehadiran & Keterlambatan (ABSENSI)
    if (sheetAbsensi) {
      var aRows = sheetAbsensi.getDataRange().getDisplayValues();
      for (var a = 1; a < aRows.length; a++) {
        var aUid = (aRows[a][1] || '').trim();
        if (!empMap[aUid]) continue;
        var baseTime = aRows[a][4] || aRows[a][5];
        if (isDateInMonthYear(baseTime, month, year)) {
          empMap[aUid].hariHadir++;
          if (aRows[a][12] && aRows[a][12].indexOf('Terlambat') !== -1) {
            empMap[aUid].kaliTerlambat++;
          }
        }
      }
    }

    // 2. Hitung Izin / Cuti Approved (PERIZINAN)
    if (sheetIzin) {
      var iRows = sheetIzin.getDataRange().getDisplayValues();
      for (var iz = 1; iz < iRows.length; iz++) {
        var izUid = (iRows[iz][1] || '').trim();
        if (!empMap[izUid] || iRows[iz][7] !== 'Approved') continue;
        if (isDateInMonthYear(iRows[iz][4], month, year) || isDateInMonthYear(iRows[iz][5], month, year)) {
          var dCount = calculateWorkingDays(iRows[iz][4], iRows[iz][5]);
          empMap[izUid].hariIzin += dCount;
          empMap[izUid].details.push({
            judul: iRows[iz][3] + ' (' + iRows[iz][0] + ')',
            nilai: dCount + ' Hari',
            keterangan: iRows[iz][4] + ' s/d ' + iRows[iz][5] + ' — ' + (iRows[iz][6] || '-')
          });
        }
      }
    }

    // 3. Hitung Lembur SPL Approved (LEMBUR)
    if (sheetLembur) {
      var lRows = sheetLembur.getDataRange().getDisplayValues();
      for (var l = 1; l < lRows.length; l++) {
        var lUid = (lRows[l][1] || '').trim();
        if (!empMap[lUid] || lRows[l][8] !== 'Approved') continue;
        if (isDateInMonthYear(lRows[l][3], month, year)) {
          var jam = parseFloat(lRows[l][6]) || 0;
          empMap[lUid].totalJamLembur = Math.round((empMap[lUid].totalJamLembur + jam) * 10) / 10;
          empMap[lUid].jumlahSPL++;
          empMap[lUid].details.push({
            judul: 'Lembur SPL (' + lRows[l][0] + ')',
            nilai: jam + ' Jam',
            keterangan: lRows[l][3] + ' (' + lRows[l][4] + '-' + lRows[l][5] + ') — ' + (lRows[l][7] || '-')
          });
        }
      }
    }

    // 4. Hitung SPJ Perjalanan Dinas Approved (SPJ)
    var spjDateLookup = {};
    if (sheetSPJ) {
      var sRows = sheetSPJ.getDataRange().getDisplayValues();
      for (var s = 1; s < sRows.length; s++) {
        if (sRows[s][0]) spjDateLookup[sRows[s][0]] = sRows[s][6];
        var sUid = (sRows[s][1] || '').trim();
        if (!empMap[sUid] || sRows[s][8] !== 'Approved') continue;
        if (isDateInMonthYear(sRows[s][6], month, year)) {
          var km = parseFloat(sRows[s][5]) || 0;
          empMap[sUid].totalJarakSPJ += km;
          empMap[sUid].jumlahSPJ++;
          empMap[sUid].details.push({
            judul: 'SPJ Dinas (' + sRows[s][0] + ')',
            nilai: km + ' KM',
            keterangan: sRows[s][3] + ' ➔ ' + sRows[s][4] + ' (' + sRows[s][6] + ')'
          });
        }
      }
    }

    // 5. Hitung Reimbursement / Klaim SPJ Approved (KLAIM_SPJ)
    if (sheetKlaim) {
      var kRows = sheetKlaim.getDataRange().getDisplayValues();
      var compactPrefix = 'KLM-' + year + month;
      for (var k = 1; k < kRows.length; k++) {
        var kUid = (kRows[k][2] || '').trim();
        if (!empMap[kUid] || kRows[k][8] !== 'Approved') continue;
        var kId = kRows[k][0] || '';
        var refDate = spjDateLookup[kRows[k][1]] || '';
        if (kId.indexOf(compactPrefix) === 0 || isDateInMonthYear(refDate, month, year)) {
          var nom = parseFloat((kRows[k][5] || '0').toString().replace(/[^0-9.-]/g, '')) || 0;
          empMap[kUid].totalNominalKlaim += Math.round(nom);
          empMap[kUid].jumlahKlaimApproved++;
          empMap[kUid].details.push({
            judul: 'Reimbursement ' + kRows[k][4] + ' (' + kId + ')',
            nilai: 'Rp ' + Math.round(nom).toLocaleString('id-ID'),
            keterangan: 'Ref: ' + kRows[k][1] + ' — ' + (kRows[k][7] || '-')
          });
        }
      }
    }

    return {
      success: true,
      month: month,
      year: year,
      periodeLabel: (monthNames[month] || month) + ' ' + year,
      records: records
    };
  } catch (err) {
    return { success: false, message: 'Gagal memuat tabel Rekap & Reimbursement: ' + err.message };
  }
}
