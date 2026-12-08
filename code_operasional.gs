/**
 * ============================================================================
 * MODUL BACKEND (2/8): SPJ DINAS, KLAIM SPJ, LEMBUR SPL, BUKU TAMU,
 *                     CHECKPOINT (DATABASE-FIRST) & TUKAR SHIFT SECURITY
 * File: code_operasional.gs
 * ============================================================================
 */

/**
 * 1. Pengajuan SPJ Dinas (>150 KM)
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
 * 2. Modul Klaim Biaya SPJ (Driver) - Validasi Silang SPJ Approved & Rekap Total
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

    // Database-First Write
    var newId = getNextSequentialId(sheet, 'KLM-' + dateCompact + '-', 0);
    sheet.appendRow([
      newId, payload.spjId, payload.userId, payload.nama, payload.kategori,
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

    // Langkah 1: Tulis data checkpoint ke Google Sheets terlebih dahulu
    var newId = getNextSequentialId(sheet, 'CHK-' + dateCompact + '-', 0);
    sheet.appendRow([
      newId, payload.userId, payload.nama, payload.role,
      fullTimeStr, latTextToSave, longTextToSave, lokasiWilayah,
      '-', payload.catatan || '-'
    ]);
    var insertedRow = sheet.getLastRow();
    SpreadsheetApp.flush();

    // Langkah 2: Unggah foto bukti ke Google Drive lalu perbarui kolom Foto_Bukti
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
