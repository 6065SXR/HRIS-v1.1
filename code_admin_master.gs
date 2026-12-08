/**
 * ============================================================================
 * MODUL BACKEND (4/8): MASTER DATA SUPER ADMIN (LOKASI, KARYAWAN, REKANAN & SHIFT)
 * File: code_admin_master.gs
 * ============================================================================
 */

/**
 * 1. Daftar & CRUD Titik Lokasi Kantor Multi-Cabang PT. Petir (Geofencing GPS)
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
 * 2. Manajemen Pengguna PT. Petir & Akun Rekanan (Tambah, Edit, Import Massal, Reset Sandi & Status Akun)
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
          statusAkun: rows[i][7],
          noHp: rows[i][8] || '-',
          nikKtp: rows[i][9] || '-',
          npwp: rows[i][10] || '-',
          namaBank: rows[i][11] || '-',
          noRekening: rows[i][12] || '-',
          alamat: rows[i][13] || '-',
          kontakDarurat: rows[i][14] || '-',
          penempatanKlien: (rows[i][15] && rows[i][15] !== '-') ? rows[i][15] : 'Internal PT. Petir'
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
    var penempatanKlien = (payload.penempatanKlien || 'Internal PT. Petir').toString().trim() || 'Internal PT. Petir';

    if (!nama || !username || !role || !jabatan) {
      return { success: false, message: 'Nama lengkap, username, divisi/role, dan jabatan wajib diisi.' };
    }

    var rows = sheet.getDataRange().getDisplayValues();
    for (var c = 1; c < rows.length; c++) {
      if (rows[c][1] && rows[c][1].toLowerCase() === username.toLowerCase()) {
        if (!editId || rows[c][0] !== editId) {
          return { success: false, message: 'Username "' + username + '" sudah digunakan oleh akun lain.' };
        }
      }
    }

    if (editId) {
      for (var i = 1; i < rows.length; i++) {
        if (rows[i][0] === editId) {
          sheet.getRange(i + 1, 2).setValue(username);
          sheet.getRange(i + 1, 4, 1, 4).setValues([[nama, role, jabatan, sisaCuti.toString()]]);
          sheet.getRange(i + 1, 16).setValue(penempatanKlien);
          SpreadsheetApp.flush();
          return { success: true, message: 'Data akun "' + nama + '" (' + editId + ') berhasil diperbarui!' };
        }
      }
      return { success: false, message: 'ID Akun tidak ditemukan.' };
    } else {
      if (password.length < 6) {
        return { success: false, message: 'Password awal minimal 6 karakter.' };
      }
      var newId = getNextSequentialId(sheet, 'USR-', 0);
      sheet.appendRow([
        newId, username, password, nama, role, jabatan, sisaCuti.toString(), 'Aktif',
        '-', '-', '-', '-', '-', '-', '-', penempatanKlien
      ]);
      SpreadsheetApp.flush();
      return { success: true, message: 'Akun baru "' + nama + '" (' + newId + ') berhasil ditambahkan!' };
    }
  } catch (err) {
    return { success: false, message: 'Gagal menyimpan data akun: ' + err.message };
  }
}

/**
 * Import Massal Karyawan / Akun Rekanan dari File Excel/CSV HRD
 */
function importBulkEmployees(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('USERS');
    if (!sheet) return { success: false, message: 'Database USERS tidak ditemukan.' };

    var items = (payload && payload.rows) ? payload.rows : [];
    if (!items || items.length === 0) {
      return { success: false, message: 'Tidak ada baris data karyawan yang siap diimpor.' };
    }

    var existingRows = sheet.getDataRange().getDisplayValues();
    var existingUsernames = {};
    var maxNum = 0;

    for (var i = 1; i < existingRows.length; i++) {
      var idVal = (existingRows[i][0] || '').toString().trim();
      var unameVal = (existingRows[i][1] || '').toString().trim().toLowerCase();
      if (unameVal) existingUsernames[unameVal] = true;
      if (idVal.indexOf('USR-') === 0) {
        var numPart = parseInt(idVal.replace('USR-', ''), 10);
        if (!isNaN(numPart) && numPart > maxNum) maxNum = numPart;
      }
    }

    var validRoles = {
      'driver': 'Driver',
      'security': 'Security',
      'staff': 'Staff',
      'super admin': 'Super Admin',
      'rekanan': 'Rekanan'
    };

    var rowsToAppend = [];
    var importedCount = 0;
    var skippedCount = 0;

    for (var idx = 0; idx < items.length; idx++) {
      var r = items[idx];
      var username = (r.username || '').toString().trim();
      var password = (r.password || '').toString().trim();
      var nama = (r.nama || '').toString().trim();
      var rawRole = (r.role || 'Staff').toString().trim();
      var jabatan = (r.jabatan || '').toString().trim();
      var sisaCuti = Math.max(0, parseInt(r.sisaCuti, 10) || 12);
      var rawStatus = (r.statusAkun || 'Aktif').toString().trim();
      var penempatanKlien = (r.penempatanKlien || 'Internal PT. Petir').toString().trim() || 'Internal PT. Petir';

      if (!username || !nama || !jabatan) {
        skippedCount++;
        continue;
      }

      var unameKey = username.toLowerCase();
      if (existingUsernames[unameKey]) {
        skippedCount++;
        continue;
      }

      if (password.length < 6) {
        password = 'Petir@' + new Date().getFullYear();
      }

      var normalizedRole = validRoles[rawRole.toLowerCase()] || 'Staff';
      var normalizedStatus = (rawStatus.toLowerCase() === 'nonaktif') ? 'Nonaktif' : 'Aktif';

      maxNum++;
      var newId = 'USR-' + ('0000' + maxNum).slice(-4);
      existingUsernames[unameKey] = true;

      rowsToAppend.push([
        newId,
        username,
        password,
        nama,
        normalizedRole,
        jabatan,
        sisaCuti.toString(),
        normalizedStatus,
        '-', '-', '-', '-', '-', '-', '-', penempatanKlien
      ]);
      importedCount++;
    }

    if (rowsToAppend.length > 0) {
      var startRow = sheet.getLastRow() + 1;
      sheet.getRange(startRow, 1, rowsToAppend.length, 16).setValues(rowsToAppend);
      SpreadsheetApp.flush();
    }

    return {
      success: true,
      importedCount: importedCount,
      skippedCount: skippedCount,
      message: 'Import selesai! ' + importedCount + ' akun berhasil ditambahkan' + (skippedCount > 0 ? ' (' + skippedCount + ' baris dilewati karena duplikat/tidak lengkap).' : '.')
    };
  } catch (err) {
    return { success: false, message: 'Gagal import massal akun: ' + err.message };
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
 * 3. Master Data Shift PT. Petir (Tambah, Edit & Hapus Jadwal Shift)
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
