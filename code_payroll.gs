/**
 * ============================================================================
 * MODUL BACKEND (5/8): PAYROLL BERJENJANG (STAFF FINANCE -> MANAGER FINANCE),
 *                     UPLOAD EXCEL MASSAL, KALKULASI PPh 21 & BPJS UU RI
 * File: code_payroll.gs
 * ============================================================================
 */

function canPreviewAllPayslipsServer_(role) {
  return (
    role === 'Super Admin' ||
    role === 'Admin' ||
    role === 'Manager HR' ||
    role === 'Manager Finance' ||
    role === 'Manager Operasional' ||
    role === 'Manager Staff' ||
    role === 'Staff Finance'
  );
}

function canPublishFinalPayrollServer_(role) {
  return (role === 'Super Admin' || role === 'Admin' || role === 'Manager Finance');
}

function normalizePayrollStatusForRole_(requestedStatus, requestingRole) {
  var st = (requestedStatus || 'Draft').toString().trim();
  if (st === 'Published') {
    return canPublishFinalPayrollServer_(requestingRole) ? 'Published' : 'Verified Finance';
  }
  if (st === 'Verified Finance') {
    return 'Verified Finance';
  }
  return 'Draft';
}

function ensureSlipGajiSheet_(ss) {
  var sheet = ss.getSheetByName('SLIP_GAJI');
  if (!sheet) {
    var headers = [
      'ID_Slip', 'Periode_Bulan', 'Periode_Tahun', 'ID_User', 'Nama', 'Role', 'Jabatan',
      'Gaji_Pokok', 'Tunjangan_Jabatan', 'Tunjangan_Operasional', 'Upah_Lembur', 'Reimburse_SPJ', 'Bonus_Lainnya',
      'Potongan_PPh21', 'Potongan_BPJS_Kes', 'Potongan_BPJS_TK', 'Potongan_Telat_Alpa', 'Potongan_Lainnya',
      'Total_Penerimaan', 'Total_Potongan', 'Take_Home_Pay', 'Catatan_HRD', 'Status_Slip', 'Updated_At'
    ];
    sheet = ss.insertSheet('SLIP_GAJI');
    sheet.appendRow(headers);
    if (typeof styleHeaderRow === 'function') {
      styleHeaderRow(sheet, headers.length);
    } else {
      var headerRange = sheet.getRange(1, 1, 1, headers.length);
      headerRange.setBackground('#0d6b88');
      headerRange.setFontColor('#ffffff');
      headerRange.setFontWeight('bold');
      sheet.setFrozenRows(1);
    }
    SpreadsheetApp.flush();
  }
  return sheet;
}

function parseRupiahNumber(val) {
  if (val === null || val === undefined || val === '') return 0;
  if (typeof val === 'number') return Math.max(0, Math.round(val)) || 0;
  var cleaned = val.toString().replace(/[^0-9.-]/g, '');
  var num = parseFloat(cleaned);
  return isNaN(num) ? 0 : Math.max(0, Math.round(num));
}

function computeIndonesiaPayrollDeductionsServer_(gajiPokok) {
  var gp = Math.max(0, Number(gajiPokok) || 0);

  var dasarBpjsKes = Math.min(gp, 12000000);
  var bpjsKes = Math.round(dasarBpjsKes * 0.01);

  var jhtPekerja = Math.round(gp * 0.02);
  var dasarJp = Math.min(gp, 10547400);
  var jpPekerja = Math.round(dasarJp * 0.01);
  var bpjsTK = jhtPekerja + jpPekerja;

  var terBracketsA = [
    { max: 5400000, rate: 0 },
    { max: 5650000, rate: 0.0025 },
    { max: 5950000, rate: 0.005 },
    { max: 6300000, rate: 0.0075 },
    { max: 6750000, rate: 0.01 },
    { max: 7500000, rate: 0.0125 },
    { max: 8550000, rate: 0.015 },
    { max: 9650000, rate: 0.0175 },
    { max: 10050000, rate: 0.02 },
    { max: 10350000, rate: 0.0225 },
    { max: 10700000, rate: 0.025 },
    { max: 11050000, rate: 0.03 },
    { max: 11600000, rate: 0.035 },
    { max: 12500000, rate: 0.04 },
    { max: 13750000, rate: 0.05 },
    { max: 15100000, rate: 0.06 },
    { max: 16950000, rate: 0.07 },
    { max: 19750000, rate: 0.08 },
    { max: 24150000, rate: 0.09 },
    { max: 26450000, rate: 0.10 },
    { max: 28000000, rate: 0.11 },
    { max: 30050000, rate: 0.12 },
    { max: 32400000, rate: 0.13 },
    { max: 35400000, rate: 0.14 },
    { max: 39100000, rate: 0.15 },
    { max: 43850000, rate: 0.16 },
    { max: 47800000, rate: 0.17 },
    { max: 51400000, rate: 0.18 },
    { max: 56300000, rate: 0.19 },
    { max: 62200000, rate: 0.20 },
    { max: 68600000, rate: 0.21 },
    { max: 77500000, rate: 0.22 },
    { max: 89000000, rate: 0.23 },
    { max: 103000000, rate: 0.24 },
    { max: 125000000, rate: 0.25 },
    { max: 157000000, rate: 0.26 },
    { max: 206000000, rate: 0.27 },
    { max: 337000000, rate: 0.28 },
    { max: 454000000, rate: 0.29 },
    { max: 550000000, rate: 0.30 },
    { max: 695000000, rate: 0.31 },
    { max: 910000000, rate: 0.32 },
    { max: 1400000000, rate: 0.33 },
    { max: Infinity, rate: 0.34 }
  ];

  var terRate = 0;
  for (var i = 0; i < terBracketsA.length; i++) {
    if (gp <= terBracketsA[i].max) {
      terRate = terBracketsA[i].rate;
      break;
    }
  }
  var pph21 = Math.round(gp * terRate);

  return {
    pph21: pph21,
    bpjsKes: bpjsKes,
    bpjsTK: bpjsTK
  };
}

function getOperationalSummaryForUserMonth_(ss, userId, month, year) {
  var totalJamLembur = 0;
  var totalReimburseSPJ = 0;

  var sheetLembur = ss.getSheetByName('LEMBUR');
  if (sheetLembur) {
    var lRows = sheetLembur.getDataRange().getDisplayValues();
    for (var l = 1; l < lRows.length; l++) {
      if (lRows[l][1] === userId && lRows[l][8] === 'Approved') {
        if (isDateInMonthYear(lRows[l][3], month, year)) {
          totalJamLembur += (parseFloat(lRows[l][6]) || 0);
        }
      }
    }
  }

  var spjDateLookup = {};
  var sheetSPJ = ss.getSheetByName('SPJ');
  if (sheetSPJ) {
    var sRows = sheetSPJ.getDataRange().getDisplayValues();
    for (var s = 1; s < sRows.length; s++) {
      if (sRows[s][0]) {
        spjDateLookup[sRows[s][0]] = sRows[s][6];
      }
    }
  }

  var sheetKlaim = ss.getSheetByName('KLAIM_SPJ');
  if (sheetKlaim) {
    var kRows = sheetKlaim.getDataRange().getDisplayValues();
    var compactPrefix = 'KLM-' + year + month;
    for (var k = 1; k < kRows.length; k++) {
      if (kRows[k][2] === userId && kRows[k][8] === 'Approved') {
        var kId = kRows[k][0] || '';
        var refDate = spjDateLookup[kRows[k][1]] || '';
        if (kId.indexOf(compactPrefix) === 0 || isDateInMonthYear(refDate, month, year)) {
          totalReimburseSPJ += parseRupiahNumber(kRows[k][5]);
        }
      }
    }
  }

  return {
    totalJamLembur: Math.round(totalJamLembur * 10) / 10,
    totalReimburseSPJ: totalReimburseSPJ
  };
}

function mapSlipRowToObject_(row) {
  return {
    idSlip: row[0],
    periodeBulan: ('0' + row[1]).slice(-2),
    periodeTahun: row[2],
    idUser: row[3],
    nama: row[4],
    role: row[5],
    jabatan: row[6],
    gajiPokok: parseRupiahNumber(row[7]),
    tunjanganJabatan: parseRupiahNumber(row[8]),
    tunjanganOperasional: parseRupiahNumber(row[9]),
    upahLembur: parseRupiahNumber(row[10]),
    reimburseSPJ: parseRupiahNumber(row[11]),
    bonusLainnya: parseRupiahNumber(row[12]),
    potonganPPh21: parseRupiahNumber(row[13]),
    potonganBPJSKes: parseRupiahNumber(row[14]),
    potonganBPJSTK: parseRupiahNumber(row[15]),
    potonganTelatAlpa: parseRupiahNumber(row[16]),
    potonganLainnya: parseRupiahNumber(row[17]),
    totalPenerimaan: parseRupiahNumber(row[18]),
    totalPotongan: parseRupiahNumber(row[19]),
    takeHomePay: parseRupiahNumber(row[20]),
    catatanHRD: row[21] || '-',
    statusSlip: row[22] || 'Published',
    updatedAt: row[23] || '-'
  };
}

/**
 * 1. Ambil E-Slip Gaji Bulanan Karyawan (Mengecualikan Akun Rekanan / Client)
 */
function getEmployeePayslip(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetSlip = ensureSlipGajiSheet_(ss);
    var sheetUsers = ss.getSheetByName('USERS');

    var userId = (payload && payload.userId) ? payload.userId.toString().trim() : '';
    var month = (payload && payload.month) ? ('0' + payload.month).slice(-2) : Utilities.formatDate(new Date(), 'Asia/Jakarta', 'MM');
    var year = (payload && payload.year) ? payload.year.toString().trim() : Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy');
    var requestingRole = (payload && payload.requestingRole) ? payload.requestingRole.toString().trim() : 'Staff';

    var monthNames = {
      '01': 'Januari', '02': 'Februari', '03': 'Maret', '04': 'April',
      '05': 'Mei', '06': 'Juni', '07': 'Juli', '08': 'Agustus',
      '09': 'September', '10': 'Oktober', '11': 'November', '12': 'Desember'
    };

    var empInfo = { idUser: userId, nama: 'Karyawan', role: 'Staff', jabatan: 'Operasional' };
    if (sheetUsers) {
      var uRows = sheetUsers.getDataRange().getDisplayValues();
      for (var u = 1; u < uRows.length; u++) {
        if (uRows[u][0] === userId) {
          empInfo.nama = uRows[u][3];
          empInfo.role = uRows[u][4];
          empInfo.jabatan = uRows[u][5];
          break;
        }
      }
    }

    if (empInfo.role === 'Rekanan') {
      return {
        success: true,
        found: false,
        periodeLabel: (monthNames[month] || month) + ' ' + year,
        employee: empInfo,
        message: 'Akun Rekanan (Client) bukan karyawan internal PT. Petir sehingga tidak memiliki E-Slip Gaji.'
      };
    }

    if (!sheetSlip) {
      return {
        success: true,
        found: false,
        periodeLabel: (monthNames[month] || month) + ' ' + year,
        employee: empInfo,
        message: 'Database SLIP_GAJI belum tersedia.'
      };
    }

    var rows = sheetSlip.getDataRange().getDisplayValues();
    for (var i = rows.length - 1; i >= 1; i--) {
      var rMonth = ('0' + rows[i][1]).slice(-2);
      var rYear = rows[i][2].toString().trim();
      var rUserId = rows[i][3].toString().trim();
      var rRole = (rows[i][5] || '').toString().trim();

      if (rUserId === userId && rMonth === month && rYear === year && rRole !== 'Rekanan') {
        var slipObj = mapSlipRowToObject_(rows[i]);
        if (!canPreviewAllPayslipsServer_(requestingRole) && slipObj.statusSlip !== 'Published') {
          return {
            success: true,
            found: false,
            periodeLabel: (monthNames[month] || month) + ' ' + year,
            employee: empInfo,
            message: 'E-Slip Gaji periode ' + (monthNames[month] || month) + ' ' + year + ' sedang dalam proses verifikasi & pengesahan Finance (' + slipObj.statusSlip + ').'
          };
        }

        return {
          success: true,
          found: true,
          periodeLabel: (monthNames[month] || month) + ' ' + year,
          employee: empInfo,
          slip: slipObj
        };
      }
    }

    return {
      success: true,
      found: false,
      periodeLabel: (monthNames[month] || month) + ' ' + year,
      employee: empInfo,
      message: 'Belum ada E-Slip Gaji yang diterbitkan untuk periode ' + (monthNames[month] || month) + ' ' + year + '.'
    };
  } catch (err) {
    return { success: false, message: 'Gagal memuat E-Slip Gaji: ' + err.message };
  }
}

/**
 * 2. Ambil Daftar Slip Gaji Terinput & Template Karyawan PT. Petir
 */
function getPayrollAdminList(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetSlip = ensureSlipGajiSheet_(ss);
    var sheetUsers = ss.getSheetByName('USERS');

    var month = (payload && payload.month) ? ('0' + payload.month).slice(-2) : Utilities.formatDate(new Date(), 'Asia/Jakarta', 'MM');
    var year = (payload && payload.year) ? payload.year.toString().trim() : Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy');

    var slips = [];
    if (sheetSlip) {
      var rows = sheetSlip.getDataRange().getDisplayValues();
      for (var i = rows.length - 1; i >= 1; i--) {
        var rMonth = ('0' + rows[i][1]).slice(-2);
        var rYear = rows[i][2].toString().trim();
        var rRole = (rows[i][5] || '').toString().trim();
        if (rMonth === month && rYear === year && rows[i][0] && rRole !== 'Rekanan') {
          slips.push(mapSlipRowToObject_(rows[i]));
        }
      }
    }

    var templateRows = [];
    if (sheetUsers) {
      var uRows = sheetUsers.getDataRange().getDisplayValues();
      for (var u = 1; u < uRows.length; u++) {
        if (uRows[u][0] && uRows[u][7] === 'Aktif' && uRows[u][4] !== 'Rekanan') {
          var uid = uRows[u][0];
          var ops = getOperationalSummaryForUserMonth_(ss, uid, month, year);
          templateRows.push({
            idUser: uid,
            nama: uRows[u][3],
            role: uRows[u][4],
            jabatan: uRows[u][5],
            reimburseSPJ: ops.totalReimburseSPJ,
            jamLemburApproved: ops.totalJamLembur
          });
        }
      }
    }

    return {
      success: true,
      slips: slips,
      templateEmployees: templateRows
    };
  } catch (err) {
    return { success: false, message: 'Gagal memuat workspace payroll: ' + err.message };
  }
}

/**
 * 3. Helper Penarik Otomatis Lembur SPL & Reimburse SPJ Approved
 */
function getOperationalPayrollHelper(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var userId = (payload && payload.userId) ? payload.userId.toString().trim() : '';
    var month = (payload && payload.month) ? ('0' + payload.month).slice(-2) : Utilities.formatDate(new Date(), 'Asia/Jakarta', 'MM');
    var year = (payload && payload.year) ? payload.year.toString().trim() : Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy');

    var ops = getOperationalSummaryForUserMonth_(ss, userId, month, year);
    return {
      success: true,
      totalReimburseSPJ: ops.totalReimburseSPJ,
      totalJamLembur: ops.totalJamLembur
    };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

/**
 * 4. Simpan / Perbarui Slip Gaji Satuan (Staff Finance -> Manager Finance)
 */
function saveSinglePayslip(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetSlip = ensureSlipGajiSheet_(ss);
    var sheetUsers = ss.getSheetByName('USERS');

    var userId = (payload.userId || '').toString().trim();
    var month = ('0' + (payload.month || '01')).slice(-2);
    var year = (payload.year || '2026').toString().trim();
    var requestingRole = (payload.requestingRole || 'Super Admin').toString().trim();
    var statusSlip = normalizePayrollStatusForRole_(payload.statusSlip, requestingRole);
    var catatanHRD = (payload.catatanHRD || '-').toString().trim() || '-';

    if (!userId) {
      return { success: false, message: 'Karyawan wajib dipilih.' };
    }

    var nama = '';
    var role = '';
    var jabatan = '';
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

    if (!nama) {
      return { success: false, message: 'Data karyawan tidak ditemukan.' };
    }

    if (role === 'Rekanan') {
      return {
        success: false,
        message: 'Ditolak: Akun Rekanan (' + nama + ') adalah PIC perusahaan klien, bukan karyawan internal PT. Petir.'
      };
    }

    var gPokok = parseRupiahNumber(payload.gajiPokok);
    var tJab = parseRupiahNumber(payload.tunjanganJabatan);
    var tOps = parseRupiahNumber(payload.tunjanganOperasional);
    var uLem = parseRupiahNumber(payload.upahLembur);
    var rSpj = parseRupiahNumber(payload.reimburseSPJ);
    var bonus = parseRupiahNumber(payload.bonusLainnya);

    var pPph = parseRupiahNumber(payload.potonganPPh21);
    var pBpjsK = parseRupiahNumber(payload.potonganBPJSKes);
    var pBpjsT = parseRupiahNumber(payload.potonganBPJSTK);
    var pTelat = parseRupiahNumber(payload.potonganTelatAlpa);
    var pLain = parseRupiahNumber(payload.potonganLainnya);

    var totalPenerimaan = gPokok + tJab + tOps + uLem + rSpj + bonus;
    var totalPotongan = pPph + pBpjsK + pBpjsT + pTelat + pLain;
    var takeHomePay = Math.max(0, totalPenerimaan - totalPotongan);
    var nowStr = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'dd/MM/yyyy HH:mm:ss');

    var rows = sheetSlip.getDataRange().getDisplayValues();
    for (var i = 1; i < rows.length; i++) {
      var rM = ('0' + rows[i][1]).slice(-2);
      var rY = rows[i][2].toString().trim();
      var rU = rows[i][3].toString().trim();
      if (rU === userId && rM === month && rY === year) {
        sheetSlip.getRange(i + 1, 5, 1, 20).setValues([[
          nama, role, jabatan,
          gPokok.toString(), tJab.toString(), tOps.toString(), uLem.toString(), rSpj.toString(), bonus.toString(),
          pPph.toString(), pBpjsK.toString(), pBpjsT.toString(), pTelat.toString(), pLain.toString(),
          totalPenerimaan.toString(), totalPotongan.toString(), takeHomePay.toString(),
          catatanHRD, statusSlip, nowStr
        ]]);
        SpreadsheetApp.flush();
        return {
          success: true,
          message: 'Slip gaji ' + nama + ' periode ' + month + '/' + year + ' berhasil diperbarui (' + statusSlip + ')!'
        };
      }
    }

    var newId = getNextSequentialId(sheetSlip, 'SLP-' + year + month + '-', 0);
    sheetSlip.appendRow([
      newId, "'" + month, year, userId, nama, role, jabatan,
      gPokok.toString(), tJab.toString(), tOps.toString(), uLem.toString(), rSpj.toString(), bonus.toString(),
      pPph.toString(), pBpjsK.toString(), pBpjsT.toString(), pTelat.toString(), pLain.toString(),
      totalPenerimaan.toString(), totalPotongan.toString(), takeHomePay.toString(),
      catatanHRD, statusSlip, nowStr
    ]);
    SpreadsheetApp.flush();

    return {
      success: true,
      message: 'Slip gaji ' + nama + ' (' + newId + ') berhasil disimpan dengan status ' + statusSlip + '!'
    };
  } catch (err) {
    return { success: false, message: 'Gagal menyimpan slip gaji: ' + err.message };
  }
}

/**
 * 5. Import Massal Slip Gaji dari File Excel/CSV Finance
 */
function importBulkPayslips(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetSlip = ensureSlipGajiSheet_(ss);
    var sheetUsers = ss.getSheetByName('USERS');

    var month = ('0' + (payload.month || '01')).slice(-2);
    var year = (payload.year || '2026').toString().trim();
    var requestingRole = (payload.requestingRole || 'Super Admin').toString().trim();
    var statusSlip = normalizePayrollStatusForRole_(payload.statusSlip, requestingRole);
    var items = (payload && payload.rows) ? payload.rows : [];

    if (!items || items.length === 0) {
      return { success: false, message: 'Tidak ada baris data payroll yang siap diimpor.' };
    }

    var userById = {};
    var userByName = {};
    if (sheetUsers) {
      var uRows = sheetUsers.getDataRange().getDisplayValues();
      for (var u = 1; u < uRows.length; u++) {
        if (uRows[u][0]) {
          var uObj = {
            idUser: uRows[u][0].trim(),
            nama: uRows[u][3].trim(),
            role: uRows[u][4].trim(),
            jabatan: uRows[u][5].trim()
          };
          userById[uObj.idUser.toUpperCase()] = uObj;
          userByName[uObj.nama.toLowerCase()] = uObj;
        }
      }
    }

    var existingRows = sheetSlip.getDataRange().getDisplayValues();
    var existingSlipRowByUser = {};
    var maxNum = 0;
    var prefix = 'SLP-' + year + month + '-';

    for (var e = 1; e < existingRows.length; e++) {
      var sid = (existingRows[e][0] || '').toString().trim();
      var eM = ('0' + existingRows[e][1]).slice(-2);
      var eY = existingRows[e][2].toString().trim();
      var eUid = existingRows[e][3].toString().trim().toUpperCase();
      if (eM === month && eY === year && eUid) {
        existingSlipRowByUser[eUid] = e + 1;
      }
      if (sid.indexOf(prefix) === 0) {
        var num = parseInt(sid.slice(prefix.length), 10);
        if (!isNaN(num) && num > maxNum) maxNum = num;
      }
    }

    var nowStr = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'dd/MM/yyyy HH:mm:ss');
    var rowsToAppend = [];
    var importedCount = 0;
    var skippedCount = 0;

    for (var idx = 0; idx < items.length; idx++) {
      var row = items[idx];
      var rawId = (row.idUser || '').toString().trim().toUpperCase();
      var rawName = (row.nama || '').toString().trim().toLowerCase();

      var matchedUser = userById[rawId] || userByName[rawName];
      if (!matchedUser || matchedUser.role === 'Rekanan') {
        skippedCount++;
        continue;
      }

      var gPokok = parseRupiahNumber(row.gajiPokok);
      var tJab = parseRupiahNumber(row.tunjanganJabatan);
      var tOps = parseRupiahNumber(row.tunjanganOperasional);
      var uLem = parseRupiahNumber(row.upahLembur);
      var rSpj = parseRupiahNumber(row.reimburseSPJ);
      var bonus = parseRupiahNumber(row.bonusLainnya);

      var pPph = parseRupiahNumber(row.potonganPPh21);
      var pBpjsK = parseRupiahNumber(row.potonganBPJSKes);
      var pBpjsT = parseRupiahNumber(row.potonganBPJSTK);

      var autoDed = computeIndonesiaPayrollDeductionsServer_(gPokok);
      if (pPph === 0 && gPokok > 0) pPph = autoDed.pph21;
      if (pBpjsK === 0 && gPokok > 0) pBpjsK = autoDed.bpjsKes;
      if (pBpjsT === 0 && gPokok > 0) pBpjsT = autoDed.bpjsTK;

      var pTelat = parseRupiahNumber(row.potonganTelatAlpa);
      var pLain = parseRupiahNumber(row.potonganLainnya);
      var catatanHRD = (row.catatanHRD || '-').toString().trim() || '-';

      var totalPenerimaan = gPokok + tJab + tOps + uLem + rSpj + bonus;
      var totalPotongan = pPph + pBpjsK + pBpjsT + pTelat + pLain;
      var takeHomePay = Math.max(0, totalPenerimaan - totalPotongan);

      var uidKey = matchedUser.idUser.toUpperCase();
      if (existingSlipRowByUser[uidKey]) {
        var rowNum = existingSlipRowByUser[uidKey];
        sheetSlip.getRange(rowNum, 5, 1, 20).setValues([[
          matchedUser.nama, matchedUser.role, matchedUser.jabatan,
          gPokok.toString(), tJab.toString(), tOps.toString(), uLem.toString(), rSpj.toString(), bonus.toString(),
          pPph.toString(), pBpjsK.toString(), pBpjsT.toString(), pTelat.toString(), pLain.toString(),
          totalPenerimaan.toString(), totalPotongan.toString(), takeHomePay.toString(),
          catatanHRD, statusSlip, nowStr
        ]]);
      } else {
        maxNum++;
        var newId = prefix + ('0000' + maxNum).slice(-4);
        rowsToAppend.push([
          newId, "'" + month, year, matchedUser.idUser, matchedUser.nama, matchedUser.role, matchedUser.jabatan,
          gPokok.toString(), tJab.toString(), tOps.toString(), uLem.toString(), rSpj.toString(), bonus.toString(),
          pPph.toString(), pBpjsK.toString(), pBpjsT.toString(), pTelat.toString(), pLain.toString(),
          totalPenerimaan.toString(), totalPotongan.toString(), takeHomePay.toString(),
          catatanHRD, statusSlip, nowStr
        ]);
      }
      importedCount++;
    }

    if (rowsToAppend.length > 0) {
      var startRow = sheetSlip.getLastRow() + 1;
      sheetSlip.getRange(startRow, 1, rowsToAppend.length, 24).setValues(rowsToAppend);
    }

    SpreadsheetApp.flush();
    return {
      success: true,
      importedCount: importedCount,
      skippedCount: skippedCount,
      message: 'Import selesai! ' + importedCount + ' slip gaji berhasil disimpan dengan status ' + statusSlip + ' (PPh 21 & BPJS otomatis terhitung)' + (skippedCount > 0 ? ' — ' + skippedCount + ' baris dilewati.' : '.')
    };
  } catch (err) {
    return { success: false, message: 'Gagal import massal payroll: ' + err.message };
  }
}

/**
 * 6. Hapus Record Slip Gaji
 */
function deletePayslipRecord(idSlip) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetSlip = ensureSlipGajiSheet_(ss);
    var rows = sheetSlip.getDataRange().getDisplayValues();
    for (var i = 1; i < rows.length; i++) {
      if (rows[i][0] === idSlip) {
        sheetSlip.deleteRow(i + 1);
        SpreadsheetApp.flush();
        return { success: true, message: 'Slip gaji ' + idSlip + ' berhasil dihapus.' };
      }
    }
    return { success: false, message: 'ID Slip Gaji tidak ditemukan.' };
  } catch (err) {
    return { success: false, message: 'Gagal menghapus slip gaji: ' + err.message };
  }
}
