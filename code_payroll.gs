/**
 * ============================================================================
 * MODUL BACKEND (5/5): PAYROLL & E-SLIP GAJI BULANAN KARYAWAN
 * File: code_payroll.gs
 * Fungsi: Input Gaji Satuan, Import Massal Excel, Kalkulasi PPh 21/BPJS & E-Slip
 * ============================================================================
 */

function parseRupiahNumber(val) {
  if (val === null || val === undefined || val === '') return 0;
  if (typeof val === 'number' && !isNaN(val)) return Math.round(val);
  var cleaned = val.toString().replace(/[^0-9.-]/g, '');
  var num = parseFloat(cleaned);
  return isNaN(num) ? 0 : Math.round(num);
}

/**
 * Kalkulasi Otomatis Potongan Karyawan Murni dari Gaji Pokok Sesuai Kebijakan PT. Petir & UU RI:
 * - BPJS Kesehatan (Perpres No. 64/2020): 1% dari Gaji Pokok, batas atas Rp 12.000.000
 * - BPJS Ketenagakerjaan (PP No. 46/2015 & PP No. 45/2015): JHT 2% + JP 1% dari Gaji Pokok (batas atas JP Rp 10.547.400)
 * - PPh Pasal 21 Bulanan (TER Kategori A - PP No. 58/2023 & PMK No. 168/2023) dihitung murni dari Gaji Pokok
 */
function calculateIndonesiaPayrollDeductions(gajiPokok) {
  var gp = Math.max(0, Number(gajiPokok) || 0);

  // 1. BPJS Kesehatan (1% dari Gaji Pokok, max dasar Rp 12.000.000)
  var bpjsKes = Math.round(Math.min(gp, 12000000) * 0.01);

  // 2. BPJS Ketenagakerjaan (JHT 2% + JP 1% max dasar Rp 10.547.400 dari Gaji Pokok)
  var jhtPekerja = Math.round(gp * 0.02);
  var jpPekerja = Math.round(Math.min(gp, 10547400) * 0.01);
  var bpjsTK = jhtPekerja + jpPekerja;

  // 3. PPh Pasal 21 TER Kategori A (PP 58/2023)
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

function ensureSlipGajiSheet(ss) {
  var sheetSlip = ss.getSheetByName('SLIP_GAJI');
  if (!sheetSlip) {
    var headers = [
      'ID_Slip', 'Periode_Bulan', 'Periode_Tahun', 'ID_User', 'Nama', 'Role', 'Jabatan',
      'Gaji_Pokok', 'Tunjangan_Jabatan', 'Tunjangan_Operasional', 'Upah_Lembur', 'Reimburse_SPJ', 'Bonus_Lainnya',
      'Potongan_PPh21', 'Potongan_BPJS_Kes', 'Potongan_BPJS_TK', 'Potongan_Telat_Alpa', 'Potongan_Lainnya',
      'Total_Penerimaan', 'Total_Potongan', 'Take_Home_Pay', 'Catatan_HRD', 'Status_Slip', 'Updated_At'
    ];
    sheetSlip = ss.insertSheet('SLIP_GAJI');
    sheetSlip.appendRow(headers);
    var headerRange = sheetSlip.getRange(1, 1, 1, headers.length);
    headerRange.setBackground('#0d6b88');
    headerRange.setFontColor('#ffffff');
    headerRange.setFontWeight('bold');
    headerRange.setFontFamily('Arial');
    headerRange.setHorizontalAlignment('center');
    sheetSlip.setFrozenRows(1);
    SpreadsheetApp.flush();
  }
  return sheetSlip;
}

/**
 * 1. Ambil E-Slip Gaji Karyawan per Bulan & Tahun
 */
function getEmployeePayslip(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetSlip = ensureSlipGajiSheet(ss);
    var sheetUsers = ss.getSheetByName('USERS');

    var userId = (payload && payload.userId) ? payload.userId.toString().trim() : '';
    var month = (payload && payload.month) ? ('0' + payload.month).slice(-2) : Utilities.formatDate(new Date(), 'Asia/Jakarta', 'MM');
    var year = (payload && payload.year) ? payload.year.toString().trim() : Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy');
    var requestingRole = (payload && payload.requestingRole) ? payload.requestingRole : 'Staff';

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

    if (!sheetSlip) {
      return {
        success: true,
        found: false,
        periodeLabel: (monthNames[month] || month) + ' ' + year,
        employee: empInfo,
        message: 'Tabel SLIP_GAJI belum diinisialisasi. Jalankan setupDatabase() terlebih dahulu.'
      };
    }

    var rows = sheetSlip.getDataRange().getDisplayValues();
    for (var i = rows.length - 1; i >= 1; i--) {
      var rMonth = ('0' + rows[i][1]).slice(-2);
      var rYear = rows[i][2].toString().trim();
      var rUserId = rows[i][3].toString().trim();
      var rStatus = rows[i][22] || 'Published';

      if (rUserId === userId && rMonth === month && rYear === year) {
        if (requestingRole !== 'Super Admin' && rStatus !== 'Published') {
          return {
            success: true,
            found: false,
            periodeLabel: (monthNames[month] || month) + ' ' + year,
            employee: empInfo,
            message: 'E-Slip gaji periode ' + (monthNames[month] || month) + ' ' + year + ' sedang dalam proses finalisasi HRD/Finance.'
          };
        }

        return {
          success: true,
          found: true,
          periodeLabel: (monthNames[month] || month) + ' ' + year,
          slip: {
            idSlip: rows[i][0],
            periodeBulan: rMonth,
            periodeTahun: rYear,
            idUser: rUserId,
            nama: rows[i][4] || empInfo.nama,
            role: rows[i][5] || empInfo.role,
            jabatan: rows[i][6] || empInfo.jabatan,
            gajiPokok: parseRupiahNumber(rows[i][7]),
            tunjanganJabatan: parseRupiahNumber(rows[i][8]),
            tunjanganOperasional: parseRupiahNumber(rows[i][9]),
            upahLembur: parseRupiahNumber(rows[i][10]),
            reimburseSPJ: parseRupiahNumber(rows[i][11]),
            bonusLainnya: parseRupiahNumber(rows[i][12]),
            potonganPPh21: parseRupiahNumber(rows[i][13]),
            potonganBPJSKes: parseRupiahNumber(rows[i][14]),
            potonganBPJSTK: parseRupiahNumber(rows[i][15]),
            potonganTelatAlpa: parseRupiahNumber(rows[i][16]),
            potonganLainnya: parseRupiahNumber(rows[i][17]),
            totalPenerimaan: parseRupiahNumber(rows[i][18]),
            totalPotongan: parseRupiahNumber(rows[i][19]),
            takeHomePay: parseRupiahNumber(rows[i][20]),
            catatanHRD: rows[i][21] || '-',
            statusSlip: rStatus,
            updatedAt: rows[i][23] || '-'
          }
        };
      }
    }

    return {
      success: true,
      found: false,
      periodeLabel: (monthNames[month] || month) + ' ' + year,
      employee: empInfo,
      message: 'Belum ada data E-Slip gaji yang diterbitkan untuk periode ' + (monthNames[month] || month) + ' ' + year + '.'
    };
  } catch (err) {
    return { success: false, message: 'Gagal memuat E-Slip Gaji: ' + err.message };
  }
}

/**
 * 2. Tarik Data Operasional Otomatis (Lembur SPL & Klaim SPJ Approved) untuk Bantu Input HRD
 */
function getOperationalPayrollHelper(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var userId = (payload && payload.userId) ? payload.userId.toString().trim() : '';
    var month = (payload && payload.month) ? ('0' + payload.month).slice(-2) : Utilities.formatDate(new Date(), 'Asia/Jakarta', 'MM');
    var year = (payload && payload.year) ? payload.year.toString().trim() : Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy');

    var totalJamLembur = 0;
    var sheetLembur = ss.getSheetByName('LEMBUR');
    if (sheetLembur) {
      var lRows = sheetLembur.getDataRange().getDisplayValues();
      for (var i = 1; i < lRows.length; i++) {
        if (lRows[i][1] === userId && lRows[i][8] === 'Approved') {
          if (isDateInMonthYear(lRows[i][3], month, year)) {
            totalJamLembur += parseFloat(lRows[i][6]) || 0;
          }
        }
      }
    }

    var spjDateMap = {};
    var sheetSPJ = ss.getSheetByName('SPJ');
    if (sheetSPJ) {
      var sRows = sheetSPJ.getDataRange().getDisplayValues();
      for (var s = 1; s < sRows.length; s++) {
        spjDateMap[sRows[s][0]] = sRows[s][6];
      }
    }

    var totalReimburseSPJ = 0;
    var sheetKlaim = ss.getSheetByName('KLAIM_SPJ');
    if (sheetKlaim) {
      var kRows = sheetKlaim.getDataRange().getDisplayValues();
      var compactPrefix = 'KLM-' + year + month;
      for (var k = 1; k < kRows.length; k++) {
        if (kRows[k][2] === userId && kRows[k][8] === 'Approved') {
          var idKlaimStr = kRows[k][0] || '';
          var linkedDate = spjDateMap[kRows[k][1]] || '';
          if (idKlaimStr.indexOf(compactPrefix) === 0 || isDateInMonthYear(linkedDate, month, year)) {
            totalReimburseSPJ += parseRupiahNumber(kRows[k][5]);
          }
        }
      }
    }

    return {
      success: true,
      totalJamLembur: Math.round(totalJamLembur * 10) / 10,
      totalReimburseSPJ: totalReimburseSPJ
    };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

/**
 * 3. Daftar Seluruh Slip Gaji & Template Karyawan per Periode (Khusus HRD / Super Admin)
 */
function getPayrollAdminList(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetSlip = ensureSlipGajiSheet(ss);
    var sheetUsers = ss.getSheetByName('USERS');

    var month = (payload && payload.month) ? ('0' + payload.month).slice(-2) : Utilities.formatDate(new Date(), 'Asia/Jakarta', 'MM');
    var year = (payload && payload.year) ? payload.year.toString().trim() : Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy');

    var slips = [];
    if (sheetSlip) {
      var rows = sheetSlip.getDataRange().getDisplayValues();
      for (var i = rows.length - 1; i >= 1; i--) {
        var rMonth = ('0' + rows[i][1]).slice(-2);
        var rYear = rows[i][2].toString().trim();
        if (rMonth === month && rYear === year && rows[i][0]) {
          slips.push({
            idSlip: rows[i][0],
            periodeBulan: rMonth,
            periodeTahun: rYear,
            idUser: rows[i][3],
            nama: rows[i][4],
            role: rows[i][5],
            jabatan: rows[i][6],
            gajiPokok: parseRupiahNumber(rows[i][7]),
            tunjanganJabatan: parseRupiahNumber(rows[i][8]),
            tunjanganOperasional: parseRupiahNumber(rows[i][9]),
            upahLembur: parseRupiahNumber(rows[i][10]),
            reimburseSPJ: parseRupiahNumber(rows[i][11]),
            bonusLainnya: parseRupiahNumber(rows[i][12]),
            potonganPPh21: parseRupiahNumber(rows[i][13]),
            potonganBPJSKes: parseRupiahNumber(rows[i][14]),
            potonganBPJSTK: parseRupiahNumber(rows[i][15]),
            potonganTelatAlpa: parseRupiahNumber(rows[i][16]),
            potonganLainnya: parseRupiahNumber(rows[i][17]),
            totalPenerimaan: parseRupiahNumber(rows[i][18]),
            totalPotongan: parseRupiahNumber(rows[i][19]),
            takeHomePay: parseRupiahNumber(rows[i][20]),
            catatanHRD: rows[i][21] || '-',
            statusSlip: rows[i][22] || 'Published',
            updatedAt: rows[i][23] || '-'
          });
        }
      }
    }

    var templateRows = [];
    if (sheetUsers) {
      var uRows = sheetUsers.getDataRange().getDisplayValues();
      for (var u = 1; u < uRows.length; u++) {
        if (uRows[u][0] && uRows[u][7] === 'Aktif') {
          var uid = uRows[u][0];
          var opsHelper = getOperationalPayrollHelper({ userId: uid, month: month, year: year });
          templateRows.push({
            idUser: uid,
            nama: uRows[u][3],
            role: uRows[u][4],
            jabatan: uRows[u][5],
            reimburseSPJ: opsHelper.success ? opsHelper.totalReimburseSPJ : 0,
            jamLemburApproved: opsHelper.success ? opsHelper.totalJamLembur : 0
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
    return { success: false, message: err.message, slips: [], templateEmployees: [] };
  }
}

/**
 * 4. Simpan / Perbarui Slip Gaji Satuan ke Database SLIP_GAJI
 */
function saveSinglePayslip(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetSlip = ensureSlipGajiSheet(ss);
    var sheetUsers = ss.getSheetByName('USERS');

    if (!sheetSlip) {
      return { success: false, message: 'Tabel SLIP_GAJI belum diinisialisasi. Jalankan setupDatabase() terlebih dahulu.' };
    }

    var userId = (payload.userId || '').toString().trim();
    var month = ('0' + (payload.month || '01')).slice(-2);
    var year = (payload.year || '2026').toString().trim();

    if (!userId) {
      return { success: false, message: 'Karyawan wajib dipilih.' };
    }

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

    var gPokok = parseRupiahNumber(payload.gajiPokok);
    var tJabatan = parseRupiahNumber(payload.tunjanganJabatan);
    var tOps = parseRupiahNumber(payload.tunjanganOperasional);
    var uLembur = parseRupiahNumber(payload.upahLembur);
    var rSpj = parseRupiahNumber(payload.reimburseSPJ);
    var bonus = parseRupiahNumber(payload.bonusLainnya);

    var autoDed = calculateIndonesiaPayrollDeductions(gPokok);
    var pPph = (payload.potonganPPh21 === '' || payload.potonganPPh21 === null || payload.potonganPPh21 === undefined)
      ? autoDed.pph21
      : parseRupiahNumber(payload.potonganPPh21);

    var pPph = (payload.potonganPPh21 === '' || payload.potonganPPh21 === null || payload.potonganPPh21 === undefined)
      ? autoDed.pph21
      : parseRupiahNumber(payload.potonganPPh21);
    var pBpjsKes = (payload.potonganBPJSKes === '' || payload.potonganBPJSKes === null || payload.potonganBPJSKes === undefined)
      ? autoDed.bpjsKes
      : parseRupiahNumber(payload.potonganBPJSKes);
    var pBpjsTk = (payload.potonganBPJSTK === '' || payload.potonganBPJSTK === null || payload.potonganBPJSTK === undefined)
      ? autoDed.bpjsTK
      : parseRupiahNumber(payload.potonganBPJSTK);

    var pTelat = parseRupiahNumber(payload.potonganTelatAlpa);
    var pLain = parseRupiahNumber(payload.potonganLainnya);

    var totalPenerimaan = gPokok + tJabatan + tOps + uLembur + rSpj + bonus;
    var totalPotongan = pPph + pBpjsKes + pBpjsTk + pTelat + pLain;
    var takeHomePay = Math.max(0, totalPenerimaan - totalPotongan);

    var catatan = (payload.catatanHRD || '-').toString().trim() || '-';
    var statusSlip = (payload.statusSlip === 'Draft') ? 'Draft' : 'Published';
    var nowStr = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'dd/MM/yyyy HH:mm:ss');

    var rows = sheetSlip.getDataRange().getDisplayValues();
    for (var i = 1; i < rows.length; i++) {
      var rMonth = ('0' + rows[i][1]).slice(-2);
      var rYear = rows[i][2].toString().trim();
      var rUserId = rows[i][3].toString().trim();

      if (rUserId === userId && rMonth === month && rYear === year) {
        var existingId = rows[i][0];
        sheetSlip.getRange(i + 1, 2, 1, 23).setValues([[
          "'" + month, year, userId, nama, role, jabatan,
          gPokok.toString(), tJabatan.toString(), tOps.toString(), uLembur.toString(), rSpj.toString(), bonus.toString(),
          pPph.toString(), pBpjsKes.toString(), pBpjsTk.toString(), pTelat.toString(), pLain.toString(),
          totalPenerimaan.toString(), totalPotongan.toString(), takeHomePay.toString(),
          catatan, statusSlip, nowStr
        ]]);
        SpreadsheetApp.flush();
        return {
          success: true,
          message: 'Slip gaji ' + nama + ' (' + existingId + ') periode ' + month + '/' + year + ' berhasil diperbarui!'
        };
      }
    }

    var newId = getNextSequentialId(sheetSlip, 'SLP-' + year + month + '-', 0);
    sheetSlip.appendRow([
      newId, "'" + month, year, userId, nama, role, jabatan,
      gPokok.toString(), tJabatan.toString(), tOps.toString(), uLembur.toString(), rSpj.toString(), bonus.toString(),
      pPph.toString(), pBpjsKes.toString(), pBpjsTk.toString(), pTelat.toString(), pLain.toString(),
      totalPenerimaan.toString(), totalPotongan.toString(), takeHomePay.toString(),
      catatan, statusSlip, nowStr
    ]);
    SpreadsheetApp.flush();
    return {
      success: true,
      message: 'Slip gaji ' + nama + ' (' + newId + ') periode ' + month + '/' + year + ' berhasil disimpan!'
    };
  } catch (err) {
    return { success: false, message: 'Gagal menyimpan slip gaji: ' + err.message };
  }
}

/**
 * 5. Import Massal Slip Gaji dari File Excel HRD / Finance
 * (Otomatis menghitung PPh 21 & BPJS sesuai UU RI apabila di Excel kosong / 0)
 */
function importBulkPayslips(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetSlip = ensureSlipGajiSheet(ss);
    var sheetUsers = ss.getSheetByName('USERS');

    if (!sheetSlip || !sheetUsers) {
      return { success: false, message: 'Database SLIP_GAJI atau USERS belum diinisialisasi.' };
    }

    var month = ('0' + (payload.month || '01')).slice(-2);
    var year = (payload.year || '2026').toString().trim();
    var statusSlip = (payload.statusSlip === 'Draft') ? 'Draft' : 'Published';
    var items = payload.rows || [];

    if (!items || items.length === 0) {
      return { success: false, message: 'Tidak ada baris data karyawan pada file Excel yang diunggah.' };
    }

    var uRows = sheetUsers.getDataRange().getDisplayValues();
    var userById = {};
    var userByName = {};
    for (var u = 1; u < uRows.length; u++) {
      if (uRows[u][0]) {
        var uObj = {
          idUser: uRows[u][0].trim(),
          username: (uRows[u][1] || '').trim().toLowerCase(),
          nama: (uRows[u][3] || '').trim(),
          role: (uRows[u][4] || '').trim(),
          jabatan: (uRows[u][5] || '').trim()
        };
        userById[uObj.idUser.toUpperCase()] = uObj;
        userByName[uObj.nama.toLowerCase()] = uObj;
        if (uObj.username) userByName[uObj.username] = uObj;
      }
    }

    var existingRows = sheetSlip.getDataRange().getDisplayValues();
    var existingMap = {};
    for (var e = 1; e < existingRows.length; e++) {
      var eM = ('0' + existingRows[e][1]).slice(-2);
      var eY = existingRows[e][2].toString().trim();
      var eU = existingRows[e][3].toString().trim().toUpperCase();
      if (eM === month && eY === year && eU) {
        existingMap[eU] = { rowIdx: e + 1, idSlip: existingRows[e][0] };
      }
    }

    var nowStr = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'dd/MM/yyyy HH:mm:ss');
    var importedCount = 0;
    var skippedCount = 0;

    for (var idx = 0; idx < items.length; idx++) {
      var row = items[idx];
      var rawId = (row.idUser || '').toString().trim().toUpperCase();
      var rawName = (row.nama || '').toString().trim().toLowerCase();

      var matchedUser = userById[rawId] || userByName[rawName];
      if (!matchedUser) {
        skippedCount++;
        continue;
      }

      var gPokok = parseRupiahNumber(row.gajiPokok);
      var tJabatan = parseRupiahNumber(row.tunjanganJabatan);
      var tOps = parseRupiahNumber(row.tunjanganOperasional);
      var uLembur = parseRupiahNumber(row.upahLembur);
      var rSpj = parseRupiahNumber(row.reimburseSPJ);
      var bonus = parseRupiahNumber(row.bonusLainnya);

      var pPph = parseRupiahNumber(row.potonganPPh21);
      var pBpjsKes = parseRupiahNumber(row.potonganBPJSKes);
      var pBpjsTk = parseRupiahNumber(row.potonganBPJSTK);

      // Pastikan potongan PPh 21 & BPJS otomatis terhitung murni dari Gaji Pokok bila kosong / 0
      var autoDed = calculateIndonesiaPayrollDeductions(gPokok);
      if (pPph === 0 && gPokok > 0) pPph = autoDed.pph21;
      if (pBpjsKes === 0 && gPokok > 0) pBpjsKes = autoDed.bpjsKes;
      if (pBpjsTk === 0 && gPokok > 0) pBpjsTk = autoDed.bpjsTK;

      var pTelat = parseRupiahNumber(row.potonganTelatAlpa);
      var pLain = parseRupiahNumber(row.potonganLainnya);

      var totalPenerimaan = gPokok + tJabatan + tOps + uLembur + rSpj + bonus;
      var totalPotongan = pPph + pBpjsKes + pBpjsTk + pTelat + pLain;
      var takeHomePay = Math.max(0, totalPenerimaan - totalPotongan);
      var catatan = (row.catatanHRD || '-').toString().trim() || '-';

      var uidKey = matchedUser.idUser.toUpperCase();
      if (existingMap[uidKey]) {
        sheetSlip.getRange(existingMap[uidKey].rowIdx, 2, 1, 23).setValues([[
          "'" + month, year, matchedUser.idUser, matchedUser.nama, matchedUser.role, matchedUser.jabatan,
          gPokok.toString(), tJabatan.toString(), tOps.toString(), uLembur.toString(), rSpj.toString(), bonus.toString(),
          pPph.toString(), pBpjsKes.toString(), pBpjsTk.toString(), pTelat.toString(), pLain.toString(),
          totalPenerimaan.toString(), totalPotongan.toString(), takeHomePay.toString(),
          catatan, statusSlip, nowStr
        ]]);
      } else {
        var newId = getNextSequentialId(sheetSlip, 'SLP-' + year + month + '-', 0);
        sheetSlip.appendRow([
          newId, "'" + month, year, matchedUser.idUser, matchedUser.nama, matchedUser.role, matchedUser.jabatan,
          gPokok.toString(), tJabatan.toString(), tOps.toString(), uLembur.toString(), rSpj.toString(), bonus.toString(),
          pPph.toString(), pBpjsKes.toString(), pBpjsTk.toString(), pTelat.toString(), pLain.toString(),
          totalPenerimaan.toString(), totalPotongan.toString(), takeHomePay.toString(),
          catatan, statusSlip, nowStr
        ]);
      }
      importedCount++;
    }

    SpreadsheetApp.flush();
    return {
      success: true,
      importedCount: importedCount,
      skippedCount: skippedCount,
      message: 'Import selesai! ' + importedCount + ' slip gaji berhasil disimpan (PPh 21 & BPJS otomatis terhitung)' + (skippedCount > 0 ? ' — ' + skippedCount + ' baris dilewati karena ID/Nama tidak cocok.' : '.')
    };
  } catch (err) {
    return { success: false, message: 'Gagal import Excel Payroll: ' + err.message };
  }
}

/**
 * 6. Hapus Data Slip Gaji (Khusus Super Admin)
 */
function deletePayslipRecord(idSlip) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetSlip = ss.getSheetByName('SLIP_GAJI');
    if (!sheetSlip) return { success: false, message: 'Sheet SLIP_GAJI tidak ditemukan.' };

    var rows = sheetSlip.getDataRange().getDisplayValues();
    for (var i = 1; i < rows.length; i++) {
      if (rows[i][0] === idSlip) {
        var empName = rows[i][4];
        sheetSlip.deleteRow(i + 1);
        SpreadsheetApp.flush();
        return { success: true, message: 'Slip gaji milik ' + empName + ' (' + idSlip + ') berhasil dihapus.' };
      }
    }
    return { success: false, message: 'ID Slip tidak ditemukan.' };
  } catch (err) {
    return { success: false, message: err.message };
  }
}
