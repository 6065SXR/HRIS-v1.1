/**
 * ============================================================================
 * MODUL BACKEND (6/6): ANALITIK KEDISIPLINAN & REKOMENDASI BONUS KERAJINAN
 * File: code_analitik.gs
 * Fungsi: Perbandingan Divisi, Akumulasi Jam & Menit Terlambat, Kandidat
 *         Zero Late (Bonus Kerajinan) & Early Warning System (>= 3x Telat)
 * ============================================================================
 */

function getDisciplineAnalyticsReport(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetUsers = ss.getSheetByName('USERS');
    var sheetAbsensi = ss.getSheetByName('ABSENSI');
    var sheetIzin = ss.getSheetByName('PERIZINAN');
    var sheetLembur = ss.getSheetByName('LEMBUR');

    var month = (payload && payload.month) ? ('0' + payload.month).slice(-2) : Utilities.formatDate(new Date(), 'Asia/Jakarta', 'MM');
    var year = (payload && payload.year) ? payload.year.toString().trim() : Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy');

    var monthNames = {
      '01': 'Januari', '02': 'Februari', '03': 'Maret', '04': 'April',
      '05': 'Mei', '06': 'Juni', '07': 'Juli', '08': 'Agustus',
      '09': 'September', '10': 'Oktober', '11': 'November', '12': 'Desember'
    };

    if (!sheetUsers) {
      return { success: false, message: 'Database USERS tidak ditemukan.' };
    }

    // 1. Peta Karyawan Aktif
    var uRows = sheetUsers.getDataRange().getDisplayValues();
    var empMap = {};
    var activeEmployees = [];

    for (var u = 1; u < uRows.length; u++) {
      if (uRows[u][0] && uRows[u][7] === 'Aktif') {
        var empObj = {
          idUser: uRows[u][0],
          nama: uRows[u][3],
          role: uRows[u][4],
          jabatan: uRows[u][5],
          hariHadir: 0,
          kaliTerlambat: 0,
          totalMenitTerlambat: 0,
          totalDurasiTelatText: '0 Menit',
          hariIzin: 0,
          jamLembur: 0
        };
        empMap[empObj.idUser] = empObj;
        activeEmployees.push(empObj);
      }
    }

    // 2. Hitung Kehadiran & Akumulasi Menit/Jam Keterlambatan dari ABSENSI
    if (sheetAbsensi) {
      var aRows = sheetAbsensi.getDataRange().getDisplayValues();
      for (var a = 1; a < aRows.length; a++) {
        var uid = aRows[a][1];
        if (!empMap[uid]) continue;
        var baseTime = aRows[a][4] || aRows[a][5];
        if (isDateInMonthYear(baseTime, month, year)) {
          empMap[uid].hariHadir++;
          var statusHadir = aRows[a][12] || '';
          if (statusHadir.indexOf('Terlambat') !== -1) {
            empMap[uid].kaliTerlambat++;
            empMap[uid].totalMenitTerlambat += parseLateMinutesFromStatus(statusHadir);
          }
        }
      }
    }

    // 3. Hitung Hari Izin/Cuti Approved
    if (sheetIzin) {
      var iRows = sheetIzin.getDataRange().getDisplayValues();
      for (var iz = 1; iz < iRows.length; iz++) {
        var iUid = iRows[iz][1];
        if (empMap[iUid] && iRows[iz][7] === 'Approved') {
          if (isDateInMonthYear(iRows[iz][4], month, year) || isDateInMonthYear(iRows[iz][5], month, year)) {
            empMap[iUid].hariIzin += calculateWorkingDays(iRows[iz][4], iRows[iz][5]);
          }
        }
      }
    }

    // 4. Hitung Jam Lembur Approved
    if (sheetLembur) {
      var lRows = sheetLembur.getDataRange().getDisplayValues();
      for (var lm = 1; lm < lRows.length; lm++) {
        var lUid = lRows[lm][1];
        if (empMap[lUid] && lRows[lm][8] === 'Approved') {
          if (isDateInMonthYear(lRows[lm][3], month, year)) {
            empMap[lUid].jamLembur += parseFloat(lRows[lm][6]) || 0;
          }
        }
      }
    }

    // 5. Susun Agregasi Per Divisi, Kandidat Bonus Kerajinan (Zero Late) & Early Warning
    var divisions = ['Driver', 'Security', 'Staff', 'Super Admin'];
    var divisionStats = {};
    for (var d = 0; d < divisions.length; d++) {
      divisionStats[divisions[d]] = {
        role: divisions[d],
        totalKaryawan: 0,
        totalHadir: 0,
        totalTerlambat: 0,
        totalMenitTelat: 0,
        totalDurasiTelatText: '0 Menit',
        zeroLateCount: 0,
        earlyWarningCount: 0
      };
    }

    var zeroLateList = [];
    var earlyWarningList = [];
    var totalAllHadir = 0;
    var totalAllLateCount = 0;
    var totalAllLateMinutes = 0;

    for (var e = 0; e < activeEmployees.length; e++) {
      var emp = activeEmployees[e];
      emp.totalDurasiTelatText = formatLateDuration(emp.totalMenitTerlambat);
      emp.jamLembur = Math.round(emp.jamLembur * 10) / 10;

      totalAllHadir += emp.hariHadir;
      totalAllLateCount += emp.kaliTerlambat;
      totalAllLateMinutes += emp.totalMenitTerlambat;

      var divObj = divisionStats[emp.role];
      if (divObj) {
        divObj.totalKaryawan++;
        divObj.totalHadir += emp.hariHadir;
        divObj.totalTerlambat += emp.kaliTerlambat;
        divObj.totalMenitTelat += emp.totalMenitTerlambat;
      }

      if (emp.hariHadir > 0 && emp.kaliTerlambat === 0) {
        zeroLateList.push(emp);
        if (divObj) divObj.zeroLateCount++;
      }

      if (emp.kaliTerlambat >= 3) {
        earlyWarningList.push(emp);
        if (divObj) divObj.earlyWarningCount++;
      }
    }

    var divisionList = [];
    for (var dv = 0; dv < divisions.length; dv++) {
      var itemDiv = divisionStats[divisions[dv]];
      if (itemDiv.totalKaryawan > 0) {
        itemDiv.totalDurasiTelatText = formatLateDuration(itemDiv.totalMenitTelat);
        itemDiv.avgHadir = Math.round((itemDiv.totalHadir / itemDiv.totalKaryawan) * 10) / 10;
        divisionList.push(itemDiv);
      }
    }

    // Urutkan Zero Late berdasarkan kehadiran terbanyak
    zeroLateList.sort(function(a, b) {
      if (b.hariHadir !== a.hariHadir) return b.hariHadir - a.hariHadir;
      return b.jamLembur - a.jamLembur;
    });

    // Urutkan Early Warning berdasarkan frekuensi & menit telat terbanyak
    earlyWarningList.sort(function(a, b) {
      if (b.kaliTerlambat !== a.kaliTerlambat) return b.kaliTerlambat - a.kaliTerlambat;
      return b.totalMenitTerlambat - a.totalMenitTerlambat;
    });

    // Urutkan Rekap Seluruh Karyawan
    var allEmployeesSorted = activeEmployees.slice().sort(function(a, b) {
      if (b.kaliTerlambat !== a.kaliTerlambat) return b.kaliTerlambat - a.kaliTerlambat;
      if (b.totalMenitTerlambat !== a.totalMenitTerlambat) return b.totalMenitTerlambat - a.totalMenitTerlambat;
      return b.hariHadir - a.hariHadir;
    });

    return {
      success: true,
      periodeLabel: (monthNames[month] || month) + ' ' + year,
      summary: {
        totalKaryawanAktif: activeEmployees.length,
        totalHadir: totalAllHadir,
        totalTerlambat: totalAllLateCount,
        totalDurasiTelatText: formatLateDuration(totalAllLateMinutes),
        jumlahZeroLate: zeroLateList.length,
        jumlahEarlyWarning: earlyWarningList.length
      },
      divisions: divisionList,
      zeroLateCandidates: zeroLateList,
      earlyWarnings: earlyWarningList,
      allEmployees: allEmployeesSorted
    };
  } catch (err) {
    return { success: false, message: 'Gagal menyusun analitik kedisiplinan: ' + err.message };
  }
}
