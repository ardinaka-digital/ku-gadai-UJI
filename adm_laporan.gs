/**
 * ============================================================================
 * FILE          : adm_laporan.gs
 * MODULE        : Engine Generator Laporan Keuangan, Laba Rugi, & Arus Kas Real-Time
 * DEVELOPER     : ardinakadigital@gmail.com
 * UPDATED       : Tahap 1 — Satu-satunya sumber getLaporanKeuanganAkuntabel &
 *                 lengkapi kategori PENGURANGAN_MODAL + KOREKSI_SALAH_INPUT
 * ============================================================================
 */

function getExportLaporanDataFiltered(dbId, periodeType, tglAwal, tglAkhir) {
  try {
    if (!dbId || String(dbId).trim() === "") {
      return { status: "FAILED", pesan: "ID Database toko tidak ditemukan!" };
    }

    var ss = SpreadsheetApp.openById(String(dbId).trim());
    var sheetJurnal = ss.getSheetByName("Data_Keuangan");
    var sheetTrx = ss.getSheetByName("Data_Transaksi");

    // Pastikan batas kolom aman sebelum dibaca
    if (sheetJurnal && sheetJurnal.getMaxColumns() < 7) {
      sheetJurnal.insertColumnsAfter(sheetJurnal.getMaxColumns(), 7 - sheetJurnal.getMaxColumns());
    }
    if (sheetTrx && sheetTrx.getMaxColumns() < 26) {
      sheetTrx.insertColumnsAfter(sheetTrx.getMaxColumns(), 26 - sheetTrx.getMaxColumns());
    }

    var tz = (typeof getScriptTz === 'function') ? getScriptTz() : "Asia/Jakarta";
    var rangeDates = hitungRangeTanggalPeriode(periodeType, tglAwal, tglAkhir, tz);
    var dStart = rangeDates.start;
    var dEnd = rangeDates.end;

    // 1. HITUNG SALDO AWAL KAS (KUMULATIF SEBELUM TANGGAL START)
    var saldoAwalKas = 0;
    var dataJrnAll = [];
    if (sheetJurnal && sheetJurnal.getLastRow() > 1) {
      var fetchColsJrn = Math.max(sheetJurnal.getLastColumn(), 7);
      dataJrnAll = sheetJurnal.getRange(2, 1, sheetJurnal.getLastRow() - 1, fetchColsJrn).getValues();
      for (var a = 0; a < dataJrnAll.length; a++) {
        var tglA = parseDateRobust(dataJrnAll[a][1]);
        if (!tglA) continue;

        if (tglA < dStart) {
          var katA = safeVal(dataJrnAll[a][2], "").toUpperCase().trim();
          var jmlA = safeNum(dataJrnAll[a][4], 0);

          if ([
            "KAS_MASUK_MODAL",
            "PELUNASAN_POKOK",
            "PENDAPATAN_ADMIN",
            "PENDAPATAN_BUNGA",
            "KAS_PERPANJANGAN",
            "PENDAPATAN_ADENDUM",
            "KAS_MASUK_LAIN"
          ].indexOf(katA) !== -1) {
            saldoAwalKas += jmlA;
          } else if ([
            "PENYALURAN_PINJAMAN",
            "OPERASIONAL_KELUAR",
            "BEBAN_BUNGA_BANK",
            "BEBAN_BAGI_HASIL",
            "PENGURANGAN_MODAL",
            "KOREKSI_SALAH_INPUT"
          ].indexOf(katA) !== -1) {
            saldoAwalKas -= jmlA;
          }
        }
      }
    }

    // 2. OLAH DATA JURNAL TRANSAKSI DALAM PERIODE FILTER
    var listJurnalFiltered = [];
    var totalDebetPeriode = 0;
    var totalKreditPeriode = 0;

    // RINCIAN PENDAPATAN TERPISAH PERIODE INI
    var totalPendapatanBunga = 0;
    var totalPendapatanAdmin = 0;
    var totalPendapatanAdendum = 0;
    var totalKasPerpanjangan = 0;
    var totalKasMasukLain = 0;

    var totalKasMasukModal = 0;
    var totalPelunasanPokok = 0;
    var totalPencairanPinjamanKas = 0;
    var totalKasKeluarOps = 0;
    var totalPenguranganModal = 0;
    var totalKoreksiSalahInput = 0;
    var totalBebanBungaInvestorBank = 0;

    for (var i = 0; i < dataJrnAll.length; i++) {
      var row = dataJrnAll[i];
      var tglRow = parseDateRobust(row[1]);
      if (!tglRow) continue;

      if (tglRow >= dStart && tglRow <= dEnd) {
        var idJrn = safeVal(row[0], "-");
        var kat = safeVal(row[2], "").toUpperCase().trim();
        var ket = safeVal(row[3], "");
        var jml = safeNum(row[4], 0);

        if (kat === "PENDAPATAN_BUNGA") totalPendapatanBunga += jml;
        else if (kat === "PENDAPATAN_ADMIN") totalPendapatanAdmin += jml;
        else if (kat === "PENDAPATAN_ADENDUM") totalPendapatanAdendum += jml;
        else if (kat === "KAS_PERPANJANGAN") totalKasPerpanjangan += jml;
        else if (kat === "KAS_MASUK_LAIN") totalKasMasukLain += jml;
        else if (kat === "PELUNASAN_POKOK") totalPelunasanPokok += jml;
        else if (kat === "KAS_MASUK_MODAL") totalKasMasukModal += jml;
        else if (kat === "PENYALURAN_PINJAMAN") totalPencairanPinjamanKas += jml;
        else if (kat === "OPERASIONAL_KELUAR") totalKasKeluarOps += jml;
        else if (kat === "PENGURANGAN_MODAL") totalPenguranganModal += jml;
        else if (kat === "KOREKSI_SALAH_INPUT") totalKoreksiSalahInput += jml;
        else if (["BEBAN_BUNGA_BANK", "BEBAN_BAGI_HASIL"].indexOf(kat) !== -1) totalBebanBungaInvestorBank += jml;

        var posAkun = petakanPosisiDebetKredit(kat, jml);
        totalDebetPeriode += posAkun.debetVal;
        totalKreditPeriode += posAkun.kreditVal;

        listJurnalFiltered.push({
          idJurnal: idJrn,
          tglStr: formatDateSafe(tglRow, tz),
          kategori: kat,
          keterangan: ket,
          jumlah: jml,
          akunDebet: posAkun.akunDebet,
          akunKredit: posAkun.akunKredit,
          debetVal: posAkun.debetVal,
          kreditVal: posAkun.kreditVal
        });
      }
    }

    // 3. OLAH DATA PINJAMAN & PIUTANG GADAI
    var totalPenyaluranPeriode = 0;
    var totalPiutangBerjalan = 0;

    if (sheetTrx && sheetTrx.getLastRow() > 1) {
      var fetchColsTrx = Math.max(sheetTrx.getLastColumn(), 26);
      var dataTrx = sheetTrx.getRange(2, 1, sheetTrx.getLastRow() - 1, fetchColsTrx).getValues();
      for (var j = 0; j < dataTrx.length; j++) {
        var rowT = dataTrx[j];
        var tglAkad = parseDateRobust(rowT[2]);
        var plafon = safeNum(rowT[15], 0);
        var status = safeVal(rowT[21], "Aktif");

        if (tglAkad && tglAkad >= dStart && tglAkad <= dEnd) {
          totalPenyaluranPeriode += plafon;
        }
        if (status === "Aktif" && tglAkad && tglAkad <= dEnd) {
          totalPiutangBerjalan += plafon;
        }
      }
    }

    // 4. KALKULASI LABA RUGI & ARUS KAS
    var totalPendapatanBungaAdmin = totalPendapatanBunga + totalPendapatanAdmin + totalPendapatanAdendum + totalKasPerpanjangan;
    var totalPendapatanOperasional = totalPendapatanBungaAdmin + totalKasMasukLain;
    var totalBebanOperasional = totalKasKeluarOps + totalBebanBungaInvestorBank;
    var labaBersihOperasional = totalPendapatanOperasional - totalBebanOperasional;

    var penerimaanKasOperasional = totalPelunasanPokok + totalPendapatanOperasional;
    var pengeluaranKasOperasional = totalPencairanPinjamanKas + totalKasKeluarOps;
    var arusKasBersihOperasional = penerimaanKasOperasional - pengeluaranKasOperasional;

    var penerimaanKasPendanaan = totalKasMasukModal;
    var pengeluaranKasPendanaan = totalBebanBungaInvestorBank + totalPenguranganModal + totalKoreksiSalahInput;
    var arusKasBersihPendanaan = penerimaanKasPendanaan - pengeluaranKasPendanaan;

    var kenaikanPenurunanKas = arusKasBersihOperasional + arusKasBersihPendanaan;
    var saldoAkhirKas = saldoAwalKas + kenaikanPenurunanKas;
    var isBalance = (totalDebetPeriode === totalKreditPeriode);

    var namaToko = ss.getName().replace(/^db_/, '').toUpperCase();
    var strPeriode = formatDateSafe(dStart, tz) + " s/d " + formatDateSafe(dEnd, tz);

    return {
      status: "SUCCESS",
      data: {
        namaToko: namaToko,
        periodeLabel: strPeriode,
        tglCetak: formatDateSafe(new Date(), tz) + " " + Utilities.formatDate(new Date(), tz, "HH:mm"),
        summary: {
          totalPenyaluranPeriode: totalPenyaluranPeriode,
          totalPiutangBerjalan: totalPiutangBerjalan,
          totalKasMasukModal: totalKasMasukModal,
          totalPelunasanPokok: totalPelunasanPokok,

          // RINCIAN TERPISAH UNTUK LUARAN
          totalPendapatanBunga: totalPendapatanBunga,
          totalPendapatanAdmin: totalPendapatanAdmin,
          totalPendapatanAdendum: totalPendapatanAdendum,
          totalKasPerpanjangan: totalKasPerpanjangan,
          totalPendapatanBungaAdmin: totalPendapatanBungaAdmin,
          totalKasMasukLain: totalKasMasukLain,
          totalPendapatanOperasional: totalPendapatanOperasional,

          totalKasKeluarOps: totalKasKeluarOps,
          totalPenguranganModal: totalPenguranganModal,
          totalKoreksiSalahInput: totalKoreksiSalahInput,
          totalBebanBungaInvestorBank: totalBebanBungaInvestorBank,
          totalBebanOperasional: totalBebanOperasional,
          labaBersihOperasional: labaBersihOperasional,

          penerimaanKasOperasional: penerimaanKasOperasional,
          pengeluaranKasOperasional: pengeluaranKasOperasional,
          arusKasBersihOperasional: arusKasBersihOperasional,
          penerimaanKasPendanaan: penerimaanKasPendanaan,
          pengeluaranKasPendanaan: pengeluaranKasPendanaan,
          arusKasBersihPendanaan: arusKasBersihPendanaan,
          saldoAwalKas: saldoAwalKas,
          kenaikanPenurunanKas: kenaikanPenurunanKas,
          saldoAkhirKas: saldoAkhirKas,
          saldoKasBersih: saldoAkhirKas,
          totalDebetPeriode: totalDebetPeriode,
          totalKreditPeriode: totalKreditPeriode,
          isBalance: isBalance,
          statusBalance: isBalance ? "BALANCE OK" : "UNBALANCED"
        },
        jurnal: listJurnalFiltered.reverse()
      }
    };

  } catch (err) {
    Logger.log("Error getExportLaporanDataFiltered: " + err.toString());
    return { status: "FAILED", pesan: "Gagal menyusun laporan: " + err.toString() };
  }
}

function getLaporanKeuanganAkuntabel(dbId, periodeType, tglAwal, tglAkhir) {
  var res = getExportLaporanDataFiltered(dbId, periodeType || 'BULAN_INI', tglAwal, tglAkhir);
  if (res && res.status === "SUCCESS") {
    return {
      status: "SUCCESS",
      laporan: res.data.summary,
      jurnal: res.data.jurnal,
      periodeLabel: res.data.periodeLabel
    };
  }
  return res;
}

function hitungRangeTanggalPeriode(type, startStr, endStr, tz) {
  var now = new Date();
  var dStart = new Date(now.getFullYear(), now.getMonth(), now.getDate(), 0, 0, 0, 0);
  var dEnd = new Date(now.getFullYear(), now.getMonth(), now.getDate(), 23, 59, 59, 999);

  type = String(type || 'BULAN_INI').toUpperCase();

  if (type === 'HARI_INI') {
    // dStart & dEnd hari ini
  } else if (type === 'MINGGU_INI') {
    var day = now.getDay();
    var diffToMon = now.getDate() - day + (day === 0 ? -6 : 1);
    dStart = new Date(now.getFullYear(), now.getMonth(), diffToMon, 0, 0, 0, 0);
    dEnd = new Date(now.getFullYear(), now.getMonth(), now.getDate(), 23, 59, 59, 999);
  } else if (type === 'BULAN_INI') {
    dStart = new Date(now.getFullYear(), now.getMonth(), 1, 0, 0, 0, 0);
    dEnd = new Date(now.getFullYear(), now.getMonth() + 1, 0, 23, 59, 59, 999);
  } else if (type === 'TAHUN_INI') {
    dStart = new Date(now.getFullYear(), 0, 1, 0, 0, 0, 0);
    dEnd = new Date(now.getFullYear(), 11, 31, 23, 59, 59, 999);
  } else if (type === 'CUSTOM' && startStr && endStr) {
    var pStart = parseDateRobust(startStr);
    var pEnd = parseDateRobust(endStr);
    if (pStart) {
      pStart.setHours(0, 0, 0, 0);
      dStart = pStart;
    }
    if (pEnd) {
      pEnd.setHours(23, 59, 59, 999);
      dEnd = pEnd;
    }
  }

  return { start: dStart, end: dEnd };
}
