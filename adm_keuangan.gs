/**
 * ============================================================================
 * FILE          : adm_keuangan.gs
 * MODULE        : Modul Akuntansi Keuangan, Arus Kas Real-Time, & Jurnal
 * DEVELOPER     : ardinakadigital@gmail.com
 * UPDATED       : Tahap 1 — Pisahkan getLaporanKeuanganKumulatif agar tidak
 *                 bentrok dengan adm_laporan.gs & selaraskan return saldo kas
 * ============================================================================
 */

function getRealtimeSaldoKas(dbId) {
  try {
    // Fallback otomatis jika dbId dari frontend kosong/invalid
    if (!dbId || String(dbId).trim() === "" || String(dbId).trim() === "null" || String(dbId).trim() === "undefined") {
      if (typeof getActiveSessionStore === "function") {
        var session = getActiveSessionStore();
        dbId = session ? (session.db_id || session.dbId) : null;
      }
    }

    if (!dbId || String(dbId).trim() === "") {
      return { status: "SUCCESS", saldoAkhirKas: 0, saldoKasBersih: 0, saldoAwalKas: 0 };
    }

    var resLaporan = getLaporanKeuanganKumulatif(dbId);
    if (resLaporan && resLaporan.status === "SUCCESS" && resLaporan.laporan) {
      var saldo = resLaporan.laporan.saldoAkhirKas !== undefined
        ? resLaporan.laporan.saldoAkhirKas
        : (resLaporan.laporan.saldoKasBersih || 0);
      return {
        status: "SUCCESS",
        saldoAkhirKas: saldo,
        saldoKasBersih: saldo,
        saldoAwalKas: resLaporan.laporan.saldoAwalKas || 0
      };
    }
    return { status: "SUCCESS", saldoAkhirKas: 0, saldoKasBersih: 0, saldoAwalKas: 0 };
  } catch (e) {
    Logger.log("Error getRealtimeSaldoKas: " + e.toString());
    return { status: "FAILED", saldoAkhirKas: 0, saldoKasBersih: 0, saldoAwalKas: 0, pesan: e.toString() };
  }
}

function simpanKasOperasional(dbId, jenis, keterangan, nominal) {
  try {
    if (!dbId || !keterangan || !nominal) return { status: "FAILED", pesan: "Lengkapi data transaksi kas!" };
    var num = safeNum(nominal, 0);
    if (num <= 0) return { status: "FAILED", pesan: "Nominal harus lebih dari 0!" };

    var kategori = (jenis === "MASUK") ? "KAS_MASUK_LAIN" : "OPERASIONAL_KELUAR";
    catatJurnalKeuangan(dbId, kategori, keterangan, num, "MANUAL");

    return { status: "SUCCESS", pesan: "Pencatatan Kas " + jenis + " berhasil disimpan!" };
  } catch (e) {
    return { status: "FAILED", pesan: e.toString() };
  }
}

/**
 * Laporan keuangan KUMULATIF (seluruh riwayat tanggal tanpa filter bulan).
 * Di-rename dari getLaporanKeuanganAkuntabel agar tidak bentrok dengan
 * fungsi getLaporanKeuanganAkuntabel(dbId, periodeType, tglAwal, tglAkhir) di adm_laporan.gs.
 */
function getLaporanKeuanganKumulatif(dbId) {
  try {
    if (!dbId || String(dbId).trim() === "") {
      return { status: "FAILED", pesan: "ID Database Toko kosong!" };
    }

    var sheetTrx = getStoreDbSheet(dbId);
    var sheetJurnal = getStoreKeuanganSheet(dbId);

    // AUTO EXPAND KOLOM JIKA KURANG DARI BATAS MINIMUM
    var maxColsTrx = sheetTrx.getMaxColumns();
    if (maxColsTrx < 26) {
      sheetTrx.insertColumnsAfter(maxColsTrx, 26 - maxColsTrx);
    }
    var maxColsJrn = sheetJurnal.getMaxColumns();
    if (maxColsJrn < 7) {
      sheetJurnal.insertColumnsAfter(maxColsJrn, 7 - maxColsJrn);
    }

    var lastTrx = sheetTrx.getLastRow();
    var lastJurnal = sheetJurnal.getLastRow();

    var totalPenyaluran = 0;
    var totalPiutangAktif = 0;

    var totalPendapatanBunga = 0;
    var totalPendapatanAdmin = 0;
    var totalPendapatanAdendum = 0;
    var totalKasPerpanjangan = 0;
    var totalKasMasukLain = 0;

    var totalPelunasanPokok = 0;
    var totalKasMasukModal = 0;
    var totalKasKeluarOps = 0;
    var totalPenguranganModal = 0;
    var totalKoreksiSalahInput = 0;
    var totalBebanBungaInvestorBank = 0;

    if (lastTrx > 1) {
      var fetchColsTrx = Math.max(sheetTrx.getLastColumn(), 26);
      var dataTrx = sheetTrx.getRange(2, 1, lastTrx - 1, fetchColsTrx).getValues();
      for (var i = 0; i < dataTrx.length; i++) {
        var plafon = safeNum(dataTrx[i][15], 0);
        var st = safeVal(dataTrx[i][21], "Aktif");
        totalPenyaluran += plafon;
        if (st === "Aktif") {
          totalPiutangAktif += plafon;
        }
      }
    }

    var listJurnal = [];
    var totalDebetAkumulasi = 0;
    var totalKreditAkumulasi = 0;
    var tz = getScriptTz();

    if (lastJurnal > 1) {
      var fetchColsJrn = Math.max(sheetJurnal.getLastColumn(), 7);
      var dataJrn = sheetJurnal.getRange(2, 1, lastJurnal - 1, fetchColsJrn).getValues();
      for (var j = 0; j < dataJrn.length; j++) {
        var row = dataJrn[j];
        var tgl = parseDateRobust(row[1]);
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
        else if (kat === "OPERASIONAL_KELUAR") totalKasKeluarOps += jml;
        else if (kat === "PENGURANGAN_MODAL") totalPenguranganModal += jml;
        else if (kat === "KOREKSI_SALAH_INPUT") totalKoreksiSalahInput += jml;
        else if (["BEBAN_BUNGA_BANK", "BEBAN_BAGI_HASIL"].indexOf(kat) !== -1) totalBebanBungaInvestorBank += jml;

        var posAkun = petakanPosisiDebetKredit(kat, jml);
        totalDebetAkumulasi += posAkun.debetVal;
        totalKreditAkumulasi += posAkun.kreditVal;

        listJurnal.push({
          idJurnal: safeVal(row[0], "-"),
          tglStr: formatDateSafe(tgl, tz),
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

    var totalPencairanPinjamanKas = 0;
    for (var k = 0; k < listJurnal.length; k++) {
      if (listJurnal[k].kategori === "PENYALURAN_PINJAMAN") {
        totalPencairanPinjamanKas += listJurnal[k].jumlah;
      }
    }

    var totalPendapatanBungaAdmin = totalPendapatanBunga + totalPendapatanAdmin + totalPendapatanAdendum + totalKasPerpanjangan;
    var totalPendapatanOperasional = totalPendapatanBungaAdmin + totalKasMasukLain;
    var totalBebanOperasional = totalKasKeluarOps + totalBebanBungaInvestorBank;

    var totalKasMasuk = totalKasMasukModal + totalPelunasanPokok + totalPendapatanOperasional;
    var totalKasKeluar = totalPencairanPinjamanKas + totalBebanOperasional + totalPenguranganModal + totalKoreksiSalahInput;
    var saldoKasBersih = totalKasMasuk - totalKasKeluar;
    var labaBersihOperasional = totalPendapatanOperasional - totalBebanOperasional;

    var isBalance = (totalDebetAkumulasi === totalKreditAkumulasi);

    return {
      status: "SUCCESS",
      laporan: {
        totalPenyaluran: totalPenyaluran,
        totalPiutangAktif: totalPiutangAktif,
        totalKasMasukModal: totalKasMasukModal,
        totalPelunasanPokok: totalPelunasanPokok,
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
        totalPencairanPinjamanKas: totalPencairanPinjamanKas,
        totalKasMasuk: totalKasMasuk,
        totalKasKeluar: totalKasKeluar,
        saldoKasBersih: saldoKasBersih,
        saldoAkhirKas: saldoKasBersih,
        saldoAwalKas: 0,
        labaBersihOperasional: labaBersihOperasional,
        totalDebetAkumulasi: totalDebetAkumulasi,
        totalKreditAkumulasi: totalKreditAkumulasi,
        isBalance: isBalance,
        statusBalance: isBalance ? "BALANCE OK" : "UNBALANCED"
      },
      jurnal: listJurnal.reverse()
    };
  } catch (err) {
    Logger.log("Error getLaporanKeuanganKumulatif: " + err.toString());
    return { status: "FAILED", pesan: err.toString() };
  }
}

function petakanPosisiDebetKredit(kat, nominal) {
  var val = safeNum(nominal, 0);
  var res = {
    akunDebet: "-",
    akunKredit: "-",
    debetVal: val,
    kreditVal: val
  };

  switch (kat) {
    case "PENYALURAN_PINJAMAN":
      res.akunDebet = "[1-1020] Piutang Gadai";
      res.akunKredit = "[1-1010] Kas Operasional";
      break;
    case "PELUNASAN_POKOK":
      res.akunDebet = "[1-1010] Kas Operasional";
      res.akunKredit = "[1-1020] Piutang Gadai";
      break;
    case "PENDAPATAN_BUNGA":
      res.akunDebet = "[1-1010] Kas Operasional";
      res.akunKredit = "[4-1010] Pendapatan Bunga Gadai";
      break;
    case "PENDAPATAN_ADMIN":
      res.akunDebet = "[1-1010] Kas Operasional";
      res.akunKredit = "[4-1020] Pendapatan Admin Pinjaman";
      break;
    case "PENDAPATAN_ADENDUM":
      res.akunDebet = "[1-1010] Kas Operasional";
      res.akunKredit = "[4-1030] Pendapatan Biaya Adendum";
      break;
    case "KAS_PERPANJANGAN":
      res.akunDebet = "[1-1010] Kas Operasional";
      res.akunKredit = "[4-1040] Pendapatan Biaya Perpanjangan";
      break;
    case "KAS_MASUK_MODAL":
      res.akunDebet = "[1-1010] Kas Operasional";
      res.akunKredit = "[3-1000] Modal Investor / Hutang Bank";
      break;
    case "PENGURANGAN_MODAL":
      res.akunDebet = "[3-1000] Modal Investor / Hutang Bank";
      res.akunKredit = "[1-1010] Kas Operasional";
      break;
    case "KOREKSI_SALAH_INPUT":
      res.akunDebet = "[3-9000] Penyeimbang Transaksi";
      res.akunKredit = "[1-1010] Kas Operasional";
      break;
    case "OPERASIONAL_KELUAR":
      res.akunDebet = "[5-1000] Beban Operasional Toko";
      res.akunKredit = "[1-1010] Kas Operasional";
      break;
    case "BEBAN_BUNGA_BANK":
    case "BEBAN_BAGI_HASIL":
      res.akunDebet = "[5-2000] Beban Bagi Hasil / Bunga Bank";
      res.akunKredit = "[1-1010] Kas Operasional";
      break;
    case "KAS_MASUK_LAIN":
      res.akunDebet = "[1-1010] Kas Operasional";
      res.akunKredit = "[4-2000] Pendapatan Non-Operasional";
      break;
    default:
      res.akunDebet = "[1-1010] Kas Operasional";
      res.akunKredit = "[3-9000] Penyeimbang Transaksi";
  }
  return res;
}
