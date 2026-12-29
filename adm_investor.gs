/**
 * ============================================================================
 * FILE          : adm_investor.gs
 * MODULE        : Pengelolaan Modal Investor, Hutang Bank, & Bagi Hasil (Pro Upgraded)
 * DEVELOPER     : ardinakadigital@gmail.com
 * ============================================================================
 */

function simpanModalBaru(dbId, form) {
  try {
    form = form || {};
    var sheet = getStoreModalSheet(dbId);
    var maxCols = sheet.getMaxColumns();
    if (maxCols < 11) {
      sheet.insertColumnsAfter(maxCols, 11 - maxCols);
    }

    var tipeSumber = safeVal(form.tipeSumber, "INVESTOR"); // INVESTOR / HUTANG_BANK / MODAL_SENDIRI
    var namaSumber = safeVal(form.namaSumber, "Modal Utama");
    var plafonModal = safeNum(form.plafonModal, 0);
    var bungaBagiHasil = parseFloat(form.bungaBagiHasil) || 0;
    var tenorBulan = safeNum(form.tenorBulan, 12);
    
    var tglMulai = form.tglMulai ? parseDateRobust(form.tglMulai) : new Date();
    if (!tglMulai || isNaN(tglMulai.getTime())) tglMulai = new Date();

    var tglJatuhTempo = hitungTanggalJatuhTempo(tglMulai, tenorBulan, "Bulan");
    var idModal = "MDL-" + Math.floor(10000 + Math.random() * 90000);
    var catatan = safeVal(form.catatan, "-");

    if (plafonModal <= 0) {
      return { status: "FAILED", pesan: "Nominal plafon modal harus lebih besar dari 0!" };
    }

    sheet.appendRow([
      idModal,
      new Date(),
      tipeSumber,
      namaSumber,
      plafonModal,
      bungaBagiHasil,
      tenorBulan,
      tglMulai,
      tglJatuhTempo,
      "Aktif",
      catatan
    ]);

    // Catat Jurnal Kas Masuk Modal (Menambah Saldo Kas Real-Time)
    var ketJurnal = "Suntikan Dana Modal (" + tipeSumber + ": " + namaSumber + ")";
    catatJurnalKeuangan(dbId, "KAS_MASUK_MODAL", ketJurnal, plafonModal, idModal);

    return {
      status: "SUCCESS",
      pesan: "Berhasil mencatat dana modal " + namaSumber + " sebesar Rp " + plafonModal.toLocaleString('id-ID') + " ke Kas Operasional!"
    };
  } catch (err) {
    return { status: "FAILED", pesan: err.toString() };
  }
}

function updateModalData(dbId, form) {
  try {
    if (!dbId || String(dbId).trim() === "") return { status: "FAILED", pesan: "ID Database Toko kosong!" };
    form = form || {};

    var sheet = getStoreModalSheet(dbId);
    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { status: "FAILED", pesan: "Data modal tidak ditemukan!" };

    var idModal = safeVal(form.idModal, "");
    if (!idModal) return { status: "FAILED", pesan: "ID Modal tidak valid!" };

    var fetchCols = Math.max(sheet.getLastColumn(), 11);
    var data = sheet.getRange(2, 1, lastRow - 1, fetchCols).getValues();
    var rowIndex = -1;

    for (var i = 0; i < data.length; i++) {
      if (String(data[i][0]).trim() === idModal) {
        rowIndex = i + 2;
        break;
      }
    }

    if (rowIndex === -1) {
      return { status: "FAILED", pesan: "ID Modal " + idModal + " tidak ditemukan di spreadsheet!" };
    }

    var tipeSumber = safeVal(form.tipeSumber, "INVESTOR");
    var namaSumber = safeVal(form.namaSumber, "Modal Utama");
    var plafonModal = safeNum(form.plafonModal, 0);
    var bungaBagiHasil = parseFloat(form.bungaBagiHasil) || 0;
    var tenorBulan = safeNum(form.tenorBulan, 12);
    var statusModal = safeVal(form.statusModal, "Aktif");
    var catatan = safeVal(form.catatan, "-");

    var tglMulai = form.tglMulai ? parseDateRobust(form.tglMulai) : new Date();
    if (!tglMulai || isNaN(tglMulai.getTime())) tglMulai = new Date();
    var tglJatuhTempo = hitungTanggalJatuhTempo(tglMulai, tenorBulan, "Bulan");

    sheet.getRange(rowIndex, 3, 1, 9).setValues([[
      tipeSumber,
      namaSumber,
      plafonModal,
      bungaBagiHasil,
      tenorBulan,
      tglMulai,
      tglJatuhTempo,
      statusModal,
      catatan
    ]]);

    return {
      status: "SUCCESS",
      pesan: "Data investor/modal " + namaSumber + " berhasil diperbarui!"
    };
  } catch (err) {
    return { status: "FAILED", pesan: err.toString() };
  }
}

function getDaftarModal(dbId) {
  try {
    if (!dbId || String(dbId).trim() === "") return { status: "FAILED", pesan: "ID Database Toko kosong!" };

    var sheet = getStoreModalSheet(dbId);
    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) {
      return {
        status: "SUCCESS",
        modalList: [],
        summaryModal: { totalModalAktif: 0, totalInvestor: 0, totalHutangBank: 0, totalModalSendiri: 0 }
      };
    }

    var maxCols = sheet.getMaxColumns();
    if (maxCols < 11) {
      sheet.insertColumnsAfter(maxCols, 11 - maxCols);
    }

    var tz = getScriptTz();
    var fetchCols = Math.max(sheet.getLastColumn(), 11);
    var data = sheet.getRange(2, 1, lastRow - 1, fetchCols).getValues();
    var list = [];

    var totalModalAktif = 0;
    var totalInvestor = 0;
    var totalHutangBank = 0;
    var totalModalSendiri = 0;

    for (var i = 0; i < data.length; i++) {
      var row = data[i];
      var idModal = safeVal(row[0], "");
      if (!idModal || idModal === "-") continue;

      var tglInput = parseDateRobust(row[1]);
      var tipeSumber = safeVal(row[2], "INVESTOR");
      var namaSumber = safeVal(row[3], "-");
      var plafon = safeNum(row[4], 0);
      var rate = parseFloat(row[5]) || 0;
      var tenor = safeNum(row[6], 12);
      var tglMulai = parseDateRobust(row[7]);
      var tglJatuhTempo = parseDateRobust(row[8]);
      var statusModal = safeVal(row[9], "Aktif");
      var catatan = safeVal(row[10], "-");

      if (statusModal === "Aktif") {
        totalModalAktif += plafon;
        if (tipeSumber === "INVESTOR") totalInvestor += plafon;
        else if (tipeSumber === "HUTANG_BANK") totalHutangBank += plafon;
        else if (tipeSumber === "MODAL_SENDIRI") totalModalSendiri += plafon;
      }

      var estimasiKewajibanBulan = Math.round(plafon * (rate / 100) / 12);
      if (estimasiKewajibanBulan <= 0 && rate > 0) {
        estimasiKewajibanBulan = Math.round(plafon * (rate / 100));
      }

      list.push({
        rowNum: i + 2,
        idModal: idModal,
        tglInputStr: formatDateSafe(tglInput, tz),
        tipeSumber: tipeSumber,
        namaSumber: namaSumber,
        plafon: plafon,
        ratePersen: rate,
        tenorBulan: tenor,
        tglMulaiStr: formatDateSafe(tglMulai, tz),
        tglJatuhTempoStr: formatDateSafe(tglJatuhTempo, tz),
        statusModal: statusModal,
        estimasiKewajibanBulan: estimasiKewajibanBulan,
        catatan: catatan
      });
    }

    return {
      status: "SUCCESS",
      modalList: list,
      summaryModal: {
        totalModalAktif: totalModalAktif,
        totalInvestor: totalInvestor,
        totalHutangBank: totalHutangBank,
        totalModalSendiri: totalModalSendiri
      }
    };
  } catch (err) {
    return { status: "FAILED", pesan: err.toString() };
  }
}

function bayarBagiHasilPro(dbId, payload) {
  try {
    payload = payload || {};
    var idModal = safeVal(payload.idModal, "");
    var tipeSumber = safeVal(payload.tipeSumber, "INVESTOR");
    var namaSumber = safeVal(payload.namaSumber, "Investor");
    var nominalKotor = safeNum(payload.nominalKotor, 0);
    var potonganBiaya = safeNum(payload.potonganBiaya, 0);
    var nominalBersih = Math.max(0, nominalKotor - potonganBiaya);
    var keterangan = safeVal(payload.keterangan, "Bagi Hasil Periodik");

    if (nominalKotor <= 0) {
      return { status: "FAILED", pesan: "Nominal dividen kotor harus lebih besar dari 0!" };
    }

    var kategoriJurnal = (tipeSumber === "HUTANG_BANK") ? "BEBAN_BUNGA_BANK" : "BEBAN_BAGI_HASIL";
    var detailKet = "Bayar " + (tipeSumber === "HUTANG_BANK" ? "Bunga Bank" : "Bagi Hasil Investor") + " (" + namaSumber + ") - " + keterangan;
    
    if (potonganBiaya > 0) {
      detailKet += " [Kotor: Rp " + nominalKotor.toLocaleString('id-ID') + " | Potongan: Rp " + potonganBiaya.toLocaleString('id-ID') + "]";
    }

    catatJurnalKeuangan(dbId, kategoriJurnal, detailKet, nominalBersih, idModal);

    return {
      status: "SUCCESS",
      pesan: "Berhasil memproses pembayaran dividen " + namaSumber + " sebesar Rp " + nominalBersih.toLocaleString('id-ID') + " (Kas Keluar Bersih)!"
    };
  } catch (err) {
    return { status: "FAILED", pesan: err.toString() };
  }
}

function bayarBagiHasilModal(dbId, idModal, namaSumber, tipeSumber, nominal, keterangan) {
  return bayarBagiHasilPro(dbId, {
    idModal: idModal,
    tipeSumber: tipeSumber,
    namaSumber: namaSumber,
    nominalKotor: nominal,
    potonganBiaya: 0,
    keterangan: keterangan
  });
}

function hapusModalData(dbId, payload) {
  try {
    if (!dbId || String(dbId).trim() === "") return { status: "FAILED", pesan: "ID Database Toko kosong!" };
    payload = payload || {};

    var idModal = safeVal(payload.idModal, "");
    var tipeHapus = safeVal(payload.tipeHapus, "PENCATATAN_SALAH");
    var catatanAlasan = safeVal(payload.catatanAlasan, "");

    if (!idModal) return { status: "FAILED", pesan: "ID Modal tidak valid!" };

    var sheet = getStoreModalSheet(dbId);
    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { status: "FAILED", pesan: "Data modal tidak ditemukan!" };

    var fetchCols = Math.max(sheet.getLastColumn(), 11);
    var data = sheet.getRange(2, 1, lastRow - 1, fetchCols).getValues();
    var rowIndex = -1;
    var targetRowData = null;

    for (var i = 0; i < data.length; i++) {
      if (String(data[i][0]).trim() === idModal) {
        rowIndex = i + 2;
        targetRowData = data[i];
        break;
      }
    }

    if (rowIndex === -1 || !targetRowData) {
      return { status: "FAILED", pesan: "ID Modal " + idModal + " tidak ditemukan di spreadsheet!" };
    }

    var tipeSumber = safeVal(targetRowData[2], "INVESTOR");
    var namaSumber = safeVal(targetRowData[3], "Modal");
    var plafonModal = safeNum(targetRowData[4], 0);

    sheet.deleteRow(rowIndex);

    if (tipeHapus === "CATAT_RIWAYAT") {
      var ketJurnal = "Pengembalian/Penghapusan Modal (" + tipeSumber + ": " + namaSumber + ") - Catat Riwayat Penghapusan";
      if (catatanAlasan) ketJurnal += " | Ket: " + catatanAlasan;
      catatJurnalKeuangan(dbId, "PENGURANGAN_MODAL", ketJurnal, plafonModal, idModal);
    } else {
      var ketKoreksi = "Koreksi Penghapusan Modal (" + tipeSumber + ": " + namaSumber + ") - Hapus karena pencatatan salah input";
      if (catatanAlasan) ketKoreksi += " | Ket: " + catatanAlasan;
      catatJurnalKeuangan(dbId, "KOREKSI_SALAH_INPUT", ketKoreksi, plafonModal, idModal);
    }

    return {
      status: "SUCCESS",
      pesan: "Data modal " + namaSumber + " berhasil dihapus dari sistem!"
    };
  } catch (err) {
    return { status: "FAILED", pesan: err.toString() };
  }
}