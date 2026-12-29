/**
 * ============================================================================
 * FILE          : adm_transaksi.gs
 * MODULE        : Operasional Transaksi Gadai, Cicilan, Edit, & Nota A4 Full Data
 * DEVELOPER     : ardinakadigital@gmail.com
 * ============================================================================
 */

function getRiwayatBayarNasabah(dbId, kodeTagihan, idTrx) {
  try {
    if (!dbId || String(dbId).trim() === "") return [];
    var sheet = getStoreKeuanganSheet(dbId);
    if (!sheet) return [];
    
    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) return [];

    var fetchCols = Math.max(sheet.getLastColumn(), 7);
    var data = sheet.getRange(2, 1, lastRow - 1, fetchCols).getValues();
    var tz = getScriptTz();
    var list = [];

    for (var i = 0; i < data.length; i++) {
      var idRef = safeVal(data[i][5], "").trim();
      if (idRef === idTrx || idRef === kodeTagihan) {
        list.push({
          idJurnal: safeVal(data[i][0], "-"),
          tanggal: formatDateSafe(data[i][1], tz),
          kategori: safeVal(data[i][2], "-"),
          keterangan: safeVal(data[i][3], "-"),
          jumlah: safeNum(data[i][4], 0)
        });
      }
    }
    return list;
  } catch (err) {
    Logger.log("Error getRiwayatBayarNasabah: " + err.toString());
    return [];
  }
}

function simpanTransaksiBaru(dbId, form) {
  try {
    form = form || {};
    var cleanWa = safeVal(form.noWa, "").replace(/[^0-9]/g, '');
    var cleanWaDarurat = safeVal(form.waDarurat, "").replace(/[^0-9]/g, '');
    var cleanNik = safeVal(form.nik, "").replace(/[^0-9]/g, '');
    var tz = getScriptTz();

    if (typeof simpanOrUpdateNasabah === 'function') {
      simpanOrUpdateNasabah(dbId, {
        nik: cleanNik,
        namaNasabah: safeVal(form.namaNasabah, ""),
        noWa: cleanWa,
        namaDarurat: safeVal(form.namaDarurat, "-"),
        waDarurat: cleanWaDarurat,
        alamatKtp: safeVal(form.alamatKtp, "-"),
        alamatDomisili: safeVal(form.alamatDomisili, form.alamatKtp)
      });
    }

    var sheetTrx = getStoreDbSheet(dbId);
    var maxCols = sheetTrx.getMaxColumns();
    if (maxCols < 26) {
      sheetTrx.insertColumnsAfter(maxCols, 26 - maxCols);
    }

    var tglAkad = form.tglAkad ? parseDateRobust(form.tglAkad) : new Date();
    if (!tglAkad || isNaN(tglAkad.getTime())) tglAkad = new Date();

    var tenorAngka = safeNum(form.tenorAngka, 7);
    var tenorSatuan = safeVal(form.tenorSatuan, "Hari");
    var nextDueDate = hitungTanggalJatuhTempo(tglAkad, tenorAngka, tenorSatuan);

    var idTrx = "TRX-" + Math.floor(10000 + Math.random() * 90000);
    var kodeTagihan = "KG-" + Math.floor(1000 + Math.random() * 9000);

    var plafon = safeNum(form.plafon, 0);
    var taksiranPasar = safeNum(form.taksiranPasar, 0);
    var bungaPersen = parseFloat(form.bungaPersen) || 2.5;
    var adminFee = safeNum(form.adminFee, 30000);
    var adendumFee = safeNum(form.adendumFee, 0);

    var nominalBunga = Math.round(plafon * (bungaPersen / 100));
    var pencairanBersih = Math.max(0, plafon - (nominalBunga + adminFee + adendumFee));
    var biayaPerpanjang = nominalBunga + adendumFee;
    var labelJangkaWaktu = tenorAngka + " " + tenorSatuan;
    var tglAkadFormatted = Utilities.formatDate(tglAkad, tz, "dd/MM/yyyy");

    var catatanDefisit = safeVal(form.catatanDefisit, "");
    
    // Validasi Saldo Defisit Aman
    var realTimeBalance = 0;
    if (typeof getRealtimeSaldoKas === 'function') {
      var resSaldo = getRealtimeSaldoKas(dbId);
      if (typeof resSaldo === 'number') {
        realTimeBalance = resSaldo;
      } else if (typeof resSaldo === 'object' && resSaldo !== null) {
        realTimeBalance = safeNum(resSaldo.saldo || resSaldo.totalSaldo || resSaldo.sisaSaldo || resSaldo.totalKas, 0);
      } else {
        realTimeBalance = safeNum(resSaldo, 0);
      }
    }

    if (pencairanBersih > realTimeBalance && !catatanDefisit) {
      return {
        status: "DEFICIT_WARNING",
        sisaSaldo: realTimeBalance,
        pencairan: pencairanBersih,
        pesan: "Saldo kas operasional tidak mencukupi (Sisa Saldo: Rp " + realTimeBalance.toLocaleString('id-ID') + "). Masukkan catatan alasan pencairan minus."
      };
    }

    var logCatatan = "Akad: " + tglAkadFormatted + " | Tenor: " + labelJangkaWaktu;
    if (adendumFee > 0) logCatatan += " | Adendum: Rp " + adendumFee.toLocaleString('id-ID');
    if (catatanDefisit) logCatatan += " | [DEFICIT REASON: " + catatanDefisit + "]";

    sheetTrx.appendRow([
      idTrx, kodeTagihan, tglAkad, nextDueDate, "'" + cleanNik,
      safeVal(form.namaNasabah, ""), "'" + cleanWa, safeVal(form.namaDarurat, "-"), "'" + cleanWaDarurat,
      safeVal(form.alamatKtp, "-"), safeVal(form.alamatDomisili, "-"), safeVal(form.namaAgunan, "-"),
      safeVal(form.tipeAgunan, "-"), taksiranPasar, safeVal(form.fotoAgunanUrl, ""), plafon,
      bungaPersen, adminFee, adendumFee, pencairanBersih, biayaPerpanjang, "Aktif", "",
      logCatatan, labelJangkaWaktu, nominalBunga
    ]);

    // Pencatatan Jurnal Keuangan
    if (typeof catatJurnalKeuangan === 'function') {
      catatJurnalKeuangan(dbId, "PENYALURAN_PINJAMAN", "Pencairan Pinjaman " + idTrx + " (" + form.namaNasabah + ")" + (catatanDefisit ? " [DEFICIT]" : ""), plafon, idTrx);
      if (adminFee > 0) catatJurnalKeuangan(dbId, "PENDAPATAN_ADMIN", "Pendapatan Admin Pinjaman " + idTrx, adminFee, idTrx);
      if (nominalBunga > 0) catatJurnalKeuangan(dbId, "PENDAPATAN_BUNGA", "Pendapatan Bunga Potong Awal " + idTrx, nominalBunga, idTrx);
      if (adendumFee > 0) catatJurnalKeuangan(dbId, "PENDAPATAN_ADENDUM", "Pendapatan Biaya Adendum " + idTrx, adendumFee, idTrx);
    }

    return { 
      status: "SUCCESS", 
      pesan: "Transaksi " + idTrx + " berhasil disimpan & dicatat ke Jurnal Keuangan!",
      idTrx: idTrx,
      kodeTagihan: kodeTagihan 
    };
  } catch (err) {
    return { status: "FAILED", pesan: "Error Simpan: " + err.toString() };
  }
}

function getTransaksiToko(dbId) {
  try {
    if (!dbId || String(dbId).trim() === "") return { status: "FAILED", pesan: "Database ID Toko kosong!" };

    var sheetTrx = getStoreDbSheet(dbId);
    if (!sheetTrx) return { status: "FAILED", pesan: "Sheet Data_Transaksi tidak ditemukan!" };

    var lastRowTrx = sheetTrx.getLastRow();
    if (lastRowTrx <= 1) return { status: "SUCCESS", transactions: [] };

    var maxCols = sheetTrx.getMaxColumns();
    if (maxCols < 26) {
      sheetTrx.insertColumnsAfter(maxCols, 26 - maxCols);
    }

    var fetchCols = Math.max(sheetTrx.getLastColumn(), 26);
    var tz = getScriptTz();
    var dataTrx = sheetTrx.getRange(2, 1, lastRowTrx - 1, fetchCols).getValues();

    var listTrx = [];
    var today = new Date();

    for (var i = 0; i < dataTrx.length; i++) {
      var row = dataTrx[i];
      var idTrx = safeVal(row[0], "").trim();
      if (!idTrx || idTrx === "-") continue;

      var kodeTagihan = safeVal(row[1], "-");
      var tglAkad = parseDateRobust(row[2]) || today;
      var tglJatuhTempo = parseDateRobust(row[3]) || today;

      var nikTrx = safeVal(row[4], "").replace(/'/g, '');
      var namaNasabah = safeVal(row[5], "Nasabah");
      var noWa = safeVal(row[6], "").replace(/'/g, '');
      var namaDarurat = safeVal(row[7], "-");
      var waDarurat = safeVal(row[8], "").replace(/'/g, '');
      var alamatKtp = safeVal(row[9], "-");
      var alamatDomisili = safeVal(row[10], "-");

      var namaAgunan = safeVal(row[11], "-");
      var tipeAgunan = safeVal(row[12], "-");
      var taksiranPasar = safeNum(row[13], 0);

      var plafonVal = safeNum(row[15], 0);
      var bungaVal = parseFloat(row[16]) || 2.5;
      var adminVal = safeNum(row[17], 0);
      var adendumVal = safeNum(row[18], 0);
      var pencairanBersih = safeNum(row[19], 0);
      var biayaPerpanjang = safeNum(row[20], 0);

      var statusTrx = safeVal(row[21], "Aktif");
      var catatanAdmin = safeVal(row[23], "-");
      var tenorLabel = safeVal(row[24], "7 Hari");
      var nominalBunga = safeNum(row[25], Math.round(plafonVal * (bungaVal / 100)));

      var riwayatBayar = (typeof getRiwayatBayarNasabah === 'function') ? getRiwayatBayarNasabah(dbId, kodeTagihan, idTrx) : [];

      var diffDays = Math.ceil((today.getTime() - tglJatuhTempo.getTime()) / (1000 * 60 * 60 * 24));
      if (diffDays > 30 && statusTrx === "Aktif") {
        statusTrx = "Barang Lelang";
      }

      var strAkad = formatDateSafe(tglAkad, tz);
      var strTempo = formatDateSafe(tglJatuhTempo, tz);

      listTrx.push({
        rowNum: i + 2,
        idTrx: idTrx,
        kodeTagihan: kodeTagihan,
        tglAkadStr: strAkad,
        tglJatuhTempoStr: strTempo,
        nik: nikTrx,
        namaNasabah: namaNasabah,
        noWa: noWa,
        namaDarurat: namaDarurat,
        waDarurat: waDarurat,
        alamatKtp: alamatKtp,
        alamatDomisili: alamatDomisili,
        namaAgunan: namaAgunan,
        tipeAgunan: tipeAgunan,
        taksiranPasar: taksiranPasar,
        plafon: plafonVal,
        bungaPersen: bungaVal,
        nominalBunga: nominalBunga,
        adminFee: adminVal,
        adendumFee: adendumVal,
        pencairanBersih: pencairanBersih,
        biayaPerpanjang: biayaPerpanjang,
        status: statusTrx,
        catatanAdmin: catatanAdmin,
        tenorLabel: tenorLabel,
        riwayatBayar: riwayatBayar,
        isHMinus1: (diffDays === -1 && statusTrx === "Aktif")
      });
    }

    return { status: "SUCCESS", transactions: listTrx };
  } catch (err) {
    return { status: "FAILED", pesan: "Gagal memuat data transaksi: " + err.toString() };
  }
}

function verifikasiPembayaran(dbId, rowNum, jenisAksi) {
  try {
    var sheet = getStoreDbSheet(dbId);
    var tz = getScriptTz();

    var idTrx = sheet.getRange(rowNum, 1).getValue();
    var namaNasabah = sheet.getRange(rowNum, 6).getValue();
    var plafon = safeNum(sheet.getRange(rowNum, 16).getValue(), 0);
    var currentDueDate = parseDateRobust(sheet.getRange(rowNum, 4).getValue()) || new Date();
    var tenorLabel = safeVal(sheet.getRange(rowNum, 25).getValue(), "7 Hari");
    var biayaPerpanjang = safeNum(sheet.getRange(rowNum, 21).getValue(), 0);

    if (jenisAksi === 'Perpanjang') {
      var parts = tenorLabel.split(" ");
      var val = Number(parts[0]) || 7;
      var unit = parts[1] || "Hari";
      
      var newDueDate = hitungTanggalJatuhTempo(currentDueDate, val, unit);
      sheet.getRange(rowNum, 4).setValue(newDueDate);
      sheet.getRange(rowNum, 22).setValue("Aktif");
      sheet.getRange(rowNum, 24).setValue("Diperpanjang (" + tenorLabel + ") pada " + Utilities.formatDate(new Date(), tz, "dd-MM-yyyy HH:mm"));

      if (typeof catatJurnalKeuangan === 'function') {
        catatJurnalKeuangan(dbId, "KAS_PERPANJANGAN", "Bayar Perpanjang " + idTrx + " (" + namaNasabah + ")", biayaPerpanjang, idTrx);
      }

      return { status: "SUCCESS", pesan: "Verifikasi Berhasil! Pinjaman diperpanjang +" + tenorLabel + " & Kas Masuk dicatat." };
    } else if (jenisAksi === 'Lunas') {
      sheet.getRange(rowNum, 22).setValue("Lunas");
      sheet.getRange(rowNum, 24).setValue("Dilunasi (100% Pokok) pada " + Utilities.formatDate(new Date(), tz, "dd-MM-yyyy HH:mm"));

      if (typeof catatJurnalKeuangan === 'function') {
        catatJurnalKeuangan(dbId, "PELUNASAN_POKOK", "Pelunasan Pokok Pinjaman " + idTrx + " (" + namaNasabah + ")", plafon, idTrx);
      }

      return { status: "SUCCESS", pesan: "Verifikasi Berhasil! Pinjaman LUNAS & Pelunasan Pokok Masuk Kas." };
    }
  } catch (err) {
    return { status: "FAILED", pesan: err.toString() };
  }
}

function bayarCicilanPinjaman(dbId, rowNum, nominalPokok, nominalBunga, catatan) {
  try {
    var sheet = getStoreDbSheet(dbId);
    var tz = getScriptTz();

    var idTrx = safeVal(sheet.getRange(rowNum, 1).getValue(), "");
    var namaNasabah = safeVal(sheet.getRange(rowNum, 6).getValue(), "");
    var nik = safeVal(sheet.getRange(rowNum, 5).getValue(), "").replace(/'/g, '');
    var currentPlafon = safeNum(sheet.getRange(rowNum, 16).getValue(), 0);
    var bayarPokok = safeNum(nominalPokok, 0);
    var bayarBunga = safeNum(nominalBunga, 0);

    if (bayarPokok <= 0 && bayarBunga <= 0) {
      return { status: "FAILED", pesan: "Nominal cicil pokok atau bunga harus lebih dari 0!" };
    }

    var sisaPlafonBaru = Math.max(0, currentPlafon - bayarPokok);
    sheet.getRange(rowNum, 16).setValue(sisaPlafonBaru);

    var bungaPersen = parseFloat(sheet.getRange(rowNum, 17).getValue()) || 2.5;
    var newNominalBunga = Math.round(sisaPlafonBaru * (bungaPersen / 100));
    sheet.getRange(rowNum, 26).setValue(newNominalBunga);

    var isLunasNow = (sisaPlafonBaru === 0);
    if (isLunasNow) {
      sheet.getRange(rowNum, 22).setValue("Lunas");
      sheet.getRange(rowNum, 24).setValue("LUNAS via Cicilan/Pelunasan pada " + Utilities.formatDate(new Date(), tz, "dd-MM-yyyy HH:mm"));
    } else {
      sheet.getRange(rowNum, 24).setValue("Cicil Pokok: Rp " + bayarPokok.toLocaleString('id-ID') + " | Sisa Plafon: Rp " + sisaPlafonBaru.toLocaleString('id-ID') + " (" + safeVal(catatan, "Cicilan") + ")");
    }

    if (typeof catatJurnalKeuangan === 'function') {
      if (bayarPokok > 0) {
        catatJurnalKeuangan(dbId, "PELUNASAN_POKOK", "Cicil/Pelunasan Pokok " + idTrx + " (" + namaNasabah + ")", bayarPokok, idTrx);
      }
      if (bayarBunga > 0) {
        catatJurnalKeuangan(dbId, "PENDAPATAN_BUNGA", "Bayar Bunga Cicilan " + idTrx + " (" + namaNasabah + ")", bayarBunga, idTrx);
      }
    }

    return {
      status: "SUCCESS",
      pesan: isLunasNow ? "Pinjaman berhasil DILUNASI!" : "Cicilan berhasil dicatat! Sisa Plafon Pinjaman: Rp " + sisaPlafonBaru.toLocaleString('id-ID'),
      dataNota: {
        idTrx: idTrx,
        namaNasabah: namaNasabah,
        nik: nik,
        bayarPokok: bayarPokok,
        bayarBunga: bayarBunga,
        sisaPlafon: sisaPlafonBaru,
        isLunas: isLunasNow,
        catatan: catatan
      }
    };
  } catch (err) {
    return { status: "FAILED", pesan: err.toString() };
  }
}

function editTransaksiToko(dbId, form) {
  try {
    var rowNum = Number(form.rowNum);
    if (!rowNum || rowNum <= 1) return { status: "FAILED", pesan: "Row number transaksi tidak valid!" };

    var sheet = getStoreDbSheet(dbId);
    var cleanWa = safeVal(form.noWa, "").replace(/[^0-9]/g, '');
    var cleanWaDarurat = safeVal(form.waDarurat, "").replace(/[^0-9]/g, '');
    var cleanNik = safeVal(form.nik, "").replace(/[^0-9]/g, '');

    var newPlafon = safeNum(form.plafon, 0);
    var newTaksiran = safeNum(form.taksiranPasar, 0);
    var bungaPersen = parseFloat(sheet.getRange(rowNum, 17).getValue()) || 2.5;
    var adminFee = safeNum(sheet.getRange(rowNum, 18).getValue(), 0);
    var adendumFee = safeNum(sheet.getRange(rowNum, 19).getValue(), 0);

    var nominalBungaBaru = Math.round(newPlafon * (bungaPersen / 100));
    var pencairanBersihBaru = Math.max(0, newPlafon - (nominalBungaBaru + adminFee + adendumFee));
    var biayaPerpanjangBaru = nominalBungaBaru + adendumFee;

    sheet.getRange(rowNum, 5).setValue("'" + cleanNik);
    sheet.getRange(rowNum, 6).setValue(safeVal(form.namaNasabah, ""));
    sheet.getRange(rowNum, 7).setValue("'" + cleanWa);
    sheet.getRange(rowNum, 8).setValue(safeVal(form.namaDarurat, "-"));
    sheet.getRange(rowNum, 9).setValue("'" + cleanWaDarurat);
    sheet.getRange(rowNum, 10).setValue(safeVal(form.alamatKtp, "-"));
    sheet.getRange(rowNum, 11).setValue(safeVal(form.alamatDomisili, "-"));
    sheet.getRange(rowNum, 12).setValue(safeVal(form.namaAgunan, "-"));
    sheet.getRange(rowNum, 13).setValue(safeVal(form.tipeAgunan, "-"));
    sheet.getRange(rowNum, 14).setValue(newTaksiran);
    sheet.getRange(rowNum, 16).setValue(newPlafon);
    sheet.getRange(rowNum, 20).setValue(pencairanBersihBaru);
    sheet.getRange(rowNum, 21).setValue(biayaPerpanjangBaru);
    sheet.getRange(rowNum, 26).setValue(nominalBungaBaru);

    if (form.tglJatuhTempo && typeof parseDateRobust === 'function') {
      var dJatuhTempo = parseDateRobust(form.tglJatuhTempo);
      if (dJatuhTempo) sheet.getRange(rowNum, 4).setValue(dJatuhTempo);
    }

    return { status: "SUCCESS", pesan: "Data transaksi " + safeVal(form.idTrx, "") + " berhasil diperbarui!" };
  } catch (err) {
    return { status: "FAILED", pesan: err.toString() };
  }
}

function kirimEmailNotaStruk(dbId, recipientEmail, subject, bodyHtml) {
  try {
    if (!recipientEmail || recipientEmail.indexOf('@') === -1) {
      return { status: "FAILED", pesan: "Alamat email penerima tidak valid!" };
    }

    MailApp.sendEmail({
      to: recipientEmail,
      subject: subject || "Surat Perjanjian & Nota Akad Gadai Resmi",
      htmlBody: bodyHtml
    });

    return { status: "SUCCESS", pesan: "Email rincian nota berhasil dikirim ke " + recipientEmail };
  } catch (err) {
    return { status: "FAILED", pesan: "Gagal mengirim email: " + err.toString() };
  }
}

function getDaftarNasabah(dbId) {
  try {
    var sheet = getStoreNasabahSheet(dbId);
    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { status: "SUCCESS", nasabahList: [] };

    var fetchCols = Math.max(sheet.getLastColumn(), 8);
    var data = sheet.getRange(2, 1, lastRow - 1, fetchCols).getValues();
    var list = [];
    for (var i = 0; i < data.length; i++) {
      var nik = safeVal(data[i][0], "").replace(/[^0-9]/g, '');
      if (!nik) continue;
      list.push({
        nik: nik,
        namaNasabah: safeVal(data[i][1], ""),
        noWa: safeVal(data[i][2], ""),
        namaDarurat: safeVal(data[i][3], "-"),
        waDarurat: safeVal(data[i][4], "-"),
        alamatKtp: safeVal(data[i][5], "-"),
        alamatDomisili: safeVal(data[i][6], "-")
      });
    }
    return { status: "SUCCESS", nasabahList: list };
  } catch(e) {
    return { status: "FAILED", pesan: e.toString() };
  }
}