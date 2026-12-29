/**
 * ============================================================================
 * FILE          : nasabah.gs
 * MODULE        : Service Portal Nasabah, Link QRIS Toko & Cetak Nota Akad
 * DEVELOPER     : ardinakadigital@gmail.com
 * UPDATED       : Tahap 1 — Jadikan getRiwayatBayarNasabah satu-satunya sumber
 *                 (case-insensitive, null-safe, dengan guard dbId & logging)
 * ============================================================================
 */

function loginNasabah(nik, kodeTagihan, activeDbId) {
  try {
    if (!nik || !kodeTagihan) {
      return { status: "FAILED", pesan: "NIK dan Kode Tagihan wajib diisi!" };
    }

    var cleanNik = String(nik).replace(/[^0-9]/g, '').trim();
    var cleanKode = String(kodeTagihan).trim().toUpperCase();
    var targetDbId = activeDbId;

    if (!targetDbId) {
      var masterSheet = getMasterSheet();
      var lastRow = masterSheet.getLastRow();
      if (lastRow > 1) {
        var masterData = masterSheet.getRange(2, 11, lastRow - 1, 1).getFormulas();
        for (var m = 0; m < masterData.length; m++) {
          var formula = masterData[m][0] || "";
          var match = formula.match(/\/d\/([a-zA-Z0-9-_]+)/);
          if (match && match[1]) {
            var tempDbId = match[1];
            try {
              var testTrx = checkTagihanInDb(tempDbId, cleanNik, cleanKode);
              if (testTrx) {
                targetDbId = tempDbId;
                break;
              }
            } catch (e) {}
          }
        }
      }
    }

    if (!targetDbId) {
      return { status: "FAILED", pesan: "Tagihan tidak ditemukan atau NIK/Kode Tagihan salah!" };
    }

    var trxData = checkTagihanInDb(targetDbId, cleanNik, cleanKode);
    if (!trxData) {
      return { status: "FAILED", pesan: "Data tagihan tidak cocok dengan NIK/Kode Tagihan yang dimasukkan!" };
    }

    return {
      status: "SUCCESS",
      data: trxData
    };
  } catch (err) {
    return { status: "FAILED", pesan: "Error Server: " + err.toString() };
  }
}

function checkTagihanInDb(dbId, cleanNik, cleanKode) {
  var sheet = getStoreDbSheet(dbId);
  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) return null;

  var fetchCols = Math.max(sheet.getLastColumn(), 26);
  var data = sheet.getRange(2, 1, lastRow - 1, fetchCols).getValues();
  var tz = getScriptTz();

  var tokoInfo = getStoreInfoByDbId(dbId);

  for (var i = 0; i < data.length; i++) {
    var row = data[i];
    var dbIdTrx = safeVal(row[0], "");
    var dbKode = safeVal(row[1], "").toUpperCase();
    var dbNik = safeVal(row[4], "").replace(/[^0-9]/g, '');

    if (dbKode === cleanKode && dbNik === cleanNik) {
      var plafon = safeNum(row[15], 0);
      var bungaPersen = safeNum(row[16], 0);
      var admin = safeNum(row[17], 0);
      var adendum = safeNum(row[18], 0);
      var pencairanBersih = safeNum(row[19], 0);
      var biayaPerpanjang = safeNum(row[20], 0);
      var statusPinjaman = safeVal(row[21], "Aktif");
      var tglRealisasi = parseDateRobust(row[2]);
      var tglJatuhTempo = parseDateRobust(row[3]);

      var riwayatBayar = getRiwayatBayarNasabah(dbId, dbKode, dbIdTrx);
      var tglCetakStr = Utilities.formatDate(new Date(), tz, "dd MMMM yyyy HH:mm") + " WIB";

      return {
        dbId: dbId,
        rowNum: i + 2,
        idTrx: dbIdTrx,
        kodeTagihan: dbKode,
        namaToko: tokoInfo.namaToko,
        alamatToko: tokoInfo.alamatToko,
        qrisUrl: tokoInfo.qrisUrl,
        bankAccounts: tokoInfo.bankAccounts,
        namaMasked: maskName(safeVal(row[5], "Nasabah")),
        nikMasked: maskNik(dbNik),
        agunan: safeVal(row[11], "-"),
        tipeModel: safeVal(row[12], "-"),
        taksiran: safeNum(row[13], 0),
        tglRealisasiStr: formatDateSafe(tglRealisasi, tz),
        tglJatuhTempoStr: formatDateSafe(tglJatuhTempo, tz),
        plafon: plafon,
        bungaPersen: bungaPersen,
        admin: admin,
        adendum: adendum,
        pencairanBersih: pencairanBersih,
        nominalPerpanjangan: biayaPerpanjang,
        nominalPelunasan: (statusPinjaman.toUpperCase() === 'LUNAS') ? 0 : plafon,
        statusPinjaman: statusPinjaman,
        riwayatBayar: riwayatBayar,
        tglCetakStr: tglCetakStr
      };
    }
  }
  return null;
}

function getStoreInfoByDbId(dbId) {
  try {
    var masterSheet = getMasterSheet();
    var lastRow = masterSheet.getLastRow();
    if (lastRow > 1) {
      var data = masterSheet.getRange(2, 1, lastRow - 1, 13).getValues();
      var formulas = masterSheet.getRange(2, 11, lastRow - 1, 1).getFormulas();

      for (var i = 0; i < data.length; i++) {
        var dbLinkStr = formulas[i][0] || String(data[i][10]);
        if (dbLinkStr.indexOf(dbId) !== -1) {
          var bankList = [];
          try { bankList = JSON.parse(data[i][12] || "[]"); } catch (e) {}

          return {
            namaToko: data[i][1] || "KU-GADAI PRO",
            alamatToko: data[i][4] || "Alamat Toko Belum Diatur",
            qrisUrl: data[i][11] || "",
            bankAccounts: bankList
          };
        }
      }
    }
  } catch (e) {}
  return { namaToko: "KU-GADAI PRO", alamatToko: "Penyaluran Gadai Terintegrasi", qrisUrl: "", bankAccounts: [] };
}

/**
 * Fungsi tunggal riwayat pembayaran nasabah (digunakan oleh nasabah.gs & adm_transaksi.gs).
 * Case-insensitive & aman jika kodeTagihan/idTrx kosong.
 */
function getRiwayatBayarNasabah(dbId, kodeTagihan, idTrx) {
  var list = [];
  try {
    if (!dbId || String(dbId).trim() === "") return list;
    var sheet = getStoreKeuanganSheet(dbId);
    if (!sheet) return list;

    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) return list;

    var targetKode = String(kodeTagihan || "").trim().toUpperCase();
    var targetIdTrx = String(idTrx || "").trim().toUpperCase();
    if (!targetKode && !targetIdTrx) return list;

    var fetchCols = Math.max(sheet.getLastColumn(), 7);
    var data = sheet.getRange(2, 1, lastRow - 1, fetchCols).getValues();
    var tz = getScriptTz();

    for (var i = 0; i < data.length; i++) {
      var idRef = safeVal(data[i][5], "").trim().toUpperCase();
      if (idRef && ((targetKode && idRef === targetKode) || (targetIdTrx && idRef === targetIdTrx))) {
        var tglTrx = parseDateRobust(data[i][1]);
        list.push({
          idJurnal: safeVal(data[i][0], "-"),
          tanggal: formatDateSafe(tglTrx, tz),
          kategori: safeVal(data[i][2], "-"),
          keterangan: safeVal(data[i][3], "-"),
          jumlah: safeNum(data[i][4], 0)
        });
      }
    }
  } catch (e) {
    Logger.log("Error getRiwayatBayarNasabah: " + e.toString());
  }
  return list;
}

function uploadBuktiBayarNasabah(dbId, rowNum, base64Data, fileName, noWaAdmin) {
  try {
    if (!dbId || !rowNum) return { status: "FAILED", pesan: "ID Database / Baris tidak valid!" };

    var sheet = getStoreDbSheet(dbId);
    var splitData = base64Data.split(",");
    var contentType = splitData[0].match(/:(.*?);/)[1];
    var bytes = Utilities.base64Decode(splitData[1]);
    var blob = Utilities.newBlob(bytes, contentType, fileName);

    var rootFolders = DriveApp.getFoldersByName("KU-GADAI-APP");
    var folder = rootFolders.hasNext() ? rootFolders.next() : DriveApp.createFolder("KU-GADAI-APP");
    var file = folder.createFile(blob);
    try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}

    var fileUrl = file.getUrl();
    sheet.getRange(rowNum, 23).setValue(fileUrl);

    var idTrx = sheet.getRange(rowNum, 1).getValue();
    var namaNasabah = sheet.getRange(rowNum, 6).getValue();
    var waClean = String(noWaAdmin).replace(/[^0-9]/g, '');

    var msgWa = "Hallo Admin, saya " + namaNasabah + " telah mengunggah bukti transfer pembayaran untuk Transaksi " + idTrx + ". Mohon diverifikasi: " + fileUrl;
    var waUrl = "https://wa.me/" + waClean + "?text=" + encodeURIComponent(msgWa);

    return {
      status: "SUCCESS",
      pesan: "Bukti transfer berhasil diunggah!",
      fileUrl: fileUrl,
      waUrl: waUrl
    };
  } catch (err) {
    return { status: "FAILED", pesan: "Gagal unggah: " + err.toString() };
  }
}

function maskName(str) {
  if (!str || str.length <= 3) return str;
  return str.substring(0, 2) + "***" + str.substring(str.length - 1);
}

function maskNik(str) {
  if (!str || str.length <= 6) return str;
  return str.substring(0, 4) + "********" + str.substring(str.length - 2);
}
