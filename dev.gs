/**
 * ============================================================================
 * FILE          : dev.gs
 * MODULE        : Control Center Developer, Nota Digital, SaaS, & Approval Lupa Password
 * DEVELOPER     : ardinakadigital@gmail.com
 * UPDATED       : Tahap 2 — Tambah setupDevCredentials() (run sekali di Editor),
 *                 hapus ekspos password plaintext di getDaftarUserDev &
 *                 getRequestApprovalDevList, reset password sementara saat
 *                 approval, dan guard verifySessionToken(token, 'DEVELOPER')
 * ============================================================================
 */

/**
 * JALANKAN FUNGSI INI SEKALI dari Apps Script Editor untuk mengatur akun Developer pertama kali
 * (tanpa hardcode password default di dalam kode!).
 */
function setupDevCredentials(usernameBaru, passwordBaru) {
  if (!usernameBaru || !passwordBaru) {
    Logger.log("Panggil contoh: setupDevCredentials('admin_dev', 'PasswordKuat#2026')");
    return { status: "FAILED", pesan: "Username & Password wajib diisi!" };
  }
  var res = simpanKredensialDev(usernameBaru, passwordBaru);
  Logger.log(JSON.stringify(res));
  return res;
}

function getDaftarUserDev(sessionToken) {
  try {
    var auth = verifySessionToken(sessionToken, "DEVELOPER");
    if (!auth.ok) return { status: "FAILED", pesan: auth.pesan };

    var sheet = getMasterSheet();
    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { status: "SUCCESS", users: [] };

    var data = sheet.getRange(2, 1, lastRow - 1, 11).getValues();
    var listUser = [];
    var today = new Date();

    for (var i = 0; i < data.length; i++) {
      if (!data[i][5]) continue;

      var tglDaftar = data[i][0] ? new Date(data[i][0]) : null;
      var expDate = data[i][7] ? new Date(data[i][7]) : null;

      var sisaHari = 0;
      if (expDate && !isNaN(expDate.getTime())) {
        sisaHari = Math.max(0, Math.ceil((expDate.getTime() - today.getTime()) / (1000 * 60 * 60 * 24)));
      }

      var rawPass = String(data[i][6] || "");
      var isHashed = rawPass.indexOf("sha256$") === 0;

      listUser.push({
        rowNum: i + 2,
        tglDaftar: (tglDaftar && !isNaN(tglDaftar.getTime())) ? Utilities.formatDate(tglDaftar, "ICT", "dd-MM-yyyy") : "-",
        namaToko: data[i][1] || "",
        email: data[i][2] || "",
        noWa: data[i][3] || "",
        alamat: data[i][4] || "",
        username: String(data[i][5]),
        password: isHashed ? "•••••••• (Terenkripsi)" : "•••••••• (Legacy)",
        expDate: (expDate && !isNaN(expDate.getTime())) ? Utilities.formatDate(expDate, "ICT", "yyyy-MM-dd") : "",
        expDateFormatted: (expDate && !isNaN(expDate.getTime())) ? Utilities.formatDate(expDate, "ICT", "dd MMMM yyyy") : "-",
        sisaHari: sisaHari,
        status: data[i][8] || "AKTIF"
      });
    }

    return { status: "SUCCESS", users: listUser };
  } catch (err) {
    return { status: "FAILED", pesan: err.toString() };
  }
}

function getDevSettings(sessionToken) {
  var auth = verifySessionToken(sessionToken, "DEVELOPER");
  if (!auth.ok) return { status: "FAILED", pesan: auth.pesan };
  return getDevSettingsConfig();
}

function simpanDevSettings(emailDev, phoneDev, ccEmails, showContact, sessionToken) {
  var auth = verifySessionToken(sessionToken, "DEVELOPER");
  if (!auth.ok) return { status: "FAILED", pesan: auth.pesan };
  return simpanDevSettingsConfig(emailDev, phoneDev, ccEmails, showContact);
}

function ubahKredensialDev(usernameBaru, passwordBaru, sessionToken) {
  var auth = verifySessionToken(sessionToken, "DEVELOPER");
  if (!auth.ok) return { status: "FAILED", pesan: auth.pesan };
  return simpanKredensialDev(usernameBaru, passwordBaru);
}

function getKredensialDev(sessionToken) {
  var auth = verifySessionToken(sessionToken, "DEVELOPER");
  if (!auth.ok) return { status: "FAILED", pesan: auth.pesan };
  var creds = getKredensialDevCurrent();
  return {
    user: creds.user,
    pass: creds.isConfigured ? "••••••••" : "",
    isConfigured: creds.isConfigured
  };
}

function ubahStatusUser(usernameTarget, statusBaru, sessionToken) {
  try {
    var auth = verifySessionToken(sessionToken, "DEVELOPER");
    if (!auth.ok) return { status: "FAILED", pesan: auth.pesan };

    var sheet = getMasterSheet();
    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { status: "FAILED", pesan: "Username tidak ditemukan!" };

    var data = sheet.getRange(2, 6, lastRow - 1, 1).getValues();
    var cleanTarget = String(usernameTarget).trim().toLowerCase();

    for (var i = 0; i < data.length; i++) {
      var dbUser = data[i][0] ? String(data[i][0]).trim().toLowerCase() : "";
      if (dbUser === cleanTarget) {
        sheet.getRange(i + 2, 9).setValue(statusBaru);
        return { status: "SUCCESS", pesan: "Status akun " + usernameTarget + " diubah menjadi " + statusBaru };
      }
    }
    return { status: "FAILED", pesan: "Username tidak ditemukan!" };
  } catch (err) {
    return { status: "FAILED", pesan: err.toString() };
  }
}

function ubahJangkaWaktuUserDev(usernameTarget, tanggalBaruStr, kirimEmail, sessionToken) {
  try {
    var auth = verifySessionToken(sessionToken, "DEVELOPER");
    if (!auth.ok) return { status: "FAILED", pesan: auth.pesan };

    var sheet = getMasterSheet();
    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { status: "FAILED", pesan: "Username tidak ditemukan!" };

    var data = sheet.getRange(2, 1, lastRow - 1, 11).getValues();
    var newDateObj = new Date(tanggalBaruStr);
    var cleanTarget = String(usernameTarget).trim().toLowerCase();
    var tz = getScriptTz();

    for (var i = 0; i < data.length; i++) {
      var dbUser = data[i][5] ? String(data[i][5]).trim().toLowerCase() : "";
      if (dbUser === cleanTarget) {
        var rowNum = i + 2;
        var oldExpDate = data[i][7] ? new Date(data[i][7]) : new Date();

        sheet.getRange(rowNum, 8).setValue(newDateObj);

        var namaToko = data[i][1] || "Toko Gadai";
        var targetEmail = data[i][2] || "";
        var oldExpStr = (oldExpDate && !isNaN(oldExpDate.getTime())) ? Utilities.formatDate(oldExpDate, tz, "dd MMMM yyyy") : "-";
        var newExpStr = Utilities.formatDate(newDateObj, tz, "dd MMMM yyyy");

        var statusEmail = "";
        if (kirimEmail && targetEmail) {
          kirimEmailPerpanjanganSubskripsi(namaToko, targetEmail, usernameTarget, oldExpStr, newExpStr);
          statusEmail = " & Email Konfirmasi Terkirim!";
        }

        return {
          status: "SUCCESS",
          pesan: "Masa aktif " + usernameTarget + " diperbarui s/d " + newExpStr + statusEmail
        };
      }
    }
    return { status: "FAILED", pesan: "Username tidak ditemukan!" };
  } catch (err) {
    return { status: "FAILED", pesan: err.toString() };
  }
}

// ============================================================================
// MODUL APPROVAL REQUEST LUPA PASSWORD / USER
// ============================================================================
function getRequestApprovalDevList(sessionToken) {
  try {
    var auth = verifySessionToken(sessionToken, "DEVELOPER");
    if (!auth.ok) return { status: "FAILED", pesan: auth.pesan };

    var sheet = getResetReqSheet();
    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { status: "SUCCESS", requests: [] };

    var data = sheet.getRange(2, 1, lastRow - 1, 10).getValues();
    var listReq = [];

    for (var i = data.length - 1; i >= 0; i--) {
      var waktuStr = data[i][1] ? Utilities.formatDate(new Date(data[i][1]), "ICT", "dd-MM-yyyy HH:mm") : "-";
      listReq.push({
        rowNum: i + 2,
        idReq: data[i][0] || "",
        waktu: waktuStr,
        userInput: data[i][2] || "",
        emailInput: data[i][3] || "",
        phoneInput: data[i][4] || "",
        namaTokoDb: data[i][5] || "",
        userDb: data[i][6] || "",
        passDb: "•••••••• (Akan direset)",
        status: data[i][8] || "MENUNGGU_APPROVAL",
        catatan: data[i][9] || ""
      });
    }

    return { status: "SUCCESS", requests: listReq };
  } catch (err) {
    return { status: "FAILED", pesan: err.toString() };
  }
}

function eksekusiApprovalDev(idReq, statusApproval, sessionToken) {
  try {
    var auth = verifySessionToken(sessionToken, "DEVELOPER");
    if (!auth.ok) return { status: "FAILED", pesan: auth.pesan };

    var sheet = getResetReqSheet();
    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { status: "FAILED", pesan: "Data request tidak ditemukan!" };

    var data = sheet.getRange(2, 1, lastRow - 1, 10).getValues();
    for (var i = 0; i < data.length; i++) {
      if (String(data[i][0]).trim() === String(idReq).trim()) {
        var rowNum = i + 2;
        sheet.getRange(rowNum, 9).setValue(statusApproval);

        var targetEmail = data[i][3];
        var namaToko = data[i][5];
        var userDb = data[i][6];

        if (statusApproval === "DISETUJUI" && targetEmail && userDb) {
          // Cari baris toko di Pendaftaran_Global lalu reset ke password sementara ter-hash
          var masterSheet = getMasterSheet();
          var lastRowM = masterSheet.getLastRow();
          var resetDone = false;
          if (lastRowM > 1) {
            var usersM = masterSheet.getRange(2, 6, lastRowM - 1, 1).getValues();
            for (var m = 0; m < usersM.length; m++) {
              if (String(usersM[m][0]).trim().toLowerCase() === String(userDb).trim().toLowerCase()) {
                resetDanKirimPasswordSementara(m + 2, namaToko, targetEmail, userDb);
                resetDone = true;
                break;
              }
            }
          }
          if (!resetDone) {
            return { status: "FAILED", pesan: "Request diperbarui, tetapi akun " + userDb + " tidak ditemukan di Master!" };
          }
          sheet.getRange(rowNum, 8).setValue("RESET_SENT");
        }

        return {
          status: "SUCCESS",
          pesan: "Request " + idReq + " berhasil diubah statusnya menjadi " + statusApproval +
            (statusApproval === "DISETUJUI" ? " & Password sementara baru telah dikirim via email." : "")
        };
      }
    }
    return { status: "FAILED", pesan: "ID Request tidak ditemukan!" };
  } catch (err) {
    return { status: "FAILED", pesan: "Gagal memproses approval: " + err.toString() };
  }
}

function kirimEmailPerpanjanganSubskripsi(namaToko, targetEmail, username, tglLama, tglBaru) {
  var devCfg = getDevSettingsConfig();
  var devContactHtml = "";
  if (devCfg.showContact) {
    devContactHtml = '<div style="margin-top: 15px; padding-top: 12px; border-top: 1px dashed #334155; font-size: 12px; color: #94a3b8;">' +
      '<b>Pusat Bantuan & Layanan Developer:</b><br>' +
      '✉️ Email Support: <b style="color: #38bdf8;">' + (devCfg.emailDev || "-") + '</b><br>' +
      '📞 Hotline / WhatsApp Support: <b style="color: #38bdf8;">' + (devCfg.phoneDev || "-") + '</b>' +
      '</div>';
  }

  var htmlBody =
    '<div style="font-family: \'Plus Jakarta Sans\', Helvetica, Arial, sans-serif; max-width: 620px; margin: 0 auto; background: #0f172a; color: #f8fafc; border-radius: 16px; padding: 32px; border: 1px solid #1e293b; box-shadow: 0 10px 25px rgba(0,0,0,0.5);">' +
      '<div style="text-align: center; margin-bottom: 22px; border-bottom: 1px solid #1e293b; padding-bottom: 16px;">' +
        '<div style="background: linear-gradient(135deg, #10b981, #06b6d4); display: inline-block; padding: 8px 18px; border-radius: 10px; font-weight: 800; font-size: 18px; color: white;">KU-GADAI PRO</div>' +
        '<h3 style="color: #10b981; margin-top: 12px; font-size: 16px;">Pembaruan Jangka Waktu Berlangganan SaaS</h3>' +
      '</div>' +

      '<div style="background: #1e293b; padding: 20px; border-radius: 12px; font-size: 13px; line-height: 1.6; color: #f8fafc; border: 1px solid rgba(255,255,255,0.05); margin-bottom: 20px;">' +
        '<p style="margin-top: 0;">Halo Admin <b>' + namaToko + '</b>,</p>' +
        '<p>Selamat! Jangka waktu berlangganan sistem <b>KU-GADAI Pro</b> untuk akun Anda telah berhasil diperbarui oleh Pengembang.</p>' +
        '<table style="width: 100%; border-collapse: collapse; font-size: 13px; margin: 15px 0; background: #0f172a; padding: 12px; border-radius: 8px;">' +
          '<tr><td style="padding: 6px; color: #94a3b8; width: 40%;">Username Akses</td><td style="padding: 6px;"><code style="color: #38bdf8; font-weight: bold;">' + username + '</code></td></tr>' +
          '<tr><td style="padding: 6px; color: #94a3b8;">Jangka Waktu Sebelumnya</td><td style="padding: 6px; color: #f43f5e; text-decoration: line-through;">' + tglLama + '</td></tr>' +
          '<tr><td style="padding: 6px; color: #94a3b8;">Masa Aktif Baru s/d</td><td style="padding: 6px;"><b style="color: #10b981; font-size: 14px;">' + tglBaru + '</b></td></tr>' +
        '</table>' +
        '<p style="margin-bottom: 0;">Seluruh data transaksi, pelanggan, dan keuangan Anda tetap aman dan terintegrasi secara penuh.</p>' +
      '</div>' +

      '<div style="text-align: center; margin-top: 25px; padding-top: 20px; border-top: 1px solid #1e293b;">' +
        '<p style="font-size: 12px; color: #94a3b8; margin: 0;">Terima kasih atas kepercayaan Anda menggunakan layanan KU-GADAI Pro.</p>' +
        devContactHtml +
        '<p style="font-size: 11px; color: #64748b; margin-top: 18px; font-weight: 600; letter-spacing: 0.5px;">' +
          'Developed by <span style="color: #10b981;">Ardinakadigital</span>' +
        '</p>' +
      '</div>' +
    '</div>';

  var sendObj = {
    to: targetEmail,
    subject: "🔑 Konfirmasi Perpanjangan Masa Aktif KU-GADAI Pro - " + namaToko,
    htmlBody: htmlBody
  };

  if (devCfg.emailDev) sendObj.cc = devCfg.emailDev;
  MailApp.sendEmail(sendObj);

  catatRiwayatEmailDev({
    namaToko: namaToko,
    email: targetEmail,
    noNota: "-",
    jenisAkad: "Perpanjangan Masa Aktif",
    subjek: sendObj.subject,
    totalTagihan: 0,
    dibayar: 0,
    sisaTagihan: 0,
    status: "CONFIRMATION",
    tipePesan: "PERPANJANGAN_SAAS"
  });
}

function getRiwayatSheetDev() {
  var ss = SpreadsheetApp.openById(MASTER_SS_ID);
  var sheet = ss.getSheetByName("Riwayat_Email_Dev");
  if (!sheet) {
    sheet = ss.insertSheet("Riwayat_Email_Dev");
    sheet.appendRow([
      "Waktu Kirim", "Nama Toko", "Email Penerima", "No. Nota",
      "Jenis Transaksi", "Subjek Email", "Total Tagihan (Rp)",
      "Dibayar (Rp)", "Sisa Tagihan (Rp)", "Status Nota", "Tipe Pesan"
    ]);
  }
  return sheet;
}

function getNomorNotaOtomatisDev(isDp) {
  try {
    var sheet = getRiwayatSheetDev();
    var lastRow = sheet.getLastRow();

    var maxSeq = 0;
    var maxDigitsLen = 4;

    if (lastRow > 1) {
      var data = sheet.getRange(2, 4, lastRow - 1, 1).getValues();
      for (var i = 0; i < data.length; i++) {
        var val = data[i][0] ? String(data[i][0]).trim() : "";
        if (val && val.indexOf("KG/") === 0) {
          var parts = val.split("/");
          var lastPart = parts[parts.length - 1];

          var seqStr = "";
          if (lastPart.length > 2 && !isNaN(lastPart)) {
            seqStr = lastPart.substring(2);
          } else {
            var matchDigits = val.match(/\d+$/);
            if (matchDigits) seqStr = matchDigits[0];
          }

          var num = parseInt(seqStr, 10);
          if (!isNaN(num) && num > maxSeq) {
            maxSeq = num;
            if (seqStr.length > maxDigitsLen) {
              maxDigitsLen = seqStr.length;
            }
          }
        }
      }
    }

    var nextSeqNum = maxSeq > 0 ? (maxSeq + 1) : 1;

    var today = new Date();
    var bulanAngka = today.getMonth() + 1;
    var romawi = ["I", "II", "III", "IV", "V", "VI", "VII", "VIII", "IX", "X", "XI", "XII"];
    var bulanRomawi = romawi[bulanAngka - 1] || "I";

    var yearTwoDigits = Utilities.formatDate(today, "ICT", "yy");

    var sequencePadded = String(nextSeqNum);
    while (sequencePadded.length < maxDigitsLen) {
      sequencePadded = "0" + sequencePadded;
    }

    var tipeCode = isDp ? "DP" : "LN";

    var generatedNo = "KG/" + tipeCode + "/" + bulanRomawi + "/" + yearTwoDigits + sequencePadded;
    return { status: "SUCCESS", noNota: generatedNo, nextSeq: sequencePadded };
  } catch (err) {
    return { status: "FAILED", pesan: err.toString(), noNota: "KG/LN/IX/260001" };
  }
}

function catatRiwayatEmailDev(info) {
  try {
    var sheet = getRiwayatSheetDev();
    var nowStr = Utilities.formatDate(new Date(), "ICT", "dd-MM-yyyy HH:mm:ss");

    sheet.appendRow([
      nowStr,
      info.namaToko || "-",
      info.email || "-",
      info.noNota || "-",
      info.jenisAkad || "-",
      info.subjek || "-",
      Number(info.totalTagihan) || 0,
      Number(info.dibayar) || 0,
      Number(info.sisaTagihan) || 0,
      info.status || "-",
      info.tipePesan || "NOTA_DIGITAL"
    ]);
  } catch (e) {
    Logger.log("Gagal catat riwayat email dev: " + e.toString());
  }
}

function getRiwayatEmailDev(sessionToken) {
  try {
    var auth = verifySessionToken(sessionToken, "DEVELOPER");
    if (!auth.ok) return { status: "FAILED", pesan: auth.pesan };

    var sheet = getRiwayatSheetDev();
    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { status: "SUCCESS", logs: [] };

    var data = sheet.getRange(2, 1, lastRow - 1, 11).getValues();
    var logs = [];

    for (var i = data.length - 1; i >= 0; i--) {
      logs.push({
        waktu: data[i][0] ? Utilities.formatDate(new Date(data[i][0]), "ICT", "dd-MM-yyyy HH:mm") : "-",
        namaToko: data[i][1] || "-",
        email: data[i][2] || "-",
        noNota: data[i][3] || "-",
        jenisAkad: data[i][4] || "-",
        subjek: data[i][5] || "-",
        totalTagihan: Number(data[i][6]) || 0,
        dibayar: Number(data[i][7]) || 0,
        sisaTagihan: Number(data[i][8]) || 0,
        status: data[i][9] || "-",
        tipePesan: data[i][10] || "-"
      });
    }

    return { status: "SUCCESS", logs: logs };
  } catch (err) {
    return { status: "FAILED", pesan: err.toString() };
  }
}

function kirimNotaDigitalSaasDev(payload, sessionToken) {
  try {
    var auth = verifySessionToken(sessionToken, "DEVELOPER");
    if (!auth.ok) return { status: "FAILED", pesan: auth.pesan };

    if (!payload || !payload.targetEmail || !payload.subjek) {
      return { status: "FAILED", pesan: "Target email dan subjek wajib diisi!" };
    }

    var devCfg = getDevSettingsConfig();
    var devContactHtml = "";
    if (devCfg.showContact) {
      devContactHtml = '<div style="margin-top: 15px; padding-top: 12px; border-top: 1px dashed #334155; font-size: 12px; color: #94a3b8;">' +
        '<b>Pusat Bantuan & Layanan Support Developer:</b><br>' +
        '✉️ Email Support: <b style="color: #38bdf8;">' + (devCfg.emailDev || "-") + '</b><br>' +
        '📞 Hotline / WhatsApp Support: <b style="color: #38bdf8;">' + (devCfg.phoneDev || "-") + '</b>' +
        '</div>';
    }

    var subBiayaHtml = "";
    var totalTagihan = 0;
    if (payload.items && payload.items.length > 0) {
      for (var b = 0; b < payload.items.length; b++) {
        var item = payload.items[b];
        var nominal = Number(item.nominal) || 0;
        totalTagihan += nominal;
        subBiayaHtml += '<tr>' +
          '<td style="padding: 8px; border-bottom: 1px solid #334155; color: #f8fafc;">' + (item.keterangan || '-') + '</td>' +
          '<td style="padding: 8px; border-bottom: 1px solid #334155; text-align: right; color: #38bdf8; font-weight: bold;">Rp ' + nominal.toLocaleString('id-ID') + '</td>' +
        '</tr>';
      }
    } else {
      subBiayaHtml = '<tr><td colspan="2" style="padding: 8px; text-align: center; color: #94a3b8;">Tidak ada rincian sub-biaya.</td></tr>';
    }

    var dibayar = (payload.dibayar !== undefined && payload.dibayar !== null && payload.dibayar !== '')
                ? Number(payload.dibayar)
                : totalTagihan;
    var sisaTagihan = Math.max(0, totalTagihan - dibayar);
    var isDp = sisaTagihan > 0;
    var statusText = isDp ? "DP / BELUM LUNAS" : "VERIFIED / LUNAS";
    var statusColor = isDp ? "#f59e0b" : "#10b981";

    var htmlBody =
      '<div style="font-family: \'Plus Jakarta Sans\', Helvetica, Arial, sans-serif; max-width: 650px; margin: 0 auto; background: #0f172a; color: #f8fafc; border-radius: 16px; padding: 32px; border: 1px solid #1e293b; box-shadow: 0 10px 25px rgba(0,0,0,0.5);">' +
        '<div style="text-align: center; margin-bottom: 22px; border-bottom: 1px solid #1e293b; padding-bottom: 16px;">' +
          '<div style="background: linear-gradient(135deg, #10b981, #06b6d4); display: inline-block; padding: 8px 20px; border-radius: 10px; font-weight: 800; font-size: 20px; color: white;">KU-GADAI PRO</div>' +
          '<h3 style="color: #38bdf8; margin-top: 12px; font-size: 16px; text-transform: uppercase; letter-spacing: 0.5px;">KWITANSI & NOTA DIGITAL PEMBAYARAN</h3>' +
        '</div>' +

        '<div style="background: #1e293b; padding: 20px; border-radius: 12px; font-size: 13px; line-height: 1.6; color: #f8fafc; border: 1px solid rgba(255,255,255,0.05); margin-bottom: 20px;">' +
          '<p style="margin-top:0;">Terima kasih atas pembayaran Anda. Lampiran berkas gambar Nota Digital resmi terlampir pada email ini.</p>' +
          '<table style="width: 100%; border-collapse: collapse; font-size: 13px; margin-bottom: 15px;">' +
            '<tr><td style="padding: 4px 0; color: #94a3b8; width: 35%;">No. Nota Transaksi</td><td style="padding: 4px 0;"><b style="color: #38bdf8;">' + (payload.noNota || '-') + '</b></td></tr>' +
            '<tr><td style="padding: 4px 0; color: #94a3b8;">Diterima Dari Toko</td><td style="padding: 4px 0;"><b>' + (payload.namaToko || '-') + '</b></td></tr>' +
            '<tr><td style="padding: 4px 0; color: #94a3b8;">Jenis Transaksi Akad</td><td style="padding: 4px 0;"><b style="color: #f59e0b;">' + (payload.jenisAkad || 'Perpanjangan Masa Aktif') + '</b></td></tr>' +
            '<tr><td style="padding: 4px 0; color: #94a3b8;">Cakupan Periode</td><td style="padding: 4px 0;">' + (payload.periodeAwal || '-') + ' s/d <b style="color: #10b981;">' + (payload.periodeAkhir || '-') + '</b></td></tr>' +
            '<tr><td style="padding: 4px 0; color: #94a3b8;">Tanggal Pembayaran</td><td style="padding: 4px 0;">' + (payload.tglBayar || '-') + '</td></tr>' +
            '<tr><td style="padding: 4px 0; color: #94a3b8;">Status Pembayaran</td><td style="padding: 4px 0;"><b style="color: ' + statusColor + ';">' + statusText + '</b></td></tr>' +
          '</table>' +

          '<h4 style="color: #10b981; font-size: 13px; margin-top: 15px; margin-bottom: 8px; border-bottom: 1px dashed #334155; padding-bottom: 4px;">📋 RINCIAN BIAYA & STATUS TAGIHAN</h4>' +
          '<table style="width: 100%; border-collapse: collapse; font-size: 12px; margin-bottom: 15px;">' +
            '<thead><tr style="background: #0f172a;"><th style="padding: 8px; text-align: left; color: #94a3b8;">Deskripsi Sub-Biaya</th><th style="padding: 8px; text-align: right; color: #94a3b8;">Nominal (Rp)</th></tr></thead>' +
            '<tbody>' + subBiayaHtml + '</tbody>' +
            '<tfoot>' +
              '<tr style="background: #0f172a; font-size: 13px;"><td style="padding: 8px 10px; color: #94a3b8;">TOTAL BIAYA / TAGIHAN</td><td style="padding: 8px 10px; text-align: right; font-weight: bold; color: #f8fafc;">Rp ' + totalTagihan.toLocaleString('id-ID') + '</td></tr>' +
              '<tr style="background: #0f172a; font-size: 13px;"><td style="padding: 8px 10px; color: #94a3b8;">DIBAYAR (DP / PARSIAL)</td><td style="padding: 8px 10px; text-align: right; font-weight: bold; color: #10b981;">Rp ' + dibayar.toLocaleString('id-ID') + '</td></tr>' +
              '<tr style="background: #0f172a; font-size: 14px; border-top: 1px solid #334155;"><td style="padding: 10px; font-weight: bold; color: #f8fafc;">SISA TAGIHAN (BELUM DIBAYAR)</td><td style="padding: 10px; text-align: right; font-weight: bold; color: ' + (isDp ? '#f43f5e' : '#10b981') + ';">Rp ' + sisaTagihan.toLocaleString('id-ID') + '</td></tr>' +
            '</tfoot>' +
          '</table>' +

          (payload.catatan ? '<p style="font-size: 12px; color: #94a3b8; font-style: italic;">Catatan: ' + payload.catatan + '</p>' : '') +
        '</div>' +

        '<div style="text-align: center; margin-top: 25px; padding-top: 20px; border-top: 1px solid #1e293b;">' +
          '<p style="font-size: 12px; color: #94a3b8; margin: 0;">Nota digital ini diterbitkan secara otomatis sebagai bukti transaksi resmi.</p>' +
          devContactHtml +
          '<p style="font-size: 11px; color: #64748b; margin-top: 18px; font-weight: 600; letter-spacing: 0.5px;">' +
            'Developed by <span style="color: #10b981;">Ardinakadigital</span>' +
          '</p>' +
        '</div>' +
      '</div>';

    var recipients = [payload.targetEmail];
    if (payload.extraEmails) {
      var splitted = payload.extraEmails.split(",");
      for (var e = 0; e < splitted.length; e++) {
        var cleanE = splitted[e].trim();
        if (cleanE && recipients.indexOf(cleanE) === -1) {
          recipients.push(cleanE);
        }
      }
    }

    var sendObj = {
      to: recipients.join(","),
      subject: payload.subjek,
      htmlBody: htmlBody
    };

    if (payload.imageBase64) {
      try {
        var splitData = payload.imageBase64.split(",");
        var contentType = splitData[0].match(/:(.*?);/)[1];
        var bytes = Utilities.base64Decode(splitData[1]);
        var imageBlob = Utilities.newBlob(bytes, contentType, "Nota_Digital_Gadai_" + (payload.noNota || "Kwitansi") + ".png");
        sendObj.attachments = [imageBlob];
      } catch (eImage) {
        Logger.log("Gagal memproses attachment gambar: " + eImage.toString());
      }
    }

    if (devCfg.emailDev) sendObj.cc = devCfg.emailDev;
    MailApp.sendEmail(sendObj);

    catatRiwayatEmailDev({
      namaToko: payload.namaToko,
      email: recipients.join(", "),
      noNota: payload.noNota,
      jenisAkad: payload.jenisAkad,
      subjek: payload.subjek,
      totalTagihan: totalTagihan,
      dibayar: dibayar,
      sisaTagihan: sisaTagihan,
      status: statusText,
      tipePesan: "NOTA_DIGITAL"
    });

    return { status: "SUCCESS", pesan: "Nota Digital & Lampiran Gambar berhasil dikirim ke " + recipients.length + " alamat email!" };
  } catch (err) {
    return { status: "FAILED", pesan: "Gagal mengirim nota digital: " + err.toString() };
  }
}

function hapusUserPermanen(usernameTarget, sessionToken) {
  try {
    var auth = verifySessionToken(sessionToken, "DEVELOPER");
    if (!auth.ok) return { status: "FAILED", pesan: auth.pesan };

    var sheet = getMasterSheet();
    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { status: "FAILED", pesan: "Username tidak ditemukan!" };

    var data = sheet.getRange(2, 1, lastRow - 1, 11).getValues();
    var formulas = sheet.getRange(2, 10, lastRow - 1, 2).getFormulas();
    var cleanTarget = String(usernameTarget).trim().toLowerCase();

    for (var i = 0; i < data.length; i++) {
      var dbUser = data[i][5] ? String(data[i][5]).trim().toLowerCase() : "";
      if (dbUser === cleanTarget) {
        var rowNum = i + 2;

        var folderFormula = formulas[i][0] || String(data[i][9]);
        var dbFormula = formulas[i][1] || String(data[i][10]);

        var matchDb = dbFormula.match(/\/d\/([a-zA-Z0-9-_]+)/);
        if (matchDb && matchDb[1]) {
          try { DriveApp.getFileById(matchDb[1]).setTrashed(true); } catch (e) {}
        }

        var matchFolder = folderFormula.match(/\/folders\/([a-zA-Z0-9-_]+)/);
        if (matchFolder && matchFolder[1]) {
          try { DriveApp.getFolderById(matchFolder[1]).setTrashed(true); } catch (e) {}
        }

        sheet.deleteRow(rowNum);

        return {
          status: "SUCCESS",
          pesan: "Akun " + usernameTarget + " beserta Folder Drive & Spreadsheet Database berhasil dihapus permanen!"
        };
      }
    }
    return { status: "FAILED", pesan: "Username tidak ditemukan!" };
  } catch (err) {
    return { status: "FAILED", pesan: "Gagal hapus akun: " + err.toString() };
  }
}

function kirimPesanEmailUserDev(targetEmail, subjek, isiPesan, sessionToken) {
  try {
    var auth = verifySessionToken(sessionToken, "DEVELOPER");
    if (!auth.ok) return { status: "FAILED", pesan: auth.pesan };

    if (!targetEmail || !subjek || !isiPesan) {
      return { status: "FAILED", pesan: "Email penerima, Subjek, dan Isi Pesan wajib diisi!" };
    }

    var devCfg = getDevSettingsConfig();
    var devContactHtml = "";
    if (devCfg.showContact) {
      devContactHtml = '<div style="margin-top: 15px; padding-top: 12px; border-top: 1px dashed #334155; font-size: 12px; color: #94a3b8;">' +
        '<b>Pusat Bantuan & Layanan Developer:</b><br>' +
        '✉️ Email Support: <b style="color: #38bdf8;">' + (devCfg.emailDev || "-") + '</b><br>' +
        '📞 Hotline / WhatsApp Support: <b style="color: #38bdf8;">' + (devCfg.phoneDev || "-") + '</b>' +
        '</div>';
    }

    var htmlBody =
      '<div style="font-family: \'Plus Jakarta Sans\', Helvetica, Arial, sans-serif; max-width: 620px; margin: 0 auto; background: #0f172a; color: #f8fafc; border-radius: 16px; padding: 32px; border: 1px solid #1e293b; box-shadow: 0 10px 25px rgba(0,0,0,0.5);">' +
        '<div style="text-align: center; margin-bottom: 22px; border-bottom: 1px solid #1e293b; padding-bottom: 16px;">' +
          '<div style="background: linear-gradient(135deg, #10b981, #06b6d4); display: inline-block; padding: 8px 18px; border-radius: 10px; font-weight: 800; font-size: 18px; color: white;">KU-GADAI PRO</div>' +
          '<h3 style="color: #10b981; margin-top: 12px; font-size: 16px;">Pemberitahuan Sistem Developer</h3>' +
        '</div>' +

        '<div style="background: #1e293b; padding: 20px; border-radius: 12px; font-size: 14px; line-height: 1.6; color: #f8fafc; border: 1px solid rgba(255,255,255,0.05);">' +
          '<p style="white-space: pre-wrap; margin: 0;">' + isiPesan + '</p>' +
        '</div>' +

        '<div style="text-align: center; margin-top: 25px; padding-top: 20px; border-top: 1px solid #1e293b;">' +
          '<p style="font-size: 12px; color: #94a3b8; margin: 0;">Pesan resmi dari Manajemen Pengembang Sistem KU-GADAI Pro.</p>' +
          devContactHtml +
          '<p style="font-size: 11px; color: #64748b; margin-top: 18px; font-weight: 600; letter-spacing: 0.5px;">' +
            'Developed by <span style="color: #10b981;">Ardinakadigital</span>' +
          '</p>' +
        '</div>' +
      '</div>';

    MailApp.sendEmail({
      to: targetEmail,
      subject: subjek,
      htmlBody: htmlBody
    });

    catatRiwayatEmailDev({
      namaToko: "-",
      email: targetEmail,
      noNota: "-",
      jenisAkad: "Informasi Sistem Dev",
      subjek: subjek,
      totalTagihan: 0,
      dibayar: 0,
      sisaTagihan: 0,
      status: "TERKIRIM",
      tipePesan: "INFORMASI_DEV"
    });

    return { status: "SUCCESS", pesan: "Pesan email berhasil dikirim ke " + targetEmail };
  } catch (err) {
    return { status: "FAILED", pesan: "Gagal kirim email: " + err.toString() };
  }
}
