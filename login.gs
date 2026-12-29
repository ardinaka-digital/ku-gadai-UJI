/**
 * ============================================================================
 * FILE          : login.gs
 * MODULE        : Services Autentikasi, Registrasi Toko, & Reset Password Pro
 * DEVELOPER     : ardinakadigital@gmail.com
 * UPDATED       : Tahap 2 — Hashing password (auto-migrasi dari plaintext),
 *                 session token, hapus pengiriman password lama via email, &
 *                 reset password aman menggunakan password sementara
 * ============================================================================
 */
const MASTER_SS_ID = "1L6DSpXUBOxegHvkIQoPPpnDRdWZU1YaxVAhjjt8BYuE";

// DYNAMIC CONFIG KONTAK & NOTIFIKASI EMAIL DEVELOPER
function getDevSettingsConfig() {
  var props = PropertiesService.getScriptProperties();
  return {
    emailDev: props.getProperty("DEV_EMAIL") || "ardinakadigital@gmail.com",
    phoneDev: props.getProperty("DEV_PHONE") || "0812-3456-7890",
    ccEmails: props.getProperty("DEV_CC_EMAILS") || "",
    showContact: props.getProperty("DEV_SHOW_CONTACT") !== "false"
  };
}

function simpanDevSettingsConfig(emailDev, phoneDev, ccEmails, showContact) {
  try {
    var props = PropertiesService.getScriptProperties();
    props.setProperty("DEV_EMAIL", String(emailDev || "").trim());
    props.setProperty("DEV_PHONE", String(phoneDev || "").trim());
    props.setProperty("DEV_CC_EMAILS", String(ccEmails || "").trim());
    props.setProperty("DEV_SHOW_CONTACT", showContact ? "true" : "false");
    return { status: "SUCCESS", pesan: "Pengaturan Notifikasi Email & Kontak berhasil disimpan!" };
  } catch (err) {
    return { status: "FAILED", pesan: "Gagal menyimpan pengaturan: " + err.toString() };
  }
}

function formatNoHp62(val) {
  if (!val) return "";
  var str = String(val).trim().replace(/[^0-9]/g, '');
  if (str.indexOf('0') === 0) {
    str = '62' + str.substring(1);
  }
  return str;
}

function getMasterSheet() {
  var ss = SpreadsheetApp.openById(MASTER_SS_ID);
  var sheet = ss.getSheetByName("Pendaftaran_Global");
  if (!sheet) {
    sheet = ss.insertSheet("Pendaftaran_Global");
    sheet.appendRow([
      "Tanggal Daftar", "Nama Toko", "Email Admin", "No WA", "Alamat Toko",
      "Username", "Password", "Expired Date", "Status Akun",
      "Link Folder Drive", "Link Database Sheet", "QRIS URL", "Bank Accounts JSON", "Logo URL"
    ]);
  }
  return sheet;
}

function getResetReqSheet() {
  var ss = SpreadsheetApp.openById(MASTER_SS_ID);
  var sheet = ss.getSheetByName("Request_Reset_Password");
  if (!sheet) {
    sheet = ss.insertSheet("Request_Reset_Password");
    sheet.appendRow([
      "ID Request", "Waktu Permohonan", "Username Input", "Email Input",
      "No HP Input", "Nama Toko DB", "Username DB", "Status Keamanan",
      "Status Approval", "Catatan Dev"
    ]);
  }
  return sheet;
}

function getKredensialDevCurrent() {
  var props = PropertiesService.getScriptProperties();
  return {
    user: props.getProperty("DEV_USER") || "",
    pass: props.getProperty("DEV_PASS") || "",
    isConfigured: !!(props.getProperty("DEV_USER") && props.getProperty("DEV_PASS"))
  };
}

function simpanKredensialDev(usernameBaru, passwordBaru) {
  try {
    if (!usernameBaru || !passwordBaru) {
      return { status: "FAILED", pesan: "Username dan Password baru wajib diisi!" };
    }
    var props = PropertiesService.getScriptProperties();
    props.setProperty("DEV_USER", String(usernameBaru).trim());
    props.setProperty("DEV_PASS", hashPassword(String(passwordBaru).trim()));
    return { status: "SUCCESS", pesan: "Username & Password Developer berhasil diperbarui (terenkripsi SHA-256)!" };
  } catch (err) {
    return { status: "FAILED", pesan: "Gagal memperbarui kredensial: " + err.toString() };
  }
}

function prosesLogin(username, password) {
  try {
    if (!username || !password) {
      return { status: "FAILED", pesan: "Username dan Password wajib diisi!" };
    }

    var cleanUser = String(username).trim();
    var cleanPass = String(password).trim();

    // 1. LOGIN DEVELOPER
    var devCreds = getKredensialDevCurrent();
    if (!devCreds.isConfigured) {
      Logger.log("PERINGATAN: DEV_USER / DEV_PASS belum dikonfigurasi. Jalankan setupDevCredentials('user', 'password_kuat') di Apps Script Editor.");
    } else if (cleanUser.toLowerCase() === devCreds.user.toLowerCase()) {
      var checkDev = verifyPassword(cleanPass, devCreds.pass);
      if (checkDev.valid) {
        // Auto-migrasi kredensial dev plaintext lama ke hash SHA-256
        if (checkDev.needsRehash) {
          PropertiesService.getScriptProperties().setProperty("DEV_PASS", hashPassword(cleanPass));
        }
        var devToken = createSessionToken({ role: "DEVELOPER", username: devCreds.user, dbId: "" });
        return {
          status: "SUCCESS",
          role: "DEVELOPER",
          nama: "Developer Utama",
          username: devCreds.user,
          sessionToken: devToken,
          pesan: "Login Developer Berhasil!"
        };
      }
    }

    // 2. LOGIN ADMIN TOKO
    var sheet = getMasterSheet();
    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { status: "FAILED", pesan: "Belum ada toko terdaftar di sistem!" };

    // Baca sampai Kolom 14 (Kolom N = Logo URL)
    var data = sheet.getRange(2, 1, lastRow - 1, 14).getValues();
    var cleanUserLower = cleanUser.toLowerCase();
    var today = new Date();

    for (var i = 0; i < data.length; i++) {
      var dbUser = data[i][5] ? String(data[i][5]).trim() : "";
      var dbPassStored = data[i][6] ? String(data[i][6]).trim() : "";

      if (dbUser.toLowerCase() === cleanUserLower) {
        var checkAdmin = verifyPassword(cleanPass, dbPassStored);
        if (!checkAdmin.valid) {
          return { status: "FAILED", pesan: "Username atau Password salah!" };
        }

        // Auto-migrasi password lama (plaintext) ke SHA-256 + salt saat berhasil login
        if (checkAdmin.needsRehash) {
          sheet.getRange(i + 2, 7).setValue(hashPassword(cleanPass));
        }

        var statusAkun = data[i][8] ? String(data[i][8]).trim() : "AKTIF";
        if (statusAkun.toUpperCase() === "NONAKTIF") {
          return { status: "FAILED", pesan: "Akun Anda telah dinonaktifkan oleh Developer!" };
        }

        var rawExp = data[i][7];
        var expDate = rawExp ? new Date(rawExp) : new Date(0);

        if (today > expDate) {
          var formattedExp = isNaN(expDate.getTime()) ? "-" : Utilities.formatDate(expDate, "ICT", "dd-MM-yyyy");
          return {
            status: "FAILED",
            pesan: "Masa aktif akun telah berakhir pada " + formattedExp + ". Silakan perpanjang ke Developer!"
          };
        }

        var sisaHari = Math.max(0, Math.ceil((expDate.getTime() - today.getTime()) / (1000 * 60 * 60 * 24)));

        var formulaCell = sheet.getRange(i + 2, 11).getFormula();
        var dbLinkStr = formulaCell || (data[i][10] ? String(data[i][10]) : "");

        var extractedDbId = "";
        var match = dbLinkStr.match(/\/d\/([a-zA-Z0-9-_]+)/);
        if (match && match[1]) {
          extractedDbId = match[1];
        } else {
          var rawMatch = dbLinkStr.match(/[a-zA-Z0-9-_]{30,}/);
          extractedDbId = rawMatch ? rawMatch[0] : "";
        }

        // AMBIL LOGO URL DARI KOLOM 14 (DISAMAKAN DIREK LINK)
        var rawLogo = data[i][13] || "";
        var logoUrl = typeof getDirectImageUrl === 'function' ? getDirectImageUrl(rawLogo) : rawLogo;

        var adminToken = createSessionToken({ role: "ADMIN", username: dbUser, dbId: extractedDbId });

        return {
          status: "SUCCESS",
          role: "ADMIN",
          username: dbUser,
          namaToko: data[i][1] || "Toko Gadai",
          emailAdmin: data[i][2] || "",
          dbId: extractedDbId,
          noWa: data[i][3] || "",
          statusAkun: statusAkun,
          trialUntil: isNaN(expDate.getTime()) ? "-" : Utilities.formatDate(expDate, "ICT", "dd MMMM yyyy"),
          sisaHari: sisaHari,
          logoUrl: logoUrl,
          sessionToken: adminToken,
          pesan: "Login Berhasil!"
        };
      }
    }
    return { status: "FAILED", pesan: "Username atau Password salah!" };
  } catch (err) {
    return { status: "FAILED", pesan: "Error Server: " + err.toString() };
  }
}

function buatTokoBaru(namaToko, email, noWa, alamat, username, password) {
  try {
    if (!namaToko || !email || !noWa || !alamat || !username || !password) {
      return { status: "FAILED", pesan: "Semua kolom pendaftaran wajib diisi!" };
    }
    if (String(password).trim().length < 6) {
      return { status: "FAILED", pesan: "Password minimal 6 karakter!" };
    }

    var sheet = getMasterSheet();
    var lastRow = sheet.getLastRow();
    var cleanUser = String(username).trim().toLowerCase();
    var cleanWa = formatNoHp62(noWa);

    if (lastRow > 1) {
      var users = sheet.getRange(2, 6, lastRow - 1, 1).getValues();
      for (var i = 0; i < users.length; i++) {
        var existingUser = users[i][0] ? String(users[i][0]).trim().toLowerCase() : "";
        if (existingUser === cleanUser) {
          return { status: "FAILED", pesan: "Username sudah digunakan!" };
        }
      }
    }

    var rootFolders = DriveApp.getFoldersByName("KU-GADAI-APP");
    var rootFolder = rootFolders.hasNext() ? rootFolders.next() : DriveApp.createFolder("KU-GADAI-APP");
    try { rootFolder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}

    var tokoFolder = rootFolder.createFolder(namaToko);
    try { tokoFolder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}

    var fileName = "db_" + namaToko.toLowerCase().replace(/[^a-z0-9]/g, '_');
    var dbSs = SpreadsheetApp.create(fileName);
    var dbFile = DriveApp.getFileById(dbSs.getId());

    dbFile.moveTo(tokoFolder);
    try { dbFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}

    var dbSheet = dbSs.getActiveSheet();
    dbSheet.setName("Data_Transaksi");
    dbSheet.appendRow(HEADERS_TRANSAKSI);

    var nasabahSheet = dbSs.insertSheet("Data_Nasabah");
    nasabahSheet.appendRow([
      "NIK", "Nama Nasabah", "No WA", "Nama Darurat", "WA Darurat", "Alamat KTP", "Alamat Domisili", "Tanggal Terdaftar"
    ]);

    var keuanganSheet = dbSs.insertSheet("Data_Keuangan");
    keuanganSheet.appendRow(HEADERS_KEUANGAN);

    var today = new Date();
    var expiredDate = new Date(today.getTime() + 10 * 24 * 60 * 60 * 1000);
    var folderLinkFormula = '=HYPERLINK("' + tokoFolder.getUrl() + '", "📁 Buka Folder Drive")';
    var dbLinkFormula = '=HYPERLINK("' + dbSs.getUrl() + '", "📊 Buka Database Sheet")';

    var hashedPass = hashPassword(String(password).trim());

    sheet.appendRow([
      today, namaToko, email, cleanWa, alamat,
      username, hashedPass, expiredDate, "TRIAL 10 HARI",
      folderLinkFormula, dbLinkFormula
    ]);

    // Email konfirmasi TIDAK lagi menyertakan password plaintext
    kirimEmailKonfirmasi(namaToko, email, cleanWa, alamat, username, expiredDate, tokoFolder.getUrl(), dbSs.getUrl());

    return {
      status: "SUCCESS",
      pesan: 'Registrasi Berhasil! Trial 10 Hari Aktif & rincian akun dikirim ke email.'
    };
  } catch (err) {
    return { status: "FAILED", pesan: "Gagal Pendaftaran: " + err.toString() };
  }
}

function kirimEmailKonfirmasi(namaToko, targetEmail, noWa, alamat, username, expiredDate, folderUrl, dbUrl) {
  var tz = getScriptTz();
  var tglDaftarStr = Utilities.formatDate(new Date(), tz, "dd MMMM yyyy HH:mm");
  var tglExpStr = Utilities.formatDate(new Date(expiredDate), tz, "dd MMMM yyyy");

  var devCfg = getDevSettingsConfig();

  var ccList = [];
  if (devCfg.emailDev) ccList.push(devCfg.emailDev);
  if (devCfg.ccEmails) {
    var splitted = devCfg.ccEmails.split(",");
    for (var c = 0; c < splitted.length; c++) {
      var cleanCc = splitted[c].trim();
      if (cleanCc && ccList.indexOf(cleanCc) === -1) {
        ccList.push(cleanCc);
      }
    }
  }
  var ccString = ccList.join(",");

  var devContactHtml = "";
  if (devCfg.showContact) {
    devContactHtml = '<div style="margin-top: 15px; padding-top: 12px; border-top: 1px dashed #334155; font-size: 12px; color: #94a3b8;">' +
      '<b>Pusat Bantuan & Layanan Support Developer:</b><br>' +
      '✉️ Email Support: <b style="color: #38bdf8;">' + (devCfg.emailDev || "-") + '</b><br>' +
      '📞 Hotline / WhatsApp Support: <b style="color: #38bdf8;">' + (devCfg.phoneDev || "-") + '</b>' +
      '</div>';
  }

  var htmlTemplate =
    '<div style="font-family: \'Plus Jakarta Sans\', Helvetica, Arial, sans-serif; max-width: 620px; margin: 0 auto; background: #0f172a; color: #f8fafc; border-radius: 16px; padding: 32px; border: 1px solid #1e293b; box-shadow: 0 10px 25px rgba(0,0,0,0.5);">' +
      '<div style="text-align: center; margin-bottom: 25px; border-bottom: 1px solid #1e293b; padding-bottom: 20px;">' +
        '<div style="background: linear-gradient(135deg, #10b981, #06b6d4); display: inline-block; padding: 10px 22px; border-radius: 12px; font-weight: 800; font-size: 22px; color: white; letter-spacing: 1px;">KU-GADAI PRO</div>' +
        '<h2 style="color: #10b981; margin-top: 16px; font-size: 18px; font-weight: 700;">Konfirmasi Pendaftaran System SaaS</h2>' +
        '<p style="color: #94a3b8; font-size: 12px; margin-top: 4px;">Selamat datang di Layanan Informasi & Akuntansi Gadai Terintegrasi</p>' +
      '</div>' +

      '<div style="background: #1e293b; padding: 20px; border-radius: 12px; margin-bottom: 20px; border: 1px solid rgba(255,255,255,0.05);">' +
        '<h4 style="color: #38bdf8; margin-top: 0; margin-bottom: 14px; font-size: 14px; text-transform: uppercase; letter-spacing: 0.5px; border-bottom: 1px dashed rgba(255,255,255,0.1); padding-bottom: 6px;">📋 Rincian Identitas Pendaftar</h4>' +
        '<table style="width: 100%; border-collapse: collapse; font-size: 13px; color: #f8fafc;">' +
          '<tr><td style="padding: 5px 0; color: #94a3b8; width: 38%;">Nama Usaha / Toko</td><td style="padding: 5px 0;">: <b>' + namaToko + '</b></td></tr>' +
          '<tr><td style="padding: 5px 0; color: #94a3b8;">Email Terdaftar</td><td style="padding: 5px 0;">: ' + targetEmail + '</td></tr>' +
          '<tr><td style="padding: 5px 0; color: #94a3b8;">No. WhatsApp Admin</td><td style="padding: 5px 0;">: ' + noWa + '</td></tr>' +
          '<tr><td style="padding: 5px 0; color: #94a3b8;">Alamat Operasional</td><td style="padding: 5px 0;">: ' + alamat + '</td></tr>' +
          '<tr><td style="padding: 5px 0; color: #94a3b8;">Waktu Pendaftaran</td><td style="padding: 5px 0;">: ' + tglDaftarStr + ' WIB</td></tr>' +
        '</table>' +
      '</div>' +

      '<div style="background: #1e293b; padding: 20px; border-radius: 12px; margin-bottom: 20px; border: 1px solid rgba(16, 185, 129, 0.3);">' +
        '<h4 style="color: #10b981; margin-top: 0; margin-bottom: 14px; font-size: 14px; text-transform: uppercase; letter-spacing: 0.5px; border-bottom: 1px dashed rgba(255,255,255,0.1); padding-bottom: 6px;">🔑 Akses Login & Masa Aktif</h4>' +
        '<table style="width: 100%; border-collapse: collapse; font-size: 13px; color: #f8fafc;">' +
          '<tr><td style="padding: 5px 0; color: #94a3b8; width: 38%;">Username Login</td><td style="padding: 5px 0;"><code style="background: #0f172a; padding: 4px 8px; border-radius: 6px; color: #38bdf8; font-weight: bold;">' + username + '</code></td></tr>' +
          '<tr><td style="padding: 5px 0; color: #94a3b8;">Password Login</td><td style="padding: 5px 0;"><span style="color: #94a3b8; font-style: italic;">(Terenkripsi &amp; sesuai yang Anda daftarkan)</span></td></tr>' +
          '<tr><td style="padding: 5px 0; color: #94a3b8;">Paket Berlangganan</td><td style="padding: 5px 0;"><b style="color: #f59e0b;">FREE TRIAL 10 HARI</b></td></tr>' +
          '<tr><td style="padding: 5px 0; color: #94a3b8;">Berlaku Sampai Hari</td><td style="padding: 5px 0;"><b style="color: #f59e0b;">' + tglExpStr + '</b></td></tr>' +
        '</table>' +
      '</div>' +

      '<div style="text-align: center; margin-top: 25px; padding-top: 20px; border-top: 1px solid #1e293b;">' +
        '<p style="font-size: 12px; color: #94a3b8; margin: 0;">Simpan email ini baik-baik sebagai bukti pendaftaran resmi akun Anda.</p>' +
        devContactHtml +
        '<p style="font-size: 11px; color: #64748b; margin-top: 18px; font-weight: 600; letter-spacing: 0.5px;">' +
          'Developed by <span style="color: #10b981;">Ardinakadigital</span>' +
        '</p>' +
      '</div>' +
    '</div>';

  var sendObj = {
    to: targetEmail,
    subject: "🔑 Rincian Akun & Konfirmasi Pendaftaran KU-GADAI Pro - " + namaToko,
    htmlBody: htmlTemplate
  };

  if (ccString) {
    sendObj.cc = ccString;
  }

  MailApp.sendEmail(sendObj);
}

/**
 * Reset password aman: membuat password sementara baru, menyimpannya dalam bentuk
 * hash SHA-256 ke Pendaftaran_Global, lalu mengirimkannya ke email terverifikasi.
 */
function resetDanKirimPasswordSementara(rowNum, namaToko, targetEmail, username) {
  var sheet = getMasterSheet();
  var tempPass = generateTempPassword(10);
  sheet.getRange(rowNum, 7).setValue(hashPassword(tempPass));
  kirimEmailPasswordDirect(namaToko, targetEmail, username, tempPass, true);
  return tempPass;
}

function prosesLupaPassword(usernameInput, emailInput, phoneInput) {
  try {
    var uIn = String(usernameInput || "").trim().toLowerCase();
    var eIn = String(emailInput || "").trim().toLowerCase();
    var pIn = formatNoHp62(phoneInput);

    if (!eIn || !pIn) {
      return { status: "FAILED", pesan: "Email dan Nomor Handphone wajib diisi!" };
    }

    var sheet = getMasterSheet();
    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { status: "FAILED", pesan: "Belum ada toko terdaftar di sistem!" };

    var data = sheet.getRange(2, 1, lastRow - 1, 11).getValues();

    for (var i = 0; i < data.length; i++) {
      var dbNamaToko = data[i][1] || "Toko Gadai";
      var dbEmail    = data[i][2] ? String(data[i][2]).trim().toLowerCase() : "";
      var dbPhone    = formatNoHp62(data[i][3]);
      var dbUser     = data[i][5] ? String(data[i][5]).trim() : "";

      if (uIn !== "" && dbUser.toLowerCase() === uIn && dbEmail === eIn && dbPhone === pIn) {
        resetDanKirimPasswordSementara(i + 2, dbNamaToko, dbEmail, dbUser);
        return {
          status: "SUCCESS_DIRECT",
          pesan: "Data Anda terverifikasi cocok! Password sementara baru telah dikirimkan ke email: " + dbEmail + ". Segera ganti password setelah login."
        };
      }
    }

    var matchedRow = null;
    for (var j = 0; j < data.length; j++) {
      var dbE = data[j][2] ? String(data[j][2]).trim().toLowerCase() : "";
      var dbP = formatNoHp62(data[j][3]);

      if (dbE === eIn && dbP === pIn) {
        matchedRow = data[j];
        break;
      }
    }

    if (matchedRow) {
      return {
        status: "NEED_APPROVAL_OPTION",
        pesan: "Email dan Nomor HP terdaftar cocok, tetapi Username tidak sesuai atau Anda lupa Username. Silakan centang Opsi Approval ke Developer agar dapat diproses & dikonfirmasi oleh Developer.",
        matchedNamaToko: matchedRow[1] || "Toko Gadai",
        matchedUser: matchedRow[5] || ""
      };
    }

    return {
      status: "FAILED",
      pesan: "Data Email dan Nomor Handphone tidak cocok dengan database toko terdaftar mana pun!"
    };

  } catch (err) {
    return { status: "FAILED", pesan: "Error Server Reset Password: " + err.toString() };
  }
}

function ajukanRequestResetPasswordDev(usernameInput, emailInput, phoneInput) {
  try {
    var uIn = String(usernameInput || "").trim();
    var eIn = String(emailInput || "").trim().toLowerCase();
    var pIn = formatNoHp62(phoneInput);

    var sheetMaster = getMasterSheet();
    var lastRowM = sheetMaster.getLastRow();
    if (lastRowM <= 1) return { status: "FAILED", pesan: "Sistem belum memiliki data pendaftar!" };

    var dataM = sheetMaster.getRange(2, 1, lastRowM - 1, 11).getValues();
    var dbNamaToko = "Tidak Diketahui";
    var dbUserReal = "-";

    for (var i = 0; i < dataM.length; i++) {
      var dbE = dataM[i][2] ? String(dataM[i][2]).trim().toLowerCase() : "";
      var dbP = formatNoHp62(dataM[i][3]);
      if (dbE === eIn && dbP === pIn) {
        dbNamaToko = dataM[i][1] || "Toko Gadai";
        dbUserReal = dataM[i][5] || "";
        break;
      }
    }

    var sheetReq = getResetReqSheet();
    var reqId = "REQ-PWD-" + Math.floor(100000 + Math.random() * 900000);
    var now = new Date();

    // Tidak menyimpan password di tabel Request_Reset_Password
    sheetReq.appendRow([
      reqId,
      now,
      uIn || "(Lupa User)",
      eIn,
      pIn,
      dbNamaToko,
      dbUserReal,
      "RESET_PENDING",
      "MENUNGGU_APPROVAL",
      "Diajukan dari portal login"
    ]);

    var devCfg = getDevSettingsConfig();
    if (devCfg.emailDev) {
      var htmlDev =
        '<div style="font-family: Arial, sans-serif; padding: 20px; background: #0f172a; color: #f8fafc; border-radius: 12px;">' +
          '<h3 style="color: #f59e0b;">🔔 Permohonan Approval Reset Password Masuk</h3>' +
          '<p>Ada pendaftar mengajukan permohonan pemulihan akun/lupa user:</p>' +
          '<ul>' +
            '<li><b>ID Request:</b> ' + reqId + '</li>' +
            '<li><b>Nama Toko:</b> ' + dbNamaToko + '</li>' +
            '<li><b>Username Input User:</b> ' + (uIn || "LUPA USER") + '</li>' +
            '<li><b>Username Asli Database:</b> ' + dbUserReal + '</li>' +
            '<li><b>Email Pendaftar:</b> ' + eIn + '</li>' +
            '<li><b>No WA / HP Pendaftar:</b> ' + pIn + '</li>' +
          '</ul>' +
          '<p>Silakan buka <b>Control Center Developer</b> pada tab <i>Request Lupa Password</i> untuk menyetujui (sistem akan otomatis membuat password sementara baru) atau menolak permohonan ini.</p>' +
        '</div>';

      MailApp.sendEmail({
        to: devCfg.emailDev,
        subject: "🚨 [APPROVAL DEV] Request Lupa Password / User - " + dbNamaToko,
        htmlBody: htmlDev
      });
    }

    return {
      status: "SUCCESS",
      pesan: "Permohonan Approval berhasil dikirim ke Control Center Developer & Email Developer. Developer akan memverifikasi dan mengonfirmasi ke Email / WhatsApp Anda!"
    };

  } catch (err) {
    return { status: "FAILED", pesan: "Gagal kirim permohonan: " + err.toString() };
  }
}

function kirimEmailPasswordDirect(namaToko, targetEmail, username, passwordSementara, isTemp) {
  var devCfg = getDevSettingsConfig();
  var labelPass = isTemp ? "Password Sementara" : "Password Login";
  var catatanTambahan = isTemp
    ? '<p style="color: #f59e0b; font-size: 12px; margin-top: 10px;">⚠️ Demi keamanan, segera ganti password sementara ini melalui menu <b>Pengaturan Toko</b> setelah Anda berhasil login.</p>'
    : '';

  var htmlBody =
    '<div style="font-family: \'Plus Jakarta Sans\', Arial, sans-serif; max-width: 600px; margin: 0 auto; background: #0f172a; color: #f8fafc; border-radius: 16px; padding: 30px; border: 1px solid #1e293b;">' +
      '<div style="text-align: center; border-bottom: 1px solid #1e293b; padding-bottom: 15px; margin-bottom: 20px;">' +
        '<div style="background: linear-gradient(135deg, #10b981, #06b6d4); display: inline-block; padding: 8px 18px; border-radius: 10px; font-weight: 800; font-size: 18px; color: white;">KU-GADAI PRO</div>' +
        '<h3 style="color: #38bdf8; margin-top: 10px;">Informasi Pemulihan Password &amp; Akses Akun</h3>' +
      '</div>' +
      '<div style="background: #1e293b; padding: 20px; border-radius: 12px; font-size: 13px; line-height: 1.6;">' +
        '<p>Halo Admin <b>' + namaToko + '</b>,</p>' +
        '<p>Berikut adalah rincian kredensial akun login Anda yang telah direset:</p>' +
        '<table style="width: 100%; border-collapse: collapse; margin: 15px 0; background: #0f172a; padding: 12px; border-radius: 8px;">' +
          '<tr><td style="padding: 6px; color: #94a3b8;">Username Login</td><td style="padding: 6px;"><code style="color: #38bdf8; font-weight: bold;">' + username + '</code></td></tr>' +
          '<tr><td style="padding: 6px; color: #94a3b8;">' + labelPass + '</td><td style="padding: 6px;"><code style="color: #f43f5e; font-weight: bold;">' + passwordSementara + '</code></td></tr>' +
        '</table>' +
        catatanTambahan +
        '<p>Gunakan kredensial di atas untuk masuk ke Dashboard Admin KU-GADAI Pro.</p>' +
      '</div>' +
      '<div style="text-align: center; margin-top: 20px; font-size: 11px; color: #64748b;">Developed by Ardinakadigital</div>' +
    '</div>';

  var sendObj = {
    to: targetEmail,
    subject: "🔑 [PEMULIHAN AKUN] Reset Password KU-GADAI Pro - " + namaToko,
    htmlBody: htmlBody
  };

  if (devCfg.emailDev) sendObj.cc = devCfg.emailDev;
  MailApp.sendEmail(sendObj);
}
