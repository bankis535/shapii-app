function getEnvConfig(key, fallback) {
  try {
    const val = PropertiesService.getScriptProperties().getProperty(key);
    if (val !== null && String(val).trim() !== "") return String(val).trim();
  } catch (_) {}
  return fallback !== undefined ? fallback : "";
}

function getTargetSpreadsheet() {
  const envSsId = getEnvConfig("SPREADSHEET_ID", "");
  if (envSsId) return SpreadsheetApp.openById(envSsId);
  return SpreadsheetApp.getActiveSpreadsheet();
}

function hashSecret(plainText) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(plainText || ""), Utilities.Charset.UTF_8);
  return bytes.map(b => ("0" + ((b + 256) % 256).toString(16)).slice(-2)).join("");
}

function withLock(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

function setupDatabaseSheets() {
  const ss = getTargetSpreadsheet();
  if (!ss) throw new Error("Spreadsheet tidak ditemukan.");

  const schemas = {
    Users: ["ID_User", "Nama_Lengkap", "Username", "Email", "Nomor_WhatsApp", "Kata_Sandi", "Alamat", "Saldo_Saga", "Waktu_Daftar"],
    Products: [
      "ID_Produk", "Pemilik_Username", "Kategori", "Nama_Produk", "Nama_Merchant",
      "Harga", "Stok", "Nomor_WA", "URL_Gambar", "URL_Video", "Deskripsi",
      "Toko_Lat", "Toko_Lng", "Jam_Buka", "Jam_Tutup", "Status_Toko", "Waktu_Input"
    ],
    Orders: [
      "ID_Pesanan", "Username_Pembeli", "Nama_Pembeli", "WA_Pembeli",
      "Rincian_Item", "Total_Harga", "Metode_Bayar", "Alamat_Catatan",
      "Status_Pesanan", "Waktu_Transaksi", "Status_Bayar", "Driver_Bertugas", "Pembeli_Lat", "Pembeli_Lng"
    ],
    Kurir: [
      "ID_Log", "ID_Pesanan", "Nama_Driver", "Nama_Pembeli", "WA_Pembeli",
      "Alamat_Kirim", "Rincian_Item", "Total_Harga", "Metode_Bayar",
      "Status_Pengiriman", "Waktu_Konfirmasi_Kurir"
    ],
    Messages: ["ID_Pesan", "Username", "Nama_Pengirim", "Nomor_WA", "Peran_Pengirim", "Isi_Pesan", "Waktu_Kirim"],
    Settings: ["Key", "Value", "Keterangan"],
    SagaLedger: ["ID_Mutasi", "Username", "Tipe", "Jumlah_Saga", "Saldo_Setelah", "Keterangan", "Waktu_Catat"],
    MiningSessions: ["ID_Sesi", "Username", "Mulai_Epoch", "Durasi_Detik", "Estimasi_Reward", "Status_Sesi", "Waktu_Mulai", "Waktu_Klaim"],
    MerchantSubscriptions: ["ID_Langganan", "Username", "Paket", "Bulan", "Tarif_Rp", "Mulai_ISO", "Berakhir_ISO", "Waktu_Update"]
  };

  const defaultSettings = [
    ["qrUrl", "https://api.qrserver.com/v1/create-qr-code/?size=300x300&data=SHAPII-QRIS", "Direct link gambar QRIS"],
    ["accountName", "SHAPII OFFICIAL", "Nama pemilik QRIS / Rekening"],
    ["accountInfo", "QRIS All Payment / BCA 1234567890", "Info rekening / pembayaran"],
    ["adminWa", "6281234567890", "Nomor WA admin (awali 62)"],
    ["kurirPass", "Budi:1111, Sari:2222, Andi:3333", "Daftar driver & sandi (Format Nama:Sandi, pisah koma)"],
    ["ongkirLat", "-6.914744", "Latitude titik asal cadangan (GPS)"],
    ["ongkirLng", "109.726376", "Longitude titik asal cadangan (GPS)"],
    ["ongkirKurang1Km", "5000", "Tarif ongkir jika jarak kurang dari 1 km (Rp)"],
    ["ongkir1Km", "8000", "Tarif ongkir untuk jarak 1 km (Rp)"],
    ["ongkirPerKm", "3000", "Penambahan tarif per 1 km berikutnya (Rp)"],
    ["ongkir", "8000", "Tarif ongkir cadangan jika GPS tidak tersedia (Rp)"],
    ["subPrice1Month", "25000", "Tarif paket langganan merchant 1 Bulan (Rp)"],
    ["subPrice3Month", "65000", "Tarif paket langganan merchant 3 Bulan (Rp)"],
    ["subPrice6Month", "120000", "Tarif paket langganan merchant 6 Bulan (Rp)"],
    ["subPrice1Year", "210000", "Tarif paket langganan merchant 1 Tahun (Rp)"],
    ["marqueeText", "🚀 Selamat datang di SHAPII — Makanan, Minuman, Warung, Digital & Layanan Jasa UMKM!", "Teks berjalan di Home"],
    ["video1Url", "https://commondatastorage.googleapis.com/gtv-videos-bucket/sample/ForBiggerBlazes.mp4", "Direct link Video Iklan 1"],
    ["video2Url", "https://commondatastorage.googleapis.com/gtv-videos-bucket/sample/ElephantsDream.mp4", "Direct link Video Iklan 2"],
    ["video3Url", "https://commondatastorage.googleapis.com/gtv-videos-bucket/sample/ForBiggerEscapes.mp4", "Direct link Video Iklan 3"]
  ];

  Object.keys(schemas).forEach(name => {
    let sheet = ss.getSheetByName(name);
    if (!sheet) {
      sheet = ss.insertSheet(name);
      sheet.appendRow(schemas[name]);
      if (name === "Settings") {
        defaultSettings.forEach(row => sheet.appendRow(row));
      }
    } else {
      const currentLastCol = sheet.getLastColumn();
      if (currentLastCol < schemas[name].length) {
        sheet.getRange(1, 1, 1, schemas[name].length).setValues([schemas[name]]);
      }
      if (name === "Settings") {
        const lastRow = sheet.getLastRow();
        const existingKeys = new Set();
        if (lastRow > 1) {
          sheet.getRange(2, 1, lastRow - 1, 1).getValues().forEach(r => {
            const k = String(r[0] || "").trim();
            if (k) existingKeys.add(k);
          });
        }
        defaultSettings.forEach(row => {
          if (!existingKeys.has(row[0])) sheet.appendRow(row);
        });
      }
    }
  });
}

function getRandomAdUrlFromSheet(ss) {
  const sheet = ss.getSheetByName("Iklan");
  if (!sheet || sheet.getLastRow() < 2) return "";
  const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues();
  const links = values
    .map(row => String(row[0] || "").trim())
    .filter(url => url.startsWith("http"));
  if (!links.length) return "";
  return links[Math.floor(Math.random() * links.length)];
}

function parseKurirAccounts(rawPass) {
  const text = String(rawPass || "").trim();
  if (!text) return [{ driver: "Kurir", pass: "kurir123" }];
  const entries = text.split(/[\n,]+/).map(s => s.trim()).filter(Boolean);
  const accounts = [];
  entries.forEach((item, idx) => {
    const colonIdx = item.indexOf(":");
    if (colonIdx > 0) {
      const driver = item.slice(0, colonIdx).trim();
      const pass = item.slice(colonIdx + 1).trim();
      if (driver && pass) accounts.push({ driver, pass });
    } else {
      accounts.push({ driver: "Driver " + (idx + 1), pass: item });
    }
  });
  return accounts.length ? accounts : [{ driver: "Kurir", pass: text }];
}

function findKurirByPass(password, driverName) {
  const cfg = getSettings();
  const accounts = parseKurirAccounts(cfg.kurirPass);
  const inputPass = String(password || "").trim();
  const inputName = String(driverName || "").trim().toLowerCase();
  return accounts.find(acc => {
    const passMatch = acc.pass === inputPass;
    if (!inputName) return passMatch;
    return passMatch && acc.driver.toLowerCase() === inputName;
  }) || null;
}

function getUserSagaBalance(ss, username) {
  const uname = String(username || "").trim().toLowerCase();
  if (!uname) return 0;
  const ledgerSheet = ss.getSheetByName("SagaLedger");
  if (ledgerSheet && ledgerSheet.getLastRow() > 1) {
    const rows = ledgerSheet.getDataRange().getValues();
    for (let i = rows.length - 1; i >= 1; i--) {
      if (String(rows[i][1] || "").trim().toLowerCase() === uname) {
        return Number(rows[i][4] || 0);
      }
    }
  }
  const usersSheet = ss.getSheetByName("Users");
  if (usersSheet && usersSheet.getLastRow() > 1) {
    const rows = usersSheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][2] || "").trim().toLowerCase() === uname) {
        return Number(rows[i][7] || 0);
      }
    }
  }
  return 0;
}

function setUserSagaBalance(ss, username, nextBal) {
  const uname = String(username || "").trim().toLowerCase();
  const usersSheet = ss.getSheetByName("Users");
  if (!usersSheet || usersSheet.getLastRow() < 2) return;
  const rows = usersSheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][2] || "").trim().toLowerCase() === uname) {
      usersSheet.getRange(i + 1, 8).setValue(Number(nextBal));
      break;
    }
  }
}

function recordSagaMutation(ss, username, type, delta, note) {
  const cur = getUserSagaBalance(ss, username);
  const next = Math.max(0, cur + Number(delta || 0));
  const nowStr = Utilities.formatDate(new Date(), "Asia/Jakarta", "yyyy-MM-dd HH:mm:ss");
  ss.getSheetByName("SagaLedger").appendRow([
    "SAGA-" + Utilities.getUuid().slice(0, 8).toUpperCase(),
    username,
    type,
    Number(delta || 0),
    next,
    note || "",
    nowStr
  ]);
  setUserSagaBalance(ss, username, next);
  return next;
}

function getMerchantSubscriptionForUser(ss, username) {
  const uname = String(username || "").trim().toLowerCase();
  const sheet = ss.getSheetByName("MerchantSubscriptions");
  if (!sheet || sheet.getLastRow() < 2) return null;
  const rows = sheet.getDataRange().getValues();
  for (let i = rows.length - 1; i >= 1; i--) {
    if (String(rows[i][1] || "").trim().toLowerCase() === uname) {
      return {
        id: rows[i][0],
        username: rows[i][1],
        planLabel: rows[i][2],
        months: Number(rows[i][3] || 1),
        price: Number(rows[i][4] || 0),
        activatedAt: String(rows[i][5] || ""),
        expiresAt: String(rows[i][6] || "")
      };
    }
  }
  return null;
}

function upsertSettingKey(sheet, key, value) {
  const cleanKey = String(key || "").trim();
  if (!cleanKey) return;
  const lastRow = sheet.getLastRow();
  for (let i = 2; i <= lastRow; i++) {
    if (String(sheet.getRange(i, 1).getValue() || "").trim() === cleanKey) {
      sheet.getRange(i, 2).setValue(value);
      return;
    }
  }
  sheet.appendRow([cleanKey, value, "Pengaturan aplikasi"]);
}

function doGet(e) {
  setupDatabaseSheets();
  const ss = getTargetSpreadsheet();
  const action = (e && e.parameter && e.parameter.action) || "getAllData";
  const username = (e && e.parameter && e.parameter.username) ? String(e.parameter.username).trim() : "";

  if (action === "getRandomAd") {
    const videoUrl = getRandomAdUrlFromSheet(ss);
    return jsonResponse({
      status: videoUrl ? "ok" : "error",
      videoUrl: videoUrl
    });
  }

  if (action === "getAllData" || action === "getData") {
    return jsonResponse({
      status: "success",
      settings: getSettings(),
      products: getProducts(),
      orders: getOrders(),
      messages: getMessages(),
      kurirLogs: getKurirLogs(),
      sagaBalance: username ? getUserSagaBalance(ss, username) : 0,
      merchantSubscription: username ? getMerchantSubscriptionForUser(ss, username) : null
    });
  }
  return jsonResponse({ status: "error", message: "Aksi tidak dikenal" });
}

function doPost(e) {
  setupDatabaseSheets();
  const ss = getTargetSpreadsheet();
  let body = {};
  try {
    body = JSON.parse((e && e.postData && e.postData.contents) || "{}");
  } catch (err) {
    return jsonResponse({ status: "error", message: "Format JSON tidak valid" });
  }
  const action = body.action;

  if (action === "getAllData" || action === "getData") {
    const uname = String(body.username || "").trim();
    return jsonResponse({
      status: "success",
      settings: getSettings(),
      products: getProducts(),
      orders: getOrders(),
      messages: getMessages(),
      kurirLogs: getKurirLogs(),
      sagaBalance: uname ? getUserSagaBalance(ss, uname) : 0,
      merchantSubscription: uname ? getMerchantSubscriptionForUser(ss, uname) : null
    });
  }

  if (action === "updateSettings") {
    return withLock(() => {
      const sheet = ss.getSheetByName("Settings");
      ["subPrice1Month", "subPrice3Month", "subPrice6Month", "subPrice1Year"].forEach(k => {
        if (body[k] !== undefined) upsertSettingKey(sheet, k, Number(body[k]));
      });
      return jsonResponse({ status: "success" });
    });
  }

  if (action === "register") {
    return withLock(() => {
      const usersSheet = ss.getSheetByName("Users");
      const rows = usersSheet.getDataRange().getValues();
      const uname = String(body.username || "").trim().toLowerCase();
      if (!uname || !body.password) {
        return jsonResponse({ status: "error", message: "Username dan kata sandi wajib diisi." });
      }
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][2] || "").trim().toLowerCase() === uname) {
          return jsonResponse({ status: "error", message: "Username sudah digunakan." });
        }
      }
      const newId = body.id || "USR-" + Date.now();
      usersSheet.appendRow([
        newId,
        body.fullname, uname, body.email || "", body.wa,
        hashSecret(body.password), body.address || "", 0, new Date().toISOString()
      ]);
      return jsonResponse({
        status: "success",
        user: {
          id: newId,
          fullname: body.fullname,
          username: uname,
          email: body.email || "",
          wa: body.wa,
          address: body.address || ""
        }
      });
    });
  }

  if (action === "login") {
    const rows = ss.getSheetByName("Users").getDataRange().getValues();
    const ident = String(body.identity || "").trim().toLowerCase();
    const rawPass = String(body.password || "");
    const hashedPass = hashSecret(rawPass);
    for (let i = 1; i < rows.length; i++) {
      const rowUser = String(rows[i][2] || "").trim().toLowerCase();
      const rowEmail = String(rows[i][3] || "").trim().toLowerCase();
      const rowWa = String(rows[i][4] || "").trim().toLowerCase();
      const storedPass = String(rows[i][5] || "");
      const passOk = storedPass === hashedPass || storedPass === rawPass;
      if ((rowUser === ident || rowEmail === ident || rowWa === ident) && passOk) {
        if (storedPass === rawPass) {
          ss.getSheetByName("Users").getRange(i + 1, 6).setValue(hashedPass);
        }
        return jsonResponse({
          status: "success",
          user: { id: rows[i][0], fullname: rows[i][1], username: rows[i][2], email: rows[i][3], wa: rows[i][4], address: rows[i][6] }
        });
      }
    }
    return jsonResponse({ status: "error", message: "Akun tidak ditemukan atau sandi salah" });
  }

  if (action === "verifyKurir" || action === "loginCourier") {
    const matched = findKurirByPass(body.password, body.driverName);
    if (matched) {
      return jsonResponse({
        status: "success",
        driverName: matched.driver,
        kurirPass: matched.pass
      });
    }
    return jsonResponse({ status: "error", message: "Sandi kurir salah" });
  }

  if (action === "subscribeMerchant") {
    return withLock(() => {
      const uname = String(body.username || "").trim();
      if (!uname) return jsonResponse({ status: "error", message: "Username wajib ada." });
      const months = Number(body.months || 1);
      const cfg = getSettings();
      const defaultPrices = {
        1: Number(cfg.subPrice1Month || 25000),
        3: Number(cfg.subPrice3Month || 65000),
        6: Number(cfg.subPrice6Month || 120000),
        12: Number(cfg.subPrice1Year || 210000)
      };
      const price = Number(body.price !== undefined ? body.price : (defaultPrices[months] || defaultPrices[1]));
      const now = new Date();
      const exp = new Date(now.getTime());
      exp.setMonth(exp.getMonth() + months);
      const idSub = "SUB-" + Utilities.getUuid().slice(0, 8).toUpperCase();
      ss.getSheetByName("MerchantSubscriptions").appendRow([
        idSub, uname, body.planLabel || (months + " Bulan"), months, price, now.toISOString(), exp.toISOString(), now.toISOString()
      ]);
      return jsonResponse({
        status: "success",
        subscription: { id: idSub, username: uname, planLabel: body.planLabel || (months + " Bulan"), months, price, activatedAt: now.toISOString(), expiresAt: exp.toISOString() }
      });
    });
  }

  if (action === "claimAccruedSaga") {
    return withLock(() => {
      const uname = String(body.username || "").trim();
      const amt = Number(body.amount || 0);
      if (!uname || amt <= 0) return jsonResponse({ status: "error", message: "Data klaim tidak valid." });
      const nextBal = recordSagaMutation(ss, uname, "MINING_CLAIM", amt, "Klaim Validator Node 24 Jam");
      return jsonResponse({ status: "success", saldo: nextBal });
    });
  }

  if (action === "addProduct") {
    return withLock(() => {
      ss.getSheetByName("Products").appendRow([
        body.id || "PRD-" + Date.now(), body.owner, body.category || "Makanan", body.name, body.merchant,
        Number(body.price || 0), Number(body.stock !== undefined ? body.stock : 10), body.wa || "", body.image || "", body.video || "", body.desc || "",
        body.lat || "", body.lng || "", body.openTime || "08:00", body.closeTime || "21:00",
        body.storeStatus || "Buka", new Date().toISOString()
      ]);
      return jsonResponse({ status: "success" });
    });
  }

  if (action === "updateProduct") {
    return withLock(() => {
      const sheet = ss.getSheetByName("Products");
      const rows = sheet.getDataRange().getValues();
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0]) === String(body.id)) {
          const rowNum = i + 1;
          if (body.name !== undefined) sheet.getRange(rowNum, 4).setValue(body.name);
          if (body.merchant !== undefined) sheet.getRange(rowNum, 5).setValue(body.merchant);
          if (body.price !== undefined) sheet.getRange(rowNum, 6).setValue(Number(body.price));
          if (body.stock !== undefined) sheet.getRange(rowNum, 7).setValue(Number(body.stock));
          if (body.image !== undefined) sheet.getRange(rowNum, 9).setValue(body.image);
          if (body.video !== undefined) sheet.getRange(rowNum, 10).setValue(body.video);
          if (body.desc !== undefined) sheet.getRange(rowNum, 11).setValue(body.desc);
          if (body.lat !== undefined) sheet.getRange(rowNum, 12).setValue(body.lat);
          if (body.lng !== undefined) sheet.getRange(rowNum, 13).setValue(body.lng);
          if (body.openTime !== undefined) sheet.getRange(rowNum, 14).setValue(body.openTime);
          if (body.closeTime !== undefined) sheet.getRange(rowNum, 15).setValue(body.closeTime);
          if (body.storeStatus !== undefined) sheet.getRange(rowNum, 16).setValue(body.storeStatus);
          break;
        }
      }
      return jsonResponse({ status: "success" });
    });
  }

  if (action === "deleteProduct") {
    return withLock(() => {
      const sheet = ss.getSheetByName("Products");
      const rows = sheet.getDataRange().getValues();
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0]) === String(body.id)) {
          sheet.deleteRow(i + 1);
          break;
        }
      }
      return jsonResponse({ status: "success" });
    });
  }

  if (action === "createOrder") {
    return withLock(() => {
      const prodSheet = ss.getSheetByName("Products");
      const prodRows = prodSheet.getDataRange().getValues();
      const orderedItems = Array.isArray(body.items) ? body.items : [];

      for (const item of orderedItems) {
        const qtyNeeded = Number(item.qty || 0);
        if (qtyNeeded <= 0) continue;
        for (let i = 1; i < prodRows.length; i++) {
          if (String(prodRows[i][0]) === String(item.id)) {
            const curStock = Number(prodRows[i][6] || 0);
            if (curStock < qtyNeeded) {
              return jsonResponse({ status: "error", message: `Stok ${prodRows[i][3]} tidak mencukupi.` });
            }
          }
        }
      }

      for (const item of orderedItems) {
        const qtyNeeded = Number(item.qty || 0);
        if (qtyNeeded <= 0) continue;
        for (let i = 1; i < prodRows.length; i++) {
          if (String(prodRows[i][0]) === String(item.id)) {
            const curStock = Number(prodRows[i][6] || 0);
            prodSheet.getRange(i + 1, 7).setValue(Math.max(0, curStock - qtyNeeded));
          }
        }
      }

      const isCod = String(body.payment || "").toUpperCase().indexOf("COD") !== -1;
      const payStatus = isCod ? "COD" : "Belum Lunas";
      ss.getSheetByName("Orders").appendRow([
        body.id || "ORD-" + Math.floor(100000 + Math.random() * 900000),
        body.buyerUsername, body.buyerName, body.buyerWa,
        body.itemsSummary, Number(body.total || 0), body.payment, body.address,
        "Dikemas", body.date || new Date().toISOString(), payStatus, "", body.buyerLat || "", body.buyerLng || ""
      ]);
      return jsonResponse({ status: "success", statusPesanan: "Dikemas", statusBayar: payStatus });
    });
  }

  if (action === "updateOrderStatus") {
    return withLock(() => {
      const sheet = ss.getSheetByName("Orders");
      const rows = sheet.getDataRange().getValues();

      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0]) === String(body.id)) {
          const rowNum = i + 1;
          const currentStatus = String(rows[i][8] || "Dikemas").trim();
          const payStatus = String(rows[i][10] || "").trim().toLowerCase();
          const isPaidOrCod = payStatus === "lunas" || payStatus === "cod";
          const assignedDriver = String(rows[i][11] || "").trim();

          if (body.role === "courier") {
            const matchedDriver = findKurirByPass(body.kurirPass);
            if (!matchedDriver) {
              return jsonResponse({ status: "error", message: "Sandi driver tidak valid." });
            }
            if (body.status === "Diklaim") {
              if (currentStatus !== "Dikemas") {
                return jsonResponse({ status: "error", message: "Pesanan tidak lagi berstatus Dikemas." });
              }
              if (assignedDriver && assignedDriver !== matchedDriver.driver) {
                return jsonResponse({ status: "error", message: "Pesanan sudah diklaim kurir lain." });
              }
              sheet.getRange(rowNum, 9).setValue("Diklaim");
              sheet.getRange(rowNum, 12).setValue(matchedDriver.driver);
              const driverLabel = body.driverNote ? `${matchedDriver.driver} (${body.driverNote})` : matchedDriver.driver;
              logKurirAction(ss, rows[i], driverLabel, "Diklaim");
              return jsonResponse({ status: "success", statusPesanan: "Diklaim", driverName: matchedDriver.driver });
            }
            if (assignedDriver && assignedDriver !== matchedDriver.driver) {
              return jsonResponse({ status: "error", message: "Pesanan ini milik kurir lain." });
            }
            if (body.status === "Diambil") {
              if (!isPaidOrCod) return jsonResponse({ status: "error", message: "Pembayaran belum Lunas / COD." });
              sheet.getRange(rowNum, 9).setValue("Diambil");
              sheet.getRange(rowNum, 12).setValue(matchedDriver.driver);
              const driverLabel = body.driverNote ? `${matchedDriver.driver} (${body.driverNote})` : matchedDriver.driver;
              logKurirAction(ss, rows[i], driverLabel, "Diambil");
              return jsonResponse({ status: "success", statusPesanan: "Diambil", driverName: matchedDriver.driver });
            }
            if (body.status === "Dikirim") {
              if (!isPaidOrCod) return jsonResponse({ status: "error", message: "Pembayaran belum Lunas / COD." });
              sheet.getRange(rowNum, 9).setValue("Dikirim");
              sheet.getRange(rowNum, 12).setValue(matchedDriver.driver);
              const driverLabel = body.driverNote ? `${matchedDriver.driver} (${body.driverNote})` : matchedDriver.driver;
              logKurirAction(ss, rows[i], driverLabel, "Dikirim");
              return jsonResponse({ status: "success", statusPesanan: "Dikirim", driverName: matchedDriver.driver });
            }
            if (body.status === "Selesai") {
              if (!isPaidOrCod) return jsonResponse({ status: "error", message: "Pembayaran belum Lunas / COD." });
              if (currentStatus !== "Dikirim") return jsonResponse({ status: "error", message: "Pesanan harus Dikirim dahulu." });
              sheet.getRange(rowNum, 9).setValue("Selesai");
              sheet.getRange(rowNum, 12).setValue(matchedDriver.driver);
              const driverLabel = body.driverNote ? `${matchedDriver.driver} (${body.driverNote})` : matchedDriver.driver;
              logKurirAction(ss, rows[i], driverLabel, "Selesai");
              return jsonResponse({ status: "success", statusPesanan: "Selesai", driverName: matchedDriver.driver });
            }
          }

          if (body.status === "Selesai" && body.role === "buyer") {
            if (currentStatus === "Dikirim" && isPaidOrCod) {
              sheet.getRange(rowNum, 9).setValue("Selesai");
              logKurirAction(ss, rows[i], assignedDriver || "Pembeli", "Selesai");
              return jsonResponse({ status: "success", statusPesanan: "Selesai" });
            }
            return jsonResponse({ status: "error", message: "Pesanan hanya bisa diselesaikan setelah Dikirim." });
          }

          return jsonResponse({ status: "error", message: "Akses perubahan status ditolak." });
        }
      }
      return jsonResponse({ status: "error", message: "Pesanan tidak ditemukan" });
    });
  }

  if (action === "sendMessage") {
    ss.getSheetByName("Messages").appendRow([
      body.id || "MSG-" + Date.now(), body.username, body.senderName, body.wa, body.senderRole, body.text, body.time || new Date().toISOString()
    ]);
    return jsonResponse({ status: "success" });
  }

  if (action === "updateProfile") {
    return withLock(() => {
      const sheet = ss.getSheetByName("Users");
      const rows = sheet.getDataRange().getValues();
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][2]) === String(body.username)) {
          sheet.getRange(i + 1, 2).setValue(body.fullname);
          sheet.getRange(i + 1, 4).setValue(body.email);
          sheet.getRange(i + 1, 5).setValue(body.wa);
          sheet.getRange(i + 1, 7).setValue(body.address);
          break;
        }
      }
      return jsonResponse({ status: "success" });
    });
  }

  return jsonResponse({ status: "error", message: "Aksi POST tidak dikenal" });
}

function logKurirAction(ss, orderRow, driverName, statusLabel) {
  let kurirSheet = ss.getSheetByName("Kurir");
  if (!kurirSheet) {
    setupDatabaseSheets();
    kurirSheet = ss.getSheetByName("Kurir");
  }
  const waktu = Utilities.formatDate(new Date(), "Asia/Jakarta", "dd/MM/yyyy HH:mm:ss");
  kurirSheet.appendRow([
    "LOG-" + Date.now(),
    orderRow[0],
    driverName || "Kurir",
    orderRow[2],
    orderRow[3],
    orderRow[7],
    orderRow[4],
    orderRow[5],
    orderRow[6],
    statusLabel,
    waktu
  ]);
}

function onEdit(e) {
  if (!e || !e.source || !e.range) return;
  const sh = e.source.getActiveSheet();
  if (sh.getName() !== "Orders") return;
  const row = e.range.getRow();
  if (row <= 1) return;

  const payStatus = String(sh.getRange(row, 11).getValue()).trim().toLowerCase();
  const statusCell = sh.getRange(row, 9);
  const currentStatus = String(statusCell.getValue()).trim();

  if (payStatus !== "lunas" && payStatus !== "cod" && (currentStatus === "Diambil" || currentStatus === "Dikirim" || currentStatus === "Selesai")) {
    statusCell.setValue("Diklaim");
    return;
  }

  if (e.range.getColumn() === 9 && (currentStatus === "Diklaim" || currentStatus === "Diambil" || currentStatus === "Dikirim" || currentStatus === "Selesai")) {
    const orderRow = sh.getRange(row, 1, 1, 12).getValues()[0];
    const driverName = String(orderRow[11] || "").trim() || "Kurir";
    logKurirAction(e.source, orderRow, driverName, currentStatus);
  }
}

function getSettings() {
  const rows = getTargetSpreadsheet().getSheetByName("Settings").getDataRange().getValues();
  const cfg = {};
  for (let i = 1; i < rows.length; i++) {
    const key = String(rows[i][0] || "").trim();
    const val = String(rows[i][1] ?? "").trim();
    if (key && val !== "") cfg[key] = val;
  }
  return cfg;
}

function getProducts() {
  const rows = getTargetSpreadsheet().getSheetByName("Products").getDataRange().getValues();
  return rows.slice(1).filter(r => String(r[0] || r[3] || "").trim() !== "").map(r => ({
    id: r[0], owner: r[1], category: r[2], name: r[3], merchant: r[4],
    price: Number(r[5]), stock: Number(r[6]), wa: String(r[7]),
    image: r[8], video: r[9], desc: r[10],
    lat: r[11] !== undefined ? String(r[11]) : "",
    lng: r[12] !== undefined ? String(r[12]) : "",
    openTime: r[13] ? String(r[13]) : "08:00",
    closeTime: r[14] ? String(r[14]) : "21:00",
    storeStatus: r[15] ? String(r[15]) : "Buka"
  })).reverse();
}

function getOrders() {
  const rows = getTargetSpreadsheet().getSheetByName("Orders").getDataRange().getValues();
  return rows.slice(1).filter(r => String(r[0] || "").trim() !== "").map(r => {
    const payStatus = r[10] || (String(r[6]).toUpperCase().indexOf("COD") !== -1 ? "COD" : "Belum Lunas");
    const isPaidOrCod = String(payStatus).toLowerCase() === "lunas" || String(payStatus).toLowerCase() === "cod";
    const rawStatus = String(r[8] || "Dikemas").trim();
    const status = (!isPaidOrCod && (rawStatus === "Diambil" || rawStatus === "Dikirim" || rawStatus === "Selesai")) ? "Diklaim" : rawStatus;
    return {
      id: r[0], buyerUsername: r[1], buyerName: r[2], buyerWa: String(r[3]),
      itemsSummary: r[4], total: Number(r[5]), payment: r[6], address: r[7],
      status: status, date: r[9], paymentStatus: payStatus,
      assignedDriver: r[11] ? String(r[11]).trim() : "",
      buyerLat: r[12] !== undefined ? String(r[12]) : "",
      buyerLng: r[13] !== undefined ? String(r[13]) : ""
    };
  }).reverse();
}

function getKurirLogs() {
  const sheet = getTargetSpreadsheet().getSheetByName("Kurir");
  if (!sheet) return [];
  const rows = sheet.getDataRange().getValues();
  return rows.slice(1).filter(r => String(r[0] || r[1] || "").trim() !== "").map(r => ({
    idLog: r[0], orderId: r[1], driverName: r[2], buyerName: r[3], buyerWa: String(r[4]),
    address: r[5], itemsSummary: r[6], total: Number(r[7]), payment: r[8], status: r[9], time: r[10]
  })).reverse();
}

function getMessages() {
  const rows = getTargetSpreadsheet().getSheetByName("Messages").getDataRange().getValues();
  return rows.slice(1).map(r => ({
    id: r[0], username: r[1], senderName: r[2], wa: String(r[3]),
    senderRole: r[4], text: r[5], time: r[6]
  }));
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
