const SPREADSHEET_ID = ""; // Kosongkan jika script terikat langsung ke Spreadsheet, atau isi ID Spreadsheet Anda

function getSpreadsheet() {
  if (SPREADSHEET_ID && SPREADSHEET_ID.trim() !== "") {
    return SpreadsheetApp.openById(SPREADSHEET_ID.trim());
  }
  return SpreadsheetApp.getActiveSpreadsheet();
}

function setupDatabaseSheets() {
  const ss = getSpreadsheet();
  if (!ss) throw new Error("Spreadsheet tidak ditemukan.");

  const schemas = {
    Users: [
      "ID_User",
      "Nama_Lengkap",
      "Username",
      "Email",
      "Nomor_WhatsApp",
      "Kata_Sandi",
      "Alamat",
      "Saldo_Saga",
      "Waktu_Daftar"
    ],
    Products: [
      "ID_Produk",
      "Pemilik_Username",
      "Kategori",
      "Nama_Produk",
      "Nama_Merchant",
      "Harga",
      "Stok",
      "Nomor_WA",
      "URL_Gambar",
      "URL_Video",
      "Deskripsi",
      "Toko_Lat",
      "Toko_Lng",
      "Jam_Buka",
      "Jam_Tutup",
      "Status_Toko",
      "Waktu_Input"
    ],
    Orders: [
      "ID_Pesanan",
      "Username_Pembeli",
      "Nama_Pembeli",
      "WA_Pembeli",
      "Rincian_Item",
      "Total_Harga",
      "Metode_Bayar",
      "Alamat_Catatan",
      "Status_Pesanan",
      "Waktu_Transaksi",
      "Status_Bayar",
      "Driver_Bertugas",
      "Pembeli_Lat",
      "Pembeli_Lng"
    ],
    SagaLedger: [
      "ID_Mutasi",
      "Username",
      "Tipe",
      "Jumlah_Saga",
      "Saldo_Setelah",
      "Keterangan",
      "Waktu_Catat"
    ],
    MiningSessions: [
      "ID_Sesi",
      "Username",
      "Mulai_Epoch",
      "Durasi_Detik",
      "Estimasi_Reward",
      "Status_Sesi",
      "Waktu_Mulai",
      "Waktu_Klaim"
    ],
    Settings: [
      "Key",
      "Value",
      "Keterangan"
    ],
    Kurir: [
      "ID_Log",
      "ID_Pesanan",
      "Nama_Driver",
      "Nama_Pembeli",
      "WA_Pembeli",
      "Alamat_Kirim",
      "Rincian_Item",
      "Total_Harga",
      "Metode_Bayar",
      "Status_Pengiriman",
      "Waktu_Konfirmasi_Kurir"
    ],
    Messages: [
      "ID_Pesan",
      "Username",
      "Nama_Pengirim",
      "Nomor_WA",
      "Peran_Pengirim",
      "Isi_Pesan",
      "Waktu_Kirim"
    ]
  };

  Object.keys(schemas).forEach((sheetName) => {
    let sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
    }
    const headers = schemas[sheetName];
    const currentLastCol = sheet.getLastColumn();
    const existingHeaders = currentLastCol > 0
      ? sheet.getRange(1, 1, 1, currentLastCol).getValues()[0]
      : [];

    const needsHeaderUpdate =
      existingHeaders.length < headers.length ||
      headers.some((h, idx) => String(existingHeaders[idx] || "").trim() !== h);

    if (needsHeaderUpdate) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      sheet.setFrozenRows(1);
    }
  });

  const settingsSheet = ss.getSheetByName("Settings");
  const defaultSettings = [
    ["kurirPass", "1111,2222,3333", "Daftar sandi driver kurir dipisah koma"],
    ["ongkirUnder1Km", "5000", "Tarif ongkir jarak < 1 km"],
    ["ongkirAt1Km", "7000", "Tarif ongkir jarak 1 km"],
    ["ongkirPerKmExtra", "2500", "Tarif tambahan per km setelah 1 km"],
    ["miningReward", "15", "Reward Koin Saga per sesi mining selesai"],
    ["miningDurationSec", "60", "Durasi satu sesi mining dalam detik"],
    ["qrisUrl", "", "URL gambar QRIS pembayaran"],
    ["marqueeText", "Selamat datang di SHAPII • Belanja UMKM, Layanan Kurir & Ekosistem Koin Saga", "Teks berjalan beranda"]
  ];

  const dataRows = settingsSheet.getLastRow() > 1
    ? settingsSheet.getRange(2, 1, settingsSheet.getLastRow() - 1, 1).getValues().flat().map(String)
    : [];

  defaultSettings.forEach(([key, val, ket]) => {
    if (!dataRows.includes(key)) {
      settingsSheet.appendRow([key, val, ket]);
    }
  });

  return { ok: true, sheets: Object.keys(schemas) };
}

function sheetToObjects(sheet) {
  if (!sheet || sheet.getLastRow() < 2) return [];
  const values = sheet.getDataRange().getValues();
  const headers = values[0].map((h) => String(h).trim());
  return values.slice(1).map((row) => {
    const obj = {};
    headers.forEach((h, i) => {
      obj[h] = row[i];
    });
    return obj;
  });
}

function getAllDataPayload() {
  setupDatabaseSheets();
  const ss = getSpreadsheet();

  const usersRaw = sheetToObjects(ss.getSheetByName("Users")).map((u) => {
    const copy = Object.assign({}, u);
    delete copy.Kata_Sandi;
    copy.Saldo_Saga = Number(copy.Saldo_Saga || 0);
    return copy;
  });

  const products = sheetToObjects(ss.getSheetByName("Products"));
  const orders = sheetToObjects(ss.getSheetByName("Orders"));
  const sagaLedger = sheetToObjects(ss.getSheetByName("SagaLedger"));
  const miningSessions = sheetToObjects(ss.getSheetByName("MiningSessions"));
  const kurirLogs = sheetToObjects(ss.getSheetByName("Kurir"));
  const messages = sheetToObjects(ss.getSheetByName("Messages"));

  const settings = {};
  sheetToObjects(ss.getSheetByName("Settings")).forEach((s) => {
    if (s.Key !== undefined && s.Key !== "") {
      settings[String(s.Key).trim()] = s.Value;
    }
  });

  return {
    ok: true,
    users: usersRaw,
    products: products,
    orders: orders,
    sagaLedger: sagaLedger,
    miningSessions: miningSessions,
    kurirLogs: kurirLogs,
    messages: messages,
    settings: settings
  };
}

function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) ? String(e.parameter.action) : "";
    if (action === "getData" || action === "getAllData" || action === "ping") {
      const payload = getAllDataPayload();
      return ContentService
        .createTextOutput(JSON.stringify(payload))
        .setMimeType(ContentService.MimeType.JSON);
    }

    return HtmlService.createHtmlOutputFromFile("index")
      .setTitle("SHAPII")
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag("viewport", "width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no");
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function getUserSaldoSaga(ss, username) {
  const ledgerRows = sheetToObjects(ss.getSheetByName("SagaLedger"))
    .filter((r) => String(r.Username).toLowerCase() === String(username).toLowerCase());
  if (ledgerRows.length > 0) {
    const last = ledgerRows[ledgerRows.length - 1];
    return Number(last.Saldo_Setelah || 0);
  }
  const userRows = sheetToObjects(ss.getSheetByName("Users"))
    .filter((u) => String(u.Username).toLowerCase() === String(username).toLowerCase());
  return userRows.length > 0 ? Number(userRows[0].Saldo_Saga || 0) : 0;
}

function updateUserSaldoColumn(ss, username, newBalance) {
  const sheet = ss.getSheetByName("Users");
  const values = sheet.getDataRange().getValues();
  const headers = values[0].map((h) => String(h).trim());
  const userIdx = headers.indexOf("Username");
  const saldoIdx = headers.indexOf("Saldo_Saga");
  if (userIdx === -1 || saldoIdx === -1) return;

  for (let i = 1; i < values.length; i++) {
    if (String(values[i][userIdx]).toLowerCase() === String(username).toLowerCase()) {
      sheet.getRange(i + 1, saldoIdx + 1).setValue(Number(newBalance));
      break;
    }
  }
}

function appendSagaLedger(ss, username, tipe, jumlahSaga, keterangan) {
  const sheet = ss.getSheetByName("SagaLedger");
  const currentSaldo = getUserSaldoSaga(ss, username);
  const delta = Number(jumlahSaga || 0);
  const nextSaldo = Math.max(0, currentSaldo + delta);
  const idMutasi = "SAGA-" + Utilities.getUuid().slice(0, 8).toUpperCase();
  const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");

  sheet.appendRow([
    idMutasi,
    username,
    tipe,
    delta,
    nextSaldo,
    keterangan || "",
    nowStr
  ]);
  updateUserSaldoColumn(ss, username, nextSaldo);
  return { idMutasi, saldoSetelah: nextSaldo };
}

function doPost(e) {
  try {
    setupDatabaseSheets();
    const ss = getSpreadsheet();
    const rawBody = (e && e.postData && e.postData.contents) ? e.postData.contents : "{}";
    const body = JSON.parse(rawBody);
    const action = String(body.action || "");
    const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");

    if (action === "getData" || action === "getAllData") {
      return ContentService.createTextOutput(JSON.stringify(getAllDataPayload()))
        .setMimeType(ContentService.MimeType.JSON);
    }

    if (action === "register") {
      const sheet = ss.getSheetByName("Users");
      const users = sheetToObjects(sheet);
      const uname = String(body.username || "").trim();
      if (!uname || !body.password) {
        return ContentService.createTextOutput(JSON.stringify({ ok: false, error: "Username dan kata sandi wajib diisi." }))
          .setMimeType(ContentService.MimeType.JSON);
      }
      const exists = users.some((u) => String(u.Username).toLowerCase() === uname.toLowerCase());
      if (exists) {
        return ContentService.createTextOutput(JSON.stringify({ ok: false, error: "Username sudah terdaftar." }))
          .setMimeType(ContentService.MimeType.JSON);
      }
      const idUser = "USR-" + Utilities.getUuid().slice(0, 8).toUpperCase();
      sheet.appendRow([
        idUser,
        body.nama_lengkap || body.nama || uname,
        uname,
        body.email || "",
        body.nomor_wa || body.wa || "",
        body.password,
        body.alamat || "",
        0,
        nowStr
      ]);
      return ContentService.createTextOutput(JSON.stringify({
        ok: true,
        user: {
          ID_User: idUser,
          Nama_Lengkap: body.nama_lengkap || body.nama || uname,
          Username: uname,
          Email: body.email || "",
          Nomor_WhatsApp: body.nomor_wa || body.wa || "",
          Alamat: body.alamat || "",
          Saldo_Saga: 0,
          Waktu_Daftar: nowStr
        }
      })).setMimeType(ContentService.MimeType.JSON);
    }

    if (action === "login") {
      const sheet = ss.getSheetByName("Users");
      const users = sheetToObjects(sheet);
      const uname = String(body.username || "").trim();
      const pass = String(body.password || "");
      const found = users.find(
        (u) => String(u.Username).toLowerCase() === uname.toLowerCase() && String(u.Kata_Sandi) === pass
      );
      if (!found) {
        return ContentService.createTextOutput(JSON.stringify({ ok: false, error: "Username atau kata sandi salah." }))
          .setMimeType(ContentService.MimeType.JSON);
      }
      const safeUser = Object.assign({}, found);
      delete safeUser.Kata_Sandi;
      safeUser.Saldo_Saga = getUserSaldoSaga(ss, safeUser.Username);
      return ContentService.createTextOutput(JSON.stringify({ ok: true, user: safeUser }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    if (action === "addProduct" || action === "saveProduct") {
      const sheet = ss.getSheetByName("Products");
      const idProduk = body.id_produk || ("PRD-" + Utilities.getUuid().slice(0, 8).toUpperCase());
      sheet.appendRow([
        idProduk,
        body.pemilik_username || body.username || "",
        body.kategori || "Barang",
        body.nama_produk || "",
        body.nama_merchant || "",
        Number(body.harga || 0),
        Number(body.stok || 0),
        body.nomor_wa || "",
        body.url_gambar || "",
        body.url_video || "",
        body.deskripsi || "",
        body.toko_lat || "",
        body.toko_lng || "",
        body.jam_buka || "07:00",
        body.jam_tutup || "21:00",
        body.status_toko || "BUKA",
        nowStr
      ]);
      return ContentService.createTextOutput(JSON.stringify({ ok: true, id_produk: idProduk }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    if (action === "createOrder" || action === "addOrder") {
      const sheet = ss.getSheetByName("Orders");
      const idPesanan = body.id_pesanan || ("ORD-" + Utilities.getUuid().slice(0, 8).toUpperCase());
      sheet.appendRow([
        idPesanan,
        body.username_pembeli || body.username || "",
        body.nama_pembeli || "",
        body.wa_pembeli || "",
        body.rincian_item || "",
        Number(body.total_harga || 0),
        body.metode_bayar || "COD",
        body.alamat_catatan || "",
        body.status_pesanan || "Dikemas",
        nowStr,
        body.status_bayar || "Menunggu",
        body.driver_bertugas || "",
        body.pembeli_lat || "",
        body.pembeli_lng || ""
      ]);
      return ContentService.createTextOutput(JSON.stringify({ ok: true, id_pesanan: idPesanan }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    if (action === "updateOrderStatus") {
      const sheet = ss.getSheetByName("Orders");
      const values = sheet.getDataRange().getValues();
      const headers = values[0].map((h) => String(h).trim());
      const idIdx = headers.indexOf("ID_Pesanan");
      const statusIdx = headers.indexOf("Status_Pesanan");
      const driverIdx = headers.indexOf("Driver_Bertugas");
      const bayarIdx = headers.indexOf("Status_Bayar");

      for (let i = 1; i < values.length; i++) {
        if (String(values[i][idIdx]) === String(body.id_pesanan)) {
          if (body.status_pesanan && statusIdx !== -1) {
            sheet.getRange(i + 1, statusIdx + 1).setValue(body.status_pesanan);
          }
          if (body.driver_bertugas !== undefined && driverIdx !== -1) {
            sheet.getRange(i + 1, driverIdx + 1).setValue(body.driver_bertugas);
          }
          if (body.status_bayar && bayarIdx !== -1) {
            sheet.getRange(i + 1, bayarIdx + 1).setValue(body.status_bayar);
          }
          break;
        }
      }
      return ContentService.createTextOutput(JSON.stringify({ ok: true }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    if (action === "logKurirAction") {
      const sheet = ss.getSheetByName("Kurir");
      const idLog = "LOG-" + Utilities.getUuid().slice(0, 8).toUpperCase();
      sheet.appendRow([
        idLog,
        body.id_pesanan || "",
        body.nama_driver || "",
        body.nama_pembeli || "",
        body.wa_pembeli || "",
        body.alamat_kirim || "",
        body.rincian_item || "",
        Number(body.total_harga || 0),
        body.metode_bayar || "",
        body.status_pengiriman || "",
        nowStr
      ]);
      return ContentService.createTextOutput(JSON.stringify({ ok: true, id_log: idLog }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    if (action === "sendMessage") {
      const sheet = ss.getSheetByName("Messages");
      const idPesan = "MSG-" + Utilities.getUuid().slice(0, 8).toUpperCase();
      sheet.appendRow([
        idPesan,
        body.username || "",
        body.nama_pengirim || "",
        body.nomor_wa || "",
        body.peran_pengirim || "User",
        body.isi_pesan || "",
        nowStr
      ]);
      return ContentService.createTextOutput(JSON.stringify({ ok: true, id_pesan: idPesan }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    if (action === "startMining") {
      const username = String(body.username || "").trim();
      if (!username) {
        return ContentService.createTextOutput(JSON.stringify({ ok: false, error: "Username diperlukan untuk mining." }))
          .setMimeType(ContentService.MimeType.JSON);
      }
      const settingsObj = {};
      sheetToObjects(ss.getSheetByName("Settings")).forEach((s) => {
        settingsObj[String(s.Key).trim()] = s.Value;
      });
      const durasi = Number(settingsObj.miningDurationSec || 60);
      const reward = Number(settingsObj.miningReward || 15);
      const idSesi = "MIN-" + Utilities.getUuid().slice(0, 8).toUpperCase();
      const mulaiEpoch = Date.now();

      ss.getSheetByName("MiningSessions").appendRow([
        idSesi,
        username,
        mulaiEpoch,
        durasi,
        reward,
        "AKTIF",
        nowStr,
        ""
      ]);

      return ContentService.createTextOutput(JSON.stringify({
        ok: true,
        session: {
          ID_Sesi: idSesi,
          Username: username,
          Mulai_Epoch: mulaiEpoch,
          Durasi_Detik: durasi,
          Estimasi_Reward: reward,
          Status_Sesi: "AKTIF",
          Waktu_Mulai: nowStr,
          Waktu_Klaim: ""
        }
      })).setMimeType(ContentService.MimeType.JSON);
    }

    if (action === "claimMining") {
      const username = String(body.username || "").trim();
      const idSesi = String(body.id_sesi || "").trim();
      const sheet = ss.getSheetByName("MiningSessions");
      const values = sheet.getDataRange().getValues();
      const headers = values[0].map((h) => String(h).trim());
      const idIdx = headers.indexOf("ID_Sesi");
      const userIdx = headers.indexOf("Username");
      const mulaiIdx = headers.indexOf("Mulai_Epoch");
      const durasiIdx = headers.indexOf("Durasi_Detik");
      const rewardIdx = headers.indexOf("Estimasi_Reward");
      const statusIdx = headers.indexOf("Status_Sesi");
      const klaimIdx = headers.indexOf("Waktu_Klaim");

      for (let i = 1; i < values.length; i++) {
        const rowId = String(values[i][idIdx]);
        const rowUser = String(values[i][userIdx]);
        if (rowId === idSesi && rowUser.toLowerCase() === username.toLowerCase()) {
          if (String(values[i][statusIdx]) === "DIKLAIM") {
            return ContentService.createTextOutput(JSON.stringify({ ok: false, error: "Sesi mining sudah diklaim." }))
              .setMimeType(ContentService.MimeType.JSON);
          }
          const mulaiEpoch = Number(values[i][mulaiIdx] || 0);
          const durasiMs = Number(values[i][durasiIdx] || 60) * 1000;
          if (Date.now() - mulaiEpoch < durasiMs) {
            return ContentService.createTextOutput(JSON.stringify({ ok: false, error: "Waktu mining belum selesai." }))
              .setMimeType(ContentService.MimeType.JSON);
          }
          const reward = Number(values[i][rewardIdx] || 15);
          sheet.getRange(i + 1, statusIdx + 1).setValue("DIKLAIM");
          sheet.getRange(i + 1, klaimIdx + 1).setValue(nowStr);
          const ledger = appendSagaLedger(ss, username, "MINING_REWARD", reward, "Klaim sesi mining " + idSesi);
          return ContentService.createTextOutput(JSON.stringify({
            ok: true,
            reward: reward,
            saldo_saga: ledger.saldoSetelah,
            id_mutasi: ledger.idMutasi
          })).setMimeType(ContentService.MimeType.JSON);
        }
      }

      return ContentService.createTextOutput(JSON.stringify({ ok: false, error: "Sesi mining tidak ditemukan." }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    if (action === "sagaTransfer") {
      const fromUser = String(body.from_username || "").trim();
      const toUser = String(body.to_username || "").trim();
      const amount = Number(body.jumlah || 0);
      if (!fromUser || !toUser || amount <= 0) {
        return ContentService.createTextOutput(JSON.stringify({ ok: false, error: "Data transfer Koin Saga tidak valid." }))
          .setMimeType(ContentService.MimeType.JSON);
      }
      const saldoPengirim = getUserSaldoSaga(ss, fromUser);
      if (saldoPengirim < amount) {
        return ContentService.createTextOutput(JSON.stringify({ ok: false, error: "Saldo Koin Saga tidak mencukupi." }))
          .setMimeType(ContentService.MimeType.JSON);
      }
      const outLedger = appendSagaLedger(ss, fromUser, "TRANSFER_OUT", -amount, "Transfer ke @" + toUser);
      appendSagaLedger(ss, toUser, "TRANSFER_IN", amount, "Terima dari @" + fromUser);

      return ContentService.createTextOutput(JSON.stringify({
        ok: true,
        saldo_saga: outLedger.saldoSetelah
      })).setMimeType(ContentService.MimeType.JSON);
    }

    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: "Action tidak dikenal: " + action }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
