/**
 * SISTEM QA/QC & TRACKING MATERIAL — LNG TANGGUH
 * Backend Google Apps Script untuk index.html (GitHub Pages).
 *
 * Penyimpanan:
 * - Google Sheets: Buildings, BOQ_Items, Inspection_Logs, Settings, Audit_Log
 * - Google Drive: foto inspeksi, foto rework, foto shipping, foto QC Incoming, gambar BOQ
 *
 * PENTING:
 * 1. Tempel file ini pada Apps Script yang terikat ke Google Spreadsheet,
 *    atau isi CONFIG.SPREADSHEET_ID dengan ID spreadsheet.
 * 2. Jalankan setupQaQcDatabase() satu kali dari editor Apps Script.
 * 3. Deploy sebagai Web App dengan Execute as: Me.
 */

const CONFIG = {
  // Kosongkan jika script dibuat dari Extensions > Apps Script di dalam Google Sheet.
  // Jika script standalone, isi dengan ID Google Spreadsheet tujuan.
  SPREADSHEET_ID: "",

  // Kosongkan agar folder foto dibuat otomatis dan ID-nya disimpan di Script Properties.
  // Jika ingin memakai folder Drive yang sudah ada, masukkan ID folder tersebut.
  DRIVE_FOLDER_ID: "",

  DRIVE_FOLDER_NAME: "QAQC LNG Tangguh - Foto Bukti",
  TIME_ZONE: "Asia/Jakarta",

  // true diperlukan agar foto dapat ditampilkan melalui URL gambar oleh semua pengguna web.
  // Perhatikan: siapa pun yang memiliki link foto dapat melihatnya.
  SHARE_PHOTOS_WITH_LINK: true,

  // Data awal mengikuti baseline index.html. Hanya dimasukkan satu kali.
  SEED_INITIAL_DATA: true
};

// Satu akun hanya boleh memiliki satu sesi aktif. Sesi berakhir setelah 30 menit tanpa aktivitas.
const SESSION_IDLE_TIMEOUT_MS = 30 * 60 * 1000;
let REQUEST_SPREADSHEET_CACHE_ = null;

const SHEET_HEADERS = {
  Buildings: ["name", "code", "sortOrder", "updatedAt"],
  BOQ_Items: ["idItem", "bangunan", "kodeItem", "namaItem", "dataJson", "updatedAt"],
  Inspection_Logs: [
    "idLog", "tagBundel", "bangunan", "kodeItem", "unitList", "qty",
    "statusQc", "statusApproval", "statusTracking", "welder", "dataJson", "updatedAt"
  ],
  Settings: ["key", "valueJson", "updatedAt"],
  Audit_Log: ["timestamp", "action", "recordId", "userName", "detailsJson"],
  // Tab baru khusus mapping barcode ke nomor unit. Tidak mengubah tab data lama.
  Tag_Register: ["tagCode", "bangunan", "kodeItem", "tagType", "unitList", "qty", "createdBy", "createdAt", "updatedBy", "updatedAt"]
};

const DEFAULT_BUILDINGS = [
  { name: "Office", code: "OFC" },
  { name: "Workshop", code: "WKS" }
];

const DEFAULT_BOQ_ITEMS = [
  { idItem: "BOQ-OFC-01", bangunan: "Office", kodeItem: "UMP-A1", namaItem: "Umpak & Angkur Tipe A1", section: "Struktur Bawah", warna: "Merah", satuan: "Set", target: 20, beratSatuan: 25, plans: [10, 18, 20, 20], gambarUrl: "", catatanStandar: "Cek jarak as baut angkur M20 dengan mal base plate, mur & ring diikat 1 paket." },
  { idItem: "BOQ-OFC-02", bangunan: "Office", kodeItem: "K1", namaItem: "Kolom Utama WF 200x100", section: "Struktur Utama", warna: "Biru", satuan: "Batang", target: 36, beratSatuan: 128, plans: [6, 18, 30, 36], gambarUrl: "", catatanStandar: "Pastikan panjang potong presisi, pelat sambung end-plate rata, hard stamp K1 & cat ujung Biru." },
  { idItem: "BOQ-OFC-03", bangunan: "Office", kodeItem: "B1", namaItem: "Balok Rafter & Tie Beam", section: "Struktur Utama", warna: "Biru", satuan: "Batang", target: 48, beratSatuan: 95, plans: [4, 20, 38, 48], gambarUrl: "", catatanStandar: "Cek diameter lubang baut M16 sesuai mal, bersihkan slag las pada gusset plate." },
  { idItem: "BOQ-OFC-04", bangunan: "Office", kodeItem: "ATP-01", namaItem: "Gording Atap Kanal C150", section: "Rangka Atap", warna: "Kuning", satuan: "Batang", target: 120, beratSatuan: 32, plans: [0, 30, 85, 120], gambarUrl: "", catatanStandar: "Ikat per bundel maksimal 10 batang dengan strapping band, beri tanda arah TOP & cat Kuning." },
  { idItem: "BOQ-OFC-05", bangunan: "Office", kodeItem: "MEP-01", namaItem: "Bracket & Support Tray MEP", section: "MEP & Aksesoris", warna: "Hijau", satuan: "Set", target: 40, beratSatuan: 8, plans: [0, 12, 28, 40], gambarUrl: "", catatanStandar: "Cek lubang mounting dynabolt/baut, finishing cat anti karat & label hijau." },
  { idItem: "BOQ-WKS-01", bangunan: "Workshop", kodeItem: "UMP-W1", namaItem: "Pedestal & Angkur Berat W1", section: "Struktur Bawah", warna: "Merah", satuan: "Set", target: 24, beratSatuan: 38, plans: [12, 24, 24, 24], gambarUrl: "", catatanStandar: "Angkur M24 L-bolt lengkap dengan template mal & mur ganda." },
  { idItem: "BOQ-WKS-02", bangunan: "Workshop", kodeItem: "KW1", namaItem: "Kolom Workshop WF 250x125", section: "Struktur Utama", warna: "Biru", satuan: "Batang", target: 24, beratSatuan: 178, plans: [4, 14, 20, 24], gambarUrl: "", catatanStandar: "Cek kelurusan kolom, bracket dudukan hoist/pipa terlas penuh, hard stamp KW1." },
  { idItem: "BOQ-WKS-03", bangunan: "Workshop", kodeItem: "BW1", namaItem: "Kuda-Kuda Bentang Lebar", section: "Struktur Utama", warna: "Biru", satuan: "Set", target: 32, beratSatuan: 210, plans: [0, 12, 24, 32], gambarUrl: "", catatanStandar: "Trial assembly sambungan tengah di workshop sebelum dipacking, tandai kode kiri/kanan." },
  { idItem: "BOQ-WKS-04", bangunan: "Workshop", kodeItem: "GRD-W1", namaItem: "Gording & Bracing Ikatan Angin", section: "Rangka Atap", warna: "Kuning", satuan: "Batang", target: 380, beratSatuan: 34, plans: [30, 140, 280, 380], gambarUrl: "", catatanStandar: "Kitting per bundel @10 batang + turnbuckle & baut bracing dalam karung berlabel." },
  { idItem: "BOQ-WKS-05", bangunan: "Workshop", kodeItem: "PNL-01", namaItem: "Frame Panel Listrik & Exhaust", section: "MEP & Aksesoris", warna: "Hijau", satuan: "Unit", target: 18, beratSatuan: 15, plans: [0, 6, 14, 18], gambarUrl: "", catatanStandar: "Cek dimensi bukaan louver & dudukan panel distribusi, cat hijau & bungkus wrapping." }
];

// Data contoh awal disamakan dengan defaultLogs di index.html.
const DEFAULT_LOGS = [
  {
    idLog: "LOG-1001", tagBundel: "OFC-UMP-A1-001", bangunan: "Office", kodeItem: "UMP-A1", namaItem: "Umpak & Angkur Tipe A1",
    unitList: "001,002,003,004,005,006", qty: 6, minggu: "W1", statusQc: "OK",
    catatanInspeksi: "Cek mal base plate & angkur M20 presisi, mur terikat", fotoQcOk: "", fotoTemuanNg: "", fotoAfterRepair: "", catatanRepair: "",
    diinputOleh: "Teknisi 1 (Fabrikasi) (2026-11-24 09:30)", statusApproval: "Approved",
    approvedBy: "Project Manager (2026-11-24 11:00)", statusTracking: "Dalam Pengiriman",
    noKontainer: "TEMU-884120", tglBerangkat: "2026-11-25", estimasiTiba: "2026-12-04", fotoShipping: "",
    tglTerimaPapua: "", kondisiPapua: "", catatanPapua: "", fotoIncomingPapua: "", papuaBy: ""
  },
  {
    idLog: "LOG-1002", tagBundel: "OFC-K1-001", bangunan: "Office", kodeItem: "K1", namaItem: "Kolom Utama WF 200x100",
    unitList: "001,002,003,004,005,006", qty: 6, minggu: "W1", statusQc: "OK",
    catatanInspeksi: "Hard stamp K1 & cat ujung Biru sesuai standar", fotoQcOk: "", fotoTemuanNg: "", fotoAfterRepair: "", catatanRepair: "",
    diinputOleh: "Teknisi 2 (Fabrikasi) (2026-11-24 14:15)", statusApproval: "Approved",
    approvedBy: "Iqbal Romadona (Site Eng) (2026-11-24 16:00)", statusTracking: "Siap Kirim",
    noKontainer: "", tglBerangkat: "", estimasiTiba: "", fotoShipping: "",
    tglTerimaPapua: "", kondisiPapua: "", catatanPapua: "", fotoIncomingPapua: "", papuaBy: ""
  },
  {
    idLog: "LOG-1003", tagBundel: "OFC-K1-002", bangunan: "Office", kodeItem: "K1", namaItem: "Kolom Utama WF 200x100",
    unitList: "007,008", qty: 2, minggu: "W1", statusQc: "Rework",
    catatanInspeksi: "Undercut pada las pelat kaki kolom 007 & 008, wajib las ulang", fotoQcOk: "", fotoTemuanNg: "", fotoAfterRepair: "", catatanRepair: "",
    diinputOleh: "Teknisi 1 (Fabrikasi) (2026-11-25 10:10)", statusApproval: "Rework",
    approvedBy: "-", statusTracking: "Belum Siap", noKontainer: "", tglBerangkat: "", estimasiTiba: "", fotoShipping: "",
    tglTerimaPapua: "", kondisiPapua: "", catatanPapua: "", fotoIncomingPapua: "", papuaBy: ""
  },
  {
    idLog: "LOG-1004", tagBundel: "WKS-KW1-001", bangunan: "Workshop", kodeItem: "KW1", namaItem: "Kolom Workshop WF 250x125",
    unitList: "001,002,003,004", qty: 4, minggu: "W1", statusQc: "OK",
    catatanInspeksi: "Kelurusan profil dan bracket hoist terlas penuh", fotoQcOk: "", fotoTemuanNg: "", fotoAfterRepair: "", catatanRepair: "",
    diinputOleh: "Teknisi 3 (Kitting & Label) (2026-11-25 13:20)", statusApproval: "Menunggu Approval",
    approvedBy: "-", statusTracking: "Belum Siap", noKontainer: "", tglBerangkat: "", estimasiTiba: "", fotoShipping: "",
    tglTerimaPapua: "", kondisiPapua: "", catatanPapua: "", fotoIncomingPapua: "", papuaBy: ""
  }
];

/** Jalankan satu kali dari editor Apps Script untuk membuat struktur database. */
function setupQaQcDatabase() {
  const ss = getSpreadsheet_();
  ensureSheets_(ss);

  const props = PropertiesService.getScriptProperties();
  // Simpan ID agar endpoint Web App tetap menemukan spreadsheet meskipun getActiveSpreadsheet() kosong.
  props.setProperty("QAQC_SPREADSHEET_ID", ss.getId());
  if (!props.getProperty("QAQC_DATA_REVISION")) props.setProperty("QAQC_DATA_REVISION", "1");
  const initialized = props.getProperty("QAQC_INITIAL_DATA_CREATED") === "1";

  if (!initialized && CONFIG.SEED_INITIAL_DATA) {
    const buildingSheet = ss.getSheetByName("Buildings");
    const boqSheet = ss.getSheetByName("BOQ_Items");
    const logSheet = ss.getSheetByName("Inspection_Logs");

    if (buildingSheet.getLastRow() <= 1) {
      DEFAULT_BUILDINGS.forEach((b, i) => buildingSheet.appendRow([b.name, b.code, i + 1, new Date()]));
    }
    if (boqSheet.getLastRow() <= 1) {
      DEFAULT_BOQ_ITEMS.forEach(item => appendRecord_("BOQ_Items", item, "idItem"));
    }
    if (logSheet.getLastRow() <= 1) {
      DEFAULT_LOGS.forEach(log => appendRecord_("Inspection_Logs", log, "idLog"));
    }
    if (!getSetting_("welderNames")) setSetting_("welderNames", ["Welder 1", "Welder 2"]);
    props.setProperty("QAQC_INITIAL_DATA_CREATED", "1");
  }

  // Membuat folder foto saat setup sehingga izin Google Drive diminta di tahap awal.
  const folder = getPhotoFolder_();

  return {
    status: "success",
    message: "Struktur database berhasil disiapkan.",
    spreadsheetName: ss.getName(),
    spreadsheetUrl: ss.getUrl(),
    photoFolderName: folder.getName(),
    photoFolderUrl: folder.getUrl()
  };
}

/** Endpoint GET: data hanya dapat dibaca oleh sesi yang sudah login. */
function doGet(e) {
  REQUEST_SPREADSHEET_CACHE_ = null;
  let lock;
  try {
    const params = e && e.parameter ? e.parameter : {};
    const token = String(params.sessionToken || "");

    // Endpoint ringan untuk polling 2 detik: hanya membaca revisi, tidak membaca seluruh spreadsheet.
    if (String(params.mode || "") === "revision") {
      const session = findSessionByToken_(token);
      if (!session) throw new Error("Sesi tidak valid atau sudah berakhir. Silakan login kembali.");
      return jsonOutput_({ status: "success", revision: getDataRevision_() });
    }

    lock = LockService.getScriptLock();
    lock.waitLock(30000);
    const session = touchSessionByToken_(token);
    if (!session) throw new Error("Sesi tidak valid atau sudah berakhir. Silakan login kembali.");

    // Sheet dibuat melalui setupQaQcDatabase(); tidak perlu diperiksa ulang setiap request.
    const buildings = readBuildings_();
    const boqItems = readRecords_("BOQ_Items", "idItem");
    const logs = readRecords_("Inspection_Logs", "idLog");
    const welderNames = getSetting_("welderNames") || ["Welder 1", "Welder 2"];
    // Kirim mapping kanonis ke frontend. Mapping yang rusak dikosongkan agar
    // browser tidak pernah menafsirkan angka lokal seperti 1.002 sebagai nomor unit.
    const tagRegistry = readTagRegistrations_().map(toPublicTagRegistration_);
    // Material Inspection Receiving hanya dikirim kepada Manager, Purchasing,
    // dan teknisi QC yang memiliki izin input. Sheet baru dibaca secara lazy.
    const materialReceiving = canReadMaterialReceiving_(session.user)
      ? readMaterialReceivingRecords_()
      : [];

    return jsonOutput_({
      status: "success",
      buildings: buildings,
      boqItems: boqItems,
      logs: logs,
      welderNames: welderNames,
      tagRegistry: tagRegistry,
      materialReceiving: materialReceiving,
      revision: getDataRevision_()
    });
  } catch (err) {
    return jsonOutput_({ status: "error", message: errorMessage_(err) });
  } finally {
    if (lock) { try { lock.releaseLock(); } catch (ignored) {} }
  }
}

/** Endpoint POST: autentikasi, heartbeat, logout, dan perubahan data. */
function doPost(e) {
  REQUEST_SPREADSHEET_CACHE_ = null;
  let lock;
  try {
    const raw = e && e.postData && e.postData.contents ? e.postData.contents : "{}";
    const payload = JSON.parse(raw);
    const action = String(payload.action || "").trim();
    if (!action) throw new Error("Action tidak ditemukan pada request.");

    lock = LockService.getScriptLock();
    lock.waitLock(30000);
    // Struktur sheet disiapkan sekali melalui setupQaQcDatabase(); menghindari pemeriksaan berulang agar request lebih cepat.

    // Login adalah satu-satunya action tanpa sesi. Heartbeat/logout menggunakan token sesi.
    if (action !== "login" && action !== "sessionHeartbeat" && action !== "logout") {
      const session = touchSessionByToken_(payload.sessionToken);
      if (!session) throw new Error("Sesi tidak valid atau sudah berakhir. Silakan login kembali.");
      payload._authUser = session.user;
      payload.userName = session.user.nama;
      authorizeAction_(action, session.user);
    }

    const result = routeAction_(action, payload);
    if (result && result.status === "success" && !["login", "sessionHeartbeat", "logout", "ping"].includes(action)) {
      writeAudit_(action, result.recordId || payload.idLog || payload.idItem || payload.name || payload.tagBundel || "", payload.userName || "", {
        message: result.message || "OK",
        relatedLogsDeleted: result.relatedLogsDeleted || 0
      });
      bumpDataRevision_();
    }
    return jsonOutput_(result || { status: "success" });
  } catch (err) {
    return jsonOutput_({ status: "error", message: errorMessage_(err) });
  } finally {
    if (lock) {
      try { lock.releaseLock(); } catch (ignored) {}
    }
  }
}

function routeAction_(action, p) {
  switch (action) {
    case "login": return authenticateUser_(p);
    case "sessionHeartbeat": return sessionHeartbeat_(p);
    case "logout": return logoutSession_(p);
    case "addBuilding": return addBuilding_(p);
    case "updateBuilding": return updateBuilding_(p);
    case "deleteBuilding": return deleteBuilding_(p);
    case "updateWelderNames": return updateWelderNames_(p);
    case "registerTag": return registerTag_(p);
    case "updateTagRegistration": return updateTagRegistration_(p);
    case "deleteTagRegistration": return deleteTagRegistration_(p);
    case "addMaterialReceiving": return addMaterialReceiving_(p);
    case "updateMaterialReceiving": return updateMaterialReceiving_(p);
    case "deleteMaterialReceiving": return deleteMaterialReceiving_(p);
    case "updateMaterialReceivingCheck": return updateMaterialReceivingCheck_(p);
    case "updateMaterialReceivingQty": return updateMaterialReceivingQty_(p);
    case "addInspection": return addInspection_(p);
    case "updateInspection": return updateInspection_(p);
    case "deleteInspection": return deleteInspection_(p);
    case "resolveRework": return resolveRework_(p);
    case "approveLog": return approveLog_(p);
    case "submitShipping": return submitShipping_(p);
    case "submitPapuaIncoming": return submitPapuaIncoming_(p);
    case "upsertBoqDoc": return upsertBoqDoc_(p);
    case "deleteBoqDoc": return deleteBoqDoc_(p);
    case "ping": return { status: "success", message: "QA/QC API aktif." };
    default: throw new Error("Action belum didukung: " + action);
  }
}

// -----------------------------------------------------------------------------
// LOGIN / MASTER USERS
// -----------------------------------------------------------------------------
/**
 * Autentikasi dilakukan di server. Password tidak pernah dikirim melalui doGet
 * atau dikembalikan ke browser. Data dibaca dari sheet Users yang sudah ada.
 */
function authenticateUser_(p) {
  // Baca struktur master Users satu kali untuk mempercepat autentikasi.
  const userSheetInfo = findUsersSheet_();
  ensureGuestAccount_(userSheetInfo);
  const username = String(p.username || "").trim().toLowerCase();
  const password = String(p.password || "").trim();
  if (!username || !password) {
    return { status: "error", message: "Username dan sandi wajib diisi." };
  }

  const users = readUsers_(userSheetInfo);
  const found = users.find(user =>
    user.username.toLowerCase() === username && user.sandi === password
  );
  if (!found) {
    return { status: "error", message: "Username atau sandi salah, atau akun tidak aktif." };
  }

  const props = PropertiesService.getScriptProperties();
  const key = sessionPropertyKey_(found);
  const now = Date.now();
  const existingRaw = props.getProperty(key);
  if (existingRaw) {
    let existing = null;
    try { existing = JSON.parse(existingRaw); } catch (ignored) {}
    const existingIsActive = existing && existing.token &&
      (now - Number(existing.lastActivity || 0) < SESSION_IDLE_TIMEOUT_MS);

    // Jika browser/perangkat sebelumnya tertutup mendadak, pengguna dapat
    // mengambil alih sesi lama setelah username + password terverifikasi.
    // Frontend meminta konfirmasi eksplisit sebelum mengirim forceTakeover.
    if (existingIsActive && p.forceTakeover !== true) {
      return {
        status: "error",
        code: "SESSION_ACTIVE",
        requiresTakeover: true,
        message: "Akun ini masih tercatat aktif dari sesi sebelumnya. Jika browser atau perangkat lama tertutup/tidak dapat digunakan, Anda dapat mengambil alih sesi tersebut. Lanjutkan dengan memutus sesi lama?"
      };
    }

    // Force takeover atau sesi yang sudah kedaluwarsa: cabut token lama
    // beserta indeksnya sebelum membuat sesi baru.
    if (existing && existing.token) props.deleteProperty(sessionTokenIndexKey_(existing.token));
    props.deleteProperty(key);
  }

  const safeUser = safeUserObject_(found);
  const sessionToken = Utilities.getUuid() + "-" + Utilities.getUuid();
  props.setProperty(key, JSON.stringify({
    token: sessionToken,
    user: safeUser,
    lastActivity: now
  }));
  props.setProperty(sessionTokenIndexKey_(sessionToken), key);

  return {
    status: "success",
    user: safeUser,
    sessionToken: sessionToken,
    idleTimeoutMs: SESSION_IDLE_TIMEOUT_MS,
    message: p.forceTakeover === true
      ? "Sesi lama berhasil diputus. Login berhasil pada perangkat ini."
      : "Login berhasil. Sesi berakhir setelah 30 menit tanpa aktivitas."
  };
}

function safeUserObject_(user) {
  return {
    userId: user.userId,
    username: user.username,
    nama: user.nama,
    role: user.role,
    aksesBangunan: user.aksesBangunan,
    bisaInput: user.bisaInput,
    bisaApprove: user.bisaApprove,
    kelolaDocBoq: user.kelolaDocBoq
  };
}

function sessionPropertyKey_(user) {
  const raw = String((user && (user.userId || user.username)) || "unknown").toLowerCase();
  return "QAQC_ACTIVE_SESSION_" + raw.replace(/[^a-z0-9_-]/g, "_");
}

function sessionTokenIndexKey_(token) {
  return "QAQC_SESSION_TOKEN_" + String(token || "").replace(/[^a-zA-Z0-9_-]/g, "_");
}

function findSessionByToken_(token) {
  const value = String(token || "").trim();
  if (!value) return null;
  const props = PropertiesService.getScriptProperties();
  const now = Date.now();
  const indexKey = sessionTokenIndexKey_(value);
  let sessionKey = props.getProperty(indexKey);

  // Jalur normal: lookup langsung, tanpa memindai seluruh Script Properties.
  if (sessionKey) {
    let record = null;
    try { record = JSON.parse(props.getProperty(sessionKey) || "null"); } catch (ignored) {}
    if (!record || record.token !== value) {
      props.deleteProperty(indexKey);
      return null;
    }
    if (now - Number(record.lastActivity || 0) >= SESSION_IDLE_TIMEOUT_MS) {
      props.deleteProperty(sessionKey);
      props.deleteProperty(indexKey);
      return null;
    }
    return { key: sessionKey, user: record.user, record: record };
  }

  // Fallback satu kali untuk sesi lama yang dibuat sebelum token index tersedia.
  const all = props.getProperties();
  for (const key in all) {
    if (!key.startsWith("QAQC_ACTIVE_SESSION_")) continue;
    let record;
    try { record = JSON.parse(all[key]); } catch (ignored) { props.deleteProperty(key); continue; }
    if (!record || record.token !== value) continue;
    if (now - Number(record.lastActivity || 0) >= SESSION_IDLE_TIMEOUT_MS) {
      props.deleteProperty(key);
      return null;
    }
    props.setProperty(indexKey, key);
    return { key: key, user: record.user, record: record };
  }
  return null;
}

function touchSessionByToken_(token) {
  const session = findSessionByToken_(token);
  if (!session) return null;
  session.record.lastActivity = Date.now();
  PropertiesService.getScriptProperties().setProperty(session.key, JSON.stringify(session.record));
  return { key: session.key, user: session.user };
}

function getDataRevision_() {
  return PropertiesService.getScriptProperties().getProperty("QAQC_DATA_REVISION") || "0";
}

function bumpDataRevision_() {
  const revision = String(Date.now()) + "-" + Utilities.getUuid().slice(0, 8);
  PropertiesService.getScriptProperties().setProperty("QAQC_DATA_REVISION", revision);
  return revision;
}

function sessionHeartbeat_(p) {
  const session = touchSessionByToken_(p.sessionToken);
  if (!session) return { status: "error", message: "Sesi berakhir. Silakan login kembali." };
  return { status: "success", message: "Sesi aktif." };
}

function logoutSession_(p) {
  const token = String(p.sessionToken || "").trim();
  if (!token) return { status: "success", message: "Sesi sudah ditutup." };
  const props = PropertiesService.getScriptProperties();
  const indexKey = sessionTokenIndexKey_(token);
  const indexedSessionKey = props.getProperty(indexKey);
  if (indexedSessionKey) {
    props.deleteProperty(indexedSessionKey);
    props.deleteProperty(indexKey);
    return { status: "success", message: "Logout berhasil." };
  }
  // Compatibility fallback for a session created by an older deployment.
  const all = props.getProperties();
  for (const key in all) {
    if (!key.startsWith("QAQC_ACTIVE_SESSION_")) continue;
    try {
      const record = JSON.parse(all[key]);
      if (record && record.token === token) {
        props.deleteProperty(key);
        props.deleteProperty(indexKey);
        return { status: "success", message: "Logout berhasil." };
      }
    } catch (ignored) { props.deleteProperty(key); }
  }
  return { status: "success", message: "Sesi sudah tidak aktif." };
}

function authorizeAction_(action, user) {
  const role = String(user.role || "");
  const isManager = role === "PM" || role === "Site_Engineer";
  const canInput = user.bisaInput === true;
  const canApprove = user.bisaApprove === true;
  const isPurchasing = isPurchasingUser_(user);
  const canInspectMaterial = isManager || (role === "Teknisi" && canInput);

  // Purchasing boleh melakukan perubahan hanya pada data Purchase Order.
  // Hak ini tetap dibatasi di server meskipun flag input/approval pada Users
  // salah terisi. Seluruh menu lain tetap dapat dibuka dalam mode baca.
  if (isPurchasing && ![
    "addMaterialReceiving", "updateMaterialReceiving", "deleteMaterialReceiving", "updateMaterialReceivingQty", "ping"
  ].includes(action)) {
    throw new Error("Akun Purchasing hanya memiliki hak input pada menu Purchase Order. Modul lainnya tersedia dalam mode lihat saja.");
  }

  const managerOnly = [
    "addBuilding", "updateBuilding", "deleteBuilding",
    "updateWelderNames", "registerTag", "updateTagRegistration", "deleteTagRegistration", "updateInspection", "deleteInspection",
    "submitShipping", "upsertBoqDoc", "deleteBoqDoc"
  ];
  if (managerOnly.includes(action) && !isManager) {
    throw new Error("Akses ditolak. Fitur ini hanya tersedia untuk PM / Site Engineer.");
  }
  if (["addMaterialReceiving", "updateMaterialReceiving", "deleteMaterialReceiving"].includes(action) && !isManager && !isPurchasing) {
    throw new Error("Akses ditolak. Material Inspection Receiving hanya tersedia untuk Purchasing, PM, dan Site Engineer.");
  }
  if (action === "updateMaterialReceivingCheck" && !canInspectMaterial) {
    throw new Error("Akses ditolak. Visual Check hanya tersedia untuk PM, Site Engineer, atau Teknisi QC dengan izin input.");
  }
  if (action === "updateMaterialReceivingQty" && !(isPurchasing || canInspectMaterial)) {
    throw new Error("Akses ditolak. Pencatatan Qty Diterima hanya tersedia di menu Purchase Order untuk Purchasing, PM, Site Engineer, atau Teknisi QC berizin.");
  }
  if (action === "addInspection" && !canInput) {
    throw new Error("Akses ditolak. Akun ini tidak memiliki izin input inspeksi.");
  }
  if (action === "approveLog" && !canApprove) {
    throw new Error("Akses ditolak. Akun ini tidak memiliki izin approval.");
  }
  if (action === "resolveRework" && !canInput && !isManager) {
    throw new Error("Akses ditolak. Akun ini tidak memiliki izin penyelesaian Rework.");
  }
  if (action === "submitPapuaIncoming" && !canInput && !isManager) {
    throw new Error("Akses ditolak. Akun ini tidak memiliki izin QC Incoming Papua.");
  }
  const knownReadOnlyAction = action === "ping";
  const knownWriteActions = [
    "addBuilding", "updateBuilding", "deleteBuilding", "updateWelderNames", "registerTag", "updateTagRegistration", "deleteTagRegistration",
    "addMaterialReceiving", "updateMaterialReceiving", "deleteMaterialReceiving", "updateMaterialReceivingCheck", "updateMaterialReceivingQty",
    "addInspection", "updateInspection", "deleteInspection", "resolveRework",
    "approveLog", "submitShipping", "submitPapuaIncoming", "upsertBoqDoc", "deleteBoqDoc"
  ];
  if (!knownReadOnlyAction && !knownWriteActions.includes(action)) {
    throw new Error("Action tidak diizinkan untuk sesi ini.");
  }
}

/** Mencari sheet pengguna berdasarkan nama tab atau struktur header. */
function findUsersSheet_() {
  const ss = getSpreadsheet_();
  const preferredNames = ["Users", "User", "Master_Users", "Master Users", "Data_User"];
  const allSheets = ss.getSheets();
  const ordered = [];

  preferredNames.forEach(name => {
    const sh = ss.getSheetByName(name);
    if (sh && ordered.indexOf(sh) < 0) ordered.push(sh);
  });
  allSheets.forEach(sh => { if (ordered.indexOf(sh) < 0) ordered.push(sh); });

  for (const sh of ordered) {
    if (sh.getLastRow() < 1 || sh.getLastColumn() < 3) continue;
    const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0]
      .map(normalizeUserHeader_);
    const hasUsername = headers.indexOf("username") >= 0;
    const hasPassword = headers.some(h => h === "sandi" || h === "password");
    const hasRole = headers.indexOf("role") >= 0;
    const hasName = headers.some(h => h === "namalengkap" || h === "nama" || h === "fullname");
    if (hasUsername && hasPassword && hasRole && hasName) return { sheet: sh, headers: headers };
  }
  throw new Error("Sheet master pengguna tidak ditemukan. Pastikan ada tab Users dengan header Username, Sandi, Nama_Lengkap, Role, Akses_Bangunan, Bisa_Input, Bisa_Approve, Kelola_Doc_BOQ, dan Status_Akun.");
}

function ensureGuestAccount_(knownInfo) {
  const info = knownInfo || findUsersSheet_();
  const sh = info.sheet;
  const headers = info.headers;
  const indexOf = aliases => {
    for (const alias of aliases) {
      const idx = headers.indexOf(normalizeUserHeader_(alias));
      if (idx >= 0) return idx;
    }
    return -1;
  };
  const usernameCol = indexOf(["Username", "User_Name"]);
  const roleCol = indexOf(["Role"]);
  const values = sh.getLastRow() > 1
    ? sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getDisplayValues()
    : [];
  const exists = values.some(row =>
    String(row[usernameCol] || "").trim().toLowerCase() === "guest" ||
    String(row[roleCol] || "").trim().toLowerCase() === "guest"
  );
  if (exists) return false;

  const newRow = new Array(sh.getLastColumn()).fill("");
  const set = (aliases, value) => {
    const idx = indexOf(aliases);
    if (idx >= 0) newRow[idx] = value;
  };
  set(["User_ID", "UserId", "ID"], "USR-06");
  set(["Username", "User_Name"], "guest");
  set(["Sandi", "Password"], "GUEST123");
  set(["Nama_Lengkap", "Nama", "Full_Name"], "Guest (Read Only)");
  set(["Role"], "Guest");
  set(["Akses_Bangunan", "AksesBangunan"], "Semua");
  set(["Bisa_Input", "BisaInput"], "Tidak");
  set(["Bisa_Approve", "BisaApprove"], "Tidak");
  set(["Kelola_Doc_BOQ", "KelolaDocBoq"], "Tidak");
  set(["Status_Akun", "Status"], "Aktif");
  sh.appendRow(newRow);
  return true;
}

function normalizeUserHeader_(value) {
  return String(value || "").trim().toLowerCase().replace(/[^a-z0-9]/g, "");
}

function readUsers_(knownInfo) {
  const info = knownInfo || findUsersSheet_();
  const sh = info.sheet;
  const headers = info.headers;
  const col = aliases => {
    for (const alias of aliases) {
      const index = headers.indexOf(normalizeUserHeader_(alias));
      if (index >= 0) return index;
    }
    return -1;
  };
  const idx = {
    userId: col(["User_ID", "UserId", "ID"]),
    username: col(["Username", "User_Name"]),
    sandi: col(["Sandi", "Password"]),
    nama: col(["Nama_Lengkap", "Nama", "Full_Name"]),
    role: col(["Role"]),
    aksesBangunan: col(["Akses_Bangunan", "AksesBangunan"]),
    bisaInput: col(["Bisa_Input", "BisaInput"]),
    bisaApprove: col(["Bisa_Approve", "BisaApprove"]),
    kelolaDocBoq: col(["Kelola_Doc_BOQ", "KelolaDocBoq"]),
    status: col(["Status_Akun", "Status"])
  };

  const rows = sh.getLastRow() > 1
    ? sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getDisplayValues()
    : [];

  return rows.map(row => {
    const cell = i => i >= 0 ? String(row[i] == null ? "" : row[i]).trim() : "";
    const status = cell(idx.status).toLowerCase();
    const active = idx.status < 0 || ["aktif", "active", "ya", "yes", "true", "1"].includes(status);
    if (!active || !cell(idx.username) || !cell(idx.sandi) || !cell(idx.role)) return null;

    return {
      userId: cell(idx.userId),
      username: cell(idx.username),
      sandi: cell(idx.sandi),
      nama: cell(idx.nama) || cell(idx.username),
      role: cell(idx.role),
      aksesBangunan: cell(idx.aksesBangunan) || "Semua",
      bisaInput: parseUserPermission_(cell(idx.bisaInput)),
      bisaApprove: parseUserPermission_(cell(idx.bisaApprove)),
      kelolaDocBoq: parseUserPermission_(cell(idx.kelolaDocBoq))
    };
  }).filter(Boolean);
}

function parseUserPermission_(value) {
  return ["ya", "yes", "true", "1", "aktif", "active"].includes(String(value || "").trim().toLowerCase());
}

// -----------------------------------------------------------------------------
// AREA BANGUNAN
// -----------------------------------------------------------------------------
function addBuilding_(p) {
  const name = requiredText_(p.name, "Nama area");
  const code = requiredText_(p.code, "Kode area").toUpperCase();
  const buildings = readBuildings_();
  ensureUniqueBuilding_(buildings, name, code, null);
  const nextOrder = buildings.reduce((m, b) => Math.max(m, Number(b.sortOrder) || 0), 0) + 1;
  getSheet_("Buildings").appendRow([name, code, nextOrder, new Date()]);
  return { status: "success", message: "Area berhasil ditambahkan.", recordId: name };
}

function updateBuilding_(p) {
  const oldName = requiredText_(p.oldName, "Nama area lama");
  const name = requiredText_(p.name, "Nama area baru");
  const code = requiredText_(p.code, "Kode area").toUpperCase();
  const buildings = readBuildings_();
  const index = buildings.findIndex(b => b.name === oldName);
  if (index < 0) throw new Error("Area bangunan tidak ditemukan: " + oldName);
  ensureUniqueBuilding_(buildings, name, code, oldName);

  const sheet = getSheet_("Buildings");
  const row = index + 2;
  sheet.getRange(row, 1, 1, 4).setValues([[name, code, buildings[index].sortOrder || index + 1, new Date()]]);

  if (oldName !== name) {
    const boq = readRecords_("BOQ_Items", "idItem").map(item => item.bangunan === oldName ? Object.assign({}, item, { bangunan: name }) : item);
    const logs = readRecords_("Inspection_Logs", "idLog").map(log => log.bangunan === oldName ? Object.assign({}, log, { bangunan: name }) : log);
    rewriteRecords_("BOQ_Items", boq, "idItem");
    rewriteRecords_("Inspection_Logs", logs, "idLog");
    const tagSheet = getSpreadsheet_().getSheetByName("Tag_Register");
    if (tagSheet && tagSheet.getLastRow() > 1) {
      const registrations = readTagRegistrations_().map(tag => tag.bangunan === oldName ? Object.assign({}, tag, { bangunan: name, updatedAt: new Date() }) : tag);
      rewriteTagRegistrations_(registrations);
    }
  }
  return { status: "success", message: "Area berhasil diperbarui.", recordId: name };
}

function deleteBuilding_(p) {
  const name = requiredText_(p.name, "Nama area");
  const buildings = readBuildings_();
  if (buildings.length <= 1) throw new Error("Minimal harus tersisa satu area bangunan.");
  const index = buildings.findIndex(b => b.name === name);
  if (index < 0) throw new Error("Area bangunan tidak ditemukan: " + name);
  getSheet_("Buildings").deleteRow(index + 2);
  // BOQ dan log tetap dipertahankan sesuai perilaku index.html.
  return { status: "success", message: "Area dihapus; data BOQ dan log dipertahankan.", recordId: name };
}

function ensureUniqueBuilding_(buildings, name, code, exceptName) {
  const duplicateName = buildings.some(b => String(b.name).toLowerCase() === name.toLowerCase() && b.name !== exceptName);
  if (duplicateName) throw new Error("Nama area sudah digunakan: " + name);
  const duplicateCode = buildings.some(b => String(b.code).toUpperCase() === code.toUpperCase() && b.name !== exceptName);
  if (duplicateCode) throw new Error("Kode area sudah digunakan: " + code);
}

function readBuildings_() {
  const sh = getSheet_("Buildings");
  if (sh.getLastRow() <= 1) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues()
    .filter(row => row[0])
    .map(row => ({ name: String(row[0]), code: String(row[1]), sortOrder: Number(row[2]) || 0 }));
}

// -----------------------------------------------------------------------------
// WELDER NAMES
// -----------------------------------------------------------------------------
function updateWelderNames_(p) {
  const names = Array.isArray(p.welderNames)
    ? p.welderNames.map(v => requiredText_(v, "Nama welder"))
    : [];
  if (names.length < 2) throw new Error("Minimal dua nama welder harus tersedia.");
  const normalized = names.map(v => v.toLowerCase());
  if (new Set(normalized).size !== normalized.length) throw new Error("Nama welder tidak boleh duplikat.");
  setSetting_("welderNames", names);
  return { status: "success", welderNames: names, message: names.length + " nama welder berhasil disimpan." };
}

// -----------------------------------------------------------------------------
// TAG REGISTER — MAPPING KODE TAG FISIK KE NOMOR UNIT
// Tab ini merupakan tambahan baru. Data BOQ, log inspeksi, dan foto lama tidak dimigrasi/diubah.
// -----------------------------------------------------------------------------
// -----------------------------------------------------------------------------
// MATERIAL INSPECTION RECEIVING (MIR) — TAB BARU DIBUAT SAAT INPUT PERTAMA
// Tidak dimasukkan ke SHEET_HEADERS agar tidak memerlukan setup ulang dan tidak
// menyentuh struktur/tab lama. Satu baris mewakili satu jenis material pada PO.
// -----------------------------------------------------------------------------
const MATERIAL_RECEIVING_HEADERS_ = [
  "idMir", "description", "quantity", "unit", "poNumber", "heatBatchNo",
  "millCertificate", "visualCheck", "result", "createdBy", "createdAt", "updatedBy", "updatedAt",
  // Ditambahkan di kolom paling akhir. Kolom ACC/REJ lama tidak dihapus/ditimpa.
  "qtyReceived"
];

function isPurchasingUser_(user) {
  const role = String(user && user.role || "").toLowerCase().replace(/[\s_-]/g, "");
  return ["purchasing", "procurement", "purchase"].includes(role);
}

function isMaterialReceivingInspector_(user) {
  const role = String(user && user.role || "");
  return role === "PM" || role === "Site_Engineer" || (role === "Teknisi" && user.bisaInput === true);
}

function canReadMaterialReceiving_(user) {
  return isPurchasingUser_(user) || isMaterialReceivingInspector_(user);
}

function getMaterialReceivingSheet_(createIfMissing) {
  const ss = getSpreadsheet_();
  let sh = ss.getSheetByName("Material_Receiving");
  if (!sh && createIfMissing) {
    sh = ss.insertSheet("Material_Receiving");
    sh.getRange(1, 1, 1, MATERIAL_RECEIVING_HEADERS_.length).setValues([MATERIAL_RECEIVING_HEADERS_]);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, MATERIAL_RECEIVING_HEADERS_.length)
      .setBackground("#0f172a").setFontColor("#ffffff").setFontWeight("bold");
    [145, 280, 90, 90, 190, 150, 180, 120, 90, 160, 145, 160, 145, 115]
      .forEach((width, i) => sh.setColumnWidth(i + 1, width));
    sh.getRange(2, 14, Math.max(1, sh.getMaxRows() - 1), 1).setNumberFormat("0.##");
    return sh;
  }
  if (!sh) return null;

  if (sh.getLastRow() === 0) {
    if (sh.getMaxColumns() < MATERIAL_RECEIVING_HEADERS_.length) {
      sh.insertColumnsAfter(sh.getMaxColumns(), MATERIAL_RECEIVING_HEADERS_.length - sh.getMaxColumns());
    }
    sh.getRange(1, 1, 1, MATERIAL_RECEIVING_HEADERS_.length).setValues([MATERIAL_RECEIVING_HEADERS_]);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, MATERIAL_RECEIVING_HEADERS_.length)
      .setBackground("#0f172a").setFontColor("#ffffff").setFontWeight("bold");
    return sh;
  }

  // Validasi 13 kolom lama tanpa mengubah urutannya.
  const legacyHeaders = MATERIAL_RECEIVING_HEADERS_.slice(0, 13);
  const current = sh.getRange(1, 1, 1, legacyHeaders.length).getDisplayValues()[0];
  const mismatch = legacyHeaders.some((h, i) => String(current[i] || "") !== h);
  if (mismatch) {
    throw new Error("Header 13 kolom lama pada tab Material_Receiving tidak sesuai. Data lama tidak diubah.");
  }

  // Migrasi non-destruktif: kolom qtyReceived ditambahkan hanya jika kosong.
  if (sh.getMaxColumns() < 14) sh.insertColumnsAfter(sh.getMaxColumns(), 14 - sh.getMaxColumns());
  const receivedHeader = String(sh.getRange(1, 14).getDisplayValue() || "").trim();
  if (!receivedHeader) {
    // Jika kolom 14 ternyata sudah berisi data tanpa header, hentikan agar tidak tertimpa.
    const lastRow = sh.getLastRow();
    const existingExtraData = lastRow > 1
      ? sh.getRange(2, 14, lastRow - 1, 1).getDisplayValues().some(row => String(row[0] || "").trim() !== "")
      : false;
    if (existingExtraData) {
      throw new Error("Kolom N pada Material_Receiving sudah berisi data tanpa header. Periksa secara manual; sistem tidak menimpa data tersebut.");
    }
    sh.getRange(1, 14).setValue("qtyReceived");
    sh.getRange(1, 14).setBackground("#0f172a").setFontColor("#ffffff").setFontWeight("bold");
    sh.setColumnWidth(14, 115);
  } else if (receivedHeader !== "qtyReceived") {
    throw new Error("Kolom N Material_Receiving bukan qtyReceived. Tidak ada data yang diubah.");
  }

  sh.getRange(2, 14, Math.max(1, sh.getMaxRows() - 1), 1).setNumberFormat("0.##");
  sh.setFrozenRows(1);
  return sh;
}

function readMaterialReceivingRecords_() {
  const sh = getMaterialReceivingSheet_(false);
  if (!sh || sh.getLastRow() <= 1) return [];
  const rowCount = sh.getLastRow() - 1;
  const rows = sh.getRange(2, 1, rowCount, MATERIAL_RECEIVING_HEADERS_.length).getDisplayValues();
  const rawRows = sh.getRange(2, 1, rowCount, MATERIAL_RECEIVING_HEADERS_.length).getValues();
  return rows.map((row, index) => ({ row, raw: rawRows[index] }))
    .filter(entry => String(entry.row[0] || "").trim())
    .map(entry => {
      const receivedText = String(entry.row[13] || "").trim();
      const receivedRaw = entry.raw[13];
      const qtyReceived = receivedText === "" ? null : Number(receivedRaw);
      return {
        idMir: String(entry.row[0] || ""),
        description: String(entry.row[1] || ""),
        quantity: Number(entry.raw[2]) || 0,
        unit: String(entry.row[3] || ""),
        poNumber: String(entry.row[4] || ""),
        heatBatchNo: String(entry.row[5] || ""),
        millCertificate: String(entry.row[6] || ""),
        visualCheck: String(entry.row[7] || "Pending"),
        // result lama dibaca hanya untuk kompatibilitas; tidak lagi dipakai di UI.
        result: String(entry.row[8] || "Pending"),
        createdBy: String(entry.row[9] || ""),
        createdAt: String(entry.row[10] || ""),
        updatedBy: String(entry.row[11] || ""),
        updatedAt: String(entry.row[12] || ""),
        qtyReceived: receivedText === "" ? null : (Number.isFinite(qtyReceived) ? qtyReceived : null)
      };
    });
}

function validateMaterialReceivingInput_(p) {
  const description = requiredText_(p.description, "Description of Material");
  const quantity = Number(p.quantity);
  if (!Number.isFinite(quantity) || quantity <= 0) throw new Error("Quantity wajib berupa angka lebih dari 0.");
  const unit = requiredText_(p.unit, "Satuan").toUpperCase();
  const poNumber = requiredText_(p.poNumber, "PO Number");
  const heatBatchNo = String(p.heatBatchNo == null ? "" : p.heatBatchNo).trim() || "-";
  const millCertificate = String(p.millCertificate == null ? "" : p.millCertificate).trim() || "-";
  return { description, quantity, unit, poNumber, heatBatchNo, millCertificate };
}

function writeMaterialReceivingRow_(sh, rowNumber, record) {
  // Identitas/referensi ditulis sebagai teks; kuantitas order dan diterima numerik.
  sh.getRange(rowNumber, 1, 1, 2).setNumberFormat("@");
  sh.getRange(rowNumber, 4, 1, 10).setNumberFormat("@");
  sh.getRange(rowNumber, 3).setNumberFormat("0.##");
  sh.getRange(rowNumber, 14).setNumberFormat("0.##");
  sh.getRange(rowNumber, 1, 1, MATERIAL_RECEIVING_HEADERS_.length).setValues([[
    String(record.idMir || ""), String(record.description || ""), Number(record.quantity) || 0,
    String(record.unit || ""), String(record.poNumber || ""), String(record.heatBatchNo || "-"),
    String(record.millCertificate || "-"), String(record.visualCheck || "Pending"),
    String(record.result || "Pending"), String(record.createdBy || ""), String(record.createdAt || ""),
    String(record.updatedBy || ""), String(record.updatedAt || ""),
    record.qtyReceived === null || record.qtyReceived === undefined || record.qtyReceived === ""
      ? "" : (Number(record.qtyReceived) || 0)
  ]]);
}

function findMaterialReceivingRow_(sh, idMir) {
  if (!sh || sh.getLastRow() <= 1) return -1;
  const ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getDisplayValues().map(row => String(row[0] || ""));
  const index = ids.indexOf(String(idMir || ""));
  return index < 0 ? -1 : index + 2;
}

function addMaterialReceiving_(p) {
  const user = p._authUser || {};
  const input = validateMaterialReceivingInput_(p);
  const sh = getMaterialReceivingSheet_(true);
  const now = formatNow_();
  const record = Object.assign({
    idMir: "MIR-" + Utilities.getUuid(),
    visualCheck: "Pending",
    result: "Pending", // Kolom legacy, dipertahankan untuk histori lama.
    qtyReceived: 0,
    createdBy: user.nama || p.userName || "Purchasing",
    createdAt: now,
    updatedBy: user.nama || p.userName || "Purchasing",
    updatedAt: now
  }, input);
  const rowNumber = sh.getLastRow() + 1;
  writeMaterialReceivingRow_(sh, rowNumber, record);
  return { status: "success", message: "Material berhasil ditambahkan ke Material Inspection Receiving.", recordId: record.idMir };
}

function updateMaterialReceiving_(p) {
  const idMir = requiredText_(p.idMir, "ID Material Receiving");
  const sh = getMaterialReceivingSheet_(false);
  const rowNumber = findMaterialReceivingRow_(sh, idMir);
  if (rowNumber < 0) throw new Error("Data Material Inspection Receiving tidak ditemukan.");
  const existing = readMaterialReceivingRecords_().find(item => item.idMir === idMir);
  if (!existing) throw new Error("Data Material Inspection Receiving tidak ditemukan.");
  const user = p._authUser || {};
  const isManager = user.role === "PM" || user.role === "Site_Engineer";
  if (!isManager && (
    existing.visualCheck !== "Pending" ||
    existing.result !== "Pending" ||
    (existing.qtyReceived !== null && Number(existing.qtyReceived) > 0)
  )) {
    throw new Error("Data sudah memiliki catatan pemeriksaan atau penerimaan. Purchasing tidak dapat mengubah data tersebut.");
  }
  const input = validateMaterialReceivingInput_(p);
  const now = formatNow_();
  const updated = Object.assign({}, existing, input, {
    updatedBy: user.nama || p.userName || "",
    updatedAt: now
  });
  writeMaterialReceivingRow_(sh, rowNumber, updated);
  return { status: "success", message: "Data material berhasil diperbarui.", recordId: idMir };
}

function deleteMaterialReceiving_(p) {
  const idMir = requiredText_(p.idMir, "ID Material Receiving");
  const sh = getMaterialReceivingSheet_(false);
  const rowNumber = findMaterialReceivingRow_(sh, idMir);
  if (rowNumber < 0) throw new Error("Data Material Inspection Receiving tidak ditemukan.");
  const existing = readMaterialReceivingRecords_().find(item => item.idMir === idMir);
  if (existing && (
    existing.visualCheck !== "Pending" ||
    existing.result !== "Pending" ||
    (existing.qtyReceived !== null && Number(existing.qtyReceived) > 0)
  )) {
    throw new Error("Data yang sudah memiliki pemeriksaan atau penerimaan tidak dapat dihapus agar riwayat tetap terjaga.");
  }
  sh.deleteRow(rowNumber);
  return { status: "success", message: "Baris Material Inspection Receiving berhasil dihapus.", recordId: idMir };
}

function updateMaterialReceivingQty_(p) {
  const idMir = requiredText_(p.idMir, "ID Material Receiving");
  const qtyRaw = p.qtyReceived;
  if (qtyRaw === "" || qtyRaw === null || qtyRaw === undefined) {
    throw new Error("Qty Diterima wajib diisi. Masukkan 0 apabila belum ada material yang datang.");
  }
  const qtyReceived = Number(qtyRaw);
  if (!Number.isFinite(qtyReceived) || qtyReceived < 0) {
    throw new Error("Qty Diterima harus berupa angka 0 atau lebih.");
  }
  const sh = getMaterialReceivingSheet_(false);
  const rowNumber = findMaterialReceivingRow_(sh, idMir);
  if (rowNumber < 0) throw new Error("Data Material Inspection Receiving tidak ditemukan.");
  const existing = readMaterialReceivingRecords_().find(item => item.idMir === idMir);
  if (!existing) throw new Error("Data Material Inspection Receiving tidak ditemukan.");

  const user = p._authUser || {};
  // Endpoint ini hanya mengubah jumlah fisik yang datang; Visual Check dan kolom legacy ACC/REJ tidak disentuh.
  sh.getRange(rowNumber, 14).setNumberFormat("0.##").setValue(qtyReceived);
  sh.getRange(rowNumber, 12, 1, 2).setNumberFormat("@");
  sh.getRange(rowNumber, 12, 1, 2).setValues([[user.nama || p.userName || "", formatNow_()]]);
  return {
    status: "success",
    message: "Qty Diterima berhasil diperbarui.",
    recordId: idMir,
    qtyReceived: qtyReceived,
    qtyRemaining: Number(existing.quantity || 0) - qtyReceived
  };
}

function updateMaterialReceivingCheck_(p) {
  const idMir = requiredText_(p.idMir, "ID Material Receiving");
  const visualCheck = String(p.visualCheck || "Pending").trim();
  const qtyReceived = Number(p.qtyReceived);
  if (!["Pending", "✓", "X"].includes(visualCheck)) {
    throw new Error("Pilihan Visual Check tidak valid.");
  }
  if (!Number.isFinite(qtyReceived) || qtyReceived < 0) {
    throw new Error("Qty Diterima wajib berupa angka 0 atau lebih.");
  }

  const sh = getMaterialReceivingSheet_(false);
  const rowNumber = findMaterialReceivingRow_(sh, idMir);
  if (rowNumber < 0) throw new Error("Data Material Inspection Receiving tidak ditemukan.");
  const existing = readMaterialReceivingRecords_().find(item => item.idMir === idMir);
  if (!existing) throw new Error("Data Material Inspection Receiving tidak ditemukan.");

  const user = p._authUser || {};
  // Visual Check dan Qty Diterima dicatat terpisah; kolom hasil ACC/REJ lama tidak disentuh.
  sh.getRange(rowNumber, 8).setNumberFormat("@").setValue(visualCheck);
  sh.getRange(rowNumber, 14).setNumberFormat("0.##").setValue(qtyReceived);
  sh.getRange(rowNumber, 12, 1, 2).setNumberFormat("@");
  sh.getRange(rowNumber, 12, 1, 2).setValues([[user.nama || p.userName || "", formatNow_()]]);
  return {
    status: "success",
    message: "Visual Check dan Qty Diterima berhasil diperbarui.",
    recordId: idMir,
    qtyReceived: qtyReceived,
    qtyRemaining: Number(existing.quantity || 0) - qtyReceived
  };
}

const TAG_REGISTER_HEADERS_ = [
  "tagCode", "bangunan", "kodeItem", "tagType", "unitList", "qty",
  "createdBy", "createdAt", "updatedBy", "updatedAt"
];

function getTagRegisterSheet_(createIfMissing) {
  const ss = getSpreadsheet_();
  let sh = ss.getSheetByName("Tag_Register");
  if (!sh && createIfMissing) {
    sh = ss.insertSheet("Tag_Register");
    sh.getRange(1, 1, 1, TAG_REGISTER_HEADERS_.length).setValues([TAG_REGISTER_HEADERS_]);
    sh.setFrozenRows(1);
    return sh;
  }
  if (!sh) return null;
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, TAG_REGISTER_HEADERS_.length).setValues([TAG_REGISTER_HEADERS_]);
    sh.setFrozenRows(1);
    return sh;
  }
  const current = sh.getRange(1, 1, 1, TAG_REGISTER_HEADERS_.length).getDisplayValues()[0];
  const mismatch = TAG_REGISTER_HEADERS_.some((h, i) => String(current[i] || "") !== h);
  if (mismatch) throw new Error("Header tab Tag_Register tidak sesuai. Tidak ada data lama yang diubah; periksa header tab baru ini.");
  return sh;
}

function normalizeTagCode_(value) {
  return String(value == null ? "" : value)
    .replace(/[\u0000-\u001f\u007f]/g, "")
    .replace(/^\](?:C0|C1|A0|Q3|d2)/i, "")
    .replace(/^\*+|\*+$/g, "")
    .replace(/\s+/g, "")
    .trim()
    .toUpperCase();
}

function readTagRegistrations_() {
  const sh = getTagRegisterSheet_(false);
  if (!sh || sh.getLastRow() <= 1) return [];
  const rowCount = sh.getLastRow() - 1;
  const rows = sh.getRange(2, 1, rowCount, TAG_REGISTER_HEADERS_.length).getValues();
  // getDisplayValues menjaga tampilan nomor unit, termasuk nol di depan.
  // getValues tetap dipakai untuk mendeteksi sel E yang telanjur menjadi angka.
  const displayRows = sh.getRange(2, 1, rowCount, TAG_REGISTER_HEADERS_.length).getDisplayValues();
  return rows.map((row, rowIndex) => ({ row: row, rowIndex: rowIndex }))
    .filter(entry => entry.row[0])
    .map(entry => {
      const row = entry.row;
      const rowIndex = entry.rowIndex;
      return {
      tagCode: normalizeTagCode_(row[0]),
      bangunan: String(row[1] || ""),
      kodeItem: String(row[2] || ""),
      tagType: String(row[3] || ""),
      unitList: String(displayRows[rowIndex][4] || ""),
      // Kolom E wajib bertipe string. Angka yang tampil seperti 1.002 tidak boleh
      // ditafsirkan sebagai daftar unit karena dapat menyebabkan salah mapping.
      _unitListStoredAsText: typeof row[4] === "string" || row[4] === "",
      _unitListRawValue: row[4],
      qty: Number(row[5]) || 0,
      createdBy: String(row[6] || ""),
      createdAt: row[7] instanceof Date ? Utilities.formatDate(row[7], CONFIG.TIME_ZONE, "yyyy-MM-dd HH:mm") : String(row[7] || ""),
      updatedBy: String(row[8] || ""),
      updatedAt: row[9] instanceof Date ? Utilities.formatDate(row[9], CONFIG.TIME_ZONE, "yyyy-MM-dd HH:mm") : String(row[9] || "")
    };
  });
}

/** Mengubah mapping tersimpan menjadi daftar unit kanonis tanpa menebak nilai yang rusak. */
function parseRegisteredUnitList_(registration) {
  const tagCode = String(registration && registration.tagCode || "(kode tag tidak diketahui)");
  const raw = String(registration && registration.unitList || "").trim();
  const qty = Number(registration && registration.qty) || 0;
  if (registration && registration._unitListStoredAsText === false) {
    throw new Error(
      "Mapping nomor unit untuk " + tagCode + " tersimpan sebagai angka (contoh tampilan: " + raw + "). " +
      "Perbaiki Tag_Register kolom E (unitList): ubah Format menjadi Plain text, lalu ketik ulang daftar unit dengan koma, contoh 001,002. " +
      "Setelah itu tekan Refresh Data."
    );
  }
  if (!raw || !/^\d+(?:\s*[,;]\s*\d+)*$/.test(raw)) {
    throw new Error(
      "Format mapping nomor unit untuk " + tagCode + " tidak valid (" + (raw || "kosong") + "). " +
      "Gunakan teks dengan pemisah koma, contoh 001,002, pada Tag_Register kolom E (unitList)."
    );
  }
  const parts = raw.split(/[,;]/).map(value => value.trim());
  const units = [];
  const seen = {};
  parts.forEach(part => {
    const number = Number(part);
    if (!Number.isSafeInteger(number) || number < 1 || number > 999999) {
      throw new Error("Nomor unit pada mapping " + tagCode + " tidak valid: " + part + ".");
    }
    const normalized = String(number).padStart(3, "0");
    if (seen[normalized]) throw new Error("Nomor unit " + normalized + " tercantum lebih dari sekali pada mapping " + tagCode + ".");
    seen[normalized] = true;
    units.push(normalized);
  });
  if (!Number.isSafeInteger(qty) || qty < 1 || units.length !== qty) {
    throw new Error(
      "Jumlah nomor unit pada mapping " + tagCode + " (" + units.length + ") tidak sama dengan Qty (" + qty + "). " +
      "Periksa kembali Tag_Register kolom E (unitList) dan F (qty)."
    );
  }
  return units.sort((a, b) => Number(a) - Number(b));
}


/** Bentuk aman untuk frontend: mapping valid dikirim sebagai teks kanonis; mapping rusak dikosongkan. */
function toPublicTagRegistration_(tag) {
  const publicTag = Object.assign({}, tag);
  try {
    publicTag.unitList = parseRegisteredUnitList_(tag).join(",");
    publicTag.mappingValid = true;
    publicTag.mappingError = "";
  } catch (err) {
    // Kosongkan mapping rusak supaya frontend tidak dapat melakukan auto-select yang keliru.
    // PM/SE masih dapat membuka Edit dan menyimpan ulang mapping yang benar.
    publicTag.unitList = "";
    publicTag.mappingValid = false;
    publicTag.mappingError = String(err && err.message || err);
  }
  delete publicTag._unitListStoredAsText;
  delete publicTag._unitListRawValue;
  return publicTag;
}

function rewriteTagRegistrations_(registrations) {
  const sh = getTagRegisterSheet_(true);
  const lastRow = sh.getLastRow();
  if (lastRow > 1) sh.getRange(2, 1, lastRow - 1, TAG_REGISTER_HEADERS_.length).clearContent();
  if (!registrations.length) return;
  const rows = registrations.map(tag => [
    tag.tagCode || "", tag.bangunan || "", tag.kodeItem || "", tag.tagType || "",
    // Pertahankan nilai mentah untuk baris lama yang telanjur numerik; jangan
    // mengubahnya diam-diam menjadi mapping teks yang tampak valid.
    tag._unitListStoredAsText === false ? tag._unitListRawValue : String(tag.unitList || ""),
    Number(tag.qty) || 0, tag.createdBy || "", tag.createdAt || new Date(),
    tag.updatedBy || "", tag.updatedAt || new Date()
  ]);
  // Format E sebagai teks SEBELUM setValues agar Sheets tidak mengubah 001,002.
  sh.getRange(2, 5, rows.length, 1).setNumberFormat("@");
  sh.getRange(2, 1, rows.length, TAG_REGISTER_HEADERS_.length).setValues(rows);
}

function writeTagRegistrationRow_(sh, rowNumber, values) {
  // Kolom E (unitList) harus Plain text sebelum nilai daftar unit ditulis.
  sh.getRange(rowNumber, 5).setNumberFormat("@");
  sh.getRange(rowNumber, 1, 1, TAG_REGISTER_HEADERS_.length).setValues([values]);
}

function findTagRegistration_(tagCode) {
  const normalized = normalizeTagCode_(tagCode);
  if (!normalized) return null;
  return readTagRegistrations_().find(tag => tag.tagCode === normalized) || null;
}

function registerTag_(p) {
  const tagCode = normalizeTagCode_(requiredText_(p.tagCode, "Kode Tag Fisik"));
  const bangunan = requiredText_(p.bangunan, "Area bangunan");
  const kodeItem = requiredText_(p.kodeItem, "Kode item BOQ");
  const tagType = String(p.tagType || "").trim().toUpperCase();
  if (!["SINGLE", "BUNDLE"].includes(tagType)) throw new Error("Jenis tag harus Single Unit atau Bundle.");

  const building = readBuildings_().find(item => item.name === bangunan);
  if (!building) throw new Error("Area bangunan tidak ditemukan pada master.");
  const boqItem = readRecords_("BOQ_Items", "idItem").find(item => item.bangunan === bangunan && item.kodeItem === kodeItem);
  if (!boqItem) throw new Error("Kode item BOQ tidak ditemukan pada area yang dipilih.");

  // Pola kode fisik harus cocok dengan kombinasi area + kode BOQ yang dipilih.
  const prefix = String(building.code || "").trim().toUpperCase() + "-" + kodeItem.toUpperCase() + "-";
  if (!tagCode.startsWith(prefix) || !/^\d{1,6}$/.test(tagCode.slice(prefix.length))) {
    throw new Error("Kode tag tidak sesuai. Gunakan format " + prefix + "001 (sesuai label barcode yang dicetak).");
  }

  const units = normalizeUnitList_(p.unitList, Number(boqItem.target) || 0);
  if (tagType === "SINGLE" && units.length !== 1) throw new Error("Single Unit harus berisi tepat satu nomor unit.");
  if (tagType === "BUNDLE" && units.length < 2) throw new Error("Bundle harus berisi minimal dua nomor unit.");
  if (!units.length) throw new Error("Nomor unit wajib diisi.");

  const registrations = readTagRegistrations_();
  if (registrations.some(tag => tag.tagCode === tagCode)) throw new Error("Kode Tag Fisik sudah terdaftar: " + tagCode);
  const existingLog = readRecords_("Inspection_Logs", "idLog").find(log => normalizeTagCode_(log.tagBundel) === tagCode);
  if (existingLog) throw new Error("Kode Tag Fisik sudah digunakan pada data inspeksi lama. Data historis tidak diubah dan tag ini tidak dapat didaftarkan ulang.");

  // Cegah dua tag baru mengklaim unit yang sama, dan cegah registrasi atas unit yang telah masuk log lama.
  assertUnitsAvailable_(bangunan, kodeItem, units, null);
  const reserved = {};
  registrations.forEach(tag => {
    if (tag.bangunan !== bangunan || tag.kodeItem !== kodeItem) return;
    parseRegisteredUnitList_(tag).forEach(unit => { reserved[unit] = tag.tagCode; });
  });
  const conflicts = units.filter(unit => reserved[unit]);
  if (conflicts.length) throw new Error("Nomor unit sudah terdaftar pada Kode Tag lain: " + conflicts.map(unit => unit + " (" + reserved[unit] + ")").join(", "));

  const now = new Date();
  const userName = String(p.userName || (p._authUser && p._authUser.nama) || "PM/SE");
  const sh = getTagRegisterSheet_(true);
  const newRow = sh.getLastRow() + 1;
  writeTagRegistrationRow_(sh, newRow, [tagCode, bangunan, kodeItem, tagType, units.join(","), units.length, userName, now, userName, now]);

  return {
    status: "success",
    recordId: tagCode,
    tagRegistration: {
      tagCode: tagCode, bangunan: bangunan, kodeItem: kodeItem,
      tagType: tagType, unitList: units.join(","), qty: units.length,
      createdBy: userName, createdAt: Utilities.formatDate(now, CONFIG.TIME_ZONE, "yyyy-MM-dd HH:mm")
    },
    message: "Kode Tag Fisik berhasil didaftarkan. Mapping unit tersimpan tanpa mengubah data historis."
  };
}


function updateTagRegistration_(p) {
  const oldTagCode = normalizeTagCode_(requiredText_(p.oldTagCode, "Kode Tag lama"));
  const tagCode = normalizeTagCode_(requiredText_(p.tagCode, "Kode Tag Fisik"));
  const bangunan = requiredText_(p.bangunan, "Area bangunan");
  const kodeItem = requiredText_(p.kodeItem, "Kode item BOQ");
  const tagType = String(p.tagType || "").trim().toUpperCase();
  if (!["SINGLE", "BUNDLE"].includes(tagType)) throw new Error("Jenis tag harus Single Unit atau Bundle.");

  const registrations = readTagRegistrations_();
  const existing = registrations.find(tag => tag.tagCode === oldTagCode);
  if (!existing) throw new Error("Registrasi tag yang akan diedit tidak ditemukan: " + oldTagCode);

  // Mapping yang sudah terpakai di inspeksi dikunci agar barcode dan histori tetap konsisten.
  const logs = readRecords_("Inspection_Logs", "idLog");
  if (logs.some(log => normalizeTagCode_(log.tagBundel) === oldTagCode)) {
    throw new Error("Tag sudah digunakan pada log inspeksi. Mapping tidak dapat diedit agar data historis tetap konsisten.");
  }

  const building = readBuildings_().find(item => item.name === bangunan);
  if (!building) throw new Error("Area bangunan tidak ditemukan pada master.");
  const boqItem = readRecords_("BOQ_Items", "idItem").find(item => item.bangunan === bangunan && item.kodeItem === kodeItem);
  if (!boqItem) throw new Error("Kode item BOQ tidak ditemukan pada area yang dipilih.");

  const prefix = String(building.code || "").trim().toUpperCase() + "-" + kodeItem.toUpperCase() + "-";
  if (!tagCode.startsWith(prefix) || !/^\d{1,6}$/.test(tagCode.slice(prefix.length))) {
    throw new Error("Kode tag tidak sesuai. Gunakan format " + prefix + "001 (sesuai label barcode yang dicetak).");
  }

  const units = normalizeUnitList_(p.unitList, Number(boqItem.target) || 0);
  if (tagType === "SINGLE" && units.length !== 1) throw new Error("Single Unit harus berisi tepat satu nomor unit.");
  if (tagType === "BUNDLE" && units.length < 2) throw new Error("Bundle harus berisi minimal dua nomor unit.");
  if (!units.length) throw new Error("Nomor unit wajib diisi.");

  if (registrations.some(tag => tag.tagCode !== oldTagCode && tag.tagCode === tagCode)) {
    throw new Error("Kode Tag Fisik sudah terdaftar: " + tagCode);
  }
  if (tagCode !== oldTagCode && logs.some(log => normalizeTagCode_(log.tagBundel) === tagCode)) {
    throw new Error("Kode Tag Fisik baru sudah digunakan pada data inspeksi lama dan tidak dapat dipakai ulang.");
  }

  assertUnitsAvailable_(bangunan, kodeItem, units, null);
  const reserved = {};
  registrations.forEach(tag => {
    if (tag.tagCode === oldTagCode || tag.bangunan !== bangunan || tag.kodeItem !== kodeItem) return;
    parseRegisteredUnitList_(tag).forEach(unit => { reserved[unit] = tag.tagCode; });
  });
  const conflicts = units.filter(unit => reserved[unit]);
  if (conflicts.length) {
    throw new Error("Nomor unit sudah terdaftar pada Kode Tag lain: " + conflicts.map(unit => unit + " (" + reserved[unit] + ")").join(", "));
  }

  const sh = getTagRegisterSheet_(false);
  if (!sh || sh.getLastRow() <= 1) throw new Error("Daftar Tag_Register tidak tersedia.");
  const values = sh.getRange(2, 1, sh.getLastRow() - 1, TAG_REGISTER_HEADERS_.length).getValues();
  const rowIndex = values.findIndex(row => normalizeTagCode_(row[0]) === oldTagCode);
  if (rowIndex < 0) throw new Error("Baris registrasi tag tidak ditemukan.");

  const now = new Date();
  const userName = String(p.userName || (p._authUser && p._authUser.nama) || "PM/SE");
  const oldRow = values[rowIndex];
  writeTagRegistrationRow_(sh, rowIndex + 2, [
    tagCode, bangunan, kodeItem, tagType, units.join(","), units.length,
    oldRow[6] || userName, oldRow[7] || now, userName, now
  ]);

  return {
    status: "success",
    recordId: tagCode,
    message: "Registrasi Kode Tag Fisik berhasil diperbarui. Data BOQ dan log inspeksi tidak diubah.",
    tagRegistration: {
      tagCode: tagCode, bangunan: bangunan, kodeItem: kodeItem,
      tagType: tagType, unitList: units.join(","), qty: units.length,
      createdBy: oldRow[6] || userName, updatedBy: userName,
      updatedAt: Utilities.formatDate(now, CONFIG.TIME_ZONE, "yyyy-MM-dd HH:mm")
    }
  };
}

function deleteTagRegistration_(p) {
  const tagCode = normalizeTagCode_(requiredText_(p.tagCode, "Kode Tag Fisik"));
  const sh = getTagRegisterSheet_(false);
  if (!sh || sh.getLastRow() <= 1) throw new Error("Daftar Tag_Register masih kosong.");
  const registrations = readTagRegistrations_();
  const existing = registrations.find(tag => tag.tagCode === tagCode);
  if (!existing) throw new Error("Registrasi tag tidak ditemukan: " + tagCode);

  const usedLog = readRecords_("Inspection_Logs", "idLog").find(log => normalizeTagCode_(log.tagBundel) === tagCode);
  if (usedLog) throw new Error("Tag ini sudah digunakan pada log inspeksi. Mapping tidak boleh dihapus agar riwayat tetap konsisten.");

  const values = sh.getRange(2, 1, sh.getLastRow() - 1, TAG_REGISTER_HEADERS_.length).getValues();
  const index = values.findIndex(row => normalizeTagCode_(row[0]) === tagCode);
  if (index < 0) throw new Error("Baris registrasi tag tidak ditemukan.");
  sh.deleteRow(index + 2);
  return { status: "success", recordId: tagCode, message: "Registrasi tag yang belum digunakan berhasil dihapus. Data BOQ dan log inspeksi tidak diubah." };
}

function assertTagRegistrationMatchesInspection_(tagCode, bangunan, kodeItem, units) {
  const registration = findTagRegistration_(tagCode);
  if (!registration) return null; // Barcode lama yang belum didaftarkan tetap memakai alur manual sebelumnya.
  const registeredUnits = parseRegisteredUnitList_(registration);
  const submittedUnits = units.slice().sort((a, b) => Number(a) - Number(b));
  if (registration.bangunan !== bangunan || registration.kodeItem !== kodeItem) {
    throw new Error("Kode Tag Fisik terdaftar untuk area/item yang berbeda. Periksa Tag_Register.");
  }
  if (registeredUnits.slice().sort().join(",") !== submittedUnits.join(",")) {
    throw new Error("Nomor unit yang dipilih tidak sama dengan mapping Tag_Register (" + registration.unitList + "). Pilihan unit dibatalkan untuk mencegah salah qty.");
  }
  return registration;
}

// -----------------------------------------------------------------------------
// INSPEKSI / BUNDLE TAGGING
// -----------------------------------------------------------------------------
function addInspection_(p) {
  const bangunan = requiredText_(p.bangunan, "Area bangunan");
  const kodeItem = requiredText_(p.kodeItem, "Kode item");
  const item = readRecords_("BOQ_Items", "idItem").find(x => x.bangunan === bangunan && x.kodeItem === kodeItem);
  if (!item) throw new Error("Item BOQ tidak ditemukan untuk " + bangunan + " / " + kodeItem);

  const tagBundel = requiredText_(p.tagBundel, "Kode Tag Fisik").replace(/\s+/g, "").toUpperCase();
  const duplicateTag = readRecords_("Inspection_Logs", "idLog").find(log =>
    String(log.tagBundel || "").replace(/\s+/g, "").toUpperCase() === tagBundel
  );
  if (duplicateTag) {
    throw new Error("Kode Tag Fisik " + tagBundel + " sudah pernah digunakan pada log " + duplicateTag.idLog + " (" + duplicateTag.bangunan + " / " + duplicateTag.kodeItem + "). Gunakan kode tag yang belum tercatat.");
  }

  const units = normalizeUnitList_(p.unitList, Number(item.target) || 0);
  if (!units.length) throw new Error("Minimal satu nomor unit harus dicatat.");
  assertTagRegistrationMatchesInspection_(tagBundel, bangunan, kodeItem, units);
  assertUnitsAvailable_(bangunan, kodeItem, units, null);
  const requiresWelder = item.prosesWelder === true;
  const welderName = requiresWelder ? requiredText_(p.welder, "Nama welder") : "";

  const statusQc = p.statusQc === "Rework" ? "Rework" : "OK";
  const photoUrl = p.fotoBase64 ? savePhoto_(p.fotoBase64, "INSPEKSI_" + tagBundel) : "";
  if (p.fotoBase64 && !photoUrl) throw new Error("Foto inspeksi gagal diunggah ke Google Drive.");

  const nowText = formatNow_();
  const idLog = "LOG-" + new Date().getTime();
  const log = {
    idLog: idLog,
    tagBundel: tagBundel,
    bangunan: bangunan,
    kodeItem: kodeItem,
    namaItem: String(p.namaItem || item.namaItem || kodeItem),
    unitList: units.join(","),
    qty: units.length,
    minggu: String(p.minggu || "-"),
    statusQc: statusQc,
    catatanInspeksi: String(p.catatanInspeksi || ""),
    welder: welderName,
    fotoQcOk: statusQc === "OK" ? photoUrl : "",
    fotoTemuanNg: statusQc === "Rework" ? photoUrl : "",
    fotoAfterRepair: "",
    catatanRepair: "",
    diinputOleh: String(p.userName || "User") + " (" + nowText + ")",
    statusApproval: statusQc === "Rework" ? "Rework" : "Menunggu Approval",
    approvedBy: "-",
    statusTracking: "Belum Siap",
    noKontainer: "",
    tglBerangkat: "",
    estimasiTiba: "",
    fotoShipping: "",
    tglTerimaPapua: "",
    kondisiPapua: "",
    catatanPapua: "",
    fotoIncomingPapua: "",
    papuaBy: ""
  };
  appendRecord_("Inspection_Logs", log, "idLog");
  return {
    status: "success",
    idLog: idLog,
    tagBundel: log.tagBundel,
    fotoQcOk: log.fotoQcOk,
    fotoTemuanNg: log.fotoTemuanNg,
    message: "Inspeksi dan tag bundle berhasil disimpan."
  };
}

function updateInspection_(p) {
  const idLog = requiredText_(p.idLog, "ID log inspeksi");
  const logs = readRecords_("Inspection_Logs", "idLog");
  const index = logs.findIndex(x => x.idLog === idLog);
  if (index < 0) throw new Error("Log inspeksi tidak ditemukan: " + idLog);

  const oldLog = logs[index];
  const trackingAdvanced = ["Dalam Pengiriman", "QC Incoming Papua"].indexOf(oldLog.statusTracking) >= 0;
  const item = readRecords_("BOQ_Items", "idItem").find(x => x.bangunan === oldLog.bangunan && x.kodeItem === oldLog.kodeItem);
  const units = normalizeUnitList_(p.unitList, item ? Number(item.target) || 0 : 999999);
  if (!units.length) throw new Error("Minimal satu nomor unit harus dicatat.");
  const requiresWelder = !!(item && item.prosesWelder === true);
  const welderName = requiresWelder ? requiredText_(p.welder, "Nama welder") : "";

  const nextStatus = p.statusQc === "Rework" ? "Rework" : "OK";
  if (trackingAdvanced && (units.join(",") !== String(oldLog.unitList || "") || nextStatus !== oldLog.statusQc)) {
    throw new Error("Nomor unit dan status QC terkunci setelah bundle masuk pengiriman atau QC Incoming Papua.");
  }
  if (!trackingAdvanced) assertUnitsAvailable_(oldLog.bangunan, oldLog.kodeItem, units, idLog);

  const updated = Object.assign({}, oldLog, {
    tagBundel: String(p.tagBundel || oldLog.tagBundel),
    unitList: units.join(","),
    qty: units.length,
    statusQc: nextStatus,
    statusApproval: String(p.statusApproval || (nextStatus === "Rework" ? "Rework" : "Menunggu Approval")),
    catatanInspeksi: String(p.catatanInspeksi || ""),
    welder: welderName,
    updatedBy: String(p.userName || "User") + " (" + formatNow_() + ")"
  });
  if (!trackingAdvanced && (updated.unitList !== oldLog.unitList || updated.statusQc !== oldLog.statusQc)) {
    updated.statusApproval = nextStatus === "Rework" ? "Rework" : "Menunggu Approval";
    updated.approvedBy = "-";
    updated.statusTracking = "Belum Siap";
  }
  logs[index] = updated;
  rewriteRecords_("Inspection_Logs", logs, "idLog");
  return { status: "success", message: "Koreksi inspeksi tersimpan di Google Sheets.", recordId: idLog };
}

function deleteInspection_(p) {
  const idLog = requiredText_(p.idLog, "ID log inspeksi");
  const existing = readRecords_("Inspection_Logs", "idLog").find(log => log.idLog === idLog);
  if (!existing) throw new Error("Log inspeksi tidak ditemukan: " + idLog);

  const deleted = deleteRecord_("Inspection_Logs", idLog, "idLog");
  if (!deleted) throw new Error("Log inspeksi gagal dihapus: " + idLog);

  return {
    status: "success",
    recordId: idLog,
    message: "Log inspeksi berhasil dihapus dari Google Sheets. Foto pada Google Drive tetap disimpan."
  };
}

function assertUnitsAvailable_(bangunan, kodeItem, units, exceptId) {
  const used = {};
  readRecords_("Inspection_Logs", "idLog").forEach(log => {
    if (log.idLog === exceptId || log.bangunan !== bangunan || log.kodeItem !== kodeItem) return;
    String(log.unitList || "").split(",").map(x => x.trim()).filter(Boolean).forEach(unit => { used[unit] = log.tagBundel; });
  });
  const conflicts = units.filter(unit => used[unit]);
  if (conflicts.length) throw new Error("Nomor unit sudah tercatat pada bundle lain: " + conflicts.join(", "));
}

function normalizeUnitList_(unitList, target) {
  const parts = String(unitList || "").split(/[;,]/).map(x => x.trim()).filter(Boolean);
  const seen = {};
  const units = [];
  parts.forEach(part => {
    if (!/^\d+$/.test(part)) throw new Error("Format nomor unit tidak valid: " + part);
    const n = parseInt(part, 10);
    if (n < 1 || n > target) throw new Error("Nomor unit di luar target BOQ: " + part);
    const normalized = String(n).padStart(3, "0");
    if (!seen[normalized]) {
      seen[normalized] = true;
      units.push(normalized);
    }
  });
  return units.sort((a, b) => Number(a) - Number(b));
}

// -----------------------------------------------------------------------------
// REWORK & APPROVAL
// -----------------------------------------------------------------------------
function resolveRework_(p) {
  const idLog = requiredText_(p.idLog, "ID log inspeksi");
  const logs = readRecords_("Inspection_Logs", "idLog");
  const index = logs.findIndex(x => x.idLog === idLog);
  if (index < 0) throw new Error("Log inspeksi tidak ditemukan: " + idLog);
  const photoUrl = p.fotoBase64 ? savePhoto_(p.fotoBase64, "AFTER_REPAIR_" + idLog) : "";
  if (p.fotoBase64 && !photoUrl) throw new Error("Foto after-repair gagal diunggah.");

  const log = Object.assign({}, logs[index], {
    statusQc: "OK",
    fotoQcOk: photoUrl || logs[index].fotoQcOk || "",
    fotoAfterRepair: photoUrl || logs[index].fotoAfterRepair || "",
    catatanRepair: String(p.catatanRepair || "") + " — oleh " + String(p.userName || "User") + " (" + formatNow_() + ")",
    statusApproval: "Menunggu Approval",
    approvedBy: "-",
    statusTracking: "Belum Siap"
  });
  logs[index] = log;
  rewriteRecords_("Inspection_Logs", logs, "idLog");
  return { status: "success", fotoAfterRepair: log.fotoAfterRepair, message: "Hasil rework berhasil disimpan.", recordId: idLog };
}

function approveLog_(p) {
  const idLog = requiredText_(p.idLog, "ID log inspeksi");
  const decision = p.statusApproval === "Rework" ? "Rework" : "Approved";
  const logs = readRecords_("Inspection_Logs", "idLog");
  const index = logs.findIndex(x => x.idLog === idLog);
  if (index < 0) throw new Error("Log inspeksi tidak ditemukan: " + idLog);

  const log = Object.assign({}, logs[index]);
  log.statusApproval = decision;
  log.approvedBy = String(p.approverName || "Approver") + " (" + formatNow_() + ")";
  if (decision === "Approved") {
    log.statusQc = "OK";
    if (!log.statusTracking || log.statusTracking === "Belum Siap") log.statusTracking = "Siap Kirim";
  } else {
    log.statusQc = "Rework";
    log.statusTracking = "Belum Siap";
  }
  logs[index] = log;
  rewriteRecords_("Inspection_Logs", logs, "idLog");
  return { status: "success", message: "Status approval berhasil diperbarui.", recordId: idLog };
}

// -----------------------------------------------------------------------------
// SHIPPING & QC INCOMING PAPUA
// -----------------------------------------------------------------------------
function submitShipping_(p) {
  const ids = Array.isArray(p.idLogs) ? p.idLogs.map(String) : [];
  if (!ids.length) throw new Error("Tidak ada bundle yang dipilih untuk pengiriman.");
  const photoUrl = p.fotoBase64 ? savePhoto_(p.fotoBase64, "SHIPPING_" + String(p.noKontainer || "KONTAINER")) : "";
  if (p.fotoBase64 && !photoUrl) throw new Error("Foto shipping gagal diunggah.");

  const logs = readRecords_("Inspection_Logs", "idLog");
  const idSet = {};
  ids.forEach(id => { idSet[id] = true; });
  let updatedCount = 0;
  logs.forEach(log => {
    if (!idSet[log.idLog]) return;
    if (log.statusTracking === "QC Incoming Papua") throw new Error("Bundle " + log.tagBundel + " sudah diterima di Papua dan tidak dapat dikirim ulang.");
    if (log.statusApproval !== "Approved") throw new Error("Bundle " + log.tagBundel + " belum berstatus Approved.");
    log.statusTracking = "Dalam Pengiriman";
    log.noKontainer = String(p.noKontainer || "");
    log.tglBerangkat = String(p.tglBerangkat || "");
    log.estimasiTiba = String(p.estimasiTiba || "");
    log.fotoShipping = photoUrl || log.fotoShipping || "";
    updatedCount++;
  });
  if (updatedCount !== ids.length) throw new Error("Satu atau lebih ID bundle tidak ditemukan. Tidak semua data pengiriman dapat diperbarui.");
  rewriteRecords_("Inspection_Logs", logs, "idLog");
  return { status: "success", fotoShipping: photoUrl, updatedCount: updatedCount, message: "Data pengiriman berhasil disimpan." };
}

function submitPapuaIncoming_(p) {
  const idLog = requiredText_(p.idLog, "ID log inspeksi");
  const logs = readRecords_("Inspection_Logs", "idLog");
  const index = logs.findIndex(x => x.idLog === idLog);
  if (index < 0) throw new Error("Log inspeksi tidak ditemukan: " + idLog);
  const photoUrl = p.fotoBase64 ? savePhoto_(p.fotoBase64, "QC_INCOMING_PAPUA_" + idLog) : "";
  if (p.fotoBase64 && !photoUrl) throw new Error("Foto QC Incoming Papua gagal diunggah.");

  const log = Object.assign({}, logs[index], {
    statusTracking: "QC Incoming Papua",
    tglTerimaPapua: String(p.tglTerimaPapua || ""),
    kondisiPapua: String(p.kondisiPapua || ""),
    catatanPapua: String(p.catatanPapua || ""),
    fotoIncomingPapua: photoUrl || logs[index].fotoIncomingPapua || "",
    papuaBy: String(p.userName || "User") + " (" + formatNow_() + ")"
  });
  logs[index] = log;
  rewriteRecords_("Inspection_Logs", logs, "idLog");
  return { status: "success", fotoIncomingPapua: log.fotoIncomingPapua, message: "QC Incoming Papua berhasil disimpan.", recordId: idLog };
}

// -----------------------------------------------------------------------------
// MASTER BOQ & DOCUMENT CONTROL
// -----------------------------------------------------------------------------
function upsertBoqDoc_(p) {
  const idItem = requiredText_(p.idItem, "ID item BOQ");
  const bangunan = requiredText_(p.bangunan, "Area bangunan");
  const kodeItem = requiredText_(p.kodeItem, "Kode item");
  const namaItem = requiredText_(p.namaItem, "Nama item");
  const current = readRecords_("BOQ_Items", "idItem");
  const existing = current.find(x => x.idItem === idItem) || {};

  let imageUrl = String(existing.gambarUrl || p.gambarUrl || "").trim();
  let imageFileId = String(existing.gambarFileId || p.gambarFileId || "").trim();
  let imageFullUrl = String(existing.gambarFullUrl || p.gambarFullUrl || "").trim();
  let newUploadedFileId = "";

  // Foto baru wajib benar-benar berhasil tersimpan di Drive sebelum record BOQ diperbarui.
  // Data URL lama yang mungkin tersimpan akibat versi HTML terdahulu juga dimigrasikan ke Drive.
  let imageDataToUpload = String(p.fotoBase64 || "").trim();
  if (!imageDataToUpload && /^data:image\//i.test(imageUrl)) imageDataToUpload = imageUrl;

  if (imageDataToUpload) {
    const storedUrl = savePhoto_(imageDataToUpload, "BOQ_" + kodeItem);
    imageFileId = getDriveFileId_(storedUrl);
    if (!imageFileId) throw new Error("Upload gambar selesai tetapi ID file Google Drive tidak dapat dibaca.");
    newUploadedFileId = imageFileId;
    imageUrl = driveImagePreviewUrl_(imageFileId);
    imageFullUrl = driveImageFullUrl_(imageFileId);
  } else {
    imageFileId = imageFileId || getDriveFileId_(imageUrl);
    if (imageFileId) {
      imageUrl = driveImagePreviewUrl_(imageFileId);
      imageFullUrl = driveImageFullUrl_(imageFileId);
    } else if (imageUrl && !imageFullUrl) {
      imageFullUrl = imageUrl;
    }
  }

  const item = Object.assign({}, existing, {
    idItem: idItem,
    bangunan: bangunan,
    kodeItem: kodeItem,
    namaItem: namaItem,
    dimensi: String(p.dimensi || existing.dimensi || "").trim(),
    prosesWelder: p.prosesWelder === true || String(p.prosesWelder || "").toLowerCase() === "true",
    section: String(p.section || existing.section || ""),
    warna: String(p.warna || p.kodeWarna || existing.warna || "Belum Ditentukan / Tanpa Warna"),
    satuan: String(p.satuan || "Unit"),
    target: Number(p.target) || 0,
    beratSatuan: Number(p.beratSatuan) || 0,
    plans: Array.isArray(p.plans) ? p.plans : (existing.plans || []),
    planW1: Number(p.planW1) || 0,
    planW2: Number(p.planW2) || 0,
    planW3: Number(p.planW3) || 0,
    planW4: Number(p.planW4) || 0,
    gambarUrl: imageUrl,
    gambarPreviewUrl: imageUrl,
    gambarFullUrl: imageFullUrl,
    gambarFileId: imageFileId,
    catatanStandar: String(p.catatanStandar || "")
  });

  try {
    upsertRecord_("BOQ_Items", item, "idItem");
  } catch (err) {
    // Jika file baru sudah terunggah tetapi record BOQ gagal ditulis, bersihkan file orphan.
    if (newUploadedFileId) {
      try { DriveApp.getFileById(newUploadedFileId).setTrashed(true); } catch (ignored) {}
    }
    throw err;
  }

  return {
    status: "success",
    idItem: idItem,
    gambarUrl: imageUrl,
    gambarPreviewUrl: imageUrl,
    gambarFullUrl: imageFullUrl,
    gambarFileId: imageFileId,
    message: "Item BOQ dan referensi gambar berhasil disimpan.",
    recordId: idItem
  };
}

function deleteBoqDoc_(p) {
  const idItem = requiredText_(p.idItem, "ID item BOQ");
  const boqItems = readRecords_("BOQ_Items", "idItem");
  const target = boqItems.find(item => String(item.idItem) === idItem);
  if (!target) throw new Error("Item BOQ tidak ditemukan: " + idItem);

  // Hapus seluruh transaksi operasional yang terkait dengan pasangan area + kode BOQ.
  // Log audit tidak dihapus agar tindakan penghapusan tetap dapat ditelusuri.
  const allLogs = readRecords_("Inspection_Logs", "idLog");
  const relatedLogs = allLogs.filter(log =>
    String(log.bangunan || "") === String(target.bangunan || "") &&
    String(log.kodeItem || "") === String(target.kodeItem || "")
  );
  const remainingLogs = allLogs.filter(log => !(
    String(log.bangunan || "") === String(target.bangunan || "") &&
    String(log.kodeItem || "") === String(target.kodeItem || "")
  ));

  // Kedua perubahan dikerjakan dalam request yang terkunci. Jika penghapusan master gagal,
  // kembalikan daftar log agar tidak terjadi penghapusan parsial.
  rewriteRecords_("Inspection_Logs", remainingLogs, "idLog");
  try {
    const deleted = deleteRecord_("BOQ_Items", idItem, "idItem");
    if (!deleted) throw new Error("Item BOQ gagal dihapus dari database.");
  } catch (err) {
    try { rewriteRecords_("Inspection_Logs", allLogs, "idLog"); } catch (rollbackErr) {
      throw new Error("Penghapusan BOQ gagal dan pemulihan log otomatis juga gagal. Segera periksa sheet Inspection_Logs. Detail: " + errorMessage_(rollbackErr));
    }
    throw err;
  }

  return {
    status: "success",
    message: "Item BOQ dan seluruh log terkait berhasil dihapus dari data operasional.",
    recordId: idItem,
    relatedLogsDeleted: relatedLogs.length
  };
}

// -----------------------------------------------------------------------------
// GOOGLE DRIVE PHOTO STORAGE
// -----------------------------------------------------------------------------
function getPhotoFolder_() {
  const props = PropertiesService.getScriptProperties();
  const configuredId = String(CONFIG.DRIVE_FOLDER_ID || "").trim();
  const savedId = props.getProperty("QAQC_DRIVE_FOLDER_ID");
  const folderId = configuredId || savedId;
  if (folderId) {
    const folder = DriveApp.getFolderById(folderId);
    props.setProperty("QAQC_DRIVE_FOLDER_ID", folder.getId());
    return folder;
  }
  const folder = DriveApp.createFolder(CONFIG.DRIVE_FOLDER_NAME);
  props.setProperty("QAQC_DRIVE_FOLDER_ID", folder.getId());
  return folder;
}

function getDriveFileId_(rawUrl) {
  const url = String(rawUrl || "").trim();
  if (!url) return "";
  const patterns = [
    /[?&]id=([a-zA-Z0-9_-]+)/,
    /\/file\/d\/([a-zA-Z0-9_-]+)/,
    /\/d\/([a-zA-Z0-9_-]+)/
  ];
  for (const pattern of patterns) {
    const match = url.match(pattern);
    if (match && match[1]) return match[1];
  }
  return "";
}

function driveImagePreviewUrl_(fileId) {
  return "https://drive.google.com/thumbnail?id=" + encodeURIComponent(String(fileId)) + "&sz=w2000";
}

function driveImageFullUrl_(fileId) {
  return "https://drive.google.com/file/d/" + encodeURIComponent(String(fileId)) + "/view";
}

function savePhoto_(dataUrl, prefix) {
  const value = String(dataUrl || "").trim();
  const match = value.match(/^data:(image\/(?:png|jpeg|jpg|webp));base64,([\s\S]+)$/i);
  if (!match) throw new Error("Format foto tidak valid. Gunakan file PNG, JPEG, JPG, atau WEBP.");
  const mimeType = match[1].toLowerCase() === "image/jpg" ? "image/jpeg" : match[1].toLowerCase();
  const extension = mimeType === "image/png" ? "png" : (mimeType === "image/webp" ? "webp" : "jpg");
  const bytes = Utilities.base64Decode(match[2]);
  if (!bytes || !bytes.length) throw new Error("File gambar kosong atau gagal dibaca.");
  if (bytes.length > 15 * 1024 * 1024) throw new Error("Gambar terlalu besar untuk diunggah (maksimal 15 MB setelah kompresi).");

  const safePrefix = String(prefix || "FOTO").replace(/[^a-zA-Z0-9_-]/g, "_").substring(0, 70);
  const fileName = safePrefix + "_" + Utilities.formatDate(new Date(), CONFIG.TIME_ZONE, "yyyyMMdd_HHmmss") + "_" + Utilities.getUuid().slice(0, 8) + "." + extension;
  const blob = Utilities.newBlob(bytes, mimeType, fileName);
  const file = getPhotoFolder_().createFile(blob);

  try {
    if (file.getSize() <= 0 || !/^image\//i.test(file.getMimeType())) {
      throw new Error("File berhasil dibuat tetapi validasi tipe/ukuran gambar di Google Drive gagal.");
    }
    if (CONFIG.SHARE_PHOTOS_WITH_LINK) {
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      const sharingAccess = file.getSharingAccess();
      if (sharingAccess !== DriveApp.Access.ANYONE_WITH_LINK) {
        throw new Error("Izin akses gambar belum menjadi Anyone with the link.");
      }
    }
  } catch (err) {
    try { file.setTrashed(true); } catch (ignored) {}
    throw new Error("Gambar belum dapat dipublikasikan untuk ditampilkan oleh aplikasi. Periksa izin berbagi Google Drive atau kebijakan Google Workspace. Detail: " + errorMessage_(err));
  }

  return "https://drive.google.com/uc?export=view&id=" + file.getId();
}

// -----------------------------------------------------------------------------
// DATABASE HELPERS
// -----------------------------------------------------------------------------
function getSpreadsheet_() {
  if (REQUEST_SPREADSHEET_CACHE_) return REQUEST_SPREADSHEET_CACHE_;
  const id = String(CONFIG.SPREADSHEET_ID || PropertiesService.getScriptProperties().getProperty("QAQC_SPREADSHEET_ID") || "").trim();
  if (id) { REQUEST_SPREADSHEET_CACHE_ = SpreadsheetApp.openById(id); return REQUEST_SPREADSHEET_CACHE_; }
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) { REQUEST_SPREADSHEET_CACHE_ = active; return REQUEST_SPREADSHEET_CACHE_; }
  throw new Error("Spreadsheet belum ditentukan. Isi CONFIG.SPREADSHEET_ID atau buat Apps Script dari Extensions > Apps Script pada Google Sheet.");
}

function ensureSheets_(ss) {
  Object.keys(SHEET_HEADERS).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    const headers = SHEET_HEADERS[name];
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, headers.length).setValues([headers]);
      sh.setFrozenRows(1);
    } else {
      const current = sh.getRange(1, 1, 1, headers.length).getValues()[0];
      const mismatch = headers.some((h, i) => String(current[i] || "") !== h);
      if (mismatch) throw new Error("Header sheet " + name + " tidak sesuai. Gunakan spreadsheet baru atau pulihkan header: " + headers.join(", "));
      sh.setFrozenRows(1);
    }
  });
}

function getSheet_(name) {
  const sh = getSpreadsheet_().getSheetByName(name);
  if (!sh) throw new Error("Sheet tidak ditemukan: " + name + ". Jalankan setupQaQcDatabase() terlebih dahulu.");
  return sh;
}

function readRecords_(sheetName, keyName) {
  const sh = getSheet_(sheetName);
  const lastRow = sh.getLastRow();
  if (lastRow <= 1) return [];
  const rows = sh.getRange(2, 1, lastRow - 1, sh.getLastColumn()).getValues();
  const jsonIndex = sheetName === "BOQ_Items" ? 4 : 10;
  return rows.filter(row => row[0]).map(row => {
    try { return JSON.parse(String(row[jsonIndex] || "{}")); }
    catch (err) { throw new Error("JSON data rusak pada sheet " + sheetName + ", key " + row[0]); }
  }).filter(record => record && record[keyName]);
}

function appendRecord_(sheetName, record, keyName) {
  const sh = getSheet_(sheetName);
  if (readRecords_(sheetName, keyName).some(x => String(x[keyName]) === String(record[keyName]))) {
    throw new Error("Data sudah ada: " + record[keyName]);
  }
  sh.appendRow(recordToRow_(sheetName, record));
}

function upsertRecord_(sheetName, record, keyName) {
  const sh = getSheet_(sheetName);
  const records = readRecords_(sheetName, keyName);
  const index = records.findIndex(x => String(x[keyName]) === String(record[keyName]));
  if (index < 0) {
    sh.appendRow(recordToRow_(sheetName, record));
  } else {
    const rowNumber = index + 2;
    sh.getRange(rowNumber, 1, 1, sh.getLastColumn()).setValues([recordToRow_(sheetName, record)]);
  }
}

function deleteRecord_(sheetName, key, keyName) {
  const sh = getSheet_(sheetName);
  const records = readRecords_(sheetName, keyName);
  const index = records.findIndex(x => String(x[keyName]) === String(key));
  if (index < 0) return false;
  sh.deleteRow(index + 2);
  return true;
}

function rewriteRecords_(sheetName, records, keyName) {
  const sh = getSheet_(sheetName);
  const lastRow = sh.getLastRow();
  if (lastRow > 1) sh.getRange(2, 1, lastRow - 1, sh.getLastColumn()).clearContent();
  if (!records.length) return;
  const rows = records.map(record => recordToRow_(sheetName, record));
  sh.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
}

function recordToRow_(sheetName, record) {
  const now = new Date();
  if (sheetName === "BOQ_Items") {
    return [record.idItem || "", record.bangunan || "", record.kodeItem || "", record.namaItem || "", JSON.stringify(record), now];
  }
  if (sheetName === "Inspection_Logs") {
    return [
      record.idLog || "", record.tagBundel || "", record.bangunan || "", record.kodeItem || "",
      record.unitList || "", Number(record.qty) || 0, record.statusQc || "", record.statusApproval || "",
      record.statusTracking || "", record.welder || "", JSON.stringify(record), now
    ];
  }
  throw new Error("recordToRow_ tidak mendukung sheet: " + sheetName);
}

function getSetting_(key) {
  const sh = getSheet_("Settings");
  if (sh.getLastRow() <= 1) return null;
  const values = sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues();
  const row = values.find(r => String(r[0]) === String(key));
  if (!row) return null;
  try { return JSON.parse(String(row[1] || "null")); }
  catch (err) { return null; }
}

function setSetting_(key, value) {
  const sh = getSheet_("Settings");
  const lastRow = sh.getLastRow();
  if (lastRow > 1) {
    const keys = sh.getRange(2, 1, lastRow - 1, 1).getValues().map(r => String(r[0]));
    const index = keys.indexOf(String(key));
    if (index >= 0) {
      sh.getRange(index + 2, 1, 1, 3).setValues([[key, JSON.stringify(value), new Date()]]);
      return;
    }
  }
  sh.appendRow([key, JSON.stringify(value), new Date()]);
}

function writeAudit_(action, recordId, userName, details) {
  getSheet_("Audit_Log").appendRow([new Date(), action, String(recordId || ""), String(userName || ""), JSON.stringify(details || {})]);
}

function requiredText_(value, label) {
  const text = String(value == null ? "" : value).trim();
  if (!text) throw new Error(label + " wajib diisi.");
  return text;
}

function formatNow_() {
  return Utilities.formatDate(new Date(), CONFIG.TIME_ZONE, "yyyy-MM-dd HH:mm");
}

function errorMessage_(err) {
  return err && err.message ? err.message : String(err);
}

function jsonOutput_(object) {
  return ContentService.createTextOutput(JSON.stringify(object)).setMimeType(ContentService.MimeType.JSON);
}
