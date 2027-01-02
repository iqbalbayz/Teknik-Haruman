const SHEET_USERS = 'Users';
const SHEET_ITEMS = 'Master_Kode_Barang';
const SHEET_LOCATIONS = 'Lokasi_Pengiriman';
const SHEET_REQUESTS = 'Riwayat_Pengajuan';
const SHEET_BUDGETS = 'Kartu_Anggaran';
const LOC_ASSIGN_HEADER = 'Logistik_Ditugaskan'; // kolom H sheet Lokasi_Pengiriman: username logistik, dipisah koma

// Data default (dipakai saat inisialisasi awal dan saat reset data)
const DEFAULT_USERS = [
  ['superadmin', 'admin123', 'Super Admin', 'super_admin', 'Aktif', '2026-12-01'],
  ['manager', 'mgr123', 'Manager Proyek', 'manager', 'Aktif', '2026-12-01'],
  ['staff', 'staff123', 'Staff Lapangan', 'staff', 'Aktif', '2026-12-01'],
  ['logistik', 'log123', 'Logistik Gudang', 'logistik', 'Aktif', '2026-12-01']
];
const DEFAULT_LOCATIONS = [
  ['LOK-01', 'Gudang Utama Ardenia Nirwana Asri', 'Jl. Sukawening, Sumelap, Tamansari, Kota Tasikmalaya', 'Logistik Gudang', '081324919436', 'Aktif', 'Ardenia Nirwana Asri', 'logistik']
];

// Daftar fungsi yang boleh dipanggil dari website GitHub Pages.
const API_FUNCTIONS = {
  loginUser: loginUser, getUsersList: getUsersList, saveUser: saveUser, deleteUser: deleteUser,
  getMasterItems: getMasterItems, saveMasterItem: saveMasterItem, deleteMasterItem: deleteMasterItem,
  getLocations: getLocations, saveLocation: saveLocation, deleteLocation: deleteLocation,
  getManagers: getManagers, getNextOrderNo: getNextOrderNo, submitMaterialRequest: submitMaterialRequest,
  getRequestHistory: getRequestHistory, getMyRequests: getMyRequests, decideRequest: decideRequest,
  getLogisticsRequests: getLogisticsRequests, confirmArrival: confirmArrival,
  resetData: resetData, saveRequestPrices: saveRequestPrices,
  getLogisticsUsers: getLogisticsUsers, getMyWarehouses: getMyWarehouses,
  getBudgetCards: getBudgetCards, saveBudgetCard: saveBudgetCard, deleteBudgetCard: deleteBudgetCard
};

function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// Cek cepat: buka URL /exec di browser, harus muncul {"ok":true,...}
function doGet() {
  ensureSheetsInitialized();
  return jsonOut_({ ok: true, message: 'API Pengajuan Material Haruman Property aktif.' });
}

// Body: {"fn":"namaFungsi","args":[...],"token":"..."}. Identitas pengguna diambil dari sesi, bukan dari kiriman browser.
function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents);
    const name = String(req.fn || '');
    const args = Array.isArray(req.args) ? req.args : [];
    susunJikaPerlu_();
    ensureSheetsInitialized();
    ensureGudang_();
    if (name === 'loginUser') return jsonOut_({ ok: true, result: loginSesi_(args[0], args[1]) });
    const user = sessionUser_(req.token);
    if (!user) return jsonOut_({ ok: false, code: 'SESSION', error: 'Sesi berakhir. Silakan masuk kembali.' });
    if (name === 'me') return jsonOut_({ ok: true, result: user.asli });
    if (name === 'logout') { CacheService.getScriptCache().remove('sess_' + req.token); return jsonOut_({ ok: true }); }
    if (name === 'changePassword') { gantiPassword_(user.Username, args[0], args[1]); return jsonOut_({ ok: true }); }
    if (GUDANG_API.hasOwnProperty(name)) {
      if (name === 'apiListGudang' || name === 'apiListBarang' || name === 'apiStok') withLock_(syncMaster_);
      args[0] = req.token;
      return jsonOut_(GUDANG_API[name].apply(null, args));
    }
    if (!API_FUNCTIONS.hasOwnProperty(name)) throw new Error('Fungsi tidak dikenal.');
    args[0] = user.Username;
    return jsonOut_({ ok: true, result: API_FUNCTIONS[name].apply(null, args) });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err && err.message || err) });
  }
}

function getSpreadsheet() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

function ensureSheetsInitialized() {
  const ss = getSpreadsheet();

  let usersSheet = ss.getSheetByName(SHEET_USERS);
  if (!usersSheet) {
    usersSheet = ss.insertSheet(SHEET_USERS);
    usersSheet.appendRow(['Username', 'Password', 'Nama', 'Role', 'Status_Aktif', 'Dibuat_Pada', 'No_Telepon']);
    DEFAULT_USERS.forEach(r => usersSheet.appendRow(r));
  }

  let itemsSheet = ss.getSheetByName(SHEET_ITEMS);
  if (!itemsSheet) {
    itemsSheet = ss.insertSheet(SHEET_ITEMS);
    itemsSheet.appendRow(['Kode_Barang', 'Nama_Barang', 'Kategori', 'Satuan', 'Status_Aktif']);
  }

  let locSheet = ss.getSheetByName(SHEET_LOCATIONS);
  if (!locSheet) {
    locSheet = ss.insertSheet(SHEET_LOCATIONS);
    locSheet.appendRow(['ID_Lokasi', 'Nama_Lokasi', 'Alamat', 'PIC', 'No_Telepon', 'Status_Aktif', 'Nama_Proyek', LOC_ASSIGN_HEADER]);
    DEFAULT_LOCATIONS.forEach(r => locSheet.appendRow(r));
  }

  let reqSheet = ss.getSheetByName(SHEET_REQUESTS);
  if (!reqSheet) {
    reqSheet = ss.insertSheet(SHEET_REQUESTS);
    reqSheet.appendRow([
      'ID_Pengajuan', 'No_Order', 'Tanggal_Pengajuan', 'Proyek', 'Supplier',
      'Bill_To', 'TOP', 'No_Telepon', 'Lokasi_Pengiriman', 'Status_Pengajuan',
      'Diajukan_Oleh', 'Diperiksa_Oleh', 'Disetujui_Oleh',
      'Role_Pengaju', 'Total_Item', 'Rincian_JSON', 'Catatan', 'Waktu_Simpan'
    ]);
  }
  let budSheet = ss.getSheetByName(SHEET_BUDGETS);
  if (!budSheet) {
    budSheet = ss.insertSheet(SHEET_BUDGETS);
    budSheet.appendRow(['Nama_Proyek', 'Tipe_Rumah', 'Kode_Barang', 'Kuantitas_Per_Rumah', 'Diperbarui_Oleh', 'Diperbarui_Pada']);
  }
  migrateBudgetSheet_(budSheet, locSheet);
  ensureColumns(usersSheet, ['No_Telepon']);
  ensureColumns(locSheet, ['Nama_Proyek']);
  ensureLocationAssignments_(locSheet, usersSheet);
  upgradeRequestSheet(reqSheet);
  if (hasPlainPassword_(ss)) withLock_(function () { hashPlainPasswords_(ss); });
}

/* ================= PASSWORD: SALT + HASH =================
 * Kolom Password berisi "v1$salt$hash" (HMAC-SHA256 berulang). Password asli tidak disimpan.
 */
const HASH_ROUNDS = 1000;

function hashPassword_(password, salt) {
  salt = salt || Utilities.getUuid().replace(/-/g, '');
  const key = Utilities.newBlob(String(password)).getBytes();
  let out = Utilities.computeHmacSha256Signature(Utilities.newBlob(salt).getBytes(), key);
  for (let i = 1; i < HASH_ROUNDS; i++) out = Utilities.computeHmacSha256Signature(out, key);
  return 'v1$' + salt + '$' + Utilities.base64Encode(out);
}

function isHashed_(v) {
  return /^v1\$[0-9a-f]{32}\$[A-Za-z0-9+\/]{43}=$/.test(String(v));
}

function checkPassword_(password, stored) {
  return isHashed_(stored) && hashPassword_(password, String(stored).split('$')[1]) === String(stored);
}

// Sheet Users beserta cadangannya.
function userSheets_(ss) {
  return ss.getSheets().filter(function (s) {
    return s.getName() === SHEET_USERS || s.getName().indexOf('Backup_' + SHEET_USERS + '_') === 0;
  });
}

function plainRows_(sheet) {
  return sheet.getDataRange().getValues()
    .map(function (r, i) { return { row: i + 1, pw: String(r[1]) }; })
    .filter(function (x) { return x.row > 1 && x.pw !== '' && !isHashed_(x.pw); });
}

function hasPlainPassword_(ss) {
  return userSheets_(ss).some(function (s) { return plainRows_(s).length > 0; });
}

function hashPlainPasswords_(ss) {
  userSheets_(ss).forEach(function (s) {
    plainRows_(s).forEach(function (x) { s.getRange(x.row, 2).setValue(hashPassword_(x.pw)); });
  });
}

function normalizeRole(role) {
  const r = String(role || '').trim().toLowerCase();
  if (r === 'super_admin' || r === 'superadmin') return 'super_admin';
  if (r === 'manager') return 'manager';
  if (r === 'staff') return 'staff';
  if (r === 'logistik') return 'logistik';
  return '';
}

function loginUser(username, password) {
  ensureSheetsInitialized();
  const sheet = getSpreadsheet().getSheetByName(SHEET_USERS);
  const data = sheet.getDataRange().getValues();
  const uname = String(username || '').trim();
  const pwd = String(password || '');

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (String(row[0]).trim().toLowerCase() === uname.toLowerCase()) {
      const status = String(row[4] || 'Aktif').trim();
      if (status.toLowerCase() !== 'aktif') {
        return { ok: false, message: 'Akun sedang nonaktif. Hubungi Super Admin.' };
      }
      if (checkPassword_(pwd, row[1])) {
        return {
          ok: true,
          user: {
            username: String(row[0]).trim(),
            nama: String(row[2]).trim(),
            role: normalizeRole(row[3]),
            statusAktif: status
          }
        };
      }
      return { ok: false, message: 'Password tidak sesuai.' };
    }
  }
  return { ok: false, message: 'Username tidak terdaftar.' };
}

function verifyActor(actorUsername, requiredRole) {
  const sheet = getSpreadsheet().getSheetByName(SHEET_USERS);
  const data = sheet.getDataRange().getValues();
  const uname = String(actorUsername || '').trim().toLowerCase();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === uname) {
      const status = String(data[i][4] || 'Aktif').trim().toLowerCase();
      const role = normalizeRole(data[i][3]);
      if (status !== 'aktif') throw new Error('Akun pengguna tidak aktif.');
      if (requiredRole && role !== requiredRole) {
        throw new Error('Akses ditolak untuk role: ' + role);
      }
      return { username: String(data[i][0]).trim(), nama: String(data[i][2]).trim(), role };
    }
  }
  throw new Error('Sesi pengguna tidak valid.');
}

/* ================= SUPER ADMIN: MANAJEMEN USER ================= */
function getUsersList(actorUsername) {
  verifyActor(actorUsername, 'super_admin');
  const sheet = getSpreadsheet().getSheetByName(SHEET_USERS);
  const data = sheet.getDataRange().getValues();
  const users = [];
  for (let i = 1; i < data.length; i++) {
    if (!data[i][0]) continue;
    users.push({
      rowIndex: i + 1,
      username: String(data[i][0]).trim(),
      nama: String(data[i][2]).trim(),
      role: normalizeRole(data[i][3]),
      statusAktif: String(data[i][4] || 'Aktif').trim(),
      noTelepon: cellText(data[i][6]),
      dibuatPada: data[i][5] ? Utilities.formatDate(new Date(data[i][5]), Session.getScriptTimeZone(), 'yyyy-MM-dd') : ''
    });
  }
  return users;
}

function saveUser(actorUsername, payload) {
  verifyActor(actorUsername, 'super_admin');
  const sheet = getSpreadsheet().getSheetByName(SHEET_USERS);
  const data = sheet.getDataRange().getValues();

  const username = String(payload.username || '').trim();
  const password = String(payload.password || '');
  const nama = String(payload.nama || '').trim();
  const role = normalizeRole(payload.role);
  const statusAktif = String(payload.statusAktif || 'Aktif').trim();
  const originalUsername = String(payload.originalUsername || '').trim();
  const noTelepon = String(payload.noTelepon || '').trim();

  if (!username || (!originalUsername && !password) || !nama || !role) {
    throw new Error('Username, Password, Nama, dan Role wajib diisi.');
  }
  if (role === 'manager' && !noTelepon) {
    throw new Error('No. Telepon wajib diisi untuk role manager.');
  }

  let targetRow = -1;
  for (let i = 1; i < data.length; i++) {
    const existingUname = String(data[i][0] || '').trim();
    if (originalUsername && existingUname.toLowerCase() === originalUsername.toLowerCase()) {
      targetRow = i + 1;
    } else if (existingUname.toLowerCase() === username.toLowerCase()) {
      throw new Error('Username "' + username + '" sudah terdaftar.');
    }
  }

  if (originalUsername && targetRow < 0) throw new Error('User tidak ditemukan.');
  // Password kosong saat edit berarti password lama dipertahankan.
  const stored = password ? hashPassword_(password) : data[targetRow - 1][1];

  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  if (targetRow > 0) {
    const dibuatPada = data[targetRow - 1][5] || today;
    sheet.getRange(targetRow, 1, 1, 7).setValues([[username, stored, nama, role, statusAktif, dibuatPada, noTelepon ? "'" + noTelepon : '']]);
    return { message: 'Data user "' + username + '" berhasil diperbarui.' };
  } else {
    sheet.appendRow([username, stored, nama, role, statusAktif, today, noTelepon ? "'" + noTelepon : '']);
    return { message: 'User baru "' + username + '" berhasil didaftarkan.' };
  }
}

function deleteUser(actorUsername, targetUsername) {
  const actor = verifyActor(actorUsername, 'super_admin');
  const uname = String(targetUsername || '').trim();
  if (actor.username.toLowerCase() === uname.toLowerCase()) {
    throw new Error('Tidak dapat menghapus akun yang sedang digunakan.');
  }
  const sheet = getSpreadsheet().getSheetByName(SHEET_USERS);
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0] || '').trim().toLowerCase() === uname.toLowerCase()) {
      sheet.deleteRow(i + 1);
      return { message: 'User "' + uname + '" berhasil dihapus.' };
    }
  }
  throw new Error('User tidak ditemukan.');
}

/* ================= RESET DATA KE DEFAULT (SUPER ADMIN) ================= */
const RESET_TARGETS = {
  gudang: { sheet: 'Transaksi', seed: [], label: 'Stok dan riwayat gudang' },
  progres: { sheet: 'Progres_Unit', seed: [], label: 'Progres bangunan' },
  requests:  { sheet: SHEET_REQUESTS,  label: 'Riwayat pengajuan', seed: [] },
  budgets:   { sheet: SHEET_BUDGETS,   label: 'Kartu anggaran', seed: [] },
  items:     { sheet: SHEET_ITEMS,     label: 'Master kode barang', seed: [] },
  locations: { sheet: SHEET_LOCATIONS, label: 'Lokasi pengiriman', seed: DEFAULT_LOCATIONS },
  users:     { sheet: SHEET_USERS,     label: 'User', seed: DEFAULT_USERS }
};

// payload: { targets: ['requests','items','locations','users'], password, konfirmasi: 'RESET', backup: true }
function resetData(actorUsername, payload) {
  const actor = verifyActor(actorUsername, 'super_admin');
  payload = payload || {};

  // Verifikasi ulang password super admin
  const users = getSpreadsheet().getSheetByName(SHEET_USERS).getDataRange().getValues();
  const me = users.filter((r, i) => i > 0 && String(r[0]).trim().toLowerCase() === actor.username.toLowerCase())[0];
  if (!me || !checkPassword_(String(payload.password || ''), me[1])) throw new Error('Password Super Admin tidak sesuai.');
  if (String(payload.konfirmasi || '').trim() !== 'RESET') throw new Error('Ketik RESET (huruf besar) untuk konfirmasi.');

  const targets = (Array.isArray(payload.targets) ? payload.targets : [])
    .filter((t, i, a) => RESET_TARGETS[t] && a.indexOf(t) === i);
  if (!targets.length) throw new Error('Pilih minimal satu data yang akan direset.');

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = getSpreadsheet();
    const tz = Session.getScriptTimeZone();
    const stamp = Utilities.formatDate(new Date(), tz, 'yyMMdd-HHmmss');
    const done = [];

    targets.forEach(key => {
      const t = RESET_TARGETS[key];
      const sheet = ss.getSheetByName(t.sheet);
      if (!sheet) return;

      if (payload.backup !== false && sheet.getLastRow() > 1) {
        sheet.copyTo(ss).setName(('Backup_' + t.sheet).substring(0, 80) + '_' + stamp);
      }

      const lastRow = sheet.getLastRow();
      // Sheets menolak penghapusan semua baris di bawah header, jadi sisakan satu baris kosong.
      if (lastRow === sheet.getMaxRows()) sheet.insertRowAfter(lastRow);
      if (lastRow > 1) sheet.deleteRows(2, lastRow - 1);
      t.seed.forEach(r => sheet.appendRow(r));
      done.push(t.label);
    });

    hashPlainPasswords_(ss);

    return {
      message: 'Reset selesai: ' + done.join(', ') + '.' + (payload.backup !== false ? ' Cadangan disimpan sebagai sheet "Backup_...".' : ''),
      targets: targets
    };
  } finally {
    lock.releaseLock();
  }
}

/* ================= MASTER KODE BARANG ================= */
function getMasterItems() {
  ensureSheetsInitialized();
  const sheet = getSpreadsheet().getSheetByName(SHEET_ITEMS);
  const data = sheet.getDataRange().getValues();
  const items = [];
  for (let i = 1; i < data.length; i++) {
    const kode = String(data[i][0] || '').trim();
    const nama = String(data[i][1] || '').trim();
    if (!kode || !nama) continue;
    items.push({
      kodeBarang: kode,
      namaBarang: nama,
      kategori: String(data[i][2] || '').trim(),
      satuan: String(data[i][3] || '').trim(),
      statusAktif: String(data[i][4] || 'Aktif').trim()
    });
  }
  return items;
}

function saveMasterItem(actorUsername, payload) {
  verifyActor(actorUsername, 'manager');
  const sheet = getSpreadsheet().getSheetByName(SHEET_ITEMS);
  const data = sheet.getDataRange().getValues();

  const kodeBarang = String(payload.kodeBarang || '').trim();
  const namaBarang = String(payload.namaBarang || '').trim();
  const kategori = String(payload.kategori || '').trim();
  const satuan = String(payload.satuan || '').trim();
  const statusAktif = String(payload.statusAktif || 'Aktif').trim();
  const originalKode = String(payload.originalKode || '').trim();

  if (!kodeBarang || !namaBarang || !kategori || !satuan) {
    throw new Error('Kode Barang, Nama Barang, Kategori, dan Satuan wajib diisi.');
  }

  let targetRow = -1;
  for (let i = 1; i < data.length; i++) {
    const existingKode = String(data[i][0] || '').trim();
    if (originalKode && existingKode.toLowerCase() === originalKode.toLowerCase()) {
      targetRow = i + 1;
    } else if (existingKode.toLowerCase() === kodeBarang.toLowerCase()) {
      throw new Error('Kode Barang "' + kodeBarang + '" sudah ada.');
    }
  }

  if (targetRow > 0) {
    sheet.getRange(targetRow, 1, 1, 5).setValues([[kodeBarang, namaBarang, kategori, satuan, statusAktif]]);
    return { message: 'Kode barang "' + kodeBarang + '" berhasil diperbarui.' };
  } else {
    sheet.appendRow([kodeBarang, namaBarang, kategori, satuan, statusAktif]);
    return { message: 'Kode barang "' + kodeBarang + '" berhasil ditambahkan.' };
  }
}

function deleteMasterItem(actorUsername, kodeBarang) {
  verifyActor(actorUsername, 'manager');
  const sheet = getSpreadsheet().getSheetByName(SHEET_ITEMS);
  const data = sheet.getDataRange().getValues();
  const target = String(kodeBarang || '').trim().toLowerCase();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0] || '').trim().toLowerCase() === target) {
      sheet.deleteRow(i + 1);
      return { message: 'Kode barang "' + kodeBarang + '" berhasil dihapus.' };
    }
  }
  throw new Error('Kode barang tidak ditemukan.');
}

/* ================= KARTU ANGGARAN (per proyek + tipe rumah) ================= */
// Satu kartu = kombinasi Nama_Proyek + Tipe_Rumah. Setiap baris sheet = satu kode barang beserta kuantitas per rumah.
// Nama proyek berasal dari "Nama Proyek" pada Lokasi Pengiriman (cadangan: nama lokasi).
// Manager: buat / perbarui / hapus. Staff & manager: lihat.
function budgetKey_(proyek, tipe) {
  return String(proyek || '').trim().replace(/\s+/g, ' ').toLowerCase() + '|' + String(tipe || '').trim().replace(/\s+/g, ' ').toLowerCase();
}

function projectOfLocation_(loc) {
  return (String(loc.namaProyek || '').trim() || String(loc.namaLokasi || '').trim()).replace(/\s+/g, ' ');
}

function getBudgetCards(actorUsername) {
  ensureSheetsInitialized();
  const actor = verifyActor(actorUsername);
  if (actor.role !== 'manager' && actor.role !== 'staff') throw new Error('Akses ditolak untuk role: ' + actor.role);

  const masters = {};
  getMasterItems().forEach(it => { masters[it.kodeBarang.toLowerCase()] = it; });

  const data = getSpreadsheet().getSheetByName(SHEET_BUDGETS).getDataRange().getValues();
  const cards = {};
  for (let i = 1; i < data.length; i++) {
    const proyek = String(data[i][0] || '').trim();
    const tipe = String(data[i][1] || '').trim();
    const kode = String(data[i][2] || '').trim();
    if (!proyek || !tipe || !kode) continue;
    const key = budgetKey_(proyek, tipe);
    if (!cards[key]) {
      cards[key] = { namaProyek: proyek, tipeRumah: tipe, items: [], diperbaruiOleh: '', diperbaruiPada: '' };
    }
    const m = masters[kode.toLowerCase()];
    cards[key].items.push({
      kodeBarang: m ? m.kodeBarang : kode,
      namaBarang: m ? m.namaBarang : '(tidak ada di Master Kode Barang)',
      kategori: m ? m.kategori : '',
      satuan: m ? m.satuan : '',
      kuantitas: Number(data[i][3]) || 0
    });
    const oleh = String(data[i][4] || '').trim();
    const pada = String(data[i][5] || '').trim();
    if (pada >= cards[key].diperbaruiPada) { cards[key].diperbaruiPada = pada; cards[key].diperbaruiOleh = oleh; }
  }

  return Object.keys(cards).map(k => cards[k]).sort((a, b) =>
    a.namaProyek.localeCompare(b.namaProyek, 'id', { numeric: true }) ||
    a.tipeRumah.localeCompare(b.tipeRumah, 'id', { numeric: true })
  );
}

// payload: { originalNamaProyek, originalTipe (hanya saat edit), namaProyek, tipeRumah, items: [{kodeBarang, kuantitas}] }
function saveBudgetCard(actorUsername, payload) {
  ensureSheetsInitialized();
  const actor = verifyActor(actorUsername, 'manager');
  payload = payload || {};

  const proyekIn = String(payload.namaProyek || '').trim();
  const tipe = String(payload.tipeRumah || '').trim().replace(/\s+/g, ' ');
  const origProyek = String(payload.originalNamaProyek || '').trim();
  const origTipe = String(payload.originalTipe || '').trim();
  if (!proyekIn) throw new Error('Pilih lokasi proyek.');
  if (!tipe) throw new Error('Tipe rumah wajib diisi.');
  if (tipe.length > 60) throw new Error('Tipe rumah maksimal 60 karakter.');

  // proyek harus ada pada Lokasi Pengiriman; pakai penulisan resmi dari sana
  const projects = {};
  getLocations().forEach(l => { const p = projectOfLocation_(l); if (p && !projects[budgetKey_(p, 'x')]) projects[budgetKey_(p, 'x')] = p; });
  const proyek = projects[budgetKey_(proyekIn, 'x')] || (origProyek && budgetKey_(origProyek, 'x') === budgetKey_(proyekIn, 'x') ? origProyek : '');
  if (!proyek) throw new Error('Lokasi proyek "' + proyekIn + '" tidak ditemukan di Lokasi Pengiriman.');

  const masters = {};
  getMasterItems().forEach(it => { masters[it.kodeBarang.toLowerCase()] = it; });

  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
  const seen = {};
  const lines = [];
  (Array.isArray(payload.items) ? payload.items : []).forEach(it => {
    const kode = String(it && it.kodeBarang || '').trim();
    const m = masters[kode.toLowerCase()];
    if (!m) throw new Error('Kode barang "' + kode + '" tidak ada di Master Kode Barang.');
    if (seen[m.kodeBarang.toLowerCase()]) throw new Error('Kode barang "' + m.kodeBarang + '" terdaftar lebih dari satu kali.');
    const qty = Math.round(Number(it.kuantitas) * 10000) / 10000;
    if (!isFinite(qty) || qty <= 0) throw new Error('Kuantitas untuk "' + m.kodeBarang + '" harus lebih dari 0.');
    seen[m.kodeBarang.toLowerCase()] = true;
    lines.push([proyek, tipe, m.kodeBarang, qty, actor.nama || actor.username, stamp]);
  });
  if (!lines.length) throw new Error('Tambahkan minimal satu kode barang.');

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getSpreadsheet().getSheetByName(SHEET_BUDGETS);
    const newKey = budgetKey_(proyek, tipe);
    const isEdit = !!(origProyek && origTipe);
    const origKey = isEdit ? budgetKey_(origProyek, origTipe) : newKey;

    const data = sheet.getDataRange().getValues();
    const rowsNew = [];
    const rowsOld = [];
    for (let i = 1; i < data.length; i++) {
      const k = budgetKey_(data[i][0], data[i][1]);
      if (k === newKey) rowsNew.push(i + 1);
      if (k === origKey) rowsOld.push(i + 1);
    }
    if (newKey !== origKey || !isEdit) {
      if (rowsNew.length) throw new Error('Kartu anggaran untuk proyek dan tipe rumah tersebut sudah ada. Gunakan Edit pada kartu yang ada.');
    }

    // hapus baris lama (dari bawah agar nomor baris tidak bergeser), lalu tulis ulang
    const toDelete = rowsOld.concat(rowsNew.filter(r => rowsOld.indexOf(r) === -1)).sort((a, b) => b - a);
    toDelete.forEach(r => sheet.deleteRow(r));

    const start = sheet.getLastRow() + 1;
    sheet.getRange(start, 1, lines.length, 3).setNumberFormat('@');   // cegah "36/72" atau "1.10" berubah jadi tanggal/angka
    sheet.getRange(start, 5, lines.length, 2).setNumberFormat('@');
    sheet.getRange(start, 1, lines.length, 6).setValues(lines);

    return {
      message: 'Kartu anggaran "' + tipe + '" di proyek ' + proyek + ' berhasil ' + (isEdit ? 'diperbarui' : 'dibuat') + ' (' + lines.length + ' item).'
    };
  } finally {
    lock.releaseLock();
  }
}

function deleteBudgetCard(actorUsername, namaProyek, tipeRumah) {
  ensureSheetsInitialized();
  verifyActor(actorUsername, 'manager');
  const key = budgetKey_(namaProyek, tipeRumah);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getSpreadsheet().getSheetByName(SHEET_BUDGETS);
    const data = sheet.getDataRange().getValues();
    const rows = [];
    for (let i = 1; i < data.length; i++) {
      if (budgetKey_(data[i][0], data[i][1]) === key) rows.push(i + 1);
    }
    if (!rows.length) throw new Error('Kartu anggaran tidak ditemukan.');
    rows.sort((a, b) => b - a).forEach(r => sheet.deleteRow(r));
    return { message: 'Kartu anggaran "' + String(tipeRumah).trim() + '" berhasil dihapus.' };
  } finally {
    lock.releaseLock();
  }
}

/* ================= LOKASI PENGIRIMAN ================= */
// Penugasan logistik per gudang (kolom H). Saat kolom pertama kali dibuat, penugasan awal diisi
// dengan mencocokkan kolom PIC dengan nama / username user logistik aktif.
function ensureLocationAssignments_(locSheet, usersSheet) {
  if (String(locSheet.getRange(1, 8).getValue()).trim() === LOC_ASSIGN_HEADER) return;
  locSheet.getRange(1, 8).setValue(LOC_ASSIGN_HEADER);
  const logistik = usersSheet.getDataRange().getValues().filter((r, i) =>
    i > 0 && String(r[3]).trim().toLowerCase() === 'logistik' && String(r[4] || 'Aktif').trim() === 'Aktif');
  const data = locSheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    const pic = String(data[i][3] || '').trim().toLowerCase();
    if (!pic) continue;
    const matched = logistik
      .filter(u => String(u[2]).trim().toLowerCase() === pic || String(u[0]).trim().toLowerCase() === pic)
      .map(u => String(u[0]).trim());
    if (matched.length) locSheet.getRange(i + 1, 8).setValue(matched.join(','));
  }
}

function splitUsernames_(v) {
  return String(v || '').split(',').map(s => s.trim()).filter(Boolean);
}

// Cari lokasi untuk sebuah pengajuan: lewat ID; pengajuan lama (tanpa ID) lewat nama lokasi bila unik.
function resolveRequestLocation_(idLokasi, namaLokasi, locs) {
  const id = String(idLokasi || '').trim().toLowerCase();
  if (id) {
    const byId = locs.filter(l => l.idLokasi.toLowerCase() === id)[0];
    if (byId) return byId;
  }
  const nm = String(namaLokasi || '').trim().toLowerCase();
  if (!nm) return null;
  const byName = locs.filter(l => l.namaLokasi.toLowerCase() === nm);
  return byName.length === 1 ? byName[0] : null;
}

function isAssignedLogistik_(loc, username) {
  const u = String(username || '').toLowerCase();
  return !!loc && loc.logistik.some(x => x.toLowerCase() === u);
}

// Daftar user logistik aktif (untuk memilih penanggung jawab gudang pada form lokasi).
function getLogisticsUsers(actorUsername) {
  verifyActor(actorUsername, 'manager');
  const data = getSpreadsheet().getSheetByName(SHEET_USERS).getDataRange().getValues();
  const out = [];
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][3]).trim().toLowerCase() === 'logistik' && String(data[i][4] || 'Aktif').trim() === 'Aktif') {
      out.push({ username: String(data[i][0]).trim(), nama: String(data[i][2]).trim() });
    }
  }
  return out;
}

// Gudang yang ditugaskan kepada logistik yang sedang login.
function getMyWarehouses(actorUsername) {
  const actor = verifyActor(actorUsername, 'logistik');
  return getLocations().filter(l => isAssignedLogistik_(l, actor.username))
    .map(l => ({ idLokasi: l.idLokasi, namaLokasi: l.namaLokasi, statusAktif: l.statusAktif }));
}

function getLocations() {
  ensureSheetsInitialized();
  const sheet = getSpreadsheet().getSheetByName(SHEET_LOCATIONS);
  const data = sheet.getDataRange().getValues();
  const locs = [];
  for (let i = 1; i < data.length; i++) {
    const idLoc = String(data[i][0] || '').trim();
    const namaLoc = String(data[i][1] || '').trim();
    if (!idLoc && !namaLoc) continue;
    locs.push({
      idLokasi: idLoc,
      namaLokasi: namaLoc,
      alamat: String(data[i][2] || '').trim(),
      pic: String(data[i][3] || '').trim(),
      noTelepon: String(data[i][4] || '').trim(),
      statusAktif: String(data[i][5] || 'Aktif').trim(),
      namaProyek: String(data[i][6] || '').trim(),
      logistik: splitUsernames_(data[i][7])
    });
  }
  return locs;
}

function saveLocation(actorUsername, payload) {
  verifyActor(actorUsername, 'manager');
  const sheet = getSpreadsheet().getSheetByName(SHEET_LOCATIONS);
  const data = sheet.getDataRange().getValues();

  const idLokasi = String(payload.idLokasi || '').trim();
  const namaLokasi = String(payload.namaLokasi || '').trim();
  const alamat = String(payload.alamat || '').trim();
  const pic = String(payload.pic || '').trim();
  const noTelepon = String(payload.noTelepon || '').trim();
  const statusAktif = String(payload.statusAktif || 'Aktif').trim();
  const originalId = String(payload.originalId || '').trim();
  const namaProyek = String(payload.namaProyek || '').trim();

  if (!idLokasi || !namaLokasi || !namaProyek) {
    throw new Error('ID Lokasi, Nama Lokasi, dan Nama Proyek wajib diisi.');
  }

  // penugasan logistik: hanya user logistik aktif yang valid; undefined = biarkan seperti semula
  let logistikCell = null;
  if (Array.isArray(payload.logistik)) {
    const valid = {};
    getLogisticsUsers(actorUsername).forEach(u => { valid[u.username.toLowerCase()] = u.username; });
    const chosen = [];
    payload.logistik.forEach(u => {
      const canon = valid[String(u || '').trim().toLowerCase()];
      if (!canon) throw new Error('User logistik "' + u + '" tidak ditemukan atau tidak aktif.');
      if (chosen.indexOf(canon) === -1) chosen.push(canon);
    });
    logistikCell = chosen.join(',');
  }

  let targetRow = -1;
  for (let i = 1; i < data.length; i++) {
    const existingId = String(data[i][0] || '').trim();
    if (originalId && existingId.toLowerCase() === originalId.toLowerCase()) {
      targetRow = i + 1;
    } else if (existingId.toLowerCase() === idLokasi.toLowerCase()) {
      throw new Error('ID Lokasi "' + idLokasi + '" sudah digunakan.');
    }
  }

  if (targetRow > 0) {
    sheet.getRange(targetRow, 1, 1, 7).setValues([[idLokasi, namaLokasi, alamat, pic, noTelepon, statusAktif, namaProyek]]);
    if (logistikCell !== null) sheet.getRange(targetRow, 8).setValue(logistikCell);
    return { message: 'Lokasi pengiriman "' + namaLokasi + '" berhasil diperbarui.' };
  } else {
    sheet.appendRow([idLokasi, namaLokasi, alamat, pic, noTelepon, statusAktif, namaProyek, logistikCell || '']);
    return { message: 'Lokasi pengiriman "' + namaLokasi + '" berhasil ditambahkan.' };
  }
}

function deleteLocation(actorUsername, idLokasi) {
  verifyActor(actorUsername, 'manager');
  const sheet = getSpreadsheet().getSheetByName(SHEET_LOCATIONS);
  const data = sheet.getDataRange().getValues();
  const target = String(idLokasi || '').trim().toLowerCase();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0] || '').trim().toLowerCase() === target) {
      sheet.deleteRow(i + 1);
      return { message: 'Lokasi pengiriman berhasil dihapus.' };
    }
  }
  throw new Error('Lokasi pengiriman tidak ditemukan.');
}

/* ================= PENGAJUAN MATERIAL (HARGA OPSIONAL, HANYA DIISI & DILIHAT MANAGER) ================= */
const REQ_EXTRA_HEADERS = ['Alasan_Keputusan', 'Waktu_Keputusan', 'Diputuskan_Oleh', 'Username_Pengaju',
  'Konfirmasi_Oleh', 'Waktu_Konfirmasi', 'Keterangan_Kedatangan', 'Harga_Diperbarui_Oleh', 'Harga_Diperbarui_Pada', 'ID_Lokasi_Pengiriman'];

// Migrasi data lama: kolom ID_Lokasi (kartu per lokasi pengiriman) -> Nama_Proyek (kartu per proyek).
function migrateBudgetSheet_(budSheet, locSheet) {
  if (String(budSheet.getRange(1, 1).getValue()).trim() !== 'ID_Lokasi') return;
  const projectById = {};
  locSheet.getDataRange().getValues().forEach((r, i) => {
    if (i === 0) return;
    const id = String(r[0] || '').trim().toLowerCase();
    if (id) projectById[id] = String(r[6] || '').trim() || String(r[1] || '').trim();
  });
  const data = budSheet.getDataRange().getValues();
  const seen = {};
  const rows = [];
  for (let i = 1; i < data.length; i++) {
    const idLok = String(data[i][0] || '').trim();
    const proyek = projectById[idLok.toLowerCase()] || idLok;
    const tipe = String(data[i][1] || '').trim();
    const kode = String(data[i][2] || '').trim();
    if (!proyek || !tipe || !kode) continue;
    const k = budgetKey_(proyek, tipe) + '|' + kode.toLowerCase();
    if (seen[k]) continue;                  // gabungan dua lokasi pada proyek yang sama: ambil baris pertama
    seen[k] = true;
    rows.push([proyek, tipe, kode, data[i][3], data[i][4], data[i][5]]);
  }
  if (budSheet.getLastRow() > 1) budSheet.deleteRows(2, budSheet.getLastRow() - 1);
  budSheet.getRange(1, 1).setValue('Nama_Proyek');
  if (rows.length) {
    budSheet.getRange(2, 1, rows.length, 3).setNumberFormat('@');
    budSheet.getRange(2, 5, rows.length, 2).setNumberFormat('@');
    budSheet.getRange(2, 1, rows.length, 6).setValues(rows);
  }
}

function ensureColumns(sheet, wanted) {
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(String);
  wanted.forEach(h => {
    if (headers.indexOf(h) === -1) sheet.getRange(1, sheet.getLastColumn() + 1).setValue(h);
  });
}

function upgradeRequestSheet(sheet) {
  ensureColumns(sheet, REQ_EXTRA_HEADERS);
}

function headerIndex(sheet) {
  const idx = {};
  sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0]
    .forEach((h, i) => { idx[String(h).trim()] = i; });
  return idx;
}

function cellText(v, withTime) {
  if (v instanceof Date) {
    return Utilities.formatDate(v, Session.getScriptTimeZone(), withTime ? 'yyyy-MM-dd HH:mm:ss' : 'yyyy-MM-dd');
  }
  return String(v == null ? '' : v);
}

function getManagers(actorUsername) {
  verifyActor(actorUsername, 'staff');
  const data = getSpreadsheet().getSheetByName(SHEET_USERS).getDataRange().getValues();
  const list = [];
  for (let i = 1; i < data.length; i++) {
    const aktif = String(data[i][4] || 'Aktif').trim().toLowerCase() === 'aktif';
    if (aktif && normalizeRole(data[i][3]) === 'manager') {
      list.push({ username: String(data[i][0]).trim(), nama: String(data[i][2]).trim(), noTelepon: cellText(data[i][6]) });
    }
  }
  return list;
}

function findActiveLocation_(idLokasi) {
  const t = String(idLokasi || '').trim().toLowerCase();
  return getLocations().filter(l => l.idLokasi.toLowerCase() === t && l.statusAktif.toLowerCase() === 'aktif')[0] || null;
}

// Nomor order per lokasi: <ID_Lokasi>-0001, <ID_Lokasi>-0002, dst.
function nextOrderNo_(idLokasi) {
  const sheet = getSpreadsheet().getSheetByName(SHEET_REQUESTS);
  const col = headerIndex(sheet)['No_Order'];
  const data = sheet.getDataRange().getValues();
  const safe = idLokasi.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const re = new RegExp('^' + safe + '-(\\d+)$', 'i');
  let max = 0;
  for (let i = 1; i < data.length; i++) {
    const m = re.exec(String(data[i][col] || '').trim());
    if (m) max = Math.max(max, parseInt(m[1], 10));
  }
  return idLokasi + '-' + String(max + 1).padStart(4, '0');
}

function getNextOrderNo(actorUsername, idLokasi) {
  verifyActor(actorUsername, 'staff');
  const loc = findActiveLocation_(idLokasi);
  if (!loc) throw new Error('Lokasi pengiriman tidak valid.');
  return nextOrderNo_(loc.idLokasi);
}

function submitMaterialRequest(actorUsername, payload) {
  const actor = verifyActor(actorUsername, 'staff');
  const sheet = getSpreadsheet().getSheetByName(SHEET_REQUESTS);

  const items = Array.isArray(payload.items) ? payload.items : [];
  if (!items.length) throw new Error('Minimal harus ada 1 item material yang diajukan.');

  const loc = findActiveLocation_(payload.idLokasi);
  if (!loc) throw new Error('Pilih lokasi pengiriman yang valid.');
  const mgrKey = String(payload.managerUsername || '').trim().toLowerCase();
  const mgr = getManagers(actorUsername).filter(m => m.username.toLowerCase() === mgrKey)[0];
  if (!mgr) throw new Error('Pilih manager untuk Bill To.');

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const now = new Date();
    const tz = Session.getScriptTimeZone();
    const idPengajuan = 'REQ-' + Utilities.formatDate(now, tz, 'yyyyMMdd-HHmmss');
    const noOrder = nextOrderNo_(loc.idLokasi);

    const record = {
      ID_Pengajuan: idPengajuan,
      No_Order: noOrder,
      Tanggal_Pengajuan: Utilities.formatDate(now, tz, 'yyyy-MM-dd'),
      Proyek: loc.namaProyek || loc.namaLokasi,
      Supplier: String(payload.supplier || '').trim(),
      Bill_To: mgr.nama,
      TOP: String(payload.top || '').trim(),
      No_Telepon: mgr.noTelepon ? "'" + mgr.noTelepon : '',
      Lokasi_Pengiriman: loc.namaLokasi,
      ID_Lokasi_Pengiriman: loc.idLokasi,
      Status_Pengajuan: 'Diajukan',
      Diajukan_Oleh: actor.nama + ' (Staff)',
      Diperiksa_Oleh: String(payload.diperiksaOleh || 'Logistik').trim() || 'Logistik',
      Disetujui_Oleh: mgr.nama + ' (Manager)',
      Role_Pengaju: actor.role,
      Total_Item: items.length,
      Rincian_JSON: JSON.stringify(items),
      Catatan: String(payload.catatan || '').trim(),
      Waktu_Simpan: Utilities.formatDate(now, tz, 'yyyy-MM-dd HH:mm:ss'),
      Username_Pengaju: actor.username
    };

    const idx = headerIndex(sheet);
    const row = new Array(sheet.getLastColumn()).fill('');
    Object.keys(record).forEach(k => { if (idx[k] !== undefined) row[idx[k]] = record[k]; });
    sheet.appendRow(row);
    return { idPengajuan, noOrder, message: 'Pengajuan ' + noOrder + ' berhasil dikirim ke manager.' };
  } finally {
    lock.releaseLock();
  }
}

function readAllRequests() {
  const sheet = getSpreadsheet().getSheetByName(SHEET_REQUESTS);
  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return [];
  const idx = {};
  data[0].forEach((h, i) => { idx[String(h).trim()] = i; });
  const g = (row, k) => (idx[k] === undefined ? '' : row[idx[k]]);

  const list = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (!row[0]) continue;
    let items = [];
    try { items = JSON.parse(g(row, 'Rincian_JSON') || '[]'); } catch (e) { items = []; }
    list.push({
      idPengajuan: cellText(g(row, 'ID_Pengajuan')),
      noOrder: cellText(g(row, 'No_Order')),
      tanggalPengajuan: cellText(g(row, 'Tanggal_Pengajuan')),
      proyek: cellText(g(row, 'Proyek')),
      supplier: cellText(g(row, 'Supplier')),
      billTo: cellText(g(row, 'Bill_To')),
      top: cellText(g(row, 'TOP')),
      noTelepon: cellText(g(row, 'No_Telepon')),
      lokasiPengiriman: cellText(g(row, 'Lokasi_Pengiriman')),
      idLokasiPengiriman: cellText(g(row, 'ID_Lokasi_Pengiriman')),
      statusPengajuan: cellText(g(row, 'Status_Pengajuan')) || 'Diajukan',
      diajukanOleh: cellText(g(row, 'Diajukan_Oleh')),
      diperiksaOleh: cellText(g(row, 'Diperiksa_Oleh')) || 'Logistik',
      disetujuiOleh: cellText(g(row, 'Disetujui_Oleh')) || 'Manager',
      rolePengaju: cellText(g(row, 'Role_Pengaju')),
      totalItem: Number(g(row, 'Total_Item')) || items.length,
      items: items,
      catatan: cellText(g(row, 'Catatan')),
      waktuSimpan: cellText(g(row, 'Waktu_Simpan'), true),
      alasanKeputusan: cellText(g(row, 'Alasan_Keputusan')),
      waktuKeputusan: cellText(g(row, 'Waktu_Keputusan'), true),
      diputuskanOleh: cellText(g(row, 'Diputuskan_Oleh')),
      usernamePengaju: cellText(g(row, 'Username_Pengaju')),
      konfirmasiOleh: cellText(g(row, 'Konfirmasi_Oleh')),
      waktuKonfirmasi: cellText(g(row, 'Waktu_Konfirmasi'), true),
      keteranganKedatangan: cellText(g(row, 'Keterangan_Kedatangan')),
      hargaDiperbaruiOleh: cellText(g(row, 'Harga_Diperbarui_Oleh')),
      hargaDiperbaruiPada: cellText(g(row, 'Harga_Diperbarui_Pada'), true)
    });
  }
  return list.reverse();
}

function getRequestHistory(actorUsername) {
  verifyActor(actorUsername, 'manager');
  return readAllRequests();
}

// Harga hanya untuk manager: buang dari data yang dikirim ke staff dan logistik.
function stripPrices_(req) {
  const copy = Object.assign({}, req);
  copy.items = (req.items || []).map(it => { const o = Object.assign({}, it); delete o.hargaSatuan; return o; });
  copy.hargaDiperbaruiOleh = '';
  copy.hargaDiperbaruiPada = '';
  return copy;
}

function getMyRequests(actorUsername) {
  const actor = verifyActor(actorUsername, 'staff');
  const me = actor.username.toLowerCase();
  const legacyName = (actor.nama + ' (Staff)').toLowerCase();
  return readAllRequests().filter(r =>
    r.usernamePengaju ? r.usernamePengaju.toLowerCase() === me : r.diajukanOleh.toLowerCase() === legacyName
  ).map(stripPrices_);
}

function changeRequestStatus_(idPengajuan, mutator) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getSpreadsheet().getSheetByName(SHEET_REQUESTS);
    const data = sheet.getDataRange().getValues();
    const idx = headerIndex(sheet);
    const target = String(idPengajuan || '').trim();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0] || '').trim() === target) {
        const current = cellText(data[i][idx['Status_Pengajuan']]) || 'Diajukan';
        const set = (key, val) => sheet.getRange(i + 1, idx[key] + 1).setValue(val);
        const get = key => (idx[key] === undefined ? '' : data[i][idx[key]]);
        mutator(current, set, get);
        return;
      }
    }
    throw new Error('Data pengajuan tidak ditemukan.');
  } finally {
    lock.releaseLock();
  }
}

// Manager mengisi / memperbarui harga satuan (opsional) tiap item pada pengajuan.
// prices: array sejajar dengan item pengajuan; angka >= 0, atau kosong/null untuk tanpa harga.
function saveRequestPrices(actorUsername, idPengajuan, prices) {
  const actor = verifyActor(actorUsername, 'manager');
  if (!Array.isArray(prices)) throw new Error('Data harga tidak valid.');

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getSpreadsheet().getSheetByName(SHEET_REQUESTS);
    const data = sheet.getDataRange().getValues();
    const idx = headerIndex(sheet);
    const target = String(idPengajuan || '').trim();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0] || '').trim() !== target) continue;

      let items;
      try { items = JSON.parse(data[i][idx['Rincian_JSON']] || '[]'); } catch (e) { items = []; }
      if (prices.length !== items.length) throw new Error('Jumlah harga tidak sesuai dengan jumlah item pengajuan.');

      prices.forEach((p, k) => {
        if (p === null || p === undefined || String(p).trim() === '') { delete items[k].hargaSatuan; return; }
        const n = Math.round(Number(p) * 100) / 100;
        if (!isFinite(n) || n < 0) throw new Error('Harga untuk item ' + (k + 1) + ' harus berupa angka 0 atau lebih.');
        items[k].hargaSatuan = n;
      });

      const now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
      const set = (key, val) => sheet.getRange(i + 1, idx[key] + 1).setValue(val);
      set('Rincian_JSON', JSON.stringify(items));
      set('Harga_Diperbarui_Oleh', actor.nama + ' (Manager)');
      set('Harga_Diperbarui_Pada', now);
      return {
        message: 'Harga pengajuan ' + target + ' disimpan.',
        items: items,
        hargaDiperbaruiOleh: actor.nama + ' (Manager)',
        hargaDiperbaruiPada: now
      };
    }
    throw new Error('Data pengajuan tidak ditemukan.');
  } finally {
    lock.releaseLock();
  }
}

// Manager menyetujui atau menolak pengajuan yang berstatus "Diajukan".
function decideRequest(actorUsername, idPengajuan, decision, alasan) {
  const actor = verifyActor(actorUsername, 'manager');
  if (decision !== 'Disetujui' && decision !== 'Ditolak') throw new Error('Keputusan tidak valid.');
  const note = String(alasan || '').trim();
  if (decision === 'Ditolak' && !note) throw new Error('Alasan penolakan wajib diisi.');

  const now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
  changeRequestStatus_(idPengajuan, (current, set) => {
    if (current !== 'Diajukan') throw new Error('Pengajuan ini sudah diputuskan (' + current + ').');
    set('Status_Pengajuan', decision);
    set('Alasan_Keputusan', note);
    set('Waktu_Keputusan', now);
    set('Diputuskan_Oleh', actor.nama + ' (Manager)');
    if (decision === 'Disetujui') set('Disetujui_Oleh', actor.nama + ' (Manager)');
  });
  return { message: 'Pengajuan ' + idPengajuan + ' ' + (decision === 'Disetujui' ? 'disetujui.' : 'ditolak.') };
}

// Logistik: daftar pengajuan yang sudah disetujui (menunggu / sudah dikonfirmasi kedatangannya).
function getLogisticsRequests(actorUsername) {
  const actor = verifyActor(actorUsername, 'logistik');
  const locs = getLocations();
  return readAllRequests()
    .filter(r => r.statusPengajuan === 'Disetujui' || r.statusPengajuan === 'Selesai')
    .filter(r => isAssignedLogistik_(resolveRequestLocation_(r.idLokasiPengiriman, r.lokasiPengiriman, locs), actor.username))
    .map(stripPrices_);
}

// Logistik mengonfirmasi barang sudah datang, disertai keterangan.
function confirmArrival(actorUsername, idPengajuan, keterangan, diterima) {
  const actor = verifyActor(actorUsername, 'logistik');
  const note = String(keterangan || '').trim();
  const now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
  changeRequestStatus_(idPengajuan, (current, set, get) => {
    const loc = resolveRequestLocation_(cellText(get('ID_Lokasi_Pengiriman')), cellText(get('Lokasi_Pengiriman')), getLocations());
    if (!isAssignedLogistik_(loc, actor.username)) {
      throw new Error('Anda tidak ditugaskan di gudang tujuan pengajuan ini' + (loc ? ' (' + loc.namaLokasi + ')' : '') + '. Hubungi manager.');
    }
    if (current !== 'Disetujui') throw new Error('Hanya pengajuan berstatus Disetujui yang bisa dikonfirmasi.');
    // Jumlah datang disimpan terpisah; jumlah yang diajukan tidak diubah.
    const items = JSON.parse(get('Rincian_JSON') || '[]');
    const selisih = [];
    if (diterima !== undefined && diterima !== null) {
      if (!Array.isArray(diterima) || diterima.length !== items.length) throw new Error('Data jumlah datang tidak sesuai.');
      items.forEach((it, i) => {
        const n = r3_(Number(diterima[i]));
        if (String(diterima[i]).trim() === '' || !isFinite(n) || n < 0) throw new Error('Jumlah datang untuk item ' + (i + 1) + ' tidak valid.');
        it.jumlahDiterima = n;
        if (n !== Number(it.jumlah)) selisih.push((it.namaBarang || it.kodeBarang) + ': diajukan ' + it.jumlah + ', datang ' + n + ' ' + (it.satuan || ''));
      });
    }
    if (selisih.length && !note) throw new Error('Jumlah tidak sesuai. Isi keterangan alasannya.');
    set('Rincian_JSON', JSON.stringify(items));
    set('Status_Pengajuan', 'Selesai');
    set('Konfirmasi_Oleh', actor.nama + ' (Logistik)');
    set('Waktu_Konfirmasi', now);
    set('Keterangan_Kedatangan', [selisih.length ? 'Selisih (' + selisih.join('; ') + ')' : 'Diterima lengkap', note].filter(String).join('. '));
  });
  const n = stokMasukDariPengajuan_(idPengajuan, actor);
  return { message: 'Kedatangan barang untuk ' + idPengajuan + ' dikonfirmasi. ' + n + ' barang masuk ke stok gudang.' };
}

/* ================= GUDANG DAN PROGRES ================= */
const SPREADSHEET_ID = '';
const TZ = 'Asia/Jakarta';

const SESSION_TTL = 21600; // detik (6 jam, batas maksimum CacheService)
const MAX_FAIL = 5;        // percobaan login gagal sebelum dikunci sementara
const LOCK_TTL = 600;      // detik (10 menit)
const SCHEMA = {
  Gudang:    { cols: ['ID', 'Nama', 'Lokasi', 'Keterangan', 'Aktif'], num: [] },
  Barang:    { cols: ['Kode', 'Nama', 'Satuan', 'Keterangan', 'Aktif'], num: [] },
  Transaksi: { cols: ['ID', 'Waktu', 'Tanggal', 'GudangID', 'Kode', 'Jenis', 'Jumlah', 'Catatan', 'Oleh'], num: ['Jumlah'] },
  Pekerjaan: { cols: ['ID', 'Nama', 'Lokasi', 'Mulai', 'Target', 'Keterangan', 'Resume', 'Status', 'DibuatOleh', 'DiubahPada'], num: [] },
  Progres:   { cols: ['ID', 'Waktu', 'PekerjaanID', 'Tanggal', 'Persen', 'Catatan', 'Oleh'], num: ['Persen'] }
};

/* ============================ Entry point ============================ */

/* ================= SATU AKUN UNTUK SEMUA FITUR ================= */
const GUDANG_API = {
  apiListGudang: apiListGudang, apiListBarang: apiListBarang, apiAddTransaksi: apiAddTransaksi,
  apiListTransaksi: apiListTransaksi, apiStok: apiStok, apiListPekerjaan: apiListPekerjaan,
  apiSavePekerjaan: apiSavePekerjaan, apiAddProgres: apiAddProgres,
  apiProgresData: apiProgresData, apiSaveTemplate: apiSaveTemplate, apiEditRab: apiEditRab, apiHapusRab: apiHapusRab,
  apiAddUnit: apiAddUnit, apiHapusUnit: apiHapusUnit, apiSaveProgresUnit: apiSaveProgresUnit
};

function loginSesi_(username, password) {
  const cache = CacheService.getScriptCache();
  const key = 'fail_' + String(username || '').trim().toLowerCase().slice(0, 50);
  const fails = Number(cache.get(key) || 0);
  if (fails >= 5) return { ok: false, message: 'Terlalu banyak percobaan gagal. Coba lagi dalam 10 menit.' };
  const res = loginUser(username, password);
  if (!res.ok) { cache.put(key, String(fails + 1), 600); return res; }
  cache.remove(key);
  res.token = Utilities.getUuid() + Utilities.getUuid();
  cache.put('sess_' + res.token, res.user.username, SESSION_TTL);
  return res;
}

// Peran dan status selalu dibaca ulang dari sheet Users.
function sessionUser_(token) {
  if (!token || typeof token !== 'string' || token.length > 100) return null;
  const uname = CacheService.getScriptCache().get('sess_' + token);
  if (!uname) return null;
  try {
    const u = verifyActor(uname);
    return { Username: u.username, Nama: u.nama, Role: u.role === 'super_admin' ? 'superadmin' : u.role,
             asli: { username: u.username, nama: u.nama, role: u.role } };
  } catch (e) { return null; }
}

function gantiPassword_(username, lama, baru) {
  if (String(baru || '').length < 8) throw new Error('Password baru minimal 8 karakter.');
  const sheet = getSpreadsheet().getSheetByName(SHEET_USERS);
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() !== username.toLowerCase()) continue;
    if (!checkPassword_(String(lama || ''), data[i][1])) throw new Error('Password saat ini salah.');
    sheet.getRange(i + 1, 2).setValue(hashPassword_(baru));
    return;
  }
  throw new Error('User tidak ditemukan.');
}

function ensureGudang_() {
  const ss = getSpreadsheet();
  Object.keys(SCHEMA).forEach(function (name) {
    if (ss.getSheetByName(name)) return;
    const def = SCHEMA[name], sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, def.cols.length).setValues([def.cols]).setFontWeight('bold');
    sh.setFrozenRows(1);
    def.cols.forEach(function (c, i) {
      if (def.num.indexOf(c) < 0) sh.getRange(1, i + 1, sh.getMaxRows(), 1).setNumberFormat('@');
    });
  });
}

// Lokasi Pengiriman = gudang, Master Kode Barang = barang gudang.
function syncMaster_() {
  function sync(source, target, key, map) {
    const data = getSpreadsheet().getSheetByName(source).getDataRange().getValues().slice(1);
    const old = byKey_(readAll_(target), key), seen = {};
    data.forEach(function (r) {
      if (!r[0]) return;
      const o = map(r), prev = old[o[key]];
      seen[o[key]] = true;
      if (!prev) return appendObj_(target, o);
      if (Object.keys(o).some(function (k) { return String(prev[k]) !== o[k]; })) setRow_(target, Object.assign(prev, o));
    });
    Object.keys(old).forEach(function (k) {
      if (!seen[k] && old[k].Aktif === 'Y') { old[k].Aktif = 'N'; setRow_(target, old[k]); }
    });
  }
  const t = function (v) { return String(v || '').trim(); };
  const aktif = function (v) { return t(v || 'Aktif').toLowerCase() === 'aktif' ? 'Y' : 'N'; };
  sync(SHEET_LOCATIONS, 'Gudang', 'ID', function (r) { return { ID: t(r[0]), Nama: t(r[1]), Lokasi: t(r[2]), Aktif: aktif(r[5]) }; });
  sync(SHEET_ITEMS, 'Barang', 'Kode', function (r) { return { Kode: t(r[0]), Nama: t(r[1]), Satuan: t(r[3]), Aktif: aktif(r[4]) }; });
}

// Dipanggil sekali per pengajuan, tepat setelah statusnya berubah menjadi Selesai.
function stokMasukDariPengajuan_(idPengajuan, actor) {
  return withLock_(function () {
    syncMaster_();
    const req = readAllRequests().filter(function (r) { return r.idPengajuan === String(idPengajuan).trim(); })[0];
    const loc = resolveRequestLocation_(req.idLokasiPengiriman, req.lokasiPengiriman, getLocations());
    let n = 0;
    req.items.forEach(function (it) {
      const jumlah = r3_(Number(it.jumlahDiterima !== undefined ? it.jumlahDiterima : it.jumlah));
      if (!it.kodeBarang || !(jumlah > 0)) return;
      appendObj_('Transaksi', { ID: nextId_('Transaksi', 'TR-'), Waktu: now_(), Tanggal: today_(), GudangID: loc.idLokasi,
        Kode: String(it.kodeBarang), Jenis: 'Masuk', Jumlah: jumlah,
        Catatan: 'Kedatangan pengajuan ' + (req.noOrder || req.idPengajuan), Oleh: actor.username });
      n++;
    });
    return n;
  });
}

// Logistik hanya boleh mengakses gudang tempat ia ditugaskan; role lain semua gudang.
function bolehGudang_(me) {
  if (me.Role !== 'logistik') return function () { return true; };
  const ids = getLocations().filter(function (l) { return isAssignedLogistik_(l, me.Username); }).map(function (l) { return l.idLokasi; });
  return function (id) { return ids.indexOf(String(id)) >= 0; };
}

function apiListGudang(token) {
  return guard_(token, ['manager', 'staff', 'logistik'], function (me) {
    const boleh = bolehGudang_(me);
    return readAll_('Gudang').filter(function (g) { return boleh(g.ID); }).map(clean_);
  });
}


/* ============================== Barang ============================== */

function apiListBarang(token) {
  return guard_(token, ['manager', 'staff', 'logistik'], function () {
    return readAll_('Barang').map(clean_);
  });
}


/* =========================== Barang masuk/keluar =========================== */

function apiAddTransaksi(token, d) {
  return guard_(token, ['staff', 'logistik'], function (me) {
    d = d || {};
    const jenis = d.jenis === 'Masuk' || d.jenis === 'Keluar' ? d.jenis : '';
    if (!jenis) fail_('Pilih jenis catatan: barang masuk atau keluar.');
    const tanggal = String(d.tanggal || '');
    if (!validDate_(tanggal)) fail_('Tanggal tidak valid.');
    if (tanggal > today_()) fail_('Tanggal tidak boleh di masa depan.');
    const items = Array.isArray(d.items) ? d.items : [];
    if (!items.length || items.length > 50) fail_('Isi 1 sampai 50 baris barang.');

    return withLock_(function () {
      const g = readAll_('Gudang').filter(function (x) { return x.ID === d.gudangId; })[0];
      if (!g || g.Aktif !== 'Y') fail_('Gudang tidak ditemukan atau sudah nonaktif.');
      if (!bolehGudang_(me)(g.ID)) fail_('Anda tidak ditugaskan di gudang ini.');
      // Periksa semua baris dulu. Jika satu baris salah, tidak ada yang disimpan.
      const barang = byKey_(readAll_('Barang'), 'Kode'), stok = stockMap_(), sisa = {};
      const rows = items.map(function (it, i) {
        const baris = 'Baris ' + (i + 1) + ': ';
        const b = barang[it.kode], jumlah = r3_(Number(it.jumlah));
        if (!b || b.Aktif !== 'Y') fail_(baris + 'barang tidak ditemukan atau sudah nonaktif.');
        if (!isFinite(jumlah) || jumlah <= 0 || jumlah > 1e9) fail_(baris + 'jumlah harus lebih dari 0.');
        if (jenis === 'Keluar') {
          if (sisa[b.Kode] === undefined) {
            const m = stok[g.ID + '|' + b.Kode] || { masuk: 0, keluar: 0 };
            sisa[b.Kode] = r3_(m.masuk - m.keluar);
          }
          if (jumlah > sisa[b.Kode]) fail_(baris + 'stok ' + b.Nama + ' tidak cukup. Sisa ' + sisa[b.Kode] + ' ' + b.Satuan + '.');
          sisa[b.Kode] = r3_(sisa[b.Kode] - jumlah);
        }
        return { Kode: b.Kode, Jumlah: jumlah, Catatan: str_(it.catatan, 300) };
      });
      rows.forEach(function (r) {
        appendObj_('Transaksi', Object.assign({ ID: nextId_('Transaksi', 'TR-'), Waktu: now_(), Tanggal: tanggal,
          GudangID: g.ID, Jenis: jenis, Oleh: me.Username }, r));
      });
      return true;
    });
  });
}

function apiListTransaksi(token) {
  return guard_(token, ['manager', 'staff', 'logistik'], function (me) {
    const boleh = bolehGudang_(me);
    const gd = byKey_(readAll_('Gudang'), 'ID');
    const br = byKey_(readAll_('Barang'), 'Kode');
    return readAll_('Transaksi').filter(function (t) { return boleh(t.GudangID); }).slice(-500).reverse().map(function (t) {
      return {
        ID: t.ID, Waktu: t.Waktu, Tanggal: t.Tanggal, GudangID: t.GudangID,
        Gudang: (gd[t.GudangID] || {}).Nama || t.GudangID,
        Kode: t.Kode, Barang: (br[t.Kode] || {}).Nama || t.Kode, Satuan: (br[t.Kode] || {}).Satuan || '',
        Jenis: t.Jenis, Jumlah: Number(t.Jumlah), Catatan: t.Catatan, Oleh: t.Oleh
      };
    });
  });
}

function apiStok(token) {
  return guard_(token, ['manager', 'staff', 'logistik'], function (me) {
    const boleh = bolehGudang_(me);
    const m = stockMap_();
    const gd = byKey_(readAll_('Gudang'), 'ID');
    const br = byKey_(readAll_('Barang'), 'Kode');
    return Object.keys(m).filter(function (k) { return boleh(k.split('|')[0]); }).map(function (k) {
      const p = k.split('|'), x = m[k];
      return {
        GudangID: p[0], Gudang: (gd[p[0]] || {}).Nama || p[0],
        Kode: p[1], Nama: (br[p[1]] || {}).Nama || p[1], Satuan: (br[p[1]] || {}).Satuan || '',
        Masuk: r3_(x.masuk), Keluar: r3_(x.keluar), Stok: r3_(x.masuk - x.keluar)
      };
    }).sort(function (a, b) { return (a.Gudang + a.Nama).localeCompare(b.Gudang + b.Nama); });
  });
}

/* ========================== Progres pekerjaan ========================== */

function apiListPekerjaan(token) {
  return guard_(token, ['manager', 'staff'], function () {
    const by = {};
    readAll_('Progres').forEach(function (p) { (by[p.PekerjaanID] = by[p.PekerjaanID] || []).push(p); });
    return readAll_('Pekerjaan').map(function (r) {
      const list = (by[r.ID] || []).slice().sort(function (a, b) {
        return (a.Tanggal + a.Waktu) < (b.Tanggal + b.Waktu) ? -1 : 1;
      });
      const last = list[list.length - 1];
      return {
        ID: r.ID, Nama: r.Nama, Lokasi: r.Lokasi, Mulai: r.Mulai, Target: r.Target,
        Keterangan: r.Keterangan, Resume: r.Resume, Status: r.Status,
        Persen: last ? Number(last.Persen) : 0,
        TerakhirLapor: last ? last.Tanggal : '', TerakhirOleh: last ? last.Oleh : '',
        JumlahLaporan: list.length,
        Laporan: list.slice(-15).reverse().map(function (p) {
          return { Tanggal: p.Tanggal, Persen: Number(p.Persen), Catatan: p.Catatan, Oleh: p.Oleh };
        })
      };
    });
  });
}

function apiSavePekerjaan(token, d) {
  return guard_(token, ['manager'], function (me) {
    d = d || {};
    return withLock_(function () {
      const nama = str_(d.nama, 120);
      if (!nama) fail_('Nama pekerjaan wajib diisi.');
      const mulai = String(d.mulai || ''), target = String(d.target || '');
      if (mulai && !validDate_(mulai)) fail_('Tanggal mulai tidak valid.');
      if (target && !validDate_(target)) fail_('Target selesai tidak valid.');
      if (mulai && target && target < mulai) fail_('Target selesai tidak boleh sebelum tanggal mulai.');
      const fields = {
        Nama: nama, Lokasi: str_(d.lokasi, 120), Mulai: mulai, Target: target,
        Keterangan: str_(d.keterangan, 500), Resume: str_(d.resume, 1500),
        Status: STATUS_PEKERJAAN.indexOf(d.status) >= 0 ? d.status : 'Berjalan',
        DiubahPada: now_()
      };
      if (d.id) {
        const r = readAll_('Pekerjaan').filter(function (x) { return x.ID === d.id; })[0];
        if (!r) fail_('Pekerjaan tidak ditemukan.');
        setRow_('Pekerjaan', Object.assign(r, fields));
      } else {
        appendObj_('Pekerjaan', Object.assign({ ID: nextId_('Pekerjaan', 'PK-'), DibuatOleh: me.Username }, fields));
      }
      return true;
    });
  });
}

function apiAddProgres(token, d) {
  return guard_(token, ['staff'], function (me) {
    d = d || {};
    const tanggal = String(d.tanggal || '');
    if (!validDate_(tanggal)) fail_('Tanggal tidak valid.');
    if (tanggal > today_()) fail_('Tanggal tidak boleh di masa depan.');
    if (String(d.persen === undefined || d.persen === null ? '' : d.persen).trim() === '') fail_('Isi progres dalam persen.');
    const persen = Math.round(Number(d.persen));
    if (!isFinite(persen) || persen < 0 || persen > 100) fail_('Progres harus antara 0 dan 100 persen.');
    const catatan = str_(d.catatan, 500);
    if (catatan.length < 3) fail_('Catatan hasil pengecekan wajib diisi.');

    return withLock_(function () {
      const p = readAll_('Pekerjaan').filter(function (x) { return x.ID === d.pekerjaanId; })[0];
      if (!p) fail_('Pekerjaan tidak ditemukan.');
      if (p.Status === 'Selesai') fail_('Pekerjaan ini sudah ditandai selesai oleh manager.');
      appendObj_('Progres', {
        ID: nextId_('Progres', 'PG-'), Waktu: now_(), PekerjaanID: p.ID, Tanggal: tanggal,
        Persen: persen, Catatan: catatan, Oleh: me.Username
      });
      return true;
    });
  });
}

/* ============================== Helper ============================== */

function guard_(token, roles, fn) {
  try {
    const user = sessionUser_(token);
    if (!user) return { ok: false, code: 'SESSION', error: 'Sesi berakhir. Silakan masuk kembali.' };
    if (roles && roles.indexOf(user.Role) < 0) return { ok: false, code: 'FORBIDDEN', error: 'Anda tidak memiliki akses ke fitur ini.' };
    return { ok: true, data: fn(user) };
  } catch (e) {
    if (e && e.userMessage) return { ok: false, error: e.message };
    console.error(e);
    return { ok: false, error: 'Terjadi kesalahan di server. Coba lagi.' };
  }
}

function fail_(msg) {
  const e = new Error(msg);
  e.userMessage = true;
  throw e;
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) fail_('Server sedang sibuk. Coba lagi sebentar.');
  try { return fn(); } finally { lock.releaseLock(); }
}







function stockMap_() {
  const m = {};
  readAll_('Transaksi').forEach(function (t) {
    const k = t.GudangID + '|' + t.Kode;
    const o = m[k] || (m[k] = { masuk: 0, keluar: 0 });
    if (t.Jenis === 'Masuk') o.masuk += Number(t.Jumlah) || 0;
    else if (t.Jenis === 'Keluar') o.keluar += Number(t.Jumlah) || 0;
  });
  return m;
}

function ss_() {
  return SPREADSHEET_ID ? SpreadsheetApp.openById(SPREADSHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
}

function sheet_(name) {
  const sh = ss_().getSheetByName(name);
  if (!sh) fail_('Sheet "' + name + '" belum ada. Jalankan fungsi setup() satu kali dari editor Apps Script.');
  return sh;
}

function readAll_(name) {
  const sh = sheet_(name), cols = SCHEMA[name].cols, last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, cols.length).getValues().map(function (r, i) {
    const o = { _row: i + 2 };
    cols.forEach(function (c, j) {
      let v = r[j];
      if (v instanceof Date) v = Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
      o[c] = v;
    });
    return o;
  });
}

function appendObj_(name, obj) {
  const cols = SCHEMA[name].cols;
  sheet_(name).appendRow(cols.map(function (c) { return obj[c] === undefined ? '' : obj[c]; }));
}

function setRow_(name, obj) {
  const cols = SCHEMA[name].cols;
  sheet_(name).getRange(obj._row, 1, 1, cols.length)
    .setValues([cols.map(function (c) { return obj[c] === undefined ? '' : obj[c]; })]);
}

function nextId_(name, prefix) {
  const sh = sheet_(name), last = sh.getLastRow();
  let max = 0;
  if (last > 1) {
    sh.getRange(2, 1, last - 1, 1).getValues().forEach(function (r) {
      const n = parseInt(String(r[0]).replace(/\D/g, ''), 10);
      if (n > max) max = n;
    });
  }
  return prefix + String(max + 1).padStart(4, '0');
}

function clean_(o) {
  const c = {};
  Object.keys(o).forEach(function (k) { if (k !== '_row') c[k] = o[k]; });
  return c;
}

function byKey_(rows, key) {
  const m = {};
  rows.forEach(function (r) { m[r[key]] = r; });
  return m;
}

function str_(v, max) { return String(v === undefined || v === null ? '' : v).trim().slice(0, max); }
function r3_(x) { return Math.round(x * 1000) / 1000; }
function today_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function now_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'); }

function validDate_(s) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(s)) return false;
  const d = new Date(s + 'T00:00:00Z');
  return !isNaN(d.getTime()) && d.toISOString().slice(0, 10) === s;
}

/* ================= SUSUN SHEET OTOMATIS =================
 * Berjalan sendiri saat daftar kolom di bawah berubah, atau lewat menu Haruman > Susun sheet otomatis.
 * Membuat sheet/kolom yang belum ada dan mengurutkan kolom sesuai kode. Sheet yang diubah dicadangkan dulu.
 * Menambah kolom baru: tambahkan namanya di AKHIR daftar.
 */
const KOLOM_ANGKA = ['Jumlah', 'Persen', 'Kuantitas_Per_Rumah', 'Total_Item', 'Total'];

function daftarKolom_() {
  const d = {};
  d[SHEET_USERS] = ['Username', 'Password', 'Nama', 'Role', 'Status_Aktif', 'Dibuat_Pada', 'No_Telepon'];
  d[SHEET_ITEMS] = ['Kode_Barang', 'Nama_Barang', 'Kategori', 'Satuan', 'Status_Aktif'];
  d[SHEET_LOCATIONS] = ['ID_Lokasi', 'Nama_Lokasi', 'Alamat', 'PIC', 'No_Telepon', 'Status_Aktif', 'Nama_Proyek', LOC_ASSIGN_HEADER];
  d[SHEET_REQUESTS] = ['ID_Pengajuan', 'No_Order', 'Tanggal_Pengajuan', 'Proyek', 'Supplier', 'Bill_To', 'TOP', 'No_Telepon',
    'Lokasi_Pengiriman', 'Status_Pengajuan', 'Diajukan_Oleh', 'Diperiksa_Oleh', 'Disetujui_Oleh', 'Role_Pengaju',
    'Total_Item', 'Rincian_JSON', 'Catatan', 'Waktu_Simpan'].concat(REQ_EXTRA_HEADERS);
  d[SHEET_BUDGETS] = ['Nama_Proyek', 'Tipe_Rumah', 'Kode_Barang', 'Kuantitas_Per_Rumah', 'Diperbarui_Oleh', 'Diperbarui_Pada'];
  Object.keys(SCHEMA).forEach(function (n) { d[n] = SCHEMA[n].cols; });
  return d;
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Haruman').addItem('Susun sheet otomatis', 'susunSheet').addToUi();
}

function susunSheet() {
  const ss = getSpreadsheet(), daftar = daftarKolom_(), laporan = [];
  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyMMdd-HHmmss');
  withLock_(function () {
    const loc = ss.getSheetByName(SHEET_LOCATIONS), bud = ss.getSheetByName(SHEET_BUDGETS);
    // Format kartu anggaran lama dimigrasikan sebelum kolom disusun.
    if (loc && bud && String(bud.getRange(1, 1).getValue()).trim() === 'ID_Lokasi') {
      cadangkan_(ss, bud, stamp);
      migrateBudgetSheet_(bud, loc);
    }
    Object.keys(daftar).forEach(function (name) {
      const sheet = ss.getSheetByName(name);
      if (sheet) laporan.push(name + ': ' + susunSatu_(ss, sheet, daftar[name], stamp));
    });
  });
  ensureSheetsInitialized(); // membuat sheet yang belum ada dan meng-hash password
  ensureGudang_();
  PropertiesService.getScriptProperties().setProperty('skema', JSON.stringify(daftar));
  const pesan = laporan.join('\n') || 'Semua sheet baru dibuat.';
  console.log(pesan);
  try { SpreadsheetApp.getUi().alert(pesan); } catch (e) { /* dijalankan tanpa tampilan spreadsheet */ }
}

function cadangkan_(ss, sheet, stamp) {
  if (sheet.getLastRow() > 1) sheet.copyTo(ss).setName(('Backup_' + sheet.getName()).substring(0, 80) + '_' + stamp);
}

function susunSatu_(ss, sheet, cols, stamp) {
  const norm = function (v) { return String(v).trim().toLowerCase().replace(/\s+/g, '_'); };
  const data = sheet.getLastRow() ? sheet.getDataRange().getValues() : [[]];
  const head = data[0].map(norm);
  const from = cols.map(function (c) { return head.indexOf(norm(c)); });
  if (data.length > 1 && from.every(function (i) { return i < 0; })) return 'dilewati, judul kolom tidak dikenali';
  if (cols.every(function (c, i) { return data[0][i] === c; })) return 'sudah sesuai';

  // Kolom tambahan buatan Anda dipindah ke belakang, tidak dihapus.
  const extra = head.map(function (_, i) { return i; }).filter(function (i) {
    return from.indexOf(i) < 0 && data.some(function (r) { return r[i] !== '' && r[i] !== undefined; });
  });
  const order = from.concat(extra);
  const out = data.map(function (row, n) {
    return order.map(function (i, j) {
      if (n === 0 && j < cols.length) return cols[j] === LOC_ASSIGN_HEADER && i < 0 ? '' : cols[j];
      const v = i < 0 || row[i] === undefined ? '' : row[i];
      if (!(v instanceof Date)) return v;
      return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss').replace(' 00:00:00', '');
    });
  });

  cadangkan_(ss, sheet, stamp);
  if (sheet.getMaxColumns() < order.length) sheet.insertColumnsAfter(sheet.getMaxColumns(), order.length - sheet.getMaxColumns());
  sheet.clearContents();
  cols.forEach(function (c, j) {
    if (KOLOM_ANGKA.indexOf(c) < 0) sheet.getRange(1, j + 1, sheet.getMaxRows(), 1).setNumberFormat('@');
  });
  sheet.getRange(1, 1, out.length, order.length).setValues(out);
  sheet.getRange(1, 1, 1, order.length).setFontWeight('bold');
  sheet.setFrozenRows(1);
  // Kolom penugasan logistik yang belum ada diisi dari data PIC.
  if (sheet.getName() === SHEET_LOCATIONS && from[7] < 0) {
    ensureLocationAssignments_(sheet, ss.getSheetByName(SHEET_USERS) || sheet);
  }
  return 'disusun ulang';
}

function susunJikaPerlu_() {
  if (PropertiesService.getScriptProperties().getProperty('skema') !== JSON.stringify(daftarKolom_())) susunSheet();
}

/* ================= PROGRES UNIT RUMAH (bobot dari Excel RAB upah) ================= */
SCHEMA.Template_RAB = { cols: ['ID', 'Tipe', 'Proyek', 'Items', 'Aktif', 'Oleh', 'Penanda'], num: [] };
SCHEMA.Unit_Rumah = { cols: ['ID', 'Proyek', 'Nama', 'TemplateID', 'Aktif', 'Oleh'], num: [] };
SCHEMA.Progres_Unit = { cols: ['ID', 'UnitID', 'Minggu', 'Total', 'Nilai', 'Catatan', 'Oleh', 'Waktu'], num: ['Total'] };

function seedTemplate_() {
  if (readAll_('Template_RAB').length) return;
  withLock_(function () {
    if (readAll_('Template_RAB').length) return;
    appendObj_('Template_RAB', { ID: 'RAB-3672', Tipe: '36/72', Proyek: 'Residence, Nirwana', Items: JSON.stringify(normalisasi_(RAB_3672)), Aktif: 'Y', Oleh: 'sistem' });
  });
}

function normalisasi_(items) {
  if (!Array.isArray(items) || !items.length || items.length > 300) fail_('Isi RAB tidak valid (maksimal 300 pekerjaan).');
  const bersih = items.map(function (x) {
    const b = Number(x.bobot);
    if (!x.nama || !(b >= 0) || !isFinite(b)) fail_('Ada baris RAB yang tidak valid.');
    return { kelompok: String(x.kelompok || '').slice(0, 80), nama: String(x.nama).slice(0, 150), bobot: b };
  });
  const total = bersih.reduce(function (s, x) { return s + x.bobot; }, 0);
  if (!(total > 0)) fail_('Total bobot RAB nol.');
  bersih.forEach(function (x) { x.bobot = Math.round(x.bobot / total * 1e8) / 1e8; });
  return bersih;
}

function daftarProyek_() {
  const all = getLocations().map(function (l) { return String(l.namaProyek || l.namaLokasi || '').trim(); });
  return all.filter(function (p, i) { return p && all.indexOf(p) === i; });
}

function cocokProyek_(daftar, proyek) {
  return String(daftar).split('|').indexOf(proyek) >= 0;
}

// Sekali saja: penugasan lama berbasis kata kunci diubah menjadi nama proyek yang pasti.
function migrasiProyekRab_() {
  const props = PropertiesService.getScriptProperties(), all = daftarProyek_();
  if (props.getProperty('rabProyek') || !all.length) return;
  withLock_(function () {
    if (props.getProperty('rabProyek')) return;
    readAll_('Template_RAB').forEach(function (t) {
      const kunci = String(t.Proyek).split(',').map(function (k) { return k.trim().toLowerCase(); });
      t.Proyek = all.filter(function (p) { return kunci.some(function (k) { return p.toLowerCase().indexOf(k) >= 0; }); }).join('|');
      setRow_('Template_RAB', t);
    });
    props.setProperty('rabProyek', '1');
  });
}

function apiProgresData(token) {
  return guard_(token, ['manager', 'staff'], function (me) {
    seedTemplate_();
    migrasiProyekRab_();
    return {
      proyek: proyekSemua_(),
      kartu: kartu_(),
      template: readAll_('Template_RAB').map(function (t) { return { ID: t.ID, Tipe: String(t.Tipe), Proyek: String(t.Proyek), Aktif: t.Aktif, items: JSON.parse(t.Items), Penanda: String(t.Penanda || ''), Oleh: String(t.Oleh || ''), milik: milikRab_(t, me) }; }),
      unit: readAll_('Unit_Rumah').filter(function (u) { return u.Aktif === 'Y'; }),
      laporan: readAll_('Progres_Unit').map(function (l) {
        return { UnitID: l.UnitID, Minggu: String(l.Minggu), Total: Number(l.Total), nilai: JSON.parse(l.Nilai), Catatan: l.Catatan, Oleh: l.Oleh };
      })
    };
  });
}

// Pasangan proyek + tipe rumah yang tersimpan di Kartu Anggaran.
function kartu_() {
  const data = getSpreadsheet().getSheetByName(SHEET_BUDGETS).getDataRange().getValues(), hasil = {};
  data.slice(1).forEach(function (r) {
    const proyek = String(r[0] || '').trim(), tipe = String(r[1] || '').trim();
    if (proyek && tipe) hasil[proyek + '|' + tipe] = { proyek: proyek, tipe: tipe };
  });
  return Object.keys(hasil).map(function (k) { return hasil[k]; });
}
function adaDiKartu_(proyek, tipe) {
  return kartu_().some(function (k) { return k.proyek === proyek && k.tipe === tipe; });
}
function proyekSemua_() {
  const all = daftarProyek_().concat(kartu_().map(function (k) { return k.proyek; }));
  return all.filter(function (p, i) { return all.indexOf(p) === i; });
}
// RAB lama tanpa pemilik (bawaan sistem) boleh dikelola manager mana pun.
function milikRab_(t, me) {
  const oleh = String(t.Oleh || '').toLowerCase();
  return me.Role === 'manager' && (!oleh || oleh === 'sistem' || oleh === 'system' || oleh === String(me.Username).toLowerCase());
}
function rabSaya_(id, me) {
  const t = byKey_(readAll_('Template_RAB'), 'ID')[id];
  if (!t || t.Aktif !== 'Y') fail_('RAB tidak ditemukan.');
  if (!milikRab_(t, me)) fail_('Hanya manager yang mengunggah RAB ini yang boleh mengubah atau menghapusnya.');
  return t;
}
function jsonRab_(items) {
  const json = JSON.stringify(normalisasi_(items));
  if (json.length > 49000) fail_('RAB terlalu besar.');
  return json;
}

// Upload selalu membuat revisi baru; RAB sebelumnya tidak ditimpa.
function apiSaveTemplate(token, d) {
  return guard_(token, ['manager'], function (user) {
    const proyek = String(d.proyek || ''), tipe = String(d.tipe || '');
    const json = jsonRab_(d.items);
    return withLock_(function () {
      seedTemplate_();
      if (!adaDiKartu_(proyek, tipe)) fail_('Pilih proyek dan tipe yang ada di Kartu Anggaran.');
      const rev = readAll_('Template_RAB').filter(function (t) { return String(t.Tipe) === tipe && cocokProyek_(t.Proyek, proyek); }).length + 1;
      const catatan = String(d.penanda || '').trim().slice(0, 60);
      const penanda = 'Rev ' + rev + ' · ' + String(now_()).slice(0, 10) + (catatan ? ' · ' + catatan : '');
      appendObj_('Template_RAB', { ID: nextId_('Template_RAB', 'RAB-'), Tipe: tipe, Proyek: proyek, Items: json, Aktif: 'Y', Oleh: user.Username, Penanda: penanda });
    });
  });
}

function apiEditRab(token, d) {
  return guard_(token, ['manager'], function (user) {
    return withLock_(function () {
      const t = rabSaya_(d.id, user);
      const proyek = String(d.proyek || ''), tipe = String(d.tipe || '');
      const pindah = proyek !== String(t.Proyek) || tipe !== String(t.Tipe);
      const dipakai = readAll_('Unit_Rumah').some(function (u) { return u.Aktif === 'Y' && u.TemplateID === t.ID; });
      if (pindah && dipakai) fail_('RAB sudah dipakai unit, proyek dan tipenya tidak bisa diganti.');
      if (pindah && !adaDiKartu_(proyek, tipe)) fail_('Pilih proyek dan tipe yang ada di Kartu Anggaran.');
      if (d.items) {
        const json = jsonRab_(d.items);
        const nama = function (j) { return JSON.stringify(JSON.parse(j).map(function (x) { return [x.kelompok, x.nama]; })); };
        if (dipakai && nama(json) !== nama(t.Items)) fail_('RAB sudah dipakai unit dan daftar pekerjaannya berbeda. Upload sebagai revisi baru.');
        t.Items = json;
      }
      t.Proyek = proyek; t.Tipe = tipe; t.Penanda = String(d.penanda || '').trim().slice(0, 100);
      setRow_('Template_RAB', t);
    });
  });
}

// Disembunyikan, bukan dihapus dari sheet: unit lama masih membutuhkan daftar pekerjaannya.
function apiHapusRab(token, id) {
  return guard_(token, ['manager'], function (user) {
    return withLock_(function () {
      const t = rabSaya_(id, user);
      t.Aktif = 'N';
      setRow_('Template_RAB', t);
    });
  });
}

function apiAddUnit(token, d) {
  return guard_(token, ['manager'], function (user) {
    return withLock_(function () {
      const proyek = String(d.proyek || ''), t = byKey_(readAll_('Template_RAB'), 'ID')[d.template];
      if (proyekSemua_().indexOf(proyek) < 0) fail_('Pilih proyek.');
      if (!t || t.Aktif !== 'Y' || !cocokProyek_(t.Proyek, proyek)) fail_('Tipe rumah tidak berlaku untuk proyek ini.');
      const names = String(d.nama || '').split(',').map(function (n) { return n.trim().slice(0, 40); }).filter(String);
      if (!names.length) fail_('Nama unit wajib diisi.');
      const ada = readAll_('Unit_Rumah').filter(function (u) { return u.Aktif === 'Y' && u.Proyek === proyek; })
        .map(function (u) { return String(u.Nama).toLowerCase(); });
      names.forEach(function (n) {
        if (ada.indexOf(n.toLowerCase()) >= 0) fail_('Unit ' + n + ' sudah ada di proyek ini.');
        ada.push(n.toLowerCase());
      });
      names.forEach(function (n) {
        appendObj_('Unit_Rumah', { ID: nextId_('Unit_Rumah', 'UN-'), Proyek: proyek, Nama: n, TemplateID: t.ID, Aktif: 'Y', Oleh: user.Username });
      });
    });
  });
}

function apiHapusUnit(token, id) {
  return guard_(token, ['manager'], function () {
    return withLock_(function () {
      const u = byKey_(readAll_('Unit_Rumah'), 'ID')[id];
      if (!u) fail_('Unit tidak ditemukan.');
      u.Aktif = 'N';
      setRow_('Unit_Rumah', u);
    });
  });
}

// Satu laporan per unit per minggu (Senin). Menyimpan lagi di minggu yang sama akan memperbaruinya.
function apiSaveProgresUnit(token, d) {
  return guard_(token, ['staff'], function (user) {
    return withLock_(function () {
      const u = byKey_(readAll_('Unit_Rumah'), 'ID')[d.unit];
      if (!u || u.Aktif !== 'Y') fail_('Unit tidak ditemukan.');
      const items = JSON.parse(byKey_(readAll_('Template_RAB'), 'ID')[u.TemplateID].Items);
      if (!/^\d{4}-\d{2}-\d{2}$/.test(d.tanggal) || d.tanggal > today_()) fail_('Tanggal tidak valid.');
      if (!Array.isArray(d.nilai) || d.nilai.length !== items.length ||
          d.nilai.some(function (v) { return !(v >= 0 && v <= 100); })) fail_('Persentase harus antara 0 dan 100.');
      const day = new Date(d.tanggal + 'T00:00:00Z');
      day.setUTCDate(day.getUTCDate() - (day.getUTCDay() + 6) % 7);
      const minggu = day.toISOString().slice(0, 10);
      const total = Math.round(items.reduce(function (s, x, i) { return s + x.bobot * d.nilai[i]; }, 0) * 100) / 100;
      const lama = readAll_('Progres_Unit').filter(function (l) { return l.UnitID === u.ID && String(l.Minggu) === minggu; })[0];
      const row = { ID: lama ? lama.ID : nextId_('Progres_Unit', 'PU-'), UnitID: u.ID, Minggu: minggu, Total: total,
        Nilai: JSON.stringify(d.nilai), Catatan: String(d.catatan || '').slice(0, 500), Oleh: user.Username, Waktu: now_() };
      if (lama) setRow_('Progres_Unit', Object.assign(lama, row)); else appendObj_('Progres_Unit', row);
    });
  });
}

// Isi awal tipe 36/72, dibaca dari RAB upah.
const RAB_3672 = [{"kelompok":"PEK. PERSIAPAN","nama":"Bowplank 36m2","bobot":200000},
{"kelompok":"PEK. TANAH DAN PONDASI","nama":"Galian","bobot":864500},
{"kelompok":"PEK. TANAH DAN PONDASI","nama":"Pasangan batu belah 1:5","bobot":0},
{"kelompok":"PEK. BETON","nama":"Sloof (15/20) cm - Besi beton","bobot":236190},
{"kelompok":"PEK. BETON","nama":"Sloof (15/20) cm - Bekisting sloof","bobot":236550},
{"kelompok":"PEK. BETON","nama":"Sloof (15/20) cm - Beton sitemix K-200","bobot":59000},
{"kelompok":"PEK. BETON","nama":"Kolom (15/15) cm - Besi beton","bobot":193250},
{"kelompok":"PEK. BETON","nama":"Kolom (15/15) cm - Bekisting kolom","bobot":233100},
{"kelompok":"PEK. BETON","nama":"Kolom (15/15) cm - Beton sitemix K-200","bobot":58500},
{"kelompok":"PEK. BETON","nama":"Kolom (15/10) cm ampig - Besi beton","bobot":23920},
{"kelompok":"PEK. BETON","nama":"Kolom (15/10) cm ampig - Bekisting kolom","bobot":23700},
{"kelompok":"PEK. BETON","nama":"Kolom (15/10) cm ampig - Beton sitemix K-200","bobot":6000},
{"kelompok":"PEK. BETON","nama":"Balok (15/20) cm - Besi beton","bobot":157460},
{"kelompok":"PEK. BETON","nama":"Balok (15/20) cm - Bekisting balok","bobot":236550},
{"kelompok":"PEK. BETON","nama":"Balok (15/20) cm - Beton sitemix K-200","bobot":59000},
{"kelompok":"PEK. BETON","nama":"Balok (15/10) cm - Besi beton","bobot":98300},
{"kelompok":"PEK. BETON","nama":"Balok (15/10) cm - Bekisting balok","bobot":85050},
{"kelompok":"PEK. BETON","nama":"Balok (15/10) cm - Beton sitemix K-200","bobot":21500},
{"kelompok":"PEK. BETON","nama":"Balok (15/10) cm Lintel - Besi beton","bobot":15630},
{"kelompok":"PEK. BETON","nama":"Balok (15/10) cm Lintel - Bekisting balok","bobot":21900},
{"kelompok":"PEK. BETON","nama":"Balok (15/10) cm Lintel - Beton sitemix K-200","bobot":5500},
{"kelompok":"PEK. BETON","nama":"Pelat Dak/ Topi Bangunan T.10 cm - Besi beton","bobot":56850},
{"kelompok":"PEK. BETON","nama":"Pelat Dak/ Topi Bangunan T.10 cm - Bekisting balok","bobot":166050},
{"kelompok":"PEK. BETON","nama":"Pelat Dak/ Topi Bangunan T.10 cm - Beton sitemix K-200","bobot":54000},
{"kelompok":"PEK. PASANGAN DINDING","nama":"Bata Merah 1:5 (Badan)","bobot":3624499.9999999995},
{"kelompok":"PEK. PASANGAN DINDING","nama":"Bata Merah 1:5 (Ampig)","bobot":634500},
{"kelompok":"PEK. PASANGAN DINDING","nama":"Roster beton","bobot":30000},
{"kelompok":"PEK. PASANGAN DINDING","nama":"Plesteran dinding 1:5","bobot":3506250},
{"kelompok":"PEK. PASANGAN DINDING","nama":"Acian","bobot":0},
{"kelompok":"PEK. PASANGAN DINDING","nama":"Glassblock","bobot":10000},
{"kelompok":"PEK. ATAP","nama":"Rangka atap baja ringan C-75 tebal 1mm","bobot":1287500},
{"kelompok":"PEK. ATAP","nama":"Reng Baja Ringan","bobot":0},
{"kelompok":"PEK. ATAP","nama":"Lisplank GRC","bobot":277500},
{"kelompok":"PEK. ATAP","nama":"Nok Genteng Beton","bobot":798250},
{"kelompok":"PEK. ATAP","nama":"Genteng Beton","bobot":0},
{"kelompok":"PEK. PLAFOND","nama":"Pemasangan Rangka Hollow","bobot":637500},
{"kelompok":"PEK. PLAFOND","nama":"Pemasangan Gypsum board","bobot":0},
{"kelompok":"PEK. LANTAI","nama":"Pemasangan 1 m2 lantai ubin warna ukuran 40 cm x 40 cm","bobot":894825},
{"kelompok":"PEK. LANTAI","nama":"Pemasangan 1 m2 lantai ubin warna ukuran 20 cm x 20 cm","bobot":54675},
{"kelompok":"PEK. LANTAI","nama":"pelat deker","bobot":150000},
{"kelompok":"PEK. LANTAI","nama":"Lantai Carport rabat beton","bobot":200000},
{"kelompok":"PEK. PENGECATAN","nama":"Cat dinding","bobot":584382.5},
{"kelompok":"PEK. PENGECATAN","nama":"Cat Plafond","bobot":106250},
{"kelompok":"PEK. SANITAIR","nama":"Pas. Pipa PVC Ø 3/4 \" Air Bersih 19.57m1","bobot":500000},
{"kelompok":"PEK. SANITAIR","nama":"Pas. Pipa PVC Ø 3\" Air Bekas 9.27 m1","bobot":0},
{"kelompok":"PEK. SANITAIR","nama":"Pas. Pipa PVC Ø 4\" Air Kotor 7.47 m1","bobot":0},
{"kelompok":"PEK. SANITAIR","nama":"Pas. Closet Jongkok 1 buah","bobot":0},
{"kelompok":"PEK. SANITAIR","nama":"Pas. Kran Air 2 buah","bobot":0},
{"kelompok":"PEK. SANITAIR","nama":"Pas. Floor Drain 1 buah","bobot":0},
{"kelompok":"PEK. SANITAIR","nama":"pintu wc","bobot":100000},
{"kelompok":"PEK. SANITAIR","nama":"septicktank","bobot":200000},
{"kelompok":"PEK. PEMBERSIHAN","nama":"Pembersihan unit","bobot":21367.5}];
