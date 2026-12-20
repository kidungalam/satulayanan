/** @NotOnlyCurrentDoc */
const DB_ID = SpreadsheetApp.getActiveSpreadsheet().getId();

const CACHE_TTL = 21600; // 6 jam — batas maksimum CacheService

function getCache_(key) {
  try {
    const cached = CacheService.getScriptCache().get(key);
    return cached ? JSON.parse(cached) : null;
  } catch (e) {
    return null; // Jika cache gagal dibaca, anggap saja tidak ada — tetap ambil dari sheet
  }
}

function setCache_(key, value, ttl) {
  try {
    const json = JSON.stringify(value);
    if (json.length < 100000) { // CacheService punya batas ~100KB per key
      CacheService.getScriptCache().put(key, json, ttl || CACHE_TTL);
    }
  } catch (e) {
    // Gagal simpan cache bukan error fatal — aplikasi tetap jalan tanpa cache
  }
}

function clearCache_(key) {
  try { CacheService.getScriptCache().remove(key); } catch (e) {}
}


// ==========================================
// 0. KEAMANAN & INFRASTRUKTUR (FASE 1)
//    Sesi token server-side, otorisasi per fungsi, lock, hashing, helper baris/Drive.
//    Catatan: fungsi berakhiran "_" bersifat PRIVAT di Apps Script (tidak bisa dipanggil dari browser).
// ==========================================
const SESSION_TTL_ = 21600;        // detik; 6 jam = batas maksimum CacheService (sliding: diperpanjang tiap request)
const MIN_PASSWORD_LENGTH_ = 8;    // panjang minimum password baru
const PESAN_LOGIN_GAGAL_ = 'ID Login/email atau password tidak cocok.';
const MAX_LOGIN_FAIL_ = 5;         // percobaan gagal sebelum diblokir sementara
const LOGIN_LOCK_SECONDS_ = 900;   // 15 menit
const VALID_ROLES_ = ['Superadmin', 'Admin', 'User', 'Viewer'];
// Superadmin = Admin + hak khusus (kelola akun Admin/Superadmin, simpan Pengaturan, lihat Log Sistem).
function isAdm_(role) { return role === 'Admin' || role === 'Superadmin'; }
function adaSuperadminAktif_() {
  const sh = getSheetOrNull_('Users');
  if (!sh || sh.getLastRow() < 2) return false;
  return sh.getDataRange().getValues().slice(1).some(function (r) {
    return String(r[COL.USERS.ROLE]).trim() === 'Superadmin' && String(r[COL.USERS.STATUS] || 'Aktif').trim() === 'Aktif';
  });
}
// Sebelum ada Superadmin aktif, Admin diperlakukan sebagai Superadmin agar dapat membuat Superadmin pertama.
function isSuper_(user) {
  if (!user) return false;
  if (user.role === 'Superadmin') return true;
  return isAdm_(user.role) && !adaSuperadminAktif_();
}
var LEWATI_WAJIB_GANTI_ = false;   // true hanya saat gantiPasswordWajib memanggil requireAuth_
var CURRENT_USER_ = null;          // diisi requireAuth_() pada setiap eksekusi

// ---------- Sesi ----------
function createSession_(user) {
  const token = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  const payload = { email: user.email, nama: user.nama, role: user.role, menuAccess: user.menuAccess, wajibGanti: user.wajibGanti === true, iat: Date.now() };
  CacheService.getScriptCache().put('sess_' + token, JSON.stringify(payload), SESSION_TTL_);
  return token;
}

function requireAuth_(token) {
  if (!token || typeof token !== 'string' || token.length < 40) {
    throw new Error('SESI_BERAKHIR: Silakan login ulang.');
  }
  const cache = CacheService.getScriptCache();
  const raw = cache.get('sess_' + token);
  if (!raw) throw new Error('SESI_BERAKHIR: Sesi Anda telah berakhir. Silakan login ulang.');
  let user;
  try { user = JSON.parse(raw); } catch (e) { throw new Error('SESI_BERAKHIR: Sesi tidak valid.'); }
  const revokedAt = cache.get('revoked_' + String(user.email).toLowerCase());
  if (revokedAt && Number(revokedAt) >= Number(user.iat)) {
    cache.remove('sess_' + token);
    throw new Error('SESI_BERAKHIR: Hak akses akun Anda berubah. Silakan login ulang.');
  }
  if (user.wajibGanti === true && !LEWATI_WAJIB_GANTI_) throw new Error('WAJIB_GANTI: Anda harus mengganti password sementara terlebih dahulu.');
  cache.put('sess_' + token, raw, SESSION_TTL_);   // perpanjang sesi (sliding)
  CURRENT_USER_ = user;
  return user;
}

function revokeUserSessions_(email) {
  try { CacheService.getScriptCache().put('revoked_' + String(email).toLowerCase(), String(Date.now()), SESSION_TTL_); } catch (e) {}
}

// Menu yang hanya boleh dipakai Superadmin. Untuk role Admin, menu ini diabaikan walau tercentang.
const MENU_KHUSUS_SUPER_ = ['settings', 'log-sistem', 'manajemen-db', 'otomasi', 'integritas', 'layanan-kelola', 'layanan-legal-kelola'];
function hasMenu_(user, menus) {
  if (isSuper_(user)) return true;   // Superadmin (atau Admin bila belum ada Superadmin aktif) lolos semua
  const allowed = String(user.menuAccess || '').split(',').map(function (s) { return s.trim(); });
  const admin = user.role === 'Admin';
  return menus.some(function (m) { return allowed.indexOf(m) !== -1 && !(admin && MENU_KHUSUS_SUPER_.indexOf(m) !== -1); });
}
function requireMenu_(token, menus) {
  const u = requireAuth_(token);
  if (!hasMenu_(u, menus)) throw new Error('AKSES_DITOLAK: Anda tidak memiliki akses ke fitur ini.');
  return u;
}
function requireWrite_(token, menus) {
  const u = requireMenu_(token, menus);
  if (u.role === 'Viewer') throw new Error('AKSES_DITOLAK: Role Viewer hanya dapat melihat data.');
  return u;
}
function requireAdmin_(token) {
  const u = requireAuth_(token);
  if (!isAdm_(u.role)) throw new Error('AKSES_DITOLAK: Fitur ini khusus Admin.');
  return u;
}
const MENU_ADMIN_DEFAULT_ = 'dashboard,layanan-beranda,layanan-tiket,layanan-antrean,layanan-legal-antrean,layanan-laporan,input-form,generate-berkas,kalender-reminder,laporan-export,notulen,st-input,st-generate,st-ttd,st-monitoring,laporan-st,st-panitia-input,st-panitia-list,nomor-surat,ruang,ruang-kelola,aset-antrean,aset-kelola,ekspedisi,kelompok,kelompok-kelola,riwayat-pegawai,manajemen-user,pengumuman';
// Sekali jalan: admin lama (yang dulu otomatis mengakses semua menu) diberi menu penuh non-khusus-superadmin agar tidak terkunci.
function migrasiMenuAdmin_() {
  try {
    const p = PropertiesService.getScriptProperties();
    if (p.getProperty('MIGRASI_MENU_ADMIN') === '1') return;
    const sh = getSheetOrNull_('Users'); if (!sh || sh.getLastRow() < 2) return;
    const data = sh.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][COL.USERS.ROLE]).trim() !== 'Admin') continue;
      sh.getRange(i + 1, COL.USERS.MENU + 1).setValue(MENU_ADMIN_DEFAULT_);
      revokeUserSessions_(data[i][COL.USERS.EMAIL]);
    }
    p.setProperty('MIGRASI_MENU_ADMIN', '1');
    bumpDataVersion_();
  } catch (e) { logError_('migrasiMenuAdmin', e); }
}
function requireAdminMenu_(token, menu) {
  const u = requireAdmin_(token);
  if (!hasMenu_(u, [menu])) throw new Error('AKSES_DITOLAK: Anda tidak memiliki akses ke fitur ini.');
  return u;
}
function requireSuper_(token) {
  const u = requireAuth_(token);
  if (!isSuper_(u)) throw new Error('AKSES_DITOLAK: Fitur ini khusus Superadmin.');
  return u;
}

// ---------- Lock & helper baris ----------
var LOCK_WAIT_MS_ = 0;   // lamanya menunggu kunci pada eksekusi ini (dicatat ke Log_Aktivitas untuk diagnosa lambat)
function runLocked_(fn) {
  const lock = LockService.getScriptLock();
  const t0 = Date.now();
  const dapat = lock.tryLock(20000);
  LOCK_WAIT_MS_ = Date.now() - t0;
  if (!dapat) return { success: false, message: 'Server sedang sibuk (ada proses lain yang sedang menulis data). Silakan coba lagi sebentar.' };
  try { return fn(); } finally { bumpDataVersion_(); try { lock.releaseLock(); } catch (e) {} }
}

function getSheet_(name) {
  const sh = getSheetOrNull_(name);
  if (!sh) throw new Error("Sheet '" + name + "' tidak ditemukan.");
  return sh;
}

// cari nomor baris (1-based) berdasarkan nilai di kolom `col` (default A); hanya membaca satu kolom
function findRowById_(sheet, id, col, ci) {
  const last = sheet.getLastRow();
  if (last < 2) return -1;
  const vals = sheet.getRange(2, col || 1, last - 1, 1).getValues();
  const want = ci ? String(id).trim().toLowerCase() : String(id);
  for (let i = 0; i < vals.length; i++) {
    const v = ci ? String(vals[i][0]).trim().toLowerCase() : String(vals[i][0]);
    if (v === want) return i + 2;
  }
  return -1;
}

// tulis beberapa sel pada baris dengan ID tertentu; baris dicari ULANG di dalam lock (aman dari pergeseran baris)
function updateCellsById_(sheetName, id, colValueMap, ci) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('Server sedang sibuk, coba lagi sebentar.');
  try {
    const sheet = getSheet_(sheetName);
    const row = findRowById_(sheet, id, 1, ci);
    if (row === -1) return false;
    const maksKol = Math.max.apply(null, Object.keys(colValueMap).map(Number));
    if (sheet.getMaxColumns() < maksKol) sheet.insertColumnsAfter(sheet.getMaxColumns(), maksKol - sheet.getMaxColumns());   // kolom baru di ujung sheet
    Object.keys(colValueMap).forEach(function (c) { sheet.getRange(row, Number(c)).setValue(colValueMap[c]); });
    bumpDataVersion_();
    return true;
  } finally { try { lock.releaseLock(); } catch (e) {} }
}
function updateCellById_(sheetName, id, col, value, ci) {
  const m = {}; m[col] = value;
  return updateCellsById_(sheetName, id, m, ci);
}

// ---------- Sanitasi ----------
function escapeHtml_(s) {
  return String(s === null || s === undefined ? '' : s)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}

// ---------- Password ----------
function getPepper_() {
  const props = PropertiesService.getScriptProperties();
  let p = props.getProperty('PASSWORD_PEPPER');
  if (!p) {
    p = Utilities.getUuid() + Utilities.getUuid();
    props.setProperty('PASSWORD_PEPPER', p);
  }
  return p;
}
function legacySha256_(password) {
  const raw = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, password, Utilities.Charset.UTF_8);
  return raw.map(function (b) { var v = (b < 0 ? b + 256 : b).toString(16); return v.length === 1 ? '0' + v : v; }).join('');
}
function isLegacySha256_(str) { return typeof str === 'string' && /^[a-f0-9]{64}$/i.test(str); }
// format baru: v2$<salt>$<base64 HMAC-SHA256(salt:password, pepper)>
function hashPasswordV2_(password, salt) {
  salt = salt || Utilities.getUuid().replace(/-/g, '');
  const sig = Utilities.computeHmacSha256Signature(salt + ':' + String(password), getPepper_());
  return 'v2$' + salt + '$' + Utilities.base64Encode(sig);
}
function safeEqual_(a, b) {
  a = String(a); b = String(b);
  if (a.length !== b.length) return false;
  var r = 0;
  for (var i = 0; i < a.length; i++) r |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return r === 0;
}
// -> { ok, upgrade } ; upgrade=true bila tersimpan masih plaintext / SHA-256 lama
function verifyPassword_(plain, stored) {
  stored = String(stored || '').trim();
  plain = String(plain);
  if (stored.indexOf('v2$') === 0) {
    const parts = stored.split('$');
    if (parts.length !== 3) return { ok: false, upgrade: false };
    return { ok: safeEqual_(hashPasswordV2_(plain, parts[1]), stored), upgrade: false };
  }
  if (isLegacySha256_(stored)) return { ok: safeEqual_(legacySha256_(plain).toLowerCase(), stored.toLowerCase()), upgrade: true };
  return { ok: stored !== '' && safeEqual_(stored, plain), upgrade: true };   // plaintext lama
}

// ---------- Pembatasan percobaan login ----------
function loginFailKey_(email) { return 'loginfail_' + String(email).trim().toLowerCase(); }
function isLoginBlocked_(email) {
  return (Number(CacheService.getScriptCache().get(loginFailKey_(email))) || 0) >= MAX_LOGIN_FAIL_;
}
function recordLoginFail_(email) {
  const c = CacheService.getScriptCache(), k = loginFailKey_(email);
  c.put(k, String((Number(c.get(k)) || 0) + 1), LOGIN_LOCK_SECONDS_);
}
function loginGagal_(email) {      // catat kegagalan & beri tahu sisa percobaan (sama untuk akun ada maupun tidak -> tidak membocorkan keberadaan akun)
  recordLoginFail_(email);
  const sisa = Math.max(0, MAX_LOGIN_FAIL_ - (Number(CacheService.getScriptCache().get(loginFailKey_(email))) || 0));
  return { success: false, gagal: true, sisa: sisa, message: sisa > 0 ? PESAN_LOGIN_GAGAL_ + ' Sisa percobaan: ' + sisa + '.' : 'Terlalu banyak percobaan gagal. Akun dikunci sementara, coba lagi dalam ' + Math.round(LOGIN_LOCK_SECONDS_ / 60) + ' menit.' };
}
function clearLoginFail_(email) { CacheService.getScriptCache().remove(loginFailKey_(email)); }

function logLogin_(email, nama, role, status) {
  try {
    const sh = getSheetOrNull_('Log_Login');
    if (sh) sh.appendRow([Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss'), email, nama || '', role || '', status || '']);
  } catch (e) {}
}

// ---------- Status Surat Tugas ----------
function normStatusST_(v) {
  const s = (v === null || v === undefined) ? '' : String(v).trim();
  if (!s) return 'Direncanakan';
  if (s.toLowerCase() === 'selesai') return 'Terlaksana';   // data lama
  return s;
}

// ---------- Berbagi dokumen Drive ----------
// Pengaturan "Berbagi_Dokumen": LINK (bawaan; siapa pun dengan tautan dapat melihat) atau TERBATAS (privat; hanya
// pembuat dokumen, penerima email, dan daftar "Berbagi_Email_Tambahan" yang diberi akses lihat).
function getSharingConfig_() {
  try {
    const s = getSettings_().data || {};
    const extra = String(s.berbagiTambahan || '').split(/[,;\s]+/).filter(function (e) { return e.indexOf('@') !== -1; });
    return { mode: String(s.berbagi || 'LINK').toUpperCase() === 'TERBATAS' ? 'TERBATAS' : 'LINK', extra: extra };
  } catch (e) { return { mode: 'LINK', extra: [] }; }
}
function getSharingMode_() { return getSharingConfig_().mode; }
function applySharing_(file) {
  try {
    const cfg = getSharingConfig_();
    if (cfg.mode === 'TERBATAS') {
      const viewers = cfg.extra.slice();
      const u = CURRENT_USER_ && CURRENT_USER_.email;
      if (u && String(u).indexOf('@') !== -1) viewers.push(u);
      viewers.forEach(function (v) { try { file.addViewer(v); } catch (e) {} });
    } else {
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    }
  } catch (e) {}
}
function extractDriveId_(url) {
  const m = String(url || '').match(/[-\w]{25,}/);
  return m ? m[0] : '';
}
function grantViewerByUrl_(url, email) {
  if (getSharingMode_() !== 'TERBATAS') return;
  try { const id = extractDriveId_(url); if (id) DriveApp.getFileById(id).addViewer(email); } catch (e) {}
}
function trashDriveFileByUrl_(url, keepId) {
  try { const id = extractDriveId_(url); if (id && id !== keepId) DriveApp.getFileById(id).setTrashed(true); } catch (e) {}
}

// Fungsi bantu otorisasi (paksaIzin*, pancingIzin*, dst.) hanya boleh dijalankan pemilik script dari editor,
// bukan lewat google.script.run oleh pengunjung web app.
function assertOwnerRun_() {
  var ok = false;
  try {
    var a = Session.getActiveUser().getEmail(), e = Session.getEffectiveUser().getEmail();
    ok = !!e && a === e;
  } catch (x) { ok = false; }
  if (!ok) throw new Error('Fungsi ini hanya dapat dijalankan oleh pemilik script dari editor Apps Script.');
}

// ==========================================
// 0b. FASE 2: peta kolom, akses sheet, cache daftar, log, tanggal, kontak, kalender
// ==========================================

// ---------- Peta kolom (indeks 0-based; kolom sheet = indeks + 1). Ubah urutan kolom HANYA di sini. ----------
const COL = {
  RG: { KODE: 0, NAMA: 1, GEDUNG: 2, KAP: 3, FAS: 4, STATUS: 5, ALIAS: 6, KET: 7 },
  KP: { ID: 0, NAMA: 1, JENIS: 2, PEMILIK: 3, EMAIL: 4, NAMA_ANGGOTA: 5, KET: 6, STATUS: 7, DIBUAT: 8, DIPERBARUI: 9, TUGAS: 10 },
  PR: { ID: 0, RUANG: 1, TANGGAL: 2, MULAI: 3, SELESAI: 4, KEPERLUAN: 5, PEMESAN: 6, EMAIL: 7, JUMLAH: 8, STATUS: 9, ALASAN: 10, OLEH: 11, WAKTU: 12, DIPERBARUI: 13 },
  NS: { ID: 0, JENIS: 1, NOMOR: 2, TAHUN: 3, URUT: 4, TANGGAL: 5, TUJUAN: 6, KET: 7, PEMINTA: 8, STATUS: 9, URL: 10, NAMA_FILE: 11, ALASAN: 12, DIBUAT_OLEH: 13, DIBUAT_WAKTU: 14, DIPERBARUI: 15, KEG_JENIS: 16, KEG_NAMA: 17, KEG_TGL: 18, KEG_MULAI: 19, KEG_SELESAI: 20 },
  RAPAT: { ID: 0, NAMA: 1, TANGGAL: 2, TIPE: 3, LOKASI: 4, PENGUNDANG: 5, PESERTA_NAMA: 6, PESERTA_EMAIL: 7, STATUS: 8, UNUSED: 9, URL_LENGKAP: 10, URL_HADIR: 11, TIMESTAMP: 12, EVENT_ID: 13, STATUS_PENGINGAT: 14, STATUS_EMAIL: 15, NOMOR_SURAT: 16, NAMA_PEJABAT: 17, JABATAN_PEJABAT: 18, TANGGAL_SURAT: 19, EMAIL_PENGUNDANG: 20, PENGINGAT_H1: 21, DURASI: 22, BERKAS_LAIN: 23, ID_NS: 24, SUMBER_SURAT: 25 },
  ST: { ID: 0, NOMOR: 1, TGL_SURAT: 2, JUDUL: 3, TGL_MULAI: 4, TGL_SELESAI: 5, PENYELENGGARA: 6, TEMPAT: 7, PEMINTA_NAMA: 8, PEMINTA_EMAIL: 9, PESERTA_NAMA: 10, PESERTA_EMAIL: 11, JML_PESERTA: 12, JENIS_TEMPLATE: 13, URL_FLYER: 14, URL_DOCS: 15, URL_PDF: 16, STATUS: 17, STATUS_EMAIL: 18, STATUS_REMINDER: 19, URL_BUKTI: 20, TIMESTAMP: 21, PESERTA_NIK: 22, PERAN: 23, PEJABAT_NIK: 24, PEJABAT_NAMA: 25, PEJABAT_JABATAN: 26, BAHASA: 27, TAGIH_TERAKHIR: 28, TAGIH_JUMLAH: 29, JAM_MULAI: 30, JAM_SELESAI: 31, ZONA: 32, VERSI: 33 },
  LP: { ID: 0, ST: 1, EMAIL: 2, NAMA: 3, JENIS: 4, DESKRIPSI: 5, FOTO: 6, DOK: 7, STATUS: 8, DIBUAT: 9, DIKIRIM: 10 },
  STP: { ID: 0, NOMOR: 1, TGL_SURAT: 2, JUDUL: 3, TGL_MULAI: 4, TGL_SELESAI: 5, TEMPAT: 6, PEJABAT_NIK: 7, PEJABAT_NAMA: 8, PEJABAT_JABATAN: 9, PESERTA_NAMA: 10, PESERTA_NIK: 11, PESERTA_TUGAS: 12, JML_PESERTA: 13, URL_DOCS: 14, URL_PDF: 15, STATUS: 16, TIMESTAMP: 17, BAHASA: 18 },
  NOTULEN: { ID: 0, ID_RAPAT: 1, JUDUL: 2, TANGGAL: 3, ISI: 4, DIBUAT_OLEH: 5, TIMESTAMP: 6, STATUS: 7, KEYWORD: 8, URL_DOCS: 9, URL_PDF: 10 },
  USERS: { EMAIL: 0, NAMA: 1, HP: 2, ROLE: 3, PASSWORD: 4, FOTO: 5, MENU: 6, STATUS: 7, TIMESTAMP: 8, KATEGORI: 9, ID: 10, WAJIB: 11, KONTAK: 12, PRODI: 13, PRODI2: 14, KLAIM: 15 },
  PEGAWAI: { NAMA: 0, EMAIL: 1, NIK: 2, KETERANGAN: 3, TELPON: 4, TIMESTAMP: 5 },
  PEJABAT: { JABATAN: 0, NAMA: 1, EMAIL: 2, NIK: 3, TIMESTAMP: 4, TTD: 5 }
};

// ---------- Handle spreadsheet/sheet dibuat sekali per eksekusi (bukan 60x openById) ----------
var EXEC_SS_ = null;
var EXEC_SHEETS_ = {};
function resetExecutionCache_() { EXEC_SS_ = null; EXEC_SHEETS_ = {}; CURRENT_USER_ = null; }
function getSpreadsheet_() {
  if (!EXEC_SS_) EXEC_SS_ = SpreadsheetApp.openById(DB_ID);
  return EXEC_SS_;
}
// Baca isi sheet tanpa baris kosong di ujung: getDataRange() dapat membengkak (ratusan ribu baris) bila ada sel sisa jauh di bawah,
// sehingga pembacaan melewati batas waktu (DEADLINE_EXCEEDED). Di sini panjang ditentukan dari kolom A, lalu hanya area itu yang dibaca.
function bacaSemua_(sheet) {
  const lr = sheet.getLastRow(), lc = sheet.getLastColumn();
  if (lr < 1 || lc < 1) return [];
  let n = lr;
  if (lr > 200) {
    const a = sheet.getRange(1, 1, lr, 1).getValues();
    while (n > 1 && String(a[n - 1][0]).trim() === '') n--;
  }
  return sheet.getRange(1, 1, n, lc).getValues();
}
// Jalankan manual dari editor Apps Script untuk melihat ukuran tiap sheet dan waktu bacanya (hasil di Log eksekusi).
function diagnosaPenyimpanan() {
  const ss = getSpreadsheet_(), baris = [];
  let total = 0;
  ss.getSheets().forEach(function (sh) {
    const t0 = Date.now();
    const mr = sh.getMaxRows(), mc = sh.getMaxColumns(), lr = sh.getLastRow(), lc = sh.getLastColumn();
    total += mr * mc;
    baris.push({ nama: sh.getName(), lastRow: lr, lastCol: lc, maxRows: mr, maxCols: mc, sel: mr * mc });
  });
  baris.sort(function (a, b) { return b.sel - a.sel; });
  baris.forEach(function (b) { Logger.log(b.nama + ' | baris terisi ' + b.lastRow + ' | kolom terisi ' + b.lastCol + ' | ukuran total ' + b.maxRows + ' x ' + b.maxCols + ' = ' + b.sel + ' sel'); });
  Logger.log('TOTAL sel: ' + total + ' (batas Google: 10.000.000)');
  ['Rapat', 'Log_Aktivitas', 'Log_Error', 'Log_Login', 'Surat_Tugas'].forEach(function (n) {
    const sh = ss.getSheetByName(n); if (!sh) return;
    const t0 = Date.now(); const d = bacaSemua_(sh);
    Logger.log('Waktu baca ' + n + ': ' + (Date.now() - t0) + ' ms (' + d.length + ' baris)');
  });
}
function getSheetOrNull_(name) {
  if (EXEC_SHEETS_[name]) return EXEC_SHEETS_[name];
  const sh = getSpreadsheet_().getSheetByName(name);
  if (sh) EXEC_SHEETS_[name] = sh;
  return sh;
}

// ---------- Cache daftar data (berversi; otomatis kedaluwarsa tiap penulisan lewat aplikasi) ----------
const LIST_CACHE_TTL_ = 300;     // detik. Perubahan manual langsung di Spreadsheet tampil paling lambat setelah ini.
const LIST_CACHE_CHUNK_ = 30000; // karakter per potongan (batas CacheService 100 KB per kunci, aman utk karakter multibyte)

function dataVersion_() {
  try { return CacheService.getScriptCache().get('dataver') || '1'; } catch (e) { return '1'; }
}
function bumpDataVersion_() {
  // token unik (bukan hanya waktu): dua penulisan di milidetik yang sama tetap menghasilkan versi berbeda
  try { CacheService.getScriptCache().put('dataver', Date.now().toString(36) + Utilities.getUuid().slice(0, 8), 21600); } catch (e) {}
}
var ERR_COUNT_ = 0;   // bertambah tiap logError_ ; hasil yang dibangun saat ada error TIDAK boleh disimpan di cache
function cachedList_(name, builder) {
  const cache = CacheService.getScriptCache();
  const base = 'lst_' + name + '_' + dataVersion_();
  try {
    const n = Number(cache.get(base + '_n'));
    if (n > 0) {
      const keys = [];
      for (let i = 0; i < n; i++) keys.push(base + '_' + i);
      const got = cache.getAll(keys);
      let json = '', ok = true;
      for (let i = 0; i < n; i++) { const p = got[base + '_' + i]; if (p === null || p === undefined) { ok = false; break; } json += p; }
      if (ok) return JSON.parse(json);
    }
  } catch (e) {}
  const errBefore = ERR_COUNT_;
  const result = builder();
  try {
    if (ERR_COUNT_ === errBefore && !(result && result.success === false)) {
      const json = JSON.stringify(result);
      const parts = [];
      for (let i = 0; i < json.length; i += LIST_CACHE_CHUNK_) parts.push(json.substring(i, i + LIST_CACHE_CHUNK_));
      if (parts.length > 0 && parts.length <= 60) {
        const obj = {};
        parts.forEach(function (p, i) { obj[base + '_' + i] = p; });
        obj[base + '_n'] = String(parts.length);
        cache.putAll(obj, LIST_CACHE_TTL_);
      }
    }
  } catch (e) {}
  return result;
}
function bersihkanCacheData_() {
  bumpDataVersion_();
  ['cache_pegawai', 'cache_pejabat', 'cache_settings', 'cache_pegawai_kode'].forEach(function (k) { clearCache_(k); });
  return { success: true, message: 'Cache data dibersihkan. Data akan dibaca ulang dari Spreadsheet.' };
}

// ---------- Log aktivitas & error ----------
function appendLog_(sheetName, headers, row, maxRows) {
  let sh = getSheetOrNull_(sheetName);
  if (!sh) {
    sh = getSpreadsheet_().insertSheet(sheetName);
    sh.appendRow(headers);
    EXEC_SHEETS_[sheetName] = sh;
  }
  sh.appendRow(row);
  if (sh.getLastRow() > maxRows + 500) sh.deleteRows(2, 500);   // buang 500 baris terlama
}
function nowStr_() { return Utilities.formatDate(nowDate_(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss'); }

function logError_(fnName, err) {
  ERR_COUNT_++;
  try {
    const u = CURRENT_USER_ || {};
    const msg = (err && err.message) ? err.message : String(err);
    const stack = (err && err.stack) ? String(err.stack).slice(0, 500) : '';
    appendLog_('Log_Error', ['Waktu', 'Email', 'Fungsi', 'Pesan', 'Detail'], [nowStr_(), u.email || '', fnName, String(msg).slice(0, 300), stack], 2000);
  } catch (e) {}
}

function summarizeArgs_(args) {
  const keys = ['id', 'idNotulen', 'idRapat', 'edit_id', 'editEmail', 'email', 'nama', 'nama_rapat', 'judul', 'nomor', 'nomor_surat', 'id_ns', 'status', 'role'];
  return args.map(function (a) {
    if (a === null || a === undefined) return '';
    if (typeof a === 'object') {
      const o = {};
      keys.forEach(function (k) { if (a[k] !== undefined && a[k] !== '') o[k] = String(a[k]).slice(0, 60); });   // sengaja tanpa password/berkas
      return JSON.stringify(o);
    }
    return String(a).slice(0, 80);
  }).join(' | ').slice(0, 300);
}
function logAktivitas_(user, action, args, result, durasiMs) {
  try {
    const hasil = (result && result.success === true) ? 'OK' : ('GAGAL: ' + String((result && result.message) || '').slice(0, 100));
    appendLog_('Log_Aktivitas', ['Waktu', 'Email', 'Nama', 'Role', 'Aksi', 'Target', 'Hasil'],
      [nowStr_(), user.email || '', user.nama || '', user.role || '', action, summarizeArgs_(args), hasil, durasiMs === undefined ? '' : durasiMs, LOCK_WAIT_MS_ || 0], 20000);
    try {   // label kolom durasi (sekali per 6 jam)
      const ch = CacheService.getScriptCache();
      if (!ch.get('logHdrDur')) { const sh = getSheetOrNull_('Log_Aktivitas'); if (sh) { ensureHeader_(sh, 7, 'Durasi (ms)'); ensureHeader_(sh, 8, 'Tunggu kunci (ms)'); } ch.put('logHdrDur', '1', 21600); }
    } catch (eh) {}
  } catch (e) {}
}
function auditCall_(user, action, args, fn) {
  const t0 = Date.now();
  LOCK_WAIT_MS_ = 0;
  const res = fn();
  logAktivitas_(user, action, args, res, Date.now() - t0);
  return res;
}
function getLogSistem_(jenis, limit) {
  const map = { aktivitas: 'Log_Aktivitas', error: 'Log_Error', login: 'Log_Login' };
  const name = map[String(jenis)];
  if (!name) return { success: false, message: 'Jenis log tidak valid.' };
  const sh = getSheetOrNull_(name);
  if (!sh || sh.getLastRow() < 2) return { success: true, headers: [], rows: [] };
  limit = Math.max(1, Math.min(Number(limit) || 200, 1000));
  const last = sh.getLastRow(), cols = Math.max(sh.getLastColumn(), 1);
  const start = Math.max(2, last - limit + 1);
  const tz = Session.getScriptTimeZone();
  const fmt = function (c) { return c instanceof Date ? Utilities.formatDate(c, tz, 'yyyy-MM-dd HH:mm:ss') : String(c); };
  const rows = sh.getRange(start, 1, last - start + 1, cols).getValues().reverse().map(function (r) { return r.map(fmt); });
  const headers = sh.getRange(1, 1, 1, cols).getValues()[0].map(String);
  return { success: true, headers: headers, rows: rows };
}

// ---------- Tanggal ----------
// Mengubah Date / "yyyy-MM-dd HH:mm" / "yyyy-MM-ddTHH:mm" / "yyyy-MM-dd" menjadi Date (zona waktu script). null bila tak valid.
function parseDateLoose_(v) {
  if (v instanceof Date) return isNaN(v.getTime()) ? null : new Date(v.getTime());
  if (v === null || v === undefined || v === '') return null;
  const s = String(v).trim();
  const m = s.match(/^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2})(?::(\d{2}))?)?/);
  if (m) return new Date(+m[1], +m[2] - 1, +m[3], +(m[4] || 0), +(m[5] || 0), +(m[6] || 0));
  const d = new Date(s);
  return isNaN(d.getTime()) ? null : d;
}
// Keluaran ke client: selalu "yyyy-MM-dd" untuk Date (bukan "Thu Jun 25 2026 ..."), teks apa adanya untuk selain Date.
function normDate_(v) {
  if (v instanceof Date) return isNaN(v.getTime()) ? '' : Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return (v === null || v === undefined || v === '') ? '' : String(v);
}

// ---------- Kontak & identitas pengirim email (bisa diubah di Pengaturan; bawaan = nilai lama) ----------
const KONTAK_DEFAULT_ = {
  wa: '62895620129101',
  email: 'si572@ums.ac.id',
  sender: 'layanan-fkums',
  logo: 'https://lh3.googleusercontent.com/d/1FWaHHDFKlaNbAXW9A5YsYf40ul6LGzGU'
};
function getKontak_() {
  const s = (getSettings_().data) || {};
  const wa = String(s.kontakWa || '').replace(/[^0-9]/g, '');
  return {
    wa: wa || KONTAK_DEFAULT_.wa,
    email: String(s.kontakEmail || '').trim() || KONTAK_DEFAULT_.email,
    sender: (function (v) { return (!v || /^admin\s+(sppd\s+surat\s+tugas|surat\s+tugas\s+sppd)/i.test(v)) ? KONTAK_DEFAULT_.sender : v; })(String(s.namaPengirim || '').trim()),
    logo: String(s.logoUrl || '').trim() || KONTAK_DEFAULT_.logo
  };
}

// ==========================================
// TEMA EMAIL SERAGAM (satu kerangka untuk semua email balasan)
// Header solid + judul + isi + satu tombol + catatan + footer. Dapat diatur di Pengaturan > Tampilan.
// Berbasis <table> dan gaya inline agar aman di Gmail/Outlook.
// ==========================================
const EMAIL_WARNA_DEFAULT_ = '#3b3f9a';
function emailWarna_(v) {
  v = String(v || '').trim();
  if (/^#[0-9a-fA-F]{3}$/.test(v)) v = '#' + v[1] + v[1] + v[2] + v[2] + v[3] + v[3];
  return /^#[0-9a-fA-F]{6}$/.test(v) ? v.toLowerCase() : EMAIL_WARNA_DEFAULT_;
}
function emailCampur_(hex, t) {          // campur dengan putih: t=0 warna asli, t=1 putih
  const n = parseInt(hex.slice(1), 16), r = (n >> 16) & 255, g = (n >> 8) & 255, b = n & 255;
  const f = function (c) { return ('0' + Math.round(c + (255 - c) * t).toString(16)).slice(-2); };
  return '#' + f(r) + f(g) + f(b);
}
function emailLuma_(hex) {
  const n = parseInt(hex.slice(1), 16), r = (n >> 16) & 255, g = (n >> 8) & 255, b = n & 255;
  return (0.2126 * r + 0.7152 * g + 0.0722 * b) / 255;
}
// Konfigurasi tampilan email; ov = nilai sementara dari form (pratinjau) atau kosong (pakai Pengaturan tersimpan)
function emailKonfig_(ov) {
  ov = ov || {};
  const s = (getSettings_().data) || {};
  const pick = function (k, d) { return (ov[k] !== undefined && ov[k] !== null) ? String(ov[k]) : String(s[k] || d || ''); };
  const k = getKontak_(), b = (typeof getBrandingLogin === 'function' ? getBrandingLogin() : {}) || {};
  const sender = (ov.namaPengirim !== undefined && String(ov.namaPengirim).trim()) ? String(ov.namaPengirim).trim() : k.sender;
  const logoTampil = pick('emailLogo', 'YA').toUpperCase() !== 'TIDAK';
  const logoUrl = (ov.logoUrl !== undefined && String(ov.logoUrl).trim()) ? urlLogoAman_(ov.logoUrl) : k.logo;
  return {
    warna: emailWarna_(pick('emailWarna', '')),
    header: pick('emailHeader', '').replace(/[<>]/g, '').trim().slice(0, 120),
    footer: pick('emailFooter', '').replace(/[<>]/g, '').trim().slice(0, 200),
    logo: logoTampil ? String(logoUrl || '') : '',
    nama: String(b.judul || 'SIMRAPAT'),
    tagline: String(b.tagline || ''),
    sender: sender, wa: k.wa, email: k.email
  };
}
function emailTombol_(c, t, primer) {
  const bg = primer === false ? '#ffffff' : c.warna, fg = primer === false ? c.warna : (emailLuma_(c.warna) > 0.6 ? '#1a202c' : '#ffffff');
  const bd = primer === false ? '1px solid ' + emailCampur_(c.warna, 0.55) : '1px solid ' + c.warna;
  return '<a href="' + escapeHtml_(t.url) + '" style="display:inline-block;background:' + bg + ';color:' + fg + ';text-decoration:none;font-weight:600;font-size:14px;padding:12px 22px;border-radius:8px;border:' + bd + ';margin:0 10px 8px 0;">' + escapeHtml_(t.teks) + '</a>';
}
// o: {kategori, judul, lencana:{teks,tipe}, sapaan, intro, introHtml, detail:[[label,nilai]], kode, kodeCatatan,
//     tahap:{daftar:[..], aktif:n}, peringatan, isiHtml, lampiran:[{nama,info,jenis}], tombol:[{teks,url,sekunder}],
//     catatan, en:bool, konfig:{...}}
function emailTema_(o) {
  o = o || {};
  const c = o.konfig || emailKonfig_(), E = escapeHtml_, en = !!o.en;
  const hdrFg = emailLuma_(c.warna) > 0.6 ? '#1a202c' : '#ffffff';
  const hdrSub = emailLuma_(c.warna) > 0.6 ? '#2d3748' : emailCampur_(c.warna, 0.78);
  const tint = emailCampur_(c.warna, 0.92), garis = '#e6e9f2';
  const tahun = String(new Date().getFullYear());
  const tipeLen = { ok: ['#e7f6ee', '#14663a', '#a9dcc0', '&#10003; '], warn: ['#fff7e6', '#7a4b00', '#f1d28a', ''], bad: ['#fdecec', '#b42318', '#f5c2c0', ''], info: [tint, c.warna, emailCampur_(c.warna, 0.6), ''] };
  let h = '';
  // header
  const logo = c.logo
    ? '<td style="padding-right:12px;vertical-align:middle;"><span style="display:block;background:#ffffff;border-radius:8px;padding:4px;line-height:0;"><img src="' + E(c.logo) + '" alt="" height="32" style="height:32px;width:auto;max-width:120px;border:0;"></span></td>'
    : '<td style="padding-right:12px;vertical-align:middle;"><div style="width:36px;height:36px;line-height:36px;text-align:center;border-radius:8px;background:#ffffff;color:' + c.warna + ';font-weight:700;font-size:18px;">' + E(String(c.nama).charAt(0).toUpperCase()) + '</div></td>';
  const sub = c.header || c.tagline;
  h += '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:' + c.warna + ';"><tr><td width="28" style="width:28px;"></td>' + logo +
    '<td style="padding:18px 0;vertical-align:middle;"><div style="color:' + hdrFg + ';font-weight:700;font-size:16px;font-family:Segoe UI,Arial,sans-serif;">' + E(c.nama) + '</div>' +
    (sub ? '<div style="color:' + hdrSub + ';font-size:12px;font-family:Segoe UI,Arial,sans-serif;">' + E(sub) + '</div>' : '') + '</td>' +
    (o.kategori ? '<td align="right" style="vertical-align:middle;"><span style="display:inline-block;color:' + hdrSub + ';font-size:12px;border:1px solid ' + emailCampur_(c.warna, 0.45) + ';border-radius:20px;padding:3px 10px;font-family:Segoe UI,Arial,sans-serif;">' + E(o.kategori) + '</span></td>' : '') +
    '<td width="28" style="width:28px;"></td></tr></table>';
  // isi
  let b = '';
  if (o.lencana && o.lencana.teks) {
    const t = tipeLen[o.lencana.tipe] || tipeLen.info;
    b += '<div style="margin:0 0 10px;"><span style="display:inline-block;background:' + t[0] + ';color:' + t[1] + ';border:1px solid ' + t[2] + ';border-radius:20px;padding:3px 12px;font-size:12px;font-weight:700;">' + t[3] + E(o.lencana.teks) + '</span></div>';
  }
  if (o.judul) b += '<h1 style="margin:0 0 12px;font-size:21px;line-height:1.3;color:#1a202c;font-family:Segoe UI,Arial,sans-serif;">' + E(o.judul) + '</h1>';
  if (o.sapaan) b += '<p style="margin:0 0 12px;font-size:14px;line-height:1.6;color:#4a5568;">' + (en ? 'Hello ' : 'Halo ') + '<b style="color:#1a202c;">' + E(o.sapaan) + '</b>,</p>';
  if (o.intro) b += '<p style="margin:0 0 14px;font-size:14px;line-height:1.6;color:#4a5568;">' + E(o.intro) + '</p>';
  if (o.introHtml) b += '<div style="margin:0 0 14px;font-size:14px;line-height:1.6;color:#4a5568;">' + o.introHtml + '</div>';
  if (o.tahap && o.tahap.daftar && o.tahap.daftar.length) {
    const n = o.tahap.daftar.length;
    b += '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="margin:6px 0 16px;"><tr>' + o.tahap.daftar.map(function (t, i) {
      const sel = i < o.tahap.aktif, kini = i === o.tahap.aktif;
      const bulat = sel ? 'background:' + c.warna + ';color:' + hdrFg + ';' : (kini ? 'background:#ffffff;border:3px solid ' + c.warna + ';color:' + c.warna + ';' : 'background:#e6e9f2;color:#5b6475;');
      return '<td align="center" valign="top" style="width:' + Math.floor(100 / n) + '%;"><div style="width:26px;height:26px;line-height:' + (kini ? 20 : 26) + 'px;border-radius:50%;box-sizing:border-box;text-align:center;font-size:12px;font-weight:700;' + bulat + '">' + (sel ? '&#10003;' : (i + 1)) + '</div>' +
        '<div style="font-size:11px;margin-top:5px;color:' + (kini ? c.warna : (sel ? '#1a202c' : '#5b6475')) + ';font-weight:' + (kini || sel ? '700' : '400') + ';">' + E(t) + '</div></td>';
    }).join('') + '</tr></table>';
  }
  if (o.detail && o.detail.length) {
    b += '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:' + tint + ';border-radius:10px;margin:0 0 14px;"><tr><td style="padding:14px 18px;"><table role="presentation" width="100%" cellpadding="0" cellspacing="0">' +
      o.detail.filter(function (d) { return d && String(d[1] === undefined || d[1] === null ? '' : d[1]) !== ''; }).map(function (d) {
        return '<tr><td style="width:34%;padding:4px 0;vertical-align:top;font-size:13px;color:#5b6475;">' + E(d[0]) + '</td><td style="padding:4px 0;vertical-align:top;font-size:13px;color:#1a202c;font-weight:600;">' + E(d[1]) + '</td></tr>';
      }).join('') + '</table></td></tr></table>';
  }
  if (o.kode) {
    b += '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:' + tint + ';border-radius:10px;margin:0 0 14px;"><tr><td align="center" style="padding:18px 12px;"><div style="font-family:Consolas,Courier New,monospace;font-size:32px;font-weight:700;letter-spacing:8px;color:' + c.warna + ';">' + E(o.kode) + '</div>' +
      (o.kodeCatatan ? '<div style="font-size:12px;color:#5b6475;margin-top:6px;">' + E(o.kodeCatatan) + '</div>' : '') + '</td></tr></table>';
  }
  if (o.isiHtml) b += '<div style="margin:0 0 14px;font-size:14px;line-height:1.6;color:#4a5568;">' + o.isiHtml + '</div>';
  if (o.peringatan) b += '<div style="background:#fff7e6;border:1px solid #f1d28a;border-radius:8px;padding:10px 14px;margin:0 0 14px;font-size:13px;line-height:1.5;color:#7a4b00;">' + E(o.peringatan) + '</div>';
  (o.lampiran || []).forEach(function (l) {
    b += '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="border:1px solid #dfe4ee;border-radius:10px;margin:0 0 10px;"><tr><td width="56" style="padding:10px 0 10px 14px;"><div style="width:40px;height:40px;line-height:40px;text-align:center;border-radius:6px;background:' + tint + ';color:' + c.warna + ';font-size:11px;font-weight:700;">' + E(l.jenis || 'FILE') + '</div></td><td style="padding:10px 14px;"><div style="font-size:13px;font-weight:600;color:#1a202c;">' + E(l.nama) + '</div>' + (l.info ? '<div style="font-size:12px;color:#5b6475;">' + E(l.info) + '</div>' : '') + '</td></tr></table>';
  });
  if (o.tombol && o.tombol.length) b += '<div style="margin:6px 0 8px;">' + o.tombol.map(function (t) { return t && t.url ? emailTombol_(c, t, !t.sekunder) : ''; }).join('') + '</div>';
  if (o.catatan) b += '<p style="margin:10px 0 0;font-size:12px;line-height:1.6;color:#5b6475;">' + E(o.catatan) + '</p>';
  // footer
  const footHtml = c.footer ? E(c.footer.replace(/\{tahun\}/g, tahun)) : '&copy; ' + tahun + ' ' + E(c.nama);
  const bantuan = (c.wa || c.email)
    ? (en ? 'Need help? Contact the admin via ' : 'Perlu bantuan? Hubungi admin lewat ') + (c.wa ? '<a href="https://wa.me/' + E(c.wa) + '" style="color:' + c.warna + ';">WhatsApp</a>' : '') + (c.wa && c.email ? (en ? ' or ' : ' atau ') : '') + (c.email ? '<a href="mailto:' + E(c.email) + '" style="color:' + c.warna + ';">Email</a>' : '') + '.'
    : '';
  return '<!DOCTYPE html><html lang="' + (en ? 'en' : 'id') + '"><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1"></head>' +
    '<body style="margin:0;padding:0;background:#eef1f7;"><table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:#eef1f7;"><tr><td align="center" style="padding:24px 12px;">' +
    '<table role="presentation" width="600" cellpadding="0" cellspacing="0" style="width:100%;max-width:600px;background:#ffffff;border:1px solid #dfe4ee;border-radius:12px;overflow:hidden;font-family:Segoe UI,Arial,Helvetica,sans-serif;">' +
    '<tr><td>' + h + '</td></tr><tr><td style="padding:26px 28px 18px 28px;">' + b + '</td></tr>' +
    '<tr><td style="background:#f7f8fc;border-top:1px solid ' + garis + ';padding:16px 28px;">' +
    (bantuan ? '<div style="font-size:12px;color:#5b6475;margin-bottom:4px;">' + bantuan + '</div>' : '') +
    '<div style="font-size:11px;color:#5b6475;">' + footHtml + '</div>' +
    '<div style="font-size:11px;color:#6b7385;margin-top:2px;">' + (en ? 'Automated email. Please do not reply directly.' : 'Email otomatis. Mohon tidak membalas langsung.') + '</div>' +
    '</td></tr></table></td></tr></table></body></html>';
}
// Tombol ke aplikasi hanya untuk Admin/Superadmin (alamat dapat berupa kunci akun atau email kontak)
function emailPenerimaAdmin_(email) {
  try {
    const u = cariUserKunciAtauKontak_(String(email || '').split(',')[0]);
    return !!(u && isAdm_(String(u.data[COL.USERS.ROLE] || '').trim()));
  } catch (e) { return false; }
}
function emailTombolAdmin_(email, teks, hash) {
  const url = urlAplikasi_();
  if (!url || !emailPenerimaAdmin_(email)) return [];
  return [{ teks: teks, url: url + (hash ? '#' + hash : '') }];
}
function emailUkuran_(n) { return n >= 1048576 ? (n / 1048576).toFixed(1) + ' MB' : Math.max(1, Math.round(n / 1024)) + ' KB'; }
function emailJenisBerkas_(nama) { const m = String(nama || '').match(/\.([A-Za-z0-9]{2,4})$/); return m ? m[1].toUpperCase() : 'FILE'; }
// Tahap tampilan untuk tiket layanan
function lynTahapEmail_(status) {
  const d = ['Diajukan', 'Verifikasi', 'Persetujuan', 'Selesai'];
  const S = LYN_ST_;
  if ([S.TOLAK, S.BATAL].indexOf(status) !== -1) return null;
  let a = 1;
  if (status === S.DRAF || status === S.PERBAIKAN) a = 0;
  else if (status === S.MP || status === S.MT) a = 2;
  else if (status === S.SELESAI) a = 4;
  return { daftar: d, aktif: a };
}
function emailContohHtml_(ov, tombolAdmin) {
  const c = emailKonfig_(ov);
  return emailTema_({
    konfig: c, kategori: 'Contoh tampilan', lencana: { teks: 'Contoh email', tipe: 'info' }, judul: 'Pengajuan Anda sedang diverifikasi', sapaan: 'Nama Penerima',
    intro: 'Ini contoh email balasan dengan pengaturan tampilan saat ini. Logo, warna, teks header, dan footer di bawah mengikuti isian Anda.',
    tahap: { daftar: ['Diajukan', 'Verifikasi', 'Persetujuan', 'Selesai'], aktif: 1 },
    detail: [['Nomor tiket', 'TKT-0001'], ['Layanan', 'Contoh Layanan'], ['Status', 'Menunggu Verifikasi']],
    lampiran: [{ nama: 'Contoh_Berkas.pdf', info: 'Terlampir · 120 KB', jenis: 'PDF' }],
    tombol: tombolAdmin ? [{ teks: 'Buka ' + c.nama, url: urlAplikasi_() || 'https://example.com' }] : [],
    catatan: 'Catatan kecil: tombol aplikasi hanya muncul pada email untuk admin dan superadmin.'
  });
}

// ---------- Kalender: sinkron saat rapat diubah / dibatalkan / dihapus ----------
// Tautan resmi event Google Calendar: eid = base64url("<idEvent tanpa @google.com> <idKalender>").
// (event.getId() mentah TIDAK valid sebagai parameter eid -> sebelumnya klik "Lihat" tidak membuka event.)
function urlEventKalender_(eventId, calId) {
  try {
    if (!eventId) return '';
    const idPendek = String(eventId).replace(/@google\.com$/i, '');
    if (!calId) calId = CalendarApp.getDefaultCalendar().getId();
    const b64 = Utilities.base64EncodeWebSafe(idPendek + ' ' + calId, Utilities.Charset.UTF_8).replace(/=+$/, '');
    return 'https://www.google.com/calendar/event?eid=' + b64;
  } catch (e) { logError_('urlEventKalender', e); return ''; }
}
function deleteCalendarEvent_(eventId) {
  if (!eventId) return;
  try {
    const ev = CalendarApp.getDefaultCalendar().getEventById(String(eventId));
    if (ev) ev.deleteEvent();
  } catch (e) { logError_('deleteCalendarEvent_', e); }
}
function syncCalendarEvent_(eventId, formData) {
  if (!eventId) return;
  const ev = CalendarApp.getDefaultCalendar().getEventById(String(eventId));
  if (!ev) return;
  const start = parseDateLoose_(formData.tanggal);
  if (start) {
    const durLama = ev.getEndTime().getTime() - ev.getStartTime().getTime();
    const dur = (formData.durasi !== undefined && formData.durasi !== '') ? durasiRapat_(formData.durasi) * 60000 : (durLama > 0 ? durLama : 3600000);   // durasi baru bila diisi, kalau tidak pertahankan yang lama
    ev.setTime(start, new Date(start.getTime() + dur));
  }
  if (formData.nama_rapat) ev.setTitle(formData.nama_rapat);
  ev.setLocation(formData.lokasi || '');
  ev.setDescription('Agenda: ' + (formData.nama_rapat || '') + '\nPengundang: ' + (formData.pengundang || '') +
    '\nLokasi: ' + (formData.lokasi || '') + '\nPeserta:\n' + String(formData.peserta_nama || '').split('|').join(', '));
  const want = String(formData.peserta_email || '').split('|').map(function (e) { return e.trim().toLowerCase(); }).filter(function (e) { return e.indexOf('@') !== -1; });
  const have = ev.getGuestList().map(function (g) { return String(g.getEmail()).toLowerCase(); });
  want.filter(function (e) { return have.indexOf(e) === -1; }).forEach(function (e) { ev.addGuest(e); });
  have.filter(function (e) { return want.indexOf(e) === -1; }).forEach(function (e) { ev.removeGuest(e); });
}

// ---------- Dokumen: ganti placeholder tanpa tafsir "$1"/"\" pada teks bebas ----------
function safeReplaceText_(body, placeholder, text) {
  text = String(text === null || text === undefined ? '' : text);
  if (!/[$\\]/.test(text)) { body.replaceText(placeholder, text); return; }
  let found = body.findText(placeholder), guard = 0;
  while (found && guard++ < 100) {
    const el = found.getElement().asText();
    const s = found.getStartOffset(), e = found.getEndOffsetInclusive();
    el.deleteText(s, e);
    el.insertText(s, text);
    found = text.indexOf(placeholder.replace(/[{}]/g, '')) === -1 ? body.findText(placeholder) : null;
  }
}

// ---------- Notulen: isi dimuat terpisah (daftar tidak lagi membawa seluruh HTML notulen) ----------
function getIsiNotulen_(idNotulen) {
  try {
    const sheet = getSheetOrNull_('Notulen');
    if (!sheet) return { success: false, message: 'Sheet Notulen tidak ditemukan.' };
    const row = findRowById_(sheet, idNotulen, 1);
    if (row === -1) return { success: false, message: 'Notulen tidak ditemukan.' };
    const v = sheet.getRange(row, COL.NOTULEN.ISI + 1).getValue();
    return { success: true, isi: v ? String(v) : '' };
  } catch (e) { logError_('getIsiNotulen', e); return { success: false, message: e.message }; }
}

// ==========================================
// 0c. FASE 3: OTOMASI TERJADWAL (dikendalikan Admin; semua NONAKTIF secara bawaan)
//   - Saklar utama + saklar per jenis. Saklar utama NONAKTIF = tidak ada yang terkirim otomatis,
//     pengguna memakai tombol manual seperti biasa.
//   - Satu pemicu per jam memanggil otomasiTerjadwal(); fungsi itu sendiri yang memeriksa saklar, jam kirim,
//     dan "sekali per hari". Mengubah saklar TIDAK perlu memasang ulang pemicu.
//   - Setiap tugas idempoten (memakai kolom status), jadi aman bila pemicu jalan dua kali.
// ==========================================
function nowDate_() { return new Date(); }
const SISTEM_USER_ = { email: 'otomasi@sistem', nama: 'Otomasi Terjadwal', role: 'SISTEM' };

const OTOMASI_DEFAULT_ = {
  aktif: false, jam: 7,
  kalender:   { aktif: false, hari: 7 },                              // kirim undangan kalender <= N hari sebelum rapat
  rapatEmail: { aktif: false, hari: 1 },                              // email pengingat ke peserta <= N hari sebelum rapat
  stIngat:    { aktif: false, hari: 1 },                              // pengingat penugasan <= N hari sebelum tanggal mulai
  tagih:      { aktif: false, setelah: 3, ulang: 7, maks: 3, usia: 60 }, // tagih N hari setelah selesai; ulangi tiap M hari; maks K kali; abaikan yang sudah > usia hari (hindari membanjiri data lama)
  ringkasan:  { aktif: false, email: '' },                            // ringkasan harian (kosong = semua Admin aktif)
  backup:     { aktif: false, hari: 0, simpan: 8, folder: '' }        // 0=Minggu ... 6=Sabtu
};

function clampInt_(v, min, max, def) {
  const n = parseInt(v, 10);
  return isNaN(n) ? def : Math.max(min, Math.min(max, n));
}
function sanitizeEmailList_(s) {
  return String(s || '').split(/[,;\s]+/).filter(function (e) { return /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(e); }).join(', ');
}
function sanitizeOtomasi_(raw) {
  const d = OTOMASI_DEFAULT_;
  raw = raw || {};
  const b = function (x) { return x === true || x === 'true' || x === 1 || x === '1'; };
  const g = function (k) { return raw[k] || {}; };
  return {
    aktif: b(raw.aktif),
    jam: clampInt_(raw.jam, 0, 23, d.jam),
    kalender:   { aktif: b(g('kalender').aktif),   hari: clampInt_(g('kalender').hari, 0, 60, d.kalender.hari) },
    rapatEmail: { aktif: b(g('rapatEmail').aktif), hari: clampInt_(g('rapatEmail').hari, 0, 30, d.rapatEmail.hari) },
    stIngat:    { aktif: b(g('stIngat').aktif),    hari: clampInt_(g('stIngat').hari, 0, 30, d.stIngat.hari) },
    tagih: { aktif: b(g('tagih').aktif), setelah: clampInt_(g('tagih').setelah, 0, 90, d.tagih.setelah),
             ulang: clampInt_(g('tagih').ulang, 1, 90, d.tagih.ulang), maks: clampInt_(g('tagih').maks, 1, 20, d.tagih.maks),
             usia: clampInt_(g('tagih').usia, 1, 3650, d.tagih.usia) },
    ringkasan: { aktif: b(g('ringkasan').aktif), email: sanitizeEmailList_(g('ringkasan').email) },
    backup: { aktif: b(g('backup').aktif), hari: clampInt_(g('backup').hari, 0, 6, d.backup.hari),
              simpan: clampInt_(g('backup').simpan, 1, 52, d.backup.simpan), folder: String(g('backup').folder || '').trim().slice(0, 100) }
  };
}
function getOtomasiConfig_() {
  let raw = {};
  try { const s = getSettings_().data || {}; if (s.otomasiRaw) raw = JSON.parse(s.otomasiRaw); } catch (e) {}
  return sanitizeOtomasi_(raw);
}
// upsert satu baris pada sheet Settings (sheet ini tidak selalu punya baris header, jadi pencarian dari baris 1)
function upsertSettingRow_(key, value) {
  const sheet = getSheet_('Settings');
  const last = sheet.getLastRow();
  let row = -1;
  if (last >= 1) {
    const vals = sheet.getRange(1, 1, last, 1).getValues();
    for (let i = 0; i < vals.length; i++) { if (String(vals[i][0]).trim() === key) { row = i + 1; break; } }
  }
  if (row === -1) sheet.appendRow([key, value, 'Otomatis']); else sheet.getRange(row, 2).setValue(value);
}
function simpanOtomasi_(cfg) {
  try {
    const clean = sanitizeOtomasi_(cfg);
    upsertSettingRow_('Otomasi_Config', JSON.stringify(clean));
    clearCache_('cache_settings');
    return { success: true, message: 'Pengaturan otomasi disimpan.', config: clean };
  } catch (e) { logError_('simpanOtomasi', e); return { success: false, message: e.message }; }
}

// ---------- Pemicu waktu ----------
function getPemicuOtomasi_() {
  return ScriptApp.getProjectTriggers().filter(function (t) { return t.getHandlerFunction() === 'otomasiTerjadwal'; });
}
function pasangPemicuOtomasi_() {
  try {
    if (getPemicuOtomasi_().length) return { success: true, terpasang: true, message: 'Pemicu terjadwal sudah terpasang.' };
    ScriptApp.newTrigger('otomasiTerjadwal').timeBased().everyHours(1).create();
    return { success: true, terpasang: true, message: 'Pemicu terjadwal (diperiksa setiap jam) berhasil dipasang.' };
  } catch (e) {
    logError_('pasangPemicuOtomasi', e);
    return { success: false, message: 'Gagal memasang pemicu: ' + e.message + '. Jalankan fungsi pasangPemicuOtomasiEditor dari editor Apps Script (sekali), setujui izin yang diminta, lalu coba lagi.' };
  }
}
function lepasPemicuOtomasi_() {
  try {
    const ada = getPemicuOtomasi_();
    ada.forEach(function (t) { ScriptApp.deleteTrigger(t); });
    return { success: true, message: ada.length ? 'Pemicu terjadwal dilepas (' + ada.length + ').' : 'Tidak ada pemicu terpasang.' };
  } catch (e) { logError_('lepasPemicuOtomasi', e); return { success: false, message: e.message }; }
}
function getOtomasi_() {
  let terakhir = null, pemicu = 0, kuota = null;
  try { const j = PropertiesService.getScriptProperties().getProperty('OTOMASI_LAST'); if (j) terakhir = JSON.parse(j); } catch (e) {}
  try { pemicu = getPemicuOtomasi_().length; } catch (e) { pemicu = -1; }          // -1 = tidak dapat diperiksa (izin belum diberikan)
  try { kuota = MailApp.getRemainingDailyQuota(); } catch (e) {}
  const tz = Session.getScriptTimeZone();
  return { success: true, config: getOtomasiConfig_(), pemicu: pemicu, terakhir: terakhir, kuotaEmail: kuota,
           zonaWaktu: tz, sekarang: Utilities.formatDate(nowDate_(), tz, 'yyyy-MM-dd HH:mm') };
}
// info ringan untuk semua pengguna (menampilkan keterangan "otomatis aktif/nonaktif" di halaman manual)
function getInfoOtomasi_() {
  const c = getOtomasiConfig_();
  const on = function (j) { return { aktif: c.aktif && j.aktif, hari: j.hari }; };
  return { success: true, aktif: c.aktif, jam: c.jam, kalender: on(c.kalender), rapatEmail: on(c.rapatEmail), stIngat: on(c.stIngat),
           tagih: { aktif: c.aktif && c.tagih.aktif, setelah: c.tagih.setelah, ulang: c.tagih.ulang, maks: c.tagih.maks, usia: c.tagih.usia } };
}

// ---------- Kolom tambahan (ditambahkan di ujung sheet bila belum ada) ----------
function ensureHeader_(sheet, colIdx0, label) {
  try {
    if (sheet.getRange(1, colIdx0 + 1).getValue() === '') sheet.getRange(1, colIdx0 + 1).setValue(label);
  } catch (e) {}
}
function catatTagihan_(idSuratTugas, row) {
  try {
    const n = (Number(row[COL.ST.TAGIH_JUMLAH]) || 0) + 1;
    const m = {};
    m[COL.ST.TAGIH_TERAKHIR + 1] = nowStr_();
    m[COL.ST.TAGIH_JUMLAH + 1] = n;
    updateCellsById_('Surat_Tugas', idSuratTugas, m);
    const sh = getSheetOrNull_('Surat_Tugas');
    if (sh) { ensureHeader_(sh, COL.ST.TAGIH_TERAKHIR, 'Tagihan Laporan Terakhir'); ensureHeader_(sh, COL.ST.TAGIH_JUMLAH, 'Jumlah Tagihan'); }
  } catch (e) { logError_('catatTagihan', e); }
}

// ---------- Email pengingat rapat ke peserta (manual: tombol "Email Peserta"; otomatis: jenis rapatEmail) ----------
function kirimPengingatRapatEmail_(idRapat) {
  try {
    const sheet = getSheetOrNull_('Rapat');
    if (!sheet) throw new Error("Sheet 'Rapat' tidak ditemukan.");
    const rowIdx = findRowById_(sheet, idRapat, 1);
    if (rowIdx === -1) throw new Error('Data rapat tidak ditemukan.');
    const lebar = Math.max(COL.RAPAT.DURASI + 1, sheet.getLastColumn());
    const row = sheet.getRange(rowIdx, 1, 1, lebar).getValues()[0];
    if (String(row[COL.RAPAT.STATUS] || '').toLowerCase() === 'batal') throw new Error('Rapat sudah dibatalkan.');
    const emails = String(row[COL.RAPAT.PESERTA_EMAIL] || '').split('|').map(function (e) { return e.trim(); }).filter(function (e) { return e.indexOf('@') !== -1; });
    if (!emails.length) throw new Error('Tidak ada email peserta yang valid.');
    const tgl = parseDateLoose_(row[COL.RAPAT.TANGGAL]);
    const tz = Session.getScriptTimeZone();
    const waktu = tgl ? Utilities.formatDate(tgl, tz, 'dd MMM yyyy, HH:mm') + ' - ' + jamAkhirRapat_(tgl, durasiRapat_(row[COL.RAPAT.DURASI])) + ' WIB' : String(row[COL.RAPAT.TANGGAL] || '-');
    const nama = String(row[COL.RAPAT.NAMA] || ''), lokasi = String(row[COL.RAPAT.LOKASI] || '-'), pengundang = String(row[COL.RAPAT.PENGUNDANG] || '-');
    const K = getKontak_();
    const html = emailTema_({
      kategori: 'Rapat', judul: 'Pengingat rapat', introHtml: 'Yth. Bapak/Ibu, mengingatkan bahwa Bapak/Ibu diundang pada rapat berikut:',
      detail: [['Agenda', nama], ['Waktu', waktu], ['Tempat / tautan', lokasi], ['Pengundang', pengundang]],
      catatan: 'Mohon kehadirannya tepat waktu. Terima kasih.'
    });
    const plain = 'Pengingat Rapat: ' + nama + '\nWaktu: ' + waktu + '\nTempat: ' + lokasi + '\nPengundang: ' + pengundang;
    GmailApp.sendEmail(Session.getEffectiveUser().getEmail() || emails[0], 'Pengingat Rapat: ' + nama + ' (' + waktu + ')', plain,
      { htmlBody: html, name: K.sender, bcc: emails.join(',') });
    updateCellById_('Rapat', idRapat, COL.RAPAT.PENGINGAT_H1 + 1, 'Terkirim (' + Utilities.formatDate(nowDate_(), tz, 'dd/MM/yyyy HH:mm') + ')');
    ensureHeader_(sheet, COL.RAPAT.PENGINGAT_H1, 'Pengingat Email Peserta');
    return { success: true, message: 'Pengingat dikirim ke ' + emails.length + ' peserta.' };
  } catch (e) {
    logError_('kirimPengingatRapatEmail', e);
    try { updateCellById_('Rapat', idRapat, COL.RAPAT.PENGINGAT_H1 + 1, 'Gagal: ' + String(e.message).slice(0, 120)); } catch (x) {}
    return { success: false, message: e.message };
  }
}

// ---------- Pelari otomasi ----------
function laporanJob_(key, label) { return { key: key, label: label, aktif: false, due: 0, terkirim: 0, gagal: 0, tertunda: 0, lewati: 0, catatan: '', items: [] }; }
function hariSelisih_(a, b) {
  const m = function (d) { return new Date(d.getFullYear(), d.getMonth(), d.getDate()).getTime(); };
  return Math.round((m(b) - m(a)) / 86400000);
}
function kuotaCukup_(n) {
  try { return MailApp.getRemainingDailyQuota() >= (n || 1) + 5; } catch (e) { return true; }   // cadangan 5 email untuk pemakaian manual
}
function fmtTglSingkat_(d) { return d ? Utilities.formatDate(d, Session.getScriptTimeZone(), 'dd MMM yyyy') : '-'; }
function hitungEmail_() {
  const set = {};
  Array.prototype.slice.call(arguments).forEach(function (s) {
    String(s || '').split(/[|,;]/).forEach(function (e) { e = e.trim().toLowerCase(); if (e.indexOf('@') !== -1) set[e] = true; });
  });
  return Object.keys(set).length;
}

function prosesItemOtomasi_(ctx, r, item, aksi, fn) {
  r.due++;
  if (r.items.length < 100) r.items.push(item);
  if (ctx.dryRun) return;
  if (ctx.waktuHabis || Date.now() > ctx.batas) { ctx.waktuHabis = true; r.tertunda++; item.status = 'tertunda (waktu eksekusi)'; return; }
  if (item.penerima && (ctx.kuotaHabis || !kuotaCukup_(item.penerima))) { ctx.kuotaHabis = true; r.tertunda++; item.status = 'tertunda (kuota email)'; return; }
  let res;
  try { res = fn(); } catch (e) { res = { success: false, message: e.message }; logError_('otomasi:' + aksi, e); }
  logAktivitas_(SISTEM_USER_, 'otomasi:' + aksi, [item.id], res);
  if (res && res.success) { r.terkirim++; item.status = 'terkirim'; }
  else { r.gagal++; item.status = 'gagal: ' + String((res && res.message) || '').slice(0, 120); }
}

function jobKalender_(ctx, cfg) {
  const r = laporanJob_('kalender', 'Undangan kalender rapat');
  const sheet = getSheetOrNull_('Rapat'); if (!sheet) return r;
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    const row = data[i], id = String(row[COL.RAPAT.ID] || '').trim();
    if (!id) continue;
    if (String(row[COL.RAPAT.STATUS] || 'Direncanakan').toLowerCase() !== 'direncanakan') continue;
    const sp = String(row[COL.RAPAT.STATUS_PENGINGAT] || 'Belum');
    if (/^terkirim/i.test(sp)) continue;
    if (/^gagal/i.test(sp)) { r.lewati++; continue; }
    const tgl = parseDateLoose_(row[COL.RAPAT.TANGGAL]);
    if (!tgl || tgl.getTime() <= ctx.now.getTime()) continue;
    if (hariSelisih_(ctx.now, tgl) > cfg.kalender.hari) continue;
    prosesItemOtomasi_(ctx, r, { id: id, judul: String(row[COL.RAPAT.NAMA] || ''), tanggal: fmtTglSingkat_(tgl), peserta: hitungEmail_(row[COL.RAPAT.PESERTA_EMAIL]) },
      'kalender', function () { return runLocked_(function () { return kirimPengingatKalender_(id); }); });
  }
  return r;
}

function jobRapatEmail_(ctx, cfg) {
  const r = laporanJob_('rapatEmail', 'Email pengingat rapat ke peserta');
  const sheet = getSheetOrNull_('Rapat'); if (!sheet) return r;
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    const row = data[i], id = String(row[COL.RAPAT.ID] || '').trim();
    if (!id) continue;
    if (String(row[COL.RAPAT.STATUS] || 'Direncanakan').toLowerCase() !== 'direncanakan') continue;
    const sh1 = String(row[COL.RAPAT.PENGINGAT_H1] || '');
    if (/^terkirim/i.test(sh1)) continue;
    if (/^gagal/i.test(sh1)) { r.lewati++; continue; }
    const tgl = parseDateLoose_(row[COL.RAPAT.TANGGAL]);
    if (!tgl || tgl.getTime() <= ctx.now.getTime()) continue;
    if (hariSelisih_(ctx.now, tgl) > cfg.rapatEmail.hari) continue;
    const n = hitungEmail_(row[COL.RAPAT.PESERTA_EMAIL]);
    prosesItemOtomasi_(ctx, r, { id: id, judul: String(row[COL.RAPAT.NAMA] || ''), tanggal: fmtTglSingkat_(tgl), penerima: n },
      'rapatEmail', function () { return kirimPengingatRapatEmail_(id); });
  }
  return r;
}

function jobStIngat_(ctx, cfg) {
  const r = laporanJob_('stIngat', 'Pengingat penugasan Surat Tugas');
  const sheet = getSheetOrNull_('Surat_Tugas'); if (!sheet) return r;
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    const row = data[i], id = String(row[COL.ST.ID] || '').trim();
    if (!id) continue;
    const st = normStatusST_(row[COL.ST.STATUS]).toLowerCase();
    if (st === 'batal' || st === 'terlaksana') continue;
    const rm = String(row[COL.ST.STATUS_REMINDER] || 'Belum').trim();
    if (rm !== 'Belum' && rm !== '') continue;
    const mulai = parseDateLoose_(row[COL.ST.TGL_MULAI]);
    if (!mulai) continue;
    const d = hariSelisih_(ctx.now, mulai);
    if (d < 0 || d > cfg.stIngat.hari) continue;
    const n = hitungEmail_(row[COL.ST.PESERTA_EMAIL], row[COL.ST.PEMINTA_EMAIL]);
    prosesItemOtomasi_(ctx, r, { id: id, judul: String(row[COL.ST.JUDUL] || ''), tanggal: fmtTglSingkat_(mulai), penerima: n },
      'stIngat', function () { return kirimPengingatSuratTugas_(id); });
  }
  return r;
}

function jobTagih_(ctx, cfg) {
  const r = laporanJob_('tagih', 'Tagih laporan SPPD');
  const sheet = getSheetOrNull_('Surat_Tugas'); if (!sheet) return r;
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    const row = data[i], id = String(row[COL.ST.ID] || '').trim();
    if (!id) continue;
    if (normStatusST_(row[COL.ST.STATUS]).toLowerCase() === 'batal') continue;
    if (String(row[COL.ST.URL_BUKTI] || '').trim()) continue;                       // laporan sudah diunggah
    const selesai = tglSelesaiEfektif_(row);          // tanggal selesai kosong = tugas satu hari
    if (!selesai) continue;
    const sejak = hariSelisih_(selesai, ctx.now);
    if (sejak < cfg.tagih.setelah) continue;
    if (sejak > cfg.tagih.usia) { r.lewati++; continue; }                           // terlalu lama: jangan ditagih otomatis
    const n = Number(row[COL.ST.TAGIH_JUMLAH]) || 0;
    if (n >= cfg.tagih.maks) { r.lewati++; continue; }
    if (n > 0) {
      const terakhir = parseDateLoose_(row[COL.ST.TAGIH_TERAKHIR]);
      if (terakhir && hariSelisih_(terakhir, ctx.now) < cfg.tagih.ulang) continue;
    }
    const email = String(row[COL.ST.PEMINTA_EMAIL] || '').trim();
    if (email.indexOf('@') === -1) { r.lewati++; continue; }
    prosesItemOtomasi_(ctx, r, { id: id, judul: String(row[COL.ST.JUDUL] || ''), tanggal: 'selesai ' + fmtTglSingkat_(selesai), penerima: hitungEmail_(row[COL.ST.PESERTA_EMAIL], email), ke: email, tagihanKe: n + 1 },
      'tagih', function () { return kirimEmailPengingatLaporan_(id, email); });
  }
  return r;
}

function buatCadangan_(cfg, ctx) {
  try {
    const props = PropertiesService.getScriptProperties();
    const tz = Session.getScriptTimeZone();
    let folder = null;
    const fid = cfg.backup.folder || props.getProperty('BACKUP_FOLDER_ID');
    if (fid) { try { folder = DriveApp.getFolderById(fid); } catch (e) { folder = null; } }
    if (!folder) { folder = DriveApp.createFolder('SIMRAPAT Backup'); props.setProperty('BACKUP_FOLDER_ID', folder.getId()); }
    const nama = 'SIMRAPAT_Backup_' + Utilities.formatDate(ctx.now, tz, 'yyyyMMdd_HHmm');
    DriveApp.getFileById(DB_ID).makeCopy(nama, folder);
    const files = [], it = folder.getFiles();
    while (it.hasNext()) { const f = it.next(); if (String(f.getName()).indexOf('SIMRAPAT_Backup_') === 0) files.push(f); }
    files.sort(function (a, b) { return b.getDateCreated().getTime() - a.getDateCreated().getTime(); });
    let dibuang = 0;
    files.slice(cfg.backup.simpan).forEach(function (f) { f.setTrashed(true); dibuang++; });
    props.setProperty('OTOMASI_LAST_BACKUP', Utilities.formatDate(ctx.now, tz, 'yyyy-MM-dd'));
    return { success: true, message: 'Cadangan dibuat: ' + nama + (dibuang ? ' (' + dibuang + ' salinan lama dibuang)' : '') };
  } catch (e) { logError_('buatCadangan', e); return { success: false, message: e.message }; }
}
function jobBackup_(ctx, cfg) {
  const r = laporanJob_('backup', 'Cadangan Spreadsheet');
  const tz = Session.getScriptTimeZone();
  const hariIni = Utilities.formatDate(ctx.now, tz, 'yyyy-MM-dd');
  if (ctx.now.getDay() !== cfg.backup.hari) { r.catatan = 'Bukan hari jadwal cadangan.'; return r; }
  if (PropertiesService.getScriptProperties().getProperty('OTOMASI_LAST_BACKUP') === hariIni) { r.catatan = 'Sudah dicadangkan hari ini.'; return r; }
  prosesItemOtomasi_(ctx, r, { id: 'backup', judul: 'Salinan Spreadsheet', tanggal: hariIni }, 'backup', function () { return buatCadangan_(cfg, ctx); });
  return r;
}

function daftarPenerimaRingkasan_(cfg) {
  const set = cfg.ringkasan.email ? cfg.ringkasan.email.split(/[,\s]+/).filter(Boolean) : [];
  if (set.length) return set;
  const sh = getSheetOrNull_('Users'); if (!sh) return [];
  return sh.getDataRange().getValues().slice(1).filter(function (r) {
    return isAdm_(String(r[COL.USERS.ROLE])) && String(r[COL.USERS.STATUS] || 'Aktif') === 'Aktif' && String(r[COL.USERS.EMAIL]).indexOf('@') !== -1;
  }).map(function (r) { return String(r[COL.USERS.EMAIL]).trim(); });
}
function susunRingkasan_(ctx, jobs, penerimaAdm) {
  const tz = Session.getScriptTimeZone();
  const E = escapeHtml_;
  const tglHari = Utilities.formatDate(ctx.now, tz, 'dd MMM yyyy');
  const daftar = function (judul, arr, total) {
    if (!arr.length) return '';
    return '<h4 style="margin:16px 0 6px;color:#1a202c;font-size:14px;">' + E(judul) + ' (' + total + ')</h4><ul style="margin:0;padding-left:18px;color:#4a5568;font-size:13px;line-height:1.6;">' +
      arr.map(function (x) { return '<li>' + E(x) + '</li>'; }).join('') + '</ul>';
  };
  const rapat = [], kalBelum = [], stBelumGen = [], stBelumKirim = [], stTanpaBukti = [];
  const shR = getSheetOrNull_('Rapat');
  if (shR) shR.getDataRange().getValues().slice(1).forEach(function (row) {
    const id = String(row[COL.RAPAT.ID] || '').trim(); if (!id) return;
    if (String(row[COL.RAPAT.STATUS] || 'Direncanakan').toLowerCase() !== 'direncanakan') return;
    const t = parseDateLoose_(row[COL.RAPAT.TANGGAL]); if (!t) return;
    const d = hariSelisih_(ctx.now, t);
    if (d === 0 || d === 1) rapat.push((d === 0 ? 'Hari ini ' : 'Besok ') + Utilities.formatDate(t, tz, 'HH:mm') + ' - ' + row[COL.RAPAT.NAMA] + ' @ ' + (row[COL.RAPAT.LOKASI] || '-'));
    if (d >= 0 && d <= 7 && !/^terkirim/i.test(String(row[COL.RAPAT.STATUS_PENGINGAT] || ''))) kalBelum.push(fmtTglSingkat_(t) + ' - ' + row[COL.RAPAT.NAMA]);
  });
  const shS = getSheetOrNull_('Surat_Tugas');
  if (shS) shS.getDataRange().getValues().slice(1).forEach(function (row) {
    const id = String(row[COL.ST.ID] || '').trim(); if (!id) return;
    const st = normStatusST_(row[COL.ST.STATUS]).toLowerCase(); if (st === 'batal') return;
    const mulai = parseDateLoose_(row[COL.ST.TGL_MULAI]), selesai = tglSelesaiEfektif_(row);
    const adaDok = !!(row[COL.ST.URL_DOCS] || row[COL.ST.URL_PDF]);
    if (!adaDok && mulai && hariSelisih_(ctx.now, mulai) <= 14 && hariSelisih_(ctx.now, mulai) >= 0) stBelumGen.push(id + ' - ' + row[COL.ST.JUDUL] + ' (mulai ' + fmtTglSingkat_(mulai) + ')');
    if (adaDok && String(row[COL.ST.STATUS_EMAIL] || 'Belum Dikirim') === 'Belum Dikirim') stBelumKirim.push(id + ' - ' + row[COL.ST.JUDUL]);
    if (!String(row[COL.ST.URL_BUKTI] || '').trim() && selesai && hariSelisih_(selesai, ctx.now) > 0) stTanpaBukti.push(id + ' - ' + row[COL.ST.JUDUL] + ' (selesai ' + fmtTglSingkat_(selesai) + ')');
  });
  const barisOtomasi = jobs.filter(function (j) { return j.key !== 'ringkasan'; }).map(function (j) {
    return '<tr><td style="padding:6px 10px;border-bottom:1px solid #edf2f7;">' + E(j.label) + '</td><td style="padding:6px 10px;text-align:center;border-bottom:1px solid #edf2f7;">' + j.terkirim +
      '</td><td style="padding:6px 10px;text-align:center;border-bottom:1px solid #edf2f7;">' + j.gagal + '</td><td style="padding:6px 10px;text-align:center;border-bottom:1px solid #edf2f7;">' + j.tertunda + '</td></tr>';
  }).join('');
  const kartu = function (n, teks, warn) {
    return '<td width="50%" style="padding:5px;"><div style="background:' + (warn && n > 0 ? '#fff7e6' : '#eef0ff') + ';border:1px solid ' + (warn && n > 0 ? '#f1d28a' : '#dfe4ee') + ';border-radius:10px;padding:12px 14px;"><div style="font-size:26px;font-weight:700;line-height:1.1;color:' + (warn && n > 0 ? '#7a4b00' : '#3b3f9a') + ';">' + n + '</div><div style="font-size:12px;color:#4a5568;margin-top:3px;">' + E(teks) + '</div></div></td>';
  };
  const isi = '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="margin:0 -5px 6px;"><tr>' + kartu(rapat.length, 'Rapat hari ini & besok', false) + kartu(stBelumGen.length, 'ST belum digenerate' + (stBelumGen.length ? ' (perlu tindakan)' : ''), true) + '</tr><tr>' +
    kartu(stBelumKirim.length, 'ST belum dikirim' + (stBelumKirim.length ? ' (perlu tindakan)' : ''), true) + kartu(stTanpaBukti.length, 'ST tanpa bukti' + (stTanpaBukti.length ? ' (perlu tindakan)' : ''), true) + '</tr></table>' +
    (barisOtomasi ? '<h4 style="margin:14px 0 6px;color:#1a202c;">Otomasi hari ini</h4><table style="width:100%;border-collapse:collapse;font-size:13px;"><tr style="background:#f7f8fc;"><th style="text-align:left;padding:6px 10px;">Jenis</th><th>Terkirim</th><th>Gagal</th><th>Tertunda</th></tr>' + barisOtomasi + '</table>' : '') +
    daftar('Rapat hari ini & besok', rapat.slice(0, 15), rapat.length) +
    daftar('Rapat 7 hari ke depan yang belum diundang lewat kalender', kalBelum.slice(0, 10), kalBelum.length) +
    daftar('Surat Tugas (mulai <= 14 hari) yang belum digenerate', stBelumGen.slice(0, 10), stBelumGen.length) +
    daftar('Surat Tugas sudah digenerate tetapi belum dikirim', stBelumKirim.slice(0, 10), stBelumKirim.length) +
    daftar('Surat Tugas selesai tanpa bukti laporan', stTanpaBukti.slice(0, 10), stTanpaBukti.length);
  const urlApp = urlAplikasi_();
  const html = emailTema_({ kategori: 'Ringkasan harian', judul: 'Ringkasan ' + tglHari, sapaan: 'Admin', isiHtml: isi,
    tombol: (urlApp && penerimaAdm) ? [{ teks: 'Buka Dasbor', url: urlApp }] : [], catatan: 'Atur pengiriman ringkasan di menu Otomasi.' });
  const plain = 'Ringkasan SIMRAPAT ' + tglHari + '\nRapat hari ini/besok: ' + rapat.length + '\nST belum digenerate: ' + stBelumGen.length + '\nST belum dikirim: ' + stBelumKirim.length + '\nST tanpa bukti: ' + stTanpaBukti.length;
  return { subject: '[SIMRAPAT] Ringkasan harian ' + tglHari, html: html, plain: plain };
}
function jobRingkasan_(ctx, cfg, jobs) {
  const r = laporanJob_('ringkasan', 'Ringkasan harian ke admin');
  const penerima = daftarPenerimaRingkasan_(cfg);
  if (!penerima.length) { r.catatan = 'Tidak ada penerima (belum ada Admin aktif).'; return r; }
  const hariIni = Utilities.formatDate(ctx.now, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const props = PropertiesService.getScriptProperties();
  if (!ctx.dryRun) {
    if (ctx.waktuHabis) { r.catatan = 'Menunggu otomasi lain selesai.'; return r; }
    if (props.getProperty('OTOMASI_LAST_RINGKASAN') === hariIni) { r.catatan = 'Sudah dikirim hari ini.'; return r; }
  }
  prosesItemOtomasi_(ctx, r, { id: 'ringkasan', judul: 'Ringkasan harian', tanggal: hariIni, penerima: penerima.length, ke: penerima.join(', ') }, 'ringkasan', function () {
    const m = susunRingkasan_(ctx, jobs, penerima.every(function (e) { return emailPenerimaAdmin_(e); }));
    GmailApp.sendEmail(penerima.join(','), brandTeks_(m.subject), brandTeks_(m.plain), { htmlBody: brandTeks_(m.html), name: getKontak_().sender });
    props.setProperty('OTOMASI_LAST_RINGKASAN', hariIni);
    return { success: true, message: 'Ringkasan dikirim ke ' + penerima.length + ' penerima.' };
  });
  return r;
}

function jalankanOtomasi_(opts) {
  opts = opts || {};
  const cfg = getOtomasiConfig_();
  const tz = Session.getScriptTimeZone();
  const now = nowDate_();
  const ctx = { now: now, dryRun: !!opts.dryRun, batas: Date.now() + 270000, waktuHabis: false, kuotaHabis: false };
  const props = PropertiesService.getScriptProperties();
  if (!ctx.dryRun) {
    const mulai = Number(props.getProperty('OTOMASI_RUNNING')) || 0;
    if (mulai && Date.now() - mulai < 600000) return { success: false, message: 'Otomasi sedang berjalan. Tunggu hingga selesai.' };
    props.setProperty('OTOMASI_RUNNING', String(Date.now()));
  }
  const prevUser = CURRENT_USER_;
  CURRENT_USER_ = SISTEM_USER_;
  try {
    const jobs = [];
    [['kalender', jobKalender_], ['rapatEmail', jobRapatEmail_], ['stIngat', jobStIngat_], ['tagih', jobTagih_], ['backup', jobBackup_]].forEach(function (p) {
      const aktif = cfg.aktif && cfg[p[0]].aktif;
      if (!ctx.dryRun && !aktif) return;                // jalan sungguhan: hanya jenis yang saklarnya hidup
      const r = p[1](ctx, cfg); r.aktif = aktif; jobs.push(r);
    });
    const akRing = cfg.aktif && cfg.ringkasan.aktif;
    if (ctx.dryRun || akRing) { const r = jobRingkasan_(ctx, cfg, jobs); r.aktif = akRing; jobs.push(r); }
    const hasil = { success: true, dryRun: ctx.dryRun, sumber: opts.sumber || 'manual', selesai: !ctx.waktuHabis, waktuHabis: ctx.waktuHabis,
                    kuotaHabis: ctx.kuotaHabis, waktu: Utilities.formatDate(now, tz, 'yyyy-MM-dd HH:mm'), jobs: jobs };
    if (!ctx.dryRun) {
      props.setProperty('OTOMASI_LAST', JSON.stringify({ waktu: hasil.waktu, sumber: hasil.sumber, selesai: hasil.selesai, kuotaHabis: ctx.kuotaHabis,
        jobs: jobs.map(function (j) { return { key: j.key, label: j.label, due: j.due, terkirim: j.terkirim, gagal: j.gagal, tertunda: j.tertunda, lewati: j.lewati, catatan: j.catatan }; }) }));
      if (opts.sumber === 'jadwal' && !ctx.waktuHabis) props.setProperty('OTOMASI_LAST_DATE', Utilities.formatDate(now, tz, 'yyyy-MM-dd'));
    }
    return hasil;
  } finally {
    CURRENT_USER_ = prevUser;
    if (!ctx.dryRun) props.deleteProperty('OTOMASI_RUNNING');
  }
}

// Dipanggil pemicu waktu (setiap jam). Aman dipanggil kapan saja: tidak melakukan apa pun bila saklar utama mati,
// belum masuk jam kirim, atau sudah selesai berjalan hari ini.
function otomasiTerjadwal(e) {
  try {
    resetExecutionCache_();
    const cfg = getOtomasiConfig_();
    if (!cfg.aktif) return;
    const now = nowDate_(), tz = Session.getScriptTimeZone();
    const jam = Number(Utilities.formatDate(now, tz, 'H'));
    if (jam < cfg.jam) return;
    const hariIni = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
    if (PropertiesService.getScriptProperties().getProperty('OTOMASI_LAST_DATE') === hariIni) return;
    jalankanOtomasi_({ dryRun: false, sumber: 'jadwal' });
  } catch (err) { logError_('otomasiTerjadwal', err); }
}
// Jalankan SEKALI dari editor Apps Script (Run) untuk memasang pemicu dan menyetujui izin baru.
function pasangPemicuOtomasiEditor() {
  assertOwnerRun_();
  const r = pasangPemicuOtomasi_();
  Logger.log(r.message);
}

// ==========================================
// 0d. FASE 2 (LANJUTAN): jeda dokumen, pemeriksa integritas data, notulen berformat (opt-in)
// ==========================================

// ---------- Jeda sesudah menyimpan dokumen (milidetik). Kosong di Pengaturan = nilai bawaan tiap lokasi. ----------
// jeda tunggu hanya perlu sebelum EKSPOR PDF (agar Docs selesai tersimpan); untuk keluaran Docs saja dilewati
function jedaJikaPdf_(defMs, perluPdf) { if (perluPdf) Utilities.sleep(jedaDokumen_(defMs)); }
function jedaDokumen_(defMs) {
  try {
    const v = parseInt((getSettings_().data || {}).jedaDokumen, 10);
    return isNaN(v) ? defMs : Math.max(0, Math.min(v, 15000));
  } catch (e) { return defMs; }
}

// ---------- Pemeriksa integritas data (HANYA-BACA; tidak mengubah apa pun) ----------
function periksaIntegritas_() {
  try {
    const temuan = [];
    const add = function (level, sheet, id, pesan) { temuan.push({ level: level, sheet: sheet, id: String(id === undefined || id === null ? '' : id), pesan: pesan }); };
    const rows = function (name) {
      const sh = getSheetOrNull_(name);
      if (!sh || sh.getLastRow() < 2) return [];
      return sh.getDataRange().getValues().slice(1).filter(function (r) { return String(r[0] === undefined || r[0] === null ? '' : r[0]).trim() !== ''; });
    };
    const bagi = function (s) {
      const p = String(s === undefined || s === null ? '' : s).split('|').map(function (x) { return x.trim(); });
      while (p.length && p[p.length - 1] === '') p.pop();
      return p;
    };
    const emailOk = function (e) { return /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(String(e || '').trim()); };
    const dupCek = function (sheet, ids) {
      const c = {};
      ids.forEach(function (id) { c[id] = (c[id] || 0) + 1; });
      Object.keys(c).forEach(function (id) { if (c[id] > 1) add('error', sheet, id, 'ID ganda (' + c[id] + 'x). Pencarian/ubah/hapus bisa mengenai baris yang salah.'); });
    };
    const diperiksa = {};

    // --- Pegawai
    const pgw = rows('Pegawai'); diperiksa.Pegawai = pgw.length;
    const emailPgw = {}, namaPgw = {};
    pgw.forEach(function (r) {
      const nama = String(r[COL.PEGAWAI.NAMA]).trim(), email = String(r[COL.PEGAWAI.EMAIL] || '').trim();
      if (!email) add('error', 'Pegawai', nama, 'Email kosong.');
      else if (!emailOk(email)) add('error', 'Pegawai', nama, 'Format email tidak valid: ' + email);
      if (email) emailPgw[email.toLowerCase()] = (emailPgw[email.toLowerCase()] || 0) + 1;
      namaPgw[nama.toLowerCase()] = (namaPgw[nama.toLowerCase()] || 0) + 1;
      if (!String(r[COL.PEGAWAI.NIK] || '').trim()) add('info', 'Pegawai', nama, 'NIK/NIP kosong (tampil "-" pada surat tugas).');
      if (!String(r[COL.PEGAWAI.KETERANGAN] || '').trim()) add('info', 'Pegawai', nama, 'Keterangan kosong (dipakai sebagai urutan cetak).');
    });
    Object.keys(emailPgw).forEach(function (e) { if (emailPgw[e] > 1) add('error', 'Pegawai', e, 'Email dipakai ' + emailPgw[e] + ' pegawai (seharusnya unik).'); });
    Object.keys(namaPgw).forEach(function (n) { if (namaPgw[n] > 1) add('warn', 'Pegawai', n, 'Nama kembar (' + namaPgw[n] + 'x). Ubah/hapus dan urutan cetak memakai NAMA sebagai kunci.'); });

    // --- Pejabat
    const pjb = rows('Pejabat'); diperiksa.Pejabat = pjb.length;
    const pjbC = {};
    pjb.forEach(function (r) {
      const jab = String(r[COL.PEJABAT.JABATAN] || '').trim(), nama = String(r[COL.PEJABAT.NAMA] || '').trim();
      if (!nama) add('error', 'Pejabat', jab, 'Nama pejabat kosong.');
      if (!jab) add('error', 'Pejabat', nama, 'Jabatan kosong.');
      const k = (jab + '|' + nama).toLowerCase(); pjbC[k] = (pjbC[k] || 0) + 1;
    });
    Object.keys(pjbC).forEach(function (k) { if (pjbC[k] > 1) add('warn', 'Pejabat', k.replace('|', ' - '), 'Data pejabat ganda.'); });

    // --- Rapat
    const rpt = rows('Rapat'); diperiksa.Rapat = rpt.length;
    const idRapat = {};
    dupCek('Rapat', rpt.map(function (r) { return String(r[COL.RAPAT.ID]).trim(); }));
    rpt.forEach(function (r) {
      const id = String(r[COL.RAPAT.ID]).trim(); idRapat[id] = true;
      const nm = bagi(r[COL.RAPAT.PESERTA_NAMA]), em = bagi(r[COL.RAPAT.PESERTA_EMAIL]);
      if (!parseDateLoose_(r[COL.RAPAT.TANGGAL])) add('error', 'Rapat', id, 'Tanggal/jam rapat tidak valid: "' + r[COL.RAPAT.TANGGAL] + '".');
      if (!nm.length) add('warn', 'Rapat', id, 'Tidak ada peserta.');
      if (nm.length !== em.length) add('warn', 'Rapat', id, 'Jumlah nama peserta (' + nm.length + ') berbeda dengan jumlah email (' + em.length + ').');
      const buruk = em.filter(function (e) { return !emailOk(e); });
      if (buruk.length) add('warn', 'Rapat', id, buruk.length + ' email peserta tidak valid (undangan kalender dilewati untuk email tsb).');
      const tak = em.filter(function (e) { return emailOk(e) && !emailPgw[e.toLowerCase()]; });
      if (tak.length) add('info', 'Rapat', id, tak.length + ' email peserta tidak ada di data Pegawai (mis. ' + tak.slice(0, 2).join(', ') + ').');
      const st = String(r[COL.RAPAT.STATUS] || 'Direncanakan').toLowerCase(), sp = String(r[COL.RAPAT.STATUS_PENGINGAT] || 'Belum'), ev = String(r[COL.RAPAT.EVENT_ID] || '').trim();
      if (ev && !/^terkirim/i.test(sp)) add('warn', 'Rapat', id, 'Ada ID event kalender tetapi status pengingat bukan "Terkirim".');
      if (/^terkirim/i.test(sp) && !ev) add('warn', 'Rapat', id, 'Status pengingat "Terkirim" tetapi ID event kalender kosong (event tidak bisa diubah/dibatalkan otomatis).');
      if (st === 'batal' && ev) add('warn', 'Rapat', id, 'Rapat Batal tetapi masih ada ID event kalender.');
    });

    // --- Bentrok jadwal rapat mendatang (peserta/pengundang yang sama atau ruang yang sama)
    try {
      bentrokAntarRapat_(nowDate_().getTime()).forEach(function (b) {
        const ket = b.alasan.map(function (a) { return a.jenis === 'peserta' ? 'peserta ' + a.nama.join(', ') + (a.jumlah > a.nama.length ? ' (+' + (a.jumlah - a.nama.length) + ')' : '') : 'ruang "' + a.nama[0] + '"'; }).join('; ');
        add('warn', 'Rapat', b.a.id + ' - ' + b.b.id, 'Jadwal bentrok (' + fmtRentangRapat_(b.a.mulai, b.a.akhir) + ' vs ' + fmtRentangRapat_(b.b.mulai, b.b.akhir) + '): ' + ket + '.');
      });
    } catch (e) { logError_('bentrokAntarRapat', e); }

    // --- Surat Tugas
    const stt = rows('Surat_Tugas'); diperiksa.Surat_Tugas = stt.length;
    dupCek('Surat_Tugas', stt.map(function (r) { return String(r[COL.ST.ID]).trim(); }));
    stt.forEach(function (r) {
      const id = String(r[COL.ST.ID]).trim();
      const nm = bagi(r[COL.ST.PESERTA_NAMA]), em = bagi(r[COL.ST.PESERTA_EMAIL]), nik = bagi(r[COL.ST.PESERTA_NIK]);
      if (nm.length !== nik.length) add('error', 'Surat_Tugas', id, 'Jumlah nama peserta (' + nm.length + ') berbeda dengan jumlah NIK (' + nik.length + '): NIK pada surat bisa tertukar.');
      if (nm.length !== em.length) add('warn', 'Surat_Tugas', id, 'Jumlah nama peserta (' + nm.length + ') berbeda dengan jumlah email (' + em.length + ').');
      const jml = Number(r[COL.ST.JML_PESERTA]) || 0;
      if (jml !== nm.length) add('warn', 'Surat_Tugas', id, 'Kolom Jml Peserta (' + jml + ') tidak sama dengan jumlah nama (' + nm.length + ').');
      const wajar = nm.length <= 1 ? '1_Orang' : (nm.length <= 5 ? '2_5_Orang' : 'Massal');
      if (String(r[COL.ST.JENIS_TEMPLATE] || '') !== wajar) add('warn', 'Surat_Tugas', id, 'Jenis template "' + r[COL.ST.JENIS_TEMPLATE] + '" tidak sesuai jumlah peserta (seharusnya ' + wajar + ').');
      const mulai = parseDateLoose_(r[COL.ST.TGL_MULAI]), selesai = parseDateLoose_(r[COL.ST.TGL_SELESAI]);
      if (!mulai) add('error', 'Surat_Tugas', id, 'Tanggal mulai tidak valid.');
      if (String(r[COL.ST.TGL_SELESAI] || '').trim() && !selesai) add('error', 'Surat_Tugas', id, 'Tanggal selesai tidak valid.');   // kosong diperbolehkan (tugas satu hari)
      if (mulai && selesai && selesai.getTime() < mulai.getTime()) add('error', 'Surat_Tugas', id, 'Tanggal selesai lebih awal dari tanggal mulai.');
      const jm = normJam_(r[COL.ST.JAM_MULAI]), js = normJam_(r[COL.ST.JAM_SELESAI]);
      if (!jm && mulai && hariSelisih_(nowDate_(), mulai) >= 0) add('warn', 'Surat_Tugas', id, 'Jam mulai tugas kosong (wajib untuk surat tugas baru).');
      if (String(r[COL.ST.JAM_SELESAI] || '').trim() && !js) add('warn', 'Surat_Tugas', id, 'Format jam selesai tidak valid.');
      if (jm && js && mulai && (!selesai || selesai.getTime() === mulai.getTime()) && js <= jm) add('error', 'Surat_Tugas', id, 'Jam selesai tidak setelah jam mulai pada tugas satu hari.');
      const status = normStatusST_(r[COL.ST.STATUS]), adaDok = !!(r[COL.ST.URL_DOCS] || r[COL.ST.URL_PDF]);
      if (status === 'Tergenerate' && !adaDok) add('warn', 'Surat_Tugas', id, 'Status "Tergenerate" tetapi tidak ada tautan Docs/PDF.');
      if (!String(r[COL.ST.PEJABAT_NAMA] || '').trim()) add('warn', 'Surat_Tugas', id, 'Pejabat penandatangan kosong.');
      const pe = String(r[COL.ST.PEMINTA_EMAIL] || '').trim();
      if (pe && !emailOk(pe)) add('warn', 'Surat_Tugas', id, 'Email peminta tidak valid: ' + pe);
      if (!pe) add('info', 'Surat_Tugas', id, 'Email peminta kosong (tidak bisa dikirimi surat/tagihan).');
      if (status === 'Terlaksana' && !String(r[COL.ST.URL_BUKTI] || '').trim()) add('info', 'Surat_Tugas', id, 'Status Terlaksana tanpa bukti laporan.');
    });

    // --- Surat Tugas Panitia
    const stp = rows('Surat_Tugas_Panitia'); diperiksa.Surat_Tugas_Panitia = stp.length;
    dupCek('Surat_Tugas_Panitia', stp.map(function (r) { return String(r[COL.STP.ID]).trim(); }));
    stp.forEach(function (r) {
      const id = String(r[COL.STP.ID]).trim();
      const nm = bagi(r[COL.STP.PESERTA_NAMA]), nik = bagi(r[COL.STP.PESERTA_NIK]), tg = String(r[COL.STP.PESERTA_TUGAS] || '').split('|');
      if (nm.length !== nik.length) add('error', 'Surat_Tugas_Panitia', id, 'Jumlah nama (' + nm.length + ') berbeda dengan jumlah NIK (' + nik.length + ').');
      if (nm.length !== tg.length) add('error', 'Surat_Tugas_Panitia', id, 'Jumlah nama (' + nm.length + ') berbeda dengan jumlah tugas (' + tg.length + '): tugas bisa tertukar.');
      if ((Number(r[COL.STP.JML_PESERTA]) || 0) !== nm.length) add('warn', 'Surat_Tugas_Panitia', id, 'Kolom Jml Peserta tidak sama dengan jumlah nama.');
      if (!parseDateLoose_(r[COL.STP.TGL_MULAI]) || !parseDateLoose_(r[COL.STP.TGL_SELESAI])) add('error', 'Surat_Tugas_Panitia', id, 'Tanggal mulai/selesai tidak valid.');
      if (!String(r[COL.STP.PEJABAT_NAMA] || '').trim()) add('warn', 'Surat_Tugas_Panitia', id, 'Pejabat kosong.');
    });

    // --- Notulen
    const ntl = rows('Notulen'); diperiksa.Notulen = ntl.length;
    dupCek('Notulen', ntl.map(function (r) { return String(r[COL.NOTULEN.ID]).trim(); }));
    ntl.forEach(function (r) {
      const id = String(r[COL.NOTULEN.ID]).trim(), ir = String(r[COL.NOTULEN.ID_RAPAT] || '').trim();
      if (ir && !idRapat[ir]) add('warn', 'Notulen', id, 'Rapat "' + ir + '" tidak ditemukan (rapat sudah dihapus?).');
      if (String(r[COL.NOTULEN.ISI] || '').length > 45000) add('warn', 'Notulen', id, 'Isi mendekati batas 50.000 karakter per sel Spreadsheet (mis. gambar tertempel).');
    });

    // --- Users
    const usr = rows('Users'); diperiksa.Users = usr.length;
    const emU = {}; let adminAktif = 0;
    usr.forEach(function (r) {
      const e = String(r[COL.USERS.EMAIL]).trim().toLowerCase(); emU[e] = (emU[e] || 0) + 1;
      const role = String(r[COL.USERS.ROLE] || ''), aktif = String(r[COL.USERS.STATUS] || 'Aktif') === 'Aktif';
      if (VALID_ROLES_.indexOf(role) === -1) add('warn', 'Users', e, 'Role tidak dikenal: "' + role + '".');
      if (isAdm_(role) && aktif) adminAktif++;
      if (!emailOk(e)) add('error', 'Users', e, 'Format email tidak valid.');
    });
    Object.keys(emU).forEach(function (e) { if (emU[e] > 1) add('error', 'Users', e, 'Email user ganda.'); });
    if (usr.length && adminAktif === 0) add('error', 'Users', '', 'Tidak ada Admin aktif.');

    // --- Pengaturan & otomasi
    try {
      const s = getSettings_().data || {};
      const wajib = [['folderId', 'Folder berkas'], ['templateLengkap', 'Template berkas lengkap'], ['templateHadir', 'Template daftar hadir'], ['templateNotulen', 'Template notulen'], ['folderNotulen', 'Folder notulen'],
        ['stTmpl1', 'Template ST 1 orang'], ['stTmpl5', 'Template ST 2-5 orang'], ['stTmplMassal', 'Template ST massal'], ['stFolderGen', 'Folder hasil ST'], ['stpTmplID', 'Template ST Panitia (ID)'], ['stpFolderGen', 'Folder hasil ST Panitia']];
      const kosong = wajib.filter(function (w) { return !String(s[w[0]] || '').trim(); }).map(function (w) { return w[1]; });
      if (kosong.length) add('info', 'Pengaturan', '', 'Belum diisi: ' + kosong.join(', ') + '.');
    } catch (e) {}
    try {
      if (getOtomasiConfig_().aktif && getPemicuOtomasi_().length === 0) add('warn', 'Otomasi', '', 'Saklar utama aktif tetapi pemicu terjadwal belum terpasang (tidak akan berjalan).');
    } catch (e) {}

    const urut = { error: 0, warn: 1, info: 2 };
    temuan.sort(function (a, b) { return urut[a.level] - urut[b.level] || (a.sheet < b.sheet ? -1 : a.sheet > b.sheet ? 1 : 0); });
    const ringkas = { error: 0, warn: 0, info: 0 };
    temuan.forEach(function (t) { ringkas[t.level]++; });
    try { PropertiesService.getScriptProperties().setProperty('INTEGRITAS_LAST', JSON.stringify({ waktu: nowStr_(), error: ringkas.error, warn: ringkas.warn })); } catch (e) {}   // untuk dashboard Admin
    return { success: true, waktu: nowStr_(), diperiksa: diperiksa, ringkas: ringkas, total: temuan.length, dipotong: temuan.length > 500, temuan: temuan.slice(0, 500) };
  } catch (e) { logError_('periksaIntegritas', e); return { success: false, message: e.message }; }
}

// ---------- Notulen berformat (opt-in: Pengaturan "Notulen_Format" = BERFORMAT) ----------
function getNotulenFormat_() {
  try { return String((getSettings_().data || {}).notulenFormat || 'POLOS').toUpperCase() === 'BERFORMAT' ? 'BERFORMAT' : 'POLOS'; }
  catch (e) { return 'POLOS'; }
}
function decodeEntitas_(s) {
  return String(s).replace(/&nbsp;/g, ' ').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&#39;|&apos;/g, "'")
    .replace(/&#(\d+);/g, function (m, n) { return String.fromCharCode(Number(n)); })
    .replace(/&#x([0-9a-f]+);/gi, function (m, h) { return String.fromCharCode(parseInt(h, 16)); })
    .replace(/&amp;/g, '&');
}
const WARNA_NAMA_ = { black: '#000000', white: '#ffffff', red: '#ff0000', green: '#008000', blue: '#0000ff', yellow: '#ffff00', orange: '#ffa500', purple: '#800080', gray: '#808080', grey: '#808080', maroon: '#800000', navy: '#000080', teal: '#008080', silver: '#c0c0c0', lime: '#00ff00', aqua: '#00ffff', cyan: '#00ffff', fuchsia: '#ff00ff', magenta: '#ff00ff' };
function normWarna_(c) {
  c = String(c || '').trim().toLowerCase();
  let m = c.match(/^#([0-9a-f]{6})$/); if (m) return '#' + m[1];
  m = c.match(/^#([0-9a-f]{3})$/); if (m) return '#' + m[1].split('').map(function (x) { return x + x; }).join('');
  m = c.match(/^rgba?\(\s*(\d{1,3})\s*,\s*(\d{1,3})\s*,\s*(\d{1,3})/);
  if (m) return '#' + [m[1], m[2], m[3]].map(function (x) { return ('0' + Math.min(255, Number(x)).toString(16)).slice(-2); }).join('');
  return WARNA_NAMA_[c] || null;
}
function parseGayaCss_(str) {
  const o = {};
  String(str || '').split(';').forEach(function (d) { const i = d.indexOf(':'); if (i > 0) o[d.slice(0, i).trim().toLowerCase()] = d.slice(i + 1).trim(); });
  return o;
}
function parseAtribut_(s) {
  const o = {}, re = /([a-zA-Z_:][-\w:.]*)\s*=\s*("([^"]*)"|'([^']*)'|([^\s"'>]+))/g;
  let m;
  while ((m = re.exec(s))) o[m[1].toLowerCase()] = m[3] !== undefined ? m[3] : (m[4] !== undefined ? m[4] : m[5]);
  return o;
}

// HTML (subset yang dihasilkan editor notulen) -> daftar blok netral. FUNGSI MURNI: tidak menyentuh Docs.
// blok: {t:'p'|'h'|'li', runs:[{text,bold,italic,underline,strike,sup,sub,color,bg,href}], align, level, ordered, listKey} | {t:'table', rows:[[{runs,header}]]} | {t:'hr'}
function htmlToBlocks_(html) {
  const blocks = [];
  const tokRe = /<!--[\s\S]*?-->|<(\/?)([a-zA-Z][a-zA-Z0-9]*)((?:[^>"']|"[^"]*"|'[^']*')*)>|([^<]+|<)/g;
  const VOID = { br: 1, hr: 1, img: 1, input: 1, meta: 1, link: 1 };
  const stack = [];
  let gaya = {}, cur = null, tabel = null, baris = null, sel = null, skip = null, listSeq = 0;
  const listStack = [];
  const mulai = function (p) { cur = Object.assign({ runs: [] }, p); };
  const rapikan = function (r) {
    while (r.length && /^\s*$/.test(r[0].text)) r.shift();
    if (r.length) r[0].text = r[0].text.replace(/^\s+/, '');
    while (r.length && /^\s*$/.test(r[r.length - 1].text)) r.pop();
    if (r.length) r[r.length - 1].text = r[r.length - 1].text.replace(/\s+$/, '');
  };
  const tutupTabel = function () {
    if (!tabel) return;
    tabel.rows.forEach(function (r) { r.forEach(function (c) { rapikan(c.runs); }); });
    blocks.push({ t: 'table', rows: tabel.rows });
  };
  const tutup = function () {
    if (!cur) return;
    rapikan(cur.runs);
    if (cur.runs.length) blocks.push(cur);
    cur = null;
  };
  const tambah = function (t) {
    t = decodeEntitas_(t).replace(/[\r\n\t ]+/g, ' ');
    if (!t) return;
    let tg = sel || cur;
    if (!tg) { if (t.trim() === '') return; mulai({ t: 'p' }); tg = cur; }
    const last = tg.runs[tg.runs.length - 1];
    if (last && /\s$/.test(last.text)) t = t.replace(/^ /, '');
    if (!t) return;
    tg.runs.push(Object.assign({ text: t }, gaya));
  };
  let m;
  while ((m = tokRe.exec(String(html === undefined || html === null ? '' : html)))) {
    if (m[0].indexOf('<!--') === 0) continue;
    if (m[4] !== undefined) { if (!skip) tambah(m[4]); continue; }
    const penutup = m[1] === '/', tag = m[2].toLowerCase(), attrRaw = m[3] || '';
    if (skip) { if (penutup && tag === skip) skip = null; continue; }
    if (!penutup) {
      if (tag === 'script' || tag === 'style') { skip = tag; continue; }
      const a = parseAtribut_(attrRaw), st = parseGayaCss_(a.style);
      const align = String(st['text-align'] || a.align || '').toLowerCase() || null;
      if (tag === 'p' || tag === 'div') { if (sel) tambah(' '); else { tutup(); mulai({ t: 'p', align: align }); } }
      else if (tag === 'br') { if (sel) tambah(' '); else if (cur) { const al = cur.align; tutup(); mulai({ t: 'p', align: al }); } }
      else if (/^h[1-6]$/.test(tag)) { if (!sel) { tutup(); mulai({ t: 'h', level: Number(tag.charAt(1)), align: align }); } }
      else if (tag === 'ul' || tag === 'ol') { tutup(); listStack.push({ ordered: tag === 'ol', id: ++listSeq }); }
      else if (tag === 'li') { if (!sel) { tutup(); const L = listStack[listStack.length - 1] || { ordered: false, id: ++listSeq }; mulai({ t: 'li', ordered: L.ordered, level: Math.max(0, Math.min(listStack.length - 1, 7)), listKey: L.id, align: align }); } }
      else if (tag === 'table') { tutup(); tabel = { rows: [] }; }
      else if (tag === 'tr') { if (tabel) { baris = []; tabel.rows.push(baris); } }
      else if (tag === 'td' || tag === 'th') { if (tabel) { if (!baris) { baris = []; tabel.rows.push(baris); } sel = { runs: [], header: tag === 'th' }; baris.push(sel); } }
      else if (tag === 'hr') { tutup(); blocks.push({ t: 'hr' }); }
      if (VOID[tag]) continue;
      const g2 = Object.assign({}, gaya);
      if (tag === 'b' || tag === 'strong' || tag === 'th') g2.bold = true;
      if (tag === 'i' || tag === 'em') g2.italic = true;
      if (tag === 'u') g2.underline = true;
      if (tag === 's' || tag === 'strike' || tag === 'del') g2.strike = true;
      if (tag === 'sup') g2.sup = true;
      if (tag === 'sub') g2.sub = true;
      if (tag === 'a' && a.href && /^(https?:|mailto:)/i.test(decodeEntitas_(a.href))) g2.href = decodeEntitas_(a.href);
      if (tag === 'font' && a.color) { const c = normWarna_(a.color); if (c) g2.color = c; }
      if (st.color) { const c = normWarna_(st.color); if (c) g2.color = c; }
      const bg = st['background-color'] || st.background; if (bg) { const c = normWarna_(bg); if (c) g2.bg = c; }
      const fw = String(st['font-weight'] || '').toLowerCase(); if (fw === 'bold' || fw === 'bolder' || Number(fw) >= 600) g2.bold = true;
      if (String(st['font-style'] || '').toLowerCase() === 'italic') g2.italic = true;
      const td = String(st['text-decoration'] || '').toLowerCase(); if (td.indexOf('underline') !== -1) g2.underline = true; if (td.indexOf('line-through') !== -1) g2.strike = true;
      stack.push({ tag: tag, gaya: gaya });
      gaya = g2;
    } else {
      let i = stack.length - 1;
      while (i >= 0 && stack[i].tag !== tag) i--;
      if (i >= 0) { gaya = stack[i].gaya; stack.length = i; }
      if (tag === 'p' || tag === 'div' || /^h[1-6]$/.test(tag) || tag === 'li') { if (!sel) tutup(); }
      else if (tag === 'ul' || tag === 'ol') { tutup(); listStack.pop(); }
      else if (tag === 'td' || tag === 'th') { sel = null; }
      else if (tag === 'tr') { baris = null; }
      else if (tag === 'table') { tutup(); tutupTabel(); tabel = null; baris = null; sel = null; }
    }
  }
  tutup();
  tutupTabel();
  return blocks;
}

function terapkanRuns_(par, runs) {
  const tx = par.editAsText();
  runs.forEach(function (r) {
    if (!r.text) return;
    const a = tx.getText().length;
    tx.appendText(r.text);
    const b = a + r.text.length - 1;
    tx.setBold(a, b, !!r.bold); tx.setItalic(a, b, !!r.italic); tx.setUnderline(a, b, !!r.underline || !!r.href); tx.setStrikethrough(a, b, !!r.strike);
    tx.setTextAlignment(a, b, r.sup ? DocumentApp.TextAlignment.SUPERSCRIPT : (r.sub ? DocumentApp.TextAlignment.SUBSCRIPT : DocumentApp.TextAlignment.NORMAL));
    if (r.color) tx.setForegroundColor(a, b, r.color);
    if (r.bg) tx.setBackgroundColor(a, b, r.bg);
    if (r.href) tx.setLinkUrl(a, b, r.href);
  });
}
function alignDocs_(a) {
  const H = DocumentApp.HorizontalAlignment;
  return a === 'center' ? H.CENTER : a === 'right' ? H.RIGHT : (a === 'justify' || a === 'full') ? H.JUSTIFY : a === 'left' ? H.LEFT : null;
}
// menyisipkan satu blok pada `idx` di dalam container; mengembalikan indeks berikutnya
function tulisBlokNotulen_(container, idx, b, listItems) {
  if (b.t === 'hr') { container.insertHorizontalRule(idx); return idx + 1; }
  if (b.t === 'table') {
    const lebar = Math.max.apply(null, b.rows.map(function (r) { return r.length; }).concat([1]));
    const cells = b.rows.map(function (r) { const x = []; for (let i = 0; i < lebar; i++) x.push(''); return x; });
    const tbl = container.insertTable(idx, cells);
    b.rows.forEach(function (r, ri) {
      r.forEach(function (c, ci) {
        const par = tbl.getCell(ri, ci).getChild(0).asParagraph();
        terapkanRuns_(par, c.runs);
      });
    });
    return idx + 1;
  }
  if (b.t === 'li') {
    const item = container.insertListItem(idx, '');
    item.setGlyphType(b.ordered ? DocumentApp.GlyphType.NUMBER : DocumentApp.GlyphType.BULLET);
    item.setNestingLevel(b.level || 0);
    if (listItems[b.listKey]) item.setListId(listItems[b.listKey]); else listItems[b.listKey] = item;   // nomor berlanjut dalam satu daftar
    const al = alignDocs_(b.align); if (al) item.setAlignment(al);
    terapkanRuns_(item, b.runs);
    return idx + 1;
  }
  const par = container.insertParagraph(idx, '');
  const HD = DocumentApp.ParagraphHeading;
  par.setHeading(b.t === 'h' ? [HD.HEADING1, HD.HEADING1, HD.HEADING2, HD.HEADING3, HD.HEADING4, HD.HEADING5, HD.HEADING6][b.level] : HD.NORMAL);
  const al = alignDocs_(b.align); if (al) par.setAlignment(al);
  terapkanRuns_(par, b.runs);
  return idx + 1;
}
// Mengganti paragraf placeholder dengan blok berformat. false = tidak ada yang diubah (pakai jalur teks polos).
// Parsing dilakukan LEBIH DULU (murni) sehingga HTML yang rusak tidak pernah menyentuh dokumen.
function sisipkanHtmlNotulen_(body, placeholder, html) {
  const blocks = htmlToBlocks_(html);
  if (!blocks.length) return false;
  const found = body.findText(placeholder);
  if (!found) return false;
  const textEl = found.getElement().asText();
  let par = textEl.getParent();
  while (par && par.getType() !== DocumentApp.ElementType.PARAGRAPH && par.getType() !== DocumentApp.ElementType.LIST_ITEM) par = par.getParent();
  if (!par) return false;
  const container = par.getParent();
  let idx = container.getChildIndex(par);
  const hanya = String(par.getText()).trim() === placeholder;
  if (!hanya) { textEl.deleteText(found.getStartOffset(), found.getEndOffsetInclusive()); idx = idx + 1; }
  const listItems = {};
  blocks.forEach(function (b) { idx = tulisBlokNotulen_(container, idx, b, listItems); });
  if (hanya) { if (container.getChildIndex(par) < container.getNumChildren() - 1) par.removeFromParent(); else par.clear(); }
  return true;
}

// ==========================================
// 0e. DURASI & BENTROK RAPAT, JAM/TANGGAL TUGAS SURAT TUGAS, LAPORAN ST, RIWAYAT PEGAWAI, EKSPOR EXCEL
// ==========================================

// ---------- Helper umum ----------
function ensureMaxColumns_(sheet, n) {
  if (sheet.getMaxColumns() < n) sheet.insertColumnsAfter(sheet.getMaxColumns(), n - sheet.getMaxColumns());
}
// kolom teks (jam "09:00" tidak boleh berubah jadi nilai waktu oleh Spreadsheet)
function pastikanKolomTeks_(sheet, col0, label) {
  try {
    ensureMaxColumns_(sheet, col0 + 1);
    ensureHeader_(sheet, col0, label);
    const r = sheet.getRange(2, col0 + 1, Math.max(sheet.getMaxRows() - 1, 1), 1);
    if (r.getNumberFormat() !== '@') r.setNumberFormat('@');
  } catch (e) { logError_('pastikanKolomTeks', e); }
}

// ══════════════════════════════════════════════
// TANGGAL HIJRIYAH (Umm al-Qura). Bisa diedit manual di form; disimpan di kolom khusus tiap sheet.
// Kolom Hijriyah memakai indeks tetap (jauh di kanan) agar tidak bertabrakan dengan kolom data lain.
// ══════════════════════════════════════════════
const HJ_BULAN_ = ['Muharam', 'Safar', 'Rabiulawal', 'Rabiulakhir', 'Jumadilawal', 'Jumadilakhir', 'Rajab', 'Syakban', 'Ramadan', 'Syawal', 'Zulkaidah', 'Zulhijah'];
const HJ_KOL_ = {                                    // indeks kolom (basis 0)
  RAPAT: { tanggal: 26, tanggal_surat: 27 },
  ST:    { tgl_surat: 36, tgl_mulai: 37, tgl_selesai: 38 },
  STP:   { tgl_surat: 21, tgl_mulai: 22, tgl_selesai: 23 },
  NS:    { tanggal: 23, keg_tgl: 24 },
  PR:    { tanggal: 16 }
};
const HJ_LABEL_ = { tanggal: 'Hijriyah Tanggal', tanggal_surat: 'Hijriyah Tgl Surat', tgl_surat: 'Hijriyah Tgl Surat', tgl_mulai: 'Hijriyah Tgl Mulai', tgl_selesai: 'Hijriyah Tgl Selesai', keg_tgl: 'Hijriyah Tgl Kegiatan' };

// Konversi Masehi -> Hijriyah. Utama: Intl (islamic-umalqura). Cadangan: algoritma tabular (selisih maks. ±1 hari).
function hjHitung_(y, m, d) {
  try {
    const f = new Intl.DateTimeFormat('en-u-ca-islamic-umalqura-nu-latn', { day: 'numeric', month: 'numeric', year: 'numeric', timeZone: 'UTC' });
    const o = {};
    f.formatToParts(new Date(Date.UTC(y, m - 1, d, 12))).forEach(function (p) { o[p.type] = parseInt(p.value, 10); });
    if (o.year >= 1300 && o.year <= 1700 && o.month >= 1 && o.month <= 12 && o.day >= 1 && o.day <= 30) return { y: o.year, m: o.month, d: o.day };
  } catch (e) {}
  const a = Math.floor((m - 14) / 12);
  const jd = Math.floor((1461 * (y + 4800 + a)) / 4) + Math.floor((367 * (m - 2 - 12 * a)) / 12) - Math.floor((3 * Math.floor((y + 4900 + a) / 100)) / 4) + d - 32075;
  let l = jd - 1948440 + 10632;
  const n = Math.floor((l - 1) / 10631);
  l = l - 10631 * n + 354;
  const j = Math.floor((10985 - l) / 5316) * Math.floor((50 * l) / 17719) + Math.floor(l / 5670) * Math.floor((43 * l) / 15238);
  l = l - Math.floor((30 - j) / 15) * Math.floor((17719 * j) / 50) - Math.floor(j / 16) * Math.floor((15238 * j) / 43) + 29;
  const hm = Math.floor((24 * l) / 709);
  return { y: 30 * n + j - 30, m: hm, d: l - Math.floor((709 * hm) / 24) };
}
// v: 'yyyy-MM-dd' (boleh berekor jam / 'T'), atau objek Date. Hasil: "12 Rabiulakhir 1448 H" atau '' bila tidak valid.
function hijriDariTanggal_(v) {
  try {
    let y, m, d;
    if (v instanceof Date) {
      if (isNaN(v.getTime())) return '';
      const s = Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd').split('-');
      y = +s[0]; m = +s[1]; d = +s[2];
    } else {
      const mm = String(v === null || v === undefined ? '' : v).match(/(\d{4})-(\d{1,2})-(\d{1,2})/);
      if (mm) { y = +mm[1]; m = +mm[2]; d = +mm[3]; }
      else {
        const dt = v ? parseDateLoose_(v) : null;                  // format lain di sel (mis. dd/MM/yyyy)
        if (!dt || isNaN(dt.getTime())) return '';
        return hijriDariTanggal_(dt);
      }
    }
    if (y < 1900 || y > 2100 || m < 1 || m > 12 || d < 1 || d > 31) return '';
    const h = hjHitung_(y, m, d);
    return h.d + ' ' + HJ_BULAN_[h.m - 1] + ' ' + h.y + ' H';
  } catch (e) { return ''; }
}
function hjBersih_(t) {
  return String(t === null || t === undefined ? '' : t).replace(/^[=+\-@\s]+/, '').replace(/\s+/g, ' ').trim().slice(0, 60);
}
// Tulis kolom Hijriyah sebuah baris. tgl = {kunci: tanggalMasehi}; hj = {kunci: teksHijriyah} dari form (kosong -> dihitung otomatis).
// hj === undefined (klien lama) -> hanya mengisi sel yang masih kosong, tidak menimpa hasil edit manual.
function hjTulis_(sheet, row, tipe, tgl, hj) {
  try {
    const kol = HJ_KOL_[tipe];
    const keys = Object.keys(kol).filter(function (k) { return tgl && (k in tgl); });
    if (!keys.length) return;
    const idx = Object.keys(kol).map(function (k) { return kol[k]; });
    const c0 = Math.min.apply(null, idx), c1 = Math.max.apply(null, idx), n = c1 - c0 + 1;
    ensureMaxColumns_(sheet, c1 + 1);
    // satu baca + satu tulis untuk sel Hijriyah (dulu: baca/tulis per sel + cek header per sel)
    const rng = sheet.getRange(row, c0 + 1, 1, n);
    const cur = rng.getValues()[0];
    let ubah = false;
    keys.forEach(function (k) {
      const pos = kol[k] - c0;
      if (hj === undefined && String(cur[pos] || '').trim()) return;
      let teks = '';
      if (String(tgl[k] === null || tgl[k] === undefined ? '' : tgl[k]).trim()) {     // tanggal kosong -> Hijriyah ikut kosong
        teks = hjBersih_(hj ? hj[k] : '');
        if (!teks) teks = hijriDariTanggal_(tgl[k]);
      }
      if (cur[pos] !== teks) { cur[pos] = teks; ubah = true; }
    });
    if (ubah) rng.setValues([cur]);
    const hr = sheet.getRange(1, c0 + 1, 1, n), hv = hr.getValues()[0];
    let hubah = false;
    keys.forEach(function (k) { const pos = kol[k] - c0; if (hv[pos] === '') { hv[pos] = HJ_LABEL_[k]; hubah = true; } });
    if (hubah) hr.setValues([hv]);
  } catch (e) { logError_('hjTulis', e); }
}
// Baca teks Hijriyah tersimpan dari satu baris -> {kunci: teks}
function hjBaca_(r, tipe) {
  const kol = HJ_KOL_[tipe], o = {};
  Object.keys(kol).forEach(function (k) { o[k] = r.length > kol[k] && r[kol[k]] ? String(r[kol[k]]) : ''; });
  return o;
}
// Teks untuk dokumen: tersimpan (bisa hasil edit manual) -> bila kosong dihitung dari tanggal Masehi
function hjUntukDokumen_(r, tipe, kunci, tanggal) {
  const t = hjBaca_(r, tipe)[kunci];
  return t || hijriDariTanggal_(tanggal);
}


// Isi kolom Hijriyah untuk data lama (hanya sel yang masih kosong; hasil edit manual tidak disentuh)
function isiHijriyahDataLama_() {
  const peta = [
    ['RAPAT', 'Rapat', { tanggal: COL.RAPAT.TANGGAL, tanggal_surat: COL.RAPAT.TANGGAL_SURAT }],
    ['ST', 'Surat_Tugas', { tgl_surat: COL.ST.TGL_SURAT, tgl_mulai: COL.ST.TGL_MULAI, tgl_selesai: COL.ST.TGL_SELESAI }],
    ['STP', 'Surat_Tugas_Panitia', { tgl_surat: COL.STP.TGL_SURAT, tgl_mulai: COL.STP.TGL_MULAI, tgl_selesai: COL.STP.TGL_SELESAI }],
    ['NS', NS_SHEET_, { tanggal: COL.NS.TANGGAL, keg_tgl: COL.NS.KEG_TGL }],
    ['PR', PR_SHEET_, { tanggal: COL.PR.TANGGAL }]
  ];
  let diisi = 0; const rinci = [];
  peta.forEach(function (p) {
    const sh = getSheetOrNull_(p[1]);
    if (!sh || sh.getLastRow() < 2) return;
    const n = sh.getLastRow() - 1, kol = HJ_KOL_[p[0]];
    const maksKol = Math.max.apply(null, Object.keys(kol).map(function (k) { return kol[k]; })) + 1;
    ensureMaxColumns_(sh, maksKol);
    const data = sh.getRange(2, 1, n, Math.max(sh.getLastColumn(), maksKol)).getValues();
    let sheetDiisi = 0;
    Object.keys(p[2]).forEach(function (k) {
      const out = []; let ubah = false;
      data.forEach(function (r) {
        const lama = r[kol[k]] === undefined || r[kol[k]] === null ? '' : r[kol[k]];
        if (String(lama).trim() || !r[0]) { out.push([lama]); return; }
        const t = hijriDariTanggal_(r[p[2][k]]);
        if (t) { out.push([t]); ubah = true; sheetDiisi++; } else out.push([lama]);
      });
      if (ubah) { sh.getRange(2, kol[k] + 1, n, 1).setValues(out); ensureHeader_(sh, kol[k], HJ_LABEL_[k]); }
    });
    diisi += sheetDiisi;
    rinci.push(p[1] + ': ' + sheetDiisi);
  });
  bumpDataVersion_();
  return { success: true, message: diisi + ' isian Hijriyah diisi (' + (rinci.join(', ') || 'tidak ada data') + ').' };
}

// ---------- Durasi rapat ----------
function durasiRapat_(v) {
  const n = parseInt(v, 10);
  return isNaN(n) ? 60 : Math.max(5, Math.min(1440, n));      // bawaan 60 menit (perilaku lama)
}
function jamAkhirRapat_(mulai, durMenit) {
  return Utilities.formatDate(new Date(mulai.getTime() + durMenit * 60000), Session.getScriptTimeZone(), 'HH:mm');
}

// ---------- Jam & rentang tugas (Surat Tugas) ----------
function normJam_(v) {
  if (v === null || v === undefined || v === '') return '';
  if (v instanceof Date) {
    try { return Utilities.formatDate(v, getSpreadsheet_().getSpreadsheetTimeZone(), 'HH:mm'); } catch (e) { return ''; }
  }
  const m = String(v).trim().match(/^(\d{1,2})\s*[:.]\s*(\d{2})/);
  if (!m) return '';
  const h = Number(m[1]), mi = Number(m[2]);
  if (h > 23 || mi > 59) return '';
  return (h < 10 ? '0' : '') + h + ':' + m[2];
}
function normZona_(v) { const z = String(v === null || v === undefined ? '' : v).trim().toUpperCase(); return (z === 'WITA' || z === 'WIT') ? z : 'WIB'; }
function jamKeMenit_(j) { const m = /^(\d{2}):(\d{2})$/.exec(String(j || '')); return m ? Number(m[1]) * 60 + Number(m[2]) : null; }
function validasiRentangTugas_(tglMulai, tglSelesai, jamMulai, jamSelesai) {
  if (tglSelesai && String(tglSelesai) < String(tglMulai)) return 'Tanggal selesai tidak boleh sebelum tanggal mulai.';
  if (jamSelesai && (!tglSelesai || String(tglSelesai) === String(tglMulai))) {
    const a = jamKeMenit_(jamMulai), b = jamKeMenit_(jamSelesai);
    if (a !== null && b !== null && b <= a) return 'Jam selesai harus setelah jam mulai (untuk tugas satu hari).';
  }
  return '';
}
function tglSelesaiEfektif_(row) {          // tanggal selesai kosong = tugas satu hari (selesai = mulai)
  return parseDateLoose_(row[COL.ST.TGL_SELESAI]) || parseDateLoose_(row[COL.ST.TGL_MULAI]);
}
// teks "Mulai"/"Selesai" untuk email: tidak pernah menampilkan baris kosong yang membingungkan
function waktuTugasEmail_(row, fmt) {
  const tM = parseDateLoose_(row[COL.ST.TGL_MULAI]), tS = parseDateLoose_(row[COL.ST.TGL_SELESAI]);
  const jM = normJam_(row[COL.ST.JAM_MULAI]), jS = normJam_(row[COL.ST.JAM_SELESAI]);
  const adaS = !!(tS && tM && tS.getTime() !== tM.getTime());
  const z = normZona_(row[COL.ST.ZONA]);
  const mulai = fmt(row[COL.ST.TGL_MULAI]) + (jM ? ', ' + jM + ' ' + z : '');
  const selesai = adaS ? fmt(row[COL.ST.TGL_SELESAI]) + (jS ? ', ' + jS + ' ' + z : '')
                       : (jS ? fmt(row[COL.ST.TGL_MULAI]) + ', ' + jS + ' ' + z : '-');
  return { mulai: mulai, selesai: selesai };
}
// Mengisi placeholder tanggal & jam tugas pada dokumen Surat Tugas.
//  {{TANGGAL_TUGAS_ST}}  = "mulai" bila tanggal selesai kosong/sama, selain itu "mulai - selesai"
//  {{JAM_TUGAS_ST}}      = "09:00 WIB" atau "09:00 - 12:00 WIB" (WIB/WITA/WIT sesuai zona waktu ST); {{ZONA_WAKTU_ST}} = zonanya saja
//  {{TANGGAL_MULAI_ST}}, {{TANGGAL_SELESAI_ST}}, {{JAM_MULAI_ST}}, {{JAM_SELESAI_ST}}  (template lama tetap berfungsi;
//  pemisah "s.d./sampai/-" di depan placeholder selesai ikut dibuang bila selesainya kosong)
function isiPlaceholderTugas_(body, d) {
  const adaS = !!d.teksSelesai;
  const pemisah = '(?i)\\s*(?:s\\.?\\s?d\\.?|s/d|sampai\\s+dengan|sampai|hingga|[-–—]|to|until|through)\\s*';
  if (!adaS) { try { body.replaceText(pemisah + '\\{\\{TANGGAL_SELESAI_ST\\}\\}', ''); } catch (e) {} }
  if (!d.jamSelesai) { try { body.replaceText(pemisah + '\\{\\{JAM_SELESAI_ST\\}\\}', ''); } catch (e) {} }
  safeReplaceText_(body, '{{TANGGAL_TUGAS_ST}}', adaS ? d.teksMulai + ' - ' + d.teksSelesai : d.teksMulai);
  safeReplaceText_(body, '{{JAM_TUGAS_ST}}', d.jamMulai ? (d.jamSelesai ? d.jamMulai + ' - ' + d.jamSelesai : d.jamMulai) + ' ' + normZona_(d.zona) : '');
  safeReplaceText_(body, '{{TANGGAL_MULAI_ST}}', d.teksMulai);
  safeReplaceText_(body, '{{TANGGAL_SELESAI_ST}}', adaS ? d.teksSelesai : d.teksMulai);
  safeReplaceText_(body, '{{ZONA_WAKTU_ST}}', normZona_(d.zona));   // opsional di template: WIB / WITA / WIT
  safeReplaceText_(body, '{{JAM_MULAI_ST}}', d.jamMulai || '-');
  safeReplaceText_(body, '{{JAM_SELESAI_ST}}', d.jamSelesai || '-');
}

// ---------- Deteksi bentrok jadwal rapat ----------
function normLokasi_(lok, tipe) {
  const s = String(lok === null || lok === undefined ? '' : lok).toLowerCase().replace(/\s+/g, ' ').trim();
  if (!s || String(tipe || '').toLowerCase() === 'online' || /^https?:\/\//.test(s)) return '';   // rapat daring/tautan tidak memakai ruang fisik
  return s;
}
function emailsDariRapat_(pesertaEmail, pesertaNama, extraEmail) {
  const em = String(pesertaEmail || '').split('|'), nm = String(pesertaNama || '').split('|');
  const set = {}, nama = {};
  em.forEach(function (e, i) {
    e = String(e).trim().toLowerCase();
    if (e.indexOf('@') !== -1) { set[e] = true; nama[e] = String(nm[i] || '').trim(); }
  });
  const x = String(extraEmail || '').trim().toLowerCase();
  if (x.indexOf('@') !== -1) { set[x] = true; nama[x] = nama[x] || x; }       // pengundang juga sibuk selama rapat
  return { set: set, nama: nama };
}
function bacaJadwalRapat_() {
  const sh = getSheetOrNull_('Rapat');
  if (!sh || sh.getLastRow() < 2) return [];
  const out = [];
  bacaSemua_(sh).slice(1).forEach(function (row) {
    const id = String(row[COL.RAPAT.ID] || '').trim();
    if (!id) return;
    if (String(row[COL.RAPAT.STATUS] || 'Direncanakan').toLowerCase() !== 'direncanakan') return;
    const mulai = parseDateLoose_(row[COL.RAPAT.TANGGAL]);
    if (!mulai) return;
    const dur = durasiRapat_(row[COL.RAPAT.DURASI]);
    const e = emailsDariRapat_(row[COL.RAPAT.PESERTA_EMAIL], row[COL.RAPAT.PESERTA_NAMA], row[COL.RAPAT.EMAIL_PENGUNDANG]);
    out.push({ id: id, namaRapat: String(row[COL.RAPAT.NAMA] || ''), mulai: mulai.getTime(), akhir: mulai.getTime() + dur * 60000,
      lokasi: normLokasi_(row[COL.RAPAT.LOKASI], row[COL.RAPAT.TIPE]), lokasiAsli: String(row[COL.RAPAT.LOKASI] || ''), emailSet: e.set, nama: e.nama });
  });
  return out;
}
function fmtRentangRapat_(mulai, akhir) {
  const tz = Session.getScriptTimeZone();
  return Utilities.formatDate(new Date(mulai), tz, 'dd MMM yyyy, HH:mm') + '-' + Utilities.formatDate(new Date(akhir), tz, 'HH:mm');
}
function alasanBentrok_(a, b) {
  const alasan = [];
  const sama = Object.keys(a.emailSet).filter(function (e) { return b.emailSet[e]; });
  if (sama.length) alasan.push({ jenis: 'peserta', jumlah: sama.length, nama: sama.slice(0, 6).map(function (e) { return a.nama[e] || b.nama[e] || e; }) });
  if (a.lokasi && a.lokasi === b.lokasi) alasan.push({ jenis: 'ruang', jumlah: 1, nama: [a.lokasiAsli] });
  return alasan;
}
// dipanggil form rapat SEBELUM menyimpan (peringatan lunak: pengguna tetap boleh melanjutkan)
function cekBentrokRapat_(fd) {
  try {
    fd = fd || {};
    const mulai = parseDateLoose_(fd.tanggal);
    if (!mulai) return { success: true, bentrok: [], total: 0 };
    const e = emailsDariRapat_(fd.peserta_email, fd.peserta_nama, fd.email_pengundang);
    const kand = { id: String(fd.edit_id || ''), mulai: mulai.getTime(), akhir: mulai.getTime() + durasiRapat_(fd.durasi) * 60000,
      lokasi: normLokasi_(fd.lokasi, fd.tipe), lokasiAsli: String(fd.lokasi || ''), emailSet: e.set, nama: e.nama };
    const hasil = [];
    bacaJadwalRapat_().forEach(function (j) {
      if (kand.id && j.id === kand.id) return;                               // jangan bentrok dengan dirinya sendiri saat edit
      if (!(kand.mulai < j.akhir && j.mulai < kand.akhir)) return;           // tidak beririsan waktu
      const alasan = alasanBentrok_(kand, j);
      if (alasan.length) hasil.push({ id: j.id, nama: j.namaRapat, waktu: fmtRentangRapat_(j.mulai, j.akhir), alasan: alasan, _m: j.mulai });
    });
    if (kand.lokasi) {      // pemesanan ruang (tanpa rapat) pada ruang yang sama
      try {
        const tzb = Session.getScriptTimeZone(), tglb = Utilities.formatDate(mulai, tzb, 'yyyy-MM-dd');
        const kodeR = petaRuang_(bacaRuang_())[kand.lokasi];
        if (kodeR) {
          const a0 = menitDariDate_(mulai, tzb), a1 = Math.min(1440, a0 + durasiRapat_(fd.durasi));
          agendaRuang_(tglb, tglb).forEach(function (ev) {
            if (ev.sumber !== 'pesan' || ev.ruang !== kodeR || !irisan_(a0, a1, ev.m0, ev.m1)) return;
            hasil.push({ id: ev.id, nama: '[Pemesanan ruang] ' + ev.judul, waktu: ev.tanggal + ', ' + ev.mulai + '-' + ev.akhir, alasan: [{ jenis: 'ruang', jumlah: 1, nama: [kand.lokasiAsli] }], _m: mulai.getTime() });
          });
        }
      } catch (eb) { logError_('cekBentrokRapat.pemesanan', eb); }
    }
    hasil.sort(function (a, b) { return a._m - b._m; });
    hasil.forEach(function (h) { delete h._m; });
    return { success: true, bentrok: hasil.slice(0, 10), total: hasil.length };
  } catch (err) { logError_('cekBentrokRapat', err); return { success: false, message: err.message, bentrok: [], total: 0 }; }
}
// untuk Pemeriksa Data: semua pasangan rapat mendatang yang bentrok
function bentrokAntarRapat_(batasMs) {
  const jd = bacaJadwalRapat_().filter(function (j) { return j.akhir > batasMs; }).sort(function (a, b) { return a.mulai - b.mulai; });
  const hasil = [];
  for (let i = 0; i < jd.length && hasil.length < 50; i++) {
    for (let k = i + 1; k < jd.length && jd[k].mulai < jd[i].akhir; k++) {
      const alasan = alasanBentrok_(jd[i], jd[k]);
      if (alasan.length) { hasil.push({ a: jd[i], b: jd[k], alasan: alasan }); if (hasil.length >= 50) break; }
    }
  }
  return hasil;
}

// ---------- Laporan Surat Tugas / SPPD ----------
function getLaporanST_(bulan, tahun, status, bukti) {
  try {
    const kosong = { success: true, data: [], ringkas: { total: 0, status: {}, buktiAda: 0, buktiBelum: 0, belumLapor: 0, totalPeserta: 0, rataPeserta: 0 } };
    const sh = getSheetOrNull_('Surat_Tugas');
    if (!sh || sh.getLastRow() < 2) return kosong;
    const b = parseInt(bulan, 10) || 0, th = parseInt(tahun, 10) || 0, stF = String(status || '').toLowerCase(), bkF = String(bukti || '').toLowerCase();
    const tz = Session.getScriptTimeZone(), hariIni = nowDate_();
    const list = [];
    sh.getDataRange().getValues().slice(1).forEach(function (row) {
      const id = String(row[COL.ST.ID] || '').trim();
      if (!id) return;
      const mulai = parseDateLoose_(row[COL.ST.TGL_MULAI]);
      if (!mulai) return;
      if (b && mulai.getMonth() + 1 !== b) return;
      if (th && mulai.getFullYear() !== th) return;
      const stt = normStatusST_(row[COL.ST.STATUS]);
      if (stF && stt.toLowerCase() !== stF) return;
      const adaBukti = !!String(row[COL.ST.URL_BUKTI] || '').trim();
      if (bkF === 'ada' && !adaBukti) return;
      if (bkF === 'belum' && adaBukti) return;
      const selesai = tglSelesaiEfektif_(row);
      const tSelesaiAsli = parseDateLoose_(row[COL.ST.TGL_SELESAI]);
      list.push({
        id: id, nomor: String(row[COL.ST.NOMOR] || ''), judul: String(row[COL.ST.JUDUL] || ''),
        tglMulai: Utilities.formatDate(mulai, tz, 'yyyy-MM-dd'), jamMulai: normJam_(row[COL.ST.JAM_MULAI]),
        tglSelesai: tSelesaiAsli ? Utilities.formatDate(tSelesaiAsli, tz, 'yyyy-MM-dd') : '', jamSelesai: normJam_(row[COL.ST.JAM_SELESAI]), zona: normZona_(row[COL.ST.ZONA]),
        tempat: String(row[COL.ST.TEMPAT] || ''), peminta: String(row[COL.ST.PEMINTA_NAMA] || ''), peran: String(row[COL.ST.PERAN] || ''),
        jumlahPeserta: Number(row[COL.ST.JML_PESERTA]) || 0, status: stt,
        emailTerkirim: String(row[COL.ST.STATUS_EMAIL] || 'Belum Dikirim') !== 'Belum Dikirim', bukti: adaBukti,
        tagihJumlah: parseInt(row[COL.ST.TAGIH_JUMLAH]) || 0, bahasa: String(row[COL.ST.BAHASA] || 'ID'),
        terlambatLapor: !adaBukti && stt.toLowerCase() !== 'batal' && hariSelisih_(selesai, hariIni) > 0,
        _t: mulai.getTime()
      });
    });
    list.sort(function (a, c) { return c._t - a._t; });
    list.forEach(function (x) { delete x._t; });
    const rs = { total: list.length, status: {}, buktiAda: 0, buktiBelum: 0, belumLapor: 0, totalPeserta: 0, rataPeserta: 0 };
    list.forEach(function (x) {
      rs.status[x.status] = (rs.status[x.status] || 0) + 1;
      if (x.bukti) rs.buktiAda++; else if (x.status.toLowerCase() !== 'batal') rs.buktiBelum++;
      if (x.terlambatLapor) rs.belumLapor++;
      rs.totalPeserta += x.jumlahPeserta;
    });
    rs.rataPeserta = list.length ? Math.round(rs.totalPeserta / list.length * 10) / 10 : 0;
    return { success: true, data: list, ringkas: rs };
  } catch (e) { logError_('getLaporanST', e); return { success: false, message: e.message }; }
}

// ---------- Riwayat per pegawai ----------
function getRiwayatPegawai_(email, tahun) {
  try {
    const em = String(email || '').trim().toLowerCase();
    if (!em) return { success: false, message: 'Pilih pegawai terlebih dahulu.' };
    const th = parseInt(tahun, 10) || 0, tz = Session.getScriptTimeZone(), hariIni = nowDate_();
    const shP = getSheetOrNull_('Pegawai');
    const pgw = shP ? shP.getDataRange().getValues().slice(1).filter(function (r) { return String(r[COL.PEGAWAI.EMAIL] || '').trim().toLowerCase() === em; })[0] : null;
    if (!pgw) return { success: false, message: 'Pegawai tidak ditemukan.' };
    const nama = String(pgw[COL.PEGAWAI.NAMA]).trim(), namaK = nama.toLowerCase(), nik = String(pgw[COL.PEGAWAI.NIK] || '').trim();
    const ymd = function (d) { return Utilities.formatDate(d, tz, 'yyyy-MM-dd'); };
    const items = [];
    const pipa = function (s) { return String(s === null || s === undefined ? '' : s).split('|').map(function (x) { return x.trim(); }); };
    const emailValid = function (e) { return String(e).indexOf('@') !== -1; };

    const shR = getSheetOrNull_('Rapat');
    if (shR && shR.getLastRow() > 1) shR.getDataRange().getValues().slice(1).forEach(function (row) {
      const id = String(row[COL.RAPAT.ID] || '').trim(); if (!id) return;
      const mulai = parseDateLoose_(row[COL.RAPAT.TANGGAL]); if (!mulai) return;
      if (th && mulai.getFullYear() !== th) return;
      const ems = pipa(row[COL.RAPAT.PESERTA_EMAIL]).map(function (x) { return x.toLowerCase(); }), nms = pipa(row[COL.RAPAT.PESERTA_NAMA]).map(function (x) { return x.toLowerCase(); });
      const sbgPeserta = ems.indexOf(em) !== -1 || nms.some(function (n, i) { return n === namaK && !emailValid(ems[i] || ''); });
      const sbgPengundang = String(row[COL.RAPAT.PENGUNDANG] || '').trim().toLowerCase() === namaK || String(row[COL.RAPAT.EMAIL_PENGUNDANG] || '').trim().toLowerCase() === em;
      if (!sbgPeserta && !sbgPengundang) return;
      const dur = durasiRapat_(row[COL.RAPAT.DURASI]);
      items.push({ jenis: 'rapat', id: id, judul: String(row[COL.RAPAT.NAMA] || ''), tanggal: ymd(mulai), jam: Utilities.formatDate(mulai, tz, 'HH:mm') + '-' + jamAkhirRapat_(mulai, dur),
        tempat: String(row[COL.RAPAT.LOKASI] || ''), peran: sbgPengundang ? (sbgPeserta ? 'Pengundang & Peserta' : 'Pengundang') : 'Peserta',
        status: String(row[COL.RAPAT.STATUS] || 'Direncanakan'), bukti: null, _t: mulai.getTime() });
    });

    const shS = getSheetOrNull_('Surat_Tugas');
    if (shS && shS.getLastRow() > 1) shS.getDataRange().getValues().slice(1).forEach(function (row) {
      const id = String(row[COL.ST.ID] || '').trim(); if (!id) return;
      const mulai = parseDateLoose_(row[COL.ST.TGL_MULAI]); if (!mulai) return;
      if (th && mulai.getFullYear() !== th) return;
      const ems = pipa(row[COL.ST.PESERTA_EMAIL]).map(function (x) { return x.toLowerCase(); }), nms = pipa(row[COL.ST.PESERTA_NAMA]).map(function (x) { return x.toLowerCase(); });
      if (ems.indexOf(em) === -1 && nms.indexOf(namaK) === -1) return;
      const sel = parseDateLoose_(row[COL.ST.TGL_SELESAI]), jm = normJam_(row[COL.ST.JAM_MULAI]), js = normJam_(row[COL.ST.JAM_SELESAI]);
      const stt = normStatusST_(row[COL.ST.STATUS]), adaBukti = !!String(row[COL.ST.URL_BUKTI] || '').trim();
      items.push({ jenis: 'st', id: id, judul: String(row[COL.ST.JUDUL] || ''), tanggal: ymd(mulai) + (sel && sel.getTime() !== mulai.getTime() ? ' s/d ' + ymd(sel) : ''),
        jam: jm ? jm + (js ? '-' + js : '') : '', tempat: String(row[COL.ST.TEMPAT] || ''), peran: String(row[COL.ST.PERAN] || 'Peserta'), status: stt,
        bukti: adaBukti, terlambatLapor: !adaBukti && stt.toLowerCase() !== 'batal' && hariSelisih_(tglSelesaiEfektif_(row), hariIni) > 0, _t: mulai.getTime() });
    });

    const shT = getSheetOrNull_('Surat_Tugas_Panitia');
    if (shT && shT.getLastRow() > 1) shT.getDataRange().getValues().slice(1).forEach(function (row) {
      const id = String(row[COL.STP.ID] || '').trim(); if (!id) return;
      const mulai = parseDateLoose_(row[COL.STP.TGL_MULAI]); if (!mulai) return;
      if (th && mulai.getFullYear() !== th) return;
      const nms = pipa(row[COL.STP.PESERTA_NAMA]).map(function (x) { return x.toLowerCase(); }), niks = pipa(row[COL.STP.PESERTA_NIK]), tg = String(row[COL.STP.PESERTA_TUGAS] || '').split('|');
      let idx = nms.indexOf(namaK);
      if (idx === -1 && nik && nik !== '-') idx = niks.indexOf(nik);
      if (idx === -1) return;
      const sel = parseDateLoose_(row[COL.STP.TGL_SELESAI]);
      items.push({ jenis: 'panitia', id: id, judul: String(row[COL.STP.JUDUL] || ''), tanggal: ymd(mulai) + (sel && sel.getTime() !== mulai.getTime() ? ' s/d ' + ymd(sel) : ''), jam: '',
        tempat: String(row[COL.STP.TEMPAT] || ''), peran: String(tg[idx] || '').trim() || 'Panitia', status: String(row[COL.STP.STATUS] || 'Direncanakan'), bukti: null, _t: mulai.getTime() });
    });

    items.sort(function (a, c) { return c._t - a._t; });
    const dipotong = items.length > 1000;
    const rs = { rapat: 0, st: 0, panitia: 0, stTanpaBukti: 0, perTahun: {} };
    items.forEach(function (x) {
      rs[x.jenis]++;
      const y = x.tanggal.slice(0, 4); rs.perTahun[y] = rs.perTahun[y] || { rapat: 0, st: 0, panitia: 0 }; rs.perTahun[y][x.jenis]++;
      if (x.terlambatLapor) rs.stTanpaBukti++;
    });
    const out = items.slice(0, 1000); out.forEach(function (x) { delete x._t; });
    return { success: true, pegawai: { nama: nama, email: em, nik: nik, keterangan: String(pgw[COL.PEGAWAI.KETERANGAN] || '') }, ringkas: rs, items: out, total: items.length, dipotong: dipotong };
  } catch (e) { logError_('getRiwayatPegawai', e); return { success: false, message: e.message }; }
}

// ---------- Ekspor ke Excel ----------
// Membuat Google Sheet di folder "SIMRAPAT Ekspor" lalu mengembalikan tautan unduh .xlsx (tidak butuh izin tambahan).
// Berkas dibersihkan otomatis setelah 7 hari. Hak akses mengikuti pengaturan Berbagi Dokumen.
function getFolderEkspor_() {
  const props = PropertiesService.getScriptProperties();
  const fid = props.getProperty('EXPORT_FOLDER_ID');
  let folder = null;
  if (fid) { try { folder = DriveApp.getFolderById(fid); } catch (e) { folder = null; } }
  if (!folder) { folder = DriveApp.createFolder('SIMRAPAT Ekspor'); props.setProperty('EXPORT_FOLDER_ID', folder.getId()); }
  return folder;
}
function bersihkanEkspor_(folder) {
  try {
    const batas = nowDate_().getTime() - 7 * 86400000, it = folder.getFiles();
    while (it.hasNext()) { const f = it.next(); if (String(f.getName()).indexOf('Ekspor_') === 0 && f.getDateCreated().getTime() < batas) f.setTrashed(true); }
  } catch (e) { logError_('bersihkanEkspor', e); }
}
function amanSel_(v) {                      // cegah injeksi rumus (=, +, -, @) dari data pengguna
  if (v === null || v === undefined) return '';
  if (typeof v === 'string' && /^[=+\-@]/.test(v)) return "'" + v;
  return v;
}
function buatExcel_(judul, tabs) {
  const tz = Session.getScriptTimeZone();
  const nama = 'Ekspor_' + String(judul).replace(/[^\w\- ]+/g, '').trim().replace(/\s+/g, '_') + '_' + Utilities.formatDate(nowDate_(), tz, 'yyyyMMdd_HHmm');
  const ss = SpreadsheetApp.create(nama);
  tabs.forEach(function (t, i) {
    const sh = i === 0 ? ss.getSheets()[0] : ss.insertSheet();
    sh.setName(String(t.nama).replace(/[\[\]\*\?\/\\:]/g, ' ').slice(0, 90));
    const n = t.headers.length;
    const data = [t.headers].concat(t.rows.map(function (r) { return r.map(amanSel_); }));
    (t.teks || []).forEach(function (c) { sh.getRange(1, c + 1, data.length, 1).setNumberFormat('@'); });   // NIK/nomor tetap teks
    sh.getRange(1, 1, data.length, n).setValues(data);
    sh.getRange(1, 1, 1, n).setFontWeight('bold').setBackground('#667eea').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    try { sh.autoResizeColumns(1, n); } catch (e) {}
  });
  const file = DriveApp.getFileById(ss.getId());
  const folder = getFolderEkspor_();
  file.moveTo(folder);
  applySharing_(file);
  bersihkanEkspor_(folder);
  return { success: true, nama: nama, urlSheet: ss.getUrl(), urlExcel: 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=xlsx',
           jumlahBaris: tabs.reduce(function (s, t) { return s + t.rows.length; }, 0) };
}
function eksporExcel_(jenis, params) {
  try {
    params = params || {};
    if (jenis === 'rapat') {
      const r = getLaporanData_(params.bulan, params.tahun);
      if (!r.success) return r;
      const rows = r.data.map(function (x, i) { const w = String(x.waktu).split(', '); return [i + 1, x.id, x.nomorSurat === '-' ? '' : x.nomorSurat, x.nama, w[0] || '', w[1] || '', x.durasi || 60, x.tipe, x.lokasi, x.pengundang, x.jumlahPeserta, x.status]; });
      return buatExcel_('Laporan Rapat', [{ nama: 'Laporan Rapat', headers: ['No', 'ID Rapat', 'Nomor Surat', 'Agenda', 'Tanggal', 'Jam Mulai', 'Durasi (menit)', 'Metode', 'Tempat', 'Pengundang', 'Jumlah Peserta', 'Status'], rows: rows, teks: [1, 2] }]);
    }
    if (jenis === 'st') {
      const r = getLaporanST_(params.bulan, params.tahun, params.status, params.bukti);
      if (!r.success) return r;
      const rows = r.data.map(function (x, i) { return [i + 1, x.id, x.nomor, x.judul, x.tglMulai, x.jamMulai, x.tglSelesai, x.jamSelesai, x.tempat, x.peminta, x.jumlahPeserta, x.status, x.emailTerkirim ? 'Ya' : 'Belum', x.bukti ? 'Ya' : 'Belum', x.tagihJumlah]; });
      const rs = r.ringkas, ringkas = [['Total Surat Tugas', rs.total], ['Bukti laporan terunggah', rs.buktiAda], ['Belum ada bukti', rs.buktiBelum], ['Terlambat lapor (sudah selesai, tanpa bukti)', rs.belumLapor], ['Total peserta', rs.totalPeserta], ['Rata-rata peserta per surat', rs.rataPeserta]]
        .concat(Object.keys(rs.status).map(function (k) { return ['Status ' + k, rs.status[k]]; }));
      return buatExcel_('Laporan Surat Tugas', [
        { nama: 'Surat Tugas', headers: ['No', 'ID', 'Nomor Surat', 'Judul Kegiatan', 'Tanggal Mulai', 'Jam Mulai', 'Tanggal Selesai', 'Jam Selesai', 'Tempat', 'Peminta', 'Jumlah Peserta', 'Status', 'Email Terkirim', 'Bukti Laporan', 'Jumlah Tagihan'], rows: rows, teks: [1, 2] },
        { nama: 'Ringkasan', headers: ['Keterangan', 'Nilai'], rows: ringkas }]);
    }
    if (jenis === 'riwayat') {
      const r = getRiwayatPegawai_(params.email, params.tahun);
      if (!r.success) return r;
      const pick = function (j) { return r.items.filter(function (x) { return x.jenis === j; }); };
      return buatExcel_('Riwayat ' + r.pegawai.nama, [
        { nama: 'Ringkasan', headers: ['Keterangan', 'Nilai'], rows: [['Nama', r.pegawai.nama], ['Email', r.pegawai.email], ['NIK/NIP', r.pegawai.nik], ['Keterangan', r.pegawai.keterangan], ['Jumlah rapat', r.ringkas.rapat], ['Jumlah surat tugas', r.ringkas.st], ['Jumlah panitia', r.ringkas.panitia], ['Surat tugas terlambat lapor', r.ringkas.stTanpaBukti]], teks: [1] },
        { nama: 'Rapat', headers: ['ID', 'Agenda', 'Tanggal', 'Jam', 'Tempat', 'Peran', 'Status'], rows: pick('rapat').map(function (x) { return [x.id, x.judul, x.tanggal, x.jam, x.tempat, x.peran, x.status]; }), teks: [0] },
        { nama: 'Surat Tugas', headers: ['ID', 'Kegiatan', 'Tanggal', 'Jam', 'Tempat', 'Peran', 'Status', 'Bukti Laporan'], rows: pick('st').map(function (x) { return [x.id, x.judul, x.tanggal, x.jam, x.tempat, x.peran, x.status, x.bukti ? 'Ya' : 'Belum']; }), teks: [0] },
        { nama: 'Panitia', headers: ['ID', 'Kegiatan', 'Tanggal', 'Tempat', 'Tugas', 'Status'], rows: pick('panitia').map(function (x) { return [x.id, x.judul, x.tanggal, x.tempat, x.peran, x.status]; }), teks: [0] }]);
    }
    if (jenis === 'ruang') {
      const r = getLaporanRuang_(params.awal, params.akhir);
      if (!r.success) return r;
      const rs = r.ruang.map(function (x) { return [x.kode, x.nama, x.kegiatan, x.rapat, x.pesan, Math.round(x.menit / 6) / 10, Math.round(x.menitOps / 6) / 10, x.hunian, x.rataPeserta, x.jamSibuk]; });
      const dd = r.daftar.map(function (x, i) { return [i + 1, x.sumber === 'rapat' ? 'Rapat' : 'Pemesanan', x.id, x.ruangNama, x.tanggal, x.mulai, x.akhir, x.judul, x.oleh, x.jumlah]; });
      return buatExcel_('Penggunaan Ruang', [
        { nama: 'Ringkasan per Ruang', headers: ['Kode', 'Ruang', 'Kegiatan', 'Rapat', 'Pemesanan', 'Jam Terpakai', 'Jam Terpakai di Jam Operasional', 'Hunian (%)', 'Rata-rata Peserta', 'Jam Tersibuk'], rows: rs, teks: [0] },
        { nama: 'Daftar Penggunaan', headers: ['No', 'Sumber', 'ID', 'Ruang', 'Tanggal', 'Mulai', 'Selesai', 'Kegiatan', 'Pengundang / Pemesan', 'Peserta'], rows: dd, teks: [2, 4, 5, 6] }]);
    }
    if (jenis === 'nomor') {
      const th = Number(params.tahun) || 0, jn = String(params.jenis || ''), stf = String(params.status || ''), kgf = String(params.kegiatan || '');
      const list = getListNomorSurat_().filter(function (x) { return (!th || x.tahun === th) && (!jn || x.jenis === jn) && (!stf || x.status === stf) && (!kgf || x.kegJenis === kgf); });
      const rows = list.map(function (x, i) { return [i + 1, x.id, x.jenis, x.nomor, x.tanggal, x.tujuan, x.keterangan, x.peminta, x.status, x.alasan, x.urlFile, x.dibuatOleh, x.dibuatWaktu, x.kegJenis, x.kegNama, x.kegTanggal, x.kegMulai, x.kegSelesai]; });
      return buatExcel_('Nomor Surat', [{ nama: 'Nomor Surat', headers: ['No', 'ID', 'Jenis', 'Nomor Surat', 'Tanggal Surat', 'Tujuan', 'Keterangan', 'Peminta', 'Status', 'Alasan Batal', 'File Surat', 'Dibuat Oleh', 'Waktu Dibuat', 'Jenis Kegiatan', 'Nama Kegiatan', 'Tanggal Kegiatan', 'Jam Mulai', 'Jam Selesai'], rows: rows, teks: [1, 3, 4, 15, 16, 17] }]);
    }
    return { success: false, message: 'Jenis ekspor tidak dikenal.' };
  } catch (e) { logError_('eksporExcel', e); return { success: false, message: e.message }; }
}

// ==========================================
// 0f. DASHBOARD TAHAP 1: statistik Surat Tugas Panitia, "Perlu Tindakan", agenda 7 hari
// ==========================================
function pipaBersih_(s) { return String(s === null || s === undefined ? '' : s).split('|').map(function (x) { return x.trim(); }); }
function awalHari_(d) { return new Date(d.getFullYear(), d.getMonth(), d.getDate()); }
function ringkasJudul_(id, judul) {
  const t = String(judul || '').trim();
  return id + ' · ' + (t.length > 48 ? t.slice(0, 45) + '…' : t);
}
// posisi waktu kegiatan (STP tidak punya alur status, jadi posisi dihitung dari tanggal)
function posisiWaktu_(mulai, selesai, status, hariIni) {
  const s = String(status || '').toLowerCase();
  if (s === 'batal') return 'Batal';
  if (s === 'terlaksana') return 'Selesai';
  if (hariSelisih_(hariIni, mulai) > 0) return 'Akan datang';
  if (hariSelisih_(selesai, hariIni) > 0) return 'Selesai';
  return 'Berlangsung';
}

// ---------- Statistik Surat Tugas Panitia ----------
function getDashboardPanitia_() {
  try {
    const hariIni = nowDate_(), tahun = hariIni.getFullYear(), bulan = hariIni.getMonth();
    const POS = ['Akan datang', 'Berlangsung', 'Selesai', 'Batal'];
    const hasil = { total: 0, bulanIni: 0, berlangsung: 0, belumGenerate: 0, rataAnggota: 0, tahun: tahun, posisi: {}, perBulan: {}, tugas: [], topPegawai: [] };
    POS.forEach(function (p) { hasil.posisi[p] = 0; hasil.perBulan[p] = Array(12).fill(0); });
    const sh = getSheetOrNull_('Surat_Tugas_Panitia');
    if (!sh || sh.getLastRow() < 2) return { success: true, data: hasil };
    let aktif = 0, totalAnggota = 0;
    const tugas = {}, orang = {};
    sh.getDataRange().getValues().slice(1).forEach(function (row) {
      const id = String(row[COL.STP.ID] || '').trim();
      if (!id) return;
      hasil.total++;
      const mulai = parseDateLoose_(row[COL.STP.TGL_MULAI]), selesai = parseDateLoose_(row[COL.STP.TGL_SELESAI]) || mulai;
      const stt = normStatusST_(row[COL.STP.STATUS]);
      const batal = stt.toLowerCase() === 'batal';
      const pos = mulai ? posisiWaktu_(mulai, selesai, stt, hariIni) : (batal ? 'Batal' : null);
      if (pos) hasil.posisi[pos]++;
      const tahunIni = !!(mulai && mulai.getFullYear() === tahun);
      if (mulai && pos) {
        if (tahunIni) hasil.perBulan[pos][mulai.getMonth()]++;
        if (tahunIni && mulai.getMonth() === bulan) hasil.bulanIni++;
        if (pos === 'Berlangsung') hasil.berlangsung++;
      }
      if (batal) return;
      aktif++;
      const nm = pipaBersih_(row[COL.STP.PESERTA_NAMA]);
      totalAnggota += Number(row[COL.STP.JML_PESERTA]) || nm.filter(Boolean).length;
      if (!row[COL.STP.URL_DOCS] && !row[COL.STP.URL_PDF]) hasil.belumGenerate++;
      if (!tahunIni) return;
      const tg = String(row[COL.STP.PESERTA_TUGAS] || '').split('|');
      nm.forEach(function (n, i) {
        if (!n) return;
        const k = n.toLowerCase();
        orang[k] = orang[k] || { nama: n, jumlah: 0 }; orang[k].jumlah++;
        const t = String(tg[i] || '').trim(), kt = t ? t.toLowerCase() : '(tanpa tugas)';
        tugas[kt] = tugas[kt] || { nama: t ? t.charAt(0).toUpperCase() + t.slice(1) : '(tanpa tugas)', jumlah: 0 }; tugas[kt].jumlah++;
      });
    });
    hasil.rataAnggota = aktif ? Math.round(totalAnggota / aktif * 10) / 10 : 0;
    const urut = function (m) { return Object.keys(m).map(function (k) { return m[k]; }).sort(function (a, b) { return b.jumlah - a.jumlah || (a.nama < b.nama ? -1 : a.nama > b.nama ? 1 : 0); }); };
    const t = urut(tugas);
    hasil.tugas = t.slice(0, 6);
    if (t.length > 6) hasil.tugas.push({ nama: 'Lainnya', jumlah: t.slice(6).reduce(function (s, x) { return s + x.jumlah; }, 0) });
    hasil.topPegawai = urut(orang).slice(0, 10);
    return { success: true, data: hasil };
  } catch (e) { logError_('getDashboardPanitia', e); return { success: false, message: e.message }; }
}

// ---------- Agenda 7 hari ke depan (rapat + ST + panitia) ----------
function getAgenda7Hari_() {
  try {
    const tz = Session.getScriptTimeZone(), awal = awalHari_(nowDate_());
    const batas = new Date(awal.getFullYear(), awal.getMonth(), awal.getDate() + 6);
    const ymd = function (d) { return Utilities.formatDate(d, tz, 'yyyy-MM-dd'); };
    const items = [];
    const baris = function (nama) { const sh = getSheetOrNull_(nama); return (sh && sh.getLastRow() > 1) ? sh.getDataRange().getValues().slice(1) : []; };

    baris('Rapat').forEach(function (row) {
      const id = String(row[COL.RAPAT.ID] || '').trim();
      if (!id || String(row[COL.RAPAT.STATUS] || 'Direncanakan').toLowerCase() !== 'direncanakan') return;
      const mulai = parseDateLoose_(row[COL.RAPAT.TANGGAL]);
      if (!mulai) return;
      const d = hariSelisih_(awal, mulai);
      if (d < 0 || d > 6) return;
      const ps = String(row[COL.RAPAT.PESERTA_NAMA] || '');
      items.push({ jenis: 'rapat', id: id, judul: String(row[COL.RAPAT.NAMA] || ''), tanggal: ymd(mulai),
        jam: Utilities.formatDate(mulai, tz, 'HH:mm') + '-' + jamAkhirRapat_(mulai, durasiRapat_(row[COL.RAPAT.DURASI])),
        tempat: String(row[COL.RAPAT.LOKASI] || ''), jumlah: ps ? ps.split('|').filter(function (s) { return s.trim() !== ''; }).length : 0, hariKe: 1, totalHari: 1 });
    });

    // kegiatan berhari-hari muncul di setiap hari yang beririsan dengan jendela 7 hari
    const sebar = function (jenis, row, kolom, selesaiFn, jamFn) {
      const id = String(row[kolom.ID] || '').trim();
      if (!id || normStatusST_(row[kolom.STATUS]).toLowerCase() === 'batal') return;
      const mulai = parseDateLoose_(row[kolom.TGL_MULAI]);
      if (!mulai) return;
      const selesai = selesaiFn(row) || mulai;
      const dari = Math.max(0, hariSelisih_(awal, mulai)), sampai = Math.min(6, hariSelisih_(awal, selesai));
      if (sampai < 0 || dari > 6 || dari > sampai) return;
      const total = Math.max(1, hariSelisih_(mulai, selesai) + 1);
      for (let d = dari; d <= sampai; d++) {
        const tgl = new Date(awal.getFullYear(), awal.getMonth(), awal.getDate() + d), hariKe = hariSelisih_(mulai, tgl) + 1;
        items.push({ jenis: jenis, id: id, judul: String(row[kolom.JUDUL] || ''), tanggal: ymd(tgl), jam: jamFn(row, hariKe, total),
          tempat: String(row[kolom.TEMPAT] || ''), jumlah: Number(row[kolom.JML_PESERTA]) || 0, hariKe: hariKe, totalHari: total });
      }
    };
    baris('Surat_Tugas').forEach(function (row) {
      sebar('st', row, COL.ST, tglSelesaiEfektif_, function (r, hariKe, total) {
        const jm = normJam_(r[COL.ST.JAM_MULAI]), js = normJam_(r[COL.ST.JAM_SELESAI]);
        if (total === 1) return jm ? jm + (js ? '-' + js : '') : '';
        if (hariKe === 1) return jm;
        return (hariKe === total && js) ? 's.d. ' + js : '';
      });
    });
    baris('Surat_Tugas_Panitia').forEach(function (row) {
      sebar('panitia', row, COL.STP, function (r) { return parseDateLoose_(r[COL.STP.TGL_SELESAI]); }, function () { return ''; });
    });

    const jenisUrut = { rapat: 0, st: 1, panitia: 2 };
    items.sort(function (a, b) {
      if (a.tanggal !== b.tanggal) return a.tanggal < b.tanggal ? -1 : 1;
      if (!!a.jam !== !!b.jam) return a.jam ? -1 : 1;
      if (a.jam !== b.jam) return a.jam < b.jam ? -1 : 1;
      return jenisUrut[a.jenis] - jenisUrut[b.jenis];
    });
    return { success: true, data: { awal: ymd(awal), akhir: ymd(batas), total: items.length, items: items.slice(0, 80) } };
  } catch (e) { logError_('getAgenda7Hari', e); return { success: false, message: e.message }; }
}

// ---------- Perlu Tindakan ----------
// Hasil mentah (semua kategori); penyaringan menurut hak akses menu dilakukan per pengguna di fungsi publik.
function getPerluTindakanRaw_() {
  const sekarang = nowDate_(), hariIni = awalHari_(sekarang), items = [];
  const tambah = function (kunci, label, tingkat, menus, daftar) {
    if (daftar.length) items.push({ kunci: kunci, label: label, tingkat: tingkat, menus: menus, jumlah: daftar.length, contoh: daftar.slice(0, 3) });
  };
  const baris = function (nama) { const sh = getSheetOrNull_(nama); return (sh && sh.getLastRow() > 1) ? sh.getDataRange().getValues().slice(1) : []; };

  // Rapat
  const adaNotulen = {};
  baris('Notulen').forEach(function (r) { const k = String(r[COL.NOTULEN.ID_RAPAT] || '').trim(); if (k) adaNotulen[k] = true; });
  const belumKal = [], lewat = [], tanpaNotulen = [];
  let kalHariIni = false;
  baris('Rapat').forEach(function (row) {
    const id = String(row[COL.RAPAT.ID] || '').trim(), mulai = parseDateLoose_(row[COL.RAPAT.TANGGAL]);
    if (!id || !mulai) return;
    const stt = String(row[COL.RAPAT.STATUS] || 'Direncanakan').toLowerCase(), d = hariSelisih_(hariIni, mulai);
    if (stt === 'direncanakan') {
      if (d >= 0 && d <= 1 && !/^terkirim/i.test(String(row[COL.RAPAT.STATUS_PENGINGAT] || ''))) { belumKal.push(ringkasJudul_(id, row[COL.RAPAT.NAMA])); if (d === 0) kalHariIni = true; }
      if (mulai.getTime() + durasiRapat_(row[COL.RAPAT.DURASI]) * 60000 < sekarang.getTime() && d >= -60) lewat.push(ringkasJudul_(id, row[COL.RAPAT.NAMA]));
    } else if (stt === 'selesai' && d >= -60 && d <= 0 && !adaNotulen[id]) tanpaNotulen.push(ringkasJudul_(id, row[COL.RAPAT.NAMA]));
  });
  tambah('rapat_kalender', 'Rapat hari ini/besok belum diundang lewat kalender', kalHariIni ? 'merah' : 'kuning', ['kalender-reminder'], belumKal);
  tambah('rapat_lewat', 'Rapat sudah lewat tetapi belum ditandai Selesai/Batal', 'kuning', ['input-form'], lewat);
  tambah('rapat_notulen', 'Rapat selesai belum memiliki notulen', 'kuning', ['notulen'], tanpaNotulen);

  // Surat Tugas
  const stBelumGen = [], stBelumKirim = [], stTerlambat = [];
  let stMendesak = false;
  baris('Surat_Tugas').forEach(function (row) {
    const id = String(row[COL.ST.ID] || '').trim(), mulai = parseDateLoose_(row[COL.ST.TGL_MULAI]);
    if (!id || !mulai || normStatusST_(row[COL.ST.STATUS]).toLowerCase() === 'batal') return;
    const dm = hariSelisih_(hariIni, mulai), selesai = tglSelesaiEfektif_(row) || mulai, sejakSelesai = hariSelisih_(selesai, hariIni);
    const adaDok = !!(row[COL.ST.URL_DOCS] || row[COL.ST.URL_PDF]), adaBukti = !!String(row[COL.ST.URL_BUKTI] || '').trim();
    const j = ringkasJudul_(id, row[COL.ST.JUDUL]);
    if (!adaDok && dm <= 14 && dm >= -30) { stBelumGen.push(j); if (dm <= 2) stMendesak = true; }
    if (adaDok && String(row[COL.ST.STATUS_EMAIL] || 'Belum Dikirim') === 'Belum Dikirim' && dm >= -30) stBelumKirim.push(j);
    if (!adaBukti && sejakSelesai > 0 && sejakSelesai <= 90) stTerlambat.push(j);
  });
  tambah('st_terlambat', 'Surat Tugas terlambat lapor (sudah selesai, belum ada bukti)', 'merah', ['laporan-st', 'st-monitoring'], stTerlambat);
  tambah('st_generate', 'Surat Tugas belum digenerate', stMendesak ? 'merah' : 'kuning', ['st-generate'], stBelumGen);
  tambah('st_kirim', 'Surat Tugas sudah dibuat tetapi belum dikirim ke peminta', 'kuning', ['st-monitoring'], stBelumKirim);

  // Surat Tugas Panitia
  const stpBelumGen = [];
  let stpMendesak = false;
  baris('Surat_Tugas_Panitia').forEach(function (row) {
    const id = String(row[COL.STP.ID] || '').trim(), mulai = parseDateLoose_(row[COL.STP.TGL_MULAI]);
    if (!id || !mulai || normStatusST_(row[COL.STP.STATUS]).toLowerCase() === 'batal') return;
    const dm = hariSelisih_(hariIni, mulai);
    if (!(row[COL.STP.URL_DOCS] || row[COL.STP.URL_PDF]) && dm <= 14 && dm >= -30) { stpBelumGen.push(ringkasJudul_(id, row[COL.STP.JUDUL])); if (dm <= 2) stpMendesak = true; }
  });
  tambah('stp_generate', 'Surat Tugas Panitia belum digenerate', stpMendesak ? 'merah' : 'kuning', ['st-panitia-list'], stpBelumGen);

  // Bentrok jadwal rapat mendatang
  try {
    tambah('rapat_bentrok', 'Jadwal rapat mendatang yang bentrok', 'kuning', ['input-form'], bentrokAntarRapat_(sekarang.getTime()).map(function (b) { return b.a.id + ' ↔ ' + b.b.id; }));
  } catch (e) { logError_('perluTindakan.bentrok', e); }

  const tingkat = { merah: 0, kuning: 1 };
  items.sort(function (a, b) { return tingkat[a.tingkat] - tingkat[b.tingkat] || b.jumlah - a.jumlah; });
  return items;
}

// hasil Pemeriksa Data terakhir (disimpan setiap pemeriksaan dijalankan) untuk ditampilkan ke Admin di dashboard
function integritasTerakhir_() {
  try { const v = PropertiesService.getScriptProperties().getProperty('INTEGRITAS_LAST'); return v ? JSON.parse(v) : null; } catch (e) { return null; }
}

// ==========================================
// 0g. DASHBOARD TAHAP 2: ringkasan periode, perbandingan, kepatuhan laporan, beban pegawai
// ==========================================
const NAMA_BULAN_ = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];

function rentangPeriode_(tahun, bulan) {
  return bulan ? { mulai: new Date(tahun, bulan - 1, 1), akhirEx: new Date(tahun, bulan, 1) }
               : { mulai: new Date(tahun, 0, 1), akhirEx: new Date(tahun + 1, 0, 1) };
}
// periode pembanding: tahun penuh -> tahun lalu; bulan -> bulan sebelumnya (atau bulan yang sama tahun lalu)
function periodePembanding_(tahun, bulan, mode) {
  if (!bulan) return { tahun: tahun - 1, bulan: 0 };
  if (mode === 'tahunlalu') return { tahun: tahun - 1, bulan: bulan };
  return bulan === 1 ? { tahun: tahun - 1, bulan: 12 } : { tahun: tahun, bulan: bulan - 1 };
}
function labelPeriode_(tahun, bulan) { return bulan ? NAMA_BULAN_[bulan - 1] + ' ' + tahun : 'Tahun ' + tahun; }
function persen_(a, b) { return Math.round(a / b * 1000) / 10; }
function rata1_(jumlah, n) { return n ? Math.round(jumlah / n * 10) / 10 : null; }

// membaca semua sheet SEKALI lalu menyiapkan struktur ringan untuk dihitung berkali-kali
function bacaDataPeriode_() {
  const hariIni = nowDate_();
  const baris = function (nama) { const sh = getSheetOrNull_(nama); return (sh && sh.getLastRow() > 1) ? sh.getDataRange().getValues().slice(1) : []; };
  // peta identitas pegawai: nama unik -> email (nama kembar tidak dipetakan agar tidak tertukar)
  const emailKeNama = {}, namaKeEmail = {}, cacahNama = {};
  baris('Pegawai').forEach(function (r) {
    const e = String(r[COL.PEGAWAI.EMAIL] || '').trim().toLowerCase(), n = String(r[COL.PEGAWAI.NAMA] || '').trim();
    if (e) emailKeNama[e] = n;
    if (n) cacahNama[n.toLowerCase()] = (cacahNama[n.toLowerCase()] || 0) + 1;
  });
  baris('Pegawai').forEach(function (r) {
    const e = String(r[COL.PEGAWAI.EMAIL] || '').trim().toLowerCase(), n = String(r[COL.PEGAWAI.NAMA] || '').trim().toLowerCase();
    if (e && n && cacahNama[n] === 1) namaKeEmail[n] = e;
  });
  const orang = function (nama, email) {
    nama = String(nama || '').trim(); email = String(email || '').trim().toLowerCase();
    if (email.indexOf('@') !== -1) return { key: 'e:' + email, nama: emailKeNama[email] || nama || email };
    const k = nama.toLowerCase(), e = namaKeEmail[k];
    return e ? { key: 'e:' + e, nama: emailKeNama[e] || nama } : (k ? { key: 'n:' + k, nama: nama } : null);
  };
  const unik = function (daftar) { const s = {}, out = []; daftar.forEach(function (o) { if (o && !s[o.key]) { s[o.key] = true; out.push(o); } }); return out; };

  const adaNotulen = {};
  baris('Notulen').forEach(function (r) { const k = String(r[COL.NOTULEN.ID_RAPAT] || '').trim(); if (k) adaNotulen[k] = true; });
  const D = { hariIni: hariIni, rapat: [], st: [], stp: [] };
  baris('Rapat').forEach(function (row) {
    const id = String(row[COL.RAPAT.ID] || '').trim(), mulai = parseDateLoose_(row[COL.RAPAT.TANGGAL]);
    if (!id || !mulai) return;
    const nm = pipaBersih_(row[COL.RAPAT.PESERTA_NAMA]), em = pipaBersih_(row[COL.RAPAT.PESERTA_EMAIL]);
    const daftar = nm.map(function (n, i) { return orang(n, em[i]); });
    daftar.push(orang(row[COL.RAPAT.PENGUNDANG], row[COL.RAPAT.EMAIL_PENGUNDANG]));
    D.rapat.push({ id: id, mulai: mulai, stt: String(row[COL.RAPAT.STATUS] || 'Direncanakan').toLowerCase(), dur: durasiRapat_(row[COL.RAPAT.DURASI]), adaNotulen: !!adaNotulen[id], orang: unik(daftar) });
  });
  baris('Surat_Tugas').forEach(function (row) {
    const id = String(row[COL.ST.ID] || '').trim(), mulai = parseDateLoose_(row[COL.ST.TGL_MULAI]);
    if (!id || !mulai) return;
    const selesai = tglSelesaiEfektif_(row) || mulai, nm = pipaBersih_(row[COL.ST.PESERTA_NAMA]), em = pipaBersih_(row[COL.ST.PESERTA_EMAIL]);
    D.st.push({ id: id, mulai: mulai, selesai: selesai, stt: normStatusST_(row[COL.ST.STATUS]).toLowerCase(), jml: Number(row[COL.ST.JML_PESERTA]) || nm.filter(Boolean).length,
      hari: Math.max(1, hariSelisih_(mulai, selesai) + 1), adaBukti: !!String(row[COL.ST.URL_BUKTI] || '').trim(), orang: unik(nm.map(function (n, i) { return orang(n, em[i]); })) });
  });
  baris('Surat_Tugas_Panitia').forEach(function (row) {
    const id = String(row[COL.STP.ID] || '').trim(), mulai = parseDateLoose_(row[COL.STP.TGL_MULAI]);
    if (!id || !mulai) return;
    const nm = pipaBersih_(row[COL.STP.PESERTA_NAMA]);
    D.stp.push({ id: id, mulai: mulai, stt: normStatusST_(row[COL.STP.STATUS]).toLowerCase(), jml: Number(row[COL.STP.JML_PESERTA]) || nm.filter(Boolean).length,
      orang: unik(nm.map(function (n) { return orang(n, ''); })) });
  });
  return D;
}

function metrikPeriode_(D, r) {
  const dlm = function (d) { return d.getTime() >= r.mulai.getTime() && d.getTime() < r.akhirEx.getTime(); };
  const rp = { total: 0, selesai: 0, batal: 0, direncanakan: 0, pembatalanPct: null, notulenPct: null, rataDurasi: null };
  const st = { total: 0, terlaksana: 0, batal: 0, rataPeserta: null, orangHari: 0, eligible: 0, bukti: 0, terlambat: 0, kepatuhanPct: null };
  const pn = { total: 0, aktif: 0, batal: 0, rataAnggota: null };
  let durJml = 0, durN = 0, selN = 0, selNot = 0, pesJml = 0, pesN = 0, angJml = 0, angN = 0;
  D.rapat.forEach(function (x) {
    if (!dlm(x.mulai)) return;
    rp.total++;
    if (x.stt === 'batal') { rp.batal++; return; }
    if (x.stt === 'selesai') { rp.selesai++; selN++; if (x.adaNotulen) selNot++; } else rp.direncanakan++;
    durJml += x.dur; durN++;
  });
  D.st.forEach(function (x) {
    if (!dlm(x.mulai)) return;
    st.total++;
    if (x.stt === 'batal') { st.batal++; return; }
    if (x.stt === 'terlaksana') st.terlaksana++;
    st.orangHari += x.jml * x.hari; pesJml += x.jml; pesN++;
    if (hariSelisih_(x.selesai, D.hariIni) > 0) { st.eligible++; if (x.adaBukti) st.bukti++; }
  });
  D.stp.forEach(function (x) {
    if (!dlm(x.mulai)) return;
    pn.total++;
    if (x.stt === 'batal') { pn.batal++; return; }
    pn.aktif++; angJml += x.jml; angN++;
  });
  rp.pembatalanPct = rp.total ? persen_(rp.batal, rp.total) : null;
  rp.notulenPct = selN ? persen_(selNot, selN) : null;
  rp.rataDurasi = durN ? Math.round(durJml / durN) : null;
  st.rataPeserta = rata1_(pesJml, pesN);
  st.terlambat = st.eligible - st.bukti;
  st.kepatuhanPct = st.eligible ? persen_(st.bukti, st.eligible) : null;
  pn.rataAnggota = rata1_(angJml, angN);
  return { rapat: rp, st: st, stp: pn };
}

function perBulanTahun_(D, tahun) {
  const o = { rapat: Array(12).fill(0), st: Array(12).fill(0), stp: Array(12).fill(0) };
  [['rapat', D.rapat], ['st', D.st], ['stp', D.stp]].forEach(function (p) {
    p[1].forEach(function (x) { if (x.stt !== 'batal' && x.mulai.getFullYear() === tahun) o[p[0]][x.mulai.getMonth()]++; });
  });
  return o;
}
function kepatuhanBulanan_(D, tahun) {
  const el = Array(12).fill(0), bk = Array(12).fill(0);
  D.st.forEach(function (x) {
    if (x.stt === 'batal' || x.mulai.getFullYear() !== tahun || hariSelisih_(x.selesai, D.hariIni) <= 0) return;
    el[x.mulai.getMonth()]++; if (x.adaBukti) bk[x.mulai.getMonth()]++;
  });
  return el.map(function (n, i) { return n ? persen_(bk[i], n) : null; });
}
function bebanPegawai_(D, r) {
  const dlm = function (d) { return d.getTime() >= r.mulai.getTime() && d.getTime() < r.akhirEx.getTime(); };
  const peta = {};
  [['rapat', D.rapat], ['st', D.st], ['panitia', D.stp]].forEach(function (p) {
    p[1].forEach(function (x) {
      if (x.stt === 'batal' || !dlm(x.mulai)) return;
      x.orang.forEach(function (o) { const e = peta[o.key] = peta[o.key] || { nama: o.nama, rapat: 0, st: 0, panitia: 0 }; e[p[0]]++; });
    });
  });
  return Object.keys(peta).map(function (k) { const e = peta[k]; e.total = e.rapat + e.st + e.panitia; return e; })
    .sort(function (a, b) { return b.total - a.total || (a.nama < b.nama ? -1 : a.nama > b.nama ? 1 : 0); }).slice(0, 10);
}

function getDashboardPeriode_(tahun, bulan, mode) {
  try {
    const D = bacaDataPeriode_(), tz = Session.getScriptTimeZone();
    const ymd = function (d) { return Utilities.formatDate(d, tz, 'yyyy-MM-dd'); };
    const pb = periodePembanding_(tahun, bulan, mode), r = rentangPeriode_(tahun, bulan), rp = rentangPeriode_(pb.tahun, pb.bulan);
    const tahunAda = {}; tahunAda[nowDate_().getFullYear()] = true; tahunAda[tahun] = true;
    [D.rapat, D.st, D.stp].forEach(function (l) { l.forEach(function (x) { tahunAda[x.mulai.getFullYear()] = true; }); });
    return { success: true, data: {
      periode: { tahun: tahun, bulan: bulan, label: labelPeriode_(tahun, bulan), mulai: ymd(r.mulai), akhir: ymd(new Date(r.akhirEx.getTime() - 86400000)) },
      pembanding: { mode: mode, tahun: pb.tahun, bulan: pb.bulan, label: labelPeriode_(pb.tahun, pb.bulan) },
      sekarang: metrikPeriode_(D, r), sebelumnya: metrikPeriode_(D, rp),
      perBulan: { tahun: perBulanTahun_(D, tahun), tahunLalu: perBulanTahun_(D, tahun - 1) },
      kepatuhanBulanan: kepatuhanBulanan_(D, tahun),
      bebanPegawai: bebanPegawai_(D, r),
      tahunTersedia: Object.keys(tahunAda).map(Number).sort(function (a, b) { return b - a; }).slice(0, 10) } };
  } catch (e) { logError_('getDashboardPeriode', e); return { success: false, message: e.message }; }
}

// ==========================================
// 0h. DASHBOARD TAHAP 3: heatmap kepadatan jadwal rapat (hari x jam)
// ==========================================
const NAMA_HARI_ = ['Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu', 'Minggu'];

function parseYmd_(s) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(s === null || s === undefined ? '' : s).trim());
  if (!m) return null;
  const d = new Date(+m[1], +m[2] - 1, +m[3]);
  return (d.getFullYear() === +m[1] && d.getMonth() === +m[2] - 1 && d.getDate() === +m[3]) ? d : null;   // tolak 2026-02-31 dsb.
}

// Matriks 7 (Senin..Minggu) x 24 (jam). Rapat bukan-Batal yang DIMULAI pada rentang [dari, sampai] mengisi setiap jam yang
// dilaluinya (rapat 09:00-10:30 mengisi jam 09 dan 10; rapat lewat tengah malam mengisi hari berikutnya).
// metrik: 'rapat' (bobot 1 per rapat) atau 'peserta' (bobot = jumlah peserta).
function getHeatmapJadwal_(dari, sampai, metrik) {
  try {
    const tz = Session.getScriptTimeZone(), hariIni = awalHari_(nowDate_());
    let a = parseYmd_(dari), b = parseYmd_(sampai);
    if (!a || !b) { b = hariIni; a = new Date(b.getFullYear(), b.getMonth() - 6, b.getDate()); }          // bawaan: 6 bulan terakhir
    if (a.getTime() > b.getTime()) { const t = a; a = b; b = t; }
    const MAKS = 1100 * 86400000;
    if (b.getTime() - a.getTime() > MAKS) a = new Date(b.getTime() - MAKS);
    const akhirEx = new Date(b.getFullYear(), b.getMonth(), b.getDate() + 1), mt = metrik === 'peserta' ? 'peserta' : 'rapat';
    const M = []; for (let i = 0; i < 7; i++) M.push(Array(24).fill(0));
    let total = 0, jamMin = null, jamMax = null;
    const sh = getSheetOrNull_('Rapat');
    if (sh && sh.getLastRow() > 1) sh.getDataRange().getValues().slice(1).forEach(function (row) {
      const id = String(row[COL.RAPAT.ID] || '').trim();
      if (!id || String(row[COL.RAPAT.STATUS] || 'Direncanakan').toLowerCase() === 'batal') return;
      const mulai = parseDateLoose_(row[COL.RAPAT.TANGGAL]);
      if (!mulai || mulai.getTime() < a.getTime() || mulai.getTime() >= akhirEx.getTime()) return;
      const akhir = mulai.getTime() + durasiRapat_(row[COL.RAPAT.DURASI]) * 60000;
      const bobot = mt === 'peserta' ? pipaBersih_(row[COL.RAPAT.PESERTA_NAMA]).filter(Boolean).length : 1;
      total++;
      let slot = new Date(mulai.getFullYear(), mulai.getMonth(), mulai.getDate(), mulai.getHours());
      while (slot.getTime() < akhir) {
        const h = slot.getHours();
        M[(slot.getDay() + 6) % 7][h] += bobot;
        if (jamMin === null || h < jamMin) jamMin = h;
        if (jamMax === null || h > jamMax) jamMax = h;
        slot = new Date(slot.getTime() + 3600000);
      }
    });
    let puncak = null;
    for (let d = 0; d < 7; d++) for (let h = 0; h < 24; h++) if (M[d][h] > 0 && (!puncak || M[d][h] > puncak.nilai)) puncak = { hari: NAMA_HARI_[d], hariIndeks: d, jam: h, nilai: M[d][h] };
    const ymd = function (d) { return Utilities.formatDate(d, tz, 'yyyy-MM-dd'); };
    return { success: true, data: { dari: ymd(a), sampai: ymd(b), metrik: mt, hari: NAMA_HARI_, matriks: M, totalRapat: total,
      jumlahMinggu: Math.max(1, Math.ceil(((b.getTime() - a.getTime()) / 86400000 + 1) / 7)), jamMin: jamMin, jamMax: jamMax, puncak: puncak } };
  } catch (e) { logError_('getHeatmapJadwal', e); return { success: false, message: e.message }; }
}

// ==========================================
// 0i. SNAPSHOT PDF UNTUK PIMPINAN (Google Docs -> PDF; privat; opsional dikirim lewat email)
// ==========================================
const KPI_SNAP_ = [
  { k: ['rapat', 'total'], label: 'Total Rapat', unit: 'n', baik: 'netral' },
  { k: ['rapat', 'pembatalanPct'], label: 'Tingkat Pembatalan Rapat', unit: 'pct', baik: 'rendah' },
  { k: ['rapat', 'notulenPct'], label: 'Rapat Selesai Bernotulen', unit: 'pct', baik: 'tinggi' },
  { k: ['rapat', 'rataDurasi'], label: 'Rata-rata Durasi Rapat (menit)', unit: 'n', baik: 'netral' },
  { k: ['st', 'total'], label: 'Total Surat Tugas', unit: 'n', baik: 'netral' },
  { k: ['st', 'kepatuhanPct'], label: 'Kepatuhan Laporan Surat Tugas', unit: 'pct', baik: 'tinggi' },
  { k: ['st', 'orangHari'], label: 'Orang-hari Penugasan', unit: 'n', baik: 'netral' },
  { k: ['stp', 'total'], label: 'Total Surat Tugas Panitia', unit: 'n', baik: 'netral' }
];
const BULAN_SNAP_ = ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'];
var SNAP_ERR_ = 0;     // jumlah kegagalan penataan gaya pada satu pembuatan (isi dokumen tetap benar)

// ---------- Pemformatan ----------
function fmtAngka_(n, desimal) {
  if (n === null || n === undefined || isNaN(n)) return '—';
  const v = desimal ? Math.round(n * 10) / 10 : Math.round(n), b = String(v).split('.');
  return b[0].replace(/\B(?=(\d{3})+(?!\d))/g, '.') + (b[1] ? ',' + b[1] : '');
}
function fmtKpi_(n, unit) {
  if (n === null || n === undefined) return '—';
  return unit === 'pct' ? fmtAngka_(n, true) + '%' : fmtAngka_(n, n % 1 !== 0);
}
// baik: 'tinggi' (naik = baik), 'rendah' (naik = buruk), 'netral'
function deltaSnap_(cur, prev, unit, baik) {
  if (cur === null || cur === undefined || prev === null || prev === undefined) return { teks: 'Tidak ada pembanding', warna: '#a0aec0' };
  const d = Math.round((cur - prev) * 10) / 10;
  if (d === 0) return { teks: 'Tetap', warna: '#718096' };
  const naik = d > 0, tanda = naik ? '+' : '−';
  let teks = (naik ? '▲ ' : '▼ ') + tanda + fmtAngka_(Math.abs(d), d % 1 !== 0) + (unit === 'pct' ? ' pp' : '');
  if (unit !== 'pct' && prev) teks += ' (' + tanda + fmtAngka_(Math.abs(d / prev * 100), true) + '%)';
  const baikNaik = baik === 'tinggi' ? naik : (baik === 'rendah' ? !naik : null);
  return { teks: teks, warna: baik === 'netral' ? '#4a5568' : (baikNaik ? '#2f855a' : '#c53030') };
}
function batangTeks_(nilai, maks, lebar) {
  if (!nilai || !maks) return '';
  return new Array(Math.max(1, Math.round(nilai / maks * lebar)) + 1).join('█');
}
function warnaHeat_(a) {       // 0..1 -> putih kebiruan s/d biru tua
  const mix = function (x, y) { return ('0' + Math.round(x + (y - x) * a).toString(16)).slice(-2); };
  return '#' + mix(235, 90) + mix(238, 103) + mix(250, 216);
}

// ---------- Data per pengguna (dipakai juga oleh dashboard) ----------
function tindakanUntukUser_(user) {
  const raw = cachedList_('tindakan', function () { return { success: true, items: getPerluTindakanRaw_() }; });
  const out = [];
  if (isAdm_(user.role)) {
    const last = integritasTerakhir_();
    if (last && last.error > 0) out.push({ kunci: 'integritas', label: 'Data bermasalah (Error) menurut Pemeriksa Data', tingkat: 'merah', jumlah: last.error, contoh: ['Diperiksa ' + last.waktu], menu: 'integritas' });
  }
  ((raw && raw.items) || []).forEach(function (it) {
    const boleh = it.menus.filter(function (m) { return hasMenu_(user, [m]); });
    if (boleh.length) out.push({ kunci: it.kunci, label: it.label, tingkat: it.tingkat, jumlah: it.jumlah, contoh: it.contoh, menu: boleh[0] });
  });
  return { success: !!(raw && raw.success), items: out };
}
function agendaUntukUser_(user) {
  const res = cachedList_('agenda7', function () { return getAgenda7Hari_(); });
  if (res && res.success && res.data && !hasMenu_(user, ['st-panitia-list', 'st-panitia-input'])) {
    res.data.items = res.data.items.filter(function (x) { return x.jenis !== 'panitia'; });
    res.data.total = res.data.items.length;
  }
  return res;
}

// ---------- Sorotan otomatis (aturan sederhana & transparan) ----------
function sorotanSnapshot_(P, tindakan) {
  const s = P.sekarang, b = P.sebelumnya, lb = P.pembanding.label, out = [];
  if (s.rapat.total || b.rapat.total) {
    let t = 'Rapat pada periode ini berjumlah ' + fmtAngka_(s.rapat.total);
    if (b.rapat.total) {
      const d = s.rapat.total - b.rapat.total;
      t += d === 0 ? ', sama dengan ' + lb : ', ' + (d > 0 ? 'naik ' : 'turun ') + fmtAngka_(Math.abs(d / b.rapat.total * 100), true) + '% dibanding ' + lb;
    }
    out.push(t + '.');
  }
  if (s.rapat.pembatalanPct !== null && s.rapat.pembatalanPct >= 20) out.push('Tingkat pembatalan rapat ' + fmtAngka_(s.rapat.pembatalanPct, true) + '% (' + s.rapat.batal + ' dari ' + s.rapat.total + ' rapat) tergolong tinggi.');
  if (s.rapat.notulenPct !== null && s.rapat.notulenPct < 80) out.push('Hanya ' + fmtAngka_(s.rapat.notulenPct, true) + '% rapat selesai yang memiliki notulen.');
  if (s.st.total) out.push('Surat Tugas berjumlah ' + fmtAngka_(s.st.total) + ' dengan ' + fmtAngka_(s.st.orangHari) + ' orang-hari penugasan.');
  if (s.st.eligible) out.push('Kepatuhan laporan Surat Tugas ' + fmtAngka_(s.st.kepatuhanPct, true) + '% (' + s.st.bukti + ' dari ' + s.st.eligible + '); ' + s.st.terlambat + ' belum memiliki bukti laporan.');
  if (s.stp.total) out.push('Surat Tugas Panitia berjumlah ' + fmtAngka_(s.stp.total) + '.');
  const mendesak = (tindakan || []).filter(function (x) { return x.tingkat === 'merah'; }).reduce(function (a, x) { return a + x.jumlah; }, 0);
  if (mendesak) out.push(mendesak + ' butir memerlukan tindakan mendesak (lihat bagian Perlu Tindakan).');
  if (!out.length) out.push('Tidak ada kegiatan tercatat pada periode ini.');
  return out.slice(0, 6);
}

// ---------- Folder & pembersihan ----------
function getFolderSnapshot_() {
  const props = PropertiesService.getScriptProperties(), fid = props.getProperty('SNAPSHOT_FOLDER_ID');
  let folder = null;
  if (fid) { try { folder = DriveApp.getFolderById(fid); } catch (e) { folder = null; } }
  if (!folder) { folder = DriveApp.createFolder('SIMRAPAT Snapshot'); props.setProperty('SNAPSHOT_FOLDER_ID', folder.getId()); }
  return folder;
}
function bersihkanSnapshot_(folder) {       // snapshot dapat dibuat ulang kapan saja: dibuang setelah 60 hari
  try {
    const batas = nowDate_().getTime() - 60 * 86400000, it = folder.getFiles();
    while (it.hasNext()) { const f = it.next(); if (String(f.getName()).indexOf('Snapshot_') === 0 && f.getDateCreated().getTime() < batas) f.setTrashed(true); }
  } catch (e) { logError_('bersihkanSnapshot', e); }
}

// ---------- Penataan dokumen ----------
function atrDoc_(obj) { const A = DocumentApp.Attribute, o = {}; Object.keys(obj).forEach(function (k) { o[A[k]] = obj[k]; }); return o; }
function gayaEl_(el, obj) { try { el.setAttributes(atrDoc_(obj)); } catch (e) { SNAP_ERR_++; } }
function teksDoc_(body, t, o) {
  o = o || {};
  const p = body.appendParagraph(String(t));
  gayaEl_(p, { FONT_FAMILY: 'Arial', FONT_SIZE: o.ukuran || 9.5, BOLD: !!o.tebal, ITALIC: !!o.miring, FOREGROUND_COLOR: o.warna || '#2d3748' });
  try { p.setSpacingBefore(o.sebelum || 0); p.setSpacingAfter(o.sesudah === undefined ? 3 : o.sesudah); } catch (e) { SNAP_ERR_++; }
  return p;
}
function judulDoc_(body, t) { return teksDoc_(body, t, { ukuran: 12, tebal: true, warna: '#4c51bf', sebelum: 12, sesudah: 4 }); }
function tabelDoc_(body, baris, lebar, o) {
  o = o || {};
  const tb = body.appendTable(baris);
  try { tb.setBorderWidth(0.5); tb.setBorderColor('#cbd5e0'); lebar.forEach(function (w, i) { tb.setColumnWidth(i, w); }); } catch (e) { SNAP_ERR_++; }
  const tengah = o.tengah || [], header = o.header !== false;
  for (let r = 0; r < baris.length; r++) for (let c = 0; c < baris[r].length; c++) {
    const g = { FONT_FAMILY: 'Arial', FONT_SIZE: o.ukuran || 8, FOREGROUND_COLOR: '#2d3748', BOLD: false, PADDING_TOP: 2, PADDING_BOTTOM: 2, PADDING_LEFT: 4, PADDING_RIGHT: 4 };
    if (r === 0 && header) { g.BACKGROUND_COLOR = '#4c51bf'; g.FOREGROUND_COLOR = '#ffffff'; g.BOLD = true; }
    if (tengah.indexOf(c) !== -1 || (r === 0 && header)) g.HORIZONTAL_ALIGNMENT = DocumentApp.HorizontalAlignment.CENTER;
    if (o.hias) o.hias(r, c, g);
    gayaEl_(tb.getCell(r, c), g);
  }
  return tb;
}

function bangunSnapshotDoc_(doc, S) {
  const body = doc.getBody(), P = S.P, s = P.sekarang, b = P.sebelumnya, th = P.periode.tahun;
  try { body.setPageWidth(595.28); body.setPageHeight(841.89); body.setMarginTop(40); body.setMarginBottom(40); body.setMarginLeft(40); body.setMarginRight(40); } catch (e) { SNAP_ERR_++; }
  teksDoc_(body, 'LAPORAN RINGKASAN KEGIATAN', { ukuran: 17, tebal: true, warna: '#2d3748', sesudah: 0 });
  teksDoc_(body, S.K.sender, { ukuran: 10, warna: '#718096', sesudah: 6 });
  teksDoc_(body, 'Periode: ' + P.periode.label + '   ·   Pembanding: ' + P.pembanding.label, { ukuran: 10.5, tebal: true, sesudah: 1 });
  teksDoc_(body, 'Dibuat ' + S.waktu + ' oleh ' + S.user.nama, { ukuran: 8, warna: '#718096' });

  judulDoc_(body, 'Sorotan');
  S.sorotan.forEach(function (t) {
    const li = body.appendListItem(t);
    try { li.setGlyphType(DocumentApp.GlyphType.BULLET); } catch (e) { SNAP_ERR_++; }
    gayaEl_(li, { FONT_FAMILY: 'Arial', FONT_SIZE: 9.5, FOREGROUND_COLOR: '#2d3748' });
  });

  judulDoc_(body, 'Indikator Utama');
  const kpi = [['Indikator', 'Periode ini', P.pembanding.label, 'Perubahan']], warnaDelta = [];
  KPI_SNAP_.forEach(function (def) {
    const cur = s[def.k[0]][def.k[1]], prev = b[def.k[0]][def.k[1]], dl = deltaSnap_(cur, prev, def.unit, def.baik);
    kpi.push([def.label, fmtKpi_(cur, def.unit), fmtKpi_(prev, def.unit), dl.teks]); warnaDelta.push(dl.warna);
  });
  tabelDoc_(body, kpi, [195, 90, 90, 140], { ukuran: 9, tengah: [1, 2, 3], hias: function (r, c, g) { if (r > 0 && c === 3) { g.FOREGROUND_COLOR = warnaDelta[r - 1]; g.BOLD = true; } } });

  judulDoc_(body, 'Tren Kegiatan per Bulan (' + th + ' dibanding ' + (th - 1) + ')');
  const pb = P.perBulan, total = [], maks = { v: 0 };
  for (let i = 0; i < 12; i++) { total[i] = pb.tahun.rapat[i] + pb.tahun.st[i] + pb.tahun.stp[i]; if (total[i] > maks.v) maks.v = total[i]; }
  const tren = [['Bulan', 'Rapat ' + th, 'Rapat ' + (th - 1), 'ST ' + th, 'ST ' + (th - 1), 'Panitia ' + th, 'Panitia ' + (th - 1), 'Total ' + th]];
  for (let i = 0; i < 12; i++) tren.push([NAMA_BULAN_[i], String(pb.tahun.rapat[i]), String(pb.tahunLalu.rapat[i]), String(pb.tahun.st[i]), String(pb.tahunLalu.st[i]), String(pb.tahun.stp[i]), String(pb.tahunLalu.stp[i]), (total[i] ? total[i] + '  ' : '') + batangTeks_(total[i], maks.v, 18)]);
  tabelDoc_(body, tren, [55, 46, 46, 46, 46, 46, 46, 184], { tengah: [1, 2, 3, 4, 5, 6] });
  teksDoc_(body, 'Hanya kegiatan yang tidak dibatalkan; dihitung dari tanggal mulai.', { ukuran: 7.5, warna: '#718096', miring: true, sebelum: 2 });

  judulDoc_(body, 'Kepatuhan Laporan Surat Tugas');
  teksDoc_(body, s.st.eligible ? fmtAngka_(s.st.kepatuhanPct, true) + '% — ' + s.st.bukti + ' dari ' + s.st.eligible + ' ST yang sudah selesai memiliki bukti laporan  ' + batangTeks_(s.st.kepatuhanPct, 100, 20) : 'Belum ada Surat Tugas yang selesai pada periode ini.', { ukuran: 10, tebal: true });
  const kb = [BULAN_SNAP_.slice(), P.kepatuhanBulanan.map(function (v) { return v === null ? '–' : fmtAngka_(v, true) + '%'; })];
  tabelDoc_(body, kb, [43, 43, 43, 43, 43, 43, 43, 43, 43, 43, 43, 43], { tengah: [0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11], hias: function (r, c, g) {
    if (r === 1) { const v = P.kepatuhanBulanan[c]; if (v !== null) { g.BACKGROUND_COLOR = v >= 80 ? '#c6f6d5' : (v >= 50 ? '#feebc8' : '#fed7d7'); g.BOLD = true; } }
  } });
  teksDoc_(body, 'Persentase ST yang sudah selesai dan memiliki bukti laporan, per bulan mulai tugas (tahun ' + th + ').', { ukuran: 7.5, warna: '#718096', miring: true, sebelum: 2 });

  if (S.beban) {
    judulDoc_(body, 'Beban Kegiatan Pegawai (10 teratas, ' + P.periode.label + ')');
    if (!S.beban.length) teksDoc_(body, 'Belum ada kegiatan berpegawai pada periode ini.');
    else {
      const mx = S.beban[0].total, rows = [['No', 'Nama', 'Rapat', 'ST', 'Panitia', 'Total', '']];
      S.beban.forEach(function (x, i) { rows.push([String(i + 1), x.nama, String(x.rapat), String(x.st), String(x.panitia), String(x.total), batangTeks_(x.total, mx, 16)]); });
      tabelDoc_(body, rows, [25, 180, 45, 45, 50, 45, 125], { tengah: [0, 2, 3, 4, 5] });
    }
  }

  if (S.tindakan) {
    judulDoc_(body, 'Perlu Tindakan');
    if (!S.tindakan.length) teksDoc_(body, 'Tidak ada butir yang perlu ditindaklanjuti.');
    else {
      const rows = [['Prioritas', 'Butir', 'Jumlah', 'Contoh']];
      S.tindakan.forEach(function (x) { rows.push([x.tingkat === 'merah' ? 'Mendesak' : 'Perlu', x.label, String(x.jumlah), (x.contoh || []).join('; ')]); });
      tabelDoc_(body, rows, [60, 235, 40, 180], { tengah: [0, 2], hias: function (r, c, g) { if (r > 0 && c === 0) { g.BACKGROUND_COLOR = S.tindakan[r - 1].tingkat === 'merah' ? '#fed7d7' : '#feebc8'; g.BOLD = true; } } });
    }
  }

  if (S.agenda) {
    judulDoc_(body, 'Agenda 7 Hari ke Depan');
    if (!S.agenda.length) teksDoc_(body, 'Tidak ada kegiatan terjadwal 7 hari ke depan.');
    else {
      const label = { rapat: 'Rapat', st: 'ST', panitia: 'Panitia' }, tampil = S.agenda.slice(0, 25);
      const rows = [['Tanggal', 'Jam', 'Jenis', 'Kegiatan', 'Tempat']];
      tampil.forEach(function (x) { rows.push([x.tanggal, x.jam || '', label[x.jenis] || '', x.judul + (x.totalHari > 1 ? ' (hari ke-' + x.hariKe + '/' + x.totalHari + ')' : ''), x.tempat || '']); });
      tabelDoc_(body, rows, [62, 62, 42, 234, 115], { tengah: [0, 1, 2] });
      if (S.agenda.length > tampil.length) teksDoc_(body, '… dan ' + (S.agenda.length - tampil.length) + ' entri lainnya.', { ukuran: 7.5, warna: '#718096', miring: true, sebelum: 2 });
    }
  }

  if (S.heat) {
    const d = S.heat, M = d.matriks;
    judulDoc_(body, 'Kepadatan Jadwal Rapat (' + d.dari + ' s/d ' + d.sampai + ')');
    if (!d.totalRapat) teksDoc_(body, 'Belum ada rapat pada rentang ini.');
    else {
      const j0 = Math.min(7, d.jamMin === null ? 7 : d.jamMin), j1 = Math.max(18, d.jamMax === null ? 18 : d.jamMax), nh = j1 - j0 + 1;
      let mk = 0;
      for (let di = 0; di < 7; di++) for (let h = j0; h <= j1; h++) if (M[di][h] > mk) mk = M[di][h];
      const head = ['Hari']; for (let h = j0; h <= j1; h++) head.push(('0' + h).slice(-2)); head.push('Jml');
      const rows = [head];
      for (let di = 0; di < 7; di++) {
        const r = [NAMA_HARI_[di]]; let jb = 0;
        for (let h = 0; h < 24; h++) jb += M[di][h];
        for (let h = j0; h <= j1; h++) r.push(M[di][h] ? String(M[di][h]) : '');
        r.push(String(jb)); rows.push(r);
      }
      const w = Math.max(12, Math.floor((515 - 88) / nh)), lebar = [52]; for (let i = 0; i < nh; i++) lebar.push(w); lebar.push(36);
      const tengah = []; for (let c = 1; c <= nh + 1; c++) tengah.push(c);
      tabelDoc_(body, rows, lebar, { ukuran: nh > 14 ? 6 : 8, tengah: tengah, hias: function (r, c, g) {
        if (r > 0 && c >= 1 && c <= nh) { const v = M[r - 1][j0 + c - 1], a = mk ? v / mk : 0; g.BACKGROUND_COLOR = v ? warnaHeat_(0.12 + a * 0.88) : '#f7fafc'; if (a > 0.55) g.FOREGROUND_COLOR = '#ffffff'; g.BOLD = !!v; }
      } });
      teksDoc_(body, d.totalRapat + ' rapat dianalisis' + (d.puncak ? '; terpadat: ' + d.puncak.hari + ' ' + ('0' + d.puncak.jam).slice(-2) + ':00 (' + d.puncak.nilai + ' rapat)' : '') + '. Sel = jumlah rapat yang berlangsung pada jam tersebut.', { ukuran: 7.5, warna: '#718096', miring: true, sebelum: 2 });
    }
  }
  teksDoc_(body, brandTeks_('Dokumen internal. Dibuat otomatis oleh SIMRAPAT dari data Spreadsheet per ' + S.waktu + '.'), { ukuran: 7.5, warna: '#a0aec0', miring: true, sebelum: 14 });
  try {      // dokumen baru membawa satu paragraf kosong di awal
    const pertama = body.getChild(0);
    if (pertama.getType() === DocumentApp.ElementType.PARAGRAPH && body.getNumChildren() > 1 && pertama.asParagraph().getText() === '') pertama.removeFromParent();
  } catch (e) {}
}

// ---------- Pembuatan snapshot ----------
function kumpulkanSnapshot_(user, tahun, bulan, mode, bagian) {
  const P = cachedList_('dashPeriode_' + tahun + '_' + bulan + '_' + mode, function () { return getDashboardPeriode_(tahun, bulan, mode); });
  if (!P || !P.success) throw new Error((P && P.message) || 'Gagal menghitung ringkasan periode.');
  const tz = Session.getScriptTimeZone(), hariIni = awalHari_(nowDate_()), catatan = [];
  const S = { user: user, P: P.data, K: getKontak_(), waktu: nowStr_(), beban: null, tindakan: null, agenda: null, heat: null, catatan: catatan };
  if (bagian.beban) {
    if (hasMenu_(user, ['riwayat-pegawai'])) S.beban = P.data.bebanPegawai || [];
    else catatan.push('Bagian Beban Kegiatan Pegawai dilewati (tidak berhak).');
  }
  if (bagian.tindakan) {
    S.tindakan = tindakanUntukUser_(user).items;
    const ag = agendaUntukUser_(user);
    S.agenda = (ag && ag.success && ag.data) ? ag.data.items : [];
  }
  if (bagian.heatmap) {
    const sampai = Utilities.formatDate(hariIni, tz, 'yyyy-MM-dd'), dari = Utilities.formatDate(new Date(hariIni.getFullYear(), hariIni.getMonth() - 6, hariIni.getDate()), tz, 'yyyy-MM-dd');
    const hm = cachedList_('heat_' + dari + '_' + sampai + '_rapat', function () { return getHeatmapJadwal_(dari, sampai, 'rapat'); });
    if (hm && hm.success) S.heat = hm.data;
  }
  S.sorotan = sorotanSnapshot_(S.P, S.tindakan);
  return S;
}

function buatSnapshotPimpinan_(user, opsi) {
  let doc = null;
  const cache = CacheService.getScriptCache(), kt = 'snapthr_' + String(user.email).toLowerCase();
  try {
    opsi = opsi || {};
    let tahun = parseInt(opsi.tahun, 10); if (isNaN(tahun) || tahun < 2000 || tahun > 2100) tahun = nowDate_().getFullYear();
    let bulan = parseInt(opsi.bulan, 10); if (isNaN(bulan) || bulan < 0 || bulan > 12) bulan = 0;
    const mode = opsi.mode === 'tahunlalu' ? 'tahunlalu' : 'sebelumnya', bg = opsi.bagian || {};
    const bagian = { tindakan: bg.tindakan !== false, beban: bg.beban !== false, heatmap: bg.heatmap !== false };
    const seen = {}, penerima = sanitizeEmailList_(opsi.kirimKe).split(', ').filter(function (e) { const k = e.toLowerCase(); if (!e || seen[k]) return false; seen[k] = true; return true; });
    if (penerima.length > 10) return { success: false, message: 'Maksimal 10 penerima email.' };
    if (penerima.length && !hasMenu_(user, ['laporan-export'])) return { success: false, message: 'Anda tidak memiliki hak mengirim snapshot lewat email. Hubungi Admin.' };
    if (penerima.length && !kuotaCukup_(penerima.length)) return { success: false, message: 'Kuota email harian hampir habis. Coba lagi besok atau kurangi penerima.' };
    if (cache.get(kt)) return { success: false, message: 'Snapshot baru saja dibuat. Tunggu beberapa detik lalu coba lagi.' };
    cache.put(kt, '1', 20);

    SNAP_ERR_ = 0;
    const S = kumpulkanSnapshot_(user, tahun, bulan, mode, bagian), tz = Session.getScriptTimeZone();
    const nama = 'Snapshot_' + S.P.periode.label.replace(/\s+/g, '_') + '_' + Utilities.formatDate(nowDate_(), tz, 'yyyyMMdd_HHmm');
    doc = DocumentApp.create(nama);
    bangunSnapshotDoc_(doc, S);
    doc.saveAndClose();
    Utilities.sleep(jedaDokumen_(3000));
    const docFile = DriveApp.getFileById(doc.getId());
    const pdfBlob = docFile.getAs('application/pdf');
    const folder = getFolderSnapshot_();
    const pdfFile = folder.createFile(pdfBlob).setName(nama + '.pdf');
    try { docFile.setTrashed(true); } catch (e) { logError_('snapshot.hapusDoc', e); }
    // PRIVAT: hanya pembuat dan penerima (tidak mengikuti mode "siapa pun dengan tautan")
    try { pdfFile.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.VIEW); } catch (e) { logError_('snapshot.privat', e); }
    [user.email].concat(penerima).forEach(function (v) { if (v && String(v).indexOf('@') !== -1) { try { pdfFile.addViewer(v); } catch (e) {} } });
    bersihkanSnapshot_(folder);
    if (SNAP_ERR_ > 0) logError_('snapshot.penataan', new Error(SNAP_ERR_ + ' pengaturan gaya dokumen gagal diterapkan (isi tetap lengkap)'));

    const terkirim = [], gagalKirim = [];
    penerima.forEach(function (to) {
      try {
        const plain = 'Terlampir snapshot ringkasan kegiatan periode ' + S.P.periode.label + '.\n\n' + S.sorotan.map(function (t) { return '- ' + t; }).join('\n') + '\n\nDikirim oleh ' + user.nama + ' melalui SIMRAPAT.';
        const html = emailTema_({ kategori: 'Snapshot kegiatan', judul: 'Snapshot kegiatan ' + S.P.periode.label,
          introHtml: 'Terlampir <b>snapshot ringkasan kegiatan</b> periode <b>' + escapeHtml_(S.P.periode.label) + '</b> (dibanding ' + escapeHtml_(S.P.pembanding.label) + ').',
          isiHtml: '<ul style="margin:0;padding-left:18px;">' + S.sorotan.map(function (t) { return '<li>' + escapeHtml_(t) + '</li>'; }).join('') + '</ul>',
          lampiran: [{ nama: nama + '.pdf', info: 'Terlampir', jenis: 'PDF' }],
          catatan: 'Dikirim oleh ' + user.nama + ' melalui SIMRAPAT. Dokumen ini bersifat internal.' });
        GmailApp.sendEmail(to, 'Snapshot Kegiatan — ' + S.P.periode.label, plain, { name: S.K.sender, htmlBody: html, attachments: [pdfFile.getBlob()] });
        terkirim.push(to);
      } catch (e) { logError_('snapshot.kirim', e); gagalKirim.push(to); }
    });
    return { success: true, nama: nama + '.pdf', urlPdf: pdfFile.getUrl(), periode: S.P.periode.label, bagian: Object.keys(bagian).filter(function (k) { return bagian[k]; }), terkirim: terkirim, gagalKirim: gagalKirim, catatan: S.catatan,
      message: 'Snapshot PDF berhasil dibuat.' };
  } catch (e) {
    logError_('buatSnapshotPimpinan', e);
    try { cache.remove(kt); } catch (x) {}
    if (doc) { try { DriveApp.getFileById(doc.getId()).setTrashed(true); } catch (x) {} }
    return { success: false, message: 'Gagal membuat snapshot: ' + e.message };
  }
}


// ==========================================
// 1. FUNGSI UTAMA: doGet & LOGIN
// ==========================================
// Menyisipkan berkas HTML lain (Css, View*, Js*, Modals) ke Index.html lewat <?!= include('Nama') ?>.
// Nama hanya berasal dari Index.html (bukan dari input pengguna); isi berkas disisipkan apa adanya.
function include(nama) {
  return HtmlService.createHtmlOutputFromFile(String(nama)).getContent();
}


// ═══ Landing page (halaman depan di GitHub Pages) ═══
// Isi bawaan berasal dari frontend/landing/default.json (jalankan "npm run sinkron" untuk memperbarui blok di bawah).
// <LANDING_DEFAULT>
const LANDING_DEFAULT_ = {
  "aktif": true,
  "tema": "auto",
  "instansi": "Fakultas Contoh — Universitas Contoh",
  "heroBadge": "Sistem terpadu • hemat waktu",
  "heroJudul": "Rapat, surat, dan layanan kampus, rapi dalam satu tempat",
  "heroSub": "Jadwalkan rapat, terbitkan surat tugas, ambil nomor surat, dan ajukan layanan. Berkas jadi otomatis, pengingat terkirim sendiri.",
  "ctaMasuk": "Masuk",
  "ctaDaftar": "Buat Akun",
  "fiturJudul": "Semua kebutuhan administrasi, satu pintu",
  "fiturSub": "Dirancang untuk pekerjaan harian yang berulang, supaya Anda fokus pada isi, bukan pada format.",
  "fitur": [
    {
      "ikon": "rapat",
      "judul": "Rapat & Notulen",
      "teks": "Buat agenda, undang peserta, catat daftar hadir lewat QR, dan hasilkan notulen siap cetak."
    },
    {
      "ikon": "surat",
      "judul": "Surat Tugas",
      "teks": "Terbitkan surat tugas perorangan, kelompok, maupun panitia dengan templat yang konsisten."
    },
    {
      "ikon": "nomor",
      "judul": "Nomor Surat",
      "teks": "Penomoran otomatis, berurutan, dan tidak ganda, lengkap dengan riwayatnya."
    },
    {
      "ikon": "layanan",
      "judul": "Layanan Surat",
      "teks": "Ajukan surat keterangan secara daring, pantau statusnya, lalu unduh hasilnya."
    },
    {
      "ikon": "ruang",
      "judul": "Ruang & Aset",
      "teks": "Pesan ruangan, lihat jadwal, dan kelola peminjaman aset tanpa bentrok."
    },
    {
      "ikon": "kalender",
      "judul": "Kalender & Pengingat",
      "teks": "Semua agenda dalam satu kalender, dengan pengingat email otomatis sebelum acara."
    }
  ],
  "langkahJudul": "Mulai dalam tiga langkah",
  "langkah": [
    {
      "judul": "Buat akun",
      "teks": "Daftar dengan email, verifikasi, lalu tunggu persetujuan admin."
    },
    {
      "judul": "Ajukan atau jadwalkan",
      "teks": "Isi formulir singkat. Data pegawai dan peserta terisi dari basis data."
    },
    {
      "judul": "Berkas jadi otomatis",
      "teks": "Dokumen dan PDF dibuat sesuai templat, lalu dikirim lewat email."
    }
  ],
  "faqJudul": "Pertanyaan yang sering diajukan",
  "faq": [
    {
      "q": "Bagaimana cara mendaftar?",
      "a": "Klik Buat Akun, isi data, lalu verifikasi email Anda. Akun aktif setelah disetujui admin."
    },
    {
      "q": "Saya lupa kata sandi. Apa yang harus dilakukan?",
      "a": "Pilih Lupa password di halaman masuk. Kode pemulihan dikirim ke email terdaftar. Bila tetap bermasalah, hubungi kontak bantuan di bawah."
    },
    {
      "q": "Berapa lama surat saya diproses?",
      "a": "Waktu proses tergantung jenis surat dan antrean verifikasi. Status pengajuan dapat dipantau langsung di menu Layanan Surat."
    },
    {
      "q": "Apakah data saya aman?",
      "a": "Setiap akses memakai sesi bertoken dan hak akses per peran. Aktivitas penting dicatat dalam log yang dapat diaudit."
    },
    {
      "q": "Bisakah dibuka lewat HP?",
      "a": "Bisa. Tampilan menyesuaikan layar ponsel, tablet, maupun komputer."
    },
    {
      "q": "Ke mana saya meminta bantuan?",
      "a": "Hubungi kontak bantuan yang tertera di bagian bawah halaman ini."
    }
  ],
  "kontakJudul": "Butuh bantuan?",
  "kontakSub": "Tim administrasi siap membantu pada jam kerja.",
  "kontak": {
    "email": "admin@contoh.ac.id",
    "telp": "(021) 555-0123",
    "alamat": "Gedung Utama Lt. 2, Jl. Contoh No. 1, Kota Contoh",
    "jam": "Senin–Jumat, 08.00–16.00 WIB"
  },
  "footer": "© {tahun} Fakultas Contoh. Seluruh hak dilindungi."
};
// </LANDING_DEFAULT>
const LANDING_IKON_ = ['rapat','surat','nomor','layanan','ruang','kalender','aset','berkas','notif','aman','laporan','ekspedisi','user','cek','bintang','jam'];
function lnTeks_(v, maks) { return String(v == null ? '' : v).replace(/[<>]/g, '').replace(/\r/g, '').trim().slice(0, maks); }
function lnDaftar_(arr, maks, f) { return (Array.isArray(arr) ? arr : []).slice(0, maks).map(f).filter(function (x) { return x; }); }
function normLanding_(raw) {
  raw = (raw && typeof raw === 'object') ? raw : {};
  const o = {
    aktif: !(raw.aktif === false || String(raw.aktif).toUpperCase() === 'TIDAK'),
    tema: ['auto', 'terang', 'gelap'].indexOf(raw.tema) !== -1 ? raw.tema : 'auto',
    instansi: lnTeks_(raw.instansi, 90), heroBadge: lnTeks_(raw.heroBadge, 60), heroJudul: lnTeks_(raw.heroJudul, 120), heroSub: lnTeks_(raw.heroSub, 260),
    ctaMasuk: lnTeks_(raw.ctaMasuk, 20), ctaDaftar: lnTeks_(raw.ctaDaftar, 20),
    fiturJudul: lnTeks_(raw.fiturJudul, 90), fiturSub: lnTeks_(raw.fiturSub, 220),
    langkahJudul: lnTeks_(raw.langkahJudul, 90), faqJudul: lnTeks_(raw.faqJudul, 90),
    kontakJudul: lnTeks_(raw.kontakJudul, 70), kontakSub: lnTeks_(raw.kontakSub, 160), footer: lnTeks_(raw.footer, 200)
  };
  o.fitur = lnDaftar_(raw.fitur, 8, function (x) { x = x || {}; const j = lnTeks_(x.judul, 40); if (!j) return null; return { ikon: LANDING_IKON_.indexOf(x.ikon) !== -1 ? x.ikon : 'bintang', judul: j, teks: lnTeks_(x.teks, 180) }; });
  o.langkah = lnDaftar_(raw.langkah, 5, function (x) { x = x || {}; const j = lnTeks_(x.judul, 40); return j ? { judul: j, teks: lnTeks_(x.teks, 160) } : null; });
  o.faq = lnDaftar_(raw.faq, 12, function (x) { x = x || {}; const q = lnTeks_(x.q, 140); return q ? { q: q, a: lnTeks_(x.a, 600) } : null; });
  const k = raw.kontak || {};
  o.kontak = { email: lnTeks_(k.email, 120), telp: lnTeks_(k.telp, 40), alamat: lnTeks_(k.alamat, 200), jam: lnTeks_(k.jam, 80) };
  return o;
}
function landingGabung_(custom, s) {
  const d = LANDING_DEFAULT_, c = normLanding_(custom), o = {};
  Object.keys(d).forEach(function (k) {
    if (k === 'aktif') { o.aktif = c.aktif; return; }
    if (k === 'tema') { o.tema = c.tema; return; }
    if (k === 'kontak') return;
    if (Array.isArray(d[k])) { o[k] = c[k] && c[k].length ? c[k] : d[k]; return; }
    o[k] = c[k] || d[k];
  });
  const wa = String(s.kontakWa || '').replace(/[^0-9]/g, '');
  o.kontak = {
    email: c.kontak.email || String(s.kontakEmail || '').trim() || d.kontak.email,
    telp: c.kontak.telp || (wa ? '+' + wa : '') || d.kontak.telp,
    alamat: c.kontak.alamat || d.kontak.alamat, jam: c.kontak.jam || d.kontak.jam
  };
  return o;
}
function getLandingPublik() {
  try {
    const s = (getSettings_().data) || {};
    let custom = {}; try { custom = s.landingRaw ? JSON.parse(s.landingRaw) : {}; } catch (e) {}
    const b = getBrandingLogin();
    return { success: true, landing: landingGabung_(custom, s), brand: { judul: b.judul, tagline: b.tagline, logo: b.logo || '', daftarAktif: b.daftarAktif !== false } };
  } catch (e) { return { success: false, message: String((e && e.message) || e) }; }
}

// ══════════════════════════════════════════════
// API JSON (Tahap 2 migrasi): dipakai tampilan yang dihosting di luar Apps Script (mis. GitHub Pages).
// Permintaan: POST teks/JSON {"fn":"namaFungsi","args":[token, ...]}  ->  {"ok":true,"data":...} atau {"ok":false,"error":"pesan"}
// Yang boleh dipanggil HANYA: (a) fungsi publik tanpa login yang terdaftar di API_PUBLIK_, atau
// (b) fungsi global tanpa akhiran "_" yang parameter pertamanya bernama "token" (semuanya memeriksa sesi sendiri).
// ══════════════════════════════════════════════
const API_PUBLIK_ = ['prosesLoginManual', 'getBrandingLogin', 'getLandingPublik', 'daftarAkunBaru', 'getProdiPublik', 'verifikasiEmailAkun', 'mintaResetPassword', 'resetPasswordDenganKode'];
const API_DILARANG_ = ['doGet', 'doPost'];
const API_MAKS_BODY_ = 20 * 1024 * 1024;
function apiBalas_(obj) { return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON); }
function apiFungsiBoleh_(nama) {
  if (typeof nama !== 'string' || !/^[A-Za-z][A-Za-z0-9]*$/.test(nama) || API_DILARANG_.indexOf(nama) !== -1) return null;
  let fn; try { fn = (typeof globalThis !== "undefined" ? globalThis : this)[nama]; } catch (e) { fn = null; }
  if (typeof fn !== 'function') return null;
  if (API_PUBLIK_.indexOf(nama) !== -1) return fn;
  return /^function\s*[A-Za-z0-9_]*\s*\(\s*token\s*[,)]/.test(Function.prototype.toString.call(fn)) ? fn : null;
}
function doPost(e) {
  try {
    const mentah = e && e.postData && e.postData.contents ? String(e.postData.contents) : '';
    if (!mentah || mentah.length > API_MAKS_BODY_) return apiBalas_({ ok: false, error: 'Permintaan tidak valid.' });
    let req; try { req = JSON.parse(mentah); } catch (x) { return apiBalas_({ ok: false, error: 'Permintaan tidak valid.' }); }
    const fn = apiFungsiBoleh_(req && req.fn);
    if (!fn) return apiBalas_({ ok: false, error: 'Fungsi tidak tersedia.' });
    const args = Array.isArray(req.args) ? req.args : [];
    const hasil = fn.apply(null, args);
    return apiBalas_({ ok: true, data: hasil === undefined ? null : hasil });
  } catch (err) {
    return apiBalas_({ ok: false, error: String((err && err.message) || err) });
  }
}

// Opsional: pemicu berkala tiap 5 menit agar skrip tidak terlalu "dingin". Jalankan pasangPemicuHangat() sekali dari editor.
function jagaHangat() { try { CacheService.getScriptCache().get('hangat'); getPepper_(); } catch (e) {} }
function pasangPemicuHangat() {
  assertOwnerRun_();
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'jagaHangat') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('jagaHangat').timeBased().everyMinutes(5).create();
}
function lepasPemicuHangat() {
  assertOwnerRun_();
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'jagaHangat') ScriptApp.deleteTrigger(t); });
}

function doGet(e) {
  try { getPepper_(); } catch (err) {}
  if (e && e.parameter && e.parameter.v) return tteHalaman_(e);   // verifikasi keaslian bukti (publik)
  if (e && e.parameter && e.parameter.lap) {         // halaman form laporan penugasan (tautan dari email tagih)
    const tpl = HtmlService.createTemplateFromFile('LaporanForm');
    tpl.token = String(e.parameter.lap).replace(/[^A-Za-z0-9_.\-]/g, '').slice(0, 400);
    return tpl.evaluate()
      .setTitle('Form Laporan Penugasan')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  return HtmlService.createTemplateFromFile('Index')
      .evaluate()
      .setTitle('SIMRAPAT - Login')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ══════════════════════════════════════════════
// LOGIN PUBLIK: branding halaman login, pendaftaran akun (verifikasi email + persetujuan admin), lupa password
// Semua fungsi di blok ini dapat dipanggil TANPA login, jadi dibatasi: validasi ketat, batas per email, batas harian,
// jebakan bot, pesan seragam (tidak membocorkan email mana yang terdaftar), dan kode verifikasi hanya disimpan ter-hash.
// ══════════════════════════════════════════════
const REG_TTL_ = 1800;            // masa berlaku kode (detik)
const REG_MAX_COBA_ = 5;          // salah memasukkan kode maksimal
const REG_JEDA_KIRIM_ = 60;       // detik antar permintaan kode untuk email yang sama
const REG_MAKS_HARIAN_ = 150;     // total email kode (pendaftaran + reset) per hari
const STATUS_USER_MENUNGGU_ = 'Menunggu Persetujuan';
const STATUS_USER_DITOLAK_ = 'Ditolak';
const BRANDING_DEFAULT_ = {
  judul: 'SIMRAPAT',
  tagline: 'Sistem Manajemen Rapat Terpadu',
  sambutan: 'Kelola rapat, surat tugas, nomor surat, dan penjadwalan ruang dalam satu tempat yang rapi dan terintegrasi.'
};

function emailValid_(e) { return /^[^\s@,;<>]+@[^\s@,;<>]+\.[^\s@,;<>]{2,}$/.test(e) && e.length <= 120; }
function passwordKuat_(p) { return p.length >= MIN_PASSWORD_LENGTH_ && p.length <= 200 && /[A-Za-z]/.test(p) && /[0-9]/.test(p); }
function kunciReg_(jenis, email) {
  const d = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(email).trim().toLowerCase(), Utilities.Charset.UTF_8);
  return jenis + '_' + Utilities.base64EncodeWebSafe(d).slice(0, 24);
}
function kodeAcak_() {
  const u = Utilities.getUuid().replace(/-/g, '');
  return String(parseInt(u.slice(0, 8), 16) % 900000 + 100000);
}
function hashKode_(email, kode) {
  return Utilities.base64Encode(Utilities.computeHmacSha256Signature('kode:' + String(email).trim().toLowerCase() + ':' + kode, getPepper_()));
}
function batasHarianReg_() {                                 // true = masih boleh kirim; menambah hitungan
  const c = CacheService.getScriptCache(), k = 'regharian_' + Utilities.formatDate(new Date(), 'UTC', 'yyyyMMdd');
  const n = Number(c.get(k)) || 0;
  if (n >= REG_MAKS_HARIAN_) return false;
  c.put(k, String(n + 1), 86400);
  return true;
}
function urlLogoAman_(u) {
  u = String(u || '').trim();
  const m = u.match(/drive\.google\.com\/(?:file\/d\/|open\?id=|uc\?(?:export=\w+&)?id=)([-\w]{20,})/);
  if (m) return 'https://lh3.googleusercontent.com/d/' + m[1];
  return /^https:\/\/[^\s"'<>]+$/i.test(u) && u.length <= 500 ? u : '';
}

// ---- Label menu/sub menu ("BARU", "UPDATE", "BETA") ----
var MENU_LABEL_JENIS_ = ['BARU', 'UPDATE', 'BETA'];
function menuLabelParse_(raw) {
  try { var o = JSON.parse(String(raw || '{}')); return (o && typeof o === 'object' && !Array.isArray(o)) ? o : {}; } catch (e) { return {}; }
}
function lamaMenuLabel_(sheet) {
  try {
    var d = sheet.getDataRange().getValues();
    for (var i = 0; i < d.length; i++) if (String(d[i][0]).trim() === 'Menu_Label') return String(d[i][1] || '');
  } catch (e) {}
  return '';
}
// formData.menuLabel: { "<id menu>" atau "grup:<id grup>": {t:'BARU', s:'2026-12-31'} }
function normMenuLabel_(inp, lama) {
  var out = {}, n = 0;
  lama = lama || {};
  if (!inp || typeof inp !== 'object') return out;
  Object.keys(inp).forEach(function (id) {
    if (n >= 80 || !/^[a-z0-9:_-]{1,60}$/i.test(id)) return;
    var it = inp[id] || {}, t = String(it.t || '').toUpperCase();
    if (MENU_LABEL_JENIS_.indexOf(t) < 0) return;
    var sd = String(it.s || '').trim(); if (!/^\d{4}-\d{2}-\d{2}$/.test(sd)) sd = '';
    var l = lama[id], v = (l && l.t === t && String(l.s || '') === sd && l.v) ? String(l.v) : String(new Date().getTime());
    out[id] = { t: t, s: sd, v: v };
    n++;
  });
  return out;
}
// hanya label yang belum kedaluwarsa yang dikirim ke semua pengguna
function menuLabelAktif_(raw) {
  var o = menuLabelParse_(raw), out = {};
  var hariIni = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Jakarta', 'yyyy-MM-dd');
  Object.keys(o).forEach(function (id) {
    var it = o[id]; if (!it || MENU_LABEL_JENIS_.indexOf(it.t) < 0) return;
    if (it.s && it.s < hariIni) return;
    out[id] = { t: it.t, s: it.s || '', v: String(it.v || '') };
  });
  return out;
}

// Data tampilan halaman login (publik; hanya info non-sensitif)
function getBrandingLogin() {
  try {
    const s = (getSettings_().data) || {};
    return {
      success: true,
      judul: String(s.loginJudul || '').trim().slice(0, 40) || BRANDING_DEFAULT_.judul,
      tagline: String(s.loginTagline || '').trim().slice(0, 80) || BRANDING_DEFAULT_.tagline,
      sambutan: String(s.loginSambutan || '').trim().slice(0, 300) || BRANDING_DEFAULT_.sambutan,
      logo: urlLogoAman_(s.loginLogo),
      daftarAktif: String(s.daftarAktif || 'YA').toUpperCase() !== 'TIDAK',
      keterangan: String(s.loginKeterangan || '').trim().slice(0, 300),
      header: String(s.headerTeks || '').trim().slice(0, 200),
      footer: String(s.footerTeks || '').trim().slice(0, 200),
      labelMenu: menuLabelAktif_(s.menuLabelRaw),
      labelSembunyi: String(s.menuLabelSembunyi || 'YA').toUpperCase() !== 'TIDAK'
    };
  } catch (e) { return { success: true, judul: BRANDING_DEFAULT_.judul, tagline: BRANDING_DEFAULT_.tagline, sambutan: BRANDING_DEFAULT_.sambutan, logo: '', daftarAktif: true }; }
}

function emailKodeHtml_(judul, sapaan, intro, kode, catatan, opsi) {
  opsi = opsi || {};
  return emailTema_({ kategori: opsi.kategori || 'Keamanan akun', judul: judul, sapaan: sapaan, intro: intro, kode: kode, catatan: catatan, tombol: opsi.tombol, peringatan: opsi.peringatan, detail: opsi.detail });
}
// Nama aplikasi dari Pengaturan (Judul login). Teks bawaan "SIMRAPAT" pada email/dokumen diganti agar ikut berubah.
function namaApp_() {
  try { const j = String((getBrandingLogin() || {}).judul || '').trim(); return j || 'SIMRAPAT'; } catch (e) { return 'SIMRAPAT'; }
}
function brandTeks_(t) {
  t = String(t === undefined || t === null ? '' : t);
  if (t.indexOf('SIMRAPAT') === -1) return t;
  const n = namaApp_(); if (n === 'SIMRAPAT') return t;
  return t.replace(/SIMRAPAT/g, n.replace(/\$/g, '$$$$'));
}
function kirimEmailAman_(to, subjek, plain, html) {
  to = emailTujuan_(to); if (!to) return false;
  subjek = brandTeks_(subjek); plain = brandTeks_(plain); html = brandTeks_(html);
  try { GmailApp.sendEmail(to, subjek, plain, { htmlBody: html, name: getKontak_().sender }); return true; }
  catch (e) { logError_('kirimEmailAman', e); return false; }
}
function cariUserBaris_(email) {                              // -> {sheet, row(1-based), data(array)} | null
  const sh = getSheetOrNull_('Users');
  if (!sh || sh.getLastRow() < 2) return null;
  const data = sh.getDataRange().getValues(), em = String(email).trim().toLowerCase();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][COL.USERS.EMAIL] || '').trim().toLowerCase() === em) return { sheet: sh, row: i + 1, data: data[i] };
  }
  return null;
}

// 1) Ajukan pendaftaran: kirim kode verifikasi ke email. Akun BELUM dibuat sebelum email terverifikasi.
function daftarAkunBaru(p) {
  const GENERIK = { success: true, message: 'Jika data valid, kode verifikasi 6 digit telah dikirim ke email Anda. Berlaku ' + (REG_TTL_ / 60) + ' menit.' };
  try {
    p = p || {};
    const st = (getSettings_().data) || {};
    if (String(st.daftarAktif || 'YA').toUpperCase() === 'TIDAK') return { success: false, message: 'Pendaftaran akun baru sedang ditutup. Hubungi admin.' };
    if (String(p.jebakan || '') !== '') return GENERIK;                      // bot
    if (Number(p.waktuIsi) < 2500) return { success: false, message: 'Mohon periksa kembali isian Anda, lalu coba lagi.' };
    const nama = String(p.nama || '').replace(/\s+/g, ' ').trim(), email = String(p.email || '').trim().toLowerCase();
    const hp = String(p.hp || '').replace(/[^0-9+]/g, '').slice(0, 20), pass = String(p.password || '');
    if (nama.length < 3 || nama.length > 80) return { success: false, message: 'Nama lengkap wajib diisi (3–80 karakter).' };
    if (!emailValid_(email)) return { success: false, message: 'Format email tidak valid.' };
    if (!passwordKuat_(pass)) return { success: false, message: 'Password minimal ' + MIN_PASSWORD_LENGTH_ + ' karakter dan mengandung huruf serta angka.' };
    const cache = CacheService.getScriptCache();
    if (cache.get(kunciReg_('regcd', email))) return { success: false, message: 'Tunggu ' + REG_JEDA_KIRIM_ + ' detik sebelum meminta kode lagi.' };
    if (!batasHarianReg_()) return { success: false, message: 'Batas pengiriman email harian tercapai. Coba lagi besok atau hubungi admin.' };
    cache.put(kunciReg_('regcd', email), '1', REG_JEDA_KIRIM_);

    if (cariUserBaris_(email)) {                                              // sudah terdaftar: jangan bocorkan, kirim pemberitahuan saja
      kirimEmailAman_(email, '[SIMRAPAT] Email sudah terdaftar',
        'Email ini sudah terdaftar di SIMRAPAT. Jika lupa password, gunakan "Lupa password" di halaman login.',
        emailKodeHtml_('Email sudah terdaftar', nama, 'Seseorang mencoba mendaftar dengan email ini, tetapi akun sudah ada. Jika itu Anda, silakan masuk atau gunakan "Lupa password" di halaman login.', '', 'Jika bukan Anda, abaikan email ini.'));
      return GENERIK;
    }
    const kode = kodeAcak_();
    const rec = { nama: nama, hp: hp, pw: hashPasswordV2_(pass), kh: hashKode_(email, kode), coba: 0, prodi: prodiAktifId_(p.prodi) };
    cache.put(kunciReg_('regp', email), JSON.stringify(rec), REG_TTL_);
    const ok = kirimEmailAman_(email, '[SIMRAPAT] Kode verifikasi pendaftaran: ' + kode,
      'Kode verifikasi pendaftaran SIMRAPAT Anda: ' + kode + ' (berlaku ' + (REG_TTL_ / 60) + ' menit).',
      emailKodeHtml_('Verifikasi email Anda', nama, 'Gunakan kode berikut untuk menyelesaikan pendaftaran akun SIMRAPAT.', kode, 'Kode berlaku ' + (REG_TTL_ / 60) + ' menit. Jika Anda tidak mendaftar, abaikan email ini.'));
    if (!ok) { cache.remove(kunciReg_('regp', email)); return { success: false, message: 'Email verifikasi gagal dikirim. Coba lagi beberapa saat atau hubungi admin.' }; }
    return GENERIK;
  } catch (e) { logError_('daftarAkunBaru', e); return { success: false, message: 'Terjadi kesalahan. Coba lagi beberapa saat.' }; }
}

// 2) Verifikasi kode -> buat akun berstatus "Menunggu Persetujuan" (role Viewer) dan beri tahu admin.
function verifikasiEmailAkun(email, kode) {
  try {
    email = String(email || '').trim().toLowerCase(); kode = String(kode || '').replace(/\D/g, '');
    if (!emailValid_(email) || kode.length !== 6) return { success: false, message: 'Kode verifikasi harus 6 digit.' };
    const cache = CacheService.getScriptCache(), kk = kunciReg_('regp', email), raw = cache.get(kk);
    if (!raw) return { success: false, message: 'Kode tidak valid atau sudah kedaluwarsa. Ajukan pendaftaran ulang.' };
    const rec = JSON.parse(raw);
    if (rec.coba >= REG_MAX_COBA_) { cache.remove(kk); return { success: false, message: 'Terlalu banyak percobaan. Ajukan pendaftaran ulang.' }; }
    if (!safeEqual_(hashKode_(email, kode), rec.kh)) {
      rec.coba++;
      cache.put(kk, JSON.stringify(rec), REG_TTL_);
      return { success: false, message: 'Kode salah. Sisa percobaan: ' + Math.max(0, REG_MAX_COBA_ - rec.coba) + '.' };
    }
    return runLocked_(function () {
      if (cariUserBaris_(email)) { cache.remove(kk); return { success: false, message: 'Email ini sudah terdaftar. Silakan masuk.' }; }
      let sh = getSheetOrNull_('Users');
      if (!sh) { sh = getSpreadsheet_().insertSheet('Users'); sh.appendRow(['Email', 'Nama', 'No HP', 'Role', 'Password', 'Foto URL', 'Menu Access', 'Status', 'Timestamp', 'Kategori', 'ID Login', 'Wajib Ganti', 'Email Kontak']); }
      usersPastikanKolom_(sh);
      sh.appendRow([email, rec.nama, rec.hp, 'User', rec.pw, '', LYN_MENU_PEMOHON_DEFAULT_, STATUS_USER_MENUNGGU_, nowStr_(), '', '', '', '', '', '', String(rec.prodi || '')]);
      cache.remove(kk);
      bumpDataVersion_();
      try {
        const admins = getDaftarEmailAdmin_();
        if (admins.length) kirimEmailAman_(admins.join(','), '[SIMRAPAT] Pendaftaran akun baru menunggu persetujuan',
          'Pendaftar baru: ' + rec.nama + ' <' + email + '>. Buka menu Manajemen > User untuk menyetujui atau menolak.',
          emailKodeHtml_('Pendaftaran akun baru', 'Admin', rec.nama + ' (' + email + ') telah memverifikasi email dan menunggu persetujuan. Buka menu Manajemen > User untuk menyetujui atau menolak.', '', '', { kategori: 'Untuk admin', tombol: urlAplikasi_() ? [{ teks: 'Buka SIMRAPAT', url: urlAplikasi_() }] : [] }));
      } catch (ea) { logError_('verifikasiEmailAkun.notifAdmin', ea); }
      return { success: true, message: 'Email terverifikasi. Akun Anda menunggu persetujuan admin; Anda akan diberi tahu lewat email.' };
    });
  } catch (e) { logError_('verifikasiEmailAkun', e); return { success: false, message: 'Terjadi kesalahan. Coba lagi beberapa saat.' }; }
}
function getDaftarEmailAdmin_() {
  const sh = getSheetOrNull_('Users');
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getDataRange().getValues().slice(1).filter(function (r) {
    return isAdm_(String(r[COL.USERS.ROLE]).trim()) && String(r[COL.USERS.STATUS] || 'Aktif').trim() === 'Aktif' && String(r[COL.USERS.EMAIL] || '').indexOf('@') > 0;
  }).map(function (r) { return String(r[COL.USERS.EMAIL]).trim(); });
}

// 3) Lupa password: kirim kode (hanya bila akun ada dan aktif; respons selalu sama)
function mintaResetPassword(email) {
  const GENERIK = { success: true, message: 'Jika email terdaftar dan aktif, kode reset 6 digit telah dikirim. Berlaku ' + (REG_TTL_ / 60) + ' menit.' };
  try {
    email = String(email || '').trim().toLowerCase();
    if (!emailValid_(email)) return { success: false, message: 'Format email tidak valid.' };
    const cache = CacheService.getScriptCache();
    if (cache.get(kunciReg_('rstcd', email))) return { success: false, message: 'Tunggu ' + REG_JEDA_KIRIM_ + ' detik sebelum meminta kode lagi.' };
    cache.put(kunciReg_('rstcd', email), '1', REG_JEDA_KIRIM_);
    const u = cariUserKunciAtauKontak_(email);
    if (!u || String(u.data[COL.USERS.STATUS] || 'Aktif').trim() !== 'Aktif') return GENERIK;
    if (!batasHarianReg_()) return { success: false, message: 'Batas pengiriman email harian tercapai. Hubungi admin.' };
    const kode = kodeAcak_();
    cache.put(kunciReg_('rstp', email), JSON.stringify({ kh: hashKode_(email, kode), coba: 0 }), REG_TTL_);
    kirimEmailAman_(email, '[SIMRAPAT] Kode reset password: ' + kode,
      'Kode reset password SIMRAPAT Anda: ' + kode + ' (berlaku ' + (REG_TTL_ / 60) + ' menit).',
      emailKodeHtml_('Reset password', String(u.data[COL.USERS.NAMA] || ''), 'Gunakan kode berikut untuk membuat password baru.', kode, 'Kode berlaku ' + (REG_TTL_ / 60) + ' menit. Jika Anda tidak memintanya, abaikan email ini; password Anda tidak berubah.'));
    return GENERIK;
  } catch (e) { logError_('mintaResetPassword', e); return { success: false, message: 'Terjadi kesalahan. Coba lagi beberapa saat.' }; }
}
function resetPasswordDenganKode(email, kode, passwordBaru) {
  try {
    email = String(email || '').trim().toLowerCase(); kode = String(kode || '').replace(/\D/g, ''); passwordBaru = String(passwordBaru || '');
    if (!emailValid_(email) || kode.length !== 6) return { success: false, message: 'Kode reset harus 6 digit.' };
    if (!passwordKuat_(passwordBaru)) return { success: false, message: 'Password minimal ' + MIN_PASSWORD_LENGTH_ + ' karakter dan mengandung huruf serta angka.' };
    const cache = CacheService.getScriptCache(), kk = kunciReg_('rstp', email), raw = cache.get(kk);
    if (!raw) return { success: false, message: 'Kode tidak valid atau sudah kedaluwarsa. Minta kode baru.' };
    const rec = JSON.parse(raw);
    if (rec.coba >= REG_MAX_COBA_) { cache.remove(kk); return { success: false, message: 'Terlalu banyak percobaan. Minta kode baru.' }; }
    if (!safeEqual_(hashKode_(email, kode), rec.kh)) {
      rec.coba++;
      cache.put(kk, JSON.stringify(rec), REG_TTL_);
      return { success: false, message: 'Kode salah. Sisa percobaan: ' + Math.max(0, REG_MAX_COBA_ - rec.coba) + '.' };
    }
    return runLocked_(function () {
      const u = cariUserKunciAtauKontak_(email);
      if (!u || String(u.data[COL.USERS.STATUS] || 'Aktif').trim() !== 'Aktif') { cache.remove(kk); return { success: false, message: 'Akun tidak dapat direset. Hubungi admin.' }; }
      u.sheet.getRange(u.row, COL.USERS.PASSWORD + 1).setValue(hashPasswordV2_(passwordBaru));
      u.sheet.getRange(u.row, COL.USERS.WAJIB + 1).setValue('');
      u.sheet.getRange(u.row, COL.USERS.TIMESTAMP + 1).setValue(nowStr_());
      cache.remove(kk);
      clearLoginFail_(email);
      revokeUserSessions_(email);
      bumpDataVersion_();
      kirimEmailAman_(email, '[SIMRAPAT] Password Anda telah diubah', 'Password akun SIMRAPAT Anda baru saja diubah. Jika bukan Anda, segera hubungi admin.',
        emailKodeHtml_('Password diubah', String(u.data[COL.USERS.NAMA] || ''), 'Password akun Anda baru saja diubah melalui fitur lupa password.', '', 'Jika bukan Anda, segera hubungi admin.'));
      return { success: true, message: 'Password berhasil diubah. Silakan masuk dengan password baru.' };
    });
  } catch (e) { logError_('resetPasswordDenganKode', e); return { success: false, message: 'Terjadi kesalahan. Coba lagi beberapa saat.' }; }
}

// 4) Admin: setujui / tolak pendaftaran
function setujuiPendaftaran_(email, role, kategori, prodi, prodi2) {
  try {
    const kat = lynKatNorm_(kategori);
    role = VALID_ROLES_.indexOf(role) !== -1 ? role : 'User';
    const u = cariUserBaris_(email);
    if (!u) return { success: false, message: 'User tidak ditemukan.' };
    if (String(u.data[COL.USERS.STATUS]).trim() !== STATUS_USER_MENUNGGU_) return { success: false, message: 'User ini tidak sedang menunggu persetujuan.' };
    const galatRole = cekKelolaRole_('', role, email, '', false);
    if (galatRole) return { success: false, message: galatRole };
    u.sheet.getRange(u.row, COL.USERS.ROLE + 1).setValue(role);
    if (role === 'Admin' && !String(u.data[COL.USERS.MENU] || '').trim()) u.sheet.getRange(u.row, COL.USERS.MENU + 1).setValue(MENU_ADMIN_DEFAULT_);
    u.sheet.getRange(u.row, COL.USERS.STATUS + 1).setValue('Aktif');
    u.sheet.getRange(u.row, COL.USERS.TIMESTAMP + 1).setValue(nowStr_());
    usersPastikanKolom_(u.sheet);
    if (kat) u.sheet.getRange(u.row, COL.USERS.KATEGORI + 1).setValue(kat);
    const klaim = String(u.data[COL.USERS.KLAIM] || '').trim();
    const pr = prodiNormUser_(prodi === undefined ? klaim : prodi, prodi2);
    if (pr.utama || pr.tambahan) u.sheet.getRange(u.row, COL.USERS.PRODI + 1, 1, 2).setValues([[pr.utama, pr.tambahan]]);
    bumpDataVersion_();
    const em = String(u.data[COL.USERS.EMAIL]).trim();
    kirimEmailAman_(em, '[SIMRAPAT] Akun Anda telah disetujui', 'Akun SIMRAPAT Anda telah disetujui dan aktif. Silakan masuk.',
      emailKodeHtml_('Akun disetujui', String(u.data[COL.USERS.NAMA] || ''), 'Akun SIMRAPAT Anda telah disetujui oleh admin. Silakan masuk menggunakan email dan password yang Anda daftarkan.', '', 'Hak akses menu dapat disesuaikan oleh admin.'));
    return { success: true, message: 'Pendaftaran disetujui (role ' + role + (kat ? ', kategori ' + kat : '') + (pr.utama ? ', prodi ' + prodiNama_(pr.utama) : '') + '). Atur akses menu lewat tombol Edit bila perlu.' };
  } catch (e) { logError_('setujuiPendaftaran', e); return { success: false, message: e.message }; }
}
function tolakPendaftaran_(email, alasan) {
  try {
    const u = cariUserBaris_(email);
    if (!u) return { success: false, message: 'User tidak ditemukan.' };
    if (String(u.data[COL.USERS.STATUS]).trim() !== STATUS_USER_MENUNGGU_) return { success: false, message: 'User ini tidak sedang menunggu persetujuan.' };
    u.sheet.getRange(u.row, COL.USERS.STATUS + 1).setValue(STATUS_USER_DITOLAK_);
    u.sheet.getRange(u.row, COL.USERS.TIMESTAMP + 1).setValue(nowStr_());
    bumpDataVersion_();
    alasan = String(alasan || '').trim().slice(0, 300);
    kirimEmailAman_(String(u.data[COL.USERS.EMAIL]).trim(), '[SIMRAPAT] Pendaftaran akun tidak disetujui', 'Mohon maaf, pendaftaran akun SIMRAPAT Anda tidak disetujui.' + (alasan ? ' Alasan: ' + alasan : ''),
      emailKodeHtml_('Pendaftaran tidak disetujui', String(u.data[COL.USERS.NAMA] || ''), 'Mohon maaf, pendaftaran akun Anda belum dapat disetujui.' + (alasan ? ' Alasan: ' + alasan : ''), '', 'Hubungi admin bila ada pertanyaan.'));
    return { success: true, message: 'Pendaftaran ditolak.' };
  } catch (e) { logError_('tolakPendaftaran', e); return { success: false, message: e.message }; }
}

function prosesLoginManual(email, password) {
  const GENERIC = { success: false, gagal: true, message: PESAN_LOGIN_GAGAL_ };
  try {
    migrasiMenuAdmin_();
    email = String(email || '').trim();
    password = String(password || '');
    if (!email || !password || email.length > 120 || password.length > 200) return GENERIC;
    if (isLoginBlocked_(email)) {
      return { success: false, message: "Terlalu banyak percobaan gagal. Coba lagi dalam 15 menit." };
    }

    const sheet = getSheetOrNull_("Users");
    if (!sheet) return { success: false, message: "Sheet Users tidak ditemukan!" };
    const data = sheet.getDataRange().getValues();

    for (let i = 1; i < data.length; i++) {
      if (!data[i][COL.USERS.EMAIL] || data[i][COL.USERS.EMAIL].toString().trim() === "") continue;
      const userEmail = data[i][COL.USERS.EMAIL].toString().trim();
      const idLog = String(data[i][COL.USERS.ID] || '').trim().toLowerCase(), ktLog = String(data[i][COL.USERS.KONTAK] || '').trim().toLowerCase(), emLog = email.toLowerCase();
      if (userEmail.toLowerCase() !== emLog && !(idLog && idLog === emLog) && !(ktLog && ktLog === emLog)) continue;

      const chk = verifyPassword_(password, data[i][COL.USERS.PASSWORD]);
      if (!chk.ok) {
        const g = loginGagal_(email);
        logLogin_(email, '', '', 'Gagal');
        return g;
      }

      const userStatus = data[i][COL.USERS.STATUS] ? data[i][COL.USERS.STATUS].toString().trim() : 'Aktif';
      if (userStatus !== 'Aktif') {
        logLogin_(email, '', '', 'Ditolak (' + userStatus + ')');
        if (userStatus === STATUS_USER_MENUNGGU_) return { success: false, message: "Akun Anda sudah terverifikasi dan sedang menunggu persetujuan admin. Anda akan diberi tahu lewat email." };
        if (userStatus === STATUS_USER_DITOLAK_) return { success: false, message: "Pendaftaran akun Anda tidak disetujui. Hubungi admin." };
        return { success: false, message: "Akun Anda dinonaktifkan. Hubungi admin." };
      }

      // migrasi otomatis password lama (plaintext / SHA-256 tanpa salt) -> v2 bersalt
      if (chk.upgrade) {
        try { updateCellById_('Users', userEmail, 5, hashPasswordV2_(password), true); } catch (migrateErr) {}
      }

      const namaUser = data[i][COL.USERS.NAMA] ? data[i][COL.USERS.NAMA].toString() : '';
      const roleUser = data[i][COL.USERS.ROLE] ? data[i][COL.USERS.ROLE].toString() : 'User';
      const fotoUser = data[i][COL.USERS.FOTO] ? data[i][COL.USERS.FOTO].toString() : 'https://cdn-icons-png.flaticon.com/512/3135/3135715.png';
      const menuAccess = data[i][COL.USERS.MENU] ? data[i][COL.USERS.MENU].toString() : '';
      const hpUser = data[i][COL.USERS.HP] ? data[i][COL.USERS.HP].toString() : '';

      clearLoginFail_(email);
      logLogin_(userEmail, namaUser, roleUser, 'Berhasil');
      const kategoriUser = lynKatNorm_(data[i][COL.USERS.KATEGORI]);
      const wajibGanti = String(data[i][COL.USERS.WAJIB] || '').trim().toUpperCase() === 'Y';
      const token = createSession_({ email: userEmail, nama: namaUser, role: roleUser, menuAccess: menuAccess, kategori: kategoriUser, wajibGanti: wajibGanti });
      return {
        success: true,
        token: token,
        nama: namaUser,
        role: roleUser,
        foto: fotoUser,
        email: userEmail,
        hp: hpUser,
        menuAccess: menuAccess,
        kategori: kategoriUser,
        wajibGanti: wajibGanti,
        idLogin: String(data[i][COL.USERS.ID] || ''),
        bisaSuper: isSuper_({ role: roleUser }),
        asetBoleh: asBolehPinjam_({ role: roleUser, kategori: kategoriUser })
      };
    }
    const g2 = loginGagal_(email);
    logLogin_(email, '', '', 'Gagal (email tidak terdaftar)');
    return g2;
  } catch (err) {
    return { success: false, message: "Error Database: " + err.message };
  }
}

// Menghapus sesi di server saat logout / idle timeout. Tidak melempar error apa pun.
// Ganti password sementara (akun hasil impor / dibuat admin / direset admin). Satu-satunya fungsi yang lolos saat wajibGanti aktif.
function gantiPasswordWajib_(user, token, passwordBaru) {
  const pw = String(passwordBaru || '');
  if (!passwordKuat_(pw)) return { success: false, message: 'Password minimal ' + MIN_PASSWORD_LENGTH_ + ' karakter dan mengandung huruf serta angka.' };
  const u = cariUserBaris_(user.email);
  if (!u) return { success: false, message: 'Akun tidak ditemukan.' };
  if (verifyPassword_(pw, u.data[COL.USERS.PASSWORD]).ok) return { success: false, message: 'Password baru tidak boleh sama dengan password sementara.' };
  u.sheet.getRange(u.row, COL.USERS.PASSWORD + 1).setValue(hashPasswordV2_(pw));
  u.sheet.getRange(u.row, COL.USERS.WAJIB + 1).setValue('');
  u.sheet.getRange(u.row, COL.USERS.TIMESTAMP + 1).setValue(nowStr_());
  try {
    const cache = CacheService.getScriptCache(), raw = cache.get('sess_' + token);
    if (raw) { const o = JSON.parse(raw); o.wajibGanti = false; cache.put('sess_' + token, JSON.stringify(o), SESSION_TTL_); }
  } catch (e) {}
  return { success: true, message: 'Password berhasil diganti.' };
}
function gantiPasswordWajib(token, passwordBaru) {
  let user;
  LEWATI_WAJIB_GANTI_ = true;
  try { user = requireAuth_(token); } finally { LEWATI_WAJIB_GANTI_ = false; }
  return auditCall_(user, 'gantiPasswordWajib', [], function () { return runLocked_(function () { return gantiPasswordWajib_(user, token, passwordBaru); }); });
}

// Email kontak untuk akun tanpa email (ID Login): diverifikasi dengan kode 6 digit.
function mintaEmailKontak_(user, email) {
  email = String(email || '').trim().toLowerCase();
  if (emailNyata_(user.email)) return { success: false, message: 'Akun Anda sudah memakai email asli.' };
  if (!emailNyata_(email) || !emailValid_(email)) return { success: false, message: 'Format email tidak valid.' };
  if (cariUserKunciAtauKontak_(email)) return { success: false, message: 'Email ini sudah dipakai akun lain.' };
  const cache = CacheService.getScriptCache();
  if (cache.get(kunciReg_('kntjd', user.email))) return { success: false, message: 'Tunggu ' + REG_JEDA_KIRIM_ + ' detik sebelum meminta kode lagi.' };
  if (!batasHarianReg_()) return { success: false, message: 'Batas pengiriman email harian tercapai. Hubungi admin.' };
  const kode = kodeAcak_();
  cache.put(kunciReg_('kntjd', user.email), '1', REG_JEDA_KIRIM_);
  cache.put(kunciReg_('kntk', user.email), JSON.stringify({ kh: hashKode_(email, kode), email: email, coba: 0 }), REG_TTL_);
  const ok = kirimEmailAman_(email, '[SIMRAPAT] Kode verifikasi email: ' + kode, 'Kode verifikasi email SIMRAPAT Anda: ' + kode + ' (berlaku ' + (REG_TTL_ / 60) + ' menit).',
    emailKodeHtml_('Verifikasi email kontak', String(user.nama || ''), 'Gunakan kode berikut untuk menghubungkan email ini ke akun Anda.', kode, 'Kode berlaku ' + (REG_TTL_ / 60) + ' menit. Abaikan email ini bila Anda tidak memintanya.'));
  return ok ? { success: true, message: 'Kode verifikasi dikirim ke ' + email + '.' } : { success: false, message: 'Email gagal dikirim. Periksa alamat lalu coba lagi.' };
}
function verifikasiEmailKontak_(user, kode) {
  kode = String(kode || '').replace(/\D/g, '');
  const cache = CacheService.getScriptCache(), kk = kunciReg_('kntk', user.email), raw = cache.get(kk);
  if (kode.length !== 6) return { success: false, message: 'Kode harus 6 digit.' };
  if (!raw) return { success: false, message: 'Kode tidak valid atau sudah kedaluwarsa. Minta kode baru.' };
  const rec = JSON.parse(raw);
  if (rec.coba >= REG_MAX_COBA_) { cache.remove(kk); return { success: false, message: 'Terlalu banyak percobaan. Minta kode baru.' }; }
  if (!safeEqual_(hashKode_(rec.email, kode), rec.kh)) {
    rec.coba++; cache.put(kk, JSON.stringify(rec), REG_TTL_);
    return { success: false, message: 'Kode salah. Sisa percobaan: ' + Math.max(0, REG_MAX_COBA_ - rec.coba) + '.' };
  }
  if (cariUserKunciAtauKontak_(rec.email)) { cache.remove(kk); return { success: false, message: 'Email ini sudah dipakai akun lain.' }; }
  const u = cariUserBaris_(user.email);
  if (!u) return { success: false, message: 'Akun tidak ditemukan.' };
  usersPastikanKolom_(u.sheet);
  u.sheet.getRange(u.row, COL.USERS.KONTAK + 1).setValue(rec.email);
  cache.remove(kk);
  return { success: true, message: 'Email kontak terverifikasi. Notifikasi email dan reset password mandiri kini aktif.', kontak: rec.email };
}
function mintaEmailKontak(token, email) { const u = requireAuth_(token); return lynBungkus_(function () { return runLocked_(function () { return mintaEmailKontak_(u, email); }); }, 'mintaEmailKontak'); }
function verifikasiEmailKontak(token, kode) { const u = requireAuth_(token); return lynBungkus_(function () { return runLocked_(function () { return verifikasiEmailKontak_(u, kode); }); }, 'verifikasiEmailKontak'); }

function logoutSession(token) {
  try {
    if (token && typeof token === 'string') CacheService.getScriptCache().remove('sess_' + token);
  } catch (e) {}
  return { success: true };
}

// ==========================================
// 2. DASHBOARD
// ==========================================
function getDashboardData_() {
  try {
    const sheet = getSheetOrNull_("Rapat");
    if (!sheet) throw new Error("Sheet 'Rapat' tidak ditemukan!");
    const data = bacaSemua_(sheet);
    let hasil = { total:0, h0:0, h1:0, online:0, offline:0, blended:0, direncanakan:0, selesai:0, batal:0, perBulan:Array(12).fill(0), terbaru:[] };
    if (data.length <= 1) return { success: true, data: hasil };
    const today = new Date(); today.setHours(0,0,0,0);
    const tomorrow = new Date(today); tomorrow.setDate(tomorrow.getDate()+1);
    const thisYear = today.getFullYear();
    for (let i = 1; i < data.length; i++) {
      let row = data[i];
      if (!row[COL.RAPAT.ID] || row[COL.RAPAT.ID].toString().trim() === "") continue;
      hasil.total++;
      let tgl = (parseDateLoose_(row[COL.RAPAT.TANGGAL]) || new Date(NaN));
      if (!isNaN(tgl.getTime())) {
        let t = new Date(tgl); t.setHours(0,0,0,0);
        if (t.getTime()===today.getTime()) hasil.h0++;
        if (t.getTime()===tomorrow.getTime()) hasil.h1++;
        if (tgl.getFullYear()===thisYear) hasil.perBulan[tgl.getMonth()]++;
      }
      let tipe = row[COL.RAPAT.TIPE]?row[COL.RAPAT.TIPE].toString().toLowerCase():'';
      if (tipe==='online') hasil.online++;
      else if (tipe==='offline') hasil.offline++; else hasil.blended++;
      let st = row[COL.RAPAT.STATUS]?row[COL.RAPAT.STATUS].toString().toLowerCase():'';
      if (st==='selesai') hasil.selesai++; else if (st==='batal') hasil.batal++; else hasil.direncanakan++;
    }
    
    let valid = data.slice(1).filter(r=> r[COL.RAPAT.ID] && r[COL.RAPAT.ID].toString().trim() !== "");
    valid.sort((a,b)=>{
      let da=(parseDateLoose_(a[COL.RAPAT.TANGGAL]) || new Date(NaN));
      let db=(parseDateLoose_(b[COL.RAPAT.TANGGAL]) || new Date(NaN));
      return db.getTime()-da.getTime();
    });
    hasil.terbaru = valid.map(r=>{
      let tglObj=(parseDateLoose_(r[COL.RAPAT.TANGGAL]) || new Date(NaN));
      let wkt=(r[COL.RAPAT.TANGGAL] instanceof Date)?Utilities.formatDate(r[COL.RAPAT.TANGGAL],Session.getScriptTimeZone(),"dd MMM yyyy, HH:mm"):r[COL.RAPAT.TANGGAL].toString();
      let rawWkt="";
      if(!isNaN(tglObj.getTime())){
        rawWkt=Utilities.formatDate(tglObj,Session.getScriptTimeZone(),"yyyy-MM-dd'T'HH:mm");
      }
      let ps=r[COL.RAPAT.PESERTA_NAMA]?r[COL.RAPAT.PESERTA_NAMA].toString():"";
      return { id:r[COL.RAPAT.ID].toString(), nama:r[COL.RAPAT.NAMA].toString(), waktu:wkt, rawWaktu:rawWkt,
               tipe:r[COL.RAPAT.TIPE]?r[COL.RAPAT.TIPE].toString():'-', lokasi:r[COL.RAPAT.LOKASI]?r[COL.RAPAT.LOKASI].toString():'-',
               pengundang:r[COL.RAPAT.PENGUNDANG]?r[COL.RAPAT.PENGUNDANG].toString():'-',
               jumlahPeserta:ps?ps.split("|").filter(s=>s.trim()!=="").length:0,
               status:r[COL.RAPAT.STATUS]?r[COL.RAPAT.STATUS].toString():'Direncanakan' };
    });
    return { success:true, data:hasil };
  } catch(e) { return { success:false, message:"Error: "+e.message }; }
}

// ==========================================
// 3. PEGAWAI & PEJABAT
// ==========================================
function getDaftarPegawai_() {
  const cached = getCache_('cache_pegawai');
  if (cached) return cached;
  try {
    const sheet = getSheetOrNull_("Pegawai");
    if (!sheet) return [];
    const data = sheet.getDataRange().getValues();
    let list = [];
    for (let i=1; i<data.length; i++) {
      if (!data[i][COL.PEGAWAI.NAMA] || data[i][COL.PEGAWAI.NAMA].toString().trim() === "") continue;
      list.push({
        nama:data[i][COL.PEGAWAI.NAMA]?data[i][COL.PEGAWAI.NAMA].toString():'',
        email:data[i][COL.PEGAWAI.EMAIL]?data[i][COL.PEGAWAI.EMAIL].toString():'',
        nik:data[i][COL.PEGAWAI.NIK]?data[i][COL.PEGAWAI.NIK].toString():'',
        keterangan:data[i][COL.PEGAWAI.KETERANGAN]?data[i][COL.PEGAWAI.KETERANGAN].toString():'',
        telpon:data[i][COL.PEGAWAI.TELPON]?data[i][COL.PEGAWAI.TELPON].toString():''
      });
    }
    setCache_('cache_pegawai', list);
    return list;
  } catch (e) { logError_('getDaftarPegawai', e); return []; }
}

function getDaftarPejabat_() {
  const cached = getCache_('cache_pejabat');
  if (cached) return cached;
  try {
    const sheet = getSheetOrNull_("Pejabat");
    if (!sheet) return [];
    const data = sheet.getDataRange().getValues();
    let list = [];
    for (let i=1; i<data.length; i++) {
      if (!data[i][COL.PEJABAT.JABATAN] || data[i][COL.PEJABAT.JABATAN].toString().trim() === "") continue;
      list.push({
        jabatan: data[i][COL.PEJABAT.JABATAN] ? data[i][COL.PEJABAT.JABATAN].toString() : '',
        nama: data[i][COL.PEJABAT.NAMA] ? data[i][COL.PEJABAT.NAMA].toString() : '',
        email: data[i][COL.PEJABAT.EMAIL] ? data[i][COL.PEJABAT.EMAIL].toString() : '',
        nik: data[i][COL.PEJABAT.NIK] ? data[i][COL.PEJABAT.NIK].toString() : '',
        adaTtd: !!String(data[i][COL.PEJABAT.TTD] || '').trim()      // hanya penanda; ID file tidak pernah dikirim ke klien
      });
    }
    setCache_('cache_pejabat', list);
    return list;
  } catch (e) { logError_('getDaftarPejabat', e); return []; }
}

function simpanPegawai_(formData) {
  try {
    let sheet = getSheetOrNull_("Pegawai");
    if (!sheet) {
      sheet = getSpreadsheet_().insertSheet("Pegawai");
      sheet.appendRow(["Nama","Email","NIK","Keterangan","Nomor Telpon","Timestamp"]);
    }
    const ts = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");
    const data = sheet.getDataRange().getValues();
    for (let i=1; i<data.length; i++) {
      if (data[i][COL.PEGAWAI.EMAIL] && data[i][COL.PEGAWAI.EMAIL].toString().toLowerCase()===formData.email.toLowerCase())
        return { success:false, message:"Email pegawai sudah terdaftar." };
    }
    sheet.appendRow([formData.nama, formData.email, formData.nik, formData.keterangan, formData.telpon, ts]);
    clearCache_('cache_pegawai');
clearCache_('cache_pegawai_kode');
    return { success:true, message:"Data pegawai berhasil disimpan." };
  } catch (e) { logError_('simpanPegawai', e); return { success: false, message: e.message }; }
}

// ==========================================
// TANDA TANGAN PEJABAT (gambar PNG pribadi di Drive; hanya dipakai saat generate Surat Tugas "bertanda tangan")
// ==========================================
const TTD_KOSONG_PNG_ = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII=';
const TTD_CM_ = 28.3465;                        // poin per sentimeter
// Kotak tanda tangan (poin) dari Pengaturan (cm); bawaan 6 x 3 cm. Gambar diskalakan masuk kotak; ruang polos sama besar.
function ukuranTtd_() {
  const s = getSettings_().data || {};
  const w = parseFloat(String(s.ttdLebarCm || '').replace(',', '.')), h = parseFloat(String(s.ttdTinggiCm || '').replace(',', '.'));
  return { w: Math.round((w >= 1 && w <= 15 ? w : 6) * TTD_CM_), h: Math.round((h >= 1 && h <= 8 ? h : 3) * TTD_CM_) };
}
// Bila placeholder ada di dalam sel tabel, lebar maksimum dibatasi lebar sel (dikurangi bantalan) agar tidak melebar keluar.
function lebarSelTtd_(par) {
  try {
    let p = par;
    while (p && p.getType() !== DocumentApp.ElementType.TABLE_CELL) p = p.getParent();
    if (!p) return 0;
    const cell = p.asTableCell(), cw = Number(cell.getWidth());
    if (!(cw > 0)) return 0;
    return Math.max(0, cw - (Number(cell.getPaddingLeft()) || 0) - (Number(cell.getPaddingRight()) || 0) - 4);
  } catch (e) { return 0; }
}
function ttdFolder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('TTD_FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder('SIMRAPAT - Tanda Tangan (PRIBADI - jangan dibagikan)');
  props.setProperty('TTD_FOLDER_ID', f.getId());
  return f;
}
// Utilities.base64Decode mengembalikan byte BERTANDA (-128..127): bandingkan setelah & 255.
function bytesCocok_(bytes, tanda) {
  if (!bytes || bytes.length < tanda.length) return false;
  for (let i = 0; i < tanda.length; i++) if ((bytes[i] & 255) !== tanda[i]) return false;
  return true;
}
function cariPejabatBaris_(sheet, nama, nik) {
  const data = sheet.getDataRange().getValues();
  const n = String(nama || '').trim().toLowerCase(), k = String(nik || '').trim();
  for (let i = 1; i < data.length; i++) {
    if (n && String(data[i][COL.PEJABAT.NAMA] || '').trim().toLowerCase() === n) return { baris: i + 1, row: data[i] };
  }
  if (k) for (let i = 1; i < data.length; i++) if (String(data[i][COL.PEJABAT.NIK] || '').trim() === k) return { baris: i + 1, row: data[i] };
  return null;
}
function unggahTtdPejabat_(nama, fileObj) {
  try {
    const sheet = getSheetOrNull_('Pejabat');
    if (!sheet) throw new Error('Sheet Pejabat tidak ditemukan.');
    if (!fileObj || !fileObj.base64) throw new Error('File tanda tangan belum dipilih.');
    if (String(fileObj.base64).length > 1400000) throw new Error('Ukuran gambar terlalu besar (maks. sekitar 1 MB).');
    const bytes = Utilities.base64Decode(String(fileObj.base64));
    if (!bytesCocok_(bytes, [137, 80, 78, 71, 13, 10, 26, 10])) throw new Error('Format harus PNG (disarankan latar transparan).');
    const hit = cariPejabatBaris_(sheet, nama, '');
    if (!hit) throw new Error('Pejabat tidak ditemukan.');
    const bersih = String(nama).replace(/[^A-Za-z0-9]+/g, '_').slice(0, 40);
    const file = ttdFolder_().createFile(Utilities.newBlob(bytes, 'image/png', 'TTD_' + bersih + '_' + Date.now() + '.png'));
    ensureMaxColumns_(sheet, COL.PEJABAT.TTD + 1);
    ensureHeader_(sheet, COL.PEJABAT.TTD, 'File TTD (Drive ID)');
    const lama = String(hit.row[COL.PEJABAT.TTD] || '').trim();
    sheet.getRange(hit.baris, COL.PEJABAT.TTD + 1).setValue(file.getId());
    if (lama) { try { DriveApp.getFileById(lama).setTrashed(true); } catch (e2) {} }
    clearCache_('cache_pejabat');
    return { success: true, message: 'Tanda tangan ' + nama + ' tersimpan (file pribadi di Drive).' };
  } catch (e) { logError_('unggahTtdPejabat', e); return { success: false, message: e.message }; }
}
function hapusTtdPejabat_(nama) {
  try {
    const sheet = getSheetOrNull_('Pejabat');
    const hit = sheet ? cariPejabatBaris_(sheet, nama, '') : null;
    if (!hit) throw new Error('Pejabat tidak ditemukan.');
    const lama = String(hit.row[COL.PEJABAT.TTD] || '').trim();
    if (!lama) return { success: true, message: 'Pejabat ini memang belum memiliki tanda tangan.' };
    sheet.getRange(hit.baris, COL.PEJABAT.TTD + 1).setValue('');
    try { DriveApp.getFileById(lama).setTrashed(true); } catch (e2) {}
    clearCache_('cache_pejabat');
    return { success: true, message: 'Tanda tangan dihapus.' };
  } catch (e) { logError_('hapusTtdPejabat', e); return { success: false, message: e.message }; }
}
function ttdBlobPejabat_(nama, nik) {
  const sheet = getSheetOrNull_('Pejabat');
  const hit = sheet ? cariPejabatBaris_(sheet, nama, nik) : null;
  const id = hit ? String(hit.row[COL.PEJABAT.TTD] || '').trim() : '';
  if (!id) throw new Error('Pejabat "' + (nama || '-') + '" belum memiliki file tanda tangan. Unggah dulu di Manajemen DB > Data Pejabat (khusus Admin).');
  try { return DriveApp.getFileById(id).getBlob().setName('ttd.png'); }
  catch (e) { throw new Error('File tanda tangan pejabat tidak dapat dibaca dari Drive. Unggah ulang.'); }
}
// Ganti {{TTD_PEJABAT}} (tahan huruf besar/kecil dan spasi, dicari di isi + header + footer): gambar tanda tangan (blob)
// atau ruang polos berukuran sama. Mengembalikan jumlah placeholder yang diproses.
const TTD_POLA_ = '(?i)\\{\\{\\s*TTD_PEJABAT\\s*\\}\\}';
function bagianDokumen_(doc) {
  const a = [doc.getBody()];
  try { const h = doc.getHeader(); if (h) a.push(h); } catch (e) {}
  try { const f = doc.getFooter(); if (f) a.push(f); } catch (e) {}
  return a;
}
function adaTtdPlaceholder_(doc) {
  return bagianDokumen_(doc).some(function (b) { return !!b.findText(TTD_POLA_); });
}
// Petunjuk untuk pesan galat: potongan teks mirip "TTD" yang ada di dokumen
function petunjukTtd_(doc) {
  const out = [];
  bagianDokumen_(doc).forEach(function (b) {
    let r = b.findText('(?i)ttd');
    for (let n = 0; r && n < 3; n++) {
      const t = String(r.getElement().asText().getText() || '').replace(/\s+/g, ' ').trim().slice(0, 50);
      if (t && out.indexOf(t) === -1) out.push(t);
      r = b.findText('(?i)ttd', r);
    }
  });
  return out.slice(0, 3);
}
// Paragraf dianggap kosong bila tidak berisi teks (spasi/nbsp diabaikan) dan tidak ada isi lain selain teks/pindah baris (mis. gambar).
function paragrafKosongTtd_(e) {
  try {
    if (e.getType() !== DocumentApp.ElementType.PARAGRAPH) return false;
    const p = e.asParagraph();
    if (String(p.getText() || '').replace(/[\s ]+/g, '') !== '') return false;
    for (let i = 0; i < p.getNumChildren(); i++) {
      const t = p.getChild(i).getType();
      if (t !== DocumentApp.ElementType.TEXT && t !== DocumentApp.ElementType.LINE_BREAK) return false;
    }
    return true;
  } catch (e2) { return false; }
}
// Versi bertanda tangan: hapus paragraf kosong yang menempel di atas/bawah paragraf placeholder DALAM SEL TABEL yang sama
// (ruang untuk tanda tangan basah). Gambar tanda tangan mengisi ruang itu.
function hapusBarisKosongTtd_(par) {
  let n = 0;
  try {
    const induk = par.getParent();
    if (!induk || induk.getType() !== DocumentApp.ElementType.TABLE_CELL) return 0;
    let idx = induk.getChildIndex(par);
    while (idx - 1 >= 0 && n < 12 && paragrafKosongTtd_(induk.getChild(idx - 1))) {
      try { induk.getChild(idx - 1).removeFromParent(); n++; idx--; } catch (e) { break; }
    }
    while (idx + 1 < induk.getNumChildren() && n < 12 && paragrafKosongTtd_(induk.getChild(idx + 1))) {
      try { induk.getChild(idx + 1).removeFromParent(); n++; } catch (e) { break; }
    }
  } catch (e) {}
  return n;
}
// Surat polos: hanya teks placeholder yang dihapus, selebihnya template apa adanya.
// Surat bertanda tangan: placeholder diganti gambar tanda tangan (diskalakan ke kotak/sel) + baris kosong di sekitarnya dihapus.
function terapkanTtdST_(bagian, ttdBlob, ukuran) {
  let jumlah = 0;
  const kotak = ttdBlob ? (ukuran || ukuranTtd_()) : null;
  (Array.isArray(bagian) ? bagian : [bagian]).forEach(function (body) {
    for (let guard = 0; guard < 10; guard++) {
      const r = body.findText(TTD_POLA_);
      if (!r) break;
      const el = r.getElement().asText(), par = el.getParent();
      if (ttdBlob) {
        const img = par.asParagraph().insertInlineImage(par.getChildIndex(el), ttdBlob);
        const batasSel = lebarSelTtd_(par);
        const maksW = batasSel > 0 ? Math.min(kotak.w, batasSel) : kotak.w, maksH = kotak.h;
        const w0 = img.getWidth() || maksW, h0 = img.getHeight() || maksH, f = Math.min(maksW / w0, maksH / h0);
        img.setWidth(Math.max(1, Math.round(w0 * f))).setHeight(Math.max(1, Math.round(h0 * f)));
      }
      el.deleteText(r.getStartOffset(), r.getEndOffsetInclusive());
      if (ttdBlob) hapusBarisKosongTtd_(par);
      jumlah++;
    }
  });
  return jumlah;
}
// ---------- penamaan berkas ----------
function tahunDariNomor_(nomor, tglSurat) {   // tahun 4 digit terakhir di nomor surat; cadangan: tahun tanggal surat, lalu tahun berjalan
  const m = String(nomor || '').match(/(?:19|20)\d{2}/g);
  if (m && m.length) return m[m.length - 1];
  const d = tglSurat ? new Date(tglSurat) : null;
  return (d && !isNaN(d.getTime())) ? String(d.getFullYear()) : String(new Date().getFullYear());
}
function angkaDepanNomor_(nomor) { const m = String(nomor || '').match(/\d+/); return m ? m[0] : ''; }
function tglPendekIndo_(v) {   // "Kam, 03 Des 2026"
  const d = new Date(v); if (isNaN(d.getTime())) return '';
  const hr = ['Min', 'Sen', 'Sel', 'Rab', 'Kam', 'Jum', 'Sab'], bl = ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'];
  return hr[d.getDay()] + ', ' + ('0' + d.getDate()).slice(-2) + ' ' + bl[d.getMonth()] + ' ' + d.getFullYear();
}
function namaBerkasRapat_(tanggal, nomorSurat, judul, jenis) {   // tahun - angka nomor - Hari, dd Mmm yyyy - judul - jenis dokumen
  const d = new Date(tanggal), tahun = isNaN(d.getTime()) ? String(new Date().getFullYear()) : String(d.getFullYear());
  const bagian = [tahun, angkaDepanNomor_(nomorSurat), tglPendekIndo_(tanggal), String(judul || '').trim(), String(jenis || '').trim()].filter(function (x) { return x; });
  return bagian.join(' - ').replace(/[\/\\:*?"<>|]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 180);
}
function namaPemintaPendek_(nama) {
  return String(nama || '').split(',')[0].replace(/[\/\\:*?"<>|]/g, '_').replace(/\s+/g, ' ').trim().slice(0, 60);
}
// Setelah generate: simpan versi dokumen. Bila versi berubah, berkas format lain dari versi lama dibuang agar tidak ada TTD dan polos bercampur.
function rapikanVersiST_(idSuratTugas, row, format, denganTtd) {
  const sheet = getSheetOrNull_('Surat_Tugas');
  ensureMaxColumns_(sheet, COL.ST.VERSI + 1);
  ensureHeader_(sheet, COL.ST.VERSI, 'Versi Dokumen');
  const lama = String(row[COL.ST.VERSI] || '') === 'TTD' ? 'TTD' : 'Polos', baru = denganTtd ? 'TTD' : 'Polos';
  const peta = {}; peta[COL.ST.VERSI + 1] = baru;
  let catatan = '';
  if (lama !== baru) {
    const kolomLain = format === 'pdf' ? COL.ST.URL_DOCS : COL.ST.URL_PDF;
    const urlLain = String(row[kolomLain] || '').trim();
    if (urlLain) {
      trashDriveFileByUrl_(urlLain, '');
      peta[kolomLain + 1] = '';
      catatan = ' Berkas ' + (format === 'pdf' ? 'Docs' : 'PDF') + ' versi ' + lama + ' sebelumnya dipindahkan ke tempat sampah Drive.';
    }
  }
  updateCellsById_('Surat_Tugas', idSuratTugas, peta);
  return catatan;
}

function simpanPejabat_(formData) {
  try {
    let sheet = getSheetOrNull_("Pejabat");
    if (!sheet) {
      sheet = getSpreadsheet_().insertSheet("Pejabat");
      sheet.appendRow(["Jabatan","Nama Pejabat","Email","NIK","Timestamp"]);
    }
    const ts = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");
    sheet.appendRow([formData.jabatan, formData.nama, formData.email, formData.nik, ts]);
    clearCache_('cache_pejabat');
    return { success:true, message:"Data pejabat berhasil disimpan." };
  } catch (e) { logError_('simpanPejabat', e); return { success: false, message: e.message }; }
}

function updatePegawai_(oldNama, newData) {
  try {
    const sheet = getSheetOrNull_("Pegawai");
    if (!sheet) throw new Error("Sheet Pegawai tidak ditemukan.");
    const data = sheet.getDataRange().getValues();
    for (let i=1; i<data.length; i++) {
      if (data[i][COL.PEGAWAI.NAMA] && data[i][COL.PEGAWAI.NAMA].toString()===oldNama) {
        sheet.getRange(i+1,1).setValue(newData.nama);
        sheet.getRange(i+1,2).setValue(newData.email);
        sheet.getRange(i+1,3).setValue(newData.nik);
        sheet.getRange(i+1,4).setValue(newData.keterangan);
        sheet.getRange(i+1,5).setValue(newData.telpon);
        clearCache_('cache_pegawai');
clearCache_('cache_pegawai_kode');
        return { success:true, message:"Data pegawai diperbarui." };
      }
    }
    return { success:false, message:"Data tidak ditemukan." };
  } catch (e) { logError_('updatePegawai', e); return { success: false, message: e.message }; }
}

function updatePejabat_(oldNama, newData) {
  try {
    const sheet = getSheetOrNull_("Pejabat");
    if (!sheet) throw new Error("Sheet Pejabat tidak ditemukan.");
    const data = sheet.getDataRange().getValues();
    for (let i=1; i<data.length; i++) {
      if (data[i][COL.PEJABAT.NAMA] && data[i][COL.PEJABAT.NAMA].toString()===oldNama) {
        sheet.getRange(i+1,1).setValue(newData.jabatan);
        sheet.getRange(i+1,2).setValue(newData.nama);
        sheet.getRange(i+1,3).setValue(newData.email);
        sheet.getRange(i+1,4).setValue(newData.nik);
        clearCache_('cache_pejabat');
        return { success:true, message:"Data pejabat diperbarui." };
      }
    }
    return { success:false, message:"Data tidak ditemukan." };
  } catch (e) { logError_('updatePejabat', e); return { success: false, message: e.message }; }
}

function hapusPegawai_(nama) {
  try {
    const sheet = getSheetOrNull_("Pegawai");
    if (!sheet) throw new Error("Sheet Pegawai tidak ditemukan.");
    const data = sheet.getDataRange().getValues();
    for (let i=1; i<data.length; i++) {
      if (data[i][COL.PEGAWAI.NAMA] && data[i][COL.PEGAWAI.NAMA].toString()===nama) { sheet.deleteRow(i+1);
      clearCache_('cache_pegawai');
clearCache_('cache_pegawai_kode');
        return {success:true,message:"Data pegawai dihapus."}; }
    }
    return { success:false, message:"Data tidak ditemukan." };
  } catch (e) { logError_('hapusPegawai', e); return { success: false, message: e.message }; }
}

function hapusPejabat_(nama) {
  try {
    const sheet = getSheetOrNull_("Pejabat");
    if (!sheet) throw new Error("Sheet Pejabat tidak ditemukan.");
    const data = sheet.getDataRange().getValues();
    for (let i=1; i<data.length; i++) {
      if (data[i][COL.PEJABAT.NAMA] && data[i][COL.PEJABAT.NAMA].toString()===nama) {
        const idTtd = String(data[i][COL.PEJABAT.TTD] || '').trim();
        sheet.deleteRow(i+1);
        clearCache_('cache_pejabat');
        if (idTtd) { try { DriveApp.getFileById(idTtd).setTrashed(true); } catch (e2) {} }
        return {success:true,message:"Data pejabat dihapus."}; }
    }
    return { success:false, message:"Data tidak ditemukan." };
  } catch (e) { logError_('hapusPejabat', e); return { success: false, message: e.message }; }
}

// ==========================================
// 4. RAPAT (Terdapat Update Edit & Hapus)
// ==========================================
// Tautan rapat -> surat tugas sumber (ST:ID atau STP:ID). Satu surat boleh menjadi sumber beberapa rapat.
let RP_SUMBER_OK_ = false;
function rapatSiapkanKolomSumber_(sheet) {
  if (RP_SUMBER_OK_) return;
  ensureMaxColumns_(sheet, COL.RAPAT.SUMBER_SURAT + 1);
  ensureHeader_(sheet, COL.RAPAT.SUMBER_SURAT, 'Sumber Surat (ST/STP)');
  try { sheet.getRange(1, COL.RAPAT.SUMBER_SURAT + 1, Math.max(sheet.getMaxRows(), 2), 1).setNumberFormat('@'); } catch (e) {}
  RP_SUMBER_OK_ = true;
}
function rapatValidasiSumber_(v) {   // '' bila tidak sah atau suratnya tidak ada
  v = String(v || '').trim(); const m = v.match(/^(ST|STP):([A-Za-z0-9_-]{3,40})$/); if (!m) return '';
  const sh = getSheetOrNull_(m[1] === 'ST' ? 'Surat_Tugas' : 'Surat_Tugas_Panitia'); if (!sh || sh.getLastRow() < 2) return '';
  const ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]).trim() === m[2]) return v;
  return '';
}
// peta { 'ST:ID' / 'STP:ID': [idRapat, ...] }
function rapatPetaSumber_() {
  const out = {}, sh = getSheetOrNull_('Rapat');
  if (!sh || sh.getLastRow() < 2 || sh.getLastColumn() <= COL.RAPAT.SUMBER_SURAT) return out;
  const n = sh.getLastRow() - 1, id = sh.getRange(2, 1, n, 1).getValues(), sm = sh.getRange(2, COL.RAPAT.SUMBER_SURAT + 1, n, 1).getValues();
  for (let i = 0; i < n; i++) { const k = String(sm[i][0] || '').trim(), r = String(id[i][0] || '').trim(); if (k && r) (out[k] = out[k] || []).push(r); }
  return out;
}
// Tautan rapat <-> undangan (Nomor Surat). Satu undangan hanya boleh tertaut ke satu rapat.
let RP_NS_OK_ = false;
function rapatSiapkanKolomNs_(sheet) {
  if (RP_NS_OK_) return;
  ensureMaxColumns_(sheet, COL.RAPAT.ID_NS + 1);
  ensureHeader_(sheet, COL.RAPAT.ID_NS, 'Id Undangan (Nomor Surat)');
  try { sheet.getRange(1, COL.RAPAT.ID_NS + 1, Math.max(sheet.getMaxRows(), 2), 1).setNumberFormat('@'); } catch (e) {}
  RP_NS_OK_ = true;
}
// peta { idNomorSurat: idRapat } dari sheet Rapat
function petaRapatNs_() {
  const out = {};
  const sh = getSheetOrNull_('Rapat');
  if (!sh || sh.getLastRow() < 2 || sh.getLastColumn() <= COL.RAPAT.ID_NS) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, COL.RAPAT.ID_NS + 1).getValues().forEach(function (r) {
    const rid = String(r[COL.RAPAT.ID] || '').trim(), nid = String(r[COL.RAPAT.ID_NS] || '').trim();
    if (rid && nid && !out[nid]) out[nid] = rid;
  });
  return out;
}
// Validasi tautan undangan untuk rapat. Mengembalikan id yang boleh disimpan ('' = tanpa tautan). Galat -> throw.
function rapatValidasiNs_(idNs, editId, tautanLama) {
  idNs = String(idNs || '').trim();
  if (!idNs) return '';
  const sh = getSheetOrNull_(NS_SHEET_);
  const r = sh ? nsCariBaris_(sh, idNs) : -1;
  if (r === -1) throw new Error('Undangan yang ditautkan tidak ditemukan di Nomor Surat.');
  const row = sh.getRange(r, 1, 1, NS_HEAD_.length).getValues()[0];
  if (String(row[COL.NS.KEG_JENIS]) !== 'Undangan') throw new Error('Nomor surat ' + String(row[COL.NS.NOMOR]) + ' bukan kegiatan Undangan.');
  if (String(row[COL.NS.STATUS]) === 'Batal' && String(tautanLama || '') !== idNs) throw new Error('Nomor surat ' + String(row[COL.NS.NOMOR]) + ' sudah dibatalkan.');
  const pakai = petaRapatNs_()[idNs];
  if (pakai && pakai !== String(editId || '')) throw new Error('Undangan ' + String(row[COL.NS.NOMOR]) + ' sudah dipakai oleh rapat ' + pakai + '. Satu undangan hanya untuk satu rapat.');
  return idNs;
}
// Daftar undangan untuk dipilih di form rapat
function getListUndanganUntukRapat_(editId) {
  const sh = getSheetOrNull_(NS_SHEET_);
  if (!sh || sh.getLastRow() < 2) return [];
  const peta = petaRapatNs_(), tz = Session.getScriptTimeZone();
  const hariIni = Utilities.formatDate(nowDate_(), tz, 'yyyy-MM-dd');
  const out = [];
  sh.getDataRange().getValues().slice(1).forEach(function (r) {
    if (!r[COL.NS.ID] || String(r[COL.NS.KEG_JENIS]) !== 'Undangan' || String(r[COL.NS.STATUS]) === 'Batal') return;
    const id = String(r[COL.NS.ID]), pakai = peta[id] || '';
    const mulai = r[COL.NS.KEG_MULAI] ? normJam_(r[COL.NS.KEG_MULAI]) : '', selesai = r[COL.NS.KEG_SELESAI] ? normJam_(r[COL.NS.KEG_SELESAI]) : '';
    const m0 = jamKeMenit_(mulai), m1 = selesai ? jamKeMenit_(selesai) : null;
    out.push({
      id: id, nomor: String(r[COL.NS.NOMOR]), tanggalSurat: normDate_(r[COL.NS.TANGGAL]), nama: String(r[COL.NS.KEG_NAMA] || ''),
      tanggal: r[COL.NS.KEG_TGL] ? normDate_(r[COL.NS.KEG_TGL]) : '', mulai: mulai, selesai: selesai,
      durasi: (m0 !== null && m1 !== null && m1 > m0) ? (m1 - m0) : 0,
      rapatId: pakai, dipakaiLain: !!pakai && pakai !== String(editId || ''), akanDatang: (r[COL.NS.KEG_TGL] ? normDate_(r[COL.NS.KEG_TGL]) : '') >= hariIni
    });
  });
  out.sort(function (a, b) {
    if (a.dipakaiLain !== b.dipakaiLain) return a.dipakaiLain ? 1 : -1;
    if (a.akanDatang !== b.akanDatang) return a.akanDatang ? -1 : 1;
    const ka = a.tanggal + ' ' + a.mulai, kb = b.tanggal + ' ' + b.mulai;
    return a.akanDatang ? (ka < kb ? -1 : ka > kb ? 1 : 0) : (ka < kb ? 1 : ka > kb ? -1 : 0);
  });
  return out;
}

function simpanDataRapat_(formData) {
  try {
    const sheet = getSheetOrNull_("Rapat");
    const ts = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");
    
    // Split Pejabat String
    let jabatanTtd = "";
    let namaTtd = "";
    if (formData.nama_pejabat) {
      let parts = formData.nama_pejabat.split(" — ");
      jabatanTtd = parts[0] ? parts[0].trim() : "";
      namaTtd = parts[1] ? parts[1].trim() : "";
    }

    if (formData.edit_id) {
  // PROSES UPDATE
  let emailPengundangUpdate = formData.email_pengundang || '';
  if (!emailPengundangUpdate) {
    const sheetPegawai = getSheetOrNull_("Pegawai");
    if (sheetPegawai) {
      const dataPegawai = sheetPegawai.getDataRange().getValues();
      for (let i = 1; i < dataPegawai.length; i++) {
        if (dataPegawai[i][COL.PEGAWAI.NAMA] && dataPegawai[i][COL.PEGAWAI.NAMA].toString() === formData.pengundang) {
          emailPengundangUpdate = dataPegawai[i][COL.PEGAWAI.EMAIL] ? dataPegawai[i][COL.PEGAWAI.EMAIL].toString() : '';
          break;
        }
      }
    }
  }

  const data = bacaSemua_(sheet);
  for (let i = 1; i < data.length; i++) {
    if (data[i][COL.RAPAT.ID] && data[i][COL.RAPAT.ID].toString() === formData.edit_id) {
      let idNsBaru = null;                                  // null = klien lama, tautan tidak disentuh
      if (formData.id_ns !== undefined) {
        idNsBaru = rapatValidasiNs_(formData.id_ns, formData.edit_id, data[i].length > COL.RAPAT.ID_NS ? data[i][COL.RAPAT.ID_NS] : '');
        rapatSiapkanKolomNs_(sheet);
        sheet.getRange(i+1, COL.RAPAT.ID_NS + 1).setValue(idNsBaru);
      }
      if (formData.sumber_surat !== undefined) {   // tautan ke surat tugas sumber (kosong = lepas tautan)
        rapatSiapkanKolomSumber_(sheet);
        sheet.getRange(i+1, COL.RAPAT.SUMBER_SURAT + 1).setValue(rapatValidasiSumber_(formData.sumber_surat));
      }
      // tulis per blok (2 panggilan, bukan 12) agar simpan tidak lambat
      sheet.getRange(i+1, 2, 1, 7).setValues([[formData.nama_rapat, formData.tanggal.replace("T"," "), formData.tipe, formData.lokasi, formData.pengundang, formData.peserta_nama, formData.peserta_email]]);   // B:H
      sheet.getRange(i+1, 17, 1, 5).setValues([[formData.nomor_surat || "", namaTtd, jabatanTtd, formData.tanggal_surat || "", emailPengundangUpdate]]);   // Q:U
      if (formData.durasi !== undefined && formData.durasi !== '') {
        ensureMaxColumns_(sheet, COL.RAPAT.DURASI + 1);
        sheet.getRange(i+1, COL.RAPAT.DURASI + 1).setValue(durasiRapat_(formData.durasi));
        ensureHeader_(sheet, COL.RAPAT.DURASI, 'Durasi (menit)');
      }
      hjTulis_(sheet, i+1, 'RAPAT', { tanggal: String(formData.tanggal || '').split('T')[0], tanggal_surat: formData.tanggal_surat || '' }, formData.hijri);
      try { syncCalendarEvent_(data[i][COL.RAPAT.EVENT_ID], formData); } catch (syncErr) { logError_('syncCalendarEvent_', syncErr); }   // sinkron ke event kalender
      return { success: true, message: "Agenda rapat berhasil diperbarui." };
    }
  }
  throw new Error("ID Rapat tidak ditemukan untuk diupdate.");
}
     else {
      // PROSES SIMPAN BARU
      const tglData = formData.tanggal.split("T")[0];
      const idNsBaru = rapatValidasiNs_(formData.id_ns, '', '');
      const autoId = generateNextRapatId_(tglData);

      // Di dalam simpanDataRapat, setelah mendapatkan pengundangVal
        const pengundangNama = formData.pengundang; // dari dropdown
        let emailPengundang = formData.email_pengundang || '';
        if (!emailPengundang) {
          // Cari di sheet Pegawai
          const sheetPegawai = getSheetOrNull_("Pegawai");
          if (sheetPegawai) {
            const dataPegawai = sheetPegawai.getDataRange().getValues();
            for (let i = 1; i < dataPegawai.length; i++) {
              if (dataPegawai[i][COL.PEGAWAI.NAMA] && dataPegawai[i][COL.PEGAWAI.NAMA].toString() === pengundangNama) {
                emailPengundang = dataPegawai[i][COL.PEGAWAI.EMAIL] ? dataPegawai[i][COL.PEGAWAI.EMAIL].toString() : '';
                break;
              }
            }
          }
        }


      sheet.appendRow([
        autoId,                         // A (0)
        formData.nama_rapat,            // B (1)
        formData.tanggal.replace("T"," "), // C (2)
        formData.tipe,                  // D (3)
        formData.lokasi,                // E (4)
        formData.pengundang,            // F (5)
        formData.peserta_nama,          // G (6)
        formData.peserta_email,         // H (7)
        "Direncanakan",                 // I (8) Status Rapat
        "",                             // J (9) - Unused 
        "",                             // K (10) URL Lengkap
        "",                             // L (11) URL Hadir
        ts,                             // M (12) Timestamp
        "",                             // N (13) Event ID
        "Belum",                        // O (14) Status Pengingat Kalender
        "Belum Dikirim",                // P (15) Status Email Berkas
        formData.nomor_surat || "",     // Q (16) Nomor Surat
        namaTtd,                        // R (17) Nama Pejabat
        jabatanTtd,                     // S (18) Jabatan Pejabat
        formData.tanggal_surat || "",   // T (19) Tanggal Surat
        emailPengundang || "", // U (20) - EMAIL Pengundang
        "",                             // V (21) Pengingat email peserta
        durasiRapat_(formData.durasi)   // W (22) Durasi (menit)
      ]);
      ensureHeader_(sheet, COL.RAPAT.DURASI, 'Durasi (menit)');
      hjTulis_(sheet, sheet.getLastRow(), 'RAPAT', { tanggal: String(formData.tanggal || '').split('T')[0], tanggal_surat: formData.tanggal_surat || '' }, formData.hijri);
      if (idNsBaru) {
        rapatSiapkanKolomNs_(sheet);
        sheet.getRange(sheet.getLastRow(), COL.RAPAT.ID_NS + 1).setValue(idNsBaru);
      }
      const sumberBaru = rapatValidasiSumber_(formData.sumber_surat);
      if (sumberBaru) { rapatSiapkanKolomSumber_(sheet); sheet.getRange(sheet.getLastRow(), COL.RAPAT.SUMBER_SURAT + 1).setValue(sumberBaru); }
      return { success:true, message:"Rapat berhasil disimpan dengan ID: "+autoId };
    }
  } catch (err) { logError_('simpanDataRapat', err); return { success: false, message: err.message }; }
}

function hapusDataRapat_(idRapat) {
  try {
    const sheet = getSheetOrNull_("Rapat");
    const data = bacaSemua_(sheet);
    for (let i = 1; i < data.length; i++) {
      if (data[i][COL.RAPAT.ID] && data[i][COL.RAPAT.ID].toString() === idRapat) {
        const evId = data[i][COL.RAPAT.EVENT_ID], uLengkap = data[i][COL.RAPAT.URL_LENGKAP], uHadir = data[i][COL.RAPAT.URL_HADIR];
        sheet.deleteRow(i + 1);
        deleteCalendarEvent_(evId);                                   // undangan kalender ikut dibatalkan
        trashDriveFileByUrl_(uLengkap, ''); trashDriveFileByUrl_(uHadir, ''); // berkas hasil generate -> trash (bisa dipulihkan 30 hari)
        return { success: true, message: "Data rapat berhasil dihapus (termasuk event kalender dan berkas hasil generate)." };
      }
    }
    return { success: false, message: "Data tidak ditemukan." };
  } catch (e) { logError_('hapusDataRapat', e); return { success: false, message: e.message }; }
}

function updateStatusRapat_(idRapat, statusBaru) {
  try {
    const sheet = getSheetOrNull_("Rapat");
    const data = bacaSemua_(sheet);
    for (let i=1; i<data.length; i++) {
      if (data[i][COL.RAPAT.ID] && data[i][COL.RAPAT.ID].toString()===idRapat.toString()) {
        sheet.getRange(i+1, 9).setValue(statusBaru); // Kolom I
        if (String(statusBaru).toLowerCase() === 'batal' && data[i][COL.RAPAT.EVENT_ID]) {   // rapat batal -> batalkan undangan kalender
          deleteCalendarEvent_(data[i][COL.RAPAT.EVENT_ID]);
          sheet.getRange(i+1, 14).setValue('');
          sheet.getRange(i+1, 15).setValue('Belum');
        }
        return { success:true, message:"Status rapat diperbarui." };
      }
    }
    return { success:false, message:"Data tidak ditemukan." };
  } catch (e) { logError_('updateStatusRapat', e); return { success: false, message: e.message }; }
}

function getListRapatForInput_() {
  try {
    const sheet = getSheetOrNull_("Rapat");
    if (!sheet) return [];
    const data = bacaSemua_(sheet);
    let list = [];
    for (let i=1; i<data.length; i++) {
      if (!data[i][COL.RAPAT.ID] || data[i][COL.RAPAT.ID].toString().trim() === "") continue;
      let tgl=(parseDateLoose_(data[i][COL.RAPAT.TANGGAL]) || new Date(NaN));
      let wkt=isNaN(tgl.getTime())?data[i][COL.RAPAT.TANGGAL].toString():Utilities.formatDate(tgl,Session.getScriptTimeZone(),"dd MMM yyyy, HH:mm");
      
      let rawTgl = "";
      if (data[i][COL.RAPAT.TANGGAL] instanceof Date) {
        rawTgl = Utilities.formatDate(data[i][COL.RAPAT.TANGGAL], Session.getScriptTimeZone(), "yyyy-MM-dd'T'HH:mm");
      } else {
        rawTgl = data[i][COL.RAPAT.TANGGAL].toString().replace(" ", "T");
      }

      let ps=data[i][COL.RAPAT.PESERTA_NAMA]?data[i][COL.RAPAT.PESERTA_NAMA].toString():"";
      list.push({
        id:data[i][COL.RAPAT.ID].toString(), 
        nama:data[i][COL.RAPAT.NAMA]?data[i][COL.RAPAT.NAMA].toString():'',
        waktu:wkt, 
        rawTanggal:rawTgl,
        durasi:durasiRapat_(data[i][COL.RAPAT.DURASI]),
        lokasi:data[i][COL.RAPAT.LOKASI]?data[i][COL.RAPAT.LOKASI].toString():'-',
        pengundang:data[i][COL.RAPAT.PENGUNDANG]?data[i][COL.RAPAT.PENGUNDANG].toString():'-',
        jumlahPeserta:ps?ps.split("|").filter(s=>s.trim()!=="").length:0,
        statusRapat:data[i][COL.RAPAT.STATUS]?data[i][COL.RAPAT.STATUS].toString():'Direncanakan',
        statusPengingat:data[i][COL.RAPAT.STATUS_PENGINGAT]?data[i][COL.RAPAT.STATUS_PENGINGAT].toString():'Belum', 
        nomorSurat:data[i][COL.RAPAT.NOMOR_SURAT]?data[i][COL.RAPAT.NOMOR_SURAT].toString():'-', 
        idNs:data[i].length>COL.RAPAT.ID_NS&&data[i][COL.RAPAT.ID_NS]?String(data[i][COL.RAPAT.ID_NS]):'',
        sumberSurat:data[i].length>COL.RAPAT.SUMBER_SURAT&&data[i][COL.RAPAT.SUMBER_SURAT]?String(data[i][COL.RAPAT.SUMBER_SURAT]):'',
        namaPejabat:data[i][COL.RAPAT.NAMA_PEJABAT]?data[i][COL.RAPAT.NAMA_PEJABAT].toString():'-',         
        tanggalSurat:data[i][COL.RAPAT.TANGGAL_SURAT]?normDate_(data[i][COL.RAPAT.TANGGAL_SURAT]):'-',        
        pesertaNama:ps, 
        pesertaEmail:data[i][COL.RAPAT.PESERTA_EMAIL]?data[i][COL.RAPAT.PESERTA_EMAIL].toString():'',
        hijri:hjBaca_(data[i],'RAPAT'),
        tipe:data[i][COL.RAPAT.TIPE]?data[i][COL.RAPAT.TIPE].toString():'-',
        _tglSort: isNaN(tgl.getTime())?0:tgl.getTime()
      });
    }
    list.sort((a,b)=>b._tglSort-a._tglSort);
    list.forEach(item=>delete item._tglSort);
    return list;
  } catch (e) { logError_('getListRapatForInput', e); return []; }
}

function generateNextRapatId_(dateString) {
  const sheet = getSheetOrNull_("Rapat");
  const data = bacaSemua_(sheet);
  const prefix = "RPT-"+dateString.replace(/-/g,"")+"-";
  let max=0;
  for (let i=1; i<data.length; i++) {
    if (data[i][COL.RAPAT.ID] && data[i][COL.RAPAT.ID].toString().indexOf(prefix)===0) {
      let seq=parseInt(data[i][COL.RAPAT.ID].toString().substring(prefix.length),10);
      if(seq>max) max=seq;
    }
  }
  return prefix+String(max+1).padStart(3,'0');
}

// ==========================================
// 5. GENERATE BERKAS & EMAIL
// ==========================================
function getListRapatGenerate_() {
  const sheet = getSheetOrNull_("Rapat");
  if (!sheet) return [];
  const data = bacaSemua_(sheet);
  let list = [];
  for (let i=1;i<data.length;i++) {
    if (!data[i][COL.RAPAT.ID] || data[i][COL.RAPAT.ID].toString().trim() === "") continue;
    let tgl=(parseDateLoose_(data[i][COL.RAPAT.TANGGAL]) || new Date(NaN));
    let ps=data[i][COL.RAPAT.PESERTA_NAMA]?data[i][COL.RAPAT.PESERTA_NAMA].toString():"";
    list.push({
      id:data[i][COL.RAPAT.ID], nama:data[i][COL.RAPAT.NAMA],
      waktu:isNaN(tgl.getTime())?data[i][COL.RAPAT.TANGGAL].toString():Utilities.formatDate(tgl,Session.getScriptTimeZone(),"dd MMM yyyy, HH:mm"),
      _tglSort:isNaN(tgl.getTime())?0:tgl.getTime(),
      pengundang:data[i][COL.RAPAT.PENGUNDANG]?data[i][COL.RAPAT.PENGUNDANG].toString():'-',
      emailPengundang:data[i][COL.RAPAT.EMAIL_PENGUNDANG]?data[i][COL.RAPAT.EMAIL_PENGUNDANG].toString():'', // KOLOM U (index 20) - EMAIL PENGUNDANG
      //emailPengundang:data[i][COL.RAPAT.PESERTA_EMAIL]?data[i][COL.RAPAT.PESERTA_EMAIL].toString().split('|')[0].trim():'',
      jumlahPeserta:ps?ps.split("|").filter(s=>s.trim()!=="").length:0,
      emailPeserta:data[i][COL.RAPAT.PESERTA_EMAIL]?data[i][COL.RAPAT.PESERTA_EMAIL].toString():'',
      url_lengkap:data[i][COL.RAPAT.URL_LENGKAP]||"", 
      url_hadir:data[i][COL.RAPAT.URL_HADIR]||"",
      berkasLain:parseBerkasLain_(data[i][COL.RAPAT.BERKAS_LAIN]),
      nomorSurat:data[i][COL.RAPAT.NOMOR_SURAT]?data[i][COL.RAPAT.NOMOR_SURAT].toString():'-',
      statusEmail:data[i][COL.RAPAT.STATUS_EMAIL]?data[i][COL.RAPAT.STATUS_EMAIL].toString():"Belum Dikirim" // P (15)
    });
  }
  list.sort((a,b)=>b._tglSort-a._tglSort);
  list.forEach(item=>delete item._tglSort);
  return list;
}

function kirimBerkasEmail_(idRapat, emailTarget) {
  try {
    const sheet = getSheetOrNull_("Rapat");
    const data = sheet.getDataRange().getValues();
    let rowIdx=-1, rowData=null;
    for (let i=1;i<data.length;i++) {
      if (data[i][COL.RAPAT.ID]&&data[i][COL.RAPAT.ID].toString()===idRapat.toString()) { rowIdx=i+1; rowData=data[i]; break; }
    }
    if (!rowData) throw new Error("Data rapat tidak ditemukan.");
    const namaRapat=rowData[COL.RAPAT.NAMA]?rowData[COL.RAPAT.NAMA].toString():'';
    const lokasi=rowData[COL.RAPAT.LOKASI]?rowData[COL.RAPAT.LOKASI].toString():'-';
    const pengundang=rowData[COL.RAPAT.PENGUNDANG]?rowData[COL.RAPAT.PENGUNDANG].toString():'-';
    const tanggal=parseDateLoose_(rowData[COL.RAPAT.TANGGAL])?Utilities.formatDate(parseDateLoose_(rowData[COL.RAPAT.TANGGAL]), Session.getScriptTimeZone(), "dd MMM yyyy, HH:mm"):'-';
    const urlL=rowData[COL.RAPAT.URL_LENGKAP]?rowData[COL.RAPAT.URL_LENGKAP].toString():'';
    const urlH=rowData[COL.RAPAT.URL_HADIR]?rowData[COL.RAPAT.URL_HADIR].toString():'';
    if (!urlL&&!urlH) throw new Error("Berkas belum digenerate. Generate terlebih dahulu.");
    if (!emailTarget||!emailTarget.includes('@')) throw new Error("Email tujuan tidak valid.");
    [urlL, urlH].forEach(function (u) { grantViewerByUrl_(u, emailTarget); });
    
    const bodyHtml = emailTema_({
      kategori: 'Rapat', judul: 'Berkas rapat tersedia',
      introHtml: 'Yth. Bapak/Ibu, berikut berkas kegiatan rapat <b style="color:#1a202c;">' + escapeHtml_(namaRapat) + '</b>.',
      detail: [['Tanggal & jam', tanggal], ['Tempat', lokasi], ['Pengundang', pengundang]],
      tombol: [urlL ? { teks: 'Berkas lengkap', url: urlL } : null, urlH ? { teks: 'Daftar hadir', url: urlH, sekunder: true } : null].filter(Boolean),
      catatan: 'Silakan unduh atau buka tautan di atas.'
    });
    const plainText = `Berkas Rapat: ${namaRapat}\n\nTanggal: ${tanggal}\nTempat: ${lokasi}\nPengundang: ${pengundang}\n\nLink:\n${urlL ? 'Berkas Lengkap: '+urlL+'\n' : ''}${urlH ? 'Daftar Hadir: '+urlH : ''}\n\nSIMRAPAT`;

    GmailApp.sendEmail(emailTarget, brandTeks_("[SIMRAPAT] Berkas Rapat: "+namaRapat), brandTeks_(plainText), {
      htmlBody: bodyHtml,
      name: getKontak_().sender
    });
    
    updateCellById_('Rapat', idRapat, COL.RAPAT.STATUS_EMAIL + 1, "Terkirim ke: "+emailTarget+" ("+ Utilities.formatDate(new Date(),Session.getScriptTimeZone(),"dd/MM/yyyy HH:mm")+")");
    return { success:true, message:"Berkas berhasil dikirim ke "+emailTarget };
  } catch (e) { logError_('kirimBerkasEmail', e); return { success: false, message: e.message }; }
}

// ==========================================
// 6. KALENDER
// ==========================================
function getRapatForKalender_() {
  const sheet = getSheetOrNull_("Rapat");
  if (!sheet) return [];
  const data = bacaSemua_(sheet);
  const list=[];
  let calIdDef=''; try { calIdDef=CalendarApp.getDefaultCalendar().getId(); } catch(ec) {}
  const hariArr=['Minggu','Senin','Selasa','Rabu','Kamis','Jumat','Sabtu'];
  for (let i=1;i<data.length;i++) {
    const row=data[i];
    if (!row[COL.RAPAT.ID] || row[COL.RAPAT.ID].toString().trim() === "") continue;
    if (row[COL.RAPAT.STATUS]&&row[COL.RAPAT.STATUS].toString().toLowerCase()==='batal') continue;
    let tgl=(parseDateLoose_(row[COL.RAPAT.TANGGAL]) || new Date(NaN));
    let wkt=isNaN(tgl.getTime())?row[COL.RAPAT.TANGGAL].toString():Utilities.formatDate(tgl,Session.getScriptTimeZone(),"dd MMM yyyy, HH:mm");
    let hariJam='-';
    if (!isNaN(tgl.getTime())) {
      let jam=Utilities.formatDate(tgl,Session.getScriptTimeZone(),"HH:mm");
      hariJam=hariArr[tgl.getDay()]+", "+wkt.split(",")[0]+" | "+jam+" - "+jamAkhirRapat_(tgl, durasiRapat_(row[COL.RAPAT.DURASI]))+" WIB";
    }
    let ps=row[COL.RAPAT.PESERTA_NAMA]?row[COL.RAPAT.PESERTA_NAMA].toString():'-';
    list.push({
      id:row[COL.RAPAT.ID].toString(), nama:row[COL.RAPAT.NAMA]?row[COL.RAPAT.NAMA].toString():'',
      tanggal:wkt, hariJam:hariJam,
      tempatRapat:row[COL.RAPAT.LOKASI]?row[COL.RAPAT.LOKASI].toString():'-',
      jumlahPeserta:ps!=='-'?ps.split("|").filter(s=>s.trim()!=="").length:0,
      _tglSort:isNaN(tgl.getTime())?0:tgl.getTime(),
      pengundang:row[COL.RAPAT.PENGUNDANG]?row[COL.RAPAT.PENGUNDANG].toString():'-',
      statusPengingat:row[COL.RAPAT.STATUS_PENGINGAT]?row[COL.RAPAT.STATUS_PENGINGAT].toString():'Belum', // O (14)
      eventId:row[COL.RAPAT.EVENT_ID]?row[COL.RAPAT.EVENT_ID].toString():'', rowIndex:i+1, // N (13)
      eventUrl:row[COL.RAPAT.EVENT_ID]?urlEventKalender_(row[COL.RAPAT.EVENT_ID], calIdDef):'',
      statusH1:row[COL.RAPAT.PENGINGAT_H1]?row[COL.RAPAT.PENGINGAT_H1].toString():''
    });
  }
  list.sort((a,b)=>b._tglSort-a._tglSort);
  list.forEach(item=>delete item._tglSort);
  return list;
}

function kirimPengingatKalender_(idRapat) {
  try {
    const sheet=getSheetOrNull_("Rapat");
    const data=sheet.getDataRange().getValues();
    let rowIdx=-1,rowData=null;
    for (let i=1;i<data.length;i++) {
      if (data[i][COL.RAPAT.ID]&&data[i][COL.RAPAT.ID].toString()===idRapat.toString()) { rowIdx=i+1; rowData=data[i]; break; }
    }
    if (!rowData) throw new Error("Data rapat tidak ditemukan.");
    if (rowData[COL.RAPAT.STATUS_PENGINGAT]&&rowData[COL.RAPAT.STATUS_PENGINGAT].toString().toLowerCase()==='terkirim') throw new Error("Undangan kalender sudah dikirim."); // O (14)
    const namaRapat=rowData[COL.RAPAT.NAMA].toString();
    const lokasi=rowData[COL.RAPAT.LOKASI]?rowData[COL.RAPAT.LOKASI].toString():'';
    const pengundang=rowData[COL.RAPAT.PENGUNDANG]?rowData[COL.RAPAT.PENGUNDANG].toString():'';
    const emailStr=rowData[COL.RAPAT.PESERTA_EMAIL]?rowData[COL.RAPAT.PESERTA_EMAIL].toString():'';
    const namaStr=rowData[COL.RAPAT.PESERTA_NAMA]?rowData[COL.RAPAT.PESERTA_NAMA].toString():'';
    let start=(parseDateLoose_(rowData[COL.RAPAT.TANGGAL]) || new Date(NaN));
    if (isNaN(start.getTime())) throw new Error("Format tanggal tidak valid.");
    const end=new Date(start.getTime()+durasiRapat_(rowData[COL.RAPAT.DURASI])*60000);   // durasi dari data rapat (bawaan 60 menit)
    const emails=emailStr.split('|').map(e=>e.trim()).filter(e=>e.includes('@'));
    if (emails.length===0) throw new Error("Tidak ada email peserta valid.");
    const desc=`Agenda: ${namaRapat}\nPengundang: ${pengundang}\nLokasi: ${lokasi}\nPeserta:\n${namaStr}`;
    const cal=CalendarApp.getDefaultCalendar();
    const event=cal.createEvent(namaRapat,start,end,{description:desc,location:lokasi,guests:emails.join(','),sendInvites:true});
    event.addEmailReminder(1440); event.addEmailReminder(60);
    
    sheet.getRange(rowIdx,14).setValue(event.getId()); // N
    sheet.getRange(rowIdx,15).setValue('Terkirim'); // O
    return { success:true, message:'Undangan kalender terkirim ke '+emails.length+' peserta.',
             eventUrl:urlEventKalender_(event.getId(), cal.getId()) };
  } catch(e) {
    logError_('kirimPengingatKalender', e);
    try {
      const sh=getSheetOrNull_("Rapat");
      const d=sh.getDataRange().getValues();
      for(let i=1;i<d.length;i++){if(d[i][0]&&d[i][0].toString()===idRapat){sh.getRange(i+1,15).setValue('Gagal: '+e.message);break;}}
    }catch(ex){}
    return { success:false, message:e.message };
  }
}

// ==========================================
// 7. LAPORAN
// ==========================================
function getLaporanData_(filterBulan, filterTahun) {
  try {
    const sheet=getSheetOrNull_("Rapat");
    if (!sheet) throw new Error("Sheet 'Rapat' tidak ditemukan.");
    const data=sheet.getDataRange().getValues();
    let list=[];
    for (let i=1;i<data.length;i++) {
      if (!data[i][COL.RAPAT.ID] || data[i][COL.RAPAT.ID].toString().trim() === "") continue;
      let tgl=(parseDateLoose_(data[i][COL.RAPAT.TANGGAL]) || new Date(NaN));
      if (isNaN(tgl.getTime())) continue;
      if (filterBulan&&filterBulan!=="0"&&parseInt(filterBulan)!==tgl.getMonth()+1) continue;
      if (filterTahun&&filterTahun!=="0"&&parseInt(filterTahun)!==tgl.getFullYear()) continue;
      let ps=data[i][COL.RAPAT.PESERTA_NAMA]?data[i][COL.RAPAT.PESERTA_NAMA].toString():"";
      list.push({
        id:data[i][COL.RAPAT.ID].toString(), nama:data[i][COL.RAPAT.NAMA]?data[i][COL.RAPAT.NAMA].toString():'',
        waktu:Utilities.formatDate(tgl,Session.getScriptTimeZone(),"dd MMM yyyy, HH:mm"),
        _ts:tgl.getTime(),
        durasi:durasiRapat_(data[i][COL.RAPAT.DURASI]),
        tipe:data[i][COL.RAPAT.TIPE]?data[i][COL.RAPAT.TIPE].toString():'-', lokasi:data[i][COL.RAPAT.LOKASI]?data[i][COL.RAPAT.LOKASI].toString():'-',
        pengundang:data[i][COL.RAPAT.PENGUNDANG]?data[i][COL.RAPAT.PENGUNDANG].toString():'-',
        jumlahPeserta:ps?ps.split("|").filter(s=>s.trim()!=="").length:0,
        status:data[i][COL.RAPAT.STATUS]?data[i][COL.RAPAT.STATUS].toString():'Direncanakan',
        nomorSurat:data[i][COL.RAPAT.NOMOR_SURAT]?data[i][COL.RAPAT.NOMOR_SURAT].toString():'-' // Q (16) Nomor Surat
      });
    }
    list.sort((a,b)=>b._ts-a._ts);
    list.forEach(item=>delete item._ts);
    return { success:true, data:list };
  } catch (e) { logError_('getLaporanData', e); return { success: false, message: e.message }; }
}

function generateLaporanDocs_(filterBulan, filterTahun) {
  try {
    const settingsRes=getSettings_();
    if (!settingsRes.success) throw new Error("Gagal memuat pengaturan.");
    const settings=settingsRes.data;
    if (!settings.folderId) throw new Error("ID Folder Penyimpanan kosong di Pengaturan.");
    const laporanRes=getLaporanData_(filterBulan,filterTahun);
    if (!laporanRes.success) throw new Error(laporanRes.message);
    const dataLap=laporanRes.data;
    const bulanNama=["","Januari","Februari","Maret","April","Mei","Juni","Juli","Agustus","September","Oktober","November","Desember"];
    const periode=(filterBulan&&filterBulan!=="0")?bulanNama[parseInt(filterBulan)]+" "+(filterTahun||new Date().getFullYear()):"Tahun "+(filterTahun||new Date().getFullYear());
    const folder=DriveApp.getFolderById(settings.folderId);
    const doc=DocumentApp.create("Laporan_Rapat_"+periode.replace(/ /g,"_"));
    const body=doc.getBody();
    body.setMarginTop(72);
    body.setMarginBottom(72);
    body.setMarginLeft(72);
    body.setMarginRight(72);
    let judul=body.appendParagraph("LAPORAN KEGIATAN RAPAT");
    judul.setHeading(DocumentApp.ParagraphHeading.HEADING1);
    judul.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
    body.appendParagraph("Periode: "+periode).setAlignment(DocumentApp.HorizontalAlignment.CENTER);
    body.appendParagraph("");
    body.appendParagraph("RINGKASAN STATISTIK").setHeading(DocumentApp.ParagraphHeading.HEADING2);
    body.appendParagraph("Total Rapat        : "+dataLap.length);
    body.appendParagraph("Rapat Selesai      : "+dataLap.filter(r=>r.status.toLowerCase()==='selesai').length);
    body.appendParagraph("Direncanakan       : "+dataLap.filter(r=>r.status.toLowerCase()==='direncanakan').length);
    body.appendParagraph("Rapat Batal        : "+dataLap.filter(r=>r.status.toLowerCase()==='batal').length);
    body.appendParagraph("");
    body.appendParagraph("REKAPITULASI KEGIATAN RAPAT").setHeading(DocumentApp.ParagraphHeading.HEADING2);
    const tbl=body.appendTable();
    let hRow=tbl.appendTableRow();
    ["No","ID Rapat","Nama Agenda","Tanggal & Jam","Tempat","Pengundang","Peserta","Status"].forEach(h=>{
      let c=hRow.appendTableCell(h);
      c.getChild(0).asParagraph().setAlignment(DocumentApp.HorizontalAlignment.CENTER).editAsText().setBold(true);
    });
    dataLap.forEach((r,idx)=>{
      let row=tbl.appendTableRow();
      [(idx+1).toString(),r.id,r.nama,r.waktu,r.lokasi,r.pengundang,r.jumlahPeserta.toString(),r.status]
        .forEach(v=>row.appendTableCell(v||'-'));
    });
    body.appendParagraph("");
    body.appendParagraph("Digenerate otomatis oleh "+namaApp_()+" pada "+
      Utilities.formatDate(new Date(),Session.getScriptTimeZone(),"dd MMM yyyy, HH:mm")+" WIB.");
    doc.saveAndClose();
    const f=DriveApp.getFileById(doc.getId());
    f.moveTo(folder);
    applySharing_(f);
    return { success:true, message:"Laporan berhasil dibuat!", url:f.getUrl() };
  } catch (e) { logError_('generateLaporanDocs', e); return { success: false, message: e.message }; }
}

// ==========================================
// 8. NOTULEN
// ==========================================
function simpanNotulen_(data) {
  try {
    let sheet=getSheetOrNull_("Notulen");
    if (!sheet) {
      sheet=getSpreadsheet_().insertSheet("Notulen");
      sheet.appendRow(["ID Notulen","ID Rapat","Judul Rapat","Tanggal Rapat","Isi Notulen","Dibuat Oleh","Timestamp","Status","Keyword"]);
    }
    const ts=Utilities.formatDate(new Date(),Session.getScriptTimeZone(),"yyyy-MM-dd HH:mm:ss");
    if (data.idNotulen) {
      const all=sheet.getDataRange().getValues();
      for (let i=1;i<all.length;i++) {
        if (all[i][COL.NOTULEN.ID]&&all[i][COL.NOTULEN.ID].toString()===data.idNotulen) {
          sheet.getRange(i+1,5).setValue(data.isiNotulen);
          sheet.getRange(i+1,7).setValue(ts);
          sheet.getRange(i+1,8).setValue(data.status||'Final');
          sheet.getRange(i+1,9).setValue(data.keyword||'');
          return { success:true, message:"Notulen diperbarui.", id:data.idNotulen };
        }
      }
    }
    const all=sheet.getDataRange().getValues();
    const prefix="NTL-"; let max=0;
    for (let i=1;i<all.length;i++) {
      if (all[i][COL.NOTULEN.ID]&&all[i][COL.NOTULEN.ID].toString().indexOf(prefix)===0) {
        let s=parseInt(all[i][COL.NOTULEN.ID].toString().substring(prefix.length),10);
        if(s>max)max=s;
      }
    }
    const autoId=prefix+String(max+1).padStart(4,'0');
    sheet.appendRow([autoId,data.idRapat,data.judulRapat,data.tanggalRapat,data.isiNotulen,data.dibuatOleh,ts,data.status||'Final',data.keyword||'']);
    return { success:true, message:"Notulen berhasil disimpan.", id:autoId };
  } catch (e) { logError_('simpanNotulen', e); return { success: false, message: e.message }; }
}

function getListNotulen_() {
  try {
    const sheet=getSheetOrNull_("Notulen");
    if (!sheet) return [];
    const data=sheet.getDataRange().getValues();
    let list=[];
    for (let i=1;i<data.length;i++) {
      if (!data[i][COL.NOTULEN.ID] || data[i][COL.NOTULEN.ID].toString().trim() === "") continue;
      list.push({
        idNotulen:data[i][COL.NOTULEN.ID]?data[i][COL.NOTULEN.ID].toString():'',
        idRapat:data[i][COL.NOTULEN.ID_RAPAT]?data[i][COL.NOTULEN.ID_RAPAT].toString():'',
        judulRapat:data[i][COL.NOTULEN.JUDUL]?data[i][COL.NOTULEN.JUDUL].toString():'',
        tanggalRapat:data[i][COL.NOTULEN.TANGGAL]?data[i][COL.NOTULEN.TANGGAL].toString():'',
        dibuatOleh:data[i][COL.NOTULEN.DIBUAT_OLEH]?data[i][COL.NOTULEN.DIBUAT_OLEH].toString():'',
        timestamp:data[i][COL.NOTULEN.TIMESTAMP]?data[i][COL.NOTULEN.TIMESTAMP].toString():'',
        status:data[i][COL.NOTULEN.STATUS]?data[i][COL.NOTULEN.STATUS].toString():'Final',
        keyword:data[i][COL.NOTULEN.KEYWORD]?data[i][COL.NOTULEN.KEYWORD].toString():'',
        urlDocs: data[i][COL.NOTULEN.URL_DOCS]?data[i][COL.NOTULEN.URL_DOCS].toString():'',
        urlPdf: data[i][COL.NOTULEN.URL_PDF]?data[i][COL.NOTULEN.URL_PDF].toString():'' 
      });
    }
    return list.reverse();
  } catch (e) { logError_('getListNotulen', e); return []; }
}

function hapusNotulen_(idNotulen) {
  try {
    const sheet=getSheetOrNull_("Notulen");
    if (!sheet) throw new Error("Sheet Notulen tidak ditemukan.");
    const data=sheet.getDataRange().getValues();
    for (let i=1;i<data.length;i++) {
      if (data[i][COL.NOTULEN.ID]&&data[i][COL.NOTULEN.ID].toString()===idNotulen.toString()) {
        const uDocs = data[i][COL.NOTULEN.URL_DOCS], uPdf = data[i][COL.NOTULEN.URL_PDF];
        sheet.deleteRow(i+1);
        trashDriveFileByUrl_(uDocs, ''); trashDriveFileByUrl_(uPdf, '');
        return {success:true,message:"Notulen dihapus."};
      }
    }
    return { success:false, message:"Notulen tidak ditemukan." };
  } catch (e) { logError_('hapusNotulen', e); return { success: false, message: e.message }; }
}

function generateCetakNotulen_(idNotulen, format) {
  return cetakNotulenInti_(idNotulen, format, false);
}

function cetakNotulenInti_(idNotulen, format, forcePlain) {
  try {
    const sheet = getSheetOrNull_("Notulen");
    const data = sheet.getDataRange().getValues();
    let r = null;
    let rowIdx = -1;
    for (let i=1; i<data.length; i++) {
      if (data[i][COL.NOTULEN.ID] && data[i][COL.NOTULEN.ID].toString() === idNotulen) {
        r = { idNotulen: data[i][COL.NOTULEN.ID], idRapat: data[i][COL.NOTULEN.ID_RAPAT], judulRapat: data[i][COL.NOTULEN.JUDUL], tanggalRapat: data[i][COL.NOTULEN.TANGGAL], isiNotulen: data[i][COL.NOTULEN.ISI], keyword: data[i][COL.NOTULEN.KEYWORD] };
        rowIdx = i + 1;
        break;
      }
    }
    if (!r) throw new Error("Data notulen tidak ditemukan.");

    const settingsRes = getSettings_();
    if (!settingsRes.success) throw new Error("Gagal memuat pengaturan sistem.");
    const settings = settingsRes.data;
    if (!settings.folderNotulen) throw new Error("ID Folder Penyimpanan Notulen belum diatur di Pengaturan!");
    if (!settings.templateNotulen) throw new Error("ID Template Notulen belum diatur di Pengaturan Sistem!");

    const folder = DriveApp.getFolderById(settings.folderNotulen);
    let nomorRapat = '', tglRapat = r.tanggalRapat;
    try {
      const shR = getSheetOrNull_("Rapat"), dR = shR ? shR.getDataRange().getValues() : [];
      for (let q = 1; q < dR.length; q++) if (String(dR[q][COL.RAPAT.ID]) === String(r.idRapat)) { nomorRapat = dR[q][COL.RAPAT.NOMOR_SURAT]; if (dR[q][COL.RAPAT.TANGGAL]) tglRapat = dR[q][COL.RAPAT.TANGGAL]; break; }
    } catch (eR) { logError_('namaNotulen', eR); }
    const fileName = namaBerkasRapat_(tglRapat, nomorRapat, r.judulRapat, "Notulen");
    const newDocFile = DriveApp.getFileById(settings.templateNotulen).makeCopy(fileName, folder);
    const doc = DocumentApp.openById(newDocFile.getId());
    const body = doc.getBody();
    let plainText = r.isiNotulen
      .replace(/<br\s*\/?>/gi, '\n')
      .replace(/<\/p>/gi, '\n\n')
      .replace(/<li>/gi, '• ')
      .replace(/<\/li>/gi, '\n')
      .replace(/<[^>]+>/g, '');
    safeReplaceText_(body, "{{JUDUL_RAPAT}}", r.judulRapat);
    safeReplaceText_(body, "{{ID_RAPAT}}", r.idRapat);
    safeReplaceText_(body, "{{TANGGAL_RAPAT}}", r.tanggalRapat.toString());
    safeReplaceText_(body, "{{KATA_KUNCI}}", r.keyword || "-");
    let isiSudahDisisip = false;
    if (!forcePlain && getNotulenFormat_() === 'BERFORMAT') {
      try { isiSudahDisisip = sisipkanHtmlNotulen_(body, "{{ISI_NOTULEN}}", r.isiNotulen); }
      catch (fmtErr) {
        logError_('sisipkanHtmlNotulen', fmtErr);
        try { newDocFile.setTrashed(true); } catch (x) {}          // buang salinan yang mungkin setengah jadi
        return cetakNotulenInti_(idNotulen, format, true);          // ulangi dari template dengan jalur teks polos
      }
    }
    if (!isiSudahDisisip) safeReplaceText_(body, "{{ISI_NOTULEN}}", plainText);

    doc.saveAndClose();
    jedaJikaPdf_(4000, format === 'pdf');

    let finalUrl = newDocFile.getUrl();
    let msg = "Dokumen Notulen (Docs) berhasil dibuat!";

    function setView(fileObj){ try{ applySharing_(fileObj); }catch(e){} }

    if (format === 'pdf') {
      const pdfBlob = newDocFile.getAs('application/pdf');
      const pdfFile = folder.createFile(pdfBlob).setName(fileName + ".pdf");
      setView(pdfFile);
      newDocFile.setTrashed(true);
      finalUrl = pdfFile.getUrl();
      msg = "Dokumen Notulen (PDF) berhasil dibuat!";
      updateCellById_('Notulen', idNotulen, COL.NOTULEN.URL_PDF + 1, finalUrl);
    } else {
      setView(newDocFile);
      updateCellById_('Notulen', idNotulen, COL.NOTULEN.URL_DOCS + 1, finalUrl);
    }

    return { success: true, message: msg, url: finalUrl };
  } catch (e) { logError_('generateCetakNotulen', e); return { success: false, message: e.message }; }
}

// ==========================================
// 9. SETTINGS (PERBAIKAN SURAT TUGAS)
// ==========================================
function getSettings_() {
  const cached = getCache_('cache_settings');
  if (cached) return { success: true, data: cached };
  try {
    const sheet=getSheetOrNull_("Settings");
    if (!sheet) throw new Error("Sheet Settings belum ada!");
    const data=sheet.getDataRange().getValues();
    let s = {
      folderId: "", templateLengkap: "", templateHadir: "", templateNotulen: "", folderNotulen: "",
      stTmpl1: "", stTmpl5: "", stTmplMassal: "",
      stTmpl1_EN: "", stTmpl5_EN: "", stTmplMassal_EN: "",
      stFolderFlyer: "", stFolderGen: "", stFolderBukti: "",
      stpTmplID: "", stpTmplEN: "", stpFolderGen: "",
      berbagi: "", berbagiTambahan: "", otomasiRaw: "", jedaDokumen: "", notulenFormat: "",
      landingRaw: "", kontakWa: "", kontakEmail: "", namaPengirim: "", logoUrl: "", ttdLebarCm: "", ttdTinggiCm: "", templateKustomRaw: "", nomorIcmbKode: "", ruangBuka: "", ruangTutup: "", ruangHari: "",
      loginJudul: "", loginTagline: "", loginSambutan: "", loginLogo: "", daftarAktif: "", loginKeterangan: "", headerTeks: "", footerTeks: "",
      emailHeader: "", emailFooter: "", emailWarna: "", emailLogo: "", menuLabelRaw: "", menuLabelSembunyi: ""
    };
    for (let i = 0; i < data.length; i++) {
      let k = data[i][0] ? data[i][0].toString().trim() : "";
      let v = data[i][1] ? data[i][1].toString().trim() : "";
      if (k === "Folder_Berkas_ID") s.folderId = v;
      if (k === "Template_Lengkap_ID") s.templateLengkap = v;
      if (k === "Template_Hadir_ID") s.templateHadir = v;
      if (k === "Template_Notulen_ID") s.templateNotulen = v;
      if (k === "Folder_Notulen_ID") s.folderNotulen = v;
      if (k === "ST_Template_1_ID") s.stTmpl1 = v;
      if (k === "ST_Template_5_ID") s.stTmpl5 = v;
      if (k === "ST_Template_Massal_ID") s.stTmplMassal = v;
      if (k === "ST_Template_1_EN_ID") s.stTmpl1_EN = v;
      if (k === "ST_Template_5_EN_ID") s.stTmpl5_EN = v;
      if (k === "ST_Template_Massal_EN_ID") s.stTmplMassal_EN = v;
      if (k === "ST_Folder_Flyer_ID") s.stFolderFlyer = v;
      if (k === "ST_Folder_Generate_ID") s.stFolderGen = v;
      if (k === "ST_Folder_Bukti_ID") s.stFolderBukti = v;
      if (k === "STP_Template_ID_ID") s.stpTmplID = v;
      if (k === "STP_Template_EN_ID") s.stpTmplEN = v;
      if (k === "STP_Folder_Generate_ID") s.stpFolderGen = v;
      if (k === "Berbagi_Dokumen") s.berbagi = v;
      if (k === "Berbagi_Email_Tambahan") s.berbagiTambahan = v;
      if (k === "Landing_Config") s.landingRaw = v;
      if (k === "Kontak_WA") s.kontakWa = v;
      if (k === "Otomasi_Config") s.otomasiRaw = v;
      if (k === "Jeda_Dokumen_Ms") s.jedaDokumen = v;
      if (k === "Menu_Label") s.menuLabelRaw = v;
      if (k === "Menu_Label_Sembunyi") s.menuLabelSembunyi = v;
      if (k === "TTD_Lebar_Cm") s.ttdLebarCm = v;
      if (k === "TTD_Tinggi_Cm") s.ttdTinggiCm = v;
      if (k === "Notulen_Format") s.notulenFormat = v;
      if (k === "Kontak_Email") s.kontakEmail = v;
      if (k === "Nama_Pengirim") s.namaPengirim = v;
      if (k === "Logo_URL") s.logoUrl = v;
      if (k === "Template_Berkas_Kustom") s.templateKustomRaw = v;
      if (k === "Nomor_ICMB_Kode") s.nomorIcmbKode = v;
      if (k === "Ruang_Jam_Buka") s.ruangBuka = v;
      if (k === "Ruang_Jam_Tutup") s.ruangTutup = v;
      if (k === "Ruang_Hari_Aktif") s.ruangHari = v;
      if (k === "Login_Judul") s.loginJudul = v;
      if (k === "Login_Tagline") s.loginTagline = v;
      if (k === "Login_Sambutan") s.loginSambutan = v;
      if (k === "Login_Logo_URL") s.loginLogo = v;
      if (k === "Daftar_Aktif") s.daftarAktif = v;
      if (k === "Login_Keterangan") s.loginKeterangan = v;
      if (k === "Header_Teks") s.headerTeks = v;
      if (k === "Footer_Teks") s.footerTeks = v;
      if (k === "Email_Header_Teks") s.emailHeader = v;
      if (k === "Email_Footer_Teks") s.emailFooter = v;
      if (k === "Email_Warna") s.emailWarna = v;
      if (k === "Email_Logo_Tampil") s.emailLogo = v;
    }
    setCache_('cache_settings', s);
    return { success: true, data: s };
  } catch (e) { logError_('getSettings', e); return { success: false, message: e.message }; }
}

function saveSettings_(formData) {
  try {
    const sheet=getSheetOrNull_("Settings");
    if (!sheet) throw new Error("Sheet 'Settings' tidak ditemukan.");
    const keys=[
      {key:"Folder_Berkas_ID", value:formData.folderId},
      {key:"Template_Lengkap_ID", value:formData.templateLengkap},
      {key:"Template_Hadir_ID", value:formData.templateHadir},
      {key:"Template_Notulen_ID", value:formData.templateNotulen},
      {key:"Folder_Notulen_ID", value:formData.folderNotulen},
      
      // Kunci Surat Tugas
      {key:"ST_Template_1_ID", value:formData.stTmpl1},
      {key:"ST_Template_5_ID", value:formData.stTmpl5},
      {key:"ST_Template_Massal_ID", value:formData.stTmplMassal},
      {key: "ST_Template_1_EN_ID", value: formData.stTmpl1_EN},
      {key: "ST_Template_5_EN_ID", value: formData.stTmpl5_EN},
      {key: "ST_Template_Massal_EN_ID", value: formData.stTmplMassal_EN},
      {key:"ST_Folder_Flyer_ID", value:formData.stFolderFlyer},
      {key:"ST_Folder_Generate_ID", value:formData.stFolderGen},
      {key:"ST_Folder_Bukti_ID", value:formData.stFolderBukti},

        // ===== TAMBAHKAN INI =====
  {key:"STP_Template_ID_ID", value:formData.stpTmplID},
  {key:"STP_Template_EN_ID", value:formData.stpTmplEN},
  {key:"STP_Folder_Generate_ID", value:formData.stpFolderGen},
  {key:"Berbagi_Dokumen", value:(String(formData.berbagi||"").toUpperCase()==="TERBATAS" ? "TERBATAS" : "LINK")},
  {key:"Berbagi_Email_Tambahan", value:String(formData.berbagiTambahan||"").trim()},
  {key:"Kontak_WA", value:String(formData.kontakWa||"").replace(/[^0-9]/g,"")},
  {key:"Kontak_Email", value:String(formData.kontakEmail||"").trim()},
  {key:"Nama_Pengirim", value:String(formData.namaPengirim||"").trim()},
  {key:"Logo_URL", value:String(formData.logoUrl||"").trim()},
  {key:"Template_Berkas_Kustom", value:JSON.stringify(normTemplateKustom_(formData.templateKustom))},
  {key:"Nomor_ICMB_Kode", value:String(formData.nomorIcmbKode||"").trim().replace(/[^A-Za-z0-9\/_.-]/g,"").slice(0,60)},
  {key:"Jeda_Dokumen_Ms", value:String(formData.jedaDokumen||"").replace(/[^0-9]/g,"")},
  {key:"Menu_Label", value:JSON.stringify(normMenuLabel_(formData.menuLabel, menuLabelParse_(lamaMenuLabel_(sheet))))},
  {key:"Menu_Label_Sembunyi", value:(String(formData.menuLabelSembunyi||"").toUpperCase()==="TIDAK" ? "TIDAK" : "YA")},
  {key:"TTD_Lebar_Cm", value:String(formData.ttdLebarCm||"").replace(",",".").replace(/[^0-9.]/g,"").slice(0,5)},
  {key:"TTD_Tinggi_Cm", value:String(formData.ttdTinggiCm||"").replace(",",".").replace(/[^0-9.]/g,"").slice(0,5)},
  {key:"Notulen_Format", value:(String(formData.notulenFormat||"").toUpperCase()==="BERFORMAT" ? "BERFORMAT" : "POLOS")},
  {key:"Login_Judul", value:String(formData.loginJudul||"").replace(/[<>]/g,"").trim().slice(0,40)},
  {key:"Login_Tagline", value:String(formData.loginTagline||"").replace(/[<>]/g,"").trim().slice(0,80)},
  {key:"Login_Sambutan", value:String(formData.loginSambutan||"").replace(/[<>]/g,"").trim().slice(0,300)},
  {key:"Login_Logo_URL", value:urlLogoAman_(formData.loginLogo)},
  {key:"Daftar_Aktif", value:(String(formData.daftarAktif||"").toUpperCase()==="TIDAK" ? "TIDAK" : "YA")},
  {key:"Login_Keterangan", value:String(formData.loginKeterangan||"").replace(/[<>]/g,"").trim().slice(0,300)},
  {key:"Header_Teks", value:String(formData.headerTeks||"").replace(/[<>]/g,"").trim().slice(0,200)},
  {key:"Footer_Teks", value:String(formData.footerTeks||"").replace(/[<>]/g,"").trim().slice(0,200)},
  {key:"Email_Header_Teks", value:String(formData.emailHeader||"").replace(/[<>]/g,"").trim().slice(0,120)},
  {key:"Email_Footer_Teks", value:String(formData.emailFooter||"").replace(/[<>]/g,"").trim().slice(0,200)},
  {key:"Email_Warna", value:(String(formData.emailWarna||"").trim() ? emailWarna_(formData.emailWarna) : "")},
  {key:"Email_Logo_Tampil", value:(String(formData.emailLogo||"").toUpperCase()==="TIDAK" ? "TIDAK" : "YA")},

    ];
    if (formData.landing !== undefined && formData.landing !== null) keys.push({key:"Landing_Config", value:JSON.stringify(normLanding_(formData.landing))});
    let data=sheet.getLastRow()>0?sheet.getDataRange().getValues():[];
    keys.forEach(s=>{
      let found=false;
      for(let i=0;i<data.length;i++){
        if(data[i][0]===s.key){
          sheet.getRange(i+1,2).setValue(s.value||"");
          found=true;
          break;
        }
      }
      if(!found) sheet.appendRow([s.key, s.value||"", "Otomatis"]);
    });
    clearCache_('cache_settings');
    return { success:true, message:"Konfigurasi berhasil disimpan!" };
  } catch (e) { logError_('saveSettings', e); return { success: false, message: e.message }; }
}



// ==========================================
// RUANG: master ruang, pemesanan ruang, ketersediaan, jadwal, kalender, laporan penggunaan
// Rapat terhubung ke ruang lewat kecocokan nama lokasi (nama / kode / alias ruang); tidak ada kolom baru di sheet Rapat.
// ==========================================
const RG_SHEET_ = 'Ruang', PR_SHEET_ = 'Pemesanan_Ruang';
const RG_HEAD_ = ['Kode', 'Nama Ruang', 'Gedung / Lantai', 'Kapasitas', 'Fasilitas', 'Status', 'Alias Nama', 'Keterangan'];
const PR_HEAD_ = ['ID', 'Ruang (Kode)', 'Tanggal', 'Jam Mulai', 'Jam Selesai', 'Keperluan', 'Pemesan', 'Email Pemesan', 'Jumlah Peserta', 'Status', 'Alasan Batal', 'Dibuat Oleh', 'Waktu Dibuat', 'Diperbarui'];

function sheetBerjudul_(nama, head, kolomTeks) {
  let sh = getSheetOrNull_(nama);
  if (sh) return sh;
  const ss = getSpreadsheet_();
  sh = ss.getSheetByName(nama) || ss.insertSheet(nama);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  kolomTeks.forEach(function (c) { try { sh.getRange(2, c, Math.max(sh.getMaxRows() - 1, 1), 1).setNumberFormat('@'); } catch (e) {} });
  EXEC_SHEETS_[nama] = sh;
  return sh;
}
function sheetRuang_() { return sheetBerjudul_(RG_SHEET_, RG_HEAD_, [1, 2, 3, 5, 6, 7, 8]); }
function sheetPemesanan_() { return sheetBerjudul_(PR_SHEET_, PR_HEAD_, [1, 2, 3, 4, 5, 6, 7, 8, 10, 11, 12, 13, 14]); }

function bacaRuang_() {
  const sh = getSheetOrNull_(RG_SHEET_);
  if (!sh || sh.getLastRow() < 2) return [];
  const out = [];
  sh.getDataRange().getValues().slice(1).forEach(function (r) {
    const kode = String(r[COL.RG.KODE] || '').trim();
    if (!kode) return;
    out.push({ kode: kode, nama: String(r[COL.RG.NAMA] || '').trim(), gedung: String(r[COL.RG.GEDUNG] || ''), kapasitas: Number(r[COL.RG.KAP]) || 0,
      fasilitas: String(r[COL.RG.FAS] || ''), status: String(r[COL.RG.STATUS] || 'Aktif') === 'Nonaktif' ? 'Nonaktif' : 'Aktif',
      alias: String(r[COL.RG.ALIAS] || '').split(',').map(function (x) { return x.trim(); }).filter(Boolean), ket: String(r[COL.RG.KET] || '') });
  });
  return out;
}
function kunciRuang_(s) { return normLokasi_(s, 'offline'); }
// peta kunci nama/kode/alias -> kode ruang
function petaRuang_(rooms) {
  const m = {};
  rooms.forEach(function (r) {
    [r.kode, r.nama].concat(r.alias).forEach(function (x) { const k = kunciRuang_(x); if (k && !m[k]) m[k] = r.kode; });
  });
  return m;
}
function menitKeJam_(m) { if (m >= 1440) return '24:00'; const h = Math.floor(m / 60), mi = m % 60; return (h < 10 ? '0' : '') + h + ':' + (mi < 10 ? '0' : '') + mi; }
function ruangKonfig_() {
  const r = getSettings_(), d = r.success ? r.data : {};
  let buka = normJam_(d.ruangBuka) || '07:00', tutup = normJam_(d.ruangTutup) || '17:00';
  if (jamKeMenit_(buka) >= jamKeMenit_(tutup)) { buka = '07:00'; tutup = '17:00'; }
  let hari = String(d.ruangHari || '1,2,3,4,5').split(',').map(function (x) { return parseInt(x, 10); }).filter(function (n) { return n >= 0 && n <= 6; });
  if (!hari.length) hari = [1, 2, 3, 4, 5];
  return { buka: buka, tutup: tutup, hari: hari, bukaM: jamKeMenit_(buka), tutupM: jamKeMenit_(tutup) };
}
function upsertSettings_(peta) {
  const sheet = getSheetOrNull_('Settings');
  if (!sheet) throw new Error("Sheet 'Settings' tidak ditemukan.");
  const data = sheet.getLastRow() > 0 ? sheet.getDataRange().getValues() : [];
  Object.keys(peta).forEach(function (k) {
    let ada = false;
    for (let i = 0; i < data.length; i++) { if (data[i][0] === k) { sheet.getRange(i + 1, 2).setValue(peta[k]); ada = true; break; } }
    if (!ada) sheet.appendRow([k, peta[k], 'Otomatis']);
  });
  clearCache_('cache_settings');
}
function menitDariDate_(d, tz) { return Number(Utilities.formatDate(d, tz, 'HH')) * 60 + Number(Utilities.formatDate(d, tz, 'mm')); }

// semua kegiatan yang memakai/berpotensi memakai ruang pada rentang tanggal (yyyy-MM-dd, inklusif)
function agendaRuang_(awal, akhir) {
  const tz = Session.getScriptTimeZone(), out = [];
  const peta = petaRuang_(bacaRuang_());
  const shR = getSheetOrNull_('Rapat');
  if (shR && shR.getLastRow() > 1) {
    shR.getDataRange().getValues().slice(1).forEach(function (row) {
      const id = String(row[COL.RAPAT.ID] || '').trim();
      if (!id) return;
      if (String(row[COL.RAPAT.STATUS] || 'Direncanakan').toLowerCase() === 'batal') return;
      const d = parseDateLoose_(row[COL.RAPAT.TANGGAL]);
      if (!d) return;
      const tgl = Utilities.formatDate(d, tz, 'yyyy-MM-dd');
      if (tgl < awal || tgl > akhir) return;
      const m0 = menitDariDate_(d, tz), m1 = Math.min(1440, m0 + durasiRapat_(row[COL.RAPAT.DURASI]));
      const tipe = String(row[COL.RAPAT.TIPE] || ''), lok = String(row[COL.RAPAT.LOKASI] || '');
      const kunci = normLokasi_(lok, tipe), kode = kunci ? (peta[kunci] || '') : '';
      const ps = String(row[COL.RAPAT.PESERTA_NAMA] || '');
      out.push({ sumber: 'rapat', id: id, judul: String(row[COL.RAPAT.NAMA] || ''), ruang: kode, lokasi: lok, tipe: tipe, tanggal: tgl, mulai: menitKeJam_(m0), akhir: menitKeJam_(m1), m0: m0, m1: m1,
        oleh: String(row[COL.RAPAT.PENGUNDANG] || ''), jumlah: ps ? ps.split('|').filter(function (x) { return x.trim(); }).length : 0, tidakTerpetakan: !!kunci && !kode });
    });
  }
  const shP = getSheetOrNull_(PR_SHEET_);
  if (shP && shP.getLastRow() > 1) {
    shP.getDataRange().getValues().slice(1).forEach(function (row) {
      const id = String(row[COL.PR.ID] || '').trim();
      if (!id || String(row[COL.PR.STATUS] || 'Aktif') !== 'Aktif') return;
      const tgl = normDate_(row[COL.PR.TANGGAL]);
      if (!tgl || tgl < awal || tgl > akhir) return;
      const m0 = jamKeMenit_(normJam_(row[COL.PR.MULAI])), m1 = jamKeMenit_(normJam_(row[COL.PR.SELESAI]));
      if (m0 === null || m1 === null) return;
      out.push({ sumber: 'pesan', id: id, judul: String(row[COL.PR.KEPERLUAN] || ''), ruang: String(row[COL.PR.RUANG] || ''), lokasi: '', tipe: '', tanggal: tgl, mulai: menitKeJam_(m0), akhir: menitKeJam_(m1), m0: m0, m1: m1,
        oleh: String(row[COL.PR.PEMESAN] || ''), jumlah: Number(row[COL.PR.JUMLAH]) || 0, tidakTerpetakan: false });
    });
  }
  return out;
}
function irisan_(a0, a1, b0, b1) { return a0 < b1 && b0 < a1; }
function ringkasEv_(e) { return { sumber: e.sumber, id: e.id, judul: e.judul, ruang: e.ruang, tanggal: e.tanggal, mulai: e.mulai, akhir: e.akhir, oleh: e.oleh, jumlah: e.jumlah, tipe: e.tipe, lokasi: e.lokasi }; }

function getRuangAktif_() {
  return bacaRuang_().filter(function (r) { return r.status === 'Aktif'; }).map(function (r) { return { kode: r.kode, nama: r.nama, gedung: r.gedung, kapasitas: r.kapasitas, fasilitas: r.fasilitas, alias: r.alias }; });
}

function getPapanRuang_() {
  try {
    const tz = Session.getScriptTimeZone(), now = nowDate_();
    const tgl = Utilities.formatDate(now, tz, 'yyyy-MM-dd'), mNow = menitDariDate_(now, tz);
    const dow = Number(Utilities.formatDate(now, tz, 'u')) % 7;
    const kf = ruangKonfig_();
    const ev = agendaRuang_(tgl, tgl);
    const ruang = bacaRuang_().filter(function (r) { return r.status === 'Aktif'; }).map(function (r) {
      const list = ev.filter(function (e) { return e.ruang === r.kode; }).sort(function (a, b) { return a.m0 - b.m0; });
      const kini = list.filter(function (e) { return e.m0 <= mNow && mNow < e.m1; })[0] || null;
      const nanti = list.filter(function (e) { return e.m0 > mNow; })[0] || null;
      const tutup = kf.hari.indexOf(dow) === -1 || mNow < kf.bukaM || mNow >= kf.tutupM;
      return { kode: r.kode, nama: r.nama, gedung: r.gedung, kapasitas: r.kapasitas, fasilitas: r.fasilitas,
        status: kini ? 'terisi' : (tutup ? 'tutup' : 'kosong'), kini: kini ? ringkasEv_(kini) : null, nanti: nanti ? ringkasEv_(nanti) : null,
        menitHariIni: list.reduce(function (s, e) { return s + (e.m1 - e.m0); }, 0), jumlahHariIni: list.length };
    });
    return { success: true, tanggal: tgl, jam: menitKeJam_(mNow), konfig: { buka: kf.buka, tutup: kf.tutup, hari: kf.hari }, ruang: ruang };
  } catch (e) { logError_('getPapanRuang', e); return { success: false, message: e.message }; }
}

function cariRuangKosong_(p) {
  try {
    p = p || {};
    const tgl = nsParseTanggal_(p.tanggal);
    if (!tgl) throw new Error('Tanggal tidak valid.');
    const a = jamKeMenit_(normJam_(p.mulai)), b = jamKeMenit_(normJam_(p.selesai));
    if (a === null || b === null) throw new Error('Jam mulai dan selesai wajib diisi (HH:mm).');
    if (b <= a) throw new Error('Jam selesai harus setelah jam mulai.');
    const kap = Math.max(0, parseInt(p.kapasitas, 10) || 0);
    const syarat = String(p.fasilitas || '').toLowerCase().split(',').map(function (x) { return x.trim(); }).filter(Boolean);
    const kf = ruangKonfig_();
    const dow = new Date(tgl.y, tgl.m - 1, tgl.d).getDay();
    const ev = agendaRuang_(tgl.str, tgl.str);
    const tersedia = [], tidak = [];
    bacaRuang_().filter(function (r) { return r.status === 'Aktif'; }).forEach(function (r) {
      const info = { kode: r.kode, nama: r.nama, gedung: r.gedung, kapasitas: r.kapasitas, fasilitas: r.fasilitas };
      if (kap && r.kapasitas && r.kapasitas < kap) { tidak.push({ ruang: info, alasan: 'Kapasitas ' + r.kapasitas + ' < ' + kap }); return; }
      const fl = r.fasilitas.toLowerCase();
      const kurang = syarat.filter(function (s) { return fl.indexOf(s) === -1; });
      if (kurang.length) { tidak.push({ ruang: info, alasan: 'Tidak ada: ' + kurang.join(', ') }); return; }
      const bentrok = ev.filter(function (e) { return e.ruang === r.kode && irisan_(a, b, e.m0, e.m1); });
      if (bentrok.length) { tidak.push({ ruang: info, alasan: 'Terisi: ' + bentrok.slice(0, 2).map(function (e) { return e.judul + ' (' + e.mulai + '-' + e.akhir + ')'; }).join('; ') }); return; }
      tersedia.push(info);
    });
    const luarJam = kf.hari.indexOf(dow) === -1 || a < kf.bukaM || b > kf.tutupM;
    return { success: true, tersedia: tersedia, tidak: tidak, luarJam: luarJam, konfig: { buka: kf.buka, tutup: kf.tutup } };
  } catch (e) { logError_('cariRuangKosong', e); return { success: false, message: e.message }; }
}

function getJadwalHarianRuang_(tanggal) {
  try {
    const t = nsParseTanggal_(tanggal);
    if (!t) throw new Error('Tanggal tidak valid.');
    const kf = ruangKonfig_(), ev = agendaRuang_(t.str, t.str);
    const ruang = bacaRuang_().filter(function (r) { return r.status === 'Aktif'; }).map(function (r) { return { kode: r.kode, nama: r.nama, gedung: r.gedung, kapasitas: r.kapasitas }; });
    const aktif = {}; ruang.forEach(function (r) { aktif[r.kode] = true; });
    return { success: true, tanggal: t.str, hariAktif: kf.hari.indexOf(new Date(t.y, t.m - 1, t.d).getDay()) !== -1, konfig: { buka: kf.buka, tutup: kf.tutup, bukaM: kf.bukaM, tutupM: kf.tutupM }, ruang: ruang,
      agenda: ev.filter(function (e) { return aktif[e.ruang]; }).map(ringkasEv_),
      lain: ev.filter(function (e) { return e.sumber === 'rapat' && !aktif[e.ruang]; }).map(ringkasEv_) };
  } catch (e) { logError_('getJadwalHarianRuang', e); return { success: false, message: e.message }; }
}

function getKalenderRuang_(tahun, bulan, mode, kodeRuang) {
  try {
    const y = parseInt(tahun, 10), m = parseInt(bulan, 10);
    if (!(y >= 2000 && y <= 2100) || !(m >= 1 && m <= 12)) throw new Error('Bulan atau tahun tidak valid.');
    const akhirHari = new Date(y, m, 0).getDate();
    const p2 = function (n) { return (n < 10 ? '0' : '') + n; };
    let ev = agendaRuang_(y + '-' + p2(m) + '-01', y + '-' + p2(m) + '-' + p2(akhirHari));
    if (mode === 'rapat') ev = ev.filter(function (e) { return e.sumber === 'rapat'; });
    else ev = ev.filter(function (e) { return e.ruang; });
    if (kodeRuang) ev = ev.filter(function (e) { return e.ruang === String(kodeRuang); });
    ev.sort(function (a, b) { return a.tanggal < b.tanggal ? -1 : a.tanggal > b.tanggal ? 1 : a.m0 - b.m0; });
    const nama = {}; bacaRuang_().forEach(function (r) { nama[r.kode] = r.nama; });
    return { success: true, tahun: y, bulan: m, hariDalamBulan: akhirHari, awalMinggu: new Date(y, m - 1, 1).getDay(), namaRuang: nama, events: ev.map(ringkasEv_) };
  } catch (e) { logError_('getKalenderRuang', e); return { success: false, message: e.message }; }
}

function getLaporanRuang_(awal, akhir) {
  try {
    const a = nsParseTanggal_(awal), b = nsParseTanggal_(akhir);
    if (!a || !b) throw new Error('Rentang tanggal tidak valid.');
    if (b.str < a.str) throw new Error('Tanggal akhir tidak boleh sebelum tanggal awal.');
    const dA = new Date(a.y, a.m - 1, a.d), dB = new Date(b.y, b.m - 1, b.d);
    const hariSelisih = Math.round((dB - dA) / 86400000) + 1;
    if (hariSelisih > 400) throw new Error('Rentang maksimal 400 hari.');
    const kf = ruangKonfig_(), W = kf.tutupM - kf.bukaM;
    let hariAktif = 0;
    for (let i = 0; i < hariSelisih; i++) { if (kf.hari.indexOf(new Date(a.y, a.m - 1, a.d + i).getDay()) !== -1) hariAktif++; }
    const ev = agendaRuang_(a.str, b.str), rooms = bacaRuang_(), namaR = {};
    rooms.forEach(function (r) { namaR[r.kode] = r.nama; });
    const stat = {};
    ev.forEach(function (e) {
      if (!e.ruang) return;
      const s = stat[e.ruang] = stat[e.ruang] || { kegiatan: 0, rapat: 0, pesan: 0, menit: 0, menitOps: 0, pesertaTot: 0, rapatN: 0, jam: new Array(24).fill(0) };
      s.kegiatan++; if (e.sumber === 'rapat') { s.rapat++; s.rapatN++; s.pesertaTot += e.jumlah; } else s.pesan++;
      s.menit += e.m1 - e.m0;
      const p = e.tanggal.split('-');
      if (kf.hari.indexOf(new Date(+p[0], +p[1] - 1, +p[2]).getDay()) !== -1) s.menitOps += Math.max(0, Math.min(e.m1, kf.tutupM) - Math.max(e.m0, kf.bukaM));
      for (let h = 0; h < 24; h++) s.jam[h] += Math.max(0, Math.min(e.m1, (h + 1) * 60) - Math.max(e.m0, h * 60));
    });
    const ruang = rooms.filter(function (r) { return r.status === 'Aktif' || stat[r.kode]; }).map(function (r) {
      const s = stat[r.kode] || { kegiatan: 0, rapat: 0, pesan: 0, menit: 0, menitOps: 0, pesertaTot: 0, rapatN: 0, jam: new Array(24).fill(0) };
      let hs = 0; for (let h = 1; h < 24; h++) if (s.jam[h] > s.jam[hs]) hs = h;
      const kapMenit = hariAktif * W;
      return { kode: r.kode, nama: r.nama, status: r.status, kegiatan: s.kegiatan, rapat: s.rapat, pesan: s.pesan, menit: s.menit, menitOps: s.menitOps,
        hunian: kapMenit ? Math.round(s.menitOps / kapMenit * 1000) / 10 : 0, rataPeserta: s.rapatN ? Math.round(s.pesertaTot / s.rapatN * 10) / 10 : 0,
        jamSibuk: s.jam[hs] > 0 ? menitKeJam_(hs * 60) + '-' + menitKeJam_((hs + 1) * 60) : '-' };
    }).sort(function (x, y) { return y.hunian - x.hunian || y.menit - x.menit; });
    const daftar = ev.filter(function (e) { return e.ruang; }).sort(function (x, y) { return x.tanggal < y.tanggal ? -1 : x.tanggal > y.tanggal ? 1 : x.m0 - y.m0; })
      .slice(0, 2000).map(function (e) { const o = ringkasEv_(e); o.ruangNama = namaR[e.ruang] || e.ruang; return o; });
    const rap = ev.filter(function (e) { return e.sumber === 'rapat' && !e.ruang; });
    return { success: true, awal: a.str, akhir: b.str, hariAktif: hariAktif, konfig: { buka: kf.buka, tutup: kf.tutup }, ruang: ruang, daftar: daftar,
      tanpaRuang: { online: rap.filter(function (e) { return !e.tidakTerpetakan && String(e.tipe).toLowerCase() === 'online'; }).length, lainnya: rap.filter(function (e) { return String(e.tipe).toLowerCase() !== 'online'; }).length } };
  } catch (e) { logError_('getLaporanRuang', e); return { success: false, message: e.message }; }
}

function getLokasiTakTerpetakan_() {
  try {
    const tz = Session.getScriptTimeZone(), peta = petaRuang_(bacaRuang_()), hit = {};
    const sh = getSheetOrNull_('Rapat');
    if (sh && sh.getLastRow() > 1) {
      sh.getDataRange().getValues().slice(1).forEach(function (row) {
        if (!String(row[COL.RAPAT.ID] || '').trim()) return;
        const lok = String(row[COL.RAPAT.LOKASI] || '').trim(), k = normLokasi_(lok, row[COL.RAPAT.TIPE]);
        if (!k || peta[k]) return;
        const h = hit[k] = hit[k] || { lokasi: lok, jumlah: 0 };
        h.jumlah++;
      });
    }
    return { success: true, daftar: Object.keys(hit).map(function (k) { return hit[k]; }).sort(function (x, y) { return y.jumlah - x.jumlah; }).slice(0, 60) };
  } catch (e) { logError_('getLokasiTakTerpetakan', e); return { success: false, message: e.message, daftar: [] }; }
}

// ---------- Master ruang & pengaturan jam operasional (khusus pemegang menu "ruang-kelola") ----------
function simpanRuang_(p) {
  try {
    p = p || {};
    const kode = String(p.kode || '').trim().toUpperCase();
    if (!/^[A-Z0-9_-]{1,12}$/.test(kode)) throw new Error('Kode ruang 1-12 karakter (huruf, angka, - atau _).');
    const nama = String(p.nama || '').trim();
    if (!nama || nama.length > 80) throw new Error('Nama ruang wajib diisi (maks. 80 karakter).');
    const kap = parseInt(p.kapasitas, 10);
    if (isNaN(kap) || kap < 0 || kap > 5000) throw new Error('Kapasitas harus angka 0-5000.');
    const gedung = String(p.gedung || '').trim().slice(0, 80), fas = String(p.fasilitas || '').trim().slice(0, 200), ket = String(p.ket || '').trim().slice(0, 200);
    const status = String(p.status) === 'Nonaktif' ? 'Nonaktif' : 'Aktif';
    let alias = String(p.alias || '').split(',').map(function (x) { return x.trim(); }).filter(Boolean);
    const sh = sheetRuang_(), rooms = bacaRuang_();
    const lama = rooms.filter(function (r) { return r.kode === kode; })[0];
    if (p.baru && lama) throw new Error('Kode ruang ' + kode + ' sudah ada.');
    if (!p.baru && !lama) throw new Error('Ruang tidak ditemukan.');
    if (lama && lama.nama && kunciRuang_(lama.nama) !== kunciRuang_(nama) && alias.map(kunciRuang_).indexOf(kunciRuang_(lama.nama)) === -1) alias.push(lama.nama);   // nama lama tetap dikenali (rapat lama)
    // kunci tidak boleh dipakai ruang lain
    const lain = petaRuang_(rooms.filter(function (r) { return r.kode !== kode; }));
    const kunciSendiri = [kode, nama].concat(alias).map(kunciRuang_).filter(Boolean);
    for (let i = 0; i < kunciSendiri.length; i++) if (lain[kunciSendiri[i]]) throw new Error('Nama / alias "' + kunciSendiri[i] + '" sudah dipakai ruang ' + lain[kunciSendiri[i]] + '.');
    const baris = [kode, nama, gedung, kap, fas, status, alias.join(', ').slice(0, 300), ket];
    if (lama) {
      const r = findRowById_(sh, kode, 1, false);
      sh.getRange(r, 1, 1, baris.length).setValues([baris]);
    } else sh.appendRow(baris);
    return { success: true, message: lama ? 'Ruang diperbarui.' : 'Ruang ditambahkan.' };
  } catch (e) { logError_('simpanRuang', e); return { success: false, message: e.message }; }
}
function tambahAliasRuang_(kode, alias) {
  try {
    const a = String(alias || '').trim();
    if (!a || a.length > 80) throw new Error('Alias tidak valid.');
    const rooms = bacaRuang_(), r = rooms.filter(function (x) { return x.kode === String(kode); })[0];
    if (!r) throw new Error('Ruang tidak ditemukan.');
    const k = kunciRuang_(a), peta = petaRuang_(rooms);
    if (peta[k]) throw new Error('Nama tersebut sudah terpetakan ke ruang ' + peta[k] + '.');
    return simpanRuang_({ kode: r.kode, nama: r.nama, gedung: r.gedung, kapasitas: r.kapasitas, fasilitas: r.fasilitas, status: r.status, alias: r.alias.concat([a]).join(','), ket: r.ket, baru: false });
  } catch (e) { logError_('tambahAliasRuang', e); return { success: false, message: e.message }; }
}
function simpanKonfigRuang_(p) {
  try {
    p = p || {};
    const buka = normJam_(p.buka), tutup = normJam_(p.tutup);
    if (!buka || !tutup) throw new Error('Jam buka dan tutup wajib diisi (HH:mm).');
    if (jamKeMenit_(buka) >= jamKeMenit_(tutup)) throw new Error('Jam tutup harus setelah jam buka.');
    const hari = (Array.isArray(p.hari) ? p.hari : []).map(function (x) { return parseInt(x, 10); }).filter(function (n) { return n >= 0 && n <= 6; });
    if (!hari.length) throw new Error('Pilih minimal satu hari operasional.');
    upsertSettings_({ Ruang_Jam_Buka: buka, Ruang_Jam_Tutup: tutup, Ruang_Hari_Aktif: hari.join(',') });
    return { success: true, message: 'Jam operasional disimpan.' };
  } catch (e) { logError_('simpanKonfigRuang', e); return { success: false, message: e.message }; }
}

// ---------- Pemesanan ruang tanpa rapat ----------
function getListPemesananRuang_() {
  const sh = getSheetOrNull_(PR_SHEET_);
  if (!sh || sh.getLastRow() < 2) return [];
  const nama = {}; bacaRuang_().forEach(function (r) { nama[r.kode] = r.nama; });
  const out = [];
  const data = sh.getDataRange().getValues();
  for (let i = data.length - 1; i >= 1; i--) {
    const r = data[i];
    if (!r[COL.PR.ID]) continue;
    out.push({ id: String(r[COL.PR.ID]), ruang: String(r[COL.PR.RUANG]), ruangNama: nama[String(r[COL.PR.RUANG])] || String(r[COL.PR.RUANG]), tanggal: normDate_(r[COL.PR.TANGGAL]),
      mulai: normJam_(r[COL.PR.MULAI]), selesai: normJam_(r[COL.PR.SELESAI]), keperluan: String(r[COL.PR.KEPERLUAN] || ''), pemesan: String(r[COL.PR.PEMESAN] || ''),
      jumlah: Number(r[COL.PR.JUMLAH]) || 0, status: String(r[COL.PR.STATUS] || 'Aktif'), alasan: String(r[COL.PR.ALASAN] || '') });
  }
  return out;
}
function simpanPemesananRuang_(p, user) {
  try {
    p = p || {};
    const rooms = bacaRuang_(), r = rooms.filter(function (x) { return x.kode === String(p.ruang) && x.status === 'Aktif'; })[0];
    if (!r) throw new Error('Ruang tidak ditemukan atau tidak aktif.');
    const t = nsParseTanggal_(p.tanggal);
    if (!t) throw new Error('Tanggal wajib diisi dengan benar.');
    const mulai = normJam_(p.mulai), selesai = normJam_(p.selesai);
    if (!mulai || !selesai) throw new Error('Jam mulai dan selesai wajib diisi.');
    const a = jamKeMenit_(mulai), b = jamKeMenit_(selesai);
    if (b <= a) throw new Error('Jam selesai harus setelah jam mulai.');
    const kep = String(p.keperluan || '').trim(), pemesan = String(p.pemesan || '').trim();
    if (!kep || kep.length > 200) throw new Error('Keperluan wajib diisi (maks. 200 karakter).');
    if (!pemesan || pemesan.length > 100) throw new Error('Pemesan wajib diisi.');
    const jumlah = Math.max(0, parseInt(p.jumlah, 10) || 0);
    if (jumlah && r.kapasitas && jumlah > r.kapasitas && !p.abaikanBentrok) {
      return { success: false, bentrok: true, message: 'Jumlah peserta (' + jumlah + ') melebihi kapasitas ruang (' + r.kapasitas + ').', daftar: [] };
    }
    const bentrok = agendaRuang_(t.str, t.str).filter(function (e) { return e.ruang === r.kode && irisan_(a, b, e.m0, e.m1); });
    if (bentrok.length && !p.abaikanBentrok) {
      return { success: false, bentrok: true, message: 'Ruang ' + r.nama + ' sudah terisi pada jam tersebut.', daftar: bentrok.slice(0, 5).map(function (e) { return { id: e.id, judul: e.judul, waktu: e.mulai + '-' + e.akhir, sumber: e.sumber }; }) };
    }
    const sh = sheetPemesanan_(), data = sh.getDataRange().getValues();
    const th = Number(Utilities.formatDate(nowDate_(), Session.getScriptTimeZone(), 'yyyy')), awalan = 'BR-' + th + '-';
    let maks = 0;
    for (let i = 1; i < data.length; i++) { const v = String(data[i][0] || ''); if (v.indexOf(awalan) === 0) { const n = parseInt(v.substring(awalan.length), 10); if (n > maks) maks = n; } }
    const id = awalan + String(maks + 1).padStart(4, '0'), now = nowStr_();
    sh.appendRow([id, r.kode, t.str, mulai, selesai, kep, pemesan, String(p.pemesanEmail || '').trim().slice(0, 120), jumlah || '', 'Aktif', '', (user && user.email) || '', now, now]);
    hjTulis_(sh, sh.getLastRow(), 'PR', { tanggal: t.str }, p.hijri);
    return { success: true, message: 'Ruang ' + r.nama + ' dipesan pada ' + t.str + ' ' + mulai + '-' + selesai + '.', id: id };
  } catch (e) { logError_('simpanPemesananRuang', e); return { success: false, message: e.message }; }
}
function batalkanPemesananRuang_(id, alasan) {
  try {
    const sh = sheetPemesanan_(), r = findRowById_(sh, id, 1, false);
    if (r === -1) throw new Error('Pemesanan tidak ditemukan.');
    if (String(sh.getRange(r, COL.PR.STATUS + 1).getValue()) !== 'Aktif') throw new Error('Pemesanan ini sudah dibatalkan.');
    const a = String(alasan || '').trim();
    if (!a) throw new Error('Alasan pembatalan wajib diisi.');
    if (a.length > 200) throw new Error('Alasan terlalu panjang (maks. 200 karakter).');
    sh.getRange(r, COL.PR.STATUS + 1, 1, 2).setValues([['Batal', a]]);
    sh.getRange(r, COL.PR.DIPERBARUI + 1).setValue(nowStr_());
    return { success: true, message: 'Pemesanan dibatalkan.' };
  } catch (e) { logError_('batalkanPemesananRuang', e); return { success: false, message: e.message }; }
}

// ==========================================
// KELOMPOK PESERTA: daftar anggota tersimpan (Bersama = resmi, dikelola Admin / pemegang menu "kelompok-kelola"; Pribadi = milik pembuatnya)
// Kelompok hanya MENYALIN anggota ke form; tidak terhubung ke rapat / surat tugas yang sudah dibuat.
// ==========================================
const KP_SHEET_ = 'Kelompok_Peserta';
const KP_HEAD_ = ['ID', 'Nama Kelompok', 'Jenis', 'Pemilik (Email)', 'Anggota (Email)', 'Anggota (Nama)', 'Keterangan', 'Status', 'Dibuat', 'Diperbarui', 'Tugas Anggota'];
function sheetKelompok_() {
  const sh = sheetBerjudul_(KP_SHEET_, KP_HEAD_, [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11]);
  try { if (!String(sh.getRange(1, 11).getValue() || '').trim()) { sh.getRange(1, 11).setValue('Tugas Anggota').setFontWeight('bold'); sh.getRange(2, 11, Math.max(sh.getMaxRows() - 1, 1), 1).setNumberFormat('@'); } } catch (e) {}
  return sh;
}

function bisaKelolaBersama_(user) { return hasMenu_(user, ['kelompok-kelola']); }

function bacaKelompok_() {
  const sh = getSheetOrNull_(KP_SHEET_);
  if (!sh || sh.getLastRow() < 2) return [];
  const out = [];
  sh.getDataRange().getValues().slice(1).forEach(function (r) {
    const id = String(r[COL.KP.ID] || '').trim();
    if (!id) return;
    const em = String(r[COL.KP.EMAIL] || '').split('|'), nm = String(r[COL.KP.NAMA_ANGGOTA] || '').split('|'), tg = String(r[COL.KP.TUGAS] || '').split('|'), ang = [];
    em.forEach(function (e, i) { e = e.trim(); if (e) ang.push({ email: e, nama: (nm[i] || e).trim(), tugas: String(tg[i] || '').trim() }); });
    out.push({ id: id, nama: String(r[COL.KP.NAMA] || ''), jenis: String(r[COL.KP.JENIS]) === 'Pribadi' ? 'Pribadi' : 'Bersama', pemilik: String(r[COL.KP.PEMILIK] || ''),
      anggota: ang, ket: String(r[COL.KP.KET] || ''), status: String(r[COL.KP.STATUS]) === 'Nonaktif' ? 'Nonaktif' : 'Aktif' });
  });
  return out;
}
function bisaUbahKelompok_(user, k) {
  if (isAdm_(user.role)) return true;
  if (k.jenis === 'Bersama') return bisaKelolaBersama_(user);
  return k.pemilik.toLowerCase() === String(user.email).toLowerCase();
}
function terlihatKelompok_(user, k) {
  if (isAdm_(user.role)) return true;
  if (k.jenis === 'Bersama') return k.status === 'Aktif' || bisaKelolaBersama_(user);
  return k.pemilik.toLowerCase() === String(user.email).toLowerCase();
}
// untukPakai = true: hanya yang aktif dan berisi (untuk tombol "Kelompok" di form)
function getKelompok_(user, untukPakai) {
  try {
    const pegawai = {}; getDaftarPegawai_().forEach(function (p) { if (p.email) pegawai[p.email.toLowerCase()] = p.nama; });
    const list = bacaKelompok_().filter(function (k) { return terlihatKelompok_(user, k) && (!untukPakai || (k.status === 'Aktif' && k.anggota.length)); })
      .map(function (k) {
        const tak = k.anggota.filter(function (a) { return !pegawai[a.email.toLowerCase()]; }).length;
        return { id: k.id, nama: k.nama, jenis: k.jenis, pemilik: k.pemilik, ket: k.ket, status: k.status, anggota: k.anggota, jumlah: k.anggota.length, takAda: tak,
          bisaUbah: bisaUbahKelompok_(user, k), milikSaya: k.pemilik.toLowerCase() === String(user.email).toLowerCase() };
      });
    list.sort(function (a, b) { return (a.jenis === b.jenis ? 0 : (a.jenis === 'Bersama' ? -1 : 1)) || a.nama.localeCompare(b.nama); });
    return { success: true, daftar: list, bisaBersama: bisaKelolaBersama_(user) };
  } catch (e) { logError_('getKelompok', e); return { success: false, message: e.message, daftar: [] }; }
}
function simpanKelompok_(p, user) {
  try {
    p = p || {};
    if (user.role === 'Viewer') throw new Error('Role Viewer hanya dapat melihat data.');
    const nama = String(p.nama || '').trim();
    if (!nama || nama.length > 60) throw new Error('Nama kelompok wajib diisi (maks. 60 karakter).');
    const ket = String(p.ket || '').trim().slice(0, 200), status = String(p.status) === 'Nonaktif' ? 'Nonaktif' : 'Aktif';
    const peta = {}; getDaftarPegawai_().forEach(function (p2) { if (p2.email) peta[p2.email.trim().toLowerCase()] = p2; });
    const em = [], nm = [], tg = [], sudah = {};
    const lamaTugas = {};
    if (p.id) { const kl = bacaKelompok_().filter(function (k) { return k.id === String(p.id); })[0]; if (kl) kl.anggota.forEach(function (a) { lamaTugas[a.email.toLowerCase()] = a.tugas || ''; }); }
    (Array.isArray(p.anggota) ? p.anggota : []).forEach(function (a) {
      const e = String((a && a.email) || a || '').trim().toLowerCase();
      if (!e || sudah[e]) return;
      const pg = peta[e];
      if (!pg) throw new Error('Anggota dengan email ' + e + ' tidak ada di database pegawai.');
      sudah[e] = true; em.push(pg.email.trim()); nm.push(String(pg.nama).replace(/\|/g, ' ').trim());
      const tugasBaru = (a && typeof a === 'object' && a.tugas !== undefined) ? a.tugas : lamaTugas[e];   // tanpa data tugas = pertahankan yang lama
      tg.push(String(tugasBaru || '').replace(/[|\r\n]+/g, ' ').trim().slice(0, 200));
    });
    if (!em.length) throw new Error('Pilih minimal satu anggota.');
    if (em.length > 300) throw new Error('Maksimal 300 anggota per kelompok.');
    const sh = sheetKelompok_(), semua = bacaKelompok_();
    const lama = p.id ? semua.filter(function (k) { return k.id === String(p.id); })[0] : null;
    if (p.id && !lama) throw new Error('Kelompok tidak ditemukan.');
    let jenis;
    if (lama) {
      if (!bisaUbahKelompok_(user, lama)) throw new Error('Anda tidak berhak mengubah kelompok ini.');
      jenis = p.jenis ? (String(p.jenis) === 'Bersama' ? 'Bersama' : 'Pribadi') : lama.jenis;
      if (jenis !== lama.jenis && jenis === 'Bersama' && !bisaKelolaBersama_(user)) throw new Error('Anda tidak berhak menjadikan kelompok ini bersama.');
    } else {
      jenis = String(p.jenis) === 'Bersama' ? 'Bersama' : 'Pribadi';
      if (jenis === 'Bersama' && !bisaKelolaBersama_(user)) throw new Error('Anda tidak berhak membuat kelompok bersama.');
    }
    // Bersama -> Pribadi: pemiliknya menjadi orang yang mengubah; Pribadi -> Bersama: pemilik asal tetap dicatat
    const pemilik = lama ? ((lama.jenis === 'Bersama' && jenis === 'Pribadi') ? String(user.email) : lama.pemilik) : String(user.email);
    const kunci = nama.toLowerCase();
    const kembar = semua.some(function (k) {
      return k.id !== (lama && lama.id) && k.nama.toLowerCase() === kunci && k.jenis === jenis && (jenis === 'Bersama' || k.pemilik.toLowerCase() === pemilik.toLowerCase());
    });
    if (kembar) throw new Error('Nama kelompok "' + nama + '" sudah dipakai.');
    const now = nowStr_();
    if (lama) {
      const r = findRowById_(sh, lama.id, 1, false);
      if (r === -1) throw new Error('Kelompok tidak ditemukan.');
      sh.getRange(r, 2, 1, 3).setValues([[nama, jenis, pemilik]]);
      sh.getRange(r, 5, 1, 4).setValues([[em.join('|'), nm.join('|'), ket, status]]);
      sh.getRange(r, 10).setValue(now);
      sh.getRange(r, 11).setValue(tg.join('|'));
      return { success: true, message: 'Kelompok diperbarui.', id: lama.id };
    }
    let maks = 0;
    semua.forEach(function (k) { const n = parseInt(String(k.id).replace(/\D/g, ''), 10); if (n > maks) maks = n; });
    const id = 'KP-' + String(maks + 1).padStart(4, '0');
    sh.appendRow([id, nama, jenis, pemilik, em.join('|'), nm.join('|'), ket, status, now, now, tg.join('|')]);
    return { success: true, message: 'Kelompok disimpan.', id: id };
  } catch (e) { logError_('simpanKelompok', e); return { success: false, message: e.message }; }
}
function hapusKelompok_(id, user) {
  try {
    const k = bacaKelompok_().filter(function (x) { return x.id === String(id); })[0];
    if (!k) throw new Error('Kelompok tidak ditemukan.');
    if (!bisaUbahKelompok_(user, k)) throw new Error('Anda tidak berhak menghapus kelompok ini.');
    const sh = sheetKelompok_(), r = findRowById_(sh, k.id, 1, false);
    if (r === -1) throw new Error('Kelompok tidak ditemukan.');
    sh.deleteRow(r);
    return { success: true, message: 'Kelompok dihapus.' };
  } catch (e) { logError_('hapusKelompok', e); return { success: false, message: e.message }; }
}

// ==========================================
// NOMOR SURAT: nomor Umum (manual) dan nomor ICMB (otomatis urut per tahun)
// Status: Dipesan (nomor diambil, surat menyusul) -> Terpakai ; Batal (nomor tetap tercatat, tidak dihapus)
// ==========================================
const NS_SHEET_ = 'Nomor_Surat';
const NS_HEAD_ = ['ID', 'Jenis', 'Nomor Surat', 'Tahun', 'No Urut', 'Tanggal Surat', 'Tujuan Surat', 'Keterangan', 'Peminta', 'Status', 'URL File', 'Nama File', 'Alasan Batal', 'Dibuat Oleh', 'Waktu Dibuat', 'Diperbarui', 'Jenis Kegiatan', 'Nama Kegiatan', 'Tanggal Kegiatan', 'Jam Mulai Kegiatan', 'Jam Selesai Kegiatan'];
const NS_ICMB_DEFAULT_ = '2ndICMB/FMUMS';
const NS_MAX_BYTES_ = 10 * 1024 * 1024;

let NS_KOLOM_OK_ = false;
// kolom jenis kegiatan (Undangan/Lainnya) ditambahkan di sisi kanan sheet lama; dipastikan sekali per eksekusi
function nsSiapkanKolom_(sh) {
  if (NS_KOLOM_OK_) return;
  NS_KOLOM_OK_ = true;
  ['Jenis Kegiatan', 'Nama Kegiatan', 'Tanggal Kegiatan', 'Jam Mulai Kegiatan', 'Jam Selesai Kegiatan'].forEach(function (h, i) { pastikanKolomTeks_(sh, COL.NS.KEG_JENIS + i, h); });
}
function sheetNomorSurat_() {
  let sh = getSheetOrNull_(NS_SHEET_);
  if (sh) { nsSiapkanKolom_(sh); return sh; }
  const ss = getSpreadsheet_();
  sh = ss.getSheetByName(NS_SHEET_) || ss.insertSheet(NS_SHEET_);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, NS_HEAD_.length).setValues([NS_HEAD_]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  // kolom teks (nomor seperti "12/2026" jangan dibaca sebagai tanggal)
  [1, 2, 3, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21].forEach(function (c) {
    try { sh.getRange(2, c, Math.max(sh.getMaxRows() - 1, 1), 1).setNumberFormat('@'); } catch (e) {}
  });
  EXEC_SHEETS_[NS_SHEET_] = sh;
  NS_KOLOM_OK_ = true;
  return sh;
}
function nsKodeIcmb_() {
  const r = getSettings_();
  const k = r.success ? String(r.data.nomorIcmbKode || '').trim() : '';
  return k || NS_ICMB_DEFAULT_;
}
function nsRomawi_(m) { return ['', 'I', 'II', 'III', 'IV', 'V', 'VI', 'VII', 'VIII', 'IX', 'X', 'XI', 'XII'][m] || ''; }
function nsParseTanggal_(s) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(s || '').trim());
  if (!m) return null;
  const y = Number(m[1]), mo = Number(m[2]), d = Number(m[3]);
  if (y < 2000 || y > 2100 || mo < 1 || mo > 12 || d < 1 || d > 31) return null;
  return { y: y, m: mo, d: d, str: m[0] };
}
function nsNorm_(s) { return String(s === null || s === undefined ? '' : s).toLowerCase().replace(/\s+/g, '').replace(/[–—]/g, '-'); }
function nsBentukIcmb_(urut, bulan, tahun) {
  return (urut < 10 ? '0' + urut : String(urut)) + '/' + nsKodeIcmb_() + '/' + nsRomawi_(bulan) + '/' + tahun;
}
function nsUrutBerikut_(data, tahun) {
  let max = 0;
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][COL.NS.JENIS]) !== 'ICMB' || Number(data[i][COL.NS.TAHUN]) !== tahun) continue;   // termasuk yang Batal: nomor tidak dipakai ulang
    const u = Number(data[i][COL.NS.URUT]);
    if (u > max) max = u;
  }
  return max + 1;
}
function nsCekFile_(file) {
  if (!file || !file.bytesBase64) return '';
  const nama = String(file.name || '');
  const ext = (/\.([A-Za-z0-9]+)$/.exec(nama) || [])[1];
  if (!ext || ['pdf', 'doc', 'docx'].indexOf(ext.toLowerCase()) === -1) return 'File surat harus PDF, DOC, atau DOCX.';
  if (String(file.bytesBase64).length * 0.75 > NS_MAX_BYTES_ * 1.02) return 'Ukuran file surat maksimal 10 MB.';
  return '';
}
function nsSimpanFile_(file, id, nomor) {
  if (!file || !file.bytesBase64) return null;
  const s = getSettings_();
  const folderId = s.success ? s.data.folderId : '';
  if (!folderId) throw new Error('ID Folder Penyimpanan Berkas belum diatur di Pengaturan.');
  const ext = (/\.([A-Za-z0-9]+)$/.exec(String(file.name || '')) || [])[1].toLowerCase();
  const mime = ext === 'pdf' ? 'application/pdf' : (ext === 'docx' ? 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' : 'application/msword');
  const bytes = Utilities.base64Decode(file.bytesBase64);
  if (bytes.length > NS_MAX_BYTES_) throw new Error('Ukuran file surat maksimal 10 MB.');
  const nama = id + '_' + String(nomor).replace(/[^A-Za-z0-9]+/g, '-').replace(/^-+|-+$/g, '') + '.' + ext;
  const f = DriveApp.getFolderById(folderId).createFile(Utilities.newBlob(bytes, mime, nama));
  try { applySharing_(f); } catch (e) {}
  return { url: f.getUrl(), nama: nama };
}
function nsBaris_(r, i) {
  return {
    id: String(r[COL.NS.ID]), jenis: String(r[COL.NS.JENIS]), nomor: String(r[COL.NS.NOMOR]), tahun: Number(r[COL.NS.TAHUN]) || 0,
    urut: r[COL.NS.URUT] === '' ? '' : Number(r[COL.NS.URUT]), tanggal: normDate_(r[COL.NS.TANGGAL]), tujuan: String(r[COL.NS.TUJUAN] || ''),
    keterangan: String(r[COL.NS.KET] || ''), peminta: String(r[COL.NS.PEMINTA] || ''), status: String(r[COL.NS.STATUS] || 'Dipesan'),
    urlFile: String(r[COL.NS.URL] || ''), namaFile: String(r[COL.NS.NAMA_FILE] || ''), alasan: String(r[COL.NS.ALASAN] || ''),
    dibuatOleh: String(r[COL.NS.DIBUAT_OLEH] || ''), dibuatWaktu: normDate_(r[COL.NS.DIBUAT_WAKTU]) === '' ? '' : String(r[COL.NS.DIBUAT_WAKTU]),
    kegJenis: String(r[COL.NS.KEG_JENIS]) === 'Undangan' ? 'Undangan' : 'Lainnya', kegNama: String(r[COL.NS.KEG_NAMA] || ''),
    kegTanggal: r[COL.NS.KEG_TGL] ? normDate_(r[COL.NS.KEG_TGL]) : '', kegMulai: r[COL.NS.KEG_MULAI] ? normJam_(r[COL.NS.KEG_MULAI]) : '', kegSelesai: r[COL.NS.KEG_SELESAI] ? normJam_(r[COL.NS.KEG_SELESAI]) : '',
    hijri: hjBaca_(r, 'NS')
  };
}
function getListNomorSurat_() {
  const sh = getSheetOrNull_(NS_SHEET_);
  if (!sh || sh.getLastRow() < 2) return [];
  const data = sh.getDataRange().getValues();
  const out = [], peta = petaRapatNs_();
  for (let i = data.length - 1; i >= 1; i--) {      // terbaru di atas
    if (!data[i][COL.NS.ID]) continue;
    const b = nsBaris_(data[i]);
    b.rapatId = peta[b.id] || '';
    out.push(b);
  }
  return out;
}
function previewNomorIcmb_(tanggal) {
  const t = nsParseTanggal_(tanggal);
  if (!t) return { success: false, message: 'Tanggal surat tidak valid.' };
  const sh = getSheetOrNull_(NS_SHEET_);
  const data = sh && sh.getLastRow() > 0 ? sh.getDataRange().getValues() : [[]];
  return { success: true, nomor: nsBentukIcmb_(nsUrutBerikut_(data, t.y), t.m, t.y) };
}
function nsCariBaris_(sh, id) { return findRowById_(sh, id, 1, false); }

// Validasi kegiatan undangan. Galat -> throw; hal yang patut diperiksa -> daftar peringatan (tidak memblokir).
function nsValidasiKegiatan_(p, tglSurat, data, selfId) {
  const jenis = String(p.kegJenis) === 'Undangan' ? 'Undangan' : 'Lainnya';
  if (jenis === 'Lainnya') return { kegiatan: ['Lainnya', '', '', '', ''], peringatan: [] };
  const nama = String(p.kegNama || '').trim();
  if (!nama) throw new Error('Nama kegiatan undangan wajib diisi.');
  if (nama.length > 200) throw new Error('Nama kegiatan terlalu panjang (maks. 200 karakter).');
  const t = nsParseTanggal_(p.kegTanggal);
  if (!t) throw new Error('Tanggal kegiatan undangan wajib diisi dengan benar.');
  const mulai = normJam_(p.kegMulai);
  if (!mulai) throw new Error('Jam mulai kegiatan undangan wajib diisi (HH:mm).');
  const selesai = String(p.kegSelesai || '').trim() ? normJam_(p.kegSelesai) : '';
  if (String(p.kegSelesai || '').trim() && !selesai) throw new Error('Jam selesai kegiatan tidak valid (HH:mm).');
  const a = jamKeMenit_(mulai), b = selesai ? jamKeMenit_(selesai) : null;
  if (selesai && b <= a) throw new Error('Jam selesai kegiatan harus setelah jam mulai.');
  const akhir = b === null ? Math.min(1440, a + 60) : b;     // tanpa jam selesai: pengecekan bentrok memakai 1 jam
  const per = [];
  if (tglSurat && t.str < tglSurat) per.push('Tanggal kegiatan (' + t.str + ') lebih awal dari tanggal surat (' + tglSurat + ').');
  const kn = nsNorm_(nama);
  for (let i = 1; i < data.length; i++) {
    const r = data[i];
    if (!r[COL.NS.ID] || String(r[COL.NS.ID]) === String(selfId) || String(r[COL.NS.STATUS]) === 'Batal' || String(r[COL.NS.KEG_JENIS]) !== 'Undangan') continue;
    if (normDate_(r[COL.NS.KEG_TGL]) !== t.str) continue;
    if (nsNorm_(r[COL.NS.KEG_NAMA]) === kn) { per.push('Kegiatan yang sama pada tanggal ini sudah tercatat pada nomor ' + String(r[COL.NS.NOMOR]) + '.'); continue; }
    const m0 = jamKeMenit_(normJam_(r[COL.NS.KEG_MULAI]));
    if (m0 === null) continue;
    const s2 = String(r[COL.NS.KEG_SELESAI] || '').trim() ? jamKeMenit_(normJam_(r[COL.NS.KEG_SELESAI])) : null;
    const m1 = s2 === null ? Math.min(1440, m0 + 60) : s2;
    if (irisan_(a, akhir, m0, m1)) per.push('Waktu bertabrakan dengan undangan "' + String(r[COL.NS.KEG_NAMA]) + '" (' + normJam_(r[COL.NS.KEG_MULAI]) + (s2 === null ? '' : '-' + normJam_(r[COL.NS.KEG_SELESAI])) + ', nomor ' + String(r[COL.NS.NOMOR]) + ').');
  }
  try {
    const tertaut = selfId ? (petaRapatNs_()[String(selfId)] || '') : '';      // rapat turunan undangan ini bukan bentrok
    agendaRuang_(t.str, t.str).forEach(function (e) {
      if (e.sumber === 'rapat' && e.id !== tertaut && irisan_(a, akhir, e.m0, e.m1)) per.push('Waktu bertabrakan dengan rapat "' + e.judul + '" (' + e.mulai + '-' + e.akhir + ').');
    });
  } catch (e2) { logError_('nsValidasiKegiatan.rapat', e2); }
  return { kegiatan: ['Undangan', nama, t.str, mulai, selesai], peringatan: per.slice(0, 6) };
}

function simpanNomorSurat_(payload, user) {
  try {
    payload = payload || {};
    const jenis = String(payload.jenis || '');
    if (jenis !== 'Umum' && jenis !== 'ICMB') throw new Error('Jenis nomor surat tidak valid.');
    const t = nsParseTanggal_(payload.tanggal);
    if (!t) throw new Error('Tanggal surat wajib diisi dengan benar.');
    const tujuan = String(payload.tujuan || '').trim(), ket = String(payload.keterangan || '').trim(), peminta = String(payload.peminta || '').trim();
    if (!tujuan) throw new Error('Tujuan surat wajib diisi.');
    if (!peminta) throw new Error('Peminta nomor surat wajib diisi.');
    if (tujuan.length > 200 || ket.length > 500 || peminta.length > 100) throw new Error('Isian terlalu panjang.');
    const errFile = nsCekFile_(payload.file);
    if (errFile) throw new Error(errFile);

    const sh = sheetNomorSurat_();
    const data = sh.getDataRange().getValues();
    const kg = nsValidasiKegiatan_(payload, t.str, data, '');
    let nomor, urut = '';
    if (jenis === 'ICMB') {
      urut = nsUrutBerikut_(data, t.y);
      nomor = nsBentukIcmb_(urut, t.m, t.y);
    } else {
      nomor = String(payload.nomor || '').trim();
      if (!nomor) throw new Error('Nomor surat (umum) wajib diisi.');
      if (nomor.length > 100) throw new Error('Nomor surat terlalu panjang.');
    }
    const kunci = nsNorm_(nomor);
    for (let i = 1; i < data.length; i++) {      // peringatan duplikat (nomor Batal tidak dihitung)
      if (nsNorm_(data[i][COL.NS.NOMOR]) === kunci && String(data[i][COL.NS.STATUS]) !== 'Batal') {
        if (jenis === 'ICMB') throw new Error('Nomor ' + nomor + ' sudah ada. Muat ulang halaman lalu coba lagi.');
        if (!payload.abaikanDuplikat) {
          return { success: false, duplikat: true, message: 'Nomor "' + nomor + '" sudah dipakai.',
                   detail: { id: String(data[i][COL.NS.ID]), tanggal: normDate_(data[i][COL.NS.TANGGAL]), tujuan: String(data[i][COL.NS.TUJUAN] || ''), status: String(data[i][COL.NS.STATUS]) } };
        }
        break;
      }
    }
    if (kg.peringatan.length && !payload.abaikanPeringatan) {
      return { success: false, peringatan: true, message: 'Ada hal yang perlu diperiksa sebelum menyimpan.', daftar: kg.peringatan };
    }
    const tahunIni = Number(Utilities.formatDate(nowDate_(), Session.getScriptTimeZone(), 'yyyy'));
    const awalan = 'NS-' + tahunIni + '-';
    let maks = 0;
    for (let i = 1; i < data.length; i++) {
      const v = String(data[i][COL.NS.ID] || '');
      if (v.indexOf(awalan) === 0) { const n = parseInt(v.substring(awalan.length), 10); if (n > maks) maks = n; }
    }
    const id = awalan + String(maks + 1).padStart(4, '0');
    const now = nowStr_();
    sh.appendRow([id, jenis, nomor, t.y, urut, t.str, tujuan, ket, peminta, 'Dipesan', '', '', '', (user && user.email) || '', now, now].concat(kg.kegiatan));
    const baris = sh.getLastRow();
    hjTulis_(sh, baris, 'NS', { tanggal: t.str, keg_tgl: kg.kegiatan[2] || '' }, payload.hijri);
    let pesan = 'Nomor surat berhasil dibuat: ' + nomor;
    let status = 'Dipesan';
    if (payload.file && payload.file.bytesBase64) {
      try {
        const f = nsSimpanFile_(payload.file, id, nomor);
        sh.getRange(baris, COL.NS.STATUS + 1, 1, 3).setValues([['Terpakai', f.url, f.nama]]);
        status = 'Terpakai';
      } catch (ef) {
        logError_('simpanNomorSurat.file', ef);
        pesan += ' (nomor tersimpan, tetapi file gagal diunggah: ' + ef.message + '. Unggah ulang dari tabel.)';
      }
    }
    return { success: true, message: pesan, id: id, nomor: nomor, status: status };
  } catch (e) { logError_('simpanNomorSurat', e); return { success: false, message: e.message }; }
}

function updateNomorSurat_(id, payload) {
  try {
    payload = payload || {};
    const sh = sheetNomorSurat_();
    const r = nsCariBaris_(sh, id);
    if (r === -1) throw new Error('Data nomor surat tidak ditemukan.');
    const row = sh.getRange(r, 1, 1, NS_HEAD_.length).getValues()[0];
    if (String(row[COL.NS.STATUS]) === 'Batal') throw new Error('Nomor yang sudah dibatalkan tidak dapat diubah.');
    const tujuan = String(payload.tujuan || '').trim(), ket = String(payload.keterangan || '').trim(), peminta = String(payload.peminta || '').trim();
    if (!tujuan || !peminta) throw new Error('Tujuan surat dan peminta wajib diisi.');
    if (tujuan.length > 200 || ket.length > 500 || peminta.length > 100) throw new Error('Isian terlalu panjang.');
    let tanggal = normDate_(row[COL.NS.TANGGAL]), tahun = row[COL.NS.TAHUN];
    if (String(row[COL.NS.JENIS]) === 'Umum' && payload.tanggal) {   // tanggal nomor ICMB terkunci (bulan & tahun melekat pada nomornya)
      const t = nsParseTanggal_(payload.tanggal);
      if (!t) throw new Error('Tanggal surat tidak valid.');
      tanggal = t.str; tahun = t.y;
    }
    let kegVals = null;
    if (payload.kegJenis !== undefined) {
      const kg = nsValidasiKegiatan_(payload, tanggal, sh.getDataRange().getValues(), String(id));
      if (kg.peringatan.length && !payload.abaikanPeringatan) return { success: false, peringatan: true, message: 'Ada hal yang perlu diperiksa sebelum menyimpan.', daftar: kg.peringatan };
      kegVals = kg.kegiatan;
    }
    sh.getRange(r, COL.NS.TAHUN + 1).setValue(tahun);
    sh.getRange(r, COL.NS.TANGGAL + 1, 1, 4).setValues([[tanggal, tujuan, ket, peminta]]);
    if (kegVals) sh.getRange(r, COL.NS.KEG_JENIS + 1, 1, 5).setValues([kegVals]);
    sh.getRange(r, COL.NS.DIPERBARUI + 1).setValue(nowStr_());
    const hjTgl = { tanggal: tanggal };
    if (kegVals) hjTgl.keg_tgl = kegVals[2] || '';
    hjTulis_(sh, r, 'NS', hjTgl, payload.hijri);
    return { success: true, message: 'Data nomor surat diperbarui.' };
  } catch (e) { logError_('updateNomorSurat', e); return { success: false, message: e.message }; }
}

function uploadFileNomorSurat_(id, file) {
  try {
    const errFile = nsCekFile_(file);
    if (errFile) throw new Error(errFile);
    if (!file || !file.bytesBase64) throw new Error('Pilih file surat terlebih dahulu.');
    const sh = sheetNomorSurat_();
    const r = nsCariBaris_(sh, id);
    if (r === -1) throw new Error('Data nomor surat tidak ditemukan.');
    const row = sh.getRange(r, 1, 1, NS_HEAD_.length).getValues()[0];
    if (String(row[COL.NS.STATUS]) === 'Batal') throw new Error('Nomor yang sudah dibatalkan tidak dapat diberi file.');
    const f = nsSimpanFile_(file, String(row[COL.NS.ID]), String(row[COL.NS.NOMOR]));
    trashDriveFileByUrl_(row[COL.NS.URL], extractDriveId_(f.url));   // buang file lama bila diganti
    sh.getRange(r, COL.NS.STATUS + 1, 1, 3).setValues([['Terpakai', f.url, f.nama]]);
    sh.getRange(r, COL.NS.DIPERBARUI + 1).setValue(nowStr_());
    return { success: true, message: 'File surat tersimpan; status: Terpakai.' };
  } catch (e) { logError_('uploadFileNomorSurat', e); return { success: false, message: e.message }; }
}

function ubahStatusNomorSurat_(id, aksi, alasan) {
  try {
    const sh = sheetNomorSurat_();
    const r = nsCariBaris_(sh, id);
    if (r === -1) throw new Error('Data nomor surat tidak ditemukan.');
    const status = String(sh.getRange(r, COL.NS.STATUS + 1).getValue());
    if (aksi === 'terpakai') {
      if (status !== 'Dipesan') throw new Error('Hanya nomor berstatus Dipesan yang dapat ditandai Terpakai.');
      sh.getRange(r, COL.NS.STATUS + 1).setValue('Terpakai');
    } else if (aksi === 'batal') {
      if (status === 'Batal') throw new Error('Nomor ini sudah dibatalkan.');
      const a = String(alasan || '').trim();
      if (!a) throw new Error('Alasan pembatalan wajib diisi.');
      if (a.length > 200) throw new Error('Alasan terlalu panjang (maks. 200 karakter).');
      sh.getRange(r, COL.NS.STATUS + 1).setValue('Batal');
      sh.getRange(r, COL.NS.ALASAN + 1).setValue(a);
    } else throw new Error('Aksi tidak dikenal.');
    sh.getRange(r, COL.NS.DIPERBARUI + 1).setValue(nowStr_());
    let info = '';
    if (aksi === 'batal') { const rp = petaRapatNs_()[String(id)]; if (rp) info = ' Perhatian: rapat ' + rp + ' masih tertaut ke undangan ini.'; }
    return { success: true, message: (aksi === 'batal' ? 'Nomor surat dibatalkan (tetap tercatat).' : 'Status diubah menjadi Terpakai.') + info };
  } catch (e) { logError_('ubahStatusNomorSurat', e); return { success: false, message: e.message }; }
}

// ==========================================
// TEMPLATE BERKAS KUSTOM (mis. ICMB) - daftar bebas di Pengaturan, tanpa ubah kode
// ==========================================
function normTemplateKustom_(v) {
  let arr = v;
  if (typeof v === 'string') { try { arr = JSON.parse(v); } catch (e) { arr = []; } }
  if (!Array.isArray(arr)) return [];
  const out = [], dipakai = { hadir: 1, lengkap: 1 };
  arr.slice(0, 20).forEach(function (x) {
    if (!x) return;
    const nama = String(x.nama || '').trim().slice(0, 40);
    const templateId = String(x.templateId || '').trim().replace(/[^A-Za-z0-9_-]/g, '');
    if (!nama || !templateId) return;
    let kode = String(x.kode || nama).toLowerCase().replace(/[^a-z0-9]+/g, '_').replace(/^_+|_+$/g, '').slice(0, 20);
    if (!kode) return;
    let k = kode, n = 2; while (dipakai[k]) { k = kode.slice(0, 17) + '_' + n; n++; }
    dipakai[k] = 1;
    out.push({ kode: k, nama: nama, templateId: templateId });
  });
  return out;
}
function getTemplateKustom_() {
  const r = getSettings_();
  return r.success ? normTemplateKustom_(r.data.templateKustomRaw) : [];
}
function parseBerkasLain_(v) { try { const o = JSON.parse(String(v || '{}')); return (o && typeof o === 'object' && !Array.isArray(o)) ? o : {}; } catch (e) { return {}; } }
// Mengisi daftar peserta pada template kustom. Dukungan (semuanya opsional):
//  - baris tabel yang memuat {{NO}} / {{NAMA_PESERTA}} diperbanyak per peserta
//  - {{DAFTAR_PESERTA}} = nama dipisah koma; {{DAFTAR_PESERTA_BARIS}} = daftar bernomor per baris; {{JUMLAH_PESERTA}}
// Tabel daftar hadir pada template kustom dikenali otomatis dari judul kolomnya (No | Nama | Tanda Tangan),
// kecuali tabel itu memakai baris-placeholder {{NO}}/{{NAMA_PESERTA}} (ditangani terpisah di bawah).
function isiTabelHadirKustom_(body, nama) {
  body.getTables().forEach(function (t) {
    if (t.getNumRows() === 0) return;
    const semua = t.getText();
    if (semua.indexOf('{{NO}}') !== -1 || semua.indexOf('{{NAMA_PESERTA}}') !== -1) return;
    const hRow = t.getRow(0), h = hRow.getText().toLowerCase();
    if (hRow.getNumCells() < 3 || h.indexOf('nama') === -1 || !(h.indexOf('tanda tangan') !== -1 || h.indexOf('ttd') !== -1)) return;
    while (t.getNumRows() > 1) t.removeRow(1);
    for (let j = 0; j < hRow.getNumCells(); j++) {
      const c = hRow.getCell(j); c.setVerticalAlignment(DocumentApp.VerticalAlignment.CENTER);
      if (c.getNumChildren() > 0) c.getChild(0).asParagraph().setAlignment(DocumentApp.HorizontalAlignment.CENTER);
    }
    const C = DocumentApp.HorizontalAlignment.CENTER, L = DocumentApp.HorizontalAlignment.LEFT;
    nama.forEach(function (n, i) {
      const no = i + 1, row = t.appendTableRow();
      styleCell_(row.appendTableCell(String(no)), C, true);
      styleCell_(row.appendTableCell(String(n)), L, true);
      styleCell_(row.appendTableCell(no + '.'), (no % 2 !== 0) ? C : L, true);   // ganjil: rata tengah, genap: rata kiri
    });
    for (let k = 0; k < 5; k++) {                                                // 5 baris kosong setelah peserta terakhir
      const row = t.appendTableRow();
      styleCell_(row.appendTableCell(''), C, true); styleCell_(row.appendTableCell(''), L, true); styleCell_(row.appendTableCell(''), C, true);
    }
  });
}
function isiPesertaKustom_(body, nama) {
  isiTabelHadirKustom_(body, nama);
  const tables = body.getTables();
  tables.forEach(function (t) {
    for (let r = 0; r < t.getNumRows(); r++) {
      const row = t.getRow(r), txt = row.getText();
      if (txt.indexOf('{{NO}}') === -1 && txt.indexOf('{{NAMA_PESERTA}}') === -1) continue;
      const daftar = nama.length ? nama : ['-'];
      daftar.forEach(function (n, i) {
        const salin = row.copy();
        salin.replaceText('\\{\\{NO\\}\\}', String(i + 1));
        salin.replaceText('\\{\\{NAMA_PESERTA\\}\\}', String(n).replace(/\\/g, '\\\\').replace(/\$/g, '\\$'));
        t.insertTableRow(r + i, salin);
      });
      t.removeRow(r + daftar.length);
      break;
    }
  });
  const esc = function (s) { return String(s).replace(/\\/g, '\\\\').replace(/\$/g, '\\$'); };
  body.replaceText('\\{\\{DAFTAR_PESERTA_BARIS\\}\\}', esc(nama.map(function (n, i) { return (i + 1) + '. ' + n; }).join('\n')));
  body.replaceText('\\{\\{DAFTAR_PESERTA\\}\\}', esc(nama.join(', ')));
  body.replaceText('\\{\\{JUMLAH_PESERTA\\}\\}', String(nama.length));
}

// ==========================================
// 10. GENERATE BERKAS HELPER
// ==========================================
function prosesGenerateBerkas_(idRapat,tipeDokumen,formatOutput) {
  try {
    const settingsRes=getSettings_();
    if (!settingsRes.success) throw new Error("Gagal memuat pengaturan.");
    const settings=settingsRes.data;
    if (!settings.folderId) throw new Error("ID Folder Penyimpanan kosong.");
    const sheetRapat=getSheetOrNull_("Rapat");
    const dataRapat=sheetRapat.getDataRange().getValues();
    let rowIdx=-1,rowData=null;
    for(let i=1;i<dataRapat.length;i++){if(dataRapat[i][COL.RAPAT.ID] && dataRapat[i][COL.RAPAT.ID].toString()===idRapat.toString()){rowIdx=i+1;rowData=dataRapat[i];break;}}
    if (!rowData) throw new Error("Data rapat tidak ditemukan.");
    
    const namaRapat=rowData[COL.RAPAT.NAMA], lokasi=rowData[COL.RAPAT.LOKASI], pengundang=rowData[COL.RAPAT.PENGUNDANG];
    const nosurat=rowData[COL.RAPAT.NOMOR_SURAT], jabatannama=rowData[COL.RAPAT.NAMA_PEJABAT], jabatanttd=rowData[COL.RAPAT.JABATAN_PEJABAT], tglSurat=rowData[COL.RAPAT.TANGGAL_SURAT];
    
    let ps = rowData[COL.RAPAT.PESERTA_NAMA] ? rowData[COL.RAPAT.PESERTA_NAMA].toString() : "";
    let rawNames = ps ? ps.split("|").map(s => s.trim()).filter(Boolean) : [];

    const sheetPgw = getSheetOrNull_("Pegawai");
    const dataPgw = sheetPgw ? sheetPgw.getDataRange().getValues() : [];
    
    let kamusKode = {};
    for (let i = 1; i < dataPgw.length; i++) {
      let nm = dataPgw[i][COL.PEGAWAI.NAMA] ? dataPgw[i][COL.PEGAWAI.NAMA].toString().trim().toLowerCase() : "";
      let kd = dataPgw[i][COL.PEGAWAI.KETERANGAN] ? dataPgw[i][COL.PEGAWAI.KETERANGAN].toString().trim().toLowerCase() : "z";
      if (nm) kamusKode[nm] = kd;
    }

    let listObj = rawNames.map(nama => {
      let key = nama.toLowerCase();
      return {
        namaAsli: nama,
        kode: kamusKode[key] || "z",
        abjadNama: key
      };
    });
    
    listObj.sort((a, b) => {
      if (a.kode < b.kode) return -1;
      if (a.kode > b.kode) return 1;
      if (a.abjadNama < b.abjadNama) return -1;
      if (a.abjadNama > b.abjadNama) return 1;
      return 0;
    });
    const pesertaNama = listObj.map(o => o.namaAsli);

    //const tglIndo=formatTanggalIndonesia_(rowData[COL.RAPAT.TANGGAL]);
    const tglIndo=formatHariTanggalIndo_(rowData[COL.RAPAT.TANGGAL]);
    const jamWIB=formatJamWIB_(rowData[COL.RAPAT.TANGGAL]);
    
    let kustom=null;
    if (tipeDokumen!=="hadir" && tipeDokumen!=="lengkap") {
      kustom=getTemplateKustom_().filter(function(k){return k.kode===String(tipeDokumen);})[0];
      if (!kustom) throw new Error("Jenis template tidak dikenal. Periksa Pengaturan > Template Berkas Tambahan.");
    }
    let templateId=kustom?kustom.templateId:((tipeDokumen==="hadir")?settings.templateHadir:settings.templateLengkap);
    const folder=DriveApp.getFolderById(settings.folderId);
    const jenisNama=kustom?kustom.nama:(tipeDokumen==="hadir"?"Daftar Hadir":"Berkas Lengkap");
    const docName=namaBerkasRapat_(rowData[COL.RAPAT.TANGGAL], nosurat, namaRapat, jenisNama);
    const newFile=DriveApp.getFileById(templateId).makeCopy(docName,folder);
    const doc=DocumentApp.openById(newFile.getId());
    const body=doc.getBody();
    
    body.replaceText("{{JUDUL_RAPAT}}",namaRapat);
    body.replaceText("{{TANGGAL_RAPAT}}",tglIndo);
    body.replaceText("{{JAM_RAPAT}}",jamWIB);
    {   // placeholder tambahan (opsional di template): {{JAM_SELESAI_RAPAT}} dan {{JAM_RAPAT_LENGKAP}}
      const tglMulaiObj = parseDateLoose_(rowData[COL.RAPAT.TANGGAL]);
      const jamAkhirTeks = tglMulaiObj ? jamAkhirRapat_(tglMulaiObj, durasiRapat_(rowData[COL.RAPAT.DURASI])) : '';
      body.replaceText("{{JAM_SELESAI_RAPAT}}", jamAkhirTeks ? jamAkhirTeks + ' WIB' : '');
      body.replaceText("{{JAM_RAPAT_LENGKAP}}", jamAkhirTeks ? jamWIB.replace(' WIB', '') + ' - ' + jamAkhirTeks + ' WIB' : jamWIB);
    }
    body.replaceText("{{TEMPAT_RAPAT}}",lokasi);
    body.replaceText("{{PENGUNDANG_RAPAT}}",pengundang);
    body.replaceText("{{NOMOR_SURAT}}",nosurat||"");
    body.replaceText("{{PEJABAT_TTD}}",jabatanttd||"");
    body.replaceText("{{PEJABAT_NAMA}}",jabatannama||"");
    body.replaceText("{{TANGGAL_SURAT}}",formatTanggalIndonesia_(tglSurat)||"");
    body.replaceText("{{TANGGAL_HIJRIYAH}}", hjUntukDokumen_(rowData, 'RAPAT', 'tanggal_surat', rowData[COL.RAPAT.TANGGAL_SURAT]));      // tanggal surat (Hijriyah)
    body.replaceText("{{TANGGAL_RAPAT_HIJRIYAH}}", hjUntukDokumen_(rowData, 'RAPAT', 'tanggal', rowData[COL.RAPAT.TANGGAL]));
    
    const tables=body.getTables();
    if(kustom){
      isiPesertaKustom_(body, pesertaNama);
    } else if(tipeDokumen==="lengkap"){
      if(tables.length>5){populateTargetTable_(tables[3],"undangan",pesertaNama);populateTargetTable_(tables[5],"hadir",pesertaNama);}
      else throw new Error("Template tidak memiliki cukup tabel.");
    } else if(tipeDokumen==="hadir") {
      if(tables.length>1) populateTargetTable_(tables[1],"hadir",pesertaNama);
      else throw new Error("Template hadir tidak memiliki cukup tabel.");
    }
    doc.saveAndClose();
    jedaJikaPdf_(5000, formatOutput === "pdf" || formatOutput === "both");
    let finalUrl=newFile.getUrl(), msg="Dokumen Docs berhasil dibuat!";
    function setView(f){try{applySharing_(f);}catch(e){}}
    if(formatOutput==="pdf"||formatOutput==="both"){
      const pdfBlob=DriveApp.getFileById(newFile.getId()).getAs('application/pdf');
      const pdfFile=folder.createFile(pdfBlob).setName(docName+".pdf");
      setView(pdfFile);
      if(formatOutput==="pdf"){newFile.setTrashed(true);finalUrl=pdfFile.getUrl();msg="PDF berhasil dibuat!";}
      else{setView(newFile);finalUrl=pdfFile.getUrl();msg="Docs & PDF berhasil dibuat!";}
    } else setView(newFile);
    if (kustom) {
      const lain = parseBerkasLain_(rowData[COL.RAPAT.BERKAS_LAIN]);
      lain[kustom.kode] = finalUrl;
      updateCellById_('Rapat', idRapat, COL.RAPAT.BERKAS_LAIN + 1, JSON.stringify(lain));
      try { ensureHeader_(sheetRapat, COL.RAPAT.BERKAS_LAIN, 'Berkas Lain (JSON)'); } catch (eh) {}
    } else updateCellById_('Rapat', idRapat, (tipeDokumen==="lengkap") ? COL.RAPAT.URL_LENGKAP + 1 : COL.RAPAT.URL_HADIR + 1, finalUrl);
    return { success:true, message:msg, url:finalUrl };
  } catch (e) { logError_('prosesGenerateBerkas', e); return { success: false, message: e.message }; }
}

function populateTargetTable_(t, type, arr){
  if(!t)return;
  while(t.getNumRows()>1) t.removeRow(1);
  let hRow=t.getRow(0);
  for(let j=0;j<hRow.getNumCells();j++){
    let c=hRow.getCell(j);c.setVerticalAlignment(DocumentApp.VerticalAlignment.CENTER);
    if(c.getNumChildren()>0)c.getChild(0).asParagraph().setAlignment(DocumentApp.HorizontalAlignment.CENTER);
  }
  let count=0;
  let isCompact = (type === "hadir");
  
  if(type==="undangan"){
    arr.forEach(n=>{
      n=n.trim();
      if(n!==""){
        count++; let row=t.appendTableRow();
        styleCell_(row.appendTableCell(count.toString()), DocumentApp.HorizontalAlignment.CENTER, isCompact);
        styleCell_(row.appendTableCell(n), DocumentApp.HorizontalAlignment.LEFT, isCompact);
      }
    });
  } else {
    if(arr.length===0){
      let row=t.appendTableRow();
      styleCell_(row.appendTableCell("-"), DocumentApp.HorizontalAlignment.CENTER, isCompact);
      styleCell_(row.appendTableCell("DATA PESERTA KOSONG"), DocumentApp.HorizontalAlignment.LEFT, isCompact);
      styleCell_(row.appendTableCell("-"), DocumentApp.HorizontalAlignment.CENTER, isCompact);
    } else {
      arr.forEach(n=>{
        n=n.trim();
        if(n!==""){
          count++; let row=t.appendTableRow();
          styleCell_(row.appendTableCell(count.toString()), DocumentApp.HorizontalAlignment.CENTER, isCompact);
          styleCell_(row.appendTableCell(n), DocumentApp.HorizontalAlignment.LEFT, isCompact);
          let ttdAlign = (count % 2 !== 0) ? DocumentApp.HorizontalAlignment.LEFT : DocumentApp.HorizontalAlignment.CENTER;
          styleCell_(row.appendTableCell(count.toString() + "."), ttdAlign, isCompact);
        }
      });
    }
    for(let i=0; i<6; i++){
      let row = t.appendTableRow();
      styleCell_(row.appendTableCell(""), DocumentApp.HorizontalAlignment.CENTER, isCompact);
      styleCell_(row.appendTableCell(""), DocumentApp.HorizontalAlignment.LEFT, isCompact);
      styleCell_(row.appendTableCell(""), DocumentApp.HorizontalAlignment.CENTER, isCompact);
    }
  }
}

function styleCell_(cell, hAlign, isCompact=false){
  // 2 panggilan setAttributes (bukan 9 panggilan terpisah per sel) -> pembuatan tabel peserta jauh lebih cepat
  const pad = 2.83, padLR = isCompact ? 6.1 : 6;   // padding atas/bawah 0,1 cm agar baris daftar hadir rapat
  const p = cell.getChild(0).asParagraph();
  try {
    const A = DocumentApp.Attribute, ca = {}, pa = {};
    ca[A.VERTICAL_ALIGNMENT] = DocumentApp.VerticalAlignment.CENTER;
    ca[A.PADDING_TOP] = pad; ca[A.PADDING_BOTTOM] = pad; ca[A.PADDING_LEFT] = padLR; ca[A.PADDING_RIGHT] = padLR;
    pa[A.HORIZONTAL_ALIGNMENT] = hAlign; pa[A.SPACING_BEFORE] = 0; pa[A.SPACING_AFTER] = 0; pa[A.LINE_SPACING] = 1.0;
    cell.setAttributes(ca);
    p.setAttributes(pa);
  } catch (e) {   // cadangan: cara lama
    cell.setVerticalAlignment(DocumentApp.VerticalAlignment.CENTER);
    cell.setPaddingTop(pad); cell.setPaddingBottom(pad); cell.setPaddingLeft(padLR); cell.setPaddingRight(padLR);
    p.setAlignment(hAlign);
    p.setSpacingBefore(0); p.setSpacingAfter(0); p.setLineSpacing(1.0);
  }
}

function formatTanggalIndonesia_(d){
  if(!d)return"-";let dt=new Date(d);if(isNaN(dt.getTime()))return d.toString();
  const bln=["Januari","Februari","Maret","April","Mei","Juni","Juli","Agustus","September","Oktober","November","Desember"];
  return dt.getDate().toString().padStart(2,'0')+" "+bln[dt.getMonth()]+" "+dt.getFullYear();
}

function formatJamWIB_(t){
  if(!t)return"-";
  if(t instanceof Date)return t.getHours().toString().padStart(2,'0')+":"+t.getMinutes().toString().padStart(2,'0')+" WIB";
  let s=t.toString().trim(),m=s.match(/^(\d{1,2}):(\d{2})/);
  return m?m[1].padStart(2,'0')+":"+m[2]+" WIB":s+" WIB";
}

function formatTanggalID_(tgl) {
  /*if (!tgl) return "-";
  const d = new Date(tgl);
  if (isNaN(d)) return "-";
  const bulan = ["Januari","Februari","Maret","April","Mei","Juni","Juli","Agustus","September","Oktober","November","Desember"];
  return d.getDate() + " " + bulan[d.getMonth()] + " " + d.getFullYear(); // <-- sudah dibenerin + nya*/

  if (!tgl) return "-";
  const d = new Date(tgl);
  if (isNaN(d)) return "-";

  const hari = ["Minggu","Senin","Selasa","Rabu","Kamis","Jumat","Sabtu"];
  const bulan = ["Januari","Februari","Maret","April","Mei","Juni","Juli","Agustus","September","Oktober","November","Desember"];

  return hari[d.getDay()] + ", " + d.getDate() + " " + bulan[d.getMonth()] + " " + d.getFullYear();
}

function formatTanggalEN_(tgl) {
 /* if (!tgl) return "-";
  const d = new Date(tgl);
  if (isNaN(d)) return "-";
  // Format Internasional: August 31, 2026
  const options = { year: 'numeric', month: 'long', day: 'numeric' };
  return d.toLocaleDateString('en-US', options);*/

  if (!tgl) return "-";
  const d = new Date(tgl);
  if (isNaN(d)) return "-";

  const day = ["Sunday","Monday","Tuesday","Wednesday","Thursday","Friday","Saturday"];
  const month = ["January","February","March","April","May","June","July","August","September","October","November","December"];

  return day[d.getDay()] + ", " + d.getDate() + " " + month[d.getMonth()] + " " + d.getFullYear();

}

function formatTanggalIDNoDay_(tgl) {
  if (!tgl) return "-";
  const d = new Date(tgl);
  if (isNaN(d)) return "-";

  const bulan = ["Januari","Februari","Maret","April","Mei","Juni","Juli","Agustus","September","Oktober","November","Desember"];
  return d.getDate() + " " + bulan[d.getMonth()] + " " + d.getFullYear();
  // Output: 31 Agustus 2026
}

function formatTanggalENNoDay_(tgl) {
  if (!tgl) return "-";
  const d = new Date(tgl);
  if (isNaN(d)) return "-";

  const month = ["January","February","March","April","May","June","July","August","September","October","November","December"];
  return d.getDate() + " " + month[d.getMonth()] + " " + d.getFullYear();
  // Output: 31 August 2026
}


// ==========================================
// 11. MANAJEMEN USER
// ==========================================
// Kategori akun: Mahasiswa / Dosen / Tendik / Alumni (satu per akun). Kosong = belum ditentukan.
const KATEGORI_AKUN_ = ['Mahasiswa', 'Dosen', 'Tendik', 'Alumni'];
function lynKatNorm_(v) {
  const x = String(v === undefined || v === null ? '' : v).trim().toLowerCase();
  if (!x) return '';
  if (x === 'tenaga kependidikan' || x === 'tenaga kependidikan (tendik)') return 'Tendik';
  return KATEGORI_AKUN_.filter(function (k) { return k.toLowerCase() === x; })[0] || '';
}
const DOMAIN_TANPA_EMAIL_ = '@tanpa-email.simrapat';
function emailNyata_(e) {
  e = String(e || '').trim().toLowerCase();
  return e.indexOf('@') > 0 && e.slice(-DOMAIN_TANPA_EMAIL_.length) !== DOMAIN_TANPA_EMAIL_;
}
function idLoginNorm_(v) {          // '' bila kosong; null bila format tidak valid
  const x = String(v === undefined || v === null ? '' : v).trim().toLowerCase();
  if (!x) return '';
  return /^[a-z0-9][a-z0-9._-]{2,39}$/.test(x) ? x : null;
}
function kunciDariId_(id) { return String(id).toLowerCase() + DOMAIN_TANPA_EMAIL_; }
// Daftar tujuan email: alamat asli dipakai apa adanya; kunci akun tanpa email diganti email kontak (bila ada), selain itu dibuang.
function emailTujuan_(to) {
  const out = [];
  String(to || '').split(/[,;\s]+/).filter(Boolean).forEach(function (a) {
    let x = a;
    if (!emailNyata_(a)) {
      let u = null; try { u = cariUserBaris_(a); } catch (e) {}
      x = u ? String(u.data[COL.USERS.KONTAK] || '').trim() : '';
    }
    if (x && emailNyata_(x) && out.indexOf(x) === -1) out.push(x);
  });
  return out.join(',');
}
function emailTampil_(e) {          // untuk dokumen/tampilan: email asli, atau email kontak, atau '-'
  if (emailNyata_(e)) return String(e);
  try { const u = cariUserBaris_(e); const k = u ? String(u.data[COL.USERS.KONTAK] || '').trim() : ''; return k || '-'; } catch (x) { return '-'; }
}
function cariUserKunciAtauKontak_(email) {   // kunci akun atau email kontak terverifikasi
  const u = cariUserBaris_(email);
  if (u) return u;
  const sh = getSheetOrNull_('Users'), em = String(email).trim().toLowerCase();
  if (!sh || sh.getLastRow() < 2 || !em) return null;
  const data = sh.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][COL.USERS.KONTAK] || '').trim().toLowerCase() === em) return { sheet: sh, row: i + 1, data: data[i] };
  }
  return null;
}
function idLoginDipakai_(id, kecualiKunci) {
  const sh = getSheetOrNull_('Users'); if (!sh || sh.getLastRow() < 2) return false;
  const k = String(kecualiKunci || '').toLowerCase();
  return sh.getDataRange().getValues().slice(1).some(function (r) {
    return String(r[COL.USERS.ID] || '').trim().toLowerCase() === id && String(r[COL.USERS.EMAIL] || '').trim().toLowerCase() !== k;
  });
}
function usersPastikanKolom_(sh) {
  try {
    ['Kategori', 'ID Login', 'Wajib Ganti', 'Email Kontak', 'Prodi Utama', 'Prodi Tambahan', 'Prodi Klaim'].forEach(function (h, i) {
      const c = COL.USERS.KATEGORI + 1 + i;
      if (sh && String(sh.getRange(1, c).getValue() || '').trim() === '') sh.getRange(1, c).setValue(h);
    });
  } catch (e) {}
}
function getDaftarUsers_() {
  try {
    const sheet = getSheetOrNull_("Users");
    if (!sheet) return [];
    const data = sheet.getDataRange().getValues();
    let list = [];
    for (let i=1; i<data.length; i++) {
      if (!data[i][COL.USERS.EMAIL] || data[i][COL.USERS.EMAIL].toString().trim() === "") continue;
      list.push({
  email: data[i][COL.USERS.EMAIL] ? data[i][COL.USERS.EMAIL].toString() : '',
  nama: data[i][COL.USERS.NAMA] ? data[i][COL.USERS.NAMA].toString() : '',
  hp: data[i][COL.USERS.HP] ? data[i][COL.USERS.HP].toString() : '',
  role: data[i][COL.USERS.ROLE] ? data[i][COL.USERS.ROLE].toString() : 'User',
  password: '', // tidak dikirim ke client demi keamanan
  foto: data[i][COL.USERS.FOTO] ? data[i][COL.USERS.FOTO].toString() : '',
  menuAccess: data[i][COL.USERS.MENU] ? data[i][COL.USERS.MENU].toString() : '',
  status: data[i][COL.USERS.STATUS] ? data[i][COL.USERS.STATUS].toString() : 'Aktif',
  kategori: lynKatNorm_(data[i][COL.USERS.KATEGORI]),
  idLogin: String(data[i][COL.USERS.ID] || ''),
  kontak: String(data[i][COL.USERS.KONTAK] || ''),
  prodi: String(data[i][COL.USERS.PRODI] || '').trim(),
  prodi2: String(data[i][COL.USERS.PRODI2] || '').trim(),
  klaim: String(data[i][COL.USERS.KLAIM] || '').trim(),
  prodiNama: prodiNama_(String(data[i][COL.USERS.PRODI] || '').trim()),
  prodi2Nama: String(data[i][COL.USERS.PRODI2] || '').split(',').map(function (x) { return x.trim() ? prodiNama_(x.trim()) : ''; }).filter(String).join(', '),
  klaimNama: prodiNama_(String(data[i][COL.USERS.KLAIM] || '').trim()),
  tanpaEmail: !emailNyata_(data[i][COL.USERS.EMAIL]),
  wajibGanti: String(data[i][COL.USERS.WAJIB] || '').trim().toUpperCase() === 'Y'
});
    }
    return list;
  } catch (e) { logError_('getDaftarUsers', e); return []; }
}

// Aturan Superadmin: akun Admin/Superadmin hanya boleh dikelola Superadmin; Superadmin aktif terakhir tidak boleh hilang.
function cekKelolaRole_(roleLama, roleBaru, email, statusBaru, hapus) {
  const aktor = CURRENT_USER_ || {};
  const tinggi = function (r) { return r === 'Admin' || r === 'Superadmin'; };
  if ((tinggi(roleLama) || tinggi(roleBaru)) && !isSuper_(aktor)) return 'Hanya Superadmin yang dapat mengelola akun Admin atau Superadmin.';
  if (roleLama === 'Superadmin' && (roleBaru !== 'Superadmin' || hapus || (statusBaru && statusBaru !== 'Aktif'))) {
    const sh = getSheetOrNull_('Users'), em = String(email).toLowerCase();
    const lain = sh ? sh.getDataRange().getValues().slice(1).filter(function (r) {
      return String(r[COL.USERS.EMAIL]).trim().toLowerCase() !== em && String(r[COL.USERS.ROLE]).trim() === 'Superadmin' && String(r[COL.USERS.STATUS] || 'Aktif').trim() === 'Aktif';
    }).length : 0;
    if (!lain) return 'Tidak dapat menghapus/menurunkan/menonaktifkan Superadmin aktif terakhir.';
  }
  return '';
}
function simpanUser_(formData) {
  try {
    if (VALID_ROLES_.indexOf(formData.role) === -1) return { success:false, message:"Role tidak valid." };
    const kategoriIn = String(formData.kategori || '').trim();
    const kategoriBaru = lynKatNorm_(kategoriIn);
    if (kategoriIn && !kategoriBaru) return { success:false, message:"Kategori harus Mahasiswa, Dosen, Tendik, atau Alumni." };
    const idBaru = idLoginNorm_(formData.idLogin);
    if (idBaru === null) return { success:false, message:"ID Login 3–40 karakter: huruf, angka, titik, garis bawah, atau strip." };
    if (!formData.editEmail) {
      formData.email = String(formData.email || '').trim();
      if (!formData.email) { if (!idBaru) return { success:false, message:"Isi email atau ID Login." }; formData.email = kunciDariId_(idBaru); }
    }
    const pwTrim = String(formData.password || '').trim();
    if (!formData.editEmail && pwTrim.length < MIN_PASSWORD_LENGTH_) return { success:false, message:"Password minimal " + MIN_PASSWORD_LENGTH_ + " karakter." };
    if (formData.editEmail && pwTrim && pwTrim.length < MIN_PASSWORD_LENGTH_) return { success:false, message:"Password baru minimal " + MIN_PASSWORD_LENGTH_ + " karakter." };
    let sheet = getSheetOrNull_("Users");
    if (!sheet) {
      sheet = getSpreadsheet_().insertSheet("Users");
      sheet.appendRow(["Email","Nama","No HP","Role","Password","Foto URL","Menu Access","Status","Timestamp","Kategori","ID Login","Wajib Ganti","Email Kontak"]);
    }
    const ts = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");
    usersPastikanKolom_(sheet);
    const data = sheet.getDataRange().getValues();
    if (formData.editEmail) {
      for (let i=1; i<data.length; i++) {
        if (data[i][COL.USERS.EMAIL] && data[i][COL.USERS.EMAIL].toString().toLowerCase() === formData.editEmail.toLowerCase()) {
          const galat = cekKelolaRole_(String(data[i][COL.USERS.ROLE]).trim(), formData.role, formData.editEmail, '', false);
          if (galat) return { success:false, message: galat };
          sheet.getRange(i+1, 2).setValue(formData.nama);
          sheet.getRange(i+1, 3).setValue(formData.hp);
          sheet.getRange(i+1, 4).setValue(formData.role);
          if (formData.password && formData.password.trim().length >= MIN_PASSWORD_LENGTH_) {
            sheet.getRange(i+1, 5).setValue(hashPasswordV2_(formData.password.trim()));
          }
          sheet.getRange(i+1, 6).setValue(formData.foto);
          sheet.getRange(i+1, 7).setValue(formData.role === 'Admin' && !String(formData.menuAccess || '').trim() ? MENU_ADMIN_DEFAULT_ : formData.menuAccess);
          sheet.getRange(i+1, 9).setValue(ts);
          sheet.getRange(i+1, COL.USERS.KATEGORI + 1).setValue(kategoriBaru);
          if (formData.prodi !== undefined) { const pr = prodiNormUser_(formData.prodi, formData.prodi2); sheet.getRange(i+1, COL.USERS.PRODI + 1, 1, 2).setValues([[pr.utama, pr.tambahan]]); }
          if (formData.idLogin !== undefined) {
            if (idBaru && idLoginDipakai_(idBaru, formData.editEmail)) return { success:false, message:"ID Login sudah dipakai akun lain." };
            sheet.getRange(i+1, COL.USERS.ID + 1).setValue(idBaru);
          }
          if (formData.password && formData.password.trim().length >= MIN_PASSWORD_LENGTH_ && String(formData.editEmail).toLowerCase() !== String(CURRENT_USER_.email).toLowerCase()) sheet.getRange(i+1, COL.USERS.WAJIB + 1).setValue('Y');
          if (String(formData.editEmail).toLowerCase() !== String(CURRENT_USER_.email).toLowerCase()) revokeUserSessions_(formData.editEmail);
          return { success:true, message:"Data user berhasil diperbarui." };
        }
      }
      return { success:false, message:"User tidak ditemukan untuk diupdate." };
    } else {
      const galatBaru = cekKelolaRole_('', formData.role, formData.email, '', false);
      if (galatBaru) return { success:false, message: galatBaru };
      if (idBaru && idLoginDipakai_(idBaru, '')) return { success:false, message:"ID Login sudah dipakai akun lain." };
      for (let i=1; i<data.length; i++) {
        if (data[i][COL.USERS.EMAIL] && data[i][COL.USERS.EMAIL].toString().toLowerCase() === formData.email.toLowerCase()) {
          return { success:false, message:"Email sudah terdaftar." };
        }
      }
      sheet.appendRow([
        formData.email, formData.nama, formData.hp, formData.role,
        hashPasswordV2_(formData.password), formData.foto, (formData.role === 'Admin' && !String(formData.menuAccess || '').trim() ? MENU_ADMIN_DEFAULT_ : formData.menuAccess),
        formData.status || 'Aktif', ts, kategoriBaru, idBaru, 'Y', '', prodiNormUser_(formData.prodi, formData.prodi2).utama, prodiNormUser_(formData.prodi, formData.prodi2).tambahan
      ]);
      return { success:true, message:"User baru berhasil ditambahkan." };
    }
  } catch (e) { logError_('simpanUser', e); return { success: false, message: e.message }; }
}

function updateUserStatus_(email, newStatus) {
  try {
    if (String(email).toLowerCase() === String(CURRENT_USER_.email).toLowerCase() && newStatus !== 'Aktif')
      return { success:false, message:"Tidak dapat menonaktifkan akun sendiri." };
    const sheet = getSheetOrNull_("Users");
    if (!sheet) throw new Error("Sheet Users tidak ditemukan.");
    const data = sheet.getDataRange().getValues();
    for (let i=1; i<data.length; i++) {
      if (data[i][COL.USERS.EMAIL] && data[i][COL.USERS.EMAIL].toString().toLowerCase() === email.toLowerCase()) {
        const galat = cekKelolaRole_(String(data[i][COL.USERS.ROLE]).trim(), String(data[i][COL.USERS.ROLE]).trim(), email, newStatus, false);
        if (galat) return { success:false, message: galat };
        sheet.getRange(i+1, 8).setValue(newStatus);
        if (newStatus !== 'Aktif') revokeUserSessions_(email);
        return { success:true, message:"Status user diperbarui." };
      }
    }
    return { success:false, message:"User tidak ditemukan." };
  } catch (e) { logError_('updateUserStatus', e); return { success: false, message: e.message }; }
}

function hapusUser_(email) {
  try {
    if (String(email).toLowerCase() === String(CURRENT_USER_.email).toLowerCase())
      return { success:false, message:"Tidak dapat menghapus akun sendiri." };
    const sheet = getSheetOrNull_("Users");
    if (!sheet) throw new Error("Sheet Users tidak ditemukan.");
    const data = sheet.getDataRange().getValues();
    for (let i=1; i<data.length; i++) {
      if (data[i][COL.USERS.EMAIL] && data[i][COL.USERS.EMAIL].toString().toLowerCase() === email.toLowerCase()) {
        const galat = cekKelolaRole_(String(data[i][COL.USERS.ROLE]).trim(), String(data[i][COL.USERS.ROLE]).trim(), email, '', true);
        if (galat) return { success:false, message: galat };
        sheet.deleteRow(i+1);
        revokeUserSessions_(email);
        return { success:true, message:"User berhasil dihapus." };
      }
    }
    return { success:false, message:"User tidak ditemukan." };
  } catch (e) { logError_('hapusUser', e); return { success: false, message: e.message }; }
}


// ==========================================
// IMPOR AKUN USER (massal)
// ==========================================
const IMPOR_MENU_STAF_ = 'dashboard,input-form,generate-berkas,kalender-reminder,laporan-export,notulen,st-input,st-generate,st-monitoring,nomor-surat,ruang,kelompok,st-panitia-input,st-panitia-list';
const IMPOR_PROFIL_ = {
  pemohon: 'layanan-beranda,layanan-tiket',
  petugas: 'layanan-beranda,layanan-tiket,layanan-antrean',
  pejabat: 'layanan-beranda,layanan-tiket,layanan-antrean',
  pengelola: 'layanan-beranda,layanan-tiket,layanan-antrean,layanan-kelola,layanan-laporan',
  legalisasi: 'layanan-beranda,layanan-tiket,layanan-legal-antrean',
  pengelola_legalisasi: 'layanan-beranda,layanan-tiket,layanan-legal-antrean,layanan-legal-kelola,layanan-laporan',
  staf: IMPOR_MENU_STAF_
};
function imporPasswordAcak_() {
  const abjad = 'abcdefghjkmnpqrstuvwxyzABCDEFGHJKMNPQRSTUVWXYZ23456789';
  let out = '';
  for (let i = 0; i < 10; i++) out += abjad.charAt(Math.floor(Math.random() * abjad.length));
  return out;
}
function importUsers_(user, rows, opsi) {
  opsi = opsi || {};
  rows = Array.isArray(rows) ? rows : [];
  if (!rows.length) return { success: false, message: 'Tidak ada baris untuk diimpor.' };
  if (rows.length > 60) return { success: false, message: 'Maksimal 60 baris per permintaan.' };
  const dryRun = opsi.simulasi === true;
  let sheet = getSheetOrNull_('Users');
  if (!sheet) { sheet = getSpreadsheet_().insertSheet('Users'); sheet.appendRow(['Email', 'Nama', 'No HP', 'Role', 'Password', 'Foto URL', 'Menu Access', 'Status', 'Timestamp', 'Kategori', 'ID Login', 'Wajib Ganti', 'Email Kontak']); }
  if (!dryRun) usersPastikanKolom_(sheet);
  const ada = {}, adaId = {};
  if (sheet.getLastRow() > 1) sheet.getDataRange().getValues().slice(1).forEach(function (r) { const e = String(r[COL.USERS.EMAIL] || '').trim().toLowerCase(); if (e) ada[e] = 1; const d = String(r[COL.USERS.ID] || '').trim().toLowerCase(); if (d) adaId[d] = 1; });
  const ts = nowStr_(), hasil = [];
  let ok = 0;
  rows.forEach(function (r, i) {
    const baris = Number(r && r.baris) || (i + 1);
    const res = { baris: baris, email: '', nama: '', role: '', status: 'gagal', pesan: '', password: '' };
    try {
      let email = String((r && r.email) || '').trim().toLowerCase();
      const idIn = String((r && (r.idLogin || r.id)) || '').trim(), idLogin = idLoginNorm_(idIn);
      const nama = String((r && r.nama) || '').trim().replace(/\s+/g, ' ').slice(0, 100);
      const hp = String((r && r.hp) || '').trim().replace(/[^\d+\-\s]/g, '').slice(0, 20);
      const kategoriIn = String((r && r.kategori) || '').trim();
      const kategori = lynKatNorm_(kategoriIn);
      const roleIn = String((r && r.role) || '').trim().toLowerCase();
      const role = roleIn ? VALID_ROLES_.filter(function (x) { return x.toLowerCase() === roleIn; })[0] : 'User';
      let profil = String((r && r.profil) || '').trim().toLowerCase();
      const stIn = String((r && r.status) || '').trim().toLowerCase();
      const status = !stIn || stIn === 'aktif' ? 'Aktif' : (stIn === 'nonaktif' || stIn === 'non-aktif' ? 'Nonaktif' : '');
      let pw = String((r && r.password) || '').trim();
      res.email = emailNyata_(email) ? email : ''; res.nama = nama; res.role = role || String((r && r.role) || '');
      if (idLogin === null) throw new Error('ID Login 3–40 karakter: huruf, angka, titik, garis bawah, atau strip.');
      if (!email) { if (!idLogin) throw new Error('Isi email atau ID Login.'); email = kunciDariId_(idLogin); res.email = ''; }
      else if (!emailValid_(email)) throw new Error('Format email tidak valid.');
      else if (!emailNyata_(email)) throw new Error('Domain email ini dicadangkan sistem.');
      res.idLogin = idLogin || '';
      if (idLogin && adaId[idLogin]) throw new Error('ID Login sudah dipakai' + (adaId[idLogin] === 2 ? ' (duplikat dalam berkas).' : '.'));
      if (!nama) throw new Error('Nama wajib diisi.');
      if (!role) throw new Error('Role "' + (r && r.role) + '" tidak valid (Superadmin/Admin/User/Viewer).');
      if (!status) throw new Error('Status harus Aktif atau Nonaktif.');
      if (kategoriIn && !kategori) throw new Error('Kategori "' + kategoriIn + '" tidak valid (Mahasiswa/Dosen/Tendik/Alumni).');
      if (ada[email]) throw new Error('Email sudah terdaftar' + (ada[email] === 2 ? ' (duplikat dalam berkas).' : '.'));
      const galat = cekKelolaRole_('', role, email, '', false);
      if (galat) throw new Error(galat);
      if (!profil) profil = role === 'User' ? 'pemohon' : 'staf';
      if (!IMPOR_PROFIL_[profil]) throw new Error('Profil akses "' + profil + '" tidak dikenal (pemohon/petugas/pejabat/pengelola/staf).');
      if (role === 'Viewer' && profil !== 'staf' && profil !== 'pemohon') profil = 'staf';
      let otomatis = false;
      if (!pw) { pw = imporPasswordAcak_(); otomatis = true; }
      else if (pw.length < MIN_PASSWORD_LENGTH_) throw new Error('Password minimal ' + MIN_PASSWORD_LENGTH_ + ' karakter.');
      ada[email] = 2; if (idLogin) adaId[idLogin] = 2;
      if (!dryRun) {
        sheet.appendRow([email, nama, hp, role, hashPasswordV2_(pw), '', IMPOR_PROFIL_[profil], status, ts, kategori, idLogin, 'Y', '']);
        if (opsi.kirimEmail === true && status === 'Aktif' && emailNyata_(email)) {
          const url = (function () { try { return ScriptApp.getService().getUrl(); } catch (e) { return ''; } })();
          kirimEmailAman_(email, '[SIMRAPAT] Akun Anda telah dibuat', 'Akun SIMRAPAT Anda telah dibuat. Email: ' + email + '. Password sementara: ' + pw + '. ' + url,
            emailKodeHtml_('Akun SIMRAPAT Anda', nama, 'Akun Anda telah dibuat. Masuk dengan email ' + email + ' dan password sementara berikut, lalu segera ganti password Anda.', pw, 'Demi keamanan, jangan bagikan password ini.', { kategori: 'Akun', tombol: url ? [{ teks: 'Buka aplikasi', url: url }] : undefined, peringatan: 'Wajib ganti password saat pertama kali masuk. Password sementara ini tidak berlaku lagi setelahnya.' }));
        }
      }
      res.status = dryRun ? 'siap' : 'berhasil';
      res.pesan = (otomatis ? 'Password dibuat otomatis. ' : '') + 'Profil akses: ' + profil + '.';
      res.password = otomatis ? pw : '';
      res.profil = profil; res.kategori = kategori; ok++;
    } catch (e) { res.pesan = String(e.message || e).replace(/^Error:\s*/, ''); }
    hasil.push(res);
  });
  return { success: true, simulasi: dryRun, berhasil: ok, gagal: hasil.length - ok, hasil: hasil };
}

// ==========================================
// 12. UPDATE PROFILE
// ==========================================
function updateUserProfile_(email, formData) {
  try {
    const pwNew = String((formData && formData.password) || '').trim();
    if (pwNew && pwNew.length < MIN_PASSWORD_LENGTH_) return { success:false, message:"Password baru minimal " + MIN_PASSWORD_LENGTH_ + " karakter." };
    const sheet = getSheetOrNull_("Users");
    if (!sheet) throw new Error("Sheet Users tidak ditemukan.");
    const data = sheet.getDataRange().getValues();
    for (let i=1; i<data.length; i++) {
      if (data[i][COL.USERS.EMAIL] && data[i][COL.USERS.EMAIL].toString().toLowerCase() === email.toLowerCase()) {
        if (formData.nama) sheet.getRange(i+1, 2).setValue(formData.nama);
        if (formData.hp !== undefined) sheet.getRange(i+1, 3).setValue(formData.hp);
        if (formData.foto !== undefined) sheet.getRange(i+1, 6).setValue(formData.foto);
        if (formData.password && formData.password.trim().length >= MIN_PASSWORD_LENGTH_) {
            sheet.getRange(i+1, 5).setValue(hashPasswordV2_(formData.password.trim()));
          }
        return { success:true, message:"Profil berhasil diperbarui." };
      }
    }
    return { success:false, message:"User tidak ditemukan." };
  } catch (e) { logError_('updateUserProfile', e); return { success: false, message: e.message }; }
}

// ==========================================
// 13. IZIN & HELPER
// ==========================================
function paksaIzinGoogleDrive() { assertOwnerRun_(); DriveApp.getFiles(); DocumentApp.create("Dokumen Test Pancingan"); }
function pancingIzinAksesEmail() { assertOwnerRun_();
  const emailTujuan = Session.getActiveUser().getEmail();
  try {
    MailApp.sendEmail({to: emailTujuan, subject: "Pancingan Izin", body: "Sukses aktif!"});
    Logger.log("Selesai dikirim ke: " + emailTujuan);
  } catch (err) { Logger.log("Gagal: " + err.toString()); }
}
function paksaOtorisasi() { assertOwnerRun_(); try { DriveApp.getRootFolder(); DocumentApp.create("Dokumen Pancingan"); } catch (e) {} }
function testDriveAccess() { assertOwnerRun_(); try { Logger.log("Berhasil akses folder: " + DriveApp.getRootFolder().getName()); } catch(e) {} }

function formatHariTanggalIndo_(dateObj) {
  if (!dateObj) return '-';
  let d = new Date(dateObj);
  if (isNaN(d.getTime())) return dateObj;

  const namaHari = ["Minggu", "Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu"];
  const namaBulan = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli", "Agustus", "September", "Oktober", "November", "Desember"];

  let hari = namaHari[d.getDay()];
  let tanggal = ('0' + d.getDate()).slice(-2);
  let bulan = namaBulan[d.getMonth()];
  let tahun = d.getFullYear();

  return `${hari}, ${tanggal} ${bulan} ${tahun}`;
}
// ====================================================================
// FUNGSI BACKEND SURAT TUGAS
// ====================================================================
// ====================================================================
// FUNGSI BACKEND SURAT TUGAS
// ====================================================================
function simpanDataSuratTugas_(payload) {
  try {
    let sheet = getSheetOrNull_("Surat_Tugas");
    
    // 1. Tentukan Jenis Template & Timestamp terlebih dahulu
    let jml = parseInt(payload.jumlahPeserta) || 0;
    let jenisTmpl = "1_Orang";
    if (jml > 1 && jml <= 5) jenisTmpl = "2_5_Orang";
    if (jml > 5) jenisTmpl = "Massal";
    
    const s = getSettings_().data || {};
    const ts = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");

    // 2. Buat Sheet dan Header jika belum ada (Perbaikan Bug ReferenceError)
    if (!sheet) {
      sheet = getSpreadsheet_().insertSheet("Surat_Tugas");
      // Hanya masukkan baris Header, bukan data variabel
      sheet.appendRow([
        "ID Surat", "Nomor Surat", "Tanggal Surat", "Judul Kegiatan", "Tanggal Mulai", "Tanggal Selesai", 
        "Penyelenggara", "Tempat", "Nama Peminta", "Email Peminta", 
        "Nama Peserta", "Email Peserta", "Jml Peserta", "Jenis Template", "URL Flyer", "URL Docs", "URL PDF", 
        "Status Penugasan", "Status Email", "Status Reminder", "URL Bukti Laporan", "Timestamp", 
        "NIK Peserta", "Peran","NIK Pejabat", "Nama Pejabat", "Jabatan Pejabat" , "Bahasa"  // <-- tambahan
      ]);
    }

    if (!payload.judul || !payload.tglMulai) throw new Error("Judul kegiatan dan Tanggal Mulai wajib diisi.");
    const jamM = normJam_(payload.jamMulai), jamS = normJam_(payload.jamSelesai);
    if (!jamM) throw new Error("Jam mulai tugas wajib diisi (format HH:mm).");
    if (payload.jamSelesai && !jamS) throw new Error("Format jam selesai tidak valid (HH:mm).");
    const errRentang = validasiRentangTugas_(payload.tglMulai, payload.tglSelesai, jamM, jamS);
    if (errRentang) throw new Error(errRentang);

    // 3. Generate ID Surat Tugas (ST-YYYYMMDD-001)
    let tglMulaiStr = payload.tglMulai.replace(/-/g, ""); // "20260625"
    const prefix = "ST-" + tglMulaiStr + "-";
    
    const dataAll = sheet.getDataRange().getValues();
    let maxSeq = 0;
    for (let i = 1; i < dataAll.length; i++) {
      let rowId = dataAll[i][COL.ST.ID] ? dataAll[i][COL.ST.ID].toString() : "";
      if (rowId.startsWith(prefix)) {
        let num = parseInt(rowId.substring(prefix.length), 10);
        if (!isNaN(num) && num > maxSeq) maxSeq = num;
      }
    }
    const newId = prefix + String(maxSeq + 1).padStart(3, "0");

    // 4. Simpan File Flyer ke Drive (Jika Ada)
    let urlFlyer = "";
    if (payload.fileFlyer && payload.fileFlyer.bytesBase64) {
      if (!s.stFolderFlyer) throw new Error("ID Folder Drive lampiran Flyer belum disetting di menu Pengaturan!");
      let folderTarget = DriveApp.getFolderById(s.stFolderFlyer);
      let blob = Utilities.newBlob(Utilities.base64Decode(payload.fileFlyer.bytesBase64), payload.fileFlyer.mimeType, "Flyer_" + newId + "_" + payload.fileFlyer.name);
      let savedFile = folderTarget.createFile(blob);
      applySharing_(savedFile);
      urlFlyer = savedFile.getUrl();
    }

    // 5. Masukkan baris baru ke Sheet Surat_Tugas
    pastikanKolomTeks_(sheet, COL.ST.JAM_MULAI, 'Jam Mulai'); pastikanKolomTeks_(sheet, COL.ST.JAM_SELESAI, 'Jam Selesai');
    ensureMaxColumns_(sheet, COL.ST.ZONA + 1); ensureHeader_(sheet, COL.ST.ZONA, 'Zona Waktu');
    ensureHeader_(sheet, COL.ST.TAGIH_TERAKHIR, 'Tagihan Laporan Terakhir'); ensureHeader_(sheet, COL.ST.TAGIH_JUMLAH, 'Jumlah Tagihan');
    sheet.appendRow([
  newId,                          // A
  payload.nomor || "",            // B
  payload.tglSurat || "",         // C
  payload.judul || "",            // D
  payload.tglMulai || "",         // E
  payload.tglSelesai || "",       // F
  payload.penyelenggara || "",    // G
  payload.tempat || "",           // H
  payload.pemintaNama || "",      // I
  payload.pemintaEmail || "",     // J
  payload.pesertaNama || "",      // K
  payload.pesertaEmail || "",     // L
  jml,                            // M
  jenisTmpl,                      // N
  urlFlyer,                       // O
  "",                             // P (Docs)
  "",                             // Q (PDF)
  "Direncanakan",                 // R
  "Belum Dikirim",                // S
  "Belum",                        // T
  "",                             // U
  ts,                             // V
  payload.pesertaNik || "",       // W
  payload.peran || "",            // X
  payload.pejabatNik || "",       // Y ← baru
  payload.pejabatNama || "" ,      // Z ← baru
  payload.pejabatJabatan || "",   // AA
  payload.bahasa || "ID",         // AB
  "", "",                         // AC, AD (tagihan laporan: diisi otomasi / tombol Tagih)
  jamM, jamS,                     // AE, AF (jam mulai wajib, jam selesai opsional)
  normZona_(payload.zona)         // AG (zona waktu: WIB/WITA/WIT, bawaan WIB)
]);
    hjTulis_(sheet, sheet.getLastRow(), 'ST', { tgl_surat: payload.tglSurat || '', tgl_mulai: payload.tglMulai || '', tgl_selesai: payload.tglSelesai || '' }, payload.hijri);

    return { success: true, message: "Surat Tugas berhasil didaftarkan dengan ID: " + newId };
  } catch (e) { logError_('simpanDataSuratTugas', e); return { success: false, message: e.message }; }
}

function generateDokumenST_(idSuratTugas, format, bahasa, hideTable4, denganTtd) {
  // format: 'pdf' atau 'docs'
  // bahasa: 'ID' atau 'EN' (default 'ID')
  try {
    const sheet = getSheetOrNull_("Surat_Tugas");
    if (!sheet) throw new Error("Sheet 'Surat_Tugas' tidak ditemukan!");
    const data = sheet.getDataRange().getValues();
    const settingsRes = getSettings_();
    if (!settingsRes.success) throw new Error("Gagal memuat pengaturan sistem.");
    const s = settingsRes.data;

    let rowIdx = -1;
    for (let i = 1; i < data.length; i++) {
      if (data[i][COL.ST.ID] && data[i][COL.ST.ID].toString() === idSuratTugas.toString()) { rowIdx = i; break; }
    }
    if (rowIdx === -1) throw new Error("Data Surat Tugas tidak ditemukan!");

    const row = data[rowIdx];
    const jenisTmpl = row[COL.ST.JENIS_TEMPLATE] ? row[COL.ST.JENIS_TEMPLATE].toString() : "1_Orang";
    
    // Jika bahasa tidak dikirim, ambil dari database (kolom AB = 27)
    if (!bahasa) {
      bahasa = row[COL.ST.BAHASA] ? row[COL.ST.BAHASA].toString() : 'ID';
    }
    
    // Pilih template berdasarkan jenis dan bahasa
    let templateId = "";
    if (jenisTmpl === "1_Orang") {
      templateId = (bahasa === 'EN') ? s.stTmpl1_EN : s.stTmpl1;
    } else if (jenisTmpl === "2_5_Orang") {
      templateId = (bahasa === 'EN') ? s.stTmpl5_EN : s.stTmpl5;
    } else { // Massal
      templateId = (bahasa === 'EN') ? s.stTmplMassal_EN : s.stTmplMassal;
    }
    
    if (!templateId) throw new Error("ID Template Surat Tugas (" + jenisTmpl + ", " + bahasa + ") belum disetting di Pengaturan!");
    if (!s.stFolderGen) throw new Error("ID Folder Drive hasil generate belum disetting di Pengaturan!");

    denganTtd = denganTtd === true || denganTtd === 'true';
    if (denganTtd && format !== 'pdf') throw new Error("Versi bertanda tangan hanya tersedia dalam format PDF.");
    const ttdBlob = denganTtd ? ttdBlobPejabat_(row[COL.ST.PEJABAT_NAMA], row[COL.ST.PEJABAT_NIK]) : null;

    // Ambil nomor surat, default "-"
    let nomorSurat = row[COL.ST.NOMOR] ? row[COL.ST.NOMOR].toString() : "-";
    // Ganti karakter yang tidak valid untuk nama file (spasi, /, \, :, *, ?, ", <, >, |)
    let cleanNomor = nomorSurat.replace(/[\/\\:*?"<>|]/g, "_");
    // Format nama file
    let fileNameBase = tahunDariNomor_(nomorSurat, row[COL.ST.TGL_SURAT]) + " - " + bahasa + " - " + cleanNomor + " - " + idSuratTugas;
    const pemintaPendek = namaPemintaPendek_(row[COL.ST.PEMINTA_NAMA]);     // nama peminta tanpa gelar di belakang koma pertama
    if (pemintaPendek) fileNameBase += " - " + pemintaPendek;

    const folderTarget = DriveApp.getFolderById(s.stFolderGen);
    const copyFile = DriveApp.getFileById(templateId).makeCopy(fileNameBase, folderTarget);
    const doc = DocumentApp.openById(copyFile.getId());
    const body = doc.getBody();

    // Sembunyikan tabel ke-4 jika checkbox dicentang
    const adaTtdAwal = adaTtdPlaceholder_(doc);      // sebelum tabel "Mengetahui" dihapus
    if (hideTable4) {
      hideFourthTable_(body);
    }

    // ========== DATA PESERTA DENGAN SORTING ==========
    const pesertaNamaArrRaw = row[COL.ST.PESERTA_NAMA] ? row[COL.ST.PESERTA_NAMA].toString().split("|").map(x => x.trim()).filter(Boolean) : [];
    const pesertaNikArrRaw = row[COL.ST.PESERTA_NIK] ? row[COL.ST.PESERTA_NIK].toString().split("|").map(x => x.trim()) : [];
    
    // Ambil mapping kode pegawai
    const kodeMap = getPegawaiKodeMap_();
    let pesertaList = [];
    for (let i = 0; i < pesertaNamaArrRaw.length; i++) {
      const nama = pesertaNamaArrRaw[i] || '';
      const nik = (pesertaNikArrRaw[i] && pesertaNikArrRaw[i] !== '') ? pesertaNikArrRaw[i] : '-';
      const kode = kodeMap[nama] || 'ZZZ';
      pesertaList.push({ nama, nik, kode });
    }

    pesertaList.sort((a, b) => {
      if (a.kode < b.kode) return -1;
      if (a.kode > b.kode) return 1;
      return a.nama.localeCompare(b.nama);
    });

    const pesertaNamaArr = pesertaList.map(p => p.nama);
    const pesertaNikArr = pesertaList.map(p => p.nik);

    // Replace placeholder umum
    // Pilih format berdasarkan bahasa
    let fmtTanggal = (bahasa === 'EN')? formatTanggalEN_ : formatTanggalID_;

    const tM = parseDateLoose_(row[COL.ST.TGL_MULAI]), tS = parseDateLoose_(row[COL.ST.TGL_SELESAI]);
    const satuHari = !tS || !tM || tS.getTime() === tM.getTime();   // tanggal selesai kosong/sama = tugas satu hari
    isiPlaceholderTugas_(body, { teksMulai: fmtTanggal(row[COL.ST.TGL_MULAI]), teksSelesai: satuHari ? '' : fmtTanggal(row[COL.ST.TGL_SELESAI]),
      jamMulai: normJam_(row[COL.ST.JAM_MULAI]), jamSelesai: normJam_(row[COL.ST.JAM_SELESAI]), zona: normZona_(row[COL.ST.ZONA]) });

    // Untuk TANGGAL_ST pakai format tanpa hari
    let fmtTanggalNoDay = (bahasa === 'EN')? formatTanggalENNoDay_ : formatTanggalIDNoDay_;
    body.replaceText("{{TANGGAL_ST}}", fmtTanggalNoDay(row[COL.ST.TGL_SURAT]));
    body.replaceText("{{TANGGAL_HIJRIYAH}}", hjUntukDokumen_(row, 'ST', 'tgl_surat', row[COL.ST.TGL_SURAT]));            // tanggal surat (Hijriyah)
    body.replaceText("{{TANGGAL_MULAI_HIJRIYAH}}", hjUntukDokumen_(row, 'ST', 'tgl_mulai', row[COL.ST.TGL_MULAI]));
    body.replaceText("{{TANGGAL_SELESAI_HIJRIYAH}}", hjUntukDokumen_(row, 'ST', 'tgl_selesai', row[COL.ST.TGL_SELESAI]));

    body.replaceText("{{NOMOR_ST}}", row[COL.ST.NOMOR] ? row[COL.ST.NOMOR].toString() : "-");
    //body.replaceText("{{TANGGAL_ST}}", formatTanggalIndonesia_(row[COL.ST.TGL_SURAT]));
    body.replaceText("{{JUDUL_PENUGASAN}}", row[COL.ST.JUDUL] ? row[COL.ST.JUDUL].toString() : "-");
    //body.replaceText("{{TANGGAL_MULAI_ST}}", formatTanggalIndonesia_(row[COL.ST.TGL_MULAI]));
    //body.replaceText("{{TANGGAL_SELESAI_ST}}", formatTanggalIndonesia_(row[COL.ST.TGL_SELESAI]));
    body.replaceText("{{PENYELENGGARA}}", row[COL.ST.PENYELENGGARA] ? row[COL.ST.PENYELENGGARA].toString() : "-");
    body.replaceText("{{TEMPAT_PENUGASAN}}", row[COL.ST.TEMPAT] ? row[COL.ST.TEMPAT].toString() : "-");
    body.replaceText("{{NAMA_PEJABAT_ST}}", row[COL.ST.PEJABAT_NAMA] ? row[COL.ST.PEJABAT_NAMA].toString() : "-"); // Nama Pejabat
    body.replaceText("{{JABATAN_ST}}", row[COL.ST.PEJABAT_JABATAN] ? row[COL.ST.PEJABAT_JABATAN].toString() : "-"); // Jabatan Pejabat
    body.replaceText("{{NIK_PEJABAT_ST}}", row[COL.ST.PEJABAT_NIK] ? row[COL.ST.PEJABAT_NIK].toString() : "-"); // NIK Pejabat
    body.replaceText("{{PESERTA_ST_PERSONAL}}", row[COL.ST.PESERTA_NAMA] ? row[COL.ST.PESERTA_NAMA].toString() : "-");
    body.replaceText("{{NIK_PESERTA_ST_PERSONAL}}", row[COL.ST.PESERTA_NIK] ? row[COL.ST.PESERTA_NIK].toString() : "-");

    // ========== LOGIKA TABEL PESERTA (BERDASARKAN JENIS TEMPLATE) ==========
    if (jenisTmpl === "1_Orang") {
      // Jika 1 orang, bersihkan placeholder daftar peserta jika ada, abaikan pemrosesan tabel massal
      body.replaceText("{{DAFTAR_PESERTA}}", "");
    } else {
      // Jika lebih dari 1 orang (2_5_Orang atau Massal), proses tabel peserta seperti biasa
      /*let tables = body.getTables();
      let targetTable = null;
      const idHeader = "nik/nim/nidn/nuptk";
      
      // 1. Cari tabel dengan 3 kolom dan header yang sesuai
      for (let t = 0; t < tables.length; t++) {
        let table = tables[t];
        if (table.getNumRows() === 0) continue;
        let firstRow = table.getRow(0);
        let numCols = firstRow.getNumCells();
        if (numCols === 3) {
          let headerText = firstRow.getText().toLowerCase();
          let hasNo = headerText.includes("no");
          let hasNama = headerText.includes("nama");
          let hasId = headerText.includes(idHeader);

          if (hasNo && hasNama && hasId) {
            targetTable = table;
            break;
          }
        }
      }*/

let tables = body.getTables();
let targetTable = null;

// 1. Cari tabel dengan 3 kolom dan header yang sesuai - SUPPORT ID & EN
const headersID = { no: "no", nama: "nama", id: "nik/nim/nidn/nuptk" };
const headersEN = { no: "no", nama: "name", id: "nik/nim/nidn" }; // template EN biasanya pakai "Name" dan "NIK"

for (let t = 0; t < tables.length; t++) {
  let table = tables[t];
  if (table.getNumRows() === 0) continue;
  let firstRow = table.getRow(0);
  let numCols = firstRow.getNumCells();
  if (numCols === 3) {
    let headerText = firstRow.getText().toLowerCase();

    // Cek versi ID
    let matchID = headerText.includes(headersID.no) &&
                  headerText.includes(headersID.nama) &&
                  headerText.includes(headersID.id);

    // Cek versi EN
    let matchEN = headerText.includes(headersEN.no) &&
                  headerText.includes(headersEN.nama) &&
                  headerText.includes(headersEN.id);

    if (matchID || matchEN) {
      targetTable = table;
      break;
    }
  }
}


      // 2. Jika tidak ditemukan, cari berdasarkan kata kunci "nama peserta" / "daftar peserta" (fallback)
      if (!targetTable) {
        for (let t = 0; t < tables.length; t++) {
          let table = tables[t];
          if (table.getNumRows() === 0) continue;
          let firstRow = table.getRow(0);
          let headerText = firstRow.getText().toLowerCase();
          if (headerText.includes("nama peserta") || headerText.includes("daftar peserta")) {
            targetTable = table;
            break;
          }
        }
      }

      // 3. Jika tetap tidak ditemukan, gunakan tabel pertama yang memiliki 3 kolom
      if (!targetTable) {
        for (let t = 0; t < tables.length; t++) {
          let table = tables[t];
          if (table.getNumRows() > 0 && table.getRow(0).getNumCells() === 3) {
            targetTable = table;
            break;
          }
        }
      }

      if (targetTable) {
        // Hapus semua baris kecuali header (baris pertama)
        while (targetTable.getNumRows() > 1) {
          targetTable.removeRow(1);
        }

        // Isi data peserta
        for (let i = 0; i < pesertaNamaArr.length; i++) {
          let tr = targetTable.appendTableRow();

          // Kolom 0: No
          let cellNo = tr.appendTableCell((i + 1).toString());
          cellNo.setVerticalAlignment(DocumentApp.VerticalAlignment.MIDDLE);
          cellNo.getChild(0).asParagraph().setAlignment(DocumentApp.HorizontalAlignment.CENTER);

          // Kolom 1: Nama
          let cellNama = tr.appendTableCell(pesertaNamaArr[i] || "-");
          cellNama.setVerticalAlignment(DocumentApp.VerticalAlignment.MIDDLE);
          cellNama.getChild(0).asParagraph().setAlignment(DocumentApp.HorizontalAlignment.LEFT);

          // Kolom 2: NIK
          let cellNik = tr.appendTableCell(pesertaNikArr[i] || "-");
          cellNik.setVerticalAlignment(DocumentApp.VerticalAlignment.MIDDLE);
          cellNik.getChild(0).asParagraph().setAlignment(DocumentApp.HorizontalAlignment.CENTER);
        }

        // Hapus placeholder
        body.replaceText("{{DAFTAR_PESERTA}}", "");
        
        // Terapkan styling tabel
        stylePesertaTable_(targetTable);
      } else {
        // Jika tidak ada tabel, fallback ke teks biasa
        const daftarPesertaStr = pesertaNamaArr.join(", ");
        body.replaceText("{{DAFTAR_PESERTA}}", daftarPesertaStr);
      }
    }

    const nTtd = terapkanTtdST_(bagianDokumen_(doc), ttdBlob);
    if (denganTtd && nTtd === 0) {
      const mirip = petunjukTtd_(doc);
      doc.saveAndClose();
      copyFile.setTrashed(true);
      if (adaTtdAwal && hideTable4) throw new Error("Placeholder {{TTD_PEJABAT}} berada di dalam tabel \"Mengetahui\" yang dihapus oleh opsi \"Delete Mengetahui\". Hilangkan centang itu, atau pindahkan placeholder ke luar tabel tersebut.");
      throw new Error("Placeholder {{TTD_PEJABAT}} tidak ditemukan pada template yang dipakai: " + jenisTmpl + " / " + bahasa + " (ID template berakhiran ..." + String(templateId).slice(-6) + "). Pastikan yang diedit adalah template ini, dan placeholder ada di isi dokumen (bukan kotak teks/gambar melayang)."
        + (mirip.length ? " Teks mirip yang ditemukan: " + mirip.map(function (x) { return "\"" + x + "\""; }).join(", ") + "." : " Tidak ada teks \"TTD\" sama sekali di template."));
    }

    doc.saveAndClose();
    jedaJikaPdf_(3000, format !== 'docs');

    function setView(f) { try { applySharing_(f); } catch (e) {} }

    if (format === 'docs') {
      setView(copyFile);
      const urlDocs = copyFile.getUrl();
      updateCellById_('Surat_Tugas', idSuratTugas, COL.ST.URL_DOCS + 1, urlDocs);
      trashDriveFileByUrl_(row[COL.ST.URL_DOCS], copyFile.getId()); // buang Docs lama
      if (row[COL.ST.STATUS] && row[COL.ST.STATUS].toString().toLowerCase() === "direncanakan") {
        updateCellById_('Surat_Tugas', idSuratTugas, COL.ST.STATUS + 1, "Tergenerate");
      }
      const catD = rapikanVersiST_(idSuratTugas, row, 'docs', false);
      return { success: true, message: "Dokumen Docs (polos, belum bertanda tangan) berhasil dibuat!" + catD, versi: 'Polos', urlDocs: urlDocs, idSurat: String(idSuratTugas), jenisDok: "Word (Docs)", namaDok: fileNameBase, idDok: copyFile.getId(), nomorSurat: row[COL.ST.NOMOR] ? row[COL.ST.NOMOR].toString() : "" };
    } else { // pdf
      const pdfBlob = copyFile.getAs('application/pdf');
      const pdfFile = folderTarget.createFile(pdfBlob).setName(fileNameBase + ".pdf");
      setView(pdfFile);
      const urlPdf = pdfFile.getUrl();
      updateCellById_('Surat_Tugas', idSuratTugas, COL.ST.URL_PDF + 1, urlPdf);
      trashDriveFileByUrl_(row[COL.ST.URL_PDF], pdfFile.getId()); // buang PDF lama
      copyFile.setTrashed(true);
      if (row[COL.ST.STATUS] && row[COL.ST.STATUS].toString().toLowerCase() === "direncanakan") {
        updateCellById_('Surat_Tugas', idSuratTugas, COL.ST.STATUS + 1, "Tergenerate");
      }
      const catP = rapikanVersiST_(idSuratTugas, row, 'pdf', denganTtd);
      return { success: true, message: "Dokumen PDF " + (denganTtd ? "bertanda tangan" : "polos (belum bertanda tangan)") + " berhasil dibuat!" + catP, versi: denganTtd ? 'TTD' : 'Polos', urlPdf: urlPdf, idSurat: String(idSuratTugas), jenisDok: "PDF", namaDok: fileNameBase + ".pdf", idDok: pdfFile.getId(), nomorSurat: row[COL.ST.NOMOR] ? row[COL.ST.NOMOR].toString() : "" };
    }
  } catch (e) { logError_('generateDokumenST', e); return { success: false, message: e.message }; }
}

// ====================================================================
// SURAT TUGAS - LIST, UPDATE, HAPUS, EMAIL, REMINDER
// ====================================================================
function getListSuratTugas_() {
  try {
    const sheet = getSheetOrNull_("Surat_Tugas");
    if (!sheet) return [];
    const data = sheet.getDataRange().getValues();
    const lpJumlah = lpHitungPerSt_(), petaRapat = rapatPetaSumber_();
    let list = [];
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      if (!row[COL.ST.ID] || row[COL.ST.ID].toString().trim() === "") continue;
      list.push({
        id: row[COL.ST.ID] ? row[COL.ST.ID].toString() : '',
        laporanJumlah: lpJumlah[String(row[COL.ST.ID]).trim()] || 0,
        rapatTerkait: petaRapat['ST:' + String(row[COL.ST.ID]).trim()] || [],
        hijri: hjBaca_(row, 'ST'),
        nomor: row[COL.ST.NOMOR] ? row[COL.ST.NOMOR].toString() : '',
        tglSurat: normDate_(row[COL.ST.TGL_SURAT]),
        judul: row[COL.ST.JUDUL] ? row[COL.ST.JUDUL].toString() : '',
        tglMulai: normDate_(row[COL.ST.TGL_MULAI]),
        tglSelesai: normDate_(row[COL.ST.TGL_SELESAI]),
        penyelenggara: row[COL.ST.PENYELENGGARA] ? row[COL.ST.PENYELENGGARA].toString() : '',
        tempat: row[COL.ST.TEMPAT] ? row[COL.ST.TEMPAT].toString() : '',
        pemintaNama: row[COL.ST.PEMINTA_NAMA] ? row[COL.ST.PEMINTA_NAMA].toString() : '',
        pemintaEmail: row[COL.ST.PEMINTA_EMAIL] ? row[COL.ST.PEMINTA_EMAIL].toString() : '',
        pesertaNama: row[COL.ST.PESERTA_NAMA] ? row[COL.ST.PESERTA_NAMA].toString() : '',
        pesertaEmail: row[COL.ST.PESERTA_EMAIL] ? row[COL.ST.PESERTA_EMAIL].toString() : '',
        jumlahPeserta: row[COL.ST.JML_PESERTA] ? parseInt(row[COL.ST.JML_PESERTA]) || 0 : 0,
        jenisTemplate: row[COL.ST.JENIS_TEMPLATE] ? row[COL.ST.JENIS_TEMPLATE].toString() : '',
        urlFlyer: row[COL.ST.URL_FLYER] ? row[COL.ST.URL_FLYER].toString() : '',
        urlDocs: row[COL.ST.URL_DOCS] ? row[COL.ST.URL_DOCS].toString() : '',
        urlPdf: row[COL.ST.URL_PDF] ? row[COL.ST.URL_PDF].toString() : '',
        statusPenugasan: normStatusST_(row[COL.ST.STATUS]),
        statusEmail: row[COL.ST.STATUS_EMAIL] ? row[COL.ST.STATUS_EMAIL].toString() : 'Belum Dikirim',
        statusReminder: row[COL.ST.STATUS_REMINDER] ? row[COL.ST.STATUS_REMINDER].toString() : 'Belum',
        urlBukti: row[COL.ST.URL_BUKTI] ? row[COL.ST.URL_BUKTI].toString() : '',
        timestamp: row[COL.ST.TIMESTAMP] ? row[COL.ST.TIMESTAMP].toString() : '',
        pesertaNik: row[COL.ST.PESERTA_NIK] ? row[COL.ST.PESERTA_NIK].toString() : '',
        peran: row[COL.ST.PERAN] ? row[COL.ST.PERAN].toString() : '',
        pejabatNik: row[COL.ST.PEJABAT_NIK] ? row[COL.ST.PEJABAT_NIK].toString() : '',
        pejabatNama: row[COL.ST.PEJABAT_NAMA] ? row[COL.ST.PEJABAT_NAMA].toString() : '',
        pejabatJabatan: row[COL.ST.PEJABAT_JABATAN] ? row[COL.ST.PEJABAT_JABATAN].toString() : '',
        bahasa: row[COL.ST.BAHASA] ? row[COL.ST.BAHASA].toString() : 'ID',
        tagihTerakhir: normDate_(row[COL.ST.TAGIH_TERAKHIR]),
        versiDokumen: String(row[COL.ST.VERSI] || '') === 'TTD' ? 'TTD' : 'Polos',
        tagihJumlah: parseInt(row[COL.ST.TAGIH_JUMLAH]) || 0,
        jamMulai: normJam_(row[COL.ST.JAM_MULAI]),
        jamSelesai: normJam_(row[COL.ST.JAM_SELESAI]),
        zona: normZona_(row[COL.ST.ZONA])
      });
    }
    // Urutkan berdasarkan tglMulai descending (terbaru di atas)
list.sort((a, b) => {
  const dateA = new Date(a.tglMulai);
  const dateB = new Date(b.tglMulai);
  // Tanggal tidak valid ditempatkan di akhir
  if (isNaN(dateA.getTime()) && isNaN(dateB.getTime())) return 0;
  if (isNaN(dateA.getTime())) return 1;
  if (isNaN(dateB.getTime())) return -1;
  return dateB - dateA;
});
return list;
  } catch (e) { logError_('getListSuratTugas', e); return []; }
}

function hapusDataSuratTugas_(idSuratTugas) {
  try {
    const sheet = getSheetOrNull_("Surat_Tugas");
    if (!sheet) throw new Error("Sheet 'Surat_Tugas' tidak ditemukan!");
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][COL.ST.ID] && data[i][COL.ST.ID].toString() === idSuratTugas.toString()) {
        const uDocs = data[i][COL.ST.URL_DOCS], uPdf = data[i][COL.ST.URL_PDF];
        sheet.deleteRow(i + 1);
        trashDriveFileByUrl_(uDocs, ''); trashDriveFileByUrl_(uPdf, '');   // bukti laporan & flyer sengaja dipertahankan
        return { success: true, message: "Surat Tugas berhasil dihapus." };
      }
    }
    return { success: false, message: "Data Surat Tugas tidak ditemukan." };
  } catch (e) { logError_('hapusDataSuratTugas', e); return { success: false, message: e.message }; }
}

function updateDataSuratTugas_(idSuratTugas, payload) {
  try {
    const sheet = getSheetOrNull_("Surat_Tugas");
    if (!sheet) throw new Error("Sheet 'Surat_Tugas' tidak ditemukan!");
    const jamM = normJam_(payload.jamMulai), jamS = normJam_(payload.jamSelesai);
    if (!jamM) throw new Error("Jam mulai tugas wajib diisi (format HH:mm).");
    if (payload.jamSelesai && !jamS) throw new Error("Format jam selesai tidak valid (HH:mm).");
    const errRentang = validasiRentangTugas_(payload.tglMulai, payload.tglSelesai, jamM, jamS);
    if (errRentang) throw new Error(errRentang);
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][COL.ST.ID] && data[i][COL.ST.ID].toString() === idSuratTugas.toString()) {
        const r = i + 1;
        let jml = parseInt(payload.jumlahPeserta) || 0;
        let jenisTmpl = "1_Orang";
        if (jml > 1 && jml <= 5) jenisTmpl = "2_5_Orang";
        if (jml > 5) jenisTmpl = "Massal";

        sheet.getRange(r, 2, 1, 13).setValues([[payload.nomor || '', payload.tglSurat || '', payload.judul || '',
          payload.tglMulai || '', payload.tglSelesai || '', payload.penyelenggara || '', payload.tempat || '',
          payload.pemintaNama || '', payload.pemintaEmail || '', payload.pesertaNama || '', payload.pesertaEmail || '',
          jml, jenisTmpl]]);                                              // kolom B..N
        sheet.getRange(r, 23, 1, 2).setValues([[payload.pesertaNik || '', payload.peran || '']]); // W..X
        if (payload.pejabatNama) {                                       // Y..AA (perbaikan #1)
          sheet.getRange(r, 25, 1, 3).setValues([[payload.pejabatNik || '', payload.pejabatNama || '', payload.pejabatJabatan || '']]);
        }
        sheet.getRange(r, 28).setValue(payload.bahasa || 'ID');           // AB
        pastikanKolomTeks_(sheet, COL.ST.JAM_MULAI, 'Jam Mulai'); pastikanKolomTeks_(sheet, COL.ST.JAM_SELESAI, 'Jam Selesai');
        sheet.getRange(r, COL.ST.JAM_MULAI + 1, 1, 2).setValues([[jamM, jamS]]);   // AE..AF
        ensureMaxColumns_(sheet, COL.ST.ZONA + 1); ensureHeader_(sheet, COL.ST.ZONA, 'Zona Waktu');
        sheet.getRange(r, COL.ST.ZONA + 1).setValue(normZona_(payload.zona));      // AG
        hjTulis_(sheet, r, 'ST', { tgl_surat: payload.tglSurat || '', tgl_mulai: payload.tglMulai || '', tgl_selesai: payload.tglSelesai || '' }, payload.hijri);

        return { success: true, message: "Surat Tugas berhasil diperbarui." };
      }
    }
    return { success: false, message: "Data Surat Tugas tidak ditemukan." };
  } catch (e) { logError_('updateDataSuratTugas', e); return { success: false, message: e.message }; }
}

function updateStatusSuratTugas_(idSuratTugas, statusBaru) {
  try {
    const sheet = getSheetOrNull_("Surat_Tugas");
    if (!sheet) throw new Error("Sheet 'Surat_Tugas' tidak ditemukan!");
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][COL.ST.ID] && data[i][COL.ST.ID].toString() === idSuratTugas.toString()) {
        sheet.getRange(i + 1, 18).setValue(statusBaru); // Kolom R (18)
        return { success: true, message: "Status Surat Tugas diperbarui." };
      }
    }
    return { success: false, message: "Data tidak ditemukan." };
  } catch (e) { logError_('updateStatusSuratTugas', e); return { success: false, message: e.message }; }
}

function stDaftarLaporanHtml_(L) {
  return '<ul style="margin:6px 0 0;padding-left:20px;"><li>' + L('Surat tugas yang telah disahkan penyelenggara <b>(wajib)</b>', 'The assignment letter endorsed by the organizer <b>(mandatory)</b>') + '</li><li>' + L('Sertifikat', 'Certificate') + '</li><li>' + L('Foto dokumentasi kegiatan', 'Photo documentation of the activity') + '</li></ul>';
}
function kirimEmailSuratTugas_(idSuratTugas, emailTarget) {
  try {
    const sheet = getSheetOrNull_("Surat_Tugas");
    if (!sheet) throw new Error("Sheet 'Surat_Tugas' tidak ditemukan!");
    const data = sheet.getDataRange().getValues();
    let rowIdx = -1, row = null;
    for (let i = 1; i < data.length; i++) {
      if (data[i][COL.ST.ID] && data[i][COL.ST.ID].toString() === idSuratTugas.toString()) { rowIdx = i + 1; row = data[i]; break; }
    }
    if (!row) throw new Error("Data Surat Tugas tidak ditemukan.");
    if (!emailTarget || !emailTarget.toString().includes('@')) throw new Error("Email tujuan tidak valid.");

    const judul = row[COL.ST.JUDUL] ? row[COL.ST.JUDUL].toString() : '-';
    const bahasa = (row[COL.ST.BAHASA] ? row[COL.ST.BAHASA].toString() : 'ID').toUpperCase();
    const L = function (idTxt, enTxt) { return bahasa === 'EN' ? enTxt : idTxt; };
    const K = getKontak_();
    const fmtT = (bahasa === 'EN') ? formatTanggalENNoDay_ : formatTanggalIndonesia_;
    const _w = waktuTugasEmail_(row, fmtT);
    const tglMulai = _w.mulai;
    const tglSelesai = _w.selesai;
    const tempat = row[COL.ST.TEMPAT] ? row[COL.ST.TEMPAT].toString() : '-';
    const nomor = row[COL.ST.NOMOR] ? row[COL.ST.NOMOR].toString() : '-';
    const urlDocs = row[COL.ST.URL_DOCS] ? row[COL.ST.URL_DOCS].toString() : '';
    const urlPdf = row[COL.ST.URL_PDF] ? row[COL.ST.URL_PDF].toString() : '';
    const urlFlyer = row[COL.ST.URL_FLYER] ? row[COL.ST.URL_FLYER].toString() : '';

    if (!urlDocs && !urlPdf) throw new Error("Dokumen Surat Tugas belum digenerate. Generate terlebih dahulu.");
    [urlDocs, urlPdf, urlFlyer].forEach(function (u) { grantViewerByUrl_(u, emailTarget); });

    const bodyHtml = emailTema_({
      en: bahasa === 'EN', kategori: L('Surat Tugas', 'Assignment Letter'),
      judul: L('Surat Tugas untuk Anda', 'Your assignment letter'),
      introHtml: L('Yth. Bapak/Ibu, berikut kami sampaikan Surat Tugas untuk kegiatan <b style="color:#1a202c;">', 'Dear Sir/Madam, please find the Assignment Letter for the activity <b style="color:#1a202c;">') + escapeHtml_(judul) + '</b>.',
      detail: [[L('Nomor surat', 'Letter number'), nomor], [L('Tanggal mulai', 'Start date'), tglMulai], [L('Tanggal selesai', 'End date'), tglSelesai], [L('Tempat', 'Venue'), tempat]],
      tombol: [urlPdf ? { teks: 'PDF', url: urlPdf } : null, urlDocs ? { teks: 'Docs', url: urlDocs, sekunder: true } : null, urlFlyer ? { teks: 'Flyer', url: urlFlyer, sekunder: true } : null].filter(Boolean),
      isiHtml: L('Guna mendukung tertib administrasi, setelah bertugas dimohon Bapak/Ibu segera mengirimkan laporan SPPD kepada admin berupa:', 'To support proper administration, after completing the assignment please send the SPPD report to the admin consisting of:') + stDaftarLaporanHtml_(L),
      catatan: L('Salam hangat. Selamat menjalankan tugas.', 'Warm regards. Have a successful assignment.')
    });
    const plainText = `Surat Tugas: ${judul}\n\nNomor: ${nomor}\nTanggal: ${tglMulai}${tglSelesai !== '-' ? ' - ' + tglSelesai : ''}\nTempat: ${tempat}\n\n${urlPdf ? 'PDF: ' + urlPdf + '\n' : ''}${urlDocs ? 'Docs: ' + urlDocs : ''}\n\nSIMRAPAT`;

    GmailApp.sendEmail(emailTarget, L("Surat Tugas: ", "Assignment Letter: ") + nomor, plainText, { htmlBody: bodyHtml, name: K.sender });

    updateCellById_('Surat_Tugas', idSuratTugas, COL.ST.STATUS_EMAIL + 1, "Terkirim ke: " + emailTarget + " (" + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm") + ")");
    return { success: true, message: "Surat Tugas berhasil dikirim ke " + emailTarget };
  } catch (e) { logError_('kirimEmailSuratTugas', e); return { success: false, message: e.message }; }
}

function kirimPengingatSuratTugas_(idSuratTugas) {
  try {
    const sheet = getSheetOrNull_("Surat_Tugas");
    if (!sheet) throw new Error("Sheet 'Surat_Tugas' tidak ditemukan!");
    const data = sheet.getDataRange().getValues();
    let rowIdx = -1, row = null;
    for (let i = 1; i < data.length; i++) {
      if (data[i][COL.ST.ID] && data[i][COL.ST.ID].toString() === idSuratTugas.toString()) { rowIdx = i + 1; row = data[i]; break; }
    }
    if (!row) throw new Error("Data Surat Tugas tidak ditemukan.");

    const judul = row[COL.ST.JUDUL] ? row[COL.ST.JUDUL].toString() : '-';
    const bahasa = (row[COL.ST.BAHASA] ? row[COL.ST.BAHASA].toString() : 'ID').toUpperCase();
    const L = function (idTxt, enTxt) { return bahasa === 'EN' ? enTxt : idTxt; };
    const K = getKontak_();
    const fmtT = (bahasa === 'EN') ? formatTanggalENNoDay_ : formatTanggalIndonesia_;
    const _w = waktuTugasEmail_(row, fmtT);
    const tglMulai = _w.mulai;
    const tglSelesai = _w.selesai;
    const nomor = row[COL.ST.NOMOR] ? row[COL.ST.NOMOR].toString() : '-';
    const tempat = row[COL.ST.TEMPAT] ? row[COL.ST.TEMPAT].toString() : '-';
    const emailPeminta = row[COL.ST.PEMINTA_EMAIL] ? row[COL.ST.PEMINTA_EMAIL].toString().trim() : '';
    const emailPesertaStr = row[COL.ST.PESERTA_EMAIL] ? row[COL.ST.PESERTA_EMAIL].toString() : '';
    const emails = emailPesertaStr.split('|').map(e => e.trim()).filter(e => e.includes('@'));
    if (emailPeminta && emailPeminta.includes('@') && !emails.includes(emailPeminta)) emails.push(emailPeminta);
    if (emails.length === 0) throw new Error("Tidak ada email peserta/peminta yang valid untuk dikirimi pengingat.");

    const bodyHtml = emailTema_({
      en: bahasa === 'EN', kategori: L('Pengingat penugasan', 'Assignment reminder'),
      judul: L('Pengingat Surat Tugas', 'Assignment reminder'),
      introHtml: L('Yth. Bapak/Ibu/Saudara, ini pengingat bahwa Anda terdaftar dalam penugasan kegiatan berikut:', 'Dear Sir/Madam, this is a reminder that you are registered for the following assignment:'),
      detail: [[L('Kegiatan', 'Activity'), judul], [L('Mulai', 'Start'), tglMulai], [L('Selesai', 'End'), tglSelesai], [L('Tempat', 'Venue'), tempat]],
      peringatan: L('Mohon segera mengirimkan laporan SPPD penugasan kepada admin setelah tugas selesai untuk keperluan tertib administrasi.', 'Please send the SPPD assignment report to the admin once the assignment is completed.'),
      isiHtml: L('Dokumen pelaporan dapat berupa:', 'The report may consist of:') + stDaftarLaporanHtml_(L),
      catatan: L('Salam hangat. Selamat menjalankan tugas.', 'Warm regards. Have a successful assignment.')
    });
    const plainText = `Pengingat Surat Tugas: ${judul}\nTanggal: ${tglMulai}\nTempat: ${tempat}\n\nSIMRAPAT`;

    // 1.4: penerima di BCC agar alamat email peserta tidak saling terlihat
    GmailApp.sendEmail(Session.getEffectiveUser().getEmail() || emails[0], L("Pengingat Surat Tugas: ", "Assignment Reminder: ") + nomor, plainText,
      { htmlBody: bodyHtml, name: K.sender, bcc: emails.join(',') });

    updateCellById_('Surat_Tugas', idSuratTugas, COL.ST.STATUS_REMINDER + 1, "Terkirim (" + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm") + ")");
    return { success: true, message: "Pengingat berhasil dikirim ke " + emails.length + " penerima." };
  } catch (e) { logError_('kirimPengingatSuratTugas', e); return { success: false, message: e.message }; }
}

// ==========================================
// FORM LAPORAN PENUGASAN: halaman publik bertoken yang dibuka dari tombol di email tagih.
// Satu laporan "Bersama" (diisi satu perwakilan) + laporan "Pribadi" tambahan (mis. sertifikat atas nama sendiri).
// ==========================================
const LP_SHEET_ = 'Laporan_ST';
const LP_HEAD_ = ['ID', 'ID Surat Tugas', 'Email', 'Nama', 'Jenis', 'Deskripsi', 'Foto (JSON)', 'Dokumen (JSON)', 'Status', 'Dibuat', 'Dikirim'];
const LP_BATAS_ = { foto: 10, dok: 3, fotoByte: 15000000, dokByte: 8000000, deskripsi: 3000, minDeskripsi: 10, perEmail: 10, hariBerlaku: 90, penerima: 40 };

function lpTandaToken_(b64) {
  const sig = Utilities.computeHmacSha256Signature(b64, getPepper_() + ':laporan-v1');
  return Utilities.base64EncodeWebSafe(sig).replace(/=+$/, '').slice(0, 32);
}
function lpPad_(s) { return s + '===='.slice(0, (4 - s.length % 4) % 4); }
function buatTokenLaporan_(idSt, email, hari) {
  const exp = Math.floor(Date.now() / 86400000) + (hari || LP_BATAS_.hariBerlaku);
  const b64 = Utilities.base64EncodeWebSafe([String(idSt), String(email).toLowerCase(), exp].join('|'), Utilities.Charset.UTF_8).replace(/=+$/, '');
  return b64 + '.' + lpTandaToken_(b64);
}
function lpSamaAman_(a, b) {
  a = String(a); b = String(b);
  if (a.length !== b.length) return false;
  let d = 0;
  for (let i = 0; i < a.length; i++) d |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return d === 0;
}
function bacaTokenLaporan_(token) {
  const salah = new Error('Tautan tidak valid atau sudah kedaluwarsa. Mohon minta tautan baru kepada admin.');
  token = String(token || '');
  const p = token.split('.');
  if (token.length > 400 || p.length !== 2 || !p[0] || !p[1] || /[^A-Za-z0-9_-]/.test(p[0] + p[1])) throw salah;
  if (!lpSamaAman_(lpTandaToken_(p[0]), p[1])) throw salah;
  let d;
  try { d = Utilities.newBlob(Utilities.base64DecodeWebSafe(lpPad_(p[0]))).getDataAsString('UTF-8').split('|'); } catch (e) { throw salah; }
  if (d.length !== 3 || !(Number(d[2]) >= Math.floor(Date.now() / 86400000))) throw salah;
  return { idSt: d[0], email: d[1] };
}
function urlAplikasi_() { try { return ScriptApp.getService().getUrl() || ''; } catch (e) { return ''; } }

function sheetLaporanSt_() {
  let sh = getSheetOrNull_(LP_SHEET_);
  if (sh) return sh;
  const ss = getSpreadsheet_();
  sh = ss.getSheetByName(LP_SHEET_) || ss.insertSheet(LP_SHEET_);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, LP_HEAD_.length).setValues([LP_HEAD_]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  for (let c = 1; c <= LP_HEAD_.length; c++) { try { sh.getRange(2, c, Math.max(sh.getMaxRows() - 1, 1), 1).setNumberFormat('@'); } catch (e) {} }
  EXEC_SHEETS_[LP_SHEET_] = sh;
  return sh;
}
function lpBaris_(r) {
  let foto = [], dok = [];
  try { foto = JSON.parse(r[COL.LP.FOTO] || '[]'); } catch (e) {}
  try { dok = JSON.parse(r[COL.LP.DOK] || '[]'); } catch (e) {}
  return { id: String(r[COL.LP.ID]), idSt: String(r[COL.LP.ST]), email: String(r[COL.LP.EMAIL] || ''), nama: String(r[COL.LP.NAMA] || ''), jenis: String(r[COL.LP.JENIS]) === 'Bersama' ? 'Bersama' : 'Pribadi',
           deskripsi: String(r[COL.LP.DESKRIPSI] || ''), foto: Array.isArray(foto) ? foto : [], dokumen: Array.isArray(dok) ? dok : [], status: String(r[COL.LP.STATUS] || ''),
           dibuat: String(r[COL.LP.DIBUAT] || ''), dikirim: String(r[COL.LP.DIKIRIM] || '') };
}
function lpSemua_(idSt) {          // seluruh baris laporan sebuah surat tugas (semua status)
  const sh = getSheetOrNull_(LP_SHEET_);
  if (!sh || sh.getLastRow() < 2) return [];
  const out = [];
  sh.getRange(2, 1, sh.getLastRow() - 1, LP_HEAD_.length).getValues().forEach(function (r, i) {
    if (String(r[COL.LP.ST]) === String(idSt) && r[COL.LP.ID]) { const b = lpBaris_(r); b.baris = i + 2; out.push(b); }
  });
  return out;
}
function lpHitungPerSt_() {
  const peta = {}, sh = getSheetOrNull_(LP_SHEET_);
  if (!sh || sh.getLastRow() < 2) return peta;
  sh.getRange(2, 1, sh.getLastRow() - 1, LP_HEAD_.length).getValues().forEach(function (r) {
    if (r[COL.LP.ID] && String(r[COL.LP.STATUS]) === 'Terkirim') peta[String(r[COL.LP.ST])] = (peta[String(r[COL.LP.ST])] || 0) + 1;
  });
  return peta;
}
function lpCariSt_(idSt) {
  const sh = getSheetOrNull_('Surat_Tugas');
  if (!sh) return null;
  const data = sh.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) if (String(data[i][COL.ST.ID]).trim() === String(idSt)) return data[i];
  return null;
}
function lpNamaPengisi_(row, email) {
  const em = String(row[COL.ST.PESERTA_EMAIL] || '').split('|'), nm = String(row[COL.ST.PESERTA_NAMA] || '').split('|');
  const k = String(email).toLowerCase();
  for (let i = 0; i < em.length; i++) if (em[i].trim().toLowerCase() === k && nm[i] && nm[i].trim()) return nm[i].trim();
  if (String(row[COL.ST.PEMINTA_EMAIL] || '').trim().toLowerCase() === k && String(row[COL.ST.PEMINTA_NAMA] || '').trim()) return String(row[COL.ST.PEMINTA_NAMA]).trim();
  return email;
}
// token -> { t, row, nama }: memastikan surat tugas ada dan belum dibatalkan
function lpKonteks_(token) {
  const t = bacaTokenLaporan_(token);
  const row = lpCariSt_(t.idSt);
  if (!row) throw new Error('Surat tugas tidak ditemukan.');
  if (normStatusST_(row[COL.ST.STATUS]).toLowerCase() === 'batal') throw new Error('Surat tugas ini telah dibatalkan.');
  return { t: t, row: row, nama: lpNamaPengisi_(row, t.email) };
}
function lpBarisMilik_(ctx, laporanId) {      // baris draft milik pemegang token ini
  const hit = lpSemua_(ctx.t.idSt).filter(function (b) { return b.id === String(laporanId); })[0];
  if (!hit || hit.email.toLowerCase() !== ctx.t.email.toLowerCase()) throw new Error('Data laporan tidak ditemukan.');
  return hit;
}
function lpFolder_(idSt) {
  const s = getSettings_().data || {};
  if (!s.stFolderBukti) throw new Error('Penyimpanan laporan belum diatur oleh admin.');
  const induk = DriveApp.getFolderById(s.stFolderBukti), nama = 'Laporan ' + String(idSt).replace(/[\/\\:*?"<>|]/g, '_');
  const it = induk.getFoldersByName(nama);
  return it.hasNext() ? it.next() : induk.createFolder(nama);
}
function lpJenisBerkas_(bytes, namaAsli, jenis) {      // jenis berkas ditentukan dari isinya, bukan dari klaim klien
  const ext = (String(namaAsli).split('.').pop() || '').toLowerCase();
  if (bytesCocok_(bytes, [255, 216, 255])) return { ext: 'jpg', mime: 'image/jpeg' };
  if (bytesCocok_(bytes, [137, 80, 78, 71, 13, 10, 26, 10])) return { ext: 'png', mime: 'image/png' };
  if (jenis === 'foto') return null;
  if (bytesCocok_(bytes, [37, 80, 68, 70])) return { ext: 'pdf', mime: 'application/pdf' };
  if (bytesCocok_(bytes, [80, 75, 3, 4])) {
    const m = { docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' };
    return m[ext] ? { ext: ext, mime: m[ext] } : null;
  }
  if (bytesCocok_(bytes, [208, 207, 17, 224])) {
    const m2 = { doc: 'application/msword', xls: 'application/vnd.ms-excel', ppt: 'application/vnd.ms-powerpoint' };
    return m2[ext] ? { ext: ext, mime: m2[ext] } : null;
  }
  return null;
}

function formLaporanAmbil_(token) {
  try {
    const c = lpKonteks_(token);
    const bahasa = String(c.row[COL.ST.BAHASA] || 'ID').toUpperCase() === 'EN' ? 'EN' : 'ID';
    const fmt = bahasa === 'EN' ? formatTanggalEN_ : formatHariTanggalIndo_;
    const w = waktuTugasEmail_(c.row, function (x) { return fmt(String(x)); });
    const lap = lpSemua_(c.t.idSt).filter(function (b) { return b.status === 'Terkirim'; });
    const bersama = lap.filter(function (b) { return b.jenis === 'Bersama'; })[0];
    return { success: true, bahasa: bahasa,
      st: { judul: String(c.row[COL.ST.JUDUL] || ''), nomor: String(c.row[COL.ST.NOMOR] || ''), mulai: w.mulai, selesai: w.selesai, tempat: String(c.row[COL.ST.TEMPAT] || '') },
      pengisi: { nama: c.nama, email: c.t.email },
      bersama: bersama ? { oleh: bersama.nama, waktu: bersama.dikirim, saya: bersama.email.toLowerCase() === c.t.email.toLowerCase() } : null,
      jumlahSaya: lap.filter(function (b) { return b.email.toLowerCase() === c.t.email.toLowerCase(); }).length,
      batas: { foto: LP_BATAS_.foto, fotoByte: LP_BATAS_.fotoByte, dok: LP_BATAS_.dok, dokByte: LP_BATAS_.dokByte, deskripsi: LP_BATAS_.deskripsi, minDeskripsi: LP_BATAS_.minDeskripsi } };
  } catch (e) { return { success: false, message: e.message }; }
}

function formLaporanMulai_(token, data) {
  try {
    const c = lpKonteks_(token);
    data = data || {};
    if (String(data.situs || '').trim()) return { success: true, laporanId: 'LP-X' };      // honeypot: pura-pura berhasil
    const deskripsi = String(data.deskripsi || '').trim();
    if (deskripsi.length > LP_BATAS_.deskripsi) throw new Error('Uraian terlalu panjang (maks. ' + LP_BATAS_.deskripsi + ' karakter).');
    const mewakili = data.mewakili === true;
    const semua = lpSemua_(c.t.idSt);
    if (mewakili && semua.some(function (b) { return b.jenis === 'Bersama' && b.status === 'Terkirim'; })) throw new Error('Laporan bersama sudah dikirim oleh peserta lain. Gunakan form ini sebagai laporan tambahan pribadi.');
    if (mewakili && deskripsi.length < LP_BATAS_.minDeskripsi) throw new Error('Uraian laporan wajib diisi (minimal ' + LP_BATAS_.minDeskripsi + ' karakter).');
    if (semua.filter(function (b) { return b.email.toLowerCase() === c.t.email.toLowerCase(); }).length >= LP_BATAS_.perEmail) throw new Error('Batas pengiriman laporan dari tautan ini telah tercapai.');
    const id = 'LP-' + Utilities.getUuid().slice(0, 8).toUpperCase();
    sheetLaporanSt_().appendRow([id, c.t.idSt, c.t.email, c.nama, mewakili ? 'Bersama' : 'Pribadi', deskripsi, '[]', '[]', 'Draft', nowStr_(), '']);
    return { success: true, laporanId: id };
  } catch (e) { logError_('formLaporanMulai', e); return { success: false, message: e.message }; }
}

function formLaporanBerkas_(token, laporanId, f) {
  try {
    const c = lpKonteks_(token);
    f = f || {};
    if (String(laporanId) === 'LP-X') return { success: true };
    const b = lpBarisMilik_(c, laporanId);
    if (b.status !== 'Draft') throw new Error('Laporan ini sudah dikirim.');
    const jenis = f.jenis === 'foto' ? 'foto' : 'dokumen';
    const maksByte = jenis === 'foto' ? LP_BATAS_.fotoByte : LP_BATAS_.dokByte;
    const b64 = String(f.base64 || '');
    if (!b64 || b64.length > Math.ceil(maksByte * 1.4) + 100) throw new Error('Ukuran berkas melebihi batas (' + Math.round(maksByte / 1000000) + ' MB).');
    const bytes = Utilities.base64Decode(b64);
    if (bytes.length > maksByte) throw new Error('Ukuran berkas melebihi batas (' + Math.round(maksByte / 1000000) + ' MB).');
    const tipe = lpJenisBerkas_(bytes, f.name, jenis);
    if (!tipe) throw new Error(jenis === 'foto' ? 'Foto harus berformat JPG atau PNG.' : 'Dokumen harus berformat PDF, Word, Excel, PowerPoint, JPG atau PNG.');
    const daftar = jenis === 'foto' ? b.foto : b.dokumen;
    if (daftar.length >= (jenis === 'foto' ? LP_BATAS_.foto : LP_BATAS_.dok)) throw new Error('Jumlah berkas ' + jenis + ' sudah mencapai batas.');
    const dasar = String(f.name || 'berkas').replace(/\.[^.]*$/, '').replace(/[^A-Za-z0-9 _-]+/g, '').trim().slice(0, 50) || 'berkas';
    const pengisi = String(c.nama).replace(/[^A-Za-z0-9 ]+/g, '').trim().slice(0, 30);
    const namaFile = (jenis === 'foto' ? 'Foto' : 'Dok') + (daftar.length + 1) + ' - ' + pengisi + ' - ' + dasar + '.' + tipe.ext;
    const file = lpFolder_(c.t.idSt).createFile(Utilities.newBlob(bytes, tipe.mime, namaFile));
    applySharing_(file);
    daftar.push({ n: namaFile, u: file.getUrl() });
    getSheetOrNull_(LP_SHEET_).getRange(b.baris, (jenis === 'foto' ? COL.LP.FOTO : COL.LP.DOK) + 1).setValue(JSON.stringify(daftar));
    return { success: true, jumlah: daftar.length };
  } catch (e) { logError_('formLaporanBerkas', e); return { success: false, message: e.message }; }
}

function formLaporanSelesai_(token, laporanId) {
  try {
    const c = lpKonteks_(token);
    if (String(laporanId) === 'LP-X') return { success: true, message: 'Laporan berhasil dikirim. Terima kasih.' };
    const b = lpBarisMilik_(c, laporanId);
    if (b.status === 'Terkirim') return { success: true, message: 'Laporan sudah terkirim sebelumnya.' };
    if (!b.deskripsi && !b.foto.length && !b.dokumen.length) throw new Error('Laporan masih kosong. Isi uraian atau unggah minimal satu berkas.');
    let jenis = b.jenis;
    if (jenis === 'Bersama' && lpSemua_(c.t.idSt).some(function (x) { return x.id !== b.id && x.jenis === 'Bersama' && x.status === 'Terkirim'; })) jenis = 'Pribadi';   // keduluan peserta lain
    const sh = getSheetOrNull_(LP_SHEET_);
    sh.getRange(b.baris, COL.LP.JENIS + 1).setValue(jenis);
    sh.getRange(b.baris, COL.LP.STATUS + 1).setValue('Terkirim');
    sh.getRange(b.baris, COL.LP.DIKIRIM + 1).setValue(nowStr_());
    const peta = {};
    if (!String(c.row[COL.ST.URL_BUKTI] || '').trim()) peta[COL.ST.URL_BUKTI + 1] = lpFolder_(c.t.idSt).getUrl();
    if (normStatusST_(c.row[COL.ST.STATUS]).toLowerCase() !== 'terlaksana') peta[COL.ST.STATUS + 1] = 'Terlaksana';      // laporan pertama masuk -> Terlaksana
    if (Object.keys(peta).length) updateCellsById_('Surat_Tugas', c.t.idSt, peta);
    return { success: true, message: 'Laporan berhasil dikirim. Terima kasih.', jenis: jenis };
  } catch (e) { logError_('formLaporanSelesai', e); return { success: false, message: e.message }; }
}

function getLaporanST_(idSt) {
  try {
    return { success: true, data: lpSemua_(idSt).filter(function (b) { return b.status === 'Terkirim'; }).map(function (b) {
      return { id: b.id, jenis: b.jenis, nama: b.nama, email: b.email, deskripsi: b.deskripsi, foto: b.foto, dokumen: b.dokumen, waktu: b.dikirim };
    }) };
  } catch (e) { logError_('getLaporanST', e); return { success: false, message: e.message }; }
}

// Titik masuk publik (tanpa sesi login; dilindungi token tertanda tangan). Nama sengaja berbeda dari fungsi bersesi.
function formLaporanAmbil(token) { return formLaporanAmbil_(token); }
function formLaporanMulai(token, data) { return runLocked_(function () { return formLaporanMulai_(token, data); }); }
function formLaporanBerkas(token, laporanId, f) { return runLocked_(function () { return formLaporanBerkas_(token, laporanId, f); }); }
function formLaporanSelesai(token, laporanId) { return runLocked_(function () { return formLaporanSelesai_(token, laporanId); }); }
function getLaporanST(token, idSt) {
  requireMenu_(token, ["st-monitoring", "st-generate", "st-input"]);
  return getLaporanST_(String(idSt || ''));
}

function uploadBuktiLaporanST_(idSuratTugas, fileObj) {
  try {
    const sheet = getSheetOrNull_("Surat_Tugas");
    const data = sheet.getDataRange().getValues();
    const s = getSettings_().data || {};
    
    if (!s.stFolderBukti) throw new Error("ID Folder Penyimpanan Bukti Laporan belum diisi di Pengaturan!");
    
    let rowIdx = -1;
    for (let i = 1; i < data.length; i++) {
      if (data[i][COL.ST.ID] && data[i][COL.ST.ID].toString() === idSuratTugas) { rowIdx = i + 1; break; }
    }
    if (rowIdx === -1) throw new Error("Surat Tugas tidak ditemukan.");

    // Simpan File
    const folderTarget = DriveApp.getFolderById(s.stFolderBukti);
    const blob = Utilities.newBlob(Utilities.base64Decode(fileObj.base64), fileObj.mime, "Bukti_" + idSuratTugas + "_" + fileObj.name);
    const savedFile = folderTarget.createFile(blob);
    applySharing_(savedFile);
    
    // Update DB
    updateCellsById_('Surat_Tugas', idSuratTugas, { [COL.ST.URL_BUKTI + 1]: savedFile.getUrl(), [COL.ST.STATUS + 1]: "Terlaksana" }); // URL Bukti + status

    return { success: true, message: "Bukti terunggah dan status berubah menjadi Terlaksana." };
  } catch (e) { logError_('uploadBuktiLaporanST', e); return { success: false, message: e.message }; }
}

function penerimaTagihanST_(row, emailPeminta) {
  const out = [], seen = {};
  const em = String(row[COL.ST.PESERTA_EMAIL] || '').split('|'), nm = String(row[COL.ST.PESERTA_NAMA] || '').split('|');
  em.forEach(function (e, i) {
    e = e.trim(); const k = e.toLowerCase();
    if (e.indexOf('@') === -1 || seen[k]) return;
    seen[k] = true; out.push({ email: e, nama: String(nm[i] || '').trim() });
  });
  const pe = String(emailPeminta || '').trim();
  if (pe.indexOf('@') !== -1 && !seen[pe.toLowerCase()]) out.push({ email: pe, nama: String(row[COL.ST.PEMINTA_NAMA] || '').trim() });
  return out.slice(0, LP_BATAS_.penerima);
}

function kirimEmailPengingatLaporan_(idSuratTugas, emailTarget) {
  try {
    // 1. Update email peminta di database
    if (!emailTarget || String(emailTarget).indexOf('@') === -1) return { success: false, message: "Email tujuan tidak valid." };
    var updateRes = updateEmailPemintaST_(idSuratTugas, emailTarget);
    if (!updateRes.success) {
      return { success: false, message: "Gagal memperbarui email: " + updateRes.message };
    }

    // 2. Ambil data surat tugas
    const sheet = getSheetOrNull_("Surat_Tugas");
    const data = sheet.getDataRange().getValues();
    let row = null;
    for (let i = 1; i < data.length; i++) {
      if (data[i][COL.ST.ID] && data[i][COL.ST.ID].toString() === idSuratTugas) { row = data[i]; break; }
    }
    if (!row) throw new Error("Surat Tugas tidak ditemukan.");
    if (!emailTarget || !emailTarget.includes('@')) throw new Error("Email tujuan tidak valid.");

    const judul = row[COL.ST.JUDUL] ? row[COL.ST.JUDUL].toString() : '-';
    const nomor = row[COL.ST.NOMOR] ? row[COL.ST.NOMOR].toString() : '-';
    const bahasa = (row[COL.ST.BAHASA] ? row[COL.ST.BAHASA].toString() : 'ID').toUpperCase();
    const L = function (idTxt, enTxt) { return bahasa === 'EN' ? enTxt : idTxt; };
    const K = getKontak_();
    const fmtH = (bahasa === 'EN') ? formatTanggalEN_ : formatHariTanggalIndo_;
    const _w = waktuTugasEmail_(row, function (x) { return fmtH(String(x)); });
    const tglMulai = _w.mulai;
    const tglSelesai = _w.selesai;
    const tempat = row[COL.ST.TEMPAT] ? row[COL.ST.TEMPAT].toString() : '-';
  // ...
    
    const buatBody = function (linkLaporan, namaPenerima) {
      return emailTema_({
        en: bahasa === 'EN', kategori: L('Laporan SPPD', 'SPPD report'),
        judul: L('Mohon kirim laporan penugasan', 'Please send your assignment report'),
        introHtml: (namaPenerima ? L('Yth. ', 'Dear ') + escapeHtml_(namaPenerima) + ', ' : L('Yth. Bapak/Ibu, ', 'Dear Sir/Madam, ')) + L('berdasarkan data administrasi kami, Bapak/Ibu belum mengirimkan laporan penugasan untuk kegiatan <b style="color:#1a202c;">', 'according to our administrative records, we have not yet received your assignment report for the activity <b style="color:#1a202c;">') + escapeHtml_(judul) + '</b>.',
        detail: [[L('No. Surat Tugas', 'Assignment Letter No.'), nomor], [L('Mulai', 'Start'), tglMulai], [L('Selesai', 'End'), tglSelesai], [L('Tempat', 'Venue'), tempat]],
        isiHtml: L('Guna mendukung tertib administrasi, dimohon segera mengirimkan dokumen kelengkapan berikut:', 'To support proper administration, please send the following supporting documents:') + stDaftarLaporanHtml_(L),
        tombol: linkLaporan ? [{ teks: L('Isi Form Laporan Penugasan', 'Fill in the Assignment Report Form'), url: linkLaporan }] : [],
        catatan: (linkLaporan ? L('Anda dapat menulis uraian laporan, mengunggah foto dokumentasi, dan mengunggah dokumen (mis. sertifikat). Cukup satu perwakilan peserta yang mengisi laporan bersama; peserta lain dapat menambahkan dokumen pribadinya. Tautan form bersifat pribadi, jangan diteruskan. ', 'You can write the report, upload photo documentation and documents (e.g. certificate). One representative participant may fill in the shared report; other participants can add their personal documents. The form link is personal; please do not forward it. ') : '') + L('Jika sudah mengirim dokumen tersebut, abaikan pesan ini.', 'If you have already sent these documents, please disregard this message.')
      });
    };

    // Kirim ke setiap peserta (tautan form pribadi bertoken) + peminta. Satu perwakilan cukup mengisi laporan bersama.
    const penerima = penerimaTagihanST_(row, emailTarget);
    if (!penerima.length) throw new Error("Tidak ada alamat email penerima yang valid.");
    try { if (MailApp.getRemainingDailyQuota() < penerima.length) throw new Error("Kuota email harian tidak cukup untuk " + penerima.length + " penerima. Coba lagi besok."); } catch (eq) { if (/Kuota/.test(eq.message)) throw eq; }
    const baseUrl = urlAplikasi_();
    const subjek = L("Permohonan Laporan Penugasan SPPD: ", "Request for SPPD Assignment Report: ") + nomor;
    let terkirim = 0; const gagal = [];
    penerima.forEach(function (p) {
      try {
        const link = baseUrl ? baseUrl + (baseUrl.indexOf('?') === -1 ? '?' : '&') + 'lap=' + buatTokenLaporan_(idSuratTugas, p.email) : '';
        const teks = L("Mohon segera kirimkan laporan SPPD untuk kegiatan: ", "Please send the SPPD report for the activity: ") + judul + (link ? "\n\n" + L("Form laporan: ", "Report form: ") + link : "");
        GmailApp.sendEmail(p.email, subjek, teks, { htmlBody: buatBody(link, p.nama), name: K.sender });
        terkirim++;
      } catch (eKirim) { gagal.push(p.email); logError_('kirimEmailPengingatLaporan.kirim', eKirim); }
    });
    if (!terkirim) throw new Error("Email tagihan gagal dikirim ke semua penerima.");

    catatTagihan_(idSuratTugas, row);   // catat jumlah & waktu tagihan (dipakai juga oleh otomasi)
    return { success: true, message: "Email tagihan dikirim ke " + terkirim + " penerima" + (gagal.length ? " (gagal: " + gagal.length + ")" : "") + (baseUrl ? "." : ". Catatan: tautan form tidak disertakan karena web app belum dideploy.") };
  } catch (e) { logError_('kirimEmailPengingatLaporan', e); return { success: false, message: e.message }; }
}

function stylePesertaTable_(table) {
  if (!table) return;
  
  const numRows = table.getNumRows();
  const colWidths = [30, 300, 100]; // No, Nama, NIK
  
  for (let r = 0; r < numRows; r++) {
    const row = table.getRow(r);
    const numCells = row.getNumCells();
    const isHeader = (r === 0); // baris pertama adalah header
    
    for (let c = 0; c < numCells && c < 3; c++) {
      const cell = row.getCell(c);
      
      // Set lebar kolom (hanya untuk 3 kolom pertama)
      if (c < colWidths.length) {
        cell.setWidth(colWidths[c]);
      }
      
      // Padding: header sedikit lebih longgar, data rapat
      if (isHeader) {
        cell.setPaddingTop(4);
        cell.setPaddingBottom(4);
        cell.setPaddingLeft(4);
        cell.setPaddingRight(4);
      } else {
        cell.setPaddingTop(1);
        cell.setPaddingBottom(1);
        cell.setPaddingLeft(2);
        cell.setPaddingRight(2);
      }
      
      // Vertikal tengah untuk semua
      cell.setVerticalAlignment(DocumentApp.VerticalAlignment.CENTER);
      
      // Horizontal alignment
      const p = cell.getChild(0).asParagraph();
      if (isHeader) {
        // Header: semua kolom center
        p.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
        p.setBold(true); // optional: tebal untuk header
      } else {
        // Data: No & NIK center, Nama left
        if (c === 0 || c === 2) {
          p.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
        } else {
          p.setAlignment(DocumentApp.HorizontalAlignment.LEFT);
        }
      }
      
      // Hilangkan spasi paragraf agar baris rapat
      p.setSpacingBefore(0);
      p.setSpacingAfter(0);
      p.setLineSpacing(1.0);
    }
  }
}
/*function hideFourthTable_(body) {
  const tables = body.getTables();
  if (tables.length < 4) return;
  
  const table = tables[3];
  const numRows = table.getNumRows();
  
  for (let r = 0; r < numRows; r++) {
    const row = table.getRow(r);
    for (let c = 0; c < row.getNumCells(); c++) {
      const cell = row.getCell(c);
      cell.setBackgroundColor('#ffffff');
      const p = cell.getChild(0).asParagraph();
      p.setForegroundColor('#ffffff');
    }
  }
}*/

function hideFourthTable_(body) {
  const tables = body.getTables();
  if (tables.length < 4) return;
  const table = tables[3];
  table.removeFromParent(); // Hapus seluruh tabel
}

function updateEmailPemintaST_(idSuratTugas, newEmail) {
  try {
    return updateCellById_('Surat_Tugas', idSuratTugas, COL.ST.PEMINTA_EMAIL + 1, newEmail)
      ? { success: true }
      : { success: false, message: "ID Surat Tugas tidak ditemukan." };
  } catch (e) { logError_('updateEmailPemintaST', e); return { success: false, message: e.message }; }
}

function getDashboardDataST_() {
  try {
    const sheet = getSheetOrNull_("Surat_Tugas");
    if (!sheet) {
      return { success: false, message: "Sheet Surat_Tugas tidak ditemukan." };
    }
    const data = sheet.getDataRange().getValues();
    if (data.length <= 1) {
      return {
        success: true,
        data: {
          total: 0,
          bulanIni: 0,
          aktif: 0,
          belumGenerate: 0,
          belumKirim: 0,
          rataPeserta: 0,
          status: { Direncanakan: 0, Tergenerate: 0, Terlaksana: 0, Batal: 0 },
          perBulan: Array(12).fill(0)
        }
      };
    }

    const today = new Date();
    const bulanIni = today.getMonth();
    const tahunIni = today.getFullYear();
    let total = 0,
      bulanIniCount = 0,
      aktif = 0,
      belumGenerate = 0,
      belumKirim = 0;
    let totalPeserta = 0;
    const statusCount = { Direncanakan: 0, Tergenerate: 0, Terlaksana: 0, Batal: 0 };
    const perBulan = Array(12).fill(0);

    // Tanggal sekarang tanpa jam untuk perbandingan
    const now = new Date();
    now.setHours(0, 0, 0, 0);

    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      if (!row[COL.ST.ID] || row[COL.ST.ID].toString().trim() === "") continue;
      total++;

      // Status (kolom R = index 17)
      const status = normStatusST_(row[COL.ST.STATUS]);
      if (statusCount.hasOwnProperty(status)) statusCount[status]++;
      else statusCount[status] = 1;

      // Jumlah peserta (kolom M = index 12)
      const jml = parseInt(row[COL.ST.JML_PESERTA]) || 0;
      totalPeserta += jml;

      // Tanggal Mulai (kolom E = index 4)
      const tglMulai = row[COL.ST.TGL_MULAI] ? new Date(row[COL.ST.TGL_MULAI]) : null;
      if (tglMulai && !isNaN(tglMulai)) {
        // Tren per bulan (berdasarkan tanggal mulai)
        if (tglMulai.getFullYear() === tahunIni) {
          perBulan[tglMulai.getMonth()]++;
        }
        // Bulan ini
        if (tglMulai.getMonth() === bulanIni && tglMulai.getFullYear() === tahunIni) {
          bulanIniCount++;
        }
        // Aktif (mulai ≤ hari ini ≤ selesai)
        const tglSelesai = row[COL.ST.TGL_SELESAI] ? new Date(row[COL.ST.TGL_SELESAI]) : new Date(tglMulai);   // kosong = tugas satu hari
        if (tglSelesai && !isNaN(tglSelesai)) {
          const mulai = new Date(tglMulai);
          mulai.setHours(0, 0, 0, 0);
          const selesai = new Date(tglSelesai);
          selesai.setHours(0, 0, 0, 0);
          if (mulai <= now && selesai >= now) {
            aktif++;
          }
        }
      }

      // Belum generate (Docs dan PDF kosong, kolom P & Q = index 15 & 16)
      if (!row[COL.ST.URL_DOCS] && !row[COL.ST.URL_PDF]) {
        belumGenerate++;
      }

      // Belum kirim email (kolom S = index 18)
      const statusEmail = row[COL.ST.STATUS_EMAIL] ? row[COL.ST.STATUS_EMAIL].toString() : 'Belum Dikirim';
      if (statusEmail === 'Belum Dikirim') {
        belumKirim++;
      }
    }

    const rataPeserta = total > 0 ? Math.round(totalPeserta / total) : 0;

    return {
      success: true,
      data: {
        total: total,
        bulanIni: bulanIniCount,
        aktif: aktif,
        belumGenerate: belumGenerate,
        belumKirim: belumKirim,
        rataPeserta: rataPeserta,
        status: statusCount,
        perBulan: perBulan
      }
    };
  } catch (e) { logError_('getDashboardDataST', e); return { success: false, message: e.message }; }
}

function getListSuratTugasForDashboard_() {
  try {
    const sheet = getSheetOrNull_("Surat_Tugas");
    if (!sheet) return [];
    const data = sheet.getDataRange().getValues();
    let list = [];
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      if (!row[COL.ST.ID] || row[COL.ST.ID].toString().trim() === "") continue;
      list.push({
        id: row[COL.ST.ID] ? row[COL.ST.ID].toString() : '',
        nomor: row[COL.ST.NOMOR] ? row[COL.ST.NOMOR].toString() : '',
        judul: row[COL.ST.JUDUL] ? row[COL.ST.JUDUL].toString() : '',
        tglMulai: normDate_(row[COL.ST.TGL_MULAI]),
        tglSelesai: normDate_(row[COL.ST.TGL_SELESAI]),
        jamMulai: normJam_(row[COL.ST.JAM_MULAI]),
        jamSelesai: normJam_(row[COL.ST.JAM_SELESAI]),
        zona: normZona_(row[COL.ST.ZONA]),
        tempat: row[COL.ST.TEMPAT] ? row[COL.ST.TEMPAT].toString() : '',
        pemintaNama: row[COL.ST.PEMINTA_NAMA] ? row[COL.ST.PEMINTA_NAMA].toString() : '',
        jumlahPeserta: parseInt(row[COL.ST.JML_PESERTA]) || 0,
        statusPenugasan: normStatusST_(row[COL.ST.STATUS])
      });
    }
    list.sort((a, b) => {
      const da = new Date(a.tglMulai);
      const db = new Date(b.tglMulai);
      return db - da;
    });
    return list;
  } catch (e) { logError_('getListSuratTugasForDashboard', e); return []; }
}

function getPegawaiKodeMap_() {
  const cached = getCache_('cache_pegawai_kode');
  if (cached) return cached;
  try {
    const sheet = getSheetOrNull_("Pegawai");
    if (!sheet) return {};
    const data = sheet.getDataRange().getValues();
    const map = {};
    for (let i = 1; i < data.length; i++) {
      const nama = data[i][COL.PEGAWAI.NAMA] ? data[i][COL.PEGAWAI.NAMA].toString().trim() : '';
      const kode = data[i][COL.PEGAWAI.KETERANGAN] ? data[i][COL.PEGAWAI.KETERANGAN].toString().trim() : 'ZZZ';
      if (nama) map[nama] = kode;
    }
    setCache_('cache_pegawai_kode', map);
    return map;
  } catch (e) {
    return {};
  }
}

// ==========================================
// SURAT TUGAS PANITIA
// ==========================================

function simpanDataSuratTugasPanitia_(payload) {
  try {
    let sheet = getSheetOrNull_("Surat_Tugas_Panitia");
    if (!sheet) {
      sheet = getSpreadsheet_().insertSheet("Surat_Tugas_Panitia");
      sheet.appendRow([
        "ID", "Nomor", "Tgl Surat", "Judul", "Tgl Mulai", "Tgl Selesai",
        "Tempat", "Pejabat Nik", "Pejabat Nama", "Pejabat Jabatan",
        "Peserta Nama", "Peserta Nik", "Peserta Tugas", "Jml Peserta",
        "URL Docs", "URL PDF", "Status", "Timestamp", "Bahasa" // ← ditambahkan
      ]);
    }
    const ts = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");
    const prefix = "STP-" + payload.tglMulai.replace(/-/g,"") + "-";
    const dataAll = sheet.getDataRange().getValues();
    let maxSeq = 0;
    for (let i = 1; i < dataAll.length; i++) {
      let rowId = dataAll[i][COL.STP.ID] ? dataAll[i][COL.STP.ID].toString() : "";
      if (rowId.startsWith(prefix)) {
        let num = parseInt(rowId.substring(prefix.length), 10);
        if (!isNaN(num) && num > maxSeq) maxSeq = num;
      }
    }
    const newId = prefix + String(maxSeq + 1).padStart(3, "0");
    sheet.appendRow([
      newId, payload.nomor, payload.tglSurat, payload.judul,
      payload.tglMulai, payload.tglSelesai, payload.tempat,
      payload.pejabatNik, payload.pejabatNama, payload.pejabatJabatan,
      payload.pesertaNama, payload.pesertaNik, payload.pesertaTugas,
      payload.jumlahPeserta,
      "", "", "Direncanakan", ts,
      payload.bahasa || "ID" // ← index 18
    ]);
    hjTulis_(sheet, sheet.getLastRow(), 'STP', { tgl_surat: payload.tglSurat || '', tgl_mulai: payload.tglMulai || '', tgl_selesai: payload.tglSelesai || '' }, payload.hijri);
    return { success: true, message: "Surat Tugas Panitia berhasil disimpan dengan ID: " + newId };
  } catch (e) { logError_('simpanDataSuratTugasPanitia', e); return { success: false, message: e.message }; }
}

function getListSuratTugasPanitia_() {
  try {
    const sheet = getSheetOrNull_("Surat_Tugas_Panitia");
    if (!sheet) return [];
    const data = sheet.getDataRange().getValues(), petaRapat = rapatPetaSumber_();
    let list = [];
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      if (!row[COL.STP.ID] || row[COL.STP.ID].toString().trim() === "") continue;
      list.push({
        rapatTerkait: petaRapat['STP:' + row[COL.STP.ID].toString().trim()] || [],
        id: row[COL.STP.ID] ? row[COL.STP.ID].toString() : '',
        nomor: row[COL.STP.NOMOR] ? row[COL.STP.NOMOR].toString() : '',
        tglSurat: normDate_(row[COL.STP.TGL_SURAT]),
        judul: row[COL.STP.JUDUL] ? row[COL.STP.JUDUL].toString() : '',
        tglMulai: normDate_(row[COL.STP.TGL_MULAI]),
        tglSelesai: normDate_(row[COL.STP.TGL_SELESAI]),
        tempat: row[COL.STP.TEMPAT] ? row[COL.STP.TEMPAT].toString() : '',
        pejabatNik: row[COL.STP.PEJABAT_NIK] ? row[COL.STP.PEJABAT_NIK].toString() : '',
        pejabatNama: row[COL.STP.PEJABAT_NAMA] ? row[COL.STP.PEJABAT_NAMA].toString() : '',
        pejabatJabatan: row[COL.STP.PEJABAT_JABATAN] ? row[COL.STP.PEJABAT_JABATAN].toString() : '',
        pesertaNama: row[COL.STP.PESERTA_NAMA] ? row[COL.STP.PESERTA_NAMA].toString() : '',
        pesertaNik: row[COL.STP.PESERTA_NIK] ? row[COL.STP.PESERTA_NIK].toString() : '',
        pesertaTugas: row[COL.STP.PESERTA_TUGAS] ? row[COL.STP.PESERTA_TUGAS].toString() : '',
        jumlahPeserta: row[COL.STP.JML_PESERTA] ? parseInt(row[COL.STP.JML_PESERTA]) || 0 : 0,
        urlDocs: row[COL.STP.URL_DOCS] ? row[COL.STP.URL_DOCS].toString() : '',
        urlPdf: row[COL.STP.URL_PDF] ? row[COL.STP.URL_PDF].toString() : '',
        status: row[COL.STP.STATUS] ? row[COL.STP.STATUS].toString() : 'Direncanakan',
        timestamp: row[COL.STP.TIMESTAMP] ? row[COL.STP.TIMESTAMP].toString() : '',
        hijri: hjBaca_(row, 'STP'),
        bahasa: row[COL.STP.BAHASA] ? row[COL.STP.BAHASA].toString() : 'ID' // ← ditambahkan
      });
    }
    list.sort((a,b) => new Date(b.tglMulai) - new Date(a.tglMulai));
    return list;
  } catch (e) { logError_('getListSuratTugasPanitia', e); return []; }
}

function updateDataSuratTugasPanitia_(id, payload) {
  try {
    const sheet = getSheetOrNull_("Surat_Tugas_Panitia");
    if (!sheet) throw new Error("Sheet tidak ditemukan!");
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][COL.STP.ID] && data[i][COL.STP.ID].toString() === id.toString()) {
        const r = i + 1;
        sheet.getRange(r, 2).setValue(payload.nomor || '');
        sheet.getRange(r, 3).setValue(payload.tglSurat || '');
        sheet.getRange(r, 4).setValue(payload.judul || '');
        sheet.getRange(r, 5).setValue(payload.tglMulai || '');
        sheet.getRange(r, 6).setValue(payload.tglSelesai || '');
        sheet.getRange(r, 7).setValue(payload.tempat || '');
        sheet.getRange(r, 8).setValue(payload.pejabatNik || '');
        sheet.getRange(r, 9).setValue(payload.pejabatNama || '');
        sheet.getRange(r, 10).setValue(payload.pejabatJabatan || '');
        sheet.getRange(r, 11).setValue(payload.pesertaNama || '');
        sheet.getRange(r, 12).setValue(payload.pesertaNik || '');
        sheet.getRange(r, 13).setValue(payload.pesertaTugas || '');
        sheet.getRange(r, 14).setValue(payload.jumlahPeserta || 0);
        sheet.getRange(r, 19).setValue(payload.bahasa || 'ID'); // ← kolom S (index 18)
        hjTulis_(sheet, r, 'STP', { tgl_surat: payload.tglSurat || '', tgl_mulai: payload.tglMulai || '', tgl_selesai: payload.tglSelesai || '' }, payload.hijri);
        return { success: true, message: "Surat Tugas Panitia berhasil diperbarui." };
      }
    }
    return { success: false, message: "Data tidak ditemukan." };
  } catch (e) { logError_('updateDataSuratTugasPanitia', e); return { success: false, message: e.message }; }
}

function hapusDataSuratTugasPanitia_(id) {
  try {
    const sheet = getSheetOrNull_("Surat_Tugas_Panitia");
    if (!sheet) throw new Error("Sheet tidak ditemukan!");
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][COL.STP.ID] && data[i][COL.STP.ID].toString() === id.toString()) {
        const uDocs = data[i][COL.STP.URL_DOCS], uPdf = data[i][COL.STP.URL_PDF];
        sheet.deleteRow(i + 1);
        trashDriveFileByUrl_(uDocs, ''); trashDriveFileByUrl_(uPdf, '');
        return { success: true, message: "Surat Tugas Panitia dihapus." };
      }
    }
    return { success: false, message: "Data tidak ditemukan." };
  } catch (e) { logError_('hapusDataSuratTugasPanitia', e); return { success: false, message: e.message }; }
}

// Generate dokumen Panitia — butuh Template ID & Folder tersendiri
// Tambahkan dulu di sheet Settings: "STP_Template_ID" dan "STP_Folder_Gen_ID"
function generateDokumenStp_(id, format) {
  try {
    const sheet = getSheetOrNull_("Surat_Tugas_Panitia");
    const data = sheet.getDataRange().getValues();
    let rowIdx = -1, row = null;
    for (let i = 1; i < data.length; i++) {
      if (data[i][COL.STP.ID] && data[i][COL.STP.ID].toString() === id.toString()) { rowIdx = i; row = data[i]; break; }
    }
    if (!row) throw new Error("Data Surat Tugas Panitia tidak ditemukan!");

    const bahasa = row[COL.STP.BAHASA] ? row[COL.STP.BAHASA].toString() : 'ID';
    const s = getSettings_().data || {};
    const templateId = (bahasa === 'EN') ? s.stpTmplEN : s.stpTmplID;

    if (!templateId) throw new Error("ID Template Surat Tugas Panitia (" + bahasa + ") belum diatur di Pengaturan!");
    if (!s.stpFolderGen) throw new Error("ID Folder hasil generate Panitia belum diatur di Pengaturan!");

    const folderTarget = DriveApp.getFolderById(s.stpFolderGen);
    const fileName = tahunDariNomor_(row[COL.STP.NOMOR], row[COL.STP.TGL_SURAT]) + "_STP_" + bahasa + "_" + (row[COL.STP.NOMOR] || id) + "_" + row[COL.STP.JUDUL];
    const copyFile = DriveApp.getFileById(templateId).makeCopy(fileName, folderTarget);
    const doc = DocumentApp.openById(copyFile.getId());
    const body = doc.getBody();

    body.replaceText("{{NOMOR_STP}}", row[COL.STP.NOMOR] || "-");
    body.replaceText("{{TANGGAL_STP}}", formatTanggalIndonesia_(row[COL.STP.TGL_SURAT]));
    body.replaceText("{{TANGGAL_HIJRIYAH}}", hjUntukDokumen_(row, 'STP', 'tgl_surat', row[COL.STP.TGL_SURAT]));           // tanggal surat (Hijriyah)
    body.replaceText("{{TANGGAL_MULAI_HIJRIYAH}}", hjUntukDokumen_(row, 'STP', 'tgl_mulai', row[COL.STP.TGL_MULAI]));
    body.replaceText("{{TANGGAL_SELESAI_HIJRIYAH}}", hjUntukDokumen_(row, 'STP', 'tgl_selesai', row[COL.STP.TGL_SELESAI]));
    body.replaceText("{{JUDUL_PENUGASAN_STP}}", row[COL.STP.JUDUL] || "-");
    body.replaceText("{{TANGGAL_MULAI_STP}}", formatTanggalIndonesia_(row[COL.STP.TGL_MULAI]));
    body.replaceText("{{TANGGAL_SELESAI_STP}}", formatTanggalIndonesia_(row[COL.STP.TGL_SELESAI]));
    body.replaceText("{{TEMPAT_PENUGASAN_STP}}", row[COL.STP.TEMPAT] || "-");
    body.replaceText("{{NIK_PEJABAT_STP}}", row[COL.STP.PEJABAT_NIK] || "-");
    body.replaceText("{{NAMA_PEJABAT_STP}}", row[COL.STP.PEJABAT_NAMA] || "-");
    body.replaceText("{{JABATAN_STP}}", row[COL.STP.PEJABAT_JABATAN] || "-");

    const namaArr = row[COL.STP.PESERTA_NAMA] ? row[COL.STP.PESERTA_NAMA].toString().split("|") : [];
    const nikArr = row[COL.STP.PESERTA_NIK] ? row[COL.STP.PESERTA_NIK].toString().split("|") : [];
    const tugasArr = row[COL.STP.PESERTA_TUGAS] ? row[COL.STP.PESERTA_TUGAS].toString().split("|") : [];

    /*const tables = body.getTables();
    if (tables.length > 0) {
      const t = tables[4];
      while (t.getNumRows() > 1) t.removeRow(1);
      for (let i = 0; i < namaArr.length; i++) {
        const tr = t.appendTableRow();
        tr.appendTableCell((i + 1).toString());
        tr.appendTableCell(namaArr[i] || "-");
        tr.appendTableCell(nikArr[i] || "-");
        tr.appendTableCell(tugasArr[i] || "-");
      }
    }*/

    const tables = body.getTables();
if (tables.length > 0) {
  const t = tables[4];

  // 1. SET HEADER
  const header = t.getRow(0);
  header.getCell(0).setText("No");
  header.getCell(1).setText("Nama");
  header.getCell(2).setText("NIK/NIM");
  header.getCell(3).setText("Tugas");

  for(let c = 0; c < 4; c++){
    setCellAlignment(header.getCell(c), DocumentApp.HorizontalAlignment.CENTER, DocumentApp.VerticalAlignment.CENTER, true); // true = bold
  }

  // 2. HAPUS BARIS LAMA
  while (t.getNumRows() > 1) t.removeRow(1);

  // 3. ISI DATA BARU
  for (let i = 0; i < namaArr.length; i++) {
    const tr = t.appendTableRow();
    const cell1 = tr.appendTableCell((i + 1).toString());
    const cell2 = tr.appendTableCell(namaArr[i] || "-");
    const cell3 = tr.appendTableCell(nikArr[i] || "-");
    const cell4 = tr.appendTableCell(tugasArr[i] || "-");

    setCellAlignment(cell1, DocumentApp.HorizontalAlignment.CENTER, DocumentApp.VerticalAlignment.CENTER, false); // false = unbold
    setCellAlignment(cell2, DocumentApp.HorizontalAlignment.LEFT, DocumentApp.VerticalAlignment.CENTER, false);
    setCellAlignment(cell3, DocumentApp.HorizontalAlignment.CENTER, DocumentApp.VerticalAlignment.CENTER, false);
    setCellAlignment(cell4, DocumentApp.HorizontalAlignment.CENTER, DocumentApp.VerticalAlignment.CENTER, false);
  }
}

// Fungsi helper
function setCellAlignment(cell, hAlign, vAlign, isBold){
  cell.setVerticalAlignment(vAlign);

  for(let p = 0; p < cell.getNumChildren(); p++){
    let child = cell.getChild(p);
    if(child.getType() == DocumentApp.ElementType.PARAGRAPH){
      let para = child.asParagraph();
      para.setAlignment(hAlign);
      para.setBold(isBold); // ini kuncinya. header true, data false
    }
  }
}

    doc.saveAndClose();
    jedaJikaPdf_(3000, format === 'pdf');
    function setView(f) { try { applySharing_(f); } catch (e) {} }

    if (format === 'pdf') {
      const pdfBlob = copyFile.getAs('application/pdf');
      const pdfFile = folderTarget.createFile(pdfBlob).setName(fileName + ".pdf");
      setView(pdfFile);
      copyFile.setTrashed(true);
      updateCellById_('Surat_Tugas_Panitia', id, COL.STP.URL_PDF + 1, pdfFile.getUrl());
      updateCellById_('Surat_Tugas_Panitia', id, COL.STP.STATUS + 1, "Tergenerate");
      return { success: true, message: "PDF (" + bahasa + ") berhasil dibuat!", urlPdf: pdfFile.getUrl() };
    } else {
      setView(copyFile);
      updateCellById_('Surat_Tugas_Panitia', id, COL.STP.URL_DOCS + 1, copyFile.getUrl());
      updateCellById_('Surat_Tugas_Panitia', id, COL.STP.STATUS + 1, "Tergenerate");
      return { success: true, message: "Docs (" + bahasa + ") berhasil dibuat!", urlDocs: copyFile.getUrl() };
    }
  } catch (e) { logError_('setCellAlignment', e); return { success: false, message: e.message }; }
}

// ==========================================================================
// API PUBLIK (dipanggil dari client lewat google.script.run).
// Setiap fungsi: (1) memeriksa token sesi + hak akses di SERVER, (2) daftar/dashboard memakai cache berversi,
// (3) fungsi yang mengubah data memakai lock dan dicatat ke Log_Aktivitas.
// Implementasi asli ada di fungsi berakhiran "_" (privat, tidak bisa dipanggil dari browser).
// ==========================================================================

function getDashboardData(token) {
  const user = requireAuth_(token);
  return cachedList_('dash', function () { return getDashboardData_(); });
}

function getDaftarPegawai(token) {
  const user = requireAuth_(token);
  return getDaftarPegawai_();
}

function getDaftarPejabat(token) {
  const user = requireAuth_(token);
  return getDaftarPejabat_();
}

function simpanPegawai(token, formData) {
  const user = requireWrite_(token, ["manajemen-db"]);
  return auditCall_(user, 'simpanPegawai', [formData], function () { return runLocked_(function () { return simpanPegawai_(formData); }); });
}

function simpanPejabat(token, formData) {
  const user = requireWrite_(token, ["manajemen-db"]);
  return auditCall_(user, 'simpanPejabat', [formData], function () { return runLocked_(function () { return simpanPejabat_(formData); }); });
}

function updatePegawai(token, oldNama, newData) {
  const user = requireWrite_(token, ["manajemen-db"]);
  return auditCall_(user, 'updatePegawai', [oldNama, newData], function () { return runLocked_(function () { return updatePegawai_(oldNama, newData); }); });
}

function updatePejabat(token, oldNama, newData) {
  const user = requireWrite_(token, ["manajemen-db"]);
  return auditCall_(user, 'updatePejabat', [oldNama, newData], function () { return runLocked_(function () { return updatePejabat_(oldNama, newData); }); });
}

function hapusPegawai(token, nama) {
  const user = requireWrite_(token, ["manajemen-db"]);
  return auditCall_(user, 'hapusPegawai', [nama], function () { return runLocked_(function () { return hapusPegawai_(nama); }); });
}

function hapusPejabat(token, nama) {
  const user = requireWrite_(token, ["manajemen-db"]);
  return auditCall_(user, 'hapusPejabat', [nama], function () { return runLocked_(function () { return hapusPejabat_(nama); }); });
}

function simpanDataRapat(token, formData) {
  const user = requireWrite_(token, ["input-form"]);
  return auditCall_(user, 'simpanDataRapat', [formData], function () { return runLocked_(function () { return simpanDataRapat_(formData); }); });
}

function hapusDataRapat(token, idRapat) {
  const user = requireWrite_(token, ["input-form"]);
  return auditCall_(user, 'hapusDataRapat', [idRapat], function () { return runLocked_(function () { return hapusDataRapat_(idRapat); }); });
}

function updateStatusRapat(token, idRapat, statusBaru) {
  const user = requireWrite_(token, ["input-form"]);
  return auditCall_(user, 'updateStatusRapat', [idRapat, statusBaru], function () { return runLocked_(function () { return updateStatusRapat_(idRapat, statusBaru); }); });
}

function getListUndanganUntukRapat(token, editId) {
  requireMenu_(token, ["input-form"]);
  return getListUndanganUntukRapat_(String(editId || ''));
}

function getListRapatForInput(token) {
  const user = requireAuth_(token);
  return cachedList_('rapat', function () { return getListRapatForInput_(); });
}

function getRuangAktif(token) {
  requireMenu_(token, ["ruang", "ruang-kelola", "input-form"]);
  return getRuangAktif_();
}
function getPapanRuang(token) { requireMenu_(token, ["ruang"]); return getPapanRuang_(); }
function cariRuangKosong(token, p) { requireMenu_(token, ["ruang"]); return cariRuangKosong_(p); }
function getJadwalHarianRuang(token, tanggal) { requireMenu_(token, ["ruang"]); return getJadwalHarianRuang_(tanggal); }
function getKalenderRuang(token, tahun, bulan, mode, kode) { requireMenu_(token, ["ruang"]); return getKalenderRuang_(tahun, bulan, mode, kode); }
function getLaporanRuang(token, awal, akhir) { requireMenu_(token, ["ruang"]); return getLaporanRuang_(awal, akhir); }
function getListPemesananRuang(token) { requireMenu_(token, ["ruang"]); return getListPemesananRuang_(); }
function simpanPemesananRuang(token, p) {
  const user = requireWrite_(token, ["ruang"]);
  return auditCall_(user, 'simpanPemesananRuang', [{ ruang: p && p.ruang, judul: p && p.keperluan }], function () { return runLocked_(function () { return simpanPemesananRuang_(p, user); }); });
}
function batalkanPemesananRuang(token, id, alasan) {
  const user = requireWrite_(token, ["ruang"]);
  return auditCall_(user, 'batalkanPemesananRuang', [id], function () { return runLocked_(function () { return batalkanPemesananRuang_(id, alasan); }); });
}
function getDaftarRuangKelola(token) {
  requireMenu_(token, ["ruang-kelola"]);
  const k = ruangKonfig_();
  return { ruang: bacaRuang_(), konfig: { buka: k.buka, tutup: k.tutup, hari: k.hari } };
}
function getLokasiTakTerpetakan(token) { requireMenu_(token, ["ruang-kelola"]); return getLokasiTakTerpetakan_(); }
function simpanRuang(token, p) {
  const user = requireWrite_(token, ["ruang-kelola"]);
  return auditCall_(user, 'simpanRuang', [{ id: p && p.kode, nama: p && p.nama }], function () { return runLocked_(function () { return simpanRuang_(p); }); });
}
function tambahAliasRuang(token, kode, alias) {
  const user = requireWrite_(token, ["ruang-kelola"]);
  return auditCall_(user, 'tambahAliasRuang', [{ id: kode, nama: alias }], function () { return runLocked_(function () { return tambahAliasRuang_(kode, alias); }); });
}
function simpanKonfigRuang(token, p) {
  const user = requireWrite_(token, ["ruang-kelola"]);
  return auditCall_(user, 'simpanKonfigRuang', [{ nama: p && (p.buka + '-' + p.tutup) }], function () { return runLocked_(function () { return simpanKonfigRuang_(p); }); });
}

function getKelompokPakai(token) {
  const user = requireAuth_(token);
  return getKelompok_(user, true);
}
function getKelompokKelola(token) {
  const user = requireMenu_(token, ["kelompok", "kelompok-kelola"]);
  return getKelompok_(user, false);
}
function simpanKelompok(token, p) {
  const user = requireWrite_(token, ["kelompok", "kelompok-kelola", "input-form", "st-input", "st-panitia-input"]);
  return auditCall_(user, 'simpanKelompok', [{ id: p && p.id, nama: p && p.nama }], function () { return runLocked_(function () { return simpanKelompok_(p, user); }); });
}
function hapusKelompok(token, id) {
  const user = requireWrite_(token, ["kelompok", "kelompok-kelola"]);
  return auditCall_(user, 'hapusKelompok', [id], function () { return runLocked_(function () { return hapusKelompok_(id, user); }); });
}

function getListNomorSurat(token) {
  requireMenu_(token, ["nomor-surat"]);
  return cachedList_('nomorSurat', function () { return getListNomorSurat_(); });
}
function previewNomorIcmb(token, tanggal) {
  requireWrite_(token, ["nomor-surat"]);
  return previewNomorIcmb_(tanggal);
}
function simpanNomorSurat(token, payload) {
  const user = requireWrite_(token, ["nomor-surat"]);
  const ringkas = { jenis: payload && payload.jenis, nomor: payload && payload.nomor };
  return auditCall_(user, 'simpanNomorSurat', [ringkas], function () { return runLocked_(function () { return simpanNomorSurat_(payload, user); }); });
}
function updateNomorSurat(token, id, payload) {
  const user = requireWrite_(token, ["nomor-surat"]);
  return auditCall_(user, 'updateNomorSurat', [id], function () { return runLocked_(function () { return updateNomorSurat_(id, payload); }); });
}
function uploadFileNomorSurat(token, id, file) {
  const user = requireWrite_(token, ["nomor-surat"]);
  return auditCall_(user, 'uploadFileNomorSurat', [id], function () { return runLocked_(function () { return uploadFileNomorSurat_(id, file); }); });
}
function ubahStatusNomorSurat(token, id, aksi, alasan) {
  const user = requireWrite_(token, ["nomor-surat"]);
  return auditCall_(user, 'ubahStatusNomorSurat', [id, aksi], function () { return runLocked_(function () { return ubahStatusNomorSurat_(id, aksi, alasan); }); });
}

function getJenisBerkasKustom(token) {
  requireMenu_(token, ["generate-berkas"]);
  return getTemplateKustom_().map(function (k) { return { kode: k.kode, nama: k.nama }; });   // ID template tidak dikirim ke klien
}

function getListRapatGenerate(token) {
  const user = requireMenu_(token, ["generate-berkas"]);
  return cachedList_('rapatGen', function () { return getListRapatGenerate_(); });
}

function kirimBerkasEmail(token, idRapat, emailTarget) {
  const user = requireWrite_(token, ["generate-berkas"]);
  return auditCall_(user, 'kirimBerkasEmail', [idRapat, emailTarget], function () { return kirimBerkasEmail_(idRapat, emailTarget); });
}

function getRapatForKalender(token) {
  const user = requireMenu_(token, ["kalender-reminder"]);
  return cachedList_('kal', function () { return getRapatForKalender_(); });
}

function kirimPengingatKalender(token, idRapat) {
  const user = requireWrite_(token, ["kalender-reminder"]);
  return auditCall_(user, 'kirimPengingatKalender', [idRapat], function () { return runLocked_(function () { return kirimPengingatKalender_(idRapat); }); });
}

function getLaporanData(token, filterBulan, filterTahun) {
  const user = requireMenu_(token, ["laporan-export"]);
  return getLaporanData_(filterBulan, filterTahun);
}

function generateLaporanDocs(token, filterBulan, filterTahun) {
  const user = requireWrite_(token, ["laporan-export"]);
  return auditCall_(user, 'generateLaporanDocs', [filterBulan, filterTahun], function () { return generateLaporanDocs_(filterBulan, filterTahun); });
}

function simpanNotulen(token, data) {
  const user = requireWrite_(token, ["notulen"]);
  return auditCall_(user, 'simpanNotulen', [data], function () { return runLocked_(function () { return simpanNotulen_(data); }); });
}

function getListNotulen(token) {
  const user = requireMenu_(token, ["notulen"]);
  return cachedList_('ntl', function () { return getListNotulen_(); });
}

function hapusNotulen(token, idNotulen) {
  const user = requireWrite_(token, ["notulen"]);
  return auditCall_(user, 'hapusNotulen', [idNotulen], function () { return runLocked_(function () { return hapusNotulen_(idNotulen); }); });
}

function generateCetakNotulen(token, idNotulen, format) {
  const user = requireWrite_(token, ["notulen"]);
  return auditCall_(user, 'generateCetakNotulen', [idNotulen, format], function () { return generateCetakNotulen_(idNotulen, format); });
}

function getSettings(token) {
  const user = requireAdmin_(token);
  const r = getSettings_();
  if (r && r.success && r.data) r.data = Object.assign({}, r.data, { landingDefault: LANDING_DEFAULT_ });
  return r;
}

function saveSettings(token, formData) {
  const user = requireSuper_(token);
  return auditCall_(user, 'saveSettings', [formData], function () { return runLocked_(function () { return saveSettings_(formData); }); });
}

// Pratinjau & email contoh tampilan (nilai form belum disimpan boleh dipakai)
function emailPratinjau(token, form) {
  requireSuper_(token);
  try { return { success: true, html: emailContohHtml_(form || {}, true) }; } catch (e) { logError_('emailPratinjau', e); return { success: false, message: e.message }; }
}
function emailKirimContoh(token, form) {
  const u = requireSuper_(token);
  try {
    if (!kuotaCukup_(1)) return { success: false, message: 'Kuota email harian hampir habis. Coba lagi besok.' };
    const to = emailTujuan_(u.email);
    if (!to) return { success: false, message: 'Akun Anda belum memiliki email tujuan. Isi Email Kontak di profil.' };
    const c = emailKonfig_(form || {});
    GmailApp.sendEmail(to, '[' + c.nama + '] Contoh tampilan email', 'Ini contoh tampilan email dari pengaturan Anda.', { htmlBody: emailContohHtml_(form || {}, true), name: c.sender });
    return { success: true, message: 'Email contoh dikirim ke ' + to + '.' };
  } catch (e) { logError_('emailKirimContoh', e); return { success: false, message: 'Gagal mengirim: ' + e.message }; }
}

function prosesGenerateBerkas(token, idRapat, tipeDokumen, formatOutput) {
  const user = requireWrite_(token, ["generate-berkas"]);
  return auditCall_(user, 'prosesGenerateBerkas', [idRapat, tipeDokumen, formatOutput], function () { return prosesGenerateBerkas_(idRapat, tipeDokumen, formatOutput); });
}

function getDaftarUsers(token) {
  const user = requireAdminMenu_(token, 'manajemen-user');
  return getDaftarUsers_();
}

function simpanUser(token, formData) {
  const user = requireAdminMenu_(token, 'manajemen-user');
  return auditCall_(user, 'simpanUser', [formData], function () { return runLocked_(function () { return simpanUser_(formData); }); });
}

function importUsers(token, rows, opsi) {
  const user = requireAdminMenu_(token, 'manajemen-user');
  const jumlah = Array.isArray(rows) ? rows.length : 0;
  return auditCall_(user, 'importUsers', [jumlah + ' baris' + (opsi && opsi.simulasi ? ' (simulasi)' : '')], function () { return runLocked_(function () { return importUsers_(user, rows, opsi); }); });
}

function updateUserStatus(token, email, newStatus) {
  const user = requireAdminMenu_(token, 'manajemen-user');
  return auditCall_(user, 'updateUserStatus', [email, newStatus], function () { return runLocked_(function () { return updateUserStatus_(email, newStatus); }); });
}

function hapusUser(token, email) {
  const user = requireAdminMenu_(token, 'manajemen-user');
  return auditCall_(user, 'hapusUser', [email], function () { return runLocked_(function () { return hapusUser_(email); }); });
}

function updateUserProfile(token, formData) {
  const user = requireAuth_(token);
  return auditCall_(user, 'updateUserProfile', [formData], function () { return runLocked_(function () { return updateUserProfile_(CURRENT_USER_.email, formData); }); });
}

function simpanDataSuratTugas(token, payload) {
  const user = requireWrite_(token, ["st-input"]);
  return auditCall_(user, 'simpanDataSuratTugas', [payload], function () { return runLocked_(function () { return simpanDataSuratTugas_(payload); }); });
}

function generateDokumenST(token, idSuratTugas, format, bahasa, hideTable4, denganTtd) {
  const user = requireWrite_(token, ["st-generate", "st-input"]);
  const ttd = denganTtd === true || denganTtd === 'true';
  if (ttd && !hasMenu_(user, ['st-ttd'])) throw new Error('AKSES_DITOLAK: Anda tidak berhak membuat surat tugas bertanda tangan.');
  return auditCall_(user, ttd ? 'generateDokumenST(TTD)' : 'generateDokumenST', [idSuratTugas, format, bahasa, hideTable4, ttd], function () { return generateDokumenST_(idSuratTugas, format, bahasa, hideTable4, ttd); });
}

function unggahTtdPejabat(token, nama, fileObj) {
  const user = requireAdmin_(token);
  return auditCall_(user, 'unggahTtdPejabat', [nama], function () { return runLocked_(function () { return unggahTtdPejabat_(nama, fileObj); }); });
}
function hapusTtdPejabat(token, nama) {
  const user = requireAdmin_(token);
  return auditCall_(user, 'hapusTtdPejabat', [nama], function () { return runLocked_(function () { return hapusTtdPejabat_(nama); }); });
}

function getListSuratTugas(token) {
  const user = requireMenu_(token, ["st-input", "st-generate", "st-monitoring"]);
  return cachedList_('st', function () { return getListSuratTugas_(); });
}

function hapusDataSuratTugas(token, idSuratTugas) {
  const user = requireWrite_(token, ["st-input"]);
  return auditCall_(user, 'hapusDataSuratTugas', [idSuratTugas], function () { return runLocked_(function () { return hapusDataSuratTugas_(idSuratTugas); }); });
}

function updateDataSuratTugas(token, idSuratTugas, payload) {
  const user = requireWrite_(token, ["st-input"]);
  return auditCall_(user, 'updateDataSuratTugas', [idSuratTugas, payload], function () { return runLocked_(function () { return updateDataSuratTugas_(idSuratTugas, payload); }); });
}

function updateStatusSuratTugas(token, idSuratTugas, statusBaru) {
  const user = requireWrite_(token, ["st-input", "st-generate", "st-monitoring"]);
  return auditCall_(user, 'updateStatusSuratTugas', [idSuratTugas, statusBaru], function () { return runLocked_(function () { return updateStatusSuratTugas_(idSuratTugas, statusBaru); }); });
}

function kirimEmailSuratTugas(token, idSuratTugas, emailTarget) {
  const user = requireWrite_(token, ["st-monitoring"]);
  return auditCall_(user, 'kirimEmailSuratTugas', [idSuratTugas, emailTarget], function () { return kirimEmailSuratTugas_(idSuratTugas, emailTarget); });
}

function kirimPengingatSuratTugas(token, idSuratTugas) {
  const user = requireWrite_(token, ["st-monitoring"]);
  return auditCall_(user, 'kirimPengingatSuratTugas', [idSuratTugas], function () { return kirimPengingatSuratTugas_(idSuratTugas); });
}

function uploadBuktiLaporanST(token, idSuratTugas, fileObj) {
  const user = requireWrite_(token, ["st-monitoring"]);
  return auditCall_(user, 'uploadBuktiLaporanST', [idSuratTugas, fileObj], function () { return uploadBuktiLaporanST_(idSuratTugas, fileObj); });
}

function kirimEmailPengingatLaporan(token, idSuratTugas, emailTarget) {
  const user = requireWrite_(token, ["st-monitoring"]);
  return auditCall_(user, 'kirimEmailPengingatLaporan', [idSuratTugas, emailTarget], function () { return kirimEmailPengingatLaporan_(idSuratTugas, emailTarget); });
}

function getDashboardDataST(token) {
  const user = requireAuth_(token);
  return cachedList_('dashST', function () { return getDashboardDataST_(); });
}

function getListSuratTugasForDashboard(token) {
  const user = requireAuth_(token);
  return cachedList_('stDash', function () { return getListSuratTugasForDashboard_(); });
}

function simpanDataSuratTugasPanitia(token, payload) {
  const user = requireWrite_(token, ["st-panitia-input"]);
  return auditCall_(user, 'simpanDataSuratTugasPanitia', [payload], function () { return runLocked_(function () { return simpanDataSuratTugasPanitia_(payload); }); });
}

function getListSuratTugasPanitia(token) {
  const user = requireMenu_(token, ["st-panitia-input", "st-panitia-list"]);
  return cachedList_('stp', function () { return getListSuratTugasPanitia_(); });
}

function updateDataSuratTugasPanitia(token, id, payload) {
  const user = requireWrite_(token, ["st-panitia-input", "st-panitia-list"]);
  return auditCall_(user, 'updateDataSuratTugasPanitia', [id, payload], function () { return runLocked_(function () { return updateDataSuratTugasPanitia_(id, payload); }); });
}

function hapusDataSuratTugasPanitia(token, id) {
  const user = requireWrite_(token, ["st-panitia-input", "st-panitia-list"]);
  return auditCall_(user, 'hapusDataSuratTugasPanitia', [id], function () { return runLocked_(function () { return hapusDataSuratTugasPanitia_(id); }); });
}

function generateDokumenStp(token, id, format) {
  const user = requireWrite_(token, ["st-panitia-list", "st-panitia-input"]);
  return auditCall_(user, 'generateDokumenStp', [id, format], function () { return generateDokumenStp_(id, format); });
}

function getIsiNotulen(token, idNotulen) {
  requireMenu_(token, ["notulen"]);
  return getIsiNotulen_(idNotulen);
}
function getLogSistem(token, jenis, limit) {
  requireSuper_(token);
  return getLogSistem_(jenis, limit);
}
function isiHijriyahDataLama(token) {
  const user = requireSuper_(token);
  return auditCall_(user, 'isiHijriyahDataLama', [], function () { return runLocked_(function () { return isiHijriyahDataLama_(); }); });
}

// Versi untuk dijalankan langsung dari editor Apps Script (pilih fungsi ini lalu Run). Tidak memakai token.
function jalankanIsiHijriyahDataLama() {
  assertOwnerRun_();
  const r = runLocked_(function () { return isiHijriyahDataLama_(); });
  Logger.log(r.message);
  return r;
}

function setujuiPendaftaran(token, email, role, kategori, prodi, prodi2) {
  const user = requireAdminMenu_(token, 'manajemen-user');
  return auditCall_(user, 'setujuiPendaftaran', [email, role, kategori || '', prodi || ''], function () { return runLocked_(function () { return setujuiPendaftaran_(email, role, kategori, prodi, prodi2); }); });
}
function tolakPendaftaran(token, email, alasan) {
  const user = requireAdminMenu_(token, 'manajemen-user');
  return auditCall_(user, 'tolakPendaftaran', [email, alasan], function () { return runLocked_(function () { return tolakPendaftaran_(email, alasan); }); });
}

function bersihkanCacheData(token) {
  const user = requireSuper_(token);
  return auditCall_(user, 'bersihkanCacheData', [], function () { return bersihkanCacheData_(); });
}

// ---------- FASE 3: otomasi terjadwal (khusus Admin, kecuali info ringan & tombol manual) ----------
function getOtomasi(token) {
  requireSuper_(token);
  return getOtomasi_();
}
function simpanOtomasi(token, cfg) {
  const user = requireSuper_(token);
  return auditCall_(user, 'simpanOtomasi', ['saklar utama=' + (cfg && (cfg.aktif === true || cfg.aktif === 'true') ? 'AKTIF' : 'NONAKTIF')],
    function () { return runLocked_(function () { return simpanOtomasi_(cfg); }); });
}
function pasangPemicuOtomasi(token) {
  const user = requireSuper_(token);
  return auditCall_(user, 'pasangPemicuOtomasi', [], function () { return pasangPemicuOtomasi_(); });
}
function lepasPemicuOtomasi(token) {
  const user = requireSuper_(token);
  return auditCall_(user, 'lepasPemicuOtomasi', [], function () { return lepasPemicuOtomasi_(); });
}
function jalankanOtomasiSekarang(token, dryRun) {
  const user = requireSuper_(token);
  if (dryRun === true || dryRun === 'true') return jalankanOtomasi_({ dryRun: true, sumber: 'simulasi' });
  if (!getOtomasiConfig_().aktif) return { success: false, message: 'Saklar utama otomasi NONAKTIF. Aktifkan lebih dulu, atau kirim lewat tombol manual di halaman masing-masing.' };
  return auditCall_(user, 'jalankanOtomasiSekarang', [], function () { return jalankanOtomasi_({ dryRun: false, sumber: 'manual' }); });
}
function getInfoOtomasi(token) {
  requireAuth_(token);
  return getInfoOtomasi_();
}
function getHeatmapJadwal(token, dari, sampai, metrik) {
  requireAuth_(token);
  const kd = parseYmd_(dari) ? String(dari).trim() : '', ks = parseYmd_(sampai) ? String(sampai).trim() : '';   // kunci cache dinormalkan
  const mt = metrik === 'peserta' ? 'peserta' : 'rapat';
  return cachedList_('heat_' + kd + '_' + ks + '_' + mt, function () { return getHeatmapJadwal_(kd, ks, mt); });
}
function getDashboardPeriode(token, tahun, bulan, mode) {
  const user = requireAuth_(token);
  let th = parseInt(tahun, 10); if (isNaN(th) || th < 2000 || th > 2100) th = nowDate_().getFullYear();
  let bl = parseInt(bulan, 10); if (isNaN(bl) || bl < 0 || bl > 12) bl = 0;
  const md = mode === 'tahunlalu' ? 'tahunlalu' : 'sebelumnya';
  const res = cachedList_('dashPeriode_' + th + '_' + bl + '_' + md, function () { return getDashboardPeriode_(th, bl, md); });
  if (res && res.success && res.data && !hasMenu_(user, ["riwayat-pegawai"])) res.data.bebanPegawai = null;   // beban per nama: Admin / pemilik menu Riwayat Pegawai
  return res;
}
function getDashboardPanitia(token) {
  const user = requireAuth_(token);
  const res = cachedList_('dashSTP', function () { return getDashboardPanitia_(); });
  if (res && res.success && res.data && !hasMenu_(user, ["st-panitia-list", "st-panitia-input"])) res.data.topPegawai = null;   // nama pegawai hanya untuk pengelola panitia
  return res;
}
function getAgenda7Hari(token) {
  const user = requireAuth_(token);
  return agendaUntukUser_(user);
}
function getPerluTindakan(token) {
  const user = requireAuth_(token);
  return tindakanUntukUser_(user);
}
function buatSnapshotPimpinan(token, opsi) {
  const user = requireAuth_(token);
  return auditCall_(user, 'buatSnapshotPimpinan', [opsi && opsi.tahun, opsi && opsi.bulan, (opsi && opsi.kirimKe) ? 'email' : ''], function () { return buatSnapshotPimpinan_(user, opsi); });
}
function cekBentrokRapat(token, fd) {
  requireMenu_(token, ["input-form"]);
  return cekBentrokRapat_(fd);
}
function getLaporanST(token, bulan, tahun, status, bukti) {
  requireMenu_(token, ["laporan-st"]);
  return getLaporanST_(bulan, tahun, status, bukti);
}
function getRiwayatPegawai(token, email, tahun) {
  requireMenu_(token, ["riwayat-pegawai"]);
  return getRiwayatPegawai_(email, tahun);
}
function eksporExcel(token, jenis, params) {
  const peta = { rapat: "laporan-export", st: "laporan-st", riwayat: "riwayat-pegawai", nomor: "nomor-surat", ruang: "ruang" };
  if (!peta[jenis]) throw new Error("Jenis ekspor tidak dikenal.");
  const user = requireMenu_(token, [peta[jenis]]);
  return auditCall_(user, 'eksporExcel', [jenis], function () { return eksporExcel_(jenis, params); });
}
function periksaIntegritas(token) {
  requireSuper_(token);
  return periksaIntegritas_();
}
function kirimPengingatRapatEmail(token, idRapat) {
  const user = requireWrite_(token, ["kalender-reminder"]);
  return auditCall_(user, 'kirimPengingatRapatEmail', [idRapat], function () { return kirimPengingatRapatEmail_(idRapat); });
}

// =====================================================================================================
//  LAYANAN SURAT  —  meja layanan pengajuan surat (pemohon -> verifikasi -> persetujuan -> penerbitan)
// =====================================================================================================
const LYN_KAT_ = 'Layanan_Katalog', LYN_TKT_ = 'Layanan_Tiket', LYN_RWT_ = 'Layanan_Riwayat';
const LYN_MENU_PEMOHON_ = ['layanan-beranda', 'layanan-ajukan', 'layanan-tiket'];
const LYN_MENU_STAF_ = ['layanan-antrean'];
const LYN_MENU_KELOLA_ = ['layanan-kelola'];
const LYN_MENU_LAPORAN_ = ['layanan-laporan'];
const LYN_MENU_LSTAF_ = ['layanan-legal-antrean'];     // antrean legalisasi (terpisah dari antrean surat)
const LYN_MENU_LKELOLA_ = ['layanan-legal-kelola'];    // kelola layanan legalisasi (terpisah dari kelola layanan surat)
const LYN_KAT_HDR_ = ['ID', 'Nama Layanan', 'Deskripsi', 'Ikon', 'Aktif', 'Jenis Pemohon', 'Syarat (JSON)', 'Verifikasi Perlu', 'Verifikator (email)',
  'Persetujuan Perlu', 'Penyetuju (email)', 'ID Template Docs', 'TTD Otomatis', 'Pejabat (nama|nik|jabatan)', 'SLA (hari)', 'Urutan', 'Diperbarui', 'Pernyataan Kebenaran (Y/N)', 'Teks Pernyataan', 'Tipe Layanan', 'Konfigurasi Legalisasi (JSON)', 'Akses', 'Prodi (ID)'];
const LYN_TKT_HDR_ = ['Nomor Tiket', 'ID Layanan', 'Layanan', 'Email Pemohon', 'Nama Pemohon', 'Jenis Pemohon', 'Status', 'Isian (JSON)', 'Berkas (JSON)',
  'Dibuat', 'Diperbarui', 'Diajukan Oleh', 'Catatan Terakhir', 'Nomor Surat', 'Tanggal Surat', 'Draft (JSON)', 'Berkas Final (ID)', 'Diverifikasi Oleh',
  'Disetujui Oleh', 'Selesai Pada', 'Folder (ID)', 'Pejabat TTD (nama|nik|jabatan)', 'Tipe Dokumen', 'Diterbitkan Oleh', 'Email Final Terakhir', 'Pernyataan Kebenaran (JSON)',
  'Legalisasi (JSON)', 'Link Docs Surat', 'Link Berkas Final', 'Link Draft', 'Link Folder Tiket', 'Nama Berkas Final'];
const LYN_RWT_HDR_ = ['Waktu', 'Nomor Tiket', 'Aktor', 'Aksi', 'Status Lama', 'Status Baru', 'Catatan'];
const KAT = { ID: 0, NAMA: 1, DESK: 2, IKON: 3, AKTIF: 4, PEMOHON: 5, SYARAT: 6, VERIF: 7, VERIFIKATOR: 8, SETUJU: 9, PENYETUJU: 10, TEMPLATE: 11, TTD: 12, PEJABAT: 13, SLA: 14, URUT: 15, TS: 16, PERNYATAAN: 17, PERN_TEKS: 18, TIPE: 19, LEGAL: 20, AKSES: 21, PRODI: 22 };
const LYN_PERNYATAAN_BAWAAN_ = 'Saya menyatakan bahwa seluruh data dan dokumen yang saya isi/unggah dalam pengajuan ini adalah benar, sah, dan dapat dipertanggungjawabkan. Apabila di kemudian hari terbukti tidak benar, saya bersedia menerima konsekuensi sesuai ketentuan yang berlaku.';
const TKT = { NOMOR: 0, LID: 1, LAYANAN: 2, EMAIL: 3, NAMA: 4, JENIS: 5, STATUS: 6, DATA: 7, BERKAS: 8, DIBUAT: 9, DIPERBARUI: 10, OLEH: 11, CATATAN: 12,
  NOMOR_SURAT: 13, TGL_SURAT: 14, DRAFT: 15, FINAL: 16, VERIFIKATOR: 17, PENYETUJU: 18, SELESAI: 19, FOLDER: 20, PEJABAT_TTD: 21, TIPE: 22, PENERBIT: 23, EMAIL_FINAL: 24, PERNYATAAN: 25, LEGAL: 26, LINK_DOCS: 27, LINK_FINAL: 28, LINK_DRAFT: 29, LINK_FOLDER: 30, NAMA_FILE: 31 };
const LYN_NTF_ = 'Layanan_Notif';
const LYN_NTF_HDR_ = ['ID', 'Waktu', 'Email Tujuan', 'Tipe', 'Judul', 'Isi', 'Nomor Tiket', 'Dibaca'];
const NTF = { ID: 0, WAKTU: 1, EMAIL: 2, TIPE: 3, JUDUL: 4, ISI: 5, TIKET: 6, BACA: 7 };
const LYN_TIPE_DOK_ = { pdf: 'PDF', word: 'Word (.docx)' };
const LYN_MIME_DOCX_ = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const LYN_ST_ = { DRAF: 'Draf', MV: 'Menunggu Verifikasi', PERBAIKAN: 'Perlu Perbaikan', MP: 'Menunggu Persetujuan', MT: 'Menunggu Penerbitan',
  SELESAI: 'Selesai', TOLAK: 'Ditolak', BATAL: 'Dibatalkan', MO: 'Menunggu Ongkir', MB: 'Menunggu Pembayaran', VB: 'Menunggu Verifikasi Pembayaran' };
const LYN_BAYAR_FINAL_ = ['Terverifikasi', 'Tanpa biaya', 'Dilewati admin'];
const LYN_TIPE_ = ['text', 'textarea', 'number', 'date', 'time', 'datetime', 'timerange', 'pilihsheet', 'select', 'file', 'tabel'];
const LYN_JENIS_ = ['Dosen', 'Tendik', 'Mahasiswa', 'Alumni'];
const LYN_MAX_MB_ = 8;
const LYN_PRF_ = 'Layanan_Profil';
const LYN_PRF_HDR_ = ['Email', 'Jenis Pemohon', 'NIM/NIP', 'Unit/Prodi', 'Jabatan', 'Diperbarui'];
const LYN_ISI_DARI_ = ['nama', 'email', 'hp', 'nomor_induk', 'unit', 'jabatan'];
const LYN_ISI_INFER_ = { nim_nip: 'nomor_induk', nim: 'nomor_induk', nip: 'nomor_induk', nidn: 'nomor_induk', prodi: 'unit', unit: 'unit', jabatan: 'jabatan' };
function lynIsiDari_(f) { return f.isiDari || LYN_ISI_INFER_[f.key] || ''; }

// ---------- util ----------
function lynStr_(v) {
  if (v instanceof Date) return isNaN(v.getTime()) ? '' : Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
  return v === null || v === undefined ? '' : String(v);
}
function lynJson_(s, def) { try { const v = JSON.parse(String(s || '')); return v === null || v === undefined ? def : v; } catch (e) { return def; } }
function lynCsv_(s) { return String(s || '').split(',').map(function (x) { return x.trim().toLowerCase(); }).filter(function (x) { return x; }); }
function lynYa_(v) { return v === true || String(v).toUpperCase() === 'Y' || String(v).toLowerCase() === 'true'; }
function lynSheet_(nama, hdr) {
  let sh = getSheetOrNull_(nama);
  if (!sh) {
    sh = getSpreadsheet_().insertSheet(nama);
    EXEC_SHEETS_[nama] = sh;
    sh.getRange(1, 1, 1, hdr.length).setValues([hdr]).setFontWeight('bold').setBackground('#e2e8f0');
    sh.setFrozenRows(1);
    try { sh.getRange(1, 1, sh.getMaxRows(), hdr.length).setNumberFormat('@'); } catch (e) {}
    if (nama === LYN_KAT_) lynSeedKatalog_(sh);
  } else if (sh.getLastColumn() < hdr.length && sh.getLastRow() >= 1) {   // sheet lama: tambahkan kolom baru di kanan
    try {
      const dari = sh.getLastColumn() + 1;
      if (sh.getMaxColumns() < hdr.length) sh.insertColumnsAfter(sh.getMaxColumns(), hdr.length - sh.getMaxColumns());
      sh.getRange(1, dari, 1, hdr.length - dari + 1).setValues([hdr.slice(dari - 1)]).setFontWeight('bold').setBackground('#e2e8f0');
      sh.getRange(2, dari, Math.max(sh.getMaxRows() - 1, 1), hdr.length - dari + 1).setNumberFormat('@');
    } catch (e) { logError_('lynSheet_migrasi', e); }
  }
  return sh;
}
function lynFolderRoot_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('LAYANAN_FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder('SIMRAPAT - Layanan Surat (PRIBADI - jangan dibagikan)');
  props.setProperty('LAYANAN_FOLDER_ID', f.getId());
  return f;
}
function lynRiwayat_(nomor, aktor, aksi, lama, baru, catatan) {
  try { lynSheet_(LYN_RWT_, LYN_RWT_HDR_).appendRow([nowStr_(), nomor, aktor, aksi, lama, baru, String(catatan || '').slice(0, 1000)]); } catch (e) { logError_('lynRiwayat', e); }
}

// ---------- katalog ----------
function lynKatObj_(r, penuh) {
  const o = {
    id: String(r[KAT.ID]), nama: String(r[KAT.NAMA]), deskripsi: String(r[KAT.DESK] || ''), ikon: String(r[KAT.IKON] || 'bi-envelope-paper'),
    aktif: lynYa_(r[KAT.AKTIF]), pemohon: String(r[KAT.PEMOHON] || '').split(',').map(function (s) { return s.trim(); }).filter(function (s) { return s; }),
    syarat: lynJson_(r[KAT.SYARAT], []), verifikasiPerlu: lynYa_(r[KAT.VERIF]), persetujuanPerlu: lynYa_(r[KAT.SETUJU]),
    sla: Number(r[KAT.SLA]) || 0, urutan: Number(r[KAT.URUT]) || 0,
    pernyataan: String(r[KAT.PERNYATAAN] === undefined ? '' : r[KAT.PERNYATAAN]).trim().toUpperCase() !== 'N',   // kosong (data lama) = aktif
    pernyataanTeks: String(r[KAT.PERN_TEKS] || '').trim() || LYN_PERNYATAAN_BAWAAN_, pernyataanTeksKustom: String(r[KAT.PERN_TEKS] || '').trim(),
    tipe: String(r[KAT.TIPE] || '').trim().toLowerCase() === 'legalisasi' ? 'legalisasi' : 'surat',
    akses: ['admin', 'prodi'].indexOf(String(r[KAT.AKSES] || '').trim().toLowerCase()) !== -1 ? String(r[KAT.AKSES]).trim().toLowerCase() : 'semua',
    prodi: String(r[KAT.PRODI] || '').split(',').map(function (s) { return s.trim(); }).filter(function (s) { return s; })
  };
  if (o.tipe === 'legalisasi') o.legal = lynBersihkanLegal_(lynJson_(r[KAT.LEGAL], {}));
  if (penuh) {
    o.verifikator = String(r[KAT.VERIFIKATOR] || ''); o.penyetuju = String(r[KAT.PENYETUJU] || ''); o.template = String(r[KAT.TEMPLATE] || '');
    o.ttdOtomatis = lynYa_(r[KAT.TTD]); o.pejabat = String(r[KAT.PEJABAT] || '');
  }
  return o;
}
function lynKatRaw_(id) {   // -> {sheet,row,data}|null
  const sh = lynSheet_(LYN_KAT_, LYN_KAT_HDR_);
  if (sh.getLastRow() < 2) return null;
  const row = findRowById_(sh, id, 1, true);
  if (row < 0) return null;
  return { sheet: sh, row: row, data: sh.getRange(row, 1, 1, LYN_KAT_HDR_.length).getValues()[0] };
}
const LYN_TIPE_KOLOM_ = ['text', 'number', 'date', 'time', 'datetime', 'timerange', 'select', 'pilihsheet'];
function lynBersihkanSyarat_(arr) {
  if (!Array.isArray(arr)) return [];
  const pakai = {}, out = [];
  const kunci = function (s) { return String(s || '').toLowerCase().replace(/[^a-z0-9_]+/g, '_').replace(/^_+|_+$/g, '').slice(0, 40); };
  arr.slice(0, 40).forEach(function (f, i) {
    f = f || {};
    let k = kunci(f.key || f.label) || ('isian_' + (i + 1));
    while (pakai[k]) k += '_x';
    pakai[k] = 1;
    const tipe = LYN_TIPE_.indexOf(f.tipe) !== -1 ? f.tipe : 'text';
    const o = { key: k, label: String(f.label || k).slice(0, 120), tipe: tipe, wajib: lynYa_(f.wajib), petunjuk: String(f.petunjuk || '').slice(0, 300) };
    if (tipe === 'select') o.opsi = (Array.isArray(f.opsi) ? f.opsi : String(f.opsi || '').split(/\r?\n|,/)).map(function (s) { return String(s).trim(); }).filter(function (s) { return s; }).slice(0, 40);
    if (tipe === 'file') {
      o.ext = String(f.ext || 'pdf,jpg,jpeg,png').toLowerCase().replace(/[^a-z0-9,]/g, '');
      o.maxMB = Math.max(1, Math.min(Number(f.maxMB) || 5, LYN_MAX_MB_)); o.banyak = lynYa_(f.banyak);
    }
    if (tipe === 'pilihsheet') {
      const sid = String(f.sumber || 'akun').trim();
      o.sumber = /^(akun|pegawai|SMB-[A-Za-z0-9]{3,12})$/.test(sid) ? sid : 'akun';
      o.saringBidang = ['jabatan', 'unit'].indexOf(f.saringBidang) !== -1 ? f.saringBidang : '';
      o.saringNilai = o.saringBidang ? String(f.saringNilai || '').trim().slice(0, 60) : '';
      if (!o.saringNilai) o.saringBidang = '';
      o.cariKategori = (Array.isArray(f.cariKategori) ? f.cariKategori : []).map(lynKatNorm_).filter(Boolean).filter(function (x, i, a) { return a.indexOf(x) === i; });
      o.wajibDaftar = f.wajibDaftar === undefined ? true : lynYa_(f.wajibDaftar);
      o.simpanInduk = lynYa_(f.simpanInduk);
    }
    if (tipe === 'time' || tipe === 'datetime' || tipe === 'timerange') o.zona = ['WIB', 'WITA', 'WIT', '-'].indexOf(f.zona) !== -1 ? f.zona : 'WIB';
    if (tipe === 'pilihsheet') { o.banyak = lynYa_(f.banyak); o.maks = o.banyak ? Math.max(2, Math.min(Number(f.maks) || 10, 30)) : 0; }
    if (tipe === 'tabel') {
      const kp = {};
      o.kolom = (Array.isArray(f.kolom) ? f.kolom : []).slice(0, 10).map(function (c, j) {
        c = c || {}; let ck = kunci(c.key || c.label) || ('kol_' + (j + 1)); while (kp[ck]) ck += '_x'; kp[ck] = 1;
        const tk = LYN_TIPE_KOLOM_.indexOf(c.tipe) !== -1 ? c.tipe : 'text';   // kolom boleh bertipe sama dengan isian biasa (kecuali berkas/tabel/banyak pilihan)
        const kc = lynBersihkanSyarat_([Object.assign({}, c, { key: ck, tipe: tk, banyak: false, kondisi: null })])[0] || { key: ck, label: ck, tipe: 'text' };
        const hasil = { key: ck, label: String(c.label || ck).slice(0, 60), tipe: tk, wajib: lynYa_(c.wajib) };
        ['opsi', 'zona', 'sumber', 'saringBidang', 'saringNilai', 'cariKategori', 'wajibDaftar'].forEach(function (p) { if (kc[p] !== undefined) hasil[p] = kc[p]; });
        return hasil;
      });
      if (!o.kolom.length) o.kolom = [{ key: 'nama', label: 'Nama', tipe: 'text', wajib: true }];
      if (lynYa_(f.cariDb)) { o.cariDb = true; o.sumber = (Array.isArray(f.sumber) ? f.sumber : []).map(function (x) { return String(x).trim(); }).filter(function (x) { return /^(akun|pegawai|SMB-[A-Za-z0-9]{3,12})$/.test(x); }).filter(function (x, i, a) { return a.indexOf(x) === i; }); if (!o.sumber.length) o.sumber = ['akun']; o.cariKategori = (Array.isArray(f.cariKategori) ? f.cariKategori : []).map(lynKatNorm_).filter(Boolean).filter(function (x, i, a) { return a.indexOf(x) === i; }); }
    }
    if ((tipe === 'text' || tipe === 'textarea') && LYN_ISI_DARI_.indexOf(f.isiDari) !== -1) o.isiDari = f.isiDari;
    if (f.kondisi && f.kondisi.key) o.kondisi = { key: kunci(f.kondisi.key), nilai: String(f.kondisi.nilai === undefined ? '' : f.kondisi.nilai) };
    out.push(o);
  });
  return out;
}

// ---------- legalisasi dokumen: konfigurasi, perhitungan biaya, kelengkapan ----------
const LYN_SERAH_AMBIL_ = ['Sedang diproses', 'Siap diambil', 'Sudah diambil'];
const LYN_SERAH_KIRIM_ = ['Sedang diproses', 'Dikirim', 'Diterima'];
function lynAngka_(v, min, max, def) {
  let n = Math.floor(Number(String(v === undefined || v === null ? '' : v).replace(/[^0-9.\-]/g, '')));
  if (isNaN(n)) n = def;
  return Math.max(min, Math.min(max, n));
}
function lynNominal_(v) {   // "18000", 18000, "Rp 18.000", "18.000,50" -> angka bulat; NaN bila bukan nominal
  if (typeof v === 'number') return isFinite(v) ? Math.floor(v) : NaN;
  let s = String(v === undefined || v === null ? '' : v).trim().replace(/^rp\.?\s*/i, '').replace(/\s/g, '');
  if (!s) return NaN;
  s = /^\d{1,3}(\.\d{3})+(,\d+)?$/.test(s) ? s.replace(/\./g, '').replace(',', '.') : s.replace(',', '.');
  return /^\d+(\.\d+)?$/.test(s) ? Math.floor(Number(s)) : NaN;
}
function lynBool_(v, def) { return v === undefined || v === null || v === '' ? def : (v === true || v === 'true' || v === 'Y'); }
function lynRp_(n) { return 'Rp ' + String(Math.round(Number(n) || 0)).replace(/\B(?=(\d{3})+(?!\d))/g, '.'); }
function lynBersihkanLegal_(x) {
  x = x || {};
  const slug = function (s) { return String(s || '').toLowerCase().replace(/[^a-z0-9]+/g, '_').replace(/^_+|_+$/g, '').slice(0, 30); };
  const pakai = {}, dok = [];
  (Array.isArray(x.dokumen) ? x.dokumen : []).slice(0, 30).forEach(function (d, i) {
    d = d || {};
    const nama = String(d.nama || '').trim().slice(0, 100);
    if (!nama) return;
    let k = slug(d.key) || slug(nama) || ('dok_' + (i + 1));
    while (pakai[k]) k += '_x';
    pakai[k] = 1;
    dok.push({ key: k, nama: nama, harga: lynAngka_(d.harga, 0, 100000000, 0), maks: lynAngka_(d.maks, 1, 1000, 10) });
  });
  const rek = x.rekening || {}, amb = x.ambil || {}, kir = x.kirim || {};
  const o = {
    dokumen: dok, maksTotal: lynAngka_(x.maksTotal, 0, 10000, 0),
    rekening: { bank: String(rek.bank || '').trim().slice(0, 80), nomor: String(rek.nomor || '').trim().slice(0, 60), atasNama: String(rek.atasNama || '').trim().slice(0, 120), catatan: String(rek.catatan || '').trim().slice(0, 400) },
    ambil: { aktif: lynBool_(amb.aktif, true), lokasi: String(amb.lokasi || '').trim().slice(0, 300) },
    kirim: { aktif: lynBool_(kir.aktif, true), catatan: String(kir.catatan || '').trim().slice(0, 300) },   // ongkir ditetapkan admin per ajuan (tarif ekspedisi per kota)
    kodeUnik: lynBool_(x.kodeUnik, true),
    bayarVerifikator: String(x.bayarVerifikator || '').split(/[,\s;]+/).map(function (e) { return e.trim().toLowerCase(); }).filter(function (e) { return e.indexOf('@') > 0; }).join(',').slice(0, 600)
  };
  if (!o.ambil.aktif && !o.kirim.aktif) o.ambil.aktif = true;
  return o;
}
function lynLegalBangun_(kat, inp) {   // hitung ulang dari konfigurasi layanan (server yang berwenang atas harga)
  inp = inp || {};
  const c = kat.legal || lynBersihkanLegal_({}), im = inp.items || {}, items = [];
  let lembar = 0, sub = 0;
  c.dokumen.forEach(function (d) {
    const n = lynAngka_(im[d.key], 0, d.maks, 0);
    if (n > 0) { items.push({ key: d.key, nama: d.nama, harga: d.harga, jumlah: n, subtotal: d.harga * n }); lembar += n; sub += d.harga * n; }
  });
  const metode = inp.metode === 'kirim' && c.kirim.aktif ? 'kirim' : (inp.metode === 'ambil' && c.ambil.aktif ? 'ambil' : '');
  const pn = inp.penerima || {}, bers = function (v, n) { return String(v === undefined || v === null ? '' : v).replace(/[\r\n]+/g, ' ').trim().slice(0, n); };
  const penerima = metode === 'kirim' ? { nama: bers(pn.nama, 100), hp: bers(pn.hp, 30), alamat: bers(pn.alamat, 400), kota: bers(pn.kota, 80), kodepos: bers(pn.kodepos, 10) } : null;
  return { items: items, totalLembar: lembar, subtotal: sub, metode: metode, ongkir: null, biayaKirim: 0, kodeUnik: 0, total: sub, penerima: penerima,
    rekening: c.rekening, lokasiAmbil: c.ambil.lokasi, maksTotal: c.maksTotal };
}
function lynCekLegal_(kat, legal, berkas) {   // butir kelengkapan tambahan khusus legalisasi
  legal = legal || {}; berkas = berkas || {};
  const c = kat.legal || {}, out = [];
  const lembar = legal.totalLembar || 0, maks = c.maksTotal || 0;
  const okDok = lembar >= 1 && (!maks || lembar <= maks);
  out.push({ key: '_ldok', label: 'Dokumen yang dilegalisasi', tipe: 'legal', wajib: true, ok: okDok, pesan: okDok ? lembar + ' lembar' : (lembar > maks && maks ? 'Maksimal ' + maks + ' lembar per ajuan' : 'Pilih jumlah lembar') });
  const p = legal.penerima || {};
  const okKirim = legal.metode === 'ambil' || (legal.metode === 'kirim' && !!(p.nama && p.hp && p.alamat && p.kota));
  out.push({ key: '_lkirim', label: 'Pengambilan / pengiriman dokumen', tipe: 'legal', wajib: true, ok: okKirim, pesan: okKirim ? (legal.metode === 'kirim' ? 'Dikirim ke alamat tujuan' : 'Diambil sendiri di fakultas') : (legal.metode === 'kirim' ? 'Lengkapi alamat tujuan' : 'Pilih ambil / kirim') });
  return out;
}
function lynKodeUnik_(nomor) {   // kode 1-999 yang belum dipakai tagihan terbuka lain (agar nominal transfer bisa dikenali)
  const pakai = {}, sh = getSheetOrNull_(LYN_TKT_);
  if (sh && sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, LYN_TKT_HDR_.length).getValues().forEach(function (r) {
    const st = String(r[TKT.STATUS]);
    if ((st !== LYN_ST_.MB && st !== LYN_ST_.VB) || String(r[TKT.NOMOR]) === String(nomor)) return;
    const lg = lynJson_(r[TKT.LEGAL], null); if (lg && lg.kodeUnik) pakai[lg.kodeUnik] = 1;
  });
  const calon = [];
  for (let i = 1; i <= 999; i++) if (!pakai[i]) calon.push(i);
  return calon.length ? calon[Math.floor(Math.random() * calon.length)] : 0;
}
function lynTerbitTagihan_(nomor, kat, lg, ongkir) {   // -> true bila ada tagihan yang harus dibayar (diubah in-place pada lg)
  lg.ongkir = lg.metode === 'kirim' ? ongkir : 0; lg.biayaKirim = lg.ongkir;
  const dasar = (lg.subtotal || 0) + lg.ongkir;
  if (dasar <= 0) { lg.kodeUnik = 0; lg.total = 0; lg.tagihan = null; lg.bayar = { status: 'Tanpa biaya' }; return false; }
  const kode = kat.legal && kat.legal.kodeUnik ? (lg.kodeUnik || lynKodeUnik_(nomor)) : 0;
  lg.kodeUnik = kode; lg.total = dasar + kode;
  lg.tagihan = { nomor: 'TGH-' + String(nomor).replace(/^LYN-/, ''), terbit: (lg.tagihan && lg.tagihan.terbit) || nowStr_(), diperbarui: nowStr_(), subtotal: lg.subtotal || 0, ongkir: lg.ongkir, kodeUnik: kode, total: lg.total };
  lg.bayar = { status: 'Menunggu pembayaran' };
  return true;
}
function lynInfoTagihan_(lg) { return 'Tagihan ' + lynRp_(lg.total) + (lg.kodeUnik ? ' (sudah termasuk kode unik ' + lg.kodeUnik + '; transfer tepat sesuai nominal)' : '') + '. Transfer lalu unggah bukti bayar di Tiket Saya.'; }
function lynMasukSelesai_(patch, lg, user) {   // tandai legalisasi selesai (dipanggil saat tahap terakhir terlewati)
  lg.serah = { status: LYN_SERAH_AMBIL_[0], waktu: nowStr_(), oleh: user.email };
  patch[TKT.SELESAI] = nowStr_(); patch[TKT.PENERBIT] = user.email;
}
function lynGabungCek_(cek, extra) {
  const items = cek.items.concat(extra), wajib = items.filter(function (i) { return i.wajib; });
  return { items: items, lengkap: wajib.every(function (i) { return i.ok; }), terisi: wajib.filter(function (i) { return i.ok; }).length, total: wajib.length };
}

// ---------- penamaan berkas surat: tahun_angka-nomor-surat_judul-layanan_nama-pemohon ----------
function lynAngkaNomor_(nomorSurat) {   // angka paling kiri sebelum tanda baca pertama, mis. "123/UN27/2026" -> "123"; "B-45/X" -> "45"
  const s = String(nomorSurat || '').trim();
  const lead = (s.match(/^[^0-9A-Za-z]*([0-9A-Za-z]+)/) || [])[1] || '';
  const d = lead.match(/\d+/) || s.match(/\d+/);
  return d ? d[0] : '';
}
function lynBersihNama_(v, maks) { return String(v === undefined || v === null ? '' : v).replace(/[\\\/:*?"<>|\r\n\t]+/g, ' ').replace(/\s+/g, ' ').trim().slice(0, maks); }
function lynNamaDasar_(nomorSurat, tglSurat, judulLayanan, namaPemohon) {
  const m = String(lynStr_(tglSurat)).match(/^(\d{4})-/);
  const tahun = m ? m[1] : Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy');
  return [tahun, lynAngkaNomor_(nomorSurat), lynBersihNama_(judulLayanan, 60), lynBersihNama_(namaPemohon, 50)].filter(function (x) { return x; }).join('_');
}
function lynUrl_(o) { try { return String(o.getUrl() || ''); } catch (e) { return ''; } }

// default 6 layanan
function lynDefaultKatalog_() {
  const T = function (key, label, wajib, extra) { return Object.assign({ key: key, label: label, tipe: 'text', wajib: !!wajib }, extra || {}); };
  const F = function (key, label, wajib, extra) { return Object.assign({ key: key, label: label, tipe: 'file', wajib: !!wajib, ext: 'pdf,jpg,jpeg,png', maxMB: 5 }, extra || {}); };
  const D = function (key, label, wajib) { return { key: key, label: label, tipe: 'date', wajib: !!wajib }; };
  const A = function (key, label, wajib, petunjuk) { return { key: key, label: label, tipe: 'textarea', wajib: !!wajib, petunjuk: petunjuk || '' }; };
  const S = function (key, label, wajib, opsi) { return { key: key, label: label, tipe: 'select', wajib: !!wajib, opsi: opsi }; };
  const TB = function (key, label, wajib, kolom, petunjuk, extra) { return Object.assign({ key: key, label: label, tipe: 'tabel', wajib: !!wajib, kolom: kolom, petunjuk: petunjuk || '' }, extra || {}); };
  const peneliti = [{ key: 'nama', label: 'Nama', tipe: 'text', wajib: true }, { key: 'nim_nip', label: 'NIM/NIP', tipe: 'text', wajib: true }, { key: 'prodi', label: 'Program Studi/Unit', tipe: 'text', wajib: false }];
  return [
    { id: 'izin-kuliah', nama: 'Surat Izin Kuliah', ikon: 'bi-mortarboard', pemohon: 'Dosen,Tendik', deskripsi: 'Izin melanjutkan studi (S2/S3/Spesialis/Profesi) bagi dosen dan tenaga kependidikan.',
      verif: true, setuju: true, sla: 3, syarat: [T('institusi', 'Perguruan tinggi tujuan', true), T('program_studi', 'Program studi', true), S('jenjang', 'Jenjang', true, ['S2', 'S3', 'Spesialis', 'Profesi']),
        D('tgl_mulai', 'Tanggal mulai kuliah', true), D('tgl_selesai', 'Perkiraan selesai', false), A('alasan', 'Keperluan / catatan', false), F('surat_penerimaan', 'Surat penerimaan / LoA dari perguruan tinggi tujuan', true, { petunjuk: 'PDF atau foto yang terbaca jelas.' }),
        F('persetujuan_atasan', 'Surat persetujuan atasan langsung', false)] },
    { id: 'ket-dosen-mengajar', nama: 'Surat Keterangan Dosen Mengajar', ikon: 'bi-person-workspace', pemohon: 'Dosen', deskripsi: 'Keterangan aktif mengajar pada semester tertentu (tunjangan, beasiswa, sertifikasi, dll.).',
      verif: true, setuju: true, sla: 2, syarat: [S('keperluan', 'Keperluan surat', true, ['Tunjangan / sertifikasi dosen', 'Beasiswa', 'Administrasi lain']), T('tahun_akademik', 'Tahun akademik', true, { petunjuk: 'Contoh: 2026/2027' }),
        S('semester', 'Semester', true, ['Ganjil', 'Genap', 'Pendek']), T('nip', 'NIP/NIDN', true),
        TB('matkul', 'Mata kuliah yang diampu', true, [{ key: 'nama_mk', label: 'Mata kuliah', tipe: 'text', wajib: true }, { key: 'kode', label: 'Kode', tipe: 'text', wajib: false }, { key: 'sks', label: 'SKS', tipe: 'number', wajib: true }, { key: 'kelas', label: 'Kelas/Prodi', tipe: 'text', wajib: false }], 'Isi sendiri oleh pemohon.'),
        F('sk_mengajar', 'SK mengajar / jadwal (opsional)', false)] },
    { id: 'izin-penelitian-1', nama: 'Izin Penelitian (1 Orang)', ikon: 'bi-search', pemohon: 'Mahasiswa,Dosen', deskripsi: 'Surat izin penelitian/pengambilan data untuk satu peneliti.',
      verif: true, setuju: true, sla: 3, syarat: [T('nim_nip', 'NIM / NIP', true), T('prodi', 'Program studi / unit', true), A('judul', 'Judul penelitian', true), T('instansi', 'Instansi/lokasi tujuan', true), A('alamat_instansi', 'Alamat instansi', true),
        D('tgl_mulai', 'Tanggal mulai', true), D('tgl_selesai', 'Tanggal selesai', true), F('proposal', 'Proposal penelitian', true), F('pengantar_pembimbing', 'Surat pengantar/persetujuan pembimbing', false)] },
    { id: 'izin-penelitian-banyak', nama: 'Izin Penelitian (Banyak Orang)', ikon: 'bi-people', pemohon: 'Mahasiswa,Dosen', deskripsi: 'Surat izin penelitian/pengambilan data untuk tim peneliti.',
      verif: true, setuju: true, sla: 3, syarat: [A('judul', 'Judul penelitian', true), TB('peneliti', 'Daftar peneliti', true, peneliti, 'Cari anggota tim dari database, atau ketik manual bila belum terdaftar.', { cariDb: true, sumber: ['akun', 'pegawai'] }), T('instansi', 'Instansi/lokasi tujuan', true), A('alamat_instansi', 'Alamat instansi', true),
        D('tgl_mulai', 'Tanggal mulai', true), D('tgl_selesai', 'Tanggal selesai', true), F('proposal', 'Proposal penelitian', true), F('pengantar_pembimbing', 'Surat pengantar/persetujuan pembimbing', false)] },
    { id: 'pengantar-ec', nama: 'Surat Pengantar Ethical Clearance', ikon: 'bi-shield-check', pemohon: 'Mahasiswa,Dosen', deskripsi: 'Pengantar pengajuan kaji etik (ethical clearance) ke komisi etik.',
      verif: true, setuju: true, sla: 3, syarat: [A('judul', 'Judul penelitian', true), S('jenis_penelitian', 'Jenis penelitian', true, ['Observasional', 'Eksperimental', 'Kualitatif', 'Lainnya']), T('komisi_etik', 'Komisi etik tujuan', true),
        TB('peneliti', 'Daftar peneliti', true, peneliti, '', { cariDb: true, sumber: ['akun', 'pegawai'] }), F('proposal', 'Proposal lengkap', true), F('instrumen', 'Instrumen penelitian / kuesioner', false), F('pengantar_pembimbing', 'Persetujuan pembimbing', false)] },
    { id: 'surat-tugas', nama: 'Surat Tugas', ikon: 'bi-briefcase', pemohon: 'Dosen,Tendik', deskripsi: 'Surat tugas untuk kegiatan tertentu di luar kegiatan rapat.',
      verif: true, setuju: true, sla: 2, syarat: [A('kegiatan', 'Nama kegiatan', true), T('tempat', 'Tempat / kota', true), D('tgl_mulai', 'Tanggal mulai', true), D('tgl_selesai', 'Tanggal selesai', true), A('dasar', 'Dasar penugasan', false),
        TB('peserta', 'Pihak yang ditugaskan', true, [{ key: 'nama', label: 'Nama', tipe: 'text', wajib: true }, { key: 'nip', label: 'NIP/NIK', tipe: 'text', wajib: false }, { key: 'jabatan', label: 'Jabatan', tipe: 'text', wajib: false }]),
        F('undangan', 'Undangan / bukti kegiatan', false)] },
    { id: 'legalisasi-dokumen', tipe: 'legalisasi', nama: 'Legalisasi Dokumen Alumni', ikon: 'bi-patch-check', pemohon: 'Alumni', deskripsi: 'Legalisasi ijazah, transkrip, dan dokumen akademik lain. Dokumen jadi dapat diambil di fakultas atau dikirim ke alamat tujuan.',
      verif: true, setuju: true, sla: 3, pernyataanTeks: 'Saya menyatakan bahwa dokumen yang saya ajukan untuk dilegalisasi adalah dokumen asli milik saya, data yang saya isi benar, dan bukti pembayaran yang saya unggah adalah sah. Apabila di kemudian hari terbukti tidak benar, saya bersedia menerima konsekuensi sesuai ketentuan yang berlaku.',
      legal: { dokumen: [{ nama: 'Ijazah', harga: 5000, maks: 10 }, { nama: 'Transkrip Nilai', harga: 5000, maks: 10 }, { nama: 'Surat Keterangan Pendamping Ijazah (SKPI)', harga: 5000, maks: 10 }], maksTotal: 30,
        rekening: { bank: '', nomor: '', atasNama: '', catatan: 'Cantumkan nama dan NIM pada berita transfer.' }, ambil: { aktif: true, lokasi: 'Layanan Akademik fakultas, hari kerja 08.00-15.00' }, kirim: { aktif: true, catatan: 'Ongkos kirim mengikuti tarif ekspedisi ke kota tujuan dan ditetapkan petugas setelah ajuan masuk.' }, kodeUnik: true },
      syarat: [T('nim', 'NIM', true, { isiDari: 'nomor_induk' }), T('prodi', 'Program studi', true, { isiDari: 'unit' }), T('tahun_lulus', 'Tahun lulus', true), T('hp', 'No. HP / WhatsApp', true, { isiDari: 'hp' }),
        A('keperluan', 'Keperluan legalisasi', false, 'Contoh: melamar kerja, studi lanjut, pengurusan visa.'), F('scan_dokumen', 'Scan dokumen asli yang akan dilegalisasi', true, { banyak: true, petunjuk: 'Unggah seluruh dokumen (PDF/foto yang terbaca jelas).' })] }
  ];
}
function lynSeedKatalog_(sh) {
  const rows = lynDefaultKatalog_().map(function (d, i) {
    return [d.id, d.nama, d.deskripsi, d.ikon, 'Y', d.pemohon, JSON.stringify(lynBersihkanSyarat_(d.syarat)), d.verif ? 'Y' : 'N', '', d.setuju ? 'Y' : 'N', '', '', 'N', '', d.sla, i + 1, nowStr_(), 'Y', d.pernyataanTeks || '', d.tipe || 'surat', d.legal ? JSON.stringify(lynBersihkanLegal_(d.legal)) : ''];
  });
  sh.getRange(2, 1, rows.length, LYN_KAT_HDR_.length).setValues(rows);
}

// ---------- validasi kelengkapan syarat (dipakai server; klien memakai logika yang sama) ----------
function lynTampil_(f, data) { return !f.kondisi || String((data || {})[f.kondisi.key] === undefined ? '' : data[f.kondisi.key]) === String(f.kondisi.nilai); }
function lynCekSyarat_(syarat, data, berkas) {
  data = data || {}; berkas = berkas || {};
  const items = [];
  (syarat || []).forEach(function (f) {
    if (!lynTampil_(f, data)) return;
    let ok = true, pesan = '';
    if (f.tipe === 'file') { ok = (berkas[f.key] || []).length > 0; if (!ok) pesan = 'Berkas belum diunggah'; }
    else if (f.tipe === 'tabel') {
      const rows = (Array.isArray(data[f.key]) ? data[f.key] : []).filter(function (r) { return f.kolom.some(function (c) { return String((r || {})[c.key] || '').trim() !== ''; }); });
      ok = rows.length > 0;
      if (!ok) pesan = 'Belum ada baris';
      else {
        const kurang = rows.some(function (r) { return f.kolom.some(function (c) { return c.wajib && String(r[c.key] || '').trim() === ''; }); });
        if (kurang) { ok = false; pesan = 'Ada kolom wajib yang kosong'; }
      }
    } else { ok = String(data[f.key] === undefined || data[f.key] === null ? '' : data[f.key]).trim() !== ''; if (!ok) pesan = 'Belum diisi'; }
    items.push({ key: f.key, label: f.label, tipe: f.tipe, wajib: !!f.wajib, ok: ok, pesan: ok ? '' : pesan });
  });
  const wajib = items.filter(function (i) { return i.wajib; });
  return { items: items, lengkap: wajib.every(function (i) { return i.ok; }), terisi: wajib.filter(function (i) { return i.ok; }).length, total: wajib.length };
}
function lynCariPilihan_(f, q, maks) {
  q = String(q || '').trim().toLowerCase();
  const id = f.sumber || 'akun', sm = lynSumberDaftar_().filter(function (x) { return x.id === id; })[0];
  if (!sm || sm.aktif === false) return [];
  const kats = f.cariKategori || [], N = 80;
  let h = [];
  if (id === 'akun') h = lynCariAkun_(q, kats, N);
  else if (id === 'pegawai') h = lynCariSheet_(getSheetOrNull_('Pegawai'), { tetap: true, nama: COL.PEGAWAI.NAMA, induk: COL.PEGAWAI.NIK, unit: -1, jabatan: COL.PEGAWAI.KETERANGAN, kategori: -1 }, q, kats, N, 'Pegawai');
  else if (!lynTabTerlarang_(sm.tab)) h = lynCariSheet_(getSheetOrNull_(sm.tab), sm, q, kats, N, sm.nama);
  if (f.saringBidang && f.saringNilai) { const nv = f.saringNilai.toLowerCase(); h = h.filter(function (o) { return String(o[f.saringBidang] || '').toLowerCase().indexOf(nv) !== -1; }); }
  return h.slice(0, maks || 12);
}
function lynNilaiPilihan_(f, o) { return f.simpanInduk && o.nomor_induk ? o.nama + ' (' + o.nomor_induk + ')' : o.nama; }
function lynPilihanSah_(f, s) {
  const m = String(s).match(/^(.*?)(?: \(([^()]*)\))?$/), nama = (m ? m[1] : s).trim().toLowerCase();
  if (nama.length < 2) return false;
  return lynCariPilihan_(f, nama, 60).some(function (o) { return o.nama.trim().toLowerCase() === nama && lynNilaiPilihan_(f, o).toLowerCase() === String(s).trim().toLowerCase(); });
}
function lynFmtNilai_(c, s) {   // nilai sel tabel -> teks untuk surat (sama dengan isian biasa)
  s = String(s === undefined || s === null ? '' : s); if (!s) return s;
  if (c.tipe === 'date' && /^\d{4}-/.test(s)) return formatTanggalIndonesia_(parseDateLoose_(s));
  const z = lynZona_(c);
  if (c.tipe === 'time') return s.replace(':', '.') + (z ? ' ' + z : '');
  if (c.tipe === 'timerange') return s.split('-').map(function (x) { return x.replace(':', '.'); }).join(' – ') + (z ? ' ' + z : '');
  if (c.tipe === 'datetime') { const p = s.split('T'); return formatTanggalIndonesia_(parseDateLoose_(p[0])) + ', pukul ' + String(p[1] || '').replace(':', '.') + (z ? ' ' + z : ''); }
  return s;
}
function lynZona_(f) { return f.zona === '-' ? '' : (f.zona || 'WIB'); }
function lynBersihkanData_(syarat, data) {
  const out = {}; data = data || {};
  (syarat || []).forEach(function (f) {
    if (f.tipe === 'file') return;
    const v = data[f.key];
    if (f.tipe === 'tabel') {
      out[f.key] = (Array.isArray(v) ? v : []).slice(0, 100).map(function (r) {
        return lynBersihkanData_(f.kolom, r || {});
      }).filter(function (o) { return f.kolom.some(function (c) { return o[c.key] !== ''; }); });
    } else if (f.tipe === 'pilihsheet' && f.banyak) {
      const arr = (Array.isArray(v) ? v : String(v === undefined || v === null ? '' : v).split(/\r?\n/)).map(function (x) { return String(x).trim().slice(0, 200); }).filter(function (x, i, a) { return x && a.indexOf(x) === i; }).slice(0, f.maks || 10);
      out[f.key] = arr.filter(function (x) { return f.wajibDaftar === false || lynPilihanSah_(f, x); }).join('\n');
    } else {
      let s = String(v === undefined || v === null ? '' : v).trim().slice(0, f.tipe === 'textarea' ? 4000 : 500);
      if (f.tipe === 'select' && s && (f.opsi || []).indexOf(s) === -1) s = '';
      if (f.tipe === 'date' && s && !/^\d{4}-\d{2}-\d{2}$/.test(s)) s = '';
      if (f.tipe === 'number' && s && isNaN(Number(s))) s = '';
      if (f.tipe === 'pilihsheet' && s && f.wajibDaftar !== false && !lynPilihanSah_(f, s)) s = '';
      if (f.tipe === 'time' && s && !/^([01]\d|2[0-3]):[0-5]\d$/.test(s)) s = '';
      if (f.tipe === 'datetime' && s && !/^\d{4}-\d{2}-\d{2}T([01]\d|2[0-3]):[0-5]\d$/.test(s)) s = '';
      if (f.tipe === 'timerange' && s) { const m = s.match(/^(([01]\d|2[0-3]):[0-5]\d)-(([01]\d|2[0-3]):[0-5]\d)$/); s = m && m[1] < m[3] ? s : ''; }
      out[f.key] = s;
    }
  });
  return out;
}

// ---------- tiket ----------
function lynTiketObj_(r, penuh) {
  const o = {
    nomor: String(r[TKT.NOMOR]), layananId: String(r[TKT.LID]), layanan: String(r[TKT.LAYANAN]), email: String(r[TKT.EMAIL]), nama: String(r[TKT.NAMA]),
    jenis: String(r[TKT.JENIS]), status: String(r[TKT.STATUS]), dibuat: lynStr_(r[TKT.DIBUAT]), diperbarui: lynStr_(r[TKT.DIPERBARUI]), oleh: String(r[TKT.OLEH] || ''),
    catatan: String(r[TKT.CATATAN] || ''), nomorSurat: String(r[TKT.NOMOR_SURAT] || ''), tglSurat: String(lynStr_(r[TKT.TGL_SURAT])).slice(0, 10),
    adaFinal: !!String(r[TKT.FINAL] || '').trim(),
    tipeDok: String(r[TKT.TIPE] || '') || (String(r[TKT.FINAL] || '').trim() ? 'pdf' : ''), pejabatTtd: lynPecahPejabat_(r[TKT.PEJABAT_TTD]),
    diterbitkanOleh: String(r[TKT.PENERBIT] || ''), emailFinal: String(r[TKT.EMAIL_FINAL] || ''), pernyataan: lynJson_(r[TKT.PERNYATAAN], null),
    legal: lynJson_(r[TKT.LEGAL], null), namaFile: String(r[TKT.NAMA_FILE] || '')
  };
  if (penuh) {
    o.data = lynJson_(r[TKT.DATA], {}); o.berkas = lynJson_(r[TKT.BERKAS], {});
    const d = lynJson_(r[TKT.DRAFT], {}); o.adaDraft = !!(d && (d.pdf || d.word)); o.draftDoc = d && d.doc ? d.doc : ''; o.draftPdf = d && (d.pdf || d.word) ? (d.pdf || d.word) : '';
    o.draftTipe = d && d.word ? 'word' : 'pdf'; o.draftNama = d && d.nama ? d.nama : '';
    o.linkDocs = String(r[TKT.LINK_DOCS] || ''); o.linkFinal = String(r[TKT.LINK_FINAL] || ''); o.linkDraft = String(r[TKT.LINK_DRAFT] || ''); o.linkFolder = String(r[TKT.LINK_FOLDER] || '');
    o.finalId = String(r[TKT.FINAL] || '');
    o.selesai = lynStr_(r[TKT.SELESAI]);
  }
  return o;
}
function lynTiketRaw_(nomor) {
  const sh = lynSheet_(LYN_TKT_, LYN_TKT_HDR_);
  if (sh.getLastRow() < 2) return null;
  const row = findRowById_(sh, nomor, 1, true);
  if (row < 0) return null;
  return { sheet: sh, row: row, data: sh.getRange(row, 1, 1, LYN_TKT_HDR_.length).getValues()[0] };
}
function lynTulisTiket_(t, patch) {   // patch: {kolomIndex0: nilai}
  Object.keys(patch).forEach(function (k) { t.data[Number(k)] = patch[k]; });
  t.data[TKT.DIPERBARUI] = nowStr_();
  t.sheet.getRange(t.row, 1, 1, LYN_TKT_HDR_.length).setValues([t.data]);
}
function lynNomorBaru_(sh) {
  const ym = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyMM'), awal = 'LYN-' + ym + '-';
  let maks = 0;
  if (sh.getLastRow() >= 2) sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().forEach(function (r) {
    const s = String(r[0]);
    if (s.indexOf(awal) === 0) maks = Math.max(maks, Number(s.slice(awal.length)) || 0);
  });
  return awal + ('000' + (maks + 1)).slice(-4);
}
function lynMenuStaf_(kat) { return kat && kat.tipe === 'legalisasi' ? LYN_MENU_LSTAF_ : LYN_MENU_STAF_; }
function lynMenuTiket_(t) { return String(t.data[TKT.LEGAL] || '').trim() ? LYN_MENU_LSTAF_ : LYN_MENU_STAF_; }
function lynPeran_(user, kat) {
  const em = String(user.email).toLowerCase(), admin = isAdm_(user.role), legal = !!(kat && kat.tipe === 'legalisasi'), mn = lynMenuStaf_(kat);
  const nonViewer = user.role !== 'Viewer', staf = nonViewer && hasMenu_(user, mn);
  const daftar = function (csv) { const a = lynCsv_(csv); return a.length ? a.indexOf(em) !== -1 : hasMenu_(user, mn); };
  return { admin: admin, verifikator: admin || (nonViewer && daftar(kat.verifikator)), penyetuju: admin || (nonViewer && daftar(kat.penyetuju)),
    penerbit: admin || staf, ongkir: admin || staf, bayar: admin || (legal && nonViewer && daftar((kat.legal || {}).bayarVerifikator)) };
}
function lynBisaBatal_(kat, st) {
  const ok = [LYN_ST_.DRAF, LYN_ST_.PERBAIKAN, LYN_ST_.MV];
  if (kat && kat.tipe === 'legalisasi') ok.push(LYN_ST_.MO, LYN_ST_.MB);
  return ok.indexOf(st) !== -1;
}
function lynAkhir_(kat) { return kat && kat.tipe === 'legalisasi' ? LYN_ST_.SELESAI : LYN_ST_.MT; }   // legalisasi: setelah ACC langsung Selesai
function lynTahapAwal_(kat) { return kat.verifikasiPerlu ? LYN_ST_.MV : (kat.persetujuanPerlu ? LYN_ST_.MP : lynAkhir_(kat)); }
function lynTahapBerikut_(kat, dari) { return (dari === LYN_ST_.MV && kat.persetujuanPerlu) ? LYN_ST_.MP : lynAkhir_(kat); }

function lynEmail_(to, judul, sapaan, intro, catatan, lampiran, opsi) {
  if (!to || String(to).indexOf('@') < 1) return false;
  to = emailTujuan_(to); if (!to) return false;
  try {
    opsi = opsi || {};
    const o = { kategori: opsi.kategori || 'Layanan Surat', judul: judul, lencana: opsi.lencana, sapaan: sapaan, intro: intro, detail: opsi.detail, tahap: opsi.tahap, peringatan: opsi.peringatan, tombol: opsi.tombol, catatan: catatan };
    if (lampiran) {
      let ukuran = ''; try { ukuran = ' \u00b7 ' + emailUkuran_(lampiran.getBytes().length); } catch (e1) {}
      o.lampiran = [{ nama: lampiran.getName(), info: 'Terlampir' + ukuran, jenis: emailJenisBerkas_(lampiran.getName()) }];
    }
    const opt = { htmlBody: emailTema_(o), name: getKontak_().sender };
    if (lampiran) opt.attachments = [lampiran];
    GmailApp.sendEmail(to, brandTeks_('[SIMRAPAT] ' + judul), brandTeks_(intro + (catatan ? '\n' + catatan : '')), opt);
    return true;
  } catch (e) { logError_('lynEmail', e); return false; }
}
function lynEmailStaf_(kat, tahap, t) {
  if (!lynEmailCfg_().staf) return;
  try {
    const csv = tahap === LYN_ST_.MV ? kat.verifikator : (tahap === LYN_ST_.MP ? kat.penyetuju : (tahap === LYN_ST_.VB && kat.legal ? kat.legal.bayarVerifikator : ''));
    let tujuan = String(csv || '').split(',').map(function (s) { return s.trim(); }).filter(function (s) { return s.indexOf('@') > 0; });
    if (!tujuan.length) tujuan = getDaftarEmailAdmin_();
    tujuan.forEach(function (em) {
      lynEmail_(em, (kat.tipe === 'legalisasi' ? 'Legalisasi' : 'Layanan surat') + ' menunggu tindakan: ' + t.nomor, 'Petugas', 'Tiket ' + t.nomor + ' (' + t.layanan + ') dari ' + t.nama + ' berstatus "' + tahap + '".', 'Buka menu ' + (kat.tipe === 'legalisasi' ? 'Antrean Legalisasi' : 'Antrean Layanan') + ' di SIMRAPAT untuk memprosesnya.', null,
        { kategori: 'Untuk petugas', detail: [['Nomor tiket', t.nomor], ['Layanan', t.layanan], ['Pemohon', t.nama], ['Status', tahap]], tombol: emailTombolAdmin_(em, kat.tipe === 'legalisasi' ? 'Buka Antrean Legalisasi' : 'Buka Antrean Layanan') });
    });
  } catch (e) { logError_('lynEmailStaf', e); }
}

// ---------- notifikasi dalam aplikasi + pengaturan email ----------
function lynEmailCfg_() {
  let c = {};
  try { c = JSON.parse(PropertiesService.getScriptProperties().getProperty('LYN_EMAIL_CFG') || '{}') || {}; } catch (e) {}
  return { staf: c.staf === true, status: c.status === true, terbit: c.terbit === true };
}
function lynNotif_(emails, tipe, judul, isi, nomor, kecuali) {   // -> jumlah notifikasi tersimpan
  try {
    const sdh = {}, daftar = [], skip = String(kecuali || '').trim().toLowerCase();
    (emails || []).forEach(function (e) {
      e = String(e || '').trim().toLowerCase();
      if (e.indexOf('@') < 1 || sdh[e] || (skip && e === skip)) return;
      sdh[e] = 1; daftar.push(e);
    });
    if (!daftar.length) return 0;
    const sh = lynSheet_(LYN_NTF_, LYN_NTF_HDR_), w = nowStr_(), dasar = Date.now().toString(36);
    daftar.forEach(function (e, i) {
      sh.appendRow(['N' + dasar + i + Math.random().toString(36).slice(2, 8), w, e, tipe, String(judul || '').slice(0, 200), String(isi || '').slice(0, 500), String(nomor || ''), 'N']);
    });
    if (sh.getLastRow() > 4000) sh.deleteRows(2, 1000);
    return daftar.length;
  } catch (e) { logError_('lynNotif', e); return 0; }
}
function lynNotifTandaiTiket_(nomor, tipeList, email) {   // tandai dibaca (semua penerima bila email kosong)
  try {
    const sh = getSheetOrNull_(LYN_NTF_);
    if (!sh || sh.getLastRow() < 2) return 0;
    const rng = sh.getRange(2, 1, sh.getLastRow() - 1, LYN_NTF_HDR_.length), d = rng.getValues(), em = String(email || '').toLowerCase();
    let n = 0;
    d.forEach(function (r) {
      if (String(r[NTF.TIKET]) !== String(nomor) || String(r[NTF.BACA]) === 'Y') return;
      if (em && String(r[NTF.EMAIL]).toLowerCase() !== em) return;
      if (tipeList && tipeList.indexOf(String(r[NTF.TIPE])) === -1) return;
      r[NTF.BACA] = 'Y'; n++;
    });
    if (n) rng.setValues(d);
    return n;
  } catch (e) { logError_('lynNotifTandai', e); return 0; }
}
function lynTujuanStaf_(kat, tahap) {   // email akun yang berwenang pada tahap itu (+ semua admin)
  const legal = kat.tipe === 'legalisasi', idMenu = legal ? 'layanan-legal-antrean' : 'layanan-antrean';
  const csv = tahap === LYN_ST_.MV ? kat.verifikator : (tahap === LYN_ST_.MP ? kat.penyetuju : (tahap === LYN_ST_.VB && legal ? (kat.legal || {}).bayarVerifikator : ''));
  const khusus = lynCsv_(csv);
  let out = getDaftarEmailAdmin_();
  if (khusus.length) return out.concat(khusus);
  const sh = getSheetOrNull_('Users');
  if (sh && sh.getLastRow() > 1) sh.getDataRange().getValues().slice(1).forEach(function (r) {
    if (String(r[COL.USERS.STATUS] || 'Aktif').trim() !== 'Aktif' || String(r[COL.USERS.ROLE]).trim() === 'Viewer') return;
    if (String(r[COL.USERS.MENU] || '').split(',').map(function (x) { return x.trim(); }).indexOf(idMenu) !== -1) out.push(String(r[COL.USERS.EMAIL]).trim());
  });
  return out;
}
function lynNotifStaf_(kat, tahap, t, baruMasuk, aktor) {
  const judul = baruMasuk ? (tahap === LYN_ST_.VB ? 'Bukti bayar masuk, menunggu verifikasi pembayaran: ' : 'Ajuan baru: ') + t.layanan : 'Menunggu ' + (tahap === LYN_ST_.MV ? 'verifikasi' : tahap === LYN_ST_.MP ? 'persetujuan' : tahap === LYN_ST_.MO ? 'penetapan ongkir' : tahap === LYN_ST_.VB ? 'verifikasi pembayaran' : 'penerbitan') + ': ' + t.layanan;
  lynNotif_(lynTujuanStaf_(kat, tahap), baruMasuk ? 'masuk' : 'tugas', judul, t.nomor + ' dari ' + t.nama + ' - status "' + tahap + '".', t.nomor, aktor);
}
function lynNotifPemohon_(t, judul, isi, aktor, tipe) { lynNotif_([t.email], tipe || 'status', judul, isi, t.nomor, aktor); }

function lynDapat_(user, t, kat, bolehStaf) {   // hak akses atas satu tiket
  const milik = String(t.data[TKT.EMAIL]).toLowerCase() === String(user.email).toLowerCase();
  if (milik || isAdm_(user.role)) return { milik: milik };
  if (bolehStaf && hasMenu_(user, lynMenuTiket_(t))) return { milik: false };
  throw new Error('AKSES_DITOLAK: Anda tidak berhak atas tiket ini.');
}


// ---------- profil pemohon (isian otomatis) ----------
function lynProfilSheet_() { return lynSheet_(LYN_PRF_, LYN_PRF_HDR_); }
function lynProfilBaca_(email) {
  const sh = lynProfilSheet_(), em = String(email).trim().toLowerCase();
  const o = { jenis: '', nomorInduk: '', unit: '', jabatan: '' };
  if (sh.getLastRow() < 2) return { row: -1, profil: o };
  const d = sh.getRange(2, 1, sh.getLastRow() - 1, LYN_PRF_HDR_.length).getValues();
  for (let i = 0; i < d.length; i++) {
    if (String(d[i][0]).trim().toLowerCase() === em) { o.jenis = String(d[i][1] || ''); o.nomorInduk = String(d[i][2] || ''); o.unit = String(d[i][3] || ''); o.jabatan = String(d[i][4] || ''); return { row: i + 2, profil: o }; }
  }
  return { row: -1, profil: o };
}
function lynProfilTulis_(email, p) {   // p: {jenis,nomorInduk,unit,jabatan}; nilai kosong tidak menimpa bila p.timpaKosong tidak diset
  const sh = lynProfilSheet_(), cur = lynProfilBaca_(email);
  const baru = cur.profil;
  const bers = function (v, n) { return String(v === undefined || v === null ? '' : v).replace(/[\r\n]+/g, ' ').trim().slice(0, n); };
  ['jenis', 'nomorInduk', 'unit', 'jabatan'].forEach(function (k) {
    if (p[k] === undefined) return;
    if (p.hanyaKosong && String(baru[k] || '').trim()) return;   // data yang sudah ada terkunci; perubahan lewat pengajuan
    const v = bers(p[k], k === 'jabatan' || k === 'unit' ? 120 : 60);
    if (v || p.timpaKosong) baru[k] = v;
  });
  if (LYN_JENIS_.indexOf(baru.jenis) === -1) baru.jenis = '';
  const baris = [String(email).trim().toLowerCase(), baru.jenis, baru.nomorInduk, baru.unit, baru.jabatan, nowStr_()];
  if (cur.row > 0) sh.getRange(cur.row, 1, 1, LYN_PRF_HDR_.length).setValues([baris]); else sh.appendRow(baris);
  return baru;
}
function layananProfilGet_(user, email) {
  let em = String(user.email), nama = String(user.nama || ''), hp = '';
  if (email && String(email).toLowerCase() !== em.toLowerCase()) {
    if (!isAdm_(user.role)) throw new Error('AKSES_DITOLAK: Hanya Admin yang dapat melihat profil orang lain.');
  } else email = em;
  const u = cariUserBaris_(email);
  if (u) { em = String(u.data[COL.USERS.EMAIL]).trim(); nama = String(u.data[COL.USERS.NAMA] || ''); hp = String(u.data[COL.USERS.HP] || ''); }
  const pr = lynProfilBaca_(em).profil;
  const katAkun = lynKategoriDari_(em);
  return { success: true, profil: { nama: nama, email: em, hp: hp, jenis: katAkun || pr.jenis, jenisTerkunci: !!katAkun || (!isAdm_(user.role) && !!pr.jenis), tanpaEmail: !emailNyata_(em), kontak: u ? String(u.data[COL.USERS.KONTAK] || '') : '', idLogin: u ? String(u.data[COL.USERS.ID] || '') : '', nomorInduk: pr.nomorInduk, unit: pr.unit, jabatan: pr.jabatan } };
}
function layananProfilSimpan_(user, p) {
  p = p || {};
  const katAkun = lynKategoriDari_(user.email);
  const baru = lynProfilTulis_(user.email, { jenis: katAkun || p.jenis, nomorInduk: p.nomorInduk, unit: p.unit, jabatan: p.jabatan, timpaKosong: !!isAdm_(user.role), hanyaKosong: !isAdm_(user.role) });
  return { success: true, message: 'Profil tersimpan.', profil: baru };
}
function lynProfilDariData_(kat, data, jenis) {   // ambil nilai isian yang dipetakan ke profil
  const p = { jenis: jenis };
  (kat.syarat || []).forEach(function (f) {
    const src = lynIsiDari_(f), v = data[f.key];
    if (!v || typeof v !== 'string') return;
    if (src === 'nomor_induk') p.nomorInduk = v; else if (src === 'unit') p.unit = v; else if (src === 'jabatan') p.jabatan = v;
  });
  return p;
}

// ---------- pengumuman ----------
const PGN_SHEET_ = 'Pengumuman';
const PGN_HDR_ = ['ID', 'Judul', 'Isi', 'Tipe', 'Mulai', 'Berakhir', 'Target', 'Aktif', 'Dibuat Oleh', 'Dibuat', 'Diubah'];
const PGN_TIPE_ = ['info', 'penting', 'sukses', 'peringatan'];
function pgnSheet_() { return lynSheet_(PGN_SHEET_, PGN_HDR_); }
function pgnTgl_(v) {   // 'yyyy-MM-dd HH:mm' (tahan nilai Date dari Sheets)
  if (!v) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
  const m = String(v).trim().match(/^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2}))?/);
  return m ? m[1] + '-' + m[2] + '-' + m[3] + ' ' + (m[4] || '00') + ':' + (m[5] || '00') : '';
}
function pgnObj_(r) {
  return { id: String(r[0]), judul: String(r[1] || ''), isi: String(r[2] || ''), tipe: PGN_TIPE_.indexOf(String(r[3])) !== -1 ? String(r[3]) : 'info',
    mulai: pgnTgl_(r[4]), berakhir: pgnTgl_(r[5]), target: String(r[6] || '').split(',').map(lynKatNorm_).filter(Boolean), aktif: String(r[7]).toUpperCase() !== 'TIDAK',
    oleh: String(r[8] || ''), dibuat: String(r[9] || '') };
}
function pgnStatus_(o, now) {   // now: 'yyyy-MM-dd HH:mm'
  if (!o.aktif) return 'Nonaktif';
  if (o.mulai && o.mulai > now) return 'Terjadwal';
  if (o.berakhir && o.berakhir < now) return 'Kedaluwarsa';
  return 'Tampil';
}
function pgnNow_() { return Utilities.formatDate(nowDate_(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm'); }
function pengumumanAktif_(user) {
  const sh = pgnSheet_(); if (sh.getLastRow() < 2) return { success: true, daftar: [] };
  const now = pgnNow_(), kat = lynKategoriDari_(user.email), adm = isAdm_(user.role);
  const daftar = sh.getRange(2, 1, sh.getLastRow() - 1, PGN_HDR_.length).getValues().filter(function (r) { return r[0]; }).map(pgnObj_)
    .filter(function (o) { return pgnStatus_(o, now) === 'Tampil' && (!o.target.length || adm || o.target.indexOf(kat) !== -1); })
    .sort(function (a, b) { return (b.tipe === 'penting') - (a.tipe === 'penting') || String(b.dibuat).localeCompare(String(a.dibuat)); })
    .map(function (o) { return { id: o.id, judul: o.judul, isi: o.isi, tipe: o.tipe, berakhir: o.berakhir }; });
  return { success: true, daftar: daftar };
}
function pengumumanDaftar_() {
  const sh = pgnSheet_(); if (sh.getLastRow() < 2) return { success: true, daftar: [] };
  const now = pgnNow_();
  const daftar = sh.getRange(2, 1, sh.getLastRow() - 1, PGN_HDR_.length).getValues().filter(function (r) { return r[0]; }).map(pgnObj_)
    .map(function (o) { o.status = pgnStatus_(o, now); return o; }).sort(function (a, b) { return String(b.dibuat).localeCompare(String(a.dibuat)); });
  return { success: true, daftar: daftar };
}
function pengumumanSimpan_(user, p) {
  const judul = String(p.judul || '').replace(/[<>]/g, '').trim().slice(0, 120), isi = String(p.isi || '').replace(/[<>]/g, '').trim().slice(0, 2000);
  if (!judul) return { success: false, message: 'Judul wajib diisi.' };
  const tipe = PGN_TIPE_.indexOf(p.tipe) !== -1 ? p.tipe : 'info';
  const mulai = pgnTgl_(p.mulai), berakhir = pgnTgl_(p.berakhir);
  if (p.mulai && !mulai) return { success: false, message: 'Format waktu mulai tidak valid.' };
  if (p.berakhir && !berakhir) return { success: false, message: 'Format waktu berakhir tidak valid.' };
  if (mulai && berakhir && berakhir <= mulai) return { success: false, message: 'Waktu berakhir harus setelah waktu mulai.' };
  const target = (Array.isArray(p.target) ? p.target : []).map(lynKatNorm_).filter(Boolean).filter(function (x, i, a) { return a.indexOf(x) === i; }).join(',');
  const aktif = p.aktif === false || String(p.aktif).toUpperCase() === 'TIDAK' ? 'TIDAK' : 'YA';
  const sh = pgnSheet_(), now = nowStr_();
  if (p.id) {
    const d = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues() : [];
    for (let i = 0; i < d.length; i++) if (String(d[i][0]) === String(p.id)) {
      sh.getRange(i + 2, 2, 1, 6).setValues([[judul, isi, tipe, mulai, berakhir, target]]);
      sh.getRange(i + 2, 8).setValue(aktif); sh.getRange(i + 2, 11).setValue(now);
      return { success: true, message: 'Pengumuman diperbarui.', id: String(p.id) };
    }
    return { success: false, message: 'Pengumuman tidak ditemukan.' };
  }
  const id = 'PGN-' + Utilities.getUuid().replace(/-/g, '').slice(0, 8).toUpperCase();
  sh.appendRow([id, judul, isi, tipe, mulai, berakhir, target, aktif, user.email, now, now]);
  return { success: true, message: 'Pengumuman dipublikasikan.', id: id };
}
function pengumumanHapus_(id) {
  const sh = pgnSheet_(); if (sh.getLastRow() < 2) return { success: false, message: 'Tidak ditemukan.' };
  const d = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (let i = 0; i < d.length; i++) if (String(d[i][0]) === String(id)) { sh.deleteRow(i + 2); return { success: true, message: 'Pengumuman dihapus.' }; }
  return { success: false, message: 'Tidak ditemukan.' };
}
function pengumumanAktif(token) { const u = requireAuth_(token); return lynBungkus_(function () { return pengumumanAktif_(u); }, 'pengumumanAktif'); }
function pengumumanDaftar(token) { requireAdminMenu_(token, 'pengumuman'); return lynBungkus_(function () { return pengumumanDaftar_(); }, 'pengumumanDaftar'); }
function pengumumanSimpan(token, p) { const u = requireAdminMenu_(token, 'pengumuman'); return lynBungkus_(function () { return runLocked_(function () { return pengumumanSimpan_(u, p || {}); }); }, 'pengumumanSimpan'); }
function pengumumanHapus(token, id) { const u = requireAdminMenu_(token, 'pengumuman'); return lynBungkus_(function () { return runLocked_(function () { return pengumumanHapus_(id); }); }, 'pengumumanHapus'); }

// ---------- kategori akun & pembatasan layanan ----------
function lynKategoriDari_(email) {
  try { const u = cariUserBaris_(email); return u ? lynKatNorm_(u.data[COL.USERS.KATEGORI]) : ''; } catch (e) { return ''; }
}
// Layanan tanpa daftar "boleh diajukan oleh" = untuk semua. Admin selalu lolos bila akun belum berkategori.
function lynBolehKategori_(kat, kategori, admin, email) {
  if (!admin) {
    if (kat.akses === 'admin') return false;
    if (kat.akses === 'prodi') { const pu = prodiUserIds_(email); if (!pu.some(function (x) { return (kat.prodi || []).indexOf(x) !== -1; })) return false; }
  }
  if (!kat.pemohon || !kat.pemohon.length) return true;
  if (kategori) return kat.pemohon.indexOf(kategori) !== -1;
  return !!admin;
}
function lynGalatKategori_(kat, kategori) {
  if (kat.akses === 'admin') return 'Layanan "' + kat.nama + '" hanya dapat digunakan oleh admin.';
  if (kat.akses === 'prodi' && (!kat.pemohon || !kat.pemohon.length || !kategori || kat.pemohon.indexOf(kategori) !== -1)) return 'Layanan "' + kat.nama + '" hanya untuk program studi tertentu. Hubungi admin untuk memastikan prodi akun ini.';
  return 'Layanan "' + kat.nama + '" hanya untuk ' + kat.pemohon.join(' / ') + (kategori ? '. Kategori akun ini: ' + kategori + '.' : '. Kategori akun belum ditentukan; hubungi admin.');
}

// ---------- API: katalog & daftar ----------
function layananKatalog_(user) {
  const sh = lynSheet_(LYN_KAT_, LYN_KAT_HDR_);
  const rows = sh.getLastRow() < 2 ? [] : sh.getRange(2, 1, sh.getLastRow() - 1, LYN_KAT_HDR_.length).getValues();
  const list = rows.filter(function (r) { return String(r[KAT.ID]).trim(); }).map(function (r) { return lynKatObj_(r, false); })
    .sort(function (a, b) { return a.urutan - b.urutan; });
  const kategori = lynKategoriDari_(user.email), adm = isAdm_(user.role);
  return { success: true, kategori: kategori, katalog: list.filter(function (k) { return k.aktif && lynBolehKategori_(k, kategori, adm, user.email); }) };
}
function layananTiketSaya_(user) {
  const sh = lynSheet_(LYN_TKT_, LYN_TKT_HDR_);
  const em = String(user.email).toLowerCase();
  const rows = sh.getLastRow() < 2 ? [] : sh.getRange(2, 1, sh.getLastRow() - 1, LYN_TKT_HDR_.length).getValues();
  const list = rows.filter(function (r) { return String(r[TKT.EMAIL]).toLowerCase() === em; }).map(function (r) { return lynTiketObj_(r, false); })
    .sort(function (a, b) { return a.diperbarui < b.diperbarui ? 1 : -1; });
  return { success: true, tiket: list };
}
function layananDetail_(user, nomor, tandai) {
  const t = lynTiketRaw_(nomor);
  if (!t) return { success: false, message: 'Tiket tidak ditemukan.' };
  const akses = lynDapat_(user, t, null, true);
  const kr = lynKatRaw_(t.data[TKT.LID]);
  const kat = kr ? lynKatObj_(kr.data, true) : null;
  const peran = kat ? lynPeran_(user, kat) : { admin: isAdm_(user.role) };
  const rw = lynSheet_(LYN_RWT_, LYN_RWT_HDR_);
  const riwayat = rw.getLastRow() < 2 ? [] : rw.getRange(2, 1, rw.getLastRow() - 1, 7).getValues().filter(function (r) { return String(r[1]) === String(nomor); })
    .map(function (r) { return { waktu: lynStr_(r[0]), aktor: String(r[2]), aksi: String(r[3]), lama: String(r[4]), baru: String(r[5]), catatan: String(r[6]) }; });
  const tk = lynTiketObj_(t.data, true);
  const st = tk.status, milik = akses.milik;
  const aksi = {
    ubah: (milik || peran.admin) && (st === LYN_ST_.DRAF || st === LYN_ST_.PERBAIKAN),
    batal: (milik || peran.admin) && lynBisaBatal_(kat, st),
    verifikasi: st === LYN_ST_.MV && peran.verifikator, perbaikanV: st === LYN_ST_.MV && peran.verifikator,
    setujui: st === LYN_ST_.MP && peran.penyetuju, perbaikanP: st === LYN_ST_.MP && peran.penyetuju,
    bypass: peran.admin && (st === LYN_ST_.MV || st === LYN_ST_.MP),
    terbitkan: st === LYN_ST_.MT && peran.penerbit,
    ganti: st === LYN_ST_.SELESAI && peran.penerbit && !(kat && kat.tipe === 'legalisasi'),
    kirimFinal: st === LYN_ST_.SELESAI && !!tk.adaFinal && peran.penerbit,
    legalInfo: st === LYN_ST_.SELESAI && peran.penerbit && !!(kat && kat.tipe === 'legalisasi') && !!tk.legal,
    ongkir: (st === LYN_ST_.MO || st === LYN_ST_.MB) && peran.ongkir && !!(tk.legal && tk.legal.metode === 'kirim'),
    bukti: st === LYN_ST_.MB && (milik || peran.admin),
    bayar: st === LYN_ST_.VB && peran.bayar
  };
  aksi.tolak = aksi.verifikasi || aksi.setujui;
  aksi.perbaikan = aksi.perbaikanV || aksi.perbaikanP;
  const sembunyi = !(peran.admin || peran.penerbit);
  if (sembunyi) { tk.adaDraft = false; tk.draftDoc = ''; tk.draftPdf = ''; tk.linkDocs = ''; tk.linkFinal = ''; tk.linkDraft = ''; tk.linkFolder = ''; }
  let layananOut = null;
  if (kat) {
    layananOut = lynKatObj_(kr.data, peran.admin);
    layananOut.adaTemplate = !!kat.template; layananOut.ttdOtomatis = !!kat.ttdOtomatis;
  }
  if (tandai) lynNotifTandaiTiket_(nomor, null, user.email);
  const out = { success: true, tiket: tk, layanan: layananOut, riwayat: riwayat, aksi: aksi, peran: { admin: peran.admin, milik: milik, penerbit: peran.penerbit } };
  out.emailCfg = lynEmailCfg_();
  if (aksi.terbitkan) out.pejabatDaftar = getDaftarPejabat_().map(function (x) { return { nama: x.nama, nik: x.nik, jabatan: x.jabatan, adaTtd: !!x.adaTtd }; });
  return out;
}

// ---------- API: simpan / ajukan ----------
function layananSimpanTiket_(user, p) {
  p = p || {};
  const kr = lynKatRaw_(String(p.layananId || ''));
  if (!kr) return { success: false, message: 'Layanan tidak ditemukan.' };
  const kat = lynKatObj_(kr.data, true);
  const sh = lynSheet_(LYN_TKT_, LYN_TKT_HDR_);
  let t = null, baru = false;
  if (p.nomor) { t = lynTiketRaw_(String(p.nomor)); if (!t) return { success: false, message: 'Tiket tidak ditemukan.' }; }
  else {
    if (!kat.aktif) return { success: false, message: 'Layanan ini sedang tidak dibuka.' };
    let em = String(user.email), nm = String(user.nama || ''), oleh = '';
    if (p.atasNama && String(p.atasNama).toLowerCase() !== em.toLowerCase()) {
      if (!isAdm_(user.role)) return { success: false, message: 'Hanya Admin yang dapat mengajukan atas nama orang lain.' };
      const u = cariUserBaris_(p.atasNama);
      if (!u) return { success: false, message: 'Pemohon tidak ditemukan di daftar pengguna.' };
      em = String(u.data[COL.USERS.EMAIL]).trim(); nm = String(u.data[COL.USERS.NAMA] || ''); oleh = user.email;
    }
    const katPem = lynKategoriDari_(em);
    if (!lynBolehKategori_(kat, katPem, isAdm_(user.role), em)) return { success: false, message: lynGalatKategori_(kat, katPem) };
    const nomor = lynNomorBaru_(sh), nowS = nowStr_();
    const baris = new Array(LYN_TKT_HDR_.length).fill('');
    baris[TKT.NOMOR] = nomor; baris[TKT.LID] = kat.id; baris[TKT.LAYANAN] = kat.nama; baris[TKT.EMAIL] = em; baris[TKT.NAMA] = nm;
    baris[TKT.STATUS] = LYN_ST_.DRAF; baris[TKT.DATA] = '{}'; baris[TKT.BERKAS] = '{}'; baris[TKT.DIBUAT] = nowS; baris[TKT.DIPERBARUI] = nowS; baris[TKT.OLEH] = oleh;
    sh.appendRow(baris);
    t = { sheet: sh, row: sh.getLastRow(), data: baris };
    baru = true;
    lynRiwayat_(nomor, user.email, 'Buat draf', '', LYN_ST_.DRAF, oleh ? 'Diajukan oleh admin atas nama pemohon' : '');
  }
  if (t.data[TKT.LID] !== kat.id) return { success: false, message: 'Layanan tiket tidak cocok.' };
  const akses = lynDapat_(user, t, null, false);
  const st = String(t.data[TKT.STATUS]);
  if (st !== LYN_ST_.DRAF && st !== LYN_ST_.PERBAIKAN) return { success: false, message: 'Tiket berstatus "' + st + '" dan tidak dapat diubah lagi.' };
  const katAkun = lynKategoriDari_(String(t.data[TKT.EMAIL]));
  if (!lynBolehKategori_(kat, katAkun, isAdm_(user.role), String(t.data[TKT.EMAIL]))) return { success: false, message: lynGalatKategori_(kat, katAkun) };
  let jenis = katAkun || String(p.jenis || t.data[TKT.JENIS] || '');
  if (!katAkun && !isAdm_(user.role)) { const pj = lynProfilBaca_(String(t.data[TKT.EMAIL] || user.email)).profil.jenis; if (pj) jenis = pj; }   // jenis pemohon terkunci setelah tercatat di profil
  if (!katAkun && jenis && kat.pemohon.length && kat.pemohon.indexOf(jenis) === -1) return { success: false, message: 'Layanan ini tidak tersedia untuk jenis pemohon "' + jenis + '".' };
  const berkas = lynJson_(t.data[TKT.BERKAS], {});
  const data = lynBersihkanData_(kat.syarat, p.data);
  if (!isAdm_(user.role)) {   // data identitas dari profil terkunci bagi pemohon: nilai dipaksa mengikuti profil/akun
    const emP = String(t.data[TKT.EMAIL] || user.email), prf = lynProfilBaca_(emP).profil, uP = cariUserBaris_(emP);
    (kat.syarat || []).forEach(function (f) {
      const src = lynIsiDari_(f); let v = '';
      if (src === 'nama') v = uP ? String(uP.data[COL.USERS.NAMA] || '') : String(t.data[TKT.NAMA] || '');
      else if (src === 'nomor_induk') v = prf.nomorInduk; else if (src === 'unit') v = prf.unit; else if (src === 'jabatan') v = prf.jabatan;
      if (v && (f.tipe === 'text' || f.tipe === 'textarea')) data[f.key] = String(v);
    });
  }
  const patch = {}; patch[TKT.DATA] = JSON.stringify(data); patch[TKT.JENIS] = jenis;
  let legal = null, terkunci = false;
  if (kat.tipe === 'legalisasi') {
    const lama = lynJson_(t.data[TKT.LEGAL], null);
    terkunci = !!(lama && lama.bayar && LYN_BAYAR_FINAL_.indexOf(lama.bayar.status) !== -1 && st === LYN_ST_.PERBAIKAN);   // pembayaran sudah beres: dokumen & biaya dikunci
    if (terkunci) {
      legal = lama;
      if (lama.metode === 'kirim') legal.penerima = lynLegalBangun_(kat, { items: {}, metode: 'kirim', penerima: (p.legal || {}).penerima }).penerima || lama.penerima;
    } else legal = lynLegalBangun_(kat, p.legal);
    patch[TKT.LEGAL] = JSON.stringify(legal);
  }
  if (p.simpanProfil && String(t.data[TKT.EMAIL]).toLowerCase() === String(user.email).toLowerCase()) {
    try { const pd = lynProfilDariData_(kat, data, jenis); pd.hanyaKosong = !isAdm_(user.role); lynProfilTulis_(user.email, pd); } catch (ep) { logError_('lynProfilTulis', ep); }
  }
  let pesan = baru ? 'Draf tersimpan.' : 'Perubahan tersimpan.';
  let cek = lynCekSyarat_(kat.syarat, data, berkas);
  if (legal) cek = lynGabungCek_(cek, lynCekLegal_(kat, legal, berkas));
  if (p.ajukan) {
    if (!jenis) return { success: false, message: 'Pilih jenis pemohon terlebih dahulu.' };
    if (!kat.aktif && st === LYN_ST_.DRAF) return { success: false, message: 'Layanan ini sedang dinonaktifkan sehingga draf tidak dapat dikirim.', nomor: String(t.data[TKT.NOMOR]) };
    if (kat.pernyataan && !(p.pernyataan === true || p.pernyataan === 'true')) return { success: false, message: 'Centang pernyataan kebenaran data terlebih dahulu.', nomor: String(t.data[TKT.NOMOR]) };
    if (legal && !kat.legal.dokumen.length) return { success: false, message: 'Jenis dokumen legalisasi belum diatur oleh admin.', nomor: String(t.data[TKT.NOMOR]) };
    if (legal && (legal.subtotal > 0 || legal.metode === 'kirim') && !terkunci && !kat.legal.rekening.nomor) return { success: false, message: 'Nomor rekening pembayaran belum diatur oleh admin. Hubungi petugas layanan.', nomor: String(t.data[TKT.NOMOR]) };
    if (!cek.lengkap) return { success: false, message: 'Syarat wajib belum lengkap (' + cek.terisi + '/' + cek.total + ').', cek: cek, nomor: String(t.data[TKT.NOMOR]) };
    let tujuan = lynTahapAwal_(kat), cat = '';
    if (p.bypass) {
      if (!isAdm_(user.role)) return { success: false, message: 'Hanya Admin yang dapat melewati verifikasi.' };
      cat = String(p.catatan || '').trim();
      if (!cat) return { success: false, message: 'Isi alasan bypass verifikasi.' };
      tujuan = lynAkhir_(kat); cat = 'Bypass admin: ' + cat;
    }
    patch[TKT.STATUS] = tujuan; patch[TKT.CATATAN] = cat;
    if (legal) {
      if (p.bypass) { legal.bayar = { status: 'Dilewati admin', oleh: user.email, waktu: nowStr_() }; }
      else if (terkunci) tujuan = lynTahapAwal_(kat);   // perbaikan data setelah pembayaran terverifikasi: tidak bayar ulang
      else if (legal.metode === 'kirim') { tujuan = LYN_ST_.MO; legal.bayar = { status: 'Menunggu ongkir' }; legal.diajukan = nowStr_(); }
      else { legal.diajukan = nowStr_(); tujuan = lynTerbitTagihan_(t.data[TKT.NOMOR], kat, legal, 0) ? LYN_ST_.MB : lynTahapAwal_(kat); }
      if (tujuan === LYN_ST_.SELESAI) lynMasukSelesai_(patch, legal, user);
      patch[TKT.LEGAL] = JSON.stringify(legal);
      patch[TKT.STATUS] = tujuan;
    }
    if (kat.pernyataan) patch[TKT.PERNYATAAN] = JSON.stringify({ waktu: nowStr_(), oleh: user.email, teks: kat.pernyataanTeks });
    lynTulisTiket_(t, patch);
    lynRiwayat_(t.data[TKT.NOMOR], user.email, st === LYN_ST_.PERBAIKAN ? 'Kirim ulang setelah perbaikan' : 'Ajukan', st, tujuan, cat);
    const tk = lynTiketObj_(t.data, false);
    if (tujuan !== LYN_ST_.SELESAI && tujuan !== LYN_ST_.MB) { lynNotifStaf_(kat, tujuan, tk, true, user.email); lynEmailStaf_(kat, tujuan, tk); }
    const tambah = tujuan === LYN_ST_.MB ? ' ' + lynInfoTagihan_(legal) : (tujuan === LYN_ST_.MO ? ' Admin akan menetapkan ongkos kirim, lalu tagihan diterbitkan.' : '');
    lynNotifPemohon_(tk, 'Pengajuan diterima: ' + tk.nomor, 'Pengajuan "' + tk.layanan + '" telah dikirim. Status: ' + tujuan + '.' + tambah, '');
    if (lynEmailCfg_().status) lynEmail_(tk.email, 'Pengajuan diterima: ' + tk.nomor, tk.nama, 'Pengajuan "' + tk.layanan + '" Anda telah dikirim dengan nomor tiket ' + tk.nomor + '. Status: ' + tujuan + '.' + tambah, 'Pantau progres di menu Tiket Saya.', null, { kategori: (kat.tipe === 'legalisasi' ? 'Legalisasi' : 'Layanan Surat'), detail: [['Nomor tiket', tk.nomor], ['Layanan', tk.layanan], ['Status', tujuan]], tahap: lynTahapEmail_(tujuan) });
    if (st === LYN_ST_.PERBAIKAN) lynNotifTandaiTiket_(tk.nomor, ['status'], tk.email);
    return { success: true, message: 'Pengajuan terkirim. Nomor tiket ' + tk.nomor + '.', nomor: tk.nomor, status: tujuan, cek: cek };
  }
  lynTulisTiket_(t, patch);
  return { success: true, message: pesan, nomor: String(t.data[TKT.NOMOR]), status: st, cek: cek };
}

// ---------- API: berkas ----------
function lynFolderTiket_(t) {
  const id = String(t.data[TKT.FOLDER] || '');
  let f = null;
  if (id) { try { f = DriveApp.getFolderById(id); } catch (e) {} }
  if (!f) {
    f = lynFolderRoot_().createFolder(String(t.data[TKT.NOMOR]));
    t.data[TKT.FOLDER] = f.getId();
    t.sheet.getRange(t.row, TKT.FOLDER + 1).setValue(f.getId());
  }
  if (!String(t.data[TKT.LINK_FOLDER] || '').trim()) {   // tautan folder tiket disimpan di database
    const u = lynUrl_(f);
    if (u) { t.data[TKT.LINK_FOLDER] = u; t.sheet.getRange(t.row, TKT.LINK_FOLDER + 1).setValue(u); }
  }
  return f;
}
function layananUnggah_(user, nomor, key, nama, mime, b64) {
  const t = lynTiketRaw_(nomor);
  if (!t) return { success: false, message: 'Tiket tidak ditemukan.' };
  lynDapat_(user, t, null, false);
  const st = String(t.data[TKT.STATUS]);
  const buktiBayar = key === '_bukti_bayar' && st === LYN_ST_.MB;   // bukti transfer diunggah setelah tagihan terbit
  if (key === '_bukti_bayar' && !buktiBayar) return { success: false, message: 'Bukti bayar baru dapat diunggah setelah tagihan terbit.' };
  if (st !== LYN_ST_.DRAF && st !== LYN_ST_.PERBAIKAN && !buktiBayar) return { success: false, message: 'Berkas tidak dapat diubah pada status "' + st + '".' };
  if (buktiBayar && String(t.data[TKT.EMAIL]).toLowerCase() !== String(user.email).toLowerCase() && !isAdm_(user.role)) throw new Error('AKSES_DITOLAK: Hanya pemohon yang dapat mengunggah bukti bayar.');
  const kr = lynKatRaw_(t.data[TKT.LID]), kat = kr ? lynKatObj_(kr.data, false) : null;
  const f = (key === '_bukti_bayar' && kat && kat.tipe === 'legalisasi') ? { key: key, tipe: 'file', ext: 'pdf,jpg,jpeg,png', maxMB: 5, banyak: false }
    : (kat && kat.syarat.filter(function (x) { return x.key === key && x.tipe === 'file'; })[0]);
  if (!f) return { success: false, message: 'Isian berkas tidak dikenal.' };
  nama = String(nama || 'berkas').replace(/[\\\/:*?"<>|]/g, '_').slice(0, 120);
  const ext = (nama.split('.').pop() || '').toLowerCase();
  if (f.ext && f.ext.split(',').indexOf(ext) === -1) return { success: false, message: 'Format .' + ext + ' tidak diizinkan. Gunakan: ' + f.ext.replace(/,/g, ', ') + '.' };
  const bytes = Utilities.base64Decode(String(b64 || ''));
  if (!bytes.length) return { success: false, message: 'Berkas kosong.' };
  if (bytes.length > f.maxMB * 1024 * 1024) return { success: false, message: 'Ukuran berkas melebihi ' + f.maxMB + ' MB.' };
  if (ext === 'pdf' && !bytesCocok_(bytes, [0x25, 0x50, 0x44, 0x46])) return { success: false, message: 'Berkas bukan PDF yang valid.' };
  const folder = lynFolderTiket_(t);
  const file = folder.createFile(Utilities.newBlob(bytes, String(mime || 'application/octet-stream'), key + '_' + nama));
  const berkas = lynJson_(t.data[TKT.BERKAS], {});
  let lama = berkas[key] || [];
  if (!f.banyak) { lama.forEach(function (x) { try { DriveApp.getFileById(x.id).setTrashed(true); } catch (e) {} }); lama = []; }
  if (lama.length >= 10) return { success: false, message: 'Maksimal 10 berkas untuk satu isian.' };
  lama.push({ id: file.getId(), nama: nama, mime: String(mime || ''), ukuran: bytes.length });
  berkas[key] = lama;
  const patch = {}; patch[TKT.BERKAS] = JSON.stringify(berkas);
  lynTulisTiket_(t, patch);
  return { success: true, message: 'Berkas diunggah.', berkas: berkas };
}
function layananHapusBerkas_(user, nomor, key, fileId) {
  const t = lynTiketRaw_(nomor);
  if (!t) return { success: false, message: 'Tiket tidak ditemukan.' };
  lynDapat_(user, t, null, false);
  const st = String(t.data[TKT.STATUS]);
  if (st !== LYN_ST_.DRAF && st !== LYN_ST_.PERBAIKAN && !(key === '_bukti_bayar' && st === LYN_ST_.MB)) return { success: false, message: 'Berkas tidak dapat diubah pada status "' + st + '".' };
  const berkas = lynJson_(t.data[TKT.BERKAS], {});
  const lama = berkas[key] || [];
  const sisa = lama.filter(function (x) { return x.id !== fileId; });
  if (sisa.length === lama.length) return { success: false, message: 'Berkas tidak ditemukan.' };
  try { DriveApp.getFileById(fileId).setTrashed(true); } catch (e) {}
  berkas[key] = sisa;
  const patch = {}; patch[TKT.BERKAS] = JSON.stringify(berkas);
  lynTulisTiket_(t, patch);
  return { success: true, berkas: berkas };
}
function layananAmbilBerkas_(user, nomor, fileId) {
  const t = lynTiketRaw_(nomor);
  if (!t) return { success: false, message: 'Tiket tidak ditemukan.' };
  lynDapat_(user, t, null, true);
  const berkas = lynJson_(t.data[TKT.BERKAS], {}), draft = lynJson_(t.data[TKT.DRAFT], {});
  let ketemu = null;
  Object.keys(berkas).forEach(function (k) { (berkas[k] || []).forEach(function (x) { if (x.id === fileId) ketemu = x.nama; }); });
  const staf = isAdm_(user.role) || hasMenu_(user, lynMenuTiket_(t));
  if (!ketemu && draft && (draft.pdf === fileId || draft.word === fileId) && staf) ketemu = draft.nama || ('draft-' + nomor + (draft.word === fileId ? '.docx' : '.pdf'));
  if (!ketemu && String(t.data[TKT.FINAL]) === fileId) ketemu = String(t.data[TKT.NAMA_FILE] || '') || ('surat-' + nomor + (String(t.data[TKT.TIPE]) === 'word' ? '.docx' : '.pdf'));
  if (!ketemu) return { success: false, message: 'Berkas tidak termasuk tiket ini.' };
  const f = DriveApp.getFileById(fileId);
  if (f.getSize() > 9 * 1024 * 1024) return { success: false, message: 'Berkas terlalu besar untuk diunduh lewat aplikasi (>9 MB).' };
  const b = f.getBlob();
  return { success: true, nama: ketemu, mime: b.getContentType(), base64: Utilities.base64Encode(b.getBytes()) };
}

// ---------- API: tindakan alur ----------
function layananAksi_(user, nomor, aksi, catatan, kirimEmail) {
  const t = lynTiketRaw_(nomor);
  if (!t) return { success: false, message: 'Tiket tidak ditemukan.' };
  const kr = lynKatRaw_(t.data[TKT.LID]);
  if (!kr) return { success: false, message: 'Layanan tiket ini sudah tidak ada.' };
  const kat = lynKatObj_(kr.data, true), peran = lynPeran_(user, kat);
  const st = String(t.data[TKT.STATUS]), milik = String(t.data[TKT.EMAIL]).toLowerCase() === String(user.email).toLowerCase();
  catatan = String(catatan || '').trim().slice(0, 1000);
  const tk = lynTiketObj_(t.data, false);
  let baru = '', info = '', patch = {};
  const wajibCatatan = function () { if (!catatan) throw new Error('Catatan wajib diisi untuk tindakan ini.'); };
  const bukanSendiri = function () {
    if (milik && !peran.admin) throw new Error('AKSES_DITOLAK: Anda tidak dapat memproses pengajuan Anda sendiri.');
    if (milik && peran.admin && !catatan) throw new Error('Mengajukan lalu memproses tiket sendiri wajib disertai catatan alasan.');
  };
  if (aksi === 'batal') {
    if (!(milik || peran.admin)) throw new Error('AKSES_DITOLAK: Hanya pemohon yang dapat membatalkan.');
    if (!lynBisaBatal_(kat, st)) return { success: false, message: 'Tiket tidak dapat dibatalkan pada status "' + st + '".' };
    baru = LYN_ST_.BATAL; info = 'Tiket dibatalkan.';
  } else if (aksi === 'verifikasi') {
    if (st !== LYN_ST_.MV) return { success: false, message: 'Tiket tidak sedang menunggu verifikasi.' };
    if (!peran.verifikator) throw new Error('AKSES_DITOLAK: Anda bukan verifikator layanan ini.');
    bukanSendiri();
    baru = lynTahapBerikut_(kat, st); patch[TKT.VERIFIKATOR] = user.email; info = 'Terverifikasi.';
  } else if (aksi === 'setujui') {
    if (st !== LYN_ST_.MP) return { success: false, message: 'Tiket tidak sedang menunggu persetujuan.' };
    if (!peran.penyetuju) throw new Error('AKSES_DITOLAK: Anda bukan penyetuju layanan ini.');
    bukanSendiri();
    baru = LYN_ST_.MT; patch[TKT.PENYETUJU] = user.email; info = 'Disetujui.';
  } else if (aksi === 'perbaikan' || aksi === 'tolak') {
    const ok = (st === LYN_ST_.MV && peran.verifikator) || (st === LYN_ST_.MP && peran.penyetuju);
    if (!ok) throw new Error('AKSES_DITOLAK: Anda tidak berwenang pada tahap ini.');
    bukanSendiri(); wajibCatatan();
    baru = aksi === 'perbaikan' ? LYN_ST_.PERBAIKAN : LYN_ST_.TOLAK; info = aksi === 'perbaikan' ? 'Dikembalikan untuk perbaikan.' : 'Pengajuan ditolak.';
  } else if (aksi === 'bypass') {
    if (!peran.admin) throw new Error('AKSES_DITOLAK: Khusus Admin.');
    if (st !== LYN_ST_.MV && st !== LYN_ST_.MP) return { success: false, message: 'Bypass hanya pada tahap verifikasi/persetujuan.' };
    wajibCatatan(); baru = LYN_ST_.MT; catatan = 'Bypass admin: ' + catatan; patch[TKT.VERIFIKATOR] = user.email; info = 'Dilewati ke penerbitan.';
  } else return { success: false, message: 'Tindakan tidak dikenal.' };
  const legalisasi = kat.tipe === 'legalisasi';
  if (legalisasi) {   // alur legalisasi: verifikasi data & pembayaran -> ACC -> Selesai
    if (baru === LYN_ST_.MT) baru = LYN_ST_.SELESAI;
    const lg = lynJson_(t.data[TKT.LEGAL], null);
    if (lg) {
      if (!lg.tagihan && (aksi === 'verifikasi' || aksi === 'setujui')) { if (!lg.bayar || lg.bayar.status !== 'Terverifikasi') lg.bayar = { status: lg.total > 0 ? 'Terverifikasi' : 'Tanpa biaya', oleh: user.email, waktu: nowStr_() }; }   // data lama (v1): bayar ikut diverifikasi
      else if (aksi === 'bypass' && (!lg.bayar || LYN_BAYAR_FINAL_.indexOf(lg.bayar.status) === -1)) lg.bayar = { status: 'Dilewati admin', oleh: user.email, waktu: nowStr_() };
      if (baru === LYN_ST_.SELESAI) lg.serah = { status: LYN_SERAH_AMBIL_[0], waktu: nowStr_(), oleh: user.email };
      patch[TKT.LEGAL] = JSON.stringify(lg);
    }
    if (baru === LYN_ST_.SELESAI) { patch[TKT.SELESAI] = nowStr_(); patch[TKT.PENERBIT] = user.email; info = (aksi === 'bypass' ? 'Dilewati. ' : 'Disetujui. ') + 'Legalisasi selesai.'; }
  }
  patch[TKT.STATUS] = baru; patch[TKT.CATATAN] = catatan;
  lynTulisTiket_(t, patch);
  lynRiwayat_(nomor, user.email, aksi, st, baru, catatan);
  lynNotifTandaiTiket_(nomor, ['masuk', 'tugas']);   // pekerjaan tahap ini sudah ditangani
  if (baru === LYN_ST_.MP || baru === LYN_ST_.MT) { lynNotifStaf_(kat, baru, tk, false, user.email); lynEmailStaf_(kat, baru, tk); }
  const ket = { 'Perlu Perbaikan': 'Mohon perbaiki pengajuan Anda lalu kirim ulang.', 'Ditolak': 'Mohon maaf, pengajuan Anda tidak dapat dilanjutkan.', 'Dibatalkan': 'Tiket telah dibatalkan.' };
  if (legalisasi && baru === LYN_ST_.SELESAI) {
    const lg2 = lynJson_(patch[TKT.LEGAL], {}), c2 = kat.legal || {};
    ket['Selesai'] = lg2.metode === 'kirim' ? 'Dokumen legalisasi akan dikirim ke alamat tujuan Anda; pantau informasi pengiriman di Tiket Saya.' : 'Dokumen legalisasi dapat diambil di ' + ((c2.ambil && c2.ambil.lokasi) || 'fakultas') + '. Pantau informasinya di Tiket Saya.';
  }
  lynNotifPemohon_(tk, 'Status tiket ' + nomor + ': ' + baru, 'Pengajuan "' + tk.layanan + '" kini: ' + baru + '. ' + (ket[baru] || '') + (catatan ? ' Catatan: ' + catatan : ''), user.email, legalisasi && baru === LYN_ST_.SELESAI ? 'terbit' : undefined);
  const kirim = (kirimEmail === null || kirimEmail === undefined) ? lynEmailCfg_().status : !!kirimEmail;
  let surel = '';
  if (kirim) surel = lynEmail_(tk.email, 'Status tiket ' + nomor + ': ' + baru, tk.nama, 'Status pengajuan "' + tk.layanan + '" (' + nomor + ') kini: ' + baru + '. ' + (ket[baru] || ''), catatan ? 'Catatan: ' + catatan : '', null, { kategori: legalisasi ? 'Legalisasi' : 'Layanan Surat', detail: [['Nomor tiket', nomor], ['Layanan', tk.layanan], ['Status', baru]], tahap: lynTahapEmail_(baru), lencana: baru === LYN_ST_.SELESAI ? { teks: 'Selesai', tipe: 'ok' } : ((baru === LYN_ST_.TOLAK || baru === LYN_ST_.BATAL) ? { teks: baru, tipe: 'bad' } : (baru === LYN_ST_.PERBAIKAN ? { teks: 'Perlu perbaikan', tipe: 'warn' } : null)) }) ? ' Email terkirim ke pemohon.' : ' (Email gagal terkirim.)';
  info += surel;
  return { success: true, message: info, status: baru };
}

// ---------- legalisasi: ongkir, tagihan, bukti bayar, verifikasi pembayaran ----------
function layananLegalProses_(user, nomor, p) {
  p = p || {};
  const t = lynTiketRaw_(nomor);
  if (!t) return { success: false, message: 'Tiket tidak ditemukan.' };
  const kr = lynKatRaw_(t.data[TKT.LID]), kat = kr ? lynKatObj_(kr.data, true) : null;
  if (!kat || kat.tipe !== 'legalisasi') return { success: false, message: 'Tiket ini bukan layanan legalisasi.' };
  const peran = lynPeran_(user, kat), st = String(t.data[TKT.STATUS]), milik = String(t.data[TKT.EMAIL]).toLowerCase() === String(user.email).toLowerCase();
  const lg = lynJson_(t.data[TKT.LEGAL], null);
  if (!lg) return { success: false, message: 'Data legalisasi tidak ditemukan.' };
  const aksi = String(p.aksi || ''), cat = String(p.catatan || '').trim().slice(0, 500), tk = lynTiketObj_(t.data, false), patch = {};
  let baru = st, info = '', riw = '', jdl = '', isi = '', stafKe = '', stafMasuk = false;
  if (aksi === 'ongkir') {
    if (!peran.ongkir) throw new Error('AKSES_DITOLAK: Anda tidak berwenang menetapkan ongkos kirim.');
    if (lg.metode !== 'kirim') return { success: false, message: 'Ajuan ini diambil sendiri; tidak ada ongkos kirim.' };
    if (st !== LYN_ST_.MO && st !== LYN_ST_.MB) return { success: false, message: 'Ongkos kirim hanya dapat ditetapkan saat status Menunggu Ongkir / Menunggu Pembayaran.' };
    const nom = lynNominal_(p.ongkir);
    if (isNaN(nom) || nom < 0) return { success: false, message: 'Isi nominal ongkos kirim (angka, boleh 0).' };
    const ong = Math.min(nom, 100000000);
    lg.ongkirInfo = { ekspedisi: String(p.ekspedisi || '').trim().slice(0, 60), catatan: cat.slice(0, 300), oleh: user.email, waktu: nowStr_() };
    const ada = lynTerbitTagihan_(nomor, kat, lg, ong);
    baru = ada ? LYN_ST_.MB : lynTahapAwal_(kat);
    if (baru === LYN_ST_.SELESAI) lynMasukSelesai_(patch, lg, user);
    riw = 'Ongkir ' + lynRp_(ong) + (lg.ongkirInfo.ekspedisi ? ' (' + lg.ongkirInfo.ekspedisi + ')' : '') + (ada ? '; tagihan ' + lynRp_(lg.total) : '; tanpa tagihan');
    info = ada ? 'Ongkir ditetapkan. Tagihan ' + lynRp_(lg.total) + ' diterbitkan ke pemohon.' : 'Ongkir ditetapkan (tanpa tagihan).';
    jdl = ada ? 'Tagihan legalisasi terbit: ' + nomor : 'Status tiket ' + nomor + ': ' + baru;
    isi = ada ? 'Ongkos kirim ' + lynRp_(ong) + (lg.ongkirInfo.ekspedisi ? ' via ' + lg.ongkirInfo.ekspedisi : '') + '. ' + lynInfoTagihan_(lg) : 'Tidak ada biaya yang harus dibayar. Status: ' + baru + '.';
    if (baru === LYN_ST_.MV || baru === LYN_ST_.MP) { stafKe = baru; }
  } else if (aksi === 'bukti') {
    if (!(milik || peran.admin)) throw new Error('AKSES_DITOLAK: Hanya pemohon yang dapat mengirim bukti bayar.');
    if (st !== LYN_ST_.MB) return { success: false, message: 'Tagihan belum terbit atau sudah dibayar.' };
    const berkas = lynJson_(t.data[TKT.BERKAS], {});
    if (!(berkas._bukti_bayar || []).length) return { success: false, message: 'Unggah bukti pembayaran terlebih dahulu.' };
    lg.bayar = { status: 'Menunggu verifikasi', buktiWaktu: nowStr_(), catatan: cat.slice(0, 300) };
    baru = LYN_ST_.VB; stafKe = LYN_ST_.VB; stafMasuk = true; riw = 'Bukti bayar ' + lynRp_(lg.total) + (cat ? ' - ' + cat : ''); info = 'Bukti pembayaran terkirim. Menunggu verifikasi petugas.';
  } else if (aksi === 'terima' || aksi === 'tolak') {
    if (!peran.bayar) throw new Error('AKSES_DITOLAK: Anda bukan verifikator pembayaran layanan ini.');
    if (st !== LYN_ST_.VB) return { success: false, message: 'Tiket tidak sedang menunggu verifikasi pembayaran.' };
    if (milik && !peran.admin) throw new Error('AKSES_DITOLAK: Anda tidak dapat memverifikasi pembayaran Anda sendiri.');
    if (milik && peran.admin && !cat) return { success: false, message: 'Memverifikasi pembayaran sendiri wajib disertai catatan alasan.' };
    if (aksi === 'tolak') {
      if (!cat) return { success: false, message: 'Isi alasan penolakan bukti bayar.' };
      const berkas = lynJson_(t.data[TKT.BERKAS], {});
      lg.buktiDitolak = (lg.buktiDitolak || []).concat(berkas._bukti_bayar || []).slice(-10);
      berkas._bukti_bayar = []; patch[TKT.BERKAS] = JSON.stringify(berkas);
      lg.bayar = { status: 'Ditolak', catatan: cat, oleh: user.email, waktu: nowStr_() };
      baru = LYN_ST_.MB; riw = 'Bukti bayar ditolak: ' + cat; info = 'Bukti bayar ditolak; pemohon diminta mengunggah ulang.';
      jdl = 'Bukti bayar ditolak: ' + nomor; isi = 'Bukti pembayaran Anda belum dapat diterima. Alasan: ' + cat + '. Unggah ulang bukti bayar sesuai tagihan ' + lynRp_(lg.total) + '.';
    } else {
      lg.bayar = { status: 'Terverifikasi', catatan: cat, oleh: user.email, waktu: nowStr_() };
      baru = lynTahapAwal_(kat);
      if (baru === LYN_ST_.SELESAI) lynMasukSelesai_(patch, lg, user);
      riw = 'Pembayaran ' + lynRp_(lg.total) + ' terverifikasi' + (cat ? ' - ' + cat : ''); info = 'Pembayaran terverifikasi. Status: ' + baru + '.';
      jdl = 'Pembayaran terverifikasi: ' + nomor; isi = 'Pembayaran ' + lynRp_(lg.total) + ' telah diverifikasi. Status: ' + baru + '.';
      if (baru === LYN_ST_.MV || baru === LYN_ST_.MP) stafKe = baru;
    }
  } else return { success: false, message: 'Tindakan tidak dikenal.' };
  patch[TKT.LEGAL] = JSON.stringify(lg); patch[TKT.STATUS] = baru; patch[TKT.CATATAN] = cat;
  lynTulisTiket_(t, patch);
  const nmAksi = { ongkir: 'Tetapkan ongkir', bukti: 'Kirim bukti bayar', terima: 'Verifikasi pembayaran: diterima', tolak: 'Verifikasi pembayaran: ditolak' }[aksi];
  lynRiwayat_(nomor, user.email, nmAksi, st, baru, riw);
  if (aksi !== 'bukti') lynNotifTandaiTiket_(nomor, ['masuk', 'tugas']);
  if (stafKe) { lynNotifStaf_(kat, stafKe, tk, stafMasuk, user.email); lynEmailStaf_(kat, stafKe, tk); }
  if (jdl) {
    lynNotifPemohon_(tk, jdl, isi, user.email);
    if (lynEmailCfg_().status) lynEmail_(tk.email, jdl, tk.nama, isi, 'Pantau progres di menu Tiket Saya.', null, { kategori: 'Legalisasi', detail: [['Nomor tiket', tk.nomor], ['Layanan', tk.layanan]] });
  } else if (aksi === 'bukti') lynNotifPemohon_(tk, 'Bukti bayar diterima: ' + nomor, 'Bukti pembayaran Anda sedang diperiksa petugas.', user.email);
  return { success: true, message: info, status: baru };
}

// ---------- legalisasi: pembaruan status pengambilan / pengiriman (setelah tiket Selesai) ----------
function layananLegalInfo_(user, nomor, p) {
  p = p || {};
  const t = lynTiketRaw_(nomor);
  if (!t) return { success: false, message: 'Tiket tidak ditemukan.' };
  const kr = lynKatRaw_(t.data[TKT.LID]), kat = kr ? lynKatObj_(kr.data, true) : null;
  if (!kat || kat.tipe !== 'legalisasi') return { success: false, message: 'Tiket ini bukan layanan legalisasi.' };
  if (!lynPeran_(user, kat).penerbit) throw new Error('AKSES_DITOLAK: Anda tidak berwenang memperbarui informasi legalisasi.');
  if (String(t.data[TKT.STATUS]) !== LYN_ST_.SELESAI) return { success: false, message: 'Informasi hanya dapat diperbarui setelah tiket Selesai (di-ACC).' };
  const lg = lynJson_(t.data[TKT.LEGAL], null);
  if (!lg) return { success: false, message: 'Data legalisasi tidak ditemukan.' };
  const daftar = lg.metode === 'kirim' ? LYN_SERAH_KIRIM_ : LYN_SERAH_AMBIL_, st = String(p.status || '');
  if (daftar.indexOf(st) === -1) return { success: false, message: 'Status tidak valid. Pilih: ' + daftar.join(', ') + '.' };
  const resi = String(p.resi || '').trim().slice(0, 100), cat = String(p.catatan || '').trim().slice(0, 300);
  lg.serah = { status: st, resi: resi, catatan: cat, waktu: nowStr_(), oleh: user.email };
  const patch = {}; patch[TKT.LEGAL] = JSON.stringify(lg);
  lynTulisTiket_(t, patch);
  lynRiwayat_(nomor, user.email, 'Info ' + (lg.metode === 'kirim' ? 'pengiriman' : 'pengambilan') + ' legalisasi', LYN_ST_.SELESAI, LYN_ST_.SELESAI, st + (resi ? ' (resi ' + resi + ')' : '') + (cat ? ' - ' + cat : ''));
  const tk = lynTiketObj_(t.data, false);
  const isi = 'Legalisasi "' + tk.layanan + '": ' + st + (resi ? '. No. resi: ' + resi : '') + (cat ? '. ' + cat : '') + (st === 'Siap diambil' && kat.legal.ambil.lokasi ? '. Ambil di ' + kat.legal.ambil.lokasi : '') + '.';
  lynNotifPemohon_(tk, 'Info legalisasi ' + nomor + ': ' + st, isi, user.email, 'terbit');
  const kirim = (p.kirimEmail === null || p.kirimEmail === undefined) ? lynEmailCfg_().status : !!p.kirimEmail;
  let surel = '';
  if (kirim) surel = lynEmail_(tk.email, 'Info legalisasi ' + nomor + ': ' + st, tk.nama, isi, '', null, { kategori: 'Legalisasi', detail: [['Nomor tiket', nomor], ['Layanan', tk.layanan], ['Status', st]] }) ? ' Email terkirim ke pemohon.' : ' (Email gagal terkirim.)';
  return { success: true, message: 'Informasi diperbarui: ' + st + '.' + surel, serah: lg.serah };
}

// ---------- penerbitan surat ----------
function lynNilaiTemplate_(t, kat, nomorSurat, tglSurat) {
  const d = lynJson_(t.data[TKT.DATA], {}), v = {};
  const tgl = parseDateLoose_(tglSurat) || new Date();
  v.nomor_surat = nomorSurat; v.tanggal_surat = formatTanggalIndonesia_(tgl); v.tanggal_hijriyah = hijriDariTanggal_(tgl);
  v.nama_pemohon = String(t.data[TKT.NAMA]); v.email_pemohon = emailTampil_(String(t.data[TKT.EMAIL])); v.jenis_pemohon = String(t.data[TKT.JENIS]);
  v.nomor_tiket = String(t.data[TKT.NOMOR]); v.nama_layanan = kat.nama; v.tanggal_pengajuan = formatTanggalIndonesia_(parseDateLoose_(lynStr_(t.data[TKT.DIBUAT])));
  kat.syarat.forEach(function (f) {
    if (f.tipe === 'file') return;
    if (f.tipe === 'tabel') { v[f.key] = (d[f.key] || []).map(function (r, i) { return (i + 1) + '. ' + f.kolom.map(function (c) { return lynFmtNilai_(c, r[c.key]); }).filter(function (x) { return x; }).join(', '); }).join('\n'); return; }
    let s = d[f.key] === undefined ? '' : String(d[f.key]);
    if (f.tipe === 'date' && s) { v[f.key + '_hijriyah'] = hijriDariTanggal_(s); s = formatTanggalIndonesia_(parseDateLoose_(s)); }
    else if (f.tipe === 'time' && s) s = s.replace(':', '.');
    else if (f.tipe === 'timerange' && s) s = s.split('-').map(function (x) { return x.replace(':', '.'); }).join(' – ');
    else if (f.tipe === 'datetime' && s) { const p = s.split('T'); v[f.key + '_hijriyah'] = hijriDariTanggal_(p[0]); s = formatTanggalIndonesia_(parseDateLoose_(p[0])) + ', pukul ' + String(p[1] || '').replace(':', '.'); }
    if (f.tipe === 'time' || f.tipe === 'timerange' || f.tipe === 'datetime') { const z = lynZona_(f); v[f.key + '_zona'] = z; if (s && z) s += ' ' + z; }
    if (f.tipe === 'pilihsheet' && f.banyak) {
      const it = s ? s.split('\n').filter(function (x) { return x; }) : [];
      v[f.key + '_jumlah'] = String(it.length);
      v[f.key + '_koma'] = it.length > 1 ? it.slice(0, -1).join(', ') + ' dan ' + it[it.length - 1] : (it[0] || '');
      s = it.length > 1 ? it.map(function (x, i) { return (i + 1) + '. ' + x; }).join('\n') : (it[0] || '');
    }
    v[f.key] = s;
  });
  return v;
}
function lynIsiDokumen_(doc, t, kat, nomorSurat, tglSurat, ttdBlob, pejabat) {
  const bagian = bagianDokumen_(doc), d = lynJson_(t.data[TKT.DATA], {});
  // 1) baris tabel berulang  {{key.kolom}} dan {{no}}
  kat.syarat.filter(function (f) { return f.tipe === 'tabel'; }).forEach(function (f) {
    const awal = '{{' + f.key + '.';
    bagian[0].getTables().forEach(function (tbl) {
      for (let r = 0; r < tbl.getNumRows(); r++) {
        const row = tbl.getRow(r);
        if (row.getText().toLowerCase().indexOf(awal) === -1) continue;
        const rows = (d[f.key] || []).length ? d[f.key] : [{}];
        rows.forEach(function (item, i) {
          const salin = row.copy();
          safeReplaceText_(salin, '(?i)\\{\\{\\s*no\\s*\\}\\}', String(i + 1));
          f.kolom.forEach(function (c) {
            let s = item[c.key] === undefined ? '-' : lynFmtNilai_(c, item[c.key]);
            safeReplaceText_(salin, '(?i)\\{\\{\\s*' + f.key + '\\.' + c.key + '\\s*\\}\\}', s || '-');
          });
          tbl.insertTableRow(r + i, salin);
        });
        tbl.removeRow(r + rows.length);
        break;
      }
    });
  });
  // 2) placeholder biasa
  const v = lynNilaiTemplate_(t, kat, nomorSurat, tglSurat);
  if (pejabat) { v.pejabat_nama = pejabat.nama; v.pejabat_jabatan = pejabat.jabatan; v.pejabat_nik = pejabat.nik; }
  Object.keys(v).forEach(function (k) {
    bagian.forEach(function (b) { safeReplaceText_(b, '(?i)\\{\\{\\s*' + k.replace(/[^a-z0-9_]/gi, '') + '\\s*\\}\\}', v[k]); });
  });
  // 3) tanda tangan
  terapkanTtdST_(bagian, ttdBlob || null);
}
function lynPecahPejabat_(s) { const a = String(s || '').split('|'); return { nama: (a[0] || '').trim(), nik: (a[1] || '').trim(), jabatan: (a[2] || '').trim() }; }
function lynEksporWord_(docId) {   // Google Docs -> .docx (butuh izin request eksternal; bila ditolak pemanggil jatuh ke PDF)
  const res = UrlFetchApp.fetch('https://docs.google.com/document/d/' + docId + '/export?format=docx', { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw new Error('Ekspor Word gagal (HTTP ' + res.getResponseCode() + ').');
  const by = res.getContent();
  if (!by || by.length < 200 || !bytesCocok_(by, [0x50, 0x4B])) throw new Error('Hasil ekspor Word tidak valid.');
  return Utilities.newBlob(by, LYN_MIME_DOCX_, 'surat.docx');
}
function lynBuatSurat_(t, kat, nomorSurat, tglSurat, denganTtd, pj, tipe) {   // -> {docId, fileId, tipe, catatan}
  if (!kat.template) throw new Error('Template Google Docs untuk layanan ini belum diatur. Buka Kelola Layanan > Template.');
  let sumber; try { sumber = DriveApp.getFileById(kat.template); } catch (e) { throw new Error('Template tidak dapat dibuka. Periksa ID template di Kelola Layanan.'); }
  const folder = lynFolderTiket_(t), nomor = String(t.data[TKT.NOMOR]);
  const nama = lynNamaDasar_(nomorSurat, tglSurat, kat.nama, t.data[TKT.NAMA]) + (denganTtd ? '' : ' (draft)');
  const salinan = sumber.makeCopy(nama, folder);
  const doc = DocumentApp.openById(salinan.getId());
  let blob = null;
  if (denganTtd) { if (!pj || !pj.nama) throw new Error('Pejabat penandatangan belum dipilih.'); blob = ttdBlobPejabat_(pj.nama, pj.nik); }
  lynIsiDokumen_(doc, t, kat, nomorSurat, tglSurat, blob, pj || {});
  doc.saveAndClose();
  let fileObj = null, tipeAkhir = 'pdf', catatan = '';
  if (tipe === 'word') {
    try { fileObj = folder.createFile(lynEksporWord_(salinan.getId()).setName(nama + '.docx')); tipeAkhir = 'word'; }
    catch (e) { logError_('lynEksporWord', e); catatan = ' (Konversi Word tidak berhasil, surat dibuat sebagai PDF.)'; }
  }
  if (!fileObj) fileObj = folder.createFile(salinan.getAs('application/pdf').setName(nama + '.pdf'));
  return { docId: salinan.getId(), docUrl: lynUrl_(salinan), fileId: fileObj.getId(), fileUrl: lynUrl_(fileObj), namaFile: nama + (tipeAkhir === 'word' ? '.docx' : '.pdf'), tipe: tipeAkhir, catatan: catatan };
}
function lynNamaBerkasFinal_(nomor, tipe) { return 'Surat-' + nomor + (tipe === 'word' ? '.docx' : '.pdf'); }
function lynLampiran_(fileId, nomor, tipe, namaFile) { const b = DriveApp.getFileById(fileId).getBlob(); return b.setName(namaFile || lynNamaBerkasFinal_(nomor, tipe)); }
function lynSelesai_(user, t, kat, fileId, nomorSurat, tglSurat, ket, opsi) {
  opsi = opsi || {};
  const tk = lynTiketObj_(t.data, false), lama = String(t.data[TKT.STATUS]), tipe = opsi.tipe === 'word' ? 'word' : 'pdf';
  const patch = {}; patch[TKT.STATUS] = LYN_ST_.SELESAI; patch[TKT.FINAL] = fileId; patch[TKT.NOMOR_SURAT] = nomorSurat; patch[TKT.TGL_SURAT] = tglSurat;
  patch[TKT.SELESAI] = nowStr_(); patch[TKT.CATATAN] = ket || ''; patch[TKT.TIPE] = tipe; patch[TKT.PENERBIT] = user.email;
  if (opsi.pejabatStr) patch[TKT.PEJABAT_TTD] = opsi.pejabatStr;
  if (opsi.docUrl) patch[TKT.LINK_DOCS] = opsi.docUrl;
  if (opsi.fileUrl) patch[TKT.LINK_FINAL] = opsi.fileUrl;
  if (opsi.namaFile) patch[TKT.NAMA_FILE] = opsi.namaFile;
  lynTulisTiket_(t, patch);
  lynRiwayat_(tk.nomor, user.email, 'Terbit', lama, LYN_ST_.SELESAI, 'No. surat ' + nomorSurat + ' (' + LYN_TIPE_DOK_[tipe] + ')' + (ket ? ' - ' + ket : ''));
  lynNotifTandaiTiket_(tk.nomor, ['masuk', 'tugas']);
  const reg = lynCatatRegister_(user, t, kat, nomorSurat, tglSurat);
  lynNotifPemohon_(tk, 'Surat Anda telah terbit: ' + tk.nomor, 'Surat "' + tk.layanan + '" nomor ' + nomorSurat + ' sudah terbit. Unduh di menu Tiket Saya.', user.email, 'terbit');
  const kirim = (opsi.kirimEmail === null || opsi.kirimEmail === undefined) ? lynEmailCfg_().terbit : !!opsi.kirimEmail;
  let terkirim = false;
  if (kirim) {
    try { terkirim = lynEmail_(tk.email, 'Surat Anda telah terbit: ' + tk.nomor, tk.nama, 'Surat "' + tk.layanan + '" nomor ' + nomorSurat + ' telah terbit. Berkas final terlampir pada email ini dan dapat diunduh di menu Tiket Saya.', '', lynLampiran_(fileId, tk.nomor, tipe, opsi.namaFile), { kategori: 'Layanan Surat', lencana: { teks: 'Selesai', tipe: 'ok' }, detail: [['Nomor surat', nomorSurat], ['Layanan', tk.layanan], ['Nomor tiket', tk.nomor]] }); } catch (e) { logError_('lynSelesai', e); }
    if (terkirim) { const p2 = {}; p2[TKT.EMAIL_FINAL] = nowStr_() + ' -> ' + tk.email; lynTulisTiket_(t, p2); lynRiwayat_(tk.nomor, 'sistem', 'Email dokumen final terkirim', '', '', tk.email); }
  }
  return { success: true, message: 'Surat terbit. Tiket selesai.' + (reg ? ' Nomor dicatat di register Nomor Surat.' : '') + (kirim ? (terkirim ? ' Berkas dikirim ke ' + tk.email + '.' : ' (Email gagal terkirim; gunakan tombol Kirim email nanti. Pemohon tetap dapat mengunduh dari Tiket Saya.)') : ' Pemohon diberi notifikasi di aplikasi (email tidak dikirim).') + (opsi.catatanTipe || ''), status: LYN_ST_.SELESAI };
}
function lynCariPejabat_(nama) {   // nama -> {nama,nik,jabatan,adaTtd} dari daftar resmi, atau null
  const n = String(nama || '').trim().toLowerCase();
  if (!n) return null;
  const hit = getDaftarPejabat_().filter(function (x) { return String(x.nama).trim().toLowerCase() === n; })[0];
  return hit ? { nama: hit.nama, nik: hit.nik, jabatan: hit.jabatan, adaTtd: !!hit.adaTtd } : null;
}
function layananTerbitkan_(user, nomor, p) {
  p = p || {};
  const t = lynTiketRaw_(nomor);
  if (!t) return { success: false, message: 'Tiket tidak ditemukan.' };
  const kr = lynKatRaw_(t.data[TKT.LID]);
  if (!kr) return { success: false, message: 'Layanan tidak ditemukan.' };
  const kat = lynKatObj_(kr.data, true), peran = lynPeran_(user, kat);
  if (!peran.penerbit) throw new Error('AKSES_DITOLAK: Anda tidak berwenang menerbitkan surat.');
  if (p.mode === 'ganti') return lynGantiFinal_(user, t, kat, p);
  if (String(t.data[TKT.STATUS]) !== LYN_ST_.MT) return { success: false, message: 'Tiket belum berstatus Menunggu Penerbitan.' };
  const nomorSurat = String(p.nomorSurat || '').trim().slice(0, 100);
  if (!nomorSurat) return { success: false, message: 'Nomor surat wajib diisi.' };
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(p.tglSurat || '')) || !parseDateLoose_(p.tglSurat)) return { success: false, message: 'Tanggal surat wajib diisi dengan benar.' };
  const tgl = p.tglSurat;
  const tipe = String(p.tipe || 'pdf') === 'word' ? 'word' : 'pdf';
  let pj = null;
  if (String(p.pejabat || '').trim()) { pj = lynCariPejabat_(String(p.pejabat).split('|')[0]); if (!pj) return { success: false, message: 'Pejabat penandatangan tidak ditemukan di Data Pejabat.' }; }
  else if (p.mode !== 'unggah') return { success: false, message: 'Pilih pejabat penandatangan.' };
  const pejabatStr = pj ? pj.nama + '|' + pj.nik + '|' + pj.jabatan : '';
  if (p.mode !== 'draft' && !p.abaikanDuplikat) {
    const dup = lynCekNomor_(nomorSurat, nomor);
    if (dup) return { success: false, duplikat: true, message: 'Nomor "' + nomorSurat + '" sudah dipakai (' + dup + ').' };
  }
  if (p.mode === 'draft') {
    const r = lynBuatSurat_(t, kat, nomorSurat, tgl, false, pj, tipe);
    const patch = {}; const d = { doc: r.docId, nama: r.namaFile, url: r.fileUrl }; d[r.tipe === 'word' ? 'word' : 'pdf'] = r.fileId;
    patch[TKT.LINK_DRAFT] = r.fileUrl; patch[TKT.LINK_DOCS] = r.docUrl;
    patch[TKT.DRAFT] = JSON.stringify(d); patch[TKT.NOMOR_SURAT] = nomorSurat; patch[TKT.TGL_SURAT] = tgl; patch[TKT.PEJABAT_TTD] = pejabatStr; patch[TKT.TIPE] = r.tipe;
    lynTulisTiket_(t, patch);
    lynRiwayat_(nomor, user.email, 'Buat draft surat', LYN_ST_.MT, LYN_ST_.MT, 'No. ' + nomorSurat + ', ' + LYN_TIPE_DOK_[r.tipe] + ', pejabat ' + pj.nama);
    return { success: true, message: 'Draft surat (' + LYN_TIPE_DOK_[r.tipe] + ') dibuat. Unduh, tandatangani, lalu unggah berkas final.' + r.catatan };
  }
  if (p.mode === 'otomatis') {
    if (!kat.ttdOtomatis) return { success: false, message: 'TTD otomatis tidak diaktifkan untuk layanan ini.' };
    const r = lynBuatSurat_(t, kat, nomorSurat, tgl, true, pj, tipe);
    return lynSelesai_(user, t, kat, r.fileId, nomorSurat, tgl, 'TTD otomatis', { tipe: r.tipe, pejabatStr: pejabatStr, kirimEmail: p.kirimEmail, catatanTipe: r.catatan, docUrl: r.docUrl, fileUrl: r.fileUrl, namaFile: r.namaFile });
  }
  if (p.mode === 'unggah') {
    const bytes = Utilities.base64Decode(String(p.b64 || ''));
    if (!bytes.length || !bytesCocok_(bytes, [0x25, 0x50, 0x44, 0x46])) return { success: false, message: 'Berkas final harus berupa PDF yang valid.' };
    if (bytes.length > 9 * 1024 * 1024) return { success: false, message: 'Ukuran PDF maksimal 9 MB.' };
    const nmFinal = lynNamaDasar_(nomorSurat, tgl, kat.nama, t.data[TKT.NAMA]) + '.pdf';
    const f = lynFolderTiket_(t).createFile(Utilities.newBlob(bytes, 'application/pdf', nmFinal));
    return lynSelesai_(user, t, kat, f.getId(), nomorSurat, tgl, 'Diunggah manual', { tipe: 'pdf', pejabatStr: pejabatStr, kirimEmail: p.kirimEmail, fileUrl: lynUrl_(f), namaFile: nmFinal });
  }
  return { success: false, message: 'Mode penerbitan tidak dikenal.' };
}


// ---------- penerbitan: cek duplikat, catat ke register Nomor Surat, ganti berkas final ----------
function lynCekNomor_(nomorSurat, kecualiTiket) {   // -> teks sumber bila nomor sudah dipakai, '' bila bebas
  const kunci = nsNorm_(nomorSurat);
  if (!kunci) return '';
  const rs = getSheetOrNull_(NS_SHEET_);
  if (rs && rs.getLastRow() > 1) {
    const d = rs.getDataRange().getValues();
    for (let i = 1; i < d.length; i++) {
      if (String(d[i][COL.NS.STATUS]) === 'Batal') continue;
      if (nsNorm_(d[i][COL.NS.NOMOR]) !== kunci) continue;
      if (String(d[i][COL.NS.KET] || '').indexOf('Tiket ' + kecualiTiket) !== -1) continue;   // dicatat oleh tiket ini sendiri
      return 'register Nomor Surat: ' + String(d[i][COL.NS.TUJUAN] || d[i][COL.NS.ID]);
    }
  }
  const ts = getSheetOrNull_(LYN_TKT_);
  if (ts && ts.getLastRow() > 1) {
    const d = ts.getRange(2, 1, ts.getLastRow() - 1, LYN_TKT_HDR_.length).getValues();
    for (let i = 0; i < d.length; i++) {
      if (String(d[i][TKT.NOMOR]) === String(kecualiTiket)) continue;
      if (String(d[i][TKT.STATUS]) !== LYN_ST_.SELESAI) continue;
      if (nsNorm_(d[i][TKT.NOMOR_SURAT]) === kunci) return 'tiket ' + d[i][TKT.NOMOR];
    }
  }
  return '';
}
function lynCatatRegister_(user, t, kat, nomorSurat, tgl) {   // true bila tercatat
  try {
    const r = simpanNomorSurat_({ jenis: 'Umum', nomor: nomorSurat, tanggal: tgl, tujuan: (kat.nama + ' - ' + t.data[TKT.NAMA]).slice(0, 200),
      keterangan: 'Layanan Surat. Tiket ' + t.data[TKT.NOMOR], peminta: String(t.data[TKT.NAMA]).slice(0, 100), kegJenis: 'Lainnya', abaikanDuplikat: true, abaikanPeringatan: true }, user);
    if (!r || !r.success) return false;
    const sh = getSheetOrNull_(NS_SHEET_), row = findRowById_(sh, r.id, 1, false);
    if (row > 0) sh.getRange(row, COL.NS.STATUS + 1).setValue('Terpakai');
    lynRiwayat_(t.data[TKT.NOMOR], 'sistem', 'Catat register Nomor Surat', '', '', r.id);
    return true;
  } catch (e) { logError_('lynCatatRegister', e); return false; }
}
function lynGantiFinal_(user, t, kat, p) {
  if (String(t.data[TKT.STATUS]) !== LYN_ST_.SELESAI) return { success: false, message: 'Penggantian hanya untuk tiket yang sudah Selesai.' };
  const alasan = String(p.catatan || '').trim().slice(0, 500);
  if (!alasan) return { success: false, message: 'Alasan penggantian wajib diisi.' };
  const bytes = Utilities.base64Decode(String(p.b64 || ''));
  if (!bytes.length || !bytesCocok_(bytes, [0x25, 0x50, 0x44, 0x46])) return { success: false, message: 'Berkas final harus berupa PDF yang valid.' };
  if (bytes.length > 9 * 1024 * 1024) return { success: false, message: 'Ukuran PDF maksimal 9 MB.' };
  const nomor = String(t.data[TKT.NOMOR]), lama = String(t.data[TKT.FINAL] || '');
  if (lama) { try { const fl = DriveApp.getFileById(lama); fl.setName(String(fl.getName()).replace(/(\.[A-Za-z0-9]+)?$/, ' (diganti ' + nowStr_().slice(0, 10) + ')$1')); } catch (e) {} }   // berkas lama ditandai agar tidak tertukar
  const nmBaru = lynNamaDasar_(t.data[TKT.NOMOR_SURAT], lynStr_(t.data[TKT.TGL_SURAT]).slice(0, 10), t.data[TKT.LAYANAN], t.data[TKT.NAMA]) + '.pdf';
  const f = lynFolderTiket_(t).createFile(Utilities.newBlob(bytes, 'application/pdf', nmBaru));
  const patch = {}; patch[TKT.FINAL] = f.getId(); patch[TKT.TIPE] = 'pdf'; patch[TKT.NAMA_FILE] = nmBaru; patch[TKT.LINK_FINAL] = lynUrl_(f);
  lynTulisTiket_(t, patch);
  lynRiwayat_(nomor, user.email, 'Ganti surat final', LYN_ST_.SELESAI, LYN_ST_.SELESAI, alasan + (lama ? ' (berkas lama tetap tersimpan di folder tiket)' : ''));
  const tk = lynTiketObj_(t.data, false);
  lynNotifPemohon_(tk, 'Surat direvisi: ' + nomor, 'Surat "' + tk.layanan + '" nomor ' + tk.nomorSurat + ' diperbarui. Alasan: ' + alasan + '. Gunakan berkas terbaru di Tiket Saya.', user.email, 'terbit');
  const kirim = (p.kirimEmail === null || p.kirimEmail === undefined) ? lynEmailCfg_().terbit : !!p.kirimEmail;
  let ok = false;
  if (kirim) {
    ok = lynEmail_(tk.email, 'Surat direvisi: ' + nomor, tk.nama, 'Surat "' + tk.layanan + '" nomor ' + tk.nomorSurat + ' telah diperbarui. Berkas terbaru terlampir; gunakan berkas ini dan abaikan versi sebelumnya.', 'Alasan: ' + alasan, f.getBlob().setName(nmBaru), { kategori: 'Layanan Surat', lencana: { teks: 'Revisi', tipe: 'warn' }, peringatan: 'Gunakan berkas terbaru dan abaikan versi sebelumnya.', detail: [['Nomor surat', tk.nomorSurat], ['Layanan', tk.layanan]] });
    if (ok) { const p2 = {}; p2[TKT.EMAIL_FINAL] = nowStr_() + ' -> ' + tk.email; lynTulisTiket_(t, p2); }
  }
  return { success: true, message: 'Surat final diganti.' + (kirim ? (ok ? ' Berkas terbaru dikirim ke pemohon.' : ' (Email gagal terkirim.)') : ' Pemohon diberi notifikasi di aplikasi.') };
}

// ---------- laporan & ringkasan ----------
function lynHari_(a, b) {
  const x = parseDateLoose_(lynStr_(a)), y = parseDateLoose_(lynStr_(b));
  return x && y ? Math.max(0, (y.getTime() - x.getTime()) / 86400000) : null;
}
function lynPetaKatalog_() {
  const sh = lynSheet_(LYN_KAT_, LYN_KAT_HDR_), m = {};
  if (sh.getLastRow() >= 2) sh.getRange(2, 1, sh.getLastRow() - 1, LYN_KAT_HDR_.length).getValues().forEach(function (r) { if (String(r[0]).trim()) m[String(r[0])] = lynKatObj_(r, false); });
  return m;
}
function lynLaporanData_(f) {
  f = f || {};
  const dari = /^\d{4}-\d{2}-\d{2}$/.test(String(f.dari || '')) ? f.dari : '', sampai = /^\d{4}-\d{2}-\d{2}$/.test(String(f.sampai || '')) ? f.sampai : '';
  const sh = lynSheet_(LYN_TKT_, LYN_TKT_HDR_), kat = lynPetaKatalog_(), now = nowStr_();
  const rows = sh.getLastRow() < 2 ? [] : sh.getRange(2, 1, sh.getLastRow() - 1, LYN_TKT_HDR_.length).getValues();
  const out = { success: true, total: 0, status: {}, jenis: {}, layanan: {}, bulan: {}, rows: [], telat: 0, pendapatan: 0, nLegalisasi: 0 };
  let jmlHari = 0, nHari = 0, slaOk = 0, slaTot = 0;
  rows.forEach(function (r) {
    const nomor = String(r[TKT.NOMOR]).trim();
    if (!nomor) return;
    const dibuat = lynStr_(r[TKT.DIBUAT]), tg = dibuat.slice(0, 10), st = String(r[TKT.STATUS]);
    if (dari && tg < dari) return;
    if (sampai && tg > sampai) return;
    if (f.layananId && String(r[TKT.LID]) !== String(f.layananId)) return;
    if (f.status && st !== f.status) return;
    out.total++;
    out.status[st] = (out.status[st] || 0) + 1;
    let biaya = '';
    if (kat[String(r[TKT.LID])] && kat[String(r[TKT.LID])].tipe === 'legalisasi') { const lg = lynJson_(r[TKT.LEGAL], null); out.nLegalisasi++; if (lg) { biaya = (lg.subtotal || 0) + (lg.ongkir || 0); if (st === LYN_ST_.SELESAI) out.pendapatan += biaya; } }
    const jn = String(r[TKT.JENIS] || '-') || '-'; out.jenis[jn] = (out.jenis[jn] || 0) + 1;
    const lid = String(r[TKT.LID]), k = kat[lid] || { nama: String(r[TKT.LAYANAN]), sla: 0 };
    const L = out.layanan[lid] || (out.layanan[lid] = { id: lid, nama: k.nama || String(r[TKT.LAYANAN]), total: 0, selesai: 0, aktif: 0, jmlHari: 0, nHari: 0, sla: k.sla || 0, slaOk: 0, slaTot: 0 });
    L.total++;
    const bln = tg.slice(0, 7), B = out.bulan[bln] || (out.bulan[bln] = { bln: bln, total: 0, selesai: 0 }); B.total++;
    let hari = null;
    if (st === LYN_ST_.SELESAI) {
      L.selesai++; B.selesai++;
      hari = lynHari_(dibuat, r[TKT.SELESAI]);
      if (hari !== null) { L.jmlHari += hari; L.nHari++; jmlHari += hari; nHari++; if (L.sla > 0) { L.slaTot++; slaTot++; if (hari <= L.sla) { L.slaOk++; slaOk++; } } }
    } else if (lyAktif_(st)) {
      L.aktif++;
      if (st !== LYN_ST_.DRAF && L.sla > 0) { const u = lynHari_(dibuat, now); if (u !== null && u > L.sla) out.telat++; }
    }
    if (out.rows.length < 2000) out.rows.push({ nomor: nomor, layanan: String(r[TKT.LAYANAN]), nama: String(r[TKT.NAMA]), email: String(r[TKT.EMAIL]), jenis: String(r[TKT.JENIS] || ''), status: st,
      dibuat: dibuat, selesai: lynStr_(r[TKT.SELESAI]), nomorSurat: String(r[TKT.NOMOR_SURAT] || ''), hari: hari === null ? '' : Math.round(hari * 10) / 10, biaya: biaya });
  });
  out.avgHari = nHari ? Math.round(jmlHari / nHari * 10) / 10 : null;
  out.slaPersen = slaTot ? Math.round(slaOk * 100 / slaTot) : null;
  out.layanan = Object.keys(out.layanan).map(function (k) { const L = out.layanan[k]; L.avgHari = L.nHari ? Math.round(L.jmlHari / L.nHari * 10) / 10 : null; L.slaPersen = L.slaTot ? Math.round(L.slaOk * 100 / L.slaTot) : null; delete L.jmlHari; return L; })
    .sort(function (a, b) { return b.total - a.total; });
  out.bulan = Object.keys(out.bulan).sort().map(function (k) { return out.bulan[k]; });
  return out;
}
function lyAktif_(st) { return [LYN_ST_.SELESAI, LYN_ST_.TOLAK, LYN_ST_.BATAL].indexOf(st) === -1; }
function layananLaporan_(f) { return lynLaporanData_(f); }
function layananRingkasan_(user) {
  const tgl = new Date(); tgl.setDate(tgl.getDate() - 30);
  const dari = Utilities.formatDate(tgl, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const semua = lynLaporanData_({}), b30 = lynLaporanData_({ dari: dari });
  const ant = hasMenu_(user, LYN_MENU_STAF_) ? layananAntrean_(user, 'surat').tiket : [], antL = hasMenu_(user, LYN_MENU_LSTAF_) ? layananAntrean_(user, 'legalisasi').tiket : [];
  return { success: true, mv: semua.status[LYN_ST_.MV] || 0, mp: semua.status[LYN_ST_.MP] || 0, mt: semua.status[LYN_ST_.MT] || 0, pb: semua.status[LYN_ST_.PERBAIKAN] || 0,
    mo: semua.status[LYN_ST_.MO] || 0, mb: semua.status[LYN_ST_.MB] || 0, vb: semua.status[LYN_ST_.VB] || 0,
    sayaL: antL.filter(function (x) { return x.tahap; }).length, masukBaruL: antL.filter(function (x) { return x.baru; }).length,
    telat: semua.telat, saya: ant.filter(function (x) { return x.tahap; }).length, masukBaru: ant.filter(function (x) { return x.baru; }).length, baru30: b30.total, selesai30: b30.status[LYN_ST_.SELESAI] || 0, avgHari30: b30.avgHari, slaPersen30: b30.slaPersen,
    top: b30.layanan.slice(0, 5).map(function (l) { return { nama: l.nama, total: l.total }; }) };
}
function layananCekNomor_(nomorSurat, nomorTiket) { const d = lynCekNomor_(nomorSurat, nomorTiket || ''); return { success: true, duplikat: !!d, sumber: d }; }

// ---------- API: antrean staf ----------
function layananAntrean_(user, tipe) {
  const tipeIni = tipe === 'legalisasi' ? 'legalisasi' : 'surat';
  const sh = lynSheet_(LYN_TKT_, LYN_TKT_HDR_);
  const rows = sh.getLastRow() < 2 ? [] : sh.getRange(2, 1, sh.getLastRow() - 1, LYN_TKT_HDR_.length).getValues();
  const katSh = lynSheet_(LYN_KAT_, LYN_KAT_HDR_), katMap = {};
  if (katSh.getLastRow() >= 2) katSh.getRange(2, 1, katSh.getLastRow() - 1, LYN_KAT_HDR_.length).getValues().forEach(function (r) { katMap[String(r[0])] = lynKatObj_(r, true); });
  const out = [], baruSet = {}, me = String(user.email).toLowerCase();
  const nsh = getSheetOrNull_(LYN_NTF_);
  if (nsh && nsh.getLastRow() > 1) nsh.getRange(2, 1, nsh.getLastRow() - 1, LYN_NTF_HDR_.length).getValues().forEach(function (r) {
    if (String(r[NTF.BACA]) !== 'Y' && String(r[NTF.TIPE]) === 'masuk' && String(r[NTF.EMAIL]).toLowerCase() === me) baruSet[String(r[NTF.TIKET])] = 1;
  });
  rows.forEach(function (r) {
    if (!String(r[TKT.NOMOR]).trim()) return;
    const tk = lynTiketObj_(r, false), kat = katMap[tk.layananId];
    if ((kat ? kat.tipe : 'surat') !== tipeIni) return;
    tk.baru = !!baruSet[tk.nomor];
    const p = kat ? lynPeran_(user, kat) : { admin: isAdm_(user.role), verifikator: isAdm_(user.role), penyetuju: isAdm_(user.role), penerbit: isAdm_(user.role), ongkir: isAdm_(user.role), bayar: isAdm_(user.role) };
    tk.tahap = tk.status === LYN_ST_.MV ? (p.verifikator ? 'verifikasi' : '') : tk.status === LYN_ST_.MP ? (p.penyetuju ? 'persetujuan' : '') : tk.status === LYN_ST_.MT ? (p.penerbit ? 'penerbitan' : '')
      : tk.status === LYN_ST_.MO ? (p.ongkir ? 'ongkir' : '') : tk.status === LYN_ST_.VB ? (p.bayar ? 'pembayaran' : '') : '';
    tk.sla = kat ? kat.sla : 0; tk.tipeLayanan = kat ? kat.tipe : 'surat';
    tk.bisaKirim = tk.status === LYN_ST_.SELESAI && tk.adaFinal && !!p.penerbit;
    out.push(tk);
  });
  out.sort(function (a, b) { return a.diperbarui < b.diperbarui ? 1 : -1; });
  return { success: true, tiket: out.slice(0, 800) };
}
function layananDaftarPemohon_() {
  const sh = getSheetOrNull_('Users');
  if (!sh || sh.getLastRow() < 2) return { success: true, daftar: [] };
  const daftar = sh.getDataRange().getValues().slice(1).filter(function (r) { return String(r[COL.USERS.STATUS] || 'Aktif').trim() === 'Aktif' && String(r[COL.USERS.EMAIL] || '').indexOf('@') > 0; })
    .map(function (r) { return { email: String(r[COL.USERS.EMAIL]).trim(), nama: String(r[COL.USERS.NAMA] || '') }; });
  return { success: true, daftar: daftar };
}

// ---------- API: kelola katalog ----------
function layananKatalogAdmin_(tipe) {
  const sh = lynSheet_(LYN_KAT_, LYN_KAT_HDR_);
  const rows = sh.getLastRow() < 2 ? [] : sh.getRange(2, 1, sh.getLastRow() - 1, LYN_KAT_HDR_.length).getValues();
  const list = rows.filter(function (r) { return String(r[KAT.ID]).trim(); }).map(function (r) { return lynKatObj_(r, true); })
    .filter(function (k) { return !tipe || (tipe === 'legalisasi' ? k.tipe === 'legalisasi' : k.tipe !== 'legalisasi'); }).sort(function (a, b) { return a.urutan - b.urutan; });
  const pj = getSheetOrNull_('Pejabat'), pejabat = [];
  if (pj && pj.getLastRow() >= 2) pj.getDataRange().getValues().slice(1).forEach(function (r) {
    if (String(r[COL.PEJABAT.NAMA] || '').trim()) pejabat.push({ nama: String(r[COL.PEJABAT.NAMA]).trim(), nik: String(r[COL.PEJABAT.NIK] || '').trim(), jabatan: String(r[COL.PEJABAT.JABATAN] || '').trim(), adaTtd: !!String(r[COL.PEJABAT.TTD] || '').trim() });
  });
  return { success: true, katalog: list, pejabat: pejabat };
}
function layananSimpanKatalog_(user, k) {
  k = k || {};
  const nama = String(k.nama || '').trim().slice(0, 120);
  if (!nama) return { success: false, message: 'Nama layanan wajib diisi.' };
  const jenis = (Array.isArray(k.pemohon) ? k.pemohon : String(k.pemohon || '').split(',')).map(function (s) { return String(s).trim(); }).filter(function (s) { return LYN_JENIS_.indexOf(s) !== -1; });
  const sh = lynSheet_(LYN_KAT_, LYN_KAT_HDR_);
  let id = String(k.id || '').trim(), row = -1;
  if (id) row = findRowById_(sh, id, 1, true);
  if (row < 0) {
    id = (nama.toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '').slice(0, 30) || 'layanan') + '-' + Utilities.getUuid().slice(0, 4);
  }
  const emails = function (s) { return String(s || '').split(/[,\s;]+/).map(function (x) { return x.trim().toLowerCase(); }).filter(function (x) { return x.indexOf('@') > 0; }).join(','); };
  const urut = Number(k.urutan) || (row > 0 ? Number(sh.getRange(row, KAT.URUT + 1).getValue()) : sh.getLastRow());
  let tpl = String(k.template || '').trim();
  const m = tpl.match(/\/d\/([a-zA-Z0-9_-]{20,})/); if (m) tpl = m[1];
  const baris = [id, nama, String(k.deskripsi || '').slice(0, 400), String(k.ikon || 'bi-envelope-paper').replace(/[^a-z0-9-]/gi, '').slice(0, 40), lynYa_(k.aktif) ? 'Y' : 'N', jenis.join(','),
    JSON.stringify(lynBersihkanSyarat_(k.syarat)), lynYa_(k.verifikasiPerlu) ? 'Y' : 'N', emails(k.verifikator), lynYa_(k.persetujuanPerlu) ? 'Y' : 'N', emails(k.penyetuju), tpl,
    lynYa_(k.ttdOtomatis) ? 'Y' : 'N', String(k.pejabat || '').slice(0, 200), Math.max(0, Number(k.sla) || 0), urut, nowStr_(),
    k.pernyataan === false || String(k.pernyataan).toLowerCase() === 'false' || k.pernyataan === 'N' ? 'N' : 'Y', String(k.pernyataanTeksKustom || '').trim().slice(0, 800)];
  const tipeLama = row > 0 ? String(sh.getRange(row, KAT.TIPE + 1).getValue() || '').trim().toLowerCase() : '';
  const tipe = (row > 0 ? tipeLama : String(k.tipe || '').toLowerCase()) === 'legalisasi' ? 'legalisasi' : 'surat';   // tipe ditetapkan saat dibuat
  let legalJson = '';
  if (tipe === 'legalisasi') {
    const lg = lynBersihkanLegal_(k.legal);
    if (!lg.dokumen.length) return { success: false, message: 'Tambahkan minimal satu jenis dokumen legalisasi.' };
    legalJson = JSON.stringify(lg);
  }
  const akses = ['admin', 'prodi'].indexOf(String(k.akses || '').toLowerCase()) !== -1 ? String(k.akses).toLowerCase() : 'semua';
  const prodiPil = (Array.isArray(k.prodi) ? k.prodi : String(k.prodi || '').split(',')).map(function (s) { return String(s).trim(); }).filter(function (s) { return s && prodiById_(s); });
  if (akses === 'prodi' && !prodiPil.length) return { success: false, message: 'Pilih minimal satu program studi untuk layanan khusus prodi.' };
  baris.push(tipe, legalJson, akses, akses === 'prodi' ? prodiPil.join(',') : '');
  if (row > 0) sh.getRange(row, 1, 1, LYN_KAT_HDR_.length).setValues([baris]); else sh.appendRow(baris);
  return { success: true, message: 'Layanan tersimpan.', id: id };
}
function layananAktifKatalog_(id, aktif) {
  const sh = lynSheet_(LYN_KAT_, LYN_KAT_HDR_), row = findRowById_(sh, id, 1, true);
  if (row < 0) return { success: false, message: 'Layanan tidak ditemukan.' };
  sh.getRange(row, KAT.AKTIF + 1).setValue(aktif ? 'Y' : 'N');
  return { success: true, aktif: !!aktif, message: aktif ? 'Layanan diaktifkan dan tampil bagi pemohon.' : 'Layanan dinonaktifkan dan disembunyikan dari pemohon. Tiket yang sudah berjalan tetap diproses.' };
}
function layananHapusKatalog_(id) {
  const sh = lynSheet_(LYN_KAT_, LYN_KAT_HDR_), row = findRowById_(sh, id, 1, true);
  if (row < 0) return { success: false, message: 'Layanan tidak ditemukan.' };
  const ts = lynSheet_(LYN_TKT_, LYN_TKT_HDR_);
  const dipakai = ts.getLastRow() >= 2 && ts.getRange(2, TKT.LID + 1, ts.getLastRow() - 1, 1).getValues().some(function (r) { return String(r[0]).toLowerCase() === String(id).toLowerCase(); });
  if (dipakai) { sh.getRange(row, KAT.AKTIF + 1).setValue('N'); return { success: true, message: 'Layanan sudah memiliki tiket, sehingga hanya dinonaktifkan.' }; }
  sh.deleteRow(row);
  return { success: true, message: 'Layanan dihapus.' };
}
function lynIsiContohDoc_(kat) {
  const doc = DocumentApp.create('Template Layanan - ' + kat.nama), b = doc.getBody();
  b.clear();
  const P = function (txt, rata, tebal) { const p = b.appendParagraph(txt); if (rata) p.setAlignment(rata); if (tebal) p.setBold(true); return p; };
  P('[KOP SURAT INSTANSI - ganti dengan kop resmi]', DocumentApp.HorizontalAlignment.CENTER, true);
  P('');
  P(kat.nama.toUpperCase(), DocumentApp.HorizontalAlignment.CENTER, true);
  P('Nomor : {{nomor_surat}}', DocumentApp.HorizontalAlignment.CENTER, false);
  P('');
  P('Yang bertanda tangan di bawah ini menerangkan bahwa:');
  const dasar = [['Nama', '{{nama_pemohon}}'], ['Jenis pemohon', '{{jenis_pemohon}}']];
  kat.syarat.forEach(function (f) { if (f.tipe !== 'file' && f.tipe !== 'tabel') dasar.push([f.label, '{{' + f.key + '}}']); });
  b.appendTable(dasar);
  kat.syarat.filter(function (f) { return f.tipe === 'tabel'; }).forEach(function (f) {
    P('');
    P(f.label + ':');
    b.appendTable([['No'].concat(f.kolom.map(function (c) { return c.label; })), ['{{no}}'].concat(f.kolom.map(function (c) { return '{{' + f.key + '.' + c.key + '}}'; }))]);
  });
  P('');
  P('Demikian surat ini dibuat untuk dipergunakan sebagaimana mestinya.');
  P('');
  P('Surakarta, {{tanggal_surat}} ({{tanggal_hijriyah}})', DocumentApp.HorizontalAlignment.RIGHT, false);
  P('{{PEJABAT_JABATAN}}', DocumentApp.HorizontalAlignment.RIGHT, false);
  P('{{TTD_PEJABAT}}', DocumentApp.HorizontalAlignment.RIGHT, false);
  P('{{PEJABAT_NAMA}}', DocumentApp.HorizontalAlignment.RIGHT, true);
  doc.saveAndClose();
  const f = DriveApp.getFileById(doc.getId());
  lynFolderRoot_().addFile(f); try { DriveApp.getRootFolder().removeFile(f); } catch (e) {}
  return doc.getId();
}
function layananBuatContoh_(id) {
  const kr = lynKatRaw_(id);
  if (!kr) return { success: false, message: 'Layanan tidak ditemukan.' };
  const kat = lynKatObj_(kr.data, true), docId = lynIsiContohDoc_(kat);
  kr.sheet.getRange(kr.row, KAT.TEMPLATE + 1).setValue(docId);
  return { success: true, message: 'Template contoh dibuat dan dipasang. Buka, ubah kop & redaksi sesuai kebutuhan.', template: docId, url: 'https://docs.google.com/document/d/' + docId + '/edit' };
}

// ---------- pembungkus publik (dipanggil klien) ----------
// ---------- notifikasi: API ----------
function layananNotif_(user, opsi) {
  opsi = opsi || {};
  const sh = getSheetOrNull_(LYN_NTF_), me = String(user.email).toLowerCase();
  let belum = 0, masuk = 0, daftar = [];
  if (sh && sh.getLastRow() > 1) {
    const d = sh.getRange(2, 1, sh.getLastRow() - 1, LYN_NTF_HDR_.length).getValues(), batas = Math.max(0, Math.min(Number(opsi.limit) || 0, 100));
    for (let i = d.length - 1; i >= 0; i--) {
      const r = d[i];
      if (String(r[NTF.EMAIL]).toLowerCase() !== me) continue;
      const b = String(r[NTF.BACA]) === 'Y';
      if (!b) { belum++; if (String(r[NTF.TIPE]) === 'masuk') masuk++; }
      if (daftar.length < batas && (!opsi.hanyaBelum || !b)) daftar.push({ id: String(r[NTF.ID]), waktu: lynStr_(r[NTF.WAKTU]), tipe: String(r[NTF.TIPE]), judul: String(r[NTF.JUDUL]), isi: String(r[NTF.ISI]), nomor: String(r[NTF.TIKET]), dibaca: b });
    }
  }
  if (daftar.length) {   // tandai notifikasi yang berasal dari tiket legalisasi (agar klien membuka antrean yang tepat)
    const ts = getSheetOrNull_(LYN_TKT_), lg = {};
    if (ts && ts.getLastRow() > 1) ts.getRange(2, 1, ts.getLastRow() - 1, TKT.LEGAL + 1).getValues().forEach(function (r) { if (String(r[TKT.LEGAL] || '').trim()) lg[String(r[TKT.NOMOR])] = 1; });
    daftar.forEach(function (x) { x.legal = !!lg[x.nomor]; });
  }
  return { success: true, belum: belum, masuk: masuk, daftar: daftar };
}
function layananNotifBaca_(user, ids) {
  const sh = getSheetOrNull_(LYN_NTF_);
  if (!sh || sh.getLastRow() < 2) return { success: true, jumlah: 0 };
  const rng = sh.getRange(2, 1, sh.getLastRow() - 1, LYN_NTF_HDR_.length), d = rng.getValues(), me = String(user.email).toLowerCase();
  const semua = ids === 'semua', set = {}; (Array.isArray(ids) ? ids : []).forEach(function (x) { set[String(x)] = 1; });
  let n = 0;
  d.forEach(function (r) {
    if (String(r[NTF.EMAIL]).toLowerCase() !== me || String(r[NTF.BACA]) === 'Y') return;
    if (semua || set[String(r[NTF.ID])]) { r[NTF.BACA] = 'Y'; n++; }
  });
  if (n) rng.setValues(d);
  return { success: true, jumlah: n };
}
function layananEmailCfgSimpan_(c) {
  const v = { staf: !!(c && c.staf), status: !!(c && c.status), terbit: !!(c && c.terbit) };
  PropertiesService.getScriptProperties().setProperty('LYN_EMAIL_CFG', JSON.stringify(v));
  return { success: true, message: 'Pengaturan email layanan disimpan.', cfg: v };
}
function layananKirimFinal_(user, nomor, p) {
  p = p || {};
  const t = lynTiketRaw_(nomor);
  if (!t) return { success: false, message: 'Tiket tidak ditemukan.' };
  const kr = lynKatRaw_(t.data[TKT.LID]);
  const kat = kr ? lynKatObj_(kr.data, true) : null;
  const peran = kat ? lynPeran_(user, kat) : { penerbit: isAdm_(user.role) };
  if (!peran.penerbit) throw new Error('AKSES_DITOLAK: Anda tidak berwenang mengirim dokumen final.');
  if (String(t.data[TKT.STATUS]) !== LYN_ST_.SELESAI || !String(t.data[TKT.FINAL] || '').trim()) return { success: false, message: 'Dokumen final belum tersedia.' };
  const tk = lynTiketObj_(t.data, false);
  const tujuan = String(p.email || '').trim().toLowerCase() || tk.email.toLowerCase();
  if (!emailValid_(tujuan)) return { success: false, message: 'Alamat email tujuan tidak valid.' };
  let lamp;
  try { lamp = lynLampiran_(String(t.data[TKT.FINAL]), nomor, tk.tipeDok, tk.namaFile); } catch (e) { return { success: false, message: 'Berkas final tidak dapat dibaca dari Drive.' }; }
  const ok = lynEmail_(tujuan, 'Dokumen surat: ' + nomor, tk.nama, 'Berikut dokumen final "' + tk.layanan + '" nomor ' + tk.nomorSurat + '.', String(p.catatan || '').trim().slice(0, 500), lamp, { kategori: 'Layanan Surat', detail: [['Nomor surat', tk.nomorSurat], ['Layanan', tk.layanan]] });
  if (!ok) return { success: false, message: 'Email gagal terkirim (kuota harian email mungkin habis). Pemohon tetap dapat mengunduh dari Tiket Saya.' };
  const patch = {}; patch[TKT.EMAIL_FINAL] = nowStr_() + ' -> ' + tujuan;
  lynTulisTiket_(t, patch);
  lynRiwayat_(nomor, user.email, 'Kirim email dokumen final', LYN_ST_.SELESAI, LYN_ST_.SELESAI, tujuan);
  lynNotifPemohon_(tk, 'Dokumen surat dikirim ke email: ' + nomor, 'Dokumen final "' + tk.layanan + '" telah dikirim ke ' + tujuan + '.', user.email, 'terbit');
  return { success: true, message: 'Dokumen final dikirim ke ' + tujuan + '.', emailFinal: patch[TKT.EMAIL_FINAL] };
}

function lynBungkus_(fn, nama) { try { return fn(); } catch (e) { if (/^(SESI_BERAKHIR|AKSES_DITOLAK|WAJIB_GANTI)/.test(String(e.message))) throw e; logError_(nama, e); return { success: false, message: String(e.message || e).replace(/^Error:\s*/, '') }; } }
// ---------- sumber data peserta (akun, sheet Pegawai, sheet daftar buatan admin) ----------
const LYN_SUMBER_SHEET_ = 'Layanan_Sumber';
const LYN_SUMBER_HDR_ = ['ID', 'Nama', 'Tab', 'Kolom Nama', 'Kolom NIM/NIP', 'Kolom Prodi/Unit', 'Kolom Jabatan', 'Kolom Kategori', 'Aktif', 'Diubah'];
const LYN_SUMBER_BAWAAN_ = [{ id: 'akun', nama: 'Akun pengguna (sheet Users)', bawaan: true }, { id: 'pegawai', nama: 'Sheet Pegawai', bawaan: true }];
function lynTabTerlarang_(nama) { return /^(users|settings|log[_ ].*|layanan_.*|kontak.*|pengumuman)$/i.test(String(nama).trim()); }
function lynSumberObj_(r) {
  return { id: String(r[0]), nama: String(r[1] || ''), tab: String(r[2] || ''), kolomNama: String(r[3] || ''), kolomInduk: String(r[4] || ''), kolomUnit: String(r[5] || ''), kolomJabatan: String(r[6] || ''), kolomKategori: String(r[7] || ''), aktif: String(r[8]).toUpperCase() !== 'TIDAK', bawaan: false };
}
function lynSumberKustom_() {
  const sh = lynSheet_(LYN_SUMBER_SHEET_, LYN_SUMBER_HDR_);
  return sh.getLastRow() < 2 ? [] : sh.getRange(2, 1, sh.getLastRow() - 1, LYN_SUMBER_HDR_.length).getValues().filter(function (r) { return r[0]; }).map(lynSumberObj_);
}
function lynSumberDaftar_() { return LYN_SUMBER_BAWAAN_.concat(lynSumberKustom_()); }
function lynIdxKolom_(header, nama) {
  const n = String(nama || '').trim().toLowerCase();
  if (!n) return -1;
  for (let i = 0; i < header.length; i++) if (String(header[i]).trim().toLowerCase() === n) return i;
  return -1;
}
// Baca satu sheet sumber ->  [{nama, nomor_induk, unit, jabatan, kategori}] yang cocok dengan kata kunci.
function lynCariSheet_(sh, peta, q, kats, sisa, label) {
  const out = [];
  if (!sh || sh.getLastRow() < 2 || sisa <= 0) return out;
  const d = sh.getDataRange().getValues();
  const idx = peta.tetap ? peta : { nama: lynIdxKolom_(d[0], peta.kolomNama), induk: lynIdxKolom_(d[0], peta.kolomInduk), unit: lynIdxKolom_(d[0], peta.kolomUnit), jabatan: lynIdxKolom_(d[0], peta.kolomJabatan), kategori: lynIdxKolom_(d[0], peta.kolomKategori) };
  if (idx.nama < 0) return out;
  const v = function (r, i) { return i >= 0 && i < r.length ? String(r[i] === null || r[i] === undefined ? '' : r[i]).trim() : ''; };
  for (let i = 1; i < d.length && out.length < sisa; i++) {
    const r = d[i], nama = v(r, idx.nama); if (!nama) continue;
    const induk = v(r, idx.induk), kat = idx.kategori >= 0 ? lynKatNorm_(v(r, idx.kategori)) : '';
    if (kats.length && idx.kategori >= 0 && kats.indexOf(kat) === -1) continue;   // filter kategori hanya untuk sumber yang punya data kategori
    if (nama.toLowerCase().indexOf(q) === -1 && induk.toLowerCase().indexOf(q) === -1) continue;
    out.push({ nama: nama, nomor_induk: induk, unit: v(r, idx.unit), jabatan: v(r, idx.jabatan), kategori: kat, sumber: label });
  }
  return out;
}
function lynCariAkun_(q, kats, sisa) {
  const out = [], sh = getSheetOrNull_('Users');
  if (!sh || sh.getLastRow() < 2) return out;
  const prf = {}, ps = lynProfilSheet_();
  if (ps.getLastRow() > 1) ps.getRange(2, 1, ps.getLastRow() - 1, LYN_PRF_HDR_.length).getValues().forEach(function (r) { prf[String(r[0]).trim().toLowerCase()] = { nomorInduk: String(r[2] || ''), unit: String(r[3] || ''), jabatan: String(r[4] || '') }; });
  const d = sh.getDataRange().getValues();
  for (let i = 1; i < d.length && out.length < sisa; i++) {
    const r = d[i], em = String(r[COL.USERS.EMAIL] || '').trim().toLowerCase();
    if (!em || String(r[COL.USERS.STATUS] || 'Aktif').trim() !== 'Aktif') continue;
    const kat = lynKatNorm_(r[COL.USERS.KATEGORI]);
    if (kats.length && kats.indexOf(kat) === -1) continue;
    const pr = prf[em] || {}, idl = String(r[COL.USERS.ID] || '').trim();
    const nama = String(r[COL.USERS.NAMA] || '').trim(), induk = pr.nomorInduk || idl;
    if (nama.toLowerCase().indexOf(q) === -1 && String(induk).toLowerCase().indexOf(q) === -1 && idl.toLowerCase().indexOf(q) === -1) continue;
    out.push({ nama: nama, nomor_induk: induk, unit: pr.unit || '', jabatan: pr.jabatan || '', kategori: kat, sumber: 'Akun' });
  }
  return out;
}
// Sumber yang dipakai ditentukan KONFIGURASI isian layanan (bukan kiriman klien), jadi pemohon tidak bisa membaca sheet sembarang.
function layananCariOrang_(user, p) {
  const q = String((p && p.q) || '').trim().toLowerCase();
  if (q.length < 2) return { success: true, hasil: [] };
  const kr = lynKatRaw_(String((p && p.layananId) || ''));
  if (!kr) return { success: false, message: 'Layanan tidak ditemukan.' };
  const kat = lynKatObj_(kr.data, false);
  if (!kat.aktif || !lynBolehKategori_(kat, lynKategoriDari_(user.email), isAdm_(user.role), user.email)) return { success: false, message: 'Layanan tidak tersedia.' };
  if (p && p.kolom) {   // pencarian untuk kolom bertipe "pilihan dari sheet" di dalam tabel
    const tb = (kat.syarat || []).filter(function (x) { return x.key === String(p.key || '') && x.tipe === 'tabel'; })[0];
    const kc = tb && (tb.kolom || []).filter(function (c) { return c.key === String(p.kolom) && c.tipe === 'pilihsheet'; })[0];
    if (!kc) return { success: false, message: 'Kolom ini tidak memakai pencarian sheet.' };
    return { success: true, hasil: lynCariPilihan_(kc, q, 12).map(function (o) { return { nama: o.nama, nomor_induk: o.nomor_induk, unit: o.unit, jabatan: o.jabatan, kategori: o.kategori, sumber: o.sumber, nilai: lynNilaiPilihan_(kc, o) }; }) };
  }
  const f = (kat.syarat || []).filter(function (x) { return x.key === String((p && p.key) || '') && ((x.tipe === 'tabel' && x.cariDb) || x.tipe === 'pilihsheet'); })[0];
  if (!f) return { success: false, message: 'Isian ini tidak memakai pencarian database.' };
  if (f.tipe === 'pilihsheet') return { success: true, hasil: lynCariPilihan_(f, q, 12).map(function (o) { return { nama: o.nama, nomor_induk: o.nomor_induk, unit: o.unit, jabatan: o.jabatan, kategori: o.kategori, sumber: o.sumber, nilai: lynNilaiPilihan_(f, o) }; }) };
  if (q.length < 3) return { success: true, hasil: [] };
  const kats = f.cariKategori || [], ids = (f.sumber && f.sumber.length) ? f.sumber : ['akun'];
  const daftar = lynSumberDaftar_(), MAKS = 12;
  let hasil = [];
  ids.forEach(function (id) {
    if (hasil.length >= MAKS) return;
    const sm = daftar.filter(function (x) { return x.id === id; })[0];
    if (!sm || sm.aktif === false) return;
    const sisa = MAKS - hasil.length;
    if (id === 'akun') hasil = hasil.concat(lynCariAkun_(q, kats, sisa));
    else if (id === 'pegawai') hasil = hasil.concat(lynCariSheet_(getSheetOrNull_('Pegawai'), { tetap: true, nama: COL.PEGAWAI.NAMA, induk: COL.PEGAWAI.NIK, unit: -1, jabatan: COL.PEGAWAI.KETERANGAN, kategori: -1 }, q, kats, sisa, 'Pegawai'));
    else if (!lynTabTerlarang_(sm.tab)) hasil = hasil.concat(lynCariSheet_(getSheetOrNull_(sm.tab), sm, q, kats, sisa, sm.nama));
  });
  const lihat = {}, uniq = [];
  hasil.forEach(function (o) { const k = (o.nomor_induk ? 'n:' + String(o.nomor_induk).toLowerCase() : 'm:' + o.nama.toLowerCase()); if (!lihat[k]) { lihat[k] = 1; uniq.push(o); } });
  return { success: true, hasil: uniq.slice(0, MAKS) };
}
function layananCariOrang(token, p) { const u = requireMenu_(token, LYN_MENU_PEMOHON_); return lynBungkus_(function () { return layananCariOrang_(u, p || {}); }, 'layananCariOrang'); }

// ----- kelola sumber data (admin layanan surat) -----
function lynSumberPratinjau_(sm) {
  const sh = getSheetOrNull_(sm.tab);
  if (!sh || sh.getLastRow() < 2) return [];
  const d = sh.getRange(1, 1, Math.min(sh.getLastRow(), 4), sh.getLastColumn()).getValues();
  const idx = { nama: lynIdxKolom_(d[0], sm.kolomNama), induk: lynIdxKolom_(d[0], sm.kolomInduk), unit: lynIdxKolom_(d[0], sm.kolomUnit), jabatan: lynIdxKolom_(d[0], sm.kolomJabatan) };
  return d.slice(1).map(function (r) { return { nama: idx.nama >= 0 ? String(r[idx.nama]) : '', nomor_induk: idx.induk >= 0 ? String(r[idx.induk]) : '', unit: idx.unit >= 0 ? String(r[idx.unit]) : '', jabatan: idx.jabatan >= 0 ? String(r[idx.jabatan]) : '' }; });
}
function layananSumberTabs_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return { success: true, tabs: ss.getSheets().map(function (x) { return x.getName(); }).filter(function (n) { return !lynTabTerlarang_(n); }) };
}
function layananSumberKolom_(tab) {
  tab = String(tab || '');
  if (lynTabTerlarang_(tab)) return { success: false, message: 'Tab ini tidak boleh dipakai sebagai sumber.' };
  const sh = getSheetOrNull_(tab);
  if (!sh || sh.getLastRow() < 1) return { success: false, message: 'Tab tidak ditemukan atau kosong.' };
  return { success: true, kolom: sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function (h) { return String(h).trim(); }).filter(Boolean), jumlah: Math.max(0, sh.getLastRow() - 1) };
}
function layananSumberSimpan_(user, p) {
  const nama = String(p.nama || '').replace(/[<>]/g, '').trim().slice(0, 60), tab = String(p.tab || '').trim();
  if (!nama) return { success: false, message: 'Nama sumber wajib diisi.' };
  if (lynTabTerlarang_(tab)) return { success: false, message: 'Tab ini tidak boleh dipakai sebagai sumber.' };
  const sh = getSheetOrNull_(tab);
  if (!sh || sh.getLastRow() < 1) return { success: false, message: 'Tab "' + tab + '" tidak ditemukan atau kosong.' };
  const header = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const kol = {}, kunci = { kolomNama: 'Kolom nama', kolomInduk: 'Kolom NIM/NIP', kolomUnit: 'Kolom prodi/unit', kolomJabatan: 'Kolom jabatan', kolomKategori: 'Kolom kategori' };
  for (const k in kunci) {
    kol[k] = String(p[k] || '').trim();
    if (kol[k] && lynIdxKolom_(header, kol[k]) < 0) return { success: false, message: kunci[k] + ' "' + kol[k] + '" tidak ada di baris judul tab.' };
  }
  if (!kol.kolomNama) return { success: false, message: 'Kolom nama wajib dipilih.' };
  const aktif = p.aktif === false ? 'TIDAK' : 'YA', now = nowStr_(), sw = lynSheet_(LYN_SUMBER_SHEET_, LYN_SUMBER_HDR_);
  if (p.id) {
    const d = sw.getLastRow() > 1 ? sw.getRange(2, 1, sw.getLastRow() - 1, 1).getValues() : [];
    for (let i = 0; i < d.length; i++) if (String(d[i][0]) === String(p.id)) {
      sw.getRange(i + 2, 2, 1, 9).setValues([[nama, tab, kol.kolomNama, kol.kolomInduk, kol.kolomUnit, kol.kolomJabatan, kol.kolomKategori, aktif, now]]);
      return { success: true, message: 'Sumber data diperbarui.', id: String(p.id), contoh: lynSumberPratinjau_(Object.assign({ tab: tab }, kol)) };
    }
    return { success: false, message: 'Sumber tidak ditemukan.' };
  }
  const id = 'SMB-' + Utilities.getUuid().replace(/-/g, '').slice(0, 6).toUpperCase();
  sw.appendRow([id, nama, tab, kol.kolomNama, kol.kolomInduk, kol.kolomUnit, kol.kolomJabatan, kol.kolomKategori, aktif, now]);
  return { success: true, message: 'Sumber data ditambahkan.', id: id, contoh: lynSumberPratinjau_(Object.assign({ tab: tab }, kol)) };
}
function layananSumberHapus_(id) {
  const sw = lynSheet_(LYN_SUMBER_SHEET_, LYN_SUMBER_HDR_);
  if (sw.getLastRow() < 2) return { success: false, message: 'Tidak ditemukan.' };
  const d = sw.getRange(2, 1, sw.getLastRow() - 1, 1).getValues();
  for (let i = 0; i < d.length; i++) if (String(d[i][0]) === String(id)) { sw.deleteRow(i + 2); return { success: true, message: 'Sumber data dihapus.' }; }
  return { success: false, message: 'Tidak ditemukan.' };
}
function layananSumberDaftar(token) { requireMenu_(token, LYN_MENU_KELOLA_); return lynBungkus_(function () { return { success: true, sumber: lynSumberDaftar_() }; }, 'layananSumberDaftar'); }
function layananSumberTabs(token) { requireMenu_(token, LYN_MENU_KELOLA_); return lynBungkus_(layananSumberTabs_, 'layananSumberTabs'); }
function layananSumberKolom(token, tab) { requireMenu_(token, LYN_MENU_KELOLA_); return lynBungkus_(function () { return layananSumberKolom_(tab); }, 'layananSumberKolom'); }
function layananSumberPratinjau(token, p) { requireMenu_(token, LYN_MENU_KELOLA_); return lynBungkus_(function () { p = p || {}; if (lynTabTerlarang_(p.tab)) return { success: false, message: 'Tab ini tidak boleh dipakai.' }; return { success: true, contoh: lynSumberPratinjau_(p) }; }, 'layananSumberPratinjau'); }
function layananSumberSimpan(token, p) { const u = requireMenu_(token, LYN_MENU_KELOLA_); return lynBungkus_(function () { return runLocked_(function () { return layananSumberSimpan_(u, p || {}); }); }, 'layananSumberSimpan'); }
function layananSumberHapus(token, id) { requireMenu_(token, LYN_MENU_KELOLA_); return lynBungkus_(function () { return runLocked_(function () { return layananSumberHapus_(id); }); }, 'layananSumberHapus'); }
function layananProfilGet(token, email) { const u = requireMenu_(token, LYN_MENU_PEMOHON_); return lynBungkus_(function () { return layananProfilGet_(u, email); }, 'layananProfilGet'); }
function layananProfilSimpan(token, p) { const u = requireMenu_(token, LYN_MENU_PEMOHON_); return lynBungkus_(function () { return runLocked_(function () { return layananProfilSimpan_(u, p); }); }, 'layananProfilSimpan'); }
function layananKatalog(token) { const u = requireMenu_(token, LYN_MENU_PEMOHON_); return lynBungkus_(function () { return layananKatalog_(u); }, 'layananKatalog'); }
function layananTiketSaya(token) { const u = requireMenu_(token, LYN_MENU_PEMOHON_); return lynBungkus_(function () { return layananTiketSaya_(u); }, 'layananTiketSaya'); }
function layananDetail(token, nomor, tandai) { const u = requireMenu_(token, LYN_MENU_PEMOHON_.concat(LYN_MENU_STAF_, LYN_MENU_LSTAF_)); return lynBungkus_(function () { return layananDetail_(u, nomor, tandai); }, 'layananDetail'); }
function layananSimpanTiket(token, p) {
  const u = requireMenu_(token, LYN_MENU_PEMOHON_);
  return lynBungkus_(function () { return auditCall_(u, 'layananSimpanTiket', [p && p.nomor, p && p.layananId, p && p.ajukan], function () { return runLocked_(function () { return layananSimpanTiket_(u, p); }); }); }, 'layananSimpanTiket');
}
function layananUnggah(token, nomor, key, nama, mime, b64) {
  const u = requireMenu_(token, LYN_MENU_PEMOHON_);
  return lynBungkus_(function () { return runLocked_(function () { return layananUnggah_(u, nomor, key, nama, mime, b64); }); }, 'layananUnggah');
}
function layananHapusBerkas(token, nomor, key, fileId) {
  const u = requireMenu_(token, LYN_MENU_PEMOHON_);
  return lynBungkus_(function () { return runLocked_(function () { return layananHapusBerkas_(u, nomor, key, fileId); }); }, 'layananHapusBerkas');
}
function layananAmbilBerkas(token, nomor, fileId) { const u = requireMenu_(token, LYN_MENU_PEMOHON_.concat(LYN_MENU_STAF_, LYN_MENU_LSTAF_)); return lynBungkus_(function () { return layananAmbilBerkas_(u, nomor, fileId); }, 'layananAmbilBerkas'); }
function layananAksi(token, nomor, aksi, catatan, kirimEmail) {
  const u = requireMenu_(token, LYN_MENU_PEMOHON_.concat(LYN_MENU_STAF_, LYN_MENU_LSTAF_));
  if (aksi !== 'batal' && u.role === 'Viewer') throw new Error('AKSES_DITOLAK: Role Viewer hanya dapat melihat data.');
  return lynBungkus_(function () { return auditCall_(u, 'layananAksi', [nomor, aksi], function () { return runLocked_(function () { return layananAksi_(u, nomor, aksi, catatan, kirimEmail); }); }); }, 'layananAksi');
}
function layananLegalProses(token, nomor, p) {
  const u = requireMenu_(token, LYN_MENU_PEMOHON_.concat(LYN_MENU_LSTAF_));
  if (u.role === 'Viewer') throw new Error('AKSES_DITOLAK: Role Viewer hanya dapat melihat data.');
  return lynBungkus_(function () { return auditCall_(u, 'layananLegalProses', [nomor, p && p.aksi], function () { return runLocked_(function () { return layananLegalProses_(u, nomor, p); }); }); }, 'layananLegalProses');
}
function layananTerbitkan(token, nomor, p) {
  const u = requireWrite_(token, LYN_MENU_STAF_);
  return lynBungkus_(function () { return auditCall_(u, 'layananTerbitkan', [nomor, p && p.mode, p && p.tipe], function () { return runLocked_(function () { return layananTerbitkan_(u, nomor, p); }); }); }, 'layananTerbitkan');
}
function layananNotif(token, opsi) { const u = requireAuth_(token); return lynBungkus_(function () { return layananNotif_(u, opsi); }, 'layananNotif'); }
function layananNotifBaca(token, ids) { const u = requireAuth_(token); return lynBungkus_(function () { return runLocked_(function () { return layananNotifBaca_(u, ids); }); }, 'layananNotifBaca'); }
function layananEmailCfg(token) { requireMenu_(token, LYN_MENU_KELOLA_.concat(LYN_MENU_LKELOLA_)); return { success: true, cfg: lynEmailCfg_() }; }
function layananEmailCfgSimpan(token, c) { const u = requireMenu_(token, LYN_MENU_KELOLA_.concat(LYN_MENU_LKELOLA_)); return lynBungkus_(function () { return auditCall_(u, 'layananEmailCfgSimpan', [c], function () { return layananEmailCfgSimpan_(c); }); }, 'layananEmailCfgSimpan'); }
function layananKirimFinal(token, nomor, p) {
  const u = requireWrite_(token, LYN_MENU_STAF_);
  return lynBungkus_(function () { return auditCall_(u, 'layananKirimFinal', [nomor], function () { return runLocked_(function () { return layananKirimFinal_(u, nomor, p); }); }); }, 'layananKirimFinal');
}
function layananLegalInfo(token, nomor, p) {
  const u = requireWrite_(token, LYN_MENU_LSTAF_);
  return lynBungkus_(function () { return auditCall_(u, 'layananLegalInfo', [nomor, p && p.status], function () { return runLocked_(function () { return layananLegalInfo_(u, nomor, p); }); }); }, 'layananLegalInfo');
}
function layananLaporan(token, f) { const u = requireMenu_(token, LYN_MENU_LAPORAN_); return lynBungkus_(function () { return layananLaporan_(f); }, 'layananLaporan'); }
function layananRingkasan(token) { const u = requireMenu_(token, LYN_MENU_STAF_.concat(LYN_MENU_LSTAF_, LYN_MENU_LAPORAN_)); return lynBungkus_(function () { return layananRingkasan_(u); }, 'layananRingkasan'); }
function layananCekNomor(token, nomorSurat, nomorTiket) { const u = requireMenu_(token, LYN_MENU_STAF_); return lynBungkus_(function () { return layananCekNomor_(nomorSurat, nomorTiket); }, 'layananCekNomor'); }
function layananAntrean(token, tipe) { const lg = tipe === 'legalisasi', u = requireMenu_(token, lg ? LYN_MENU_LSTAF_ : LYN_MENU_STAF_); return lynBungkus_(function () {
    const r = layananAntrean_(u, lg ? 'legalisasi' : 'surat');
    if (!lg && r && r.success) {   // jumlah pengajuan perubahan data ikut dikirim agar klien tidak perlu panggilan tambahan
      try { const ps = getSheetOrNull_(PUB_SHEET_); r.ubahN = (ps && ps.getLastRow() > 1) ? ps.getRange(2, 8, ps.getLastRow() - 1, 1).getValues().filter(function (x) { return String(x[0]) === 'Menunggu'; }).length : 0; } catch (e) { r.ubahN = 0; }
    }
    return r;
  }, 'layananAntrean'); }
function layananDaftarPemohon(token) { const u = requireAdmin_(token); return lynBungkus_(function () { return layananDaftarPemohon_(); }, 'layananDaftarPemohon'); }
function lynTipeKat_(id, tipeBaru) {
  const kr = id ? lynKatRaw_(String(id)) : null;
  if (kr) return String(kr.data[KAT.TIPE] || '').trim().toLowerCase() === 'legalisasi' ? 'legalisasi' : 'surat';
  return String(tipeBaru || '').toLowerCase() === 'legalisasi' ? 'legalisasi' : 'surat';
}
function lynMenuKelola_(token, id, tipeBaru) { requireAuth_(token); return lynTipeKat_(id, tipeBaru) === 'legalisasi' ? LYN_MENU_LKELOLA_ : LYN_MENU_KELOLA_; }
function layananKatalogAdmin(token, tipe) { const lg = tipe === 'legalisasi', u = requireMenu_(token, lg ? LYN_MENU_LKELOLA_ : LYN_MENU_KELOLA_); return lynBungkus_(function () { return layananKatalogAdmin_(lg ? 'legalisasi' : 'surat'); }, 'layananKatalogAdmin'); }
function layananSimpanKatalog(token, k) {
  const u = requireWrite_(token, lynMenuKelola_(token, k && k.id, k && k.tipe));
  return lynBungkus_(function () { return auditCall_(u, 'layananSimpanKatalog', [k && k.id, k && k.nama], function () { return runLocked_(function () { return layananSimpanKatalog_(u, k); }); }); }, 'layananSimpanKatalog');
}
function layananAktifKatalog(token, id, aktif) {
  const u = requireWrite_(token, lynMenuKelola_(token, id));
  return lynBungkus_(function () { return auditCall_(u, 'layananAktifKatalog', [id, aktif ? 'aktif' : 'nonaktif'], function () { return runLocked_(function () { return layananAktifKatalog_(id, aktif === true || aktif === 'true'); }); }); }, 'layananAktifKatalog');
}
function layananHapusKatalog(token, id) {
  const u = requireWrite_(token, lynMenuKelola_(token, id));
  return lynBungkus_(function () { return auditCall_(u, 'layananHapusKatalog', [id], function () { return runLocked_(function () { return layananHapusKatalog_(id); }); }); }, 'layananHapusKatalog');
}
function layananBuatContoh(token, id) {
  const u = requireWrite_(token, LYN_MENU_KELOLA_);
  return lynBungkus_(function () { return auditCall_(u, 'layananBuatContoh', [id], function () { return runLocked_(function () { return layananBuatContoh_(id); }); }); }, 'layananBuatContoh');
}

const LYN_MENU_PEMOHON_DEFAULT_ = 'layanan-beranda,layanan-tiket';


// ==========================================================================================
//  EKSPEDISI  —  buku pengiriman & penerimaan barang/dokumen (dicatat admin/superadmin; menu "ekspedisi")
// ==========================================================================================
const EKP_SHEET_ = 'Ekspedisi';
const EKP_HDR_ = ['ID', 'Arah', 'Tanggal', 'Jenis', 'Uraian', 'Jumlah', 'Pihak Nama', 'Pihak Instansi', 'Pihak Alamat', 'Pihak Telepon', 'Pihak Email',
  'Tujuan Nama', 'Tujuan Email', 'Kurir', 'Resi', 'Biaya', 'Nomor Surat', 'Status', 'Penandatangan', 'Peran TTD', 'TTD File', 'Berkas (JSON)',
  'Catatan', 'Dibuat Oleh', 'Dibuat', 'Diterima Waktu', 'Diperbarui', 'Email Terkirim', 'Riwayat (JSON)', 'Isian Tambahan (JSON)', 'Daftar Kiriman (JSON)', 'Penyerah Nama', 'Penyerah TTD File'];
const EKP = { ID: 0, ARAH: 1, TGL: 2, JENIS: 3, URAIAN: 4, JML: 5, P_NAMA: 6, P_INST: 7, P_ALAMAT: 8, P_TELP: 9, P_EMAIL: 10, T_NAMA: 11, T_EMAIL: 12,
  KURIR: 13, RESI: 14, BIAYA: 15, NOSURAT: 16, STATUS: 17, TTD_NAMA: 18, TTD_PERAN: 19, TTD_FILE: 20, BERKAS: 21, CATATAN: 22, OLEH: 23,
  DIBUAT: 24, DITERIMA: 25, DIPERBARUI: 26, EMAIL: 27, RIWAYAT: 28, ISIAN: 29, ITEMS: 30, PNY_NAMA: 31, PNY_TTD: 32 };
const EKP_STATUS_ = ['Dicatat', 'Dalam Pengiriman', 'Diterima', 'Gagal'];
const EKP_JENIS_ = ['Dokumen', 'Surat', 'Paket', 'Lainnya'];
const EKP_MAKS_BERKAS_MB_ = 8;
const EKP_EXT_ = 'pdf,jpg,jpeg,png,doc,docx,xls,xlsx';

function ekpSheet_() {
  const sh = lynSheet_(EKP_SHEET_, EKP_HDR_);
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('EKSPEDISI_FMT') !== '3') {   // telepon dan tanggal/jam harus teks agar tidak diubah Sheets (angka 0 hilang, tanggal jadi objek Date)
    try { [EKP.P_TELP, EKP.TGL, EKP.DIBUAT, EKP.DITERIMA, EKP.DIPERBARUI].forEach(function (c) { sh.getRange(1, c + 1, sh.getMaxRows(), 1).setNumberFormat('@'); }); props.setProperty('EKSPEDISI_FMT', '3'); } catch (e) { logError_('ekpFormat', e); }
  }
  return sh;
}
function ekpFolder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('EKSPEDISI_FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder('SIMRAPAT - Ekspedisi (PRIBADI - jangan dibagikan)');
  props.setProperty('EKSPEDISI_FOLDER_ID', f.getId());
  return f;
}
function ekpWaktu_(v, detik) {
  if (v instanceof Date) return isNaN(v.getTime()) ? '' : Utilities.formatDate(v, Session.getScriptTimeZone(), detik ? 'yyyy-MM-dd HH:mm:ss' : 'yyyy-MM-dd HH:mm');
  return (v === null || v === undefined) ? '' : String(v);
}
// 'yyyy-MM-dd' atau 'yyyy-MM-dd HH:mm' -> 'Sabtu, 21 November 2026' / '... pukul 14.35 WIB'
function ekpTglIndo_(s) {
  const m = String(s || '').match(/^(\d{4})-(\d{2})-(\d{2})(?:[ T](\d{2}):(\d{2}))?/);
  if (!m) return String(s || '');
  const hari = ['Minggu', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'];
  const bulan = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
  const d = new Date(Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3])));
  let t = hari[d.getUTCDay()] + ', ' + Number(m[3]) + ' ' + bulan[Number(m[2]) - 1] + ' ' + m[1];
  if (m[4] !== undefined) t += ' pukul ' + m[4] + '.' + m[5] + (Session.getScriptTimeZone() === 'Asia/Jakarta' ? ' WIB' : '');
  return t;
}
function ekpObj_(r) {
  return {
    id: String(r[EKP.ID]), arah: String(r[EKP.ARAH]), tanggal: normDate_(r[EKP.TGL]), jenis: String(r[EKP.JENIS] || ''), uraian: String(r[EKP.URAIAN] || ''),
    jumlah: String(r[EKP.JML] || ''), pihakNama: String(r[EKP.P_NAMA] || ''), pihakInstansi: String(r[EKP.P_INST] || ''), pihakAlamat: String(r[EKP.P_ALAMAT] || ''),
    pihakTelp: String(r[EKP.P_TELP] || ''), pihakEmail: String(r[EKP.P_EMAIL] || ''), tujuanNama: String(r[EKP.T_NAMA] || ''), tujuanEmail: String(r[EKP.T_EMAIL] || ''),
    kurir: String(r[EKP.KURIR] || ''), resi: String(r[EKP.RESI] || ''), biaya: String(r[EKP.BIAYA] || ''), nomorSurat: String(r[EKP.NOSURAT] || ''),
    status: String(r[EKP.STATUS] || ''), ttdNama: String(r[EKP.TTD_NAMA] || ''), ttdPeran: String(r[EKP.TTD_PERAN] || ''), adaTtd: !!String(r[EKP.TTD_FILE] || ''),
    berkas: lynJson_(r[EKP.BERKAS], []), catatan: String(r[EKP.CATATAN] || ''), oleh: String(r[EKP.OLEH] || ''), dibuat: ekpWaktu_(r[EKP.DIBUAT], true),
    diterima: ekpWaktu_(r[EKP.DITERIMA]), diperbarui: ekpWaktu_(r[EKP.DIPERBARUI], true), emailTerkirim: lynYa_(r[EKP.EMAIL]), riwayat: lynJson_(r[EKP.RIWAYAT], []), isian: lynJson_(r[EKP.ISIAN], []),
    items: ekpItems_(r), penyerahNama: String(r[EKP.PNY_NAMA] || ''), adaPenyerahTtd: !!String(r[EKP.PNY_TTD] || '')
  };
}
// daftar kiriman; catatan lama (satu uraian) dibaca sebagai satu baris
function ekpItems_(r) {
  const a = lynJson_(r[EKP.ITEMS], []);
  if (Array.isArray(a) && a.length) return a;
  return [{ j: String(r[EKP.JENIS] || 'Dokumen'), u: String(r[EKP.URAIAN] || ''), q: String(r[EKP.JML] || ''), k: '', i: lynJson_(r[EKP.ISIAN], []) }];
}
function ekpItemsTeks_(o) {
  return (o.items || []).map(function (x, n) { return (o.items.length > 1 ? (n + 1) + '. ' : '') + x.u + (x.q ? ' (' + x.q + ' pcs)' : ''); }).join('; ');
}
function ekpBaris_(id) {   // -> {sheet,row,data}|null
  const sh = ekpSheet_(), row = findRowById_(sh, id, 1, false);
  if (row === -1) return null;
  return { sheet: sh, row: row, data: sh.getRange(row, 1, 1, EKP_HDR_.length).getValues()[0] };
}
function ekpRiwayat_(arr, user, aksi, cat) {
  arr = Array.isArray(arr) ? arr : [];
  arr.push({ w: nowStr_(), oleh: String(user && (user.nama || user.email) || ''), aksi: aksi, cat: String(cat || '').slice(0, 300) });
  return arr.slice(-40);
}
function ekpNomorBaru_(sh, arah, tahun) {
  const pre = (arah === 'Masuk' ? 'EKM-' : 'EKK-') + tahun + '-';
  const last = sh.getLastRow();
  let maks = 0;
  if (last >= 2) sh.getRange(2, 1, last - 1, 1).getValues().forEach(function (r) {
    const s = String(r[0]);
    if (s.indexOf(pre) === 0) { const n = parseInt(s.slice(pre.length), 10); if (n > maks) maks = n; }
  });
  return pre + ('0000' + (maks + 1)).slice(-4);
}
function ekpSimpanTtd_(id, dataUrl) {   // -> id file | ''
  const m = String(dataUrl || '').match(/^data:image\/png;base64,([A-Za-z0-9+\/=]+)$/);
  if (!m) return '';
  const bytes = Utilities.base64Decode(m[1]);
  if (bytes.length < 200 || bytes.length > 400 * 1024) throw new Error('Tanda tangan tidak valid atau terlalu besar.');
  if (!bytesCocok_(bytes, [0x89, 0x50, 0x4E, 0x47])) throw new Error('Tanda tangan bukan gambar PNG yang valid.');
  return ekpFolder_().createFile(Utilities.newBlob(bytes, 'image/png', 'TTD_' + id + '.png')).getId();
}

function getListEkspedisi_() {
  const sh = ekpSheet_(), v = bacaSemua_(sh);
  const out = [];
  for (let i = 1; i < v.length; i++) { if (String(v[i][EKP.ID]).trim()) out.push(ekpObj_(v[i])); }
  out.sort(function (a, b) { return a.dibuat < b.dibuat ? 1 : (a.dibuat > b.dibuat ? -1 : 0); });
  return out;
}

// ---- isian tambahan per jenis kiriman (diatur admin; disimpan di properti skrip) ----
const EKP_TIPE_ISIAN_ = ['teks', 'angka', 'tanggal', 'pilihan', 'yatidak'];
function ekpKonfig_() {
  let c = {};
  try { c = JSON.parse(PropertiesService.getScriptProperties().getProperty('EKSPEDISI_ISIAN') || '{}') || {}; } catch (e) { c = {}; }
  const out = {};
  EKP_JENIS_.forEach(function (j) { out[j] = Array.isArray(c[j]) ? c[j] : []; });
  return out;
}
function ekpSimpanKonfig_(cfg) {
  cfg = cfg || {};
  const out = {};
  for (let a = 0; a < EKP_JENIS_.length; a++) {
    const j = EKP_JENIS_[a], arr = Array.isArray(cfg[j]) ? cfg[j] : [], pakai = {}, hasil = [];
    if (arr.length > 15) return { success: false, message: 'Maksimal 15 isian per jenis (' + j + ').' };
    for (let i = 0; i < arr.length; i++) {
      const f = arr[i] || {}, label = String(f.label || '').trim().slice(0, 80);
      if (!label) continue;
      const tipe = EKP_TIPE_ISIAN_.indexOf(f.tipe) === -1 ? 'teks' : f.tipe;
      let key = String(f.key || '').trim() || label.toLowerCase().replace(/[^a-z0-9]+/g, '_').replace(/^_|_$/g, '').slice(0, 30) || 'isian';
      while (pakai[key]) key += '_' + (i + 1);
      pakai[key] = true;
      const opsi = tipe === 'pilihan' ? String(Array.isArray(f.opsi) ? f.opsi.join(',') : (f.opsi || '')).split(',').map(function (x) { return x.trim().slice(0, 60); }).filter(String).slice(0, 20) : [];
      if (tipe === 'pilihan' && !opsi.length) return { success: false, message: 'Isian "' + label + '" bertipe Pilihan perlu daftar opsi.' };
      hasil.push({ key: key, label: label, tipe: tipe, wajib: f.wajib === true || f.wajib === 'true', opsi: opsi });
    }
    out[j] = hasil;
  }
  PropertiesService.getScriptProperties().setProperty('EKSPEDISI_ISIAN', JSON.stringify(out));
  return { success: true, message: 'Isian tambahan disimpan.' };
}
// nilai isian dari form -> [{k,l,v}] sesuai konfigurasi jenis; mengembalikan {error} bila ada yang wajib kosong
function ekpIsianNilai_(jenis, nilai) {
  const def = ekpKonfig_()[jenis] || [], v = nilai && typeof nilai === 'object' ? nilai : {}, hasil = [];
  for (let i = 0; i < def.length; i++) {
    const f = def[i];
    let x = String(v[f.key] === undefined || v[f.key] === null ? '' : v[f.key]).trim().slice(0, 300);
    if (f.tipe === 'yatidak') x = (x === 'Ya' || x === 'true') ? 'Ya' : 'Tidak';
    if (f.tipe === 'pilihan' && x && f.opsi.indexOf(x) === -1) return { error: 'Isian "' + f.label + '": pilihan tidak valid.' };
    if (f.tipe === 'angka' && x && isNaN(Number(String(x).replace(',', '.')))) return { error: 'Isian "' + f.label + '" harus berupa angka.' };
    if (f.wajib && !x) return { error: 'Isian "' + f.label + '" wajib diisi.' };
    if (x) hasil.push({ k: f.key, l: f.label, v: x });
  }
  return { isian: hasil };
}

function ekpValidasi_(p) {
  const arah = String(p.arah || '');
  if (arah !== 'Keluar' && arah !== 'Masuk') return 'Arah harus Keluar atau Masuk.';
  if (!normDate_(p.tanggal)) return 'Tanggal wajib diisi.';
  const items = Array.isArray(p.items) ? p.items : [];
  if (!items.length) return 'Tambahkan minimal satu barang atau dokumen yang dikirim.';
  if (items.length > 30) return 'Maksimal 30 baris kiriman.';
  for (let n = 0; n < items.length; n++) {
    const it = items[n] || {};
    if (!String(it.u || '').trim()) return 'Baris kiriman ' + (n + 1) + ': uraian wajib diisi.';
    if (!/^[1-9]\d{0,5}$/.test(String(it.q === undefined || it.q === null ? '' : it.q).trim())) return 'Baris kiriman ' + (n + 1) + ': jumlah harus bilangan bulat lebih dari 0.';
    const jn = EKP_JENIS_.indexOf(it.j) === -1 ? 'Dokumen' : it.j, iv = ekpIsianNilai_(jn, it.i);
    if (iv.error) return 'Baris kiriman ' + (n + 1) + ': ' + iv.error;
  }
  if (arah === 'Keluar' && !String(p.pihakInstansi || '').trim()) return 'Instansi tujuan wajib diisi.';
  if (arah === 'Masuk' && !String(p.pihakNama || '').trim() && !String(p.pihakInstansi || '').trim()) return 'Isi nama pengirim atau instansi pengirim.';
  if (arah === 'Masuk' && !String(p.tujuanNama || '').trim()) return 'Penerima tujuan wajib diisi.';
  if (EKP_STATUS_.indexOf(String(p.status || '')) === -1) return 'Status tidak valid.';
  const em = [p.pihakEmail, p.tujuanEmail].filter(function (x) { return String(x || '').trim(); });
  for (let i = 0; i < em.length; i++) if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(String(em[i]).trim())) return 'Format email tidak valid: ' + em[i];
  if (p.status === 'Diterima' && !String(p.ttdNama || '').trim()) return 'Nama penandatangan wajib diisi untuk status Diterima.';
  if (p.status === 'Diterima') {
    if (p.terimaTgl && !normDate_(p.terimaTgl)) return 'Tanggal diterima tidak valid.';
    if (p.terimaJam && !/^([01]\d|2[0-3]):[0-5]\d$/.test(String(p.terimaJam))) return 'Jam diterima tidak valid (format JJ:MM).';
  }
  return '';
}

function simpanEkspedisi_(p, user) {
  p = p || {};
  const salah = ekpValidasi_(p);
  if (salah) return { success: false, message: salah };
  const sh = ekpSheet_();
  const baru = !String(p.id || '').trim();
  let row = -1, lama = null;
  if (!baru) {
    row = findRowById_(sh, String(p.id), 1, false);
    if (row === -1) return { success: false, message: 'Data ekspedisi tidak ditemukan.' };
    lama = sh.getRange(row, 1, 1, EKP_HDR_.length).getValues()[0];
  }
  const tanggal = normDate_(p.tanggal);
  const id = baru ? ekpNomorBaru_(sh, p.arah, tanggal.slice(0, 4) || String(new Date().getFullYear())) : String(lama[EKP.ID]);
  const arr = baru ? new Array(EKP_HDR_.length).fill('') : lama.slice();
  const s = function (v, n) { return String(v === undefined || v === null ? '' : v).trim().slice(0, n || 200); };
  arr[EKP.ID] = id; arr[EKP.ARAH] = p.arah; arr[EKP.TGL] = tanggal;
  const items = p.items.map(function (it) {
    const jn = EKP_JENIS_.indexOf(it.j) === -1 ? 'Dokumen' : it.j;
    return { j: jn, u: s(it.u, 200), q: String(parseInt(it.q, 10)), k: s(it.k, 200), i: ekpIsianNilai_(jn, it.i).isian || [] };
  });
  const jenisSet = {}; items.forEach(function (x) { jenisSet[x.j] = true; });
  arr[EKP.ITEMS] = JSON.stringify(items); arr[EKP.ISIAN] = '';
  arr[EKP.JENIS] = Object.keys(jenisSet).length === 1 ? items[0].j : 'Campuran';
  arr[EKP.URAIAN] = items.map(function (x) { return x.u; }).join('; ').slice(0, 300);
  arr[EKP.JML] = String(items.reduce(function (a, x) { return a + Number(x.q || 0); }, 0));
  arr[EKP.P_NAMA] = s(p.pihakNama, 120); arr[EKP.P_INST] = s(p.pihakInstansi, 150); arr[EKP.P_ALAMAT] = s(p.pihakAlamat, 250);
  arr[EKP.P_TELP] = s(p.pihakTelp, 40); arr[EKP.P_EMAIL] = s(p.pihakEmail, 120).toLowerCase();
  arr[EKP.T_NAMA] = s(p.tujuanNama, 120); arr[EKP.T_EMAIL] = s(p.tujuanEmail, 120).toLowerCase();
  arr[EKP.KURIR] = s(p.kurir, 60); arr[EKP.RESI] = s(p.resi, 60); arr[EKP.BIAYA] = s(p.biaya, 30).replace(/[^0-9.,]/g, '');
  arr[EKP.NOSURAT] = s(p.nomorSurat, 80); arr[EKP.STATUS] = p.status; arr[EKP.CATATAN] = s(p.catatan, 500);
  arr[EKP.TTD_NAMA] = s(p.ttdNama, 120); arr[EKP.TTD_PERAN] = s(p.ttdPeran, 60);
  arr[EKP.PNY_NAMA] = p.arah === 'Masuk' ? s(p.penyerahNama, 120) : '';
  let ttdBaru = false;
  if (String(p.ttd || '')) {
    const fid = ekpSimpanTtd_(id, p.ttd);
    if (fid) {
      if (arr[EKP.TTD_FILE]) { try { DriveApp.getFileById(String(arr[EKP.TTD_FILE])).setTrashed(true); } catch (e) {} }
      arr[EKP.TTD_FILE] = fid; ttdBaru = true;
    }
  }
  if (p.arah === 'Masuk' && String(p.penyerahTtd || '')) {
    const fp = ekpSimpanTtd_(id + '_PENYERAH', p.penyerahTtd);
    if (fp) { if (arr[EKP.PNY_TTD]) { try { DriveApp.getFileById(String(arr[EKP.PNY_TTD])).setTrashed(true); } catch (e) {} } arr[EKP.PNY_TTD] = fp; }
  }
  if (p.status === 'Diterima' && !arr[EKP.TTD_FILE] && !p.tanpaTtd) return { success: false, message: 'Tanda tangan penerima wajib diisi untuk status Diterima (atau centang "Tanpa tanda tangan" dan isi catatan).' };
  if (p.status === 'Diterima' && !arr[EKP.TTD_FILE] && p.tanpaTtd && !String(arr[EKP.CATATAN]).trim()) return { success: false, message: 'Isi catatan sebagai alasan tidak ada tanda tangan.' };
  const kini = nowStr_();
  if (baru) { arr[EKP.OLEH] = String(user.nama || user.email); arr[EKP.DIBUAT] = kini; arr[EKP.BERKAS] = '[]'; }
  if (p.status === 'Diterima') {
    const nw = kini.split(' '), tg = normDate_(p.terimaTgl) || nw[0], jm = /^\d\d:\d\d$/.test(String(p.terimaJam || '')) ? String(p.terimaJam) : (lama && String(lama[EKP.DITERIMA]) ? String(lama[EKP.DITERIMA]).slice(11, 16) : nw[1].slice(0, 5));
    arr[EKP.DITERIMA] = tg + ' ' + jm;
  }
  arr[EKP.DIPERBARUI] = kini;
  const riw = ekpRiwayat_(baru ? [] : lynJson_(arr[EKP.RIWAYAT], []), user, baru ? 'Dicatat' : 'Diubah', (lama && String(lama[EKP.STATUS]) !== p.status ? String(lama[EKP.STATUS]) + ' → ' + p.status : '') + (ttdBaru ? ' · tanda tangan direkam' : ''));
  arr[EKP.RIWAYAT] = JSON.stringify(riw);
  if (baru) { sh.appendRow(arr); } else { sh.getRange(row, 1, 1, EKP_HDR_.length).setValues([arr]); }
  return { success: true, message: baru ? 'Ekspedisi ' + id + ' dicatat.' : 'Perubahan ' + id + ' disimpan.', id: id, status: p.status, baru: baru };
}

function ubahStatusEkspedisi_(id, status, catatan, user) {
  if (['Dicatat', 'Dalam Pengiriman', 'Gagal'].indexOf(status) === -1) return { success: false, message: 'Status ini diubah lewat form penerimaan.' };
  const b = ekpBaris_(id);
  if (!b) return { success: false, message: 'Data ekspedisi tidak ditemukan.' };
  if (String(b.data[EKP.ARAH]) === 'Masuk' && status === 'Dalam Pengiriman') return { success: false, message: 'Barang masuk tidak memakai status Dalam Pengiriman.' };
  const lama = String(b.data[EKP.STATUS]);
  b.data[EKP.STATUS] = status; b.data[EKP.DIPERBARUI] = nowStr_();
  b.data[EKP.RIWAYAT] = JSON.stringify(ekpRiwayat_(lynJson_(b.data[EKP.RIWAYAT], []), user, 'Status', lama + ' → ' + status + (catatan ? ' · ' + catatan : '')));
  b.sheet.getRange(b.row, 1, 1, EKP_HDR_.length).setValues([b.data]);
  return { success: true, message: id + ': ' + status + '.' };
}

function hapusEkspedisi_(id) {
  const b = ekpBaris_(id);
  if (!b) return { success: false, message: 'Data ekspedisi tidak ditemukan.' };
  const o = ekpObj_(b.data);
  if (String(b.data[EKP.TTD_FILE])) { try { DriveApp.getFileById(String(b.data[EKP.TTD_FILE])).setTrashed(true); } catch (e) {} }
  if (String(b.data[EKP.PNY_TTD])) { try { DriveApp.getFileById(String(b.data[EKP.PNY_TTD])).setTrashed(true); } catch (e) {} }
  o.berkas.forEach(function (x) { try { DriveApp.getFileById(x.id).setTrashed(true); } catch (e) {} });
  b.sheet.deleteRow(b.row);
  return { success: true, message: 'Data ' + id + ' dihapus.' };
}

function ekpUnggah_(user, id, nama, mime, b64) {
  const b = ekpBaris_(id);
  if (!b) return { success: false, message: 'Data ekspedisi tidak ditemukan.' };
  nama = String(nama || 'berkas').replace(/[\\\/:*?"<>|]/g, '_').slice(0, 120);
  const ext = (nama.split('.').pop() || '').toLowerCase();
  if (EKP_EXT_.split(',').indexOf(ext) === -1) return { success: false, message: 'Format .' + ext + ' tidak diizinkan. Gunakan: ' + EKP_EXT_.replace(/,/g, ', ') + '.' };
  const bytes = Utilities.base64Decode(String(b64 || ''));
  if (!bytes.length) return { success: false, message: 'Berkas kosong.' };
  if (bytes.length > EKP_MAKS_BERKAS_MB_ * 1024 * 1024) return { success: false, message: 'Ukuran berkas melebihi ' + EKP_MAKS_BERKAS_MB_ + ' MB.' };
  if (ext === 'pdf' && !bytesCocok_(bytes, [0x25, 0x50, 0x44, 0x46])) return { success: false, message: 'Berkas bukan PDF yang valid.' };
  const berkas = lynJson_(b.data[EKP.BERKAS], []);
  if (berkas.length >= 10) return { success: false, message: 'Maksimal 10 berkas per ekspedisi.' };
  const f = ekpFolder_().createFile(Utilities.newBlob(bytes, String(mime || 'application/octet-stream'), id + '_' + nama));
  berkas.push({ id: f.getId(), nama: nama, mime: String(mime || ''), ukuran: bytes.length });
  b.data[EKP.BERKAS] = JSON.stringify(berkas); b.data[EKP.DIPERBARUI] = nowStr_();
  b.data[EKP.RIWAYAT] = JSON.stringify(ekpRiwayat_(lynJson_(b.data[EKP.RIWAYAT], []), user, 'Berkas', 'Unggah ' + nama));
  b.sheet.getRange(b.row, 1, 1, EKP_HDR_.length).setValues([b.data]);
  return { success: true, message: 'Berkas diunggah.', berkas: berkas };
}
function ekpHapusBerkas_(user, id, fileId) {
  const b = ekpBaris_(id);
  if (!b) return { success: false, message: 'Data ekspedisi tidak ditemukan.' };
  const berkas = lynJson_(b.data[EKP.BERKAS], []);
  const x = berkas.filter(function (f) { return f.id === fileId; })[0];
  if (!x) return { success: false, message: 'Berkas tidak ditemukan.' };
  try { DriveApp.getFileById(fileId).setTrashed(true); } catch (e) {}
  const sisa = berkas.filter(function (f) { return f.id !== fileId; });
  b.data[EKP.BERKAS] = JSON.stringify(sisa); b.data[EKP.DIPERBARUI] = nowStr_();
  b.data[EKP.RIWAYAT] = JSON.stringify(ekpRiwayat_(lynJson_(b.data[EKP.RIWAYAT], []), user, 'Berkas', 'Hapus ' + x.nama));
  b.sheet.getRange(b.row, 1, 1, EKP_HDR_.length).setValues([b.data]);
  return { success: true, message: 'Berkas dihapus.', berkas: sisa };
}
function ekpAmbilBerkas_(id, fileId) {
  const b = ekpBaris_(id);
  if (!b) return { success: false, message: 'Data ekspedisi tidak ditemukan.' };
  const x = lynJson_(b.data[EKP.BERKAS], []).filter(function (f) { return f.id === fileId; })[0];
  if (!x) return { success: false, message: 'Berkas tidak ditemukan.' };
  const blob = DriveApp.getFileById(fileId).getBlob();
  return { success: true, nama: x.nama, mime: x.mime || blob.getContentType(), b64: Utilities.base64Encode(blob.getBytes()) };
}

// ---------- bukti PDF & email ----------
function ekpPeranTeks_(p) {
  const m = { Pejabat: 'Pejabat penerima', Petugas: 'Petugas penerima', Penerima: 'Penerima' };
  return p ? (m[p] || p) : 'Penerima';
}
function ekpHtmlBukti_(o, ttdB64, pnyB64) {
  const E = escapeHtml_, k = emailKonfig_(), keluar = o.arah === 'Keluar', W = k.warna;
  const fgHdr = emailLuma_(W) > 0.6 ? '#1a202c' : '#ffffff', subHdr = emailLuma_(W) > 0.6 ? '#2d3748' : emailCampur_(W, 0.78);
  const tint = emailCampur_(W, 0.93), garis = '#d9dde8', F = 'font-family:Arial,Helvetica,sans-serif;font-size:11pt;';
  const ukuran = function (px) { return 'font-size:' + px + 'pt;'; };
  const baris = function (a, b) { return b ? '<tr><td style="' + F + 'width:30%;color:#5b6475;padding:5px 8px;vertical-align:top;">' + E(a) + '</td><td style="' + F + 'padding:5px 8px;vertical-align:top;color:#111827;">' + E(b) + '</td></tr>' : ''; };
  const sub = function (t) { return '<table width="100%" cellpadding="0" cellspacing="0" style="margin:14px 0 4px;"><tr><td style="' + F + 'font-weight:bold;color:' + W + ';border-bottom:2px solid ' + W + ';padding:0 0 3px;letter-spacing:.4px;">' + E(t.toUpperCase()) + '</td></tr></table>'; };
  const th = 'style="' + F + 'background:' + W + ';color:' + fgHdr + ';font-weight:bold;text-align:center;vertical-align:middle;border:1px solid ' + W + ';padding:7px 6px;"';
  const tdc = function (z, c) { return 'style="' + F + 'border:1px solid ' + garis + ';padding:6px 6px;vertical-align:top;background:' + (z ? tint : '#ffffff') + ';' + (c ? 'text-align:center;' : '') + '"'; };
  const tabel = '<table width="100%" cellpadding="0" cellspacing="0" style="border-collapse:collapse;margin-top:4px;"><tr><td ' + th + ' width="6%">No</td><td ' + th + ' width="14%">Jenis</td><td ' + th + '>Uraian</td><td ' + th + ' width="11%">Jumlah</td><td ' + th + ' width="28%">Keterangan</td></tr>' +
    (o.items || []).map(function (x, n) {
      const z = n % 2 === 1, ket = [x.k].concat((x.i || []).map(function (y) { return y.l + ': ' + y.v; })).filter(function (q) { return String(q || '').trim(); }).map(E).join('<br>');
      return '<tr><td ' + tdc(z, true) + '>' + (n + 1) + '</td><td ' + tdc(z) + '>' + E(x.j) + '</td><td ' + tdc(z) + '>' + E(x.u) + '</td><td ' + tdc(z, true) + '>' + E(x.q) + '</td><td ' + tdc(z) + '>' + ket + '</td></tr>';
    }).join('') + '</table>';
  const kotakTtd = function (judulTtd, b64, nama, peran, tambah) {
    return '<td width="50%" style="' + F + 'text-align:center;vertical-align:bottom;"><div style="' + F + 'color:#5b6475;">' + E(judulTtd) + '</div><div style="height:84px;">' + (b64 ? '<img src="data:image/png;base64,' + b64 + '" style="height:80px;">' : '') + '</div>' +
      '<div style="' + F + 'font-weight:bold;border-top:1px solid #333;padding-top:4px;display:inline-block;min-width:190px;">' + E(nama || '-') + '</div><div style="' + F + 'color:#5b6475;">' + E(peran) + '</div>' + (tambah ? '<div style="' + F + ukuran(9) + 'color:#7a8294;">' + E(tambah) + '</div>' : '') + '</td>';
  };
  const waktu = o.diterima ? ekpTglIndo_(o.diterima) : '';
  const ttdBlok = '<table width="100%" cellpadding="0" cellspacing="0" style="margin-top:24px;"><tr>' +
    ((!keluar && (o.penyerahNama || pnyB64)) ? kotakTtd('Pengirim / pengantar', pnyB64, o.penyerahNama, '', '') : '<td width="50%"></td>') +
    kotakTtd('Penerima', ttdB64, o.ttdNama, ekpPeranTeks_(o.ttdPeran), waktu) + '</tr></table>';
  const stWarna = { Diterima: ['#e7f6ee', '#14663a'], Gagal: ['#fdecec', '#b42318'], 'Dalam Pengiriman': ['#fff7e6', '#7a4b00'], Dicatat: [tint, W] }[o.status] || [tint, W];
  const logo = '<td width="46" style="vertical-align:middle;"><div style="' + F + 'width:36px;height:36px;line-height:36px;text-align:center;background:#ffffff;color:' + W + ';font-weight:bold;font-size:15pt;">' + E(String(k.nama || 'S').charAt(0).toUpperCase()) + '</div></td>';
  return '<html><head><meta charset="utf-8"><title>' + E((keluar ? 'Bukti pengiriman ' : 'Bukti penerimaan ') + o.id) + '</title></head><body style="' + F + 'color:#111827;margin:0;padding:0;">' +
    '<table width="100%" cellpadding="0" cellspacing="0" style="background:' + W + ';"><tr><td width="24"></td>' + logo + '<td style="padding:14px 0;vertical-align:middle;"><div style="' + F + 'color:' + fgHdr + ';font-weight:bold;font-size:15pt;">' + E(k.nama) + '</div>' +
    ((k.header || k.tagline) ? '<div style="' + F + 'color:' + subHdr + ';font-size:10pt;">' + E(k.header || k.tagline) + '</div>' : '') + '</td><td align="right" style="vertical-align:middle;' + F + 'color:' + subHdr + ';font-size:10pt;letter-spacing:1px;">' + (keluar ? 'EKSPEDISI KELUAR' : 'EKSPEDISI MASUK') + '</td><td width="24"></td></tr></table>' +
    '<div style="padding:18px 30px 22px;">' +
    '<div style="' + F + 'text-align:center;font-weight:bold;font-size:18pt;color:#111827;">' + (keluar ? 'Bukti Pengiriman' : 'Bukti Penerimaan') + '</div>' +
    '<div style="' + F + 'text-align:center;color:#5b6475;margin:3px 0 4px;">Nomor <b style="color:' + W + ';">' + E(o.id) + '</b> &nbsp;·&nbsp; ' + E(ekpTglIndo_(o.tanggal)) + '</div>' +
    '<div style="text-align:center;margin:0 0 6px;"><span style="' + F + 'background:' + stWarna[0] + ';color:' + stWarna[1] + ';border:1px solid ' + stWarna[1] + ';padding:2px 14px;font-weight:bold;font-size:10pt;">' + E(String(o.status).toUpperCase()) + '</span></div>' +
    sub(keluar ? 'Instansi tujuan' : 'Pengirim') + '<table width="100%" cellpadding="0" cellspacing="0" style="background:' + tint + ';">' +
    (keluar ? baris('Instansi', o.pihakInstansi) + baris('Alamat', o.pihakAlamat) + baris('Telepon', o.pihakTelp) + baris('Ditujukan kepada', o.pihakNama)
            : baris('Instansi', o.pihakInstansi) + baris('Nama pengirim', o.pihakNama) + baris('Alamat', o.pihakAlamat) + baris('Telepon', o.pihakTelp) + baris('Diterima untuk', o.tujuanNama)) + '</table>' +
    sub('Daftar kiriman') + tabel +
    sub('Keterangan serah terima') + '<table width="100%" cellpadding="0" cellspacing="0">' + baris('Surat terkait', o.nomorSurat) + baris('Ekspedisi', (o.kurir || '') + (o.resi ? ' · resi ' + o.resi : '')) +
    baris('Waktu diterima', waktu) + baris('Catatan', o.catatan) + '</table>' +
    ttdBlok + tteBlokHtml_('E', o.id, tteKanonikEkp_(o), o.oleh, o.diperbarui || o.dibuat) +
    '<table width="100%" cellpadding="0" cellspacing="0" style="margin-top:26px;border-top:1px solid ' + garis + ';"><tr><td style="' + F + 'font-size:9pt;color:#7a8294;padding-top:6px;">Dicetak dari ' + E(k.nama) + ' · ' + E(ekpTglIndo_(nowStr_())) + '</td><td align="right" style="' + F + 'font-size:9pt;color:#7a8294;padding-top:6px;">' + E(o.id) + '</td></tr></table>' +
    '</div></body></html>';
}
function ekpFileB64_(id, tag) {
  if (!id) return '';
  try { return Utilities.base64Encode(DriveApp.getFileById(id).getBlob().getBytes()); } catch (e) { logError_('ekpBukti_' + tag, e); return ''; }
}
function ekpBuktiBlob_(o, ttdFileId, pnyFileId) {
  const b64 = ekpFileB64_(ttdFileId, 'ttd'), pny = ekpFileB64_(pnyFileId, 'pny');
  const nama = 'Bukti_' + o.id + '.pdf';
  try {
    return Utilities.newBlob(ekpHtmlBukti_(o, b64, pny), 'text/html', 'bukti.html').getAs('application/pdf').setName(nama);
  } catch (e) {
    logError_('ekpBukti_pdf', e);
    return Utilities.newBlob(ekpHtmlBukti_(o, '', ''), 'text/html', 'bukti.html').getAs('application/pdf').setName(nama);
  }
}
function ekpEmailBukti_(id, jenisKirim) {   // jenisKirim: 'pihak' (tanda terima ke penerima/pengirim) | 'tujuan' (pemberitahuan ke penerima tujuan)
  const b = ekpBaris_(id);
  if (!b) return { success: false, message: 'Data ekspedisi tidak ditemukan.' };
  const o = ekpObj_(b.data), keluar = o.arah === 'Keluar';
  const to = jenisKirim === 'tujuan' ? o.tujuanEmail : o.pihakEmail;
  if (!to) return { success: false, message: 'Alamat email ' + (jenisKirim === 'tujuan' ? 'penerima tujuan' : (keluar ? 'penerima' : 'pengirim')) + ' belum diisi.' };
  const sapa = jenisKirim === 'tujuan' ? o.tujuanNama : (o.pihakNama || o.pihakInstansi);
  const diterima = o.status === 'Diterima';
  let judul, intro;
  if (jenisKirim === 'tujuan') { judul = 'Ada kiriman untuk Anda: ' + o.id; intro = 'Kiriman "' + ekpItemsTeks_(o) + '" dari ' + (o.pihakInstansi || o.pihakNama) + ' telah diterima oleh ' + (o.ttdNama || 'petugas') + '.'; }
  else if (keluar) { judul = diterima ? 'Tanda terima kiriman ' + o.id : 'Kiriman ' + o.id + ' sedang diproses'; intro = diterima ? 'Terima kasih. Kiriman "' + ekpItemsTeks_(o) + '" telah diterima oleh ' + (o.ttdNama || 'penerima') + (o.ttdPeran ? ' (' + ekpPeranTeks_(o.ttdPeran) + ')' : '') + '. Bukti terlampir.' : 'Kiriman "' + ekpItemsTeks_(o) + '" untuk Anda berstatus ' + o.status + '.' + (o.resi ? ' Nomor resi ' + o.resi + '.' : ''); }
  else { judul = 'Tanda terima penerimaan ' + o.id; intro = 'Kiriman "' + ekpItemsTeks_(o) + '" dari Anda telah kami terima dan ditandatangani oleh ' + (o.ttdNama || 'petugas') + '. Bukti terlampir.'; }
  const tahap = keluar ? { daftar: ['Dicatat', 'Dikirim', 'Diterima'], aktif: o.status === 'Diterima' ? 3 : (o.status === 'Dalam Pengiriman' ? 2 : 1) } : null;
  const detail = [['Nomor', o.id], ['Arah', keluar ? 'Pengiriman keluar' : 'Penerimaan masuk'], ['Tanggal', o.tanggal], [keluar ? 'Instansi tujuan' : 'Pengirim', (o.pihakInstansi || o.pihakNama) + (o.pihakInstansi && o.pihakNama ? ' (u.p. ' + o.pihakNama + ')' : '')],
    ['Daftar kiriman', ekpItemsTeks_(o)]].concat([['Ekspedisi', (o.kurir || '') + (o.resi ? ' · ' + o.resi : '')], ['Surat terkait', o.nomorSurat], ['Waktu diterima', o.diterima ? ekpTglIndo_(o.diterima) : ''], ['Ditandatangani oleh', o.ttdNama + (o.ttdPeran ? ' (' + ekpPeranTeks_(o.ttdPeran) + ')' : '')]])
    .filter(function (r) { return String(r[1] || '').trim(); });
  let lamp = null;
  try { lamp = ekpBuktiBlob_(o, String(b.data[EKP.TTD_FILE] || ''), String(b.data[EKP.PNY_TTD] || '')); } catch (e) { logError_('ekpEmailBukti_lampiran', e); }
  const ok = lynEmail_(to, judul, sapa, intro, 'Simpan email ini sebagai bukti.', lamp, { kategori: 'Ekspedisi', lencana: { teks: diterima ? 'Diterima' : o.status, tipe: diterima ? 'ok' : 'info' }, detail: detail, tahap: tahap });
  if (ok && jenisKirim === 'pihak') { b.sheet.getRange(b.row, EKP.EMAIL + 1).setValue('Y'); }
  return { success: !!ok, message: ok ? 'Email terkirim ke ' + to + '.' : 'Email gagal dikirim.' };
}
function buktiEkspedisi_(id) {
  const b = ekpBaris_(id);
  if (!b) return { success: false, message: 'Data ekspedisi tidak ditemukan.' };
  const blob = ekpBuktiBlob_(ekpObj_(b.data), String(b.data[EKP.TTD_FILE] || ''), String(b.data[EKP.PNY_TTD] || ''));
  return { success: true, nama: blob.getName(), mime: 'application/pdf', b64: Utilities.base64Encode(blob.getBytes()) };
}
function ttdEkspedisi_(id) {
  const b = ekpBaris_(id);
  if (!b || !String(b.data[EKP.TTD_FILE])) return { success: false, message: 'Tanda tangan tidak ada.' };
  return { success: true, b64: Utilities.base64Encode(DriveApp.getFileById(String(b.data[EKP.TTD_FILE])).getBlob().getBytes()) };
}

// ---------- API publik ----------
function getListEkspedisi(token) { requireMenu_(token, ['ekspedisi']); return getListEkspedisi_(); }
function pratinjauEkspedisi(token, id) {
  requireMenu_(token, ['ekspedisi']);
  const b = ekpBaris_(String(id || ''));
  if (!b) return { success: false, message: 'Ekspedisi tidak ditemukan.' };
  const o = ekpObj_(b.data);
  return { success: true, id: o.id, html: ekpHtmlBukti_(o, ekpFileB64_(String(b.data[EKP.TTD_FILE] || ''), 'ttd'), ekpFileB64_(String(b.data[EKP.PNY_TTD] || ''), 'pny')) };
}
function getEkspedisiKonfig(token) { requireMenu_(token, ['ekspedisi']); return { jenis: EKP_JENIS_, isian: ekpKonfig_() }; }
function simpanEkspedisiKonfig(token, cfg) {
  const user = requireAdmin_(token);
  return auditCall_(user, 'simpanEkspedisiKonfig', [], function () { return runLocked_(function () { return ekpSimpanKonfig_(cfg); }); });
}
function simpanEkspedisi(token, p) {
  const user = requireWrite_(token, ['ekspedisi']);
  const res = auditCall_(user, 'simpanEkspedisi', [{ id: p && p.id, nama: p && p.pihakNama }], function () { return runLocked_(function () { return simpanEkspedisi_(p, user); }); });
  if (res && res.success) {   // email dikirim di luar kunci
    res.email = '';
    try {
      if (p.kirimEmailPihak && String(p.pihakEmail || '').trim()) { const r = ekpEmailBukti_(res.id, 'pihak'); res.email += r.message + ' '; }
      if (p.kirimEmailTujuan && String(p.tujuanEmail || '').trim()) { const r2 = ekpEmailBukti_(res.id, 'tujuan'); res.email += r2.message; }
    } catch (e) { logError_('simpanEkspedisi_email', e); res.email = 'Email gagal dikirim.'; }
  }
  return res;
}
function ubahStatusEkspedisi(token, id, status, catatan) {
  const user = requireWrite_(token, ['ekspedisi']);
  return auditCall_(user, 'ubahStatusEkspedisi', [id, status], function () { return runLocked_(function () { return ubahStatusEkspedisi_(id, status, catatan, user); }); });
}
function hapusEkspedisi(token, id) {
  const user = requireWrite_(token, ['ekspedisi']);
  return auditCall_(user, 'hapusEkspedisi', [id], function () { return runLocked_(function () { return hapusEkspedisi_(id); }); });
}
function unggahBerkasEkspedisi(token, id, nama, mime, b64) {
  const user = requireWrite_(token, ['ekspedisi']);
  return auditCall_(user, 'unggahBerkasEkspedisi', [id, nama], function () { return runLocked_(function () { return ekpUnggah_(user, id, nama, mime, b64); }); });
}
function hapusBerkasEkspedisi(token, id, fileId) {
  const user = requireWrite_(token, ['ekspedisi']);
  return auditCall_(user, 'hapusBerkasEkspedisi', [id, fileId], function () { return runLocked_(function () { return ekpHapusBerkas_(user, id, fileId); }); });
}
function ambilBerkasEkspedisi(token, id, fileId) { requireMenu_(token, ['ekspedisi']); return ekpAmbilBerkas_(id, fileId); }
function buktiEkspedisi(token, id) { requireMenu_(token, ['ekspedisi']); return buktiEkspedisi_(id); }
function ttdEkspedisi(token, id) { requireMenu_(token, ['ekspedisi']); return ttdEkspedisi_(id); }
function kirimEmailEkspedisi(token, id, jenis) {
  requireWrite_(token, ['ekspedisi']);
  return ekpEmailBukti_(id, jenis === 'tujuan' ? 'tujuan' : 'pihak');
}


// ==========================================================================================
//  PEMINJAMAN ASET  —  katalog (model) > unit berkode; pengajuan > persetujuan > serah terima > pengembalian
//  Menu: aset-pinjam (semua akun login) | aset-antrean (petugas) | aset-kelola (master aset). Admin/Superadmin otomatis punya semua.
// ==========================================================================================
const ASM_SHEET_ = 'Aset_Model', ASU_SHEET_ = 'Aset_Unit', PJM_SHEET_ = 'Aset_Pinjam';
const ASM_HDR_ = ['ID', 'Nama', 'Kategori', 'Tipe', 'Deskripsi', 'Maks Hari', 'Perlu Persetujuan', 'Jaminan', 'Pemohon', 'Isian (JSON)', 'Aktif', 'Diperbarui'];
const ASM = { ID: 0, NAMA: 1, KAT: 2, TIPE: 3, DESK: 4, MAKS: 5, SETUJU: 6, JAMIN: 7, PEMOHON: 8, ISIAN: 9, AKTIF: 10, UPD: 11 };
const ASU_HDR_ = ['Kode', 'Model ID', 'Nama / Judul', 'Serial', 'Lokasi', 'Kondisi', 'Tahun', 'Akses', 'Status', 'Catatan', 'Diperbarui'];
const ASU = { KODE: 0, MODEL: 1, NAMA: 2, SERIAL: 3, LOK: 4, KOND: 5, TAHUN: 6, AKSES: 7, STATUS: 8, CAT: 9, UPD: 10 };
const PJM_HDR_ = ['Nomor', 'Email Pemohon', 'Nama Pemohon', 'Jenis Pemohon', 'Kontak', 'Diajukan Oleh', 'Keperluan', 'Tgl Ambil', 'Tgl Kembali', 'Item (JSON)', 'Isian (JSON)', 'Status',
  'Disetujui Oleh', 'Disetujui Waktu', 'Diserahkan Oleh', 'Diserahkan Waktu', 'Jaminan Diterima', 'Kondisi Awal', 'Dikembalikan Oleh', 'Dikembalikan Waktu', 'Kondisi Akhir (JSON)',
  'Catatan', 'Alasan', 'Riwayat (JSON)', 'Dibuat', 'Diperbarui', 'Bypass', 'Tempat Kegiatan', 'Foto Jaminan (JSON)', 'Paket'];
const PJM = { NOMOR: 0, EMAIL: 1, NAMA: 2, JENIS: 3, KONTAK: 4, OLEH: 5, KEP: 6, AMBIL: 7, KEMBALI: 8, ITEM: 9, ISIAN: 10, STATUS: 11, SETUJU_OLEH: 12, SETUJU_W: 13, SERAH_OLEH: 14, SERAH_W: 15,
  JAMINAN: 16, KOND_AWAL: 17, KEMB_OLEH: 18, KEMB_W: 19, KOND_AKHIR: 20, CATATAN: 21, ALASAN: 22, RIWAYAT: 23, DIBUAT: 24, UPD: 25, BYPASS: 26, TEMPAT: 27, FOTO: 28, PAKET: 29 };
const PJM_ST_ = { AJU: 'Diajukan', SETUJU: 'Disetujui', SERAH: 'Diserahkan', SELESAI: 'Selesai', TOLAK: 'Ditolak', BATAL: 'Dibatalkan' };
const AS_ISIAN_TIPE_ = ['teks', 'angka', 'tanggal', 'pilihan', 'yatidak'];

function asM_() { return lynSheet_(ASM_SHEET_, ASM_HDR_); }
function asU_() { return lynSheet_(ASU_SHEET_, ASU_HDR_); }
function asP_() {
  const sh = lynSheet_(PJM_SHEET_, PJM_HDR_);
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('ASET_FMT') !== '1') {   // kolom waktu dan kontak berformat teks agar tidak diubah Sheets menjadi tanggal/angka
    try { [PJM.KONTAK, PJM.SETUJU_W, PJM.SERAH_W, PJM.KEMB_W, PJM.DIBUAT, PJM.UPD].forEach(function (c) { sh.getRange(1, c + 1, sh.getMaxRows(), 1).setNumberFormat('@'); }); props.setProperty('ASET_FMT', '1'); } catch (e) { logError_('asFormat', e); }
  }
  return sh;
}
function asFolder_() {
  const props = PropertiesService.getScriptProperties(), id = props.getProperty('ASET_FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder('SIMRAPAT - Peminjaman Aset (PRIBADI - jangan dibagikan)');
  props.setProperty('ASET_FOLDER_ID', f.getId());
  return f;
}
function asHariIni_() { return Utilities.formatDate(nowDate_(), Session.getScriptTimeZone(), 'yyyy-MM-dd'); }
function asTglOk_(s) { return /^\d{4}-\d{2}-\d{2}$/.test(String(s || '')) && !isNaN(new Date(String(s) + 'T00:00:00Z').getTime()); }
function asSelisih_(a, b) { return Math.round((new Date(b + 'T00:00:00Z') - new Date(a + 'T00:00:00Z')) / 86400000); }
function asStaf_(user) { return hasMenu_(user, ['aset-antrean']); }
function asKelola_(user) { return hasMenu_(user, ['aset-kelola']); }
function asS_(v, n) { return String(v === undefined || v === null ? '' : v).trim().slice(0, n || 200); }

function asModelObj_(r) {
  return { id: String(r[ASM.ID]), nama: String(r[ASM.NAMA]), kategori: String(r[ASM.KAT] || ''), tipe: String(r[ASM.TIPE]) === 'Dokumen' ? 'Dokumen' : 'Barang', deskripsi: String(r[ASM.DESK] || ''),
    maks: Number(r[ASM.MAKS]) || 3, setuju: String(r[ASM.SETUJU]).toUpperCase() !== 'N', jaminan: String(r[ASM.JAMIN] || ''),
    pemohon: String(r[ASM.PEMOHON] || '').split(',').map(function (s) { return s.trim(); }).filter(function (s) { return s; }), isian: lynJson_(r[ASM.ISIAN], []),
    aktif: String(r[ASM.AKTIF]).toUpperCase() !== 'N' };
}
function asUnitObj_(r) {
  return { kode: String(r[ASU.KODE]), model: String(r[ASU.MODEL]), nama: String(r[ASU.NAMA] || ''), serial: String(r[ASU.SERIAL] || ''), lokasi: String(r[ASU.LOK] || ''), kondisi: String(r[ASU.KOND] || ''),
    tahun: String(r[ASU.TAHUN] || ''), akses: String(r[ASU.AKSES]) === 'Terbatas' ? 'Terbatas' : 'Biasa', status: String(r[ASU.STATUS] || 'Aktif'), catatan: String(r[ASU.CAT] || '') };
}
function asBaca_(sh, ctor, kolomId) {
  const v = bacaSemua_(sh), out = [];
  for (let i = 1; i < v.length; i++) if (String(v[i][kolomId]).trim()) out.push(ctor(v[i]));
  return out;
}
function asModels_() { return asBaca_(asM_(), asModelObj_, ASM.ID); }
function asUnits_() { return asBaca_(asU_(), asUnitObj_, ASU.KODE); }
function asPObj_(r) {
  const st = String(r[PJM.STATUS]), kembali = normDate_(r[PJM.KEMBALI]);
  return { nomor: String(r[PJM.NOMOR]), email: String(r[PJM.EMAIL] || ''), nama: String(r[PJM.NAMA] || ''), jenis: String(r[PJM.JENIS] || ''), kontak: String(r[PJM.KONTAK] || ''), oleh: String(r[PJM.OLEH] || ''),
    keperluan: String(r[PJM.KEP] || ''), ambil: normDate_(r[PJM.AMBIL]), kembali: kembali, item: lynJson_(r[PJM.ITEM], []), isian: lynJson_(r[PJM.ISIAN], {}), status: st,
    terlambat: st === PJM_ST_.SERAH && kembali && kembali < asHariIni_(), setujuOleh: String(r[PJM.SETUJU_OLEH] || ''), setujuW: ekpWaktu_(r[PJM.SETUJU_W], true),
    serahOleh: String(r[PJM.SERAH_OLEH] || ''), serahW: ekpWaktu_(r[PJM.SERAH_W], true), jaminan: String(r[PJM.JAMINAN] || ''), kondAwal: String(r[PJM.KOND_AWAL] || ''),
    kembOleh: String(r[PJM.KEMB_OLEH] || ''), kembW: ekpWaktu_(r[PJM.KEMB_W], true), kondAkhir: lynJson_(r[PJM.KOND_AKHIR], []), catatan: String(r[PJM.CATATAN] || ''), alasan: String(r[PJM.ALASAN] || ''),
    riwayat: lynJson_(r[PJM.RIWAYAT], []), dibuat: ekpWaktu_(r[PJM.DIBUAT], true), bypass: lynYa_(r[PJM.BYPASS]),
    tempat: String(r[PJM.TEMPAT] || ''), paket: String(r[PJM.PAKET] || ''), adaFoto: !!lynJson_(r[PJM.FOTO], null) };
}
function asPinjamBaris_(nomor) {
  const sh = asP_(), row = findRowById_(sh, nomor, 1, false);
  if (row === -1) return null;
  return { sheet: sh, row: row, data: sh.getRange(row, 1, 1, PJM_HDR_.length).getValues()[0] };
}
function asTulis_(b) { b.data[PJM.UPD] = nowStr_(); b.sheet.getRange(b.row, 1, 1, PJM_HDR_.length).setValues([b.data]); }
function asRiw_(b, user, aksi, cat) {
  const a = lynJson_(b.data[PJM.RIWAYAT], []);
  a.push({ w: nowStr_(), oleh: String(user && (user.nama || user.email) || 'Sistem'), aksi: aksi, cat: String(cat || '').slice(0, 300) });
  b.data[PJM.RIWAYAT] = JSON.stringify(a.slice(-40));
}

// pemakaian pada rentang [tA,tB]: stok model terpakai + unit yang sedang terikat
function asPakai_(tA, tB, kecuali) {
  const used = {}, unitBusy = {}, hari = asHariIni_(), v = bacaSemua_(asP_());
  for (let i = 1; i < v.length; i++) {
    const r = v[i], st = String(r[PJM.STATUS]);
    if (st !== PJM_ST_.SETUJU && st !== PJM_ST_.SERAH) continue;
    if (kecuali && String(r[PJM.NOMOR]) === kecuali) continue;
    const a = normDate_(r[PJM.AMBIL]); let b = normDate_(r[PJM.KEMBALI]);
    if (st === PJM_ST_.SERAH && b < hari) b = hari;
    if (a > tB || b < tA) continue;
    lynJson_(r[PJM.ITEM], []).forEach(function (it) {
      used[it.m] = (used[it.m] || 0) + (Number(it.q) || 0);
      (it.u || []).forEach(function (k) { unitBusy[k] = true; });
    });
  }
  return { used: used, unitBusy: unitBusy };
}

function asKatalog_(user, tA, tB) {
  const kat = lynKategoriDari_(user.email), staf = asStaf_(user) || isAdm_(user.role);
  const models = asModels_().filter(function (m) { return m.aktif; });
  const units = asUnits_();
  const pk = (asTglOk_(tA) && asTglOk_(tB) && tA <= tB) ? asPakai_(tA, tB, '') : { used: {}, unitBusy: {} };
  return models.map(function (m) {
    const us = units.filter(function (u) { return u.model === m.id && u.status === 'Aktif'; });
    const boleh = !m.pemohon.length || staf || (kat && m.pemohon.indexOf(kat) !== -1);
    const o = { id: m.id, nama: m.nama, kategori: m.kategori, tipe: m.tipe, deskripsi: m.deskripsi, maks: m.maks, setuju: m.setuju, jaminan: m.jaminan, isian: m.isian, pemohon: m.pemohon,
      boleh: boleh, total: us.length, sisa: Math.max(0, us.length - (pk.used[m.id] || 0)) };
    if (m.tipe === 'Dokumen') o.unit = us.map(function (u) { return { kode: u.kode, nama: u.nama, lokasi: u.lokasi, akses: u.akses, tahun: u.tahun, bebas: !pk.unitBusy[u.kode] }; });
    return o;
  });
}

function asNomorBaru_(sh, tahun) {
  const pre = 'PJM-' + tahun + '-', last = sh.getLastRow();
  let maks = 0;
  if (last >= 2) sh.getRange(2, 1, last - 1, 1).getValues().forEach(function (r) { const s = String(r[0]); if (s.indexOf(pre) === 0) { const n = parseInt(s.slice(pre.length), 10); if (n > maks) maks = n; } });
  return pre + ('0000' + (maks + 1)).slice(-4);
}

function asValidasiIsian_(m, nilai) {
  const out = {};
  for (let i = 0; i < m.isian.length; i++) {
    const f = m.isian[i];
    let v = nilai && nilai[f.key] !== undefined ? String(nilai[f.key]).trim().slice(0, 300) : '';
    if (f.tipe === 'yatidak' && v === '') v = 'Tidak';
    if (f.wajib && !v) return { galat: 'Isian "' + f.label + '" untuk ' + m.nama + ' wajib diisi.' };
    if (v && f.tipe === 'angka' && isNaN(Number(v))) return { galat: 'Isian "' + f.label + '" harus berupa angka.' };
    if (v && f.tipe === 'tanggal' && !asTglOk_(v)) return { galat: 'Isian "' + f.label + '" harus berupa tanggal.' };
    if (v && f.tipe === 'pilihan' && (f.opsi || []).indexOf(v) === -1) return { galat: 'Pilihan "' + f.label + '" tidak valid.' };
    if (v) out[f.key] = v;
  }
  return { nilai: out };
}

function asAjukan_(p, user) {
  p = p || {};
  const staf = asStaf_(user) || isAdm_(user.role);
  const hari = asHariIni_(), tA = String(p.tglAmbil || ''), tB = String(p.tglKembali || '');
  if (!asTglOk_(tA) || !asTglOk_(tB)) return { success: false, message: 'Tanggal ambil dan tanggal kembali wajib diisi.' };
  if (tB < tA) return { success: false, message: 'Tanggal kembali tidak boleh sebelum tanggal ambil.' };
  if (!staf && tA < hari) return { success: false, message: 'Tanggal ambil tidak boleh di masa lalu.' };
  if (!asS_(p.keperluan, 300)) return { success: false, message: 'Keperluan wajib diisi.' };
  const items = Array.isArray(p.items) ? p.items : [];
  if (!items.length) return { success: false, message: 'Pilih minimal satu aset.' };
  // pemohon
  let email = String(user.email).toLowerCase(), nama = String(user.nama || user.email), kontak = asS_(p.kontak, 40), jenis = lynKategoriDari_(user.email);
  const bypass = staf && (p.langsungSetujui || p.langsungSerahkan);
  if (p.atasNama && staf) {
    const a = p.atasNama; email = asS_(a.email, 120).toLowerCase(); nama = asS_(a.nama, 120); kontak = asS_(a.kontak || p.kontak, 40);
    if (!nama) return { success: false, message: 'Nama pemohon wajib diisi.' };
    if (email && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) return { success: false, message: 'Format email pemohon tidak valid.' };
    jenis = email ? lynKategoriDari_(email) : '';
    if (!jenis) jenis = KATEGORI_AKUN_.indexOf(String(a.jenis)) !== -1 ? String(a.jenis) : '';
  }
  if (!/^[0-9+()\-\s]{6,20}$/.test(kontak)) return { success: false, message: 'Nomor HP pemohon wajib diisi (6 sampai 20 digit).' };
  const tempat = asS_(p.tempat, 150);
  const models = {}; asModels_().forEach(function (m) { models[m.id] = m; });
  const units = {}; asUnits_().forEach(function (u) { units[u.kode] = u; });
  const pk = asPakai_(tA, tB, ''), pakaiBaru = {};
  const hasil = [], isian = {}; let perluSetuju = false;
  for (let i = 0; i < items.length; i++) {
    const it = items[i], m = models[String(it.m)];
    if (!m || !m.aktif) return { success: false, message: 'Aset tidak tersedia untuk dipinjam.' };
    if (!staf && m.pemohon.length && (!jenis || m.pemohon.indexOf(jenis) === -1)) return { success: false, message: '"' + m.nama + '" hanya untuk ' + m.pemohon.join(' / ') + '.' };
    if (!staf && asSelisih_(tA, tB) + 1 > m.maks) return { success: false, message: 'Lama pinjam "' + m.nama + '" maksimal ' + m.maks + ' hari.' };
    if (hasil.some(function (x) { return x.m === m.id; })) return { success: false, message: '"' + m.nama + '" dipilih dua kali.' };
    const aktifUnit = Object.keys(units).filter(function (k) { return units[k].model === m.id && units[k].status === 'Aktif'; });
    let q = Math.floor(Number(it.q) || 0), us = [];
    if (m.tipe === 'Dokumen') {
      us = (it.u || []).map(String);
      if (!us.length) return { success: false, message: 'Pilih dokumen untuk "' + m.nama + '".' };
      for (let k = 0; k < us.length; k++) {
        const u = units[us[k]];
        if (!u || u.model !== m.id || u.status !== 'Aktif') return { success: false, message: 'Dokumen ' + us[k] + ' tidak tersedia.' };
        if (pk.unitBusy[us[k]]) return { success: false, message: 'Dokumen ' + us[k] + ' sedang dipinjam pada tanggal tersebut.' };
        if (u.akses === 'Terbatas') perluSetuju = true;
      }
      q = us.length;
    } else {
      if (q < 1) return { success: false, message: 'Jumlah "' + m.nama + '" minimal 1.' };
      if (q > aktifUnit.length - (pk.used[m.id] || 0)) return { success: false, message: 'Stok "' + m.nama + '" tidak cukup pada tanggal tersebut (tersisa ' + Math.max(0, aktifUnit.length - (pk.used[m.id] || 0)) + ').' };
    }
    if (m.setuju) perluSetuju = true;
    const iv = asValidasiIsian_(m, (p.isian || {})[m.id]);
    if (iv.galat) return { success: false, message: iv.galat };
    if (Object.keys(iv.nilai).length) isian[m.id] = iv.nilai;
    pakaiBaru[m.id] = q;
    hasil.push({ m: m.id, n: m.nama, q: q, u: us });
  }
  if (!tempat && hasil.some(function (x) { return models[x.m].tipe !== 'Dokumen'; })) return { success: false, message: 'Tempat kegiatan wajib diisi.' };
  const sh = asP_(), nomor = asNomorBaru_(sh, tA.slice(0, 4));
  const arr = new Array(PJM_HDR_.length).fill(''), kini = nowStr_();
  arr[PJM.TEMPAT] = tempat; arr[PJM.PAKET] = String(p.paket || '');
  arr[PJM.NOMOR] = nomor; arr[PJM.EMAIL] = email; arr[PJM.NAMA] = nama; arr[PJM.JENIS] = jenis; arr[PJM.KONTAK] = kontak;
  arr[PJM.OLEH] = String(user.nama || user.email); arr[PJM.KEP] = asS_(p.keperluan, 300); arr[PJM.AMBIL] = tA; arr[PJM.KEMBALI] = tB;
  arr[PJM.ITEM] = JSON.stringify(hasil); arr[PJM.ISIAN] = JSON.stringify(isian); arr[PJM.DIBUAT] = kini; arr[PJM.BYPASS] = bypass ? 'Y' : '';
  const b = { sheet: sh, row: 0, data: arr };
  asRiw_(b, user, 'Diajukan', (p.atasNama && staf ? 'Diajukan atas nama ' + nama : ''));
  let status = PJM_ST_.AJU;
  if (staf && (p.langsungSetujui || p.langsungSerahkan)) status = PJM_ST_.SETUJU;
  else if (!perluSetuju) status = PJM_ST_.SETUJU;
  if (status === PJM_ST_.SETUJU) {
    arr[PJM.SETUJU_OLEH] = bypass ? String(user.nama || user.email) : 'Otomatis'; arr[PJM.SETUJU_W] = kini;
    asRiw_(b, user, 'Disetujui', bypass ? 'Disetujui langsung oleh ' + (user.nama || user.email) : 'Disetujui otomatis (aset tanpa persetujuan)');
  }
  if (staf && p.langsungSerahkan) {   // serah terima langsung: unit Barang dipilih otomatis
    const res = asPilihUnitOtomatis_(hasil, units, pk);
    if (res.galat) return { success: false, message: res.galat };
    arr[PJM.SERAH_OLEH] = String(user.nama || user.email); arr[PJM.SERAH_W] = kini; arr[PJM.KOND_AWAL] = 'Baik (diserahkan langsung)';
    status = PJM_ST_.SERAH; asRiw_(b, user, 'Diserahkan', 'Serah terima langsung: ' + hasil.map(function (x) { return x.n + ' [' + x.u.join(', ') + ']'; }).join('; '));
  }
  arr[PJM.STATUS] = status; arr[PJM.UPD] = kini;
  sh.appendRow(arr);
  return { success: true, message: 'Pengajuan ' + nomor + ' ' + (status === PJM_ST_.AJU ? 'dikirim dan menunggu persetujuan.' : (status === PJM_ST_.SETUJU ? 'disetujui.' : 'diserahkan.')), nomor: nomor, status: status };
}
function asPilihUnitOtomatis_(items, units, pk) {
  const dipakai = {};
  for (let i = 0; i < items.length; i++) {
    const it = items[i];
    if (it.u && it.u.length) continue;
    const pilih = Object.keys(units).filter(function (k) { return units[k].model === it.m && units[k].status === 'Aktif' && !pk.unitBusy[k] && !dipakai[k]; }).slice(0, it.q);
    if (pilih.length < it.q) return { galat: 'Unit "' + it.n + '" yang bebas kurang dari jumlah yang diminta.' };
    pilih.forEach(function (k) { dipakai[k] = true; }); it.u = pilih;
  }
  return {};
}

function asSetuju_(nomor, cat, user) {
  const b = asPinjamBaris_(nomor);
  if (!b) return { success: false, message: 'Tiket tidak ditemukan.' };
  if (String(b.data[PJM.STATUS]) !== PJM_ST_.AJU) return { success: false, message: 'Hanya tiket berstatus Diajukan yang bisa disetujui.' };
  const tA = normDate_(b.data[PJM.AMBIL]), tB = normDate_(b.data[PJM.KEMBALI]), pk = asPakai_(tA, tB, nomor);
  const aktif = {}; asUnits_().forEach(function (u) { if (u.status === 'Aktif') aktif[u.model] = (aktif[u.model] || 0) + 1; });
  const items = lynJson_(b.data[PJM.ITEM], []);
  for (let i = 0; i < items.length; i++) {
    const it = items[i];
    if ((aktif[it.m] || 0) - (pk.used[it.m] || 0) < it.q) return { success: false, message: 'Stok "' + it.n + '" tidak lagi cukup pada tanggal tersebut.' };
    for (let k = 0; k < (it.u || []).length; k++) if (pk.unitBusy[it.u[k]]) return { success: false, message: 'Dokumen ' + it.u[k] + ' sudah terikat pada tiket lain.' };
  }
  b.data[PJM.STATUS] = PJM_ST_.SETUJU; b.data[PJM.SETUJU_OLEH] = String(user.nama || user.email); b.data[PJM.SETUJU_W] = nowStr_();
  asRiw_(b, user, 'Disetujui', cat); asTulis_(b);
  return { success: true, message: nomor + ' disetujui.' };
}
function asTolak_(nomor, alasan, user) {
  const b = asPinjamBaris_(nomor);
  if (!b) return { success: false, message: 'Tiket tidak ditemukan.' };
  if (String(b.data[PJM.STATUS]) !== PJM_ST_.AJU) return { success: false, message: 'Hanya tiket berstatus Diajukan yang bisa ditolak.' };
  if (!asS_(alasan, 300)) return { success: false, message: 'Alasan penolakan wajib diisi.' };
  b.data[PJM.STATUS] = PJM_ST_.TOLAK; b.data[PJM.ALASAN] = asS_(alasan, 300);
  asRiw_(b, user, 'Ditolak', alasan); asTulis_(b);
  return { success: true, message: nomor + ' ditolak.' };
}
function asBatal_(nomor, alasan, user, staf) {
  const b = asPinjamBaris_(nomor);
  if (!b) return { success: false, message: 'Tiket tidak ditemukan.' };
  const st = String(b.data[PJM.STATUS]);
  if (!staf && String(b.data[PJM.EMAIL]).toLowerCase() !== String(user.email).toLowerCase()) throw new Error('AKSES_DITOLAK: Tiket ini bukan milik Anda.');
  if (st !== PJM_ST_.AJU && st !== PJM_ST_.SETUJU) return { success: false, message: 'Tiket berstatus ' + st + ' tidak bisa dibatalkan.' };
  if (!asS_(alasan, 300)) return { success: false, message: 'Alasan pembatalan wajib diisi.' };
  b.data[PJM.STATUS] = PJM_ST_.BATAL; b.data[PJM.ALASAN] = asS_(alasan, 300);
  asRiw_(b, user, 'Dibatalkan', alasan); asTulis_(b);
  return { success: true, message: nomor + ' dibatalkan.' };
}
function asSerah_(nomor, p, user) {
  p = p || {};
  const b = asPinjamBaris_(nomor);
  if (!b) return { success: false, message: 'Tiket tidak ditemukan.' };
  if (String(b.data[PJM.STATUS]) !== PJM_ST_.SETUJU) return { success: false, message: 'Serah terima hanya untuk tiket berstatus Disetujui.' };
  const items = lynJson_(b.data[PJM.ITEM], []), units = {}; asUnits_().forEach(function (u) { units[u.kode] = u; });
  const hari = asHariIni_(), tB = normDate_(b.data[PJM.KEMBALI]), pk = asPakai_(hari < normDate_(b.data[PJM.AMBIL]) ? hari : normDate_(b.data[PJM.AMBIL]), tB < hari ? hari : tB, nomor);
  const dipilih = {};
  for (let i = 0; i < items.length; i++) {
    const it = items[i];
    const us = (it.u && it.u.length) ? it.u : ((p.units || {})[i] || []).map(String);
    if (us.length !== it.q) return { success: false, message: '"' + it.n + '": pilih tepat ' + it.q + ' unit (terpilih ' + us.length + ').' };
    for (let k = 0; k < us.length; k++) {
      const u = units[us[k]];
      if (!u || u.model !== it.m || u.status !== 'Aktif') return { success: false, message: 'Unit ' + us[k] + ' tidak valid atau tidak aktif.' };
      if (dipilih[us[k]]) return { success: false, message: 'Unit ' + us[k] + ' dipilih dua kali.' };
      if (pk.unitBusy[us[k]] && !(it.u || []).length) return { success: false, message: 'Unit ' + us[k] + ' sedang dipinjam tiket lain.' };
      dipilih[us[k]] = true;
    }
    it.u = us;
  }
  b.data[PJM.ITEM] = JSON.stringify(items); b.data[PJM.STATUS] = PJM_ST_.SERAH;
  b.data[PJM.SERAH_OLEH] = String(user.nama || user.email); b.data[PJM.SERAH_W] = nowStr_();
  b.data[PJM.KOND_AWAL] = asS_(p.kondisi, 400) || 'Baik'; b.data[PJM.JAMINAN] = asS_(p.jaminan, 200);
  asRiw_(b, user, 'Diserahkan', items.map(function (x) { return x.n + ' [' + x.u.join(', ') + ']'; }).join('; ') + (b.data[PJM.JAMINAN] ? ' · jaminan: ' + b.data[PJM.JAMINAN] : ''));
  asTulis_(b);
  return { success: true, message: nomor + ' diserahkan.' };
}
function asKembali_(nomor, p, user) {
  p = p || {};
  const b = asPinjamBaris_(nomor);
  if (!b) return { success: false, message: 'Tiket tidak ditemukan.' };
  if (String(b.data[PJM.STATUS]) !== PJM_ST_.SERAH) return { success: false, message: 'Pengembalian hanya untuk tiket berstatus Diserahkan.' };
  const items = lynJson_(b.data[PJM.ITEM], []), kond = Array.isArray(p.kondisi) ? p.kondisi : [], petaK = {};
  kond.forEach(function (k) { petaK[String(k.kode)] = k; });
  const akhir = [], bermasalah = [];
  items.forEach(function (it) {
    (it.u || []).forEach(function (kode) {
      const k = petaK[kode] || {}, kd = ['Baik', 'Rusak', 'Hilang'].indexOf(k.kondisi) === -1 ? 'Baik' : k.kondisi;
      akhir.push({ kode: kode, kondisi: kd, catatan: asS_(k.catatan, 200) });
      if (kd !== 'Baik') bermasalah.push(kode + ' ' + kd);
    });
  });
  if (akhir.some(function (x) { return x.kondisi !== 'Baik' && !x.catatan; })) return { success: false, message: 'Beri catatan untuk unit yang rusak atau hilang.' };
  const su = asU_(), v = su.getDataRange().getValues();
  akhir.filter(function (x) { return x.kondisi !== 'Baik'; }).forEach(function (x) {
    for (let i = 1; i < v.length; i++) if (String(v[i][ASU.KODE]) === x.kode) { su.getRange(i + 1, ASU.STATUS + 1).setValue(x.kondisi); su.getRange(i + 1, ASU.UPD + 1).setValue(nowStr_()); su.getRange(i + 1, ASU.CAT + 1).setValue(x.catatan); }
  });
  b.data[PJM.STATUS] = PJM_ST_.SELESAI; b.data[PJM.KEMB_OLEH] = String(user.nama || user.email); b.data[PJM.KEMB_W] = nowStr_();
  b.data[PJM.KOND_AKHIR] = JSON.stringify(akhir); b.data[PJM.CATATAN] = asS_(p.catatan, 400);
  asRiw_(b, user, 'Selesai', bermasalah.length ? 'Ada masalah: ' + bermasalah.join(', ') : 'Dikembalikan, kondisi baik');
  asTulis_(b);
  return { success: true, message: nomor + ' selesai.' + (bermasalah.length ? ' Unit bermasalah ditandai.' : '') };
}
function asPerpanjang_(nomor, tglBaru, user) {
  const b = asPinjamBaris_(nomor);
  if (!b) return { success: false, message: 'Tiket tidak ditemukan.' };
  const st = String(b.data[PJM.STATUS]);
  if (st !== PJM_ST_.SERAH && st !== PJM_ST_.SETUJU) return { success: false, message: 'Hanya tiket Disetujui atau Diserahkan yang bisa diubah tanggal kembalinya.' };
  if (!asTglOk_(tglBaru)) return { success: false, message: 'Tanggal baru tidak valid.' };
  const tA = normDate_(b.data[PJM.AMBIL]); if (tglBaru < tA) return { success: false, message: 'Tanggal kembali tidak boleh sebelum tanggal ambil.' };
  const pk = asPakai_(tA, tglBaru, nomor), aktif = {}; asUnits_().forEach(function (u) { if (u.status === 'Aktif') aktif[u.model] = (aktif[u.model] || 0) + 1; });
  const items = lynJson_(b.data[PJM.ITEM], []);
  for (let i = 0; i < items.length; i++) if ((aktif[items[i].m] || 0) - (pk.used[items[i].m] || 0) < items[i].q) return { success: false, message: 'Stok "' + items[i].n + '" tidak cukup untuk rentang baru.' };
  const lama = normDate_(b.data[PJM.KEMBALI]);
  b.data[PJM.KEMBALI] = tglBaru; asRiw_(b, user, 'Tanggal kembali diubah', lama + ' → ' + tglBaru); asTulis_(b);
  return { success: true, message: 'Tanggal kembali ' + nomor + ' menjadi ' + tglBaru + '.' };
}

// ---------- berita acara & email ----------
function asHtmlBA_(t, jenis) {
  const E = escapeHtml_, k = emailKonfig_(), W = k.warna, selesai = jenis === 'selesai';
  const fgHdr = emailLuma_(W) > 0.6 ? '#1a202c' : '#ffffff', subHdr = emailLuma_(W) > 0.6 ? '#2d3748' : emailCampur_(W, 0.78);
  const tint = emailCampur_(W, 0.93), garis = '#d9dde8', F = 'font-family:Arial,Helvetica,sans-serif;font-size:11pt;';
  const baris = function (a, b) { return b ? '<tr><td style="' + F + 'width:30%;color:#5b6475;padding:5px 8px;vertical-align:top;">' + E(a) + '</td><td style="' + F + 'padding:5px 8px;vertical-align:top;color:#111827;">' + E(b) + '</td></tr>' : ''; };
  const sub = function (x) { return '<table width="100%" cellpadding="0" cellspacing="0" style="margin:14px 0 4px;"><tr><td style="' + F + 'font-weight:bold;color:' + W + ';border-bottom:2px solid ' + W + ';padding:0 0 3px;letter-spacing:.4px;">' + E(x.toUpperCase()) + '</td></tr></table>'; };
  const th = 'style="' + F + 'background:' + W + ';color:' + fgHdr + ';font-weight:bold;text-align:center;vertical-align:middle;border:1px solid ' + W + ';padding:7px 6px;"';
  const tdc = function (z, c) { return 'style="' + F + 'border:1px solid ' + garis + ';padding:6px 6px;vertical-align:top;background:' + (z ? tint : '#ffffff') + ';' + (c ? 'text-align:center;' : '') + '"'; };
  const tabel = '<table width="100%" cellpadding="0" cellspacing="0" style="border-collapse:collapse;margin-top:4px;"><tr><td ' + th + ' width="6%">No</td><td ' + th + '>Aset</td><td ' + th + ' width="11%">Jumlah</td><td ' + th + ' width="26%">Kode / nomor arsip</td><td ' + th + ' width="24%">Kondisi</td></tr>' +
    t.item.map(function (it, i) {
      const z = i % 2 === 1;
      const kondisi = selesai ? (t.kondAkhir || []).filter(function (x) { return (it.u || []).indexOf(x.kode) !== -1; }).map(function (x) { return x.kode + ': ' + x.kondisi + (x.catatan ? ' (' + x.catatan + ')' : ''); }).join('; ') : (t.kondAwal || 'Baik');
      return '<tr><td ' + tdc(z, true) + '>' + (i + 1) + '</td><td ' + tdc(z) + '>' + E(it.n) + '</td><td ' + tdc(z, true) + '>' + E(it.q) + '</td><td ' + tdc(z) + '>' + E((it.u || []).join(', ')) + '</td><td ' + tdc(z) + '>' + E(kondisi) + '</td></tr>';
    }).join('') + '</table>';
  const kotak = function (judul, nama, peran) {
    return '<td width="50%" style="' + F + 'text-align:center;vertical-align:bottom;"><div style="' + F + 'color:#5b6475;">' + E(judul) + '</div><div style="height:70px;"></div><div style="' + F + 'font-weight:bold;border-top:1px solid #333;padding-top:4px;display:inline-block;min-width:190px;">' + E(nama || '-') + '</div>' + (peran ? '<div style="' + F + 'color:#5b6475;">' + E(peran) + '</div>' : '') + '</td>';
  };
  const stW = selesai ? ['#e7f6ee', '#14663a'] : [tint, W];
  const logo = '<td width="46" style="vertical-align:middle;"><div style="' + F + 'width:36px;height:36px;line-height:36px;text-align:center;background:#ffffff;color:' + W + ';font-weight:bold;font-size:15pt;">' + E(String(k.nama || 'S').charAt(0).toUpperCase()) + '</div></td>';
  return '<html><head><meta charset="utf-8"></head><body style="' + F + 'color:#111827;margin:0;padding:0;">' +
    '<table width="100%" cellpadding="0" cellspacing="0" style="background:' + W + ';"><tr><td width="24"></td>' + logo + '<td style="padding:14px 0;vertical-align:middle;"><div style="' + F + 'color:' + fgHdr + ';font-weight:bold;font-size:15pt;">' + E(k.nama) + '</div>' +
    ((k.header || k.tagline) ? '<div style="' + F + 'color:' + subHdr + ';font-size:10pt;">' + E(k.header || k.tagline) + '</div>' : '') + '</td><td align="right" style="vertical-align:middle;' + F + 'color:' + subHdr + ';font-size:10pt;letter-spacing:1px;">PEMINJAMAN ASET</td><td width="24"></td></tr></table>' +
    '<div style="padding:18px 30px 22px;">' +
    '<div style="' + F + 'text-align:center;font-weight:bold;font-size:18pt;color:#111827;">' + (selesai ? 'Berita Acara Pengembalian' : 'Berita Acara Serah Terima') + '</div>' +
    '<div style="' + F + 'text-align:center;color:#5b6475;margin:3px 0 4px;">Nomor <b style="color:' + W + ';">' + E(t.nomor) + '</b></div>' +
    '<div style="text-align:center;margin:0 0 6px;"><span style="' + F + 'background:' + stW[0] + ';color:' + stW[1] + ';border:1px solid ' + stW[1] + ';padding:2px 14px;font-weight:bold;font-size:10pt;">' + (selesai ? 'SELESAI' : 'DISERAHKAN') + '</span></div>' +
    sub('Data peminjam') + '<table width="100%" cellpadding="0" cellspacing="0" style="background:' + tint + ';">' + baris('Nama', t.nama + (t.jenis ? ' (' + t.jenis + ')' : '')) + baris('Nomor HP', t.kontak) + baris('Email', t.email) + baris('Keperluan', t.keperluan) + baris('Tempat kegiatan', t.tempat) +
    baris('Periode pinjam', ekpTglIndo_(t.ambil) + ' s.d. ' + ekpTglIndo_(t.kembali)) + '</table>' +
    sub('Daftar aset') + tabel +
    sub('Keterangan serah terima') + '<table width="100%" cellpadding="0" cellspacing="0">' + baris('Diserahkan', t.serahW ? ekpTglIndo_(t.serahW) + ' · ' + t.serahOleh : '') + (selesai ? baris('Dikembalikan', t.kembW ? ekpTglIndo_(t.kembW) + ' · ' + t.kembOleh : '') : '') +
    baris('Jaminan', t.jaminan + (t.adaFoto ? ' (foto jaminan tersimpan di sistem)' : '')) + baris('Catatan', t.catatan) + '</table>' +
    '<table width="100%" cellpadding="0" cellspacing="0" style="margin-top:24px;"><tr>' + kotak('Peminjam', t.nama, '') + kotak(selesai ? 'Petugas penerima' : 'Petugas penyerah', selesai ? t.kembOleh : t.serahOleh, '') + '</tr></table>' +
    tteBlokHtml_(selesai ? 'K' : 'S', t.nomor, tteKanonikBA_(t, selesai ? 'K' : 'S'), selesai ? t.kembOleh : t.serahOleh, selesai ? t.kembW : t.serahW) +
    '<table width="100%" cellpadding="0" cellspacing="0" style="margin-top:26px;border-top:1px solid ' + garis + ';"><tr><td style="' + F + 'font-size:9pt;color:#7a8294;padding-top:6px;">Dicetak dari ' + E(k.nama) + ' · ' + E(ekpTglIndo_(nowStr_())) + '</td><td align="right" style="' + F + 'font-size:9pt;color:#7a8294;padding-top:6px;">' + E(t.nomor) + '</td></tr></table>' +
    '</div></body></html>';
}
function asBABlob_(t, jenis) {
  return Utilities.newBlob(asHtmlBA_(t, jenis), 'text/html', 'ba.html').getAs('application/pdf').setName((jenis === 'selesai' ? 'BA_Pengembalian_' : 'BA_SerahTerima_') + t.nomor + '.pdf');
}
function asEmail_(nomor, jenis) {   // email hanya dikirim pada tahap diserahkan dan selesai (hemat kuota)
  if (jenis !== 'diserahkan' && jenis !== 'selesai') return;
  try {
    const b = asPinjamBaris_(nomor); if (!b) return;
    const t = asPObj_(b.data);
    const stIdx = { 'Diajukan': 1, 'Disetujui': 2, 'Diserahkan': 3, 'Selesai': 4 }[t.status];
    const tahap = stIdx ? { daftar: ['Diajukan', 'Disetujui', 'Diserahkan', 'Selesai'], aktif: stIdx } : null;
    const aset = t.item.map(function (x) { return x.n + ' ×' + x.q; }).join(', ');
    const detail = [['Nomor tiket', t.nomor], ['Aset', aset], ['Periode', ekpTglIndo_(t.ambil) + ' s.d. ' + ekpTglIndo_(t.kembali)], ['Keperluan', t.keperluan]];
    if (t.tempat) detail.push(['Tempat kegiatan', t.tempat]);
    const judulMap = { diajukan: 'Pengajuan peminjaman diterima: ', disetujui: 'Peminjaman disetujui: ', ditolak: 'Peminjaman ditolak: ', diserahkan: 'Serah terima peminjaman: ', selesai: 'Peminjaman selesai: ', dibatalkan: 'Peminjaman dibatalkan: ' };
    const introMap = {
      diajukan: 'Pengajuan peminjaman Anda telah kami terima dan ' + (t.status === PJM_ST_.AJU ? 'menunggu persetujuan petugas.' : 'sudah disetujui.'),
      disetujui: 'Peminjaman Anda disetujui. Silakan ambil barang pada tanggal ' + t.ambil + '.',
      ditolak: 'Mohon maaf, pengajuan Anda belum dapat disetujui.' + (t.alasan ? ' Alasan: ' + t.alasan : ''),
      diserahkan: 'Barang telah diserahkan kepada Anda. Harap dikembalikan paling lambat ' + t.kembali + '. Berita acara terlampir.',
      selesai: 'Peminjaman Anda telah selesai dan semua barang sudah dikembalikan. Berikut bukti ringkasnya; berita acara pengembalian terlampir.',
      dibatalkan: 'Peminjaman ini dibatalkan.' + (t.alasan ? ' Alasan: ' + t.alasan : '') };
    if (jenis === 'diserahkan') detail.push(['Diserahkan', t.serahW + ' · ' + t.serahOleh]);
    if (jenis === 'selesai') { detail.push(['Dikembalikan', t.kembW + ' · ' + t.kembOleh]); detail.push(['Kondisi akhir', (t.kondAkhir || []).map(function (x) { return x.kondisi; }).filter(function (v, i, a) { return a.indexOf(v) === i; }).join(', ') || 'Baik']); }
    const tipeLen = jenis === 'selesai' ? 'ok' : (jenis === 'ditolak' || jenis === 'dibatalkan' ? 'bad' : 'info');
    let lamp = null;
    if (jenis === 'diserahkan' || jenis === 'selesai') { try { lamp = asBABlob_(t, jenis); } catch (e) { logError_('asEmail_ba', e); } }
    const tombol = []; const url = urlAplikasi_(); if (url && t.email) tombol.push({ teks: 'Buka Peminjaman Saya', url: url });
    if (t.email) lynEmail_(t.email, judulMap[jenis] + t.nomor, t.nama, introMap[jenis], jenis === 'selesai' ? 'Simpan email ini sebagai bukti peminjaman selesai.' : 'Pantau progres di menu Peminjaman Saya.', lamp,
      { kategori: 'Peminjaman aset', lencana: { teks: t.status, tipe: tipeLen }, detail: detail, tahap: tahap, tombol: tombol });
    if (jenis === 'diajukan' && t.status === PJM_ST_.AJU) {
      getDaftarEmailAdmin_().forEach(function (em) {
        lynEmail_(em, 'Peminjaman menunggu persetujuan: ' + t.nomor, 'Petugas', 'Tiket ' + t.nomor + ' dari ' + t.nama + ' menunggu persetujuan.', 'Buka menu Antrean Peminjaman.', null,
          { kategori: 'Untuk petugas', detail: detail, tombol: emailTombolAdmin_(em, 'Buka Antrean Peminjaman') });
      });
    }
  } catch (e) { logError_('asEmail', e); }
}

// ---------- master aset ----------
function asSlug_(s) { return String(s || '').toLowerCase().replace(/[^a-z0-9]+/g, '_').replace(/^_+|_+$/g, '').slice(0, 30); }
function asSimpanModel_(p) {
  p = p || {};
  const nama = asS_(p.nama, 120); if (!nama) return { success: false, message: 'Nama model wajib diisi.' };
  const tipe = p.tipe === 'Dokumen' ? 'Dokumen' : 'Barang';
  const maks = Math.max(1, Math.min(365, Math.floor(Number(p.maks) || 3)));
  const pem = (Array.isArray(p.pemohon) ? p.pemohon : []).filter(function (x) { return KATEGORI_AKUN_.indexOf(x) !== -1; });
  const isian = []; const pakai = {};
  (Array.isArray(p.isian) ? p.isian : []).forEach(function (f) {
    const label = asS_(f.label, 80); if (!label) return;
    let key = asSlug_(f.key || label) || 'isian'; while (pakai[key]) key += '_';
    pakai[key] = true;
    const tp = AS_ISIAN_TIPE_.indexOf(f.tipe) === -1 ? 'teks' : f.tipe;
    const o = { key: key, label: label, tipe: tp, wajib: !!f.wajib };
    if (tp === 'pilihan') { o.opsi = String(Array.isArray(f.opsi) ? f.opsi.join(',') : (f.opsi || '')).split(',').map(function (s) { return s.trim(); }).filter(function (s) { return s; }).slice(0, 20); if (!o.opsi.length) return; }
    isian.push(o);
  });
  const sh = asM_(); let row = -1, id = String(p.id || '').trim();
  if (id) { row = findRowById_(sh, id, 1, false); if (row === -1) return { success: false, message: 'Model tidak ditemukan.' }; }
  else {
    const last = sh.getLastRow(); let mx = 0;
    if (last >= 2) sh.getRange(2, 1, last - 1, 1).getValues().forEach(function (r) { const n = parseInt(String(r[0]).replace(/\D/g, ''), 10); if (n > mx) mx = n; });
    id = 'AM-' + ('000' + (mx + 1)).slice(-3);
  }
  const arr = [id, nama, asS_(p.kategori, 60), tipe, asS_(p.deskripsi, 300), maks, p.setuju === false ? 'N' : 'Y', asS_(p.jaminan, 60), pem.join(','), JSON.stringify(isian), p.aktif === false ? 'N' : 'Y', nowStr_()];
  if (row === -1) sh.appendRow(arr); else sh.getRange(row, 1, 1, ASM_HDR_.length).setValues([arr]);
  return { success: true, message: 'Model "' + nama + '" disimpan.', id: id };
}
function asHapusModel_(id) {
  if (asUnits_().some(function (u) { return u.model === id; })) return { success: false, message: 'Model masih punya unit. Hapus atau nonaktifkan unitnya dulu, atau nonaktifkan model ini.' };
  const dipakai = bacaSemua_(asP_()).slice(1).some(function (r) { return lynJson_(r[PJM.ITEM], []).some(function (x) { return x.m === id; }); });
  if (dipakai) return { success: false, message: 'Model sudah pernah dipinjam. Nonaktifkan saja agar riwayat tetap utuh.' };
  const sh = asM_(), row = findRowById_(sh, id, 1, false);
  if (row === -1) return { success: false, message: 'Model tidak ditemukan.' };
  sh.deleteRow(row);
  return { success: true, message: 'Model dihapus.' };
}
function asKodeUnitBaru_(model, units, dipakai) {
  const pre = 'AST-' + (asSlug_(model.kategori || model.nama).replace(/_/g, '').toUpperCase().slice(0, 3) || 'GEN') + '-';
  let mx = 0; units.concat(dipakai).forEach(function (u) { const k = String(u.kode || u); if (k.indexOf(pre) === 0) { const n = parseInt(k.slice(pre.length), 10); if (n > mx) mx = n; } });
  return pre + ('0000' + (mx + 1)).slice(-4);
}
function asSimpanUnit_(p) {
  p = p || {};
  const models = asModels_(), m = models.filter(function (x) { return x.id === String(p.model); })[0];
  if (!m) return { success: false, message: 'Pilih model aset.' };
  const sh = asU_(), units = asUnits_();
  const nama = asS_(p.nama, 200), status = ['Aktif', 'Rusak', 'Hilang', 'Nonaktif'].indexOf(p.status) === -1 ? 'Aktif' : p.status;
  if (m.tipe === 'Dokumen' && !nama) return { success: false, message: 'Judul atau keterangan dokumen wajib diisi.' };
  const bentuk = function (kode) { return [kode, m.id, nama, asS_(p.serial, 80), asS_(p.lokasi, 120), asS_(p.kondisi, 60) || 'Baik', asS_(p.tahun, 10), p.akses === 'Terbatas' ? 'Terbatas' : 'Biasa', status, asS_(p.catatan, 300), nowStr_()]; };
  const kodeLama = String(p.kode || '').trim();
  if (kodeLama && !p.baru) {
    const row = findRowById_(sh, kodeLama, 1, false);
    if (row !== -1) {
      sh.getRange(row, 1, 1, ASU_HDR_.length).setValues([bentuk(kodeLama)]);
      return { success: true, message: 'Unit ' + kodeLama + ' disimpan.' };
    }
  }
  const n = Math.max(1, Math.min(m.tipe === 'Dokumen' ? 1 : 50, Math.floor(Number(p.jumlah) || 1)));
  const dibuat = [];
  if (kodeLama) {
    if (units.some(function (u) { return u.kode.toLowerCase() === kodeLama.toLowerCase(); })) return { success: false, message: 'Kode ' + kodeLama + ' sudah dipakai.' };
    if (n > 1) return { success: false, message: 'Kode manual hanya untuk satu unit.' };
    dibuat.push(kodeLama);
  } else for (let i = 0; i < n; i++) dibuat.push(asKodeUnitBaru_(m, units, dibuat));
  sh.getRange(sh.getLastRow() + 1, 1, dibuat.length, ASU_HDR_.length).setValues(dibuat.map(bentuk));
  return { success: true, message: dibuat.length + ' unit ditambahkan (' + dibuat[0] + (dibuat.length > 1 ? ' … ' + dibuat[dibuat.length - 1] : '') + ').', kode: dibuat };
}
function asHapusUnit_(kode) {
  const dipakai = bacaSemua_(asP_()).slice(1).some(function (r) { return lynJson_(r[PJM.ITEM], []).some(function (x) { return (x.u || []).indexOf(kode) !== -1; }); });
  if (dipakai) return { success: false, message: 'Unit sudah pernah dipinjam. Ubah statusnya menjadi Nonaktif agar riwayat utuh.' };
  const sh = asU_(), row = findRowById_(sh, kode, 1, false);
  if (row === -1) return { success: false, message: 'Unit tidak ditemukan.' };
  sh.deleteRow(row);
  return { success: true, message: 'Unit ' + kode + ' dihapus.' };
}

// ---------- API publik ----------
function asetKatalog(token, tglAmbil, tglKembali) { const u = requireAuth_(token); asWajibBolehPinjam_(u); return asKatalog_(u, String(tglAmbil || ''), String(tglKembali || '')); }
function asetDaftarPemohon(token) {
  requireMenu_(token, ['aset-antrean']);
  try { const c = CacheService.getScriptCache().get('as_pemohon_v1'); if (c) return JSON.parse(c); } catch (e) {}
  const out = asDaftarPemohonBangun_();
  try { const s = JSON.stringify(out); if (s.length < 95000) CacheService.getScriptCache().put('as_pemohon_v1', s, 300); } catch (e) {}
  return out;
}
function asDaftarPemohonBangun_() {
  const out = [], ada = {}, idx = {};
  const sh = getSheetOrNull_('Users');
  if (sh && sh.getLastRow() > 1) {
    sh.getDataRange().getValues().slice(1).forEach(function (r) {
      const em = String(r[COL.USERS.EMAIL] || '').trim();
      if (em.indexOf('@') < 1 || em.indexOf(DOMAIN_TANPA_EMAIL_) !== -1) return;
      ada[em.toLowerCase()] = true; idx[em.toLowerCase()] = out.length;
      out.push({ email: em, nama: String(r[COL.USERS.NAMA] || ''), jenis: lynKatNorm_(r[COL.USERS.KATEGORI]), telpon: '', sumber: 'Akun' });
    });
  }
  getDaftarPegawai_().forEach(function (p) {   // pegawai dari sheet Pegawai (yang sudah punya akun cukup dilengkapi nomor HP-nya)
    const em = String(p.email || '').trim().toLowerCase();
    if (em && ada[em]) { const o = out[idx[em]]; if (o && !o.telpon) o.telpon = String(p.telpon || ''); return; }
    out.push({ email: em, nama: String(p.nama || ''), jenis: '', telpon: String(p.telpon || ''), sumber: 'Pegawai' });
  });
  out.sort(function (a, b) { return a.nama.toLowerCase() < b.nama.toLowerCase() ? -1 : 1; });
  return out;
}
function asetSaya(token) {
  const u = requireAuth_(token), em = String(u.email).toLowerCase();
  const v = bacaSemua_(asP_()), out = [];
  for (let i = 1; i < v.length; i++) if (String(v[i][PJM.EMAIL]).toLowerCase() === em) out.push(asPObj_(v[i]));
  out.sort(function (a, b) { return a.dibuat < b.dibuat ? 1 : -1; });
  return out;
}
function asetAntrean(token) {
  requireMenu_(token, ['aset-antrean']);
  const v = bacaSemua_(asP_()), out = [];
  for (let i = 1; i < v.length; i++) if (String(v[i][PJM.NOMOR]).trim()) out.push(asPObj_(v[i]));
  out.sort(function (a, b) { return a.dibuat < b.dibuat ? 1 : (a.dibuat > b.dibuat ? -1 : (a.nomor < b.nomor ? 1 : -1)); });
  return out;
}
function asetAjukan(token, p) {
  const user = requireAuth_(token); asWajibBolehPinjam_(user);
  const res = auditCall_(user, 'asetAjukan', [{ id: p && p.keperluan }], function () { return runLocked_(function () { return asAjukan_(p, user); }); });
  if (res && res.success) asEmail_(res.nomor, 'diajukan');
  return res;
}
function asetAksi_(token, nama, args, fn, email) {
  const user = requireWrite_(token, ['aset-antrean']);
  const res = auditCall_(user, nama, args, function () { return runLocked_(function () { return fn(user); }); });
  if (res && res.success && email) asEmail_(args[0], email);
  return res;
}
function asetSetuju(token, nomor, cat) { return asetAksi_(token, 'asetSetuju', [nomor], function (u) { return asSetuju_(nomor, cat, u); }, 'disetujui'); }
function asetTolak(token, nomor, alasan) { return asetAksi_(token, 'asetTolak', [nomor], function (u) { return asTolak_(nomor, alasan, u); }, 'ditolak'); }
function asetSerah(token, nomor, p) { return asetAksi_(token, 'asetSerah', [nomor], function (u) { return asSerah_(nomor, p, u); }, 'diserahkan'); }
function asetKembali(token, nomor, p) { return asetAksi_(token, 'asetKembali', [nomor], function (u) { return asKembali_(nomor, p, u); }, 'selesai'); }
function asetPerpanjang(token, nomor, tglBaru) { return asetAksi_(token, 'asetPerpanjang', [nomor], function (u) { return asPerpanjang_(nomor, tglBaru, u); }, ''); }
function asetUnggahJaminan(token, nomor, nama, mime, b64) {
  const user = requireAuth_(token), staf = asStaf_(user) || isAdm_(user.role);
  return auditCall_(user, 'asetUnggahJaminan', [nomor], function () {
    return runLocked_(function () {
      const b = asPinjamBaris_(nomor);
      if (!b) return { success: false, message: 'Tiket tidak ditemukan.' };
      if (String(b.data[PJM.EMAIL]).toLowerCase() !== String(user.email).toLowerCase() && String(b.data[PJM.OLEH]).toLowerCase() !== String(user.nama || user.email).toLowerCase() && !staf) throw new Error('AKSES_DITOLAK: Tiket ini bukan milik Anda.');
      const st = String(b.data[PJM.STATUS]);
      if (st === PJM_ST_.SELESAI || st === PJM_ST_.TOLAK || st === PJM_ST_.BATAL) return { success: false, message: 'Foto jaminan tidak dapat diubah pada tiket ' + st.toLowerCase() + '.' };
      const bytes = Utilities.base64Decode(String(b64 || ''));
      if (!bytes.length) return { success: false, message: 'Berkas kosong.' };
      if (bytes.length > 5 * 1024 * 1024) return { success: false, message: 'Ukuran foto maksimal 5 MB.' };
      const jpg = bytesCocok_(bytes, [0xFF, 0xD8]), png = bytesCocok_(bytes, [0x89, 0x50, 0x4E, 0x47]), webp = bytesCocok_(bytes, [0x52, 0x49, 0x46, 0x46]);
      if (!jpg && !png && !webp) return { success: false, message: 'Berkas harus berupa foto JPG, PNG, atau WEBP.' };
      const ext = jpg ? 'jpg' : (png ? 'png' : 'webp'), tipe = jpg ? 'image/jpeg' : (png ? 'image/png' : 'image/webp');
      const lama = lynJson_(b.data[PJM.FOTO], null);
      if (lama && lama.id) { try { DriveApp.getFileById(lama.id).setTrashed(true); } catch (e) {} }
      const f = asFolder_().createFile(Utilities.newBlob(bytes, tipe, nomor + '_jaminan.' + ext));
      b.data[PJM.FOTO] = JSON.stringify({ id: f.getId(), nama: nomor + '_jaminan.' + ext, mime: tipe });
      asRiw_(b, user, 'Foto jaminan', 'Foto jaminan diunggah'); asTulis_(b);
      return { success: true, message: 'Foto jaminan tersimpan.' };
    });
  });
}
function asetAmbilJaminan(token, nomor) {
  const user = requireAuth_(token), b = asPinjamBaris_(nomor);
  if (!b) return { success: false, message: 'Tiket tidak ditemukan.' };
  if (String(b.data[PJM.EMAIL]).toLowerCase() !== String(user.email).toLowerCase() && String(b.data[PJM.OLEH]).toLowerCase() !== String(user.nama || user.email).toLowerCase() && !asStaf_(user) && !isAdm_(user.role)) throw new Error('AKSES_DITOLAK: Tiket ini bukan milik Anda.');
  const f = lynJson_(b.data[PJM.FOTO], null);
  if (!f || !f.id) return { success: false, message: 'Belum ada foto jaminan.' };
  try { return { success: true, mime: f.mime, b64: Utilities.base64Encode(DriveApp.getFileById(f.id).getBlob().getBytes()) }; }
  catch (e) { return { success: false, message: 'Foto tidak dapat dibuka.' }; }
}
function asetBatal(token, nomor, alasan) {
  const user = requireAuth_(token), staf = asStaf_(user);
  const res = auditCall_(user, 'asetBatal', [nomor], function () { return runLocked_(function () { return asBatal_(nomor, alasan, user, staf); }); });
  if (res && res.success) asEmail_(nomor, 'dibatalkan');
  return res;
}
function asetBukti(token, nomor, jenis) {
  const user = requireAuth_(token), b = asPinjamBaris_(nomor);
  if (!b) return { success: false, message: 'Tiket tidak ditemukan.' };
  if (String(b.data[PJM.EMAIL]).toLowerCase() !== String(user.email).toLowerCase() && !asStaf_(user)) throw new Error('AKSES_DITOLAK: Tiket ini bukan milik Anda.');
  const t = asPObj_(b.data), j = jenis === 'selesai' ? 'selesai' : 'serah';
  if (j === 'serah' && !t.serahW) return { success: false, message: 'Barang belum diserahkan.' };
  if (j === 'selesai' && t.status !== PJM_ST_.SELESAI) return { success: false, message: 'Peminjaman belum selesai.' };
  const blob = asBABlob_(t, j);
  return { success: true, nama: blob.getName(), mime: 'application/pdf', b64: Utilities.base64Encode(blob.getBytes()) };
}
function asetKelola(token) { requireMenu_(token, ['aset-kelola']); return { model: asModels_(), unit: asUnits_(), kategori: KATEGORI_AKUN_ }; }
function asetSimpanModel(token, p) { const u = requireWrite_(token, ['aset-kelola']); return auditCall_(u, 'asetSimpanModel', [{ id: p && p.id, nama: p && p.nama }], function () { return runLocked_(function () { return asSimpanModel_(p); }); }); }
function asetHapusModel(token, id) { const u = requireWrite_(token, ['aset-kelola']); return auditCall_(u, 'asetHapusModel', [id], function () { return runLocked_(function () { return asHapusModel_(id); }); }); }
function asetSimpanUnit(token, p) { const u = requireWrite_(token, ['aset-kelola']); return auditCall_(u, 'asetSimpanUnit', [{ id: p && p.kode, nama: p && p.nama }], function () { return runLocked_(function () { return asSimpanUnit_(p); }); }); }
function asetHapusUnit(token, kode) { const u = requireWrite_(token, ['aset-kelola']); return auditCall_(u, 'asetHapusUnit', [kode], function () { return runLocked_(function () { return asHapusUnit_(kode); }); }); }
function asetUnitBebas(token, model, tglAmbil, tglKembali) {   // untuk dialog serah terima: unit aktif dan bebas pada rentang
  requireMenu_(token, ['aset-antrean']);
  const a = asTglOk_(tglAmbil) ? tglAmbil : asHariIni_(), b = asTglOk_(tglKembali) ? tglKembali : a, pk = asPakai_(a, b < a ? a : b, '');
  return asUnits_().filter(function (u) { return u.model === String(model) && u.status === 'Aktif'; }).map(function (u) { return { kode: u.kode, nama: u.nama, serial: u.serial, kondisi: u.kondisi, bebas: !pk.unitBusy[u.kode] }; });
}
// ══════════════════════════════════════════════
// QR CODE (mode byte, koreksi galat M, versi 1-10). Pembuat murni di server tanpa layanan luar.
// Dipakai untuk kode verifikasi bukti (tanda tangan elektronik) dan label unit aset.
// ══════════════════════════════════════════════
const QR_ECC_PER_BLOK_ = [0, 10, 16, 26, 18, 24, 16, 18, 22, 22, 26];       // level M, indeks = versi
const QR_JML_BLOK_ = [0, 1, 1, 1, 2, 2, 4, 4, 4, 5, 5];
function qrModulMentah_(v) {
  let r = (16 * v + 128) * v + 64;
  if (v >= 2) { const n = Math.floor(v / 7) + 2; r -= (25 * n - 10) * n - 55; if (v >= 7) r -= 36; }
  return r;
}
function qrKapasitasData_(v) { return Math.floor(qrModulMentah_(v) / 8) - QR_ECC_PER_BLOK_[v] * QR_JML_BLOK_[v]; }
function qrGfKali_(x, y) { let z = 0; for (let i = 7; i >= 0; i--) { z = (z << 1) ^ ((z >>> 7) * 0x11D); z ^= ((y >>> i) & 1) * x; } return z & 255; }
function qrRsPembagi_(derajat) {
  const r = []; for (let i = 0; i < derajat - 1; i++) r.push(0); r.push(1);
  let akar = 1;
  for (let i = 0; i < derajat; i++) {
    for (let j = 0; j < r.length; j++) { r[j] = qrGfKali_(r[j], akar); if (j + 1 < r.length) r[j] ^= r[j + 1]; }
    akar = qrGfKali_(akar, 0x02);
  }
  return r;
}
function qrRsSisa_(data, pembagi) {
  const r = pembagi.map(function () { return 0; });
  data.forEach(function (b) { const f = b ^ r.shift(); r.push(0); pembagi.forEach(function (c, i) { r[i] ^= qrGfKali_(c, f); }); });
  return r;
}
function qrBuat_(teks) {
  const bytes = Utilities.newBlob(String(teks)).getBytes().map(function (b) { return b & 255; });
  let v = 1;
  for (; v <= 10; v++) { const bitData = 4 + 8 + bytes.length * 8; if (bitData <= qrKapasitasData_(v) * 8) break; }
  if (v > 10) throw new Error('Teks QR terlalu panjang.');
  // bit data
  const bits = [];
  const taruh = function (val, n) { for (let i = n - 1; i >= 0; i--) bits.push((val >>> i) & 1); };
  taruh(4, 4); taruh(bytes.length, v < 10 ? 8 : 16);
  bytes.forEach(function (b) { taruh(b, 8); });
  const kap = qrKapasitasData_(v) * 8;
  taruh(0, Math.min(4, kap - bits.length));
  taruh(0, (8 - bits.length % 8) % 8);
  for (let pad = 0xEC; bits.length < kap; pad ^= 0xEC ^ 0x11) taruh(pad, 8);
  const kode = []; for (let i = 0; i < bits.length; i += 8) { let b = 0; for (let j = 0; j < 8; j++) b = (b << 1) | bits[i + j]; kode.push(b); }
  // blok + ECC
  const nb = QR_JML_BLOK_[v], eb = QR_ECC_PER_BLOK_[v], mentah = Math.floor(qrModulMentah_(v) / 8), pendek = nb - mentah % nb, lenPendek = Math.floor(mentah / nb);
  const pembagi = qrRsPembagi_(eb), blok = []; let k = 0;
  for (let i = 0; i < nb; i++) {
    const dat = kode.slice(k, k + lenPendek - eb + (i < pendek ? 0 : 1)); k += dat.length;
    const ecc = qrRsSisa_(dat, pembagi); if (i < pendek) dat.push(0); blok.push(dat.concat(ecc));
  }
  const hasil = [];
  for (let i = 0; i < blok[0].length; i++) blok.forEach(function (b, j) { if (i !== lenPendek - eb || j >= pendek) hasil.push(b[i]); });
  // matriks
  const size = v * 4 + 17, mod = [], fungsi = [];
  for (let i = 0; i < size; i++) { mod.push(new Array(size).fill(false)); fungsi.push(new Array(size).fill(false)); }
  const setF = function (x, y, gelap) { mod[y][x] = gelap; fungsi[y][x] = true; };
  for (let i = 0; i < size; i++) { setF(6, i, i % 2 === 0); setF(i, 6, i % 2 === 0); }
  const cari = function (cx, cy) { for (let dy = -4; dy <= 4; dy++) for (let dx = -4; dx <= 4; dx++) { const d = Math.max(Math.abs(dx), Math.abs(dy)), x = cx + dx, y = cy + dy; if (x >= 0 && x < size && y >= 0 && y < size) setF(x, y, d !== 2 && d !== 4); } };
  cari(3, 3); cari(size - 4, 3); cari(3, size - 4);
  const pos = []; if (v > 1) { const n = Math.floor(v / 7) + 2, step = Math.ceil((v * 4 + 4) / (n * 2 - 2)) * 2; pos.push(6); for (let p = size - 7; pos.length < n; p -= step) pos.splice(1, 0, p); }
  pos.forEach(function (ax, i) { pos.forEach(function (ay, j) { if ((i === 0 && j === 0) || (i === 0 && j === pos.length - 1) || (i === pos.length - 1 && j === 0)) return; for (let dy = -2; dy <= 2; dy++) for (let dx = -2; dx <= 2; dx++) setF(ax + dx, ay + dy, Math.max(Math.abs(dx), Math.abs(dy)) !== 1); }); });
  const infoFormat = function (mask) {
    const data = (0 << 3) | mask;   // level M = 00
    let rem = data; for (let i = 0; i < 10; i++) rem = (rem << 1) ^ ((rem >>> 9) * 0x537);
    const bitsF = ((data << 10) | rem) ^ 0x5412, bit = function (i) { return ((bitsF >>> i) & 1) !== 0; };
    for (let i = 0; i <= 5; i++) setF(8, i, bit(i)); setF(8, 7, bit(6)); setF(8, 8, bit(7)); setF(7, 8, bit(8)); for (let i = 9; i < 15; i++) setF(14 - i, 8, bit(i));
    for (let i = 0; i < 8; i++) setF(size - 1 - i, 8, bit(i)); for (let i = 8; i < 15; i++) setF(8, size - 15 + i, bit(i)); setF(8, size - 8, true);
  };
  infoFormat(0);
  if (v >= 7) {
    let rem = v; for (let i = 0; i < 12; i++) rem = (rem << 1) ^ ((rem >>> 11) * 0x1F25);
    const bitsV = (v << 12) | rem;
    for (let i = 0; i < 18; i++) { const b = ((bitsV >>> i) & 1) !== 0, a = size - 11 + i % 3, c = Math.floor(i / 3); setF(a, c, b); setF(c, a, b); }
  }
  // tempatkan data
  let i2 = 0;
  for (let kanan = size - 1; kanan >= 1; kanan -= 2) {
    if (kanan === 6) kanan = 5;
    for (let vert = 0; vert < size; vert++) for (let j = 0; j < 2; j++) {
      const x = kanan - j, naik = ((kanan + 1) & 2) === 0, y = naik ? size - 1 - vert : vert;
      if (!fungsi[y][x] && i2 < hasil.length * 8) { mod[y][x] = ((hasil[i2 >>> 3] >>> (7 - (i2 & 7))) & 1) !== 0; i2++; }
    }
  }
  // topeng dengan penalti terendah
  const terap = function (m) { for (let y = 0; y < size; y++) for (let x = 0; x < size; x++) { let inv; switch (m) { case 0: inv = (x + y) % 2 === 0; break; case 1: inv = y % 2 === 0; break; case 2: inv = x % 3 === 0; break; case 3: inv = (x + y) % 3 === 0; break; case 4: inv = (Math.floor(x / 3) + Math.floor(y / 2)) % 2 === 0; break; case 5: inv = x * y % 2 + x * y % 3 === 0; break; case 6: inv = (x * y % 2 + x * y % 3) % 2 === 0; break; default: inv = ((x + y) % 2 + x * y % 3) % 2 === 0; } if (!fungsi[y][x] && inv) mod[y][x] = !mod[y][x]; } };
  const penalti = function () {
    let p = 0;
    for (let y = 0; y < size; y++) { let run = 1; for (let x = 1; x < size; x++) { if (mod[y][x] === mod[y][x - 1]) { run++; if (run === 5) p += 3; else if (run > 5) p++; } else run = 1; } }
    for (let x = 0; x < size; x++) { let run = 1; for (let y = 1; y < size; y++) { if (mod[y][x] === mod[y - 1][x]) { run++; if (run === 5) p += 3; else if (run > 5) p++; } else run = 1; } }
    for (let y = 0; y < size - 1; y++) for (let x = 0; x < size - 1; x++) { const c = mod[y][x]; if (c === mod[y][x + 1] && c === mod[y + 1][x] && c === mod[y + 1][x + 1]) p += 3; }
    let gelap = 0; mod.forEach(function (r) { r.forEach(function (c) { if (c) gelap++; }); });
    p += (Math.ceil(Math.abs(gelap * 20 - size * size * 10) / (size * size)) - 1) * 10;
    return p;
  };
  let terbaik = 0, minP = Infinity;
  for (let m = 0; m < 8; m++) { terap(m); infoFormat(m); const p = penalti(); if (p < minP) { minP = p; terbaik = m; } terap(m); }
  terap(terbaik); infoFormat(terbaik);
  return mod;
}
// QR sebagai gambar PNG (data-URI). Pengubah PDF Google tidak andal untuk tabel berwarna, tetapi gambar data-URI tampil benar.
function qrCrc32_(arr) {
  let c, crc = 0xFFFFFFFF;
  for (let i = 0; i < arr.length; i++) { c = (crc ^ arr[i]) & 0xFF; for (let k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1); crc = (crc >>> 8) ^ c; }
  return (crc ^ 0xFFFFFFFF) >>> 0;
}
function qrPngBytes_(m, skala, quiet) {
  const n = m.length, s = skala, q = quiet, W = (n + q * 2) * s, raw = [];
  for (let y = 0; y < W; y++) {
    raw.push(0);
    const my = Math.floor(y / s) - q;
    for (let x = 0; x < W; x++) { const mx = Math.floor(x / s) - q; raw.push(my >= 0 && my < n && mx >= 0 && mx < n && m[my][mx] ? 0 : 255); }
  }
  // deflate tanpa kompresi (blok "stored")
  const z = [0x78, 0x01];
  for (let p = 0; p < raw.length; p += 65535) {
    const len = Math.min(65535, raw.length - p), akhir = p + len >= raw.length ? 1 : 0;
    z.push(akhir, len & 255, len >>> 8, (~len) & 255, ((~len) >>> 8) & 255);
    for (let i = 0; i < len; i++) z.push(raw[p + i]);
  }
  let a = 1, b = 0; raw.forEach(function (v) { a = (a + v) % 65521; b = (b + a) % 65521; });
  const ad = ((b << 16) | a) >>> 0; z.push(ad >>> 24, (ad >>> 16) & 255, (ad >>> 8) & 255, ad & 255);
  const u32 = function (v) { return [(v >>> 24) & 255, (v >>> 16) & 255, (v >>> 8) & 255, v & 255]; };
  const chunk = function (tipe, data) {
    const t = [tipe.charCodeAt(0), tipe.charCodeAt(1), tipe.charCodeAt(2), tipe.charCodeAt(3)], body = t.concat(data);
    return u32(data.length).concat(body, u32(qrCrc32_(body)));
  };
  return [137, 80, 78, 71, 13, 10, 26, 10].concat(chunk('IHDR', u32(W).concat(u32(W), [8, 0, 0, 0, 0])), chunk('IDAT', z), chunk('IEND', []));
}
// px = ukuran satu modul dalam piksel
function qrHtml_(teks, px) {
  const m = qrBuat_(teks), s = px || 3, W = (m.length + 8) * s;
  const bytes = qrPngBytes_(m, s, 4).map(function (v) { return v > 127 ? v - 256 : v; });
  return '<img src="data:image/png;base64,' + Utilities.base64Encode(bytes) + '" width="' + W + '" height="' + W + '" style="display:block;width:' + W + 'px;height:' + W + 'px;" alt="QR">';
}

// ══════════════════════════════════════════════
// TANDA TANGAN ELEKTRONIK (TTE) DAN VERIFIKASI BUKTI
// Tiap bukti memuat kode verifikasi (HMAC dengan kunci rahasia server) dan QR ke halaman verifikasi publik.
// Halaman verifikasi hanya memuat ringkasan non-sensitif (nama disamarkan; tanpa HP, email, alamat).
// Catatan: ini tanda tangan elektronik tidak tersertifikasi (bukti internal), bukan pengganti TTE tersertifikasi.
// ══════════════════════════════════════════════
const TTE_SHEET_ = 'TTE_Profil';
const TTE_HDR_ = ['Email', 'Nama', 'Jabatan', 'File ID', 'Diperbarui'];
function tteRahasia_() {
  const props = PropertiesService.getScriptProperties();
  let r = props.getProperty('TTE_RAHASIA');
  if (!r) { r = Utilities.getUuid() + Utilities.getUuid() + String(new Date().getTime()); props.setProperty('TTE_RAHASIA', r); }
  return r;
}
function tteKode_(tipe, nomor, kanonik) {
  const sig = Utilities.computeHmacSha256Signature(tipe + '|' + nomor + '|' + kanonik, tteRahasia_());
  const abjad = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789'; let s = '';
  for (let i = 0; i < 10; i++) s += abjad.charAt((sig[i] & 31));
  return s.slice(0, 5) + '-' + s.slice(5);
}
function tteUrl_(tipe, nomor, kode) {
  let u = PropertiesService.getScriptProperties().getProperty('APP_URL_PUBLIK') || urlAplikasi_(); if (!u) return '';
  u = String(u).replace(/\/dev$/, '/exec');   // URL /dev hanya bisa dibuka pemilik skrip
  return u + '?v=' + encodeURIComponent(tipe + '.' + nomor + '.' + kode);
}
function tteKanonikEkp_(o) {
  return [o.id, o.arah, o.tanggal, o.pihakInstansi, o.pihakNama, (o.items || []).map(function (x) { return [x.j, x.u, x.q].join('~'); }).join('^')].join('\n');
}
function tteKanonikBA_(t, jenis) {
  return [t.nomor, jenis, t.nama, t.email, (t.item || []).map(function (x) { return [x.n, x.q, (x.u || []).join(',')].join('~'); }).join('^'), t.ambil,
    t.serahW, t.serahOleh, jenis === 'K' ? t.kembW + '|' + t.kembOleh + '|' + JSON.stringify(t.kondAkhir || []) : ''].join('\n');
}
function tteSamarkan_(nama) {
  const w = String(nama || '').trim().split(/\s+/).filter(String);
  return w.map(function (x, i) { return i === 0 ? x : x.charAt(0) + '.'; }).join(' ');
}
function tteSheet_() { return lynSheet_(TTE_SHEET_, TTE_HDR_); }
function tteFolder_() {
  const props = PropertiesService.getScriptProperties(), id = props.getProperty('TTE_FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder('SIMRAPAT - Tanda Tangan Elektronik (PRIBADI - jangan dibagikan)');
  props.setProperty('TTE_FOLDER_ID', f.getId());
  return f;
}
// profil menurut nama (bukti menyimpan nama pencatat) atau email
function tteProfil_(nama, email) {
  const sh = getSheetOrNull_(TTE_SHEET_); if (!sh || sh.getLastRow() < 2) return null;
  const v = sh.getDataRange().getValues(), n = String(nama || '').trim().toLowerCase(), em = String(email || '').trim().toLowerCase();
  for (let i = 1; i < v.length; i++) {
    if ((em && String(v[i][0]).toLowerCase() === em) || (n && String(v[i][1]).trim().toLowerCase() === n)) return { baris: i + 1, email: String(v[i][0]), nama: String(v[i][1]), jabatan: String(v[i][2] || ''), fileId: String(v[i][3] || '') };
  }
  return null;
}
function tteGambarB64_(p) {
  if (!p || !p.fileId) return '';
  try { return Utilities.base64Encode(DriveApp.getFileById(p.fileId).getBlob().getBytes()); } catch (e) { logError_('tteGambar', e); return ''; }
}
function tteBlokHtml_(tipe, nomor, kanonik, pengesahNama, waktu) {
  const E = escapeHtml_, k = emailKonfig_(), W = k.warna, F = 'font-family:Arial,Helvetica,sans-serif;font-size:11pt;', tint = emailCampur_(W, 0.93);
  let kode = '', qr = '', b64 = '', jabatan = '';
  try {
    kode = tteKode_(tipe, nomor, kanonik);
    const url = tteUrl_(tipe, nomor, kode); if (url) qr = qrHtml_(url, 3);
    const p = tteProfil_(pengesahNama, ''); if (p) { jabatan = p.jabatan; b64 = tteGambarB64_(p); }
  } catch (e) { logError_('tteBlok', e); }
  if (!kode) return '';
  return '<table width="100%" cellpadding="0" cellspacing="0" style="margin-top:22px;border:1px solid #d9dde8;background:' + tint + ';"><tr>' +
    (qr ? '<td width="150" align="center" valign="middle" style="padding:8px;">' + qr + '</td>' : '') +
    '<td valign="middle" style="padding:10px 14px;' + F + '"><div style="' + F + 'font-weight:bold;color:' + W + ';letter-spacing:.5px;font-size:10pt;">DISAHKAN SECARA ELEKTRONIK</div>' +
    (b64 ? '<div style="margin:4px 0;"><img src="data:image/png;base64,' + b64 + '" style="height:54px;"></div>' : '<div style="height:6px;"></div>') +
    '<div style="' + F + 'font-weight:bold;">' + E(pengesahNama || '-') + '</div>' + (jabatan ? '<div style="' + F + 'color:#5b6475;">' + E(jabatan) + '</div>' : '') +
    '<div style="' + F + 'color:#5b6475;font-size:9pt;margin-top:3px;">Pada ' + E(ekpTglIndo_(waktu)) + '</div>' +
    '<div style="' + F + 'font-size:9pt;margin-top:6px;">Kode verifikasi: <b style="letter-spacing:1px;">' + E(kode) + '</b></div>' +
    '<div style="' + F + 'font-size:9pt;color:#7a8294;">' + (qr ? 'Pindai QR untuk memeriksa keaslian dokumen ini.' : 'Gunakan kode ini untuk verifikasi keaslian dokumen.') + '</div></td></tr></table>';
}

// ---------- profil tanda tangan (disimpan per pengguna) ----------
function tteBolehAtur_(user) { return isAdm_(user.role) || hasMenu_(user, ['ekspedisi']) || hasMenu_(user, ['aset-antrean']) || hasMenu_(user, ['aset-kelola']); }
function getTtdProfil(token) {
  const user = requireAuth_(token), p = tteProfil_(user.nama, user.email);
  return { boleh: tteBolehAtur_(user), nama: String(user.nama || user.email), jabatan: p ? p.jabatan : '', ada: !!(p && p.fileId), gambar: p && p.fileId ? 'data:image/png;base64,' + tteGambarB64_(p) : '' };
}
function simpanTtdProfil(token, d) {
  const user = requireWrite_(token, []);
  if (!tteBolehAtur_(user)) throw new Error('AKSES_DITOLAK: Menu ini hanya untuk petugas ekspedisi atau peminjaman aset.');
  return auditCall_(user, 'simpanTtdProfil', [], function () {
    return runLocked_(function () {
      d = d || {};
      const jabatan = String(d.jabatan || '').trim().slice(0, 80), sh = tteSheet_(), p = tteProfil_(user.nama, user.email);
      let fileId = p ? p.fileId : '';
      if (d.ttd) {
        const b64 = String(d.ttd).replace(/^data:image\/png;base64,/, ''), bytes = Utilities.base64Decode(b64);
        if (!bytesCocok_(bytes, [0x89, 0x50, 0x4E, 0x47])) return { success: false, message: 'Gambar tanda tangan tidak valid.' };
        if (bytes.length > 300 * 1024) return { success: false, message: 'Gambar tanda tangan terlalu besar.' };
        if (fileId) { try { DriveApp.getFileById(fileId).setTrashed(true); } catch (e) {} }
        fileId = tteFolder_().createFile(Utilities.newBlob(bytes, 'image/png', 'TTE_' + String(user.email).replace(/[^a-z0-9@._-]/gi, '_') + '.png')).getId();
      }
      const baris = [String(user.email), String(user.nama || user.email), jabatan, fileId, nowStr_()];
      if (p) sh.getRange(p.baris, 1, 1, TTE_HDR_.length).setValues([baris]); else sh.appendRow(baris);
      return { success: true, message: 'Tanda tangan elektronik tersimpan.' };
    });
  });
}
function hapusTtdProfil(token) {
  const user = requireWrite_(token, []);
  return auditCall_(user, 'hapusTtdProfil', [], function () {
    return runLocked_(function () {
      const p = tteProfil_(user.nama, user.email); if (!p) return { success: true, message: 'Tidak ada tanda tangan tersimpan.' };
      if (p.fileId) { try { DriveApp.getFileById(p.fileId).setTrashed(true); } catch (e) {} }
      tteSheet_().getRange(p.baris, 4).setValue(''); return { success: true, message: 'Tanda tangan elektronik dihapus.' };
    });
  });
}

// ---------- halaman verifikasi publik (doGet?v=TIPE.NOMOR.KODE) ----------
function tteHalaman_(e) {
  const k = emailKonfig_(), E = escapeHtml_, W = k.warna;
  const kartu = function (ikon, judul, warna, isi) {
    return HtmlService.createHtmlOutput('<!DOCTYPE html><html lang="id"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Verifikasi dokumen</title></head>' +
      '<body style="margin:0;background:#eef1f7;font-family:Arial,Helvetica,sans-serif;color:#111827;"><div style="background:' + W + ';color:#fff;padding:16px 20px;font-weight:bold;font-size:16px;">' + E(k.nama) + '<div style="font-weight:normal;font-size:12px;opacity:.85;">Verifikasi keaslian dokumen</div></div>' +
      '<div style="max-width:560px;margin:20px auto;padding:0 14px;"><div style="background:#fff;border-radius:12px;border:1px solid #d9dde8;overflow:hidden;"><div style="background:' + warna[0] + ';color:' + warna[1] + ';padding:16px 18px;font-size:17px;font-weight:bold;">' + ikon + ' ' + E(judul) + '</div><div style="padding:14px 18px 18px;font-size:14px;line-height:1.55;">' + isi + '</div></div>' +
      '<div style="text-align:center;color:#7a8294;font-size:11px;margin:14px 0;">Halaman ini hanya memuat ringkasan. Tanda tangan elektronik ini bersifat tidak tersertifikasi.</div></div></body></html>')
      .setTitle('Verifikasi dokumen').addMetaTag('viewport', 'width=device-width, initial-scale=1').setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  };
  const baris = function (a, b) { return b ? '<tr><td style="color:#5b6475;padding:3px 10px 3px 0;vertical-align:top;white-space:nowrap;">' + E(a) + '</td><td style="padding:3px 0;">' + E(b) + '</td></tr>' : ''; };
  const merah = ['#fdecec', '#b42318'], hijau = ['#e7f6ee', '#14663a'], kuning = ['#fff7e6', '#7a4b00'];
  try {
    const cache = CacheService.getScriptCache(), kunci = 'tte_rl_' + Math.floor(new Date().getTime() / 60000), n = Number(cache.get(kunci) || 0) + 1;
    cache.put(kunci, String(n), 120);
    if (n > 90) return kartu('⏳', 'Terlalu banyak permintaan', kuning, 'Silakan coba lagi dalam beberapa menit.');
    const m = String(e.parameter.v || '').slice(0, 80).match(/^([ESK])\.([A-Za-z0-9\-_\/]{3,40})\.([A-Z2-9]{5}-[A-Z2-9]{5})$/);
    if (!m) return kartu('✖', 'Kode tidak dikenali', merah, 'Tautan verifikasi tidak lengkap atau rusak.');
    const tipe = m[1], nomor = m[2], kodeIn = m[3];
    let ringkas = '', kodeSekarang = '', pengesah = '', waktu = '';
    if (tipe === 'E') {
      const b = ekpBaris_(nomor); if (!b) return kartu('✖', 'Dokumen tidak ditemukan', merah, 'Nomor dokumen tidak terdaftar.');
      const o = ekpObj_(b.data); kodeSekarang = tteKode_('E', nomor, tteKanonikEkp_(o)); pengesah = o.oleh; waktu = o.diperbarui || o.dibuat;
      if (kodeSekarang === kodeIn) ringkas = '<table style="border-collapse:collapse;">' + baris('Dokumen', (o.arah === 'Keluar' ? 'Bukti pengiriman ' : 'Bukti penerimaan ') + o.id) + baris('Tanggal', ekpTglIndo_(o.tanggal)) +
        baris(o.arah === 'Keluar' ? 'Instansi tujuan' : 'Pengirim', o.pihakInstansi || tteSamarkan_(o.pihakNama)) + baris('Jumlah baris kiriman', String((o.items || []).length)) + baris('Jenis', (o.items || []).map(function (x) { return x.j; }).filter(function (v, i, a) { return a.indexOf(v) === i; }).join(', ')) +
        baris('Status', o.status) + baris('Waktu diterima', o.diterima ? ekpTglIndo_(o.diterima) : '') + baris('Penerima', tteSamarkan_(o.ttdNama)) + '</table>';
    } else {
      const b = asPinjamBaris_(nomor); if (!b) return kartu('✖', 'Dokumen tidak ditemukan', merah, 'Nomor dokumen tidak terdaftar.');
      const t = asPObj_(b.data); kodeSekarang = tteKode_(tipe, nomor, tteKanonikBA_(t, tipe)); pengesah = tipe === 'K' ? t.kembOleh : t.serahOleh; waktu = tipe === 'K' ? t.kembW : t.serahW;
      if (kodeSekarang === kodeIn) ringkas = '<table style="border-collapse:collapse;">' + baris('Dokumen', (tipe === 'K' ? 'Berita acara pengembalian ' : 'Berita acara serah terima ') + t.nomor) + baris('Peminjam', tteSamarkan_(t.nama)) +
        baris('Aset', t.item.map(function (x) { return x.n + ' ×' + x.q; }).join(', ')) + baris('Periode', ekpTglIndo_(t.ambil) + ' s.d. ' + ekpTglIndo_(t.kembali)) + baris('Status', t.status) + '</table>';
    }
    if (kodeSekarang !== kodeIn) return kartu('⚠', 'Kode tidak cocok', kuning, 'Nomor dokumen terdaftar, tetapi kode verifikasi <b>tidak cocok</b> dengan isi yang tercatat saat ini. Dokumen mungkin telah diperbarui setelah dicetak, atau bukan dokumen asli. Hubungi penerbit dokumen untuk memastikan.');
    return kartu('✔', 'Dokumen sah dan terdaftar', hijau, ringkas + '<div style="margin-top:10px;color:#5b6475;font-size:13px;">Disahkan secara elektronik oleh <b>' + E(pengesah || '-') + '</b>' + (waktu ? ' pada ' + E(ekpTglIndo_(waktu)) : '') + '.<br>Kode verifikasi: <b>' + E(kodeIn) + '</b></div>');
  } catch (err) {
    logError_('tteHalaman', err);
    return kartu('✖', 'Verifikasi tidak dapat diproses', merah, 'Terjadi kesalahan. Silakan coba lagi nanti.');
  }
}

// ---------- label QR unit aset (untuk dicetak dan ditempel; isi QR = kode unit) ----------
function asetLabelUnit(token, p) {
  requireMenu_(token, ['aset-kelola']);
  p = p || {};
  const E = escapeHtml_, k = emailKonfig_(), modelId = String(p.model || ''), kodes = Array.isArray(p.kodes) ? p.kodes.map(String) : null;
  const models = {}; asModels_().forEach(function (m) { models[m.id] = m; });
  let units = asUnits_().filter(function (u) { return u.status === 'Aktif' && (kodes ? kodes.indexOf(u.kode) !== -1 : (!modelId || u.model === modelId)); });
  if (!units.length) return { success: false, message: 'Tidak ada unit aktif untuk dicetak.' };
  if (units.length > 300) units = units.slice(0, 300);
  const sel = units.map(function (u) {
    const m = models[u.model] || {};
    return '<div class="lb"><table cellpadding="0" cellspacing="0"><tr><td class="q">' + qrHtml_(u.kode, 3) + '</td><td class="t"><div class="a">' + E(k.nama) + '</div><div class="k">' + E(u.kode) + '</div><div class="n">' + E(u.nama || m.nama || '') + '</div>' +
      (u.serial ? '<div class="s">SN ' + E(u.serial) + '</div>' : '') + '</td></tr></table></div>';
  }).join('');
  const html = '<!DOCTYPE html><html><head><meta charset="utf-8"><title>Label unit</title><style>*{-webkit-print-color-adjust:exact;print-color-adjust:exact}@page{size:A4;margin:10mm}body{margin:0;font-family:Arial,Helvetica,sans-serif;}' +
    '.lb{display:inline-block;width:92mm;margin:0 2mm 3mm 0;border:1px dashed #94a3b8;border-radius:3mm;padding:2mm;box-sizing:border-box;page-break-inside:avoid;vertical-align:top;}.lb table{border-collapse:collapse}' +
    '.q{width:32mm;}.t{padding-left:3mm;vertical-align:middle}.a{font-size:7pt;color:#64748b}.k{font-size:13pt;font-weight:bold;letter-spacing:.5px;margin:1mm 0}.n{font-size:9pt}.s{font-size:7.5pt;color:#64748b}</style></head><body>' + sel + '</body></html>';
  return { success: true, jumlah: units.length, html: html };
}

// ---------- pengajuan paket: beberapa kebutuhan (periode/keperluan/tempat berbeda) dalam satu formulir, tiap kebutuhan menjadi satu tiket ----------
function asAjukanPaket_(p, user) {
  p = p || {};
  const kb = Array.isArray(p.kebutuhan) ? p.kebutuhan : [];
  if (!kb.length) return { success: false, message: 'Tambahkan minimal satu kebutuhan.' };
  if (kb.length > 6) return { success: false, message: 'Maksimal 6 kebutuhan dalam satu pengajuan.' };
  if (kb.length > 1) {   // kebutuhan dalam paket yang periodenya beririsan tidak boleh berebut stok atau arsip yang sama
    const models = {}; asModels_().forEach(function (m) { models[m.id] = m; });
    const aktif = {}; asUnits_().forEach(function (u) { if (u.status === 'Aktif') aktif[u.model] = (aktif[u.model] || 0) + 1; });
    for (let i = 0; i < kb.length; i++) for (let j = i + 1; j < kb.length; j++) {
      const a1 = String(kb[i].tglAmbil || ''), b1 = String(kb[i].tglKembali || ''), a2 = String(kb[j].tglAmbil || ''), b2 = String(kb[j].tglKembali || '');
      if (!asTglOk_(a1) || !asTglOk_(b1) || !asTglOk_(a2) || !asTglOk_(b2) || a1 > b2 || a2 > b1) continue;
      const pk = asPakai_(a1 > a2 ? a1 : a2, b1 < b2 ? b1 : b2, '');
      const itj = {}; (Array.isArray(kb[j].items) ? kb[j].items : []).forEach(function (x) { itj[String(x.m)] = x; });
      for (const x of (Array.isArray(kb[i].items) ? kb[i].items : [])) {
        const y = itj[String(x.m)], m = models[String(x.m)]; if (!y || !m) continue;
        const sama = 'Kebutuhan ' + (i + 1) + ' dan ' + (j + 1) + ' memakai "' + m.nama + '" pada tanggal yang beririsan';
        if (m.tipe === 'Dokumen') { const dobel = (x.u || []).filter(function (k) { return (y.u || []).indexOf(k) !== -1; }); if (dobel.length) return { success: false, message: sama + ' dan memilih arsip yang sama (' + dobel.join(', ') + ').' }; }
        else if ((Math.floor(Number(x.q) || 0) + Math.floor(Number(y.q) || 0)) > (aktif[m.id] || 0) - (pk.used[m.id] || 0)) return { success: false, message: sama + '; stok tidak cukup untuk keduanya.' };
      }
    }
  }
  const paket = kb.length > 1 ? 'PKT-' + asHariIni_().replace(/-/g, '') + '-' + Utilities.getUuid().slice(0, 5).toUpperCase() : '';
  const dibuat = [];
  const batalkan = function () {   // semua atau tidak sama sekali: hapus tiket yang sudah terlanjur dibuat
    dibuat.slice().reverse().forEach(function (no) { const b = asPinjamBaris_(no); if (b) b.sheet.deleteRow(b.row); });
  };
  for (let i = 0; i < kb.length; i++) {
    const q = Object.assign({}, p, kb[i], { paket: paket });
    delete q.kebutuhan;
    let res;
    try { res = asAjukan_(q, user); } catch (e) { batalkan(); throw e; }
    if (!res || !res.success) { batalkan(); return { success: false, message: (kb.length > 1 ? 'Kebutuhan ' + (i + 1) + ': ' : '') + ((res && res.message) || 'Gagal.') }; }
    dibuat.push(res.nomor);
  }
  return { success: true, paket: paket, nomor: dibuat[0], nomorList: dibuat,
    message: dibuat.length === 1 ? 'Pengajuan ' + dibuat[0] + ' berhasil dikirim.' : dibuat.length + ' tiket dibuat dalam satu paket: ' + dibuat.join(', ') + '.' };
}
function asetAjukanPaket(token, p) {
  const user = requireAuth_(token); asWajibBolehPinjam_(user);
  const res = auditCall_(user, 'asetAjukanPaket', [{ id: p && p.kebutuhan && p.kebutuhan.length }], function () { return runLocked_(function () { return asAjukanPaket_(p, user); }); });
  if (res && res.success) (res.nomorList || []).forEach(function (no) { asEmail_(no, 'diajukan'); });
  return res;
}
function asetSetujuPaket(token, paket, cat) {
  const user = requireWrite_(token, ['aset-antrean']);
  paket = String(paket || '');
  if (!paket) return { success: false, message: 'Paket tidak valid.' };
  const res = auditCall_(user, 'asetSetujuPaket', [paket], function () {
    return runLocked_(function () {
      const v = bacaSemua_(asP_()), disetujui = [], gagal = [];
      for (let i = 1; i < v.length; i++) {
        if (String(v[i][PJM.PAKET]) !== paket || String(v[i][PJM.STATUS]) !== PJM_ST_.AJU) continue;
        const no = String(v[i][PJM.NOMOR]);
        let r; try { r = asSetuju_(no, cat, user); } catch (e) { r = { success: false, message: e.message }; }
        if (r && r.success) disetujui.push(no); else gagal.push(no + ': ' + ((r && r.message) || 'gagal'));
      }
      if (!disetujui.length && !gagal.length) return { success: false, message: 'Tidak ada tiket berstatus Diajukan pada paket ini.' };
      return { success: true, disetujui: disetujui, message: disetujui.length + ' tiket disetujui' + (gagal.length ? '. Gagal: ' + gagal.join('; ') : '.') };
    });
  });
  if (res && res.success) (res.disetujui || []).forEach(function (no) { asEmail_(no, 'disetujui'); });
  return res;
}

// ══════════════════════════════════════════════
// MASTER PRODI (khusus Superadmin) dan prodi pada akun
// Prodi disimpan sebagai ID di sheet Users (kolom Prodi Utama, Prodi Tambahan). Layanan dapat dibatasi ke prodi tertentu.
// ══════════════════════════════════════════════
const PRD_SHEET_ = 'Prodi';
const PRD_HDR_ = ['ID', 'Kode', 'Nama', 'Status', 'Urutan', 'Diperbarui'];
var PRD_MEMO_ = null, PRD_USER_MEMO_ = {};
function prodiSheet_() { return lynSheet_(PRD_SHEET_, PRD_HDR_); }
function prodiDaftar_() {
  if (PRD_MEMO_) return PRD_MEMO_;
  const sh = prodiSheet_();
  const rows = sh.getLastRow() < 2 ? [] : sh.getRange(2, 1, sh.getLastRow() - 1, PRD_HDR_.length).getValues();
  PRD_MEMO_ = rows.filter(function (r) { return String(r[0]).trim(); }).map(function (r) {
    return { id: String(r[0]).trim(), kode: String(r[1] || '').trim(), nama: String(r[2] || '').trim(), aktif: String(r[3] || 'Aktif').trim() !== 'Nonaktif', urutan: Number(r[4]) || 0 };
  }).sort(function (a, b) { return a.urutan - b.urutan || (a.nama.toLowerCase() < b.nama.toLowerCase() ? -1 : 1); });
  return PRD_MEMO_;
}
function prodiById_(id) { id = String(id || '').trim(); return prodiDaftar_().filter(function (p) { return p.id === id; })[0] || null; }
function prodiNama_(id) { const p = prodiById_(id); return p ? p.nama : String(id || ''); }
function prodiAktifId_(id) { const p = prodiById_(id); return p && p.aktif ? p.id : ''; }
function prodiNormUser_(utama, tambahan) {
  const u = prodiById_(utama) ? String(utama).trim() : '';
  const arr = Array.isArray(tambahan) ? tambahan : String(tambahan || '').split(',');
  const t = []; arr.forEach(function (x) { x = String(x).trim(); if (x && x !== u && prodiById_(x) && t.indexOf(x) === -1) t.push(x); });
  return { utama: u, tambahan: t.join(',') };
}
function prodiUserIds_(email) {
  const em = String(email || '').trim().toLowerCase();
  if (!em) return [];
  if (PRD_USER_MEMO_[em]) return PRD_USER_MEMO_[em];
  const u = cariUserBaris_(em), out = [];
  if (u) {
    const a = String(u.data[COL.USERS.PRODI] || '').trim(); if (a) out.push(a);
    String(u.data[COL.USERS.PRODI2] || '').split(',').forEach(function (x) { x = x.trim(); if (x && out.indexOf(x) === -1) out.push(x); });
  }
  PRD_USER_MEMO_[em] = out;
  return out;
}
function prodiNorm_(s) { return String(s || '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim(); }
function prodiCocok_(teks) {
  const n = prodiNorm_(teks); if (!n) return null;
  return prodiDaftar_().filter(function (p) { return p.aktif && (prodiNorm_(p.nama) === n || (p.kode && prodiNorm_(p.kode) === n)); })[0] || null;
}
function getProdiPublik() {
  try { return { success: true, prodi: prodiDaftar_().filter(function (p) { return p.aktif; }).map(function (p) { return { id: p.id, nama: p.nama }; }) }; }
  catch (e) { logError_('getProdiPublik', e); return { success: true, prodi: [] }; }
}
function getProdiDaftar(token) { requireAdmin_(token); return { success: true, prodi: prodiDaftar_() }; }
function simpanProdi(token, p) {
  const user = requireSuper_(token);
  return auditCall_(user, 'simpanProdi', [p && p.nama], function () {
    return runLocked_(function () {
      PRD_MEMO_ = null;
      p = p || {};
      const nama = String(p.nama || '').replace(/\s+/g, ' ').trim().slice(0, 100), kode = String(p.kode || '').trim().slice(0, 20);
      if (!nama) return { success: false, message: 'Nama program studi wajib diisi.' };
      const ada = prodiDaftar_(), id = String(p.id || '').trim();
      if (ada.some(function (x) { return x.id !== id && prodiNorm_(x.nama) === prodiNorm_(nama); })) return { success: false, message: 'Nama program studi sudah ada.' };
      if (kode && ada.some(function (x) { return x.id !== id && x.kode && x.kode.toLowerCase() === kode.toLowerCase(); })) return { success: false, message: 'Kode sudah dipakai program studi lain.' };
      const sh = prodiSheet_(), status = String(p.status) === 'Nonaktif' ? 'Nonaktif' : 'Aktif';
      let row = id ? findRowById_(sh, id, 1, true) : -1;
      const urut = Number(p.urutan) || (row > 0 ? Number(sh.getRange(row, 5).getValue()) || 0 : ada.length + 1);
      if (row > 0) { sh.getRange(row, 1, 1, PRD_HDR_.length).setValues([[id, kode, nama, status, urut, nowStr_()]]); }
      else sh.appendRow(['PRD-' + Utilities.getUuid().slice(0, 6).toUpperCase(), kode, nama, status, urut, nowStr_()]);
      PRD_MEMO_ = null; bumpDataVersion_();
      return { success: true, message: 'Program studi tersimpan.' };
    });
  });
}
// ---------- impor dari sumber yang sudah ada ----------
function prodiBacaSumber_() {   // -> [{sumber, nama, unit}] dari sumber kustom (kolom Prodi/Unit) dan profil pemohon
  const out = [];
  lynSumberKustom_().forEach(function (s) {
    if (String(s.aktif) === 'false' || !s.kolomUnit) return;
    const sh = getSheetOrNull_(s.tab); if (!sh || sh.getLastRow() < 2 || lynTabTerlarang_(s.tab)) return;
    const d = sh.getDataRange().getValues(), iU = lynIdxKolom_(d[0], s.kolomUnit), iN = lynIdxKolom_(d[0], s.kolomNama);
    if (iU < 0) return;
    for (let i = 1; i < d.length && i < 6000; i++) { const u = String(d[i][iU] || '').trim(); if (u) out.push({ sumber: s.nama, nama: iN >= 0 ? String(d[i][iN] || '').trim() : '', unit: u }); }
  });
  return out;
}
function prodiImporKandidat(token) {
  requireSuper_(token);
  const hit = {}, add = function (teks, sumber) { teks = String(teks || '').replace(/\s+/g, ' ').trim(); if (!teks || teks.length > 100 || prodiCocok_(teks)) return; const k = prodiNorm_(teks); if (!hit[k]) hit[k] = { teks: teks, jumlah: 0, sumber: {} }; hit[k].jumlah++; hit[k].sumber[sumber] = true; };
  prodiBacaSumber_().forEach(function (r) { add(r.unit, r.sumber); });
  const ps = lynProfilSheet_();
  if (ps.getLastRow() > 1) ps.getRange(2, 1, ps.getLastRow() - 1, LYN_PRF_HDR_.length).getValues().forEach(function (r) { add(r[3], 'Profil pemohon'); });
  const daftar = Object.keys(hit).map(function (k) { const h = hit[k]; return { teks: h.teks, jumlah: h.jumlah, sumber: Object.keys(h.sumber).join(', ') }; })
    .sort(function (a, b) { return b.jumlah - a.jumlah; }).slice(0, 300);
  return { success: true, kandidat: daftar };
}
function prodiImporTambah(token, daftar) {
  const user = requireSuper_(token);
  return auditCall_(user, 'prodiImporTambah', [Array.isArray(daftar) ? daftar.length : 0], function () {
    return runLocked_(function () {
      PRD_MEMO_ = null;
      const sh = prodiSheet_(); let n = 0, urut = prodiDaftar_().length;
      (Array.isArray(daftar) ? daftar : []).slice(0, 200).forEach(function (x) {
        const nama = String((x && x.nama) || '').replace(/\s+/g, ' ').trim().slice(0, 100); if (!nama || prodiCocok_(nama) || prodiDaftar_().some(function (p) { return prodiNorm_(p.nama) === prodiNorm_(nama); })) return;
        sh.appendRow(['PRD-' + Utilities.getUuid().slice(0, 6).toUpperCase(), String((x && x.kode) || '').trim().slice(0, 20), nama, 'Aktif', ++urut, nowStr_()]); PRD_MEMO_ = null; n++;
      });
      bumpDataVersion_();
      return { success: true, message: n + ' program studi ditambahkan.' };
    });
  });
}
function prodiPetakanPratinjau(token) {
  requireSuper_(token);
  const sh = getSheetOrNull_('Users');
  if (!sh || sh.getLastRow() < 2) return { success: true, cocok: [], tidak: [] };
  const profil = {}, ps = lynProfilSheet_();
  if (ps.getLastRow() > 1) ps.getRange(2, 1, ps.getLastRow() - 1, LYN_PRF_HDR_.length).getValues().forEach(function (r) { const u = String(r[3] || '').trim(); if (u) profil[String(r[0]).trim().toLowerCase()] = u; });
  const peta = {}, ganda = {};
  prodiBacaSumber_().forEach(function (r) { const k = prodiNorm_(r.nama); if (!k) return; if (peta[k] && prodiNorm_(peta[k].unit) !== prodiNorm_(r.unit)) ganda[k] = true; else peta[k] = r; });
  const cocok = [], tidak = [];
  sh.getDataRange().getValues().slice(1).forEach(function (r) {
    const em = String(r[COL.USERS.EMAIL] || '').trim(); if (!em || String(r[COL.USERS.STATUS] || 'Aktif').trim() !== 'Aktif' || String(r[COL.USERS.PRODI] || '').trim()) return;
    const nama = String(r[COL.USERS.NAMA] || '').trim(), kn = prodiNorm_(nama);
    let teks = profil[em.toLowerCase()] || '', asal = teks ? 'Profil pemohon' : '';
    if (!teks && kn && peta[kn] && !ganda[kn]) { teks = peta[kn].unit; asal = peta[kn].sumber + ' (nama sama)'; }
    if (!teks) return;
    const m = prodiCocok_(teks);
    if (m) { if (cocok.length < 500) cocok.push({ email: em, nama: nama, prodiId: m.id, prodiNama: m.nama, asal: asal }); }
    else if (tidak.length < 300) tidak.push({ email: em, nama: nama, teks: teks, asal: asal });
  });
  return { success: true, cocok: cocok, tidak: tidak };
}
function prodiPetakanTerapkan(token, daftar) {
  const user = requireSuper_(token);
  return auditCall_(user, 'prodiPetakanTerapkan', [Array.isArray(daftar) ? daftar.length : 0], function () {
    return runLocked_(function () {
      let n = 0;
      (Array.isArray(daftar) ? daftar : []).slice(0, 600).forEach(function (x) {
        const u = cariUserBaris_(x && x.email), pr = prodiNormUser_(x && x.prodiId, '');
        if (!u || !pr.utama || String(u.data[COL.USERS.PRODI] || '').trim()) return;
        usersPastikanKolom_(u.sheet); u.sheet.getRange(u.row, COL.USERS.PRODI + 1).setValue(pr.utama); n++;
      });
      bumpDataVersion_();
      return { success: true, message: n + ' akun diberi prodi.' };
    });
  });
}

// ══════════ CEK KONFIGURASI (Pengaturan Sistem) ══════════
function cekKonfigurasi(token) {
  requireSuper_(token);
  const hasil = [];
  const add = function (st, nama, ket) { hasil.push({ status: st, nama: nama, ket: ket || '' }); };
  const idDari = function (v) { v = String(v || '').trim(); const m = v.match(/[-\w]{25,}/); return m ? m[0] : ''; };
  let s = {};
  try { s = getSettings_().data || {}; } catch (e) { add('gagal', 'Pengaturan', 'Sheet Settings tidak terbaca.'); }
  const folder = function (k, nama, wajib) {
    const v = String(s[k] || '').trim();
    if (!v) return add(wajib ? 'gagal' : 'lewat', nama, wajib ? 'Belum diisi.' : 'Belum diisi (opsional).');
    const id = idDari(v); if (!id) return add('gagal', nama, 'Format ID tidak dikenali.');
    try { DriveApp.getFolderById(id).getName(); add('ok', nama, 'Folder dapat dibuka.'); } catch (e) { add('gagal', nama, 'Folder tidak dapat dibuka. Periksa ID dan hak akses akun pemilik aplikasi.'); }
  };
  const berkas = function (k, nama, wajib) {
    const v = String(s[k] || '').trim();
    if (!v) return add(wajib ? 'gagal' : 'lewat', nama, wajib ? 'Belum diisi.' : 'Belum diisi (opsional).');
    const id = idDari(v); if (!id) return add('gagal', nama, 'Format ID tidak dikenali.');
    try { DriveApp.getFileById(id).getName(); add('ok', nama, 'Template dapat dibuka.'); } catch (e) { add('gagal', nama, 'Template tidak dapat dibuka. Periksa ID dan hak akses.'); }
  };
  folder('folderId', 'Folder berkas rapat', true);
  berkas('templateLengkap', 'Template berkas lengkap', true);
  berkas('templateHadir', 'Template daftar hadir', true);
  berkas('templateNotulen', 'Template notulen', false);
  folder('folderNotulen', 'Folder notulen', false);
  berkas('stTmpl1', 'Template surat tugas 1 orang', false);
  folder('stFolderGen', 'Folder hasil surat tugas', false);
  berkas('stpTmplID', 'Template surat tugas panitia', false);
  folder('stpFolderGen', 'Folder hasil surat tugas panitia', false);
  // Alamat aplikasi untuk tautan QR/verifikasi
  try {
    const manual = PropertiesService.getScriptProperties().getProperty('APP_URL_PUBLIK') || '';
    const url = urlAplikasi_();
    if (manual) add('ok', 'Alamat aplikasi untuk QR', 'Memakai alamat tetap (APP_URL_PUBLIK).');
    else if (!url) add('cek', 'Alamat aplikasi untuk QR', 'Alamat belum terbaca. Buka dari deployment web app.');
    else if (/\/dev$/.test(url)) add('cek', 'Alamat aplikasi untuk QR', 'Anda sedang di test deployment (/dev). Tautan QR dinormalisasi ke /exec, tetapi harus ada deployment publik dengan akses "Anyone".');
    else add('ok', 'Alamat aplikasi untuk QR', 'Memakai alamat deployment (/exec).');
  } catch (e) { add('cek', 'Alamat aplikasi untuk QR', 'Tidak dapat diperiksa.'); }
  // Email
  try {
    const kuota = MailApp.getRemainingDailyQuota();
    add(kuota > 20 ? 'ok' : 'cek', 'Kuota email harian', 'Sisa ' + kuota + ' email hari ini.');
  } catch (e) { add('cek', 'Kuota email harian', 'Tidak dapat dibaca.'); }
  try {
    const ke = String(s.kontakEmail || '').trim();
    add(ke ? 'ok' : 'cek', 'Email kontak balasan', ke ? 'Terisi.' : 'Belum diisi (memakai bawaan). Isi di Identitas & Kontak Email.');
  } catch (e) {}
  // Master prodi
  try { const n = prodiDaftar_().filter(function (p) { return p.aktif; }).length; add(n ? 'ok' : 'lewat', 'Master Prodi', n ? n + ' prodi aktif.' : 'Belum ada prodi aktif (hanya perlu bila layanan dibatasi per prodi).'); } catch (e) {}
  const r = { ok: 0, cek: 0, gagal: 0, lewat: 0 }; hasil.forEach(function (h) { r[h.status]++; });
  return { success: true, hasil: hasil, ringkas: r, waktu: nowStr_() };
}


// ══════════ SIAPA YANG BOLEH MEMINJAM ASET ══════════
const AS_PEMINJAM_OPSI_ = ['Admin', 'Dosen', 'Tendik', 'Mahasiswa', 'Alumni', 'Lainnya'];
function asPeminjamPilih_() {
  const raw = String(PropertiesService.getScriptProperties().getProperty('ASET_PEMINJAM') || '').trim();
  if (!raw) return null;   // kosong = semua
  return raw.split(',').map(function (x) { return x.trim(); }).filter(function (x) { return AS_PEMINJAM_OPSI_.indexOf(x) !== -1; });
}
function asBolehPinjam_(u) {
  const p = asPeminjamPilih_(); if (!p) return true;
  const g = isAdm_(u.role) ? 'Admin' : (lynKatNorm_(u.kategori !== undefined ? u.kategori : lynKategoriDari_(u.email)) || 'Lainnya');
  return p.indexOf(g) !== -1;
}
function asWajibBolehPinjam_(u) {
  if (!asBolehPinjam_(u)) throw new Error('AKSES_DITOLAK: Peminjaman aset belum dibuka untuk akun Anda.');
}
function getAsetPeminjam(token) {
  requireSuper_(token);
  return { success: true, pilih: asPeminjamPilih_() || [], semua: !asPeminjamPilih_(), opsi: AS_PEMINJAM_OPSI_ };
}
function simpanAsetPeminjam(token, daftar) {
  const u = requireSuper_(token);
  const l = (Array.isArray(daftar) ? daftar : []).map(String).filter(function (x) { return AS_PEMINJAM_OPSI_.indexOf(x) !== -1; });
  const semua = l.length === 0 || l.length === AS_PEMINJAM_OPSI_.length;
  PropertiesService.getScriptProperties().setProperty('ASET_PEMINJAM', semua ? '' : l.join(','));
  try { auditCall_(u, 'simpanAsetPeminjam', [{ id: semua ? 'semua' : l.join(',') }], function () { return true; }); } catch (e) {}
  return { success: true, message: semua ? 'Peminjaman aset dibuka untuk semua akun.' : 'Peminjaman aset dibuka untuk: ' + l.join(', ') + '.' };
}


// ══════════ PENCARIAN PEMOHON "AJUKAN ATAS NAMA" (gabungan sumber) ══════════
// Mencari di Akun, Sheet Pegawai, dan semua Sumber Data aktif. Hanya hasil yang cocok dengan sebuah akun yang dapat dipilih.
function layananCariPemohon_(qIn) {
  const q = String(qIn || '').trim().toLowerCase();
  if (q.length < 3) return { success: true, hasil: [] };
  const MAKS = 15, hasil = [], lihat = {};
  const sh = getSheetOrNull_('Users');
  const prf = {}, ps = lynProfilSheet_();
  if (ps.getLastRow() > 1) ps.getRange(2, 1, ps.getLastRow() - 1, LYN_PRF_HDR_.length).getValues().forEach(function (r) { prf[String(r[0]).trim().toLowerCase()] = { induk: String(r[2] || ''), unit: String(r[3] || ''), jabatan: String(r[4] || '') }; });
  const akun = [], perInduk = {}, perNama = {};
  if (sh && sh.getLastRow() > 1) sh.getDataRange().getValues().slice(1).forEach(function (r) {
    const em = String(r[COL.USERS.EMAIL] || '').trim(); if (em.indexOf('@') < 1) return;
    if (String(r[COL.USERS.STATUS] || 'Aktif').trim() !== 'Aktif') return;
    const pr = prf[em.toLowerCase()] || {}, idl = String(r[COL.USERS.ID] || '').trim();
    const o = { email: em, nama: String(r[COL.USERS.NAMA] || '').trim(), induk: pr.induk || idl, idl: idl, unit: pr.unit || '', jabatan: pr.jabatan || '', kategori: lynKatNorm_(r[COL.USERS.KATEGORI]) };
    akun.push(o);
    [o.induk, o.idl].forEach(function (k) { k = String(k || '').toLowerCase(); if (k) (perInduk[k] = perInduk[k] || []).push(o); });
    const nk = o.nama.toLowerCase(); if (nk) (perNama[nk] = perNama[nk] || []).push(o);
  });
  const tambah = function (o, sumber) {
    const key = o.email ? 'e:' + o.email.toLowerCase() : 'x:' + (o.nomor_induk || '') + '|' + o.nama.toLowerCase();
    if (lihat[key]) return; lihat[key] = 1;
    hasil.push({ nama: o.nama, email: o.email || '', nomor_induk: o.nomor_induk || '', unit: o.unit || '', jabatan: o.jabatan || '', kategori: o.kategori || '', sumber: sumber, punyaAkun: !!o.email });
  };
  akun.forEach(function (o) {
    if (hasil.length >= MAKS) return;
    if (o.nama.toLowerCase().indexOf(q) === -1 && String(o.induk).toLowerCase().indexOf(q) === -1 && o.idl.toLowerCase().indexOf(q) === -1) return;
    tambah({ nama: o.nama, email: o.email, nomor_induk: o.induk, unit: o.unit, jabatan: o.jabatan, kategori: o.kategori }, 'Akun');
  });
  const perEmail = {}; akun.forEach(function (o) { perEmail[o.email.toLowerCase()] = o; });
  const emailPeg = {}, shPg = getSheetOrNull_('Pegawai');
  if (shPg && shPg.getLastRow() > 1) shPg.getDataRange().getValues().slice(1).forEach(function (r) {
    const em = String(r[COL.PEGAWAI.EMAIL] || '').trim().toLowerCase(); if (!em) return;
    const nik = String(r[COL.PEGAWAI.NIK] || '').trim().toLowerCase(), nm = String(r[COL.PEGAWAI.NAMA] || '').trim().toLowerCase();
    if (nik) emailPeg['n:' + nik] = em; if (nm) emailPeg['m:' + nm] = em;
  });
  const cocokAkun = function (e) {
    const em = emailPeg['n:' + String(e.nomor_induk || '').toLowerCase()] || emailPeg['m:' + String(e.nama || '').toLowerCase()];
    if (em && perEmail[em]) return perEmail[em];
    const k = String(e.nomor_induk || '').toLowerCase();
    if (k && perInduk[k] && perInduk[k].length === 1) return perInduk[k][0];
    const n = perNama[String(e.nama || '').toLowerCase()];
    return n && n.length === 1 ? n[0] : null;
  };
  const sumberLain = [{ label: 'Pegawai', sh: getSheetOrNull_('Pegawai'), peta: { tetap: true, nama: COL.PEGAWAI.NAMA, induk: COL.PEGAWAI.NIK, unit: -1, jabatan: COL.PEGAWAI.KETERANGAN, kategori: -1 } }];
  lynSumberKustom_().forEach(function (sm) { if (sm.aktif !== false && !lynTabTerlarang_(sm.tab)) sumberLain.push({ label: sm.nama, sh: getSheetOrNull_(sm.tab), peta: sm }); });
  sumberLain.forEach(function (sl) {
    if (hasil.length >= MAKS) return;
    lynCariSheet_(sl.sh, sl.peta, q, [], MAKS - hasil.length + 5, sl.label).forEach(function (e) {
      if (hasil.length >= MAKS) return;
      const a = cocokAkun(e);
      tambah({ nama: e.nama, email: a ? a.email : '', nomor_induk: e.nomor_induk, unit: e.unit || (a && a.unit) || '', jabatan: e.jabatan || (a && a.jabatan) || '', kategori: e.kategori || (a && a.kategori) || '' }, sl.label);
    });
  });
  hasil.sort(function (x, y) { return (y.punyaAkun ? 1 : 0) - (x.punyaAkun ? 1 : 0); });
  return { success: true, hasil: hasil };
}
function layananCariPemohon(token, q) { requireAdmin_(token); return lynBungkus_(function () { return layananCariPemohon_(q); }, 'layananCariPemohon'); }

// ══════════ BUATKAN AKUN DARI HASIL PENCARIAN ATAS NAMA ══════════
function passwordSementara_() {
  const huruf = 'abcdefghjkmnpqrstuvwxyzABCDEFGHJKLMNPQRSTUVWXYZ', angka = '23456789';
  const pilih = function (s, n) { let o = ''; for (let i = 0; i < n; i++) o += s.charAt(Math.floor(Math.random() * s.length)); return o; };
  const a = (pilih(huruf, 6) + pilih(angka, 3)).split('');
  for (let i = a.length - 1; i > 0; i--) { const j = Math.floor(Math.random() * (i + 1)); const t = a[i]; a[i] = a[j]; a[j] = t; }
  return a.join('');
}
function layananBuatAkunPemohon(token, p) {
  const user = requireAdmin_(token);
  p = p || {};
  const aman = { nama: p.nama, nomorInduk: p.nomorInduk, kategori: p.kategori, email: p.email };
  return auditCall_(user, 'layananBuatAkunPemohon', [aman], function () {
    return runLocked_(function () {
      try {
        const nama = String(p.nama || '').replace(/[\r\n]+/g, ' ').trim().slice(0, 120);
        if (!nama) return { success: false, message: 'Nama wajib diisi.' };
        const kat = lynKatNorm_(p.kategori);
        if (!kat) return { success: false, message: 'Pilih kategori: Mahasiswa, Dosen, Tendik, atau Alumni.' };
        const email = String(p.email || '').trim().toLowerCase();
        if (email && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) return { success: false, message: 'Format email tidak valid.' };
        let idLogin = idLoginNorm_(p.nomorInduk);
        if (idLogin === null) idLogin = '';   // NIM/NIP berformat aneh: tidak dipakai sebagai ID login
        if (!email && !idLogin) return { success: false, message: 'Isi email, atau NIM/NIP yang valid (3–40 karakter huruf/angka) agar akun dapat masuk.' };
        if (idLogin && idLoginDipakai_(idLogin, '')) {
          if (!email) return { success: false, message: 'NIM/NIP ini sudah dipakai sebagai ID login akun lain. Cari ulang: kemungkinan orangnya sudah punya akun.' };
          idLogin = '';
        }
        if (email && cariUserBaris_(email)) return { success: false, message: 'Email ini sudah terdaftar. Cari ulang: orangnya sudah punya akun.' };
        const pw = passwordSementara_();
        const prodi = String(p.prodi || '').trim();
        const hp = String(p.hp || '').replace(/[^0-9+()\-\s]/g, '').trim().slice(0, 20);
        const r = simpanUser_({ email: email, nama: nama, hp: hp, role: 'User', password: pw, foto: '', menuAccess: LYN_MENU_PEMOHON_DEFAULT_, status: 'Aktif', kategori: kat, idLogin: idLogin, prodi: prodi, prodi2: '' });
        if (!r.success) return r;
        const kunci = email || kunciDariId_(idLogin);
        try { lynProfilTulis_(kunci, { jenis: kat, nomorInduk: String(p.nomorInduk || ''), unit: String(p.unit || ''), jabatan: String(p.jabatan || '') }); } catch (e) { logError_('buatAkunProfil', e); }
        let terkirim = false;
        if (email) {
          const url = urlAplikasi_();
          const masuk = idLogin ? 'Masuk dengan ID login ' + idLogin + ' atau email ini.' : 'Masuk dengan email ini.';
          terkirim = kirimEmailAman_(email, '[SIMRAPAT] Akun Anda telah dibuat',
            'Halo ' + nama + ', akun SIMRAPAT Anda telah dibuatkan admin. ' + masuk + ' Password sementara: ' + pw + ' (wajib diganti saat login pertama). ' + (url ? 'Alamat: ' + url : ''),
            emailKodeHtml_('Akun Anda telah dibuat', nama, 'Admin telah membuatkan akun SIMRAPAT untuk Anda. ' + masuk + ' Gunakan password sementara berikut, lalu Anda akan diminta menggantinya.', pw, 'Demi keamanan, jangan bagikan password ini.', { kategori: 'Akun baru', tombol: url ? [{ teks: 'Buka aplikasi', url: url }] : undefined }));
        }
        bumpDataVersion_();
        return { success: true, message: 'Akun berhasil dibuat.', akun: { email: kunci, nama: nama, kategori: kat, nomor_induk: String(p.nomorInduk || ''), unit: String(p.unit || ''), jabatan: String(p.jabatan || '') }, idLogin: idLogin, emailNyata: !!email, terkirim: terkirim, password: pw };
      } catch (e) { logError_('layananBuatAkunPemohon', e); return { success: false, message: e.message }; }
    });
  });
}

// ══════════ PENGAJUAN PERUBAHAN DATA PROFIL ══════════
const PUB_SHEET_ = 'Perubahan_Profil';
const PUB_HDR_ = ['ID', 'Email', 'Nama', 'Bidang', 'Nilai Lama', 'Nilai Baru', 'Alasan', 'Status', 'Diajukan', 'Diproses', 'Diproses Oleh', 'Catatan'];
const PUB_BIDANG_ = { nama: 'Nama', nomorInduk: 'NIM/NIP', unit: 'Prodi / Unit', jabatan: 'Jabatan' };
function pubSheet_() { return lynSheet_(PUB_SHEET_, PUB_HDR_); }
function pubObj_(r, i) { return { id: String(r[0]), email: String(r[1]), nama: String(r[2]), bidang: String(r[3]), bidangNama: PUB_BIDANG_[String(r[3])] || String(r[3]), lama: String(r[4]), baru: String(r[5]), alasan: String(r[6]), status: String(r[7]), diajukan: lynStr_(r[8]), diproses: lynStr_(r[9]), oleh: String(r[10] || ''), catatan: String(r[11] || '') }; }
function pubBaca_() { const sh = pubSheet_(); return sh.getLastRow() < 2 ? [] : sh.getRange(2, 1, sh.getLastRow() - 1, PUB_HDR_.length).getValues(); }
function profilUbahAjukan_(user, p) {
  p = p || {};
  const bidang = String(p.bidang || ''); if (!PUB_BIDANG_[bidang]) return { success: false, message: 'Pilih data yang akan diubah.' };
  const baru = String(p.nilaiBaru || '').replace(/[\r\n]+/g, ' ').trim().slice(0, 120);
  const alasan = String(p.alasan || '').replace(/[\r\n]+/g, ' ').trim().slice(0, 300);
  if (baru.length < 2) return { success: false, message: 'Isi nilai yang benar.' };
  if (alasan.length < 5) return { success: false, message: 'Jelaskan alasan perubahan (minimal 5 karakter).' };
  const em = String(user.email).trim(), u = cariUserBaris_(em), pr = lynProfilBaca_(em).profil;
  const lama = bidang === 'nama' ? String(u ? u.data[COL.USERS.NAMA] : user.nama || '') : String(pr[bidang] || '');
  if (lama.toLowerCase() === baru.toLowerCase()) return { success: false, message: 'Nilai baru sama dengan data saat ini.' };
  const ada = pubBaca_().some(function (r) { return String(r[1]).toLowerCase() === em.toLowerCase() && String(r[3]) === bidang && String(r[7]) === 'Menunggu'; });
  if (ada) return { success: false, message: 'Masih ada pengajuan ' + PUB_BIDANG_[bidang] + ' yang menunggu diproses.' };
  const id = 'PUB-' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyMMddHHmmss') + '-' + Math.floor(Math.random() * 90 + 10);
  pubSheet_().appendRow([id, em, String(u ? u.data[COL.USERS.NAMA] : user.nama || ''), bidang, lama, baru, alasan, 'Menunggu', nowStr_(), '', '', '']);
  return { success: true, message: 'Pengajuan perubahan ' + PUB_BIDANG_[bidang] + ' terkirim. Admin akan memprosesnya.' };
}
function profilUbahAjukan(token, p) { const u = requireMenu_(token, LYN_MENU_PEMOHON_); return lynBungkus_(function () { return runLocked_(function () { return profilUbahAjukan_(u, p); }); }, 'profilUbahAjukan'); }
function profilUbahSaya(token) {
  const u = requireMenu_(token, LYN_MENU_PEMOHON_);
  const em = String(u.email).toLowerCase();
  return { success: true, daftar: pubBaca_().filter(function (r) { return String(r[1]).toLowerCase() === em; }).map(pubObj_).reverse().slice(0, 20) };
}
function profilUbahDaftar(token) {
  requireMenu_(token, LYN_MENU_STAF_);
  const l = pubBaca_().map(pubObj_).reverse();
  return { success: true, menunggu: l.filter(function (x) { return x.status === 'Menunggu'; }).reverse(), selesai: l.filter(function (x) { return x.status !== 'Menunggu'; }).slice(0, 20) };
}
function profilUbahProses(token, id, setuju, catatan) {
  const user = requireMenu_(token, LYN_MENU_STAF_);
  return auditCall_(user, 'profilUbahProses', [{ id: id, setuju: !!setuju }], function () {
    return runLocked_(function () {
      const sh = pubSheet_(), row = findRowById_(sh, String(id), 1, true);
      if (row < 0) return { success: false, message: 'Pengajuan tidak ditemukan.' };
      const r = sh.getRange(row, 1, 1, PUB_HDR_.length).getValues()[0], x = pubObj_(r);
      if (x.status !== 'Menunggu') return { success: false, message: 'Pengajuan ini sudah diproses.' };
      const cat = String(catatan || '').replace(/[\r\n]+/g, ' ').trim().slice(0, 300);
      if (!setuju && cat.length < 3) return { success: false, message: 'Isi alasan penolakan.' };
      if (setuju) {
        if (x.bidang === 'nama') {
          const u = cariUserBaris_(x.email); if (!u) return { success: false, message: 'Akun pemohon tidak ditemukan.' };
          u.sheet.getRange(u.row, COL.USERS.NAMA + 1).setValue(x.baru);
        } else { const p = {}; p[x.bidang] = x.baru; lynProfilTulis_(x.email, p); }
        bumpDataVersion_();
      }
      sh.getRange(row, 8).setValue(setuju ? 'Disetujui' : 'Ditolak');
      sh.getRange(row, 10, 1, 3).setValues([[nowStr_(), user.email, cat]]);
      try {
        kirimEmailAman_(x.email, '[SIMRAPAT] Perubahan data ' + (setuju ? 'disetujui' : 'ditolak'), 'Pengajuan perubahan ' + x.bidangNama + ' Anda ' + (setuju ? 'disetujui.' : 'ditolak. ' + cat),
          emailKodeHtml_('Perubahan data ' + (setuju ? 'disetujui' : 'ditolak'), x.nama, 'Pengajuan perubahan ' + x.bidangNama + ' dari "' + x.lama + '" menjadi "' + x.baru + '" telah ' + (setuju ? 'disetujui dan data Anda sudah diperbarui.' : 'ditolak.'), '', setuju ? 'Data baru akan dipakai pada pengajuan berikutnya.' : 'Alasan: ' + cat, { kategori: 'Data profil' }));
      } catch (e) { logError_('pubEmail', e); }
      return { success: true, message: setuju ? 'Perubahan disetujui dan data diperbarui.' : 'Pengajuan ditolak.' };
    });
  });
}


// Daftar rapat sebagai sumber pengisian Surat Tugas Panitia (identitas kegiatan + peserta)
function getRapatUntukStp(token) {
  const user = requireMenu_(token, ['st-panitia-input']);
  return lynBungkus_(function () {
    const sh = getSheetOrNull_('Rapat');
    if (!sh || sh.getLastRow() < 2) return { success: true, daftar: [] };
    const tz = Session.getScriptTimeZone(), out = [];
    sh.getDataRange().getValues().slice(1).forEach(function (r) {
      const id = String(r[COL.RAPAT.ID] || '').trim(); if (!id) return;
      const t = parseDateLoose_(r[COL.RAPAT.TANGGAL]), ok = t && !isNaN(t.getTime());
      const nm = String(r[COL.RAPAT.PESERTA_NAMA] || '').split('|').map(function (x) { return x.trim(); });
      const em = String(r[COL.RAPAT.PESERTA_EMAIL] || '').split('|').map(function (x) { return x.trim(); });
      const jml = nm.filter(Boolean).length;
      out.push({ id: id, nama: String(r[COL.RAPAT.NAMA] || ''), tgl: ok ? Utilities.formatDate(t, tz, 'yyyy-MM-dd') : '', waktu: ok ? Utilities.formatDate(t, tz, 'dd MMM yyyy, HH:mm') : String(r[COL.RAPAT.TANGGAL] || ''),
        lokasi: String(r[COL.RAPAT.LOKASI] || '').trim(), status: String(r[COL.RAPAT.STATUS] || ''), jumlah: jml, pesertaNama: nm, pesertaEmail: em, _s: ok ? t.getTime() : 0 });
    });
    out.sort(function (a, b) { return b._s - a._s; });
    return { success: true, daftar: out.slice(0, 300).map(function (x) { delete x._s; return x; }) };
  }, 'getRapatUntukStp');
}


// Daftar Surat Tugas dan Surat Tugas Panitia yang sudah terbit, sebagai sumber pengisian agenda rapat
function getSuratUntukRapat(token) {
  requireMenu_(token, ['input-form']);
  return lynBungkus_(function () {
    const tz = Session.getScriptTimeZone(), out = [], peta = rapatPetaSumber_();
    const tglIso = function (v) { const d = parseDateLoose_(v); return (d && !isNaN(d.getTime())) ? Utilities.formatDate(d, tz, 'yyyy-MM-dd') : ''; };
    const lengkap = function (v) { const d = parseDateLoose_(v); return (d && !isNaN(d.getTime())) ? Utilities.formatDate(d, tz, 'dd MMM yyyy') : ''; };
    const stS = getSheetOrNull_('Surat_Tugas');
    if (stS && stS.getLastRow() > 1) stS.getDataRange().getValues().slice(1).forEach(function (r) {
      const id = String(r[COL.ST.ID] || '').trim(); if (!id || normStatusST_(r[COL.ST.STATUS]).toLowerCase() === 'batal') return;
      const nm = pipaBersih_(r[COL.ST.PESERTA_NAMA]), em = pipaBersih_(r[COL.ST.PESERTA_EMAIL]), t = tglIso(r[COL.ST.TGL_MULAI]);
      out.push({ jenis: 'ST', key: 'ST:' + id, id: id, nomor: String(r[COL.ST.NOMOR] || ''), judul: String(r[COL.ST.JUDUL] || ''), tgl: t, tglTeks: lengkap(r[COL.ST.TGL_MULAI]), jam: normJam_(r[COL.ST.JAM_MULAI]),
        tempat: String(r[COL.ST.TEMPAT] || '').trim(), pejabat: String(r[COL.ST.PEJABAT_NAMA] || '').trim(), pejabatJabatan: String(r[COL.ST.PEJABAT_JABATAN] || '').trim(),
        pesertaNama: nm, pesertaEmail: em, jumlah: nm.filter(Boolean).length, status: normStatusST_(r[COL.ST.STATUS]), rapat: peta['ST:' + id] || [], _s: t });
    });
    const sp = getSheetOrNull_('Surat_Tugas_Panitia');
    if (sp && sp.getLastRow() > 1) sp.getDataRange().getValues().slice(1).forEach(function (r) {
      const id = String(r[COL.STP.ID] || '').trim(); if (!id || normStatusST_(r[COL.STP.STATUS]).toLowerCase() === 'batal') return;
      const nm = pipaBersih_(r[COL.STP.PESERTA_NAMA]), t = tglIso(r[COL.STP.TGL_MULAI]);
      out.push({ jenis: 'STP', key: 'STP:' + id, id: id, nomor: String(r[COL.STP.NOMOR] || ''), judul: String(r[COL.STP.JUDUL] || ''), tgl: t, tglTeks: lengkap(r[COL.STP.TGL_MULAI]), jam: '',
        tempat: String(r[COL.STP.TEMPAT] || '').trim(), pejabat: String(r[COL.STP.PEJABAT_NAMA] || '').trim(), pejabatJabatan: String(r[COL.STP.PEJABAT_JABATAN] || '').trim(),
        pesertaNama: nm, pesertaEmail: [], jumlah: nm.filter(Boolean).length, status: normStatusST_(r[COL.STP.STATUS]), rapat: peta['STP:' + id] || [], _s: t });
    });
    out.sort(function (a, b) { return a._s < b._s ? 1 : a._s > b._s ? -1 : 0; });
    return { success: true, daftar: out.slice(0, 300).map(function (x) { delete x._s; return x; }) };
  }, 'getSuratUntukRapat');
}
