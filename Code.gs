/**
 * =====================================================================
 * BACKEND SATGAS - SISTEM ABSENSI TERPADU PETUGAS - UNIVERSITAS JABAL GHAFUR (UNIGHA)
 * Platform: Google Apps Script + Google Sheets Database
 * =====================================================================
 * Cara Setup:
 * 1. Buat Google Spreadsheet baru.
 * 2. Klik menu Extensions (Ekstensi) > Apps Script.
 * 3. Hapus kode lama di Code.gs, tempelkan seluruh kode ini.
 * 4. Jalankan fungsi `setupDatabase()` sekali saja.
 * 5. Deploy > New deployment > Web App > Execute as: Me > Who has access: Anyone.
 * 6. Salin URL /exec ke Vercel sebagai APPS_SCRIPT_URL.
 */

const SPREADSHEET_ID = '1WQv-B6bls_Fkm6W3jy6zcMNnE5Bwo3AV3DXAdEcQbpA';

/** Membuka Spreadsheet database berdasarkan ID */
function getDb() {
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

const SHEET_USERS = 'Users';
const SHEET_POSTS = 'Posts';
const SHEET_LOGS  = 'Logs';

/** Halaman web ada di Vercel; Apps Script hanya menjadi API */
function doGet() {
  return ContentService.createTextOutput('API SATGAS aktif');
}

/**
 * Jalankan fungsi ini SEKALI dari editor Apps Script untuk membuat
 * struktur database (3 Sheet + data awal) secara otomatis.
 */
function setupDatabase() {
  const ss = getDb();

  // 1. Sheet Users
  let sUsers = ss.getSheetByName(SHEET_USERS);
  if (!sUsers) {
    sUsers = ss.insertSheet(SHEET_USERS);
    sUsers.appendRow(['id', 'username', 'password', 'name', 'nrp', 'role', 'shift', 'postId', 'status', 'isOnSchedule']);
    sUsers.appendRow([1, 'admin', '123', 'Dr. H. Sulaiman', 'ADM-001', 'admin', 'Full Access', 'POS-01', 'Aktif', true]);
    sUsers.appendRow([2, 'op', '123', 'Cut Nadia, S.Kom', 'OPR-002', 'operator', '08:00 - 16:00', 'POS-01', 'Aktif', true]);
    sUsers.appendRow([3, 'budi', '123', 'Budi Santoso', 'SEC-101', 'user', 'Shift Malam (20:00 - 08:00)', 'POS-01', 'Aktif', true]);
    sUsers.appendRow([4, 'andi', '123', 'Andi Saputra', 'SEC-102', 'user', 'Shift Pagi (08:00 - 16:00)', 'POS-02', 'Aktif', false]);
  }

  // 2. Sheet Posts (Titik Koordinat Pos Jaga)
  let sPosts = ss.getSheetByName(SHEET_POSTS);
  if (!sPosts) {
    sPosts = ss.insertSheet(SHEET_POSTS);
    sPosts.appendRow(['id', 'name', 'lat', 'lng', 'radius']);
    sPosts.appendRow(['POS-01', 'Pos Gerbang Utama UNIGHA', 5.38945, 95.95542, 10]);
    sPosts.appendRow(['POS-02', 'Pos Gedung Rektorat', 5.38985, 95.95580, 10]);
    sPosts.appendRow(['POS-03', 'Pos Fakultas Teknik', 5.38910, 95.95610, 10]);
  }

  // 3. Sheet Logs (Riwayat Absensi)
  let sLogs = ss.getSheetByName(SHEET_LOGS);
  if (!sLogs) {
    sLogs = ss.insertSheet(SHEET_LOGS);
    sLogs.appendRow(['id', 'date', 'time', 'name', 'nrp', 'post', 'distance', 'status', 'note']);
    sLogs.appendRow(['LOG-101', '2026-12-26', '20:02:15', 'Budi Santoso', 'SEC-101', 'Pos Gerbang Utama UNIGHA', '3.8 m', 'HADIR', 'Wajah & Kedip 2x Terverifikasi']);
  }

  return 'Setup Database Berhasil!';
}

/**
 * Helper: Mengubah isi Sheet menjadi Array of Objects JSON
 */
function sheetToObjects(sheetName) {
  const sheet = getDb().getSheetByName(sheetName);
  if (!sheet) return [];
  const data = sheet.getDataRange().getValues();
  const tampil = sheet.getDataRange().getDisplayValues();
  if (data.length < 2) return [];
  const headers = data[0];
  return data.slice(1).map((row, r) => {
    const obj = {};
    headers.forEach((h, i) => {
      // Jam diambil persis seperti tampilan sel agar tidak bergeser zona waktu
      const v = h === 'time' ? tampil[r + 1][i] : row[i];
      // Tanggal/jam harus berupa teks agar bisa dikirim ke halaman web
      obj[h] = v instanceof Date
        ? Utilities.formatDate(v, getDb().getSpreadsheetTimeZone(), 'yyyy-MM-dd')
        : v;
    });
    return obj;
  });
}

/**
 * Mengambil seluruh data awal (Users, Posts, Logs) dari Google Sheets
 */
function getInitialData(username, password) {
  try {
    const me = cekAkun(username, password);
    return {
      ok: true,
      // Password tidak pernah dikirim ke browser
      users: sheetToObjects(SHEET_USERS).map(u => {
        delete u.password;
        u.isOnSchedule = String(u.isOnSchedule).toUpperCase() === 'TRUE';
        // Data wajah hanya untuk Admin dan pemiliknya sendiri
        if (me.role !== 'admin' && u.id !== me.id) delete u.face;
        return u;
      }),
      posts: sheetToObjects(SHEET_POSTS),
      logs: sheetToObjects(SHEET_LOGS).reverse() // Terbaru di atas
    };
  } catch (err) {
    return { ok: false, message: err.toString() };
  }
}

/** Memastikan pemanggil punya akun yang sah (dan role tertentu bila diminta) */
function cekAkun(username, password, role) {
  const res = loginUser(username, password);
  if (!res.ok || (role && res.user.role !== role)) throw new Error('Akses ditolak');
  return res.user;
}

/**
 * Login User via Database Google Sheets
 */
function loginUser(username, password) {
  try {
    const users = sheetToObjects(SHEET_USERS);
    const u = users.find(x =>
      String(x.username).toLowerCase() === String(username).toLowerCase() &&
      String(x.password) === String(password)
    );
    if (!u) return { ok: false, message: 'Username atau Password salah!' };
    u.isOnSchedule = (u.isOnSchedule === true || String(u.isOnSchedule).toUpperCase() === 'TRUE');
    delete u.password;
    return { ok: true, user: u };
  } catch (err) {
    return { ok: false, message: err.toString() };
  }
}

/**
 * Menyimpan Log Absensi (HADIR / DITOLAK) ke Google Sheets
 */
function saveAttendanceLog(username, password, log) {
  try {
    const me = cekAkun(username, password);
    log.name = me.name;
    log.nrp = me.nrp;
    const sheet = getDb().getSheetByName(SHEET_LOGS);
    sheet.appendRow([
      log.id,
      log.date,
      log.time,
      log.name,
      log.nrp,
      log.post,
      log.distance,
      log.status,
      log.note
    ]);
    return { ok: true };
  } catch (err) {
    return { ok: false, message: err.toString() };
  }
}

/**
 * Menambah Akun Baru ke Sheet Users (Khusus Admin)
 */
function addUserToSheet(username, password, user) {
  try {
    cekAkun(username, password, 'admin');
    if (sheetToObjects(SHEET_USERS).some(u => String(u.username).toLowerCase() === String(user.username).toLowerCase() || u.nrp === user.nrp))
      throw new Error('Username atau NRP sudah terdaftar');
    const sheet = getDb().getSheetByName(SHEET_USERS);
    sheet.appendRow([
      user.id,
      user.username,
      user.password,
      user.name,
      user.nrp,
      user.role,
      user.shift,
      user.postId,
      user.status,
      user.isOnSchedule
    ]);
    if (user.face) tulisKolom(user.id, { face: user.face, team: user.team });
    return { ok: true };
  } catch (err) {
    return { ok: false, message: err.toString() };
  }
}

/**
 * Menghapus Akun dari Sheet Users berdasarkan ID
 */
function deleteUserFromSheet(username, password, id) {
  try {
    cekAkun(username, password, 'admin');
    const sheet = getDb().getSheetByName(SHEET_USERS);
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(id)) {
        sheet.deleteRow(i + 1);
        return { ok: true };
      }
    }
    return { ok: false, message: 'Data tidak ditemukan' };
  } catch (err) {
    return { ok: false, message: err.toString() };
  }
}

/** Mengubah kolom milik satu akun; kolom yang belum ada dibuat otomatis */
function tulisKolom(id, nilai) {
  const sheet = getDb().getSheetByName(SHEET_USERS);
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const row = data.findIndex((r, i) => i > 0 && String(r[0]) === String(id));
  if (row < 0) throw new Error('Data tidak ditemukan');
  Object.keys(nilai).forEach(k => {
    let col = headers.indexOf(k);
    if (col < 0) {
      col = headers.push(k) - 1;
      sheet.getRange(1, col + 1).setValue(k);
    }
    sheet.getRange(row + 1, col + 1).setValue(nilai[k]);
  });
}

/** Daftar / ulang data wajah (khusus Admin) */
function saveFace(username, password, data) {
  try {
    cekAkun(username, password, 'admin');
    tulisKolom(data.id, { face: data.face });
    return { ok: true };
  } catch (err) {
    return { ok: false, message: err.toString() };
  }
}

/** Atur shift dan status jadwal (Admin atau Operator) */
function updateSchedule(username, password, data) {
  try {
    if (cekAkun(username, password).role === 'user') throw new Error('Akses ditolak');
    tulisKolom(data.id, { shift: data.shift, isOnSchedule: data.isOnSchedule, team: data.team });
    return { ok: true };
  } catch (err) {
    return { ok: false, message: err.toString() };
  }
}

/** Pintu API untuk halaman yang di-hosting di luar Apps Script (agar kamera bisa dipakai) */
function doPost(e) {
  let hasil;
  try {
    const req = JSON.parse(e.postData.contents);
    const api = { loginUser, getInitialData, saveAttendanceLog, addUserToSheet, deleteUserFromSheet, saveFace, updateSchedule };
    if (!Object.prototype.hasOwnProperty.call(api, req.fn)) throw new Error('Perintah tidak dikenal');
    hasil = api[req.fn].apply(null, req.args);
  } catch (err) {
    hasil = { ok: false, message: err.toString() };
  }
  return ContentService.createTextOutput(JSON.stringify(hasil)).setMimeType(ContentService.MimeType.JSON);
}