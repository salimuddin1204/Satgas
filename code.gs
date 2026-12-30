/**
 * =====================================================================
 * BACKEND SATGAS - SISTEM ABSENSI TERPADU PETUGAS - UNIVERSITAS JABAL GHAFUR (UNIGHA)
 * Platform: Google Apps Script + Google Sheets Database
 * =====================================================================
 * Cara Setup:
 * 1. Buat Google Spreadsheet baru.
 * 2. Klik menu Extensions (Ekstensi) > Apps Script.
 * 3. Hapus kode lama di Code.gs, tempelkan seluruh kode ini.
 * 4. Buat file HTML bernama `index`, tempelkan isi index.html.
 * 4b. Jalankan fungsi `setupDatabase()` sekali saja.
 * 5. Deploy > New deployment > Web App > Execute as: Me > Who has access: Anyone.
 * 6. Untuk Vercel: URL /exec ditulis di index.html (URL_APPS_SCRIPT).
 */

const SPREADSHEET_ID = '1WQv-B6bls_Fkm6W3jy6zcMNnE5Bwo3AV3DXAdEcQbpA';

/** Membuka Spreadsheet database berdasarkan ID */
let dbCache;
function getDb() {
  return dbCache || (dbCache = SpreadsheetApp.openById(SPREADSHEET_ID));
}

/** Token sesi: pengganti password yang disimpan di HP. Otomatis batal bila password diganti. */
function tokenAkun(u) {
  const prop = PropertiesService.getScriptProperties();
  let rahasia = prop.getProperty('RAHASIA_SESI');
  if (!rahasia) {
    rahasia = Utilities.getUuid();
    prop.setProperty('RAHASIA_SESI', rahasia);
  }
  const tanda = Utilities.computeHmacSha256Signature(String(u.username).toLowerCase() + '|' + String(u.password), rahasia);
  return 'tkn:' + Utilities.base64Encode(tanda);
}

const SHEET_USERS = 'Users';
const SHEET_POSTS = 'Posts';
const SHEET_LOGS  = 'Logs';

/** Menampilkan file HTML bernama `index` saat URL /exec dibuka */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('SATGAS | Universitas Jabal Ghafur')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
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
    sUsers.appendRow(['username', 'password', 'name', 'kta', 'role', 'status', 'isOnSchedule']);
    sUsers.appendRow(['admin', 'GantiSaya!', 'Administrator', 'ADM-001', 'admin', 'Aktif', true]);
  }

  // 2. Sheet Posts (Titik Koordinat Pos Jaga)
  let sPosts = ss.getSheetByName(SHEET_POSTS);
  if (!sPosts) {
    sPosts = ss.insertSheet(SHEET_POSTS);
    sPosts.appendRow(['id', 'name', 'lat', 'lng', 'radius']);
    // Titik koordinat diatur Admin lewat aplikasi (menu Titik Pos)
  }

  // 3. Sheet Logs (Riwayat Absensi)
  let sLogs = ss.getSheetByName(SHEET_LOGS);
  if (!sLogs) {
    sLogs = ss.insertSheet(SHEET_LOGS);
    sLogs.appendRow(['id', 'date', 'time', 'name', 'kta', 'post', 'distance', 'status', 'note']);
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
    if (obj.kta !== undefined) obj.nrp = obj.kta;
    if (sheetName === SHEET_USERS) {
      obj.id = idAkun(obj.username);
      obj.role = String(obj.role).trim().toLowerCase();
    }
    return obj;
  });
}

/** ID angka yang tetap, dibuat dari username (sheet tidak perlu kolom id) */
function idAkun(username) {
  return String(username).toLowerCase().split('').reduce((n, c) => (n * 31 + c.charCodeAt(0)) % 2147483647, 7);
}

/** Menambah baris sesuai nama kolom; kolom yang belum ada dibuat otomatis */
function tambahBaris(sheetName, obj) {
  const sheet = getDb().getSheetByName(sheetName);
  const headers = sheet.getLastColumn() ? sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0] : [];
  const nilai = Object.assign({}, obj);
  // Judul kolom lama 'nrp' diganti menjadi 'kta'
  const lama = headers.indexOf('nrp');
  if (lama >= 0 && headers.indexOf('kta') < 0) {
    headers[lama] = 'kta';
    sheet.getRange(1, lama + 1).setValue('kta');
  }
  if (headers.indexOf('kta') >= 0) { nilai.kta = nilai.nrp; delete nilai.nrp; }
  if (sheetName === SHEET_USERS) delete nilai.id;
  Object.keys(nilai).forEach(k => {
    if (headers.indexOf(k) < 0) sheet.getRange(1, headers.push(k)).setValue(k);
  });
  sheet.appendRow(headers.map(k => nilai[k] === undefined ? '' : nilai[k]));
}

/**
 * Mengambil seluruh data awal (Users, Posts, Logs) dari Google Sheets
 */
function getInitialData(username, password) {
  try {
    const me = cekAkun(username, password);
    const akun = sheetToObjects(SHEET_USERS).find(x => x.id === me.id);
    return {
      ok: true,
      meId: me.id,
      token: tokenAkun(akun),
      // Password tidak pernah dikirim ke browser
      users: sheetToObjects(SHEET_USERS).map(u => {
        delete u.password;
        u.isOnSchedule = String(u.isOnSchedule).toUpperCase() === 'TRUE';
        // Data wajah hanya untuk Admin dan pemiliknya sendiri
        if (me.role !== 'admin' && u.id !== me.id) delete u.face;
        // Foto dikirim ke Admin (untuk cetak kartu) dan pemiliknya
        if (me.role !== 'admin' && u.id !== me.id) delete u.photo;
        if (me.role !== 'admin' && u.id !== me.id) delete u.fotoRekam;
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
      (String(x.password) === String(password) || tokenAkun(x) === String(password))
    );
    if (!u) return { ok: false, message: 'Username atau Password salah!' };
    u.isOnSchedule = (u.isOnSchedule === true || String(u.isOnSchedule).toUpperCase() === 'TRUE');
    delete u.password;
    return { ok: true, user: u };
  } catch (err) {
    return { ok: false, message: err.toString() };
  }
}

/** Jam shift (menit sejak 00.00 WIB). Ubah juga di index.html bila jam diganti */
const ZONA = 'Asia/Jakarta';
const SHIFT = [
  { nama: 'Pagi', buka: 420, batasMasuk: 600, pulang: 720, tutup: 765 },
  { nama: 'Sore', buka: 766, batasMasuk: 900, pulang: 1020, tutup: 1080 }
];

function menitDari(waktu) {
  const m = String(waktu).match(/(\d{1,2})\D(\d{2})/);
  if (!m) return 0;
  const jam = /pm/i.test(waktu) ? Number(m[1]) % 12 + 12 : Number(m[1]);
  return jam * 60 + Number(m[2]);
}

/**
 * Menyimpan Log Absensi. Tanggal & jam memakai jam server,
 * sehingga jam HP yang diubah tidak berpengaruh.
 */
function saveAttendanceLog(username, password, log) {
  const kunci = LockService.getScriptLock();
  try {
    kunci.waitLock(20000);
    const me = cekAkun(username, password);
    const kini = new Date();
    const date = Utilities.formatDate(kini, ZONA, 'yyyy-MM-dd');
    const time = Utilities.formatDate(kini, ZONA, 'HH:mm:ss');
    if (log.status === 'HADIR' || log.status === 'PULANG') {
      const menit = menitDari(time);
      const s = SHIFT.filter(x => menit >= x.buka && menit <= x.tutup)[0];
      if (!s) throw new Error('Di luar jam absen');
      const pos = sheetToObjects(SHEET_POSTS)[0];
      if (!pos || !(parseFloat(log.distance) <= (Number(pos.radius) || 10))) throw new Error('Di luar radius pos jaga');
      const hariIni = sheetToObjects(SHEET_LOGS).filter(l => String(l.nrp) === String(me.nrp) && l.date === date &&
        (menitDari(l.time) <= SHIFT[0].tutup ? 'Pagi' : 'Sore') === s.nama);
      const sudah = status => hariIni.some(l => l.status === status);
      if (sudah(log.status)) throw new Error('Sudah tercatat');
      if (log.status === 'HADIR' && menit > s.batasMasuk) throw new Error('Batas absen masuk sudah lewat');
      if (log.status === 'PULANG' && (!sudah('HADIR') || menit < s.pulang)) throw new Error('Belum waktunya absen pulang');
    } else if (log.status !== 'DITOLAK') {
      throw new Error('Status tidak dikenal');
    }
    log.name = me.name;
    log.nrp = me.nrp;
    log.date = date;
    log.time = time;
    tambahBaris(SHEET_LOGS, log);
    SpreadsheetApp.flush();
    return { ok: true, date: date, time: time };
  } catch (err) {
    return { ok: false, message: err.toString() };
  } finally {
    kunci.releaseLock();
  }
}

/**
 * Menambah Akun Baru ke Sheet Users (Khusus Admin)
 */
function addUserToSheet(username, password, user) {
  const kunci = LockService.getScriptLock();
  try {
    kunci.waitLock(20000);
    cekAkun(username, password, 'admin');
    const users = sheetToObjects(SHEET_USERS);
    if (users.some(u => String(u.username).toLowerCase() === String(user.username).toLowerCase()))
      throw new Error('Username sudah terdaftar');
    if (user.face) cekWajahGanda(users, user.face);
    user.nrp = ktaBerikut(users, user.role);
    const baris = Object.assign({}, user);
    ['name', 'username', 'password'].forEach(k => baris[k] = "'" + String(baris[k] || '').trim());
    tambahBaris(SHEET_USERS, baris);
    SpreadsheetApp.flush();
    return { ok: true, nrp: user.nrp, id: idAkun(String(user.username).trim()) };
  } catch (err) {
    return { ok: false, message: err.toString() };
  } finally {
    kunci.releaseLock();
  }
}

/** No. KTA berikutnya mengikuti pola nomor terbesar pada role yang sama */
function ktaBerikut(users, role) {
  const kepala = { admin: 'ADM-', operator: 'OPR-', user: 'SEC-2010-' }[role];
  if (!kepala) throw new Error('Role tidak dikenal');
  let angka = 0;
  users.forEach(u => {
    const k = String(u.nrp).replace(/\s/g, '').toUpperCase(), n = k.slice(kepala.length);
    if (k.indexOf(kepala) === 0 && /^\d+$/.test(n)) angka = Math.max(angka, Number(n));
  });
  return kepala + String(angka + 1).padStart(3, '0');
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
      if (String(idAkun(data[i][data[0].indexOf('username')])) === String(id)) {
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
  const row = data.findIndex((r, i) => i > 0 && String(idAkun(r[headers.indexOf('username')])) === String(id));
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

/** Menolak wajah yang sudah dipakai akun lain (jarak < 0,5 dianggap orang yang sama) */
function cekWajahGanda(users, face, idSendiri) {
  const baru = JSON.parse(face);
  if (!Array.isArray(baru) || baru.length !== 128) throw new Error('Data wajah tidak valid');
  const kembar = users.find(u => {
    if (!u.face || String(u.id) === String(idSendiri)) return false;
    const lama = JSON.parse(u.face);
    return Math.sqrt(lama.reduce((n, x, i) => n + (x - baru[i]) * (x - baru[i]), 0)) < 0.5;
  });
  if (kembar) throw new Error('Wajah sudah terdaftar atas nama ' + kembar.name);
}

/** Daftar / ulang data wajah (khusus Admin) */
function saveFace(username, password, data) {
  const kunci = LockService.getScriptLock();
  try {
    kunci.waitLock(20000);
    cekAkun(username, password, 'admin');
    cekWajahGanda(sheetToObjects(SHEET_USERS), data.face, data.id);
    const nilai = { face: data.face };
    // Foto rekam awal disimpan sekali; rekam ulang tidak menggantinya
    const akun = sheetToObjects(SHEET_USERS).find(u => String(u.id) === String(data.id));
    let fotoRekam = akun && akun.fotoRekam;
    const foto = String(data.foto || '');
    if (!fotoRekam && /^data:image\/jpeg;base64,[A-Za-z0-9+\/=]+$/.test(foto) && foto.length < 45000)
      fotoRekam = nilai.fotoRekam = foto;
    tulisKolom(data.id, nilai);
    SpreadsheetApp.flush();
    return { ok: true, fotoRekam: fotoRekam || '' };
  } catch (err) {
    return { ok: false, message: err.toString() };
  } finally {
    kunci.releaseLock();
  }
}

/** Satu-satunya pos jaga; sheet Posts diisi ulang dengan titik ini (khusus Admin) */
function savePos(username, password, data) {
  try {
    cekAkun(username, password, 'admin');
    const lat = Number(data.lat), lng = Number(data.lng);
    if (!(Math.abs(lat) <= 90 && Math.abs(lng) <= 180 && lat && lng)) throw new Error('Koordinat tidak valid');
    const radius = data.radius === undefined ? 10 : Number(data.radius);
    if (!(radius >= 5 && radius <= 500)) throw new Error('Batas jarak harus 5 sampai 500 meter');
    const sheet = getDb().getSheetByName(SHEET_POSTS);
    sheet.clearContents();
    sheet.appendRow(['id', 'name', 'lat', 'lng', 'radius']);
    sheet.appendRow(['POS-01', 'Pos Sekurity Biro Rektorat', lat, lng, radius]);
    return { ok: true, radius: radius };
  } catch (err) {
    return { ok: false, message: err.toString() };
  }
}

/** Atur tim dan status jadwal (Admin atau Operator) */
function updateSchedule(username, password, data) {
  try {
    if (cekAkun(username, password).role === 'user') throw new Error('Akses ditolak');
    const nilai = { isOnSchedule: data.isOnSchedule, team: data.team };
    // Awalan ' agar "1,4" tidak dibaca Sheets sebagai angka desimal
    if (data.days !== undefined) {
      if (!/^([0-6](,[0-6])*)?$/.test(data.days)) throw new Error('Hari tugas tidak valid');
      nilai.days = "'" + data.days;
    }
    tulisKolom(data.id, nilai);
    return { ok: true, days: data.days !== undefined };
  } catch (err) {
    return { ok: false, message: err.toString() };
  }
}

/** Ubah nama dan password milik akun sendiri */
function updateProfile(username, password, data) {
  try {
    const me = cekAkun(username, password);
    // Awalan ' membuat Sheets menyimpannya sebagai teks (bukan angka atau rumus)
    const nilai = {};
    const nama = String(data.name || '').trim();
    const baru = String(data.password || '');
    if (!nama) throw new Error('Nama wajib diisi');
    if (baru && baru.length < 6) throw new Error('Password minimal 6 karakter');
    nilai.name = "'" + nama;
    if (baru) nilai.password = "'" + baru;
    tulisKolom(me.id, nilai);
    return { ok: true };
  } catch (err) {
    return { ok: false, message: err.toString() };
  }
}

/** Simpan atau hapus foto profil milik akun sendiri */
function updatePhoto(username, password, photo) {
  try {
    const me = cekAkun(username, password);
    if (photo !== '' && !(/^data:image\/jpeg;base64,[A-Za-z0-9+\/=]+$/.test(photo) && photo.length < 45000))
      throw new Error('Foto tidak valid atau terlalu besar');
    tulisKolom(me.id, { photo: photo });
    return { ok: true };
  } catch (err) {
    return { ok: false, message: err.toString() };
  }
}

/** Ubah data anggota: nama, tim, dan password (khusus Admin) */
function updateMember(username, password, data) {
  try {
    cekAkun(username, password, 'admin');
    const nama = String(data.name || '').trim();
    const baru = String(data.password || '');
    if (!nama) throw new Error('Nama wajib diisi');
    if (baru && baru.length < 6) throw new Error('Password minimal 6 karakter');
    const nilai = { name: "'" + nama, team: String(data.team || '') };
    if (baru) nilai.password = "'" + baru;
    tulisKolom(data.id, nilai);
    return { ok: true };
  } catch (err) {
    return { ok: false, message: err.toString() };
  }
}

/** Simpan foto anggota untuk kartu (khusus Admin) */
function saveMemberPhoto(username, password, data) {
  try {
    cekAkun(username, password, 'admin');
    const photo = String(data.photo || '');
    if (!(/^data:image\/jpeg;base64,[A-Za-z0-9+\/=]+$/.test(photo) && photo.length < 45000))
      throw new Error('Foto tidak valid atau terlalu besar');
    tulisKolom(data.id, { photo: photo });
    return { ok: true };
  } catch (err) {
    return { ok: false, message: err.toString() };
  }
}

/** Laporan Excel disimpan di folder Drive milik pemilik skrip */
const FOLDER_LAPORAN = 'Laporan SATGAS';
// true: siapa pun yang memegang tautan bisa melihat file. false: hanya pemilik Drive.
const BAGIKAN_VIA_TAUTAN = true;

/** Jalankan SEKALI dari editor untuk memberi izin akses Drive */
function izinkanDrive() {
  folderLaporan();
}

function folderLaporan() {
  const ada = DriveApp.getFoldersByName(FOLDER_LAPORAN);
  return ada.hasNext() ? ada.next() : DriveApp.createFolder(FOLDER_LAPORAN);
}

function simpanLaporan(username, password, data) {
  try {
    if (cekAkun(username, password).role === 'user') throw new Error('Akses ditolak');
    const nama = String(data.nama || '');
    if (!/^Laporan SATGAS [0-9 ()-]+\.xlsx$/.test(nama) || String(data.isi).length > 7000000) throw new Error('File tidak valid');
    const blob = Utilities.newBlob(Utilities.base64Decode(data.isi),
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', nama);
    const file = folderLaporan().createFile(blob);
    let dibagikan = false;
    if (BAGIKAN_VIA_TAUTAN) {
      try {
        file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
        dibagikan = true;
      } catch (e) {} // Sebagian akun kampus melarang berbagi lewat tautan
    }
    return { ok: true, nama: nama, url: file.getUrl(), dibagikan: dibagikan };
  } catch (err) {
    return { ok: false, message: err.toString() };
  }
}

function daftarLaporan(username, password) {
  try {
    if (cekAkun(username, password).role === 'user') throw new Error('Akses ditolak');
    const isi = folderLaporan().getFiles(), files = [];
    while (isi.hasNext()) {
      const f = isi.next();
      files.push({ nama: f.getName(), url: f.getUrl(), waktu: f.getDateCreated().getTime() });
    }
    return { ok: true, files: files.sort((a, b) => b.waktu - a.waktu).slice(0, 20) };
  } catch (err) {
    return { ok: false, message: err.toString() };
  }
}

/** Pintu API untuk halaman yang di-hosting di luar Apps Script (agar kamera bisa dipakai) */
/** Cari baris Logs berdasarkan No. KTA, tanggal, dan jam */
function cariBarisLog_(k) {
  const i = sheetToObjects(SHEET_LOGS).findIndex(l => String(l.nrp) === String(k.nrp) && l.date === k.date && l.time === k.time);
  if (i < 0) throw new Error('Data tidak ditemukan');
  return i + 2;
}

/** Ubah atau hapus catatan absensi (khusus Admin). data kosong = hapus */
function ubahBarisLog(username, password, kunciData, baru) {
  const kunci = LockService.getScriptLock();
  try {
    kunci.waitLock(20000);
    cekAkun(username, password, 'admin');
    const sheet = getDb().getSheetByName(SHEET_LOGS);
    const baris = cariBarisLog_(kunciData);
    if (!baru) {
      sheet.deleteRow(baris);
    } else {
      if (!/^\d{4}-\d{2}-\d{2}$/.test(baru.date) || !/^\d{2}:\d{2}:\d{2}$/.test(baru.time) ||
          ['HADIR', 'PULANG', 'DITOLAK'].indexOf(baru.status) < 0) throw new Error('Isian tidak valid');
      const judul = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
      ['date', 'time', 'status', 'note'].forEach(n => {
        const kolom = judul.indexOf(n);
        // Awalan ' agar disimpan sebagai teks
        if (kolom >= 0) sheet.getRange(baris, kolom + 1).setValue("'" + String(baru[n] || ''));
      });
    }
    SpreadsheetApp.flush();
    return { ok: true };
  } catch (err) {
    return { ok: false, message: err.toString() };
  } finally {
    kunci.releaseLock();
  }
}

function updateLog(username, password, data) {
  return ubahBarisLog(username, password, data.kunci, data.baru);
}

function deleteLog(username, password, data) {
  return ubahBarisLog(username, password, data, null);
}

function doPost(e) {
  let hasil;
  try {
    const req = JSON.parse(e.postData.contents);
    const api = { loginUser, getInitialData, saveAttendanceLog, addUserToSheet, deleteUserFromSheet, saveFace, savePos, updateSchedule, updateProfile, updatePhoto, updateMember, saveMemberPhoto, simpanLaporan, daftarLaporan, updateLog, deleteLog };
    if (!Object.prototype.hasOwnProperty.call(api, req.fn)) throw new Error('Perintah tidak dikenal');
    hasil = api[req.fn].apply(null, req.args);
  } catch (err) {
    hasil = { ok: false, message: err.toString() };
  }
  return ContentService.createTextOutput(JSON.stringify(hasil)).setMimeType(ContentService.MimeType.JSON);
}
