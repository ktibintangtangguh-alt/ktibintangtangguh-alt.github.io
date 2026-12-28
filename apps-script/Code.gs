/**
 * Finansialku — perencana keuangan pribadi
 * Backend Google Apps Script (versi 9.4: banyak pengguna + asisten AI DeepSeek / Gemini gratis / Claude Haiku, baca foto bukti transfer, atur anggaran lewat chat).
 *
 * Semua data disimpan di Google Sheet "Finansialku — Data" di Google Drive kamu.
 * Sheet dibuat otomatis saat aplikasi pertama kali dibuka.
 * Jika skrip ini dibuat dari dalam sebuah Google Sheet (Ekstensi > Apps Script),
 * sheet itu yang dipakai sebagai tempat data.
 */

const APP_NAME = 'Finansialku';

// Kolom setiap tabel (urutan = urutan kolom di Google Sheet)
const TABLES = {
  Transaksi: ['id', 'tanggal', 'jenis', 'kategori', 'jumlah', 'akun', 'catatan', 'dibuat'],
  Anggaran: ['kategori', 'jumlah', 'periode'], // periode kosong = berlaku setiap periode; 'YYYY-MM' = khusus periode itu
  Investasi: ['id', 'nama', 'jenis', 'modal', 'nilai', 'diperbarui', 'catatan'],
  Target: ['id', 'nama', 'target', 'terkumpul', 'tenggat', 'catatan'],
  Pengaturan: ['kunci', 'isi']
};
const NUMERIC = { jumlah: true, modal: true, nilai: true, target: true, terkumpul: true };

const DEFAULT_SETTINGS = {
  kategoriPengeluaran: [
    'Makan & Minum', 'Belanja Harian', 'Transportasi', 'Tagihan & Utilitas', 'Tempat Tinggal',
    'Cicilan & Utang', 'Kesehatan', 'Pendidikan', 'Keluarga', 'Hiburan', 'Belanja Pribadi',
    'Sedekah & Donasi', 'Tabungan & Investasi', 'Lainnya'
  ],
  kategoriPemasukan: ['Gaji', 'Bonus', 'Usaha / Sampingan', 'Hasil Investasi', 'Hadiah', 'Saldo Awal', 'Lainnya'],
  akun: ['Tunai', 'Rekening Bank', 'E-Wallet'],
  jenisInvestasi: ['Reksa Dana', 'Saham', 'Emas', 'Deposito', 'Obligasi / SBN', 'Kripto', 'Properti', 'Lainnya'],
  targetPemasukan: 0
};

/* ---------- API untuk aplikasi Finansialku (PWA) ---------- */
// Deploy sebagai Aplikasi web: Jalankan sebagai "Saya", akses "Siapa saja".
// Versi 3: banyak pengguna. Kunci pertama yang terhubung menjadi kunci ADMIN.
// Admin membuat kode undangan untuk pengguna lain; setiap pengguna mendapat
// Google Sheet sendiri di Drive admin. Daftar pengguna ada di tab "Pengguna"
// pada sheet milik admin. Lupa kunci admin? Jalankan resetKunci().

let CTX = null; // { role: 'admin' | 'user', name, kode, ss }

function doGet() {
  return json_({ ok: true, app: APP_NAME, info: 'API Finansialku aktif. Buka aplikasi Finansialku untuk memakainya.' });
}

function doPost(e) {
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const publicFns = { register: register, login: login };
    if (publicFns[req.fn]) return json_({ ok: true, data: publicFns[req.fn].apply(null, req.args || []) });
    const key = String(req.key || '');
    if (key.length < 12) return json_({ ok: false, auth: true, error: 'Kode akses tidak valid.' });
    const ctx = auth_(key);
    if (!ctx) return json_({ ok: false, auth: true, error: 'Kode akses salah atau sudah dinonaktifkan. Minta kode baru ke admin.' });
    CTX = ctx;
    const userFns = { getAllData: getAllData, saveRecord: saveRecord, saveRecords: saveRecords, deleteRecord: deleteRecord, saveBudgets: saveBudgets, saveSettings: saveSettings, resetData: resetData, bacaMutasi: bacaMutasi, changePassword: changePassword, chat: chat, aiStatus: aiStatus };
    const adminFns = { listUsers: listUsers, addUser: addUser, setUserActive: setUserActive, resetUserCode: resetUserCode, renameUser: renameUser, userSummary: userSummary, approveUser: approveUser, rejectUser: rejectUser, resetPassword: resetPassword, getAiConfig: getAiConfig, setAiConfig: setAiConfig, setUserAi: setUserAi };
    const fn = userFns[req.fn] || (ctx.role === 'admin' ? adminFns[req.fn] : null);
    if (!fn) return json_({ ok: false, error: 'Fungsi tidak dikenal atau khusus admin: ' + req.fn });
    return json_({ ok: true, data: fn.apply(null, req.args || []) });
  } catch (err) {
    return json_({ ok: false, error: String((err && err.message) || err) });
  }
}

function auth_(key) {
  const props = PropertiesService.getScriptProperties();
  let admin = props.getProperty('API_KEY');
  if (!admin) {
    withLock_(function () {
      admin = props.getProperty('API_KEY');
      if (!admin) { props.setProperty('API_KEY', key); admin = key; }
    });
  }
  if (key === admin) return { role: 'admin', name: 'Admin', kode: '', ss: adminDb_() };
  const u = findUser_(key);
  if (!u || !u.aktif || !u.sheetId) return null;
  let ss;
  try { ss = SpreadsheetApp.openById(u.sheetId); } catch (e) { throw new Error('Sheet milik ' + u.nama + ' tidak ditemukan. Minta admin memeriksanya.'); }
  return { role: 'user', name: u.nama, kode: u.kode, ai: !!u.ai, ss: ss };
}

/** Jalankan dari editor bila lupa kunci admin; perangkat admin berikutnya yang terhubung menjadi admin. */
function resetKunci() {
  PropertiesService.getScriptProperties().deleteProperty('API_KEY');
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- Pengguna (khusus admin) ---------- */

const USER_COLS = ['kode', 'nama', 'sheetId', 'aktif', 'dibuat', 'username', 'hash', 'salt', 'gagal', 'kunciSampai', 'ai'];

function usersSheet_() {
  const ss = adminDb_();
  let sh = ss.getSheetByName('Pengguna');
  if (sh) {
    if (sh.getLastColumn() < USER_COLS.length) { // tingkatkan tabel lama (versi 3)
      sh.getRange(1, 1, 1, USER_COLS.length).setValues([USER_COLS]).setFontWeight('bold').setBackground('#0e6b57').setFontColor('#ffffff');
      sh.getRange(2, 1, sh.getMaxRows() - 1, USER_COLS.length).setNumberFormat('@');
    }
    return sh;
  }
  sh = ss.insertSheet('Pengguna');
  sh.getRange(1, 1, 1, USER_COLS.length).setValues([USER_COLS])
    .setFontWeight('bold').setBackground('#0e6b57').setFontColor('#ffffff');
  sh.setFrozenRows(1);
  sh.getRange(2, 1, sh.getMaxRows() - 1, USER_COLS.length).setNumberFormat('@');
  return sh;
}

function readUsers_() {
  const sh = usersSheet_();
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, USER_COLS.length).getValues()
    .map(function (r, i) {
      const st = String(r[3]) === 'tidak' ? 'nonaktif' : String(r[3]) === 'menunggu' ? 'menunggu' : 'aktif';
      return { row: i + 2, kode: String(r[0]), nama: String(r[1]), sheetId: String(r[2]), status: st, aktif: st === 'aktif', dibuat: String(r[4]),
        username: String(r[5] || ''), hash: String(r[6] || ''), salt: String(r[7] || ''), gagal: Number(r[8]) || 0, kunciSampai: Number(r[9]) || 0, ai: String(r[10] || '') === 'ya' };
    })
    .filter(function (u) { return u.kode; });
}

function findUser_(kode) {
  return readUsers_().filter(function (u) { return u.kode === kode; })[0] || null;
}

function publicUser_(u) {
  return { kode: u.kode, nama: u.nama, aktif: u.aktif, status: u.status, username: u.username, ai: !!u.ai, dibuat: u.dibuat, sheetUrl: u.sheetId ? 'https://docs.google.com/spreadsheets/d/' + u.sheetId + '/edit' : '' };
}

function genCode_() {
  return (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '').slice(0, 16);
}

function listUsers() {
  return readUsers_().map(publicUser_);
}

function addUser(nama) {
  nama = String(nama || '').trim().slice(0, 40);
  if (!nama) throw new Error('Isi nama pengguna.');
  return withLock_(function () {
    if (readUsers_().some(function (u) { return u.nama.toLowerCase() === nama.toLowerCase(); })) throw new Error('Nama "' + nama + '" sudah dipakai.');
    const ss = SpreadsheetApp.create(APP_NAME + ' — ' + nama);
    initSpreadsheet_(ss);
    const u = { kode: genCode_(), nama: nama, sheetId: ss.getId(), aktif: true, dibuat: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd') };
    usersSheet_().appendRow([u.kode, u.nama, u.sheetId, 'ya', u.dibuat, '', '', '', 0, 0]);
    return publicUser_(u);
  });
}

function setUserActive(kode, aktif) {
  return withLock_(function () {
    const u = findUser_(kode); if (!u) throw new Error('Pengguna tidak ditemukan.');
    if (!u.sheetId) throw new Error('Pendaftaran ini belum disetujui.');
    usersSheet_().getRange(u.row, 4).setValue(aktif ? 'ya' : 'tidak');
    u.status = aktif ? 'aktif' : 'nonaktif';
    u.aktif = !!aktif; return publicUser_(u);
  });
}

function resetUserCode(kode) {
  return withLock_(function () {
    const u = findUser_(kode); if (!u) throw new Error('Pengguna tidak ditemukan.');
    u.kode = genCode_();
    usersSheet_().getRange(u.row, 1).setValue(u.kode);
    return publicUser_(u);
  });
}

function renameUser(kode, nama) {
  nama = String(nama || '').trim().slice(0, 40);
  if (!nama) throw new Error('Isi nama pengguna.');
  return withLock_(function () {
    const u = findUser_(kode); if (!u) throw new Error('Pengguna tidak ditemukan.');
    usersSheet_().getRange(u.row, 2).setValue(nama);
    try { SpreadsheetApp.openById(u.sheetId).rename(APP_NAME + ' — ' + nama); } catch (e) { /* sheet tetap */ }
    u.nama = nama; return publicUser_(u);
  });
}

/** Ringkasan satu bulan (yyyy-MM) untuk satu pengguna. */
function userSummary(kode, month) {
  const u = findUser_(kode); if (!u) throw new Error('Pengguna tidak ditemukan.');
  if (!u.sheetId) return { kode: kode, inc: 0, exp: 0, n: 0, last: '' };
  const tx = readTable_(SpreadsheetApp.openById(u.sheetId), 'Transaksi');
  let inc = 0, exp = 0, n = 0, last = '';
  tx.forEach(function (t) {
    if (t.tanggal > last) last = t.tanggal;
    if (String(t.tanggal).slice(0, 7) !== month) return;
    n++;
    if (t.jenis === 'Pemasukan') { if (t.kategori !== 'Saldo Awal') inc += t.jumlah; } else exp += t.jumlah;
  });
  return { kode: kode, inc: inc, exp: exp, n: n, last: last };
}

/* ---------- Fungsi yang dipanggil aplikasi ---------- */

function getAllData() {
  const ss = getDb_();
  const settings = Object.assign({}, DEFAULT_SETTINGS);
  readTable_(ss, 'Pengaturan').forEach(function (r) {
    try { settings[r.kunci] = JSON.parse(r.isi); } catch (e) { /* abaikan isi rusak */ }
  });
  return {
    transaksi: readTable_(ss, 'Transaksi'),
    anggaran: readTable_(ss, 'Anggaran'),
    investasi: readTable_(ss, 'Investasi'),
    target: readTable_(ss, 'Target'),
    settings: settings,
    sheetUrl: ss.getUrl(),
    role: CTX ? CTX.role : 'admin',
    userName: CTX ? CTX.name : 'Admin'
  };
}

/** Tambah atau ubah satu baris (berdasarkan id). */
function saveRecord(table, rec) {
  if (['Transaksi', 'Investasi', 'Target'].indexOf(table) < 0) throw new Error('Tabel tidak dikenal: ' + table);
  if (!rec || typeof rec !== 'object') throw new Error('Data kosong');
  return withLock_(function () {
    const ss = getDb_();
    const sh = getSheet_(ss, table);
    if (!rec.id) rec.id = Utilities.getUuid().slice(0, 12);
    const row = toRow_(table, rec);
    const r = findRow_(sh, rec.id);
    if (r) sh.getRange(r, 1, 1, row.length).setValues([row]);
    else sh.appendRow(row);
    return rec;
  });
}

/** Simpan beberapa baris sekaligus (dipakai saat setoran investasi/target juga dicatat sebagai transaksi). */
function saveRecords(items) {
  (items || []).forEach(function (it) { saveRecord(it.table, it.rec); });
  return true;
}

function deleteRecord(table, id) {
  if (['Transaksi', 'Investasi', 'Target'].indexOf(table) < 0) throw new Error('Tabel tidak dikenal: ' + table);
  return withLock_(function () {
    const sh = getSheet_(getDb_(), table);
    const r = findRow_(sh, id);
    if (r) sh.deleteRow(r);
    return !!r;
  });
}

/** Ganti seluruh anggaran: [{kategori, jumlah, periode}]. periode kosong = setiap periode, 'YYYY-MM' = khusus periode itu (jumlah 0 = tanpa batas di periode itu). */
function saveBudgets(list) {
  return withLock_(function () {
    const sh = getSheet_(getDb_(), 'Anggaran');
    if (sh.getRange(1, 3).getValue() !== 'periode') {           // sheet lama: tambah kolom periode
      sh.getRange(1, 3).setValue('periode').setFontWeight('bold').setBackground('#0e6b57').setFontColor('#ffffff');
      sh.getRange(2, 3, sh.getMaxRows() - 1, 1).setNumberFormat('@');
    }
    const last = sh.getLastRow();
    if (last > 1) sh.getRange(2, 1, last - 1, 3).clearContent();
    const rows = (list || [])
      .filter(function (b) {
        if (!b || !b.kategori) return false;
        const per = String(b.periode || '');
        if (per && !/^\d{4}-\d{2}$/.test(per)) return false;
        return per ? Number(b.jumlah) >= 0 : Number(b.jumlah) > 0;
      })
      .map(function (b) { return toRow_('Anggaran', { kategori: b.kategori, jumlah: b.jumlah, periode: String(b.periode || '') }); });
    if (rows.length) sh.getRange(2, 1, rows.length, 3).setValues(rows);
    return true;
  });
}

/**
 * Reset data milik akun yang sedang masuk (pengguna hanya bisa mereset datanya sendiri).
 * o = { transaksi: bool, akun: [nama akun] (kosong = semua akun), anggaran, investasi, target, pengaturan, konfirmasi: 'RESET' }
 * Sebelum menghapus, isi setiap tabel disalin ke sheet "Cadangan <tabel> <waktu>" agar bisa dipulihkan.
 */
function resetData(o) {
  o = o || {};
  if (o.konfirmasi !== 'RESET') throw new Error('Reset dibatalkan: konfirmasi tidak sesuai.');
  return withLock_(function () {
    const ss = getDb_();
    const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH.mm');
    const done = {}, backups = [];
    const backup = function (name) {
      const sh = getSheet_(ss, name);
      if (sh.getLastRow() < 2) return sh;
      const copy = sh.copyTo(ss); let nm = 'Cadangan ' + name + ' ' + stamp, k = 2;
      while (ss.getSheetByName(nm)) nm = 'Cadangan ' + name + ' ' + stamp + ' (' + (k++) + ')';
      copy.setName(nm); copy.setTabColor('#9e9e9e'); backups.push(nm);
      return sh;
    };
    const clearAll = function (name) {
      const sh = backup(name), last = sh.getLastRow();
      if (last > 1) { done[name] = last - 1; sh.getRange(2, 1, last - 1, Math.max(TABLES[name].length, sh.getLastColumn())).clearContent(); } else done[name] = 0;
    };
    if (o.transaksi) {
      const akun = (o.akun || []).map(String).filter(Boolean);
      if (!akun.length) clearAll('Transaksi');
      else {
        const sh = backup('Transaksi'), last = sh.getLastRow(), col = TABLES.Transaksi.indexOf('akun');
        let n = 0;
        if (last > 1) {
          const vals = sh.getRange(2, 1, last - 1, TABLES.Transaksi.length).getValues();
          const keep = vals.filter(function (r) { const a = String(r[col]); if (akun.indexOf(a) >= 0) { n++; return false; } return true; });
          sh.getRange(2, 1, last - 1, TABLES.Transaksi.length).clearContent();
          if (keep.length) sh.getRange(2, 1, keep.length, TABLES.Transaksi.length).setValues(keep);
        }
        done.Transaksi = n;
      }
    }
    if (o.anggaran) clearAll('Anggaran');
    if (o.investasi) clearAll('Investasi');
    if (o.target) clearAll('Target');
    if (o.pengaturan) clearAll('Pengaturan');
    return { dihapus: done, cadangan: backups };
  });
}

/** Simpan pengaturan (kategori, akun, target pemasukan, dll). */
function saveSettings(obj) {
  return withLock_(function () {
    const sh = getSheet_(getDb_(), 'Pengaturan');
    const keys = Object.keys(obj || {});
    keys.forEach(function (k) {
      const row = [k, JSON.stringify(obj[k])];
      const r = findRow_(sh, k);
      if (r) sh.getRange(r, 1, 1, 2).setValues([row]);
      else sh.appendRow(row);
    });
    return true;
  });
}

/* ---------- Penyimpanan ---------- */

function getDb_() {
  return CTX ? CTX.ss : adminDb_();
}

/** Sheet milik admin (sheet data pertama). */
function adminDb_() {
  let ss = null;
  try { ss = SpreadsheetApp.getActiveSpreadsheet(); } catch (e) { ss = null; }
  if (ss) return ss;

  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('SHEET_ID');
  if (id) {
    try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; }
  }
  if (!ss) {
    ss = SpreadsheetApp.create(APP_NAME + ' — Data');
    props.setProperty('SHEET_ID', ss.getId());
    initSpreadsheet_(ss);
  }
  return ss;
}

function initSpreadsheet_(ss) {
  Object.keys(TABLES).forEach(function (name) { getSheet_(ss, name); });
  // hapus sheet bawaan yang kosong ("Sheet1" / "Lembar1")
  ss.getSheets().forEach(function (sh) {
    if (!TABLES[sh.getName()] && sh.getName() !== 'Pengguna' && sh.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(sh);
  });
}

function getSheet_(ss, name) {
  let sh = ss.getSheetByName(name);
  if (sh) return sh;
  const cols = TABLES[name];
  sh = ss.insertSheet(name);
  sh.getRange(1, 1, 1, cols.length).setValues([cols])
    .setFontWeight('bold').setBackground('#0e6b57').setFontColor('#ffffff');
  sh.setFrozenRows(1);
  cols.forEach(function (c, i) {
    const col = sh.getRange(2, i + 1, sh.getMaxRows() - 1, 1);
    col.setNumberFormat(NUMERIC[c] ? '#,##0' : '@');
  });
  sh.autoResizeColumns(1, cols.length);
  return sh;
}

function readTable_(ss, name) {
  const sh = getSheet_(ss, name);
  const last = sh.getLastRow();
  if (last < 2) return [];
  const cols = TABLES[name];
  const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone();
  return sh.getRange(2, 1, last - 1, cols.length).getValues()
    .filter(function (r) { return r[0] !== '' && r[0] !== null; })
    .map(function (r) {
      const o = {};
      cols.forEach(function (c, i) {
        let v = r[i];
        if (v instanceof Date) v = Utilities.formatDate(v, tz, 'yyyy-MM-dd');
        if (NUMERIC[c]) { o[c] = Number(v) || 0; return; }
        v = v === null || v === undefined ? '' : String(v);
        if (/^'[=+\-@]/.test(v)) v = v.slice(1);
        o[c] = v;
      });
      return o;
    });
}

function toRow_(table, rec) {
  return TABLES[table].map(function (c) {
    if (NUMERIC[c]) return Number(rec[c]) || 0;
    let v = rec[c] === null || rec[c] === undefined ? '' : String(rec[c]);
    if (/^[=+\-@]/.test(v)) v = "'" + v; // jangan dianggap rumus
    return v;
  });
}

function findRow_(sh, id) {
  const last = sh.getLastRow();
  if (last < 2 || id === undefined || id === null || id === '') return 0;
  const cell = sh.getRange(2, 1, last - 1, 1)
    .createTextFinder(String(id)).matchEntireCell(true).matchCase(true).findNext();
  return cell ? cell.getRow() : 0;
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

/* ---------- Akun dengan username & password ---------- */
// Siapa pun yang punya link pendaftaran bisa mendaftar; akun baru berstatus
// "menunggu" sampai admin menyetujuinya. Password disimpan sebagai hash bergaram.

const MAX_PENDING = 30;

function hash_(password, salt) {
  let h = salt;
  for (let i = 0; i < 300; i++) {
    h = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h + '|' + password, Utilities.Charset.UTF_8));
  }
  return h;
}

function normUser_(x) { return String(x || '').trim().toLowerCase(); }

function checkPassword_(p) {
  p = String(p || '');
  if (p.length < 8) throw new Error('Password minimal 8 karakter.');
  if (p.length > 100) throw new Error('Password terlalu panjang.');
  return p;
}

function register(nama, username, password) {
  nama = String(nama || '').trim().slice(0, 40);
  username = normUser_(username);
  if (!nama) throw new Error('Isi nama kamu.');
  if (!/^[a-z0-9._]{3,20}$/.test(username)) throw new Error('Username 3–20 karakter: huruf kecil, angka, titik, atau garis bawah.');
  password = checkPassword_(password);
  return withLock_(function () {
    const users = readUsers_();
    if (users.some(function (u) { return u.username === username; })) throw new Error('Username "' + username + '" sudah dipakai. Pilih yang lain.');
    if (users.filter(function (u) { return u.status === 'menunggu'; }).length >= MAX_PENDING) throw new Error('Pendaftaran sedang penuh. Hubungi admin.');
    const salt = genCode_();
    usersSheet_().appendRow([genCode_(), nama, '', 'menunggu', Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd'), username, hash_(password, salt), salt, 0, 0]);
    return { status: 'menunggu' };
  });
}

function login(username, password) {
  username = normUser_(username); password = String(password || '');
  const generic = 'Username atau password salah.';
  return withLock_(function () {
    const u = readUsers_().filter(function (x) { return x.username && x.username === username; })[0];
    if (!u) { Utilities.sleep(400); throw new Error(generic); }
    const now = Date.now(), sh = usersSheet_();
    if (u.kunciSampai > now) throw new Error('Terlalu banyak percobaan salah. Coba lagi dalam ' + Math.ceil((u.kunciSampai - now) / 60000) + ' menit.');
    if (hash_(password, u.salt) !== u.hash) {
      const g = u.gagal + 1;
      if (g >= 5) sh.getRange(u.row, 9, 1, 2).setValues([[0, now + 15 * 60000]]);
      else sh.getRange(u.row, 9).setValue(g);
      throw new Error(g >= 5 ? 'Terlalu banyak percobaan salah. Akun dikunci 15 menit.' : generic);
    }
    if (u.gagal) sh.getRange(u.row, 9, 1, 2).setValues([[0, 0]]);
    if (u.status === 'menunggu') throw new Error('Akunmu masih menunggu persetujuan admin. Coba masuk lagi nanti.');
    if (u.status === 'nonaktif') throw new Error('Akunmu dinonaktifkan admin.');
    return { kode: u.kode, nama: u.nama, username: u.username };
  });
}

function changePassword(oldPw, newPw) {
  if (!CTX || CTX.role !== 'user') throw new Error('Hanya untuk akun pengguna.');
  newPw = checkPassword_(newPw);
  return withLock_(function () {
    const u = findUser_(CTX.kode);
    if (!u || !u.username) throw new Error('Akun ini masuk lewat link undangan dan tidak memakai password.');
    if (hash_(String(oldPw || ''), u.salt) !== u.hash) throw new Error('Password lama salah.');
    const salt = genCode_();
    usersSheet_().getRange(u.row, 7, 1, 2).setValues([[hash_(newPw, salt), salt]]);
    return true;
  });
}

function approveUser(kode) {
  return withLock_(function () {
    const u = findUser_(kode); if (!u) throw new Error('Pengguna tidak ditemukan.');
    const sh = usersSheet_();
    if (!u.sheetId) {
      const ss = SpreadsheetApp.create(APP_NAME + ' — ' + u.nama);
      initSpreadsheet_(ss);
      u.sheetId = ss.getId();
      sh.getRange(u.row, 3).setValue(u.sheetId);
    }
    sh.getRange(u.row, 4).setValue('ya');
    u.status = 'aktif'; u.aktif = true;
    return publicUser_(u);
  });
}

function rejectUser(kode) {
  return withLock_(function () {
    const u = findUser_(kode); if (!u) throw new Error('Pengguna tidak ditemukan.');
    if (u.status !== 'menunggu') throw new Error('Hanya pendaftaran yang menunggu yang bisa ditolak. Gunakan Nonaktifkan.');
    usersSheet_().deleteRow(u.row);
    return true;
  });
}

/** Admin mengatur password baru; pengguna keluar dari semua HP dan harus masuk lagi. */
function resetPassword(kode, newPw) {
  newPw = checkPassword_(newPw);
  return withLock_(function () {
    const u = findUser_(kode); if (!u) throw new Error('Pengguna tidak ditemukan.');
    if (!u.username) throw new Error('Pengguna ini masuk lewat link undangan. Gunakan Ganti kode akses.');
    const salt = genCode_(); u.kode = genCode_();
    usersSheet_().getRange(u.row, 1).setValue(u.kode);
    usersSheet_().getRange(u.row, 7, 1, 4).setValues([[hash_(newPw, salt), salt, 0, 0]]);
    return publicUser_(u);
  });
}

/* ---------- Asisten AI (Claude Haiku 5.5) ---------- */
// Kunci API Anthropic disimpan di Script Properties (tidak pernah dikirim ke HP).
// Admin memasang kunci dari menu Pengaturan di aplikasi, atau lewat
// Setelan project > Properti skrip dengan nama AI_KEY.

const AI_MODEL = 'claude-haiku-5-5';
const GEMINI_MODEL = 'gemini-3.1-flash-lite';
const GEMINI_FALLBACKS = ['gemini-3.1-flash-lite', 'gemini-3.5-flash-lite', 'gemini-3.5-flash', 'gemini-flash-lite-latest'];
// Model khusus membaca foto. 3.5 Flash-Lite: generasi baru, lebih teliti dari 3.1 dan tetap cepat di versi gratis.
// (gemini-3.5-flash lebih pintar tapi di versi gratis bisa 30-80 detik per permintaan. Untuk mencobanya, isi
//  Properti skrip GEMINI_VISION_MODEL = gemini-3.5-flash.)
const GEMINI_VISION_MODEL = 'gemini-3.5-flash-lite';
const GEMINI_VISION_FALLBACKS = ['gemini-3.5-flash-lite', 'gemini-3.1-flash-lite', 'gemini-flash-lite-latest'];
const DEEPSEEK_MODEL = 'deepseek-flash';
const DEEPSEEK_FALLBACKS = ['deepseek-flash', 'deepseek-chat'];
const AI_ADMIN_LIMIT = 200;

const AI_SYSTEM = [
  'Kamu adalah Asisten Finansialku, asisten keuangan pribadi yang ramah untuk pengguna di Indonesia.',
  'Selalu jawab dalam bahasa Indonesia yang santai dan jelas. Jawaban singkat: 2-6 kalimat atau daftar pendek, kecuali pengguna minta penjelasan panjang.',
  'Gunakan DATA PENGGUNA di bawah untuk menjawab pertanyaan tentang keuangannya. Jangan mengarang angka yang tidak ada di data; bila data tidak cukup, katakan terus terang.',
  'Format uang: Rp 1.250.000. "rb"/"ribu" = x1.000, "jt"/"juta" = x1.000.000. Contoh: 10rb = 10000, 1,5jt = 1500000.',
  'Bila pengguna menyebut pemasukan atau pengeluaran yang ingin dicatat (misalnya "beli gorengan 10rb"), panggil alat catat_transaksi. Pilih kategori dan akun HANYA dari daftar yang tersedia; bila akun tidak disebut, pakai akun pertama dalam daftar. Tanggal default hari ini; "kemarin" berarti hari sebelumnya. Bila jumlahnya tidak jelas, tanyakan dulu.',
  'Setelah memanggil alat, beri satu kalimat singkat bahwa draf siap dan pengguna tinggal menekan Simpan. Jangan bilang transaksi sudah tersimpan.',
  'Bila pengguna ingin menambah, mengubah, atau menghapus anggaran (batas belanja per kategori), panggil alat atur_anggaran. Kategori boleh baru (misalnya "Kopi") bila pengguna memintanya; selain itu pakai nama kategori yang sudah ada. Hapus anggaran = jumlah 0. Isi "berlaku": "setiap" bila tidak disebut periode (berlaku setiap periode mulai sekarang), "ini" untuk periode berjalan saja, "depan" untuk periode/bulan depan saja, "mulai_depan" bila pengguna bilang mulai bulan depan dan seterusnya. "Bulan depan" berarti periode gajian berikutnya. Bila pengguna menyebut "tambah X" untuk kategori yang sudah punya anggaran, tanyakan dulu apakah maksudnya dinaikkan sebesar X atau diganti menjadi X, kecuali jelas dari kalimatnya. Setelahnya beri satu kalimat bahwa rencana siap diterapkan dengan tombol Terapkan.',
  'Bila pengguna mengirim GAMBAR bukti transfer, struk, atau nota: baca nominal transaksinya (bukan sisa saldo), tanggal transaksi, nama penerima atau toko, dan sumber dana (bank/e-wallet). Baca angka dengan teliti digit demi digit: di Indonesia titik adalah pemisah ribuan (Rp 1.250.000 = 1250000) dan koma untuk sen (Rp 15.000,00 = 15000); jangan tertukar dengan nomor rekening, nomor referensi, atau jam. Panggil catat_transaksi: Pengeluaran bila uang keluar dari pengguna, Pemasukan bila uang masuk ke pengguna. Tebak kategori dari penerima/keterangan/isi struk; bila ragu pakai "Lainnya". Pilih akun dari daftar yang paling cocok dengan sumber dana; bila tidak ada yang cocok pakai akun pertama. Catatan singkat, misalnya "Transfer ke Budi" atau "Indomaret". Biaya admin yang tertulis terpisah dicatat sebagai transaksi terpisah. Bila gambar berisi beberapa transaksi, buat beberapa draf. Bila tanggal tidak terbaca pakai hari ini. Bila gambar bukan bukti transaksi atau tidak terbaca, katakan terus terang dan jangan membuat draf.',
  'Untuk saran investasi, berikan gambaran umum dan risikonya, tanpa menjanjikan hasil, dan ingatkan bahwa keputusan ada di tangan pengguna. Jangan memberi nasihat untuk aktivitas ilegal atau judi.'
].join('\n');

const AI_TOOL = {
  name: 'catat_transaksi',
  description: 'Siapkan draf satu atau beberapa transaksi untuk dicatat. Pengguna akan mengonfirmasi sebelum disimpan.',
  input_schema: {
    type: 'object',
    properties: {
      transaksi: {
        type: 'array',
        items: {
          type: 'object',
          properties: {
            jenis: { type: 'string', enum: ['Pengeluaran', 'Pemasukan'] },
            kategori: { type: 'string', description: 'Salah satu kategori dari daftar pengguna' },
            jumlah: { type: 'number', description: 'Jumlah dalam rupiah, bilangan bulat' },
            akun: { type: 'string', description: 'Salah satu akun dari daftar pengguna' },
            tanggal: { type: 'string', description: 'Format YYYY-MM-DD' },
            catatan: { type: 'string', description: 'Keterangan singkat, misalnya "Gorengan"' }
          },
          required: ['jenis', 'kategori', 'jumlah']
        }
      }
    },
    required: ['transaksi']
  }
};

const BUDGET_TOOL = {
  name: 'atur_anggaran',
  description: 'Siapkan draf perubahan anggaran (batas belanja per kategori). Pengguna akan mengonfirmasi sebelum diterapkan.',
  input_schema: {
    type: 'object',
    properties: {
      perubahan: {
        type: 'array',
        items: {
          type: 'object',
          properties: {
            kategori: { type: 'string', description: 'Nama kategori pengeluaran' },
            jumlah: { type: 'number', description: 'Batas baru dalam rupiah untuk satu periode; 0 = hapus anggaran kategori ini' },
            berlaku: { type: 'string', enum: ['setiap', 'ini', 'depan', 'mulai_depan'], description: 'setiap = setiap periode mulai sekarang; ini = periode berjalan saja; depan = periode depan saja; mulai_depan = periode depan dan seterusnya' }
          },
          required: ['kategori', 'jumlah', 'berlaku']
        }
      }
    },
    required: ['perubahan']
  }
};
const AI_TOOLS = [AI_TOOL, BUDGET_TOOL];

/* Ubah skema JSON biasa ke format OpenAPI milik Gemini (tipe huruf besar) */
function geminiSchema_(x) {
  if (Array.isArray(x)) return x.map(geminiSchema_);
  if (!x || typeof x !== 'object') return x;
  const o = {};
  Object.keys(x).forEach(function (k) { o[k] = k === 'type' ? String(x[k]).toUpperCase() : geminiSchema_(x[k]); });
  return o;
}

function aiCfg_() {
  const p = PropertiesService.getScriptProperties();
  const mode = p.getProperty('AI_MODE') || (p.getProperty('AI_USERS') === 'tidak' ? 'tidak' : 'semua'); // semua | pilihan | tidak
  const claudeKey = p.getProperty('AI_KEY') || '', geminiKey = p.getProperty('GEMINI_KEY') || '', deepseekKey = p.getProperty('DEEPSEEK_KEY') || '';
  const provider = p.getProperty('AI_PROVIDER') || (claudeKey ? 'claude' : 'gemini');
  const key = provider === 'claude' ? claudeKey : provider === 'deepseek' ? deepseekKey : geminiKey;
  return { provider: provider, key: key, claudeKey: claudeKey, geminiKey: geminiKey, deepseekKey: deepseekKey,
    geminiModel: p.getProperty('GEMINI_MODEL') || GEMINI_MODEL, geminiVisionModel: p.getProperty('GEMINI_VISION_MODEL') || GEMINI_VISION_MODEL, deepseekModel: p.getProperty('DEEPSEEK_MODEL') || DEEPSEEK_MODEL, mode: mode, forUsers: mode !== 'tidak', limit: Number(p.getProperty('AI_LIMIT')) || 30 };
}

function getAiConfig() {
  const c = aiCfg_();
  const hint = k => k ? k.slice(0, 8) + '…' + k.slice(-4) : '';
  return { provider: c.provider, hasKey: !!c.key, keyHint: hint(c.key), claudeHint: hint(c.claudeKey), geminiHint: hint(c.geminiKey), deepseekHint: hint(c.deepseekKey), geminiModel: c.geminiModel, geminiVisionModel: c.geminiVisionModel, deepseekModel: c.deepseekModel, mode: c.mode, forUsers: c.forUsers, limit: c.limit };
}

function setAiConfig(o) {
  o = o || {};
  const p = PropertiesService.getScriptProperties();
  if (o.key !== undefined) {
    const k = String(o.key || '').trim();
    if (!k) p.deleteProperty('AI_KEY');
    else if (!/^sk-ant-/.test(k)) throw new Error('Kunci API Anthropic biasanya diawali "sk-ant-". Periksa lagi kuncinya.');
    else p.setProperty('AI_KEY', k);
  }
  if (o.provider !== undefined) {
    if (['claude', 'gemini', 'deepseek'].indexOf(o.provider) < 0) throw new Error('Penyedia AI tidak dikenal.');
    p.setProperty('AI_PROVIDER', o.provider);
  }
  if (o.geminiKey !== undefined) {
    const g = String(o.geminiKey || '').trim();
    if (!g) p.deleteProperty('GEMINI_KEY');
    else if (!/^(AIza[\w-]{20,}|AQ\.[\w.-]{20,})$/.test(g)) throw new Error('Kunci Gemini diawali "AQ." atau "AIza". Salin ulang dengan tombol Copy key di Google AI Studio.');
    else p.setProperty('GEMINI_KEY', g);
  }
  if (o.deepseekKey !== undefined) {
    const d = String(o.deepseekKey || '').trim();
    if (!d) p.deleteProperty('DEEPSEEK_KEY');
    else if (!/^sk-[\w-]{16,}$/.test(d)) throw new Error('Kunci DeepSeek biasanya diawali "sk-". Salin ulang dari platform.deepseek.com > API keys.');
    else p.setProperty('DEEPSEEK_KEY', d);
  }
  if (o.deepseekModel !== undefined) {
    const m = String(o.deepseekModel || '').trim();
    if (!m) p.deleteProperty('DEEPSEEK_MODEL'); else if (!/^deepseek-[\w.-]+$/.test(m)) throw new Error('Nama model DeepSeek tidak valid.'); else p.setProperty('DEEPSEEK_MODEL', m);
  }
  if (o.geminiVisionModel !== undefined) {
    const m = String(o.geminiVisionModel || '').trim();
    if (!m) p.deleteProperty('GEMINI_VISION_MODEL'); else if (!/^gemini-[\w.-]+$/.test(m)) throw new Error('Nama model Gemini tidak valid.'); else p.setProperty('GEMINI_VISION_MODEL', m);
  }
  if (o.geminiModel !== undefined) {
    const m = String(o.geminiModel || '').trim();
    if (!m) p.deleteProperty('GEMINI_MODEL'); else if (!/^gemini-[\w.-]+$/.test(m)) throw new Error('Nama model Gemini tidak valid.'); else p.setProperty('GEMINI_MODEL', m);
  }
  if (o.mode !== undefined) {
    if (['semua', 'pilihan', 'tidak'].indexOf(o.mode) < 0) throw new Error('Pilihan akses tidak dikenal.');
    p.setProperty('AI_MODE', o.mode);
  } else if (o.forUsers !== undefined) p.setProperty('AI_MODE', o.forUsers ? 'semua' : 'tidak');
  if (o.limit !== undefined) p.setProperty('AI_LIMIT', String(Math.max(1, Math.min(500, Number(o.limit) || 30))));
  return getAiConfig();
}

function aiUsageKey_() {
  const who = CTX && CTX.role === 'user' ? CTX.kode : 'admin';
  return 'ai_' + who + '_' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd');
}

function aiStatus() {
  const c = aiCfg_(), admin = !CTX || CTX.role === 'admin';
  const allowed = admin || c.mode === 'semua' || (c.mode === 'pilihan' && !!(CTX && CTX.ai));
  const used = Number(CacheService.getScriptCache().get(aiUsageKey_())) || 0;
  return {
    available: !!c.key && allowed,
    reason: !c.key ? 'nokey' : (!allowed ? 'off' : ''),
    limit: admin ? AI_ADMIN_LIMIT : c.limit,
    used: used,
    provider: c.provider,
    vision: !!c.key && allowed ? (c.provider === 'claude' && c.claudeKey ? 'claude' : c.geminiKey ? 'gemini' : c.claudeKey ? 'claude' : '') : ''
  };
}

const MAX_IMAGE_CHARS = 4500000; // ~3,3 MB per gambar
const MAX_IMAGES = 5, MAX_IMAGES_CHARS = 12000000; // maksimal 5 gambar, total ~9 MB

function chat(history, context, image) {
  const st = aiStatus();
  if (!st.available) throw new Error(st.reason === 'nokey' ? 'Asisten belum diaktifkan: admin perlu memasang kunci API di Pengaturan > Asisten AI.' : 'Kamu belum mendapat akses asisten AI dari admin.');
  if (st.used >= st.limit) throw new Error('Batas harian asisten tercapai (' + st.limit + ' pesan). Coba lagi besok.');

  // rapikan riwayat: maksimal 12 pesan terakhir, bergantian user/assistant, diawali user
  const msgs = [];
  (history || []).slice(-12).forEach(function (m) {
    const role = m && m.role === 'assistant' ? 'assistant' : 'user';
    const text = String((m && m.content) || '').slice(0, 2000).trim();
    if (!text) return;
    if (msgs.length && msgs[msgs.length - 1].role === role) msgs[msgs.length - 1].content += '\n' + text;
    else msgs.push({ role: role, content: text });
  });
  while (msgs.length && msgs[0].role !== 'user') msgs.shift();
  if (!msgs.length || msgs[msgs.length - 1].role !== 'user') throw new Error('Pesan kosong.');

  const system = AI_SYSTEM + '\n\n=== DATA PENGGUNA ===\n' + String(context || '').slice(0, 12000);
  let cfg = aiCfg_(), provider = cfg.provider;
  const images = (Array.isArray(image) ? image : image ? [image] : []).filter(Boolean);
  if (images.length) {
    if (images.length > MAX_IMAGES) throw new Error('Maksimal ' + MAX_IMAGES + ' gambar sekali kirim.');
    let total = 0;
    images.forEach(function (im) {
      const mime = String(im.mime || ''), data = String(im.data || '');
      if (!/^image\/(jpeg|png|webp)$/.test(mime) || !/^[A-Za-z0-9+/=]+$/.test(data.slice(0, 200))) throw new Error('Format gambar tidak didukung. Pakai JPG atau PNG.');
      if (data.length > MAX_IMAGE_CHARS) throw new Error('Gambar terlalu besar. Coba potong atau kirim screenshot biasa.');
      total += data.length;
    });
    if (total > MAX_IMAGES_CHARS) throw new Error('Total ukuran gambar terlalu besar. Kirim lebih sedikit gambar sekaligus.');
    if (!st.vision) throw new Error('Membaca gambar butuh kunci Gemini (gratis). Admin bisa memasangnya di Pengaturan > Asisten AI > Gemini.');
    provider = st.vision;                       // DeepSeek belum bisa membaca gambar: gambar dibaca oleh Gemini atau Claude
    cfg = Object.assign({}, cfg, { key: provider === 'claude' ? cfg.claudeKey : cfg.geminiKey });
    msgs[msgs.length - 1].images = images.map(function (im) { return { mime: String(im.mime), data: String(im.data) }; });
    if (images.length > 1) msgs[msgs.length - 1].content = '[' + images.length + ' gambar terlampir. Baca setiap gambar dan buat satu draf per transaksi; jangan menggabungkan gambar yang berbeda, dan jangan dobel bila dua gambar menunjukkan transaksi yang sama.]\n' + msgs[msgs.length - 1].content;
  }
  const out = provider === 'gemini' ? callGemini_(cfg, system, msgs, images.length > 0) : provider === 'deepseek' ? callDeepSeek_(cfg, system, msgs) : callClaude_(cfg, system, msgs);

  const cache = CacheService.getScriptCache(), used = st.used + 1;
  cache.put(aiUsageKey_(), String(used), 21600);

  let text = out.text;
  const drafts = [], budgets = [];
  out.calls.forEach(function (c) {
    const input = (c && c.input) || {};
    if (c.name === 'catat_transaksi') (input.transaksi || []).forEach(function (t) {
      const jumlah = Math.round(Number(t.jumlah) || 0);
      if (jumlah > 0) drafts.push({ jenis: t.jenis === 'Pemasukan' ? 'Pemasukan' : 'Pengeluaran', kategori: String(t.kategori || ''), jumlah: jumlah, akun: String(t.akun || ''), tanggal: String(t.tanggal || ''), catatan: String(t.catatan || '').slice(0, 120) });
    });
    if (c.name === 'atur_anggaran') (input.perubahan || []).forEach(function (b) {
      const kategori = String(b.kategori || '').trim().slice(0, 40), jumlah = Math.max(0, Math.round(Number(b.jumlah) || 0));
      const berlaku = ['setiap', 'ini', 'depan', 'mulai_depan'].indexOf(b.berlaku) >= 0 ? b.berlaku : 'setiap';
      if (kategori) budgets.push({ kategori: kategori, jumlah: jumlah, berlaku: berlaku });
    });
  });
  if (!text && (drafts.length || budgets.length)) text = drafts.length ? 'Ini drafnya. Periksa sebentar, lalu ketuk Simpan untuk mencatat.' : 'Ini rencana anggarannya. Ketuk Terapkan bila sudah sesuai.';
  if (!text && !drafts.length && !budgets.length) text = 'Maaf, saya belum bisa menjawab. Coba ulangi dengan kalimat lain.';
  return { text: text.trim(), drafts: drafts, budgets: budgets, used: used, limit: st.limit, via: provider, model: out.model || '' };
}

/* ---------- Baca mutasi bank dari teks PDF (Jago, BNI, BRI, bank lain) ----------
   Teks PDF diambil di HP; di sini AI hanya merapikannya menjadi daftar transaksi. */
const MUTASI_TOOL = {
  name: 'catat_mutasi',
  description: 'Daftar semua transaksi dari potongan mutasi rekening bank.',
  input_schema: {
    type: 'object',
    properties: {
      bank: { type: 'string', description: 'Nama bank, mis. Bank Jago, BNI, BRI' },
      periode: { type: 'string', description: 'Periode mutasi bila tertulis, mis. 01/11/2026 - 30/11/2026' },
      saldo_awal: { type: 'number', description: 'Saldo awal periode bila tertulis di potongan ini, selain itu kosongkan' },
      saldo_akhir: { type: 'number', description: 'Saldo akhir periode bila tertulis di potongan ini, selain itu kosongkan' },
      transaksi: {
        type: 'array',
        items: {
          type: 'object',
          properties: {
            tanggal: { type: 'string', description: 'YYYY-MM-DD' },
            jenis: { type: 'string', enum: ['Pemasukan', 'Pengeluaran'], description: 'Pemasukan = uang masuk/kredit/CR; Pengeluaran = uang keluar/debit/DB' },
            jumlah: { type: 'number', description: 'Nominal mutasi dalam rupiah (bukan saldo)' },
            catatan: { type: 'string', description: 'Keterangan singkat, mis. "Transfer ke Budi", "QRIS Indomaret", "Gaji"' },
            kategori: { type: 'string', description: 'Salah satu kategori dari daftar yang diberikan' }
          },
          required: ['tanggal', 'jenis', 'jumlah']
        }
      }
    },
    required: ['transaksi']
  }
};
const MUTASI_SYSTEM = [
  'Kamu membaca teks mutasi/rekening koran bank Indonesia (Bank Jago, BNI, BRI, atau bank lain) yang diambil dari PDF. Kolom dipisahkan tanda " | ".',
  'Panggil alat catat_mutasi SATU kali berisi SEMUA transaksi di potongan teks ini, urut sesuai teks. Jangan melewatkan baris, jangan mengarang, jangan menggabungkan.',
  'Abaikan baris saldo awal/akhir, total, ringkasan, judul kolom, dan iklan; tetapi isi saldo_awal / saldo_akhir bila tertulis.',
  'Tentukan jenis dari kolom Debit/Kredit, tanda DB/CR/D/K, tanda minus, atau kata seperti "Uang Keluar"/"Uang Masuk". Bila ada kolom saldo berjalan, pastikan arah perubahan saldo cocok dengan jenis.',
  'Angka: format Indonesia memakai titik ribuan dan koma desimal (1.250.000,00 = 1250000); format lain memakai koma ribuan dan titik desimal (1,250,000.00 = 1250000). Bulatkan ke rupiah. Jangan tertukar dengan saldo, nomor rekening, atau nomor referensi.',
  'Tanggal ditulis YYYY-MM-DD; bila tahun tidak tertulis pada baris, ambil dari periode atau kepala dokumen.',
  'Catatan dibuat singkat dan mudah dipahami dari keterangan transaksi. Kategori dipilih dari daftar yang diberikan; bila ragu pakai "Lainnya".'
].join('\n');
function bacaMutasi(text, info) {
  const st = aiStatus();
  if (!st.available) throw new Error(st.reason === 'nokey' ? 'Membaca mutasi bank ini butuh Asisten AI. Admin perlu memasang kunci API di Pengaturan > Asisten AI.' : 'Kamu belum mendapat akses asisten AI dari admin.');
  if (st.used >= st.limit) throw new Error('Batas harian asisten tercapai (' + st.limit + ' pesan). Coba lagi besok.');
  text = String(text || '').slice(0, 30000);
  if (text.replace(/\s/g, '').length < 40) throw new Error('Teks PDF kosong. Mungkin PDF ini hasil scan/foto; kirim sebagai foto lewat tombol klip.');
  info = info || {};
  const cats = 'Kategori pengeluaran: ' + (info.keluar || []).join(', ') + '\nKategori pemasukan: ' + (info.masuk || []).join(', ');
  const head = info.kepala ? '\n\nKepala dokumen (halaman pertama, untuk konteks bank/periode/tahun):\n' + String(info.kepala).slice(0, 2500) : '';
  const cfg = aiCfg_(), provider = cfg.provider;
  const msgs = [{ role: 'user', content: cats + head + '\n\nPotongan mutasi (' + (info.bagian || '1/1') + '):\n' + text }];
  const opt = { tools: [MUTASI_TOOL], force: 'catat_mutasi', maxTokens: 8000, temperature: 0 };
  const out = provider === 'gemini' ? callGemini_(cfg, MUTASI_SYSTEM, msgs, false, opt) : provider === 'deepseek' ? callDeepSeek_(cfg, MUTASI_SYSTEM, msgs, opt) : callClaude_(cfg, MUTASI_SYSTEM, msgs, opt);
  const cache = CacheService.getScriptCache(), used = st.used + 1;
  cache.put(aiUsageKey_(), String(used), 6 * 3600);
  let res = { bank: '', periode: '', saldo_awal: null, saldo_akhir: null, transaksi: [] };
  out.calls.forEach(function (c) {
    if (c.name !== 'catat_mutasi') return;
    const x = c.input || {};
    if (x.bank) res.bank = String(x.bank).slice(0, 40);
    if (x.periode) res.periode = String(x.periode).slice(0, 60);
    if (isFinite(Number(x.saldo_awal)) && x.saldo_awal !== null && x.saldo_awal !== '') res.saldo_awal = Number(x.saldo_awal);
    if (isFinite(Number(x.saldo_akhir)) && x.saldo_akhir !== null && x.saldo_akhir !== '') res.saldo_akhir = Number(x.saldo_akhir);
    (x.transaksi || []).forEach(function (t) {
      const jumlah = Math.round(Math.abs(Number(t.jumlah) || 0));
      const tanggal = String(t.tanggal || '');
      if (!jumlah || !/^\d{4}-\d{2}-\d{2}$/.test(tanggal)) return;
      res.transaksi.push({ tanggal: tanggal, jenis: t.jenis === 'Pemasukan' ? 'Pemasukan' : 'Pengeluaran', jumlah: jumlah, catatan: String(t.catatan || '').slice(0, 80), kategori: String(t.kategori || '').slice(0, 40) });
    });
  });
  res.used = used; res.limit = st.limit; res.via = provider;
  return res;
}

function callClaude_(cfg, system, msgs, opt) {
  opt = opt || {};
  const res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
    method: 'post',
    contentType: 'application/json',
    headers: { 'x-api-key': cfg.key, 'anthropic-version': '2023-06-01' },
    payload: JSON.stringify({ model: AI_MODEL, max_tokens: opt.maxTokens || 2048, system: system, tools: opt.tools || AI_TOOLS, tool_choice: opt.force ? { type: 'tool', name: opt.force } : undefined, temperature: opt.temperature,
      messages: msgs.map(function (m) {
        if (!m.images) return { role: m.role, content: m.content };
        return { role: m.role, content: m.images.map(function (im) { return { type: 'image', source: { type: 'base64', media_type: im.mime, data: im.data } }; }).concat([{ type: 'text', text: m.content }]) };
      }) }),
    muteHttpExceptions: true
  });
  const code = res.getResponseCode();
  let j = {};
  try { j = JSON.parse(res.getContentText()); } catch (e) { j = {}; }
  if (code !== 200) {
    const msg = String((j.error && j.error.message) || '');
    if (code === 401) throw new Error('Kunci API Claude ditolak. Periksa kunci di Pengaturan.');
    if (/credit balance/i.test(msg)) throw new Error('Saldo API Claude habis. Isi ulang di platform.claude.com/settings/billing.');
    if (code === 429) throw new Error('Asisten sedang menerima terlalu banyak permintaan. Coba lagi sebentar.');
    if (code === 529 || code >= 500) throw new Error('Layanan AI sedang sibuk. Coba lagi beberapa saat.');
    throw new Error('Asisten gagal menjawab (' + code + '): ' + msg.slice(0, 200));
  }
  let text = '';
  const calls = [];
  (j.content || []).forEach(function (b) {
    if (b.type === 'text') text += (text ? '\n' : '') + b.text;
    if (b.type === 'tool_use') calls.push({ name: b.name, input: b.input });
  });
  return { text: text, calls: calls };
}

/* Skema alat untuk Gemini (format OpenAPI milik Google) */
const GEMINI_TOOL = {
  functionDeclarations: AI_TOOLS.map(function (t) { return { name: t.name, description: t.description, parameters: geminiSchema_(t.input_schema) }; })
};

function callGemini_(cfg, system, msgs, vision, opt) {
  opt = opt || {};
  const build = function (think) {
    const gc = { maxOutputTokens: opt.maxTokens || (vision ? 8192 : 2048), temperature: opt.temperature !== undefined ? opt.temperature : vision ? 0.1 : 0.4 };
    if (think) gc.thinkingConfig = { thinkingLevel: 'low' };   // foto: berpikir secukupnya supaya cepat
    return JSON.stringify({
      systemInstruction: { parts: [{ text: system }] },
      contents: msgs.map(function (m) {
        const parts = [{ text: m.content }];
        if (m.images) m.images.slice().reverse().forEach(function (im) { parts.unshift({ inlineData: { mimeType: im.mime, data: im.data } }); });
        return { role: m.role === 'assistant' ? 'model' : 'user', parts: parts };
      }),
      tools: opt.tools ? [{ functionDeclarations: opt.tools.map(function (t) { return { name: t.name, description: t.description, parameters: geminiSchema_(t.input_schema) }; }) }] : [GEMINI_TOOL],
      toolConfig: opt.force ? { functionCallingConfig: { mode: 'ANY', allowedFunctionNames: [opt.force] } } : undefined,
      generationConfig: gc
    });
  };
  let think = !!vision;
  const fake = function (c, msg) { return { getResponseCode: function () { return c; }, getContentText: function () { return JSON.stringify({ error: { message: msg } }); } }; };
  const send = function (model) {
    try {
      return UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + encodeURIComponent(model) + ':generateContent', {
        method: 'post', contentType: 'application/json', headers: { 'x-goog-api-key': cfg.key }, payload: build(think), muteHttpExceptions: true
      });
    } catch (e) { return fake(504, 'Waktu habis: ' + ((e && e.message) || e)); }   // terlalu lama: coba model cadangan
  };
  // coba model pilihan dulu, lalu cadangan bila penuh (503/429), terlalu lama (504) atau tidak tersedia (404); maksimal 3 percobaan
  const first = vision ? cfg.geminiVisionModel : cfg.geminiModel, list = vision ? GEMINI_VISION_FALLBACKS : GEMINI_FALLBACKS;
  const models = [first].concat(list.filter(function (m) { return m !== first; })).slice(0, 3);
  let res, code, used = models[0];
  for (let i = 0; i < models.length; i++) {
    used = models[i]; res = send(used); code = res.getResponseCode();
    if (code === 400 && think && /thinking/i.test(res.getContentText())) { think = false; res = send(used); code = res.getResponseCode(); }
    if (!(code === 404 || code === 429 || code >= 500)) break;
  }
  let j = {};
  try { j = JSON.parse(res.getContentText()); } catch (e) { j = {}; }
  if (code !== 200) {
    const msg = String((j.error && j.error.message) || ''), st = String((j.error && j.error.status) || '');
    if (/API_KEY_INVALID|API key not valid/i.test(msg) || code === 401 || code === 403) throw new Error('Kunci Gemini ditolak. Periksa kunci di Pengaturan > Asisten AI.');
    if (code === 429 || st === 'RESOURCE_EXHAUSTED') throw new Error('Kuota gratis Gemini sedang habis. Coba lagi beberapa saat atau besok.');
    if (code === 503) throw new Error('Semua model Gemini sedang penuh. Coba lagi beberapa menit lagi.');
    if (code === 404) throw new Error('Model Gemini tidak tersedia untuk akunmu. Ganti nama model di Pengaturan > Asisten AI > Pengaturan lanjutan (coba gemini-3.1-flash-lite).');
    if (/location is not supported|not available in your country/i.test(msg)) throw new Error('Gemini API belum tersedia untuk lokasi akun ini.');
    if (code >= 500) throw new Error('Server Gemini sedang bermasalah (' + code + (st ? ' ' + st : '') + '). Coba lagi beberapa menit lagi.' + (msg ? ' Pesan Google: ' + msg.slice(0, 160) : ''));
    throw new Error('Asisten gagal menjawab (' + code + '): ' + msg.slice(0, 200));
  }
  const cand = (j.candidates || [])[0] || {};
  if (!cand.content && cand.finishReason === 'SAFETY') return { text: 'Maaf, pertanyaan itu tidak bisa saya jawab.', calls: [] };
  let text = '';
  const calls = [];
  ((cand.content && cand.content.parts) || []).forEach(function (p) {
    if (p.text && !p.thought) text += p.text;
    if (p.functionCall) calls.push({ name: p.functionCall.name, input: p.functionCall.args || {} });
  });
  return { text: text, calls: calls, model: used };
}

/* ---------- DeepSeek (format OpenAI) ---------- */
function callDeepSeek_(cfg, system, msgs, opt) {
  opt = opt || {};
  const payload = function (model) {
    return JSON.stringify({
      model: model,
      messages: [{ role: 'system', content: system }].concat(msgs.map(function (m) { return { role: m.role, content: m.content }; })),
      tools: (opt.tools || AI_TOOLS).map(function (t) { return { type: 'function', function: { name: t.name, description: t.description, parameters: t.input_schema } }; }),
      tool_choice: opt.force ? { type: 'function', function: { name: opt.force } } : undefined,
      max_tokens: opt.maxTokens || 1024,
      temperature: opt.temperature !== undefined ? opt.temperature : 0.4,
      stream: false
    });
  };
  const send = function (model) {
    return UrlFetchApp.fetch('https://api.deepseek.com/chat/completions', {
      method: 'post', contentType: 'application/json', headers: { Authorization: 'Bearer ' + cfg.key }, payload: payload(model), muteHttpExceptions: true
    });
  };
  const models = [cfg.deepseekModel].concat(DEEPSEEK_FALLBACKS.filter(function (m) { return m !== cfg.deepseekModel; })).slice(0, 2);
  let res, code, j = {};
  for (let i = 0; i < models.length; i++) {
    res = send(models[i]); code = res.getResponseCode();
    try { j = JSON.parse(res.getContentText()); } catch (e) { j = {}; }
    const msg = String((j.error && j.error.message) || '');
    const modelProblem = (code === 400 || code === 404) && /model/i.test(msg);
    if (!(modelProblem || code === 503 || code >= 500)) break;   // model tidak dikenal / server sibuk: coba cadangan
  }
  if (code !== 200) {
    const msg = String((j.error && j.error.message) || '');
    if (code === 401) throw new Error('Kunci DeepSeek ditolak. Periksa kunci di Pengaturan > Asisten AI.');
    if (code === 402 || /insufficient balance/i.test(msg)) throw new Error('Saldo DeepSeek habis. Isi ulang di platform.deepseek.com.');
    if (code === 429) throw new Error('DeepSeek sedang menerima terlalu banyak permintaan. Coba lagi sebentar.');
    if (code === 422) throw new Error('Permintaan ditolak DeepSeek (422): ' + msg.slice(0, 160));
    if (code >= 500) throw new Error('Server DeepSeek sedang sibuk (' + code + '). Coba lagi beberapa saat.');
    throw new Error('Asisten gagal menjawab (' + code + '): ' + msg.slice(0, 200));
  }
  const m = ((j.choices || [])[0] || {}).message || {};
  const calls = [];
  (m.tool_calls || []).forEach(function (tc) {
    if (!tc.function) return;
    let args = tc.function.arguments;
    if (typeof args === 'string') { try { args = JSON.parse(args); } catch (e) { args = {}; } }
    calls.push({ name: tc.function.name, input: args || {} });
  });
  return { text: String(m.content || ''), calls: calls };
}

/** Alat bantu: jalankan dari editor untuk menguji kunci & model DeepSeek. */
function cekDeepSeek() {
  const cfg = aiCfg_();
  [cfg.deepseekModel].concat(DEEPSEEK_FALLBACKS).filter(function (m, i, a) { return a.indexOf(m) === i; }).forEach(function (model) {
    const t = Date.now();
    const x = UrlFetchApp.fetch('https://api.deepseek.com/chat/completions', { method: 'post', contentType: 'application/json', headers: { Authorization: 'Bearer ' + cfg.deepseekKey }, payload: JSON.stringify({ model: model, messages: [{ role: 'user', content: 'Balas satu kata: oke' }], max_tokens: 10 }), muteHttpExceptions: true });
    Logger.log(model + ' -> ' + x.getResponseCode() + ' (' + (Date.now() - t) + ' ms) ' + x.getContentText().slice(0, 160));
  });
}

/** Jalankan sekali dari editor (pilih fungsi ini, lalu Jalankan) untuk memberi izin menghubungi layanan AI. */
function izinkanAI() {
  const r = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models', { method: 'get', muteHttpExceptions: true });
  Logger.log('Izin akses internet aktif. Status uji: ' + r.getResponseCode());
}

/** Admin mengizinkan / mencabut akses asisten AI untuk satu pengguna (dipakai saat mode "pilihan"). */
function setUserAi(kode, izinkan) {
  return withLock_(function () {
    const u = findUser_(kode); if (!u) throw new Error('Pengguna tidak ditemukan.');
    usersSheet_().getRange(u.row, 11).setValue(izinkan ? 'ya' : 'tidak');
    u.ai = !!izinkan;
    return publicUser_(u);
  });
}

/** Alat bantu: jalankan dari editor untuk melihat model Gemini yang bisa dipakai kuncimu. */
function cekModelGemini() {
  const key = aiCfg_().geminiKey;
  const base = 'https://generativelanguage.googleapis.com/v1beta/models';
  [GEMINI_VISION_MODEL, GEMINI_MODEL].concat(GEMINI_FALLBACKS).filter(function (m, i, a) { return a.indexOf(m) === i; }).forEach(function (m) {
    const t = Date.now();
    const body = { contents: [{ role: 'user', parts: [{ text: 'Balas satu kata: oke' }] }] };
    if (m === GEMINI_VISION_MODEL) body.generationConfig = { thinkingConfig: { thinkingLevel: 'low' } };
    const x = UrlFetchApp.fetch(base + '/' + m + ':generateContent', { method: 'post', contentType: 'application/json', headers: { 'x-goog-api-key': key }, payload: JSON.stringify(body), muteHttpExceptions: true });
    Logger.log(m + ' -> ' + x.getResponseCode() + ' (' + (Date.now() - t) + ' ms)' + (x.getResponseCode() !== 200 ? ' ' + x.getContentText().slice(0, 160) : ''));
  });
}

/** Alat bantu: uji kecepatan model Flash untuk membaca foto. */
function cekModelFoto() {
  const key = aiCfg_().geminiKey;
  ['gemini-3.5-flash-lite', 'gemini-3.1-flash-lite', 'gemini-3.5-flash'].forEach(function (mdl) {
    const t = Date.now();
    let x;
    try { x = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + mdl + ':generateContent', { method: 'post', contentType: 'application/json', headers: { 'x-goog-api-key': key }, payload: JSON.stringify({ contents: [{ role: 'user', parts: [{ text: 'Balas satu kata: oke' }] }], generationConfig: { thinkingConfig: { thinkingLevel: 'low' } } }), muteHttpExceptions: true }); }
    catch (e) { Logger.log(mdl + ' -> error ' + e.message); return; }
    Logger.log(mdl + ' -> ' + x.getResponseCode() + ' (' + (Date.now() - t) + ' ms) ' + (x.getResponseCode() !== 200 ? x.getContentText().slice(0, 120) : ''));
  });
}
