/**
 * ABSENSI & LAPORAN KUNJUNGAN SALES - Backend (Google Apps Script)
 * Isi bagian CONFIG di bawah, lalu Deploy sebagai Web App.
 */
const CONFIG = {
  SHEET_NAME: 'Absensi',                    // nama sheet (dibuat otomatis)
  FOLDER_NAME: 'Foto Absensi Sales',       // folder Drive dibuat otomatis
  TELEGRAM_TOKEN: '',                      // OPSIONAL: token dari @BotFather (kosongkan jika tidak pakai Telegram)
  TELEGRAM_CHAT_ID: '',                    // OPSIONAL: chat id / grup (grup diawali minus)
  TIMEZONE: 'Asia/Jakarta',
  SALES: ['Sales 1', 'Sales 2', 'Sales 3'] // hanya contoh awal; selanjutnya edit di sheet 'Sales'
};

const HEADERS = [
  'Timestamp', 'Tanggal', 'Nama Sales', 'Aktivitas', 'Nama Toko / Klien',
  'Latitude', 'Longitude', 'Akurasi GPS (m)', 'Link Maps', 'Link Foto',
  'Detail Order', 'Pembayaran (Rp)', 'Catatan'
];

const ACT = { IN: 'Check-In Masuk', VISIT: 'Kunjungan Toko / Order', OUT: 'Check-Out Pulang' };

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Absensi Sales')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** Ambil daftar dari sheet master ('Sales' / 'Toko', kolom A). Dibuat otomatis bila belum ada. */
function getList_(name, seed) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1).setValue(name === 'Sales' ? 'Nama Sales' : 'Nama Toko / Klien')
      .setFontWeight('bold').setBackground('#0f766e').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    if (seed && seed.length) sh.getRange(2, 1, seed.length, 1).setValues(seed.map(x => [x]));
  }
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues()
    .map(r => String(r[0]).trim()).filter(String);
}

/** Dipanggil frontend saat halaman dibuka */
function getMasterData() {
  return { sales: getList_('Sales', CONFIG.SALES), toko: getList_('Toko', []) };
}

/** Toko baru yang diketik sales otomatis masuk daftar 'Toko' */
function addStoreIfNew_(store) {
  if (!store) return;
  const list = getList_('Toko', []).map(x => x.toLowerCase());
  if (list.indexOf(store.toLowerCase()) === -1)
    SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Toko').appendRow([store]);
}

/** Folder foto: dibuat otomatis sekali, ID disimpan di Script Properties */
function getFolder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder(CONFIG.FOLDER_NAME);
  props.setProperty('FOLDER_ID', f.getId());
  return f;
}

/** Ambil sheet; buat sheet + header otomatis bila masih kosong. */
function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(CONFIG.SHEET_NAME) || ss.insertSheet(CONFIG.SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS])
      .setFontWeight('bold').setBackground('#1f3d36').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.getRange('B:B').setNumberFormat('@'); // tanggal sebagai teks agar mudah dicocokkan
  }
  return sh;
}

/** Validasi absensi: cek data hari ini milik sales tsb. */
function validateAttendance_(sh, sales, activity, today) {
  const last = sh.getLastRow();
  if (last < 2) {
    if (activity === ACT.OUT) return 'Check-Out ditolak: Anda belum Check-In hari ini.';
    return null;
  }
  const rows = sh.getRange(2, 1, last - 1, 4).getDisplayValues(); // Timestamp, Tanggal, Sales, Aktivitas
  const mine = rows.filter(r => r[1] === today && r[2] === sales).map(r => r[3]);
  if (activity === ACT.IN && mine.indexOf(ACT.IN) !== -1)
    return 'Check-In ditolak: Anda sudah Check-In hari ini.';
  if (activity === ACT.OUT) {
    if (mine.indexOf(ACT.IN) === -1) return 'Check-Out ditolak: Anda belum Check-In hari ini.';
    if (mine.indexOf(ACT.OUT) !== -1) return 'Check-Out ditolak: Anda sudah Check-Out hari ini.';
  }
  return null;
}

/** Dipanggil dari frontend via google.script.run */
function submitReport(d) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);

    // --- Validasi dasar ---
    if (!d || getList_('Sales', CONFIG.SALES).indexOf(d.sales) === -1) return { ok: false, message: 'Nama sales tidak valid.' };
    if (!Object.values(ACT).includes(d.activity)) return { ok: false, message: 'Jenis aktivitas tidak valid.' };
    if (d.activity === ACT.VISIT && !String(d.store || '').trim())
      return { ok: false, message: 'Nama toko wajib diisi untuk Kunjungan Toko.' };
    if (!d.lat || !d.lng) return { ok: false, message: 'Lokasi GPS belum didapat.' };
    if (!d.photo) return { ok: false, message: 'Foto wajib diambil dari kamera.' };

    const sh = getSheet_();
    const now = new Date();
    const today = Utilities.formatDate(now, CONFIG.TIMEZONE, 'yyyy-MM-dd');
    const stamp = Utilities.formatDate(now, CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm:ss');

    const err = validateAttendance_(sh, d.sales, d.activity, today);
    if (err) return { ok: false, message: err };

    // --- Simpan foto ke Drive ---
    const base64 = String(d.photo).split(',')[1];
    const fileName = [today, d.sales, d.activity, Utilities.formatDate(now, CONFIG.TIMEZONE, 'HHmmss')]
      .join('_').replace(/[^\w\-]+/g, '_') + '.jpg';
    const blob = Utilities.newBlob(Utilities.base64Decode(base64), 'image/jpeg', fileName);
    const file = getFolder_().createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    const photoUrl = file.getUrl();

    // --- Simpan ke Sheets ---
    const mapsUrl = 'https://www.google.com/maps?q=' + d.lat + ',' + d.lng;
    const pay = Number(d.payment) || 0;
    sh.appendRow([
      stamp, today, d.sales, d.activity, d.store || '-', d.lat, d.lng,
      Math.round(d.accuracy || 0), mapsUrl, photoUrl,
      d.order || '-', pay, d.note || '-'
    ]);
    sh.getRange(sh.getLastRow(), 2).setNumberFormat('@').setValue(today);
    if (d.activity === ACT.VISIT) addStoreIfNew_(String(d.store).trim());
    SpreadsheetApp.flush();

    // --- Kirim ke Telegram (gagal kirim tidak membatalkan data tersimpan) ---
    let tgOk = true;
    try {
      if (CONFIG.TELEGRAM_TOKEN && CONFIG.TELEGRAM_CHAT_ID) sendPhoto_(blob, buildCaption_(d, stamp, mapsUrl, pay, photoUrl));
    } catch (e) {
      tgOk = false;
      console.error('Telegram gagal: ' + e);
    }

    return {
      ok: true,
      message: 'Data berhasil disimpan.' + (tgOk ? '' : ' (Notifikasi Telegram gagal terkirim)')
    };
  } catch (e) {
    return { ok: false, message: 'Terjadi kesalahan server: ' + e.message };
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

function esc_(s) {
  return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

function buildCaption_(d, stamp, mapsUrl, pay, photoUrl) {
  const rp = 'Rp ' + pay.toString().replace(/\B(?=(\d{3})+(?!\d))/g, '.');
  let c = '<b>📍 ' + esc_(d.activity) + '</b>\n' +
    '👤 Sales: <b>' + esc_(d.sales) + '</b>\n' +
    '🕒 Waktu: ' + stamp + '\n';
  if (d.store) c += '🏪 Toko: ' + esc_(d.store) + '\n';
  if (d.order) c += '🛒 Order: ' + esc_(d.order) + '\n';
  c += '💰 Pembayaran: ' + rp + '\n';
  if (d.note) c += '📝 Catatan: ' + esc_(d.note) + '\n';
  c += '🗺 <a href="' + mapsUrl + '">Lihat lokasi</a> (akurasi ±' + Math.round(d.accuracy || 0) + ' m)\n' +
    '📷 <a href="' + photoUrl + '">Foto di Drive</a>';
  return c.length > 1020 ? c.substring(0, 1000) + '…' : c; // batas caption Telegram 1024
}

/** Kirim foto + caption ke Telegram Bot */
function sendPhoto_(blob, caption) {
  const url = 'https://api.telegram.org/bot' + CONFIG.TELEGRAM_TOKEN + '/sendPhoto';
  const res = UrlFetchApp.fetch(url, {
    method: 'post',
    payload: { chat_id: CONFIG.TELEGRAM_CHAT_ID, photo: blob, caption: caption, parse_mode: 'HTML' },
    muteHttpExceptions: true
  });
  const json = JSON.parse(res.getContentText());
  if (!json.ok) throw new Error(json.description || 'Telegram error');
  return json;
}

/** Jalankan SEKALI dari editor: memberi izin, membuat sheet & folder foto, tes Telegram (jika diisi) */
function testSetup() {
  getSheet_(); getList_('Sales', CONFIG.SALES); getList_('Toko', []); getFolder_();
  if (CONFIG.TELEGRAM_TOKEN && CONFIG.TELEGRAM_CHAT_ID)
    UrlFetchApp.fetch('https://api.telegram.org/bot' + CONFIG.TELEGRAM_TOKEN + '/sendMessage', {
      method: 'post',
      payload: { chat_id: CONFIG.TELEGRAM_CHAT_ID, text: 'Tes koneksi Absensi Sales berhasil ✅' }
    });
}
