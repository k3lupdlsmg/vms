// Visitor Management System - PLN UPDL Semarang
// Google Apps Script (container-bound ke Google Spreadsheet). Database: Sheet "Tamu". Foto: Google Drive.
const TZ = 'Asia/Jakarta';
const COLS = ['ID','WaktuDaftar','Nama','Instansi','NoHP','BertemuDengan','Keperluan','JumlahOrang','JenisID','NomorID','NomorKendaraan','FotoID','Status','WarnaKartu','NoKartu','PetugasMasuk','WaktuMasuk','WaktuKeluar','PetugasKeluar','Sumber','TanggalKunjungan','FormFotoID'];
const P = PropertiesService.getScriptProperties();

// Jalankan SEKALI dari editor (pilih fungsi setup > Run)
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName('Tamu') || ss.insertSheet('Tamu');
  sh.getRange(1, 1, sh.getMaxRows(), COLS.length).setNumberFormat('@');
  sh.getRange(1, 1, 1, COLS.length).setValues([COLS]).setFontWeight('bold');
  sh.setFrozenRows(1);
  P.setProperty('SHEET_ID', ss.getId());
  if (!P.getProperty('FOLDER_ID')) {
    P.setProperty('FOLDER_ID', DriveApp.createFolder('VMS UPDL Semarang - Foto Tamu').getId());
  }
  if (!P.getProperty('ADMIN_PIN')) {
    P.setProperty('ADMIN_PIN', '123456'); // Ganti di Project Settings > Script Properties
  }
}

function jsonResponse_(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  if (e && e.parameter && e.parameter.api === '1') {
    return jsonResponse_({ ok: true, status: 'VMS API Ready' });
  }
  const t = HtmlService.createTemplateFromFile('Index');
  t.mode = e && e.parameter && e.parameter.page === 'satpam' ? 'satpam' : 'tamu';
  t.url = ScriptApp.getService().getUrl();
  t.bg = P.getProperty('BG_URL') || '';
  return t.evaluate()
    .setTitle('Visitor Management System - PLN UPDL Semarang')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function doPost(e) {
  try {
    const raw = e && e.postData && e.postData.contents ? e.postData.contents : '{}';
    const body = JSON.parse(raw);
    const action = body.action || '';
    const args = Array.isArray(body.args) ? body.args : [];
    let data;

    switch (action) {
      case 'submitGuest':
        data = submitGuest(args[0] || {}, args[1] || '');
        break;
      case 'listGuests':
        data = listGuests(args[0] || '');
        break;
      case 'approveGuest':
        data = approveGuest(args[0] || '', args[1] || '', args[2] || {});
        break;
      case 'checkoutGuest':
        data = checkoutGuest(args[0] || '', args[1] || '', args[2] || {});
        break;
      case 'getPhoto':
        data = getPhoto(args[0] || '', args[1] || '');
        break;
      case 'saveSignedForm':
        data = saveSignedForm(args[0] || '', args[1] || '', args[2] || '');
        break;
      case 'getSignedForm':
        data = getSignedForm(args[0] || '', args[1] || '');
        break;
      default:
        throw new Error('Aksi tidak dikenali: ' + action);
    }

    return jsonResponse_({ ok: true, data: data });
  } catch (err) {
    return jsonResponse_({
      ok: false,
      error: err && err.message ? err.message : String(err)
    });
  }
}

const sheet_ = () => {
  const sheetId = P.getProperty('SHEET_ID') || SpreadsheetApp.getActiveSpreadsheet().getId();
  return SpreadsheetApp.openById(sheetId).getSheetByName('Tamu');
};
const now_ = () => Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
const today_ = () => Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
const isAdmin_ = (pin) => {
  const adminPin = P.getProperty('ADMIN_PIN');
  return !!pin && !!adminPin && String(pin) === String(adminPin);
};
function auth_(pin) {
  if (!isAdmin_(pin)) throw new Error('PIN salah');
}
function locked_(fn) {
  const l = LockService.getScriptLock();
  l.waitLock(15000);
  try { return fn(); } finally { l.releaseLock(); }
}
const str_ = (v, n) => String(v == null ? '' : v).trim().slice(0, n || 200);

function readAll_() {
  const v = sheet_().getDataRange().getValues();
  if (!v || v.length <= 1) return [];
  return v.slice(1).map((r, i) => {
    const o = { _row: i + 2 };
    COLS.forEach((c, j) => {
      const x = r[j];
      o[c] = x instanceof Date
        ? Utilities.formatDate(x, TZ, 'yyyy-MM-dd HH:mm:ss')
        : String(x == null ? '' : x);
    });
    return o;
  });
}

function findRow_(id) {
  const o = readAll_().find((x) => x.ID === id);
  if (!o) throw new Error('Data tamu tidak ditemukan');
  return o;
}

function update_(row, patch) {
  const sh = sheet_();
  Object.keys(patch).forEach((k) => {
    const colIdx = COLS.indexOf(k);
    if (colIdx >= 0) sh.getRange(row, colIdx + 1).setValue(patch[k]);
  });
}

// Pembungkus anti data ganda: permintaan dengan reqId yang sama hanya diproses sekali
function submitGuest(d, pin) {
  const rid = str_((d || {}).reqId, 60);
  return locked_(() => {
    const cache = CacheService.getScriptCache();
    if (rid) { const hit = cache.get('rq_' + rid); if (hit) return JSON.parse(hit); }
    const res = submitGuestCore_(d, pin);
    if (rid) cache.put('rq_' + rid, JSON.stringify(res), 600);
    return res;
  });
}

function submitGuestCore_(d, pin) {
  const admin = isAdmin_(pin);
  const g = {
    Nama: str_(d.nama, 100),
    Instansi: str_(d.instansi),
    NoHP: str_(d.hp, 20),
    BertemuDengan: str_(d.bertemu),
    Keperluan: str_(d.keperluan, 300),
    JumlahOrang: str_(d.jumlah, 3),
    JenisID: str_(d.jenisId, 30),
    NomorID: str_(d.nomorId, 40),
    NomorKendaraan: str_(d.kendaraan, 20),
  };
  ['Nama','Instansi','NoHP','BertemuDengan','Keperluan','JumlahOrang','JenisID','NomorID'].forEach((k) => {
    if (!g[k]) throw new Error('Data belum lengkap: ' + k);
  });
  if (!admin && !d.foto) throw new Error('Foto wajah wajib diambil');

  let tgl = ''; // kosong = datang hari ini; berisi yyyy-MM-dd = kunjungan terjadwal
  if (d.tanggalMode === 'terjadwal') {
    tgl = str_(d.tanggal, 10);
    if (!/^\d{4}-\d{2}-\d{2}$/.test(tgl)) throw new Error('Tanggal kunjungan tidak valid');
    const maks = Utilities.formatDate(new Date(Date.now() + 180 * 864e5), TZ, 'yyyy-MM-dd');
    if (tgl < today_()) throw new Error('Tanggal kunjungan tidak boleh sebelum hari ini');
    if (tgl > maks) throw new Error('Tanggal kunjungan maksimal 6 bulan ke depan');
    if (tgl === today_()) tgl = '';
  }

  const id = Utilities.getUuid();
  let fotoId = '';
  if (d.foto) {
    const parts = String(d.foto).split(',');
    const b64 = parts.length > 1 ? parts[1] : parts[0];
    if (!b64) throw new Error('Format foto tidak valid');
    if (b64.length > 2000000) throw new Error('Ukuran foto terlalu besar');
    const blob = Utilities.newBlob(
      Utilities.base64Decode(b64),
      'image/jpeg',
      today_() + '_' + g.Nama.replace(/[^\w ]/g, '').trim() + '_' + id.slice(0, 6) + '.jpg'
    );
    const folderId = P.getProperty('FOLDER_ID');
    const folder = folderId ? DriveApp.getFolderById(folderId) : DriveApp.getRootFolder();
    fotoId = folder.createFile(blob).getId();
  }

  {
    const rec = Object.assign({
      ID: id,
      WaktuDaftar: now_(),
      FotoID: fotoId,
      Status: 'Menunggu',
      Sumber: admin ? 'Satpam' : 'Mandiri',
      TanggalKunjungan: tgl
    }, g);
    sheet_().appendRow(COLS.map((c) => rec[c] || ''));
  }

  return { id: id, nama: g.Nama, tanggal: tgl };
}

function listGuests(pin) {
  auth_(pin);
  const t = today_();
  const rows = readAll_().filter((r) => [r.WaktuDaftar, r.WaktuMasuk, r.WaktuKeluar].some((x) => x.slice(0, 10) === t) || r.Status !== 'Keluar').reverse();
  rows.forEach((r) => { r.TanggalKunjungan = (r.TanggalKunjungan || '').slice(0, 10); r.hasFoto = !!r.FotoID; r.hasForm = !!r.FormFotoID; delete r.FotoID; delete r.FormFotoID; delete r._row; });
  return { today: t, rows: rows };
}

function getPhoto(pin, id) {
  auth_(pin);
  const r = findRow_(id);
  if (!r.FotoID) return '';
  const blob = DriveApp.getFileById(r.FotoID).getBlob();
  return 'data:' + blob.getContentType() + ';base64,' + Utilities.base64Encode(blob.getBytes());
}

function approveGuest(pin, id, d) {
  auth_(pin);
  const warna = str_(d.warna, 30), no = str_(d.noKartu, 20), petugas = str_(d.petugas, 60);
  if (!warna || !no || !petugas) throw new Error('Warna kartu, nomor kartu, dan nama petugas wajib diisi');
  return locked_(() => {
    const r = findRow_(id);
    update_(r._row, { Status: 'Di Dalam', WarnaKartu: warna, NoKartu: no, PetugasMasuk: petugas, WaktuMasuk: now_() });
    return { ok: true };
  });
}

function checkoutGuest(pin, id, d) {
  auth_(pin);
  const jam = str_(d.jam, 5), petugas = str_(d.petugas, 60);
  if (!/^\d{2}:\d{2}$/.test(jam) || !petugas) throw new Error('Jam keluar dan nama petugas wajib diisi');
  return locked_(() => {
    const r = findRow_(id);
    update_(r._row, { Status: 'Keluar', WaktuKeluar: today_() + ' ' + jam + ':00', PetugasKeluar: petugas });
    return { ok: true };
  });
}

// Foto form tamu yang sudah ditandatangani (hanya setelah tamu keluar)
function saveSignedForm(pin, id, dataUrl) {
  auth_(pin);
  const parts = String(dataUrl || '').split(',');
  const b64 = parts.length > 1 ? parts[1] : parts[0];
  if (!b64) throw new Error('Foto form tidak valid');
  if (b64.length > 3500000) throw new Error('Ukuran foto form terlalu besar');
  return locked_(() => {
    const r = findRow_(id);
    if (r.Status !== 'Keluar') throw new Error('Foto form hanya dapat disimpan setelah tamu keluar');
    const blob = Utilities.newBlob(
      Utilities.base64Decode(b64),
      'image/jpeg',
      'FORM_' + today_() + '_' + r.Nama.replace(/[^\w ]/g, '').trim() + '_' + id.slice(0, 6) + '.jpg'
    );
    const folderId = P.getProperty('FOLDER_ID');
    const folder = folderId ? DriveApp.getFolderById(folderId) : DriveApp.getRootFolder();
    const fileId = folder.createFile(blob).getId();
    if (r.FormFotoID) { try { DriveApp.getFileById(r.FormFotoID).setTrashed(true); } catch (e) {} }
    update_(r._row, { FormFotoID: fileId });
    return { ok: true };
  });
}

function getSignedForm(pin, id) {
  auth_(pin);
  const r = findRow_(id);
  if (!r.FormFotoID) return '';
  const blob = DriveApp.getFileById(r.FormFotoID).getBlob();
  return 'data:' + blob.getContentType() + ';base64,' + Utilities.base64Encode(blob.getBytes());
}
