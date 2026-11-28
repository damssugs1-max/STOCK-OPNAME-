/**
 * SISTEM QR CODE ASET & STOCK OPNAME
 * Pasang di: Google Sheet > Extensions > Apps Script (container-bound)
 */

const SHEET_ASET = 'Aset';
const SHEET_OPNAME = 'Opname';
const HEAD_ASET = ['Kode Aset', 'Nama Aset', 'Kategori', 'Lokasi', 'Kondisi', 'Dibuat', 'Opname Terakhir'];
const HEAD_OPNAME = ['Waktu', 'Periode', 'Kode Aset', 'Nama Aset', 'Lokasi Sistem', 'Lokasi Aktual', 'Kondisi', 'Catatan', 'Petugas', 'Status'];

// Isi dengan kata sandi bebas (samakan dengan API_KEY di Index.html). Kosongkan jika tidak dipakai.
const API_KEY = '';

// Fungsi yang boleh dipanggil dari luar (mode API / hosting terpisah)
const ALLOWED_ = { getAssets, getAssetByCode, addAsset, addAssetsBulk, deleteAsset, saveOpname, getRekap };

function doGet(e) {
  setup_();
  // Mode API (GET) - opsional
  if (e && e.parameter && e.parameter.fn) {
    return api_(e.parameter.fn, JSON.parse(e.parameter.args || '[]'), e.parameter.key);
  }
  return ContentService.createTextOutput(JSON.stringify({ ok: true, message: 'API QR Aset aktif' }))
    .setMimeType(ContentService.MimeType.JSON);
}

// Mode API (POST) - dipakai oleh Index.html yang di-hosting terpisah
function doPost(e) {
  setup_();
  let b = {};
  try { b = JSON.parse(e.postData.contents); } catch (err) {}
  return api_(b.fn, b.args || [], b.key);
}

function api_(fn, args, key) {
  let out;
  try {
    if (API_KEY && key !== API_KEY) throw new Error('Akses ditolak (API key salah)');
    if (!ALLOWED_[fn]) throw new Error('Fungsi tidak dikenal: ' + fn);
    out = { ok: true, data: ALLOWED_[fn].apply(null, args) };
  } catch (err) {
    out = { ok: false, error: err.message };
  }
  return ContentService.createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ---------- Helper ---------- */
function setup_() {
  getSheet_(SHEET_ASET, HEAD_ASET);
  getSheet_(SHEET_OPNAME, HEAD_OPNAME);
}

function getSheet_(name, headers) {
  // Container-bound: pakai spreadsheet aktif. Jika null (mis. script berdiri sendiri), pakai Script Property SPREADSHEET_ID.
  const id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  const ss = SpreadsheetApp.getActiveSpreadsheet() || (id ? SpreadsheetApp.openById(id) : null);
  if (!ss) throw new Error('Spreadsheet tidak ditemukan. Pasang script lewat Google Sheet > Extensions > Apps Script, atau isi Script Property SPREADSHEET_ID.');
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers])
      .setFontWeight('bold').setBackground('#1a73e8').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  }
  return sh;
}

function fmt_(v) {
  return v instanceof Date
    ? Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm')
    : (v === null || v === undefined ? '' : String(v));
}

function nextCode_(sh) {
  const last = sh.getLastRow();
  let max = 0;
  if (last > 1) {
    sh.getRange(2, 1, last - 1, 1).getValues().forEach(r => {
      const m = String(r[0]).match(/(\d+)$/);
      if (m) max = Math.max(max, parseInt(m[1], 10));
    });
  }
  return 'AST-' + String(max + 1).padStart(5, '0');
}

/* ---------- Aset ---------- */
function getAssets() {
  const sh = getSheet_(SHEET_ASET, HEAD_ASET);
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, HEAD_ASET.length).getValues().map(r => ({
    kode: fmt_(r[0]), nama: fmt_(r[1]), kategori: fmt_(r[2]), lokasi: fmt_(r[3]),
    kondisi: fmt_(r[4]), dibuat: fmt_(r[5]), opname: fmt_(r[6])
  }));
}

function getAssetByCode(kode) {
  kode = String(kode || '').trim();
  return getAssets().find(a => a.kode.toLowerCase() === kode.toLowerCase()) || null;
}

function addAsset(a) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = getSheet_(SHEET_ASET, HEAD_ASET);
    if (!a.nama || !String(a.nama).trim()) throw new Error('Nama aset wajib diisi');
    let kode = String(a.kode || '').trim();
    if (!kode) kode = nextCode_(sh);
    if (getAssetByCode(kode)) throw new Error('Kode aset sudah ada: ' + kode);
    sh.appendRow([kode, a.nama.trim(), a.kategori || '', a.lokasi || '', a.kondisi || 'Baik', new Date(), '']);
    return kode;
  } finally {
    lock.releaseLock();
  }
}

/** Tambah banyak aset: baris "Nama;Kategori;Lokasi;Kode(opsional)". Kode duplikat dilewati. */
function addAssetsBulk(text) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = getSheet_(SHEET_ASET, HEAD_ASET);
    const lines = String(text || '').split('\n').map(s => s.trim()).filter(Boolean);
    if (!lines.length) throw new Error('Data kosong');
    const last = sh.getLastRow();
    const exist = new Set(last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues().map(r => String(r[0]).toLowerCase()) : []);
    let n = parseInt(nextCode_(sh).replace('AST-', ''), 10);
    const rows = [];
    lines.forEach(l => {
      const p = l.split(';').map(s => s.trim());
      let kode = p[3] || '';
      if (!kode) { do { kode = 'AST-' + String(n++).padStart(5, '0'); } while (exist.has(kode.toLowerCase())); }
      if (exist.has(kode.toLowerCase())) return;
      exist.add(kode.toLowerCase());
      rows.push([kode, p[0], p[1] || '', p[2] || '', 'Baik', new Date(), '']);
    });
    if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, HEAD_ASET.length).setValues(rows);
    return rows.length;
  } finally {
    lock.releaseLock();
  }
}

function deleteAsset(kode) {
  const sh = getSheet_(SHEET_ASET, HEAD_ASET);
  const last = sh.getLastRow();
  if (last < 2) return false;
  const codes = sh.getRange(2, 1, last - 1, 1).getValues();
  for (let i = 0; i < codes.length; i++) {
    if (String(codes[i][0]) === String(kode)) {
      sh.deleteRow(i + 2);
      return true;
    }
  }
  return false;
}

/* ---------- Stock Opname ---------- */
function saveOpname(d) {
  const aset = getAssetByCode(d.kode);
  if (!aset) throw new Error('Aset tidak ditemukan: ' + d.kode);

  const lokasiAktual = (d.lokasiAktual || '').trim() || aset.lokasi;
  let status = 'Sesuai';
  if (lokasiAktual.toLowerCase() !== aset.lokasi.toLowerCase()) status = 'Lokasi Berbeda';
  if (d.kondisi && d.kondisi !== 'Baik') status = status === 'Sesuai' ? 'Perlu Perhatian' : status;

  const now = new Date();
  getSheet_(SHEET_OPNAME, HEAD_OPNAME).appendRow([
    now, d.periode || Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyy-MM'),
    aset.kode, aset.nama, aset.lokasi, lokasiAktual,
    d.kondisi || 'Baik', d.catatan || '', d.petugas || '', status
  ]);

  // update info terakhir opname di sheet Aset
  const sh = getSheet_(SHEET_ASET, HEAD_ASET);
  const codes = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (let i = 0; i < codes.length; i++) {
    if (String(codes[i][0]) === aset.kode) {
      sh.getRange(i + 2, 5).setValue(d.kondisi || 'Baik');
      sh.getRange(i + 2, 7).setValue(now);
      break;
    }
  }
  return { status: status, nama: aset.nama };
}

/** Rekap per periode: setiap aset -> Sudah / Belum di-opname */
function getRekap(periode) {
  const assets = getAssets();
  const sh = getSheet_(SHEET_OPNAME, HEAD_OPNAME);
  const last = sh.getLastRow();
  const latest = {};
  if (last > 1) {
    sh.getRange(2, 1, last - 1, HEAD_OPNAME.length).getValues().forEach(r => {
      if (String(r[1]) === String(periode)) latest[String(r[2])] = r; // data terbaru menimpa
    });
  }
  let sudah = 0;
  const rows = assets.map(a => {
    const r = latest[a.kode];
    if (r) sudah++;
    return {
      kode: a.kode, nama: a.nama, lokasi: a.lokasi,
      status: r ? r[9] : 'Belum Opname',
      kondisi: r ? r[6] : '', waktu: r ? fmt_(r[0]) : '',
      petugas: r ? r[8] : '', catatan: r ? r[7] : ''
    };
  });
  return { total: assets.length, sudah: sudah, belum: assets.length - sudah, rows: rows };
}
