/**
 * APLIKASI PENJUALAN BARANG - Backend Google Sheet (Google Apps Script)
 *
 * Sheet yang dipakai (dibuat otomatis jika belum ada):
 *  - Barang    : Kode | Nama | Satuan | Harga | Stok Awal | Foto (gambar kecil, disimpan sebagai teks base64)
 *  - Transaksi : ID | Tanggal | Jenis (IN/OUT) | Kode | Nama | Jumlah | Harga | Total | Client/Supplier | Keterangan
 *                | Tim Penjual | Komisi Tim | Bayar WetBrush | Margin Perusahaan   (khusus OUT)
 *
 * Pembagian setiap penjualan (OUT) dari Total:
 *   Komisi Tim 5%  |  Pembayaran ke WetBrush 75%  |  Margin Perusahaan 20%
 * Nilainya disimpan per transaksi, jadi jika persentase diubah, transaksi lama tidak ikut berubah.
 *
 * Stok akhir = Stok Awal + total IN - total OUT (dihitung otomatis).
 */

const SHEET_BARANG = 'Barang';
const SHEET_TRX = 'Transaksi';
const HEAD_BARANG = ['Kode', 'Nama', 'Satuan', 'Harga', 'Stok Awal', 'Foto'];
const MAX_FOTO = 49000; // batas 1 sel Google Sheet = 50.000 karakter
const HEAD_TRX = ['ID', 'Tanggal', 'Jenis', 'Kode', 'Nama', 'Jumlah', 'Harga', 'Total', 'Client/Supplier', 'Keterangan',
  'Tim Penjual', 'Komisi Tim', 'Bayar WetBrush', 'Margin Perusahaan'];

// Persentase pembagian penjualan (total harus 100)
const PERSEN = { tim: 5, wetbrush: 75, perusahaan: 20 };

function bagi_(total) {
  const komisiTim = Math.round(total * PERSEN.tim / 100);
  const bayarWB = Math.round(total * PERSEN.wetbrush / 100);
  return { komisiTim, bayarWB, margin: total - komisiTim - bayarWB }; // sisa = margin, agar jumlahnya pas
}

/* ---------- Web App ---------- */
// Dibuka langsung di Apps Script: tampilkan Index.html (jika ada).
// Jika frontend di-hosting di Vercel, file Index tidak wajib ada.
function doGet() {
  setup_();
  try {
    return HtmlService.createHtmlOutputFromFile('Index')
      .setTitle('Aplikasi Penjualan Barang')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  } catch (e) {
    return json_({ ok: true, pesan: 'API Penjualan Barang aktif. Buka aplikasi lewat alamat Vercel.' });
  }
}

/* ---------- API untuk frontend di luar Google (mis. Vercel) ----------
 * Body (JSON): { "fn": "getData", "args": [...], "pin": "1234" }
 * PIN diatur di: Apps Script > Setelan Proyek > Properti skrip > PIN
 */
const API_FN = { getData, saveBarang, deleteBarang, addTransaksi, deleteTransaksi };

function doPost(e) {
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const pin = PropertiesService.getScriptProperties().getProperty('PIN');
    if (!pin) throw new Error('PIN belum diatur. Isi Properti skrip "PIN" di Setelan Proyek Apps Script.');
    if (String(req.pin || '') !== String(pin)) return json_({ ok: false, code: 'PIN', error: 'PIN salah.' });
    const fn = API_FN[req.fn];
    if (!fn) throw new Error('Perintah tidak dikenal: ' + req.fn);
    return json_({ ok: true, data: fn.apply(null, req.args || []) });
  } catch (err) {
    return json_({ ok: false, error: err.message || String(err) });
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- Setup sheet ---------- */
function setup_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  [[SHEET_BARANG, HEAD_BARANG], [SHEET_TRX, HEAD_TRX]].forEach(([name, head]) => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.appendRow(head);
      sh.getRange(1, 1, 1, head.length).setFontWeight('bold').setBackground('#1e3a8a').setFontColor('#ffffff');
      sh.setFrozenRows(1);
    } else if (sh.getRange(1, head.length).getValue() === '') {
      // sheet lama (sebelum ada kolom baru): tambahkan judul kolom yang kurang
      sh.getRange(1, 1, 1, head.length).setValues([head])
        .setFontWeight('bold').setBackground('#1e3a8a').setFontColor('#ffffff');
    }
  });
}

function sheet_(name) {
  setup_();
  return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
}

function rows_(name) {
  const sh = sheet_(name);
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, sh.getLastColumn()).getValues();
}

/* ---------- Ambil semua data ---------- */
function getData() {
  const barang = rows_(SHEET_BARANG).filter(r => r[0] !== '').map(r => ({
    kode: String(r[0]), nama: r[1], satuan: r[2], harga: Number(r[3]) || 0, stokAwal: Number(r[4]) || 0,
    foto: String(r[5] || ''), masuk: 0, keluar: 0, stok: 0
  }));
  const map = {};
  barang.forEach(b => map[b.kode] = b);

  const tz = Session.getScriptTimeZone();
  const trx = rows_(SHEET_TRX).filter(r => r[0] !== '').map(r => {
    const t = {
      id: String(r[0]),
      tanggal: r[1] instanceof Date ? Utilities.formatDate(r[1], tz, 'yyyy-MM-dd') : String(r[1]),
      jenis: r[2], kode: String(r[3]), nama: r[4], jumlah: Number(r[5]) || 0,
      harga: Number(r[6]) || 0, total: Number(r[7]) || 0, pihak: r[8], ket: r[9], tim: String(r[10] || '')
    };
    if (t.jenis === 'OUT') {
      if (r[11] === '' || r[11] === undefined) Object.assign(t, bagi_(t.total)); // transaksi lama
      else Object.assign(t, { komisiTim: Number(r[11]) || 0, bayarWB: Number(r[12]) || 0, margin: Number(r[13]) || 0 });
    }
    const b = map[t.kode];
    if (b) { if (t.jenis === 'IN') b.masuk += t.jumlah; else b.keluar += t.jumlah; }
    return t;
  });
  barang.forEach(b => b.stok = b.stokAwal + b.masuk - b.keluar);
  trx.reverse(); // terbaru di atas
  return { barang, trx, persen: PERSEN };
}

/* ---------- Barang ---------- */
function saveBarang(b) {
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const kode = String(b.kode || '').trim();
    if (!kode || !b.nama) throw new Error('Kode dan Nama barang wajib diisi.');
    const sh = sheet_(SHEET_BARANG);
    const data = rows_(SHEET_BARANG);
    const foto = String(b.foto || '');
    if (foto && !/^data:image\//.test(foto)) throw new Error('Format foto tidak valid.');
    if (foto.length > MAX_FOTO) throw new Error('Ukuran foto terlalu besar, coba foto lain.');
    const row = [kode, b.nama, b.satuan || 'pcs', Number(b.harga) || 0, Number(b.stokAwal) || 0, foto];
    const idx = data.findIndex(r => String(r[0]) === kode);
    if (idx >= 0) {
      if (!b.edit) throw new Error('Kode barang "' + kode + '" sudah ada.');
      sh.getRange(idx + 2, 1, 1, row.length).setValues([row]);
    } else {
      const r = sh.getLastRow() + 1;
      sh.getRange(r, 1).setNumberFormat('@'); // kode disimpan sebagai teks (mis. 001)
      sh.getRange(r, 1, 1, row.length).setValues([row]);
    }
    return getData();
  } finally { lock.releaseLock(); }
}

function deleteBarang(kode) {
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    if (rows_(SHEET_TRX).some(r => String(r[3]) === String(kode)))
      throw new Error('Barang sudah punya transaksi, hapus transaksinya dulu.');
    const data = rows_(SHEET_BARANG);
    const idx = data.findIndex(r => String(r[0]) === String(kode));
    if (idx >= 0) sheet_(SHEET_BARANG).deleteRow(idx + 2);
    return getData();
  } finally { lock.releaseLock(); }
}

/* ---------- Transaksi IN / OUT ---------- */
function addTransaksi(t) {
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const jenis = t.jenis === 'IN' ? 'IN' : 'OUT';
    const jumlah = Number(t.jumlah);
    if (!t.kode) throw new Error('Pilih barang.');
    if (!(jumlah > 0)) throw new Error('Jumlah harus lebih dari 0.');
    if (jenis === 'OUT' && !String(t.pihak || '').trim()) throw new Error('Nama client wajib diisi.');
    if (jenis === 'OUT' && !String(t.tim || '').trim()) throw new Error('Nama tim penjual wajib diisi.');

    const data = getData();
    const b = data.barang.find(x => x.kode === String(t.kode));
    if (!b) throw new Error('Barang tidak ditemukan.');
    if (jenis === 'OUT' && jumlah > b.stok)
      throw new Error('Stok tidak cukup. Sisa stok ' + b.nama + ': ' + b.stok);

    const harga = Number(t.harga) || (jenis === 'OUT' ? b.harga : 0);
    const id = (jenis === 'IN' ? 'IN-' : 'OUT-') + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMddHHmmssSSS');
    const tanggal = t.tanggal ? new Date(t.tanggal + 'T00:00:00') : new Date();
    const total = jumlah * harga;
    const k = jenis === 'OUT' ? bagi_(total) : { komisiTim: '', bayarWB: '', margin: '' };
    sheet_(SHEET_TRX).appendRow([id, tanggal, jenis, "'" + b.kode, b.nama, jumlah, harga, total,
      String(t.pihak || '').trim(), t.ket || '',
      jenis === 'OUT' ? String(t.tim).trim() : '', k.komisiTim, k.bayarWB, k.margin]);
    return getData();
  } finally { lock.releaseLock(); }
}

function deleteTransaksi(id) {
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const data = rows_(SHEET_TRX);
    const idx = data.findIndex(r => String(r[0]) === String(id));
    if (idx >= 0) sheet_(SHEET_TRX).deleteRow(idx + 2);
    return getData();
  } finally { lock.releaseLock(); }
}
