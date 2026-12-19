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
    } else {
      // tambahkan judul kolom yang belum ada di ujung kanan (urutan kolom lain dibiarkan)
      const ada = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(h => String(h).trim());
      const kurang = head.filter(h => ada.indexOf(h) < 0);
      if (kurang.length) sh.getRange(1, ada.length + 1, 1, kurang.length).setValues([kurang])
        .setFontWeight('bold').setBackground('#1e3a8a').setFontColor('#ffffff');
    }
  });
}

/* Posisi kolom berdasarkan NAMA JUDUL, jadi kolom boleh dipindah-pindah di Sheet. */
function kolom_(sh) {
  const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const m = {};
  head.forEach((h, i) => { const k = String(h).trim(); if (k && !(k in m)) m[k] = i; });
  return m;
}

/* Baca sheet Transaksi sebagai objek {judul: nilai}, plus nomor barisnya. */
function trxRows_() {
  const sh = sheet_(SHEET_TRX), m = kolom_(sh), last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, sh.getLastColumn()).getValues().map((r, i) => {
    const o = { _row: i + 2 };
    HEAD_TRX.forEach(h => o[h] = h in m ? r[m[h]] : '');
    return o;
  });
}

/* Isi Komisi Tim / Bayar WetBrush / Margin untuk penjualan yang kolomnya masih kosong.
 * Dipanggil otomatis setiap kali web memuat data (termasuk baris yang diketik langsung di Sheet). */
function isiKomisiKosong() {
  const sh = sheet_(SHEET_TRX), m = kolom_(sh);
  trxRows_().forEach(o => {
    if (o['Jenis'] !== 'OUT' || o['Komisi Tim'] !== '') return;
    const k = bagi_(Number(o['Total']) || 0);
    sh.getRange(o._row, m['Komisi Tim'] + 1).setValue(k.komisiTim);
    sh.getRange(o._row, m['Bayar WetBrush'] + 1).setValue(k.bayarWB);
    sh.getRange(o._row, m['Margin Perusahaan'] + 1).setValue(k.margin);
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
  try { isiKomisiKosong(); } catch (e) { console.log('isiKomisiKosong: ' + e); }
  const barang = rows_(SHEET_BARANG).filter(r => r[0] !== '').map(r => ({
    kode: String(r[0]), nama: r[1], satuan: r[2], harga: Number(r[3]) || 0, stokAwal: Number(r[4]) || 0,
    foto: String(r[5] || ''), masuk: 0, keluar: 0, stok: 0
  }));
  const map = {};
  barang.forEach(b => map[b.kode] = b);

  const tz = Session.getScriptTimeZone();
  const trx = trxRows_().filter(o => o['ID'] !== '').map(o => {
    const tgl = o['Tanggal'];
    const t = {
      id: String(o['ID']),
      tanggal: tgl instanceof Date ? Utilities.formatDate(tgl, tz, 'yyyy-MM-dd') : String(tgl),
      jenis: o['Jenis'], kode: String(o['Kode']), nama: o['Nama'], jumlah: Number(o['Jumlah']) || 0,
      harga: Number(o['Harga']) || 0, total: Number(o['Total']) || 0, pihak: o['Client/Supplier'],
      ket: o['Keterangan'], tim: String(o['Tim Penjual'] || '').trim()
    };
    if (t.jenis === 'OUT') {
      if (o['Komisi Tim'] === '') Object.assign(t, bagi_(t.total)); // belum terisi: hitung
      else Object.assign(t, { komisiTim: Number(o['Komisi Tim']) || 0, bayarWB: Number(o['Bayar WetBrush']) || 0,
        margin: Number(o['Margin Perusahaan']) || 0 });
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
    if (trxRows_().some(o => String(o['Kode']) === String(kode)))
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
    const nilai = {
      'ID': id, 'Tanggal': tanggal, 'Jenis': jenis, 'Kode': "'" + b.kode, 'Nama': b.nama, 'Jumlah': jumlah,
      'Harga': harga, 'Total': total, 'Client/Supplier': String(t.pihak || '').trim(), 'Keterangan': t.ket || '',
      'Tim Penjual': jenis === 'OUT' ? String(t.tim).trim() : '',
      'Komisi Tim': k.komisiTim, 'Bayar WetBrush': k.bayarWB, 'Margin Perusahaan': k.margin
    };
    const sh = sheet_(SHEET_TRX), m = kolom_(sh);
    const row = new Array(sh.getLastColumn()).fill('');
    Object.keys(nilai).forEach(h => { if (h in m) row[m[h]] = nilai[h]; });
    sh.appendRow(row);
    return getData();
  } finally { lock.releaseLock(); }
}

function deleteTransaksi(id) {
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const o = trxRows_().find(x => String(x['ID']) === String(id));
    if (o) sheet_(SHEET_TRX).deleteRow(o._row);
    return getData();
  } finally { lock.releaseLock(); }
}
