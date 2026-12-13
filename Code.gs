// Yelena Home Farm - Tahap 2. Isi CLIENT_ID, lalu jalankan fungsi "setup" sekali.
const CLIENT_ID = '643686984952-8kfmi4lgjl3r33nkc72lr5n9b6dadgod.apps.googleusercontent.com';

const TABS = {
  JenisUnggas: 'nama,lama_tetas,stop_balik,aktif',
  Batch: 'kode,id_jenis,tanggal,asal,jumlah_awal,kandang',
  Ekor: 'kode,id_batch,id_jenis,kelamin,tanggal_lahir,status,id_induk',
  Kejadian: 'tanggal,id_batch,id_ekor,tipe,jumlah,catatan',
  ProduksiTelur: 'tanggal,id_batch,id_ekor,jumlah,tujuan,rusak',
  Penetasan: 'id_jenis,metode,tanggal_masuk,jumlah,perkiraan_tetas,menetas,infertil,gagal',
  Barang: 'nama,kategori,satuan,stok_minimum,aktif',
  MutasiStok: 'tanggal,id_barang,arah,jumlah,sumber',
  Transaksi: 'tanggal,tipe,id_kontak,total,status_bayar,status_pesanan',
  RincianTransaksi: 'id_transaksi,id_item,jumlah,harga',
  Pembayaran: 'tanggal,id_transaksi,nominal,metode',
  Kontak: 'nama,tipe,nomor_hp,alamat,link_maps,aktif',
  Media: 'link_drive,jenis,terkait',
  LogAktivitas: 'waktu,pengguna,aksi,sebelum,sesudah',
  Pengguna: 'nama,email,id_role,aktif',
  Role: 'nama,aktif',
  HakAkses: 'id_role,menu,lihat,tambah,ubah,hapus'
};

function setup() {
  const ss = SpreadsheetApp.getActive();
  Object.keys(TABS).forEach(function (name) {
    const sh = ss.getSheetByName(name) || ss.insertSheet(name);
    if (sh.getLastRow() > 0) return; // data lama tidak ditimpa
    const head = ['id', 'dibuat'].concat(TABS[name].split(','));
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange('1:1').protect().setWarningOnly(true);
  });
  const now = new Date();
  seed('JenisUnggas', ['Ayam Kampung', 'Ayam KUB', 'Ayam Batik', 'Ayam BP3', 'Ayam Kuntara4', 'Kalkun', 'Bebek', 'Angsa']
    .map(function (n, i) {
      const hari = n.indexOf('Ayam') === 0 ? 21 : n === 'Angsa' ? 30 : 28;
      return ['J' + (i + 1), now, n, hari, hari - 3, true];
    }));
  seed('Role', [['R1', now, 'Owner', true]]);
  seed('Pengguna', [['U1', now, 'Owner', Session.getEffectiveUser().getEmail(), 'R1', true]]);
  seed('HakAkses', [['H1', now, 'R1', 'semua', true, true, true, true]]);
}

function seed(name, rows) {
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (sh.getLastRow() === 1) sh.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
}

function read(name) {
  const v = SpreadsheetApp.getActive().getSheetByName(name).getDataRange().getValues();
  const head = v.shift();
  return v.filter(function (r) { return r[0] !== ''; }).map(function (r) {
    const o = {};
    head.forEach(function (h, i) {
      o[h] = r[i] instanceof Date ? Utilities.formatDate(r[i], SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'yyyy-MM-dd') : r[i];
    });
    return o;
  });
}

function isOn(v) { return String(v).toUpperCase() === 'TRUE'; }

function login(token) {
  const res = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(token), { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw new Error('Sesi habis, silakan masuk lagi.');
  const t = JSON.parse(res.getContentText());
  if (t.aud !== CLIENT_ID || String(t.email_verified) !== 'true') throw new Error('Login tidak sah.');
  const user = read('Pengguna').find(function (u) {
    return String(u.email).toLowerCase() === t.email.toLowerCase() && isOn(u.aktif);
  });
  if (!user) throw new Error('Akun ' + t.email + ' belum terdaftar.');
  return user;
}

const HILANG = ['mati', 'sembelih', 'jual'];

function doPost(e) {
  let out;
  const lock = LockService.getScriptLock();
  try {
    const body = JSON.parse(e.postData.contents);
    const user = login(body.token);
    if (body.aksi) {
      lock.waitLock(20000);
      const fn = { batch: addBatch, ekor: addEkor, kejadian: addKejadian, telur: addTelur, tetas: addTetas, hasil: addHasil }[body.aksi];
      if (!fn) throw new Error('Aksi tidak dikenal.');
      fn(body.d);
      add('LogAktivitas', { waktu: new Date(), pengguna: user.email, aksi: body.aksi, sesudah: JSON.stringify(body.d) });
    }
    out = { ok: true, nama: user.nama };
    ['JenisUnggas', 'Batch', 'Ekor', 'Kejadian', 'ProduksiTelur', 'Penetasan'].forEach(function (t) { out[t] = read(t); });
    out.Batch.forEach(function (b) { b.sisa = sisa(b, out.Ekor, out.Kejadian); });
  } catch (err) {
    out = { ok: false, error: err.message };
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

// Teks yang diawali = + - @ tidak boleh dianggap rumus
function aman(v) { return typeof v === 'string' && /^[=+\-@]/.test(v) ? "'" + v : v; }

function add(tab, obj) {
  const sh = SpreadsheetApp.getActive().getSheetByName(tab);
  const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  obj.id = 'x' + Utilities.getUuid().slice(0, 8);
  obj.dibuat = new Date();
  sh.appendRow(head.map(function (h) { return obj[h] === undefined ? '' : aman(obj[h]); }));
  return obj.id;
}

function update(tab, id, obj) {
  const sh = SpreadsheetApp.getActive().getSheetByName(tab);
  const v = sh.getDataRange().getValues();
  const row = v.findIndex(function (r) { return r[0] === id; });
  if (row < 1) throw new Error('Data tidak ditemukan.');
  Object.keys(obj).forEach(function (k) { sh.getRange(row + 1, v[0].indexOf(k) + 1).setValue(aman(obj[k])); });
}

function cari(tab, id) {
  const o = read(tab).find(function (r) { return r.id === id; });
  if (!o) throw new Error('Pilihan belum diisi atau tidak ditemukan.');
  return o;
}

function angka(v, min) {
  const n = Number(v);
  if (v === '' || v === undefined || !Number.isInteger(n) || n < min) throw new Error('Jumlah harus angka bulat, minimal ' + min + '.');
  return n;
}

function tanggal(v) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(v)) throw new Error('Tanggal belum diisi.');
  return v;
}

function sisa(b, ekor, kejadian) {
  let n = Number(b.jumlah_awal) || 0;
  n -= ekor.filter(function (x) { return x.id_batch === b.id; }).length;
  kejadian.forEach(function (k) {
    if (k.id_batch === b.id && !k.id_ekor && HILANG.indexOf(k.tipe) >= 0) n -= Number(k.jumlah) || 0;
  });
  return n;
}

function sisaBatch(b) { return sisa(b, read('Ekor'), read('Kejadian')); }

function kode(tab, jenis, huruf) {
  const awal = jenis.nama.indexOf('Ayam') === 0 ? 'AYM' : jenis.nama.slice(0, 3).toUpperCase();
  return awal + '-' + huruf + ('00' + (read(tab).length + 1)).slice(-3);
}

function addBatch(d) {
  const j = cari('JenisUnggas', d.id_jenis);
  return add('Batch', { kode: kode('Batch', j, 'B'), id_jenis: j.id, tanggal: tanggal(d.tanggal), asal: d.asal, jumlah_awal: angka(d.jumlah, 1), kandang: d.kandang });
}

function addEkor(d) {
  let j;
  if (d.id_batch) {
    const b = cari('Batch', d.id_batch);
    if (sisaBatch(b) < 1) throw new Error('Batch ini sudah habis.');
    j = cari('JenisUnggas', b.id_jenis);
  } else {
    j = cari('JenisUnggas', d.id_jenis);
  }
  add('Ekor', { kode: kode('Ekor', j, 'E'), id_batch: d.id_batch, id_jenis: j.id, kelamin: d.kelamin, tanggal_lahir: d.tanggal_lahir, status: 'sehat' });
}

function addKejadian(d) {
  const bagian = String(d.target).split(':');
  const row = { tanggal: tanggal(d.tanggal), tipe: d.tipe, catatan: d.catatan, jumlah: 1 };
  if (['sakit', 'sembuh'].concat(HILANG).indexOf(d.tipe) < 0) throw new Error('Pilih jenis kejadian.');
  if (bagian[0] === 'e') {
    const x = cari('Ekor', bagian[1]);
    if (HILANG.indexOf(x.status) >= 0) throw new Error('Ekor ini sudah tidak ada.');
    row.id_ekor = x.id;
    row.id_batch = x.id_batch;
    update('Ekor', x.id, { status: d.tipe === 'sembuh' ? 'sehat' : d.tipe });
  } else {
    const b = cari('Batch', bagian[1]);
    row.id_batch = b.id;
    row.jumlah = angka(d.jumlah, 1);
    if (row.jumlah > sisaBatch(b)) throw new Error('Jumlah melebihi isi batch.');
  }
  add('Kejadian', row);
}

function addTelur(d) {
  add('ProduksiTelur', { tanggal: tanggal(d.tanggal), id_batch: d.id_batch, jumlah: angka(d.jumlah, 1), tujuan: d.tujuan, rusak: angka(d.rusak || 0, 0) });
}

function addTetas(d) {
  const j = cari('JenisUnggas', d.id_jenis);
  const t = new Date(tanggal(d.tanggal_masuk) + 'T00:00:00Z');
  t.setUTCDate(t.getUTCDate() + Number(j.lama_tetas));
  add('Penetasan', { id_jenis: j.id, metode: d.metode, tanggal_masuk: d.tanggal_masuk, jumlah: angka(d.jumlah, 1), perkiraan_tetas: t.toISOString().slice(0, 10) });
}

function addHasil(d) {
  const p = cari('Penetasan', d.id);
  if (p.menetas !== '') throw new Error('Hasil sudah pernah diisi.');
  const hasil = { menetas: angka(d.menetas, 0), infertil: angka(d.infertil, 0), gagal: angka(d.gagal, 0) };
  if (hasil.menetas + hasil.infertil + hasil.gagal > p.jumlah) throw new Error('Total hasil melebihi jumlah telur.');
  const tgl = tanggal(d.tanggal);
  update('Penetasan', p.id, hasil);
  if (hasil.menetas > 0) addBatch({ id_jenis: p.id_jenis, tanggal: tgl, asal: 'Tetas ' + p.metode, jumlah: hasil.menetas });
}
