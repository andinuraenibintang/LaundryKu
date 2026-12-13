// ============================================================
//  LaundryKu - Server (Google Apps Script)
//  Peran: middleware antara Web (client) dan Google Spreadsheet
// ============================================================

// ---------- KONFIGURASI ----------
const ENTITAS = {
  pelanggan: {
    sheet: 'Pelanggan', prefix: 'P', pad: 3,
    headers: ['ID', 'Nama', 'NoWA', 'Alamat'],
    teks: ['ID', 'NoWA']
  },
  layanan: {
    sheet: 'Layanan', prefix: 'L', pad: 2,
    headers: ['ID', 'Nama', 'Harga', 'Satuan', 'EstimasiHari'],
    teks: ['ID']
  },
  transaksi: {
    sheet: 'Transaksi', prefix: '', pad: 0,
    headers: ['Kode', 'Tanggal', 'ID_Pelanggan', 'Layanan', 'Berat', 'Total', 'Status', 'Estimasi'],
    teks: ['Kode', 'Tanggal', 'ID_Pelanggan', 'Estimasi']
  }
};

const STATUS_VALID = ['Diterima', 'Diproses', 'Selesai', 'Diambil'];
const NAMA_USAHA = 'LaundryKu';

function cfg_() {
  const p = PropertiesService.getScriptProperties();
  return { ssId: p.getProperty('SPREADSHEET_ID'), pin: p.getProperty('ADMIN_PIN') };
}

// ---------- PINTU MASUK (ROUTER) ----------
// GET: hanya untuk cek status publik (tanpa PIN)
function doGet(e) {
  try {
    const p = (e && e.parameter) || {};
    if (p.action === 'status') return balas_({ status: 'ok', data: cekStatus_(p.kode) });
    return balas_({ status: 'ok', data: 'Server ' + NAMA_USAHA + ' aktif' });
  } catch (err) {
    return balas_({ status: 'error', message: err.message });
  }
}

// POST: semua aksi admin (wajib PIN), kecuali cek status
function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents);

    if (req.action === 'status') return balas_({ status: 'ok', data: cekStatus_(req.kode) });

    if (!req.pin || req.pin !== cfg_().pin) throw new Error('PIN salah');

    let data;
    switch (req.action) {
      case 'login':        data = 'PIN benar'; break;
      case 'list':         data = daftar_(req.entitas); break;
      case 'create':       data = buat_(req.entitas, req.data || {}); break;
      case 'update':       data = ubah_(req.entitas, req.id, req.data || {}); break;
      case 'delete':       data = hapus_(req.entitas, req.id); break;
      case 'updateStatus': data = ubahStatus_(req.kode, req.statusBaru); break;
      case 'waLink':       data = linkWA_(req.kode); break;
      default: throw new Error('Aksi tidak dikenal: ' + req.action);
    }
    return balas_({ status: 'ok', data: data });
  } catch (err) {
    return balas_({ status: 'error', message: err.message });
  }
}

function balas_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// ---------- AKSES SPREADSHEET ----------
function sheet_(entitas) {
  const def = ENTITAS[entitas];
  if (!def) throw new Error('Entitas tidak dikenal: ' + entitas);
  const sh = SpreadsheetApp.openById(cfg_().ssId).getSheetByName(def.sheet);
  if (!sh) throw new Error('Sheet "' + def.sheet + '" tidak ditemukan');
  return sh;
}

function ke_teks_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return v;
}

// Baca semua baris menjadi array objek
function daftar_(entitas) {
  const def = ENTITAS[entitas];
  const nilai = sheet_(entitas).getDataRange().getValues();
  const hasil = [];
  for (let i = 1; i < nilai.length; i++) {
    if (nilai[i][0] === '' || nilai[i][0] === null) continue;
    const obj = {};
    def.headers.forEach(function (h, c) {
      const v = ke_teks_(nilai[i][c]);
      obj[h] = (def.teks.indexOf(h) >= 0) ? String(v) : v;
    });
    hasil.push(obj);
  }
  return hasil;
}

function cari_(entitas, id) {
  const hasil = daftar_(entitas).filter(function (r) { return String(r[ENTITAS[entitas].headers[0]]) === String(id); });
  return hasil.length ? hasil[0] : null;
}

// Tulis satu baris (kolom teks diformat '@' agar angka/tanggal tidak berubah)
function tulisBaris_(entitas, nomorBaris, obj) {
  const def = ENTITAS[entitas];
  const sh = sheet_(entitas);
  const rng = sh.getRange(nomorBaris, 1, 1, def.headers.length);
  const fmt = [def.headers.map(function (h) { return def.teks.indexOf(h) >= 0 ? '@' : 'General'; })];
  rng.setNumberFormats(fmt);
  rng.setValues([def.headers.map(function (h) { return obj[h] === undefined ? '' : obj[h]; })]);
}

function nomorBaris_(entitas, id) {
  const nilai = sheet_(entitas).getDataRange().getValues();
  for (let i = 1; i < nilai.length; i++) {
    if (String(nilai[i][0]) === String(id)) return i + 1;
  }
  return -1;
}

function barisBaru_(entitas) {
  return sheet_(entitas).getLastRow() + 1;
}

// ---------- VALIDASI ----------
function rapikanNoWA_(s) {
  let n = String(s || '').replace(/\D/g, '');
  if (n.indexOf('0') === 0) n = '62' + n.substring(1);
  if (n.indexOf('62') !== 0 || n.length < 10 || n.length > 15) {
    throw new Error('Nomor WhatsApp tidak valid (contoh: 081234567890)');
  }
  return n;
}

function validasi_(entitas, d) {
  if (entitas === 'pelanggan') {
    if (!String(d.Nama || '').trim()) throw new Error('Nama pelanggan wajib diisi');
    d.Nama = String(d.Nama).trim();
    d.NoWA = rapikanNoWA_(d.NoWA);
  }
  if (entitas === 'layanan') {
    if (!String(d.Nama || '').trim()) throw new Error('Nama layanan wajib diisi');
    if (!(Number(d.Harga) > 0)) throw new Error('Harga harus lebih dari 0');
    d.Harga = Number(d.Harga);
    d.EstimasiHari = Number(d.EstimasiHari) >= 0 ? Number(d.EstimasiHari) : 1;
    d.Satuan = d.Satuan || 'kg';
  }
}

function idBerikut_(entitas) {
  const def = ENTITAS[entitas];
  let maks = 0;
  daftar_(entitas).forEach(function (r) {
    const angka = parseInt(String(r.ID).replace(/\D/g, ''), 10);
    if (angka > maks) maks = angka;
  });
  return def.prefix + String(maks + 1).padStart(def.pad, '0');
}

// ---------- CRUD ----------
function buat_(entitas, d) {
  const kunci = LockService.getScriptLock();
  kunci.waitLock(15000);
  try {
    if (entitas === 'transaksi') return buatTransaksi_(d);
    validasi_(entitas, d);
    d.ID = idBerikut_(entitas);
    tulisBaris_(entitas, barisBaru_(entitas), d);
    return d;
  } finally {
    kunci.releaseLock();
  }
}

function ubah_(entitas, id, d) {
  const kunci = LockService.getScriptLock();
  kunci.waitLock(15000);
  try {
    const def = ENTITAS[entitas];
    const lama = cari_(entitas, id);
    if (!lama) throw new Error('Data tidak ditemukan');
    const baru = Object.assign({}, lama, d);
    baru[def.headers[0]] = lama[def.headers[0]];   // kunci tidak boleh berubah

    if (entitas === 'transaksi') {
      if (!cari_('pelanggan', baru.ID_Pelanggan)) throw new Error('Pelanggan tidak ditemukan');
      const lay = daftar_('layanan').filter(function (l) { return l.Nama === baru.Layanan; })[0];
      if (!lay) throw new Error('Layanan tidak ditemukan');
      if (!(Number(baru.Berat) > 0)) throw new Error('Berat harus lebih dari 0');
      baru.Berat = Number(baru.Berat);
      baru.Total = Math.round(baru.Berat * Number(lay.Harga));
      if (STATUS_VALID.indexOf(baru.Status) < 0) throw new Error('Status tidak valid');
    } else {
      validasi_(entitas, baru);
    }
    tulisBaris_(entitas, nomorBaris_(entitas, id), baru);
    return baru;
  } finally {
    kunci.releaseLock();
  }
}

function hapus_(entitas, id) {
  const kunci = LockService.getScriptLock();
  kunci.waitLock(15000);
  try {
    const nama = (cari_(entitas, id) || {}).Nama;
    if (entitas === 'pelanggan' && daftar_('transaksi').some(function (t) { return t.ID_Pelanggan === String(id); })) {
      throw new Error('Pelanggan masih punya transaksi, tidak bisa dihapus');
    }
    if (entitas === 'layanan' && daftar_('transaksi').some(function (t) { return t.Layanan === nama; })) {
      throw new Error('Layanan masih dipakai transaksi, tidak bisa dihapus');
    }
    const baris = nomorBaris_(entitas, id);
    if (baris < 0) throw new Error('Data tidak ditemukan');
    sheet_(entitas).deleteRow(baris);
    return 'Data dihapus';
  } finally {
    kunci.releaseLock();
  }
}

// ---------- TRANSAKSI ----------
function buatTransaksi_(d) {
  const pel = cari_('pelanggan', d.ID_Pelanggan);
  if (!pel) throw new Error('Pelanggan tidak ditemukan');
  const lay = daftar_('layanan').filter(function (l) { return l.ID === d.LayananID; })[0];
  if (!lay) throw new Error('Layanan tidak ditemukan');
  const berat = Number(d.Berat);
  if (!(berat > 0)) throw new Error('Berat harus lebih dari 0');

  const tz = Session.getScriptTimeZone();
  const sekarang = new Date();
  const tgl = Utilities.formatDate(sekarang, tz, 'yyyy-MM-dd');
  const est = Utilities.formatDate(new Date(sekarang.getTime() + Number(lay.EstimasiHari) * 86400000), tz, 'yyyy-MM-dd');

  // Kode: LD + yyMMdd + nomor urut hari itu, misal LD261118-001
  const awalan = 'LD' + Utilities.formatDate(sekarang, tz, 'yyMMdd');
  const urut = daftar_('transaksi').filter(function (t) { return t.Kode.indexOf(awalan) === 0; }).length + 1;
  const kode = awalan + '-' + String(urut).padStart(3, '0');

  const baris = {
    Kode: kode, Tanggal: tgl, ID_Pelanggan: pel.ID, Layanan: lay.Nama,
    Berat: berat, Total: Math.round(berat * Number(lay.Harga)),
    Status: 'Diterima', Estimasi: est
  };
  tulisBaris_('transaksi', barisBaru_('transaksi'), baris);
  return baris;
}

function ubahStatus_(kode, statusBaru) {
  if (STATUS_VALID.indexOf(statusBaru) < 0) throw new Error('Status tidak valid');
  const kunci = LockService.getScriptLock();
  kunci.waitLock(15000);
  try {
    const t = cari_('transaksi', kode);
    if (!t) throw new Error('Transaksi tidak ditemukan');
    t.Status = statusBaru;
    tulisBaris_('transaksi', nomorBaris_('transaksi', kode), t);
  } finally {
    kunci.releaseLock();
  }
  return linkWA_(kode);   // kembalikan link WhatsApp untuk status terbaru
}

// ---------- INTEGRASI WHATSAPP (wa.me) ----------
function rp_(n) {
  return 'Rp' + Number(n).toString().replace(/\B(?=(\d{3})+(?!\d))/g, '.');
}

function pesan_(t, pel) {
  const rincian = t.Layanan + ' ' + t.Berat + ' kg';
  const awal = 'Halo ' + pel.Nama + ', ';
  const kodeInfo = '\n\nKode pesanan: ' + t.Kode;
  const ttd = '\n\nTerima kasih,\n' + NAMA_USAHA;
  switch (t.Status) {
    case 'Diterima':
      return awal + 'cucian Anda (' + rincian + ') sudah kami terima.\nTotal: ' + rp_(t.Total) +
             '\nEstimasi selesai: ' + t.Estimasi + kodeInfo + ttd;
    case 'Diproses':
      return awal + 'cucian Anda (' + rincian + ') sedang kami proses.\nEstimasi selesai: ' + t.Estimasi + kodeInfo + ttd;
    case 'Selesai':
      return awal + 'cucian Anda (' + rincian + ') sudah selesai dan siap diambil.\nTotal: ' + rp_(t.Total) + kodeInfo + ttd;
    default:
      return awal + 'cucian Anda (' + rincian + ') sudah diambil. Terima kasih telah memakai layanan kami.' + kodeInfo + ttd;
  }
}

function linkWA_(kode) {
  const t = cari_('transaksi', kode);
  if (!t) throw new Error('Transaksi tidak ditemukan');
  const pel = cari_('pelanggan', t.ID_Pelanggan);
  if (!pel) throw new Error('Pelanggan tidak ditemukan');
  const pesan = pesan_(t, pel);
  return {
    kode: t.Kode, status: t.Status, nomor: pel.NoWA, pesan: pesan,
    link: 'https://wa.me/' + pel.NoWA + '?text=' + encodeURIComponent(pesan)
  };
}

// ---------- CEK STATUS PUBLIK (tanpa data pribadi) ----------
function cekStatus_(kode) {
  if (!kode) throw new Error('Kode pesanan wajib diisi');
  const t = cari_('transaksi', String(kode).trim().toUpperCase());
  if (!t) throw new Error('Kode pesanan tidak ditemukan');
  const pel = cari_('pelanggan', t.ID_Pelanggan) || { Nama: '-' };
  return {
    Kode: t.Kode, Nama: String(pel.Nama).split(' ')[0], Layanan: t.Layanan,
    Berat: t.Berat, Total: t.Total, Status: t.Status, Tanggal: t.Tanggal, Estimasi: t.Estimasi
  };
}

// ---------- TES MANUAL (jalankan dari editor) ----------
function tesDaftar() {
  Logger.log('Pelanggan: ' + JSON.stringify(daftar_('pelanggan')));
  Logger.log('Layanan: ' + JSON.stringify(daftar_('layanan')));
}

function tesTransaksi() {
  const pel = daftar_('pelanggan')[0];
  const lay = daftar_('layanan')[0];
  const t = buat_('transaksi', { ID_Pelanggan: pel.ID, LayananID: lay.ID, Berat: 3 });
  Logger.log('Transaksi dibuat: ' + JSON.stringify(t));
  Logger.log('Link WA: ' + linkWA_(t.Kode).link);
}