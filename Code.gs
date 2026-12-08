/**
 * Tabungan Qurban - DKM Masjid Baitussa'adah
 * Dibuat oleh Azam
 *
 * Backend Google Apps Script. Database: Google Sheet yang terhubung dengan script ini.
 * Sheet dibuat otomatis: Periode, Peserta, Setoran, Pengaturan.
 *   Periode    : id, nama (mis. 1448 H), idulAdha (yyyy-MM-dd), target, dibuat
 *   Peserta    : id, nama, dibuat, periodeId
 *   Setoran    : id, pesertaId, tanggal (yyyy-MM-dd), jumlah, catatan, dibuat
 *   AtasNama   : id, periodeId, anggota, atasNama, jenis (Qurban | Akikah), dibuat
 *   Pengaturan : kunci, nilai  (masjid)
 * Tidak memakai login: siapa pun yang memegang link web app bisa mencatat.
 */

const SHEETS = {
  Periode: ['id', 'nama', 'idulAdha', 'target', 'dibuat'],
  Peserta: ['id', 'nama', 'dibuat', 'periodeId'],
  Setoran: ['id', 'pesertaId', 'tanggal', 'jumlah', 'catatan', 'dibuat'],
  Pengaturan: ['kunci', 'nilai'],
  // Daftar orang yang berqurban / akikah (atas nama siapa hewannya) per periode
  AtasNama: ['id', 'periodeId', 'anggota', 'atasNama', 'jenis', 'dibuat']
};
const AWAL = { masjid: "Masjid Baitussa'adah", target: 700000, idulAdha: '2027-05-16', tahun: '1448 H', pin: '1448' };


function doPost(e) {
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const fn = String(req.fn || '');
    const args = Array.isArray(req.args) ? req.args : [];
    const ALLOWED = {
      ambilSemua: ambilSemua, cekPin: cekPin, kirimKodeReset: kirimKodeReset, resetPinDenganKode: resetPinDenganKode,
      tambahPeriode: tambahPeriode, ubahPeriode: ubahPeriode, hapusPeriode: hapusPeriode,
      tambahPeserta: tambahPeserta, ubahPeserta: ubahPeserta, hapusPeserta: hapusPeserta,
      tambahSetoran: tambahSetoran, ubahSetoran: ubahSetoran, hapusSetoran: hapusSetoran,
      tambahAtasNama: tambahAtasNama, ubahAtasNama: ubahAtasNama, hapusAtasNama: hapusAtasNama,
      simpanPengaturan: simpanPengaturan, isiDataAwal: isiDataAwal
    };
    if (!ALLOWED[fn]) throw new Error('Fungsi tidak diizinkan: ' + fn);
    const data = ALLOWED[fn].apply(null, args);
    return ContentService.createTextOutput(JSON.stringify({ ok: true, data: data }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: err && err.message ? err.message : String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Tabungan Qurban')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// ---------- Bantu sheet ----------
function sheet_(nama) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(nama);
  if (!sh) {
    sh = ss.insertSheet(nama);
    sh.appendRow(SHEETS[nama]);
    sh.setFrozenRows(1);
    if (nama === 'Setoran') sh.getRange(1, 3, sh.getMaxRows(), 1).setNumberFormat('@'); // tanggal disimpan sebagai teks
    if (nama === 'Periode') sh.getRange(1, 3, sh.getMaxRows(), 1).setNumberFormat('@');
  } else if (sh.getLastColumn() < SHEETS[nama].length) { // kolom baru dari versi lama
    const h = sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0].map(String);
    SHEETS[nama].forEach(function (k) { if (h.indexOf(k) < 0) { sh.getRange(1, h.length + 1).setValue(k); h.push(k); } });
  }
  return sh;
}
function tz_() { return SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone(); }
function tgl_(v, tampil) {
  const t = String(tampil || '').trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(t)) return t;
  if (Object.prototype.toString.call(v) === '[object Date]') return Utilities.formatDate(v, tz_(), 'yyyy-MM-dd');
  return String(v || '');
}
function baca_(nama) {
  const sh = sheet_(nama), n = sh.getLastRow();
  if (n < 2) return [];
  const r = sh.getDataRange(), v = r.getValues(), d = r.getDisplayValues(), h = v[0].map(String);
  const out = [];
  for (let i = 1; i < v.length; i++) {
    const o = {};
    h.forEach(function (k, j) { o[k] = k === 'tanggal' || k === 'idulAdha' ? tgl_(v[i][j], d[i][j]) : v[i][j]; });
    if (String(o[h[0]]) !== '') out.push(o);
  }
  return out;
}
function tulis_(nama, obj) {
  const sh = sheet_(nama), h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  sh.appendRow(h.map(function (k) { return k in obj ? obj[k] : ''; }));
}
function hapusBaris_(nama, cocok) {
  const sh = sheet_(nama), n = sh.getLastRow();
  if (n < 2) return 0;
  const v = sh.getRange(1, 1, n, sh.getLastColumn()).getValues(), h = v[0].map(String);
  let hapus = 0;
  for (let i = v.length - 1; i >= 1; i--) {
    const o = {}; h.forEach(function (k, j) { o[k] = v[i][j]; });
    if (cocok(o)) { sh.deleteRow(i + 1); hapus++; }
  }
  return hapus;
}
function kunci_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}
function sekarang_() { return Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd HH:mm'); }
function cekId_(id) { if (!/^[A-Za-z0-9_-]{4,40}$/.test(String(id))) throw new Error('ID tidak valid.'); return String(id); }
function cekNama_(nama) {
  nama = String(nama || '').trim().replace(/\s+/g, ' ');
  if (!nama) throw new Error('Nama peserta belum diisi.');
  if (nama.length > 60) throw new Error('Nama terlalu panjang.');
  return nama;
}

// ---------- Ambil semua data ----------
function pengaturan_() {
  const p = { masjid: AWAL.masjid, pin: AWAL.pin };
  baca_('Pengaturan').forEach(function (r) {
    const k = String(r.kunci != null ? r.kunci : (r.Kunci != null ? r.Kunci : '')).trim();
    const v = r.nilai != null ? r.nilai : r.Nilai;
    if (k) p[k] = v;
  });
  const propPin = PropertiesService.getScriptProperties().getProperty('admin_pin');
  if (propPin) p.pin = propPin;
  return p;
}
function cekTgl_(t) { if (!/^\d{4}-\d{2}-\d{2}$/.test(String(t))) throw new Error('Tanggal Idul Adha belum benar.'); return String(t); }
function cekTarget_(t) { t = Math.round(Number(t)); if (!(t > 0)) throw new Error('Target per peserta belum benar.'); return t; }
// Pastikan ada minimal satu periode; peserta lama (sebelum ada periode) dimasukkan ke periode pertama
function siapkanPeriode_() {
  let per = baca_('Periode');
  if (!per.length) {
    const lama = pengaturan_();
    tulis_('Periode', { id: 'PR' + Utilities.getUuid().replace(/-/g, '').slice(0, 10), nama: String(lama.tahun || AWAL.tahun),
      idulAdha: lama.idulAdha ? tgl_(lama.idulAdha, '') : AWAL.idulAdha, target: Number(lama.target) || AWAL.target, dibuat: sekarang_() });
    per = baca_('Periode');
  }
  const sh = sheet_('Peserta'), n = sh.getLastRow();
  if (n > 1) {
    const h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String), c = h.indexOf('periodeId') + 1;
    const v = sh.getRange(2, c, n - 1, 1).getValues();
    if (v.some(function (r) { return String(r[0]) === ''; }))
      sh.getRange(2, c, n - 1, 1).setValues(v.map(function (r) { return [String(r[0]) || String(per[0].id)]; }));
  }
  return per;
}
function ambilSemua() {
  const per = kunci_(siapkanPeriode_);
  return {
    pengaturan: { masjid: String(pengaturan_().masjid || AWAL.masjid) },
    periode: per.map(function (r) { return { id: String(r.id), nama: String(r.nama), idulAdha: String(r.idulAdha), target: Number(r.target) || AWAL.target }; }),
    peserta: baca_('Peserta').map(function (r) { return { id: String(r.id), nama: String(r.nama), periodeId: String(r.periodeId || '') }; }),
    setoran: baca_('Setoran').map(function (r) {
      return { id: String(r.id), pesertaId: String(r.pesertaId), tanggal: r.tanggal, jumlah: Number(r.jumlah) || 0, catatan: String(r.catatan || '') };
    }),
    atasNama: baca_('AtasNama').map(function (r) {
      return { id: String(r.id), periodeId: String(r.periodeId), anggota: String(r.anggota), atasNama: String(r.atasNama), jenis: String(r.jenis) === 'Akikah' ? 'Akikah' : 'Qurban' };
    })
  };
}

// ---------- Periode ----------
// pesertaBaru (opsional): [[id, nama], ...] untuk menyalin daftar nama dari periode lain
function tambahPeriode(id, nama, idulAdha, target, pesertaBaru) {
  id = cekId_(id); nama = String(nama || '').trim().slice(0, 30); idulAdha = cekTgl_(idulAdha); target = cekTarget_(target);
  if (!nama) throw new Error('Nama periode belum diisi.');
  return kunci_(function () {
    tulis_('Periode', { id: id, nama: nama, idulAdha: idulAdha, target: target, dibuat: sekarang_() });
    const rows = (pesertaBaru || []).map(function (x) { return [cekId_(x[0]), cekNama_(x[1])]; });
    if (rows.length) {
      const sh = sheet_('Peserta'), h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String), w = sekarang_();
      const data = rows.map(function (x) { const o = { id: x[0], nama: x[1], dibuat: w, periodeId: id }; return h.map(function (k) { return k in o ? o[k] : ''; }); });
      sh.getRange(sh.getLastRow() + 1, 1, data.length, h.length).setValues(data);
    }
    return { id: id };
  });
}
function ubahPeriode(id, nama, idulAdha, target) {
  id = cekId_(id); nama = String(nama || '').trim().slice(0, 30); idulAdha = cekTgl_(idulAdha); target = cekTarget_(target);
  if (!nama) throw new Error('Nama periode belum diisi.');
  return kunci_(function () {
    const sh = sheet_('Periode'), n = sh.getLastRow();
    const v = n > 1 ? sh.getRange(2, 1, n - 1, 1).getValues() : [];
    for (let i = 0; i < v.length; i++) if (String(v[i][0]) === id) { sh.getRange(i + 2, 2, 1, 3).setValues([[nama, idulAdha, target]]); return true; }
    throw new Error('Periode tidak ditemukan. Coba muat ulang.');
  });
}
function hapusPeriode(id) {
  id = cekId_(id);
  return kunci_(function () {
    if (baca_('Periode').length <= 1) throw new Error('Periode terakhir tidak bisa dihapus.');
    const ps = {};
    baca_('Peserta').forEach(function (p) { if (String(p.periodeId) === id) ps[String(p.id)] = true; });
    hapusBaris_('Setoran', function (o) { return ps[String(o.pesertaId)]; });
    hapusBaris_('Peserta', function (o) { return String(o.periodeId) === id; });
    hapusBaris_('AtasNama', function (o) { return String(o.periodeId) === id; });
    hapusBaris_('Periode', function (o) { return String(o.id) === id; });
    return true;
  });
}

// ---------- Peserta ----------
function tambahPeserta(id, nama, periodeId) {
  id = cekId_(id); nama = cekNama_(nama); periodeId = cekId_(periodeId);
  return kunci_(function () {
    if (!baca_('Periode').some(function (p) { return String(p.id) === periodeId; })) throw new Error('Periode tidak ditemukan.');
    if (baca_('Peserta').some(function (p) { return String(p.periodeId) === periodeId && String(p.nama).toLowerCase() === nama.toLowerCase(); }))
      throw new Error('Nama "' + nama + '" sudah ada di daftar peserta.');
    tulis_('Peserta', { id: id, nama: nama, dibuat: sekarang_(), periodeId: periodeId });
    return { id: id };
  });
}
function ubahPeserta(id, nama) {
  id = cekId_(id); nama = cekNama_(nama);
  return kunci_(function () {
    const sh = sheet_('Peserta'), n = sh.getLastRow();
    const v = n > 1 ? sh.getRange(2, 1, n - 1, 2).getValues() : [];
    for (let i = 0; i < v.length; i++) if (String(v[i][0]) === id) { sh.getRange(i + 2, 2).setValue(nama); return true; }
    throw new Error('Peserta tidak ditemukan. Coba muat ulang.');
  });
}
function hapusPeserta(id) {
  id = cekId_(id);
  return kunci_(function () {
    hapusBaris_('Setoran', function (o) { return String(o.pesertaId) === id; });
    hapusBaris_('Peserta', function (o) { return String(o.id) === id; });
    return true;
  });
}

// ---------- Setoran ----------
function tambahSetoran(id, pesertaId, tanggal, jumlah, catatan) {
  id = cekId_(id); pesertaId = cekId_(pesertaId);
  jumlah = Math.round(Number(jumlah));
  if (!(jumlah > 0)) throw new Error('Jumlah setoran belum diisi.');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(tanggal))) throw new Error('Tanggal tidak valid.');
  return kunci_(function () {
    if (!baca_('Peserta').some(function (p) { return String(p.id) === pesertaId; })) throw new Error('Peserta tidak ditemukan.');
    tulis_('Setoran', { id: id, pesertaId: pesertaId, tanggal: String(tanggal), jumlah: jumlah, catatan: String(catatan || '').slice(0, 120), dibuat: sekarang_() });
    return { id: id };
  });
}
function ubahSetoran(id, tanggal, jumlah, catatan) {
  id = cekId_(id);
  jumlah = Math.round(Number(jumlah));
  if (!(jumlah > 0)) throw new Error('Jumlah setoran belum diisi.');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(tanggal))) throw new Error('Tanggal tidak valid.');
  return kunci_(function () {
    const sh = sheet_('Setoran'), n = sh.getLastRow();
    const v = n > 1 ? sh.getRange(2, 1, n - 1, 1).getValues() : [];
    for (let i = 0; i < v.length; i++) if (String(v[i][0]) === id) {
      sh.getRange(i + 2, 3, 1, 3).setValues([[String(tanggal), jumlah, String(catatan || '').slice(0, 120)]]);
      return true;
    }
    throw new Error('Setoran tidak ditemukan. Coba muat ulang.');
  });
}
function hapusSetoran(id) {
  id = cekId_(id);
  return kunci_(function () { hapusBaris_('Setoran', function (o) { return String(o.id) === id; }); return true; });
}

// ---------- Daftar berqurban / akikah ----------
function cekAtasNama_(anggota, atasNama, jenis) {
  anggota = cekNama_(anggota); atasNama = String(atasNama || '').trim().replace(/\s+/g, ' ');
  if (!atasNama) throw new Error('Nama orang yang berqurban/akikah belum diisi.');
  if (atasNama.length > 60) throw new Error('Nama terlalu panjang.');
  return [anggota, atasNama, jenis === 'Akikah' ? 'Akikah' : 'Qurban'];
}
function tambahAtasNama(id, periodeId, anggota, atasNama, jenis) {
  id = cekId_(id); periodeId = cekId_(periodeId); const x = cekAtasNama_(anggota, atasNama, jenis);
  return kunci_(function () {
    if (!baca_('Periode').some(function (p) { return String(p.id) === periodeId; })) throw new Error('Periode tidak ditemukan.');
    tulis_('AtasNama', { id: id, periodeId: periodeId, anggota: x[0], atasNama: x[1], jenis: x[2], dibuat: sekarang_() });
    return { id: id };
  });
}
function ubahAtasNama(id, anggota, atasNama, jenis) {
  id = cekId_(id); const x = cekAtasNama_(anggota, atasNama, jenis);
  return kunci_(function () {
    const sh = sheet_('AtasNama'), n = sh.getLastRow();
    const v = n > 1 ? sh.getRange(2, 1, n - 1, 1).getValues() : [];
    for (let i = 0; i < v.length; i++) if (String(v[i][0]) === id) { sh.getRange(i + 2, 3, 1, 3).setValues([x]); return true; }
    throw new Error('Data tidak ditemukan. Coba muat ulang.');
  });
}
function hapusAtasNama(id) {
  id = cekId_(id);
  return kunci_(function () { hapusBaris_('AtasNama', function (o) { return String(o.id) === id; }); return true; });
}

// ---------- Pengaturan ----------

const RESET_EMAIL = 'azamnurfazarsidiq06@gmail.com';
const MAX_PIN_COBA = 4;
const JEDA_KUNCI_MS = 12 * 60 * 60 * 1000;

function cekPin(pin) {
  const props = PropertiesService.getScriptProperties();
  const now = Date.now();
  const lockUntil = Number(props.getProperty('pin_lock_until') || 0);
  if (lockUntil > now) {
    return { ok: false, locked: true, sisaMenit: Math.ceil((lockUntil - now) / 60000) };
  }
  const benar = String(pengaturan_().pin || AWAL.pin).trim();
  if (String(pin || '').trim() === benar) {
    props.deleteProperty('pin_fail_count');
    props.deleteProperty('pin_lock_until');
    return { ok: true, data: ambilSemua() };
  }
  const gagal = Number(props.getProperty('pin_fail_count') || 0) + 1;
  if (gagal >= MAX_PIN_COBA) {
    props.setProperty('pin_lock_until', String(now + JEDA_KUNCI_MS));
    props.setProperty('pin_fail_count', '0');
    return { ok: false, locked: true, sisaMenit: Math.ceil(JEDA_KUNCI_MS / 60000) };
  }
  props.setProperty('pin_fail_count', String(gagal));
  return { ok: false, locked: false, sisaCoba: MAX_PIN_COBA - gagal };
}

function kirimKodeReset() {
  const props = PropertiesService.getScriptProperties();
  const kode = String(Math.floor(100000 + Math.random() * 900000));
  props.setProperty('pin_reset', JSON.stringify({ kode: kode, exp: Date.now() + 15 * 60 * 1000 }));
  MailApp.sendEmail({
    to: RESET_EMAIL,
    subject: 'Kode Reset PIN - Tabungan Qurban',
    body: 'Kode verifikasi untuk mengatur ulang PIN Tabungan Qurban Masjid Baitussa\'adah:\n\n' +
      kode + '\n\nKode ini berlaku selama 15 menit. Abaikan email ini jika Anda tidak meminta reset PIN.'
  });
  return { ok: true };
}

function resetPinDenganKode(kode, pinBaru) {
  const props = PropertiesService.getScriptProperties();
  const raw = props.getProperty('pin_reset');
  if (!raw) throw new Error('Belum ada permintaan kode reset. Kirim kode dulu.');
  const data = JSON.parse(raw);
  if (Date.now() > Number(data.exp || 0)) throw new Error('Kode sudah kedaluwarsa. Kirim ulang kode.');
  if (String(kode || '').trim() !== String(data.kode)) throw new Error('Kode verifikasi salah.');
  const pinClean = String(pinBaru || '').replace(/\D/g, '').slice(0, 6);
  if (pinClean.length < 4) throw new Error('PIN baru minimal 4 angka.');
  props.setProperty('admin_pin', pinClean);
  kunci_(function () {
    simpanKunci_(sheet_('Pengaturan'), 'pin', pinClean);
  });
  props.deleteProperty('pin_reset');
  props.deleteProperty('pin_fail_count');
  props.deleteProperty('pin_lock_until');
  return { ok: true };
}
function simpanKunci_(sh, k, val) {
  const n = sh.getLastRow(), v = n > 1 ? sh.getRange(2, 1, n - 1, 1).getValues() : [];
  for (let i = 0; i < v.length; i++) {
    if (String(v[i][0]).trim().toLowerCase() === String(k).toLowerCase()) {
      const cell = sh.getRange(i + 2, 2);
      if (k === 'pin') cell.setNumberFormat('@');
      cell.setValue(String(val));
      return;
    }
  }
  sh.appendRow([k, String(val)]);
  if (k === 'pin') sh.getRange(sh.getLastRow(), 2).setNumberFormat('@');
}
function simpanPengaturan(p) {
  const masjid = String((p || {}).masjid || AWAL.masjid).trim().slice(0, 80);
  const pinBaru = String((p || {}).pin || '').replace(/\D/g, '').slice(0, 6);
  if (p && p.pin && pinBaru.length < 4) throw new Error('PIN minimal 4 angka.');
  return kunci_(function () {
    const sh = sheet_('Pengaturan');
    simpanKunci_(sh, 'masjid', masjid);
    if (pinBaru) { PropertiesService.getScriptProperties().setProperty('admin_pin', pinBaru); simpanKunci_(sh, 'pin', pinBaru); }
    return { masjid: masjid };
  });
}

// ---------- Data awal dari tabel Excel lama (sekali pakai, hanya bila daftar peserta masih kosong) ----------
const DATA_EXCEL = [
  ['ABAS', [500000, 200000]], ['ADE JAYA', [700000]], ['ANDRI', [700000]], ['ANTON', [400000, 300000]], ['CECEP', [700000]],
  ['DANI', [500000]], ['DEDE RAHMAN', [200000, 400000, 100000]], ['DEDI', [500000, 200000]], ['DIAN', [450000, 250000]],
  ['DIDI', [500000, 100000, 100000]], ['HABIB MUSLIM', [200000, 500000]], ['HABUDIN', [700000]], ['IMRON', [700000]],
  ['IRWAN ANI', [100000, 100000, 500000]], ['IWAN NIA', [700000]], ['DADAN', [700000]], ['JUJU', [100000, 200000, 100000, 300000]],
  ['LILI ATIH', [500000, 200000]], ['LILI ENENG', [700000]], ['MULYANA', [700000]], ['NENG AI', [700000]],
  ['NONO', [200000, 300000, 200000]], ['OJAT', [300000, 400000]], ['SITI SUPRIATIN', [200000, 200000, 50000, 100000, 150000]],
  ['UGUN', [700000]], ['USMAN', [500000, 200000]], ['UTAR', [700000]], ['WAHYU', [300000, 400000]]
];
// Tabel Excel lama = qurban Idul Adha 1447 H (27 Mei 2026). Tanggal setoran aslinya tidak ada, jadi dicatat sehari sebelum Idul Adha.
function isiDataAwal() {
  siapkanPeriode_();
  return kunci_(function () {
    if (baca_('Peserta').length) throw new Error('Daftar peserta sudah berisi data. Data awal hanya bisa diisi saat daftar masih kosong.');
    let per = baca_('Periode').filter(function (r) { return String(r.nama).trim() === '1447 H'; })[0];
    if (!per) { per = { id: 'PR' + Utilities.getUuid().replace(/-/g, '').slice(0, 10), nama: '1447 H', idulAdha: '2026-05-27', target: 700000 }; tulis_('Periode', Object.assign({ dibuat: sekarang_() }, per)); }
    const hari = '2026-05-26', dibuat = sekarang_();
    const p = [], s = [];
    DATA_EXCEL.forEach(function (x, i) {
      const pid = 'P' + ('0' + (i + 1)).slice(-2) + Utilities.getUuid().slice(0, 6);
      p.push([pid, toTitle_(x[0]), dibuat, String(per.id)]);
      x[1].forEach(function (j, k) { s.push(['S' + Utilities.getUuid().replace(/-/g, '').slice(0, 12), pid, hari, j, 'Angsuran ' + (k + 1) + ' (dari tabel Excel)', dibuat]); });
    });
    const shP = sheet_('Peserta'), shS = sheet_('Setoran');
    shP.getRange(shP.getLastRow() + 1, 1, p.length, 4).setValues(p);
    shS.getRange(shS.getLastRow() + 1, 1, s.length, 6).setValues(s);
    isiAtasNama2024_();
    return true;
  });
}
// Daftar anggota berqurban / akikah tahun 2024 (1445 H, Idul Adha 17 Juni 2024) dari tabel lama
const DATA_ATASNAMA_2024 = [['YANA', 'FAIZAR'], ['NONO', 'NITA'], ['DEDI', 'AAH'], ['UGUN', 'RETIKA'], ['HABIB MUSLIM', 'ZALIS'], ['DEDE RAHMAN', 'HENI'], ['IMRON', 'AZKIYA']];
function isiAtasNama2024_() {
  let per = baca_('Periode').filter(function (r) { return String(r.nama).trim() === '1445 H'; })[0];
  if (!per) { per = { id: 'PR' + Utilities.getUuid().replace(/-/g, '').slice(0, 10), nama: '1445 H', idulAdha: '2024-06-17', target: 700000 }; tulis_('Periode', Object.assign({ dibuat: sekarang_() }, per)); }
  if (baca_('AtasNama').some(function (r) { return String(r.periodeId) === String(per.id); })) return;
  const sh = sheet_('AtasNama'), w = sekarang_();
  const data = DATA_ATASNAMA_2024.map(function (x) { return ['A' + Utilities.getUuid().replace(/-/g, '').slice(0, 12), String(per.id), toTitle_(x[0]), toTitle_(x[1]), 'Akikah', w]; });
  sh.getRange(sh.getLastRow() + 1, 1, data.length, 6).setValues(data);
}
function toTitle_(t) { return String(t).toLowerCase().replace(/(^|\s)\S/g, function (c) { return c.toUpperCase(); }); }
