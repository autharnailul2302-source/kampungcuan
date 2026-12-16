/**
 * Kampung Cuan - backend Google Apps Script
 * Versi 1.1.0 (cocok dengan gim versi 0.7.8)
 *
 * Fungsi:
 *  - menerima sinkronisasi progres siswa dari gim (aksi "sync")
 *  - menyajikan papan peringkat per kelas (aksi "leaderboard")
 *  - menyajikan data dashboard guru (aksi "dashboard", butuh kode guru)
 *  - mendaftarkan kode kelas (aksi "kelas_buat", butuh kode guru)
 *  - daftar tim per kelas ("tim_simpan", "tim_lepas" butuh kode guru; "tim_daftar", "tim_gabung" untuk siswa)
 *
 * Cara pasang: lihat PANDUAN-SETUP.md.
 */

const VERSI_API = '1.1.0';

const NAMA_LEMBAR = {
  kelas: ['kode', 'nama', 'dibuat'],
  tim: ['kelas', 'tim'],
  siswa: ['id_siswa', 'nama', 'kelas', 'bidang', 'tim', 'peran', 'pin_hash', 'dibuat', 'terakhir_sinkron'],
  progres: ['id_siswa', 'hari', 'laba', 'reputasi', 'dampak', 'tp1', 'tp2', 'tp3', 'tp4', 'tp5', 'tp6', 'tp7', 'tp8', 'tp9', 'skor', 'janggal', 'diperbarui'],
  kejadian: ['id_kejadian', 'waktu', 'id_siswa', 'kelas', 'level', 'jenis', 'isi'],
  log_sinkron: ['waktu', 'id_siswa', 'kelas', 'jumlah_kejadian', 'status']
};

/* ---------- Jalankan SEKALI dari editor Apps Script ---------- */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(NAMA_LEMBAR).forEach(function (n) {
    const sh = ss.getSheetByName(n) || ss.insertSheet(n);
    const h = NAMA_LEMBAR[n];
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold');
      sh.setFrozenRows(1);
    }
  });
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('KODE_GURU')) {
    p.setProperty('KODE_GURU', Utilities.getUuid().replace(/-/g, '').slice(0, 10).toUpperCase());
  }
  Logger.log('Kode guru server: ' + p.getProperty('KODE_GURU'));
  Logger.log('Salin kode ini ke Dashboard Guru > Server di dalam gim. Untuk mengganti, ubah properti KODE_GURU di Project Settings.');
}

/* ---------- Titik masuk web app ---------- */
function doGet() {
  return json_({ ok: true, app: 'Kampung Cuan API', versi: VERSI_API });
}

function doPost(e) {
  let req;
  try {
    req = JSON.parse(e.postData.contents);
  } catch (x) {
    return json_({ ok: false, error: 'json_tidak_valid' });
  }
  const aksi = String(req.action || '');
  try {
    const lock = LockService.getScriptLock();
    lock.waitLock(25000);
    try {
      if (aksi === 'sync') return json_(aksiSync_(req));
      if (aksi === 'leaderboard') return json_(aksiLeaderboard_(req));
      if (aksi === 'dashboard') return json_(aksiDashboard_(req));
      if (aksi === 'kelas_buat') return json_(aksiKelasBuat_(req));
      if (aksi === 'tim_daftar') return json_(aksiTimDaftar_(req));
      if (aksi === 'tim_gabung') return json_(aksiTimGabung_(req));
      if (aksi === 'tim_simpan') return json_(aksiTimSimpan_(req));
      if (aksi === 'tim_lepas') return json_(aksiTimLepas_(req));
    } finally {
      lock.releaseLock();
    }
    return json_({ ok: false, error: 'aksi_tidak_dikenal' });
  } catch (x) {
    return json_({ ok: false, error: 'galat_server' });
  }
}

/* ---------- Aksi ---------- */
function akun_(s) {
  const id = str_(s.id, 40);
  if (!/^S[a-z0-9]{6,30}$/.test(id)) return { error: 'data_tidak_valid' };
  const kelas = str_(s.kelas, 12).toUpperCase();
  if (!kelas || !kelasAda_(kelas)) return { error: 'kelas_tidak_terdaftar' };
  const pin = str_(s.pinHash, 80);
  if (!/^([a-f0-9]{64}|f[a-f0-9]{1,8})$/.test(pin)) return { error: 'data_tidak_valid' };
  // Akun: PIN pertama yang tercatat menjadi pemilik id ini, supaya id tidak bisa ditimpa orang lain.
  // shortcut: hitungan salah PIN disimpan di cache (bisa terhapus lebih awal), pindah ke Sheets kalau masih ada pembajakan.
  const cache = CacheService.getScriptCache();
  const salah = Number(cache.get('salah_' + id)) || 0;
  if (salah >= 5) return { error: 'akun_terkunci' };
  const lama = baca_('siswa').filter(function (r) { return String(r[0]) === id; })[0];
  if (lama && String(lama[6]) !== pin) {
    cache.put('salah_' + id, String(salah + 1), 21600);
    return { error: 'akun_bentrok' };
  }
  return { id: id, kelas: kelas, pin: pin, lama: lama };
}

function aksiSync_(req) {
  const s = req.siswa || {};
  const ak = akun_(s);
  if (ak.error) return { ok: false, error: ak.error };
  const id = ak.id, kelas = ak.kelas, pin = ak.pin, lama = ak.lama;

  const prog = req.prog || {};
  const tp = bersihTp_(prog.tp);
  const hari = num_(prog.hari, 0, 100000, 0);
  const laba = num_(prog.laba, -100000000, 100000000, 0);
  const rep = num_(prog.rep, -100000, 100000, 0);
  const dampak = num_(prog.dampak, -100000, 100000, 0);
  const skor = hitungSkor_(laba, rep, dampak, tp);
  // Skor di perangkat siswa bisa diubah; tandai data yang tidak masuk akal untuk dicek guru.
  // Batas wajar: sehari Toko paling untung < Rp600rb, +1 reputasi dan +3 dampak; sisanya dari level (< 15).
  const janggal = (hari > 400 || laba > hari * 600000 || rep > hari + 15 || dampak > hari * 3 + 15) ? 1 : 0;

  const now = new Date().toISOString();
  const nama = aman_(str_(s.nama, 24));
  const bidang = bidang_(s.bidang);
  let tim = s.tim && typeof s.tim === 'object' ? aman_(str_(s.tim.nama, 20)) : '';
  let peran = s.tim && typeof s.tim === 'object' ? aman_(str_(s.tim.peran, 14)) : '';
  // Kalau guru sudah membuat daftar tim, hanya server yang menentukan tim dan peran.
  const kunci = daftarTim_(kelas).length > 0;
  if (kunci) {
    const sama = lama && String(lama[2]) === kelas;
    tim = sama ? String(lama[4]) : '';
    peran = sama ? String(lama[5]) : '';
  }
  upsert_('siswa', id, [id, nama, kelas, bidang, tim, peran, pin, lama ? lama[7] : now, now]);
  upsert_('progres', id, [id, hari, laba, rep, dampak, tp[1], tp[2], tp[3], tp[4], tp[5], tp[6], tp[7], tp[8], tp[9], skor, janggal, now]);

  // Kejadian: tambah saja, abaikan yang sudah pernah diterima (ID sama).
  const sudah = idKejadianTerakhir_();
  const baru = [];
  (Array.isArray(req.events) ? req.events : []).slice(0, 100).forEach(function (ev) {
    if (!ev || typeof ev !== 'object') return;
    const eid = str_(ev.id, 60);
    if (!/^S[a-z0-9]+-[a-z0-9]+$/.test(eid) || sudah[eid]) return;
    sudah[eid] = 1;
    const ts = num_(ev.ts, 0, 4102444800000, Date.now());
    baru.push([eid, new Date(ts).toISOString(), id, kelas, num_(ev.level, 0, 9, 0), aman_(str_(ev.jenis, 20)), aman_(str_(ev.isi, 200))]);
  });
  if (baru.length) {
    const sh = lembar_('kejadian');
    sh.getRange(sh.getLastRow() + 1, 1, baru.length, NAMA_LEMBAR.kejadian.length).setValues(baru);
  }
  lembar_('log_sinkron').appendRow([now, id, kelas, baru.length, janggal ? 'janggal' : 'ok']);
  return { ok: true, diterima: baru.length, skor: skor, tim: kunci ? { nama: tim, peran: peran } : null };
}

function aksiLeaderboard_(req) {
  const kelas = str_(req.kelas, 12).toUpperCase();
  if (!kelas || !kelasAda_(kelas)) return { ok: false, error: 'kelas_tidak_terdaftar' };
  const prog = petaProgres_();
  const rows = [];
  baca_('siswa').forEach(function (r) {
    if (String(r[2]) !== kelas) return;
    const p = prog[String(r[0])];
    if (!p || p.janggal) return;
    rows.push({ saya: String(r[0]) === req.id, nama: String(r[1]), kelas: kelas, tim: String(r[4]), skor: p.skor, tp: p.tp2 });
  });
  rows.sort(function (a, b) { return b.skor - a.skor; });
  return { ok: true, rows: rows.slice(0, 50) };
}

function aksiDashboard_(req) {
  if (!tokenGuruValid_(req.token)) return { ok: false, error: 'tidak_berwenang' };
  const filter = str_(req.kelas, 12).toUpperCase();
  const prog = petaProgres_();
  const rows = [];
  const hitung = {};
  baca_('siswa').forEach(function (r) {
    const kelas = String(r[2]);
    hitung[kelas] = (hitung[kelas] || 0) + 1;
    if (filter && kelas !== filter) return;
    const p = prog[String(r[0])] || { hari: 0, laba: 0, rep: 0, dampak: 0, tp: {}, skor: 0, janggal: 0, last: 0 };
    rows.push({
      id: String(r[0]), nama: String(r[1]), kelas: kelas, bidang: String(r[3]), tim: String(r[4]), peran: String(r[5]),
      hari: p.hari, laba: p.laba, rep: p.rep, dampak: p.dampak, tp: p.tp, skor: p.skor, janggal: p.janggal,
      last: p.last, guest: false
    });
  });
  const kelas = baca_('kelas').map(function (r) {
    return { kode: String(r[0]), nama: String(r[1]), jumlah: hitung[String(r[0])] || 0 };
  });
  return { ok: true, rows: rows, kelas: kelas };
}

function aksiKelasBuat_(req) {
  if (!tokenGuruValid_(req.token)) return { ok: false, error: 'tidak_berwenang' };
  const kode = str_(req.kode, 12).toUpperCase();
  if (!/^[A-Z0-9-]{4,12}$/.test(kode)) return { ok: false, error: 'kode_tidak_valid' };
  const nama = aman_(str_(req.nama, 30));
  if (nama.length < 2) return { ok: false, error: 'data_tidak_valid' };
  if (kelasAda_(kode)) return { ok: true, sudah_ada: true };
  lembar_('kelas').appendRow([kode, nama, new Date().toISOString()]);
  return { ok: true };
}

/* ---------- Tim ---------- */
const PERAN = ['Direktur', 'Keuangan', 'Pemasaran', 'Operasional'];

function daftarTim_(kelas) {
  return baca_('tim').filter(function (r) { return String(r[0]) === kelas; }).map(function (r) { return String(r[1]); });
}

// Peran yang boleh diambil: yang masih kosong. Anggota ke-5 boleh dobel setelah 4 peran terisi, kecuali Direktur.
function bolehPeran_(anggota) {
  const n = {};
  anggota.forEach(function (r) { n[r[5]] = (n[r[5]] || 0) + 1; });
  const penuh = PERAN.every(function (p) { return n[p]; });
  return PERAN.filter(function (p) { return !n[p] || (penuh && anggota.length === 4 && p !== 'Direktur'); });
}

function anggota_(siswa, kelas, tim, kecuali) {
  return siswa.filter(function (r) { return String(r[2]) === kelas && String(r[4]) === tim && String(r[0]) !== kecuali; });
}

function aksiTimDaftar_(req) {
  const kelas = str_(req.kelas, 12).toUpperCase();
  if (!kelas || !kelasAda_(kelas)) return { ok: false, error: 'kelas_tidak_terdaftar' };
  const siswa = baca_('siswa'), id = str_(req.id, 40);
  return { ok: true, tim: daftarTim_(kelas).map(function (t) {
    return {
      nama: t,
      anggota: anggota_(siswa, kelas, t, '').map(function (r) { return { nama: String(r[1]), peran: String(r[5]), saya: String(r[0]) === id }; }),
      boleh: bolehPeran_(anggota_(siswa, kelas, t, id))
    };
  }) };
}

function aksiTimGabung_(req) {
  const s = req.siswa || {};
  const ak = akun_(s);
  if (ak.error) return { ok: false, error: ak.error };
  const tim = str_(req.tim, 20), peran = str_(req.peran, 14);
  if (daftarTim_(ak.kelas).indexOf(tim) < 0) return { ok: false, error: 'tim_tidak_ada' };
  if (bolehPeran_(anggota_(baca_('siswa'), ak.kelas, tim, ak.id)).indexOf(peran) < 0) return { ok: false, error: 'peran_terisi' };
  const now = new Date().toISOString();
  upsert_('siswa', ak.id, [ak.id, aman_(str_(s.nama, 24)), ak.kelas, bidang_(s.bidang), tim, peran, ak.pin, ak.lama ? ak.lama[7] : now, now]);
  return { ok: true };
}

function aksiTimSimpan_(req) {
  if (!tokenGuruValid_(req.token)) return { ok: false, error: 'tidak_berwenang' };
  const kelas = str_(req.kelas, 12).toUpperCase();
  if (!kelas || !kelasAda_(kelas)) return { ok: false, error: 'kelas_tidak_terdaftar' };
  const daftar = [];
  (Array.isArray(req.daftar) ? req.daftar : []).forEach(function (t) {
    const n = aman_(str_(t, 20).trim());
    if (n && daftar.indexOf(n) < 0 && daftar.length < 12) daftar.push(n);
  });
  const sh = lembar_('tim');
  const sisa = baca_('tim').filter(function (r) { return String(r[0]) !== kelas; })
    .concat(daftar.map(function (t) { return [kelas, t]; }));
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 2).clearContent();
  if (sisa.length) sh.getRange(2, 1, sisa.length, 2).setValues(sisa);
  // anggota tim yang dihapus atau diganti namanya harus memilih ulang
  baca_('siswa').forEach(function (r, i) {
    if (String(r[2]) === kelas && r[4] && daftar.indexOf(String(r[4])) < 0) lembar_('siswa').getRange(i + 2, 5, 1, 2).setValues([['', '']]);
  });
  return { ok: true, daftar: daftar };
}

function aksiTimLepas_(req) {
  if (!tokenGuruValid_(req.token)) return { ok: false, error: 'tidak_berwenang' };
  const id = str_(req.id, 40);
  baca_('siswa').forEach(function (r, i) {
    if (String(r[0]) === id) lembar_('siswa').getRange(i + 2, 5, 1, 2).setValues([['', '']]);
  });
  return { ok: true };
}

/* ---------- Pembantu ---------- */
function bidang_(b) {
  return ['kuliner', 'kriya', 'digital'].indexOf(b) >= 0 ? b : '';
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function lembar_(n) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(n);
  if (!sh && n === 'tim') {
    sh = ss.insertSheet(n);
    sh.appendRow(NAMA_LEMBAR.tim);
  }
  if (!sh) throw new Error('lembar_hilang_' + n);
  return sh;
}

function baca_(n) {
  const sh = lembar_(n);
  const r = sh.getLastRow();
  if (r < 2) return [];
  return sh.getRange(2, 1, r - 1, NAMA_LEMBAR[n].length).getValues();
}

function upsert_(n, key, row) {
  const sh = lembar_(n);
  const r = sh.getLastRow();
  if (r >= 2) {
    const ids = sh.getRange(2, 1, r - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) {
      if (String(ids[i][0]) === key) {
        sh.getRange(i + 2, 1, 1, row.length).setValues([row]);
        return;
      }
    }
  }
  sh.appendRow(row);
}

function kelasAda_(kode) {
  return baca_('kelas').some(function (r) { return String(r[0]) === kode; });
}

function petaProgres_() {
  const o = {};
  baca_('progres').forEach(function (r) {
    const tp = {};
    let tp2 = 0;
    for (let k = 1; k <= 9; k++) { tp[k] = Number(r[4 + k]) || 0; if (tp[k] >= 2) tp2++; }
    o[String(r[0])] = {
      hari: Number(r[1]) || 0, laba: Number(r[2]) || 0, rep: Number(r[3]) || 0, dampak: Number(r[4]) || 0,
      tp: tp, tp2: tp2, skor: hitungSkor_(Number(r[2]) || 0, Number(r[3]) || 0, Number(r[4]) || 0, tp), janggal: Number(r[15]) || 0, last: Date.parse(r[16]) || 0
    };
  });
  return o;
}

function idKejadianTerakhir_() {
  const sh = lembar_('kejadian');
  const r = sh.getLastRow();
  const o = {};
  if (r < 2) return o;
  const n = Math.min(2000, r - 1);
  sh.getRange(r - n + 1, 1, n, 1).getValues().forEach(function (x) { o[String(x[0])] = 1; });
  return o;
}

function tokenGuruValid_(t) {
  const kode = PropertiesService.getScriptProperties().getProperty('KODE_GURU');
  return !!kode && String(t || '') === kode;
}

function hitungSkor_(laba, rep, dampak, tp) {
  let dua = 0, satu = 0;
  for (let k = 1; k <= 9; k++) { if (tp[k] >= 2) dua++; else if (tp[k] === 1) satu++; }
  return Math.min(100, Math.max(0, Math.floor(laba / 1000))) + Math.min(20, rep) * 3 + Math.min(30, dampak) * 3 + dua * 25 + satu * 10;
}

function bersihTp_(tp) {
  const o = {};
  for (let k = 1; k <= 9; k++) {
    const v = tp && typeof tp === 'object' ? Number(tp[k]) : 0;
    o[k] = v >= 2 ? 2 : v >= 1 ? 1 : 0;
  }
  return o;
}

function str_(v, max) {
  return String(v == null ? '' : v).slice(0, max);
}

function num_(v, min, max, def) {
  const n = Number(v);
  if (!isFinite(n)) return def;
  return Math.max(min, Math.min(max, Math.round(n)));
}

// Cegah teks yang diawali = + - @ dibaca sebagai rumus oleh Google Sheets.
function aman_(s) {
  return /^[=+\-@]/.test(s) ? ' ' + s : s;
}