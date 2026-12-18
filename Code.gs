/**
 * SiTA UM Bima - Sistem Pengajuan Tugas Akhir
 * Backend Google Apps Script (container-bound ke Google Sheets)
 *
 * Langkah awal: jalankan setupDatabase() satu kali dari editor.
 * Login awal: admin / admin2026 (segera ganti password setelah masuk).
 */

const SALT = 'sita-umbima-2026';
const TOKEN_TTL = 21600; // 6 jam
const HEAD = {
  Users: ['ID', 'Username', 'PasswordHash', 'NamaLengkap', 'Role', 'NIM_NIDN', 'Prodi', 'Status', 'DibuatPada'],
  Pengajuan: ['ID', 'Tanggal', 'ID_Mahasiswa', 'Judul', 'Abstrak', 'Bidang', 'ID_Dosen', 'Status', 'Catatan', 'TanggalReview'],
  Riwayat: ['ID', 'Waktu', 'ID_Pengajuan', 'Aktor', 'Aksi', 'Catatan']
};

/* ============ ENTRY POINT ============ */
function doGet() {
  return HtmlService.createTemplateFromFile('Index').evaluate()
    .setTitle('SiTA - UM Bima')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ============ SETUP DATABASE ============ */
function setupDatabase() {
  const ss = ss_();
  Object.keys(HEAD).forEach(function (n) {
    const s = ss.getSheetByName(n) || ss.insertSheet(n);
    const h = HEAD[n];
    s.getRange(1, 1, s.getMaxRows(), h.length).setNumberFormat('@'); // semua kolom teks (NIM tidak kehilangan angka 0)
    s.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold').setBackground('#0B6B3A').setFontColor('#ffffff');
    s.setFrozenRows(1);
  });
  if (!rows_('Users').some(function (u) { return u.Username === 'admin'; })) {
    add_('Users', {
      ID: id_('U'), Username: 'admin', PasswordHash: hash_('admin2026'), NamaLengkap: 'Administrator',
      Role: 'Admin', NIM_NIDN: '', Prodi: 'Universitas Muhammadiyah Bima', Status: 'Aktif', DibuatPada: now_()
    });
  }
  const d = ss.getSheetByName('Sheet1');
  if (d && ss.getSheets().length > 1 && d.getLastRow() === 0) ss.deleteSheet(d);
  return 'Database siap. Login awal: admin / admin2026';
}

/* ============ API PUBLIK (dipanggil dari Index.html) ============ */
function login(username, password) {
  const u = rows_('Users').filter(function (x) {
    return x.Username === String(username).trim() && x.PasswordHash === hash_(String(password));
  })[0];
  if (!u) return { ok: false, msg: 'Username atau password salah.' };
  if (u.Status !== 'Aktif') return { ok: false, msg: 'Akun belum aktif. Hubungi admin.' };
  const token = Utilities.getUuid();
  CacheService.getScriptCache().put('t_' + token, u.ID, TOKEN_TTL);
  return { ok: true, token: token, user: pubUser_(u) };
}

function getAll(token) {
  const me = auth_(token);
  if (!me) return { ok: false, msg: 'Sesi berakhir. Silakan masuk lagi.' };
  const users = rows_('Users');
  const byId = {};
  users.forEach(function (u) { byId[u.ID] = u; });
  let list = rows_('Pengajuan');
  if (me.Role === 'Mahasiswa') list = list.filter(function (p) { return p.ID_Mahasiswa === me.ID; });
  if (me.Role === 'Dosen') list = list.filter(function (p) { return p.ID_Dosen === me.ID; });
  list.sort(function (a, b) { return b.Tanggal.localeCompare(a.Tanggal); });
  const shown = me.Role === 'Admin' ? users : users.filter(function (u) { return u.Role === 'Dosen'; });
  return {
    ok: true,
    user: pubUser_(me),
    peng: list.map(function (p) { return pengOut_(p, byId); }),
    users: shown.map(pubUser_)
  };
}

function ajukan(token, items) {
  return locked_(function () {
    const me = auth_(token);
    if (!me || me.Role !== 'Mahasiswa') return NO_;
    if (!items || !items.length || items.length > 10) return { ok: false, msg: 'Kirim 1 sampai 10 judul.' };
    for (let i = 0; i < items.length; i++) {
      if (!clean_(items[i].judul) || !clean_(items[i].abstrak)) return { ok: false, msg: 'Judul dan abstrak wajib diisi.' };
    }
    items.forEach(function (it) {
      const id = id_('P');
      add_('Pengajuan', {
        ID: id, Tanggal: now_(), ID_Mahasiswa: me.ID, Judul: clean_(it.judul), Abstrak: clean_(it.abstrak),
        Bidang: clean_(it.bidang), ID_Dosen: '', Status: 'Diajukan', Catatan: '', TanggalReview: ''
      });
      log_(id, me.NamaLengkap, 'Diajukan', '');
    });
    return { ok: true };
  });
}

function tetapkan(token, id, dosenId) {
  return locked_(function () {
    const me = auth_(token);
    const p = findPeng_(id);
    if (!me || me.Role !== 'Admin' || !p) return NO_;
    const d = rows_('Users').filter(function (u) { return u.ID === dosenId && u.Role === 'Dosen' && u.Status === 'Aktif'; })[0];
    if (!d) return { ok: false, msg: 'Pilih dosen pembimbing.' };
    if (p.Status !== 'Diajukan' && p.Status !== 'Direview Dosen') return { ok: false, msg: 'Dosen hanya bisa diganti sebelum ada keputusan.' };
    upd_('Pengajuan', p._r, { ID_Dosen: dosenId, Status: 'Direview Dosen' });
    log_(id, me.NamaLengkap, 'Dosen ditetapkan', d.NamaLengkap);
    return { ok: true };
  });
}

function review(token, id, status, catatan) {
  return locked_(function () {
    const me = auth_(token);
    const p = findPeng_(id);
    if (!me || me.Role !== 'Dosen' || !p || p.ID_Dosen !== me.ID || p.Status !== 'Direview Dosen') return NO_;
    if (['Disetujui', 'Revisi', 'Ditolak'].indexOf(status) < 0) return NO_;
    if (status !== 'Disetujui' && !clean_(catatan)) return { ok: false, msg: 'Catatan wajib diisi untuk revisi atau penolakan.' };
    upd_('Pengajuan', p._r, { Status: status, Catatan: clean_(catatan), TanggalReview: now_() });
    log_(id, me.NamaLengkap, status, clean_(catatan));
    return { ok: true };
  });
}

function revisi(token, id, d) {
  return locked_(function () {
    const me = auth_(token);
    const p = findPeng_(id);
    if (!me || !p || p.ID_Mahasiswa !== me.ID || p.Status !== 'Revisi') return NO_;
    if (!clean_(d.judul) || !clean_(d.abstrak)) return { ok: false, msg: 'Judul dan abstrak wajib diisi.' };
    upd_('Pengajuan', p._r, {
      Judul: clean_(d.judul), Abstrak: clean_(d.abstrak), Bidang: clean_(d.bidang),
      Status: p.ID_Dosen ? 'Direview Dosen' : 'Diajukan'
    });
    log_(id, me.NamaLengkap, 'Diperbaiki mahasiswa', '');
    return { ok: true };
  });
}

function saveUser(token, u) {
  return locked_(function () {
    const me = auth_(token);
    if (!me || me.Role !== 'Admin') return NO_;
    if (!clean_(u.nama) || !clean_(u.username)) return { ok: false, msg: 'Nama dan username wajib diisi.' };
    if (['Mahasiswa', 'Dosen', 'Admin'].indexOf(u.role) < 0) return NO_;
    const all = rows_('Users');
    if (all.some(function (x) { return x.Username === clean_(u.username) && x.ID !== u.id; })) return { ok: false, msg: 'Username sudah dipakai.' };
    const f = {
      Username: clean_(u.username), NamaLengkap: clean_(u.nama), Role: u.role, NIM_NIDN: clean_(u.nim),
      Prodi: clean_(u.prodi), Status: u.status === 'Nonaktif' ? 'Nonaktif' : 'Aktif'
    };
    if (u.id) {
      const x = all.filter(function (a) { return a.ID === u.id; })[0];
      if (!x) return NO_;
      if (u.password) f.PasswordHash = hash_(String(u.password));
      upd_('Users', x._r, f);
    } else {
      if (!u.password) return { ok: false, msg: 'Password wajib diisi untuk pengguna baru.' };
      f.ID = id_('U'); f.PasswordHash = hash_(String(u.password)); f.DibuatPada = now_();
      add_('Users', f);
    }
    return { ok: true };
  });
}

function hapusUser(token, id) {
  return locked_(function () {
    const me = auth_(token);
    if (!me || me.Role !== 'Admin' || id === me.ID) return { ok: false, msg: 'Akun ini tidak bisa dihapus.' };
    const x = rows_('Users').filter(function (a) { return a.ID === id; })[0];
    if (!x) return NO_;
    sh_('Users').deleteRow(x._r);
    return { ok: true };
  });
}

/* ============ HELPER ============ */
const NO_ = { ok: false, msg: 'Tindakan tidak diizinkan.' };

function ss_() { return SpreadsheetApp.openById(SpreadsheetApp.getActiveSpreadsheet().getId()); }
function sh_(n) { return ss_().getSheetByName(n) || ss_().insertSheet(n); }
function now_() { return new Date().toISOString(); }
function id_(p) { return p + Date.now().toString(36) + Math.floor(Math.random() * 1296).toString(36); }
function clean_(s) { return String(s == null ? '' : s).trim().slice(0, 2000); }

function hash_(p) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, p + SALT)
    .map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join('');
}

function rows_(n) {
  const v = sh_(n).getDataRange().getValues();
  const h = v.shift();
  if (!h) return [];
  const out = [];
  v.forEach(function (r, i) {
    if (r[0] === '') return;
    const o = { _r: i + 2 };
    h.forEach(function (k, j) { o[k] = r[j] instanceof Date ? r[j].toISOString() : String(r[j]); });
    out.push(o);
  });
  return out;
}

function add_(n, o) {
  const s = sh_(n);
  const row = HEAD[n].map(function (k) { return o[k] === undefined ? '' : o[k]; });
  s.getRange(s.getLastRow() + 1, 1, 1, row.length).setValues([row]);
}

function upd_(n, r, o) {
  const s = sh_(n);
  const rng = s.getRange(r, 1, 1, HEAD[n].length);
  const cur = rng.getValues()[0];
  rng.setValues([HEAD[n].map(function (k, i) { return o[k] === undefined ? cur[i] : o[k]; })]);
}

function log_(pid, aktor, aksi, cat) {
  add_('Riwayat', { ID: id_('R'), Waktu: now_(), ID_Pengajuan: pid, Aktor: aktor, Aksi: aksi, Catatan: cat });
}

function auth_(token) {
  if (!token) return null;
  const uid = CacheService.getScriptCache().get('t_' + token);
  if (!uid) return null;
  const u = rows_('Users').filter(function (x) { return x.ID === uid && x.Status === 'Aktif'; })[0];
  return u || null;
}

function findPeng_(id) { return rows_('Pengajuan').filter(function (p) { return p.ID === id; })[0]; }

function pubUser_(u) {
  return { id: u.ID, username: u.Username, nama: u.NamaLengkap, role: u.Role, nim: u.NIM_NIDN, prodi: u.Prodi, status: u.Status };
}

function pengOut_(p, byId) {
  const m = byId[p.ID_Mahasiswa], d = byId[p.ID_Dosen];
  return {
    id: p.ID, tgl: p.Tanggal, mhsId: p.ID_Mahasiswa, mhsNama: m ? m.NamaLengkap : '-', nim: m ? m.NIM_NIDN : '',
    judul: p.Judul, abstrak: p.Abstrak, bidang: p.Bidang, dosenId: p.ID_Dosen, dosenNama: d ? d.NamaLengkap : '',
    status: p.Status, catatan: p.Catatan, tglReview: p.TanggalReview
  };
}

function locked_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try { return fn(); } finally { lock.releaseLock(); }
}
