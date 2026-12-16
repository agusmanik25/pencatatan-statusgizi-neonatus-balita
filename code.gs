/**
 * Kalkulator Gizi Neonatus - Google Apps Script Web App
 *
 * Sheet "Pasien"     : satu baris per bayi. Kunci = No. RM + "Bayi ke-" (untuk kembar).
 * Sheet "Pengukuran" : riwayat pengukuran (grafik Fenton/WHO), satu baris per pengukuran.
 *
 * File proyek: Code.gs, Index.html, Data_Gambar.html, Data_WCH.html, Data_WHO.html, Data_WC6.html
 */

// Harus sama dengan APP_VER di Index.html. Dipakai untuk mendeteksi Code.gs yang belum diperbarui.
const APP_VER = '2026-12-16-n';

const SHEET_PASIEN = 'Pasien';
const SHEET_UKUR = 'Pengukuran';

// ID spreadsheet "App Neonatus". Dipakai bila script dibuat dari script.google.com
// (tidak terikat ke sheet). Bila script dibuat lewat Extensions > Apps Script di sheet, boleh dikosongkan.
const SPREADSHEET_ID = '1N3DvBRPHLOtCdzpddAtqm3NXGMudSs043zeHKITxZyw';

// Urutan 17 kolom pertama sheet "Pasien" = urutan KEYS (sama dengan id input di Index.html).
// Kolom 18 = "Terakhir diubah", kolom 19 = "Bayi ke- (kembar)" (ditambahkan di akhir agar data lama tetap aman).
const KEYS = ['rm', 'nm', 'sex', 'dob', 'gw', 'gd', 'dt', 'route', 'bw0', 'bw1',
              'l0', 'l1', 'h0', 'h1', 'pnw', 'gain', 'td'];
const HDR_PASIEN = ['No. RM', 'Nama', 'Jenis kelamin (M/F)', 'Tanggal lahir', 'GA lahir (minggu)',
  'GA lahir (+hari)', 'Tanggal pengukuran', 'Rute nutrisi (EN/PN)', 'BB lahir (g)', 'BB sekarang (g)',
  'PB lahir (cm)', 'PB sekarang (cm)', 'LK lahir (cm)', 'LK sekarang (cm)', 'PN dimulai (a=≤4 hari, b=>4 hari)',
  'Target kenaikan BB (g/kg/hari)', 'Hitung berat target (hari)', 'Terakhir diubah', 'Bayi ke- (kembar)'];
const HDR_UKUR = ['No. RM', 'Nama pasien', 'Tanggal', 'BB (g)', 'PB (cm)', 'LK (cm)', 'Bayi ke- (kembar)',
  'PMA (minggu)', 'Usia koreksi (hari)', 'z-score BB/U', 'z-score PB/U', 'z-score LK/U', 'z-score BB/PB', 'Acuan z-score'];
const NCOL_P = HDR_PASIEN.length; // 19
const NCOL_U = HDR_UKUR.length;   // 14
const COL_STAMP = 17;             // indeks (0-based) kolom "Terakhir diubah"
const COL_BK_P = 18;              // indeks (0-based) kolom "Bayi ke-" di sheet Pasien

function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Kalkulator Gizi Neonatus')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** Dipanggil dari Index.html lewat <?!= include('NamaFile') ?> */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function ss_() {
  if (SPREADSHEET_ID) return SpreadsheetApp.openById(SPREADSHEET_ID);
  const aktif = SpreadsheetApp.getActiveSpreadsheet();
  if (!aktif) throw new Error('Script tidak terhubung ke spreadsheet. Isi SPREADSHEET_ID di Code.gs.');
  return aktif;
}

/** Dipanggil Index.html saat dibuka: memeriksa akses ke spreadsheet dan membuat sheet bila belum ada. */
function ping() {
  const ss = ss_();
  sheet_(SHEET_PASIEN, HDR_PASIEN);
  sheet_(SHEET_UKUR, HDR_UKUR);
  return { name: ss.getName(), ver: APP_VER };
}

/** Jalankan fungsi ini dari editor (menu Run) untuk menguji dan memberi izin akses ke spreadsheet. */
function tesSimpan() {
  const r = savePatient(
    { rm: 'TES-001', bk: '', nm: 'Tes Bayi', sex: 'M', dob: '2026-12-01', gw: '30', gd: '0', dt: '2026-12-15',
      route: 'EN', bw0: '1200', bw1: '1300', l0: '38', l1: '40', h0: '27', h1: '28', pnw: 'a', gain: '15', td: '14' },
    [{ d: '2026-12-10', w: 1250, l: 39, h: 27.5 }], true);
  Logger.log('Berhasil menulis ke spreadsheet: ' + ss_().getUrl() + ' (' + r.stamp + ')');
}

function sheet_(name, header) {
  const ss = ss_();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    try {
      sh = ss.insertSheet(name);
      sh.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold');
      sh.setFrozenRows(1);
    } catch (e) {
      // Permintaan lain sudah membuat sheet yang sama pada saat bersamaan
      sh = ss.getSheetByName(name);
      if (!sh) throw e;
    }
  }
  if (name === SHEET_UKUR && String(sh.getRange(1, 2).getValue()) === 'Tanggal') migrasiUkur_(sh);
  // Sheet versi lama: tambahkan judul kolom yang baru (data lama tidak diubah)
  if (sh.getLastColumn() < header.length) {
    sh.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold');
  }
  return sh;
}

/**
 * Sheet "Pengukuran" versi lama belum punya kolom "Nama pasien". Kolom disisipkan di sebelah No. RM,
 * lalu nama diisi dari sheet "Pasien". Dijalankan sekali; kunci mencegah penyisipan ganda.
 * Catatan: jangan dipanggil dari dalam savePatient (yang sudah memegang kunci); savePatient memanggil
 * sheet_(SHEET_UKUR, ...) lebih dulu sebelum mengambil kunci.
 */
function migrasiUkur_(sh) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    if (String(sh.getRange(1, 2).getValue()) !== 'Tanggal') return; // sudah dimigrasi oleh proses lain
    sh.insertColumnAfter(1);
    const sp = ss_().getSheetByName(SHEET_PASIEN);
    const nama = {};
    if (sp && sp.getLastRow() > 1) {
      sp.getRange(2, 1, sp.getLastRow() - 1, NCOL_P).getValues().forEach(r => {
        nama[nk_(r[0]) + '|' + nk_(r[COL_BK_P])] = String(r[1]);
      });
    }
    const n = sh.getLastRow() - 1;
    if (n > 0) {
      const d = sh.getRange(2, 1, n, 7).getValues(); // RM, (kosong), Tanggal, BB, PB, LK, Bayi ke-
      const names = d.map(r => [nama[nk_(r[0]) + '|' + nk_(r[6])] || '']);
      sh.getRange(2, 2, n, 1).setNumberFormat('@');
      sh.getRange(2, 2, n, 1).setValues(names);
    }
    sh.getRange(1, 1, 1, NCOL_U).setValues([HDR_UKUR]).setFontWeight('bold');
  } finally {
    lock.releaseLock();
  }
}

/** Penyeragaman No. RM dan "Bayi ke-": spasi dan tanda "|" dibuang, huruf besar. */
function nk_(v) {
  return String(v == null ? '' : v).replace(/[\s|]/g, '').toUpperCase();
}

function toText_(v) {
  return v instanceof Date
    ? Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd')
    : String(v == null ? '' : v);
}

/** Daftar pasien tersimpan (terbaru di atas) untuk pilihan "Pasien tersimpan". */
function listPatients() {
  const sh = sheet_(SHEET_PASIEN, HDR_PASIEN);
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, NCOL_P).getValues()
    .filter(r => String(r[0]).trim() !== '')
    .map(r => ({ rm: nk_(r[0]), nm: String(r[1]), bk: nk_(r[COL_BK_P]), t: String(r[COL_STAMP]) }))
    .sort((a, b) => (a.t < b.t ? 1 : -1))
    .map(x => ({ rm: x.rm, nm: x.nm, bk: x.bk }));
}

/** Mencari pasien berdasarkan sebagian nama atau No. RM (tidak peka huruf besar/kecil). Maksimal 20 hasil. */
function searchPatients(q) {
  q = String(q || '').trim().toLowerCase();
  if (!q) return [];
  const qn = nk_(q).toLowerCase();
  const sh = sheet_(SHEET_PASIEN, HDR_PASIEN);
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, NCOL_P).getValues()
    .filter(r => String(r[0]).trim() !== '' &&
      (nk_(r[0]).toLowerCase().indexOf(qn) >= 0 || String(r[1]).toLowerCase().indexOf(q) >= 0))
    .map(r => ({ rm: nk_(r[0]), nm: String(r[1]), bk: nk_(r[COL_BK_P]), dob: toText_(r[3]), t: String(r[COL_STAMP]) }))
    .sort((a, b) => (a.t < b.t ? 1 : -1))
    .slice(0, 20)
    .map(x => ({ rm: x.rm, nm: x.nm, bk: x.bk, dob: x.dob }));
}

/** Memuat semua isian formulir dan riwayat pengukuran satu bayi (No. RM + Bayi ke-). */
function getPatient(rm, bk) {
  rm = nk_(rm); bk = nk_(bk);
  const sp = sheet_(SHEET_PASIEN, HDR_PASIEN);
  const n = sp.getLastRow() - 1;
  if (n < 1) return null;
  const row = sp.getRange(2, 1, n, NCOL_P).getValues()
    .find(r => nk_(r[0]) === rm && nk_(r[COL_BK_P]) === bk);
  if (!row) return null;
  const f = {};
  KEYS.forEach((k, i) => { f[k] = toText_(row[i]); });
  f.rm = rm;
  f.bk = bk;

  const su = sheet_(SHEET_UKUR, HDR_UKUR);
  const m = su.getLastRow() - 1;
  const log = m < 1 ? [] : su.getRange(2, 1, m, NCOL_U).getValues()
    .filter(r => nk_(r[0]) === rm && nk_(r[6]) === bk)
    .map(r => ({ d: toText_(r[2]), w: +r[3] || 0, l: +r[4] || 0, h: +r[5] || 0 }))
    .sort((a, b) => (a.d < b.d ? -1 : 1));
  return { f: f, log: log };
}

/**
 * Menyimpan (upsert) semua isian formulir dan riwayat pengukuran satu bayi.
 * Kunci = No. RM + "Bayi ke-". Bila kunci sudah ada atas NAMA yang berbeda dan force != true,
 * data TIDAK ditimpa dan fungsi mengembalikan {status:'conflict', ...} agar aplikasi meminta konfirmasi.
 * Semua teks disimpan sebagai teks biasa, sehingga isi yang diawali "=" tidak dibaca sebagai rumus.
 */
function savePatient(f, log, force) {
  const rm = nk_(f && f.rm);
  const bk = nk_(f && f.bk);
  if (!rm) throw new Error('No. rekam medis belum diisi.');
  log = Array.isArray(log) ? log : [];

  sheet_(SHEET_UKUR, HDR_UKUR); // migrasi sheet lama (bila perlu) sebelum mengambil kunci di bawah
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');

    // --- Sheet Pasien: cari baris dengan kunci yang sama ---
    const sp = sheet_(SHEET_PASIEN, HDR_PASIEN);
    const n = sp.getLastRow() - 1;
    const vals = n > 0 ? sp.getRange(2, 1, n, NCOL_P).getValues() : [];
    let target = 0, ada = null;
    for (let i = 0; i < vals.length; i++) {
      if (nk_(vals[i][0]) === rm && nk_(vals[i][COL_BK_P]) === bk) { target = i + 2; ada = vals[i]; break; }
    }
    if (ada && !force) {
      const lama = String(ada[1]).trim().toLowerCase();
      const baru = String((f && f.nm) || '').trim().toLowerCase();
      if (lama && lama !== baru) {
        return { status: 'conflict', rm: rm, bk: bk, nm: String(ada[1]), dob: toText_(ada[3]) };
      }
    }
    if (!target) target = Math.max(sp.getLastRow(), 1) + 1;
    const rowVals = KEYS.map(k => String(k === 'rm' ? rm : (f[k] == null ? '' : f[k])))
      .concat([stamp, bk]);
    const rg = sp.getRange(target, 1, 1, NCOL_P);
    rg.setNumberFormat('@');
    rg.setValues([rowVals]);

    // --- Sheet Pengukuran: ganti semua baris milik bayi ini ---
    const su = sheet_(SHEET_UKUR, HDR_UKUR);
    const m = su.getLastRow() - 1;
    const others = m < 1 ? [] : su.getRange(2, 1, m, NCOL_U).getValues()
      .filter(r => String(r[0]).trim() !== '' && !(nk_(r[0]) === rm && nk_(r[6]) === bk))
      .map(r => { const x = r.slice(); x[0] = String(r[0]); x[1] = String(r[1]); x[2] = toText_(r[2]); x[6] = nk_(r[6]); return x; });
    const v_ = x => (x === undefined || x === null ? '' : x);
    const nama = String((f && f.nm) || '');
    const mine = log.map(e => [rm, nama, String(e.d), +e.w || '', +e.l || '', +e.h || '', bk,
      v_(e.pma), v_(e.xc), v_(e.zw), v_(e.zl), v_(e.zh), v_(e.zwl), v_(e.zs)]);
    const all = others.concat(mine);
    if (m > 0) su.getRange(2, 1, m, NCOL_U).clearContent();
    if (all.length) {
      su.getRange(2, 1, all.length, 3).setNumberFormat('@');
      su.getRange(2, 7, all.length, 1).setNumberFormat('@');
      su.getRange(2, 1, all.length, NCOL_U).setValues(all);
    }
    return { status: 'ok', stamp: stamp, rm: rm, bk: bk };
  } finally {
    lock.releaseLock();
  }
}
