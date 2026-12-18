// ============================================================
// KOL & AFFILIATE DASHBOARD - Code.gs (template multi-toko)
// Backend Apps Script untuk dashboard kreator/afiliasi TikTok Shop.
// Satu deployment = satu toko. Semua pengaturan per toko ada di sheet Config:
//   internal_account : username akun seller toko ini (boleh lebih dari satu baris)
//   drive_folder     : ID folder Drive tempat file ekspor Seller Center ditaruh
//   funnel_spreadsheet (opsional): ID spreadsheet funnel bila order summary
//                      ingin diambil dari sheet Riwayat; kosongkan bila tidak punya,
//                      order otomatis fallback ke data per video Materi Campaign.
//  - Auto-scan folder Drive tiap 15 menit (.xlsx dan Google Sheets)
//  - Header dinormalisasi (huruf, spasi, NBSP)
//  - Filter video: posting di rentang nama file ATAU ada metrik > 0
//  - Dedup: satu baris per video_id per file
//  - Migrasi data lama di tempat, aman dijalankan ulang
//  - Cache laporan, invalidasi otomatis saat ada impor
//  - Kreator affiliator dihitung dari sheet Creator
// ============================================================

const SHEET_CREATOR = 'Creator';
const SHEET_VIDEO   = 'Video';
const SHEET_PERF    = 'Performance_Snapshot';
const SHEET_PRODUCT = 'Product_Snapshot';
const SHEET_CONFIG  = 'Config';
const SHEET_LOG     = 'Import_Log';

const CONFIG_DRIVE     = 'drive_folder';
const CUTOFF_YMD       = '2026-01-01';
const PPN              = 1.11;
const SCAN_MAX_MS      = 5 * 60 * 1000;
const CHUNK            = 40000;
const MET              = ['biaya','gmv','order','impression','click'];
const SCAN_HEADER_ROWS = 15;

const HEADERS = {
  [SHEET_CREATOR]: ['username','platform','level_creator','pic','status','tanggal_bergabung','catatan'],
  [SHEET_VIDEO]:   ['video_id','username','judul_video','tanggal_posting'],
  [SHEET_PERF]:    ['snapshot_id','video_id','produk_id','username','file_date','bulan','tgl_posting',
                    'biaya','gmv','order','impression','click','ctr','ctor','vtr2s','vtr6s'],
  [SHEET_PRODUCT]: ['snapshot_id','produk_id','nama','file_date','gmv_seller','gmv_affil'],
  [SHEET_CONFIG]:  ['tipe','nilai','label'],
  [SHEET_LOG]:     ['filename','file_date_start','file_date_end','bulan','range_days','imported_at','jenis','file_id','status','pesan']
};

const COL_A = {
  video_id:'ID video', produk_id:'ID produk', judul:'Judul video', username:'Nama pengguna',
  biaya:'Biaya', gmv:'Penghasilan bruto', order:'Pesanan SKU', tgl_posting:'Waktu posting',
  impression:'Impresi iklan produk', click:'Jumlah klik iklan produk',
  ctr:'Rasio klik iklan produk', ctor:'Tingkat konversi iklan',
  vtr2s:'Rasio tayang video iklan 2 detik', vtr6s:'Rasio tayang video iklan 6 detik'
};
const COL_B = { nama:'Nama', produk_id:'ID Produk', gmv_seller:'GMV video penjual', gmv_affil:'GMV video Afiliasi' };
// GMV TOTAL (langsung + tidak langsung).
// Dipakai bila kolomnya ada di file B; bila tidak ada, fallback ke kolom langsung COL_B.
const COL_B_TOTAL = { gmv_seller:'GMV dari video penjual', gmv_affil:'GMV dari video afiliasi' };

// Peta nama header ter-normalisasi -> nama kanonik
const CANON = {};
Object.values(COL_A).concat(Object.values(COL_B), Object.values(COL_B_TOTAL)).forEach(n => { CANON[normH(n)] = n; });

// ============================================================
// TANGGAL
// ============================================================
function pad2(n){ return n < 10 ? '0' + n : '' + n; }
function fmtDate(d){ return d.getFullYear() + '-' + pad2(d.getMonth() + 1) + '-' + pad2(d.getDate()); }
function ymd(v){
  if (v === '' || v === null || v === undefined) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') return isNaN(v) ? '' : fmtDate(v);
  const s = String(v).trim();
  const m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return m[0];
  const d = new Date(s);
  return isNaN(d) ? '' : fmtDate(d);
}
function dateFromYmd(s, endOfDay){
  const m = String(s).match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (!m) return null;
  const d = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  if (endOfDay) d.setHours(23, 59, 59, 999);
  return d;
}
function keyOf(v){
  const d = (Object.prototype.toString.call(v) === '[object Date]') ? v : new Date(v);
  return isNaN(d) ? '' : fmtDate(d);
}

// ============================================================
// SETUP (database baru saja)
// ============================================================
function setupSheets(){
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cr = ss.getSheetByName(SHEET_CREATOR);
  if (cr && cr.getLastRow() > 1) {
    ui.alert('Database sudah berisi data. Setup dibatalkan.\nGunakan Reset database jika memang ingin mulai dari nol.');
    return;
  }
  Object.entries(HEADERS).forEach(([name, h]) => {
    const sh = ss.getSheetByName(name) || ss.insertSheet(name);
    if (name === SHEET_CONFIG) {
      if (sh.getLastRow() === 0) {
        writeHeader(sh, h);
        sh.getRange(2, 1, 3, 3).setValues([
          ['internal_account', 'username.akun.seller', 'GANTI: username TikTok akun seller toko ini'],
          [CONFIG_DRIVE, '', 'ID folder Drive'],
          ['funnel_spreadsheet', '', 'OPSIONAL: ID spreadsheet funnel (sheet Riwayat), kosongkan bila tidak ada']
        ]);
      }
      return;
    }
    sh.clearContents();
    writeHeader(sh, h);
  });
  lockTextColumns(ss);
  ui.alert('Setup selesai.\nLangkah berikut: Atur folder Drive, lalu Pasang auto-scan.');
}
function writeHeader(sh, h){
  const r = sh.getRange(1, 1, 1, h.length);
  r.setValues([h]);
  r.setBackground('#14181F').setFontColor('#FFFFFF').setFontWeight('bold');
  sh.setFrozenRows(1);
}
function lockTextColumns(ss){
  const shLog = ss.getSheetByName(SHEET_LOG);
  if (shLog) shLog.getRange(2, 2, shLog.getMaxRows() - 1, 3).setNumberFormat('@');
  const shPerf = ss.getSheetByName(SHEET_PERF);
  if (shPerf) shPerf.getRange(2, 5, shPerf.getMaxRows() - 1, 2).setNumberFormat('@');
  const shProd = ss.getSheetByName(SHEET_PRODUCT);
  if (shProd) shProd.getRange(2, 4, shProd.getMaxRows() - 1, 1).setNumberFormat('@');
}

// ============================================================
// MIGRASI DATA LAMA (aman dijalankan ulang)
// ============================================================
function migrasiDataLama(){
  const ui = SpreadsheetApp.getUi();
  const c = ui.alert('Migrasi data lama',
    'Rapikan Performance_Snapshot (satu baris per video per file, buang baris nol di luar tanggal posting) dan Import_Log.\n\nSudah buat salinan spreadsheet?',
    ui.ButtonSet.YES_NO);
  if (c !== ui.Button.YES) return;

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // Import_Log: tambah kolom file_id, status, pesan. Baris yang sudah format baru tidak diubah.
  const shLog = ss.getSheetByName(SHEET_LOG);
  const L = shLog.getDataRange().getValues().slice(1).filter(r => r[0]);
  const endOf = {};
  L.forEach(r => { if (String(r[6]) === 'A') endOf[ymd(r[1])] = ymd(r[2]); });
  const logBaru = L.map(r => [
    r[0], r[1], r[2], r[3], r[4], r[5], r[6],
    r[7] || '',
    r[8] || 'ok',
    r[9] || ''
  ]);
  writeHeader(shLog, HEADERS[SHEET_LOG]);
  shLog.getRange(2, 1, Math.max(shLog.getMaxRows() - 1, 1), 10).clearContent();
  if (logBaru.length) shLog.getRange(2, 1, logBaru.length, 10).setValues(logBaru);

  // Performance_Snapshot: dedup + filter
  const sh = ss.getSheetByName(SHEET_PERF);
  const d = sh.getDataRange().getValues();
  if (d.length < 2) {
    bumpCacheVersion();
    ui.alert('Import_Log dirapikan. Performance_Snapshot kosong.');
    return;
  }
  const H = d[0], ix = n => H.indexOf(n);
  const agg = {}, keys = [];
  d.slice(1).forEach(r => {
    const fd = ymd(r[ix('file_date')]);
    if (!fd) return;
    const vid = String(r[ix('video_id')]);
    const tgl = ymd(r[ix('tgl_posting')]);
    const end = endOf[fd] || fd;
    const m = {};
    MET.forEach(k => { m[k] = toNum(r[ix(k)]); });
    const perf = MET.some(k => m[k] > 0);
    const inRange = !!tgl && tgl >= fd && tgl <= end;
    if (!perf && !inRange) return;
    const key = fd + '|' + vid;
    if (!agg[key]) {
      agg[key] = r.slice();
      MET.forEach(k => { agg[key][ix(k)] = m[k]; });
      keys.push(key);
    } else {
      MET.forEach(k => { agg[key][ix(k)] += m[k]; });
    }
  });
  const out = keys.map(k => agg[k]);
  sh.getRange(2, 1, d.length - 1, H.length).clearContent();
  if (out.length) sh.getRange(2, 1, out.length, H.length).setValues(out);

  bumpCacheVersion();
  ui.alert('Migrasi selesai.\nPerformance_Snapshot: ' + (d.length - 1) + ' -> ' + out.length + ' baris.');
}

// ============================================================
// FOLDER DRIVE & TRIGGER
// ============================================================
function configRows(){
  return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_CONFIG).getDataRange().getValues().slice(1);
}
function getDriveFolderId(){
  const row = configRows().find(r => String(r[0]) === CONFIG_DRIVE);
  return row ? String(row[1]).trim() : '';
}
function setDriveFolder(){
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('Folder Drive', 'Tempel link atau ID folder tempat file diletakkan:', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const id = extractFileId(r.getResponseText());
  if (!id) { ui.alert('Link/ID folder tidak valid.'); return; }
  try { DriveApp.getFolderById(id); }
  catch (e) { ui.alert('Folder tidak bisa diakses: ' + e.message); return; }
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_CONFIG);
  const data = sh.getDataRange().getValues();
  const idx = data.findIndex((row, i) => i > 0 && String(row[0]) === CONFIG_DRIVE);
  if (idx > 0) sh.getRange(idx + 1, 2).setValue(id);
  else sh.appendRow([CONFIG_DRIVE, id, 'ID folder Drive']);
  ui.alert('Folder tersimpan.');
}
function pasangTrigger(){
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'autoScanDrive') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('autoScanDrive').timeBased().everyMinutes(15).create();
  SpreadsheetApp.getUi().alert('Auto-scan aktif, jalan tiap 15 menit.');
}

// ============================================================
// SCAN DRIVE
// ============================================================
// Dipanggil trigger (tanpa UI)
function autoScanDrive(){
  scanDrive_();
}
// Dipanggil dari menu (dengan UI)
function manualScanDrive(){
  const ui = SpreadsheetApp.getUi();
  const r = scanDrive_();
  if (r.status === 'busy') ui.alert('Scan sedang berjalan. Coba lagi sebentar.');
  else if (r.status === 'nofolder') ui.alert('Folder belum diatur. Jalankan Atur folder Drive dulu.');
  else ui.alert('Scan selesai.\nDiproses: ' + r.n + ' file.\nSisa: ' + r.sisa + ' file (lanjut di run berikutnya).');
}
function scanDrive_(){
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return { status: 'busy' };
  try {
    const folderId = getDriveFolderId();
    if (!folderId) return { status: 'nofolder' };

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const shLog = ss.getSheetByName(SHEET_LOG);
    const logRows = shLog.getDataRange().getValues().slice(1);
    const doneId = new Set(logRows.map(r => String(r[7])).filter(Boolean));
    const doneName = new Set(logRows.filter(r => String(r[8]) === 'ok').map(r => String(r[0])));

    const todo = [];
    const it = DriveApp.getFolderById(folderId).getFiles();
    while (it.hasNext()) {
      const f = it.next();
      const nm = f.getName();
      const bisa = /\.xlsx$/i.test(nm) || f.getMimeType() === MimeType.GOOGLE_SHEETS;
      if (bisa && !doneId.has(f.getId()) && !doneName.has(nm)) todo.push(f);
    }
    todo.sort((a, b) => a.getName() < b.getName() ? -1 : 1);

    const started = Date.now();
    let n = 0;
    for (const f of todo) {
      if (Date.now() - started > SCAN_MAX_MS) break;
      processDriveFile(f, ss, shLog);
      n++;
    }
    if (n) bumpCacheVersion();
    return { status: 'ok', n: n, sisa: todo.length - n };
  } finally {
    lock.releaseLock();
  }
}

function processDriveFile(file, ss, shLog){
  const id = file.getId(), name = file.getName();
  try {
    const picked = pickSheet(file);
    if (picked.jenis === 'A') importFileA(ss, name, id, picked.values, shLog);
    else importFileB(ss, name, id, picked.values, shLog);
  } catch (err) {
    // Dicatat supaya tidak diulang tiap 15 menit. Untuk coba lagi: hapus baris file ini di Import_Log.
    logRow(shLog, name, null, 'E', id, 'error', err.message);
  }
}

// Cari sheet yang berisi data A atau B. Membaca semua sheet di file.
function pickSheet(file){
  const all = allSheetValues(file);
  for (const v of all) {
    if (!v || v.length < 2) continue;
    canonHeaders(v);
    const j = detectJenis(v);
    if (j) return { values: v, jenis: j };
  }
  const info = all.map(v => (v && v[0])
    ? v[0].slice(0, 4).map(c => String(c)).join(' | ')
    : '(kosong)').join(' ## ');
  throw new Error(('Jenis tidak dikenali. Jumlah sheet: ' + all.length + '. Baris 1: ' + info).substring(0, 400));
}

// Ambil nilai semua sheet. xlsx dikonversi sementara ke Google Sheets, lalu dihapus.
function allSheetValues(file){
  if (file.getMimeType() === MimeType.GOOGLE_SHEETS) {
    return SpreadsheetApp.openById(file.getId()).getSheets().map(s => s.getDataRange().getValues());
  }
  const tmp = Drive.Files.insert({ title: '_temp_kol_import', mimeType: MimeType.GOOGLE_SHEETS }, file.getBlob(), { convert: true });
  try {
    return SpreadsheetApp.openById(tmp.id).getSheets().map(s => s.getDataRange().getValues());
  } finally {
    try { DriveApp.getFileById(tmp.id).setTrashed(true); } catch (e) {}
  }
}

function normH(s){
  return String(s == null ? '' : s).replace(/\u00A0/g, ' ').replace(/\s+/g, ' ').trim().toLowerCase();
}
function canonHeaders(values){
  for (let i = 0; i < Math.min(SCAN_HEADER_ROWS, values.length); i++) {
    values[i] = (values[i] || []).map(c => {
      if (typeof c !== 'string') return c;
      const k = normH(c);
      return CANON[k] !== undefined ? CANON[k] : c;
    });
  }
  return values;
}
function detectJenis(values){
  const top = values.slice(0, SCAN_HEADER_ROWS);
  const adaHeader = must => top.some(row => {
    const r = (row || []).map(c => String(c).trim());
    return must.every(h => r.indexOf(h) >= 0);
  });
  if (adaHeader([COL_A.video_id, COL_A.username])) return 'A';
  if (adaHeader([COL_B.gmv_seller, COL_B.gmv_affil])) return 'B';
  return null;
}
function findHeaderRow(values, mustHave){
  for (let i = 0; i < Math.min(SCAN_HEADER_ROWS, values.length); i++) {
    const row = (values[i] || []).map(c => String(c).trim());
    if (mustHave.every(h => row.indexOf(h) >= 0)) return i;
  }
  return -1;
}

// ============================================================
// IMPOR A (Creatives / Materi Campaign per video)
// ============================================================
function importFileA(ss, name, id, values, shLog){
  const meta = parseRangeA(name);
  if (!meta) throw new Error('Nama file harus memuat dua tanggal YYYYMMDD dengan pemisah "-". Contoh: Materi Campaign 20261203_-_20261203.xlsx');

  const chk = checkRange(shLog, 'A', meta);
  if (chk.action === 'reject') { logRow(shLog, name, meta, 'R', id, 'reject', chk.msg); return; }
  if (chk.action === 'replace') {
    deleteRowsByFileDate(SHEET_PERF, meta.start);
    deleteLogByRange('A', meta.start, meta.end, shLog);
  }

  const hIdx = findHeaderRow(values, [COL_A.video_id, COL_A.username]);
  if (hIdx < 0) throw new Error('Header File A tidak ditemukan.');
  const headers = values[hIdx].map(h => String(h).trim());
  const idx = {};
  Object.entries(COL_A).forEach(([k, n]) => { idx[k] = headers.indexOf(n); });
  const g = (row, k) => (idx[k] >= 0 && row[idx[k]] != null) ? row[idx[k]] : '';

  // 1. Filter + dedup per video_id dalam file ini
  const agg = {};
  values.slice(hIdx + 1).forEach(row => {
    const videoId = String(g(row, 'video_id')).trim();
    const username = String(g(row, 'username')).trim();
    if (!videoId || !username) return;
    const tglPost = g(row, 'tgl_posting');
    const tglS = ymd(tglPost);
    if (tglS && tglS < CUTOFF_YMD) return;

    const m = {
      biaya: toNum(g(row, 'biaya')), gmv: toNum(g(row, 'gmv')), order: toNum(g(row, 'order')),
      impression: toNum(g(row, 'impression')), click: toNum(g(row, 'click'))
    };
    const adaPerform = MET.some(k => m[k] > 0);
    const dalamRentang = !!tglS && tglS >= meta.start && tglS <= meta.end;
    if (!adaPerform && !dalamRentang) return;

    if (!agg[videoId]) {
      agg[videoId] = {
        produk: String(g(row, 'produk_id')).trim(), username,
        judul: String(g(row, 'judul')).substring(0, 200), tglPost, tglS, m,
        ctr: toNum(g(row, 'ctr')), ctor: toNum(g(row, 'ctor')),
        vtr2s: toNum(g(row, 'vtr2s')), vtr6s: toNum(g(row, 'vtr6s'))
      };
    } else {
      MET.forEach(k => { agg[videoId].m[k] += m[k]; });
    }
  });

  // 2. Tulis ke sheet
  const shCreator = ss.getSheetByName(SHEET_CREATOR);
  const shVideo   = ss.getSheetByName(SHEET_VIDEO);
  const shPerf    = ss.getSheetByName(SHEET_PERF);
  const existingCreators = getColSet(shCreator, 0);
  const existingVideos   = getColSet(shVideo, 0);
  const earliest = creatorEarliestMap(shCreator);

  const newC = [], newV = [], snaps = [];
  Object.entries(agg).forEach(([videoId, a]) => {
    const tglD = a.tglS ? dateFromYmd(a.tglS) : null;
    if (tglD && (!earliest[a.username] || tglD < earliest[a.username])) earliest[a.username] = tglD;
    if (!existingCreators.has(a.username)) {
      newC.push([a.username, 'TikTok', '', '', 'Aktif', tglD || dateFromYmd(meta.start), 'Auto-import']);
      existingCreators.add(a.username);
    }
    if (!existingVideos.has(videoId)) {
      newV.push([videoId, a.username, a.judul, a.tglPost]);
      existingVideos.add(videoId);
    }
    snaps.push([
      Utilities.getUuid(), videoId, a.produk, a.username, meta.start, meta.bulan, a.tglPost,
      a.m.biaya, a.m.gmv, a.m.order, a.m.impression, a.m.click,
      a.ctr, a.ctor, a.vtr2s, a.vtr6s
    ]);
  });

  if (newC.length) appendRows(shCreator, newC);
  if (newV.length) appendRows(shVideo, newV);
  if (snaps.length) appendRows(shPerf, snaps);
  updateCreatorJoinDates(earliest);

  const ket = snaps.length + ' video tersimpan, ' + newC.length + ' kreator baru';
  logRow(shLog, name, meta, 'A', id, 'ok', (chk.action === 'replace' ? 'Diganti. ' : '') + ket);
}

// ============================================================
// IMPOR B (product_list)
// ============================================================
function importFileB(ss, name, id, values, shLog){
  const a1 = String((values[0] || [])[0] || '');
  const meta = parseRangeB(a1);
  if (!meta) throw new Error('Sel A1 tidak memuat tanggal. Format: "Tanggal analisis: dd/mm/yyyy~dd/mm/yyyy".');

  const chk = checkRange(shLog, 'B', meta);
  if (chk.action === 'reject') { logRow(shLog, name, meta, 'R', id, 'reject', chk.msg); return; }
  if (chk.action === 'replace') {
    deleteRowsByFileDate(SHEET_PRODUCT, meta.start);
    deleteLogByRange('B', meta.start, meta.end, shLog);
  }

  const hIdx = findHeaderRow(values, [COL_B.gmv_seller, COL_B.gmv_affil]);
  if (hIdx < 0) throw new Error('Kolom GMV tidak ditemukan di file B.');
  const headers = values[hIdx].map(h => String(h).trim());
  const iNama = headers.indexOf(COL_B.nama), iProd = headers.indexOf(COL_B.produk_id);
  // Utamakan GMV total (langsung + tidak langsung);
  // fallback ke GMV langsung bila kolom total tidak ada di file lama.
  const iSTotal = headers.indexOf(COL_B_TOTAL.gmv_seller);
  const iATotal = headers.indexOf(COL_B_TOTAL.gmv_affil);
  const iS = iSTotal >= 0 ? iSTotal : headers.indexOf(COL_B.gmv_seller);
  const iA = iATotal >= 0 ? iATotal : headers.indexOf(COL_B.gmv_affil);
  const basisGMV = (iSTotal >= 0 && iATotal >= 0) ? 'total' : 'langsung';

  const agg = {};
  values.slice(hIdx + 1).forEach(row => {
    const nama = iNama >= 0 ? String(row[iNama]).trim() : '';
    const pid  = iProd >= 0 ? String(row[iProd]).trim() : '';
    if (!nama && !pid) return;
    const s = toNum(row[iS]), a = toNum(row[iA]);
    if (s === 0 && a === 0) return;
    const key = pid || nama;
    if (!agg[key]) agg[key] = { pid, nama, s: 0, a: 0 };
    agg[key].s += s;
    agg[key].a += a;
  });

  const rows = Object.values(agg).map(p => [Utilities.getUuid(), p.pid, p.nama.substring(0, 200), meta.start, p.s, p.a]);
  const shProd = ss.getSheetByName(SHEET_PRODUCT);
  if (rows.length) appendRows(shProd, rows);

  const totS = rows.reduce((t, r) => t + r[4], 0), totA = rows.reduce((t, r) => t + r[5], 0);
  logRow(shLog, name, meta, 'B', id, 'ok',
    (chk.action === 'replace' ? 'Diganti. ' : '') + rows.length + ' produk. GMV seller ' +
    rupiahRingkas(totS) + ', affiliator ' + rupiahRingkas(totA) + ' (basis ' + basisGMV + ')');
}

// ============================================================
// VALIDASI RENTANG & LOG
// ============================================================
function checkRange(shLog, jenis, meta){
  const rows = shLog.getDataRange().getValues().slice(1)
    .filter(r => String(r[6]) === jenis && String(r[8]) === 'ok');
  const identical = rows.some(r => ymd(r[1]) === meta.start && ymd(r[2]) === meta.end);
  const o = rows.find(r => {
    const s = ymd(r[1]), e = ymd(r[2]);
    if (!s || !e || (s === meta.start && e === meta.end)) return false;
    return meta.start <= e && meta.end >= s;
  });
  if (o) return { action: 'reject', msg:
    'Ditolak. Rentang ' + meta.start + ' s/d ' + meta.end + ' beririsan dengan ' +
    ymd(o[1]) + ' s/d ' + ymd(o[2]) + ' (' + o[0] + ').' };
  return { action: identical ? 'replace' : 'add' };
}
function logRow(sh, name, meta, jenis, id, status, pesan){
  sh.appendRow([
    name,
    meta ? meta.start : '', meta ? meta.end : '', meta ? meta.bulan : '', meta ? meta.rangeDays : '',
    new Date(), jenis, id, status, pesan || ''
  ]);
}

// ============================================================
// PARSE TANGGAL NAMA FILE & A1
// ============================================================
function parseRangeA(filename){
  const m = String(filename).match(/(\d{8})[\s_]*[-\u2013][\s_]*(\d{8})/);
  if (!m) return null;
  const toIso = s => s.slice(0, 4) + '-' + s.slice(4, 6) + '-' + s.slice(6, 8);
  const start = toIso(m[1]), end = toIso(m[2]);
  const ds = dateFromYmd(start), de = dateFromYmd(end);
  if (!ds || !de) return null;
  return { start, end, rangeDays: Math.round((de - ds) / 86400000) + 1, bulan: start.slice(0, 7) };
}
function parseRangeB(a1){
  const m = String(a1).match(/(\d{2})\/(\d{2})\/(\d{4}).*?(\d{2})\/(\d{2})\/(\d{4})/);
  if (!m) return null;
  const start = m[3] + '-' + m[2] + '-' + m[1];
  const end   = m[6] + '-' + m[5] + '-' + m[4];
  const ds = dateFromYmd(start), de = dateFromYmd(end);
  if (!ds || !de) return null;
  return { start, end, rangeDays: Math.round((de - ds) / 86400000) + 1, bulan: start.slice(0, 7) };
}
function extractFileId(url){
  const m = String(url).match(/[-\w]{25,}/);
  return m ? m[0] : null;
}

// ============================================================
// HAPUS & TULIS HELPER
// ============================================================
function deleteRowsByFileDate(sheetName, fileDate){
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  const data = sh.getDataRange().getValues();
  if (data.length < 2) return;
  const fIdx = data[0].indexOf('file_date');
  const keep = data.slice(1).filter(r => ymd(r[fIdx]) !== fileDate);
  sh.getRange(2, 1, data.length - 1, data[0].length).clearContent();
  if (keep.length) sh.getRange(2, 1, keep.length, data[0].length).setValues(keep);
}
function deleteLogByRange(jenis, start, end, sh){
  const data = sh.getDataRange().getValues();
  if (data.length < 2) return;
  const keep = data.slice(1).filter(r =>
    r[0] && !(String(r[6]) === jenis && ymd(r[1]) === start && ymd(r[2]) === end));
  sh.getRange(2, 1, data.length - 1, data[0].length).clearContent();
  if (keep.length) sh.getRange(2, 1, keep.length, data[0].length).setValues(keep);
}
function creatorEarliestMap(sh){
  const map = {};
  const d = sh.getDataRange().getValues();
  if (d.length < 2) return map;
  const tI = d[0].indexOf('tanggal_bergabung');
  d.slice(1).forEach(r => {
    const u = String(r[0]).trim(), t = r[tI];
    if (!u || !t) return;
    const x = new Date(t);
    if (!isNaN(x)) map[u] = x;
  });
  return map;
}
function updateCreatorJoinDates(map){
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_CREATOR);
  const data = sh.getDataRange().getValues();
  if (data.length < 2) return;
  const uI = data[0].indexOf('username'), tI = data[0].indexOf('tanggal_bergabung');
  const col = data.slice(1).map(r => [map[String(r[uI]).trim()] || r[tI]]);
  sh.getRange(2, tI + 1, col.length, 1).setValues(col);
}
function getColSet(sheet, colIdx){
  return new Set(sheet.getDataRange().getValues().slice(1)
    .map(r => String(r[colIdx]).trim()).filter(Boolean));
}
function appendRows(sheet, rows){
  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
}

// ============================================================
// CACHE
// ============================================================
function bumpCacheVersion(){
  PropertiesService.getScriptProperties().setProperty('cache_ver', String(Date.now()));
}
function cacheVersion(){
  return PropertiesService.getScriptProperties().getProperty('cache_ver') || '0';
}
function cachePutLarge(key, obj){
  try {
    const s = JSON.stringify(obj), n = Math.ceil(s.length / CHUNK), map = {};
    for (let i = 0; i < n; i++) map[key + '#' + i] = s.substr(i * CHUNK, CHUNK);
    map[key + '#n'] = String(n);
    CacheService.getScriptCache().putAll(map, 21600);
  } catch (e) {}
}
function cacheGetLarge(key){
  try {
    const cache = CacheService.getScriptCache();
    const n = Number(cache.get(key + '#n'));
    if (!n) return null;
    const keys = [];
    for (let i = 0; i < n; i++) keys.push(key + '#' + i);
    const got = cache.getAll(keys);
    if (keys.some(k => got[k] == null)) return null;
    return JSON.parse(keys.map(k => got[k]).join(''));
  } catch (e) { return null; }
}

// ============================================================
// API — doGet
// ============================================================
function doGet(e){
  const p = (e && e.parameter) ? e.parameter : {};
  try {
    let data;
    const action = p.action || 'report';
    if (action === 'videos') data = getVideos(p.start, p.end, p.username || null);
    else if (action === 'bootstrap') data = getBootstrap();
    else data = getReport(p.start, p.end);
    return json({ ok: true, data: data });
  } catch (err) {
    return json({ ok: false, error: err.message });
  }
}
function json(obj){
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function getBootstrap(){
  const dates = allFileDates();
  return {
    min: dates.length ? dates[0] : null,
    max: dates.length ? dates[dates.length - 1] : null,
    internal: internalSet().size,
    has_A: sheetHasData(SHEET_PERF),
    has_B: sheetHasData(SHEET_PRODUCT)
  };
}
function sheetHasData(name){
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  return !!sh && sh.getLastRow() > 1;
}
function allFileDates(){
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const set = new Set();
  [SHEET_PERF, SHEET_PRODUCT].forEach(name => {
    const sh = ss.getSheetByName(name);
    if (!sh || sh.getLastRow() < 2) return;
    const fCol = HEADERS[name].indexOf('file_date') + 1;
    sh.getRange(2, fCol, sh.getLastRow() - 1, 1).getValues().forEach(r => {
      const d = ymd(r[0]);
      if (d) set.add(d);
    });
  });
  return [...set].sort();
}
function internalSet(){
  return new Set(configRows()
    .filter(r => String(r[0]) === 'internal_account')
    .map(r => String(r[1]).trim().toLowerCase().replace(/^@/, ''))
    .filter(u => u && u !== 'username.akun.seller'));
}
// Input manual akun seller toko ini lewat menu. Username disimpan sebagai
// baris internal_account di sheet Config; boleh lebih dari satu akun.
function tambahAkunSeller(){
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('Akun seller',
    'Ketik username TikTok akun seller toko ini (tanpa @).\n' +
    'Video dari akun ini dihitung sebagai Video Seller, bukan afiliasi.\n' +
    'Jalankan menu ini lagi untuk menambah akun seller kedua.',
    ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const username = r.getResponseText().trim().toLowerCase().replace(/^@/, '');
  if (!username) { ui.alert('Username kosong.'); return; }
  if (internalSet().has(username)) { ui.alert(username + ' sudah terdaftar sebagai akun seller.'); return; }
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_CONFIG);
  const data = sh.getDataRange().getValues();
  const idxPlaceholder = data.findIndex((row, i) =>
    i > 0 && String(row[0]) === 'internal_account' &&
    String(row[1]).trim().toLowerCase() === 'username.akun.seller');
  if (idxPlaceholder > 0) sh.getRange(idxPlaceholder + 1, 1, 1, 3).setValues([['internal_account', username, 'Akun seller']]);
  else sh.appendRow(['internal_account', username, 'Akun seller']);
  bumpCacheVersion();
  ui.alert('Akun seller tersimpan: ' + username +
    '\n\nDaftar akun seller sekarang:\n' + [...internalSet()].join('\n'));
}
function resolveRange(start, end, dates){
  dates = dates || allFileDates();
  const s = ymd(start) || (dates.length ? dates[0] : '2026-01-01');
  const e = ymd(end)   || (dates.length ? dates[dates.length - 1] : s);
  return { s, e };
}

function readA(s, e){
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_PERF);
  const last = sh.getLastRow();
  if (last < 2) return [];
  const H = HEADERS[SHEET_PERF];
  const c = {
    video_id: H.indexOf('video_id'), username: H.indexOf('username'),
    file_date: H.indexOf('file_date'), tgl_posting: H.indexOf('tgl_posting'),
    biaya: H.indexOf('biaya'), gmv: H.indexOf('gmv'), order: H.indexOf('order'),
    impression: H.indexOf('impression'), click: H.indexOf('click')
  };
  const minC = Math.min.apply(null, Object.values(c));
  const maxC = Math.max.apply(null, Object.values(c));
  const data = sh.getRange(2, minC + 1, last - 1, maxC - minC + 1).getValues();
  const g = (row, k) => row[c[k] - minC];
  const out = [];
  for (let i = 0; i < data.length; i++) {
    const r = data[i];
    const fd = ymd(g(r, 'file_date'));
    if (!fd || fd < s || fd > e) continue;
    out.push({
      file_date: fd,
      video_id: String(g(r, 'video_id')),
      username: String(g(r, 'username')).trim(),
      tgl_posting: ymd(g(r, 'tgl_posting')),
      biaya: toNum(g(r, 'biaya')) * PPN,
      gmv: toNum(g(r, 'gmv')),
      order: toNum(g(r, 'order')),
      impression: toNum(g(r, 'impression')),
      click: toNum(g(r, 'click'))
    });
  }
  return out;
}
function readB(s, e){
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_PRODUCT);
  const data = sh.getDataRange().getValues();
  if (data.length < 2) return [];
  const H = data[0], i = {};
  HEADERS[SHEET_PRODUCT].forEach(k => { i[k] = H.indexOf(k); });
  const out = [];
  data.slice(1).forEach(r => {
    const fd = ymd(r[i.file_date]);
    if (!fd || fd < s || fd > e) return;
    out.push({ file_date: fd, gmv_seller: toNum(r[i.gmv_seller]), gmv_affil: toNum(r[i.gmv_affil]) });
  });
  return out;
}

// ============================================================
// ORDER DARI SPREADSHEET FUNNEL (OPSIONAL)
// Bila Config funnel_spreadsheet diisi, order summary diambil dari sheet
// Riwayat spreadsheet itu agar sama persis dengan dashboard funnel toko:
// Video Seller -> order_seller, Video Afiliasi -> order_affil.
// Bila Riwayat tidak terbaca / tidak ada data pada rentang ini, return null
// dan pemanggil memakai fallback order per video dari file Materi Campaign.
// ============================================================
const FUNNEL_SHEET = 'Riwayat';
function funnelSpreadsheetId(){
  const row = configRows().find(r => String(r[0]) === 'funnel_spreadsheet');
  return row ? String(row[1] || '').trim() : '';
}

function ymdFunnel(v){
  if (Object.prototype.toString.call(v) === '[object Date]') return isNaN(v) ? '' : fmtDate(v);
  const s = String(v == null ? '' : v).trim();
  let m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return m[0];
  m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/); // dd/mm/yyyy
  if (m) return m[3] + '-' + pad2(+m[2]) + '-' + pad2(+m[1]);
  return '';
}
function readFunnelOrder(s, e){
  try {
    const fid = funnelSpreadsheetId();
    if (!fid) return null;
    const sh = SpreadsheetApp.openById(fid).getSheetByName(FUNNEL_SHEET);
    if (!sh) return null;
    const data = sh.getDataRange().getValues();
    if (data.length < 2) return null;
    const H = data[0].map(h => String(h).trim());
    const iTgl = H.indexOf('Tanggal'), iKanal = H.indexOf('Kanal'), iOrder = H.indexOf('Order');
    if (iTgl < 0 || iKanal < 0 || iOrder < 0) return null;
    let seller = 0, affil = 0, ada = false;
    data.slice(1).forEach(r => {
      const kanal = String(r[iKanal]).trim();
      if (kanal !== 'Video Seller' && kanal !== 'Video Afiliasi') return;
      const fd = ymdFunnel(r[iTgl]);
      if (!fd || fd < s || fd > e) return;
      ada = true;
      if (kanal === 'Video Seller') seller += toNum(r[iOrder]);
      else affil += toNum(r[iOrder]);
    });
    return ada ? { seller: seller, affil: affil } : null;
  } catch (err) {
    return null;
  }
}

function getReport(start, end){
  const key = 'rep|' + cacheVersion() + '|' + (ymd(start) || '') + '|' + (ymd(end) || '');
  const hit = cacheGetLarge(key);
  if (hit) return hit;
  const data = buildReport(start, end);
  cachePutLarge(key, data);
  return data;
}

function kreatorAffilTotal(end, internal){
  const d = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_CREATOR).getDataRange().getValues();
  if (d.length < 2) return 0;
  const tI = d[0].indexOf('tanggal_bergabung');
  let n = 0;
  d.slice(1).forEach(r => {
    const u = String(r[0]).trim();
    if (!u || internal.has(u.toLowerCase())) return;
    const t = ymd(r[tI]);
    if (t && t > end) return;
    n++;
  });
  return n;
}

function buildReport(start, end){
  const allDates = allFileDates();
  const R = resolveRange(start, end, allDates);
  const internal = internalSet();
  const isSeller = u => internal.has(String(u).toLowerCase());
  const A = readA(R.s, R.e), B = readB(R.s, R.e);

  let gmvSeller = 0, gmvAffil = 0;
  B.forEach(b => { gmvSeller += b.gmv_seller; gmvAffil += b.gmv_affil; });
  const gmvTotal = gmvSeller + gmvAffil;

  let spendSeller = 0, spendAffil = 0, orderSeller = 0, orderAffil = 0;
  const byVideo = {};
  A.forEach(r => {
    if (isSeller(r.username)) { spendSeller += r.biaya; orderSeller += r.order; }
    else { spendAffil += r.biaya; orderAffil += r.order; }
    if (!byVideo[r.video_id]) byVideo[r.video_id] = {
      video_id: r.video_id, username: r.username, tgl_posting: r.tgl_posting,
      gmv: 0, biaya: 0, order: 0, impression: 0, click: 0
    };
    const v = byVideo[r.video_id];
    v.gmv += r.gmv; v.biaya += r.biaya; v.order += r.order; v.impression += r.impression; v.click += r.click;
  });
  // Order summary dari spreadsheet funnel bila dikonfigurasi;
  // fallback order per video Materi Campaign bila tidak ada/tidak terbaca.
  const fo = readFunnelOrder(R.s, R.e);
  if (fo) { orderSeller = fo.seller; orderAffil = fo.affil; }
  const spendTotal = spendSeller + spendAffil;
  const orderTotal = orderSeller + orderAffil;

  const videos = Object.values(byVideo);
  videos.forEach(v => {
    v.roi = v.biaya > 0 ? v.gmv / v.biaya : 0;
    v.ctr = v.impression > 0 ? v.click / v.impression : 0;
    v.ctor = v.click > 0 ? v.order / v.click : 0;
    v.aktif = v.impression > 0 || v.order > 0 || v.biaya > 0;
  });
  const activeVideos = videos.filter(v => v.aktif);

  const byCreator = {};
  videos.forEach(v => {
    if (!byCreator[v.username]) byCreator[v.username] = {
      username: v.username, gmv: 0, biaya: 0, order: 0, impression: 0, click: 0, aktif: false
    };
    const c = byCreator[v.username];
    c.gmv += v.gmv; c.biaya += v.biaya; c.order += v.order; c.impression += v.impression; c.click += v.click;
    if (v.aktif) c.aktif = true;
  });
  const creators = Object.values(byCreator);
  creators.forEach(c => {
    c.roi = c.biaya > 0 ? c.gmv / c.biaya : 0;
    c.ctr = c.impression > 0 ? c.click / c.impression : 0;
  });

  const affilCumTotal = kreatorAffilTotal(R.e, internal);
  const affilActive = creators.filter(c => c.aktif && !isSeller(c.username)).length;

  const dtS = dateFromYmd(R.s), dtE = dateFromYmd(R.e, true);
  let vtSeller = 0, vtAffil = 0;
  const vtHarian = {};
  videos.forEach(v => {
    if (!v.tgl_posting) return;
    const d = dateFromYmd(v.tgl_posting);
    if (!d || d < dtS || d > dtE) return;
    const sel = isSeller(v.username);
    if (sel) vtSeller++; else vtAffil++;
    if (!vtHarian[v.tgl_posting]) vtHarian[v.tgl_posting] = { date: v.tgl_posting, seller: 0, affil: 0 };
    if (sel) vtHarian[v.tgl_posting].seller++; else vtHarian[v.tgl_posting].affil++;
  });

  const gmvByDate = {};
  B.forEach(b => { gmvByDate[b.file_date] = (gmvByDate[b.file_date] || 0) + b.gmv_seller + b.gmv_affil; });
  const days = [];
  for (let d = new Date(dtS); d <= dtE; d.setDate(d.getDate() + 1)) days.push(keyOf(d));
  const trendGMV = days.map(k => ({ date: k, gmv: gmvByDate[k] || 0 }));
  const vtHarianArr = days.map(k => vtHarian[k] || { date: k, seller: 0, affil: 0 });

  const activeCreators = creators.filter(c => c.aktif);
  const leaderGMV = activeCreators.slice().sort((a, b) => b.gmv - a.gmv).slice(0, 10).map(pickCreator);
  const leaderROI = activeCreators.filter(c => c.biaya > 0).sort((a, b) => b.roi - a.roi).slice(0, 10).map(pickCreator);
  const topVideos = activeVideos.slice().sort((a, b) => b.gmv - a.gmv).slice(0, 10).map(v => ({
    video_id: v.video_id, username: v.username, tgl_posting: v.tgl_posting,
    gmv: v.gmv, order: v.order, roi: v.roi, ctr: v.ctr, ctor: v.ctor, impression: v.impression
  }));
  const allVideoList = videos.map(v => ({
    video_id: v.video_id, username: v.username, tgl_posting: v.tgl_posting,
    gmv: v.gmv, spend: v.biaya, order: v.order, roi: v.roi, ctr: v.ctr, ctor: v.ctor, impression: v.impression
  })).sort((a, b) => b.gmv - a.gmv);

  const ratio = (n, d) => d > 0 ? n / d : 0;
  return {
    range: { start: R.s, end: R.e },
    kpi: {
      rasio_biaya: ratio(spendTotal, gmvTotal),
      rasio_biaya_seller: ratio(spendSeller, gmvSeller),
      rasio_biaya_affil: ratio(spendAffil, gmvAffil),
      gmv_total: gmvTotal, gmv_seller: gmvSeller, gmv_affil: gmvAffil,
      spend_total: spendTotal, spend_seller: spendSeller, spend_affil: spendAffil,
      order_total: orderTotal, order_seller: orderSeller, order_affil: orderAffil,
      vt_total: vtSeller + vtAffil, vt_seller: vtSeller, vt_affil: vtAffil,
      kreator_affil_total: affilCumTotal, kreator_affil_aktif: affilActive,
      konten_aktif: activeVideos.length
    },
    trendGMV, vtHarian: vtHarianArr, leaderGMV, leaderROI, topVideos,
    videos: allVideoList,
    bounds: {
      min: allDates.length ? allDates[0] : null,
      max: allDates.length ? allDates[allDates.length - 1] : null
    }
  };
}
function pickCreator(c){
  return { username: c.username, gmv: c.gmv, biaya: c.biaya, order: c.order, roi: c.roi, ctr: c.ctr, impression: c.impression };
}

function getVideos(start, end, username){
  const R = resolveRange(start, end);
  const A = readA(R.s, R.e);
  const uLow = username ? String(username).toLowerCase().trim() : null;
  const byVideo = {};
  A.forEach(r => {
    if (uLow && r.username.toLowerCase() !== uLow) return;
    if (!byVideo[r.video_id]) byVideo[r.video_id] = {
      video_id: r.video_id, username: r.username, tgl_posting: r.tgl_posting,
      gmv: 0, biaya: 0, order: 0, impression: 0, click: 0
    };
    const v = byVideo[r.video_id];
    v.gmv += r.gmv; v.biaya += r.biaya; v.order += r.order; v.impression += r.impression; v.click += r.click;
  });
  return Object.values(byVideo).map(v => ({
    video_id: v.video_id, username: v.username, tgl_posting: v.tgl_posting,
    gmv: v.gmv, spend: v.biaya, order: v.order,
    roi: v.biaya > 0 ? v.gmv / v.biaya : 0,
    ctr: v.impression > 0 ? v.click / v.impression : 0,
    ctor: v.click > 0 ? v.order / v.click : 0,
    impression: v.impression
  })).sort((a, b) => b.gmv - a.gmv);
}

// ============================================================
// DIAGNOSA
// ============================================================
function buildCoverage(){
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const byDate = {};
  const ensure = d => byDate[d] || (byDate[d] = { aRows: 0, aSpend: 0, bRows: 0, bSeller: 0, bAffil: 0 });
  const shA = ss.getSheetByName(SHEET_PERF);
  if (shA && shA.getLastRow() > 1) {
    const data = shA.getDataRange().getValues(), H = data[0];
    const fI = H.indexOf('file_date'), biI = H.indexOf('biaya');
    data.slice(1).forEach(r => {
      const d = ymd(r[fI]);
      if (!d) return;
      const o = ensure(d); o.aRows++; o.aSpend += toNum(r[biI]) * PPN;
    });
  }
  const shB = ss.getSheetByName(SHEET_PRODUCT);
  if (shB && shB.getLastRow() > 1) {
    const data = shB.getDataRange().getValues(), H = data[0];
    const fI = H.indexOf('file_date'), sI = H.indexOf('gmv_seller'), aI = H.indexOf('gmv_affil');
    data.slice(1).forEach(r => {
      const d = ymd(r[fI]);
      if (!d) return;
      const o = ensure(d); o.bRows++; o.bSeller += toNum(r[sI]); o.bAffil += toNum(r[aI]);
    });
  }
  return byDate;
}
function showCoverage(){
  const byDate = buildCoverage();
  const dates = Object.keys(byDate).sort();
  let totS = 0, totA = 0, aDates = 0, bDates = 0;
  const rows = dates.map(d => {
    const o = byDate[d];
    if (o.aRows) aDates++;
    if (o.bRows) bDates++;
    totS += o.bSeller; totA += o.bAffil;
    const warn = (o.aRows > 0 && o.bRows === 0) ? ' style="background:#FBE9E7"' : '';
    return '<tr' + warn + '><td>' + d + '</td><td class="n">' + (o.aRows || '') + '</td>' +
      '<td class="n">' + (o.bRows || '<b>0</b>') + '</td>' +
      '<td class="n">' + rupiahRingkas(o.bSeller) + '</td><td class="n">' + rupiahRingkas(o.bAffil) + '</td></tr>';
  }).join('');
  const html = HtmlService.createHtmlOutput(
    '<style>body{font-family:system-ui,sans-serif;padding:16px;color:#14181F;font-size:13px}' +
    'h3{margin:0 0 4px;font-size:15px}p{color:#5D6672;margin:0 0 12px;line-height:1.5}' +
    'table{border-collapse:collapse;width:100%;font-size:12px}' +
    'th,td{border-bottom:1px solid #E3E6EA;padding:5px 8px;text-align:left;white-space:nowrap}' +
    'th{color:#5D6672;font-weight:600}.n{text-align:right}b{color:#9A3412}</style>' +
    '<h3>Cakupan data per tanggal file</h3>' +
    '<p>Tanggal dengan data A: <b>' + aDates + '</b> &middot; dengan data B: <b>' + bDates + '</b><br>' +
    'Total GMV B seller ' + rupiahRingkas(totS) + ' &middot; affiliator ' + rupiahRingkas(totA) + '</p>' +
    '<table><thead><tr><th>Tanggal</th><th class="n">Baris A</th><th class="n">Baris B</th>' +
    '<th class="n">GMV seller</th><th class="n">GMV affil</th></tr></thead><tbody>' + rows + '</tbody></table>'
  ).setWidth(560).setHeight(480);
  SpreadsheetApp.getUi().showModalDialog(html, 'Cek cakupan data');
}

// ============================================================
// RESET (hapus semua data, Config tidak)
// ============================================================
function resetDatabase(){
  const ui = SpreadsheetApp.getUi();
  const c = ui.alert('Reset database',
    'Isi Creator, Video, Performance_Snapshot, Product_Snapshot, Import_Log akan dihapus. Config tidak.\n\nLanjutkan?',
    ui.ButtonSet.YES_NO);
  if (c !== ui.Button.YES) return;
  resetDatabaseCore();
  ui.alert('Database direset. Scan Drive untuk impor ulang.');
}
function resetDatabaseCore(){
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  [SHEET_CREATOR, SHEET_VIDEO, SHEET_PERF, SHEET_PRODUCT, SHEET_LOG].forEach(name => {
    const sh = ss.getSheetByName(name);
    if (!sh) return;
    sh.clearContents();
    writeHeader(sh, HEADERS[name]);
  });
  lockTextColumns(ss);
  bumpCacheVersion();
}

// ============================================================
// MENU
// ============================================================
function onOpen(){
  SpreadsheetApp.getUi().createMenu('KOL Dashboard')
    .addItem('Tambah akun seller', 'tambahAkunSeller')
    .addItem('Atur folder Drive', 'setDriveFolder')
    .addItem('Pasang auto-scan (15 menit)', 'pasangTrigger')
    .addItem('Scan Drive sekarang', 'manualScanDrive')
    .addSeparator()
    .addItem('Migrasi data lama', 'migrasiDataLama')
    .addSeparator()
    .addItem('Buka dashboard', 'openDashboard')
    .addItem('Cek cakupan data', 'showCoverage')
    .addSeparator()
    .addItem('Siapkan database (baru)', 'setupSheets')
    .addItem('Reset database', 'resetDatabase')
    .addToUi();
}
function openDashboard(){
  const url = ScriptApp.getService().getUrl();
  SpreadsheetApp.getUi().showModalDialog(
    HtmlService.createHtmlOutput('<p style="font-family:system-ui;font-size:13px">Membuka dashboard di tab baru.</p>' +
      '<script>window.open("' + url + '","_blank");google.script.host.close();<\/script>'),
    'Buka dashboard');
}

// ============================================================
// HELPER
// ============================================================
function rupiahRingkas(n){
  n = Number(n) || 0;
  if (n >= 1e9) return 'Rp' + (n / 1e9).toFixed(2) + 'M';
  if (n >= 1e6) return 'Rp' + (n / 1e6).toFixed(2) + 'jt';
  if (n >= 1e3) return 'Rp' + Math.round(n / 1e3) + 'rb';
  return 'Rp' + Math.round(n);
}
function toNum(val){
  if (val === '' || val === null || val === undefined) return 0;
  if (typeof val === 'number') return isNaN(val) ? 0 : val;
  const raw = String(val).trim();
  const isPct = raw.indexOf('%') >= 0;
  let s = raw.replace(/[^\d.,\-]/g, '');
  if (!s || s === '-') return 0;
  const neg = s.charAt(0) === '-';
  if (neg) s = s.slice(1);
  let n;
  if (isPct) {
    s = s.split(',').join('');
    n = parseFloat(s);
  } else {
    const lc = s.lastIndexOf(',');
    if (lc >= 0) {
      s = s.slice(0, lc).split('.').join('').split(',').join('') + '.' + s.slice(lc + 1).replace(/[^\d]/g, '');
    } else {
      s = s.split('.').join('');
    }
    n = parseFloat(s);
  }
  if (isNaN(n)) return 0;
  return neg ? -n : n;
}