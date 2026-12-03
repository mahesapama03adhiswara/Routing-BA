/**
 * Routing Berita Acara — API Google Apps Script untuk halaman di GitHub Pages.
 * Google Spreadsheet dipakai sebagai database.
 *
 * Sheet yang dibuat otomatis:
 *   BA       satu baris per Berita Acara
 *   Langkah  satu baris per penandatangan (urutan routing)
 *   Riwayat  catatan setiap perpindahan, lengkap dengan akun pencatat
 *   Rekap    ringkasan siap pakai (status, posisi, total hari, dst.), dibuat ulang tiap ada perubahan
 *
 * Copyright (c) 2026 mahesapamaadhiswara@gmail.com
 */

var SH = { BA: 'BA', STEP: 'Langkah', LOG: 'Riwayat', REKAP: 'Rekap' };
var COLS = {
  BA: ['id', 'noBA', 'judul', 'jenis', 'periode', 'tglBA', 'kontraktor', 'owner', 'nilai', 'pic', 'contoh', 'createdAt', 'diubahOleh', 'diubahPada'],
  STEP: ['baId', 'urutan', 'party', 'jabatan', 'nama', 'status', 'tglTerima', 'tglTTD', 'tglKembali', 'catatan'],
  LOG: ['baId', 'waktu', 'tanggal', 'teks', 'oleh']
};
var STATUS_OK = ['menunggu', 'diproses', 'ttd', 'revisi'];

/* ---------- titik masuk: API JSON untuk halaman di GitHub Pages ---------- */

var AUTH_OK_ = false;
var ACTOR_ = '';

function doGet() {
  return json_({ ok: true, data: 'Routing BA API aktif' });
}

function doPost(e) {
  var req;
  try { req = JSON.parse(e.postData.contents); }
  catch (err) { return json_({ ok: false, error: 'Permintaan tidak valid.' }); }
  return handle_(req);
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function handle_(req) {
  try {
    var tok = PropertiesService.getScriptProperties().getProperty('API_TOKEN') || '';
    if (!tok) throw new Error('API_TOKEN belum diatur di Properti skrip.');
    if (String(req.token || '') !== tok) { Utilities.sleep(900); throw new Error('Kata sandi salah.'); }
    AUTH_OK_ = true;
    ACTOR_ = String(req.actor || '').replace(/[\r\n]+/g, ' ').slice(0, 60);
    var API = { apiInfo: apiInfo, apiList: apiList, apiSave: apiSave, apiSaveMany: apiSaveMany, apiDelete: apiDelete, apiPdfBA: apiPdfBA, apiPdfRekap: apiPdfRekap };
    var fn = API[req.action];
    if (!fn) throw new Error('Aksi tidak dikenal.');
    var args = Array.isArray(req.args) ? req.args.slice(0, 3) : [];
    return json_({ ok: true, data: fn.apply(null, args) });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Routing BA')
    .addItem('Siapkan sheet (jalankan sekali)', 'setup')
    .addItem('Perbarui sheet Rekap', 'rebuildRekap_')
    .addToUi();
}

/** Jalankan SEKALI dari editor Apps Script: menyimpan ID spreadsheet dan membuat semua sheet. */
function setup() {
  var active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) PropertiesService.getScriptProperties().setProperty('SPREADSHEET_ID', active.getId());
  sheet_('BA'); sheet_('STEP'); sheet_('LOG');
  rebuildRekap_();
}

/* ---------- API untuk halaman (google.script.run) ---------- */

function apiInfo() {
  check_();
  return ss_().getUrl();
}

function apiList() {
  check_();
  return JSON.stringify(assemble_());
}

function apiSave(json) {
  check_();
  return saveAndReturn_([JSON.parse(json)]);
}

/** Simpan banyak BA sekaligus (satu kunci, satu kali pembaruan Rekap). Maksimal 100 BA per kiriman. */
function apiSaveMany(json) {
  check_();
  var list = JSON.parse(json);
  if (!Array.isArray(list) || list.length < 1) throw new Error('Tidak ada BA untuk disimpan.');
  if (list.length > 100) throw new Error('Maksimal 100 BA per kiriman.');
  return saveAndReturn_(list);
}

function saveAndReturn_(list) {
  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    saveBatch_(list);
  } finally {
    lock.releaseLock();
  }
  var ids = {};
  list.forEach(function (b) { ids[b.id] = true; });
  return JSON.stringify(assemble_().filter(function (x) { return ids[x.id]; }));
}

function validBA_(b) {
  if (!/^[A-Za-z0-9_-]{1,60}$/.test(String(b.id || ''))) throw new Error('ID BA tidak valid.');
  if (!String(b.noBA || '').trim() || !String(b.judul || '').trim()) throw new Error('No. BA dan perihal wajib diisi.');
  if (!Array.isArray(b.steps) || b.steps.length < 1 || b.steps.length > 30) throw new Error('Jumlah penandatangan harus 1 sampai 30.');
}

/** Ganti semua baris milik sekumpulan BA (kolom pertama = kunci) dengan baris baru, ditulis sekali. */
function replaceMany_(key, ids, newRows) {
  var sh = sheet_(key), n = COLS[key].length, last = sh.getLastRow(), keep = [];
  if (last > 1) {
    keep = sh.getRange(2, 1, last - 1, n).getValues().filter(function (r) { return !ids[str_(r[0])]; });
  }
  var all = keep.concat(newRows).map(function (r) {
    return r.map(function (v) { return v == null ? '' : String(v); });
  });
  if (last > 1) sh.getRange(2, 1, last - 1, n).clearContent();
  if (all.length) sh.getRange(2, 1, all.length, n).setValues(all);
}

function saveBatch_(list) {
  var who = ACTOR_ || 'tanpa nama', now = new Date().toISOString();
  var ids = {}, seen = {};
  list.forEach(function (b) {
    validBA_(b);
    var k = String(b.noBA).trim().toLowerCase();
    if (seen[k]) throw new Error('No. BA ganda dalam kiriman: ' + b.noBA);
    seen[k] = b.id; ids[b.id] = true;
  });
  readRows_('BA').forEach(function (r) {
    var k = r.noBA.toLowerCase();
    if (seen[k] && seen[k] !== r.id) throw new Error('No. BA sudah dipakai BA lain: ' + r.noBA);
  });

  var oldBy = {};
  readRows_('LOG').forEach(function (r) { if (ids[r.baId]) oldBy[r.baId + '|' + r.waktu + '|' + r.teks] = r.oleh; });

  var baRows = [], stRows = [], lgRows = [];
  list.forEach(function (b) {
    baRows.push([b.id, b.noBA, b.judul, b.jenis, b.periode, b.tglBA, b.kontraktor, b.owner,
      b.nilai, b.pic, b.contoh ? 'ya' : '', b.createdAt || now, who, now]);
    b.steps.forEach(function (s, i) {
      stRows.push([b.id, i + 1, s.party === 'Owner' ? 'Owner' : 'Kontraktor', s.jabatan, s.nama,
        STATUS_OK.indexOf(s.status) >= 0 ? s.status : 'menunggu', s.tglTerima, s.tglTTD, s.tglKembali, s.catatan]);
    });
    (b.log || []).slice(0, 60).forEach(function (l) {
      lgRows.push([b.id, l.t, l.d, l.text, oldBy[b.id + '|' + l.t + '|' + l.text] || who]);
    });
  });
  replaceMany_('BA', ids, baRows);
  replaceMany_('STEP', ids, stRows);
  replaceMany_('LOG', ids, lgRows);
  rebuildRekap_();
}

function apiDelete(id) {
  check_();
  id = String(id || '');
  if (!/^[A-Za-z0-9_-]{1,60}$/.test(id)) throw new Error('ID BA tidak valid.');
  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    replaceRows_('BA', id, []);
    replaceRows_('STEP', id, []);
    replaceRows_('LOG', id, []);
    rebuildRekap_();
  } finally {
    lock.releaseLock();
  }
  return true;
}

/* ---------- akses ---------- */

/** Setiap API hanya jalan setelah kata sandi (Script property API_TOKEN) diperiksa di handle_. */
function check_() {
  if (!AUTH_OK_) throw new Error('Tidak diizinkan.');
}

/* ---------- akses sheet ---------- */

function ss_() {
  var id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  var active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  throw new Error('Jalankan fungsi setup sekali dari editor Apps Script.');
}

function sheet_(key) {
  var s = ss_(), name = SH[key], sh = s.getSheetByName(name);
  if (!sh) {
    var cols = COLS[key];
    sh = s.insertSheet(name);
    sh.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight('bold').setBackground('#E8EDEF');
    sh.setFrozenRows(1);
    sh.getRange(1, 1, sh.getMaxRows(), cols.length).setNumberFormat('@'); // teks polos: tanggal tidak berubah format
  }
  return sh;
}

function str_(v) {
  if (v == null) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') {
    return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return String(v);
}

function readRows_(key) {
  var sh = sheet_(key), last = sh.getLastRow(), cols = COLS[key];
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, cols.length).getValues()
    .filter(function (r) { return str_(r[0]) !== ''; })
    .map(function (r) {
      var o = {};
      cols.forEach(function (c, i) { o[c] = str_(r[i]); });
      return o;
    });
}

/** Hapus semua baris milik satu BA (kolom pertama = kunci), lalu tulis baris baru. */
function replaceRows_(key, baId, newRows) {
  var sh = sheet_(key), n = COLS[key].length, last = sh.getLastRow(), keep = [];
  if (last > 1) {
    keep = sh.getRange(2, 1, last - 1, n).getValues().filter(function (r) { return str_(r[0]) !== baId; });
  }
  var all = keep.concat(newRows).map(function (r) {
    return r.map(function (v) { return v == null ? '' : String(v); });
  });
  if (last > 1) sh.getRange(2, 1, last - 1, n).clearContent();
  if (all.length) sh.getRange(2, 1, all.length, n).setValues(all);
}

function assemble_() {
  var steps = {}, logs = {};
  readRows_('STEP').forEach(function (r) { (steps[r.baId] = steps[r.baId] || []).push(r); });
  readRows_('LOG').forEach(function (r) { (logs[r.baId] = logs[r.baId] || []).push(r); });
  return readRows_('BA').map(function (b) {
    return {
      id: b.id, noBA: b.noBA, judul: b.judul, jenis: b.jenis, periode: b.periode, tglBA: b.tglBA,
      kontraktor: b.kontraktor, owner: b.owner, nilai: b.nilai, pic: b.pic, contoh: b.contoh === 'ya',
      createdAt: b.createdAt,
      steps: (steps[b.id] || []).sort(function (a, c) { return Number(a.urutan) - Number(c.urutan); }).map(function (r) {
        return { party: r.party, jabatan: r.jabatan, nama: r.nama, status: r.status,
          tglTerima: r.tglTerima, tglTTD: r.tglTTD, tglKembali: r.tglKembali, catatan: r.catatan };
      }),
      log: (logs[b.id] || []).sort(function (a, c) { return a.waktu < c.waktu ? 1 : -1; }).map(function (r) {
        return { t: r.waktu, d: r.tanggal, text: r.teks, oleh: r.oleh };
      })
    };
  });
}

/* ---------- sheet Rekap ---------- */

function utc_(s) { var p = String(s).split('-'); return Date.UTC(+p[0], +p[1] - 1, +p[2]); }
function days_(a, b) { return Math.round((utc_(b) - utc_(a)) / 86400000); }

function rebuildRekap_() {
  var s = ss_(), sh = s.getSheetByName(SH.REKAP) || s.insertSheet(SH.REKAP);
  sh.clear();
  var tz = Session.getScriptTimeZone();
  var today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  var head = ['No. BA', 'Perihal', 'Jenis', 'Periode', 'Kontraktor', 'Owner', 'Nilai/Volume', 'Tanggal Kirim', 'Status',
    'Posisi Saat Ini', 'Hari di Posisi', 'Tanggal Selesai', 'Total Hari', 'Hari di Kontraktor', 'Hari di Owner',
    'Kali Dikembalikan', 'TTD Selesai', 'Jumlah TTD'];

  var rows = assemble_().map(function (b) {
    var kon = 0, own = 0, signed = 0, cur = -1;
    b.steps.forEach(function (st, i) {
      if (st.status === 'ttd') signed++;
      if (cur < 0 && st.status !== 'ttd') cur = i;
      if (st.tglTerima && st.tglTTD) {
        var n = Math.max(0, days_(st.tglTerima, st.tglTTD));
        if (st.party === 'Owner') own += n; else kon += n;
      }
    });
    var fin = cur < 0 && b.steps.length > 0;
    var first = b.steps[0], last = b.steps[b.steps.length - 1];
    var mulai = first ? first.tglTerima : '';
    var selesai = fin && last ? last.tglTTD : '';
    var total = fin && mulai && selesai ? days_(mulai, selesai) : '';
    var cs = cur >= 0 ? b.steps[cur] : null;
    var since = cs ? (cs.status === 'revisi' ? (cs.tglKembali || cs.tglTerima) : cs.tglTerima) : '';
    var age = cs && since ? Math.max(0, days_(since, today)) : '';
    var rev = b.log.filter(function (l) { return String(l.text).indexOf('Dikembalikan') === 0; }).length;
    return [b.noBA, b.judul, b.jenis, b.periode, b.kontraktor, b.owner, b.nilai, mulai,
      fin ? 'Selesai' : (cs && cs.status === 'revisi' ? 'Dikembalikan' : 'Berjalan'),
      cs ? cs.party + ' - ' + cs.jabatan + (cs.nama ? ' (' + cs.nama + ')' : '') : 'Selesai',
      age, selesai, total, kon, own, rev, signed, b.steps.length];
  });

  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#E8EDEF');
  if (rows.length) sh.getRange(2, 1, rows.length, head.length).setValues(rows);
  sh.setFrozenRows(1);
  sh.autoResizeColumns(1, head.length);
}
