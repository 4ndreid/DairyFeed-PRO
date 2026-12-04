/**
 * DairyFeed Pro — Backend (Google Apps Script)
 * 1. Buka spreadsheet Master → Extensions → Apps Script → tempel kode ini → Save
 * 2. Deploy → New deployment → Web app | Execute as: Me | Access: Anyone
 * 3. Salin URL /exec → tempel ke konstanta API di index.html
 * Setiap ubah kode: Deploy → Manage deployments → Edit → New version.
 * Parameter: ?days=30 (rentang tren harian)  |  ?refresh=1 (abaikan cache 5 menit)
 */
const SHEETS = ['Input_Date','Distribusi','Populasi','Livestock','DIM','Intake','Tonase AFI','DMI','ADM',
  'Milk Quality','Nutrisi TMR','Feed Cost','Feed Efficiency','Waste','Stock Bahan Kering',
  'Stock Silase Bungker','Pemakaian Harian Silase','Produksi Harian Silase','Log Kedatangan Bahan Kering','P2H'];
const SNAPSHOT = ['Livestock','DIM','Stock Bahan Kering','Stock Silase Bungker','Nutrisi TMR']; // tidak difilter tanggal
const BIG = ['Livestock','DIM','Populasi'];     // data per-ekor: batas baris lebih besar
const MAX_ROWS = 1500, MAX_BIG = 5000, CACHE_SEC = 300, CHUNK = 90000;
const BAD = /^(Loading\.\.\.|#REF!|#DIV\/0!|#N\/A|#VALUE!|#NAME\?|#ERROR!|#NUM!)$/;

function doGet(e) {
  const p = (e && e.parameter) || {};
  const days = Math.min(Math.max(+p.days || 30, 1), 365);
  const key = 'dfp_' + days, cache = CacheService.getScriptCache();
  let json = p.refresh ? null : readCache_(cache, key);
  if (!json) {
    try { json = JSON.stringify(build_(days)); writeCache_(cache, key, json); }
    catch (err) { json = JSON.stringify({ ok: false, error: String(err.message || err) }); }
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

function build_(days) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const since = new Date(Date.now() - days * 864e5);
  const out = { ok: true, updated: new Date().toISOString(), days: days, sheets: {} };
  SHEETS.forEach(function (n) {
    try { out.sheets[n] = read_(ss.getSheetByName(n), since, n); }
    catch (err) { out.sheets[n] = { h: [], r: [], err: String(err) }; }
  });
  return out;
}

function read_(sh, since, name) {
  if (!sh) return { h: [], r: [] };
  const lc = sh.getLastColumn(); let lr = sh.getLastRow();
  if (lr < 2 || !lc) return { h: [], r: [] };
  const a = sh.getRange(1, 1, lr, 1).getValues();           // abaikan baris kosong hasil IMPORTRANGE
  while (lr > 1 && a[lr - 1][0] === '') lr--;
  const hv = sh.getRange(1, 1, Math.min(lr, 6), lc).getValues();
  let hi = hv.findIndex(function (r) { return r.filter(function (c) { return c !== ''; }).length >= Math.min(3, lc); });
  if (hi < 0) hi = 0;
  const h = hv[hi].map(function (x, i) { return String(x || 'Kolom ' + (i + 1)).trim(); });
  const n = lr - hi - 1, cap = BIG.indexOf(name) >= 0 ? MAX_BIG : MAX_ROWS, take = Math.min(n, cap);
  if (take < 1) return { h: h, r: [] };
  const vals = sh.getRange(lr - take + 1, 1, take, lc).getValues();
  const di = h.findIndex(function (x) { return /tgl|tanggal|date/i.test(x); });
  const filter = di >= 0 && SNAPSHOT.indexOf(name) < 0;
  const rows = [];
  vals.forEach(function (r) {
    if (!r.some(function (c) { return c !== ''; })) return;
    if (filter && r[di] instanceof Date && r[di] < since) return;
    rows.push(r.map(function (c) {
      if (c instanceof Date) return Utilities.formatDate(c, Session.getScriptTimeZone(), 'yyyy-MM-dd');
      return typeof c === 'string' && BAD.test(c.trim()) ? '' : c;
    }));
  });
  return { h: h, r: rows };
}

// CacheService maksimal ±100KB per key → pecah jadi beberapa potongan
function writeCache_(cache, key, json) {
  try {
    const parts = Math.ceil(json.length / CHUNK), obj = {};
    for (let i = 0; i < parts; i++) obj[key + '_' + i] = json.substr(i * CHUNK, CHUNK);
    obj[key + '_n'] = String(parts);
    cache.putAll(obj, CACHE_SEC);
  } catch (e) { /* cache gagal → abaikan, data tetap terkirim */ }
}
function readCache_(cache, key) {
  const n = +cache.get(key + '_n'); if (!n) return null;
  const keys = []; for (let i = 0; i < n; i++) keys.push(key + '_' + i);
  const got = cache.getAll(keys); let s = '';
  for (let i = 0; i < n; i++) { if (!got[keys[i]]) return null; s += got[keys[i]]; }
  return s;
}
