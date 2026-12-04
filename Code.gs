/**
 * ============================================================================
 * DAIRYFEED PRO V5 — GOOGLE APPS SCRIPT BACKEND (Code.gs)
 * ============================================================================
 * Terhubung ke Google Spreadsheet "Master 2" (24 Sheet via IMPORTRANGE):
 * - Daily Ops: Populasi, Intake, Tonase AFI, Dry Matter, Waste, DIM, ADM, DMI,
 *              Milk Quality, Nutrisi TMR, Feed Cost, Feed Efficiency
 * - Live Tracking Pakan (3 Tahap + 6 Item Pengisian): Input_Date, Distribusi
 * - Bedah Herd (Laktasi lengkap L0..Ln, Pen, DIM, DCC & Eartag): Livestock, HR
 * - Inventori & Histori: Stock Silase Bungker, Produksi Harian Silase,
 *                        Pemakaian Harian Silase, Stock Bahan Kering,
 *                        Log Kedatangan Bahan Kering
 * - Alat Berat & Histori HM: P2H
 *
 * CARA DEPLOY / UPDATE:
 * 1. Paste seluruh isi file ini ke Extensions -> Apps Script -> Code.gs -> Save.
 * 2. Jalankan `testApi()` sekali jika diminta otorisasi.
 * 3. Deploy -> Manage deployments -> Edit (ikon pensil) -> Version: New version
 *    -> Who has access: Anyone -> Deploy.
 * ============================================================================
 */

const CONFIG = {
  DEFAULT_DAYS: 45,
  CACHE_SECONDS: 240,
  TIMEZONE: 'Asia/Makassar'
};

function doGet(e) {
  try {
    const params = (e && e.parameter) ? e.parameter : {};
    const days = Math.min(Math.max(parseInt(params.days, 10) || CONFIG.DEFAULT_DAYS, 7), 180);
    const forceRefresh = params.refresh === '1' || params.refresh === 'true';

    const cache = CacheService.getScriptCache();
    const cacheKey = 'DAIRYFEED_PAYLOAD_V5_' + days;

    if (!forceRefresh) {
      const cached = cache.get(cacheKey);
      if (cached) return jsonResponse(cached);
    }

    const payload = buildDashboardPayload(days);
    const jsonStr = JSON.stringify(payload);

    // Cache hanya jika < 95 KB (batas CacheService Google Apps Script 100 KB)
    if (jsonStr.length < 95000) {
      cache.put(cacheKey, jsonStr, CONFIG.CACHE_SECONDS);
    }
    return jsonResponse(jsonStr);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({
        ok: false,
        error: err.message || String(err),
        stack: err.stack || ''
      }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function jsonResponse(jsonStr) {
  return ContentService
    .createTextOutput(jsonStr)
    .setMimeType(ContentService.MimeType.JSON);
}

function testApi() {
  const data = buildDashboardPayload(14);
  Logger.log('OK: ' + data.ok);
  Logger.log('Daily rows: ' + data.daily.length);
  Logger.log('Pen count: ' + data.herd.penDetails.length + ' | Max Lact: L' + data.herd.maxLact);
  Logger.log('Animals (eartags): ' + data.herd.animals.length);
  Logger.log('Bunkers: ' + data.bunkers.length + ' | P2H: ' + data.p2h.length);
  Logger.log('Input_Date batches: ' + data.inputData.batches.length);
}

function buildDashboardPayload(maxDays) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetsMap = {};
  ss.getSheets().forEach(sh => {
    sheetsMap[sh.getName().trim().toLowerCase()] = sh;
  });

  function getSheet(name) {
    return sheetsMap[name.trim().toLowerCase()] || null;
  }

  const daily = extractDailySeries(getSheet, maxDays);
  const tmr = extractNutrisiTMR(getSheet('Nutrisi TMR'));
  const bunkers = extractSilaseBunkers(
    getSheet('Stock Silase Bungker'),
    getSheet('Produksi Harian Silase'),
    getSheet('Pemakaian Harian Silase')
  );
  const dryStock = extractDryStock(
    getSheet('Stock Bahan Kering'),
    getSheet('Log Kedatangan Bahan Kering')
  );
  const p2h = extractP2H(getSheet('P2H'));
  const herd = extractHerdDetail(getSheet('Livestock'), getSheet('HR'));

  const shInput = getSheet('Input_Date') || getSheet('Input_Data') || getSheet('Input Data');
  const inputData = parseOperationalSheet(shInput, 'LOADING');
  const distribusi = parseOperationalSheet(getSheet('Distribusi'), 'TERDISTRIBUSI');
  const liveFlow = buildLiveFeedingFlow(inputData, distribusi);

  return {
    ok: true,
    meta: {
      spreadsheetName: ss.getName(),
      updatedAt: Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm:ss'),
      daysReturned: daily.length,
      sheetsDetected: ss.getSheets().map(s => s.getName())
    },
    daily: daily,
    tmr: tmr,
    bunkers: bunkers,
    dryStock: dryStock,
    p2h: p2h,
    herd: herd,
    inputData: inputData,
    distribusi: distribusi,
    liveFlow: liveFlow
  };
}

/* ============================================================================
 * HELPERS
 * ============================================================================ */

function getSheetValues(sh) {
  if (!sh) return [];
  const lastRow = sh.getLastRow();
  const lastCol = sh.getLastColumn();
  if (lastRow < 1 || lastCol < 1) return [];
  return sh.getRange(1, 1, lastRow, lastCol).getValues();
}

function toNum(v, dec) {
  if (v === null || v === undefined || v === '') return 0;
  if (typeof v === 'number') {
    if (isNaN(v) || !isFinite(v)) return 0;
    return dec !== undefined ? Number(v.toFixed(dec)) : v;
  }
  const s = String(v).trim();
  if (!s || s.startsWith('#') || s.toLowerCase().includes('loading')) return 0;
  const cleaned = s.replace(/[^\d.,-]/g, '').replace(/,/g, '');
  const n = parseFloat(cleaned);
  if (isNaN(n) || !isFinite(n)) return 0;
  return dec !== undefined ? Number(n.toFixed(dec)) : n;
}

function toDateKey(v) {
  if (!v) return null;
  if (v instanceof Date && !isNaN(v.getTime())) {
    return Utilities.formatDate(v, CONFIG.TIMEZONE, 'yyyy-MM-dd');
  }
  const s = String(v).trim();
  if (!s || s.toLowerCase().includes('loading') || s.startsWith('#')) return null;
  const m1 = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m1) return m1[1] + '-' + m1[2].padStart(2, '0') + '-' + m1[3].padStart(2, '0');
  const m2 = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})/);
  if (m2) return m2[3] + '-' + m2[2].padStart(2, '0') + '-' + m2[1].padStart(2, '0');
  const d = new Date(s);
  if (!isNaN(d.getTime()) && d.getFullYear() > 2000) {
    return Utilities.formatDate(d, CONFIG.TIMEZONE, 'yyyy-MM-dd');
  }
  return null;
}

function formatTimeCell(v) {
  if (v === null || v === undefined || v === '') return '';
  if (v instanceof Date && !isNaN(v.getTime())) {
    return Utilities.formatDate(v, CONFIG.TIMEZONE, 'HH:mm');
  }
  const s = String(v).trim();
  if (!s || s === '-' || s === '0' || s.toLowerCase().includes('loading') || s.startsWith('#')) return '';
  if (s.includes('T') && s.includes(':')) {
    const d = new Date(s);
    if (!isNaN(d.getTime())) return Utilities.formatDate(d, CONFIG.TIMEZONE, 'HH:mm');
  }
  const m = s.match(/(\d{1,2}:\d{2})/);
  if (m) return m[1].padStart(5, '0');
  return s;
}

function findHeaderRow(rows, keywords) {
  const maxScan = Math.min(rows.length, 15);
  for (let r = 0; r < maxScan; r++) {
    const line = rows[r].map(c => String(c || '').trim().toLowerCase());
    const matched = keywords.every(kw => line.some(cell => cell.includes(kw.toLowerCase())));
    if (matched) return r;
  }
  return -1;
}

function indexDateMap(sh, dateColKeyword) {
  const rows = getSheetValues(sh);
  if (!rows.length) return { header: [], map: {} };
  const hIdx = findHeaderRow(rows, [dateColKeyword || 'tanggal']);
  if (hIdx === -1) return { header: [], map: {} };
  const header = rows[hIdx].map(c => String(c || '').trim());
  const dateCol = header.findIndex(h => h.toLowerCase().includes((dateColKeyword || 'tanggal').toLowerCase()));
  const map = {};
  for (let r = hIdx + 1; r < rows.length; r++) {
    const dk = toDateKey(rows[r][dateCol >= 0 ? dateCol : 0]);
    if (dk) map[dk] = rows[r];
  }
  return { header: header, map: map };
}

function colIdx(header, name, occurrence) {
  const occ = occurrence || 1;
  let found = 0;
  const target = name.toLowerCase();
  for (let i = 0; i < header.length; i++) {
    const h = header[i].toLowerCase();
    if (h === target || h.includes(target)) {
      found++;
      if (found === occ) return i;
    }
  }
  return -1;
}

/* ============================================================================
 * 1. DAILY TIME-SERIES
 * ============================================================================ */

function extractDailySeries(getSheet, maxDays) {
  const pop = indexDateMap(getSheet('Populasi'), 'tanggal');
  const intk = indexDateMap(getSheet('Intake'), 'tanggal');
  const afi = indexDateMap(getSheet('Tonase AFI'), 'tanggal');
  const dm = indexDateMap(getSheet('Dry Matter'), 'tanggal');
  const waste = indexDateMap(getSheet('Waste'), 'tanggal');
  const dim = indexDateMap(getSheet('DIM'), 'tanggal');
  const adm = indexDateMap(getSheet('ADM'), 'tanggal');
  const mq = indexDateMap(getSheet('Milk Quality'), 'tanggal');
  const fc = indexDateMap(getSheet('Feed Cost'), 'tanggal');
  const fe = indexDateMap(getSheet('Feed Efficiency'), 'tanggal');

  const GROUPS = ['FRESH', 'EARLY', 'LATE', 'CLOSE UP', 'DRY', 'YEARLING'];

  const allDates = Object.keys(pop.map).filter(d => {
    const r = pop.map[d];
    const tot = toNum(r[colIdx(pop.header, 'total populasi')], 0) ||
      GROUPS.reduce((s, g) => s + toNum(r[colIdx(pop.header, g)], 0), 0);
    return tot > 0;
  }).sort();

  const selectedDates = allDates.slice(-maxDays);

  function readGroupObj(pack, dateKey, occ, dec) {
    const r = pack.map[dateKey];
    const out = {};
    GROUPS.forEach(g => {
      const idx = colIdx(pack.header, g, occ || 1);
      out[g] = (r && idx >= 0) ? toNum(r[idx], dec) : 0;
    });
    return out;
  }

  return selectedDates.map(d => {
    const rPop = pop.map[d];
    const popObj = readGroupObj(pop, d, 1, 0);
    popObj.total = (rPop && colIdx(pop.header, 'total populasi') >= 0)
      ? toNum(rPop[colIdx(pop.header, 'total populasi')], 0)
      : GROUPS.reduce((s, g) => s + popObj[g], 0);

    const intakeAct = readGroupObj(intk, d, 1, 2);
    const intakeTgt = readGroupObj(intk, d, 2, 2);

    const afiAct = readGroupObj(afi, d, 1, 0);
    const rAfi = afi.map[d];
    afiAct.total = (rAfi && colIdx(afi.header, 'total afi', 1) >= 0)
      ? toNum(rAfi[colIdx(afi.header, 'total afi', 1)], 0)
      : GROUPS.reduce((s, g) => s + afiAct[g], 0);

    const dmObj = readGroupObj(dm, d, 1, 3);
    GROUPS.forEach(g => { if (dmObj[g] > 1.5) dmObj[g] = Number((dmObj[g] / 100).toFixed(3)); });
    const rDm = dm.map[d];
    let dmAvg = (rDm && colIdx(dm.header, 'rata-rata') >= 0) ? toNum(rDm[colIdx(dm.header, 'rata-rata')], 3) : 0;
    if (dmAvg > 1.5) dmAvg = Number((dmAvg / 100).toFixed(3));
    dmObj.avg = dmAvg;

    const wasteObj = readGroupObj(waste, d, 1, 0);
    const rW = waste.map[d];
    wasteObj.total = (rW && colIdx(waste.header, 'total waste') >= 0)
      ? toNum(rW[colIdx(waste.header, 'total waste')], 0)
      : GROUPS.reduce((s, g) => s + wasteObj[g], 0);

    const rDim = dim.map[d];
    const dimObj = {
      FRESH: (rDim && colIdx(dim.header, 'fresh') >= 0) ? toNum(rDim[colIdx(dim.header, 'fresh')], 0) : 0,
      EARLY: (rDim && colIdx(dim.header, 'early') >= 0) ? toNum(rDim[colIdx(dim.header, 'early')], 0) : 0,
      LATE: (rDim && colIdx(dim.header, 'late') >= 0) ? toNum(rDim[colIdx(dim.header, 'late')], 0) : 0,
      avg: (rDim && colIdx(dim.header, 'rata-rata') >= 0) ? toNum(rDim[colIdx(dim.header, 'rata-rata')], 1) : 0
    };

    const rAdm = adm.map[d];
    const admObj = {
      FRESH: (rAdm && colIdx(adm.header, 'fresh') >= 0) ? toNum(rAdm[colIdx(adm.header, 'fresh')], 2) : 0,
      EARLY: (rAdm && colIdx(adm.header, 'early') >= 0) ? toNum(rAdm[colIdx(adm.header, 'early')], 2) : 0,
      LATE: (rAdm && colIdx(adm.header, 'late') >= 0) ? toNum(rAdm[colIdx(adm.header, 'late')], 2) : 0,
      avg: (rAdm && colIdx(adm.header, 'rata-rata') >= 0) ? toNum(rAdm[colIdx(adm.header, 'rata-rata')], 2) : 0,
      totalMilk: (rAdm && colIdx(adm.header, 'total produksi') >= 0) ? toNum(rAdm[colIdx(adm.header, 'total produksi')], 0) : 0
    };

    const rMq = mq.map[d];
    const mqObj = {
      fat: (rMq && colIdx(mq.header, 'fat') >= 0) ? toNum(rMq[colIdx(mq.header, 'fat')], 2) : 0,
      protein: (rMq && colIdx(mq.header, 'protein') >= 0) ? toNum(rMq[colIdx(mq.header, 'protein')], 2) : 0,
      ts: (rMq && colIdx(mq.header, 'total solid') >= 0) ? toNum(rMq[colIdx(mq.header, 'total solid')], 2) : 0
    };

    const rFc = fc.map[d];
    const fcObj = readGroupObj(fc, d, 1, 0);
    fcObj.total = (rFc && colIdx(fc.header, 'total biaya') >= 0)
      ? toNum(rFc[colIdx(fc.header, 'total biaya')], 0)
      : GROUPS.reduce((s, g) => s + fcObj[g], 0);
    fcObj.perHd = readGroupObj(fc, d, 2, 0);

    const rFe = fe.map[d];
    const feObj = {
      dmi: (rFe && colIdx(fe.header, 'dmi') >= 0) ? toNum(rFe[colIdx(fe.header, 'dmi')], 2) : 0,
      fcr: (rFe && colIdx(fe.header, 'fcr') >= 0) ? toNum(rFe[colIdx(fe.header, 'fcr')], 3) : 0,
      costPerL: (rFe && colIdx(fe.header, 'feed cost/l') >= 0) ? toNum(rFe[colIdx(fe.header, 'feed cost/l')], 0) : 0,
      profit: (rFe && colIdx(fe.header, 'laba/rugi') >= 0) ? toNum(rFe[colIdx(fe.header, 'laba/rugi')], 0) : 0
    };

    return {
      date: d, pop: popObj, intakeAct: intakeAct, intakeTgt: intakeTgt,
      afiAct: afiAct, dm: dmObj, wasteKg: wasteObj, dim: dimObj,
      adm: admObj, mq: mqObj, fc: fcObj, fe: feObj
    };
  });
}

/* ============================================================================
 * 2. NUTRISI TMR
 * ============================================================================ */

function extractNutrisiTMR(sh) {
  const rows = getSheetValues(sh);
  if (!rows.length) return [];
  const hIdx = findHeaderRow(rows, ['tanggal', 'cp', 'tdn']);
  if (hIdx === -1) return [];

  const groupRow = hIdx > 0 ? rows[hIdx - 1] : [];
  const subRow = rows[hIdx];

  let latestRow = null;
  for (let r = rows.length - 1; r > hIdx; r--) {
    if (toDateKey(rows[r][0]) && toNum(rows[r][2], 2) > 0) {
      latestRow = rows[r];
      break;
    }
  }
  if (!latestRow) return [];

  const result = [];
  let currentGroup = '';
  for (let c = 1; c < subRow.length; c++) {
    const gName = String(groupRow[c] || '').trim();
    if (gName) currentGroup = gName;
    const metric = String(subRow[c] || '').trim().toUpperCase();
    if (metric === 'DMI' && currentGroup) {
      result.push({
        group: currentGroup,
        dmi: toNum(latestRow[c], 2),
        cp: toNum(latestRow[c + 1], 2),
        tdn: toNum(latestRow[c + 2], 2),
        cf: toNum(latestRow[c + 3], 2),
        ca: toNum(latestRow[c + 4], 2),
        p: toNum(latestRow[c + 5], 2)
      });
    }
  }
  return result;
}

/* ============================================================================
 * 3. STOCK SILASE BUNGKER + HISTORI PENGISIAN & PENGAMBILAN
 * ============================================================================ */

function extractSilaseLogPerBunker(sh) {
  const rows = getSheetValues(sh);
  const byBunker = {};
  if (!rows.length) return byBunker;
  const hIdx = findHeaderRow(rows, ['tanggal']);
  if (hIdx === -1) return byBunker;
  const h = rows[hIdx].map(c => String(c || '').trim());

  const bCols = [];
  for (let c = 1; c < h.length; c++) {
    const m = h[c].match(/bunk?g?ker\s*(\d+)/i);
    if (m) bCols.push({ col: c, key: 'Bungker ' + m[1] });
  }

  for (let r = rows.length - 1; r > hIdx; r--) {
    const dk = toDateKey(rows[r][0]);
    if (!dk) continue;
    bCols.forEach(bc => {
      const val = toNum(rows[r][bc.col], 0);
      if (val > 0) {
        if (!byBunker[bc.key]) byBunker[bc.key] = [];
        if (byBunker[bc.key].length < 20) {
          byBunker[bc.key].push({ date: dk, kg: val });
        }
      }
    });
  }
  return byBunker;
}

function extractSilaseBunkers(shStock, shProd, shPakai) {
  const rows = getSheetValues(shStock);
  if (!rows.length) return [];
  const hIdx = findHeaderRow(rows, ['bungker', 'kapasitas']);
  if (hIdx === -1) return [];
  const header = rows[hIdx].map(c => String(c || '').trim());

  const cName = colIdx(header, 'bungker');
  const cCap = colIdx(header, 'kapasitas');
  const cAwal = colIdx(header, 'stock awal');
  const cIsi = colIdx(header, 'total isi');
  const cPakai = colIdx(header, 'total pakai');
  const cAkhir = colIdx(header, 'stock akhir');
  const cPct = colIdx(header, 'terisi');

  const logIsi = extractSilaseLogPerBunker(shProd);
  const logPakai = extractSilaseLogPerBunker(shPakai);

  const out = [];
  for (let r = hIdx + 1; r < rows.length; r++) {
    const name = String(rows[r][cName] || '').trim();
    if (!name || name.toUpperCase() === 'TOTAL' || name.toLowerCase().startsWith('catatan')) continue;
    const cap = toNum(rows[r][cCap], 1);
    const akhir = toNum(rows[r][cAkhir], 2);
    let pct = cPct >= 0 ? toNum(rows[r][cPct], 4) : (cap > 0 ? akhir / cap : 0);
    if (pct <= 1.5) pct = Number((pct * 100).toFixed(1));

    const numMatch = name.match(/\d+/);
    const key = numMatch ? ('Bungker ' + numMatch[0]) : name;

    out.push({
      name: name, cap: cap,
      awal: toNum(rows[r][cAwal], 2),
      isi: toNum(rows[r][cIsi], 2),
      pakai: toNum(rows[r][cPakai], 2),
      akhir: akhir, pct: pct,
      historyPakai: logPakai[key] || [],
      historyIsi: logIsi[key] || []
    });
  }
  return out;
}

/* ============================================================================
 * 4. STOCK BAHAN KERING + HISTORI KEDATANGAN
 * ============================================================================ */

function extractDryArrivalLogs(shLog) {
  const rows = getSheetValues(shLog);
  const map = {};
  if (!rows.length) return map;
  const hIdx = findHeaderRow(rows, ['tanggal']);
  if (hIdx === -1) return map;
  const h = rows[hIdx].map(c => String(c || '').trim().replace(/\n/g, ' '));

  for (let r = rows.length - 1; r > hIdx; r--) {
    const dk = toDateKey(rows[r][0]);
    if (!dk) continue;
    for (let c = 1; c < h.length; c++) {
      if (!h[c]) continue;
      const val = toNum(rows[r][c], 0);
      if (val > 0) {
        const key = h[c].toLowerCase().replace(/[^a-z0-9]/g, '');
        if (!map[key]) map[key] = [];
        if (map[key].length < 15) map[key].push({ date: dk, kg: val });
      }
    }
  }
  return map;
}

function extractDryStock(sh, shLog) {
  const rows = getSheetValues(sh);
  if (!rows.length) return [];
  const hIdx = findHeaderRow(rows, ['nama item']);
  if (hIdx === -1) return [];
  const header = rows[hIdx].map(c => String(c || '').trim());

  const cItem = colIdx(header, 'nama item');
  const cAwal = colIdx(header, 'stock awal');
  const cMasuk = colIdx(header, 'total masuk');
  const cKeluar = colIdx(header, 'total keluar');
  const cAkhir = colIdx(header, 'stock akhir');
  const cStatus = colIdx(header, 'status');

  const logMap = extractDryArrivalLogs(shLog);
  const logKeys = Object.keys(logMap);

  const out = [];
  for (let r = hIdx + 1; r < rows.length; r++) {
    const item = String(rows[r][cItem] || '').trim();
    if (!item || item.toUpperCase() === 'TOTAL') continue;
    const norm = item.toLowerCase().replace(/[^a-z0-9]/g, '');
    let hist = logMap[norm] || [];
    if (!hist.length) {
      const matchKey = logKeys.find(k => k.includes(norm) || norm.includes(k));
      if (matchKey) hist = logMap[matchKey];
    }
    out.push({
      item: item,
      awal: toNum(rows[r][cAwal], 0),
      masuk: toNum(rows[r][cMasuk], 0),
      keluar: toNum(rows[r][cKeluar], 0),
      akhir: toNum(rows[r][cAkhir], 0),
      status: String(rows[r][cStatus] || 'OK').trim().toUpperCase(),
      historyMasuk: hist
    });
  }
  return out;
}

/* ============================================================================
 * 5. P2H ALAT BERAT + HISTORI INPUT HM TERAKHIR (SHIFT 1, 2, 3)
 * ============================================================================ */

function extractP2H(sh) {
  const rows = getSheetValues(sh);
  if (!rows.length) return [];
  const units = [];

  let hmRow = -1, svcRow = -1, nameRow = -1;
  for (let r = 0; r < Math.min(rows.length, 10); r++) {
    const line = rows[r].map(c => String(c || '').trim().toLowerCase());
    if (line.some(x => x === 'h/m' || x === 'hm')) hmRow = r;
    if (line.some(x => x.includes('sisa jam servis'))) svcRow = r;
  }
  if (hmRow > 0) nameRow = hmRow - 1;

  if (nameRow >= 0 && hmRow >= 0) {
    for (let c = 0; c < rows[nameRow].length; c++) {
      const uName = String(rows[nameRow][c] || '').trim();
      if (uName && !uName.toLowerCase().includes('analisa')) {
        const hm = toNum(rows[hmRow][c], 1);
        const svc = svcRow >= 0 ? toNum(rows[svcRow][c], 1) : 0;
        if (hm > 0 || svc !== 0) {
          units.push({
            unit: uName, hm: hm, sisaServis: svc,
            status: svc <= 20 ? 'KRITIS' : (svc <= 60 ? 'PERHATIAN' : 'AMAN'),
            history: []
          });
        }
      }
    }
  }

  // Cari tabel log harian (Tanggal | Loader 855H | Tavol 2204 | John Deere 135)
  const logHeaderRow = findHeaderRow(rows, ['tanggal']);
  if (logHeaderRow >= 0 && units.length) {
    const hRow = rows[logHeaderRow].map(c => String(c || '').trim().toLowerCase());
    const unitColStart = {};
    units.forEach(u => {
      const idx = hRow.findIndex(h => h && (h.includes(u.unit.toLowerCase()) || u.unit.toLowerCase().includes(h)));
      if (idx >= 0) unitColStart[u.unit] = idx;
    });

    for (let r = rows.length - 1; r > logHeaderRow + 1; r--) {
      const dk = toDateKey(rows[r][0]);
      if (!dk) continue;
      units.forEach(u => {
        const c0 = unitColStart[u.unit];
        if (c0 === undefined || u.history.length >= 20) return;
        const s1 = toNum(rows[r][c0], 1);
        const s2 = toNum(rows[r][c0 + 1], 1);
        const s3 = toNum(rows[r][c0 + 2], 1);
        if (s1 > 0 || s2 > 0 || s3 > 0) {
          u.history.push({ date: dk, s1: s1 || null, s2: s2 || null, s3: s3 || null });
        }
      });
    }
  }

  return units;
}

/* ============================================================================
 * 6. BEDAH LAKTASI LENGKAP (L0..Ln), PEN, DIM, DCC & EARTAG (Livestock & HR)
 * ============================================================================ */

function getDimBucketIdx(dim) {
  if (dim <= 30) return 0;
  if (dim <= 60) return 1;
  if (dim <= 100) return 2;
  if (dim <= 200) return 3;
  if (dim <= 300) return 4;
  return 5;
}

function getDccBucketIdx(dcc) {
  if (dcc <= 60) return 0;
  if (dcc <= 120) return 1;
  if (dcc <= 180) return 2;
  if (dcc <= 220) return 3;
  if (dcc <= 250) return 4;
  return 5;
}

function extractHerdDetail(shLvs, shHr) {
  const penDetails = [];
  const lactSummary = [];
  const hrDetails = [];
  const reproTotal = {};
  const animals = []; // Format kompak: [eartag, penIdx, lact, dim, dcc, age, repro]
  let maxLact = 5;
  const dccTotalBuckets = [0, 0, 0, 0, 0, 0];

  const lvsRows = getSheetValues(shLvs);
  if (lvsRows.length > 1) {
    const hIdx = findHeaderRow(lvsRows, ['group name']);
    if (hIdx >= 0) {
      const h = lvsRows[hIdx].map(c => String(c || '').trim());
      const cTag   = colIdx(h, 'animal number');
      const cGrp   = colIdx(h, 'group name');
      const cKdg   = colIdx(h, 'kandang');
      const cLact  = colIdx(h, 'lactation');
      const cRepro = colIdx(h, 'reproduction');
      const cDim   = colIdx(h, 'dim');
      const cDcc   = colIdx(h, 'dcc');
      const cAge   = colIdx(h, 'age');

      const penMap = {};
      const lactMap = {};
      const rawAnimals = [];

      for (let r = hIdx + 1; r < lvsRows.length; r++) {
        const grp = String(lvsRows[r][cGrp] || '').trim();
        if (!grp) continue;

        const tag = cTag >= 0 && lvsRows[r][cTag] !== '' ? String(lvsRows[r][cTag]).trim() : ('-' + r);
        const kdg = cKdg >= 0 && lvsRows[r][cKdg] !== '' ? String(lvsRows[r][cKdg]).trim() : '-';
        const lact = cLact >= 0 ? Math.max(0, Math.floor(toNum(lvsRows[r][cLact], 0))) : 0;
        if (lact > maxLact) maxLact = lact;

        const repro = cRepro >= 0 && lvsRows[r][cRepro] ? String(lvsRows[r][cRepro]).trim() : 'Unknown';
        const hasDim = cDim >= 0 && lvsRows[r][cDim] !== '' && lvsRows[r][cDim] !== null;
        const dim = hasDim ? Math.round(toNum(lvsRows[r][cDim], 0)) : 0;
        const dcc = cDcc >= 0 ? Math.round(toNum(lvsRows[r][cDcc], 0)) : 0;
        const age = cAge >= 0 ? toNum(lvsRows[r][cAge], 1) : 0;

        reproTotal[repro] = (reproTotal[repro] || 0) + 1;

        const isLact = grp.toUpperCase().includes('LACT');
        const cat = isLact ? 'LAKTASI' : (grp.toUpperCase().includes('DRY') ? 'DRY/TRANSISI' : 'KHUSUS');

        if (!penMap[grp]) {
          penMap[grp] = {
            pen: grp, kandang: kdg, cat: cat, ekor: 0,
            lactCounts: {},
            dimSum: 0, dimCnt: 0, dimMin: 99999, dimMax: 0,
            dimBuckets: [0, 0, 0, 0, 0, 0],
            dccSum: 0, dccCnt: 0, dccMin: 99999, dccMax: 0,
            dccBuckets: [0, 0, 0, 0, 0, 0],
            ageSum: 0, ageCnt: 0,
            repro: {}
          };
        }

        const p = penMap[grp];
        p.ekor++;
        p.lactCounts[lact] = (p.lactCounts[lact] || 0) + 1;

        if (dim > 0) {
          p.dimSum += dim; p.dimCnt++;
          if (dim < p.dimMin) p.dimMin = dim;
          if (dim > p.dimMax) p.dimMax = dim;
          p.dimBuckets[getDimBucketIdx(dim)]++;
        }
        if (dcc > 0) {
          p.dccSum += dcc; p.dccCnt++;
          if (dcc < p.dccMin) p.dccMin = dcc;
          if (dcc > p.dccMax) p.dccMax = dcc;
          const dbi = getDccBucketIdx(dcc);
          p.dccBuckets[dbi]++;
          dccTotalBuckets[dbi]++;
        }
        if (age > 0) { p.ageSum += age; p.ageCnt++; }
        p.repro[repro] = (p.repro[repro] || 0) + 1;

        if (!lactMap[lact]) {
          lactMap[lact] = { lact: lact, label: 'Laktasi ' + lact, totalAll: 0, totalLact: 0, dimSum: 0, dimCnt: 0, ageSum: 0, ageCnt: 0, preg: 0 };
        }
        const lm = lactMap[lact];
        lm.totalAll++;
        if (age > 0) { lm.ageSum += age; lm.ageCnt++; }
        if (repro.toLowerCase() === 'pregnant') lm.preg++;
        if (isLact) {
          lm.totalLact++;
          if (dim > 0) { lm.dimSum += dim; lm.dimCnt++; }
        }

        rawAnimals.push({ tag: tag, grp: grp, lact: lact, dim: dim, dcc: dcc, age: age, repro: repro });
      }

      const order = { 'LAKTASI': 0, 'DRY/TRANSISI': 1, 'KHUSUS': 2 };
      const sortedPens = Object.keys(penMap).map(k => penMap[k])
        .sort((a, b) => (order[a.cat] - order[b.cat]) || (b.ekor - a.ekor));

      const penIdxMap = {};
      sortedPens.forEach((p, idx) => {
        penIdxMap[p.pen] = idx;
        const lactArr = [];
        for (let l = 0; l <= maxLact; l++) lactArr.push(p.lactCounts[l] || 0);
        penDetails.push({
          pen: p.pen, kandang: p.kandang, cat: p.cat, ekor: p.ekor,
          lactCounts: lactArr,
          dimAvg: p.dimCnt ? Number((p.dimSum / p.dimCnt).toFixed(1)) : 0,
          dimMin: p.dimCnt ? p.dimMin : 0,
          dimMax: p.dimCnt ? p.dimMax : 0,
          dimBuckets: p.dimBuckets,
          dccAvg: p.dccCnt ? Number((p.dccSum / p.dccCnt).toFixed(1)) : 0,
          dccMin: p.dccCnt ? p.dccMin : 0,
          dccMax: p.dccCnt ? p.dccMax : 0,
          dccBuckets: p.dccBuckets,
          ageAvg: p.ageCnt ? Number((p.ageSum / p.ageCnt).toFixed(1)) : 0,
          repro: p.repro
        });
      });

      for (let l = 0; l <= maxLact; l++) {
        const lm = lactMap[l] || { lact: l, label: 'Laktasi ' + l, totalAll: 0, totalLact: 0, dimSum: 0, dimCnt: 0, ageSum: 0, ageCnt: 0, preg: 0 };
        lactSummary.push({
          lact: l,
          label: l === 0 ? 'Laktasi 0' : ('Laktasi ' + l),
          totalAll: lm.totalAll,
          totalLact: lm.totalLact,
          avgDimLact: lm.dimCnt ? Number((lm.dimSum / lm.dimCnt).toFixed(1)) : 0,
          avgAgeAll: lm.ageCnt ? Number((lm.ageSum / lm.ageCnt).toFixed(1)) : 0,
          pregPct: lm.totalAll ? Number(((lm.preg / lm.totalAll) * 100).toFixed(1)) : 0
        });
      }

      rawAnimals.forEach(a => {
        animals.push([a.tag, penIdxMap[a.grp], a.lact, a.dim, a.dcc, a.age, a.repro]);
      });
    }
  }

  // --- HR (HEIFER RAISING) ---
  const hrRows = getSheetValues(shHr);
  if (hrRows.length > 1) {
    const hIdx = findHeaderRow(hrRows, ['group name']);
    if (hIdx >= 0) {
      const h = hrRows[hIdx].map(c => String(c || '').trim());
      const cGrp = colIdx(h, 'group name');
      const cAge = colIdx(h, 'age');
      const cRepro = colIdx(h, 'reproduction');
      const hrMap = {};

      for (let r = hIdx + 1; r < hrRows.length; r++) {
        const grp = String(hrRows[r][cGrp] || '').trim();
        if (!grp) continue;
        const age = cAge >= 0 ? toNum(hrRows[r][cAge], 1) : 0;
        const repro = cRepro >= 0 && hrRows[r][cRepro] ? String(hrRows[r][cRepro]).trim() : 'Heifer';
        if (!hrMap[grp]) hrMap[grp] = { pen: grp, ekor: 0, ageSum: 0, ageCnt: 0, ageMin: 999, ageMax: 0, repro: {} };
        const g = hrMap[grp];
        g.ekor++;
        if (age >= 0) {
          g.ageSum += age; g.ageCnt++;
          if (age < g.ageMin) g.ageMin = age;
          if (age > g.ageMax) g.ageMax = age;
        }
        g.repro[repro] = (g.repro[repro] || 0) + 1;
      }

      Object.keys(hrMap).forEach(k => {
        const g = hrMap[k];
        hrDetails.push({
          pen: g.pen, ekor: g.ekor,
          ageAvg: g.ageCnt ? Number((g.ageSum / g.ageCnt).toFixed(1)) : 0,
          ageMin: g.ageCnt ? g.ageMin : 0,
          ageMax: g.ageCnt ? g.ageMax : 0,
          repro: g.repro
        });
      });
      hrDetails.sort((a, b) => a.ageAvg - b.ageAvg);
    }
  }

  return {
    maxLact: maxLact,
    penDetails: penDetails,
    lactSummary: lactSummary,
    dccTotalBuckets: dccTotalBuckets,
    hrDetails: hrDetails,
    reproTotal: reproTotal,
    animals: animals
  };
}

/* ============================================================================
 * 7. LIVE FEEDING TRACKER (3 TAHAP + RINCIAN 6 ITEM PENGISIAN)
 * ============================================================================ */

function parseDistStatusJson(raw) {
  const result = { isEmpty: true, pens: [], totalTonase: 0, operators: [], helpers: [], latestTime: '' };
  if (raw === null || raw === undefined) return result;
  const s = String(raw).trim();
  if (!s || s === '[]' || s === '{}' || s.toLowerCase() === 'null' || s.toLowerCase().includes('loading')) {
    return result;
  }
  try {
    const parsed = JSON.parse(s);
    if (Array.isArray(parsed)) {
      parsed.forEach((item, idx) => {
        if (item && typeof item === 'object') {
          const ton = toNum(item.tonase || item.berat || item.kg, 1);
          const w = formatTimeCell(item.waktu || item.time);
          result.pens.push({
            pen: item.pen || item.kandang || item.grup || ('Pen ' + (idx + 1)),
            done: item.done !== false, waktu: w,
            operator: item.operator || '', helper: item.helper || '', tonase: ton
          });
          result.totalTonase += ton;
          if (item.operator && !result.operators.includes(item.operator)) result.operators.push(item.operator);
          if (item.helper && !result.helpers.includes(item.helper)) result.helpers.push(item.helper);
          if (w) result.latestTime = w;
        }
      });
      result.isEmpty = result.pens.length === 0;
      return result;
    }
    if (parsed && typeof parsed === 'object') {
      Object.keys(parsed).forEach(penName => {
        const info = parsed[penName];
        if (info && typeof info === 'object') {
          const ton = toNum(info.tonase || info.berat || info.kg, 1);
          const w = formatTimeCell(info.waktu || info.time);
          result.pens.push({
            pen: penName,
            done: info.done === true || String(info.done).toLowerCase() === 'true',
            waktu: w, operator: info.operator || '', helper: info.helper || '', tonase: ton
          });
          result.totalTonase += ton;
          if (info.operator && !result.operators.includes(info.operator)) result.operators.push(info.operator);
          if (info.helper && !result.helpers.includes(info.helper)) result.helpers.push(info.helper);
          if (w) result.latestTime = w;
        }
      });
      result.totalTonase = Number(result.totalTonase.toFixed(1));
      result.isEmpty = result.pens.length === 0;
      return result;
    }
  } catch (e) {}
  return result;
}

function parseOperationalSheet(sh, defaultStatus) {
  const rows = getSheetValues(sh);
  if (rows.length < 2) {
    return { sheetName: sh ? sh.getName() : '-', headers: [], rows: [], batches: [], totalKg: 0, latestDate: '', todayCount: 0 };
  }

  let hIdx = findHeaderRow(rows, ['distribusistatusjson']);
  if (hIdx === -1) hIdx = findHeaderRow(rows, ['jam stop mixing']);
  if (hIdx === -1) hIdx = findHeaderRow(rows, ['tanggal']);
  if (hIdx === -1) hIdx = findHeaderRow(rows, ['date']);
  if (hIdx === -1) {
    for (let r = 0; r < Math.min(rows.length, 10); r++) {
      const cnt = rows[r].filter(v => v !== '' && v !== null && !String(v).toLowerCase().includes('loading')).length;
      if (cnt >= 3) { hIdx = r; break; }
    }
  }
  if (hIdx === -1) hIdx = 0;

  const rawHeaders = rows[hIdx].map(c => String(c || '').trim());
  const nonEmptyCols = [];
  rawHeaders.forEach((h, i) => { if (h) nonEmptyCols.push(i); });
  const headers = nonEmptyCols.slice(0, 14).map(i => rawHeaders[i]);

  const findCol = (exactList, subList, excludeSub) => {
    const lower = rawHeaders.map(h => h.toLowerCase());
    if (exactList) {
      for (let k = 0; k < exactList.length; k++) {
        const idx = lower.findIndex(h => h === exactList[k]);
        if (idx >= 0) return idx;
      }
    }
    if (subList) {
      for (let k = 0; k < subList.length; k++) {
        const idx = lower.findIndex(h => h.includes(subList[k]) && (!excludeSub || !h.includes(excludeSub)));
        if (idx >= 0) return idx;
      }
    }
    return -1;
  };

  const cDistJson   = findCol(['distribusistatusjson'], ['distribusistatusjson', 'statusjson', 'distribusi_status_json']);
  const cStatus     = findCol(['status'], ['status'], 'json');
  const cStopMix    = findCol(['jam stop mixing'], ['stop mixing', 'jam stop', 'selesai mixing']);
  const cStartMix   = findCol(['jam start mixing', 'jam mulai mixing'], ['start mixing', 'mulai mixing', 'jam mulai', 'jam', 'waktu'], 'stop');
  const cDate       = findCol(['tanggal', 'date', 'tgl'], ['tanggal', 'date', 'timestamp', 'tgl']);
  const cGroup      = findCol(['grup', 'group', 'ransum', 'kandang', 'pen'], ['grup', 'group', 'ransum', 'kandang', 'pen', 'pakan'], 'sisa');
  const cOp         = findCol(['operator', 'operator loader'], ['operator', 'loader', 'driver', 'petugas', 'shift']);
  const cHelper     = findCol(['helper'], ['helper']);
  const cBatch      = findCol(['batch', 'no batch', 'rit', 'no'], ['batch', 'rit', 'kode', 'mixer']);
  const cTotal      = findCol(['total', 'total pakan', 'tonase', 'total aktual'], ['total', 'tonase', 'aktual', 'actual', 'berat', 'jumlah', 'kg', 'afi']);
  const cTarget     = findCol(['target', 'target pakan'], ['target', 'rencana', 'plan']);

  // Deteksi spesifik 6 item pengisian pakan yang diminta
  const cSisaPakan  = findCol(['sisa pakan', 'sisa'], ['sisa pakan', 'sisa', 'refusal', 'waste']);
  const cOdot       = findCol(['rumput odot', 'odot'], ['odot', 'rumput']);
  const cTebon      = findCol(['tebon jagung', 'tebon'], ['tebon']);
  const cSilase     = findCol(['silase', 'silase jagung'], ['silase', 'silage']);
  const cKonsentrat = findCol(['konsentrat', 'concentrate'], ['konsentrat', 'concentrate', 'komplit', 'kering']);
  const cMolases    = findCol(['molases', 'molasses', 'tetes'], ['molas', 'tetes']);

  const skipSet = new Set([
    cDistJson, cStatus, cStopMix, cStartMix, cDate, cGroup, cOp, cHelper, cBatch, cTotal, cTarget,
    cSisaPakan, cOdot, cTebon, cSilase, cKonsentrat, cMolases
  ].filter(x => x >= 0));

  const otherIngCols = [];
  rawHeaders.forEach((h, idx) => {
    const hl = h.toLowerCase();
    if (h && !skipSet.has(idx) && !hl.includes('persen') && !hl.includes('%') && !hl.includes('json') && !hl.includes('catatan') && !hl.includes('keterangan')) {
      otherIngCols.push({ idx: idx, name: h });
    }
  });

  const validRows = [];
  const batches = [];
  let latestDate = '';

  for (let r = rows.length - 1; r > hIdx && validRows.length < 40; r--) {
    const row = rows[r];
    const hasVal = nonEmptyCols.slice(0, 14).some(i => row[i] !== '' && row[i] !== null && !String(row[i]).toLowerCase().includes('loading'));
    if (!hasVal) continue;

    const dateVal = cDate >= 0 ? (toDateKey(row[cDate]) || String(row[cDate] || '').trim()) : '';
    if (!latestDate && dateVal) latestDate = dateVal;

    const startTime = cStartMix >= 0 ? formatTimeCell(row[cStartMix]) : '';
    const stopMixTime = cStopMix >= 0 ? formatTimeCell(row[cStopMix]) : '';
    const rawStatus = cStatus >= 0 && row[cStatus] !== null ? String(row[cStatus]).trim() : '';
    const statusLower = rawStatus.toLowerCase();
    const distParsed = cDistJson >= 0 ? parseDistStatusJson(row[cDistJson]) : { isEmpty: true, pens: [], totalTonase: 0, operators: [], helpers: [], latestTime: '' };

    let stage = 'MIXING';
    let statusLabel = 'SEDANG MIXING';
    if (defaultStatus === 'TERDISTRIBUSI') {
      stage = 'DISTRIBUSI';
      statusLabel = 'TERDISTRIBUSI';
    } else if (statusLower.includes('distribusi') || (!distParsed.isEmpty && stopMixTime !== '')) {
      stage = 'DISTRIBUSI';
      statusLabel = 'SELESAI DISTRIBUSI';
    } else if (stopMixTime !== '') {
      stage = 'BERANGKAT';
      statusLabel = 'BERANGKAT KE KANDANG';
    }

    let groupVal = cGroup >= 0 && row[cGroup] ? String(row[cGroup]).trim() : '';
    if (!groupVal && !distParsed.isEmpty) groupVal = distParsed.pens.map(p => p.pen).join(', ');
    if (!groupVal) groupVal = 'TMR LAKTASI';

    let opVal = cOp >= 0 && row[cOp] ? String(row[cOp]).trim() : '';
    if (!opVal && distParsed.operators.length) opVal = distParsed.operators.join(', ');
    if (!opVal) opVal = 'Operator Feeding';

    let helperVal = cHelper >= 0 && row[cHelper] ? String(row[cHelper]).trim() : '';
    if (!helperVal && distParsed.helpers.length) helperVal = distParsed.helpers.join(', ');

    const batchVal = cBatch >= 0 && row[cBatch] ? String(row[cBatch]).trim() : ('B-' + (r - hIdx));
    let totalKg = cTotal >= 0 ? toNum(row[cTotal], 1) : 0;
    const targetKg = cTarget >= 0 ? toNum(row[cTarget], 1) : 0;

    // 6 Item Pengisian Pakan Standar
    const feedItems = {
      sisaPakan:  cSisaPakan  >= 0 ? toNum(row[cSisaPakan], 1)  : 0,
      rumputOdot: cOdot       >= 0 ? toNum(row[cOdot], 1)       : 0,
      tebonJagung:cTebon      >= 0 ? toNum(row[cTebon], 1)      : 0,
      silase:     cSilase     >= 0 ? toNum(row[cSilase], 1)     : 0,
      konsentrat: cKonsentrat >= 0 ? toNum(row[cKonsentrat], 1) : 0,
      molases:    cMolases    >= 0 ? toNum(row[cMolases], 1)    : 0
    };

    const extraItems = [];
    let sumExtra = 0;
    otherIngCols.forEach(ic => {
      const v = toNum(row[ic.idx], 1);
      if (v > 0) {
        sumExtra += v;
        if (extraItems.length < 6) extraItems.push({ name: ic.name, kg: v });
      }
    });

    const sumMain = feedItems.sisaPakan + feedItems.rumputOdot + feedItems.tebonJagung + feedItems.silase + feedItems.konsentrat + feedItems.molases;
    if (totalKg <= 0 && distParsed.totalTonase > 0) totalKg = distParsed.totalTonase;
    else if (totalKg <= 0 && (sumMain + sumExtra) > 0) totalKg = Number((sumMain + sumExtra).toFixed(1));

    const displayRow = nonEmptyCols.slice(0, 14).map(i => {
      const v = row[i];
      if (v instanceof Date) return Utilities.formatDate(v, CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm');
      return v === null || v === undefined ? '' : v;
    });

    validRows.push(displayRow);
    batches.push({
      id: batchVal,
      date: dateVal,
      time: startTime || stopMixTime || distParsed.latestTime || '--:--',
      startMix: startTime,
      stopMix: stopMixTime,
      group: groupVal,
      operator: opVal,
      helper: helperVal,
      totalKg: totalKg,
      targetKg: targetKg || totalKg,
      rawStatus: rawStatus || (stage === 'DISTRIBUSI' ? 'Distribusi' : 'belum'),
      stage: stage,
      status: statusLabel,
      distPens: distParsed.pens,
      feedItems: feedItems,
      extraItems: extraItems
    });
  }

  validRows.reverse();
  batches.reverse();

  const latestBatches = latestDate ? batches.filter(b => b.date === latestDate) : batches;
  const totalKg = Number(latestBatches.reduce((s, b) => s + (b.totalKg || 0), 0).toFixed(1));

  return {
    sheetName: sh ? sh.getName() : '-',
    headers: headers, rows: validRows, batches: batches,
    latestDate: latestDate, todayCount: latestBatches.length, totalKg: totalKg
  };
}

function buildLiveFeedingFlow(inputData, distribusi) {
  const allIn = inputData.batches || [];
  const latestDate = inputData.latestDate || distribusi.latestDate || '';
  const todayIn = latestDate ? allIn.filter(b => b.date === latestDate) : allIn;

  const mixingList    = todayIn.filter(b => b.stage === 'MIXING');
  const berangkatList = todayIn.filter(b => b.stage === 'BERANGKAT');
  const distFromIn    = todayIn.filter(b => b.stage === 'DISTRIBUSI');
  const distList = distFromIn.length > 0 ? distFromIn : (distribusi.batches || []).filter(b => !latestDate || b.date === latestDate);

  const sumKg = (arr) => Number(arr.reduce((s, b) => s + (b.totalKg || 0), 0).toFixed(1));
  const mixingKg    = sumKg(mixingList);
  const berangkatKg = sumKg(berangkatList);
  const distKg      = sumKg(distList);
  const totalDayKg  = mixingKg + berangkatKg + distKg;

  let activeStage = 'MIXING';
  let activeBatch = null;
  if (berangkatList.length > 0) {
    activeStage = 'BERANGKAT';
    activeBatch = berangkatList[berangkatList.length - 1];
  } else if (mixingList.length > 0) {
    activeStage = 'MIXING';
    activeBatch = mixingList[mixingList.length - 1];
  } else if (distList.length > 0) {
    activeStage = 'DISTRIBUSI';
    activeBatch = distList[distList.length - 1];
  } else {
    activeStage = 'IDLE';
  }

  const totalBatches = mixingList.length + berangkatList.length + distList.length;
  const progressPct = totalBatches > 0 ? Number(((distList.length / totalBatches) * 100).toFixed(1)) : 0;

  return {
    activeStage: activeStage, latestDate: latestDate,
    mixingCount: mixingList.length, mixingKg: mixingKg,
    berangkatCount: berangkatList.length, berangkatKg: berangkatKg,
    distCount: distList.length, distKg: distKg,
    totalCount: totalBatches, totalKg: totalDayKg,
    progressPct: progressPct,
    activeBatch: activeBatch,
    latestMixing: mixingList.length ? mixingList[mixingList.length - 1] : null,
    latestBerangkat: berangkatList.length ? berangkatList[berangkatList.length - 1] : null,
    latestDist: distList.length ? distList[distList.length - 1] : null
  };
}
